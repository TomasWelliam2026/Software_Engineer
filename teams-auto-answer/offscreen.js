// The extension's offscreen page: holds everything that needs a real-time connection to outlive this
// extension's service worker, which Chrome can stop after ~30 s idle (tearing down anything it holds,
// including an open WebSocket and its timers). An offscreen document has no such idle timeout, so what
// lives here survives as long as the extension does:
//  - the station: the always-on link that lets the operator app see rings and answer them (see below).
//  - the capture of the Teams tab's sound (everything the tab plays: callers, meetings, ringtones,
//    notifications), sent to the server's /teams-sound all the time, in the call bridge's format
//    (PCM s16le, mono, 16 kHz, 20 ms frames). background.js starts it with a stream id from
//    chrome.tabCapture and hands on the server settings; this page reports back.
//      background -> here  {target:'offscreen', type:'tab-sound-start', streamId, tabId, serverUrl, token}
//                          | {target:'offscreen', type:'tab-sound-config', serverUrl, token} | {target:'offscreen', type:'tab-sound-stop'}
//      here -> background  {type:'tab-sound-status', state: 'connecting'|'sending'|'stopped', reason, tabId}
//      here -> side panel  {type:'teams-level', db, sending}, the loudest 20 ms of every 50 ms
// The captured sound isn't played here: Chrome takes a captured tab's sound off the speakers, so the
// Teams computer stays silent and nothing reaches JetKVM or a microphone in the room. Room passthrough
// (below) is the one exception: while it's on, the captured stream is also played back through a local
// <audio>, so the room hears Teams normally again even though the tab itself is still muted by Chrome.
// Nothing is held back: this is live sound, so frames that can't leave right away are skipped.
//   background -> here  {target:'offscreen', type:'room-passthrough', on, serverUrl, token}
const { FORMAT, CLIENT, endpoint, checkServerUrl, createStation } = globalThis.TeamsCallBridge;

// ---- Station: see background.js for why this socket lives here rather than in the service worker.
// background.js keeps the ring list, talks to the Teams tab and answers the operator app's commands;
// this just holds the connection and relays both ways.
//   background -> here  {target:'offscreen', type:'station-config', serverUrl, token, enabled}
//                      | {target:'offscreen', type:'station-send', msg}
//   here -> background  {type:'station-status', status} | {type:'station-open'} | {type:'station-command', cmd}
let stationCfg = { serverUrl: '', token: '', enabled: false };
const station = createStation({
  getConfig: async () => stationCfg,
  onStatus: (s) => chrome.runtime.sendMessage({ type: 'station-status', status: s }).catch(() => {}),
  onOpen: () => chrome.runtime.sendMessage({ type: 'station-open' }).catch(() => {}),
  onCommand: (cmd) => chrome.runtime.sendMessage({ type: 'station-command', cmd }).catch(() => {}),
});
const RATE = 16000;
const FRAME = 320;                 // 20 ms at 16 kHz
const MAX_BUFFERED = 15 * 640;     // 300 ms not leaving: skip frames instead of falling behind
const CLOSE_UNAUTHORIZED = 4001;
const SEND_LEVEL_MS = 50;
const SILENT_DB = -100;

let capture = null; // { stream, reader, tabId }
let cfg = { serverUrl: '', token: '' };
let ws = null;
let ready = false;
let retry = 0;
let retryTimer = null;
let lastState = '';
let roomPassthroughOn = false;
let tabPlaybackEl = null; // only while roomPassthroughOn: the captured tab stream, played locally too

function report(state, reason = '') {
  if (state === lastState && !reason) return;
  lastState = state;
  chrome.runtime.sendMessage({ type: 'tab-sound-status', state, reason, tabId: capture?.tabId ?? null }).catch(() => {});
}

/** Plays the captured tab's stream locally while room passthrough is on (see the note above); Chrome
 * already took the tab itself off the speakers, so this is the only way the room hears it again. */
function updateTabPlayback() {
  if (!capture || !roomPassthroughOn) {
    if (tabPlaybackEl) { tabPlaybackEl.srcObject = null; tabPlaybackEl = null; }
    return;
  }
  if (tabPlaybackEl) return;
  tabPlaybackEl = new Audio();
  tabPlaybackEl.srcObject = capture.stream;
  tabPlaybackEl.play().catch(() => {});
}

// ---- Capture ------------------------------------------------------------------------------------

async function start(streamId, tabId) {
  stopCapture();
  let stream;
  try {
    stream = await navigator.mediaDevices.getUserMedia({
      audio: { mandatory: { chromeMediaSource: 'tab', chromeMediaSourceId: streamId } },
      video: false,
    });
  } catch (err) {
    report('stopped', `Chrome didn't hand over the Teams tab's sound: ${err.name}: ${err.message}`);
    return;
  }
  const track = stream.getAudioTracks()[0];
  capture = { stream, tabId, reader: new MediaStreamTrackProcessor({ track }).readable.getReader() };
  track.addEventListener('ended', () => {
    stopCapture();
    report('stopped', 'The Teams tab was closed, or Chrome stopped sharing its sound.');
  }, { once: true });
  read(capture);
  connect();
  updateTabPlayback();
}

function stopCapture() {
  if (!capture) return;
  const c = capture;
  capture = null;
  c.reader.cancel().catch(() => {});
  c.stream.getTracks().forEach(t => t.stop());
  disconnect();
  updateTabPlayback();
}

// ---- Level, for the side panel's "Teams audio sent" bar -------------------------------------------
let levelDb = SILENT_DB;
let levelSentAt = 0;

function measure(frame) {
  const s = new Int16Array(frame);
  let sum = 0;
  for (let i = 0; i < s.length; i++) sum += s[i] * s[i];
  levelDb = Math.max(levelDb, sum ? 20 * Math.log10(Math.sqrt(sum / s.length) / 32768) : SILENT_DB);
  const now = performance.now();
  if (now - levelSentAt < SEND_LEVEL_MS) return;
  // Nobody listens while the side panel is closed: the message is simply dropped.
  chrome.runtime.sendMessage({ type: 'teams-level', db: Math.round(levelDb * 10) / 10, sending: ready }).catch(() => {});
  levelDb = SILENT_DB;
  levelSentAt = now;
}

async function read(c) {
  const send = framer((frame) => {
    measure(frame);
    if (ready && ws.readyState === WebSocket.OPEN && ws.bufferedAmount < MAX_BUFFERED) ws.send(frame);
  });
  let rate = 0;
  let resample = null;
  let filters = [];
  for (;;) {
    let chunk;
    try { chunk = await c.reader.read(); } catch { break; }
    if (chunk.done) break;
    const data = chunk.value;
    try {
      if (data.sampleRate !== rate) {
        rate = data.sampleRate;
        resample = resampler(rate);
        filters = [lowpass(rate, 7000), lowpass(rate, 7000)];
      }
      const n = data.numberOfFrames;
      const mono = new Float32Array(n);
      const plane = new Float32Array(n);
      for (let ch = 0; ch < data.numberOfChannels; ch++) {
        data.copyTo(plane, { planeIndex: ch, format: 'f32-planar' });
        for (let i = 0; i < n; i++) mono[i] += plane[i] / data.numberOfChannels;
      }
      for (const f of filters) f(mono);
      send(resample(mono));
    } finally {
      data.close();
    }
  }
}

// ---- Connection ---------------------------------------------------------------------------------

function connect() {
  disconnect();
  if (!capture) return;
  const problem = checkServerUrl(cfg.serverUrl) || (!cfg.token && 'No access token is set.');
  if (problem) { report('connecting', problem); return; }
  report('connecting');
  const socket = ws = new WebSocket(endpoint(cfg.serverUrl, '/teams-sound'));
  socket.binaryType = 'arraybuffer';
  socket.onopen = () => socket.send(JSON.stringify({ type: 'hello', token: cfg.token, client: CLIENT, format: FORMAT }));
  socket.onmessage = (e) => {
    if (typeof e.data !== 'string') return;
    let msg;
    try { msg = JSON.parse(e.data); } catch { return; }
    if (msg.type === 'ready') { ready = true; retry = 0; report('sending'); }
    else if (msg.type === 'error') report('connecting', msg.message);
  };
  socket.onclose = (e) => {
    if (ws !== socket) return;
    ready = false;
    ws = null;
    if (!capture) return;
    const rejected = e.code === CLOSE_UNAUTHORIZED;
    report('connecting', rejected ? 'The server rejected the access token.' : `Connection to the server closed (code ${e.code}); reconnecting.`);
    retryTimer = setTimeout(connect, rejected ? 60000 : Math.min(30000, 1000 * 2 ** retry++));
  };
}

function disconnect() {
  clearTimeout(retryTimer);
  ready = false;
  if (ws) { const old = ws; ws = null; try { old.close(1000); } catch { /* closing */ } }
}

chrome.runtime.onMessage.addListener((msg) => {
  if (msg?.target !== 'offscreen') return;
  if (msg.type === 'station-config') {
    stationCfg = { serverUrl: msg.serverUrl, token: msg.token, enabled: !!msg.enabled };
    station.ensure();
  } else if (msg.type === 'station-send') {
    station.send(msg.msg);
  } else if (msg.type === 'tab-sound-start') {
    cfg = { serverUrl: msg.serverUrl, token: msg.token };
    start(msg.streamId, msg.tabId);
  } else if (msg.type === 'tab-sound-config') {
    const changed = msg.serverUrl !== cfg.serverUrl || msg.token !== cfg.token;
    cfg = { serverUrl: msg.serverUrl, token: msg.token };
    if (changed && capture) { retry = 0; connect(); }
  } else if (msg.type === 'tab-sound-stop') {
    stopCapture();
    report('stopped', 'Stopped from the side panel: the Teams computer plays its own sound again.');
  } else if (msg.type === 'room-passthrough') {
    cfg = { serverUrl: msg.serverUrl, token: msg.token };
    roomPassthroughOn = !!msg.on;
    updateTabPlayback();
    if (roomPassthroughOn) startRoomMic(); else stopRoomMic();
  }
});

// ---- Room mic: a second, independent capture of the physical microphone, only while room
// passthrough is on. Not what Teams sends into the call (page-audio.js's relayMedia already gives
// Teams the real device directly then) - this one is purely so the operator can listen to the room.
let roomMicCapture = null; // { stream, reader }
let roomMicWs = null;
let roomMicReady = false;
let roomMicRetry = 0;
let roomMicRetryTimer = null;
let roomMicLastState = '';

function roomMicReport(state, reason = '') {
  if (state === roomMicLastState && !reason) return;
  roomMicLastState = state;
  chrome.runtime.sendMessage({ type: 'room-mic-status', state, reason }).catch(() => {});
}

async function startRoomMic() {
  if (roomMicCapture) return;
  let stream;
  try {
    stream = await navigator.mediaDevices.getUserMedia({ audio: true, video: false });
  } catch (err) {
    roomMicReport('stopped', `Could not open the room microphone: ${err.name}: ${err.message}`);
    return;
  }
  const track = stream.getAudioTracks()[0];
  roomMicCapture = { stream, reader: new MediaStreamTrackProcessor({ track }).readable.getReader() };
  track.addEventListener('ended', () => {
    stopRoomMic();
    roomMicReport('stopped', 'The room microphone stopped (device removed, or permission revoked).');
  }, { once: true });
  readRoomMic(roomMicCapture);
  connectRoomMic();
}

function stopRoomMic() {
  if (!roomMicCapture) return;
  const c = roomMicCapture;
  roomMicCapture = null;
  c.reader.cancel().catch(() => {});
  c.stream.getTracks().forEach(t => t.stop());
  disconnectRoomMic();
}

async function readRoomMic(c) {
  const send = framer((frame) => {
    if (roomMicReady && roomMicWs?.readyState === WebSocket.OPEN && roomMicWs.bufferedAmount < MAX_BUFFERED) roomMicWs.send(frame);
  });
  let rate = 0;
  let resample = null;
  let filters = [];
  for (;;) {
    let chunk;
    try { chunk = await c.reader.read(); } catch { break; }
    if (chunk.done) break;
    const data = chunk.value;
    try {
      if (data.sampleRate !== rate) {
        rate = data.sampleRate;
        resample = resampler(rate);
        filters = [lowpass(rate, 7000), lowpass(rate, 7000)];
      }
      const n = data.numberOfFrames;
      const mono = new Float32Array(n);
      const plane = new Float32Array(n);
      for (let ch = 0; ch < data.numberOfChannels; ch++) {
        data.copyTo(plane, { planeIndex: ch, format: 'f32-planar' });
        for (let i = 0; i < n; i++) mono[i] += plane[i] / data.numberOfChannels;
      }
      for (const f of filters) f(mono);
      send(resample(mono));
    } finally {
      data.close();
    }
  }
}

function connectRoomMic() {
  disconnectRoomMic();
  if (!roomMicCapture) return;
  const problem = checkServerUrl(cfg.serverUrl) || (!cfg.token && 'No access token is set.');
  if (problem) { roomMicReport('connecting', problem); return; }
  roomMicReport('connecting');
  const socket = roomMicWs = new WebSocket(endpoint(cfg.serverUrl, '/room-mic'));
  socket.binaryType = 'arraybuffer';
  socket.onopen = () => socket.send(JSON.stringify({ type: 'hello', token: cfg.token, client: CLIENT, format: FORMAT }));
  socket.onmessage = (e) => {
    if (typeof e.data !== 'string') return;
    let msg;
    try { msg = JSON.parse(e.data); } catch { return; }
    if (msg.type === 'ready') { roomMicReady = true; roomMicRetry = 0; roomMicReport('sending'); }
    else if (msg.type === 'error') roomMicReport('connecting', msg.message);
  };
  socket.onclose = (e) => {
    if (roomMicWs !== socket) return;
    roomMicReady = false;
    roomMicWs = null;
    if (!roomMicCapture) return;
    const rejected = e.code === CLOSE_UNAUTHORIZED;
    roomMicReport('connecting', rejected ? 'The server rejected the access token.' : `Connection to the server closed (code ${e.code}); reconnecting.`);
    roomMicRetryTimer = setTimeout(connectRoomMic, rejected ? 60000 : Math.min(30000, 1000 * 2 ** roomMicRetry++));
  };
}

function disconnectRoomMic() {
  clearTimeout(roomMicRetryTimer);
  roomMicReady = false;
  if (roomMicWs) { const old = roomMicWs; roomMicWs = null; try { old.close(1000); } catch { /* closing */ } }
}

// ---- Sound conversion (as page-audio.js did for call audio) ---------------------------------------

/** Second-order low-pass filter (RBJ biquad), applied in place, keeping state between calls. */
function lowpass(fs, f0) {
  const w = 2 * Math.PI * f0 / fs;
  const alpha = Math.sin(w) / (2 * Math.SQRT1_2);
  const cos = Math.cos(w);
  const a0 = 1 + alpha;
  const b0 = (1 - cos) / 2 / a0, b1 = (1 - cos) / a0, b2 = b0, a1 = -2 * cos / a0, a2 = (1 - alpha) / a0;
  let x1 = 0, x2 = 0, y1 = 0, y2 = 0;
  return (x) => {
    for (let i = 0; i < x.length; i++) {
      const y = b0 * x[i] + b1 * x1 + b2 * x2 - a1 * y1 - a2 * y2;
      x2 = x1; x1 = x[i]; y2 = y1; y1 = y;
      x[i] = y;
    }
  };
}

/** Float32 at `fromRate` -> Float32 at 16 kHz (linear interpolation; input is already low-passed). */
function resampler(fromRate) {
  const step = fromRate / RATE;
  let pos = 0;
  let last = 0;
  return (input) => {
    const out = [];
    while (pos < input.length - 1) {
      const i = Math.floor(pos);
      const a = i < 0 ? last : input[i];
      out.push(a + (input[i + 1] - a) * (pos - i));
      pos += step;
    }
    pos -= input.length;
    last = input[input.length - 1];
    return out;
  };
}

/** Collects 16 kHz float samples into 20 ms Int16 frames. */
function framer(emit) {
  let frame = new Int16Array(FRAME);
  let filled = 0;
  return (samples) => {
    for (const v of samples) {
      const s = Math.max(-1, Math.min(1, v));
      frame[filled++] = s < 0 ? s * 0x8000 : s * 0x7fff;
      if (filled === FRAME) { emit(frame.buffer); frame = new Int16Array(FRAME); filled = 0; }
    }
  };
}
