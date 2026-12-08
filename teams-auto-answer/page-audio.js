// Runs in the Teams page's own JavaScript world ("world": "MAIN") at document_start, so it can
// see the RTCPeerConnections Teams creates. Until content.js says a call was answered it only
// records which connections exist. Once a call's audio is flowing it swaps the microphone track
// Teams sends for a track that plays the server's audio (the operator's voice), on every connection
// of the call, including ones Teams adds mid-call. When the call or the bridge ends, Teams' own
// microphone track is put back.
// The caller isn't read here: everything the Teams tab plays, the caller included, goes to the apps
// through the tab capture (offscreen.js), wherever in the page Teams plays it. Only the call's incoming
// audio packets are counted (call-gone detection, stall notes), and one incoming track clocks the
// outgoing audio (see createClock).
// Camera control (independent of the above, can start/stop at any point in the call): Teams' camera
// request gets a relay video track (see relayVideo) that carries black frames, or the operator app's
// camera once 'video-offer' has set up a WebRTC connection to the app — see startVideo(). Teams' own
// self-view and its video sender both play that relay track.
(() => {
  if (window.__tcaPageAudio || !window.RTCPeerConnection) return;
  window.__tcaPageAudio = true;

  const RATE = 16000;            // wire format: PCM16 mono 16 kHz
  const FRAME = 320;             // 20 ms at 16 kHz
  const FRAME_S = FRAME / RATE;
  const ARM_TIMEOUT_MS = 30000;  // after "answer", wait this long for call audio to appear
  const PREFER_NEW_MS = 3000;     // after "answer", prefer a connection that wasn't already up this long
  const RECENT_MS = 2000;         // a connection that came up this shortly before "answer" counts as new
  const START_BUFFER_S = 0.25;   // playout jitter buffer for server audio (over two WAN hops, 80 ms was too thin and caused cutouts)
  const CATCHUP_S = 0.6;         // more server audio waiting than this (after a hiccup or reconnect): leave out pauses to catch up
  const MAX_BACKLOG_S = 20;      // only beyond this much waiting is audio with speech in it dropped
  const QUIET_RMS = 0.004;       // a 20 ms frame quieter than this is a pause

  // This page's own functions, before anything is patched. They work on objects from any frame.
  const NativePC = window.RTCPeerConnection;
  const nativeReplaceTrack = RTCRtpSender.prototype.replaceTrack;
  const nativeTrackGetter = Object.getOwnPropertyDescriptor(RTCRtpSender.prototype, 'track').get;
  const nativeSenderStats = RTCRtpSender.prototype.getStats;
  const frameWindow = Object.getOwnPropertyDescriptor(HTMLIFrameElement.prototype, 'contentWindow').get;
  const pcs = new Set();
  const connectedAt = new WeakMap(); // pc -> when it first reached "connected"
  const pcNumber = new WeakMap();    // pc -> #n in the server log, for as long as the page is open
  const madeIn = new WeakMap();      // pc -> where Teams created it ("the page", "a helper frame (about:blank)")
  let pcCount = 0;
  let port = null;     // MessagePort to content.js
  let options = {};    // { iceServers } for camera control, from the server
  let armed = null;    // { callId, timer, poll }
  let bridge = null;
  // Room passthrough: Teams uses this computer's own microphone and speaker; see onCommand below and
  // the "Room passthrough" switch in the side panel. Read fresh by relayMedia() (so it's exactly what
  // the mic/camera request actually got) and by sync()/createBridge() (so a call started before a
  // mid-call flip keeps behaving the way it started: flipping the switch takes effect on the next call).
  let passthroughOn = false;

  const post = (msg, transfer) => port?.postMessage(msg, transfer || []);

  // ---- Track Teams' peer connections -------------------------------------------------------
  // In this page, and in every same-origin frame that this script doesn't run in itself (about:blank,
  // srcdoc and blob: frames, which content scripts skip): Teams can create a call's connection with
  // such a frame's RTCPeerConnection, which a patch on this page's alone never sees.

  function trackConnection(pc, where) {
    pcs.add(pc);
    pcNumber.set(pc, ++pcCount);
    madeIn.set(pc, where);
    pc.addEventListener('track', () => { if (armed) tryStart(); else bridge?.sync(); });
    pc.addEventListener('connectionstatechange', () => {
      if (pc.connectionState === 'connected' && !connectedAt.has(pc)) connectedAt.set(pc, Date.now());
      if (armed) tryStart(); else bridge?.sync();
    });
    // A connection Teams adds mid-call (moving the call to another media server) gets the bridge's
    // audio as soon as Teams gives it a microphone, not up to a second later.
    pc.addEventListener('negotiationneeded', () => bridge?.sync());
    pc.addEventListener('signalingstatechange', () => bridge?.sync());
  }

  /** Patches one window (this page or a helper frame): its connections, microphone/camera requests,
   * and senders all go through the bridge, and so do the frames it opens. */
  function instrument(win, where) {
    // A Proxy (not a wrapper function) so `class X extends RTCPeerConnection` still gets X's prototype.
    const PeerConnection = new Proxy(win.RTCPeerConnection, {
      construct(target, args, newTarget) {
        const pc = Reflect.construct(target, args, newTarget);
        trackConnection(pc, where);
        return pc;
      },
    });
    win.RTCPeerConnection = PeerConnection;
    if (win.webkitRTCPeerConnection) win.webkitRTCPeerConnection = PeerConnection;

    // On the prototype, so Teams' requests (and anything that wraps getUserMedia) get the relay's
    // tracks; see relayMedia() below.
    const getUserMedia = win.MediaDevices.prototype.getUserMedia;
    win.MediaDevices.prototype.getUserMedia = function (constraints = {}) {
      return relayMedia(win, constraints, (override) => getUserMedia.call(this, override || constraints));
    };

    // On a computer with no camera (or no microphone), Teams greys out its Camera (Mic) button and
    // never asks for one: the app's camera could then neither show in Teams' self-view nor be turned
    // on in Teams. So Teams is shown a "Safe Job camera" (and microphone) whenever there's no real one;
    // asking for it gets the relay's track, like any other request (relayMedia).
    const enumerateDevices = win.MediaDevices.prototype.enumerateDevices;
    win.MediaDevices.prototype.enumerateDevices = function () {
      return enumerateDevices.call(this).then((devices) => {
        const missing = ['audioinput', 'videoinput'].filter(kind => !devices.some(d => d.kind === kind));
        return missing.length ? [...devices, ...missing.map(relayDevice)] : devices;
      });
    };

    // While a sender carries server audio, Teams' own replaceTrack calls (mute, device switch) only
    // update the track we restore later, so they can't cut the server off mid-call.
    const replaceTrack = win.RTCRtpSender.prototype.replaceTrack;
    win.RTCRtpSender.prototype.replaceTrack = function (track) {
      if (!bridge?.owns(this)) return replaceTrack.call(this, track);
      bridge.setOriginal(this, track);
      return win.Promise.resolve();
    };

    // Teams checks sender.track before unmuting; finding our bridge track there instead of its own
    // mic, it refuses ("Teams couldn't unmute"). So while bridged, Teams sees its own track. The
    // bridge track still goes out, because it was set with the native replaceTrack.
    const trackGetter = Object.getOwnPropertyDescriptor(win.RTCRtpSender.prototype, 'track').get;
    Object.defineProperty(win.RTCRtpSender.prototype, 'track', {
      configurable: true,
      enumerable: true,
      get() { return bridge?.owns(this) ? bridge.originalOf(this) : trackGetter.call(this); },
    });

    watchFrames(win);
  }

  const seenFrames = new WeakSet();    // <iframe>s already given a load listener
  const helperWindows = new WeakSet(); // frames' windows patched from here (see hookFrame)

  /** A same-origin frame this script doesn't run in gets the same patches, before Teams can use it. */
  function hookFrame(el) {
    if (!seenFrames.has(el)) {
      seenFrames.add(el);
      el.addEventListener('load', () => hookFrame(el)); // navigating (to a blob:, say) makes a new window
    }
    // A frame that shows a real page gets its own copy of this script (all_frames).
    if (/^https?:/i.test(el.src) && !el.hasAttribute('srcdoc')) return;
    try {
      const win = frameWindow.call(el);
      if (!win || win.__tcaPageAudio || /^https?:/i.test(win.location.href)) return;
      win.__tcaPageAudio = true;
      helperWindows.add(win);
      const { protocol, href } = win.location;
      instrument(win, `a helper frame (${protocol === 'about:' ? href : protocol.slice(0, -1)})`);
    } catch { /* another site's frame: out of reach, and Teams can't reach into it either */ }
  }

  /** Hooks every frame `win`'s page opens: when it's inserted (Teams can use a frame's window right
   * after), when its window is asked for, and, for frames made from HTML text, when it appears. */
  function watchFrames(win) {
    const scan = (node) => {
      if (!node?.isConnected) return;
      if (node.nodeName === 'IFRAME') hookFrame(node);
      else if (node.nodeType === 1 && node.firstElementChild) for (const el of node.getElementsByTagName('iframe')) hookFrame(el);
    };
    const wrap = (proto, name) => {
      const native = proto[name];
      proto[name] = function (...args) {
        const result = native.apply(this, args);
        args.forEach(scan);
        return result;
      };
    };
    for (const name of ['appendChild', 'insertBefore', 'replaceChild']) wrap(win.Node.prototype, name);
    for (const name of ['append', 'prepend', 'before', 'after', 'replaceWith', 'insertAdjacentElement']) wrap(win.Element.prototype, name);
    for (const prop of ['contentWindow', 'contentDocument']) {
      const native = Object.getOwnPropertyDescriptor(win.HTMLIFrameElement.prototype, prop).get;
      Object.defineProperty(win.HTMLIFrameElement.prototype, prop, {
        configurable: true,
        enumerable: true,
        get() { hookFrame(this); return native.call(this); },
      });
    }
    new win.MutationObserver((records) => {
      for (const r of records) r.addedNodes.forEach(scan);
    }).observe(win.document, { childList: true, subtree: true });
  }

  // ---- Teams' media comes from the relay, not from this computer's devices --------------------
  // This computer's camera and microphones aren't used: what goes out is the server's audio and the
  // Call Bridge app's camera. The extension answers Teams' camera/microphone requests itself:
  //  - Audio: a near-silent Web Audio track, so Teams sets up sending audio at once. The bridge
  //    then puts the server's audio on Teams' audio sender in its place (original logic), so the
  //    server's audio goes out unprocessed, past Teams' own microphone processing. The extension
  //    adds no processing of its own.
  //  - Video: the relay video track (below): black frames, or the Call Bridge app's camera while it's
  //    sent. Teams' self-view plays the track it was given, so it shows the app's camera wherever and
  //    however Teams draws it, and Teams' own video sender sends the same picture.
  // Teams always gets an answer at once, so it always sets up sending audio and video.

  /** A device for enumerateDevices() where the computer has none of that kind (see instrument). Shaped
   * like an InputDeviceInfo, labelled so Teams lists it by name. */
  function relayDevice(kind) {
    const label = kind === 'videoinput' ? 'Safe Job camera' : 'Safe Job microphone';
    const info = { deviceId: `safe-job-${kind}`, groupId: 'safe-job', kind, label };
    return {
      ...info,
      toJSON: () => ({ ...info }),
      getCapabilities: () => (kind === 'videoinput'
        ? { deviceId: info.deviceId, groupId: info.groupId, width: { min: 1, max: 1280 }, height: { min: 1, max: 720 }, frameRate: { min: 1, max: 30 }, facingMode: ['user'], resizeMode: ['none'] }
        : { deviceId: info.deviceId, groupId: info.groupId, channelCount: { min: 1, max: 1 }, sampleRate: { min: 48000, max: 48000 }, echoCancellation: [false], noiseSuppression: [false], autoGainControl: [false] }),
    };
  }

  // ---- Relay video: Teams' camera is the operator app's camera ------------------------------------
  // One generator; every camera request from Teams gets a clone of it. It writes black frames while no
  // camera comes from the app, and the app camera's own frames while it does (feedRelayVideo).
  const VIDEO_FPS = 15;
  const relayClones = new Set(); // the clones handed to Teams, to find its self-view (see bridge's selfView)
  let relay = null; // { generator, writer, black, feeding, timer, timestamp }

  function relayVideo() {
    if (relay && relay.generator.readyState === 'live') return relay;
    if (!window.MediaStreamTrackGenerator || !window.VideoFrame) throw new Error('This browser cannot make a video track here.');
    const generator = new MediaStreamTrackGenerator({ kind: 'video' });
    const black = new OffscreenCanvas(640, 360);
    const g = black.getContext('2d');
    g.fillStyle = '#000';
    g.fillRect(0, 0, black.width, black.height);
    const r = relay = { generator, writer: generator.writable.getWriter(), black, feeding: null, timer: null, timestamp: 0 };
    // A track only carries the frames written to it: keep writing black until the app's camera takes over.
    r.timer = setInterval(() => {
      if (r.feeding) return;
      if (generator.readyState === 'ended') { clearInterval(r.timer); return; }
      writeRelayFrame(r, new VideoFrame(black, { timestamp: r.timestamp += 1e6 / VIDEO_FPS }));
    }, 1000 / VIDEO_FPS);
    return r;
  }

  /** Writes one frame into the relay track, or drops it while the track is busy (never queues video). */
  function writeRelayFrame(r, frame) {
    if (r.writer.desiredSize !== null && r.writer.desiredSize <= 0) { frame.close(); return; }
    r.writer.write(frame).catch(() => frame.close());
  }

  function relayVideoTrack() {
    const track = relayVideo().generator.clone();
    relayClones.add(track);
    track.addEventListener('ended', () => relayClones.delete(track), { once: true });
    return track;
  }

  /** From now on the relay track carries `track`'s frames (the app's camera); null goes back to black. */
  function feedRelayVideo(track) {
    const r = relayVideo();
    r.feeding?.reader.cancel().catch(() => {});
    r.feeding = null;
    if (!track) return;
    const feed = r.feeding = { reader: new MediaStreamTrackProcessor({ track }).readable.getReader() };
    (async () => {
      for (;;) {
        let chunk;
        try { chunk = await feed.reader.read(); } catch { break; }
        if (chunk.done) break;
        if (r.feeding !== feed) { chunk.value.close(); break; }
        writeRelayFrame(r, chunk.value);
      }
      if (r.feeding === feed) r.feeding = null; // the app's camera ended: black again
    })();
  }

  let hub = null; // { ctx, input, dest } once Teams first asks for a microphone

  /** The relay hub: server audio in (input), one audio track out (dest), at 48 kHz. */
  function relayHub() {
    if (hub && hub.ctx.state !== 'closed') return hub;
    const ctx = new AudioContext({ sampleRate: 48000 });
    const input = new GainNode(ctx);
    const dest = ctx.createMediaStreamDestination();
    input.connect(dest);
    // Inaudible dither (about -90 dBFS) between calls, so the track is never digital zeros, which
    // Teams (and noise removers) read as a dead microphone.
    const noise = ctx.createBuffer(1, ctx.sampleRate, ctx.sampleRate);
    const d = noise.getChannelData(0);
    for (let i = 0; i < d.length; i++) d[i] = (Math.random() - 0.5) * 6e-5;
    const dither = new AudioBufferSourceNode(ctx, { buffer: noise, loop: true });
    dither.connect(dest);
    dither.start();
    const resume = () => ctx.resume().catch(() => {});
    resume();
    // Chrome keeps an AudioContext suspended until the page has been interacted with.
    for (const ev of ['pointerdown', 'keydown']) addEventListener(ev, resume, { capture: true });
    hub = { ctx, input, dest };
    return hub;
  }

  function relayAudioTrack() {
    return relayHub().dest.stream.getAudioTracks()[0].clone();
  }

  /** Teams' microphone/camera request, answered with the relay's tracks, as a stream of the asking frame.
   * Room passthrough (audio only): Teams gets this computer's real microphone, same as without the
   * extension; the call's camera (if any) is still the operator's relay track. */
  function relayMedia(win, constraints, native) {
    const { audio, video } = constraints || {};
    if (!audio && !video) return native(); // let Chrome report the error
    if (audio && passthroughOn) {
      if (!video) return native(constraints);
      return native({ ...constraints, video: false }).then((real) => {
        real.addTrack(relayVideoTrack());
        return real;
      });
    }
    try {
      const tracks = [];
      if (audio) tracks.push(relayAudioTrack());
      if (video) tracks.push(relayVideoTrack());
      return win.Promise.resolve(new win.MediaStream(tracks));
    } catch (err) {
      return win.Promise.reject(err);
    }
  }

  instrument(window, 'the page');

  const isOpen = (pc) => pc.signalingState !== 'closed' && !['closed', 'failed'].includes(pc.connectionState);
  const isConnected = (pc) => pc.connectionState === 'connected' || ['connected', 'completed'].includes(pc.iceConnectionState);
  const remoteAudio = (pc) => pc.getReceivers().map(r => r.track).filter(t => t?.kind === 'audio' && t.readyState === 'live');
  // Includes a transceiver negotiated "recvonly" (Teams does this when the computer's microphone
  // is muted or missing, which is also why Teams' own Mute button is disabled then). inject() below
  // flips it to sendrecv so the bridge's track actually goes out instead of being silently dropped.
  const audioSenders = (pc) => pc.getTransceivers()
    .filter(t => t.receiver.track?.kind === 'audio' || t.sender.track?.kind === 'audio')
    .map(t => t);
  /** How each audio channel of `pc` was last negotiated (sendrecv, sendonly, ...; null before that). */
  const audioDirections = (pc) => audioSenders(pc).map(t => t.currentDirection);
  /** The call's video transceiver, if Teams already negotiated one (e.g. video was on, or it's a meeting). */
  const videoTransceiver = (pc) => pc.getTransceivers()
    .find(t => t.receiver.track?.kind === 'video' || t.sender.track?.kind === 'video');

  function callPeers() {
    for (const pc of pcs) if (!isOpen(pc)) pcs.delete(pc);
    return [...pcs].filter(pc => isConnected(pc) && remoteAudio(pc).length);
  }

  /** While bridged: every open connection with audio, including ones Teams is still setting up. */
  function audioPeers() {
    for (const pc of pcs) if (!isOpen(pc)) pcs.delete(pc);
    return [...pcs].filter(pc => audioSenders(pc).length);
  }

  // ---- Arming: content.js tells us a call was just answered ---------------------------------

  function arm(callId) {
    disarm();
    armed = {
      callId,
      at: Date.now(),
      // Connections already live before the answer (another call or meeting still open) are only
      // used if no new one shows up; Teams may also connect the call while it is still ringing.
      preexisting: new Set(callPeers().filter(pc => Date.now() - (connectedAt.get(pc) ?? 0) > RECENT_MS)),
      timer: setTimeout(disarm, ARM_TIMEOUT_MS), // no call audio appeared: this frame doesn't hold the call
      poll: setInterval(tryStart, 500),
    };
    tryStart();
  }

  function disarm() {
    if (!armed) return;
    clearTimeout(armed.timer);
    clearInterval(armed.poll);
    armed = null;
  }

  async function tryStart() {
    if (!armed || armed.starting) return;
    const peers = callPeers();
    const fresh = peers.filter(pc => !armed.preexisting.has(pc));
    if (!fresh.length && (!peers.length || Date.now() - armed.at < PREFER_NEW_MS)) return;
    armed.starting = true;
    const { callId, preexisting } = armed;
    disarm();
    bridge?.stop('A new call was answered.');
    try {
      bridge = createBridge(callId, fresh.length ? preexisting : new Set());
      bridge.sync();
      post({ type: 'started', callId });
    } catch {
      bridge = null; // this browser can't process call audio (needs Chrome or Edge 94+)
    }
  }

  // ---- The bridge: one answered call ------------------------------------------------------

  const VOICE_REPORT_MS = 1000; // how often the "Your voice" indicator is updated (reportVoice)
  // No incoming audio packets for this long, call still on: note it in the server log. Not sooner:
  // Teams (consumer at least) sends no packets at all while the caller is silent.
  const STALL_NOTE_S = 10;

  /** Incoming audio packets and decoded samples so far, per connection of `list` (getStats). */
  async function inboundAudio(list) {
    const counts = new Map();
    await Promise.all(list.map(async (pc) => {
      try {
        let packets = 0;
        let samples = 0;
        const ssrcs = [];
        (await pc.getStats()).forEach((s) => {
          if (s.type !== 'inbound-rtp' || s.kind !== 'audio') return;
          packets += s.packetsReceived || 0;
          samples += s.totalSamplesReceived || 0;
          ssrcs.push(s.ssrc);
        });
        counts.set(pc, { packets, samples, ssrcs });
      } catch { /* closed */ }
    }));
    return counts;
  }

  /** For a stall note: the audio the far end last agreed to send on `pc` (direction, stream ids). */
  function farEndAudio(pc) {
    const sdp = pc.currentRemoteDescription?.sdp;
    if (!sdp) return 'nothing agreed yet';
    return sdp.split(/\r?\n(?=m=)/).filter(m => m.startsWith('m=audio')).map((m) => {
      if (m.split(' ')[1] === '0') return 'rejected';
      const dir = m.match(/^a=(sendrecv|sendonly|recvonly|inactive)\b/m)?.[1] || 'sendrecv';
      const ssrcs = [...new Set([...m.matchAll(/^a=ssrc:(\d+)/gm)].map(x => x[1]))];
      return `${dir}${ssrcs.length ? ` ssrc ${ssrcs.join('/')}` : ''}`;
    }).join(', ') || 'no audio';
  }

  /** For a stall note: this page's frames, and whether connections made in them can be seen. */
  function describeFrames() {
    const list = [...document.querySelectorAll('iframe')].map((el) => {
      let place;
      try {
        const url = new URL(el.src);
        place = url.protocol === 'about:' ? el.src : url.host || url.protocol.slice(0, -1);
      } catch {
        place = el.hasAttribute('srcdoc') ? 'srcdoc' : 'about:blank'; // no src
      }
      let reach;
      try {
        const win = frameWindow.call(el);
        reach = !win ? 'not loaded' : helperWindows.has(win) ? 'watched from here' : win.__tcaPageAudio ? 'own copy' : 'not watched';
      } catch {
        reach = 'other site, out of reach';
      }
      return `${place} ${reach}`;
    });
    return list.length ? `${list.length} (${list.slice(0, 8).join('; ')}${list.length > 8 ? '; ...' : ''})` : 'none';
  }

  /**
   * Ticks the outgoing audio from one of the call's incoming audio tracks. Chrome delivers a remote
   * track's audio every 10-20 ms whether or not the tab is in front, unlike timers, which it slows to
   * once a second in a background tab (the Teams tab while someone works in Outlook, say). Only the
   * pacing is used, not the audio. A muted player keeps Chrome decoding the track even when Teams
   * stops playing it. `offer` is called with every incoming track: the clock moves to another one only
   * when its own track has ended or stopped delivering.
   */
  const CLOCK_STALE_MS = 500;
  function createClock(tick) {
    let current = null; // { track, reader, el, lastAt }

    function drop() {
      if (!current) return;
      current.reader.cancel().catch(() => {});
      current.el.srcObject = null;
      current = null;
    }

    function offer(track) {
      if (track.readyState !== 'live' || current?.track === track) return;
      if (current && current.track.readyState === 'live' && performance.now() - current.lastAt < CLOCK_STALE_MS) return;
      drop();
      const el = new Audio();
      el.muted = true;
      el.srcObject = new MediaStream([track]);
      el.play().catch(() => {});
      const c = current = { track, el, lastAt: performance.now(), reader: new MediaStreamTrackProcessor({ track }).readable.getReader() };
      (async () => {
        for (;;) {
          let chunk;
          try { chunk = await c.reader.read(); } catch { break; }
          if (chunk.done) break;
          chunk.value.close();
          c.lastAt = performance.now();
          tick();
        }
      })();
    }

    return { offer, close: drop };
  }

  function createBridge(callId, ignore) {
    const engine = trackEngine();
    const clock = createClock(() => engine.tick());
    const injected = new Map(); // sender -> original track
    const peers = new Set();
    const receiving = new Map(); // pc -> whether its audio was last negotiated to come in (see noteReceiving)
    const startedAt = Date.now();
    const watch = setInterval(checkEnded, 1000);
    const voiceTimer = setInterval(reportVoice, VOICE_REPORT_MS);
    let lastPacketsSent = null;
    const lastPacketsIn = new Map(); // pc -> incoming audio packets at the last report
    let silentFor = 0; // seconds in a row without incoming audio packets
    let held = false;  // the app holds its audio (its Send audio switch): shown, not enforced, here

    /**
     * Once a second, for the extension's "Your voice" indicator: how much of the app's voice arrived,
     * how much went into the call's outgoing track (not while muted) and how loud, whether that track
     * is on the call's audio sender, how many audio packets that sender actually sent to the caller, and
     * how many audio packets came in from the caller (inPackets, for content.js's call-gone check).
     */
    async function reportVoice() {
      const s = engine.takeStats();
      const senders = [...injected.keys()].filter(snd => nativeTrackGetter.call(snd) === engine.outTrack);
      let packets = 0;
      await Promise.all(senders.map(async (snd) => {
        try {
          (await nativeSenderStats.call(snd)).forEach((r) => { if (r.type === 'outbound-rtp') packets += r.packetsSent || 0; });
        } catch { /* the call is closing */ }
      }));
      const packetsPerS = lastPacketsSent === null || !senders.length ? null : packets - lastPacketsSent;
      lastPacketsSent = senders.length ? packets : null;
      const inbound = await inboundAudio([...peers]);
      let inPackets = 0;
      for (const [pc, { packets: n }] of inbound) {
        if (lastPacketsIn.has(pc)) inPackets += Math.max(0, n - lastPacketsIn.get(pc));
      }
      const firstReport = !lastPacketsIn.size;
      lastPacketsIn.clear();
      for (const [pc, { packets: n }] of inbound) lastPacketsIn.set(pc, n);
      if (stopped) return;
      if (!firstReport) noteStall(inPackets, inbound);
      post({
        type: 'voice', callId, received: s.received, sent: s.sent, muted: engine.muted, held, onCall: senders.length > 0,
        packets: packetsPerS, levelDb: s.peak > 0 ? Math.round(20 * Math.log10(s.peak)) : null,
        inPackets: firstReport ? null : inPackets,
      });
    }

    /**
     * The call goes on but no audio packets come in from the caller: write down, for the server's log,
     * what the call's connections look like at that moment, and when packets come back. (The caller's
     * audio itself reaches the apps through the tab capture, which doesn't depend on these connections.)
     */
    function noteStall(inPackets, inbound) {
      if (inPackets > 0) {
        if (silentFor >= STALL_NOTE_S) post({ type: 'note', message: `Audio packets from the caller came back after ${silentFor} s.` });
        silentFor = 0;
        return;
      }
      if (++silentFor !== STALL_NOTE_S) return;
      const connections = [...pcs].map((pc) => {
        const role = peers.has(pc) ? 'bridged' : ignore.has(pc) ? 'other call' : 'not bridged';
        const dirs = audioDirections(pc).map(d => d || 'not negotiated').join(', ') || 'none';
        const tracks = pc.getReceivers().map(r => r.track).filter(t => t?.kind === 'audio')
          .map(t => `${t.readyState}${t.muted ? ' muted' : ''}${t.enabled ? '' : ' disabled'}`).join(', ') || 'none';
        const stats = inbound.get(pc);
        return `#${pcNumber.get(pc)} ${role} ${pc.connectionState}/${pc.iceConnectionState} in ${madeIn.get(pc)}, `
          + `audio ${dirs}, far end's audio ${farEndAudio(pc)}, audio tracks [${tracks}], `
          + `${stats ? `${stats.packets} packets in so far, receiving ssrc ${stats.ssrcs.join('/') || 'none'}` : 'no stats'}`;
      });
      const teamsPlayers = [...document.querySelectorAll('audio, video')]
        .filter(el => el.srcObject?.getAudioTracks?.().length)
        .map(el => `${el.paused ? 'paused' : 'playing'} vol ${el.volume}${el.muted ? ' muted' : ''}`);
      post({
        type: 'note',
        message: `No audio packets from the caller for ${STALL_NOTE_S} s, call still on. Page ${document.visibilityState}`
          + `${document.hasFocus() ? ' focused' : ''}. Connections: ${connections.join('; ') || 'none'}. `
          + `Teams players: ${teamsPlayers.join(', ') || 'none'}. Frames: ${describeFrames()}.`,
      });
    }

    /** Swaps `transceiver`'s outgoing track for `outTrack` (defaults to the audio engine's). Kind-agnostic:
     * also used for the operator's camera (see applyVideo below), which passes the relay video track.
     * `settled`: the connection is up, so its direction may be changed (not while Teams is negotiating it). */
    function inject(transceiver, outTrack = engine.outTrack, settled = true) {
      const sender = transceiver.sender;
      if (!injected.has(sender)) injected.set(sender, nativeTrackGetter.call(sender)); // Teams' own track, put back at the end
      // "recvonly" (no mic/camera on this computer, or video never negotiated) would have the sender
      // drop every packet; sendrecv lets the bridge's track actually reach the call.
      if (settled && transceiver.direction !== 'sendrecv' && transceiver.direction !== 'sendonly') {
        try { transceiver.direction = 'sendrecv'; } catch { /* transceiver stopped */ }
      }
      if (nativeTrackGetter.call(sender) === outTrack) return;
      nativeReplaceTrack.call(sender, outTrack).catch((err) => post({ type: 'note', message: `Could not replace the ${outTrack.kind}: ${err.message}` }));
    }

    // ---- Camera control: the operator's camera, received over a separate WebRTC connection to the
    // operator app (signaled through content.js/the server). Its frames go into the relay video track
    // (feedRelayVideo), which Teams already has as its camera: Teams' self-view shows it, and every
    // connection of the call sends it (also injected here, so a call that never negotiated video, or
    // whose sender carries something else, still sends it). Can start or stop at any point in the call.
    let vpc = null;              // RTCPeerConnection to the operator app, receiving its camera only
    let operatorVideoTrack = null;
    const videoTransceivers = new Map(); // sender -> { transceiver, originalDirection }, so stopVideo() reverts only these
    let reportedVideoActive = null; // last 'video-state' sent, so content.js can sync Teams' own camera button

    function reportVideoState() {
      const active = !!operatorVideoTrack;
      if (active === reportedVideoActive) return;
      reportedVideoActive = active;
      post({ type: 'video-state', active });
    }

    // ---- Self view: unmirrored, like the caller sees it -------------------------------------------
    // Teams mirrors its preview of "you"; while the operator's camera is sent, each <video> that plays
    // it is shown unmirrored, as the caller sees it, and given its style back afterwards. That's a video
    // playing the relay track itself (1:1 calls), or Teams' own processed copy of it (meetings, found
    // live 2026-12-05): any video that plays no track coming from the call, i.e. not other people.
    // Checked on a timer, since Teams re-renders it (layout or view changes).
    const selfViews = new Map(); // <video> -> { transform, priority }
    let selfViewTimer = null;

    function remoteTracks() {
      const tracks = new Set();
      for (const pc of pcs) {
        try { pc.getReceivers().forEach(r => r.track && tracks.add(r.track)); } catch { /* closed */ }
      }
      return tracks;
    }

    function unmirrorSelfViews() {
      if (!operatorVideoTrack) return;
      const remote = remoteTracks();
      for (const v of document.querySelectorAll('video')) {
        const tracks = v.srcObject?.getVideoTracks?.() || [];
        const local = tracks.length && tracks.every(t => !remote.has(t) && t !== operatorVideoTrack);
        if (!tracks.some(t => relayClones.has(t)) && !local) continue;
        if (!selfViews.has(v)) selfViews.set(v, { transform: v.style.getPropertyValue('transform'), priority: v.style.getPropertyPriority('transform') });
        if (v.style.getPropertyValue('transform') !== 'none') v.style.setProperty('transform', 'none', 'important');
      }
    }

    /** Once per camera start, for the server log: every video here, whose it is, and how it's mirrored
     * (on the video, or on the nearest element around it that's transformed). */
    function describeSelfViews() {
      if (!operatorVideoTrack) return;
      const remote = remoteTracks();
      const videos = [...document.querySelectorAll('video')].map((v) => {
        const tracks = v.srcObject?.getVideoTracks?.() || [];
        const whose = !tracks.length ? 'no video' : tracks.some(t => relayClones.has(t)) ? 'relay track'
          : tracks.some(t => remote.has(t)) ? 'other people' : 'local copy';
        let around = v.parentElement;
        for (let i = 0; around && i < 6 && getComputedStyle(around).transform === 'none'; i++) around = around.parentElement;
        const outer = around && getComputedStyle(around).transform !== 'none' ? `, ${around.tagName.toLowerCase()} around it ${getComputedStyle(around).transform}` : '';
        return `${whose}: ${getComputedStyle(v).transform}${selfViews.has(v) ? ' (unmirrored here)' : ''}${outer}`;
      });
      post({ type: 'note', message: `Camera: self-view check, ${videos.length} video(s): ${videos.join('; ') || 'none'}.` });
    }

    function restoreSelfViews() {
      clearInterval(selfViewTimer);
      selfViewTimer = null;
      for (const [v, { transform, priority }] of selfViews) {
        if (transform) v.style.setProperty('transform', transform, priority);
        else v.style.removeProperty('transform');
      }
      selfViews.clear();
    }

    function applyVideo() {
      if (!operatorVideoTrack) return;
      unmirrorSelfViews();
      if (!selfViewTimer) setTimeout(describeSelfViews, 5000); // once Teams has shown its camera
      selfViewTimer ??= setInterval(unmirrorSelfViews, 500);
      const out = relayVideo().generator;
      for (const pc of peers) {
        const t = videoTransceiver(pc) || pc.addTransceiver('video', { direction: 'sendrecv' });
        if (!videoTransceivers.has(t.sender)) videoTransceivers.set(t.sender, { transceiver: t, originalDirection: t.direction });
        inject(t, out);
      }
      reportVideoState();
    }

    async function startVideo(sdp) {
      if (vpc) stopVideo('Replaced by a new camera offer.');
      vpc = new NativePC({ iceServers: options.iceServers || [] });
      vpc.ontrack = (e) => {
        if (e.track.kind !== 'video') return;
        operatorVideoTrack = e.track;
        try {
          feedRelayVideo(e.track);
        } catch (err) {
          post({ type: 'note', message: `Could not show the camera in Teams: ${err.message}` });
        }
        applyVideo();
      };
      // RTCIceCandidate itself doesn't survive postMessage to content.js (isolated world); its plain
      // JSON shape does, and addIceCandidate() accepts that shape just as well.
      vpc.onicecandidate = (e) => post({ type: 'video-ice', candidate: e.candidate ? e.candidate.toJSON() : null });
      try {
        await vpc.setRemoteDescription({ type: 'offer', sdp });
        const answer = await vpc.createAnswer();
        await vpc.setLocalDescription(answer);
        post({ type: 'video-answer', sdp: vpc.localDescription.sdp });
      } catch (err) {
        post({ type: 'note', message: `Could not start the camera: ${err.message}` });
        stopVideo('Camera offer failed.');
      }
    }

    function videoIce(candidate) {
      if (candidate) vpc?.addIceCandidate(candidate).catch(() => {});
    }

    function stopVideo(reason) {
      vpc?.close();
      vpc = null;
      operatorVideoTrack = null;
      if (relay) feedRelayVideo(null); // black again
      restoreSelfViews();
      // A null track alone leaves the far end showing a frozen last frame (no "track ended" signal
      // reaches it): also put the transceiver's direction back so the m-line actually goes inactive.
      for (const [sender, { transceiver, originalDirection }] of videoTransceivers) {
        nativeReplaceTrack.call(sender, injected.get(sender) ?? null).catch(() => {});
        // Throws once Teams has stopped the transceiver (the call was left with the camera on).
        try { if (transceiver.direction !== originalDirection) transceiver.direction = originalDirection; } catch { /* stopped */ }
      }
      videoTransceivers.clear();
      reportVideoState();
      if (reason) post({ type: 'note', message: `Camera: ${reason}` });
    }

    /** Picks up the call's connections, including ones Teams adds mid-call (moving to another media
     * server, renegotiation): their microphone is replaced right away, and their incoming audio can
     * clock the outgoing. */
    function sync() {
      if (stopped) return;
      for (const pc of audioPeers()) {
        if (ignore.has(pc)) continue;
        if (!peers.has(pc) && peers.size) post({ type: 'note', message: `Teams added connection #${pcNumber.get(pc)} to the call, made in ${madeIn.get(pc)}.` });
        noteReceiving(pc);
        peers.add(pc);
        remoteAudio(pc).forEach(t => clock.offer(t));
        // Room passthrough: Teams' own microphone (already given to it by relayMedia) is left alone,
        // so it goes out untouched; the operator's audio plays locally instead (see playEngineLocally).
        if (!passthroughOn) audioSenders(pc).forEach(t => inject(t, engine.outTrack, isConnected(pc)));
      }
      if (passthroughOn) playEngineLocally();
      applyVideo(); // a newly-synced peer (or a late Teams video transceiver) also gets the camera
    }

    // ---- Room passthrough: the operator's audio played out loud here, instead of into the call -----
    let engineAudioEl = null;
    function playEngineLocally() {
      if (engineAudioEl) return;
      engineAudioEl = new Audio();
      engineAudioEl.srcObject = new MediaStream([engine.outTrack]);
      engineAudioEl.play().catch(() => {});
    }
    function stopEngineLocally() {
      if (!engineAudioEl) return;
      engineAudioEl.srcObject = null;
      engineAudioEl = null;
    }

    /** Writes down when Teams renegotiates a connection of the call to stop bringing in audio. */
    function noteReceiving(pc) {
      const dirs = audioDirections(pc);
      const now = dirs.some(d => d === 'sendrecv' || d === 'recvonly');
      if (receiving.get(pc) && !now) {
        const others = [...peers].filter(p => p !== pc && audioDirections(p).some(d => d === 'sendrecv' || d === 'recvonly'));
        post({
          type: 'note',
          message: `Teams stopped bringing the caller's audio in on connection #${pcNumber.get(pc)} (now ${dirs.join(', ') || 'none'}); `
            + `${others.length ? `still coming in on ${others.map(p => `#${pcNumber.get(p)}`).join(', ')}` : 'no other connection of the call brings it in'}.`,
        });
      }
      if (dirs.length) receiving.set(pc, now);
    }

    function checkEnded() {
      for (const pc of peers) if (!isOpen(pc)) peers.delete(pc);
      // Not ended just because the remote side went quiet: a caller on mute sends no audio either.
      // A connection Teams created but never started ("new") doesn't keep the call alive.
      if (![...peers].some(pc => pc.connectionState !== 'new')) return stop('Call ended.');
      sync();
    }

    let stopped = false;
    function stop(reason) {
      if (stopped) return;
      stopped = true;
      clearInterval(watch);
      clearInterval(voiceTimer);
      if (bridge === self) bridge = null;
      // Whatever goes wrong tidying up, content.js must hear that the bridge stopped: otherwise it
      // keeps the call's link to the server open after the call (seen live on 2026-12-05).
      try {
        stopVideo();
        stopEngineLocally();
        for (const [sender, original] of injected) {
          nativeReplaceTrack.call(sender, original).catch(() => {}); // fails harmlessly if the call is gone
        }
        clock.close();
        engine.close();
      } finally {
        post({ type: 'stopped', callId, reason, seconds: Math.round((Date.now() - startedAt) / 1000) });
      }
    }

    const self = {
      callId,
      sync,
      play: (pcm) => engine.play(pcm),
      setMuted: (muted) => engine.setMuted(muted),
      setHeld: (value) => { held = value; },
      stop,
      startVideo,
      videoIce,
      stopVideo: () => stopVideo('Stopped from the app.'),
      owns: (sender) => injected.has(sender),
      originalOf: (sender) => injected.get(sender) ?? null,
      setOriginal: (sender, track) => injected.set(sender, track),
    };
    return self;
  }

  // ---- Outgoing: the server's audio into the call ------------------------------------------

  const toFloat = (pcm) => {
    const samples = new Int16Array(pcm);
    const f = new Float32Array(samples.length);
    for (let i = 0; i < samples.length; i++) f[i] = samples[i] / 0x8000;
    return f;
  };

  function isQuiet(f) {
    let sum = 0;
    for (let i = 0; i < f.length; i++) sum += f[i] * f[i];
    return Math.sqrt(sum / f.length) < QUIET_RMS;
  }

  /**
   * The outgoing track, made with MediaStreamTrackGenerator: it needs no click in the page (unlike
   * Web Audio), so it works on an unattended Teams computer. The server's audio goes out on a steady
   * 20 ms clock (ticked by the call's incoming audio, a timer as backup), so network jitter doesn't
   * reach the caller; silence fills any gap.
   */
  function trackEngine() {
    if (!window.MediaStreamTrackGenerator) throw new Error('This browser cannot make an audio track here.');
    const generator = new MediaStreamTrackGenerator({ kind: 'audio' });
    const writer = generator.writable.getWriter();
    const queue = playout();
    const silence = new Float32Array(FRAME);
    let muted = false;
    let startedAt = 0;
    let written = 0;   // frames
    let timestamp = 0; // µs, must only grow
    // For the voice indicator (see reportVoice): since the last takeStats(), frames of the app's voice
    // that arrived, frames of it that went into the track, and the loudest of those (RMS).
    const stats = { received: 0, sent: 0, peak: 0 };

    function rmsOf(f) {
      let sum = 0;
      for (let i = 0; i < f.length; i++) sum += f[i] * f[i];
      return Math.sqrt(sum / f.length);
    }

    function write(f) {
      const data = new AudioData({ format: 'f32-planar', sampleRate: RATE, numberOfFrames: f.length, numberOfChannels: 1, timestamp, data: f });
      timestamp += Math.round(f.length * 1e6 / RATE);
      writer.write(data).catch(() => {});
    }

    function tick() {
      const now = performance.now();
      startedAt ||= now;
      let due = Math.floor((now - startedAt) / (FRAME_S * 1000)) - written;
      if (due > 50) { written += due - 50; due = 50; } // the page was frozen: don't flood the call afterwards
      for (; due > 0; due--, written++) {
        const f = queue.next();
        if (f && !muted) { stats.sent++; stats.peak = Math.max(stats.peak, rmsOf(f)); }
        write(!f || muted ? silence : f);
      }
    }
    const timer = setInterval(tick, 20);

    return {
      outTrack: generator,
      play(pcm) { stats.received++; queue.push(toFloat(pcm)); },
      tick,
      setMuted(value) { muted = value; },
      get muted() { return muted; },
      takeStats() {
        const s = { ...stats };
        Object.assign(stats, { received: 0, sent: 0, peak: 0 });
        return s;
      },
      close() {
        clearInterval(timer);
        writer.close().catch(() => {});
        generator.stop();
      },
    };
  }

  /** Server audio waiting to go into the call, in 20 ms frames. Starts START_BUFFER_S deep (again after
   * running dry); with more than CATCHUP_S waiting it leaves out pauses, never speech, unless the
   * backlog passes MAX_BACKLOG_S. */
  function playout() {
    const frames = [];
    let primed = false;
    return {
      push(f) {
        frames.push(f);
        if (frames.length * FRAME_S > MAX_BACKLOG_S) frames.shift();
      },
      next() {
        if (!primed) {
          if (frames.length * FRAME_S < START_BUFFER_S) return null;
          primed = true;
        }
        if (!frames.length) { primed = false; return null; }
        while (frames.length * FRAME_S > CATCHUP_S && isQuiet(frames[0])) frames.shift();
        return frames.shift();
      },
    };
  }

  // ---- Channel to content.js ---------------------------------------------------------------

  function onCommand({ data }) {
    switch (data?.type) {
      case 'config': options = { ...options, ...data.options }; break;
      case 'passthrough': passthroughOn = !!data.on; break;
      case 'arm': arm(data.callId); break;
      case 'audio': if (bridge?.callId === data.callId) bridge.play(data.pcm); break;
      case 'mute': if (bridge?.callId === data.callId) bridge.setMuted(!!data.muted); break;
      case 'hold': if (bridge?.callId === data.callId) bridge.setHeld(!!data.held); break;
      case 'stop': disarm(); if (!data.callId || bridge?.callId === data.callId) bridge?.stop(data.reason || 'Stopped.'); break;
      case 'video-offer': if (bridge?.callId === data.callId) bridge.startVideo(data.sdp); break;
      case 'video-ice': if (bridge?.callId === data.callId) bridge.videoIce(data.candidate); break;
      case 'video-stop': if (bridge?.callId === data.callId) bridge.stopVideo(); break;
    }
  }

  // content.js (isolated world) hands us a MessagePort; a newer one (extension reloaded) replaces the old.
  window.addEventListener('message', (e) => {
    if (e.source !== window || e.data?.__tca !== 'connect' || !e.ports[0]) return;
    port?.close();
    port = e.ports[0];
    port.onmessage = onCommand;
  });
})();
