const { checkServerUrl } = globalThis.TeamsCallBridge;
const $ = (id) => document.getElementById(id);
const STATION_LABELS = { off: 'Not set up', invalid: 'Check the URL', connecting: 'Connecting…', connected: 'Connected', disconnected: 'Disconnected' };
// A panel left open while the extension is reloaded can no longer save, and Chrome doesn't say so.
const STALE = 'This panel is out of date (the extension was reloaded). Close it, open it again and re-enter the change.';
let stationStatus = { state: 'off' };

/**
 * Saves the server URL (sync) and token (local, never synced) exactly as typed. Called on every
 * keystroke (debounced), not only on "change": change never fires if you type and then click back
 * into Teams or close the panel. An unusable URL isn't saved.
 */
async function save() {
  const url = $('serverUrl').value.trim();
  try {
    if (!url || !checkServerUrl(url)) await chrome.storage.sync.set({ serverUrl: url });
    await chrome.storage.local.set({ bridgeToken: $('bridgeToken').value.trim() });
  } catch {
    $('connDetail').textContent = STALE;
    $('connDetail').dataset.state = 'invalid';
    return;
  }
  render();
}

/** The status pill and the line under it. What's typed wins over the last reported state. */
function render() {
  const url = $('serverUrl').value.trim();
  const token = $('bridgeToken').value.trim();
  const problem = url ? checkServerUrl(url) : null;
  let host = '';
  try { host = new URL(url).host; } catch { /* not a URL yet */ }
  let state = stationStatus.state;
  let detail;
  if (problem) { state = 'invalid'; detail = problem; }
  else if (!url || !token) { state = 'off'; detail = 'Enter the server URL and access token. It connects automatically.'; }
  else if (state === 'connected') detail = `Connected to ${host}. Incoming Teams calls now ring in the Safe Job app.`;
  else if (state === 'disconnected') detail = `${stationStatus.reason || 'Connection lost.'} Retrying automatically.`;
  else { state = 'connecting'; detail = `Connecting to ${host}…`; }
  $('stationStatus').dataset.state = state;
  $('stationText').textContent = STATION_LABELS[state];
  $('connDetail').textContent = detail;
  $('connDetail').dataset.state = state;
}

let saveTimer = null;
for (const id of ['serverUrl', 'bridgeToken']) {
  $(id).addEventListener('input', () => {
    render();
    clearTimeout(saveTimer);
    saveTimer = setTimeout(save, 300);
  });
  $(id).addEventListener('change', save);
}

$('showToken').addEventListener('click', () => {
  const show = $('bridgeToken').type === 'password';
  $('bridgeToken').type = show ? 'text' : 'password';
  $('showToken').textContent = show ? 'Hide' : 'Show';
  $('showToken').setAttribute('aria-pressed', show);
});

// ---- Your voice: the app's microphone going into the Teams call (see background.js showVoice) ----
const VOICE_STALE_MS = 4000; // no report for this long: the call (or the Teams tab) is gone
// One word per state on the bar; the sentence is its tooltip. off = no call; see background.js voiceState().
const VOICE = {
  off: { word: 'No call', look: 'held', why: "Shows a level while a call is bridged to the Safe Job app." },
  sending: { word: 'Receiving', look: 'on', why: "The app's voice arrives here and goes into the Teams call." },
  held: { word: 'Held', look: 'held', why: "The app's Send audio is off: the caller hears nothing from the app until it's turned on again. Teams still shows unmuted." },
  muted: { word: 'Muted', look: 'held', why: "Muted (in the app or in Teams): the caller hears nothing." },
  waiting: { word: 'No signal', look: 'off', why: "No voice is arriving from the app. Is the call taken there, and is its microphone working?" },
  blocked: { word: 'Not reaching caller', look: 'off', why: "The app's voice arrives here, but Teams isn't sending it to the caller." },
};
let voice = null;

// ---- Live bars: levels sent every 50 ms -------------------------------------------------------------
// Your voice: the app's audio as the extension receives it (content.js, 'app-level').
// Teams audio: the Teams tab's sound as the capture sends it (offscreen.js, 'teams-level').
// Both use one model: -60..0 dBFS, a level held 150 ms then falling 30 dB/s, a peak marker held 1.5 s.
const NO_SIGNAL_MS = 500;   // no level for this long: the bar empties
const FLOOR_DB = -60;       // the bar's empty end; speech sits around -30..-10 dBFS
const FALL_DB_PER_S = 30;   // how fast the bar falls after a loud moment
const HOLD_MS = 150;        // a level is held this long before the bar falls
const PEAK_HOLD_MS = 1500;
const share = (db) => Math.max(0, Math.min(100, ((db - FLOOR_DB) / -FLOOR_DB) * 100));

/** A level bar: feed(db) with each level as it comes; draw(now, dt) moves it towards what was fed. */
function meter(fill, peakMark) {
  const m = { level: FLOOR_DB, raisedAt: 0, peak: FLOOR_DB, peakAt: 0, at: 0 };
  return {
    feed(db) {
      const now = performance.now();
      m.at = now;
      if (db >= m.level) { m.level = db; m.raisedAt = now; }
      if (db >= m.peak) { m.peak = db; m.peakAt = now; }
    },
    /** Moves the bar; returns whether levels are still arriving. */
    draw(now, dt) {
      const receiving = m.at > 0 && now - m.at < NO_SIGNAL_MS; // never fed: not receiving, even in the first 500 ms
      if (!receiving) m.level = m.peak = FLOOR_DB;
      else if (now - m.raisedAt > HOLD_MS) m.level = Math.max(FLOOR_DB, m.level - FALL_DB_PER_S * dt);
      if (now - m.peakAt > PEAK_HOLD_MS) m.peak = Math.max(m.level, m.peak - FALL_DB_PER_S * dt);
      fill.style.clipPath = `inset(0 ${100 - share(m.level)}% 0 0)`;
      peakMark.style.left = `${share(m.peak)}%`;
      return receiving;
    },
  };
}

const appBar = meter($('liveFill'), $('livePeak'));
const teamsBar = meter($('teamsFill'), $('teamsPeak'));
let teamsSending = false; // the capture's last level said the server connection is up

chrome.runtime.onMessage.addListener((msg) => {
  if (msg?.type === 'app-level') appBar.feed(msg.db);
  else if (msg?.type === 'teams-level') { teamsBar.feed(msg.db); teamsSending = !!msg.sending; }
});

/** A bar's state word: its text, colour (data-state) and, as the tooltip, the reason. */
function showState(el, word, look, why) {
  if (el.textContent !== word) el.textContent = word;
  el.dataset.state = look;
  if (el.title !== why) el.title = why;
}

let lastDraw = 0;
function drawBars(now) {
  requestAnimationFrame(drawBars);
  const dt = lastDraw ? (now - lastDraw) / 1000 : 0;
  lastDraw = now;

  // Your voice
  const fresh = voice && Date.now() - voice.time < VOICE_STALE_MS;
  const arriving = appBar.draw(now, dt);
  let v = VOICE[fresh ? voice.state : arriving ? 'sending' : 'off'] || VOICE.off;
  if (v === VOICE.sending && !arriving) v = VOICE.waiting;
  const why = v === VOICE.sending && fresh && voice.packets != null ? `${v.why} ${voice.packets} packets/s to the caller.` : v.why;
  showState($('liveState'), v.word, v.look, why);

  // Teams audio
  const measuring = teamsBar.draw(now, dt);
  if (sound.state === 'sending' || sound.state === 'connecting') {
    const from = `From the tab "${sound.title || 'Teams'}".`;
    if (measuring && teamsSending) showState($('teamsState'), 'Sending', 'on', from);
    else if (measuring) showState($('teamsState'), 'Not reaching server', 'off', `${from} The sound isn't reaching the server (see Server connection).`);
    else if (sound.state === 'connecting') showState($('teamsState'), 'Connecting', 'wait', `${from} ${sound.reason || 'Connecting to the server…'}`);
    else showState($('teamsState'), 'No signal', 'off', `${from} Nothing is coming from the Teams tab.`);
  } else {
    showState($('teamsState'), 'Not sent', 'off', `${sound.reason || 'Not started yet.'} ${SOUND_HOWTO}`);
  }
  // Chrome only lets a tab's sound be captured once the user has invoked the extension directly on
  // that tab (its toolbar icon, right-click menu item, or keyboard shortcut) — this panel's own
  // switch can't satisfy that by itself, so turning it on here can silently fail the very first time.
  // Spelling that out on the page itself (not just in a tooltip) is the whole fix available to us.
  const needsInvoke = sound.state === 'stopped' && /toolbar icon/.test(sound.reason || '');
  $('soundHint').hidden = !needsInvoke;
  if (needsInvoke) $('soundHint').textContent = SOUND_HOWTO;
}
requestAnimationFrame(drawBars);

// ---- Teams audio: the tab capture (see background.js) -------------------------------------------
// The switch is on exactly while the sound is being sent (or connecting). Turning it on starts the
// capture of the tab this panel is shown with: Chrome allows that once the toolbar icon was clicked on
// that tab (see background.js); if it refuses, the switch stays off and the word's tooltip says why.
// Turning it off stops sending, and is remembered: the toolbar icon then only opens this panel.
const SOUND_HOWTO = 'Click the extension\'s toolbar icon on the Teams tab (or right-click the Teams page and choose "Send Teams sound to Safe Job").';
let sound = { state: 'stopped' };

function renderSound() {
  $('soundSwitch').checked = sound.state === 'sending' || sound.state === 'connecting';
}

$('soundSwitch').addEventListener('change', async () => {
  if (!$('soundSwitch').checked) {
    await chrome.storage.local.set({ teamsSoundWanted: false });
    await chrome.runtime.sendMessage({ type: 'tab-sound-stop' }).catch(() => {});
    return;
  }
  // Remembered up front, not only on success: if Chrome refuses because this panel can't supply the
  // gesture it needs (see drawBars above), the very next toolbar-icon click on the Teams tab still
  // starts it right away, with no need to also flip this switch again.
  await chrome.storage.local.set({ teamsSoundWanted: true });
  const [tab] = await chrome.tabs.query({ active: true, currentWindow: true }).catch(() => []);
  const res = tab ? await chrome.runtime.sendMessage({ type: 'tab-sound-start', tabId: tab.id }).catch(() => null) : null;
  if (!res?.ok) renderSound(); // refused: back to off (the reason is shown below the switch)
});

chrome.storage.onChanged.addListener((changes, area) => {
  if (area === 'session' && changes.stationStatus) {
    stationStatus = changes.stationStatus.newValue || { state: 'off' };
    render();
  }
  if (area === 'session' && changes.voice) voice = changes.voice.newValue || null;
  if (area === 'session' && changes.tabSound) {
    sound = changes.tabSound.newValue || { state: 'stopped' };
    renderSound();
  }
  if (area === 'local' && changes.roomPassthroughWanted) {
    $('passthroughSwitch').checked = !!changes.roomPassthroughWanted.newValue;
  }
});

// ---- Room passthrough: Teams uses this computer's own mic/speaker; the app only listens ---------
// Remembered like the Teams-sound switch; background.js applies it to every Teams tab and to the
// room-microphone capture (offscreen.js), and tells the server so the app knows to stop sending.
$('passthroughSwitch').addEventListener('change', async () => {
  await chrome.runtime.sendMessage({ type: 'room-passthrough-set', on: $('passthroughSwitch').checked }).catch(() => {});
});

(async () => {
  $('serverUrl').value = (await chrome.storage.sync.get('serverUrl')).serverUrl || '';
  $('bridgeToken').value = (await chrome.storage.local.get('bridgeToken')).bridgeToken || '';
  stationStatus = (await chrome.storage.session.get('stationStatus')).stationStatus || stationStatus;
  render();
  voice = (await chrome.storage.session.get('voice')).voice || null;
  sound = (await chrome.storage.session.get('tabSound')).tabSound || sound;
  renderSound();
  $('passthroughSwitch').checked = !!(await chrome.storage.local.get('roomPassthroughWanted')).roomPassthroughWanted;
})();
