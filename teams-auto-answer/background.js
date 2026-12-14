importScripts('bridge.js');

const Bridge = globalThis.TeamsCallBridge;
const TEAMS_URLS = [
  'https://teams.microsoft.com/*',
  'https://teams.cloud.microsoft/*',
  'https://teams.live.com/*',
];
const bridges = new Map(); // callId -> { handle, tabId }
const OFFSCREEN_URL = 'offscreen.html';

async function hasOffscreen() {
  return (await chrome.runtime.getContexts({ contextTypes: ['OFFSCREEN_DOCUMENT'] })).length > 0;
}

/** Creates the offscreen document if it isn't already open. It holds: the station's WebSocket (see
 * below - an offscreen document has no idle timeout, unlike this worker, which Chrome can stop after
 * ~30 s idle and would otherwise drop that connection along with it) and, when those are on, the Teams
 * sound / room mic captures (offscreen.js). */
async function ensureOffscreen() {
  if (await hasOffscreen()) return;
  await chrome.offscreen.createDocument({
    url: OFFSCREEN_URL, reasons: ['USER_MEDIA'],
    justification: 'Keeps a real-time connection to the Call Bridge server alive, and captures audio for Teams sound / room passthrough when those are on.',
  });
}

// Clicking the toolbar icon opens the side panel (see action.onClicked under "Teams sound"). Chrome
// doesn't open it by itself: a click that only opens the panel doesn't count as invoking the extension,
// and that's what lets the Teams tab be captured.
chrome.sidePanel.setPanelBehavior({ openPanelOnActionClick: false }).catch(() => {});

// The server URL is in storage.sync; the access token in storage.local, so it never syncs to other devices.
async function getConfig() {
  const { serverUrl = '' } = await chrome.storage.sync.get('serverUrl');
  const { bridgeToken = '' } = await chrome.storage.local.get('bridgeToken');
  return { serverUrl, token: bridgeToken };
}

// ---- Audio bridge ----------------------------------------------------------------------------
// content.js opens a "bridge" port once an answered call's audio is flowing; bridge.js connects
// that port to the server.

chrome.runtime.onConnect.addListener((port) => {
  if (port.name !== 'bridge' || !port.sender?.tab) return;
  const tabId = port.sender.tab.id;
  const handle = Bridge.serveBridgePort(port, {
    getConfig,
    onStatus: (s) => {
      if (s.state === 'connecting') {
        // One bridged call per Teams tab: a newly answered call replaces the previous one.
        for (const [id, b] of bridges) if (b.tabId === tabId && id !== s.callId) b.handle.stop('A new call was answered.');
        bridges.set(s.callId, { handle, tabId });
      } else if (s.state === 'ended' || s.state === 'error') {
        bridges.delete(s.callId);
        showVoice({ type: 'voice', callId: s.callId, ended: true });
      }
    },
  });
});

// Closing the tab normally also disconnects the port above, which already tells the server at once
// (see bridge.js's finish()). This is a backstop for when that doesn't happen in time (e.g. the tab
// closing takes the content script down before its own cleanup runs): chrome.tabs.onRemoved fires
// reliably and immediately either way, so the server never has to fall back to its own timeout to
// learn the call is over.
chrome.tabs.onRemoved.addListener((tabId) => {
  for (const [, b] of bridges) if (b.tabId === tabId) b.handle.stop('The Teams tab was closed.');
});

// ---- Station: the always-on link that lets the local app see rings and answer them ----------
// Rings live in storage.session so they survive the service worker being restarted.
const RING_TTL_MS = 120000; // forget a ring the content script never reported as ended

async function getRings() {
  const { rings = {} } = await chrome.storage.session.get('rings');
  for (const [id, r] of Object.entries(rings)) if (Date.now() - r.since > RING_TTL_MS) delete rings[id];
  return rings;
}

async function updateRings(fn) {
  const rings = await getRings();
  fn(rings);
  await chrome.storage.session.set({ rings });
}

// The socket itself lives in the offscreen document (offscreen.js), not here: this worker can be
// stopped by Chrome after ~30 s idle, which would tear down a WebSocket (and its ping/retry timers)
// held here along with everything else. An offscreen document has no such idle timeout, so the
// connection survives as long as the extension does, not just as long as the worker stays awake.
// This object is a thin proxy: send() and ensure() just relay to it over chrome.runtime messages;
// the real onStatus/onOpen/onCommand handling is below, in the 'station-*' cases of onMessage.
const station = {
  async ensure() {
    await ensureOffscreen();
    chrome.runtime.sendMessage({ target: 'offscreen', type: 'station-config', ...(await getConfig()), enabled: true }).catch(() => {});
  },
  send(msg) {
    chrome.runtime.sendMessage({ target: 'offscreen', type: 'station-send', msg }).catch(() => {});
  },
};

station.ensure();
// Chrome rarely closes the offscreen document on its own (a crash, or Chrome itself restarting); this
// notices and reopens it. 1 minute is the shortest period chrome.alarms allows - the offscreen document
// no longer depends on it to stay connected, this is only a backstop for that document having vanished.
chrome.alarms.create('station', { periodInMinutes: 1 });
chrome.alarms.onAlarm.addListener((alarm) => {
  if (alarm.name !== 'station') return;
  station.ensure();
  checkTabSound();
});

chrome.storage.onChanged.addListener(async (changes, area) => {
  if ((area === 'sync' && changes.serverUrl) || (area === 'local' && changes.bridgeToken)) {
    station.ensure();
    // A new server URL or token reaches the running Teams sound capture too.
    if (await hasOffscreen()) chrome.runtime.sendMessage({ target: 'offscreen', type: 'tab-sound-config', ...(await getConfig()) }).catch(() => {});
  }
});

// ---- "Your voice": is the local app's voice going into the Teams call? ------------------------------
// page-audio.js reports once a second during a bridged call (see reportVoice). Shown in the side panel
// and on the toolbar icon: ON (green) while it goes out, HOLD (grey) while the app holds it (its Send
// audio switch), MUTE (grey), ! (red) when it doesn't arrive or doesn't reach the caller.
const VOICE_BADGE = {
  sending: { text: 'ON', color: '#188038' },
  held: { text: 'HOLD', color: '#5f6368' },
  muted: { text: 'MUTE', color: '#5f6368' },
  waiting: { text: '!', color: '#c5221f' },
  blocked: { text: '!', color: '#c5221f' },
};
// Outside a bridged call the badge says whether the Teams sound is being sent: SND (amber) when it isn't.
const SOUND_OFF_BADGE = { text: 'SND', color: '#b06000' };
const VOICE_STALE_MS = 4000; // no voice report for this long: the call is over

/** What a report means. 'waiting': nothing from the app; 'blocked': it arrives but doesn't reach the caller. */
function voiceState(v) {
  if (v.held) return 'held'; // the app sends nothing on purpose: not a fault
  if (v.muted) return 'muted';
  if (!v.received && !v.sent) return 'waiting';
  if (!v.onCall || v.packets === 0) return 'blocked';
  return 'sending';
}

/** The toolbar badge: the voice state during a bridged call, otherwise SND while Teams' sound isn't sent. */
async function updateBadge() {
  const { voice, tabSound } = await chrome.storage.session.get(['voice', 'tabSound']);
  let badge = null;
  if (voice && Date.now() - voice.time < VOICE_STALE_MS) badge = VOICE_BADGE[voice.state];
  else if (tabSound?.state !== 'sending') badge = SOUND_OFF_BADGE;
  await chrome.action.setBadgeText({ text: badge?.text || '' });
  if (badge) await chrome.action.setBadgeBackgroundColor({ color: badge.color });
  await chrome.action.setTitle({
    title: tabSound?.state === 'sending'
      ? 'Teams Call Answerer: Teams sound is being sent'
      : `Teams Call Answerer: Teams sound is NOT being sent. ${SOUND_HOWTO}`,
  });
}

async function showVoice(msg) {
  const { voice: current } = await chrome.storage.session.get('voice');
  if (msg.ended) {
    if (current && current.callId !== msg.callId) return; // an older call's late goodbye
    await chrome.storage.session.remove('voice');
  } else {
    await chrome.storage.session.set({ voice: { ...msg, state: voiceState(msg), time: Date.now() } });
  }
  await updateBadge();
}

// ---- Teams sound: everything the Teams tab plays, sent to the server's /teams-sound all the time ----
// offscreen.js holds the capture and the connection. Chrome only lets a tab's sound be captured after
// the user invoked the extension on that tab: a click on the toolbar icon (action.onClicked below), the
// "Send Teams sound to Safe Job" menu item (right-click the Teams page) or Alt+Shift+S there. A click
// inside the side panel doesn't count by itself (tried live on 2026-12-05: Chrome answers "Extension has
// not been invoked for the current page"), but Chrome keeps the toolbar click's permission for the tab
// until it reloads or navigates away, so the panel's switch can start the capture after one.
// Once started it keeps running, across Teams reloads and while other tabs (Outlook, say) are in front,
// until Chrome or the extension restarts, the tab is closed or the switch is turned off. The captured
// tab is silent on the Teams computer.
const SOUND_MENU = 'send-teams-sound';
const SOUND_HOWTO = 'Click the extension\'s toolbar icon on the Teams tab (or right-click the Teams page and choose "Send Teams sound to Safe Job").';

/** Whether the user wants the Teams sound sent: the side panel's switch, remembered (on by default). */
async function soundWanted() {
  const { teamsSoundWanted = true } = await chrome.storage.local.get('teamsSoundWanted');
  return teamsSoundWanted;
}
const setSoundWanted = (on) => chrome.storage.local.set({ teamsSoundWanted: !!on });
const TEAMS_PAGE = /^https:\/\/teams\.(microsoft\.com|cloud\.microsoft|live\.com)\//;

async function getTabSound() {
  const { tabSound = { state: 'stopped', reason: 'Not started yet.' } } = await chrome.storage.session.get('tabSound');
  return tabSound;
}

async function setTabSound(sound) {
  await chrome.storage.session.set({ tabSound: { ...sound, time: Date.now() } });
  await updateBadge();
}

/** Starts sending tab `tabId`'s sound (moving it from another tab, if one was captured). Returns { ok, message }. */
async function startTabSound(tabId) {
  const res = await tryStartTabSound(tabId);
  if (!res.ok) {
    station.send({ type: 'teams-sound-state', state: 'not started', reason: res.message });
    // Shown in the side panel, unless another tab's sound is already going out.
    if ((await getTabSound()).state === 'stopped') await setTabSound({ state: 'stopped', reason: res.message });
  }
  return res;
}

async function tryStartTabSound(tabId) {
  const tab = await chrome.tabs.get(tabId).catch(() => null);
  if (!tab || !TEAMS_PAGE.test(tab.url || '')) return { ok: false, message: 'Open this on the Teams tab: this tab isn\'t Teams.' };
  const sound = await getTabSound();
  if (sound.tabId === tabId && ['sending', 'connecting'].includes(sound.state) && await hasOffscreen()) {
    return { ok: true, message: 'Already sending this tab\'s sound.' };
  }
  let streamId;
  try {
    streamId = await chrome.tabCapture.getMediaStreamId({ targetTabId: tabId });
  } catch (err) {
    return { ok: false, message: `Chrome didn't allow capturing the Teams tab (${err.message}). Click the extension's toolbar icon on the Teams tab, then turn the switch on.` };
  }
  await ensureOffscreen();
  const { serverUrl, token } = await getConfig();
  await setTabSound({ state: 'connecting', reason: '', tabId, title: tab.title || 'Teams' });
  chrome.runtime.sendMessage({ target: 'offscreen', type: 'tab-sound-start', streamId, tabId, serverUrl, token }).catch(() => {});
  return { ok: true, message: 'Sending the Teams tab\'s sound to the server.' };
}

async function stopTabSound() {
  if (await hasOffscreen()) await chrome.runtime.sendMessage({ target: 'offscreen', type: 'tab-sound-stop' }).catch(() => {});
  await setTabSound({ state: 'stopped', reason: 'Turned off in the side panel: the Teams computer plays its own sound again.' });
}

/** The capture dies with the offscreen page (Chrome or the extension restarted): show it as stopped. */
async function checkTabSound() {
  const sound = await getTabSound();
  if (sound.state !== 'stopped' && !(await hasOffscreen())) {
    await setTabSound({ state: 'stopped', reason: 'Chrome or the extension restarted.' });
  } else {
    await updateBadge();
  }
}

// The toolbar icon: opens the side panel, and on the Teams tab starts sending right away (same as the
// context menu item and the keyboard shortcut), so a single press is enough even the first time the
// switch was off — no need to press the icon, then separately flip the panel's switch.
// sidePanel.open needs the click's user gesture, so it's called before anything is awaited.
chrome.action.onClicked.addListener((tab) => {
  chrome.sidePanel.open({ windowId: tab.windowId }).catch(() => {});
  if (tab.id === undefined || !TEAMS_PAGE.test(tab.url || '')) return;
  setSoundWanted(true);
  startTabSound(tab.id);
});
chrome.contextMenus.onClicked.addListener((info, tab) => {
  if (info.menuItemId !== SOUND_MENU || tab?.id === undefined) return;
  setSoundWanted(true);
  startTabSound(tab.id);
});
chrome.commands.onCommand.addListener((command, tab) => {
  if (command !== 'send-teams-sound' || tab?.id === undefined) return;
  setSoundWanted(true);
  startTabSound(tab.id);
});
chrome.tabs.onRemoved.addListener(async (tabId) => {
  const sound = await getTabSound();
  if (sound.tabId === tabId && sound.state !== 'stopped') await setTabSound({ state: 'stopped', reason: 'The Teams tab was closed.' });
});

// ---- Room passthrough: Teams uses this computer's own microphone and speaker; the local app only
// listens (both to the caller and to this room), same as someone sitting at this computer would hear
// and be heard. page-audio.js stops swapping in the app's audio for the call's microphone and instead
// plays it out loud here; offscreen.js keeps the Teams tab's own sound audible locally (not just
// relayed) and opens a second, independent capture of the room's physical microphone to relay. Off:
// today's bridge, unchanged.
async function roomPassthroughWanted() {
  const { roomPassthroughWanted = false } = await chrome.storage.local.get('roomPassthroughWanted');
  return roomPassthroughWanted;
}

async function setRoomPassthrough(on) {
  await chrome.storage.local.set({ roomPassthroughWanted: !!on });
  if (on) await ensureOffscreen();
  if (await hasOffscreen()) {
    const { serverUrl, token } = await getConfig();
    chrome.runtime.sendMessage({ target: 'offscreen', type: 'room-passthrough', on: !!on, serverUrl, token }).catch(() => {});
  }
  for (const tab of await chrome.tabs.query({ url: TEAMS_URLS })) {
    chrome.tabs.sendMessage(tab.id, { type: 'room-passthrough', on: !!on }).catch(() => {});
  }
  station.send({ type: 'room-passthrough', on: !!on });
}

chrome.runtime.onMessage.addListener((msg, sender, sendResponse) => {
  if (msg?.target === 'offscreen') return false; // for offscreen.js
  (async () => {
    switch (msg.type) {
      case 'voice':
        await showVoice(msg);
        break;
      case 'station-status': // from offscreen.js
        await chrome.storage.session.set({ stationStatus: { ...msg.status, time: Date.now() } });
        break;
      case 'station-open': // from offscreen.js: the station socket just connected
        for (const r of Object.values(await getRings())) station.send({ type: 'ringing', ringId: r.ringId, caller: r.caller });
        break;
      case 'station-command': { // from offscreen.js: the operator app asked to answer/decline a ring
        const cmd = msg.cmd;
        const ring = (await getRings())[cmd.ringId];
        const action = cmd.type === 'decline' ? 'decline' : (cmd.mode || 'audio');
        let res = { ok: false, message: 'That call is no longer ringing on the Teams computer.' };
        if (ring) {
          res = (await chrome.tabs.sendMessage(ring.tabId, { type: 'remote-answer', ringId: cmd.ringId, action }).catch(() => null))
            || { ok: false, message: 'The Teams tab did not respond.' };
        }
        station.send({ type: 'answer-result', ringId: cmd.ringId, ok: !!res.ok, message: res.message });
        break;
      }
      case 'tab-sound-status': { // from offscreen.js
        const sound = await getTabSound();
        await setTabSound({ ...sound, state: msg.state, reason: msg.reason || '', tabId: msg.tabId ?? sound.tabId });
        // Written to the server's log too: the Teams computer is usually only seen through a remote screen.
        station.send({ type: 'teams-sound-state', state: msg.state, reason: msg.reason || '' });
        // Settings changed while the capture was starting reach it now (offscreen.js ignores the same ones).
        if (msg.state !== 'stopped') chrome.runtime.sendMessage({ target: 'offscreen', type: 'tab-sound-config', ...(await getConfig()) }).catch(() => {});
        break;
      }
      case 'tab-sound-start': // { tabId }: the side panel's switch turned on, for the tab it's shown with
        await setSoundWanted(true);
        sendResponse(await startTabSound(msg.tabId));
        break;
      case 'tab-sound-stop': // the side panel's switch turned off
        await setSoundWanted(false);
        await stopTabSound();
        sendResponse({ ok: true });
        break;
      case 'room-passthrough-set': // the side panel's switch
        await setRoomPassthrough(!!msg.on);
        sendResponse({ ok: true });
        break;
      case 'get-room-passthrough': // content.js, once per Teams tab load
        sendResponse(await roomPassthroughWanted());
        break;
      case 'room-mic-status': // from offscreen.js; written to the server's log, same as teams-sound-state
        station.send({ type: 'room-mic-state', state: msg.state, reason: msg.reason || '' });
        break;
      case 'call-detected':
        if (msg.ringId && sender.tab) {
          await updateRings((rings) => { rings[msg.ringId] = { ringId: msg.ringId, caller: msg.caller, tabId: sender.tab.id, since: Date.now() }; });
          station.send({ type: 'ringing', ringId: msg.ringId, caller: msg.caller });
        }
        break;
      case 'call-ended':
        if (msg.ringId) {
          await updateRings((rings) => { delete rings[msg.ringId]; });
          station.send({ type: 'ring-ended', ringId: msg.ringId });
        }
        break;
      case 'bridge-arm':
        // Every frame gets it; the one holding the call's audio connection starts the bridge.
        if (sender.tab) {
          chrome.tabs.sendMessage(sender.tab.id, { type: 'bridge-arm', callId: crypto.randomUUID(), caller: msg.caller, ringId: msg.ringId }).catch(() => {});
        }
        break;
    }
  })();
  // their answer comes later (sendResponse above)
  return ['tab-sound-start', 'tab-sound-stop', 'room-passthrough-set', 'get-room-passthrough'].includes(msg?.type);
});

// ---- Setup -------------------------------------------------------------------------------------

// Optional provisioning: bridge-config.json next to manifest.json (git-ignored) sets the server URL
// and access token on install/reload, so a machine can be set up without typing secrets into the panel.
// Shape: { "serverUrl": "wss://host/call", "token": "…" }
async function applyProvisionedConfig() {
  let cfg;
  try {
    cfg = await (await fetch(chrome.runtime.getURL('bridge-config.json'))).json();
  } catch {
    return; // no file
  }
  if (cfg.serverUrl && !Bridge.checkServerUrl(cfg.serverUrl)) await chrome.storage.sync.set({ serverUrl: cfg.serverUrl });
  if (cfg.token) await chrome.storage.local.set({ bridgeToken: cfg.token });
}

// The browser must not discard a Teams tab to save memory: calls would stop ringing.
async function keepTeamsTabsAlive() {
  for (const tab of await chrome.tabs.query({ url: TEAMS_URLS })) {
    chrome.tabs.update(tab.id, { autoDiscardable: false }).catch(() => {});
  }
}

// After the extension is installed, updated or reloaded, Teams tabs that were already open keep the
// old, disconnected scripts and silently stop detecting calls. Reload them so the new scripts load
// (page-audio.js must run before Teams starts). A tab that is playing sound may be in a call: leave it.
/**
 * After an install, update or reload, every Teams tab is reloaded, including one in a call: Chrome
 * leaves the old content scripts running in open tabs, cut off from this new worker, so in such a
 * tab nothing from the app would arrive any more (mute, audio, camera) and Teams would stay as it
 * joined, e.g. muted. Reloading means rejoining the call there, which is the only way to get it
 * relayed again anyway.
 */
async function reloadTeamsTabs() {
  for (const tab of await chrome.tabs.query({ url: TEAMS_URLS })) {
    chrome.tabs.reload(tab.id).catch(() => {});
  }
}

// Settings from versions before 0.6 (auto-answer, shortcuts, activity log…) that nothing reads any more.
const OBSOLETE_SYNC = ['enabled', 'mode', 'delaySec', 'allowlist', 'blocklist', 'hoursEnabled', 'hoursStart', 'hoursEnd',
  'days', 'notify', 'keepAlive', 'bridgeEnabled', 'bridgeKeepMic', 'customContext', 'customAcceptAudio',
  'customAcceptVideo', 'customAccept', 'customDecline'];

chrome.runtime.onInstalled.addListener(async () => {
  await chrome.storage.sync.remove(OBSOLETE_SYNC);
  await chrome.storage.local.remove('log');
  chrome.contextMenus.create({
    id: SOUND_MENU, title: 'Send Teams sound to Safe Job', contexts: ['all'], documentUrlPatterns: TEAMS_URLS,
  }, () => void chrome.runtime.lastError); // already there after an update
  await chrome.storage.session.remove(['tabSound', 'voice']); // a reload ended any capture and bridge
  await updateBadge();
  await applyProvisionedConfig();
  await keepTeamsTabsAlive();
  await reloadTeamsTabs();
});

chrome.runtime.onStartup.addListener(() => {
  keepTeamsTabsAlive();
  checkTabSound();
  roomPassthroughWanted().then((on) => { if (on) setRoomPassthrough(true); });
});

chrome.tabs.onUpdated.addListener((tabId, info, tab) => {
  if (info.status !== 'complete' || !tab.url) return;
  if (/^https:\/\/teams\.(microsoft\.com|cloud\.microsoft|live\.com)\//.test(tab.url)) {
    chrome.tabs.update(tabId, { autoDiscardable: false }).catch(() => {});
  }
});
