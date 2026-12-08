// Runs inside Teams web. Reports incoming calls to the background worker (which tells the server,
// so they ring in the Call Bridge app), presses Accept/Decline when the app asks, and arms the
// audio/camera bridge when a person answers here, the app answers, or a meeting is joined (see
// checkMeetingJoin below - a meeting has no ring to answer, so it needs its own detection).
(() => {
  if (globalThis.__teamsCallAnswerer) return;
  globalThis.__teamsCallAnswerer = true;

  const D = globalThis.TeamsCallDetector;
  const SCAN_THROTTLE_MS = 200;
  const POLL_MS = 2000;

  const tracked = new Map(); // call container element -> { ringId, caller }
  let scanTimer = null;
  let observer = null;
  let poller = null;

  function alive() {
    try { return !!chrome.runtime?.id; } catch { return false; }
  }

  function send(msg) {
    if (!alive()) return shutdown();
    chrome.runtime.sendMessage(msg).catch(() => {});
  }

  function shutdown() {
    observer?.disconnect();
    clearInterval(poller);
  }

  function perform(call, action) {
    const btn = D.pickButton(call, action);
    if (!btn) return null;
    const pressed = Object.keys(call.actions).find(k => call.actions[k] === btn);
    btn.click();
    return { ok: true, caller: call.caller, action: pressed === 'accept' ? 'audio' : pressed };
  }

  function scan() {
    scanTimer = null;
    const calls = D.detectCalls(document);
    const live = new Set(calls.map(c => c.container));

    for (const [container, t] of tracked) {
      if (live.has(container)) continue;
      tracked.delete(container);
      send({ type: 'call-ended', ringId: t.ringId });
    }

    for (const call of calls) {
      if (tracked.has(call.container)) continue;
      const t = { ringId: crypto.randomUUID(), caller: call.caller };
      tracked.set(call.container, t);
      send({ type: 'call-detected', ringId: t.ringId, caller: call.caller });
    }
    syncMute();
    checkMeetingJoin();
  }

  function scheduleScan() {
    if (!scanTimer) scanTimer = setTimeout(scan, SCAN_THROTTLE_MS);
  }

  // ---- Audio bridge ------------------------------------------------------------------------
  // page-audio.js (page world) puts the app's voice into the call; this script relays it from the
  // background worker, which holds the WebSocket to the server. Base64 because extension ports carry
  // JSON. The caller isn't sent from here: the tab capture (offscreen.js) carries everything Teams plays.
  const B = globalThis.TeamsCallBridge;
  const pageChannel = new MessageChannel();
  const pagePort = pageChannel.port1;
  let bridgePort = null;
  let bridgeCallId = null;
  let armRequestedAt = 0; // last time *this* frame asked the background worker to arm, any reason
  const callers = new Map(); // callId -> { caller, ringId }, from the arm message

  const REOPEN_FOR_MS = 60000;
  let received = 0;           // the app's frames delivered to the page in this call
  let reopenSince = 0;        // set while the link to the background worker is being reopened

  function closeBridgePort() {
    try { bridgePort?.disconnect(); } catch { /* already gone */ }
    bridgePort = null;
    bridgeCallId = null;
  }

  // ---- Live level of the local app's audio, for the extension's side panel ------------------
  // Every 20 ms frame of the app's audio that arrives here is measured, and the loudest of each 50 ms
  // goes to the extension: the side panel's "Your voice" bar moves with it. Nothing is shown on the page.
  const SEND_LEVEL_MS = 50;
  const SILENT_DB = -100;
  let levelDb = SILENT_DB;
  let levelSentAt = 0;

  /** One 20 ms frame of the app's audio (PCM s16le), as it arrives. */
  function measureAppAudio(pcm) {
    const s = new Int16Array(pcm);
    let sum = 0;
    for (let i = 0; i < s.length; i++) sum += s[i] * s[i];
    levelDb = Math.max(levelDb, sum ? 20 * Math.log10(Math.sqrt(sum / s.length) / 32768) : SILENT_DB);
    const now = performance.now();
    if (now - levelSentAt < SEND_LEVEL_MS) return;
    send({ type: 'app-level', callId: bridgeCallId, db: Math.round(levelDb * 10) / 10 });
    levelDb = SILENT_DB;
    levelSentAt = now;
  }

  // ---- Mute: the local app controls this computer's voice entirely -------------------------
  // While bridged, the caller hears only the app, and the app's Mute alone decides whether they do.
  // Teams' own Mute button just shows that state to everyone: it's pressed to match the app (also
  // right after joining, since Teams may join muted), and pressing it here changes nothing - it's
  // switched back. Teams' button never silences the app.
  // Teams' in-call button: data-tid="microphone-button", label "Mute mic" / "Unmute mic".
  let appMuted = false;     // the app's mute state (a new call starts unmuted)
  let reportedMute = null;  // last state sent to the page and the server
  let lastMuteClick = 0;

  function micButton() {
    return document.querySelector('[data-tid="microphone-button"]')
      || [...document.querySelectorAll('button, [role="button"]')]
        .find(b => /^\s*(un)?mute\b.*\b(mic|microphone)\b/i.test(b.getAttribute('aria-label') || b.title || ''));
  }

  /** Teams' mute state, or null when its button is missing or disabled. */
  function teamsMuted() {
    const btn = micButton();
    if (!btn || btn.disabled || btn.getAttribute('aria-disabled') === 'true') return null;
    const label = btn.getAttribute('aria-label') || btn.title || '';
    if (/^\s*unmute\b/i.test(label)) return true;
    if (/^\s*mute\b/i.test(label)) return false;
    return null;
  }

  function syncMute() {
    if (!bridgeCallId) return;
    const teams = teamsMuted();
    // One click at a time: Teams relabels its button a moment after a click.
    if (teams !== null && teams !== appMuted && Date.now() - lastMuteClick > 1000) {
      lastMuteClick = Date.now();
      micButton().click();
    }
    if (appMuted === reportedMute) return;
    reportedMute = appMuted;
    pagePort.postMessage({ type: 'mute', callId: bridgeCallId, muted: appMuted });
    bridgePort?.postMessage({ type: 'mute-state', muted: appMuted });
  }

  function appSetMute(muted) {
    appMuted = muted;
    syncMute();
  }

  setInterval(syncMute, 1000); // also catches Teams joining muted, or its button being pressed here

  // ---- Camera: Teams' camera is the app's camera ------------------------------------------
  // This computer's Teams shows only the Call Bridge app's video: its camera button is on exactly
  // while the app's camera is being sent, and off at all other times, from the pre-join screen on
  // (switched back if turned on here). The video itself is put in by page-audio.js.
  let appVideo = false;

  // The pre-join screen has a switch instead of a button: <input data-tid="toggle-video"
  // role="switch">, checked while the camera is on.
  const prejoinCameraSwitch = () => document.querySelector('input[data-tid="toggle-video"]');

  function cameraButton() {
    return document.querySelector('[data-tid="camera-button"]')
      || [...document.querySelectorAll('button, [role="button"]')]
        .find(b => /^\s*turn camera (on|off)\b/i.test(b.getAttribute('aria-label') || b.title || ''))
      || prejoinCameraSwitch();
  }

  /** Teams' camera state, or null when its button is missing or disabled. */
  function teamsCameraOn() {
    const btn = cameraButton();
    if (!btn || btn.disabled || btn.getAttribute('aria-disabled') === 'true') return null;
    if (btn.matches('input[data-tid="toggle-video"]')) return btn.checked;
    const label = btn.getAttribute('aria-label') || btn.title || '';
    if (/^\s*turn camera off\b/i.test(label)) return true; // offers to turn it off -> it's on
    if (/^\s*turn camera on\b/i.test(label)) return false;
    return null;
  }

  /** Clicks Teams' camera button if it doesn't match the app's camera. */
  function enforceCamera() {
    const current = teamsCameraOn();
    if (current !== null && current !== appVideo) cameraButton().click();
  }

  function syncCameraState(active) {
    appVideo = !!active;
    enforceCamera();
  }

  // Always, including the pre-join screen and the lobby: without the app's camera, Teams' camera
  // here is off. Only a bridged call with the app's camera on turns it on.
  setInterval(() => { if (!bridgeCallId) appVideo = false; enforceCamera(); }, 1000);

  // ---- Ending the call for real, not just handing the bridge back --------------------------
  // A 1:1 call's Leave button is data-tid="hangup-button"; a meeting's is "hangup-main-btn" -
  // same control, different surface, confirmed against live Teams for each (meetings also drop the
  // data-tid from the mic/camera buttons entirely, down to aria-label only - see callUiActive()).
  function hangupButton() {
    return document.querySelector('[data-tid="hangup-button"], [data-tid="hangup-main-btn"]')
      || [...document.querySelectorAll('button, [role="button"]')]
        .find(b => /^\s*(leave|hang up|end call)\b/i.test(b.getAttribute('aria-label') || b.title || ''));
  }

  // ---- Meetings: joined, not answered --------------------------------------------------------
  // A call rings and gets answered (a toast with an Accept button we can watch for); a meeting has
  // none of that - you join it yourself, from a calendar invite, a chat link, "Meet now", anywhere.
  // There's no single action to hook, so instead this watches for the thing every live call or
  // meeting shows once its media is up: Teams' own Leave control. A third surface, confirmed live -
  // a meeting joined as a participant rather than its organizer - drops even the Leave button's
  // data-tid to "" (empty), label only, so hangupButton()'s label fallback is needed here too; this
  // still pairs it with a second signal that it's really a call/meeting toolbar and not some other
  // "Leave"-labelled control elsewhere on the page, to keep a safety margin. That second signal is
  // micButton()/cameraButton() themselves (not a raw data-tid query): this client (teams.cloud.microsoft)
  // drops data-tid from the mic/camera buttons entirely too, down to aria-label only, and its
  // self-view tile - and the data-tid="myself-video-more-menu" on it - only exists while the camera
  // is on, so an audio-only call here left callUiActive() with nothing to match and never armed.
  function callUiActive() {
    if (!hangupButton()) return false;
    return !!(micButton() || cameraButton() || document.querySelector('[data-tid="myself-video-more-menu"]'));
  }

  /** The app pressed "End call": actually hang up here, not just hand the bridge back. The bridge
   * normally ends when Teams closes the call's connection; Teams can keep that connection open after
   * leaving, so once the Leave button has gone the bridge ends anyway. What's still on gets a note. */
  const HANG_UP_CHECK_MS = 5000;
  function hangUp(callId) {
    const button = hangupButton();
    if (!button && sawCallUi) {
      endGoneCall(callId, 'The app pressed End call, and Teams no longer shows the call here (no Leave button) but kept its media connection open: ending the bridge.');
      return;
    }
    if (!button) {
      bridgePort?.postMessage({ type: 'note', message: `The app pressed End call, but there's no Leave/Hang up button in this ${window === top ? 'page' : 'frame'} (${location.host}) to press: the call is still on in Teams.` });
      return;
    }
    const label = (button.getAttribute('aria-label') || button.getAttribute('data-tid') || 'Leave').trim().slice(0, 40);
    button.click();
    setTimeout(() => {
      if (bridgeCallId !== callId) return; // ended as usual
      if (hangupButton()) {
        bridgePort?.postMessage({ type: 'note', message: `The app pressed End call and Teams' "${label}" button was pressed, but the call is still on in Teams ${HANG_UP_CHECK_MS / 1000} s later.` });
        return;
      }
      endGoneCall(callId, `Teams left the call for the app's End call but kept its media connection open: ending the bridge.`);
    }, HANG_UP_CHECK_MS);
  }

  // Teams can keep a call's media connection open after the call has ended (seen in Teams inside
  // Outlook: no audio packets come in any more, the connection still "connected"), and the bridge
  // otherwise ends only when that connection closes. So once this page has shown the call's Leave
  // button, that button gone and no audio packets coming in for CALL_GONE_MS mean the call is over.
  // page-audio.js counts the packets (inPackets in its voice report, once a second). A page that
  // never showed the Leave button (the call's screen is in another frame) has nothing to go by and waits.
  const CALL_GONE_MS = 10000;
  let sawCallUi = false;
  let callUiGoneAt = 0;
  let packetsInAt = 0; // the last time audio packets from the caller were counted

  function checkCallGone() {
    if (!bridgeCallId) return;
    if (hangupButton()) { sawCallUi = true; callUiGoneAt = 0; return; }
    if (!sawCallUi) return;
    const now = Date.now();
    callUiGoneAt ||= now;
    if (now - callUiGoneAt < CALL_GONE_MS || now - packetsInAt < CALL_GONE_MS) return;
    endGoneCall(bridgeCallId, `Teams no longer shows the call (no Leave button) and no audio has come in from the caller for ${CALL_GONE_MS / 1000} s, but Teams kept its media connection open: ending the bridge.`);
  }
  setInterval(checkCallGone, 1000);

  function endGoneCall(callId, why) {
    sawCallUi = false; // once is enough: the bridge is stopping
    bridgePort?.postMessage({ type: 'note', message: why });
    pagePort.postMessage({ type: 'stop', callId, reason: 'Call ended.' });
  }

  /** Best effort; unlike a ring toast, there's no caller name to read off a meeting someone joined.
   * Teams' title is "<unread prefix><view name> | <content name> | Microsoft Teams" (e.g.
   * "(1) Chat | Meeting with Jason ChanMing | Microsoft Teams"); the content name - what we want -
   * is the segment right before the trailing "Microsoft Teams", not the first one (confirmed
   * against a live meeting: the first segment is just the current view, e.g. "Chat" or "People"). */
  function meetingLabel() {
    const parts = document.title.split('|').map(s => s.trim()).filter(Boolean);
    while (parts.length > 1 && /^Microsoft Teams$/i.test(parts[parts.length - 1])) parts.pop();
    const name = (parts[parts.length - 1] || '').replace(/^\(\d+\)\s*/, '').trim();
    return name || 'Teams meeting';
  }

  /** Arms the bridge for a meeting (or a call Teams connected without our own answer detection
   * catching it) as soon as its toolbar appears, re-trying every scan until the bridge is actually up. */
  function checkMeetingJoin() {
    if (bridgeCallId || !callUiActive()) return;
    if (Date.now() - armRequestedAt < 5000) return; // already asked; give it time to land
    armRequestedAt = Date.now();
    send({ type: 'bridge-arm', caller: meetingLabel() });
  }

  function openBridge(callId) {
    closeBridgePort();
    bridgeCallId = callId;
    appMuted = false;
    reportedMute = null;
    syncCameraState(false); // a new call starts without video until the app sends its camera
    received = 0;
    reopenSince = 0;
    sawCallUi = false;
    callUiGoneAt = 0;
    packetsInAt = Date.now();
    connectBridge(callId);
  }

  /** (Re)opens the link to the background worker, which holds the connection to the server. */
  function connectBridge(callId) {
    try {
      bridgePort = chrome.runtime.connect({ name: 'bridge' });
    } catch { // the extension was reloaded: this copy of the script can't reach it any more
      pagePort.postMessage({ type: 'stop', callId, reason: 'The extension was reloaded.' });
      bridgePort = null;
      bridgeCallId = null;
      return;
    }
    bridgePort.onMessage.addListener((msg) => {
      if (msg.type === 'audio') {
        received++;
        const pcm = B.fromBase64(msg.data);
        measureAppAudio(pcm); // before it's handed over (the transfer empties it here)
        pagePort.postMessage({ type: 'audio', callId, pcm }, [pcm]);
      } else if (msg.type === 'connected') {
        reopenSince = 0;
      } else if (msg.type === 'mute') {
        appSetMute(!!msg.muted);
      } else if (msg.type === 'send-hold') {
        // The app's Send audio switch: the app stops sending; the page only shows it ("Your voice").
        pagePort.postMessage({ type: 'hold', callId, held: !!msg.held });
      } else if (msg.type === 'stop') {
        pagePort.postMessage({ type: 'stop', callId, reason: msg.reason });
      } else if (msg.type === 'ice-servers') {
        pagePort.postMessage({ type: 'config', options: { iceServers: msg.iceServers } });
      } else if (msg.type === 'video-offer' || msg.type === 'video-ice' || msg.type === 'video-stop') {
        // Camera control (see page-audio.js): just relay the signaling, opaque here.
        pagePort.postMessage({ ...msg, callId });
      } else if (msg.type === 'end-call') {
        hangUp(callId);
      }
    });
    // A deliberate end arrives as 'stop' first (bridgeCallId is cleared then). Without one, the
    // background worker went away (Chrome restarts it now and then): reopen and carry on with the
    // same call, keeping the bridge in the page running meanwhile. Give up after a minute.
    bridgePort.onDisconnect.addListener(() => {
      if (bridgeCallId !== callId) return;
      bridgePort = null;
      reopenSince ||= Date.now();
      if (Date.now() - reopenSince > REOPEN_FOR_MS) {
        pagePort.postMessage({ type: 'stop', callId, reason: 'Bridge closed.' });
        bridgeCallId = null;
        return;
      }
      setTimeout(() => { if (bridgeCallId === callId && !bridgePort) connectBridge(callId); }, 500);
    });
    bridgePort.postMessage({ type: 'start', callId, ...callers.get(callId), have: received, sent: 0 });
    reportedMute = null;
    syncMute(); // tells the app its (unmuted) state and unmutes Teams to match
  }

  pagePort.onmessage = ({ data }) => {
    switch (data.type) {
      case 'started':
        openBridge(data.callId);
        break;
      case 'note':
        // Worth knowing after the call (e.g. Teams switched media connections): goes to the server log.
        bridgePort?.postMessage({ type: 'note', message: data.message });
        break;
      case 'voice': // once a second during a bridged call: is the app's voice going into it? (side panel, toolbar icon)
        if (bridgeCallId !== data.callId) break;
        if (data.inPackets !== 0) packetsInAt = Date.now(); // null: not counted yet
        send(data);
        break;
      case 'stopped':
        send({ type: 'voice', callId: data.callId, ended: true });
        if (bridgeCallId === data.callId) {
          bridgePort?.postMessage({ type: 'stop', reason: data.reason });
          closeBridgePort();
        }
        break;
      case 'video-answer':
      case 'video-ice':
        // The page answered (or trickled ICE for) the operator's camera offer; send it on.
        if (bridgePort) bridgePort.postMessage(data);
        break;
      case 'video-state':
        syncCameraState(data.active);
        break;
    }
  };
  window.postMessage({ __tca: 'connect' }, '*', [pageChannel.port2]);

  // ---- Room passthrough: whether Teams should use this computer's own mic/speaker -----------
  // Just relayed to the page; see page-audio.js and panel.js/background.js for what it does.
  chrome.runtime.sendMessage({ type: 'get-room-passthrough' }).then((on) => {
    pagePort.postMessage({ type: 'passthrough', on: !!on });
  }).catch(() => {});

  // The bridge starts when a person answers: by pressing Teams' own accept button here, or by
  // clicking Answer in the local app (see 'remote-answer'), which arms it itself: the click the
  // extension then makes is untrusted, so it isn't counted twice.
  // Capture phase, because Teams removes the toast as soon as it handles the press. If Teams reacts
  // on pointerdown/pointerup and removes the button first, Chrome sends no click at all, so a press
  // on an accept button whose button is gone shortly after the release also counts as answering.
  const PRESS_GONE_MS = 300;
  let pressed = null; // { btn, caller } from the last trusted pointerdown on an accept button

  function acceptButtonCall(target) {
    const btn = target?.closest?.('button, [role="button"]');
    if (!btn) return null;
    const call = D.detectCalls(document)
      .find(c => [c.actions.audio, c.actions.video, c.actions.accept].includes(btn));
    return call ? { btn, caller: call.caller, ringId: tracked.get(call.container)?.ringId } : null;
  }

  function personAnswered({ caller, ringId }) {
    pressed = null;
    armRequestedAt = Date.now();
    send({ type: 'bridge-arm', caller, ringId });
  }

  document.addEventListener('pointerdown', (e) => {
    if (!e.isTrusted) return;
    pressed = acceptButtonCall(e.target);
  }, true);

  document.addEventListener('pointerup', (e) => {
    if (!e.isTrusted || !pressed) return;
    const press = pressed;
    setTimeout(() => { if (pressed === press && !press.btn.isConnected) personAnswered(press); }, PRESS_GONE_MS);
  }, true);

  document.addEventListener('click', (e) => {
    if (!e.isTrusted) return;
    const hit = acceptButtonCall(e.target);
    if (hit) personAnswered(hit);
    else pressed = null;
  }, true);

  chrome.runtime.onMessage.addListener((msg, _sender, sendResponse) => {
    if (msg.type === 'room-passthrough') {
      pagePort.postMessage({ type: 'passthrough', on: !!msg.on });
      return;
    }
    if (msg.type === 'bridge-arm') {
      // Sent to every frame: whichever frame holds the call's audio connection starts the bridge.
      callers.clear(); // only the latest answered call matters
      callers.set(msg.callId, { caller: msg.caller, ringId: msg.ringId });
      pagePort.postMessage({ type: 'arm', callId: msg.callId });
      return;
    }
    if (msg.type === 'remote-answer') {
      // The person at the local app pressed Answer/Decline for this ring. Only the frame showing it replies.
      const entry = [...tracked].find(([, t]) => t.ringId === msg.ringId);
      const call = entry && D.detectCalls(document).find(c => c.container === entry[0]);
      if (!call) return;
      if (msg.action !== 'decline') { armRequestedAt = Date.now(); send({ type: 'bridge-arm', caller: call.caller, ringId: msg.ringId }); } // arm before Teams connects
      sendResponse(perform(call, msg.action === 'decline' ? 'decline' : (msg.action || 'audio')) || { ok: false, message: 'Teams has no button for that.' });
    }
  });

  observer = new MutationObserver(scheduleScan);
  observer.observe(document.documentElement, {
    childList: true, subtree: true, attributes: true, attributeFilter: ['aria-label', 'hidden', 'style', 'class'],
  });
  poller = setInterval(scan, POLL_MS); // fallback if a change slips past the observer
  scan();
})();
