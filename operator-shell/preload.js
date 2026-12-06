const { contextBridge, ipcRenderer } = require('electron');

contextBridge.exposeInMainWorld('callBridgeSetup', {
  save: (config) => ipcRenderer.invoke('save-config', config),
  getConfig: () => ipcRenderer.invoke('get-config'),
  setOpenAtLogin: (value) => ipcRenderer.invoke('set-open-at-login', value),
  collapse: () => ipcRenderer.send('collapse-popup'),
});

// ---- Console page only (ring-triggered show, and settings as an overlay in the same window) -----
// setup.html is loaded as a local file; the live console is the remote page (http/https). Only the
// console needs these, so file:// (setup.html) is left untouched.
if (location.protocol !== 'file:') {
  function ready(fn) {
    if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', fn);
    else fn();
  }

  ready(() => {
    // ---- Show the window the moment a call rings or is active ----------------------------------
    // The console's own ring notification needs Notification permission, which this app's
    // auto-sign-in (main.js injects the token and reloads) never obtains: that only ever happened
    // inside the login form's submit handler, which this flow skips. Main.js now requests that
    // permission itself, but a tray popup is also hidden by default and only reappears on a click -
    // so without this, a ring could arrive with nothing on screen to show it. Watching the DOM
    // directly (not the page's own JS) works regardless of what world this script runs in.
    const ringsSection = document.getElementById('ringsSection');
    const activeSection = document.getElementById('active');
    function reportRinging() {
      const ringing = !!(ringsSection && !ringsSection.hidden) || !!(activeSection && !activeSection.hidden);
      ipcRenderer.send('ring-active', ringing);
    }
    const ringObserver = new MutationObserver(reportRinging);
    for (const el of [ringsSection, activeSection]) {
      if (el) ringObserver.observe(el, { attributes: true, attributeFilter: ['hidden'] });
    }
    reportRinging();

    // ---- Settings, as an overlay in this same window ---------------------------------------------
    // Built here instead of navigating to a separate settings page, so opening it never unloads the
    // console underneath: a live or ringing call stays visible and answerable while it's open.
    //
    // Styled like a patch panel on a phone switchboard, matching setup.html: a lamp + monospace
    // address readout instead of a plain title, monospace fields, a real toggle switch (its own child
    // span, not a ::after - see below). Every element is styled via its .style property, never a
    // <style> tag or style="" markup: the server sends `Content-Security-Policy: default-src 'self'`
    // with no style-src exception, so a <style> tag (even inside a shadow root - CSP isn't bypassed by
    // shadow DOM) is silently dropped. That's what made the first attempts render as unstyled,
    // top-left, un-centered content instead of a modal - confirmed by testing in a live copy of this
    // page before settling on this approach. CSSOM property writes (el.style.x = ...) are not subject
    // to that restriction, which is also why the switch's knob is a real element, not a ::after.
    const DARK = matchMedia('(prefers-color-scheme: dark)').matches;
    const fg = DARK ? '#eceeef' : '#15171a';
    const muted = DARK ? '#868d95' : '#5b6269';
    const line = DARK ? '#2c3036' : '#d7dbe0';
    const field = DARK ? '#121417' : '#f4f5f7';
    const card = DARK ? '#15171a' : '#ffffff';
    const amber = '#e8a33d';
    const green = DARK ? '#3fae6a' : '#1f8a4c';
    const danger = DARK ? '#d8574b' : '#c0392b';
    const MONO = 'ui-monospace, SFMono-Regular, Menlo, Consolas, monospace';
    const SANS = "-apple-system, 'Segoe UI', system-ui, sans-serif";
    const FONT = `13px/1.45 ${SANS}`;

    function el(tag, style, props) {
      const node = document.createElement(tag);
      if (style) node.style.cssText = style;
      if (props) Object.assign(node, props);
      return node;
    }
    function hoverable(node, base, hover) {
      node.style.cssText += `;${base}`;
      node.addEventListener('mouseenter', () => { node.style.cssText += `;${hover}`; });
      node.addEventListener('mouseleave', () => { node.style.cssText += `;${base}`; });
    }

    const host = document.createElement('div');
    host.style.cssText = 'all:initial; position:fixed; inset:0; width:0; height:0; z-index:2147483647;';
    document.body.appendChild(host);
    const root = host.attachShadow({ mode: 'closed' });

    // Fixed-position buttons, always visible, top-right of the window: the window no longer hides
    // itself on blur (see main.js), so this collapse button is the only way to fold it back to just
    // the tray icon, and the settings gear sits next to it. Lined up with the console's own header
    // row (its Connection/Microphone buttons, further right in that same row) instead of guessing
    // pixel offsets: the console's own button is measured below (getBoundingClientRect, in the same
    // fixed/viewport coordinate space) and these buttons copy its exact top and size, since the
    // row's actual height depends on the title's rendered line height, not just the button's own —
    // a hardcoded top drifted a few px off in testing. Positioned just left of it with a matching
    // 8px gap, so all four read as one row. (Its right edge sits at the window's own right edge
    // minus the console's 12px side padding; see server/public/console.css's `main` rule.)
    const headerBtn = document.getElementById('connectionBtn');
    const headerRect = headerBtn.getBoundingClientRect();
    const SIZE = Math.round(headerRect.height);
    const TOP = Math.round(headerRect.top);
    const GAP = 8;
    // Collapse sits past microphone, the row's own rightmost button - but console.css's `main` fills
    // the window's full width (max-width:420px == this window's own width), leaving no room there at
    // all: a fixed-position button placed past it simply rendered outside the window's right edge
    // (clipped/off-screen), not "to the right of mic" as intended. Reserving space on the header
    // row (`.top`) alone - not `main` itself, which an earlier version of this shrank, dragging every
    // panel below it (the login card, Connect button, everything) left with it and leaving a bare
    // strip down the whole right edge - shrinks only that one row, flush to the left, freeing exactly
    // one button's width + gap next to it without disturbing the rest of the page's own width.
    const topRow = document.querySelector('.top');
    if (topRow) {
      topRow.style.marginRight = `${SIZE + GAP}px`;
    }
    // Drawn as inline SVG (stroke paths, viewBox 0 0 20 20), not text glyphs: the console's own
    // connection/microphone icons (server/public/index.html's #ic-plug/#ic-mic) are built the same
    // way, and a plain '⚙'/'↓' character rendered inconsistently with them (notably the gear, which
    // some fonts barely draw at this size) - this keeps all four buttons reading as one icon set.
    // A plain chevron, not a full arrow (shaft + head): at this button's small size, a shaft line
    // stacked under the arrowhead read as a muddy blob rather than a clear "collapse" symbol.
    const ICON_DOWN = '<path d="M5.5 8l4.5 4.5L14.5 8"/>';
    const ICON_GEAR = '<circle cx="10" cy="10" r="2.6"/><path d="M10 2.2v2.3M10 15.5v2.3M4.4 4.4l1.6 1.6M14 14l1.6 1.6M2.2 10h2.3M15.5 10h2.3M4.4 15.6L6 14M14 6l1.6-1.6"/>';
    function cornerButton(right, titleText, iconPaths) {
      // outline:none - without it, a focused button (e.g. right after a click) draws Chromium's
      // default focus-visible ring in the OS accent color instead of this button's own hover/press
      // styling; on a machine with an amber accent that read as a stray orange ring around the icon.
      // background/border match the console's own .icon-btn exactly (var(--card)/var(--line) there)
      // so all four header buttons read as one consistent set instead of two different styles.
      const btn = el('button', `
        position:fixed; top:${TOP}px; right:${right}px; width:${SIZE}px; height:${SIZE}px; pointer-events:auto;
        border-radius:50%; border:1px solid ${line}; background:${card};
        color:${fg}; display:flex; align-items:center; justify-content:center; cursor:pointer;
        font:${FONT}; transition:border-color .12s ease; padding:0; outline:none;
      `, { title: titleText });
      // fill/stroke set as SVG presentation attributes, not a style="" string: this page's CSP
      // (default-src 'self', no style-src exception) silently drops style="" on elements parsed from
      // innerHTML the same way it drops <style> tags (see the settings-card comment above) - with no
      // style applied at all, these icons fell back to the SVG default (solid black fill, no stroke),
      // rendering the gear as a plain filled dot and the chevron as a filled wedge instead of an
      // outline. Presentation attributes aren't CSS and aren't subject to that restriction.
      const svg = document.createElementNS('http://www.w3.org/2000/svg', 'svg');
      svg.setAttribute('viewBox', '0 0 20 20');
      svg.setAttribute('width', '17');
      svg.setAttribute('height', '17');
      svg.setAttribute('fill', 'none');
      svg.setAttribute('stroke', 'currentColor');
      svg.setAttribute('stroke-width', '1.6');
      svg.setAttribute('stroke-linecap', 'round');
      svg.setAttribute('stroke-linejoin', 'round');
      svg.innerHTML = iconPaths;
      btn.appendChild(svg);
      hoverable(btn, '', `border-color:${muted};`);
      return btn;
    }
    // `right` (CSS) for settings, placed immediately left of the console's own row, i.e. its right
    // edge sitting GAP px left of that row's left edge (headerRect.left) - so reading left-to-right:
    // settings, [the console's own] connection, microphone, then collapse at the far right of all
    // four (past microphone, the row's own rightmost button), not bunched in with settings.
    // Re-measured after the margin reservation above, which shifts connection/microphone left -
    // using the pre-shrink headerRect here placed settings exactly on top of (hiding) connection.
    const headerRectAfter = headerBtn.getBoundingClientRect();
    const nextToRow = Math.round(window.innerWidth - headerRectAfter.left) + GAP;
    const toggle = cornerButton(nextToRow, 'Settings', ICON_GEAR);
    const micRect = document.getElementById('microphoneBtn').getBoundingClientRect();
    const farRight = Math.round(window.innerWidth - micRect.right) - GAP - SIZE;
    const collapseBtn = cornerButton(farRight, 'Collapse to tray icon', ICON_DOWN);
    collapseBtn.addEventListener('click', () => ipcRenderer.send('collapse-popup'));

    const overlay = el('div', `
      position:fixed; inset:0; display:none; pointer-events:none;
      align-items:flex-start; justify-content:center; background:rgba(15,15,17,0);
      transition:background .15s ease;
    `);

    const cardEl = el('div', `
      margin-top:54px; width:calc(100% - 40px); max-width:340px; box-sizing:border-box;
      background:${card}; color:${fg}; border:1px solid ${line};
      box-shadow:0 16px 40px rgba(0,0,0,.45); padding:18px 18px 16px; font:${FONT};
      transform:translateY(-6px); opacity:0; transition:transform .15s ease, opacity .15s ease;
    `);

    // Lamp + monospace address readout, same device as setup.html's status line, instead of a plain
    // title: it reports what's actually configured, not just a label for the fields below.
    const lamp = el('span', `width:8px; height:8px; border-radius:50%; background:${muted}; flex:none; transform:translateY(-1px); transition:background .2s ease, box-shadow .2s ease;`);
    const hostReadout = el('span', `font:13px/1.3 ${MONO}; letter-spacing:.01em;`);
    const readoutRow = el('div', 'display:flex; align-items:baseline; gap:9px; margin:0 0 2px;');
    readoutRow.append(lamp, hostReadout);
    const detail = el('div', `margin:0 0 14px 17px; color:${muted}; font-size:12px; min-height:15px;`);

    function setLamp(state) {
      const color = state === 'connected' ? green : (state === 'error' ? danger : muted);
      lamp.style.background = color;
      lamp.style.boxShadow = state === 'off' ? 'none' : `0 0 7px 1px ${color}b3`;
      detail.style.color = state === 'error' ? danger : muted;
    }

    const rule1 = el('hr', `border:none; border-top:1px solid ${line}; margin:0 0 16px;`);

    function field_(labelText, inputType) {
      const wrap = el('div', 'margin-bottom:14px;');
      const label = el('label', `display:block; font-size:11.5px; color:${muted}; margin-bottom:6px;`, { textContent: labelText });
      const input = el('input', `
        width:100%; box-sizing:border-box; padding:8px 10px; border-radius:3px;
        border:1px solid ${line}; background:${field}; color:${fg}; font:13px/1.3 ${MONO};
      `, { type: inputType, autocomplete: 'off', spellcheck: false });
      input.addEventListener('focus', () => { input.style.borderColor = green; });
      input.addEventListener('blur', () => { input.style.borderColor = line; });
      wrap.append(label, input);
      return { wrap, input };
    }

    const urlField = field_('Server address', 'text');
    const tokenField = field_('Operator token', 'password');

    const showBtn = el('button', `
      flex:none; padding:0 12px; border-radius:3px; border:1px solid ${line};
      background:transparent; color:${muted}; cursor:pointer; font:12px ${SANS};
    `, { type: 'button', textContent: 'Show' });
    const tokenRow = el('div', 'display:flex; gap:6px;');
    tokenField.input.style.cssText += 'flex:1; min-width:0;';
    tokenRow.append(tokenField.input, showBtn);
    tokenField.wrap.replaceChildren(tokenField.wrap.firstChild, tokenRow);

    const errorLine = el('div', `color:${danger}; min-height:15px; margin:-6px 0 8px; font-size:12px;`);

    const rule2 = el('hr', `border:none; border-top:1px solid ${line}; margin:4px 0 16px;`);

    // A real toggle switch (not a checkbox): the knob is its own child span, since CSP (see above)
    // rules out a ::after pseudo-element here.
    const switchKnob = el('span', `
      position:absolute; top:2px; left:2px; width:15px; height:15px; border-radius:50%;
      background:${card}; transition:transform .15s ease;
    `);
    const loginSwitch = el('button', `
      position:relative; width:34px; height:19px; flex:none; border-radius:10px;
      background:${line}; border:none; cursor:pointer; padding:0; transition:background .15s ease;
    `, { type: 'button', role: 'switch', 'aria-pressed': 'false' });
    loginSwitch.appendChild(switchKnob);
    function setSwitch(on) {
      loginSwitch.setAttribute('aria-pressed', String(on));
      loginSwitch.style.background = on ? green : line;
      switchKnob.style.transform = on ? 'translateX(15px)' : 'translateX(0)';
    }
    const loginLabel = el('label', `font-size:12.5px; color:${fg};`, { textContent: 'Start Top Handler when Windows starts' });
    const loginRow = el('div', 'display:flex; align-items:center; justify-content:space-between; gap:12px; margin:0 0 4px;');
    loginRow.append(loginLabel, loginSwitch);

    const status = el('div', `min-height:16px; margin:14px 0 2px; font:${FONT};`);

    const closeBtn = el('button', `
      padding:7px 14px; border-radius:3px; cursor:pointer; font:600 13px/1.3 ${SANS};
      border:1px solid ${line}; background:none; color:${fg};
    `, { type: 'button', textContent: 'Close' });
    hoverable(closeBtn, '', `background:${DARK ? 'rgba(255,255,255,.08)' : 'rgba(0,0,0,.06)'};`);

    const saveBtn = el('button', `
      padding:7px 14px; border-radius:3px; cursor:pointer; font:600 13px/1.3 ${SANS};
      border:none; background:${green}; color:#fff;
    `, { type: 'button', textContent: 'Save' });
    hoverable(saveBtn, '', `filter:brightness(1.1);`);

    const actions = el('div', 'display:flex; justify-content:flex-end; gap:8px; margin-top:4px;');
    actions.append(closeBtn, saveBtn);

    cardEl.append(readoutRow, detail, rule1, urlField.wrap, tokenField.wrap, errorLine, rule2, loginRow, status, actions);
    overlay.appendChild(cardEl);
    root.append(toggle, collapseBtn, overlay);

    async function openSettings() {
      try {
        const config = await ipcRenderer.invoke('get-config');
        urlField.input.value = config.serverUrl || '';
        tokenField.input.value = config.token || '';
        setSwitch(!!config.openAtLogin);
        if (config.serverUrl) {
          hostReadout.textContent = new URL(config.serverUrl).host;
          setLamp('connected');
          detail.textContent = 'Connected.';
        } else {
          hostReadout.textContent = '';
          setLamp('off');
          detail.textContent = 'Enter the server address and operator token.';
        }
      } catch { /* leave fields blank */ }
      errorLine.textContent = '';
      status.textContent = '';
      overlay.style.display = 'flex';
      overlay.style.pointerEvents = 'auto';
      // Two steps so the transition actually animates from the initial state set above.
      requestAnimationFrame(() => {
        overlay.style.background = 'rgba(15,15,17,.5)';
        cardEl.style.transform = 'translateY(0)';
        cardEl.style.opacity = '1';
      });
      urlField.input.focus();
    }
    function closeSettings() {
      overlay.style.background = 'rgba(15,15,17,0)';
      overlay.style.pointerEvents = 'none';
      cardEl.style.transform = 'translateY(-6px)';
      cardEl.style.opacity = '0';
      setTimeout(() => { overlay.style.display = 'none'; }, 150);
    }
    function isOpen() { return overlay.style.display === 'flex'; }
    function toggleSettings() { (isOpen() ? closeSettings : openSettings)(); }

    toggle.addEventListener('click', toggleSettings);
    closeBtn.addEventListener('click', closeSettings);
    overlay.addEventListener('mousedown', (e) => { if (e.target === overlay) closeSettings(); });
    host.addEventListener('keydown', (e) => { if (e.key === 'Escape') closeSettings(); });

    showBtn.addEventListener('click', () => {
      const show = tokenField.input.type === 'password';
      tokenField.input.type = show ? 'text' : 'password';
      showBtn.textContent = show ? 'Hide' : 'Show';
    });
    loginSwitch.addEventListener('click', () => {
      const next = loginSwitch.getAttribute('aria-pressed') !== 'true';
      setSwitch(next);
      ipcRenderer.invoke('set-open-at-login', next);
    });
    saveBtn.addEventListener('click', async () => {
      status.textContent = '';
      errorLine.textContent = '';
      try {
        // Only actually navigates (a full page load) when the server URL changed; a token-only
        // change applies immediately either way - see the comment on save-config in main.js.
        const result = await ipcRenderer.invoke('save-config', { serverUrl: urlField.input.value.trim(), token: tokenField.input.value.trim() });
        if (result?.reloaded) return;
        setLamp('connected');
        detail.textContent = 'Connected.';
        status.style.color = green;
        status.textContent = 'Saved and applied.';
      } catch (err) {
        setLamp('error');
        detail.textContent = 'Could not save.';
        errorLine.textContent = err?.message || 'Could not save.';
      }
    });

    ipcRenderer.on('toggle-settings', toggleSettings);
  });
}
