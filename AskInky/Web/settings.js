/* Part of Red Ink (Ask Inky). Copyright (c) LawDigital AG, Switzerland.
 * File: settings.js
 * Purpose: Embedded desktop web user interface behavior.
 * License: Red Ink License; third-party attribution in embedded LICENSE.txt.
 */
(() => {
    'use strict';
    const ui = window.redInkUi;
    const $ = id => document.getElementById(id);
    let ready = false, busy = false, recording = false, recordingOcr = false, apiChanged = false, registered = false;
    let registeredUser = '', savedOrigin = '', language = 'de', bundles = {}, probe = null, registryManaged = false;
    // 2.1.13 (BUG-11908): 'Testen' without a sign-in says so and offers the sign-in (never asks for an API key).
    let apiKeyStored = false, wantSignIn = false;
    // 2.1.19 W945: the last 'Testen' failed (no probe answer) -> red dot + readable note.
    let lastAction = '', testFailed = false, testFailedText = '';
    function notSignedIn() { return !registered && !apiKeyStored && !$('settings-helper-apikey').value.trim() && !isLocal($('settings-helper-url').value); }
    const editable = Array.from(document.querySelectorAll('input, textarea, select, button'));
    let savedModel = '';
    const keyOptions = [];
    for (let k = 65; k <= 90; k++) keyOptions.push([k, String.fromCharCode(k)]);
    for (let k = 48; k <= 57; k++) keyOptions.push([k, String.fromCharCode(k)]);
    for (let n = 1; n <= 24; n++) if (n !== 12) keyOptions.push([111 + n, `F${n}`]);
    for (const [key, text] of keyOptions) { $('hotkey-key').add(new Option(text, String(key))); $('ocr-hotkey-key').add(new Option(text, String(key))); }
    function rebuildModels(models, error) {
        const selector = $('settings-model');
        const wanted = modelValue();
        selector.replaceChildren();
        selector.add(new Option(ui.t('desktop.defaultModel'), ''));
        const seen = new Set(['']);
        for (const entry of Array.isArray(models) ? models : []) {
            const id = String(entry.id || '').trim();
            if (!id || id.length > 256 || seen.has(id)) continue;
            seen.add(id);
            const label = String(entry.name || id).trim();
            selector.add(new Option(label && label !== id ? `${label} (${id})` : id, id));
        }
        selector.add(new Option(ui.t('desktop.customModel'), '__custom__'));
        if (wanted && !seen.has(wanted)) {
            selector.value = '__custom__';
            $('settings-model-custom').value = wanted;
        } else selector.value = wanted;
        showCustomModel();
        $('model-status').textContent = error ? ui.t('desktop.modelsUnavailable') : ui.t('desktop.modelsLoaded');
    }
    function modelValue() {
        return $('settings-model').value === '__custom__' ? $('settings-model-custom').value.trim() : $('settings-model').value;
    }
    function showCustomModel() {
        $('settings-model-custom').hidden = $('settings-model').value !== '__custom__';
    }
    function ocrShortcut() {
        return { modifiers: ($('ocr-hotkey-ctrl').checked ? 2 : 0) | ($('ocr-hotkey-shift').checked ? 4 : 0) | ($('ocr-hotkey-alt').checked ? 1 : 0), key: Number($('ocr-hotkey-key').value) };
    }
    function ocrShortcutText() {
        const {modifiers, key} = ocrShortcut();
        return [(modifiers & 2) ? 'Ctrl' : '', (modifiers & 4) ? 'Shift' : '', (modifiers & 1) ? 'Alt' : '', keyOptions.find(x => x[0] === key)?.[1]].filter(Boolean).join(' + ');
    }
    function setOcrShortcut(modifiers, key) {
        $('ocr-hotkey-ctrl').checked = !!(modifiers & 2);
        $('ocr-hotkey-shift').checked = !!(modifiers & 4);
        $('ocr-hotkey-alt').checked = !!(modifiers & 1);
        $('ocr-hotkey-key').value = String(key);
        $('ocr-hotkey-display').value = ocrShortcutText();
    }
    function origin(raw) {
        try {
            let text = raw.trim() || 'http://localhost';
            if (!/^[a-z][a-z0-9+.-]*:\/\//i.test(text)) {
                const host = new URL('http://' + text).hostname.toLowerCase();
                const local = host === 'localhost' || host === '[::1]' || /^127\.(\d+\.){2}\d+$/.test(host);
                text = (local ? 'http://' : 'https://') + text;
            }
            return new URL(text).origin;
        } catch { return ''; }
    }
    function isLocal(raw) {
        try {
            const host = new URL(origin(raw)).hostname.toLowerCase();
            return host === 'localhost' || host === '[::1]' || /^127\.(\d+\.){2}\d+$/.test(host);
        } catch { return false; }
    }
    function shortcut() {
        const modifiers = ($('hotkey-ctrl').checked ? 2 : 0) | ($('hotkey-shift').checked ? 4 : 0) | ($('hotkey-alt').checked ? 1 : 0);
        return { modifiers, key: Number($('hotkey-key').value) };
    }
    function shortcutText() {
        const { modifiers, key } = shortcut();
        return [(modifiers & 2) ? 'Ctrl' : '', (modifiers & 4) ? 'Shift' : '', (modifiers & 1) ? 'Alt' : '', keyOptions.find(x => x[0] === key)?.[1]].filter(Boolean).join(' + ');
    }
    function setShortcut(modifiers, key) {
        $('hotkey-ctrl').checked = !!(modifiers & 2);
        $('hotkey-shift').checked = !!(modifiers & 4);
        $('hotkey-alt').checked = !!(modifiers & 1);
        $('hotkey-key').value = String(key);
        $('hotkey-display').value = shortcutText();
    }
    function setRecording(active) {
        recording = active && ready && !busy;
        $('hotkey-display').classList.toggle('recording', recording);
        $('hotkey-display').value = recording ? ui.t('desktop.recording') : shortcutText();
        ui.post('recording', { active: recording, target: 'text' });
    }
    function state() {
        for (const el of editable) el.disabled = !ready || busy;
        const locked = registryManaged && !$('settings-ignore-registry-link').checked;
        for (const id of ['settings-helper-url', 'settings-helper-apikey', 'settings-license-user', 'settings-registration-link']) $(id).disabled = !ready || busy || locked;
        $('btn-register-device').disabled = !ready || busy || locked || !$('settings-registration-link').value.trim();
        $('btn-unregister-device').disabled = !ready || busy || locked || !registered;
        $('settings-registry-managed-hint').hidden = !locked;
        document.body.classList.toggle('is-busy', busy);
        document.querySelector('main').setAttribute('aria-busy', String(busy));
        signInState();
    }
    function licenseText() {
        if (probe && !probe.authorized && notSignedIn()) return ui.t('settings.notSignedIn');
        // 2.1.16 (W914, BUG-13970): refusals of /config name the HTTP status.
        return probe && probe.licenseKey ? ui.t(probe.licenseKey).replace('{product}', probe.licenseProduct || '').replace('{status}', String(probe.httpStatus || '?')) : ui.t('desktop.licenseUnknown');
    }
    // 2.1.19 W945 (DARO UID 2309, BUG-14680/14681): "Verbunden" + green only when the Helper accepts this PC's sign-in.
    // Reachable but sign-in missing/refused = amber "Server erreichbar · Anmeldung nötig"; test failed = red. The
    // result is repeated in a readable note right below the line (not only in the small footer).
    function signInProblem() {
        return !!probe && !probe.authorized && (notSignedIn() || probe.licenseKey === 'desktop.deviceRejected' || probe.licenseKey === 'desktop.signInLimited');
    }
    // W945 round 2 (check F2): a failed test belongs to the address/key it was made with.
    function clearTestFailure() { testFailed = false; testFailedText = ''; lastAction = ''; }
    function connectionLevel() {
        if (probe) return probe.authorized ? 'ok' : signInProblem() ? 'warn' : 'error';
        return testFailed ? 'error' : '';
    }
    function connectionStatus() {
        $('connection-state').removeAttribute('data-text');
        $('connection-dot').className = 'connection-dot';
        const level = connectionLevel();
        const version = probe && probe.version ? ' · ' + probe.version : '';
        const note = $('connection-note');
        note.className = 'connection-note';
        if (level === 'ok') {
            $('connection-state').textContent = ui.t('desktop.connected') + version;
            note.textContent = ui.t('settings.connectedReady');
        } else if (level === 'warn') {
            $('connection-state').textContent = ui.t('settings.reachableSignIn');
            note.textContent = licenseText();
        } else if (level === 'error') {
            $('connection-state').textContent = probe ? ui.t('settings.reachableRefused') + version : ui.t('settings.notReachable');
            note.textContent = probe ? licenseText() : (testFailedText || ui.t('settings.notReachable'));
        } else {
            $('connection-state').textContent = ui.t('desktop.notTested');
        }
        if (level) { $('connection-dot').classList.add('level-' + level); note.classList.add('level-' + level); }
        note.hidden = !level;
        $('connection-dot').title = $('connection-state').textContent;
        $('license-status').textContent = probe ? licenseText() : ui.t('desktop.licenseUnknown');
    }
    function registrationStatus() {
        const changed = origin($('settings-helper-url').value) !== savedOrigin;
        if (changed && savedOrigin) $('registration-state').textContent = ui.t('desktop.serverChanged');
        else if (registered) $('registration-state').textContent = ui.t('settings.deviceRegisteredAs').replace('{user}', registeredUser);
        else $('registration-state').textContent = ui.t(isLocal($('settings-helper-url').value) ? 'desktop.localRegistration' : 'settings.deviceNotRegistered');
    }
    // 2.1.25 W1040: says that the text in the field is the unchanged default (it is English for every language).
    let defaultPrompt = '';
    function systemPromptState() {            // one hint at a time: about the default text, else about an own instruction
    const isDefault = Boolean(defaultPrompt) && $('system-prompt').value === defaultPrompt;
    $('system-prompt-default').hidden = !isDefault;
    $('system-prompt-effect').hidden = isDefault;
  }
    let appVersion = '', lastUpdateCheck = 0;
    function versionLine() {
        const time = lastUpdateCheck ? new Date(lastUpdateCheck).toLocaleString(language === 'en' ? 'en-GB' : language, { dateStyle: 'medium', timeStyle: 'short' }) : '';
        $('app-version').textContent = appVersion ? ui.t('desktop.version').replace('{version}', appVersion) : '';
        $('last-update-check').textContent = !appVersion ? '' : time ? ui.t('desktop.lastUpdateCheck').replace('{time}', time) : ui.t('desktop.neverChecked');
    }
    function preview() {
        language = $('language-select').value;
        ui.preferences({ strings: bundles[language], language, darkMode: $('dark-mode-toggle').checked, fontSize: Number($('font-size').value) });
        $('font-size-value').textContent = `${$('font-size').value} px`;
        $('temperature-value').textContent = (Number($('temperature').value) / 100).toLocaleString(language, { maximumFractionDigits: 2 });
        $('settings-llm-debug-panel').hidden = !$('settings-show-llm-debug').checked;
        $('hotkey-display').value = recording ? ui.t('desktop.recording') : shortcutText();
        $('ocr-hotkey-display').value = recordingOcr ? ui.t('desktop.recording') : ocrShortcutText();
        connectionStatus(); registrationStatus(); versionLine();
        ui.post('preview', { language });
    }
    function values() {
        const key = shortcut();
        return {
            helperUrl: $('settings-helper-url').value, apiKey: $('settings-helper-apikey').value, apiKeyChanged: apiChanged,
            licenseUser: $('settings-license-user').value, language: $('language-select').value,
            ignoreRegistryHelperLink: $('settings-ignore-registry-link').checked,
            darkMode: $('dark-mode-toggle').checked, fontSize: Number($('font-size').value), temperature: Number($('temperature').value) / 100,
            model: modelValue(), systemPrompt: $('system-prompt').value, showLlmDebug: $('settings-show-llm-debug').checked, enableReplace: $('settings-enable-replace').checked, startWithWindows: $('settings-start-with-windows').checked,
            hotkeyModifiers: key.modifiers, hotkeyKey: key.key, ocrHotkeyModifiers: ocrShortcut().modifiers, ocrHotkeyKey: ocrShortcut().key
        };
    }
    function commit(action) {
        if (!ready || busy) return;
        const candidate = values();
        if (!(candidate.hotkeyModifiers & 3) || !keyOptions.some(x => x[0] === candidate.hotkeyKey)) {
            ui.status(ui.t('desktop.invalidShortcut'), true); return;
        }
        if (!(candidate.ocrHotkeyModifiers & 3) || !keyOptions.some(x => x[0] === candidate.ocrHotkeyKey) || (candidate.ocrHotkeyModifiers === candidate.hotkeyModifiers && candidate.ocrHotkeyKey === candidate.hotkeyKey)) { ui.status(ui.t('desktop.invalidShortcut'), true); return; }
        if (action === 'register' && !$('settings-registration-link').value.trim()) {
            ui.status(ui.t('settings.registrationLinkMissing'), true); return;
        }
        setRecording(false);
        lastAction = action;
        if (action === 'test') { testFailed = false; testFailedText = ''; }
        busy = true; state();
        ui.status(action === 'test' ? ui.t('desktop.testing') : action === 'register' ? ui.t('settings.registrationInProgress') : '');
        ui.post(action, { values: candidate, ...(action === 'register' ? { link: $('settings-registration-link').value.trim() } : {}) });
    }

    // P18 W415: Lesedienst (released folders). Changes apply at once; the host shows the native folder dialog.
    function renderLesedienst(view) {
        const section = document.getElementById('lesedienst-section');
        if (!section || !view) return;
        document.getElementById('lesedienst-enabled').checked = view.enabled !== false;
        document.getElementById('lesedienst-state').textContent = view.stateText || '';
        document.getElementById('lesedienst-state').title = view.detail || '';
        renderLesedienstShares(view);
        const list = document.getElementById('lesedienst-folders');
        list.replaceChildren();
        if (!view.folders || !view.folders.length) { const li = document.createElement('li'); li.textContent = ui.t('lesedienst.none'); list.append(li); return; }
        for (const f of view.folders) {
            const li = document.createElement('li');
            const name = document.createElement('span'); name.className = 'lesedienst-name'; name.textContent = f.label;
            const write = document.createElement('label'); const box = document.createElement('input'); box.type = 'checkbox'; box.checked = !!f.writable;
            box.addEventListener('change', () => ui.post('lesedienstWritable', { id: f.id, value: box.checked }));
            write.append(box, ' ', ui.t('lesedienst.writable'));
            const remove = document.createElement('button'); remove.type = 'button'; remove.className = 'action-btn-link'; remove.textContent = ui.t('lesedienst.remove');
            remove.addEventListener('click', () => ui.post('lesedienstRemove', { id: f.id }));
            const path = document.createElement('span'); path.className = 'lesedienst-path'; path.textContent = f.path;
            li.append(name, write, remove, path); list.append(li);
        }
    }
    // P18 W418: who else may use this PC (shares set up in the online chat or by the administration).
    function renderLesedienstShares(view) {
        const others = document.getElementById('lesedienst-others');
        if (!others) return;
        others.checked = view.allowOthers !== false;
        const list = document.getElementById('lesedienst-shares');
        list.replaceChildren();
        const shares = view.shares || [];
        if (!shares.length) { const li = document.createElement('li'); li.textContent = ui.t('lesedienst.shareNone'); list.append(li); return; }
        for (const s of shares) {
            const li = document.createElement('li');
            const name = document.createElement('span'); name.className = 'lesedienst-name';
            name.textContent = (s.kind === 'group' ? ui.t('lesedienst.shareGroup') + ' ' : '') + (s.name || '?');
            const info = document.createElement('span'); info.className = 'lesedienst-path';
            info.textContent = ui.t(s.mode === 'READ_WRITE' ? 'lesedienst.shareRW' : 'lesedienst.shareRO') + ' · ' + ui.t(s.unsaved ? 'lesedienst.shareUnsaved' : (s.state === 'ACTIVE' ? 'lesedienst.shareActive' : 'lesedienst.sharePending')) + (s.by === 'admin' ? ' · ' + ui.t('lesedienst.shareByAdmin') : '');
            li.append(name);
            if (s.state !== 'ACTIVE') { const ok = document.createElement('button'); ok.type = 'button'; ok.className = 'action-btn-small'; ok.textContent = ui.t('lesedienst.shareApprove'); ok.addEventListener('click', () => ui.post('lesedienstShareApprove', { id: s.id })); li.append(ok); }
            const no = document.createElement('button'); no.type = 'button'; no.className = 'action-btn-link'; no.textContent = ui.t('lesedienst.shareRemove');
            no.addEventListener('click', () => ui.post('lesedienstShareRefuse', { id: s.id }));
            li.append(no, info); list.append(li);
        }
    }
    document.getElementById('lesedienst-others').addEventListener('change', e => ui.post('lesedienstAllowOthers', { value: e.target.checked }));
    document.getElementById('lesedienst-enabled').addEventListener('change', e => ui.post('lesedienstEnabled', { value: e.target.checked }));
    document.getElementById('btn-lesedienst-add-write').addEventListener('click', () => ui.post('lesedienstAdd', { value: true }));
    document.getElementById('btn-lesedienst-add-read').addEventListener('click', () => ui.post('lesedienstAdd', { value: false }));
    ui.on(message => {
        switch (message.type) {
            case 'settings': {
                const v = message.values;
                bundles = message.bundles; language = message.language;
                ui.preferences(message);
                $('language-select').value = language;
                $('dark-mode-toggle').checked = v.darkMode;
                $('settings-helper-url').value = v.helperUrl;
                $('settings-helper-apikey').value = v.apiKey;
                $('settings-helper-apikey').placeholder = v.apiKeyReadable ? '' : ui.t('desktop.keyUnreadable');
        apiKeyStored = !!v.apiKey || !v.apiKeyReadable;
        // 2.1.13 (BUG-11909): the API key sits under 'Experten'; it opens by itself only when a key is set.
        $('settings-experts').open = apiKeyStored;
                $('settings-license-user').value = v.licenseUser;
                $('font-size').value = v.fontSize;
                $('temperature').value = Math.round(v.temperature * 100);
                $('system-prompt').value = v.systemPrompt;
                defaultPrompt = v.defaultSystemPrompt || ''; systemPromptState();
                appVersion = message.version || ''; lastUpdateCheck = message.lastUpdateCheck || 0;
                savedModel = v.model || '';
                rebuildModels([], false);
                if (savedModel) { $('settings-model').value = '__custom__'; $('settings-model-custom').value = savedModel; showCustomModel(); }
                $('settings-show-llm-debug').checked = v.showLlmDebug;
                $('settings-enable-replace').checked = !!v.enableReplace;
                $('settings-start-with-windows').checked = v.startWithWindows !== false;
                $('settings-ignore-registry-link').checked = !!v.ignoreRegistryHelperLink;
                registryManaged = !!v.registryManaged;
                $('debug-sent').textContent = message.debugSent || '';
                $('debug-received').textContent = message.debugReceived || '';
                registered = v.registered; registeredUser = v.userId; savedOrigin = origin(v.helperUrl);
                apiChanged = false; recording = false; probe = null; clearTestFailure();
                setShortcut(v.hotkeyModifiers, v.hotkeyKey);
                setOcrShortcut(v.ocrHotkeyModifiers, v.ocrHotkeyKey);
                renderLesedienst(message.lesedienst);
                ready = true; preview(); state();
                // 2.0.4 (DARO UID 577): guided first-run sign-in shows only the sign-in steps.
                welcome = !!message.welcome; document.body.classList.toggle('welcome', welcome);
                if (welcome) { $('cancel-settings').textContent = ui.t('welcome.later'); $('signin-email').focus(); }
                $('registration-setup-help').hidden = !message.needsRegistration;
                $('settings-registration-link').classList.toggle('registration-needs-input', !!message.needsRegistration);
                if (message.needsRegistration) {
                    const linkField = $('settings-registration-link');
                    linkField.scrollIntoView({ block: 'center' });
                    linkField.focus({ preventScroll: true });
                } else ui.post('loadModels', { values: values() });
                requestSignInOffer();
                ui.status(message.feedback || (message.needsRegistration ? ui.t('settings.initialSetupInstruction') : ''), !!message.failure);
                break;
            }
            case 'lesedienst': renderLesedienst(message.lesedienst); break;
            case 'busy': busy = !!message.busy; state(); break;
            case 'error': busy = false; if (lastAction === 'test') { probe = null; testFailed = true; testFailedText = message.message || ''; connectionStatus(); } lastAction = ''; ui.status(message.message, true); $('status').classList.remove('important'); if (offer.discover || (!offer.mailPairing && !offer.microsoft)) { linkFallback = true; signInState(); } state(); break;
            case 'requestOffer': requestSignInOffer(); break;
            case 'signInSucceeded': {
                // 2.0.4: clear success state; the host saves everything and opens the question window by itself.
                signing = false; succeeded = true; $('signin-code').hidden = true;
                const box = $('signin-success'); box.textContent = '';
                const head = document.createElement('strong'); head.textContent = ui.t('welcome.successTitle');
                const sub = document.createElement('span'); sub.textContent = ui.t('welcome.successText').replace('{user}', message.user || '');
                box.append(head, sub); box.hidden = false; signInState();
                box.scrollIntoView({ block: 'center' });
                ui.status(ui.t('welcome.successTitle')); $('status').classList.add('important');
                break;
            }
            case 'probe': {
                probe = message; testFailed = false; lastAction = ''; connectionStatus();
                // 2.1.16 (W914): a rejected or limited device sign-in offers 'Jetzt anmelden' as well.
                const needSignIn = !message.authorized && (notSignedIn() || message.licenseKey === 'desktop.deviceRejected' || message.licenseKey === 'desktop.signInLimited');
                $('btn-signin-now').hidden = !needSignIn;
                ui.status(message.authorized ? ui.t('desktop.connected') : licenseText(), !message.authorized && !needSignIn);
                if (needSignIn) $('btn-signin-now').focus();
                break;
            }
            case 'models': rebuildModels(message.models, !!message.error); break;
            case 'clearInvite': $('settings-registration-link').value = ''; state(); break;
            case 'signInOffer': {
                offer = message;
                if (offer.reachable !== false || offer.discover) serverAsk = false;
                if (checkingServer && offer.reachable !== false) { checkingServer = false; ui.status(offer.mailPairing || offer.microsoft ? '' : ui.t('settings.signInServerNoOptions')); }
                else if (checkingServer) checkingServer = false;
                signInState(); break;
            }
            case 'askServer': showServer(); break;
            case 'helperDiscovered': $('settings-helper-url').value = message.helperUrl || ''; savedOrigin = origin(message.helperUrl || ''); probe = null; clearTestFailure(); connectionStatus(); ui.status(ui.t('desktop.helperFound').replace('{url}', message.helperUrl || '')); break;
            case 'pairingCode': {
                // P18 W367 2.0.3 (DARO UID 572): unmistakable - a mail is coming, may take a moment, must be clicked.
                signing = true;
                const box = $('signin-code'); box.textContent = '';
                const head = document.createElement('span'); head.textContent = ui.t('settings.signInWaitTitle');
                const sub = document.createElement('span'); sub.className = 'signin-wait-sub'; sub.textContent = ui.t('settings.signInCode').replace('{code}', message.code || '');
                box.append(head, sub); box.hidden = false; signInState();
                $('signin-section').scrollIntoView({ block: 'center' });
                ui.status(ui.t('settings.signInWaitStatus')); $('status').classList.add('important');
                break;
            }
            case 'pairingDone': signing = false; $('signin-code').hidden = true; $('status').classList.remove('important'); signInState(); requestSignInOffer(); break;
            case 'status': ui.status(message.message || ''); break;
            case 'hotkey': if (message.ocr) { setOcrShortcut(message.modifiers, message.key); recordingOcr = false; $('ocr-hotkey-display').blur(); } else { setShortcut(message.modifiers, message.key); setRecording(false); $('hotkey-display').blur(); } break;
        }
    });
    $('hotkey-display').addEventListener('focus', () => setRecording(true));
    $('hotkey-display').addEventListener('click', () => { if (!recording) setRecording(true); });
    $('hotkey-display').addEventListener('blur', () => setRecording(false));
    $('hotkey-display').addEventListener('keydown', event => {
        if (!recording) return;
        if (event.key === 'Tab') { setRecording(false); return; }
        event.preventDefault();
        if (event.key === 'Escape') { setRecording(false); event.target.blur(); return; }
        if (['Control', 'Shift', 'Alt', 'Meta'].includes(event.key)) return;
        let key = 0;
        if (/^[a-z]$/i.test(event.key)) key = event.key.toUpperCase().charCodeAt(0);
        else if (/^Digit[0-9]$/.test(event.code)) key = event.code.charCodeAt(5);
        else if (/^F\d{1,2}$/.test(event.code)) key = 111 + Number(event.code.slice(1));
        const modifiers = (event.ctrlKey ? 2 : 0) | (event.shiftKey ? 4 : 0) | (event.altKey ? 1 : 0);
        if (event.metaKey || !(modifiers & 3) || !keyOptions.some(x => x[0] === key)) { ui.status(ui.t('desktop.invalidShortcut'), true); return; }
        setShortcut(modifiers, key); setRecording(false); event.target.blur(); ui.status('');
    });
    $('ocr-hotkey-display').addEventListener('focus', () => { recordingOcr = true; $('ocr-hotkey-display').value = ui.t('desktop.recording'); ui.post('recording', {active: true, target: 'ocr'}); });
    $('ocr-hotkey-display').addEventListener('blur', () => { recordingOcr = false; $('ocr-hotkey-display').value = ocrShortcutText(); ui.post('recording', {active: false, target: 'ocr'}); });
    $('ocr-hotkey-display').addEventListener('keydown', event => {
        if (!recordingOcr) return;
        if (event.key === 'Tab') return;
        event.preventDefault();
        if (event.key === 'Escape') { event.target.blur(); return; }
        if (['Control', 'Shift', 'Alt', 'Meta'].includes(event.key)) return;
        let key = 0;
        if (/^[a-z]$/i.test(event.key)) key = event.key.toUpperCase().charCodeAt(0);
        else if (/^Digit[0-9]$/.test(event.code)) key = event.code.charCodeAt(5);
        else if (/^F\d{1,2}$/.test(event.code)) key = 111 + Number(event.code.slice(1));
        const modifiers = (event.ctrlKey ? 2 : 0) | (event.shiftKey ? 4 : 0) | (event.altKey ? 1 : 0);
        if (event.metaKey || !(modifiers & 3) || !keyOptions.some(x => x[0] === key)) { ui.status(ui.t('desktop.invalidShortcut'), true); return; }
        setOcrShortcut(modifiers, key); recordingOcr = false; event.target.blur();
    });
    $('reset-ocr-hotkey').addEventListener('click', () => setOcrShortcut(3, 79));
    for (const id of ['ocr-hotkey-ctrl','ocr-hotkey-shift','ocr-hotkey-alt','ocr-hotkey-key']) $(id).addEventListener('change', () => { recordingOcr = false; $('ocr-hotkey-display').value = ocrShortcutText(); });
    $('reset-hotkey').addEventListener('click', () => { setRecording(false); setShortcut(3, 75); ui.status(''); });
    for (const id of ['hotkey-ctrl', 'hotkey-shift', 'hotkey-alt', 'hotkey-key']) $(id).addEventListener('change', () => { setRecording(false); $('hotkey-display').value = shortcutText(); });
    for (const id of ['language-select', 'dark-mode-toggle', 'settings-show-llm-debug']) $(id).addEventListener('change', preview);
    for (const id of ['font-size', 'temperature']) $(id).addEventListener('input', preview);
    $('system-prompt').addEventListener('input', systemPromptState);
    $('settings-model').addEventListener('change', showCustomModel);
    $('settings-helper-apikey').addEventListener('input', () => { apiChanged = true; probe = null; clearTestFailure(); connectionStatus(); });
    $('settings-helper-url').addEventListener('input', () => { probe = null; clearTestFailure(); connectionStatus(); registrationStatus(); });
    $('settings-registration-link').addEventListener('input', state);
    $('settings-ignore-registry-link').addEventListener('change', () => { state(); connectionStatus(); registrationStatus(); });
    $('settings-helper-url').addEventListener('change', () => { if (ready && !busy) ui.post('loadModels', { values: values() }); });
    // P18 W367: sign-in without a link (mail confirmation) and Microsoft sign-in, when the Helper offers them.
    let offer = { mailPairing: false, microsoft: false }, signing = false, offerTimer = 0, welcome = false, linkFallback = false, succeeded = false;
    function requestSignInOffer() { clearTimeout(offerTimer); offerTimer = setTimeout(() => { if (ready) ui.post('signInOffer', { helperUrl: $('settings-helper-url').value }); }, 400); }
    // 2.1.13 (BUG-11900/11901): never a grey button without a reason; the server address can be typed here.
    let serverAsk = false, checkingServer = false;
    function unreachable() { return offer.reachable === false && !offer.discover && !!(offer.helperUrl || '').trim(); }
    function signInReason(locked, mailOk) {
        if (signing || succeeded || !ready || busy) return '';
        if (locked) return ui.t('settings.signInLockedReason');
        if (unreachable()) return ui.t('settings.signInServerUnreachable').replace('{url}', offer.helperUrl);
        if (!mailOk && (offer.discover || offer.mailPairing)) return ui.t(offer.microsoft && !offer.discover ? 'settings.signInEmailForMail' : 'settings.signInEmailFirst');
        return '';
    }
    function signInState() {
        const locked = registryManaged && !$('settings-ignore-registry-link').checked;
        const any = offer.mailPairing || offer.microsoft || offer.discover;
        const mailOk = /^[^@\s]+@[^@\s]+\.[^@\s]+$/.test($('signin-email').value.trim());
        if (unreachable() && !locked) { serverAsk = true; if (!$('signin-server-url').value.trim()) $('signin-server-url').value = offer.helperUrl; }
        const reason = signInReason(locked, mailOk);
        $('signin-reason').textContent = reason; $('signin-reason').hidden = !reason;
        $('btn-signin-own').hidden = !locked || signing || succeeded;
        $('signin-server').hidden = !serverAsk || locked || signing || succeeded;
        $('btn-signin-server-show').hidden = serverAsk || locked || signing || succeeded || !ready;
        $('btn-signin-server').disabled = !ready || busy || !$('signin-server-url').value.trim();
        $('signin-section').hidden = !(any || signing || welcome || succeeded || serverAsk || locked || wantSignIn);
        // 2.0.4 (DARO UID 577): no e-mail sign-in on this server (or none found) -> the sign-in/config link is accepted instead.
        const showLink = linkFallback || (!any && !signing && ready);
        $('registration-section').classList.toggle('welcome-visible', showLink);
        document.querySelector('#signin-section .signin-hint').hidden = !any && !signing && !succeeded;
        $('btn-signin-link').hidden = signing || succeeded || showLink;
        if (succeeded) { $('signin-mail').hidden = true; $('btn-signin-cancel').hidden = true; return; }
        $('signin-mail').hidden = !any || signing;
        // 2.0.3 (DARO UID 572): without a server yet, the e-mail address finds it first ("Weiter"); then Microsoft
        // sign-in is offered first, the confirmation mail second.
        $('signin-email').hidden = !(offer.discover || offer.mailPairing);
        $('btn-signin-discover').hidden = !offer.discover;
        $('btn-signin-microsoft').hidden = !!offer.discover || !offer.microsoft;
        $('btn-signin-mail').hidden = !!offer.discover || !offer.mailPairing;
        $('btn-signin-cancel').hidden = !signing;
        $('btn-signin-cancel').disabled = false;
        $('btn-signin-discover').disabled = !ready || busy || locked || !mailOk;
        $('btn-signin-mail').disabled = !ready || busy || locked || !mailOk;
        $('btn-signin-microsoft').disabled = !ready || busy || locked;
    }    $('signin-email').addEventListener('input', signInState);
    $('settings-helper-url').addEventListener('input', () => { offer = { mailPairing: false, microsoft: false }; signInState(); requestSignInOffer(); });
    $('btn-signin-mail').addEventListener('click', () => { if (!ready || busy) return; signing = true; signInState(); ui.status(ui.t('settings.signInMailSent')); ui.post('pairStart', { values: values(), email: $('signin-email').value.trim() }); });
    $('btn-signin-microsoft').addEventListener('click', () => { if (!ready || busy) return; signing = true; signInState(); ui.post('microsoft', { values: values() }); });
    $('btn-signin-cancel').addEventListener('click', () => ui.post('pairCancel'));
    $('btn-signin-now').addEventListener('click', () => {
        wantSignIn = true; $('btn-signin-now').hidden = true; ui.status(ui.t('settings.signInTitle')); signInState(); requestSignInOffer();
        $('signin-section').scrollIntoView({ block: 'center' });
        const target = !$('signin-email').hidden ? $('signin-email') : $('btn-signin-microsoft');
        if (target && !target.hidden) target.focus();
    });
    function showServer() {
        serverAsk = true;
        if (!$('signin-server-url').value.trim()) { const current = $('settings-helper-url').value.trim(); $('signin-server-url').value = current && current !== 'http://localhost' ? current : 'https://'; }
        signInState(); $('signin-server').scrollIntoView({ block: 'center' }); $('signin-server-url').focus();
    }
    function connectServer() {
        if (!ready || busy) return;
        let url = $('signin-server-url').value.trim();
        if (url && !/^[a-z][a-z0-9+.-]*:\/\//i.test(url)) url = 'https://' + url;
        let parsed = null;
        try { parsed = new URL(url); } catch (e) { parsed = null; }
        if (!parsed || !parsed.hostname || !(parsed.protocol === 'https:' || (parsed.protocol === 'http:' && /^(localhost|127\.0\.0\.1|\[::1\])$/i.test(parsed.hostname)))) {
            ui.status(ui.t('settings.signInServerInvalid'), true); return;
        }
        const root = parsed.origin;
        $('signin-server-url').value = root;
        $('settings-helper-url').value = root;
        probe = null; clearTestFailure(); connectionStatus(); registrationStatus();   // W945 r3: new server address
        offer = { mailPairing: false, microsoft: false };
        serverAsk = false; linkFallback = false;
        checkingServer = true;
        ui.status(ui.t('settings.signInServerChecking').replace('{url}', root));
        signInState();
        clearTimeout(offerTimer); ui.post('signInOffer', { helperUrl: root });
    }
    $('btn-signin-server-show').addEventListener('click', showServer);
    $('btn-signin-server').addEventListener('click', connectServer);
    $('signin-server-url').addEventListener('input', signInState);
    $('signin-server-url').addEventListener('keydown', event => { if (event.key === 'Enter') { event.preventDefault(); connectServer(); } });
    $('btn-signin-own').addEventListener('click', () => {
        // A managed link with access data stays possible; the person deliberately signs in with an own account.
        $('settings-ignore-registry-link').checked = true; state(); requestSignInOffer();
        ui.status(ui.t('settings.signInOwnDone'));
    });
    $('btn-signin-link').addEventListener('click', () => { linkFallback = true; signInState(); $('registration-section').scrollIntoView({ block: 'center' }); $('settings-registration-link').focus(); });
    $('btn-signin-discover').addEventListener('click', () => { if (!ready || busy) return; ui.status(ui.t('desktop.helperSearching')); ui.post('discover', { values: values(), email: $('signin-email').value.trim() }); });
    $('save-settings').addEventListener('click', () => commit('save'));
    $('btn-test-connection').addEventListener('click', () => commit('test'));
    $('btn-register-device').addEventListener('click', () => commit('register'));
    $('btn-unregister-device').addEventListener('click', () => commit('unregister'));
    $('company-website').addEventListener('click', event => { event.preventDefault(); ui.post('openWebsite'); });
    $('third-party-licenses').addEventListener('click', event => { event.preventDefault(); ui.post('openLicenses'); });
    $('cancel-settings').addEventListener('click', () => { if (!busy) ui.post('cancel'); });
    // 2.1.18 W925 (DARO UID 2258, BUG-14480): the welcome / sign-in window takes exactly the height its content needs
    // (message "fit", CSS px + devicePixelRatio; the host caps it at 85 % of the screen), so nothing scrolls at any
    // display scaling. Every change of a shown part (offer, server field, wait/success box, status line) measures again.
    let lastFit = 0, fitQueued = false;
    function measureFit() {
        fitQueued = false;
        if (!welcome) return;
        const scroll = document.querySelector('.settings-scroll');
        const footer = document.querySelector('.settings-actions');
        if (!scroll || !footer) return;
        const shown = [...scroll.children].filter(el => el.getClientRects().length > 0);
        if (!shown.length) return;
        const first = shown[0], last = shown[shown.length - 1];
        const cs = getComputedStyle(scroll);
        const top = first.getBoundingClientRect().top - parseFloat(getComputedStyle(first).marginTop || '0');
        const bottom = last.getBoundingClientRect().bottom + parseFloat(getComputedStyle(last).marginBottom || '0');
        const height = Math.ceil(bottom - top + parseFloat(cs.paddingTop || '0') + parseFloat(cs.paddingBottom || '0') +
            parseFloat(cs.borderTopWidth || '0') + parseFloat(cs.borderBottomWidth || '0') + footer.getBoundingClientRect().height);
        if (!(height > 0) || Math.abs(height - lastFit) < 2) return;
        lastFit = height;
        ui.post('fit', { height, dpr: window.devicePixelRatio || 1 });
    }
    // setTimeout, not requestAnimationFrame: the window is invisible until the first fit (no animation frames then).
    function queueFit() { if (!fitQueued) { fitQueued = true; setTimeout(measureFit, 0); } }
    if (typeof ResizeObserver === 'function') {
        const watch = new ResizeObserver(queueFit);
        for (const el of document.querySelectorAll('.settings-scroll > *, .settings-actions')) watch.observe(el);
    }
    ui.on(message => {
        if (message.type === 'measure') { lastFit = 0; setTimeout(measureFit, 30); setTimeout(measureFit, 250); return; }
        if (message.type === 'settings') { lastFit = 0; queueFit(); setTimeout(measureFit, 200); }
    });
    window.addEventListener('resize', queueFit);
    state();
    if (ui.connected) ui.post('ready');
    else ui.status('This page is hosted by the Windows desktop application.', true);
})();
