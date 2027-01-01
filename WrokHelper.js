(function () {
    // Nur im Top-Frame aktiv. Der Helper wird ohne Frame-Filter per
    // AddScriptToExecuteOnDocumentCreatedAsync in JEDES Dokument injiziert
    // (siehe WebViewManager.OnCoreWebView2InitializationCompleted) - ohne diesen
    // Guard wuerde der F-Tasten-Override auch in
    // eingebetteten iframes greifen (z. B. ein kuenftiges Zahlungs- oder
    // OAuth-iframe von grok.com). Der Host (WebViewManager.ExecuteScriptAsync,
    // CoreWebView2.ExecuteScriptAsync) spricht ohnehin immer den Top-Frame an,
    // daher verlieren __wrokSend & Co. hier nichts.
    if (window.top !== window) return;

    var REQUIRED = __WROK_VERSION__;
    if (window.__wrok && window.__wrok.v >= REQUIRED) return;
    window.__wrok = { v: REQUIRED };

    // Aktivität im WebView an die Host-Anwendung melden.
    const resetActivity = function () { window.chrome.webview.postMessage('resetActivity'); };
    ['mousemove', 'mousedown', 'keydown', 'scroll', 'touchstart'].forEach(function (ev) {
        window.addEventListener(ev, resetActivity, { passive: true });
    });

    // -----------------------------------------------------------------------
    // F-Tasten-Override (Makros)
    //
    // Greift nur, solange die Host-Checkbox aktiv ist - dann hat der Host
    // (siehe WebViewManager.ConfigureCore) CoreWebView2.Settings.
    // AreBrowserAcceleratorKeysEnabled=false gesetzt, wodurch Chromiums eigene
    // Behandlung von F1-F12 als "Browser-Accelerator-Keys" wegfaellt und diese
    // Tasten stattdessen hier als normale keydown-Events ankommen. Ist die
    // Checkbox aus, bleibt AreBrowserAcceleratorKeysEnabled=true (Standard) -
    // Chromium faengt F1/F3/F5/F6/F7/F10/F11/F12 dann weiterhin selbst ab,
    // bevor sie ueberhaupt hier ankommen; F2/F4/F8/F9 kommen zwar immer an,
    // werden unten aber durch __wrokFKeyEnabled=false ignoriert.
    // -----------------------------------------------------------------------

    window.__wrokFKeyEnabled = __WROK_FKEY_ENABLED__;
    window.__wrokSetFKeyEnabled = function (v) { window.__wrokFKeyEnabled = !!v; };

    // keyCode 112-123 = F1-F12 (deprecated, aber fuer WebView2/Chromium stabil
    // und einfacher als e.key-String-Vergleiche mit Layout-Sonderfaellen).
    var F_KEYCODES = { 112: 1, 113: 2, 114: 3, 115: 4, 116: 5, 117: 6, 118: 7, 119: 8, 120: 9, 121: 10, 122: 11, 123: 12 };

    // Strg+F11 = Vollbild, Strg+F12 = DevTools. Unabhaengig von der Makro-
    // Checkbox. Ohne Strg: F11 = Video Pause/Fortsetzen, F12 = naechstes Medium.
    // Strg+Umschalt + zwei Ziffern = Gruppe (1-9, 0 = 10), dann Slot (1-9, 0 = 10): Slot aus einer
    // beliebigen Mediengruppe, ohne die aktive Gruppe zu wechseln (Host: groupSlot:G/N).
    // e.code statt e.key: Mit Umschalt liefern die Ziffern je nach Layout Sonderzeichen.
    // Auch die Ziffern im Nummernblock zaehlen.
    var gsGroup = 0, gsTime = 0;
    function groupSlotKey(e, send) {
      if (e.altKey) return false;
      var m = /^(?:Digit|Numpad)(\d)$/.exec(e.code || '');
      if (!m) return false;
      var d = +m[1], now = Date.now();
      // Zweite Ziffer: auch ohne Umschalt (oder ganz ohne Strg), solange sie rechtzeitig kommt.
      // Windows reserviert Strg+Umschalt+0 fuer den Tastaturlayout-Wechsel - so geht Slot 10 trotzdem.
      if (gsGroup && now - gsTime <= 1500) {
        e.preventDefault();
        e.stopImmediatePropagation();
        var g = gsGroup; gsGroup = 0;
        send('groupSlot:' + g + '/' + (d === 0 ? 10 : d));
        return true;
      }
      gsGroup = 0;
      if (!e.ctrlKey || !e.shiftKey) return false;
      e.preventDefault();
      e.stopImmediatePropagation();
      gsGroup = d === 0 ? 10 : d;   // Gruppe 1-9, 0 = Gruppe 10
      gsTime = now;
      return true;
    }
    window.addEventListener('keydown', function (e) {
        groupSlotKey(e, function (m) { try { window.chrome.webview.postMessage(m); } catch (ex) { } });
    }, true);

    // Strg+1 bis Strg+9 = Video-Slot 1-9, Strg+0 = Slot 10 (Host: PlayVideoSlot).
    window.addEventListener('keydown', function (e) {
        if (!e.ctrlKey || e.altKey || e.shiftKey) return;
        if (e.keyCode < 48 || e.keyCode > 57) return;
        e.preventDefault();
        e.stopPropagation();
        var slot = e.keyCode === 48 ? 10 : e.keyCode - 48;
        try { window.chrome.webview.postMessage('videoSlot:' + slot); } catch (ex) { }
    }, true);

    // F11 = Video umschalten (Pause/Wiedergabe), ohne Strg. Der Host
    // entscheidet, ob gerade ein Video-Viewer offen ist.
    window.addEventListener('keydown', function (e) {
        if (e.ctrlKey || e.altKey) return;
        if (e.keyCode !== 122) return;
        e.preventDefault();
        e.stopPropagation();
        try { window.chrome.webview.postMessage('mediaToggle'); } catch (ex) { }
    }, true);

    // Strg+Tab = zwischen Tab 1 (Bots) und Tab 2 (Grok) wechseln (Host: SwitchTab). Solange es
    // keine Tab-Leiste gibt, ignoriert der Host die Meldung.
    window.addEventListener('keydown', function (e) {
        if (!e.ctrlKey || e.altKey || e.key !== 'Tab') return;
        e.preventDefault();
        e.stopPropagation();
        try { window.chrome.webview.postMessage('switchTab'); } catch (ex) { }
    }, true);

    // F12 = naechstes, Umschalt+F12 = vorheriges Medium der Gruppe (Host: PlayNextMedia). Ohne offenes
    // Medienfenster ignoriert der Host die Meldung; dann sind die Browser-Kuerzel
    // aktiv und F12 oeffnet wie gewohnt die DevTools. Deshalb kein preventDefault.
    window.addEventListener('keydown', function (e) {
        if (e.ctrlKey || e.altKey) return;
        if (e.keyCode !== 123) return;
        try { window.chrome.webview.postMessage(e.shiftKey ? 'mediaPrev' : 'mediaNext'); } catch (ex) { }
    }, true);

    // Strg+Plus / Strg+Minus = Video-Geschwindigkeit, Strg+Ruecktaste = 1x
    // (Strg+0 ist Medien-Slot 10, siehe oben). Solange ein Video
    // offen ist, hat der Host die Browser-Tastenkuerzel (Zoom) abgeschaltet; ohne
    // Video ignoriert er die Meldung, und Chromium zoomt wie gewohnt. Deshalb hier
    // weder preventDefault noch stopPropagation.
    window.addEventListener('keydown', function (e) {
        if (!e.ctrlKey || e.altKey) return;
        var k = e.keyCode, dir = null;
        if (e.key === '+' || k === 107 || k === 187) dir = 1;
        else if (e.key === '-' || k === 109 || k === 189) dir = -1;
        else if (k === 8) dir = 0;
        if (dir === null) return;
        try { window.chrome.webview.postMessage('mediaSpeed:' + dir); } catch (ex) { }
    }, true);

    window.addEventListener('keydown', function (e) {
        if (!e.ctrlKey || e.altKey) return;
        if (e.keyCode !== 122 && e.keyCode !== 123) return;
        e.preventDefault();
        e.stopPropagation();
        if (e.keyCode === 122) {
            try {
                if (document.fullscreenElement || document.webkitFullscreenElement) {
                    (document.exitFullscreen || document.webkitExitFullscreen).call(document);
                } else {
                    var el = document.documentElement;
                    (el.requestFullscreen || el.webkitRequestFullscreen).call(el);
                }
            } catch (ex) { }
        } else {
            // DevTools - JS kann das Fenster nicht selbst oeffnen, daher an den Host melden.
            try { window.chrome.webview.postMessage('openDevTools'); } catch (ex) { }
        }
    }, true);

    window.addEventListener('keydown', function (e) {
        if (!window.__wrokFKeyEnabled) return;
        var n = F_KEYCODES[e.keyCode];
        if (!n) return;
        if (e.altKey) return; // Alt+F4 & Co. nie anfassen.
        if (n === 11 || n === 12) return; // F11/F12 ohne Strg: keine Makros.

        // F1-F10 (+ Strg/Umschalt-Kombinationen): Entscheidungslogik (Makro
        // ausloesen, Profil wechseln, Reload) bleibt zentral in C#
        // (MainForm.HandleFKeyOverride, siehe WebViewManager.HandleFKeyMessage).
        e.preventDefault();
        e.stopPropagation();
        try {
            window.chrome.webview.postMessage(
                'fkey:' + n + ':' + (e.ctrlKey ? 1 : 0) + ':' + (e.shiftKey ? 1 : 0) + ':' + (e.altKey ? 1 : 0));
        } catch (ex) { }
    }, true);

    // -----------------------------------------------------------------------
    // Hilfsfunktionen
    // -----------------------------------------------------------------------

    function isProseMirror(el) {
        try {
            if (!el || !el.className) return false;
            var cn = (el.className + '').toString().toLowerCase();
            return cn.indexOf('prosemirror') !== -1 || cn.indexOf('tiptap') !== -1;
        } catch (e) { return false; }
    }

    function tryFocusInput(el) {
        try {
            el.focus();
            if ('setSelectionRange' in el && typeof el.setSelectionRange === 'function') {
                var len = (el.value || '').length;
                try { el.setSelectionRange(len, len); } catch (e) { }
            }
            try { el.dispatchEvent(new Event('input', { bubbles: true })); } catch (e) { }
            try { el.dispatchEvent(new Event('focus', { bubbles: true })); } catch (e) { }
            try { el.scrollIntoView({ block: 'nearest', inline: 'nearest' }); } catch (e) { }
            return true;
        } catch (e) { return false; }
    }

    function placeCaretAtEndContentEditable(el) {
        try {
            el.focus();
            var sel = window.getSelection();
            var range = document.createRange();
            range.selectNodeContents(el);
            range.collapse(false);
            sel.removeAllRanges();
            sel.addRange(range);
            try { el.dispatchEvent(new InputEvent('input', { bubbles: true })); } catch (e) { }
            try { el.dispatchEvent(new Event('focus', { bubbles: true })); } catch (e) { }
            try { el.dispatchEvent(new MouseEvent('mousedown', { bubbles: true, cancelable: true })); } catch (e) { }
            try { el.dispatchEvent(new MouseEvent('mouseup', { bubbles: true, cancelable: true })); } catch (e) { }
            try { el.dispatchEvent(new MouseEvent('click', { bubbles: true, cancelable: true })); } catch (e) { }
            try { el.scrollIntoView({ block: 'nearest', inline: 'nearest' }); } catch (e) { }
            return true;
        } catch (e) { return false; }
    }

    // -----------------------------------------------------------------------
    // __wrokEnsureFocus
    // -----------------------------------------------------------------------

    window.__wrokEnsureFocus = function () {
        try {
            var el = document.activeElement;
            if (!el || el === document.body || !(el.isContentEditable || 'value' in el)) {
                el = document.querySelector('[contenteditable], textarea, input[type=text], input[type=search], [role=textbox]');
            }
            if (!el) {
                el = document.querySelector('textarea, input[type=text], [contenteditable]');
                if (!el) return false;
            }
            var tag = (el.tagName || '').toUpperCase();
            if ((tag === 'INPUT' || tag === 'TEXTAREA' || 'value' in el) && tryFocusInput(el)) return true;
            if (el.isContentEditable && placeCaretAtEndContentEditable(el)) return true;
            var child = el.querySelector('textarea, input[type=text], [contenteditable]');
            if (child) {
                if (child.isContentEditable) return placeCaretAtEndContentEditable(child);
                return tryFocusInput(child);
            }
            try { el.click(); } catch (e) { }
            if (el.isContentEditable) return placeCaretAtEndContentEditable(el);
            return false;
        } catch (e) {
            return false;
        }
    };

    // -----------------------------------------------------------------------
    // __wrokSend
    // -----------------------------------------------------------------------

    // Senden-Knopf finden - aber nie den Sprachmodus-Knopf. Den zeigt Grok an derselben
    // Stelle, sobald das Eingabefeld leer ist (also direkt nach dem Senden). Ein Klick
    // darauf oeffnet den Sprachmodus und fragt nach dem Mikrofon.
    var VOICE_RX = /voice|sprach|mikro|micro|audio|dictat|diktier/i;
    function isVoiceButton(b) {
        try {
            var t = (b.getAttribute('aria-label') || '') + ' ' + (b.title || '') + ' ' + (b.innerText || '');
            return VOICE_RX.test(t);
        } catch (e) { return false; }
    }
    window.__wrokFindSendButton = function () {
        var list = document.querySelectorAll('button[type=submit], button[aria-label*="send" i], button[aria-label*="submit" i], button[aria-label*="absenden" i], button[class*="send" i], [role=button][aria-label*="send" i]');
        for (var i = 0; i < list.length; i++)
            if (!isVoiceButton(list[i])) return list[i];
        return null;
    };
    window.__wrokIsVoiceButton = isVoiceButton;

    // Steht noch Text im Eingabefeld? Wenn nicht, ist die Nachricht schon raus.
    window.__wrokComposerHasText = function () {
        try {
            var el = document.activeElement;
            if (!el || el === document.body || !(el.isContentEditable || 'value' in el))
                el = document.querySelector('textarea, [contenteditable="true"], [contenteditable=""], input[type=text], [role=textbox]');
            if (!el) return true;   // unbekannt: wie bisher verfahren
            var v = (typeof el.value === 'string') ? el.value : (el.innerText || '');
            return v.replace(/\s+/g, '').length > 0;
        } catch (e) { return true; }
    };

    window.__wrokSend = function (text, pressEnter) {
        try {
            if (typeof text !== 'string') text = String(text || '');
            var target = document.activeElement;
            if (!target || target === document.body || !(target.isContentEditable || 'value' in target)) {
                target = document.querySelector('[contenteditable], textarea, input[type=text], input[type=search], [role=textbox]');
            }
            if (!target) return false;
            try { if (window.__wrokEnsureFocus) window.__wrokEnsureFocus(); } catch (e) { }
            try { target.focus(); } catch (e) { }
            var tag = (target.tagName || '').toUpperCase();

            // --- Standard-Inputs und Textareas ---
            if (tag === 'INPUT' || tag === 'TEXTAREA' || 'value' in target) {
                var start = typeof target.selectionStart === 'number' ? target.selectionStart : (target.value || '').length;
                var end = typeof target.selectionEnd === 'number' ? target.selectionEnd : start;
                var val = target.value || '';
                var prefix = (start > 0 && val.charAt(start - 1) !== ' ') ? ' ' : '';
                var newVal = val.slice(0, start) + prefix + text + val.slice(end);
                target.value = newVal;
                var newPos = start + prefix.length + text.length;
                try { target.setSelectionRange(newPos, newPos); } catch (e) { }
                try { target.dispatchEvent(new Event('input', { bubbles: true })); } catch (e) { }
                try { target.dispatchEvent(new Event('change', { bubbles: true })); } catch (e) { }
                if (pressEnter) {
                    try {
                        if (target.form) {
                            if (typeof target.form.requestSubmit === 'function') target.form.requestSubmit();
                            else target.form.submit();
                        } else {
                            target.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', code: 'Enter', keyCode: 13, which: 13, bubbles: true }));
                            target.dispatchEvent(new KeyboardEvent('keyup', { key: 'Enter', code: 'Enter', keyCode: 13, which: 13, bubbles: true }));
                        }
                    } catch (e) { }
                }
                return true;
            }

            // --- ContentEditable ---
            var sel = window.getSelection();
            var range = sel && sel.rangeCount ? sel.getRangeAt(0) : null;
            if (!range) {
                var pfx = (target.innerText && target.innerText.slice(-1) !== ' ') ? ' ' : '';
                target.innerText = (target.innerText || '') + pfx + text;
                var r2 = document.createRange();
                r2.selectNodeContents(target);
                r2.collapse(false);
                sel.removeAllRanges();
                sel.addRange(r2);
                try { target.dispatchEvent(new InputEvent('input', { bubbles: true })); } catch (e) { }
                if (pressEnter) {
                    var btn = window.__wrokFindSendButton();
                    if (btn) { try { btn.click(); } catch (e) { } }
                    else {
                        try { target.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', code: 'Enter', keyCode: 13, which: 13, bubbles: true })); } catch (e) { }
                        try { target.dispatchEvent(new KeyboardEvent('keyup', { key: 'Enter', code: 'Enter', keyCode: 13, which: 13, bubbles: true })); } catch (e) { }
                    }
                }
                return true;
            }

            // Cursor-Position ermitteln und Leerzeichen-Prefix einfügen falls nötig.
            var insertPrefix = '';
            var sc = range.startContainer;
            var off = range.startOffset;
            var prevChar = '';
            if (sc.nodeType === Node.TEXT_NODE) {
                if (off > 0) prevChar = sc.textContent.charAt(off - 1) || '';
                else {
                    var prev = sc.previousSibling;
                    if (prev && prev.nodeType === Node.TEXT_NODE)
                        prevChar = prev.textContent.charAt(prev.textContent.length - 1) || '';
                }
            } else {
                var prevNode = range.startContainer.childNodes[off - 1];
                if (prevNode && prevNode.nodeType === Node.TEXT_NODE)
                    prevChar = prevNode.textContent.charAt(prevNode.textContent.length - 1) || '';
            }
            if (prevChar && prevChar !== ' ') insertPrefix = ' ';

            var node = document.createTextNode(insertPrefix + text);
            range.insertNode(node);
            range.setStartAfter(node);
            range.collapse(true);
            sel.removeAllRanges();
            sel.addRange(range);
            try { target.dispatchEvent(new InputEvent('input', { bubbles: true })); } catch (e) { }

            if (pressEnter) {
                var btn2 = window.__wrokFindSendButton();
                if (btn2) { try { btn2.click(); } catch (e) { } }
                else {
                    try { range.insertNode(document.createElement('br')); } catch (e) { }
                    try { range.setStartAfter(node.nextSibling || node); } catch (e) { }
                    try { range.collapse(true); } catch (e) { }
                    try { sel.removeAllRanges(); sel.addRange(range); } catch (e) { }
                    try { target.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', code: 'Enter', keyCode: 13, which: 13, bubbles: true })); } catch (e) { }
                    try { target.dispatchEvent(new KeyboardEvent('keyup', { key: 'Enter', code: 'Enter', keyCode: 13, which: 13, bubbles: true })); } catch (e) { }
                }
            }
            return true;
        } catch (e) {
            return false;
        }
    };
    // -----------------------------------------------------------------------
    // Async-Brücke zum Host
    //
    // WICHTIG: CoreWebView2.ExecuteScriptAsync löst KEINE Promises auf – ein
    // zurückgegebenes Promise wird als "{}" serialisiert. Asynchrone Ergebnisse
    // müssen deshalb per postMessage zurückgemeldet werden.
    // Format: wrokResult:<token>:<payload>   (leerer payload = Fehler/kein Ergebnis)
    // -----------------------------------------------------------------------

    function postResult(token, payload) {
        try {
            window.chrome.webview.postMessage(
                'wrokResult:' + token + ':' + (payload == null ? '' : payload));
        } catch (e) { }
    }

    // Bild über die eingeloggte Session laden und als Base64 zurückgeben.
    window.__wrokFetchImage = function (url, token) {
        try {
            fetch(url, { credentials: 'include' })
                .then(function (r) { return r.ok ? r.arrayBuffer() : null; })
                .then(function (buf) {
                    if (!buf) { postResult(token, ''); return; }
                    // In Blöcken konvertieren – String.fromCharCode.apply hat ein
                    // Argumentlimit, und Zeichen-für-Zeichen ist bei großen Bildern zu langsam.
                    var bytes = new Uint8Array(buf), bin = '', CHUNK = 0x8000;
                    for (var i = 0; i < bytes.length; i += CHUNK)
                        bin += String.fromCharCode.apply(null, bytes.subarray(i, i + CHUNK));
                    postResult(token, btoa(bin));
                })
                .catch(function () { postResult(token, ''); });
        } catch (e) { postResult(token, ''); }
    };

    // Datei in Stuecken ueber die eingeloggte Session laden (Links als Dateien
    // sichern). Range-Anfrage fuer len Bytes ab start; Antwort als JSON:
    // { s: HTTP-Status, t: Content-Type, d: Base64 }. Bei Fehlern nur { s }.
    // Content-Range ist bei Cross-Origin-Antworten meist nicht lesbar, deshalb
    // erkennt der Host das Ende an einem kurzen Stueck (oder Status 200/416).
    window.__wrokFetchChunk = function (url, start, len, token) {
        function fail(status) { postResult(token, JSON.stringify({ s: status || 0 })); }
        try {
            fetch(url, { credentials: 'include', headers: { 'Range': 'bytes=' + start + '-' + (start + len - 1) } })
                .then(function (r) {
                    if (!r.ok) { fail(r.status); return; }
                    var type = r.headers.get('content-type') || '';
                    return r.arrayBuffer().then(function (buf) {
                        var bytes = new Uint8Array(buf), bin = '', CHUNK = 0x8000;
                        for (var i = 0; i < bytes.length; i += CHUNK)
                            bin += String.fromCharCode.apply(null, bytes.subarray(i, i + CHUNK));
                        postResult(token, JSON.stringify({ s: r.status, t: type, d: btoa(bin) }));
                    });
                })
                .catch(function () { fail(0); });
        } catch (e) { fail(0); }
    };

    // Content-Type einer URL ermitteln (für den Zwischenablage-Weg, da Grok-URLs
    // keine Dateiendung haben). HEAD zuerst, sonst 1-Byte-Range-GET als Rückfall.
    window.__wrokProbeType = function (url, token) {
        function done(r) {
            postResult(token, (r && r.ok && r.headers.get('content-type')) || '');
        }
        try {
            fetch(url, { method: 'HEAD', credentials: 'include' })
                .then(function (r) {
                    if (r.ok && r.headers.get('content-type')) { done(r); return; }
                    return fetch(url, {
                        method: 'GET', credentials: 'include',
                        headers: { 'Range': 'bytes=0-0' }
                    }).then(done);
                })
                .catch(function () {
                    fetch(url, {
                        method: 'GET', credentials: 'include',
                        headers: { 'Range': 'bytes=0-0' }
                    }).then(done).catch(function () { postResult(token, ''); });
                });
        } catch (e) { postResult(token, ''); }
    };

    // Rate-Limits der angegebenen Modelle abfragen.
    window.__wrokRateLimits = function (token, models) {
        function fetchLimit(modelName) {
            return fetch('https://grok.com/rest/rate-limits', {
                method: 'POST',
                headers: { 'Content-Type': 'application/json' },
                body: JSON.stringify({ requestKind: 'DEFAULT', modelName: modelName })
            }).then(function (r) {
                if (r.status === 401 || r.status === 403) return { error: 'UNAUTHORIZED' };
                if (!r.ok) return { error: 'HTTP ' + r.status };
                return r.json();
            }).catch(function (e) {
                return { error: String((e && e.message) || e) };
            });
        }
        try {
            var list = models && models.length ? models : ['grok-3', 'grok-4-heavy'];
            Promise.all(list.map(fetchLimit)).then(function (res) {
                var out = {};
                for (var i = 0; i < list.length; i++) out[list[i]] = res[i];
                postResult(token, JSON.stringify(out));
            }).catch(function () { postResult(token, ''); });
        } catch (e) { postResult(token, ''); }
    };

})();
