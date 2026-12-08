/* ============================================================================
 * MediaDesk Word Parity Pack (js/word-parity.js)
 * 1. Core Typing: Tab/Shift+Tab, Word Shortcuts, Auto-Lists & AutoCorrect
 * 2. Interactive Draggable Ruler (First-Line / Left / Right Indent + Tab Stops)
 * 3. Floating (Ctrl) Paste Options Widget (Keep Source / Merge / Plain Text)
 * 4. Dedicated Draw Tab (Pen, Highlighter, Eraser, Color/Width, Insert to Page)
 * 5. Local Crash Recovery / Unsaved Draft Auto-Restore
 * ========================================================================== */
(function () {
    'use strict';
    var $ = function (id) { return document.getElementById(id) };
    var dPage = $('docpage'), tools = $('doctools'), sc = $('docscroll');
    if (!dPage || !tools) return;

    function hooks() { return window.__mdHooks || {} }
    function toast(m) { if (hooks().toast) hooks().toast(m) }
    function isEd() {
        return dPage && !dPage.hidden && dPage.getAttribute('contenteditable') !== 'false' &&
            !($('docs') && $('docs').classList.contains('readmode'));
    }
    function activeBlock() {
        var s = getSelection();
        if (!s || !s.rangeCount) return null;
        var n = s.anchorNode;
        if (!n || !dPage.contains(n)) return null;
        var el = n.nodeType === 3 ? n.parentNode : n;
        return el.closest('p,h1,h2,h3,h4,h5,h6,li,blockquote,pre,div');
    }
    function markChg() { if (hooks().markDirty) hooks().markDirty('parity') }

    /* Inject clean theme-matched styles */
    var st = document.createElement('style');
    st.id = 'wd-parity-css';
    st.textContent = [
        '.wd-tab{display:inline-block;width:.5in;user-select:all}',
        /* Interactive ruler handles & tab stops */
        '#vwrul .mk{cursor:ew-resize!important;pointer-events:auto!important;z-index:8}',
        '#vwrul .mk:hover{filter:brightness(1.3)}',
        '#vwrul .rmk{cursor:pointer}',
        '#vwrul .wd-tstop{position:absolute;bottom:0;width:8px;height:10px;transform:translateX(-2px);cursor:pointer;z-index:7}',
        '#vwrul .wd-tstop::before{content:"";position:absolute;left:1px;bottom:1px;width:2px;height:8px;background:var(--accent,#4c7bf3)}',
        '#vwrul .wd-tstop::after{content:"";position:absolute;left:1px;bottom:1px;width:6px;height:2px;background:var(--accent,#4c7bf3)}',
        '#wd-rguide{position:fixed;top:0;bottom:0;width:1px;border-left:1px dashed var(--accent,#4c7bf3);z-index:9600;pointer-events:none;display:none}',
        /* Floating Paste Options widget */
        '#wd-paste-pop{position:fixed;z-index:9690;display:none;align-items:center;gap:3px;padding:4px;border-radius:6px;background:var(--panel);color:var(--ink);border:1px solid var(--line);box-shadow:0 8px 22px rgba(0,0,0,.28);font:12px "Instrument Sans",system-ui,sans-serif}',
        '#wd-paste-pop.on{display:inline-flex}',
        '#wd-paste-pop .wp-lbl{padding:0 6px;font-size:11px;font-weight:700;color:var(--mute);user-select:none}',
        '#wd-paste-pop button{display:inline-flex;align-items:center;gap:5px;padding:5px 9px;border:1px solid transparent;border-radius:4px;background:transparent;color:var(--ink);font:600 11.5px "Instrument Sans",system-ui,sans-serif;cursor:pointer;white-space:nowrap}',
        '#wd-paste-pop button:hover,#wd-paste-pop button.on{background:var(--soft);border-color:var(--accent);color:var(--accent)}',
        /* Document Recovery Banner */
        '#wd-recbar{display:none;align-items:center;justify-content:space-between;gap:12px;padding:8px 16px;background:var(--soft);border-bottom:1px solid var(--accent);color:var(--ink);font:13px "Instrument Sans",system-ui,sans-serif;flex:none;z-index:18}',
        '#wd-recbar.on{display:flex}',
        '#wd-recbar .wr-acts{display:flex;align-items:center;gap:8px;flex:none}',
        '#wd-recbar button{padding:5px 12px;border-radius:5px;border:1px solid var(--line);background:var(--panel);color:var(--ink);font:600 12px "Instrument Sans",system-ui,sans-serif;cursor:pointer}',
        '#wd-recbar button.pri{background:var(--accent);border-color:var(--accent);color:#fff}'
    ].join('');
    document.head.appendChild(st);

    /* ========================================================================
     * 1. CORE TYPING: TAB / SHIFT+TAB, WORD SHORTCUTS, AUTO-LISTS, AUTOCORRECT
     * ====================================================================== */
    var copiedFmt = null;
    var customTabStops = [];

    function changeFontSize(deltaPt) {
        var s = getSelection(); if (!s || !s.rangeCount) return;
        var el = s.anchorNode && (s.anchorNode.nodeType === 3 ? s.anchorNode.parentNode : s.anchorNode);
        var curPx = el ? parseFloat(getComputedStyle(el).fontSize) || 14.67 : 14.67;
        var nextPt = Math.max(6, Math.min(144, Math.round(curPx * 0.75) + deltaPt));
        var szSel = $('docsize');
        if (szSel) {
            var opt = szSel.querySelector('option[value="' + nextPt + '"]');
            if (!opt) { opt = document.createElement('option'); opt.value = String(nextPt); opt.textContent = String(nextPt); szSel.appendChild(opt) }
            szSel.value = String(nextPt);
            szSel.dispatchEvent(new Event('change', { bubbles: true }));
        } else {
            document.execCommand('fontSize', false, '4');
        }
    }

    window.addEventListener('keydown', function (e) {
        if (!isEd()) return;
        if (document.activeElement !== dPage && !dPage.contains(document.activeElement)) return;
        var mod = (e.ctrlKey || e.metaKey) && !e.altKey;
        var k = e.key.toLowerCase();

        /* Tab / Shift+Tab inside editor */
        if (e.key === 'Tab' && !mod && !e.altKey) {
            e.preventDefault();
            e.stopPropagation();
            var s = getSelection();
            if (!s || !s.rangeCount) return;
            var node = s.anchorNode;
            var el = node && (node.nodeType === 3 ? node.parentNode : node);

            /* Inside a table cell -> jump to next / previous cell (or add row at end) */
            var cell = el && el.closest && el.closest('td,th');
            if (cell && dPage.contains(cell)) {
                var tbl = cell.closest('table');
                var cells = [].slice.call(tbl.querySelectorAll('td,th'));
                var idx = cells.indexOf(cell);
                var target = e.shiftKey ? cells[idx - 1] : cells[idx + 1];
                if (!target && !e.shiftKey) {
                    var tr = cell.parentNode, nr = document.createElement('tr');
                    for (var c = 0; c < tr.cells.length; c++) { var td = document.createElement('td'); td.innerHTML = '<br>'; nr.appendChild(td) }
                    tr.parentNode.appendChild(nr);
                    target = nr.cells[0];
                    markChg();
                }
                if (target) {
                    var r0 = document.createRange();
                    r0.selectNodeContents(target); r0.collapse(true);
                    s.removeAllRanges(); s.addRange(r0);
                }
                return;
            }

            /* Inside a list item -> indent / outdent */
            var li = el && el.closest && el.closest('li');
            if (li && dPage.contains(li)) {
                document.execCommand(e.shiftKey ? 'outdent' : 'indent', false);
                markChg();
                return;
            }

            /* Normal paragraph: Shift+Tab removes previous tab or reduces marginLeft; Tab inserts 0.5in tab span */
            if (e.shiftKey) {
                var r = s.getRangeAt(0);
                var prev = r.startContainer.nodeType === 1 ? r.startContainer.childNodes[r.startOffset - 1] : r.startContainer.previousSibling;
                if (prev && prev.classList && prev.classList.contains('wd-tab')) {
                    prev.remove(); markChg(); return;
                }
                var blk = activeBlock();
                if (blk && parseFloat(blk.style.marginLeft) > 0) {
                    blk.style.marginLeft = Math.max(0, parseFloat(blk.style.marginLeft) - 36) + 'pt';
                    markChg();
                }
                return;
            }
            var rng = s.getRangeAt(0);
            rng.deleteContents();
            var tabSpan = document.createElement('span');
            tabSpan.className = 'wd-tab';
            var wIn = 0.5;
            if (customTabStops.length) {
                var blk0 = activeBlock();
                var br = blk0 ? blk0.getBoundingClientRect() : dPage.getBoundingClientRect();
                var rr = rng.getBoundingClientRect();
                var curPx = Math.max(0, (rr.left || br.left) - br.left);
                var nextStop = customTabStops.find(function (px) { return px > curPx + 6 });
                if (nextStop) wIn = Math.max(0.15, (nextStop - curPx) / 96);
            }
            tabSpan.style.width = wIn.toFixed(2) + 'in';
            tabSpan.textContent = '\u00a0';
            rng.insertNode(tabSpan);
            var after = document.createRange();
            after.setStartAfter(tabSpan); after.collapse(true);
            s.removeAllRanges(); s.addRange(after);
            markChg();
            return;
        }

        /* Word keyboard shortcuts */
        if (mod && !e.shiftKey) {
            if (k === 'e') { e.preventDefault(); e.stopPropagation(); document.execCommand('justifyCenter'); markChg(); return }
            if (k === 'l') { e.preventDefault(); e.stopPropagation(); document.execCommand('justifyLeft'); markChg(); return }
            if (k === 'r') { e.preventDefault(); e.stopPropagation(); document.execCommand('justifyRight'); markChg(); return }
            if (k === 'j') { e.preventDefault(); e.stopPropagation(); document.execCommand('justifyFull'); markChg(); return }
            if (e.key === 'Enter') { e.preventDefault(); e.stopPropagation(); if ($('docbrk')) $('docbrk').click(); return }
            if (e.key === ']') { e.preventDefault(); e.stopPropagation(); changeFontSize(1); return }
            if (e.key === '[') { e.preventDefault(); e.stopPropagation(); changeFontSize(-1); return }
        }
        if (mod && e.shiftKey) {
            if (k === 'l') { e.preventDefault(); e.stopPropagation(); document.execCommand('insertUnorderedList'); markChg(); return }
            if (k === 'c') {
                e.preventDefault(); e.stopPropagation();
                var s1 = getSelection();
                var nd = s1 && s1.anchorNode;
                var el1 = nd && (nd.nodeType === 3 ? nd.parentNode : nd);
                if (el1) {
                    var cs = getComputedStyle(el1);
                    copiedFmt = {
                        fontFamily: cs.fontFamily, fontSize: cs.fontSize, fontWeight: cs.fontWeight,
                        fontStyle: cs.fontStyle, textDecoration: cs.textDecorationLine, color: cs.color,
                        backgroundColor: cs.backgroundColor
                    };
                    toast('Formatting copied (Ctrl+Shift+V to apply)');
                }
                return;
            }
            if (k === 'v' && copiedFmt) {
                e.preventDefault(); e.stopPropagation();
                var s2 = getSelection();
                if (s2 && s2.rangeCount && !s2.isCollapsed) {
                    var r2 = s2.getRangeAt(0), sp = document.createElement('span');
                    sp.style.fontFamily = copiedFmt.fontFamily;
                    sp.style.fontSize = copiedFmt.fontSize;
                    sp.style.fontWeight = copiedFmt.fontWeight;
                    sp.style.fontStyle = copiedFmt.fontStyle;
                    if (copiedFmt.textDecoration && copiedFmt.textDecoration !== 'none') sp.style.textDecoration = copiedFmt.textDecoration;
                    sp.style.color = copiedFmt.color;
                    if (copiedFmt.backgroundColor && copiedFmt.backgroundColor !== 'rgba(0, 0, 0, 0)') sp.style.backgroundColor = copiedFmt.backgroundColor;
                    try { sp.appendChild(r2.extractContents()); r2.insertNode(sp); markChg(); toast('Formatting applied') } catch (err) { }
                }
                return;
            }
        }
    }, true);

    /* AutoFormat As You Type (Auto-Lists + AutoCorrect + Smart Quotes) */
    var AUTO_MAP = {
        '(c)': '\u00a9', '(C)': '\u00a9',
        '(r)': '\u00ae', '(R)': '\u00ae',
        '(tm)': '\u2122', '(TM)': '\u2122',
        '->': '\u2192', '<-': '\u2190', '<->': '\u2194',
        '=>': '\u21d2', '--': '\u2014', '...': '\u2026'
    };
    dPage.addEventListener('input', function (e) {
        if (!isEd() || (e.inputType && e.inputType.indexOf('insert') !== 0)) return;
        var s = getSelection();
        if (!s || !s.rangeCount || !s.isCollapsed) return;
        var node = s.anchorNode;
        if (!node || node.nodeType !== 3 || !dPage.contains(node)) return;
        var txt = node.nodeValue, off = s.anchorOffset;
        var before = txt.slice(0, off);

        /* Auto-convert "- " or "* " or "1. " at start of paragraph into a list */
        var blk = activeBlock();
        if (blk && (blk.tagName === 'P' || blk.tagName === 'DIV')) {
            if (/^[-*][\s\u00a0]$/.test(before)) {
                node.nodeValue = txt.slice(2);
                var r1 = document.createRange(); r1.setStart(node, 0); r1.collapse(true);
                s.removeAllRanges(); s.addRange(r1);
                document.execCommand('insertUnorderedList');
                markChg();
                return;
            }
            if (/^1\.[\s\u00a0]$/.test(before)) {
                node.nodeValue = txt.slice(3);
                var r2 = document.createRange(); r2.setStart(node, 0); r2.collapse(true);
                s.removeAllRanges(); s.addRange(r2);
                document.execCommand('insertOrderedList');
                markChg();
                return;
            }
        }

        /* AutoCorrect on space */
        if ((e.data === ' ' || e.data === '\u00a0') && off >= 3) {
            var trimmed = before.slice(0, -1);
            for (var key in AUTO_MAP) {
                if (trimmed.endsWith(key)) {
                    var prevCh = trimmed.charAt(trimmed.length - key.length - 1);
                    if (!prevCh || /[\s\u00a0]/.test(prevCh) || key.charAt(0) === '(' || key === '--' || key === '...') {
                        var rep = AUTO_MAP[key];
                        var startIdx = off - 1 - key.length;
                        node.nodeValue = txt.slice(0, startIdx) + rep + '\u00a0' + txt.slice(off);
                        var r3 = document.createRange();
                        r3.setStart(node, startIdx + rep.length + 1); r3.collapse(true);
                        s.removeAllRanges(); s.addRange(r3);
                        markChg();
                        return;
                    }
                }
            }
        }

        /* Smart curly double quotes */
        if (e.data === '"' && off >= 1) {
            var chPrev = off >= 2 ? txt.charAt(off - 2) : '';
            var curly = (!chPrev || /[\s\u00a0(\[{]/.test(chPrev)) ? '\u201c' : '\u201d';
            node.nodeValue = txt.slice(0, off - 1) + curly + txt.slice(off);
            var r4 = document.createRange(); r4.setStart(node, off); r4.collapse(true);
            s.removeAllRanges(); s.addRange(r4);
        }
    });

    /* ========================================================================
     * 2. INTERACTIVE DRAGGABLE RULER & CUSTOM TAB STOPS
     * ====================================================================== */
    var guide = document.createElement('div');
    guide.id = 'wd-rguide';
    document.body.appendChild(guide);

    function renderTabStops() {
        var rmk = document.querySelector('#vwrul .rmk');
        if (!rmk) return;
        rmk.querySelectorAll('.wd-tstop').forEach(function (n) { n.remove() });
        var z = parseFloat(dPage.style.zoom) || 1;
        customTabStops.forEach(function (px) {
            var el = document.createElement('i');
            el.className = 'wd-tstop';
            el.title = 'Tab stop (' + (px / 96).toFixed(2) + ' in) — click to remove';
            el.dataset.px = String(px);
            el.style.left = (px * z) + 'px';
            rmk.appendChild(el);
        });
    }

    document.addEventListener('mousedown', function (e) {
        var rul = $('vwrul');
        if (!rul || rul.hidden || !rul.contains(e.target)) return;

        /* Remove tab stop on click */
        var ts = e.target.closest('.wd-tstop');
        if (ts) {
            e.preventDefault(); e.stopPropagation();
            var px = parseFloat(ts.dataset.px);
            customTabStops = customTabStops.filter(function (v) { return Math.abs(v - px) > 2 });
            renderTabStops();
            toast('Tab stop removed');
            return;
        }

        /* Drag indent handles (.mk1 = First-Line, .mk2 = Left Indent, .mk3 = Right Indent) */
        var mk = e.target.closest('.mk');
        if (mk && isEd()) {
            e.preventDefault(); e.stopPropagation();
            var kind = mk.classList.contains('mk1') ? 'first' : (mk.classList.contains('mk3') ? 'right' : 'left');
            var ri = mk.closest('.ri');
            if (!ri) return;
            var riRect = ri.getBoundingClientRect();
            var z = parseFloat(dPage.style.zoom) || 1;
            var m = parseFloat(dPage.style.getPropertyValue('--m')) || 96;
            var blk = activeBlock() || dPage.querySelector('p');
            guide.style.display = 'block';
            guide.style.left = e.clientX + 'px';

            function onMove(ev) {
                guide.style.left = ev.clientX + 'px';
                var relX = (ev.clientX - riRect.left) / z;
                if (kind === 'first') {
                    var delta = Math.max(-m + 12, Math.min(288, relX - m));
                    mk.style.left = ((m + delta) * z - 5) + 'px';
                    if (blk) blk.style.textIndent = Math.round(delta) + 'px';
                } else if (kind === 'left') {
                    var deltaL = Math.max(0, Math.min(360, relX - m));
                    mk.style.left = ((m + deltaL) * z - 5) + 'px';
                    if (blk) blk.style.marginLeft = Math.round(deltaL) + 'px';
                } else if (kind === 'right') {
                    var pw = riRect.width / z;
                    var deltaR = Math.max(0, Math.min(360, (pw - m) - relX));
                    mk.style.right = ((m + deltaR) * z - 5) + 'px';
                    if (blk) blk.style.marginRight = Math.round(deltaR) + 'px';
                }
            }
            function onUp() {
                guide.style.display = 'none';
                document.removeEventListener('mousemove', onMove);
                document.removeEventListener('mouseup', onUp);
                markChg();
            }
            document.addEventListener('mousemove', onMove);
            document.addEventListener('mouseup', onUp);
            return;
        }

        /* Click on ruler track (.rmk) -> add custom Tab Stop */
        var rmk = e.target.closest('.rmk');
        if (rmk) {
            e.preventDefault();
            var rRect = rmk.getBoundingClientRect();
            var z2 = parseFloat(dPage.style.zoom) || 1;
            var posPx = Math.round(((e.clientX - rRect.left) / z2) / 12) * 12;
            if (posPx > 6) {
                if (!customTabStops.some(function (v) { return Math.abs(v - posPx) < 8 })) {
                    customTabStops.push(posPx);
                    customTabStops.sort(function (a, b) { return a - b });
                    renderTabStops();
                    toast('Tab stop added at ' + (posPx / 96).toFixed(2) + ' in');
                }
            }
        }
    });

    /* Re-apply custom tab stops whenever ruler redraws */
    var rulEl = $('vwrul');
    if (rulEl) new MutationObserver(function () { if (customTabStops.length && !rulEl.querySelector('.wd-tstop')) renderTabStops() }).observe(rulEl, { childList: true });

    /* ========================================================================
     * 3. FLOATING (Ctrl) PASTE OPTIONS WIDGET
     * ====================================================================== */
    var pastePop = document.createElement('div');
    pastePop.id = 'wd-paste-pop';
    pastePop.innerHTML =
        '<span class="wp-lbl">Paste (Ctrl)</span>' +
        '<button type="button" data-pm="src" class="on" title="Keep Source Formatting">Keep Source</button>' +
        '<button type="button" data-pm="merge" title="Merge Formatting">Merge</button>' +
        '<button type="button" data-pm="text" title="Keep Text Only">Plain Text</button>';
    document.body.appendChild(pastePop);

    var lastPaste = null;
    function hidePastePop() { pastePop.classList.remove('on'); lastPaste = null }

    function cleanMergeHtml(html) {
        var box = document.createElement('div');
        box.innerHTML = html;
        box.querySelectorAll('script,style,meta,link').forEach(function (n) { n.remove() });
        box.querySelectorAll('*').forEach(function (el) {
            el.removeAttribute('class');
            if (el.style) {
                el.style.fontFamily = ''; el.style.fontSize = ''; el.style.color = '';
                el.style.backgroundColor = ''; el.style.background = ''; el.style.lineHeight = '';
            }
        });
        return box.innerHTML;
    }

    dPage.addEventListener('paste', function (e) {
        if (!isEd()) return;
        var cd = e.clipboardData;
        if (!cd) return;
        var html = cd.getData('text/html'), plain = cd.getData('text/plain');
        if (!html || !plain) return;
        /* Only show Paste Options when pasting formatted HTML */
        var beforeHtml = dPage.innerHTML;
        var sel = getSelection();
        var rect = sel && sel.rangeCount ? sel.getRangeAt(0).getBoundingClientRect() : null;
        setTimeout(function () {
            var afterSrc = dPage.innerHTML;
            if (afterSrc === beforeHtml) return;
            lastPaste = { before: beforeHtml, src: afterSrc, html: html, plain: plain };
            pastePop.querySelectorAll('button').forEach(function (b) { b.classList.toggle('on', b.dataset.pm === 'src') });
            var curSel = getSelection();
            var r = (curSel && curSel.rangeCount && curSel.getRangeAt(0).getBoundingClientRect()) || rect;
            var left = Math.max(12, Math.min(innerWidth - 320, (r && r.right ? r.right : 200) + 8));
            var top = Math.max(60, Math.min(innerHeight - 52, (r && r.bottom ? r.bottom : 180) + 6));
            pastePop.style.left = left + 'px';
            pastePop.style.top = top + 'px';
            pastePop.classList.add('on');
        }, 20);
    });

    pastePop.addEventListener('click', function (e) {
        var b = e.target.closest('button[data-pm]');
        if (!b || !lastPaste) return;
        var mode = b.dataset.pm;
        pastePop.querySelectorAll('button').forEach(function (x) { x.classList.toggle('on', x === b) });
        if (mode === 'src') {
            dPage.innerHTML = lastPaste.src;
        } else {
            dPage.innerHTML = lastPaste.before;
            dPage.focus();
            var s = getSelection(), r = document.createRange();
            r.selectNodeContents(dPage); r.collapse(false);
            s.removeAllRanges(); s.addRange(r);
            if (mode === 'merge') document.execCommand('insertHTML', false, cleanMergeHtml(lastPaste.html));
            else document.execCommand('insertText', false, lastPaste.plain);
        }
        markChg();
        toast(mode === 'src' ? 'Kept source formatting' : (mode === 'merge' ? 'Merged formatting' : 'Kept plain text only'));
    });

    document.addEventListener('mousedown', function (e) {
        if (pastePop.classList.contains('on') && !pastePop.contains(e.target)) hidePastePop();
    });
    dPage.addEventListener('keydown', function (e) {
        if (pastePop.classList.contains('on') && !e.ctrlKey && !e.metaKey) hidePastePop();
    });

    /* ========================================================================
     * 4. LOCAL CRASH RECOVERY / UNSAVED DRAFT AUTO-RESTORE
     * ====================================================================== */
    var REC_KEY = 'md_recovery_drafts_v1';
    function loadDrafts() { try { return JSON.parse(localStorage.getItem(REC_KEY) || '[]') } catch (e) { return [] } }
    function saveDrafts(arr) { try { localStorage.setItem(REC_KEY, JSON.stringify(arr)) } catch (e) { } }

    var recTmr = 0;
    function snapshotDraft() {
        var cur = hooks().getCur && hooks().getCur();
        if (!cur || cur.kind !== 'docx' || (!cur.dirty && !cur.isNew)) return;
        var html = dPage.innerHTML || '';
        if (!html.replace(/<[^>]*>/g, '').trim()) return;
        if (html.length > 450000) return; /* safety cap for localStorage */
        var list = loadDrafts().filter(function (x) { return x.name !== cur.name });
        list.unshift({ name: cur.name, html: html, ts: Date.now() });
        saveDrafts(list.slice(0, 5));
    }
    dPage.addEventListener('input', function () { clearTimeout(recTmr); recTmr = setTimeout(snapshotDraft, 2500) });
    window.addEventListener('beforeunload', snapshotDraft);

    /* Show Document Recovery banner if previous session left unsaved drafts */
    var prevDrafts = loadDrafts();
    if (prevDrafts.length) {
        var bar = document.createElement('div');
        bar.id = 'wd-recbar';
        bar.className = 'on';
        var latest = prevDrafts[0];
        var agoMin = Math.max(1, Math.round((Date.now() - (latest.ts || Date.now())) / 60000));
        bar.innerHTML =
            '<span><b>Document Recovery:</b> Found ' + prevDrafts.length + ' unsaved draft' + (prevDrafts.length > 1 ? 's' : '') + ' (\u201c' + String(latest.name).replace(/[<>&"]/g, '') + '\u201d, ' + agoMin + 'm ago).</span>' +
            '<span class="wr-acts">' +
                '<button type="button" class="pri" data-ra="recover">Recover Draft</button>' +
                '<button type="button" data-ra="dismiss">Dismiss</button>' +
            '</span>';
        var docmain = $('docmain');
        if (docmain) docmain.insertBefore(bar, docmain.firstChild);
        bar.addEventListener('click', function (e) {
            var b = e.target.closest('button[data-ra]'); if (!b) return;
            if (b.dataset.ra === 'recover') {
                var h = hooks();
                prevDrafts.forEach(function (dr) {
                    var nm = dr.name || 'Recovered.docx';
                    var id = h.nextSeq ? h.nextSeq() : Date.now();
                    if (h.registerDoc) {
                        h.registerDoc({
                            id: id, key: 'rec|' + id, file: new File([], nm), handle: null,
                            name: nm, path: nm, dir: '', ext: 'docx', kind: 'docx',
                            date: new Date(dr.ts || Date.now()), dirty: true, loaded: true,
                            html: dr.html, isNew: true
                        });
                    }
                });
                saveDrafts([]);
                bar.classList.remove('on');
                toast('Recovered ' + prevDrafts.length + ' draft' + (prevDrafts.length > 1 ? 's' : ''));
            } else {
                saveDrafts([]);
                bar.classList.remove('on');
            }
        });
    }

    /* =========================================================================
       6. DOCX HOME -> PARAGRAPH DIALOG LAUNCHER + FULL WORD PARAGRAPH DIALOG
          (Indents and Spacing + Line and Page Breaks + Live Preview)
       ========================================================================= */
    (function initWordParagraphDialog() {
        var styleEl = document.createElement('style');
        styleEl.textContent = [
            '#doctools .rpane[data-p="home"] .wg{position:relative}',
            '#wp-paraln{position:absolute;right:2px;bottom:2px;width:14px;height:14px;padding:0;border:1px solid transparent;border-radius:2px;background:transparent;color:var(--mute);cursor:pointer;display:flex;align-items:center;justify-content:center}',
            '#wp-paraln:hover{background:var(--card);border-color:var(--line);color:var(--ink)}',
            '#wp-paraln svg{width:10px;height:10px;fill:none;stroke:currentColor;stroke-width:1.4;stroke-linecap:round;stroke-linejoin:round}',
            'dialog#wp-paradlg{padding:0;border:1px solid var(--line);border-radius:6px !important;background:var(--panel);color:var(--ink);width:448px;max-width:95vw;box-shadow:0 16px 40px rgba(0,0,0,.45);font:12.5px/1.35 "Segoe UI",system-ui,sans-serif;overflow:hidden}',
            'dialog#wp-paradlg::backdrop{background:rgba(0,0,0,.35)}',
            '#wp-paradlg .wpd-hd{display:flex;align-items:center;justify-content:space-between;padding:8px 14px;border-bottom:1px solid var(--line);font:600 13.5px "Segoe UI",system-ui,sans-serif}',
            '#wp-paradlg .wpd-x{width:24px;height:24px;padding:0;border:0;border-radius:4px;background:transparent;color:var(--mute);font-size:17px;cursor:pointer;line-height:1;display:flex;align-items:center;justify-content:center;outline:none}',
            '#wp-paradlg .wpd-x:hover{background:var(--card);color:var(--ink)}',
            '#wp-paradlg .wpd-x:focus-visible{box-shadow:0 0 0 2px var(--accent)}',
            '#wp-paradlg .wpd-tabs{display:flex;gap:2px;padding:8px 14px 0;border-bottom:1px solid var(--line)}',
            '#wp-paradlg .wpd-tabs button{padding:6px 12px;border:1px solid transparent;border-bottom:0;border-radius:4px 4px 0 0;background:transparent;color:var(--mute);font:500 12.5px "Segoe UI",system-ui,sans-serif;cursor:pointer;margin-bottom:-1px}',
            '#wp-paradlg .wpd-tabs button.on{background:var(--panel);border-color:var(--line);color:var(--ink);font-weight:600}',
            '#wp-paradlg .wpd-body{padding:12px 16px;min-height:332px;box-sizing:border-box}',
            '#wp-paradlg .wpd-sec{display:flex;align-items:center;gap:8px;font:600 12px "Segoe UI",system-ui,sans-serif;color:var(--ink);margin:10px 0 7px}',
            '#wp-paradlg .wpd-sec:first-child{margin-top:0}',
            '#wp-paradlg .wpd-sec::after{content:"";flex:1;height:1px;background:var(--line)}',
            '#wp-paradlg .wpd-grid{display:grid;grid-template-columns:1fr 1fr;gap:7px 14px;align-items:center}',
            '#wp-paradlg .wpd-row{display:flex;align-items:center;gap:8px;margin-bottom:6px}',
            '#wp-paradlg .wpd-row label{min-width:86px;color:var(--ink)}',
            '#wp-paradlg .wpd-f{display:flex;align-items:center;justify-content:space-between;gap:8px}',
            '#wp-paradlg .wpd-f>span{white-space:nowrap;color:var(--ink)}',
            '#wp-paradlg select,#wp-paradlg input[type="number"]{height:24px;border:1px solid var(--line);border-radius:3px;background:var(--card);color:var(--ink);padding:0 6px;font:12px "Segoe UI",system-ui,sans-serif;box-sizing:border-box}',
            '#wp-paradlg input[type="number"]{width:74px}',
            '#wp-paradlg select{min-width:108px}',
            '#wp-paradlg .wpd-chk{display:flex;align-items:center;gap:7px;margin:5px 0;cursor:pointer;user-select:none}',
            '#wp-paradlg .wpd-chk input{accent-color:var(--accent);margin:0;flex:0 0 auto}',
            '#wp-paradlg .wpd-pvwrap{border:1px solid var(--line);border-radius:3px;background:#fff;color:#111827;padding:6px 12px;height:88px;overflow:hidden;box-sizing:border-box;font:8.5px/1.22 "Segoe UI",Calibri,sans-serif}',
            '#wp-paradlg .wpd-pvwrap .pv-dim{color:#9ca3af;margin:0}',
            '#wp-paradlg .wpd-pvwrap .pv-cur{color:#111827;margin:0}',
            '#wp-paradlg .wpd-ft{display:flex;align-items:center;justify-content:space-between;gap:8px;padding:10px 16px;border-top:1px solid var(--line);background:color-mix(in srgb,var(--card) 55%,transparent)}',
            '#wp-paradlg .wpd-ft-l,#wp-paradlg .wpd-ft-r{display:flex;align-items:center;gap:8px}',
            '#wp-paradlg .wpd-btn{height:28px;padding:0 14px;border:1px solid var(--line);border-radius:4px;background:var(--card);color:var(--ink);font:500 12.5px "Segoe UI",system-ui,sans-serif;cursor:pointer}',
            '#wp-paradlg .wpd-btn:hover{border-color:var(--accent)}',
            '#wp-paradlg .wpd-btn.pri{background:var(--accent);border-color:var(--accent);color:#fff;font-weight:600;min-width:74px}'
        ].join('\n');
        document.head.appendChild(styleEl);

        var dlg = null, savedRange = null;

        function getSelectedBlocks() {
            var page = $('docpage');
            if (!page) return [];
            var blocks = [];
            var sel = window.getSelection && window.getSelection();
            var range = savedRange || (sel && sel.rangeCount ? sel.getRangeAt(0) : null);
            function nearestBlock(node) {
                var el = node && (node.nodeType === 3 ? node.parentElement : node);
                while (el && el !== page) {
                    if (/^(P|DIV|H1|H2|H3|H4|H5|H6|LI|BLOCKQUOTE)$/.test(el.tagName)) return el;
                    el = el.parentElement;
                }
                return null;
            }
            if (range && page.contains(range.commonAncestorContainer)) {
                var all = page.querySelectorAll('p, div, h1, h2, h3, h4, h5, h6, li, blockquote');
                [].forEach.call(all, function (el) {
                    if (el.closest('table') && el.tagName === 'DIV') return;
                    try { if (range.intersectsNode(el)) blocks.push(el); } catch (e) {}
                });
                if (!blocks.length) {
                    var b0 = nearestBlock(range.startContainer);
                    if (b0) blocks.push(b0);
                }
            }
            if (!blocks.length) {
                var first = page.querySelector('p, h1, h2, h3, div, li');
                if (first) blocks.push(first);
            }
            return blocks;
        }

        function ensureDialog() {
            if (dlg) return dlg;
            dlg = document.createElement('dialog');
            dlg.id = 'wp-paradlg';
            dlg.setAttribute('aria-label', 'Paragraph');
            dlg.innerHTML =
                '<div class="wpd-hd"><span>Paragraph</span><button type="button" class="wpd-x" id="wpd-x" aria-label="Close">\u00d7</button></div>' +
                '<div class="wpd-tabs" role="tablist">' +
                    '<button type="button" role="tab" class="on" data-t="is"><u>I</u>ndents and Spacing</button>' +
                    '<button type="button" role="tab" data-t="lb">Line and <u>P</u>age Breaks</button>' +
                '</div>' +
                '<div class="wpd-body">' +
                    '<div id="wpd-p-is">' +
                        '<div class="wpd-sec">General</div>' +
                        '<div class="wpd-row"><label for="wpd-align">Alignment:</label><select id="wpd-align"><option value="left">Left</option><option value="center">Centered</option><option value="right">Right</option><option value="justify">Justified</option></select></div>' +
                        '<div class="wpd-row"><label for="wpd-outl"><u>O</u>utline level:</label><select id="wpd-outl"><option value="0">Body Text</option><option value="1">Level 1</option><option value="2">Level 2</option><option value="3">Level 3</option><option value="4">Level 4</option><option value="5">Level 5</option><option value="6">Level 6</option></select><label class="wpd-chk" style="margin:0 0 0 8px;min-width:0"><input type="checkbox" id="wpd-col"><span>Collapsed by default</span></label></div>' +
                        '<div class="wpd-sec">Indentation</div>' +
                        '<div class="wpd-grid">' +
                            '<div class="wpd-f"><span><u>L</u>eft (in):</span><input type="number" id="wpd-indl" step="0.1" min="-5" max="10" value="0"></div>' +
                            '<div class="wpd-f"><span><u>S</u>pecial:</span><select id="wpd-spec"><option value="none">(none)</option><option value="first">First line</option><option value="hanging">Hanging</option></select></div>' +
                            '<div class="wpd-f"><span><u>R</u>ight (in):</span><input type="number" id="wpd-indr" step="0.1" min="-5" max="10" value="0"></div>' +
                            '<div class="wpd-f"><span>B<u>y</u> (in):</span><input type="number" id="wpd-specby" step="0.1" min="0" max="5" value="0.5" disabled></div>' +
                        '</div>' +
                        '<label class="wpd-chk"><input type="checkbox" id="wpd-mir"><span><u>M</u>irror indents</span></label>' +
                        '<div class="wpd-sec">Spacing</div>' +
                        '<div class="wpd-grid">' +
                            '<div class="wpd-f"><span><u>B</u>efore (pt):</span><input type="number" id="wpd-spb" step="2" min="0" max="200" value="0"></div>' +
                            '<div class="wpd-f"><span>Li<u>n</u>e spacing:</span><select id="wpd-ls"><option value="single">Single</option><option value="1.5">1.5 lines</option><option value="double">Double</option><option value="atleast">At least</option><option value="exactly">Exactly</option><option value="multiple" selected>Multiple</option></select></div>' +
                            '<div class="wpd-f"><span><u>A</u>fter (pt):</span><input type="number" id="wpd-spa" step="2" min="0" max="200" value="8"></div>' +
                            '<div class="wpd-f"><span>A<u>t</u>:</span><input type="number" id="wpd-lsat" step="0.05" min="0.5" max="20" value="1.15"></div>' +
                        '</div>' +
                        '<label class="wpd-chk"><input type="checkbox" id="wpd-same"><span>Don\'t add spa<u>c</u>e between paragraphs of the same style</span></label>' +
                    '</div>' +
                    '<div id="wpd-p-lb" hidden>' +
                        '<div class="wpd-sec">Pagination</div>' +
                        '<label class="wpd-chk"><input type="checkbox" id="wpd-widow" checked><span><u>W</u>idow/Orphan control</span></label>' +
                        '<label class="wpd-chk"><input type="checkbox" id="wpd-knext"><span>Keep with ne<u>x</u>t</span></label>' +
                        '<label class="wpd-chk"><input type="checkbox" id="wpd-ktog"><span><u>K</u>eep lines together</span></label>' +
                        '<label class="wpd-chk"><input type="checkbox" id="wpd-pbb"><span>Page <u>b</u>reak before</span></label>' +
                        '<div class="wpd-sec">Formatting exceptions</div>' +
                        '<label class="wpd-chk"><input type="checkbox" id="wpd-supln"><span><u>S</u>uppress line numbers</span></label>' +
                        '<label class="wpd-chk"><input type="checkbox" id="wpd-nohy"><span><u>D</u>on\'t hyphenate</span></label>' +
                        '<div class="wpd-sec">Textbox options</div>' +
                        '<div class="wpd-row"><label for="wpd-twrap">Tight w<u>r</u>ap:</label><select id="wpd-twrap"><option value="none">None</option><option value="all">All lines</option><option value="firstlast">First and last lines</option><option value="first">First line only</option><option value="last">Last line only</option></select></div>' +
                    '</div>' +
                    '<div class="wpd-sec">Preview</div>' +
                    '<div class="wpd-pvwrap">' +
                        '<p class="pv-dim">Previous Paragraph Previous Paragraph Previous Paragraph Previous Paragraph Previous Paragraph Previous Paragraph</p>' +
                        '<p class="pv-cur" id="wpd-pvcur">Sample Text Sample Text Sample Text Sample Text Sample Text Sample Text Sample Text Sample Text Sample Text Sample Text Sample Text Sample Text</p>' +
                        '<p class="pv-dim">Following Paragraph Following Paragraph Following Paragraph Following Paragraph Following Paragraph Following Paragraph</p>' +
                    '</div>' +
                '</div>' +
                '<div class="wpd-ft">' +
                    '<div class="wpd-ft-l">' +
                        '<button type="button" class="wpd-btn" id="wpd-tabs-btn"><u>T</u>abs...</button>' +
                        '<button type="button" class="wpd-btn" id="wpd-def-btn">Set As <u>D</u>efault</button>' +
                    '</div>' +
                    '<div class="wpd-ft-r">' +
                        '<button type="button" class="wpd-btn pri" id="wpd-ok">OK</button>' +
                        '<button type="button" class="wpd-btn" id="wpd-cancel">Cancel</button>' +
                    '</div>' +
                '</div>';
            document.body.appendChild(dlg);

            /* Tab switching */
            [].forEach.call(dlg.querySelectorAll('.wpd-tabs button'), function (b) {
                b.onclick = function () {
                    var t = b.dataset.t;
                    [].forEach.call(dlg.querySelectorAll('.wpd-tabs button'), function (x) { x.classList.toggle('on', x === b); });
                    dlg.querySelector('#wpd-p-is').hidden = (t !== 'is');
                    dlg.querySelector('#wpd-p-lb').hidden = (t !== 'lb');
                };
            });

            function updatePreview() {
                var pv = dlg.querySelector('#wpd-pvcur'); if (!pv) return;
                var al = dlg.querySelector('#wpd-align').value;
                var il = parseFloat(dlg.querySelector('#wpd-indl').value) || 0;
                var ir = parseFloat(dlg.querySelector('#wpd-indr').value) || 0;
                var sp = dlg.querySelector('#wpd-spec').value;
                var sb = parseFloat(dlg.querySelector('#wpd-specby').value) || 0;
                var bf = parseFloat(dlg.querySelector('#wpd-spb').value) || 0;
                var af = parseFloat(dlg.querySelector('#wpd-spa').value) || 0;
                var ls = dlg.querySelector('#wpd-ls').value;
                var at = parseFloat(dlg.querySelector('#wpd-lsat').value) || 1.15;
                dlg.querySelector('#wpd-specby').disabled = (sp === 'none');
                var lh = ls === 'single' ? 1.05 : ls === '1.5' ? 1.5 : ls === 'double' ? 2.0 : ls === 'multiple' ? Math.max(0.7, Math.min(4, at)) : 1.2;
                pv.style.textAlign = al;
                pv.style.marginLeft = Math.max(0, Math.round(il * 18)) + 'px';
                pv.style.marginRight = Math.max(0, Math.round(ir * 18)) + 'px';
                pv.style.textIndent = sp === 'first' ? Math.round(sb * 18) + 'px' : sp === 'hanging' ? (-Math.round(sb * 18)) + 'px' : '0px';
                pv.style.marginTop = Math.min(18, Math.round(bf * 0.5)) + 'px';
                pv.style.marginBottom = Math.min(18, Math.round(af * 0.5)) + 'px';
                pv.style.lineHeight = String(lh);
            }

            dlg.querySelector('#wpd-ls').addEventListener('change', function () {
                var v = this.value, atInp = dlg.querySelector('#wpd-lsat');
                if (v === 'single') atInp.value = '1';
                else if (v === '1.5') atInp.value = '1.5';
                else if (v === 'double') atInp.value = '2';
                else if (v === 'atleast' || v === 'exactly') atInp.value = '12';
                else if (v === 'multiple') atInp.value = '1.15';
                updatePreview();
            });
            dlg.addEventListener('input', updatePreview);
            dlg.addEventListener('change', updatePreview);

            dlg.querySelector('#wpd-x').onclick = dlg.querySelector('#wpd-cancel').onclick = function () { dlg.close(); };
            dlg.querySelector('#wpd-tabs-btn').onclick = function () {
                var pos = prompt('Default tab stop position (inches):', '0.5');
                if (pos !== null && !isNaN(parseFloat(pos))) {
                    var page = $('docpage');
                    if (page) page.style.tabSize = Math.max(1, Math.round(parseFloat(pos) * 8));
                    toast('Updated default tab stop to ' + parseFloat(pos) + '".');
                }
            };
            dlg.querySelector('#wpd-def-btn').onclick = function () {
                try {
                    localStorage.setItem('md_para_default', JSON.stringify({
                        al: dlg.querySelector('#wpd-align').value,
                        spb: dlg.querySelector('#wpd-spb').value,
                        spa: dlg.querySelector('#wpd-spa').value,
                        ls: dlg.querySelector('#wpd-ls').value,
                        lsat: dlg.querySelector('#wpd-lsat').value
                    }));
                } catch (e) {}
                toast('Saved as default paragraph formatting.');
            };
            dlg.querySelector('#wpd-ok').onclick = function () {
                var blocks = getSelectedBlocks();
                var al = dlg.querySelector('#wpd-align').value;
                var il = parseFloat(dlg.querySelector('#wpd-indl').value) || 0;
                var ir = parseFloat(dlg.querySelector('#wpd-indr').value) || 0;
                var sp = dlg.querySelector('#wpd-spec').value;
                var sb = parseFloat(dlg.querySelector('#wpd-specby').value) || 0;
                var bf = parseFloat(dlg.querySelector('#wpd-spb').value) || 0;
                var af = parseFloat(dlg.querySelector('#wpd-spa').value) || 0;
                var ls = dlg.querySelector('#wpd-ls').value;
                var at = parseFloat(dlg.querySelector('#wpd-lsat').value) || 1.15;
                var knext = dlg.querySelector('#wpd-knext').checked;
                var ktog = dlg.querySelector('#wpd-ktog').checked;
                var pbb = dlg.querySelector('#wpd-pbb').checked;
                var nohy = dlg.querySelector('#wpd-nohy').checked;
                var lhCss = ls === 'single' ? '1.08' : ls === '1.5' ? '1.5' : ls === 'double' ? '2' :
                    (ls === 'atleast' || ls === 'exactly') ? (Math.max(6, at) + 'pt') : String(Math.max(0.5, at));
                blocks.forEach(function (el) {
                    el.style.textAlign = al;
                    el.style.marginLeft = (sp === 'hanging' ? (il + sb) : il) + 'in';
                    el.style.marginRight = ir + 'in';
                    el.style.textIndent = sp === 'first' ? (sb + 'in') : sp === 'hanging' ? (-sb + 'in') : '0';
                    el.style.marginTop = bf + 'pt';
                    el.style.marginBottom = af + 'pt';
                    el.style.lineHeight = lhCss;
                    el.style.breakAfter = knext ? 'avoid' : '';
                    el.style.breakInside = ktog ? 'avoid' : '';
                    el.style.breakBefore = pbb ? 'page' : '';
                    el.style.hyphens = nohy ? 'none' : '';
                });
                var page = $('docpage');
                if (page) page.dispatchEvent(new Event('input', { bubbles: true }));
                dlg.close();
                toast('Applied Paragraph settings.');
            };
            dlg._updatePreview = updatePreview;
            return dlg;
        }

        function openParagraphDialog() {
            var sel = window.getSelection && window.getSelection();
            savedRange = (sel && sel.rangeCount) ? sel.getRangeAt(0).cloneRange() : null;
            var d = ensureDialog();
            var blocks = getSelectedBlocks();
            var b0 = blocks[0];
            if (b0) {
                var cs = getComputedStyle(b0);
                var al = cs.textAlign;
                d.querySelector('#wpd-align').value = /^(center|right|justify)$/.test(al) ? al : 'left';
                var mlIn = Math.round((parseFloat(cs.marginLeft) / 96) * 100) / 100;
                var mrIn = Math.round((parseFloat(cs.marginRight) / 96) * 100) / 100;
                var tiIn = Math.round((parseFloat(cs.textIndent) / 96) * 100) / 100;
                d.querySelector('#wpd-indl').value = isFinite(mlIn) ? mlIn : 0;
                d.querySelector('#wpd-indr').value = isFinite(mrIn) ? mrIn : 0;
                if (tiIn > 0.01) { d.querySelector('#wpd-spec').value = 'first'; d.querySelector('#wpd-specby').value = tiIn; }
                else if (tiIn < -0.01) { d.querySelector('#wpd-spec').value = 'hanging'; d.querySelector('#wpd-specby').value = Math.abs(tiIn); }
                else { d.querySelector('#wpd-spec').value = 'none'; d.querySelector('#wpd-specby').value = '0.5'; }
                d.querySelector('#wpd-spb').value = Math.round(parseFloat(cs.marginTop) * 0.75) || 0;
                d.querySelector('#wpd-spa').value = Math.round(parseFloat(cs.marginBottom) * 0.75) || 8;
                d.querySelector('#wpd-knext').checked = cs.breakAfter === 'avoid';
                d.querySelector('#wpd-ktog').checked = cs.breakInside === 'avoid';
                d.querySelector('#wpd-pbb').checked = cs.breakBefore === 'page';
                d.querySelector('#wpd-nohy').checked = cs.hyphens === 'none';
            }
            /* Default to first tab */
            d.querySelector('.wpd-tabs button[data-t="is"]').click();
            d._updatePreview();
            if (!d.open) d.showModal();
        }

        function attachLauncher() {
            if ($('wp-paraln')) return true;
            var home = document.querySelector('#doctools .rpane[data-p="home"]');
            if (!home) return false;
            var groups = home.querySelectorAll('.wg');
            for (var i = 0; i < groups.length; i++) {
                var lbl = groups[i].querySelector('.wl');
                if (lbl && lbl.textContent.trim() === 'Paragraph') {
                    var btn = document.createElement('button');
                    btn.type = 'button'; btn.id = 'wp-paraln';
                    btn.title = 'Paragraph Settings';
                    btn.setAttribute('aria-label', 'Paragraph Settings');
                    btn.innerHTML = '<svg viewBox="0 0 12 12"><path d="M2 8V2h6M5 5l5 5M10 6.5V10H6.5"/></svg>';
                    btn.onmousedown = function (e) { e.preventDefault(); };
                    btn.onclick = openParagraphDialog;
                    groups[i].appendChild(btn);
                    return true;
                }
            }
            return false;
        }

        if (!attachLauncher()) {
            var tries = 0;
            var iv = setInterval(function () {
                if (attachLauncher() || ++tries > 40) clearInterval(iv);
            }, 150);
        }
    })();

    /* =========================================================================
       7. DOCX HOME -> STYLES DIALOG LAUNCHER + FLOATING WORD STYLES PANE
          (Clear All, Normal..List Paragraph, Show Preview, Disable Linked Styles,
           New Style, Style Inspector, Manage Styles, Options...)
       ========================================================================= */
    (function initWordStylesPane() {
        var styleEl = document.createElement('style');
        styleEl.textContent = [
            '#wp-styln{position:absolute;right:2px;bottom:2px;width:14px;height:14px;padding:0;border:1px solid transparent;border-radius:2px;background:transparent;color:var(--mute);cursor:pointer;display:flex;align-items:center;justify-content:center}',
            '#wp-styln:hover{background:var(--card);border-color:var(--line);color:var(--ink)}',
            '#wp-styln svg{width:10px;height:10px;fill:none;stroke:currentColor;stroke-width:1.4;stroke-linecap:round;stroke-linejoin:round}',
            '#wp-stypane{position:fixed;top:172px;right:18px;width:248px;z-index:260;background:var(--panel);color:var(--ink);border:1px solid var(--line);border-radius:4px;box-shadow:0 10px 28px rgba(0,0,0,.38);font:12px/1.35 "Segoe UI",system-ui,sans-serif;display:flex;flex-direction:column;user-select:none}',
            '#wp-stypane[hidden]{display:none}',
            '#wp-stypane .wps-hd{display:flex;align-items:center;justify-content:space-between;padding:8px 10px 6px 12px;cursor:move;font:600 14px "Segoe UI",system-ui,sans-serif;color:var(--ink)}',
            '#wp-stypane .wps-hd-btns{display:flex;align-items:center;gap:2px}',
            '#wp-stypane .wps-ic{width:22px;height:22px;padding:0;border:0;border-radius:3px;background:transparent;color:var(--mute);cursor:pointer;display:flex;align-items:center;justify-content:center;font-size:14px;line-height:1}',
            '#wp-stypane .wps-ic:hover{background:var(--card);color:var(--ink)}',
            '#wp-stypane .wps-list{margin:0 10px;background:#fff;color:#111827;border:1px solid var(--line);border-radius:2px;height:316px;overflow-y:auto;padding:2px 0;box-sizing:border-box}',
            '#wp-stypane .wps-row{width:100%;display:flex;align-items:center;justify-content:space-between;gap:6px;padding:3px 8px;border:1.5px solid transparent;border-radius:2px !important;background:transparent;color:#111827;text-align:left;cursor:pointer;font:12px/1.3 "Segoe UI",Calibri,sans-serif;box-sizing:border-box}',
            '#wp-stypane .wps-row:hover{background:#eef3fb}',
            '#wp-stypane .wps-row.on{border-color:#2b579a;background:rgba(43,87,154,.08)}',
            '#wp-stypane .wps-nm{overflow:hidden;text-overflow:ellipsis;white-space:nowrap;flex:1;min-width:0}',
            '#wp-stypane .wps-gl{flex:0 0 auto;font:600 11px/1 "Segoe UI",Georgia,serif;color:#6b7280;letter-spacing:-.3px;min-width:16px;text-align:right}',
            '#wp-stypane .wps-gl.lk{text-decoration:underline}',
            '#wp-stypane .wps-opts{padding:7px 10px 4px;display:flex;flex-direction:column;gap:4px}',
            '#wp-stypane .wps-chk{display:flex;align-items:center;gap:7px;cursor:pointer;font:12px "Segoe UI",system-ui,sans-serif;color:var(--ink)}',
            '#wp-stypane .wps-chk input{accent-color:var(--accent);margin:0}',
            '#wp-stypane .wps-insp{margin:4px 10px 2px;padding:7px 8px;border:1px solid var(--line);border-radius:3px;background:var(--card);font:11.5px/1.35 "Segoe UI",system-ui,sans-serif;color:var(--ink)}',
            '#wp-stypane .wps-insp[hidden]{display:none}',
            '#wp-stypane .wps-insp-t{font-weight:600;margin-bottom:4px;display:flex;justify-content:space-between;align-items:center}',
            '#wp-stypane .wps-insp-row{color:var(--mute);margin:2px 0;word-break:break-word}',
            '#wp-stypane .wps-insp-row b{color:var(--ink);font-weight:600}',
            '#wp-stypane .wps-ft{display:flex;align-items:center;justify-content:space-between;gap:6px;padding:6px 10px 9px}',
            '#wp-stypane .wps-ft-l{display:flex;align-items:center;gap:5px}',
            '#wp-stypane .wps-tbtn{width:26px;height:24px;padding:0;border:1px solid var(--line);border-radius:3px;background:var(--card);color:var(--ink);cursor:pointer;display:flex;align-items:center;justify-content:center}',
            '#wp-stypane .wps-tbtn:hover{border-color:var(--accent)}',
            '#wp-stypane .wps-tbtn.on{border-color:var(--accent);background:color-mix(in srgb,var(--accent) 16%,var(--card))}',
            '#wp-stypane .wps-tbtn svg{width:16px;height:16px}',
            '#wp-stypane .wps-obtn{height:24px;padding:0 11px;border:1px solid var(--line);border-radius:3px;background:var(--card);color:var(--ink);font:500 12px "Segoe UI",system-ui,sans-serif;cursor:pointer}',
            '#wp-stypane .wps-obtn:hover{border-color:var(--accent)}',
            'dialog.wp-stydlg{padding:0;border:1px solid var(--line);border-radius:6px !important;background:var(--panel);color:var(--ink);width:340px;max-width:94vw;box-shadow:0 14px 36px rgba(0,0,0,.42);font:12.5px/1.35 "Segoe UI",system-ui,sans-serif;overflow:hidden}',
            'dialog.wp-stydlg::backdrop{background:rgba(0,0,0,.32)}',
            'dialog.wp-stydlg .sd-hd{display:flex;align-items:center;justify-content:space-between;padding:8px 12px;border-bottom:1px solid var(--line);font:600 13px "Segoe UI",system-ui,sans-serif}',
            'dialog.wp-stydlg .sd-bd{padding:12px 14px;display:flex;flex-direction:column;gap:8px}',
            'dialog.wp-stydlg .sd-row{display:flex;align-items:center;justify-content:space-between;gap:8px}',
            'dialog.wp-stydlg input[type="text"],dialog.wp-stydlg input[type="number"],dialog.wp-stydlg select{height:25px;border:1px solid var(--line);border-radius:3px;background:var(--card);color:var(--ink);padding:0 6px;font:12px "Segoe UI",system-ui,sans-serif;box-sizing:border-box}',
            'dialog.wp-stydlg .sd-ft{display:flex;justify-content:flex-end;gap:8px;padding:9px 14px;border-top:1px solid var(--line)}',
            'dialog.wp-stydlg .sd-btn{height:26px;padding:0 12px;border:1px solid var(--line);border-radius:4px;background:var(--card);color:var(--ink);font:500 12px "Segoe UI",system-ui,sans-serif;cursor:pointer}',
            'dialog.wp-stydlg .sd-btn.pri{background:var(--accent);border-color:var(--accent);color:#fff;font-weight:600}'
        ].join('\n');
        document.head.appendChild(styleEl);

        var F = 'Calibri,Aptos,"Segoe UI",sans-serif';
        var FL = '"Calibri Light",Calibri,"Segoe UI",sans-serif';
        var BL = '#0f4761';
        var BUILTIN = [
            { id: 'clear', name: 'Clear All', type: 'clear', pv: '' },
            { id: 'normal', name: 'Normal', type: 'p', pv: 'font:12px ' + F },
            { id: 'nospace', name: 'No Spacing', type: 'p', pv: 'font:12px ' + F },
            { id: 'h1', name: 'Heading 1', type: 'pa', pv: 'font:17px ' + FL + ';color:' + BL },
            { id: 'h2', name: 'Heading 2', type: 'pa', pv: 'font:14.5px ' + FL + ';color:' + BL },
            { id: 'title', name: 'Title', type: 'pa', pv: 'font:20px ' + FL + ';color:#111827' },
            { id: 'subtitle', name: 'Subtitle', type: 'pa', pv: 'font:13px ' + F + ';color:#595959;letter-spacing:.5px' },
            { id: 'subtle', name: 'Subtle Emphasis', type: 'a', pv: 'font:italic 12px ' + F + ';color:#404040' },
            { id: 'emph', name: 'Emphasis', type: 'a', pv: 'font:italic 12.5px ' + F },
            { id: 'intense', name: 'Intense Emphasis', type: 'a', pv: 'font:italic 12px ' + F + ';color:' + BL },
            { id: 'strong', name: 'Strong', type: 'a', pv: 'font:700 12.5px ' + F },
            { id: 'quote', name: 'Quote', type: 'pa', pv: 'font:italic 12.5px ' + F + ';color:#404040' },
            { id: 'iquote', name: 'Intense Quote', type: 'pa', pv: 'font:italic 12px ' + F + ';color:' + BL + ';border-top:1px solid ' + BL + ';border-bottom:1px solid ' + BL + ';padding:1px 0' },
            { id: 'subref', name: 'Subtle Reference', type: 'a', pv: 'font:11.5px ' + F + ';font-variant:small-caps;color:#5a5a5a;letter-spacing:.4px' },
            { id: 'intref', name: 'Intense Reference', type: 'a', pv: 'font:700 11.5px ' + F + ';font-variant:small-caps;color:' + BL + ';letter-spacing:.4px' },
            { id: 'booktitle', name: 'Book Title', type: 'a', pv: 'font:italic 700 12.5px ' + F },
            { id: 'listp', name: 'List Paragraph', type: 'p', pv: 'font:12px ' + F },
            { id: 'h3', name: 'Heading 3', type: 'pa', pv: 'font:13.5px ' + FL + ';color:#0a2f40', extra: true }
        ];

        var pane = null;
        var lastRange = null;
        var optShow = 'rec'; /* 'rec' | 'all' */
        var optSort = 'rec'; /* 'rec' | 'alpha' */

        function ensureEditorSelection() {
            var page = $('docpage');
            if (!page) return;
            var sel = window.getSelection && window.getSelection();
            if (sel && sel.rangeCount && page.contains(sel.anchorNode)) return;
            page.focus();
            if (sel) {
                sel.removeAllRanges();
                if (lastRange && page.contains(lastRange.commonAncestorContainer)) {
                    sel.addRange(lastRange);
                    return;
                }
                var first = page.querySelector('p,h1,h2,h3,h4,h5,h6,blockquote,pre,div,li') || page;
                var r = document.createRange();
                r.selectNodeContents(first);
                r.collapse(false);
                sel.addRange(r);
            }
        }

        function loadCustom() {
            try { return JSON.parse(localStorage.getItem('wp_custom_styles') || '[]'); } catch (e) { return []; }
        }
        function saveCustom(arr) {
            try { localStorage.setItem('wp_custom_styles', JSON.stringify(arr)); } catch (e) {}
        }

        function getActiveStyleId() {
            var onTile = document.querySelector('#doctools .rpane[data-p="home"] .wst.on');
            if (onTile && onTile.dataset.st) return onTile.dataset.st;
            return 'normal';
        }

        function applyStyleItem(item) {
            var page = $('docpage');
            if (!page) return;
            ensureEditorSelection();
            var disableLinked = pane && pane.querySelector('#wps-nolink') && pane.querySelector('#wps-nolink').checked;
            if (item.id === 'clear') {
                try { document.execCommand('removeFormat'); } catch (e) {}
                var sel = window.getSelection && window.getSelection();
                var el = sel && sel.anchorNode ? (sel.anchorNode.nodeType === 3 ? sel.anchorNode.parentElement : sel.anchorNode) : null;
                var blk = el && el.closest ? el.closest('h1,h2,h3,h4,h5,h6,blockquote,pre,p,div,li') : null;
                while (blk && blk.parentElement && blk.parentElement !== page && /^(H[1-6]|BLOCKQUOTE|PRE|P)$/.test(blk.parentElement.tagName)) {
                    blk = blk.parentElement;
                }
                if (blk && page.contains(blk) && blk !== page) {
                    if (blk.tagName !== 'P' && blk.tagName !== 'LI') {
                        var np = document.createElement('p');
                        np.textContent = blk.textContent;
                        blk.parentNode.replaceChild(np, blk);
                        blk = np;
                    } else {
                        blk.removeAttribute('style');
                        blk.removeAttribute('data-stx');
                        blk.innerHTML = blk.textContent;
                    }
                    if (sel) {
                        var nr = document.createRange();
                        nr.selectNodeContents(blk);
                        nr.collapse(false);
                        sel.removeAllRanges();
                        sel.addRange(nr);
                        lastRange = nr.cloneRange();
                    }
                }
                var normTile = document.querySelector('#doctools .rpane[data-p="home"] .wst[data-st="normal"]');
                if (normTile) {
                    [].forEach.call(document.querySelectorAll('#doctools .rpane[data-p="home"] .wst'), function (x) { x.classList.remove('on'); });
                    normTile.classList.add('on');
                }
                page.dispatchEvent(new Event('input', { bubbles: true }));
                syncActiveRow('normal');
                updateInspector();
                return;
            }
            if (item.custom) {
                var sel2 = window.getSelection && window.getSelection();
                if (item.type === 'a' && sel2 && sel2.rangeCount && !sel2.isCollapsed) {
                    var dv = document.createElement('div');
                    dv.appendChild(sel2.getRangeAt(0).cloneContents());
                    document.execCommand('insertHTML', false, '<span style="' + item.css + '">' + dv.innerHTML + '</span>');
                } else {
                    var el2 = sel2 && sel2.anchorNode && (sel2.anchorNode.nodeType === 3 ? sel2.anchorNode.parentElement : sel2.anchorNode);
                    var blk2 = el2 && el2.closest ? el2.closest('p,h1,h2,h3,h4,h5,h6,blockquote,pre,div,li') : page.querySelector('p,div');
                    if (blk2 && page.contains(blk2) && blk2 !== page) blk2.style.cssText = item.css;
                }
                page.dispatchEvent(new Event('input', { bubbles: true }));
                syncActiveRow(item.id);
                updateInspector();
                return;
            }
            if (disableLinked && item.type === 'pa') {
                var sel3 = window.getSelection && window.getSelection();
                if (sel3 && sel3.rangeCount && !sel3.isCollapsed) sel3.collapseToStart();
            }
            var tile = document.querySelector('#doctools .rpane[data-p="home"] .wst[data-st="' + item.id + '"]');
            if (tile) tile.click();
            syncActiveRow(item.id);
            updateInspector();
        }

        function syncActiveRow(forcedId) {
            if (!pane) return;
            var cur = forcedId || getActiveStyleId();
            [].forEach.call(pane.querySelectorAll('.wps-row'), function (r) {
                r.classList.toggle('on', r.dataset.sid === cur);
            });
        }

        function updateInspector() {
            if (!pane) return;
            var box = pane.querySelector('#wps-insp-box');
            if (!box || box.hidden) return;
            var page = $('docpage');
            var sel = window.getSelection && window.getSelection();
            var node = sel && sel.anchorNode ? (sel.anchorNode.nodeType === 3 ? sel.anchorNode.parentElement : sel.anchorNode) : null;
            var blk = (node && page && page.contains(node) && node.closest) ? node.closest('p,h1,h2,h3,h4,h5,h6,blockquote,pre,li,div') : (page && page.querySelector('p,h1,h2,div'));
            var cs = blk ? getComputedStyle(blk) : null;
            var tcs = (node && page && page.contains(node)) ? getComputedStyle(node) : cs;
            var pName = getActiveStyleId();
            var match = BUILTIN.filter(function (x) { return x.id === pName; })[0];
            pane.querySelector('#wps-insp-p').textContent = (match ? match.name : pName) + (cs ? ' (' + cs.textAlign + ', ' + Math.round(parseFloat(cs.fontSize) * 0.75) + 'pt)' : '');
            pane.querySelector('#wps-insp-t').textContent = tcs ? ((tcs.fontWeight >= 600 ? 'Bold ' : '') + (tcs.fontStyle === 'italic' ? 'Italic ' : '') + tcs.color) : 'Default Paragraph Font';
        }

        function renderList() {
            if (!pane) return;
            var list = pane.querySelector('.wps-list');
            var showPrev = pane.querySelector('#wps-prev').checked;
            var items = BUILTIN.filter(function (it) { return optShow === 'all' || !it.extra; });
            var customs = loadCustom();
            customs.forEach(function (c) {
                items.push({ id: 'cust:' + c.name, name: c.name, type: c.type || 'p', pv: c.css, css: c.css, custom: true });
            });
            if (optSort === 'alpha') {
                var clr = items.filter(function (x) { return x.id === 'clear'; });
                var rest = items.filter(function (x) { return x.id !== 'clear'; }).sort(function (a, b) { return a.name.localeCompare(b.name); });
                items = clr.concat(rest);
            }
            var activeId = getActiveStyleId();
            list.innerHTML = '';
            items.forEach(function (it) {
                var btn = document.createElement('button');
                btn.type = 'button';
                btn.className = 'wps-row' + (it.id === activeId ? ' on' : '');
                btn.dataset.sid = it.id;
                btn.onmousedown = function (e) { e.preventDefault(); };
                var nm = document.createElement('span');
                nm.className = 'wps-nm';
                nm.textContent = it.name;
                if (showPrev && it.pv) nm.style.cssText = it.pv;
                btn.appendChild(nm);
                if (it.type !== 'clear') {
                    var gl = document.createElement('span');
                    gl.className = 'wps-gl' + (it.type === 'pa' ? ' lk' : '');
                    gl.textContent = it.type === 'p' ? '\u00b6' : it.type === 'pa' ? '\u00b6a' : 'a';
                    btn.appendChild(gl);
                }
                btn.onclick = function () { applyStyleItem(it); };
                list.appendChild(btn);
            });
        }

        function openNewStyleDialog() {
            var d = $('wp-newstydlg');
            if (!d) {
                d = document.createElement('dialog');
                d.id = 'wp-newstydlg';
                d.className = 'wp-stydlg';
                d.innerHTML =
                    '<div class="sd-hd"><span>Create New Style</span><button type="button" class="wps-ic" id="nsd-x">\u00d7</button></div>' +
                    '<div class="sd-bd">' +
                        '<div class="sd-row"><label for="nsd-nm">Name:</label><input type="text" id="nsd-nm" value="Style 1" style="width:190px"></div>' +
                        '<div class="sd-row"><label for="nsd-tp">Style type:</label><select id="nsd-tp" style="width:190px"><option value="pa">Linked (paragraph and character)</option><option value="p">Paragraph</option><option value="a">Character</option></select></div>' +
                        '<div class="sd-row"><label for="nsd-sz">Font size (pt):</label><input type="number" id="nsd-sz" value="12" min="8" max="72" style="width:80px"></div>' +
                        '<div class="sd-row"><label for="nsd-clr">Color:</label><input type="color" id="nsd-clr" value="#0f4761" style="width:52px;height:24px;border:1px solid var(--line);border-radius:3px;background:transparent"></div>' +
                        '<div class="sd-row" style="justify-content:flex-start;gap:14px"><label class="wps-chk"><input type="checkbox" id="nsd-b"><span>Bold</span></label><label class="wps-chk"><input type="checkbox" id="nsd-i"><span>Italic</span></label></div>' +
                    '</div>' +
                    '<div class="sd-ft"><button type="button" class="sd-btn pri" id="nsd-ok">OK</button><button type="button" class="sd-btn" id="nsd-can">Cancel</button></div>';
                document.body.appendChild(d);
                d.querySelector('#nsd-x').onclick = d.querySelector('#nsd-can').onclick = function () { d.close(); };
                d.querySelector('#nsd-ok').onclick = function () {
                    var nm = (d.querySelector('#nsd-nm').value || '').trim();
                    if (!nm) return;
                    var tp = d.querySelector('#nsd-tp').value;
                    var sz = parseFloat(d.querySelector('#nsd-sz').value) || 12;
                    var clr = d.querySelector('#nsd-clr').value || '#111827';
                    var b = d.querySelector('#nsd-b').checked;
                    var it = d.querySelector('#nsd-i').checked;
                    var css = 'font-size:' + sz + 'pt;color:' + clr + (b ? ';font-weight:700' : '') + (it ? ';font-style:italic' : '');
                    var arr = loadCustom().filter(function (x) { return x.name !== nm; });
                    arr.push({ name: nm, type: tp, css: css });
                    saveCustom(arr);
                    d.close();
                    renderList();
                };
            }
            d.querySelector('#nsd-nm').value = 'Style ' + (loadCustom().length + 1);
            if (!d.open) d.showModal();
        }

        function openManageStylesDialog() {
            var d = $('wp-mgrstydlg');
            if (!d) {
                d = document.createElement('dialog');
                d.id = 'wp-mgrstydlg';
                d.className = 'wp-stydlg';
                d.innerHTML =
                    '<div class="sd-hd"><span>Manage Styles</span><button type="button" class="wps-ic" id="msd-x">\u00d7</button></div>' +
                    '<div class="sd-bd">' +
                        '<div style="font-size:12px;color:var(--mute)">Custom styles saved in this workspace:</div>' +
                        '<div id="msd-list" style="max-height:160px;overflow:auto;border:1px solid var(--line);border-radius:3px;padding:4px;background:var(--card)"></div>' +
                    '</div>' +
                    '<div class="sd-ft"><button type="button" class="sd-btn" id="msd-clr">Reset Custom</button><button type="button" class="sd-btn pri" id="msd-ok">Close</button></div>';
                document.body.appendChild(d);
                d.querySelector('#msd-x').onclick = d.querySelector('#msd-ok').onclick = function () { d.close(); };
                d.querySelector('#msd-clr').onclick = function () { saveCustom([]); renderList(); populate(); };
            }
            function populate() {
                var box = d.querySelector('#msd-list');
                var arr = loadCustom();
                if (!arr.length) { box.innerHTML = '<div style="padding:8px;color:var(--mute);text-align:center">No custom styles yet. Use New Style (A+) to create one.</div>'; return; }
                box.innerHTML = '';
                arr.forEach(function (c) {
                    var row = document.createElement('div');
                    row.style.cssText = 'display:flex;align-items:center;justify-content:space-between;padding:4px 6px;border-bottom:1px solid var(--line)';
                    row.innerHTML = '<span>' + c.name + '</span>';
                    var del = document.createElement('button');
                    del.type = 'button'; del.className = 'sd-btn'; del.textContent = 'Delete';
                    del.onclick = function () { saveCustom(loadCustom().filter(function (x) { return x.name !== c.name; })); renderList(); populate(); };
                    row.appendChild(del);
                    box.appendChild(row);
                });
            }
            populate();
            if (!d.open) d.showModal();
        }

        function openOptionsDialog() {
            var d = $('wp-optstydlg');
            if (!d) {
                d = document.createElement('dialog');
                d.id = 'wp-optstydlg';
                d.className = 'wp-stydlg';
                d.innerHTML =
                    '<div class="sd-hd"><span>Style Pane Options</span><button type="button" class="wps-ic" id="osd-x">\u00d7</button></div>' +
                    '<div class="sd-bd">' +
                        '<div class="sd-row"><label for="osd-show">Select styles to show:</label><select id="osd-show"><option value="rec">Recommended</option><option value="all">All styles</option></select></div>' +
                        '<div class="sd-row"><label for="osd-sort">Select how list is sorted:</label><select id="osd-sort"><option value="rec">As Recommended</option><option value="alpha">Alphabetical</option></select></div>' +
                    '</div>' +
                    '<div class="sd-ft"><button type="button" class="sd-btn pri" id="osd-ok">OK</button><button type="button" class="sd-btn" id="osd-can">Cancel</button></div>';
                document.body.appendChild(d);
                d.querySelector('#osd-x').onclick = d.querySelector('#osd-can').onclick = function () { d.close(); };
                d.querySelector('#osd-ok').onclick = function () {
                    optShow = d.querySelector('#osd-show').value;
                    optSort = d.querySelector('#osd-sort').value;
                    d.close();
                    renderList();
                };
            }
            d.querySelector('#osd-show').value = optShow;
            d.querySelector('#osd-sort').value = optSort;
            if (!d.open) d.showModal();
        }

        function ensurePane() {
            if (pane) return pane;
            pane = document.createElement('aside');
            pane.id = 'wp-stypane';
            pane.hidden = true;
            pane.setAttribute('aria-label', 'Styles');
            pane.innerHTML =
                '<div class="wps-hd" id="wps-drag">' +
                    '<span>Styles</span>' +
                    '<div class="wps-hd-btns">' +
                        '<button type="button" class="wps-ic" id="wps-resetpos" title="Reset Position">\u2304</button>' +
                        '<button type="button" class="wps-ic" id="wps-close" title="Close">\u00d7</button>' +
                    '</div>' +
                '</div>' +
                '<div class="wps-list" role="listbox" aria-label="Styles list"></div>' +
                '<div class="wps-opts">' +
                    '<label class="wps-chk"><input type="checkbox" id="wps-prev"><span>Show Preview</span></label>' +
                    '<label class="wps-chk"><input type="checkbox" id="wps-nolink"><span>Disable Linked Styles</span></label>' +
                '</div>' +
                '<div class="wps-insp" id="wps-insp-box" hidden>' +
                    '<div class="wps-insp-t"><span>Style Inspector</span><button type="button" class="wps-ic" id="wps-insp-x" title="Close Inspector">\u00d7</button></div>' +
                    '<div class="wps-insp-row"><b>Paragraph:</b> <span id="wps-insp-p">Normal</span></div>' +
                    '<div class="wps-insp-row"><b>Text:</b> <span id="wps-insp-t">Default Paragraph Font</span></div>' +
                '</div>' +
                '<div class="wps-ft">' +
                    '<div class="wps-ft-l">' +
                        '<button type="button" class="wps-tbtn" id="wps-new" title="New Style"><svg viewBox="0 0 18 18" fill="none" stroke="currentColor" stroke-width="1.5"><path d="M2.5 14L6.2 4h1.6L11.5 14M4 10.5h6"/><path d="M13.5 9.5v5M11 12h5" stroke="#16a34a" stroke-width="1.8"/></svg></button>' +
                        '<button type="button" class="wps-tbtn" id="wps-insp" title="Style Inspector"><svg viewBox="0 0 18 18" fill="none" stroke="currentColor" stroke-width="1.5"><path d="M2.5 13.5L6 4h1.5L11 13.5M3.8 10.2h5.7"/><circle cx="12.2" cy="11.2" r="2.6" stroke="#2563eb"/><path d="M14.2 13.2l2.1 2.1" stroke="#2563eb" stroke-width="1.8"/></svg></button>' +
                        '<button type="button" class="wps-tbtn" id="wps-mgr" title="Manage Styles"><svg viewBox="0 0 18 18" fill="none" stroke="currentColor" stroke-width="1.5"><path d="M2.5 13.5L6 4h1.5L11 13.5M3.8 10.2h5.7"/><path d="M10.5 12.2l1.8 1.9 3.7-4.1" stroke="#16a34a" stroke-width="1.8"/></svg></button>' +
                    '</div>' +
                    '<button type="button" class="wps-obtn" id="wps-opts">Options...</button>' +
                '</div>';
            document.body.appendChild(pane);

            pane.querySelector('#wps-close').onclick = function () { pane.hidden = true; };
            pane.querySelector('#wps-resetpos').onclick = function () {
                pane.style.left = ''; pane.style.right = '18px'; pane.style.top = '172px';
            };
            pane.querySelector('#wps-prev').onchange = renderList;
            pane.querySelector('#wps-new').onclick = openNewStyleDialog;
            pane.querySelector('#wps-mgr').onclick = openManageStylesDialog;
            pane.querySelector('#wps-opts').onclick = openOptionsDialog;
            pane.querySelector('#wps-insp').onclick = function () {
                var box = pane.querySelector('#wps-insp-box');
                box.hidden = !box.hidden;
                pane.querySelector('#wps-insp').classList.toggle('on', !box.hidden);
                if (!box.hidden) updateInspector();
            };
            pane.querySelector('#wps-insp-x').onclick = function () {
                pane.querySelector('#wps-insp-box').hidden = true;
                pane.querySelector('#wps-insp').classList.remove('on');
            };

            /* Drag by title bar */
            var hd = pane.querySelector('#wps-drag');
            hd.onmousedown = function (e) {
                if (e.target.closest('button')) return;
                e.preventDefault();
                var r = pane.getBoundingClientRect();
                var ox = e.clientX - r.left, oy = e.clientY - r.top;
                pane.style.right = 'auto';
                pane.style.left = r.left + 'px';
                pane.style.top = r.top + 'px';
                function mm(ev) {
                    var nx = Math.max(4, Math.min(window.innerWidth - pane.offsetWidth - 4, ev.clientX - ox));
                    var ny = Math.max(4, Math.min(window.innerHeight - 60, ev.clientY - oy));
                    pane.style.left = nx + 'px';
                    pane.style.top = ny + 'px';
                }
                function mu() { window.removeEventListener('mousemove', mm); window.removeEventListener('mouseup', mu); }
                window.addEventListener('mousemove', mm);
                window.addEventListener('mouseup', mu);
            };

            document.addEventListener('selectionchange', function () {
                var page = $('docpage');
                var sel = window.getSelection && window.getSelection();
                if (page && sel && sel.rangeCount && page.contains(sel.anchorNode)) {
                    try { lastRange = sel.getRangeAt(0).cloneRange(); } catch (e) {}
                }
                if (pane && !pane.hidden) { syncActiveRow(); updateInspector(); }
            });
            return pane;
        }

        function toggleStylesPane() {
            var p = ensurePane();
            p.hidden = !p.hidden;
            if (!p.hidden) {
                renderList();
                syncActiveRow();
                updateInspector();
            }
        }

        function attachStylesLauncher() {
            if ($('wp-styln')) return true;
            var home = document.querySelector('#doctools .rpane[data-p="home"]');
            if (!home) return false;
            var groups = home.querySelectorAll('.wg');
            for (var i = 0; i < groups.length; i++) {
                var lbl = groups[i].querySelector('.wl');
                if (lbl && lbl.textContent.trim() === 'Styles') {
                    var btn = document.createElement('button');
                    btn.type = 'button'; btn.id = 'wp-styln';
                    btn.title = 'Styles (Alt+Ctrl+Shift+S)';
                    btn.setAttribute('aria-label', 'Styles');
                    btn.innerHTML = '<svg viewBox="0 0 12 12"><path d="M2 8V2h6M5 5l5 5M10 6.5V10H6.5"/></svg>';
                    btn.onmousedown = function (e) { e.preventDefault(); };
                    btn.onclick = toggleStylesPane;
                    groups[i].appendChild(btn);
                    return true;
                }
            }
            return false;
        }

        if (!attachStylesLauncher()) {
            var tries2 = 0;
            var iv2 = setInterval(function () {
                if (attachStylesLauncher() || ++tries2 > 40) clearInterval(iv2);
            }, 150);
        }
    })();

    /* =========================================================================
       8. DOCX HOME -> FONT DIALOG LAUNCHER + FULL WORD FONT DIALOG
          (Font tab + Advanced tab + Live Preview)
       ========================================================================= */
    (function initWordFontDialog() {
        var styleEl = document.createElement('style');
        styleEl.textContent = [
            '#wp-fontln{position:absolute;right:2px;bottom:2px;width:14px;height:14px;padding:0;border:1px solid transparent;border-radius:2px;background:transparent;color:var(--mute);cursor:pointer;display:flex;align-items:center;justify-content:center}',
            '#wp-fontln:hover{background:var(--card);border-color:var(--line);color:var(--ink)}',
            '#wp-fontln svg{width:10px;height:10px;fill:none;stroke:currentColor;stroke-width:1.4;stroke-linecap:round;stroke-linejoin:round}',
            'dialog#wp-fontdlg{padding:0;border:1px solid var(--line);border-radius:6px !important;background:var(--panel);color:var(--ink);width:476px;max-width:95vw;box-shadow:0 16px 40px rgba(0,0,0,.45);font:12.5px/1.35 "Segoe UI",system-ui,sans-serif;overflow:hidden}',
            'dialog#wp-fontdlg::backdrop{background:rgba(0,0,0,.35)}',
            '#wp-fontdlg .wfd-hd{display:flex;align-items:center;justify-content:space-between;padding:8px 14px;border-bottom:1px solid var(--line);font:600 13.5px "Segoe UI",system-ui,sans-serif}',
            '#wp-fontdlg .wfd-x{width:24px;height:24px;padding:0;border:0;border-radius:4px;background:transparent;color:var(--mute);font-size:17px;cursor:pointer;line-height:1;display:flex;align-items:center;justify-content:center;outline:none}',
            '#wp-fontdlg .wfd-x:hover{background:var(--card);color:var(--ink)}',
            '#wp-fontdlg .wfd-tabs{display:flex;gap:2px;padding:8px 14px 0;border-bottom:1px solid var(--line)}',
            '#wp-fontdlg .wfd-tabs button{padding:6px 12px;border:1px solid transparent;border-bottom:0;border-radius:4px 4px 0 0;background:transparent;color:var(--mute);font:500 12.5px "Segoe UI",system-ui,sans-serif;cursor:pointer;margin-bottom:-1px}',
            '#wp-fontdlg .wfd-tabs button.on{background:var(--panel);border-color:var(--line);color:var(--ink);font-weight:600}',
            '#wp-fontdlg .wfd-body{padding:12px 16px;min-height:372px;box-sizing:border-box}',
            '#wp-fontdlg .wfd-sec{display:flex;align-items:center;gap:8px;font:600 12px "Segoe UI",system-ui,sans-serif;color:var(--ink);margin:10px 0 7px}',
            '#wp-fontdlg .wfd-sec:first-child{margin-top:0}',
            '#wp-fontdlg .wfd-sec::after{content:"";flex:1;height:1px;background:var(--line)}',
            '#wp-fontdlg .wfd-top3{display:grid;grid-template-columns:1.85fr 1fr .7fr;gap:8px}',
            '#wp-fontdlg .wfd-col{display:flex;flex-direction:column;gap:3px;min-width:0}',
            '#wp-fontdlg .wfd-col>label{font:500 12px "Segoe UI",system-ui,sans-serif;color:var(--ink)}',
            '#wp-fontdlg input[type="text"],#wp-fontdlg input[type="number"],#wp-fontdlg select{height:24px;border:1px solid var(--line);border-radius:3px;background:var(--card);color:var(--ink);padding:0 6px;font:12px "Segoe UI",system-ui,sans-serif;box-sizing:border-box}',
            '#wp-fontdlg .wfd-lb{height:98px;overflow-y:auto;border:1px solid var(--line);border-radius:3px;background:#fff;color:#111827;padding:1px 0;box-sizing:border-box}',
            '#wp-fontdlg .wfd-li{width:100%;display:block;padding:2px 6px;border:0;border-radius:0 !important;background:transparent;color:#111827;text-align:left;font:12px/1.3 "Segoe UI",system-ui,sans-serif;cursor:pointer;white-space:nowrap;overflow:hidden;text-overflow:ellipsis}',
            '#wp-fontdlg .wfd-li:hover{background:#eef3fb}',
            '#wp-fontdlg .wfd-li.on{background:#0078d4;color:#fff}',
            '#wp-fontdlg .wfd-mid3{display:grid;grid-template-columns:1fr 1fr 1fr;gap:8px;margin-top:9px}',
            '#wp-fontdlg .wfd-clrrow{display:flex;align-items:center;gap:4px}',
            '#wp-fontdlg .wfd-clrrow select{flex:1;min-width:0}',
            '#wp-fontdlg .wfd-clrrow input[type="color"]{width:24px;height:24px;padding:1px;border:1px solid var(--line);border-radius:3px;background:var(--card);cursor:pointer}',
            '#wp-fontdlg .wfd-eff{display:grid;grid-template-columns:1fr 1fr;gap:4px 16px}',
            '#wp-fontdlg .wfd-chk{display:flex;align-items:center;gap:7px;margin:2px 0;cursor:pointer;user-select:none}',
            '#wp-fontdlg .wfd-chk input{accent-color:var(--accent);margin:0;flex:0 0 auto}',
            '#wp-fontdlg .wfd-arow{display:flex;align-items:center;gap:8px;margin-bottom:6px}',
            '#wp-fontdlg .wfd-arow>label{min-width:108px;color:var(--ink)}',
            '#wp-fontdlg .wfd-arow select{min-width:146px}',
            '#wp-fontdlg .wfd-arow input[type="number"]{width:68px}',
            '#wp-fontdlg .wfd-pvbox{border:1px solid var(--line);border-radius:3px;background:#fff;color:#111827;height:56px;display:flex;align-items:center;justify-content:center;gap:12px;padding:0 12px;overflow:hidden;box-sizing:border-box}',
            '#wp-fontdlg .wfd-pvline{flex:1;height:1px;background:#111827;align-self:center;margin-top:10px;max-width:96px}',
            '#wp-fontdlg .wfd-pvtxt{white-space:nowrap;display:inline-block;line-height:1.1}',
            '#wp-fontdlg .wfd-pvnote{font:11px/1.3 "Segoe UI",system-ui,sans-serif;color:var(--mute);margin-top:5px}',
            '#wp-fontdlg .wfd-ft{display:flex;align-items:center;justify-content:space-between;gap:8px;padding:10px 16px;border-top:1px solid var(--line);background:color-mix(in srgb,var(--card) 55%,transparent)}',
            '#wp-fontdlg .wfd-ft-l,#wp-fontdlg .wfd-ft-r{display:flex;align-items:center;gap:8px}',
            '#wp-fontdlg .wfd-btn{height:28px;padding:0 14px;border:1px solid var(--line);border-radius:4px;background:var(--card);color:var(--ink);font:500 12.5px "Segoe UI",system-ui,sans-serif;cursor:pointer}',
            '#wp-fontdlg .wfd-btn:hover{border-color:var(--accent)}',
            '#wp-fontdlg .wfd-btn.pri{background:var(--accent);border-color:var(--accent);color:#fff;font-weight:600;min-width:74px}'
        ].join('\n');
        document.head.appendChild(styleEl);

        var dlg = null, savedRange = null;
        var SIZES = [8, 9, 10, 11, 12, 14, 16, 18, 20, 22, 24, 26, 28, 36, 48, 72];
        var STYLES = ['Regular', 'Italic', 'Bold', 'Bold Italic'];

        function getFontList() {
            var arr = ['+Body', '+Headings'];
            var sel = $('docfont');
            if (sel && sel.options && sel.options.length) {
                for (var i = 0; i < sel.options.length; i++) {
                    var nm = (sel.options[i].textContent || sel.options[i].value || '').trim();
                    if (nm && arr.indexOf(nm) === -1) arr.push(nm);
                }
            } else {
                ['Aptos', 'Calibri', 'Arial', 'Cambria', 'Georgia', 'Segoe UI', 'Times New Roman', 'Verdana', 'Consolas'].forEach(function (f) { arr.push(f); });
            }
            return arr;
        }

        function resolveFontFamily(name) {
            if (!name || name === '+Body') return 'Aptos, Calibri, "Segoe UI", sans-serif';
            if (name === '+Headings') return '"Aptos Display", "Calibri Light", "Segoe UI", sans-serif';
            return '"' + name.replace(/"/g, '') + '", sans-serif';
        }

        function ensureDialog() {
            if (dlg) return dlg;
            dlg = document.createElement('dialog');
            dlg.id = 'wp-fontdlg';
            dlg.setAttribute('aria-label', 'Font');
            dlg.innerHTML =
                '<div class="wfd-hd"><span>Font</span><button type="button" class="wfd-x" id="wfd-x" aria-label="Close">\u00d7</button></div>' +
                '<div class="wfd-tabs" role="tablist">' +
                    '<button type="button" role="tab" class="on" data-t="font"><u>F</u>ont</button>' +
                    '<button type="button" role="tab" data-t="adv"><u>A</u>dvanced</button>' +
                '</div>' +
                '<div class="wfd-body">' +
                    '<div id="wfd-p-font">' +
                        '<div class="wfd-top3">' +
                            '<div class="wfd-col"><label for="wfd-fn"><u>F</u>ont:</label><input type="text" id="wfd-fn" value="+Body"><div class="wfd-lb" id="wfd-fn-lb"></div></div>' +
                            '<div class="wfd-col"><label for="wfd-st">Font st<u>y</u>le:</label><input type="text" id="wfd-st" value="Regular"><div class="wfd-lb" id="wfd-st-lb"></div></div>' +
                            '<div class="wfd-col"><label for="wfd-sz"><u>S</u>ize:</label><input type="text" id="wfd-sz" value="12"><div class="wfd-lb" id="wfd-sz-lb"></div></div>' +
                        '</div>' +
                        '<div class="wfd-mid3">' +
                            '<div class="wfd-col"><label for="wfd-fc">Font <u>c</u>olor:</label><div class="wfd-clrrow"><select id="wfd-fc"><option value="auto">Automatic</option><option value="#000000">Black</option><option value="#0f4761">Dark Blue</option><option value="#2b579a">Blue</option><option value="#c00000">Dark Red</option><option value="#008000">Green</option><option value="#595959">Gray</option><option value="custom">Custom...</option></select><input type="color" id="wfd-fcp" value="#111827" title="Pick font color"></div></div>' +
                            '<div class="wfd-col"><label for="wfd-ul"><u>U</u>nderline style:</label><select id="wfd-ul"><option value="none">(none)</option><option value="solid">Single</option><option value="double">Double</option><option value="dotted">Dotted</option><option value="dashed">Dashed</option><option value="wavy">Wavy</option></select></div>' +
                            '<div class="wfd-col"><label for="wfd-ulc">Underline color:</label><div class="wfd-clrrow"><select id="wfd-ulc" disabled><option value="auto">Automatic</option><option value="#000000">Black</option><option value="#2b579a">Blue</option><option value="#c00000">Dark Red</option><option value="custom">Custom...</option></select><input type="color" id="wfd-ulcp" value="#111827" disabled title="Pick underline color"></div></div>' +
                        '</div>' +
                        '<div class="wfd-sec">Effects</div>' +
                        '<div class="wfd-eff">' +
                            '<label class="wfd-chk"><input type="checkbox" id="wfd-strike"><span>Stri<u>k</u>ethrough</span></label>' +
                            '<label class="wfd-chk"><input type="checkbox" id="wfd-scaps"><span>S<u>m</u>all caps</span></label>' +
                            '<label class="wfd-chk"><input type="checkbox" id="wfd-dstrike"><span>Doub<u>l</u>e strikethrough</span></label>' +
                            '<label class="wfd-chk"><input type="checkbox" id="wfd-acaps"><span><u>A</u>ll caps</span></label>' +
                            '<label class="wfd-chk"><input type="checkbox" id="wfd-sup"><span>Su<u>p</u>erscript</span></label>' +
                            '<label class="wfd-chk"><input type="checkbox" id="wfd-hid"><span><u>H</u>idden</span></label>' +
                            '<label class="wfd-chk"><input type="checkbox" id="wfd-sub"><span>Su<u>b</u>script</span></label>' +
                        '</div>' +
                    '</div>' +
                    '<div id="wfd-p-adv" hidden>' +
                        '<div class="wfd-sec">Character Spacing</div>' +
                        '<div class="wfd-arow"><label for="wfd-scale"><u>S</u>cale:</label><select id="wfd-scale"><option value="200">200%</option><option value="150">150%</option><option value="100" selected>100%</option><option value="90">90%</option><option value="80">80%</option><option value="66">66%</option><option value="50">50%</option><option value="33">33%</option></select></div>' +
                        '<div class="wfd-arow"><label for="wfd-sp">S<u>p</u>acing:</label><select id="wfd-sp"><option value="normal">Normal</option><option value="expanded">Expanded</option><option value="condensed">Condensed</option></select><span>B<u>y</u>:</span><input type="number" id="wfd-spby" step="0.5" min="0" max="50" value="1" disabled><span>pt</span></div>' +
                        '<div class="wfd-arow"><label for="wfd-pos"><u>P</u>osition:</label><select id="wfd-pos"><option value="normal">Normal</option><option value="raised">Raised</option><option value="lowered">Lowered</option></select><span>B<u>y</u>:</span><input type="number" id="wfd-posby" step="1" min="0" max="50" value="3" disabled><span>pt</span></div>' +
                        '<div class="wfd-arow"><label class="wfd-chk" style="min-width:136px;margin:0"><input type="checkbox" id="wfd-kern" checked><span><u>K</u>erning for fonts:</span></label><input type="number" id="wfd-kernpt" step="1" min="1" max="100" value="1"><span><u>P</u>oints and above</span></div>' +
                        '<div class="wfd-sec">OpenType Features</div>' +
                        '<div class="wfd-arow"><label for="wfd-lig"><u>L</u>igatures:</label><select id="wfd-lig"><option value="none">None</option><option value="common-ligatures">Standard Only</option><option value="common-ligatures contextual" selected>Standard and Contextual</option><option value="discretionary-ligatures historical-ligatures">Historical and Discretionary</option><option value="common-ligatures discretionary-ligatures historical-ligatures contextual">All</option></select></div>' +
                        '<div class="wfd-arow"><label for="wfd-numsp">Nu<u>m</u>ber spacing:</label><select id="wfd-numsp"><option value="normal">Default</option><option value="proportional-nums">Proportional</option><option value="tabular-nums">Tabular</option></select></div>' +
                        '<div class="wfd-arow"><label for="wfd-numfm">Number <u>f</u>orms:</label><select id="wfd-numfm"><option value="normal">Default</option><option value="lining-nums">Lining</option><option value="oldstyle-nums">Old-style</option></select></div>' +
                        '<div class="wfd-arow"><label for="wfd-sset">St<u>y</u>listic sets:</label><select id="wfd-sset"><option value="0">Default</option><option value="1">1</option><option value="2">2</option><option value="3">3</option><option value="4">4</option><option value="5">5</option></select></div>' +
                        '<label class="wfd-chk"><input type="checkbox" id="wfd-calt"><span>Use Contextual <u>A</u>lternates</span></label>' +
                    '</div>' +
                    '<div class="wfd-sec">Preview</div>' +
                    '<div class="wfd-pvbox"><span class="wfd-pvline"></span><span class="wfd-pvtxt" id="wfd-pvtxt">Aptos</span><span class="wfd-pvline"></span></div>' +
                    '<div class="wfd-pvnote" id="wfd-pvnote">This is the body theme font. The current document theme defines which font will be used.</div>' +
                '</div>' +
                '<div class="wfd-ft">' +
                    '<div class="wfd-ft-l">' +
                        '<button type="button" class="wfd-btn" id="wfd-def-btn">Set As <u>D</u>efault</button>' +
                        '<button type="button" class="wfd-btn" id="wfd-fx-btn">Text <u>E</u>ffects...</button>' +
                    '</div>' +
                    '<div class="wfd-ft-r">' +
                        '<button type="button" class="wfd-btn pri" id="wfd-ok">OK</button>' +
                        '<button type="button" class="wfd-btn" id="wfd-cancel">Cancel</button>' +
                    '</div>' +
                '</div>';
            document.body.appendChild(dlg);

            /* Tab switching */
            [].forEach.call(dlg.querySelectorAll('.wfd-tabs button'), function (b) {
                b.onclick = function () {
                    var t = b.dataset.t;
                    [].forEach.call(dlg.querySelectorAll('.wfd-tabs button'), function (x) { x.classList.toggle('on', x === b); });
                    dlg.querySelector('#wfd-p-font').hidden = (t !== 'font');
                    dlg.querySelector('#wfd-p-adv').hidden = (t !== 'adv');
                };
            });

            function fillListbox(lbId, items, inputId, applyFont) {
                var lb = dlg.querySelector('#' + lbId);
                var inp = dlg.querySelector('#' + inputId);
                lb.innerHTML = '';
                items.forEach(function (val) {
                    var b = document.createElement('button');
                    b.type = 'button';
                    b.className = 'wfd-li';
                    b.dataset.v = String(val);
                    b.textContent = String(val);
                    if (applyFont && val !== '+Body' && val !== '+Headings') b.style.fontFamily = resolveFontFamily(val);
                    b.onclick = function () {
                        inp.value = String(val);
                        syncLB(lbId, String(val));
                        updatePreview();
                    };
                    lb.appendChild(b);
                });
            }

            function syncLB(lbId, val) {
                var lb = dlg.querySelector('#' + lbId);
                var low = String(val || '').toLowerCase();
                var hit = null;
                [].forEach.call(lb.querySelectorAll('.wfd-li'), function (b) {
                    var on = b.dataset.v.toLowerCase() === low;
                    b.classList.toggle('on', on);
                    if (on) hit = b;
                });
                if (hit) try { hit.scrollIntoView({ block: 'nearest' }); } catch (e) {}
            }

            fillListbox('wfd-fn-lb', getFontList(), 'wfd-fn', true);
            fillListbox('wfd-st-lb', STYLES, 'wfd-st', false);
            fillListbox('wfd-sz-lb', SIZES, 'wfd-sz', false);

            dlg.querySelector('#wfd-fn').oninput = function () { syncLB('wfd-fn-lb', this.value); updatePreview(); };
            dlg.querySelector('#wfd-st').oninput = function () { syncLB('wfd-st-lb', this.value); updatePreview(); };
            dlg.querySelector('#wfd-sz').oninput = function () { syncLB('wfd-sz-lb', this.value); updatePreview(); };

            /* Mutual exclusions */
            dlg.querySelector('#wfd-strike').onchange = function () { if (this.checked) dlg.querySelector('#wfd-dstrike').checked = false; updatePreview(); };
            dlg.querySelector('#wfd-dstrike').onchange = function () { if (this.checked) dlg.querySelector('#wfd-strike').checked = false; updatePreview(); };
            dlg.querySelector('#wfd-sup').onchange = function () { if (this.checked) dlg.querySelector('#wfd-sub').checked = false; updatePreview(); };
            dlg.querySelector('#wfd-sub').onchange = function () { if (this.checked) dlg.querySelector('#wfd-sup').checked = false; updatePreview(); };
            dlg.querySelector('#wfd-scaps').onchange = function () { if (this.checked) dlg.querySelector('#wfd-acaps').checked = false; updatePreview(); };
            dlg.querySelector('#wfd-acaps').onchange = function () { if (this.checked) dlg.querySelector('#wfd-scaps').checked = false; updatePreview(); };

            dlg.querySelector('#wfd-fc').onchange = function () {
                if (this.value !== 'auto' && this.value !== 'custom') dlg.querySelector('#wfd-fcp').value = this.value;
                updatePreview();
            };
            dlg.querySelector('#wfd-fcp').oninput = function () { dlg.querySelector('#wfd-fc').value = 'custom'; updatePreview(); };
            dlg.querySelector('#wfd-ul').onchange = function () {
                var off = this.value === 'none';
                dlg.querySelector('#wfd-ulc').disabled = off;
                dlg.querySelector('#wfd-ulcp').disabled = off;
                updatePreview();
            };
            dlg.querySelector('#wfd-ulc').onchange = function () {
                if (this.value !== 'auto' && this.value !== 'custom') dlg.querySelector('#wfd-ulcp').value = this.value;
                updatePreview();
            };
            dlg.querySelector('#wfd-ulcp').oninput = function () { dlg.querySelector('#wfd-ulc').value = 'custom'; updatePreview(); };
            dlg.querySelector('#wfd-sp').onchange = function () { dlg.querySelector('#wfd-spby').disabled = (this.value === 'normal'); updatePreview(); };
            dlg.querySelector('#wfd-pos').onchange = function () { dlg.querySelector('#wfd-posby').disabled = (this.value === 'normal'); updatePreview(); };

            function getChosenColor(selId, pickId) {
                var v = dlg.querySelector('#' + selId).value;
                if (v === 'auto') return '';
                if (v === 'custom') return dlg.querySelector('#' + pickId).value;
                return v;
            }

            function collectStyles() {
                var fn = (dlg.querySelector('#wfd-fn').value || '+Body').trim();
                var st = (dlg.querySelector('#wfd-st').value || 'Regular').trim().toLowerCase();
                var sz = parseFloat(dlg.querySelector('#wfd-sz').value) || 12;
                var fc = getChosenColor('wfd-fc', 'wfd-fcp');
                var ul = dlg.querySelector('#wfd-ul').value;
                var ulc = getChosenColor('wfd-ulc', 'wfd-ulcp');
                var strike = dlg.querySelector('#wfd-strike').checked;
                var dstrike = dlg.querySelector('#wfd-dstrike').checked;
                var sup = dlg.querySelector('#wfd-sup').checked;
                var sub = dlg.querySelector('#wfd-sub').checked;
                var scaps = dlg.querySelector('#wfd-scaps').checked;
                var acaps = dlg.querySelector('#wfd-acaps').checked;
                var hid = dlg.querySelector('#wfd-hid').checked;
                var scale = parseFloat(dlg.querySelector('#wfd-scale').value) || 100;
                var sp = dlg.querySelector('#wfd-sp').value;
                var spby = parseFloat(dlg.querySelector('#wfd-spby').value) || 0;
                var pos = dlg.querySelector('#wfd-pos').value;
                var posby = parseFloat(dlg.querySelector('#wfd-posby').value) || 0;
                var kern = dlg.querySelector('#wfd-kern').checked;
                var lig = dlg.querySelector('#wfd-lig').value;
                var numsp = dlg.querySelector('#wfd-numsp').value;
                var numfm = dlg.querySelector('#wfd-numfm').value;

                var decLines = [];
                if (ul !== 'none') decLines.push('underline');
                if (strike || dstrike) decLines.push('line-through');

                return {
                    fn: fn,
                    fontFamily: resolveFontFamily(fn),
                    fontWeight: st.indexOf('bold') >= 0 ? '700' : '400',
                    fontStyle: st.indexOf('italic') >= 0 ? 'italic' : 'normal',
                    fontSize: sz + 'pt',
                    color: fc,
                    textDecorationLine: decLines.length ? decLines.join(' ') : 'none',
                    textDecorationStyle: dstrike ? 'double' : (ul !== 'none' ? ul : 'solid'),
                    textDecorationColor: ulc,
                    verticalAlign: sup ? 'super' : sub ? 'sub' : (pos === 'raised' ? posby + 'pt' : pos === 'lowered' ? (-posby) + 'pt' : ''),
                    fontVariantCaps: scaps ? 'small-caps' : 'normal',
                    textTransform: acaps ? 'uppercase' : 'none',
                    opacity: hid ? '0.25' : '',
                    letterSpacing: sp === 'expanded' ? spby + 'pt' : sp === 'condensed' ? (-spby) + 'pt' : '',
                    scaleX: scale !== 100 ? (scale / 100) : 1,
                    fontKerning: kern ? 'normal' : 'none',
                    fontVariantLigatures: lig,
                    fontVariantNumeric: [numsp !== 'normal' ? numsp : '', numfm !== 'normal' ? numfm : ''].filter(Boolean).join(' ') || 'normal'
                };
            }

            function updatePreview() {
                var pv = dlg.querySelector('#wfd-pvtxt');
                var note = dlg.querySelector('#wfd-pvnote');
                if (!pv) return;
                var s = collectStyles();
                pv.textContent = (s.fn === '+Body' || s.fn === '+Headings') ? 'Aptos' : s.fn;
                pv.style.fontFamily = s.fontFamily;
                pv.style.fontWeight = s.fontWeight;
                pv.style.fontStyle = s.fontStyle;
                pv.style.fontSize = Math.min(28, Math.max(9, parseFloat(s.fontSize) * 1.25)) + 'px';
                pv.style.color = s.color || '#111827';
                pv.style.textDecorationLine = s.textDecorationLine;
                pv.style.textDecorationStyle = s.textDecorationStyle;
                pv.style.textDecorationColor = s.textDecorationColor || '';
                pv.style.verticalAlign = s.verticalAlign;
                pv.style.fontVariantCaps = s.fontVariantCaps;
                pv.style.textTransform = s.textTransform;
                pv.style.opacity = s.opacity;
                pv.style.letterSpacing = s.letterSpacing;
                pv.style.transform = s.scaleX !== 1 ? 'scaleX(' + s.scaleX + ')' : '';
                pv.style.fontKerning = s.fontKerning;
                pv.style.fontVariantLigatures = s.fontVariantLigatures;
                pv.style.fontVariantNumeric = s.fontVariantNumeric;
                if (note) {
                    note.textContent = (s.fn === '+Body' || s.fn === '+Headings')
                        ? 'This is the ' + (s.fn === '+Headings' ? 'headings' : 'body') + ' theme font. The current document theme defines which font will be used.'
                        : 'This is a TrueType font. The same font will be used on both your printer and your screen.';
                }
            }

            [].forEach.call(dlg.querySelectorAll('input,select'), function (el) {
                el.addEventListener('change', updatePreview);
                el.addEventListener('input', updatePreview);
            });

            dlg.querySelector('#wfd-x').onclick = dlg.querySelector('#wfd-cancel').onclick = function () { dlg.close(); };
            dlg.querySelector('#wfd-def-btn').onclick = function () {
                try { localStorage.setItem('wp_font_default', JSON.stringify(collectStyles())); } catch (e) {}
                if (typeof window.toast === 'function') window.toast('Saved as default font settings.');
            };
            dlg.querySelector('#wfd-fx-btn').onclick = function () {
                dlg.close();
                var fxBtn = document.querySelector('#doctools .rpane[data-p="home"] button[title*="Text Effects"]');
                if (fxBtn) fxBtn.click();
            };

            dlg.querySelector('#wfd-ok').onclick = function () {
                var s = collectStyles();
                var page = $('docpage');
                if (page) {
                    var sel = window.getSelection && window.getSelection();
                    page.focus();
                    if (sel && savedRange && page.contains(savedRange.commonAncestorContainer)) {
                        sel.removeAllRanges();
                        sel.addRange(savedRange);
                    }
                    var cssParts = [
                        'font-family:' + s.fontFamily,
                        'font-weight:' + s.fontWeight,
                        'font-style:' + s.fontStyle,
                        'font-size:' + s.fontSize
                    ];
                    if (s.color) cssParts.push('color:' + s.color);
                    if (s.textDecorationLine !== 'none') {
                        cssParts.push('text-decoration-line:' + s.textDecorationLine);
                        cssParts.push('text-decoration-style:' + s.textDecorationStyle);
                        if (s.textDecorationColor) cssParts.push('text-decoration-color:' + s.textDecorationColor);
                    } else {
                        cssParts.push('text-decoration:none');
                    }
                    if (s.verticalAlign) cssParts.push('vertical-align:' + s.verticalAlign);
                    if (s.fontVariantCaps !== 'normal') cssParts.push('font-variant-caps:' + s.fontVariantCaps);
                    if (s.textTransform !== 'none') cssParts.push('text-transform:' + s.textTransform);
                    if (s.letterSpacing) cssParts.push('letter-spacing:' + s.letterSpacing);
                    if (s.scaleX !== 1) cssParts.push('display:inline-block;transform:scaleX(' + s.scaleX + ')');
                    if (s.opacity) cssParts.push('opacity:' + s.opacity);
                    cssParts.push('font-kerning:' + s.fontKerning);
                    if (s.fontVariantLigatures) cssParts.push('font-variant-ligatures:' + s.fontVariantLigatures);
                    if (s.fontVariantNumeric && s.fontVariantNumeric !== 'normal') cssParts.push('font-variant-numeric:' + s.fontVariantNumeric);

                    if (sel && sel.rangeCount && !sel.isCollapsed && page.contains(sel.anchorNode)) {
                        var dv = document.createElement('div');
                        dv.appendChild(sel.getRangeAt(0).cloneContents());
                        document.execCommand('insertHTML', false, '<span style="' + cssParts.join(';') + '">' + dv.innerHTML + '</span>');
                    } else {
                        var node = sel && sel.anchorNode ? (sel.anchorNode.nodeType === 3 ? sel.anchorNode.parentElement : sel.anchorNode) : null;
                        var blk = (node && page.contains(node) && node.closest) ? node.closest('p,h1,h2,h3,h4,h5,h6,blockquote,pre,li,div') : page.querySelector('p,h1,h2,div');
                        if (blk && page.contains(blk) && blk !== page) {
                            blk.style.fontFamily = s.fontFamily;
                            blk.style.fontWeight = s.fontWeight;
                            blk.style.fontStyle = s.fontStyle;
                            blk.style.fontSize = s.fontSize;
                            if (s.color) blk.style.color = s.color;
                            blk.style.textDecorationLine = s.textDecorationLine;
                            blk.style.textDecorationStyle = s.textDecorationStyle;
                            if (s.textDecorationColor) blk.style.textDecorationColor = s.textDecorationColor;
                            if (s.verticalAlign) blk.style.verticalAlign = s.verticalAlign;
                            blk.style.fontVariantCaps = s.fontVariantCaps;
                            blk.style.textTransform = s.textTransform;
                            blk.style.letterSpacing = s.letterSpacing;
                            blk.style.fontKerning = s.fontKerning;
                            blk.style.fontVariantLigatures = s.fontVariantLigatures;
                            blk.style.fontVariantNumeric = s.fontVariantNumeric;
                        }
                    }
                    page.dispatchEvent(new Event('input', { bubbles: true }));
                }
                dlg.close();
            };

            dlg._syncLB = syncLB;
            dlg._updatePreview = updatePreview;
            return dlg;
        }

        function openFontDialog() {
            var d = ensureDialog();
            var sel = window.getSelection && window.getSelection();
            var page = $('docpage');
            savedRange = (sel && sel.rangeCount && page && page.contains(sel.anchorNode)) ? sel.getRangeAt(0).cloneRange() : null;
            var el = savedRange ? (savedRange.startContainer.nodeType === 3 ? savedRange.startContainer.parentElement : savedRange.startContainer) : (page && page.querySelector('p,h1,h2,div'));
            if (el) {
                var cs = getComputedStyle(el);
                var pt = Math.round(parseFloat(cs.fontSize) * 0.75) || 12;
                var bold = parseInt(cs.fontWeight, 10) >= 600 || cs.fontWeight === 'bold';
                var ital = cs.fontStyle === 'italic';
                var stName = bold && ital ? 'Bold Italic' : bold ? 'Bold' : ital ? 'Italic' : 'Regular';
                var fnFirst = (cs.fontFamily || '').split(',')[0].replace(/['"]/g, '').trim() || '+Body';
                d.querySelector('#wfd-fn').value = fnFirst;
                d.querySelector('#wfd-st').value = stName;
                d.querySelector('#wfd-sz').value = String(pt);
                d._syncLB('wfd-fn-lb', fnFirst);
                d._syncLB('wfd-st-lb', stName);
                d._syncLB('wfd-sz-lb', String(pt));
            }
            d.querySelector('.wfd-tabs button[data-t="font"]').click();
            d._updatePreview();
            if (!d.open) d.showModal();
        }

        function attachFontLauncher() {
            if ($('wp-fontln')) return true;
            var home = document.querySelector('#doctools .rpane[data-p="home"]');
            if (!home) return false;
            var groups = home.querySelectorAll('.wg');
            for (var i = 0; i < groups.length; i++) {
                var lbl = groups[i].querySelector('.wl');
                if (lbl && lbl.textContent.trim() === 'Font') {
                    var btn = document.createElement('button');
                    btn.type = 'button'; btn.id = 'wp-fontln';
                    btn.title = 'Font (Ctrl+D)';
                    btn.setAttribute('aria-label', 'Font');
                    btn.innerHTML = '<svg viewBox="0 0 12 12"><path d="M2 8V2h6M5 5l5 5M10 6.5V10H6.5"/></svg>';
                    btn.onmousedown = function (e) { e.preventDefault(); };
                    btn.onclick = openFontDialog;
                    groups[i].appendChild(btn);
                    return true;
                }
            }
            return false;
        }

        if (!attachFontLauncher()) {
            var tries3 = 0;
            var iv3 = setInterval(function () {
                if (attachFontLauncher() || ++tries3 > 40) clearInterval(iv3);
            }, 150);
        }
    })();
})();
