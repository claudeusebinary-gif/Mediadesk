/* ============================================================================
 * MediaDesk Contextual Tabs: Outlining + Background Removal (js/word-contextual.js)
 * ========================================================================== */
(function () {
    'use strict';
    var $ = function (id) { return document.getElementById(id) };
    var tools = $('doctools'), sc = $('docscroll'), dPage = $('docpage');
    if (!tools || !sc || !dPage) return;

    function hooks() { return window.__mdHooks || {} }
    function toast(m) { if (hooks().toast) hooks().toast(m) }
    function markChg() { if (hooks().markDirty) hooks().markDirty('contextual') }

    var strip = tools.querySelector('.rtabs');
    var panesHost = tools.querySelector('.rpane') && tools.querySelector('.rpane').parentNode;
    if (!strip || !panesHost) return;

    var css = document.createElement('style');
    css.id = 'wd-ctx-tabs-css';
    css.textContent = [
        '#doctools .rtabs>button[data-p="outlining"],#doctools .rtabs>button[data-p="bgremove"]{color:var(--accent)}',
        /* Shared compact ribbon group layout for contextual tabs */
        '#doctools .rpane[data-p="outlining"] .wc-grp,#doctools .rpane[data-p="bgremove"] .wc-grp{display:flex;flex-direction:column;justify-content:space-between;padding:4px 10px 2px;border-right:1px solid var(--line);height:99px;box-sizing:border-box}',
        '#doctools .rpane[data-p="outlining"] .wc-grp:last-child,#doctools .rpane[data-p="bgremove"] .wc-grp:last-child{border-right:0}',
        '#doctools .rpane[data-p="outlining"] .wc-row,#doctools .rpane[data-p="bgremove"] .wc-row{display:flex;align-items:center;gap:6px;flex:1}',
        '#doctools .rpane[data-p="outlining"] .wc-gl,#doctools .rpane[data-p="bgremove"] .wc-gl{text-align:center;font:10.5px/1.2 system-ui,sans-serif;color:var(--mute);margin-top:2px;user-select:none}',
        '#doctools .rpane[data-p="outlining"] .wc-big,#doctools .rpane[data-p="bgremove"] .wc-big{display:inline-flex;flex-direction:column;align-items:center;justify-content:center;gap:4px;min-width:62px;height:74px;padding:4px 8px;border:1px solid transparent;border-radius:4px;background:transparent;color:var(--ink);font:500 11px/1.15 system-ui,sans-serif;text-align:center;cursor:pointer}',
        '#doctools .rpane[data-p="outlining"] .wc-big:hover,#doctools .rpane[data-p="bgremove"] .wc-big:hover{background:var(--soft)}',
        '#doctools .rpane[data-p="outlining"] .wc-big.on,#doctools .rpane[data-p="bgremove"] .wc-big.on{background:var(--soft);border-color:var(--accent);color:var(--accent);font-weight:600}',
        '#doctools .rpane[data-p="outlining"] .wc-big svg,#doctools .rpane[data-p="bgremove"] .wc-big svg{width:24px;height:24px;flex:none;display:block}',
        '#doctools .rpane[data-p="outlining"] .wc-sm{display:inline-flex;align-items:center;justify-content:center;width:24px;height:24px;padding:0;border:1px solid transparent;border-radius:3px;background:transparent;color:var(--ink);cursor:pointer}',
        '#doctools .rpane[data-p="outlining"] .wc-sm:hover{background:var(--soft);border-color:var(--line)}',
        '#doctools .rpane[data-p="outlining"] .wc-sm svg{width:15px;height:15px;display:block}',
        '#doctools .rpane[data-p="outlining"] .wc-col{display:flex;flex-direction:column;gap:4px;justify-content:center}',
        '#doctools .rpane[data-p="outlining"] .wc-srow{display:flex;align-items:center;gap:4px}',
        '#doctools .rpane[data-p="outlining"] select{height:24px;padding:0 6px;border-radius:4px;border:1px solid var(--line);background:var(--panel);color:var(--ink);font:12px system-ui,sans-serif}',
        '#doctools .rpane[data-p="outlining"] label.wc-chk{display:flex;align-items:center;gap:5px;font:12px/1.2 system-ui,sans-serif;color:var(--ink);white-space:nowrap;cursor:pointer}',
        /* Outline View visual hierarchy & collapse support */
        '#docscroll.vwoutl #docpage>:not(h1):not(h2):not(h3):not(h4):not(h5):not(h6){display:block!important;margin-left:36px!important;position:relative}',
        '#docscroll.vwoutl #docpage h1{margin-left:0!important;position:relative;padding-left:20px}',
        '#docscroll.vwoutl #docpage h2{margin-left:18px!important;position:relative;padding-left:20px}',
        '#docscroll.vwoutl #docpage h3{margin-left:36px!important;position:relative;padding-left:20px}',
        '#docscroll.vwoutl #docpage h4{margin-left:54px!important;position:relative;padding-left:20px}',
        '#docscroll.vwoutl #docpage h5{margin-left:72px!important;position:relative;padding-left:20px}',
        '#docscroll.vwoutl #docpage h6{margin-left:90px!important;position:relative;padding-left:20px}',
        '#docscroll.vwoutl #docpage h1::before,#docscroll.vwoutl #docpage h2::before,#docscroll.vwoutl #docpage h3::before,#docscroll.vwoutl #docpage h4::before,#docscroll.vwoutl #docpage h5::before,#docscroll.vwoutl #docpage h6::before{content:"\u2295";position:absolute;left:0;top:2px;font-size:13px;color:var(--accent,#4c7bf3);font-weight:400}',
        '#docscroll.vwoutl #docpage [data-outl-hide="1"]{display:none!important}',
        '#docscroll.vwoutl.vwoutl-nofmt #docpage *{font-family:Calibri,system-ui,sans-serif!important;font-size:11pt!important;color:#111827!important;font-weight:400!important;font-style:normal!important}',
        '#docscroll.vwoutl.vwoutl-first #docpage p{white-space:nowrap!important;overflow:hidden!important;text-overflow:ellipsis!important}',
        /* Background Removal live magenta canvas overlay */
        '#wd-bgrm-ov{position:absolute;z-index:25;pointer-events:auto;cursor:crosshair;box-shadow:0 0 0 2px var(--accent,#4c7bf3);touch-action:none}'
    ].join('');
    document.head.appendChild(css);

    function activateTab(id) {
        var b = strip.querySelector('[data-p="' + id + '"]');
        if (b) { b.hidden = false; b.click() }
    }

    /* ========================================================================
     * 1. OUTLINING CONTEXTUAL TAB (appears automatically in View -> Outline)
     * ====================================================================== */
    (function () {
        var oTab = document.createElement('button');
        oTab.type = 'button'; oTab.dataset.p = 'outlining'; oTab.textContent = 'Outlining';
        oTab.setAttribute('role', 'tab'); oTab.hidden = true;
        var homeBtn = strip.querySelector('[data-p="home"]');
        if (homeBtn) strip.insertBefore(oTab, homeBtn); else strip.appendChild(oTab);

        var oPane = document.createElement('div');
        oPane.className = 'rpane'; oPane.dataset.p = 'outlining'; oPane.hidden = true;
        oPane.innerHTML =
            '<div class="wc-grp">' +
                '<div class="wc-row">' +
                    '<div class="wc-col">' +
                        '<div class="wc-srow">' +
                            '<button type="button" class="wc-sm" data-oa="h1" title="Promote to Heading 1"><svg viewBox="0 0 16 16" fill="none" stroke="#16a34a" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"><path d="M8 4L4 8l4 4M13 4L9 8l4 4"/></svg></button>' +
                            '<button type="button" class="wc-sm" data-oa="prom" title="Promote"><svg viewBox="0 0 16 16" fill="none" stroke="#16a34a" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"><path d="M12 8H4M7 5L4 8l3 3"/></svg></button>' +
                            '<select id="wc-olev" title="Outline Level" style="width:94px"><option value="1">Level 1</option><option value="2">Level 2</option><option value="3">Level 3</option><option value="4">Level 4</option><option value="5">Level 5</option><option value="6">Level 6</option><option value="0">Body Text</option></select>' +
                            '<button type="button" class="wc-sm" data-oa="dem" title="Demote"><svg viewBox="0 0 16 16" fill="none" stroke="#16a34a" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"><path d="M4 8h8M9 5l3 3-3 3"/></svg></button>' +
                            '<button type="button" class="wc-sm" data-oa="body" title="Demote to Body Text"><svg viewBox="0 0 16 16" fill="none" stroke="#16a34a" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"><path d="M3 4l4 4-4 4M8 4l4 4-4 4"/></svg></button>' +
                        '</div>' +
                        '<div class="wc-srow">' +
                            '<button type="button" class="wc-sm" data-oa="up" title="Move Up"><svg viewBox="0 0 16 16" fill="none" stroke="var(--accent,#4c7bf3)" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"><path d="M8 12V4M5 7l3-3 3 3"/></svg></button>' +
                            '<button type="button" class="wc-sm" data-oa="dn" title="Move Down"><svg viewBox="0 0 16 16" fill="none" stroke="var(--accent,#4c7bf3)" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"><path d="M8 4v8M5 9l3 3 3-3"/></svg></button>' +
                            '<button type="button" class="wc-sm" data-oa="exp" title="Expand"><svg viewBox="0 0 16 16" fill="none" stroke="var(--accent,#4c7bf3)" stroke-width="1.8" stroke-linecap="round"><path d="M8 4v8M4 8h8"/></svg></button>' +
                            '<button type="button" class="wc-sm" data-oa="col" title="Collapse"><svg viewBox="0 0 16 16" fill="none" stroke="var(--accent,#4c7bf3)" stroke-width="1.8" stroke-linecap="round"><path d="M4 8h8"/></svg></button>' +
                        '</div>' +
                    '</div>' +
                    '<div class="wc-col" style="margin-left:8px">' +
                        '<div class="wc-srow"><span style="font-size:11.5px;color:var(--mute)">Show Level:</span><select id="wc-oshow"><option value="all">All Levels</option><option value="1">Level 1</option><option value="2">Level 2</option><option value="3">Level 3</option><option value="4">Level 4</option><option value="5">Level 5</option><option value="6">Level 6</option></select></div>' +
                        '<label class="wc-chk"><input type="checkbox" id="wc-ofmt" checked> Show Text Formatting</label>' +
                        '<label class="wc-chk"><input type="checkbox" id="wc-ofirst"> Show First Line Only</label>' +
                    '</div>' +
                '</div>' +
                '<div class="wc-gl">Outline Tools</div>' +
            '</div>' +
            '<div class="wc-grp">' +
                '<div class="wc-row">' +
                    '<button type="button" class="wc-big" data-oa="showdoc" title="Expand all body text in outline"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.6"><path d="M6 3h9l4 4v14H6z"/><path d="M15 3v4h4M9 11h6M9 15h6"/></svg><span>Show<br>Document</span></button>' +
                    '<button type="button" class="wc-big" data-oa="colsub" title="Collapse all body paragraphs under headings"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.6"><rect x="4" y="4" width="12" height="14" rx="1"/><rect x="8" y="8" width="12" height="14" rx="1" fill="var(--panel)"/><path d="M11 15h6"/></svg><span>Collapse<br>Subdocuments</span></button>' +
                '</div>' +
                '<div class="wc-gl">Master Document</div>' +
            '</div>' +
            '<div class="wc-grp">' +
                '<div class="wc-row">' +
                    '<button type="button" class="wc-big" data-oa="close" title="Close Outline View"><svg viewBox="0 0 24 24" fill="none" stroke="#dc2626" stroke-width="1.8" stroke-linecap="round"><rect x="4" y="4" width="16" height="16" rx="2"/><path d="M9 9l6 6M15 9l-6 6"/></svg><span>Close<br>Outline View</span></button>' +
                '</div>' +
                '<div class="wc-gl">Close</div>' +
            '</div>';
        panesHost.appendChild(oPane);

        function curBlk() {
            var s = getSelection();
            if (s && s.rangeCount && dPage.contains(s.anchorNode)) {
                var n = s.anchorNode.nodeType === 3 ? s.anchorNode.parentNode : s.anchorNode;
                var b = n.closest('h1,h2,h3,h4,h5,h6,p,div');
                if (b && b !== dPage && b.parentNode === dPage) return b;
            }
            return dPage.querySelector('h1,h2,h3,h4,h5,h6,p');
        }
        function blkLevel(el) {
            if (!el) return 0;
            var m = /^H([1-6])$/.exec(el.tagName);
            return m ? +m[1] : 0;
        }
        function setBlkLevel(el, lv) {
            if (!el || el.parentNode !== dPage) return;
            var tag = lv >= 1 && lv <= 6 ? 'h' + lv : 'p';
            if (el.tagName.toLowerCase() === tag) return;
            var nw = document.createElement(tag);
            nw.innerHTML = el.innerHTML;
            el.parentNode.replaceChild(nw, el);
            var s = getSelection(), r = document.createRange();
            r.selectNodeContents(nw); r.collapse(true);
            s.removeAllRanges(); s.addRange(r);
            syncLev(); markChg();
        }
        function syncLev() {
            var sel = oPane.querySelector('#wc-olev');
            if (sel) sel.value = String(blkLevel(curBlk()));
        }
        function applyShowLevel() {
            var v = oPane.querySelector('#wc-oshow').value;
            var maxL = v === 'all' ? 99 : +v;
            [].forEach.call(dPage.children, function (ch) {
                var lv = blkLevel(ch);
                var hide = v !== 'all' && (lv === 0 || lv > maxL);
                if (hide) ch.setAttribute('data-outl-hide', '1'); else ch.removeAttribute('data-outl-hide');
            });
        }
        function toggleUnder(hdr, hide) {
            if (!hdr) return;
            var lv = blkLevel(hdr);
            if (!lv) return;
            var cur = hdr.nextElementSibling;
            while (cur) {
                var cl = blkLevel(cur);
                if (cl > 0 && cl <= lv) break;
                if (hide) cur.setAttribute('data-outl-hide', '1'); else cur.removeAttribute('data-outl-hide');
                cur = cur.nextElementSibling;
            }
        }

        oPane.addEventListener('click', function (e) {
            var b = e.target.closest('[data-oa]'); if (!b) return;
            var a = b.dataset.oa, blk = curBlk(), lv = blkLevel(blk);
            if (a === 'h1') setBlkLevel(blk, 1);
            else if (a === 'prom') setBlkLevel(blk, lv === 0 ? 1 : Math.max(1, lv - 1));
            else if (a === 'dem') setBlkLevel(blk, lv === 0 ? 0 : (lv >= 6 ? 0 : lv + 1));
            else if (a === 'body') setBlkLevel(blk, 0);
            else if (a === 'up' && blk && blk.previousElementSibling) { dPage.insertBefore(blk, blk.previousElementSibling); markChg() }
            else if (a === 'dn' && blk && blk.nextElementSibling) { dPage.insertBefore(blk.nextElementSibling, blk); markChg() }
            else if (a === 'col') { toggleUnder(blk, true) }
            else if (a === 'exp') { toggleUnder(blk, false) }
            else if (a === 'showdoc') { [].forEach.call(dPage.children, function (c) { c.removeAttribute('data-outl-hide') }); oPane.querySelector('#wc-oshow').value = 'all'; toast('Showing full document') }
            else if (a === 'colsub') { [].forEach.call(dPage.children, function (c) { if (blkLevel(c) === 0) c.setAttribute('data-outl-hide', '1') }); toast('Body paragraphs collapsed') }
            else if (a === 'close') {
                [].forEach.call(dPage.children, function (c) { c.removeAttribute('data-outl-hide') });
                sc.classList.remove('vwoutl-nofmt', 'vwoutl-first');
                if ($('sb-print')) $('sb-print').click();
                activateTab('home');
            }
        });
        oPane.querySelector('#wc-olev').onchange = function () { setBlkLevel(curBlk(), +this.value) };
        oPane.querySelector('#wc-oshow').onchange = applyShowLevel;
        oPane.querySelector('#wc-ofmt').onchange = function () { sc.classList.toggle('vwoutl-nofmt', !this.checked) };
        oPane.querySelector('#wc-ofirst').onchange = function () { sc.classList.toggle('vwoutl-first', this.checked) };
        document.addEventListener('selectionchange', function () { if (sc.classList.contains('vwoutl')) syncLev() });

        /* Watch #docscroll for vwoutl class to show/hide Outlining tab automatically */
        var wasOutl = false;
        new MutationObserver(function () {
            var isOutl = sc.classList.contains('vwoutl');
            if (isOutl === wasOutl) return;
            wasOutl = isOutl;
            oTab.hidden = !isOutl;
            if (isOutl) { syncLev(); activateTab('outlining') }
            else {
                [].forEach.call(dPage.children, function (c) { c.removeAttribute('data-outl-hide') });
                sc.classList.remove('vwoutl-nofmt', 'vwoutl-first');
                if (oTab.classList.contains('on')) activateTab('home');
            }
        }).observe(sc, { attributes: true, attributeFilter: ['class'] });
    })();

    /* ========================================================================
     * 2. BACKGROUND REMOVAL CONTEXTUAL TAB (Word-style interactive magenta mask)
     * ====================================================================== */
    (function () {
        var bgTab = document.createElement('button');
        bgTab.type = 'button'; bgTab.dataset.p = 'bgremove'; bgTab.textContent = 'Background Removal';
        bgTab.setAttribute('role', 'tab'); bgTab.hidden = true;
        var homeBtn = strip.querySelector('[data-p="home"]');
        if (homeBtn) strip.insertBefore(bgTab, homeBtn); else strip.appendChild(bgTab);

        var bgPane = document.createElement('div');
        bgPane.className = 'rpane'; bgPane.dataset.p = 'bgremove'; bgPane.hidden = true;
        bgPane.innerHTML =
            '<div class="wc-grp">' +
                '<div class="wc-row">' +
                    '<button type="button" class="wc-big on" data-ba="keep" title="Draw green lines on areas to keep"><svg viewBox="0 0 24 24" fill="none"><circle cx="11" cy="11" r="7.5" stroke="#16a34a" stroke-width="1.7"/><path d="M11 7.5v7M7.5 11h7" stroke="#16a34a" stroke-width="1.8" stroke-linecap="round"/><path d="M15.5 15.5l5 5" stroke="currentColor" stroke-width="2" stroke-linecap="round"/></svg><span>Mark Areas<br>to Keep</span></button>' +
                    '<button type="button" class="wc-big" data-ba="rem" title="Draw red lines on areas to remove"><svg viewBox="0 0 24 24" fill="none"><circle cx="11" cy="11" r="7.5" stroke="#dc2626" stroke-width="1.7"/><path d="M7.5 11h7" stroke="#dc2626" stroke-width="1.8" stroke-linecap="round"/><path d="M15.5 15.5l5 5" stroke="currentColor" stroke-width="2" stroke-linecap="round"/></svg><span>Mark Areas<br>to Remove</span></button>' +
                    '<div style="display:flex;flex-direction:column;gap:5px;padding:0 6px;font-size:11.5px;color:var(--mute)">' +
                        '<label style="display:flex;align-items:center;gap:6px">Tolerance <input type="range" id="wc-bgtol" min="8" max="120" value="42" style="width:80px;accent-color:var(--accent)"></label>' +
                        '<label style="display:flex;align-items:center;gap:6px">Brush <input type="range" id="wc-bgbr" min="6" max="42" value="18" style="width:80px;accent-color:var(--accent)"></label>' +
                    '</div>' +
                '</div>' +
                '<div class="wc-gl">Refine</div>' +
            '</div>' +
            '<div class="wc-grp">' +
                '<div class="wc-row">' +
                    '<button type="button" class="wc-big" data-ba="discard" title="Discard all background removal changes"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linecap="round"><path d="M4 7h16M9 7V4h6v3M7 7l1 13h8l1-13M10 11v6M14 11v6"/></svg><span>Discard All<br>Changes</span></button>' +
                    '<button type="button" class="wc-big" data-ba="apply" title="Keep changes and remove magenta background"><svg viewBox="0 0 24 24" fill="none" stroke="#16a34a" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round"><path d="M5 13l4 4L19 7"/></svg><span>Keep<br>Changes</span></button>' +
                '</div>' +
                '<div class="wc-gl">Close</div>' +
            '</div>';
        panesHost.appendChild(bgPane);

        var activeImg = null, ovCv = null, srcCv = null, srcData = null, mask = null, W = 0, H = 0, mode = 'keep', tol = 42, brush = 18, painting = false;

        function autoMask() {
            if (!srcData || !mask) return;
            var d = srcData.data;
            /* Sample average color of the 4 corners */
            var pts = [[0, 0], [W - 1, 0], [0, H - 1], [W - 1, H - 1]];
            var br = 0, bg = 0, bb = 0;
            pts.forEach(function (pt) {
                var idx = (pt[1] * W + pt[0]) * 4;
                br += d[idx]; bg += d[idx + 1]; bb += d[idx + 2];
            });
            br /= 4; bg /= 4; bb /= 4;
            var thr = tol * tol * 3;
            mask.fill(0); /* 0 = keep, 1 = remove */
            /* Edge-seeded BFS flood fill so interior foreground with similar color is preserved */
            var q = new Int32Array(W * H), qh = 0, qt = 0;
            function trySeed(x, y) {
                var i = y * W + x;
                if (mask[i]) return;
                var o = i * 4, dr = d[o] - br, dg = d[o + 1] - bg, db = d[o + 2] - bb;
                if (dr * dr + dg * dg + db * db <= thr || d[o + 3] < 20) { mask[i] = 1; q[qt++] = i }
            }
            for (var x = 0; x < W; x++) { trySeed(x, 0); trySeed(x, H - 1) }
            for (var y = 0; y < H; y++) { trySeed(0, y); trySeed(W - 1, y) }
            while (qh < qt) {
                var cur = q[qh++], cx = cur % W, cy = (cur - cx) / W;
                if (cx > 0) trySeed(cx - 1, cy);
                if (cx + 1 < W) trySeed(cx + 1, cy);
                if (cy > 0) trySeed(cx, cy - 1);
                if (cy + 1 < H) trySeed(cx, cy + 1);
            }
        }

        function renderOverlay() {
            if (!ovCv || !srcData || !mask) return;
            var ctx = ovCv.getContext('2d');
            var out = ctx.createImageData(W, H), sd = srcData.data, od = out.data;
            for (var i = 0, len = W * H; i < len; i++) {
                var o = i * 4;
                if (mask[i]) {
                    /* Iconic Word magenta removal overlay */
                    od[o] = Math.round(sd[o] * 0.25 + 225 * 0.75);
                    od[o + 1] = Math.round(sd[o + 1] * 0.25);
                    od[o + 2] = Math.round(sd[o + 2] * 0.25 + 225 * 0.75);
                    od[o + 3] = 255;
                } else {
                    od[o] = sd[o]; od[o + 1] = sd[o + 1]; od[o + 2] = sd[o + 2]; od[o + 3] = sd[o + 3];
                }
            }
            ctx.putImageData(out, 0, 0);
        }

        function paintAt(clientX, clientY) {
            if (!ovCv || !mask) return;
            var r = ovCv.getBoundingClientRect();
            var px = Math.round((clientX - r.left) / r.width * W);
            var py = Math.round((clientY - r.top) / r.height * H);
            var rad = Math.max(2, Math.round(brush * (W / Math.max(100, r.width))));
            var r2 = rad * rad, val = mode === 'rem' ? 1 : 0;
            for (var dy = -rad; dy <= rad; dy++) {
                var yy = py + dy; if (yy < 0 || yy >= H) continue;
                for (var dx = -rad; dx <= rad; dx++) {
                    var xx = px + dx; if (xx < 0 || xx >= W) continue;
                    if (dx * dx + dy * dy <= r2) mask[yy * W + xx] = val;
                }
            }
            renderOverlay();
        }

        function stopBgRemove() {
            if (ovCv) { ovCv.remove(); ovCv = null }
            activeImg = null; srcCv = null; srcData = null; mask = null; painting = false;
            bgTab.hidden = true;
            var pfTab = strip.querySelector('[data-p="pformat"]');
            if (pfTab && !pfTab.hidden) activateTab('pformat'); else activateTab('home');
        }

        function startBgRemove(img) {
            if (!img) { toast('Select a picture first.'); return }
            stopBgRemove();
            activeImg = img;
            var natW = img.naturalWidth || img.width || 300, natH = img.naturalHeight || img.height || 200;
            var scale = Math.min(1, 640 / Math.max(natW, natH));
            W = Math.max(16, Math.round(natW * scale));
            H = Math.max(16, Math.round(natH * scale));
            srcCv = document.createElement('canvas'); srcCv.width = W; srcCv.height = H;
            var sctx = srcCv.getContext('2d', { willReadFrequently: true });
            try { sctx.drawImage(img, 0, 0, W, H); srcData = sctx.getImageData(0, 0, W, H) }
            catch (e) { toast('Cannot edit cross-origin image.'); return }
            mask = new Uint8Array(W * H);
            autoMask();

            if (getComputedStyle(dPage).position === 'static') dPage.style.position = 'relative';
            var pr = dPage.getBoundingClientRect(), ir = img.getBoundingClientRect(), z = parseFloat(dPage.style.zoom) || 1;
            ovCv = document.createElement('canvas');
            ovCv.id = 'wd-bgrm-ov';
            ovCv.width = W; ovCv.height = H;
            ovCv.style.left = ((ir.left - pr.left) / z) + 'px';
            ovCv.style.top = ((ir.top - pr.top) / z) + 'px';
            ovCv.style.width = (ir.width / z) + 'px';
            ovCv.style.height = (ir.height / z) + 'px';
            dPage.appendChild(ovCv);
            renderOverlay();

            ovCv.addEventListener('pointerdown', function (e) { e.preventDefault(); painting = true; ovCv.setPointerCapture(e.pointerId); paintAt(e.clientX, e.clientY) });
            ovCv.addEventListener('pointermove', function (e) { if (painting) paintAt(e.clientX, e.clientY) });
            ovCv.addEventListener('pointerup', function () { painting = false });
            ovCv.addEventListener('pointercancel', function () { painting = false });

            mode = 'keep';
            bgPane.querySelectorAll('[data-ba="keep"],[data-ba="rem"]').forEach(function (b) { b.classList.toggle('on', b.dataset.ba === 'keep') });
            activateTab('bgremove');
        }

        bgPane.addEventListener('click', function (e) {
            var b = e.target.closest('[data-ba]'); if (!b) return;
            var a = b.dataset.ba;
            if (a === 'keep' || a === 'rem') {
                mode = a;
                bgPane.querySelectorAll('[data-ba="keep"],[data-ba="rem"]').forEach(function (x) { x.classList.toggle('on', x.dataset.ba === a) });
            } else if (a === 'discard') {
                stopBgRemove();
                toast('Background removal discarded');
            } else if (a === 'apply') {
                if (activeImg && srcData && mask) {
                    var outCv = document.createElement('canvas'); outCv.width = W; outCv.height = H;
                    var octx = outCv.getContext('2d');
                    var idata = octx.createImageData(W, H), sd = srcData.data, od = idata.data;
                    for (var i = 0, len = W * H; i < len; i++) {
                        var o = i * 4;
                        od[o] = sd[o]; od[o + 1] = sd[o + 1]; od[o + 2] = sd[o + 2];
                        od[o + 3] = mask[i] ? 0 : sd[o + 3];
                    }
                    octx.putImageData(idata, 0, 0);
                    activeImg.src = outCv.toDataURL('image/png');
                    markChg();
                    toast('Background removed');
                }
                stopBgRemove();
            }
        });
        bgPane.querySelector('#wc-bgtol').oninput = function () { tol = +this.value; autoMask(); renderOverlay() };
        bgPane.querySelector('#wc-bgbr').oninput = function () { brush = +this.value };

        window.__wdStartBgRemove = startBgRemove;
    })();
})();
