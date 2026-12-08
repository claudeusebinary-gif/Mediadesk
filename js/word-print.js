/* ============================================================================
 * MediaDesk Word-Style Print Backstage & 3-Tab Page Setup Dialog (js/word-print.js)
 * ========================================================================== */
(function () {
    'use strict';
    var $ = function (id) { return document.getElementById(id) };

    var css = document.createElement('style');
    css.id = 'wd-print-css';
    css.textContent = [
        '#filebs .wp-grid{display:grid;grid-template-columns:340px minmax(0,1fr);gap:22px;align-items:start}',
        '@media (max-width:980px){#filebs .wp-grid{grid-template-columns:1fr}}',
        '#filebs .wp-left{display:flex;flex-direction:column;gap:10px}',
        '#filebs .wp-top{display:flex;align-items:center;gap:14px;margin-bottom:4px}',
        '#filebs .wp-printbtn{display:inline-flex;flex-direction:column;align-items:center;justify-content:center;gap:6px;width:86px;height:78px;border-radius:4px;border:1px solid var(--mdh-accent,var(--accent));background:var(--mdh-accent,var(--accent));color:var(--mdh-on,#fff);font:600 13px "Instrument Sans",system-ui,sans-serif;cursor:pointer;flex:none;transition:filter .14s,transform .12s}',
        '#filebs .wp-printbtn:hover{filter:brightness(1.08)}',
        '#filebs .wp-printbtn:active{transform:scale(.98)}',
        '#filebs .wp-printbtn svg{width:28px;height:28px;stroke:currentColor;fill:none;stroke-width:1.7;stroke-linecap:round;stroke-linejoin:round}',
        '#filebs .wp-copies{display:flex;align-items:center;gap:8px;font:600 13px "Instrument Sans",system-ui,sans-serif;color:var(--mdh-text,var(--ink))}',
        '#filebs .wp-copies input{width:70px;height:32px;padding:0 8px;border-radius:4px;border:1px solid var(--mdh-line,var(--line));background:var(--mdh-panel,var(--panel));color:var(--mdh-text,var(--ink));font:600 13px "Instrument Sans",system-ui,sans-serif}',
        '#filebs .wp-sec{margin:6px 0 2px;font-size:12px;font-weight:700;text-transform:uppercase;letter-spacing:.06em;color:var(--mdh-muted,var(--mute))}',
        '#filebs .wp-ddwrap{position:relative}',
        '#filebs .wp-ddbtn{display:flex;align-items:center;gap:11px;width:100%;min-height:46px;padding:7px 10px;border-radius:4px;border:1px solid var(--mdh-line,var(--line));background:var(--mdh-panel,var(--panel));color:var(--mdh-text,var(--ink));text-align:left;cursor:pointer;transition:border-color .13s,background .13s}',
        '#filebs .wp-ddbtn:hover,#filebs .wp-ddbtn.open{border-color:var(--mdh-accent,var(--accent));background:var(--mdh-hover,var(--soft))}',
        '#filebs .wp-ddbtn .wp-ic{width:28px;height:28px;display:inline-flex;align-items:center;justify-content:center;flex:none;color:var(--mdh-text,var(--ink))}',
        '#filebs .wp-ddbtn .wp-ic svg{width:24px;height:24px;display:block}',
        '#filebs .wp-ddbtn .wp-tx{flex:1;min-width:0}',
        '#filebs .wp-ddbtn .wp-tx b{display:block;font-size:13px;font-weight:600;line-height:1.25;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}',
        '#filebs .wp-ddbtn .wp-tx small{display:block;font-size:11.5px;color:var(--mdh-muted,var(--mute));line-height:1.25;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}',
        '#filebs .wp-ddbtn .wp-ar{font-size:11px;color:var(--mdh-muted,var(--mute));margin-left:4px}',
        '#filebs .wp-ddpop{position:absolute;left:0;right:0;top:calc(100% + 3px);z-index:45;max-height:360px;overflow-y:auto;background:var(--mdh-panel,var(--panel));border:1px solid var(--mdh-line,var(--line));border-radius:4px;box-shadow:0 10px 26px rgba(0,0,0,.32);padding:4px}',
        '#filebs .wp-ddh{padding:6px 10px 4px;font-size:11px;font-weight:700;text-transform:uppercase;letter-spacing:.05em;color:var(--mdh-muted,var(--mute));background:var(--mdh-hover,var(--soft));margin:-4px -4px 4px;border-bottom:1px solid var(--mdh-line,var(--line))}',
        '#filebs .wp-ddsep{height:1px;background:var(--mdh-line,var(--line));margin:4px 4px}',
        '#filebs .wp-ddopt{display:flex;align-items:center;gap:10px;width:100%;padding:7px 10px;border:0;border-radius:3px;background:transparent;color:var(--mdh-text,var(--ink));text-align:left;cursor:pointer;transition:background .12s}',
        '#filebs .wp-ddopt:hover{background:var(--mdh-hover,var(--soft))}',
        '#filebs .wp-ddopt.on{background:var(--mdh-glow,rgba(76,95,224,.15))}',
        '#filebs .wp-ddopt.dis{opacity:.42;pointer-events:none}',
        '#filebs .wp-ddopt .wp-ic{width:28px;height:28px;display:inline-flex;align-items:center;justify-content:center;flex:none;border-radius:3px;border:1px solid transparent}',
        '#filebs .wp-ddopt.on .wp-ic{border-color:var(--mdh-accent,var(--accent));background:var(--mdh-panel,var(--panel))}',
        '#filebs .wp-ddopt .wp-ic svg{width:24px;height:24px;display:block}',
        '#filebs .wp-ddopt b{display:block;font-size:12.5px;font-weight:600;line-height:1.25}',
        '#filebs .wp-ddopt small{display:block;font-size:11px;color:var(--mdh-muted,var(--mute));line-height:1.3}',
        '#filebs .wp-ddopt .wp-ck{margin-left:auto;color:var(--mdh-accent,var(--accent));font-weight:700;font-size:13px}',
        '#filebs .wp-pgin{display:flex;align-items:center;gap:8px;padding:2px 0}',
        '#filebs .wp-pgin label{font-size:12.5px;font-weight:600;color:var(--mdh-muted,var(--mute));white-space:nowrap}',
        '#filebs .wp-pgin input{flex:1;height:32px;padding:0 10px;border-radius:4px;border:1px solid var(--mdh-line,var(--line));background:var(--mdh-panel,var(--panel));color:var(--mdh-text,var(--ink));font:12.5px "Instrument Sans",system-ui,sans-serif;outline:none}',
        '#filebs .wp-pgin input:focus{border-color:var(--mdh-accent,var(--accent))}',
        '#filebs .wp-pslink{align-self:flex-start;background:none;border:0;padding:4px 2px;color:var(--mdh-accent,var(--accent));font:600 13px "Instrument Sans",system-ui,sans-serif;text-decoration:underline;cursor:pointer}',
        /* Right Preview Pane */
        '#filebs .wp-right{background:var(--mdh-panel,var(--panel));border:1px solid var(--mdh-line,var(--line));border-radius:4px;padding:20px;display:flex;flex-direction:column;align-items:center;gap:14px;min-height:600px}',
        '#filebs .wp-stage{flex:1;width:100%;display:flex;align-items:center;justify-content:center;overflow:auto;min-height:500px;padding:8px}',
        '#filebs .wp-sheet{position:relative;overflow:hidden;background:#ffffff;color:#111827;border-radius:2px;box-shadow:0 8px 28px rgba(0,0,0,.32);border:1px solid rgba(0,0,0,.14);flex:none}',
        '#filebs .wp-sheet-grid{display:grid;width:100%;height:100%;padding:8px;gap:6px;box-sizing:border-box;background:#ffffff}',
        '#filebs .wp-cell{position:relative;overflow:hidden;border:1px solid #e2e8f0;background:#ffffff}',
        '#filebs .wp-sheet-in{position:absolute;left:0;top:0;transform-origin:0 0;pointer-events:none;background:#ffffff;color:#111827}',
        '#filebs .wp-pbar{width:100%;display:flex;align-items:center;justify-content:space-between;flex-wrap:wrap;gap:12px;padding-top:10px;border-top:1px solid var(--mdh-line,var(--line));font-size:12.5px;color:var(--mdh-muted,var(--mute))}',
        '#filebs .wp-pnav{display:flex;align-items:center;gap:8px}',
        '#filebs .wp-pnav button{height:28px;padding:0 10px;border-radius:4px;border:1px solid var(--mdh-line,var(--line));background:var(--mdh-bg,var(--bg));color:var(--mdh-text,var(--ink));font:600 12px "Instrument Sans",system-ui,sans-serif;cursor:pointer}',
        '#filebs .wp-pnav button:hover:not(:disabled){border-color:var(--mdh-accent,var(--accent));color:var(--mdh-accent,var(--accent))}',
        '#filebs .wp-pnav button:disabled{opacity:.4;cursor:default}',
        '#filebs .wp-pzoom{display:flex;align-items:center;gap:8px}',
        '#filebs .wp-pzoom input[type=range]{width:110px;accent-color:var(--mdh-accent,var(--accent))}',
        /* Page Setup Modal (low 4px border radius!) */
        '#wd-psdlg{position:fixed;inset:0;z-index:9850;display:flex;align-items:center;justify-content:center;background:rgba(0,0,0,.48)}',
        '#wd-psdlg .ps-box{width:min(490px,94vw);background:var(--mdh-panel,var(--panel));color:var(--mdh-text,var(--ink));border:1px solid var(--mdh-line,var(--line));border-radius:4px;box-shadow:0 16px 40px rgba(0,0,0,.42);font:13px "Instrument Sans",system-ui,sans-serif;overflow:hidden}',
        '#wd-psdlg .ps-hdr{display:flex;align-items:center;justify-content:space-between;padding:11px 14px;border-bottom:1px solid var(--mdh-line,var(--line));background:var(--mdh-hover,var(--soft))}',
        '#wd-psdlg .ps-hdr b{font-size:14px;font-weight:700}',
        '#wd-psdlg .ps-hdr button{width:26px;height:26px;border:0;border-radius:3px;background:transparent;color:var(--mdh-text,var(--ink));cursor:pointer;font-size:16px}',
        '#wd-psdlg .ps-hdr button:hover{background:var(--mdh-line,var(--line))}',
        '#wd-psdlg .ps-tabs{display:flex;gap:2px;padding:8px 14px 0;border-bottom:1px solid var(--mdh-line,var(--line))}',
        '#wd-psdlg .ps-tab{padding:7px 14px;border:1px solid transparent;border-bottom:0;border-radius:3px 3px 0 0;background:transparent;color:var(--mdh-muted,var(--mute));font:600 12.5px "Instrument Sans",system-ui,sans-serif;cursor:pointer}',
        '#wd-psdlg .ps-tab.on{background:var(--mdh-panel,var(--panel));border-color:var(--mdh-line,var(--line));color:var(--mdh-accent,var(--accent));margin-bottom:-1px}',
        '#wd-psdlg .ps-body{padding:16px 16px 14px;display:flex;flex-direction:column;gap:14px}',
        '#wd-psdlg .ps-sec{font-size:11.5px;font-weight:700;text-transform:uppercase;letter-spacing:.05em;color:var(--mdh-muted,var(--mute));border-bottom:1px solid var(--mdh-line,var(--line));padding-bottom:4px;margin-bottom:8px}',
        '#wd-psdlg .ps-g2{display:grid;grid-template-columns:1fr 1fr;gap:10px 16px}',
        '#wd-psdlg .ps-f{display:flex;align-items:center;justify-content:space-between;gap:8px}',
        '#wd-psdlg .ps-f input,#wd-psdlg .ps-f select{width:110px;height:28px;padding:0 8px;border-radius:3px;border:1px solid var(--mdh-line,var(--line));background:var(--mdh-bg,var(--bg));color:var(--mdh-text,var(--ink));font:12.5px "Instrument Sans",system-ui,sans-serif}',
        '#wd-psdlg .ps-oris{display:flex;gap:12px}',
        '#wd-psdlg .ps-ori{display:flex;flex-direction:column;align-items:center;gap:6px;padding:10px 16px;border-radius:4px;border:1px solid var(--mdh-line,var(--line));background:var(--mdh-bg,var(--bg));color:var(--mdh-text,var(--ink));cursor:pointer;font:600 12px "Instrument Sans",system-ui,sans-serif}',
        '#wd-psdlg .ps-ori.on{border-color:var(--mdh-accent,var(--accent));background:var(--mdh-glow,rgba(76,95,224,.14));color:var(--mdh-accent,var(--accent))}',
        '#wd-psdlg .ps-prev{display:flex;align-items:center;justify-content:center;padding:12px;border-radius:4px;background:var(--mdh-bg,var(--bg));border:1px solid var(--mdh-line,var(--line))}',
        '#wd-psdlg .ps-ftr{display:flex;align-items:center;justify-content:flex-end;gap:8px;padding:11px 14px;border-top:1px solid var(--mdh-line,var(--line));background:var(--mdh-hover,var(--soft))}',
        '#wd-psdlg .ps-ftr button{height:30px;padding:0 16px;border-radius:4px;border:1px solid var(--mdh-line,var(--line));background:var(--mdh-panel,var(--panel));color:var(--mdh-text,var(--ink));font:600 12.5px "Instrument Sans",system-ui,sans-serif;cursor:pointer}',
        '#wd-psdlg .ps-ftr button.pri{background:var(--mdh-accent,var(--accent));border-color:var(--mdh-accent,var(--accent));color:var(--mdh-on,#fff)}'
    ].join('');
    document.head.appendChild(css);

    /* Crisp theme-matched Word Print SVG icons */
    var PI = {
        printer: '<svg viewBox="0 0 24 24"><path d="M6 9V4h12v5M6 18H4a2 2 0 0 1-2-2v-5a2 2 0 0 1 2-2h16a2 2 0 0 1 2 2v5a2 2 0 0 1-2 2h-2"/><rect x="6" y="14" width="12" height="6" rx="1"/></svg>',
        printerOk: '<svg viewBox="0 0 24 24" fill="none"><path d="M6 9V4h12v5M6 17H4a2 2 0 0 1-2-2v-4a2 2 0 0 1 2-2h16a2 2 0 0 1 2 2v4a2 2 0 0 1-2 2h-2" stroke="currentColor" stroke-width="1.6"/><rect x="6" y="13" width="10" height="6" rx="1" stroke="currentColor" stroke-width="1.6"/><circle cx="18" cy="18" r="4.5" fill="#16a34a"/><path d="M16.2 18l1.2 1.2 2.4-2.4" stroke="#fff" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round"/></svg>',
        allPg: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.5"><rect x="4" y="3" width="12" height="15" rx="1"/><rect x="8" y="6" width="12" height="15" rx="1" fill="var(--mdh-panel,var(--panel))"/><path d="M11 10h6M11 13h6M11 16h4"/></svg>',
        selPg: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.5"><path d="M6 3h9l4 4v14H6z"/><rect x="9" y="10" width="7" height="7" stroke-dasharray="2 1.5" stroke="var(--mdh-accent,var(--accent))"/></svg>',
        curPg: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.5"><path d="M6 3h9l4 4v14H6z"/><path d="M9 10h6M9 13h6M9 16h4"/></svg>',
        cusPg: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.5"><rect x="3" y="5" width="7" height="10" rx="1"/><rect x="14" y="9" width="7" height="10" rx="1"/><path d="M10 10h4M12.5 8.5L14 10l-1.5 1.5" stroke="var(--mdh-accent,var(--accent))"/></svg>',
        oneSide: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.5"><rect x="4" y="4" width="16" height="16" rx="1.5"/><path d="M7 9h10M7 12.5h10M7 16h6"/></svg>',
        twoSide: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.5"><rect x="3" y="8" width="18" height="10" rx="1.5"/><path d="M8 18v3h8v-3M12 3v6M9.5 6.5L12 9l2.5-2.5" stroke="var(--mdh-accent,var(--accent))"/></svg>',
        collated: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.5"><rect x="3" y="7" width="8" height="10" rx="1"/><rect x="13" y="7" width="8" height="10" rx="1"/></svg>',
        uncollated: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.5"><rect x="3" y="6" width="8" height="8" rx="1"/><rect x="13" y="6" width="8" height="8" rx="1"/><rect x="8" y="11" width="8" height="8" rx="1" fill="var(--mdh-panel,var(--panel))"/></svg>',
        portrait: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.5"><path d="M6 3h8l4 4v14H6z"/><path d="M14 3v4h4"/></svg>',
        landscape: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.5"><path d="M3 6h18v9l-4 4H3z"/><path d="M17 15h4v4"/></svg>',
        paper: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.5"><rect x="5" y="3" width="14" height="18" rx="1"/></svg>',
        mar: function (t, b, l, r) {
            return '<svg viewBox="0 0 24 24" fill="none"><rect x="2" y="4" width="20" height="16" rx="1" stroke="currentColor" stroke-width="1.4"/><path d="M2 ' + (4 + t) + 'h20M2 ' + (20 - b) + 'h20M' + (2 + l) + ' 4v16M' + (22 - r) + ' 4v16" stroke="var(--mdh-accent,#4c7bf3)" stroke-width="1.2"/></svg>';
        },
        nup: function (cols, rows) {
            var rects = '', cw = (16 - (cols - 1) * 1.5) / cols, ch = (12 - (rows - 1) * 1.5) / rows;
            for (var r = 0; r < rows; r++) for (var c = 0; c < cols; c++) {
                rects += '<rect x="' + (4 + c * (cw + 1.5)).toFixed(1) + '" y="' + (6 + r * (ch + 1.5)).toFixed(1) + '" width="' + cw.toFixed(1) + '" height="' + ch.toFixed(1) + '" stroke="currentColor" stroke-width="1"/>';
            }
            return '<svg viewBox="0 0 24 24" fill="none"><rect x="2" y="4" width="20" height="16" rx="1" stroke="currentColor" stroke-width="1.4"/>' + rects + '</svg>';
        }
    };

    var PR = {
        printer: 'sys',
        copies: 1,
        range: 'all',
        customPages: '',
        markup: true,
        oddOnly: false,
        evenOnly: false,
        sides: 'one',
        collate: 'collated',
        nup: 1,
        zoom: 0 /* 0 = auto fit */
    };

    var SIZES = [
        ['letter', 'Letter', '8.5" \u00d7 11"', 8.5, 11],
        ['legal', 'Legal', '8.5" \u00d7 14"', 8.5, 14],
        ['exec', 'Executive', '7.25" \u00d7 10.5"', 7.25, 10.5],
        ['a3', 'A3', '11.69" \u00d7 16.54"', 11.69, 16.54],
        ['a4', 'A4', '8.27" \u00d7 11.69"', 8.27, 11.69],
        ['a5', 'A5', '5.83" \u00d7 8.27"', 5.83, 8.27]
    ];
    var MARGINS = [
        ['normal', 'Normal', 'Top: 1"  Bottom: 1"  Left: 1"  Right: 1"', PI.mar(4, 4, 4, 4)],
        ['narrow', 'Narrow', 'Top: 0.5"  Bottom: 0.5"  Left: 0.5"  Right: 0.5"', PI.mar(2, 2, 2, 2)],
        ['mod', 'Moderate', 'Top: 1"  Bottom: 1"  Left: 0.75"  Right: 0.75"', PI.mar(4, 4, 3, 3)],
        ['wide', 'Wide', 'Top: 1"  Bottom: 1"  Left: 1.5"  Right: 1.5"', PI.mar(4, 4, 6, 6)]
    ];
    var NUPS = [
        [1, '1 Page Per Sheet', 1, 1],
        [2, '2 Pages Per Sheet', 2, 1],
        [4, '4 Pages Per Sheet', 2, 2],
        [6, '6 Pages Per Sheet', 3, 2],
        [8, '8 Pages Per Sheet', 4, 2],
        [16, '16 Pages Per Sheet', 4, 4]
    ];

    function openPageSetupModal(initialTab, onApplied) {
        var existing = $('wd-psdlg'); if (existing) existing.remove();
        var ov = document.createElement('div'); ov.id = 'wd-psdlg';
        var tab = initialTab || 'margins';
        var curSz = ($('lysize') && $('lysize').value) || 'letter';
        var curOri = ($('lyori') && $('lyori').value) || 'p';
        var curMar = ($('lymar') && $('lymar').value) || 'normal';
        var marMap = { normal: 1, narrow: 0.5, mod: 0.75, wide: 1.5 };
        var mVal = marMap[curMar] || 1;
        var st = { top: mVal, bottom: mVal, left: mVal, right: mVal, gutter: 0, ori: curOri, sz: curSz, sec: 'new', diffOdd: false, diffFirst: false, hdr: 0.5, ftr: 0.5, valign: 'top' };

        function previewSvg() {
            var isL = st.ori === 'l';
            return isL
                ? '<svg width="86" height="62" viewBox="0 0 86 62"><rect x="3" y="3" width="80" height="56" fill="#fff" stroke="#334155" stroke-width="1.5"/><path d="M12 14h62M12 20h62M12 26h46M12 34h62M12 40h62M12 46h40" stroke="#475569" stroke-width="1.5"/></svg>'
                : '<svg width="62" height="82" viewBox="0 0 62 82"><rect x="3" y="3" width="56" height="76" fill="#fff" stroke="#334155" stroke-width="1.5"/><path d="M11 14h40M11 21h40M11 28h28M11 38h40M11 45h40M11 52h34M11 59h24" stroke="#475569" stroke-width="1.5"/></svg>';
        }
        function draw() {
            var szObj = SIZES.find(function (x) { return x[0] === st.sz }) || SIZES[0];
            var pw = st.ori === 'l' ? szObj[4] : szObj[3], ph = st.ori === 'l' ? szObj[3] : szObj[4];
            var body = '';
            if (tab === 'margins') {
                body =
                    '<div><div class="ps-sec">Margins (inches)</div><div class="ps-g2">' +
                        '<label class="ps-f"><span>Top:</span><input type="number" step="0.1" min="0.2" max="3" data-k="top" value="' + st.top + '"></label>' +
                        '<label class="ps-f"><span>Bottom:</span><input type="number" step="0.1" min="0.2" max="3" data-k="bottom" value="' + st.bottom + '"></label>' +
                        '<label class="ps-f"><span>Left:</span><input type="number" step="0.1" min="0.2" max="3" data-k="left" value="' + st.left + '"></label>' +
                        '<label class="ps-f"><span>Right:</span><input type="number" step="0.1" min="0.2" max="3" data-k="right" value="' + st.right + '"></label>' +
                    '</div></div>' +
                    '<div><div class="ps-sec">Orientation</div><div class="ps-oris">' +
                        '<button type="button" class="ps-ori' + (st.ori === 'p' ? ' on' : '') + '" data-ori="p">' + PI.portrait + '<span>Portrait</span></button>' +
                        '<button type="button" class="ps-ori' + (st.ori === 'l' ? ' on' : '') + '" data-ori="l">' + PI.landscape + '<span>Landscape</span></button>' +
                    '</div></div>';
            } else if (tab === 'paper') {
                body =
                    '<div><div class="ps-sec">Paper Size</div><div class="ps-g2">' +
                        '<label class="ps-f" style="grid-column:1/-1"><span>Paper size:</span><select style="width:200px" data-k="sz">' + SIZES.map(function (x) { return '<option value="' + x[0] + '"' + (st.sz === x[0] ? ' selected' : '') + '>' + x[1] + ' (' + x[2] + ')</option>' }).join('') + '</select></label>' +
                        '<label class="ps-f"><span>Width:</span><input type="text" readonly value="' + pw + '&quot;"></label>' +
                        '<label class="ps-f"><span>Height:</span><input type="text" readonly value="' + ph + '&quot;"></label>' +
                    '</div></div>';
            } else {
                body =
                    '<div><div class="ps-sec">Headers and Footers</div><div class="ps-g2">' +
                        '<label class="ps-f"><span>Header from edge:</span><input type="number" step="0.1" min="0.1" max="2" data-k="hdr" value="' + st.hdr + '"></label>' +
                        '<label class="ps-f"><span>Footer from edge:</span><input type="number" step="0.1" min="0.1" max="2" data-k="ftr" value="' + st.ftr + '"></label>' +
                        '<label style="display:flex;align-items:center;gap:6px"><input type="checkbox" data-k="diffOdd"' + (st.diffOdd ? ' checked' : '') + '> Different odd &amp; even</label>' +
                        '<label style="display:flex;align-items:center;gap:6px"><input type="checkbox" data-k="diffFirst"' + (st.diffFirst ? ' checked' : '') + '> Different first page</label>' +
                    '</div></div>' +
                    '<div><div class="ps-sec">Page</div>' +
                        '<label class="ps-f"><span>Vertical alignment:</span><select data-k="valign"><option value="top"' + (st.valign === 'top' ? ' selected' : '') + '>Top</option><option value="center"' + (st.valign === 'center' ? ' selected' : '') + '>Center</option><option value="bottom"' + (st.valign === 'bottom' ? ' selected' : '') + '>Bottom</option></select></label>' +
                    '</div>';
            }
            ov.innerHTML =
                '<div class="ps-box">' +
                    '<div class="ps-hdr"><b>Page Setup</b><button type="button" data-ps="x" aria-label="Close">\u00d7</button></div>' +
                    '<div class="ps-tabs">' +
                        '<button type="button" class="ps-tab' + (tab === 'margins' ? ' on' : '') + '" data-pt="margins">Margins</button>' +
                        '<button type="button" class="ps-tab' + (tab === 'paper' ? ' on' : '') + '" data-pt="paper">Paper</button>' +
                        '<button type="button" class="ps-tab' + (tab === 'layout' ? ' on' : '') + '" data-pt="layout">Layout</button>' +
                    '</div>' +
                    '<div class="ps-body">' + body +
                        '<div><div class="ps-sec">Preview</div><div class="ps-prev">' + previewSvg() + '</div></div>' +
                    '</div>' +
                    '<div class="ps-ftr">' +
                        '<button type="button" class="pri" data-ps="ok">OK</button>' +
                        '<button type="button" data-ps="x">Cancel</button>' +
                    '</div>' +
                '</div>';
        }
        draw();
        document.body.appendChild(ov);
        ov.addEventListener('click', function (e) {
            if (e.target === ov) { ov.remove(); return }
            var pt = e.target.closest('[data-pt]');
            if (pt) { tab = pt.dataset.pt; draw(); return }
            var ori = e.target.closest('[data-ori]');
            if (ori) { st.ori = ori.dataset.ori; draw(); return }
            var ps = e.target.closest('[data-ps]');
            if (!ps) return;
            if (ps.dataset.ps === 'x') { ov.remove(); return }
            if (ps.dataset.ps === 'ok') {
                if ($('lysize')) { $('lysize').value = st.sz; $('lysize').dispatchEvent(new Event('change', { bubbles: true })) }
                if ($('lyori')) { $('lyori').value = st.ori; $('lyori').dispatchEvent(new Event('change', { bubbles: true })) }
                var avgM = (+st.left + +st.right + +st.top + +st.bottom) / 4;
                var mPreset = avgM <= 0.6 ? 'narrow' : (avgM <= 0.85 ? 'mod' : (avgM >= 1.3 ? 'wide' : 'normal'));
                if ($('lymar')) { $('lymar').value = mPreset; $('lymar').dispatchEvent(new Event('change', { bubbles: true })) }
                var dp = $('docpage');
                if (dp) {
                    dp.style.paddingTop = Math.round(st.top * 96) + 'px';
                    dp.style.paddingBottom = Math.round(st.bottom * 96) + 'px';
                    dp.style.paddingLeft = Math.round(st.left * 96) + 'px';
                    dp.style.paddingRight = Math.round(st.right * 96) + 'px';
                }
                ov.remove();
                if (onApplied) onApplied();
            }
        });
        ov.addEventListener('change', function (e) {
            var k = e.target && e.target.dataset && e.target.dataset.k;
            if (!k) return;
            st[k] = e.target.type === 'checkbox' ? e.target.checked : e.target.value;
            if (k === 'sz') draw();
        });
    }

    window.__mdRenderPrint = function (pane, main, ctx) {
        pane.style.maxWidth = '1320px';
        var openDD = null, prIdx = 0;

        function closeAllDD() {
            openDD = null;
            pane.querySelectorAll('.wp-ddpop').forEach(function (p) { p.remove() });
            pane.querySelectorAll('.wp-ddbtn').forEach(function (b) { b.classList.remove('open') });
        }
        function curSzObj() { var v = ($('lysize') && $('lysize').value) || 'letter'; return SIZES.find(function (x) { return x[0] === v }) || SIZES[0] }
        function curOri() { return ($('lyori') && $('lyori').value) || 'p' }
        function curMarObj() { var v = ($('lymar') && $('lymar').value) || 'normal'; return MARGINS.find(function (x) { return x[0] === v }) || MARGINS[0] }
        function curNupObj() { return NUPS.find(function (x) { return x[0] === PR.nup }) || NUPS[0] }

        function rangeMeta() {
            if (PR.range === 'sel') return [PI.selPg, 'Print Selection', 'Just what you selected'];
            if (PR.range === 'cur') return [PI.curPg, 'Print Current Page', 'Just this page'];
            if (PR.range === 'custom') return [PI.cusPg, 'Custom Print', PR.customPages ? 'Pages: ' + PR.customPages : 'Specific pages or ranges'];
            return [PI.allPg, 'Print All Pages', 'The whole thing'];
        }
        function printerMeta() {
            if (PR.printer === 'pdf') return [PI.printerOk, 'Save as PDF', 'Ready \u2022 Export portable PDF'];
            if (PR.printer === 'file') return [PI.printerOk, 'Print to File (.html)', 'Ready \u2022 Standalone printable HTML'];
            return [PI.printerOk, 'System Default Printer', 'Ready'];
        }

        function ddBtnHtml(id, ic, title, sub) {
            return '<div class="wp-ddwrap" data-dd="' + id + '">' +
                '<button type="button" class="wp-ddbtn" data-ddbtn="' + id + '">' +
                    '<span class="wp-ic">' + ic + '</span>' +
                    '<span class="wp-tx"><b>' + title + '</b>' + (sub ? '<small>' + sub + '</small>' : '') + '</span>' +
                    '<span class="wp-ar">\u25be</span>' +
                '</button>' +
            '</div>';
        }

        function renderAll() {
            var pm = printerMeta(), rm = rangeMeta(), sz = curSzObj(), ori = curOri(), mar = curMarObj(), nup = curNupObj();
            pane.innerHTML =
                '<div class="fbs-hdr"><h1 class="fbs-h1">Print</h1></div>' +
                '<div class="wp-grid">' +
                    '<div class="wp-left">' +
                        '<div class="wp-top">' +
                            '<button type="button" class="wp-printbtn" id="wp-go">' + PI.printer + '<span>Print</span></button>' +
                            '<label class="wp-copies"><span>Copies:</span><input type="number" id="wp-cop" min="1" max="99" value="' + PR.copies + '"></label>' +
                        '</div>' +
                        '<div class="wp-sec">Printer</div>' +
                        ddBtnHtml('printer', pm[0], pm[1], pm[2]) +
                        '<div class="wp-sec">Settings</div>' +
                        ddBtnHtml('range', rm[0], rm[1], rm[2]) +
                        '<div class="wp-pgin"><label for="wp-pages">Pages:</label><input type="text" id="wp-pages" placeholder="e.g. 1-3, 5" value="' + (PR.customPages || '') + '"></div>' +
                        ddBtnHtml('sides', PR.sides === 'two' ? PI.twoSide : PI.oneSide, PR.sides === 'two' ? 'Manually Print on Both Sides' : 'Print One Sided', PR.sides === 'two' ? 'Reload paper for second side' : 'Only print on one side of the page') +
                        ddBtnHtml('collate', PR.collate === 'uncollated' ? PI.uncollated : PI.collated, PR.collate === 'uncollated' ? 'Uncollated' : 'Collated', PR.collate === 'uncollated' ? '1,1,1   2,2,2   3,3,3' : '1,2,3   1,2,3   1,2,3') +
                        ddBtnHtml('ori', ori === 'l' ? PI.landscape : PI.portrait, ori === 'l' ? 'Landscape Orientation' : 'Portrait Orientation', '') +
                        ddBtnHtml('size', PI.paper, sz[1], sz[2]) +
                        ddBtnHtml('margins', mar[3], mar[1] + ' Margins', mar[2]) +
                        ddBtnHtml('nup', PI.nup(nup[2], nup[3]), nup[1], '') +
                        '<button type="button" class="wp-pslink" id="wp-psbtn">Page Setup</button>' +
                    '</div>' +
                    '<div class="wp-right">' +
                        '<div class="wp-stage"><div id="wp-sheet" class="wp-sheet"></div></div>' +
                        '<div class="wp-pbar">' +
                            '<div class="wp-pnav">' +
                                '<button type="button" id="wp-prev">\u2039</button>' +
                                '<span id="wp-pgi">1 of 1</span>' +
                                '<button type="button" id="wp-next">\u203a</button>' +
                            '</div>' +
                            '<div class="wp-pzoom">' +
                                '<input type="range" id="wp-zrng" min="40" max="150" value="' + (PR.zoom || 100) + '">' +
                                '<span id="wp-zpct">' + (PR.zoom ? PR.zoom + '%' : 'Fit') + '</span>' +
                                '<button type="button" class="fbs-btn" style="height:26px;padding:0 9px;font-size:11.5px" id="wp-zfit">Fit Page</button>' +
                            '</div>' +
                        '</div>' +
                    '</div>' +
                '</div>';
            main.innerHTML = ''; main.appendChild(pane);
            bindEvents();
            paintPreview();
        }

        function paintPreview() {
            var sh = pane.querySelector('#wp-sheet'), pgi = pane.querySelector('#wp-pgi'), dp = $('docpage');
            if (!sh || !dp) return;
            var g = (window.__mdHooks && window.__mdHooks.lyGet) ? window.__mdHooks.lyGet() : { w: 8.5, h: 11, m: 1 };
            var pw = Math.round(g.w * 96), ph = Math.round(g.h * 96), gap = parseFloat(dp.style.getPropertyValue('--pgap')) || 40;
            var pp = ph + gap;
            var totalH = Math.max(ph, dp.scrollHeight || ph);
            var np = Math.max(1, Math.round((totalH + gap) / pp));
            var nup = curNupObj(), perSheet = nup[0], cols = nup[2], rows = nup[3];
            var nSheets = Math.max(1, Math.ceil(np / perSheet));
            if (prIdx >= nSheets) prIdx = nSheets - 1;
            if (prIdx < 0) prIdx = 0;

            var stage = pane.querySelector('.wp-stage');
            var maxW = Math.max(280, (stage ? stage.clientWidth : 520) - 24);
            var maxH = 540;
            var fitScale = Math.min(maxW / pw, maxH / ph);
            var scF = PR.zoom ? (fitScale * (PR.zoom / 100)) : fitScale;
            var shW = Math.round(pw * scF), shH = Math.round(ph * scF);
            sh.style.width = shW + 'px';
            sh.style.height = shH + 'px';
            sh.innerHTML = '';

            if (perSheet === 1) {
                var cl = dp.cloneNode(true);
                cl.removeAttribute('id'); cl.removeAttribute('contenteditable'); cl.hidden = false;
                cl.className = 'wp-sheet-in';
                cl.style.width = pw + 'px'; cl.style.minHeight = (np * pp) + 'px';
                cl.style.padding = Math.round(g.m * 96) + 'px'; cl.style.zoom = '';
                cl.style.boxShadow = 'none'; cl.style.backgroundImage = 'none';
                cl.style.top = (-prIdx * pp * scF) + 'px';
                cl.style.transform = 'scale(' + scF.toFixed(4) + ')';
                sh.appendChild(cl);
            } else {
                var grid = document.createElement('div');
                grid.className = 'wp-sheet-grid';
                grid.style.gridTemplateColumns = 'repeat(' + cols + ', 1fr)';
                grid.style.gridTemplateRows = 'repeat(' + rows + ', 1fr)';
                var cellW = (shW - 16 - (cols - 1) * 6) / cols;
                var cellH = (shH - 16 - (rows - 1) * 6) / rows;
                var cScale = Math.min(cellW / pw, cellH / ph);
                for (var i = 0; i < perSheet; i++) {
                    var pageNum = prIdx * perSheet + i;
                    var cell = document.createElement('div'); cell.className = 'wp-cell';
                    if (pageNum < np) {
                        var cl2 = dp.cloneNode(true);
                        cl2.removeAttribute('id'); cl2.removeAttribute('contenteditable'); cl2.hidden = false;
                        cl2.className = 'wp-sheet-in';
                        cl2.style.width = pw + 'px'; cl2.style.minHeight = (np * pp) + 'px';
                        cl2.style.padding = Math.round(g.m * 96) + 'px'; cl2.style.zoom = '';
                        cl2.style.boxShadow = 'none'; cl2.style.backgroundImage = 'none';
                        cl2.style.top = (-pageNum * pp * cScale) + 'px';
                        cl2.style.transform = 'scale(' + cScale.toFixed(4) + ')';
                        cell.appendChild(cl2);
                    }
                    grid.appendChild(cell);
                }
                sh.appendChild(grid);
            }
            if (pgi) pgi.textContent = (prIdx + 1) + ' of ' + nSheets;
            var pb = pane.querySelector('#wp-prev'), nb = pane.querySelector('#wp-next');
            if (pb) pb.disabled = prIdx <= 0;
            if (nb) nb.disabled = prIdx >= nSheets - 1;
        }

        function openDropdown(id, wrap) {
            var was = openDD === id;
            closeAllDD();
            if (was) return;
            openDD = id;
            var btn = wrap.querySelector('.wp-ddbtn');
            if (btn) btn.classList.add('open');
            var pop = document.createElement('div'); pop.className = 'wp-ddpop';
            var items = [];
            if (id === 'printer') {
                items = [
                    { k: 'sys', ic: PI.printerOk, t: 'System Default Printer', s: 'Ready', on: PR.printer === 'sys', fn: function () { PR.printer = 'sys'; renderAll() } },
                    { k: 'pdf', ic: PI.printerOk, t: 'Save as PDF', s: 'Ready \u2022 Export portable PDF', on: PR.printer === 'pdf', fn: function () { PR.printer = 'pdf'; renderAll() } },
                    { k: 'file', ic: PI.printerOk, t: 'Print to File (.html)', s: 'Ready \u2022 Standalone HTML', on: PR.printer === 'file', fn: function () { PR.printer = 'file'; renderAll() } }
                ];
            } else if (id === 'range') {
                var hasSel = !!(getSelection() && getSelection().toString().trim());
                items = [
                    { hdr: 'Document' },
                    { ic: PI.allPg, t: 'Print All Pages', s: 'The whole thing', on: PR.range === 'all', fn: function () { PR.range = 'all'; renderAll() } },
                    { ic: PI.selPg, t: 'Print Selection', s: 'Just what you selected', dis: !hasSel, on: PR.range === 'sel', fn: function () { PR.range = 'sel'; renderAll() } },
                    { ic: PI.curPg, t: 'Print Current Page', s: 'Just this page', on: PR.range === 'cur', fn: function () { PR.range = 'cur'; renderAll() } },
                    { ic: PI.cusPg, t: 'Custom Print', s: 'Type specific pages, sections or ranges', on: PR.range === 'custom', fn: function () { PR.range = 'custom'; renderAll(); var pi = pane.querySelector('#wp-pages'); if (pi) pi.focus() } },
                    '-',
                    { t: 'Print Markup', on: PR.markup, fn: function () { PR.markup = !PR.markup; renderAll() } },
                    { t: 'Only Print Odd Pages', on: PR.oddOnly, fn: function () { PR.oddOnly = !PR.oddOnly; if (PR.oddOnly) PR.evenOnly = false; renderAll() } },
                    { t: 'Only Print Even Pages', on: PR.evenOnly, fn: function () { PR.evenOnly = !PR.evenOnly; if (PR.evenOnly) PR.oddOnly = false; renderAll() } }
                ];
            } else if (id === 'sides') {
                items = [
                    { ic: PI.oneSide, t: 'Print One Sided', s: 'Only print on one side of the page', on: PR.sides === 'one', fn: function () { PR.sides = 'one'; renderAll() } },
                    { ic: PI.twoSide, t: 'Manually Print on Both Sides', s: 'Reload paper when prompted to print the second side', on: PR.sides === 'two', fn: function () { PR.sides = 'two'; renderAll() } }
                ];
            } else if (id === 'collate') {
                items = [
                    { ic: PI.collated, t: 'Collated', s: '1,2,3   1,2,3   1,2,3', on: PR.collate === 'collated', fn: function () { PR.collate = 'collated'; renderAll() } },
                    { ic: PI.uncollated, t: 'Uncollated', s: '1,1,1   2,2,2   3,3,3', on: PR.collate === 'uncollated', fn: function () { PR.collate = 'uncollated'; renderAll() } }
                ];
            } else if (id === 'ori') {
                var o0 = curOri();
                items = [
                    { ic: PI.portrait, t: 'Portrait Orientation', on: o0 === 'p', fn: function () { if ($('lyori')) { $('lyori').value = 'p'; $('lyori').dispatchEvent(new Event('change', { bubbles: true })) } renderAll() } },
                    { ic: PI.landscape, t: 'Landscape Orientation', on: o0 === 'l', fn: function () { if ($('lyori')) { $('lyori').value = 'l'; $('lyori').dispatchEvent(new Event('change', { bubbles: true })) } renderAll() } }
                ];
            } else if (id === 'size') {
                var s0 = curSzObj()[0];
                items = SIZES.map(function (x) {
                    return { ic: PI.paper, t: x[1], s: x[2], on: s0 === x[0], fn: function () { if ($('lysize')) { $('lysize').value = x[0]; $('lysize').dispatchEvent(new Event('change', { bubbles: true })) } renderAll() } };
                }).concat(['-', { t: 'More Paper Sizes\u2026', fn: function () { openPageSetupModal('paper', renderAll) } }]);
            } else if (id === 'margins') {
                var m0 = curMarObj()[0];
                items = MARGINS.map(function (x) {
                    return { ic: x[3], t: x[1], s: x[2], on: m0 === x[0], fn: function () { if ($('lymar')) { $('lymar').value = x[0]; $('lymar').dispatchEvent(new Event('change', { bubbles: true })) } renderAll() } };
                }).concat(['-', { t: 'Custom Margins\u2026', fn: function () { openPageSetupModal('margins', renderAll) } }]);
            } else if (id === 'nup') {
                items = NUPS.map(function (x) {
                    return { ic: PI.nup(x[2], x[3]), t: x[1], on: PR.nup === x[0], fn: function () { PR.nup = x[0]; prIdx = 0; renderAll() } };
                });
            }

            items.forEach(function (it) {
                if (it === '-') { var sp = document.createElement('div'); sp.className = 'wp-ddsep'; pop.appendChild(sp); return }
                if (it.hdr) { var hd = document.createElement('div'); hd.className = 'wp-ddh'; hd.textContent = it.hdr; pop.appendChild(hd); return }
                var b = document.createElement('button'); b.type = 'button';
                b.className = 'wp-ddopt' + (it.on ? ' on' : '') + (it.dis ? ' dis' : '');
                b.innerHTML = (it.ic ? '<span class="wp-ic">' + it.ic + '</span>' : '') +
                    '<span><b>' + it.t + '</b>' + (it.s ? '<small>' + it.s + '</small>' : '') + '</span>' +
                    (it.on ? '<span class="wp-ck">\u2713</span>' : '');
                b.onclick = function (ev) { ev.stopPropagation(); closeAllDD(); if (it.fn) it.fn() };
                pop.appendChild(b);
            });
            wrap.appendChild(pop);
        }

        function bindEvents() {
            pane.querySelectorAll('[data-ddbtn]').forEach(function (b) {
                b.onclick = function (ev) { ev.stopPropagation(); openDropdown(b.dataset.ddbtn, b.closest('.wp-ddwrap')) };
            });
            var cop = pane.querySelector('#wp-cop');
            if (cop) cop.onchange = function () { PR.copies = Math.max(1, Math.min(99, parseInt(cop.value, 10) || 1)) };
            var pgIn = pane.querySelector('#wp-pages');
            if (pgIn) pgIn.oninput = function () { PR.customPages = pgIn.value; if (pgIn.value.trim()) PR.range = 'custom' };
            var psBtn = pane.querySelector('#wp-psbtn');
            if (psBtn) psBtn.onclick = function () { closeAllDD(); openPageSetupModal('margins', renderAll) };
            var goBtn = pane.querySelector('#wp-go');
            if (goBtn) goBtn.onclick = function () {
                closeAllDD();
                if (PR.printer === 'pdf') { if (ctx && ctx.exportPdf) ctx.exportPdf(); }
                else if (PR.printer === 'file') { if (ctx && ctx.exportHtml) ctx.exportHtml(); }
                else { if (ctx && ctx.doPrint) ctx.doPrint(); }
            };
            var pb = pane.querySelector('#wp-prev'), nb = pane.querySelector('#wp-next');
            if (pb) pb.onclick = function () { prIdx--; paintPreview() };
            if (nb) nb.onclick = function () { prIdx++; paintPreview() };
            var zRng = pane.querySelector('#wp-zrng'), zPct = pane.querySelector('#wp-zpct'), zFit = pane.querySelector('#wp-zfit');
            if (zRng) zRng.oninput = function () { PR.zoom = parseInt(zRng.value, 10) || 100; if (zPct) zPct.textContent = PR.zoom + '%'; paintPreview() };
            if (zFit) zFit.onclick = function () { PR.zoom = 0; if (zRng) zRng.value = '100'; if (zPct) zPct.textContent = 'Fit'; paintPreview() };
            pane.onclick = function (e) { if (openDD && !e.target.closest('.wp-ddwrap')) closeAllDD() };
        }

        renderAll();
    };
})();
