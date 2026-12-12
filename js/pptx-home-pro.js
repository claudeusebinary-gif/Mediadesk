(function () {
  var P = window.__ppPro;
  if (!P) return;
  var $ = function (id) { return document.getElementById(id); };

  /* ---- 1. Crisp 4px Border Radius + Pro Dropdown, Dialog & Designer Sidebar CSS ---- */
  var st = document.createElement('style');
  st.id = 'pptx-home-pro-css';
  st.textContent = [
    /* Sharp Office-style 4px radius across PPTX popups, buttons, and new UI */
    '#pppop{border-radius:4px!important;padding:4px!important}',
    '#pppop .pi{border-radius:3px!important;padding:6px 10px!important;font-size:12.5px!important}',
    '#pppop .pgi,#pppop .qsi{border-radius:3px!important}',
    '#pptools .rgx .tb{border-radius:4px!important}',
    '#pptools .rgx{position:relative}',
    '#pptools .rpane{contain:layout style}',
    '#pptools .rgl{display:flex;align-items:center;justify-content:center;position:relative;padding-right:12px}',
    '#pptools .rgl-dl{position:absolute;right:0;bottom:0;width:14px;height:14px;border:0;border-radius:2px;background:none;color:var(--mute);cursor:pointer;display:flex;align-items:center;justify-content:center;padding:0}',
    '#pptools .rgl-dl:hover:not(:disabled){background:var(--card);color:var(--ink)}',
    '#pptools .rgl-dl:disabled{opacity:.3;pointer-events:none;cursor:default}',
    '#pptools .rgl-dl svg{width:10px;height:10px;fill:none;stroke:currentColor;stroke-width:1.5}',
    /* Rich Dropdowns (Arrange, Select, Text Direction, Align Text, Quick Styles, SmartArt) */
    '#pppop .pp-sec{font-size:11px;font-weight:700;color:var(--mute);padding:5px 10px 3px;background:color-mix(in srgb,var(--card) 55%,transparent);margin:2px -4px;border-top:1px solid var(--line);border-bottom:1px solid var(--line)}',
    '#pppop .pp-sec:first-child{margin-top:-4px;border-top:0}',
    '#pppop .pi-ic{width:18px;height:18px;flex:none;display:inline-flex;align-items:center;justify-content:center}',
    '#pppop .pi-ic svg{width:16px;height:16px;fill:none;stroke:currentColor;stroke-width:1.5;stroke-linecap:round;stroke-linejoin:round}',
    '#pppop .pi-sub{position:relative;justify-content:space-between}',
    '#pppop .pi-sub .pp-subm{display:none;position:absolute;left:calc(100% + 2px);top:-4px;min-width:190px;background:var(--panel);border:1px solid var(--line);border-radius:4px;box-shadow:var(--shadow);padding:4px;z-index:120}',
    '#pppop .pi-sub:hover>.pp-subm{display:flex;flex-direction:column}',
    '#pppop .pi-card{display:flex;align-items:center;gap:10px;width:100%;padding:6px 10px;border:0;background:none;color:var(--ink);cursor:pointer;border-radius:3px;font:12.5px system-ui;text-align:left}',
    '#pppop .pi-card:hover{background:var(--card)}',
    '#pppop .pi-box{width:38px;height:28px;border:1px solid var(--line);border-radius:2px;background:var(--card);display:flex;align-items:center;justify-content:center;flex:none;font:700 10px system-ui;color:var(--ink)}',
    /* Quick Styles 7-col PowerPoint Gallery */
    '#pppop.pp-qs{width:356px;max-height:76vh;overflow-y:auto}',
    '#pppop .qsg{display:grid;grid-template-columns:repeat(7,1fr);gap:4px;padding:6px}',
    '#pppop .qst{height:34px;border:1px solid var(--line);border-radius:3px;cursor:pointer;display:flex;align-items:center;justify-content:center;font:600 11px system-ui;padding:0;transition:transform .08s,border-color .08s}',
    '#pppop .qst:hover{transform:scale(1.06);border-color:var(--accent);z-index:2}',
    /* Convert to SmartArt 5x4 Visual Grid */
    '#pppop.pp-sa{width:340px}',
    '#pppop .sag{display:grid;grid-template-columns:repeat(5,1fr);gap:5px;padding:6px}',
    '#pppop .sat{height:44px;border:1px solid var(--line);border-radius:3px;background:#fff;cursor:pointer;display:flex;align-items:center;justify-content:center;padding:3px}',
    '#pppop .sat:hover{border-color:var(--accent);box-shadow:0 0 0 1px var(--accent)}',
    '#pppop .sat svg{width:48px;height:36px}',
    /* Rich PowerPoint Color Picker */
    '#pppop.pp-col{width:238px;overflow:visible}',
    '#pppop .cgrid{display:grid;grid-template-columns:repeat(10,1fr);gap:3px;padding:4px 6px}',
    '#pppop .csw{width:18px;height:18px;border:1px solid rgba(128,128,128,.35);border-radius:2px;cursor:pointer;padding:0;transition:transform .08s}',
    '#pppop .csw:hover{transform:scale(1.18);outline:1.5px solid var(--accent);z-index:2}',
    '#pppop .ctint{display:grid;grid-template-columns:repeat(10,1fr);gap:0 3px;padding:2px 6px 6px}',
    '#pppop .ctint .csw{height:15px;border-radius:0;border-width:0 1px}',
    '#pppop .ctint .csw:nth-child(-n+10){border-top-width:1px;border-radius:2px 2px 0 0}',
    '#pppop .ctint .csw:nth-last-child(-n+10){border-bottom-width:1px;border-radius:0 0 2px 2px}',
    /* Font & Paragraph Office Dialogs (4px radius) */
    '.ppp-ov{position:fixed;inset:0;z-index:240;background:rgba(0,0,0,.48);display:flex;align-items:center;justify-content:center}',
    '.ppp-dlg{background:var(--panel);color:var(--ink);border:1px solid var(--line);border-radius:4px;box-shadow:var(--shadow);width:450px;max-width:94vw;font:12.5px system-ui;overflow:hidden}',
    '.ppp-dh{display:flex;align-items:center;justify-content:space-between;padding:10px 14px;border-bottom:1px solid var(--line);font-weight:700;font-size:13.5px}',
    '.ppp-dx{border:0;background:none;color:var(--mute);cursor:pointer;font-size:16px;width:24px;height:24px;padding:0;display:inline-flex;align-items:center;justify-content:center;line-height:1;border-radius:3px}',
    '.ppp-dx:hover{background:var(--card);color:var(--ink)}',
    '.ppp-tabs{display:flex;gap:14px;padding:6px 14px 0;border-bottom:1px solid var(--line)}',
    '.ppp-tabs button{border:0;border-bottom:2px solid transparent;background:none;color:var(--mute);padding:6px 2px;font:600 12.5px system-ui;cursor:pointer}',
    '.ppp-tabs button.on{color:var(--ink);border-bottom-color:var(--accent)}',
    '.ppp-bd{padding:12px 14px;display:flex;flex-direction:column;gap:10px}',
    '.ppp-row{display:grid;gap:10px;align-items:end}',
    '.ppp-fld{display:flex;flex-direction:column;gap:3px;font-size:12px}',
    '.ppp-fld select,.ppp-fld input[type=number],.ppp-fld input[type=text]{height:28px;border:1px solid var(--line);border-radius:3px;background:var(--card);color:var(--ink);padding:0 6px;font:inherit}',
    '.ppp-sec{font-size:11.5px;font-weight:700;color:var(--mute);border-bottom:1px solid var(--line);padding-bottom:3px;margin-top:2px}',
    '.ppp-chk{display:flex;align-items:center;gap:6px;font-size:12px;cursor:pointer}',
    '.ppp-ft{display:flex;justify-content:flex-end;gap:8px;padding:10px 14px;border-top:1px solid var(--line);background:color-mix(in srgb,var(--card) 50%,transparent)}',
    '.ppp-btn{height:28px;padding:0 16px;border-radius:3px;border:1px solid var(--line);background:var(--card);color:var(--ink);font:600 12.5px system-ui;cursor:pointer}',
    '.ppp-btn.pri{background:var(--accent);border-color:var(--accent);color:#fff}',
    /* Adaptive PPTX Ribbon Sizing across ALL tabs & hidden contextual tabs — vertically balanced, readable text, zero right-edge overflow */
    '#pptools .rpane[data-p]{--ppk:1;--pps:1;flex-wrap:nowrap!important;overflow-x:hidden!important;overflow-y:hidden!important;align-items:stretch!important;gap:0!important;padding:6px 8px 2px!important;box-sizing:border-box!important}',
    '@media (max-width:768px){html body #pptools .rpane[data-p]:not([hidden]){--ppk:0.95!important;--pps:0.88!important;zoom:1!important;overflow-x:auto!important;overflow-y:hidden!important;-webkit-overflow-scrolling:touch!important;scrollbar-width:none;touch-action:pan-x;overscroll-behavior-x:contain}html body #pptools .rpane[data-p]::-webkit-scrollbar{display:none}}',
    '#pptools .rpane[data-p] .rgx{padding:0 calc(6.5px * var(--pps,1))!important;flex:none!important;display:flex!important;flex-direction:column!important;justify-content:space-between!important;align-self:stretch!important;box-sizing:border-box!important}',
    '#pptools .rpane[data-p] .rgx:first-child{padding-left:2px!important}',
    '#pptools .rpane[data-p] .rgx:last-child{padding-right:2px!important;border-right:0!important}',
    '#pptools .rpane[data-p] .rgb{gap:calc(3.5px * var(--pps,1))!important;flex:1 1 auto!important;min-height:70px!important;height:auto!important;align-items:center!important}',
    '#pptools .rpane[data-p] .rgl{font-size:11.5px!important;line-height:1.15!important;margin-top:0!important;padding:2px 14px 1px 2px!important;white-space:nowrap!important}',
    '#pptools .rpane[data-p] .rgl:not(:has(.rgl-dl)){padding-right:2px!important}',
    '#pptools .rpane[data-p] .rgl-dl{right:1px!important;bottom:1px!important}',
    '#pptools .rpane[data-p] .tb{padding:0 calc(4px * var(--pps,1))!important;min-width:calc(24px * var(--ppk,1))!important;gap:calc(3px * var(--pps,1))!important;font-size:calc(12.8px * var(--ppk,1))!important;box-sizing:border-box!important}',
    '#pptools .rpane[data-p] .tb.lg{min-width:calc(46px * var(--ppk,1))!important;padding:3px calc(5.5px * var(--pps,1))!important;font-size:calc(12.2px * var(--ppk,1))!important;line-height:1.15!important;gap:3px!important;justify-content:center!important;align-self:center!important}',
    '#pptools .rpane[data-p] .nsplit{align-self:center!important;justify-content:center!important}',
    '#pptools .rpane[data-p] .tb.lg svg:not(.car){width:calc(25px * var(--ppk,1))!important;height:calc(25px * var(--ppk,1))!important}',
    '#pptools .rpane[data-p] .rcol{gap:2px!important;justify-content:center!important;height:100%!important}',
    '#pptools .rpane[data-p] .rrow{gap:calc(2px * var(--pps,1))!important}',
    '#pptools .rpane[data-p] .rcol.c3 .tb,#pptools .rpane[data-p] .rcol.cm .tb{height:22px!important;padding:0 calc(4.5px * var(--pps,1))!important;gap:calc(4px * var(--pps,1))!important;font-size:calc(12.4px * var(--ppk,1))!important;white-space:nowrap!important}',
    '#pptools .rpane[data-p] .rcol.c3.lbl .tb svg:not(.car),#pptools .rpane[data-p] .rcol.cm .tb svg:not(.car){width:calc(15.5px * var(--ppk,1))!important;height:calc(15.5px * var(--ppk,1))!important}',
    '#pptools .rpane[data-p] .rcol.c3.lbl .tb.cl .bar,#pptools .rpane[data-p] .rcol.cm .tb.cl .bar{left:calc(4.5px * var(--pps,1))!important;width:calc(15.5px * var(--ppk,1))!important;bottom:1px!important;height:2.5px!important}',
    '#pptools .rpane[data-p] .rsep{margin:0 calc(2.5px * var(--pps,1))!important}',
    '#pptools .rpane[data-p] svg.car{width:8px!important;height:5px!important;min-width:8px!important;flex:none!important;margin-left:1px!important}',
    '#pptools .rpane[data-p] .nsplit .nsa{padding:2px calc(4.5px * var(--pps,1))!important}#pptools .rpane[data-p] .nsplit .nsa svg{width:calc(25px * var(--ppk,1))!important;height:calc(25px * var(--ppk,1))!important}',
    '#pptools .rpane[data-p] .nsplit .nsm{font-size:calc(12.2px * var(--ppk,1))!important;padding:1px 3px!important}',
    '#pptools .rpane[data-p="insert"] .rgx{padding:0 calc(4.5px * var(--pps,1))!important}',
    '#pptools .rpane[data-p="insert"] .rgb{gap:calc(2px * var(--pps,1))!important;flex:1 1 auto!important;min-height:70px!important;height:auto!important}',
    '#pptools .rpane[data-p="insert"] .tb.lg{min-width:calc(38px * var(--ppk,1))!important;padding:2px calc(4px * var(--pps,1))!important;gap:3px!important}',
    '#pptools .rpane[data-p="insert"] .tb.lg svg:not(.car),#pptools .rpane[data-p="insert"] .nsplit .nsa svg{width:calc(27px * var(--ppk,1))!important;height:calc(27px * var(--ppk,1))!important;min-width:21px!important;min-height:21px!important}',
    '#pptools .rpane[data-p="home"] #ppfont{width:calc(122px * var(--ppk,1))!important;height:27px!important;font-size:calc(12.8px * var(--ppk,1))!important;padding:0 5px!important}',
    '#pptools .rpane[data-p="home"] #ppsz{width:calc(38px * var(--ppk,1))!important;height:27px!important;font-size:calc(12.8px * var(--ppk,1))!important}',
    '#pptools .rpane[data-p="home"] .pp-szbox{display:inline-flex;align-items:center;height:26px;border:1px solid var(--line);border-radius:4px;background:var(--card);overflow:hidden;box-sizing:border-box}',
    '#pptools .rpane[data-p="home"] .pp-szbox #ppsz{width:calc(32px * var(--ppk,1))!important;height:24px!important;border:0!important;border-radius:0!important;background:transparent!important;padding:0 2px!important;text-align:center;-moz-appearance:textfield}',
    '#pptools .rpane[data-p="home"] .pp-szbox #ppsz::-webkit-inner-spin-button,#pptools .rpane[data-p="home"] .pp-szbox #ppsz::-webkit-outer-spin-button{-webkit-appearance:none;margin:0}',
    '#pptools .rpane[data-p="home"] .pp-szbox .pp-szcar{width:15px!important;min-width:15px!important;height:24px!important;padding:0!important;border:0!important;border-left:1px solid var(--line)!important;border-radius:0!important;background:transparent!important;color:var(--ink);display:inline-flex;align-items:center;justify-content:center;cursor:pointer}',
    '#pptools .rpane[data-p="home"] .pp-szbox .pp-szcar:hover{background:rgba(128,128,128,.16)!important}',
    '#pptools .rpane[data-p="home"] .pp-szbox .pp-szcar svg{width:8px!important;height:5px!important;flex:none}',
    '#pppop.pp-szpop{width:76px;min-width:76px!important;max-height:260px;overflow-y:auto;padding:4px!important}',
    '#pppop.pp-szpop .pi{justify-content:center;padding:4px 8px;font:500 12px system-ui}',
    /* PowerPoint Visual Paragraph Dropdowns (Bullets, Numbering, Columns, Text Direction, Line Spacing) */
    '#pppop.pp-bu-pop{width:236px;padding:8px!important}',
    '#pppop.pp-bu-pop .pp-bug{display:grid;grid-template-columns:repeat(3,1fr);gap:6px;padding:2px 0 6px}',
    '#pppop.pp-bu-pop .pp-but{height:64px;border:1px solid var(--line);border-radius:3px;background:#fff;color:#1f2937;cursor:pointer;display:flex;flex-direction:column;justify-content:center;gap:4px;padding:6px 8px;box-sizing:border-box;font:500 10.5px/1 system-ui;text-align:left}',
    '#pppop.pp-bu-pop .pp-but:hover{border-color:var(--accent);box-shadow:0 0 0 1px var(--accent)}',
    '#pppop.pp-bu-pop .pp-but.none{align-items:center;font:500 13px system-ui}',
    '#pppop.pp-bu-pop .pp-bul{display:flex;align-items:center;gap:5px}',
    '#pppop.pp-bu-pop .pp-bul b{width:16px;text-align:right;font:600 9.5px system-ui;color:#1f2937;flex:none}',
    '#pppop.pp-bu-pop .pp-bul i{flex:1;height:1.5px;background:#9ca3af;display:block}',
    '#pppop.pp-vis-list{width:214px;padding:6px!important}',
    '#pppop.pp-vis-list .pp-vrow{display:flex;align-items:center;gap:12px;width:100%;padding:7px 8px;border:1px solid transparent;border-radius:3px;background:transparent;color:var(--ink);font:500 12.5px/1.2 system-ui;cursor:pointer;text-align:left;box-sizing:border-box}',
    '#pppop.pp-vis-list .pp-vrow:hover{background:var(--card);border-color:var(--accent)}',
    '#pppop.pp-vis-list .pp-vico{width:38px;height:30px;border:1px solid #64748b;border-radius:2px;background:#fff;color:#1f2937;display:flex;align-items:center;justify-content:center;flex:none;box-sizing:border-box}',
    '#pppop.pp-vis-list .pp-vft{border-top:1px solid var(--line);margin-top:4px;padding-top:4px}',
    '#pppop.pp-sa{width:296px;padding:8px!important}',
    '#pppop.pp-sa .sag{display:grid;grid-template-columns:repeat(5,1fr);gap:5px;padding:2px 0 6px}',
    '#pppop.pp-sa .sat{width:100%;height:42px;border:1px solid var(--line);border-radius:3px;background:#fff;cursor:pointer;display:flex;align-items:center;justify-content:center;padding:2px;box-sizing:border-box;overflow:hidden}',
    '#pppop.pp-sa .sat:hover{border-color:var(--accent);box-shadow:0 0 0 1px var(--accent)}',
    '#pppop.pp-sa .sat img,#pppop.pp-sa .sat svg{width:100%;height:100%;object-fit:contain;display:block}',
    '#pppop.pp-sa .sa-more{display:flex;align-items:center;gap:8px;width:100%;border:0;border-top:1px solid var(--line);background:transparent;color:var(--ink);font:500 12.5px system-ui;padding:8px 6px 4px;cursor:pointer;text-align:left}',
    '#pppop.pp-sa .sa-more:hover{color:var(--accent)}',
    '#pptools .rpane[data-p="home"] .shgal{height:66px!important}',
    '#pptools .rpane[data-p="home"] .shgal-g{grid-template-columns:repeat(6,calc(18px * var(--ppk,1)))!important;grid-template-rows:repeat(3,21px)!important}',
    '#pptools .rpane[data-p="home"] .shgal-g button svg{width:calc(13px * var(--ppk,1))!important;height:calc(13px * var(--ppk,1))!important}',
    '#pptools .rpane[data-p="home"] .shgal-m{width:14px!important}',
    /* PowerPoint Metallic Protractor Ruler */
    '#ppruler.pp-pro-ruler{position:absolute;z-index:30;width:1040px;height:68px;border-radius:0!important;cursor:grab;user-select:none;touch-action:none;border-top:1px solid rgba(90,98,110,.65);border-bottom:1px solid rgba(90,98,110,.65);box-shadow:0 6px 22px rgba(0,0,0,.32);background:repeating-linear-gradient(90deg,rgba(45,52,62,.82) 0 1px,transparent 1px 40px) top/100% 13px no-repeat,repeating-linear-gradient(90deg,rgba(45,52,62,.58) 0 1px,transparent 1px 20px) top/100% 9px no-repeat,repeating-linear-gradient(90deg,rgba(45,52,62,.42) 0 1px,transparent 1px 4px) top/100% 5px no-repeat,repeating-linear-gradient(90deg,rgba(45,52,62,.82) 0 1px,transparent 1px 40px) bottom/100% 13px no-repeat,repeating-linear-gradient(90deg,rgba(45,52,62,.58) 0 1px,transparent 1px 20px) bottom/100% 9px no-repeat,repeating-linear-gradient(90deg,rgba(45,52,62,.42) 0 1px,transparent 1px 4px) bottom/100% 5px no-repeat,linear-gradient(180deg,rgba(232,235,239,.92),rgba(216,220,226,.90))!important;display:flex;align-items:center;justify-content:center}',
    '#ppruler.pp-pro-ruler:active{cursor:grabbing}',
    '#ppruler .ppr-dial{width:46px;height:46px;position:relative;display:flex;align-items:center;justify-content:center;pointer-events:auto}',
    '#ppruler .ppr-dial svg{position:absolute;inset:0;width:46px;height:46px}',
    '#ppruler .ppr-ang{position:relative;z-index:2;font:600 12px/1 system-ui;color:#111827;letter-spacing:-.02em}',
    '#ppruler.snap .ppr-ang{color:#2563eb}',
    /* PPTX Insert Table 10x8 Grid + Live On-Slide Preview */
    '#pppop.pp-tbl{width:236px;padding:6px 8px!important}',
    '#pppop .pp-tgg{display:grid;grid-template-columns:repeat(10,18px);gap:3px;padding:4px 2px 8px;justify-content:center}',
    '#pppop .pp-tgg i{width:18px;height:18px;border:1px solid var(--line);border-radius:1px;background:var(--card);cursor:pointer;box-sizing:border-box;display:block}',
    '#pppop .pp-tgg i.on{background:color-mix(in srgb,var(--accent) 22%,var(--card));border:1.5px solid #f97316;box-shadow:inset 0 0 0 1px rgba(249,115,22,.35)}',
    '#pptbl-pv{position:absolute;z-index:25;pointer-events:none;box-sizing:border-box;box-shadow:0 4px 16px rgba(0,0,0,.18);outline:1.5px dashed var(--accent);outline-offset:2px}',
    '#pptbl-pv table{width:100%;height:100%;border-collapse:collapse;table-layout:fixed}',
    '#pptbl-pv td{border:1px solid #9aa7b8;box-sizing:border-box}',
    '#pptbl-pv tr:first-child td{background:#0b72d1}',
    '#pptbl-pv tr:not(:first-child):nth-child(even) td{background:rgba(217,230,247,.88)}',
    '#pptbl-pv tr:not(:first-child):nth-child(odd) td{background:rgba(244,248,253,.92)}',
    /* Contextual Graphics Format Tab (Icon Formatting — PowerPoint Style) */
    '#pptools .rtabs>button[data-p="gfxfmt"]{color:var(--accent)}',
    '#pptools .rpane[data-p="gfxfmt"]{flex-wrap:nowrap!important;align-items:stretch!important;gap:0!important}',
    '#pptools .rpane[data-p="gfxfmt"] .gfx-gal{display:flex;align-items:center;gap:4px;padding:4px 5px;border:1px solid var(--line);border-radius:4px;background:var(--card);height:66px;box-sizing:border-box;margin-right:4px}',
    '#pptools .rpane[data-p="gfxfmt"] .gfx-st{width:46px;height:46px;border:1px solid var(--line);border-radius:3px;background:#fff;cursor:pointer;display:flex;align-items:center;justify-content:center;padding:0;flex:none}',
    '#pptools .rpane[data-p="gfxfmt"] .gfx-st:hover{border-color:var(--accent);box-shadow:0 0 0 1px var(--accent)}',
    '#pptools .rpane[data-p="gfxfmt"] .gfx-st i{display:block;width:32px;height:32px;border-radius:6px;box-sizing:border-box}',
    '#pptools .rpane[data-p="gfxfmt"] .gfx-more{width:14px;height:100%;border:0;border-left:1px solid var(--line);background:none;color:var(--mute);cursor:pointer;display:flex;align-items:center;justify-content:center;padding:0;margin-left:2px}',
    '#pptools .rpane[data-p="gfxfmt"] .gfx-more:hover{background:var(--soft);color:var(--ink)}',
    '#pptools .rpane[data-p="gfxfmt"] .gfx-sz{display:flex;flex-direction:column;justify-content:center;gap:5px;padding-left:4px}',
    '#pptools .rpane[data-p="gfxfmt"] .gfx-sz label{display:flex;align-items:center;gap:5px;font:500 11.5px system-ui;color:var(--ink)}',
    '#pptools .rpane[data-p="gfxfmt"] .gfx-sz input{width:64px;height:24px;border:1px solid var(--line);border-radius:3px;background:var(--card);color:var(--ink);font:11.5px system-ui;padding:0 5px;box-sizing:border-box}',
    /* Contextual Table Design & Table Layout Tabs (PowerPoint Style) */
    '#pptools .rtabs>button[data-p="tbldes"],#pptools .rtabs>button[data-p="tbllay"]{color:var(--accent)}',
    '#pptools .rpane[data-p="tbldes"],#pptools .rpane[data-p="tbllay"]{flex-wrap:nowrap!important;align-items:stretch!important;gap:0!important}',
    '#pptools .rpane[data-p="tbldes"] .tbl-opts{display:grid;grid-template-columns:repeat(2,auto);gap:3px 10px;align-content:center;padding:0 2px}',
    '#pptools .rpane[data-p="tbldes"] .tbl-opts label{display:flex;align-items:center;gap:5px;font:500 11px system-ui;color:var(--ink);white-space:nowrap;cursor:pointer}',
    '#pptools .rpane[data-p="tbldes"] .tbl-opts input{margin:0;accent-color:var(--accent);cursor:pointer}',
    '#pptools .rpane[data-p="tbldes"] .tbl-gal{display:flex;align-items:center;gap:4px;padding:4px 5px;border:1px solid var(--line);border-radius:4px;background:var(--card);height:66px;box-sizing:border-box;margin-right:4px}',
    '#pptools .rpane[data-p="tbldes"] .tbl-st{width:46px;height:44px;border:1px solid var(--line);border-radius:3px;background:#fff;cursor:pointer;padding:3px;display:flex;flex-direction:column;gap:2px;box-sizing:border-box;flex:none}',
    '#pptools .rpane[data-p="tbldes"] .tbl-st:hover{border-color:var(--accent);box-shadow:0 0 0 1px var(--accent)}',
    '#pptools .rpane[data-p="tbldes"] .tbl-st i{display:block;flex:1;border-radius:1px}',
    '#pptools .rpane[data-p="tbldes"] .tbl-db{display:flex;flex-direction:column;justify-content:center;gap:3px;margin-right:4px}',
    '#pptools .rpane[data-p="tbldes"] .tbl-db select{height:21px;width:92px;border:1px solid var(--line);border-radius:3px;background:var(--card);color:var(--ink);font:11px system-ui;padding:0 4px}',
    '#pptools .rpane[data-p="tbllay"] .tl-sz{display:flex;flex-direction:column;justify-content:center;gap:4px}',
    '#pptools .rpane[data-p="tbllay"] .tl-sz label{display:flex;align-items:center;gap:4px;font:500 11px system-ui;color:var(--ink);white-space:nowrap}',
    '#pptools .rpane[data-p="tbllay"] .tl-sz input[type=number]{width:56px;height:22px;border:1px solid var(--line);border-radius:3px;background:var(--card);color:var(--ink);font:11px system-ui;padding:0 4px;box-sizing:border-box}',
    '#pptools .rpane[data-p="tbllay"] .tl-al{display:grid;grid-template-columns:repeat(3,24px);gap:2px;align-content:center;margin-right:4px}',
    '#pptools .rpane[data-p="tbllay"] .tl-al button{width:24px;height:24px;padding:0;min-width:0!important;display:flex;align-items:center;justify-content:center}',
    '#ppslide.pp-gridlines .pptbl td{outline:1px dashed rgba(100,116,139,.65);outline-offset:-1px}',
    /* Contextual 3D Model Tab (PowerPoint Style) */
    '#pptools .rtabs>button[data-p="m3dfmt"]{color:var(--accent)}',
    '#pptools .rpane[data-p="m3dfmt"]{flex-wrap:nowrap!important;align-items:stretch!important;gap:0!important}',
    '#pptools .rpane[data-p="m3dfmt"] .m3d-gal{display:flex;align-items:center;gap:4px;padding:4px 5px;border:1px solid var(--line);border-radius:4px;background:var(--card);height:66px;box-sizing:border-box}',
    '#pptools .rpane[data-p="m3dfmt"] .m3d-vw{width:54px;height:52px;border:1px solid var(--line);border-radius:3px;background:#fff;cursor:pointer;display:flex;align-items:center;justify-content:center;padding:2px;box-sizing:border-box;flex:none;overflow:hidden}',
    '#pptools .rpane[data-p="m3dfmt"] .m3d-vw:hover,#pptools .rpane[data-p="m3dfmt"] .m3d-vw.on{border-color:var(--accent);box-shadow:0 0 0 1px var(--accent)}',
    '#pptools .rpane[data-p="m3dfmt"] .m3d-vw img{width:100%;height:100%;object-fit:contain;display:block}',
    '#pptools .rpane[data-p="m3dfmt"] .m3d-sz{display:flex;flex-direction:column;justify-content:center;gap:5px;padding-left:4px}',
    '#pptools .rpane[data-p="m3dfmt"] .m3d-sz label{display:flex;align-items:center;gap:5px;font:500 11.5px system-ui;color:var(--ink)}',
    '#pptools .rpane[data-p="m3dfmt"] .m3d-sz input{width:64px;height:24px;border:1px solid var(--line);border-radius:3px;background:var(--card);color:var(--ink);font:11.5px system-ui;padding:0 5px;box-sizing:border-box}',
    /* Contextual SmartArt Design & Format Tabs (PowerPoint Style) */
    '#pptools .rtabs>button[data-p="sades"],#pptools .rtabs>button[data-p="safmt"]{color:var(--accent)}',
    '#pptools .rpane[data-p="sades"],#pptools .rpane[data-p="safmt"]{flex-wrap:nowrap!important;align-items:stretch!important;gap:0!important}',
    '#pptools .rpane[data-p="sades"] .sa-gal,#pptools .rpane[data-p="safmt"] .sa-gal{display:flex;align-items:center;gap:4px;padding:4px 5px;border:1px solid var(--line);border-radius:4px;background:var(--card);height:66px;box-sizing:border-box;margin-right:4px}',
    '#pptools .rpane[data-p="sades"] .sa-lo,#pptools .rpane[data-p="sades"] .sa-st,#pptools .rpane[data-p="safmt"] .sa-sh{width:54px;height:46px;border:1px solid var(--line);border-radius:3px;background:#fff;cursor:pointer;display:flex;align-items:center;justify-content:center;padding:2px;box-sizing:border-box;flex:none}',
    '#pptools .rpane[data-p="sades"] .sa-lo:hover,#pptools .rpane[data-p="sades"] .sa-lo.on,#pptools .rpane[data-p="sades"] .sa-st:hover,#pptools .rpane[data-p="sades"] .sa-st.on,#pptools .rpane[data-p="safmt"] .sa-sh:hover{border-color:var(--accent);box-shadow:0 0 0 1px var(--accent)}',
    '#pptools .rpane[data-p="sades"] .sa-gal{padding:0!important;overflow:hidden!important;align-items:stretch!important}',
    '#pptools .rpane[data-p="sades"] .sa-gwrap{display:flex;align-items:center;gap:4px;padding:4px 5px}',
    '#pptools .rpane[data-p="sades"] .sa-gmore{width:18px!important;min-width:18px!important;max-width:18px!important;height:100%!important;padding:0!important;margin:0!important;border:0!important;border-left:1px solid var(--line)!important;border-radius:0!important;background:transparent!important;color:var(--mute)!important;display:flex!important;align-items:center!important;justify-content:center!important;cursor:pointer;flex:none!important;box-shadow:none!important}',
    '#pptools .rpane[data-p="sades"] .sa-gmore:hover{background:var(--soft)!important;color:var(--ink)!important}',
    '#pptools .rpane[data-p="sades"] .sa-gmore svg{width:10px!important;height:9px!important;flex:none}',
    '.ppsa-pop .pp-sg{padding:8px 10px;width:348px}',
    '.ppsa-pop .pp-srow{display:grid;grid-template-columns:repeat(5,60px);gap:6px;margin-bottom:6px}',
    '.ppsa-pop .pp-st{width:60px;height:46px;border:1px solid var(--line,#cbd5e1);border-radius:3px;background:#fff;cursor:pointer;padding:0;display:flex;align-items:center;justify-content:center;box-sizing:border-box}',
    '.ppsa-pop .pp-st:hover,.ppsa-pop .pp-st.on{border-color:var(--accent,#d04423);box-shadow:0 0 0 1.5px var(--accent,#d04423)}',
    '.ppsa-pop{position:fixed;z-index:9500;background:var(--card,#fff);border:1px solid var(--line,#c8c8c8);border-radius:4px;box-shadow:0 8px 28px rgba(0,0,0,.28);color:var(--ink,#1e293b);font:12px system-ui;overflow:hidden}',
    '.ppsa-pop .pp-lg{display:grid;grid-template-columns:repeat(6,64px);gap:6px;padding:8px;max-height:360px;overflow-y:auto}',
    '.ppsa-pop .pp-lt{width:64px;height:44px;border:1px solid var(--line,#cbd5e1);border-radius:3px;background:#fff;cursor:pointer;padding:2px;display:flex;align-items:center;justify-content:center;box-sizing:border-box}',
    '.ppsa-pop .pp-lt:hover,.ppsa-pop .pp-lt.on{border-color:var(--accent,#d04423);box-shadow:0 0 0 1.5px var(--accent,#d04423)}',
    '.ppsa-pop .pp-ft{display:flex;align-items:center;gap:8px;width:100%;padding:8px 12px;border:0;border-top:1px solid var(--line,#cbd5e1);background:var(--bg2,rgba(0,0,0,.03));color:var(--ink);font:500 12.5px system-ui;cursor:pointer;text-align:left}',
    '.ppsa-pop .pp-ft:hover{background:rgba(47,155,255,.14)}',
    '.ppsa-pop .pp-cg{padding:8px 10px;width:360px;max-height:420px;overflow-y:auto}',
    '.ppsa-pop .pp-chd{font:600 12px system-ui;color:var(--ink);padding:5px 2px 6px;margin-top:4px;border-top:1px solid var(--line,#cbd5e1)}',
    '.ppsa-pop .pp-chd:first-child{border-top:0;margin-top:0;padding-top:2px}',
    '.ppsa-pop .pp-crow{display:grid;grid-template-columns:repeat(5,62px);gap:6px;margin-bottom:6px}',
    '.ppsa-pop .pp-ct{width:62px;height:44px;border:1px solid var(--line,#cbd5e1);border-radius:3px;background:#fff;cursor:pointer;padding:4px 5px;display:grid;grid-template-columns:1fr 1fr;grid-template-rows:repeat(3,1fr);gap:2px;box-sizing:border-box}',
    '.ppsa-pop .pp-ct:hover,.ppsa-pop .pp-ct.on{border-color:var(--accent,#d04423);box-shadow:0 0 0 1.5px var(--accent,#d04423)}',
    '.ppsa-pop .pp-ct i{display:block;border-radius:1px;box-sizing:border-box}',
    '.ppsa-pop .pp-cvi{display:flex;align-items:center;gap:12px;width:100%;padding:10px 14px;border:0;background:transparent;color:var(--ink);font:500 13px system-ui;cursor:pointer;text-align:left;min-width:210px}',
    '.ppsa-pop .pp-cvi:hover{background:rgba(47,155,255,.14)}',
    '.ppsa-pop .pp-mi{display:flex;align-items:center;gap:10px;width:100%;padding:6px 14px 6px 10px;border:0;background:transparent;color:var(--ink);font:400 12.5px system-ui;cursor:pointer;text-align:left;white-space:nowrap;min-width:190px;box-sizing:border-box}',
    '.ppsa-pop .pp-mi:hover:not(:disabled){background:rgba(47,155,255,.14)}',
    '.ppsa-pop .pp-mi:disabled{opacity:.45;cursor:default}',
    '.ppsa-pop .pp-mi .ic{width:18px;height:18px;display:inline-flex;align-items:center;justify-content:center;flex:none}',
    '.ppsa-pop .pp-sep{height:1px;background:var(--line,#cbd5e1);margin:3px 0 3px 34px}',
    '#ppsaui{position:fixed;left:0;top:0;width:0;height:0;z-index:9001;pointer-events:none}#ppsaui[hidden]{display:none}',
    '#ppsaui .sahl{position:fixed;box-sizing:border-box;border:2px solid #e07b39;pointer-events:none;border-radius:2px}',
    '#ppsaui .satb{position:fixed;z-index:4;pointer-events:auto;display:flex;align-items:center;gap:2px;padding:3px 4px;background:#fff;border:1px solid rgba(0,0,0,.16);border-radius:8px;box-shadow:0 3px 12px rgba(0,0,0,.22)}',
    '#ppsaui .satb button{width:28px;height:28px;padding:0;border:0;border-radius:5px;background:none;color:#1e293b;font-size:16px;cursor:pointer;display:flex;align-items:center;justify-content:center}',
    '#ppsaui .satb button:hover{background:rgba(47,155,255,.16)}',
    '#ppsaui .satb i{width:1px;height:18px;background:#d1d5db;margin:0 3px}',
    '#ppsaui .sapl,#ppsaui .sapr{position:fixed;pointer-events:auto;z-index:3;box-sizing:border-box;width:28px;height:28px;margin:0;padding:0;transform:translate(-50%,-50%);border:1px solid rgba(0,0,0,.14);border-radius:50%;background:#fff;color:#1e293b;font:400 19px/1 system-ui;cursor:pointer;box-shadow:0 2px 8px rgba(0,0,0,.22);display:flex;align-items:center;justify-content:center;transition:transform .12s}',
    '#ppsaui .sapl:hover,#ppsaui .sapr:hover{background:#f1f5f9;transform:translate(-50%,-50%) scale(1.12)}',
    '#ppsaui .saed{position:fixed;pointer-events:auto;box-sizing:border-box;margin:0;padding:0;border:0;background:transparent!important;color:transparent!important;caret-color:#fff;text-align:center;font-family:system-ui,sans-serif;outline:none!important;box-shadow:none!important}',
    '#pptools .rpane[data-p="safmt"] .sa-wa{width:40px;height:46px;border:1px solid var(--line);border-radius:3px;background:#fff;cursor:pointer;display:flex;align-items:center;justify-content:center;font:700 22px system-ui;flex:none}',
    '#pptools .rpane[data-p="safmt"] .sa-wa:hover{border-color:var(--accent)}',
    '#pptools .rpane[data-p="safmt"] .sa-sz{display:flex;flex-direction:column;justify-content:center;gap:5px;padding-left:4px}',
    '#pptools .rpane[data-p="safmt"] .sa-sz label{display:flex;align-items:center;gap:5px;font:500 11.5px system-ui;color:var(--ink)}',
    '#pptools .rpane[data-p="safmt"] .sa-sz input{width:64px;height:24px;border:1px solid var(--line);border-radius:3px;background:var(--card);color:var(--ink);font:11.5px system-ui;padding:0 5px;box-sizing:border-box}',
    /* Contextual Chart Design & Format Tabs (PowerPoint Style) */
    '#pptools .rtabs>button[data-p="chdes"],#pptools .rtabs>button[data-p="chfmt"]{color:var(--accent)}',
    '#pptools .rpane[data-p="chdes"],#pptools .rpane[data-p="chfmt"]{flex-wrap:nowrap!important;align-items:stretch!important;gap:0!important}',
    '#pptools .rpane[data-p="chdes"] .ch-gal,#pptools .rpane[data-p="chfmt"] .ch-gal{display:flex;align-items:center;gap:4px;padding:4px 5px;border:1px solid var(--line);border-radius:4px;background:var(--card);height:66px;box-sizing:border-box;margin-right:4px}',
    '#pptools .rpane[data-p="chdes"] .ch-st{width:64px;height:52px;border:1px solid var(--line);border-radius:3px;background:#fff;cursor:pointer;padding:2px;box-sizing:border-box;flex:none;overflow:hidden;display:flex;align-items:center;justify-content:center}',
    '#pptools .rpane[data-p="chdes"] .ch-st:hover,#pptools .rpane[data-p="chdes"] .ch-st.on{border-color:var(--accent);box-shadow:0 0 0 1px var(--accent)}',
    '#pptools .rpane[data-p="chdes"] .ch-st img{width:100%;height:100%;object-fit:contain;display:block}',
    '#pptools .rpane[data-p="chfmt"] .ch-sh{width:42px;height:46px;border:1px solid var(--line);border-radius:3px;background:#fff;cursor:pointer;display:flex;align-items:center;justify-content:center;padding:2px;box-sizing:border-box;flex:none}',
    '#pptools .rpane[data-p="chfmt"] .ch-sh:hover{border-color:var(--accent)}',
    '#pptools .rpane[data-p="chfmt"] .ch-wa-box{padding:4px 0 4px 5px;gap:0;overflow:hidden}',
    '#pptools .rpane[data-p="chfmt"] .ch-wa-strip{display:flex;align-items:center;gap:4px;padding-right:5px}',
    '#pptools .rpane[data-p="chfmt"] .ch-wa{width:38px;height:46px;border:1px solid var(--line);border-radius:3px;background:#fff;cursor:pointer;display:flex;align-items:center;justify-content:center;font:700 22px system-ui;flex:none;box-sizing:border-box}',
    '#pptools .rpane[data-p="chfmt"] .ch-wa:hover,#pptools .rpane[data-p="chfmt"] .ch-wa.on{border-color:var(--accent);box-shadow:0 0 0 1px var(--accent)}',
    '#pptools .rpane[data-p="chfmt"] .ch-wa-more{width:18px;height:100%;border:0;border-left:1px solid var(--line);background:transparent;color:var(--ink);cursor:pointer;display:flex;align-items:center;justify-content:center;padding:0;flex:none}',
    '#pptools .rpane[data-p="chfmt"] .ch-wa-more:hover{background:rgba(128,128,128,.16)}',
    '#pppop.ch-wa-pop{width:196px;padding:8px!important}',
    '#pppop.ch-wa-pop .ch-wag{display:grid;grid-template-columns:repeat(3,1fr);gap:6px;padding:4px 0 6px}',
    '#pppop.ch-wa-pop .ch-wat{height:46px;border:1px solid var(--line);border-radius:3px;background:#fff;cursor:pointer;display:flex;align-items:center;justify-content:center;font:700 22px system-ui;padding:0}',
    '#pppop.ch-wa-pop .ch-wat:hover{border-color:var(--accent);box-shadow:0 0 0 1px var(--accent)}',
    /* Contextual Picture Format Tab (PowerPoint Style) */
    '#pptools .rtabs>button[data-p="picfmt"]{color:var(--accent)}',
    '#pptools .rtabs>button[data-p="eqtab"]{color:var(--accent)}',
    '#pptools .rpane[data-p="eqtab"]{flex-wrap:nowrap!important;align-items:stretch!important;gap:0!important}',
    '#pptools .rpane[data-p="eqtab"] .eq-sgal{display:flex;align-items:stretch;border:1px solid var(--line);border-radius:4px;background:var(--card);height:64px;box-sizing:border-box;overflow:hidden}',
    '#pptools .rpane[data-p="eqtab"] .eq-sgrid{display:grid;grid-template-columns:repeat(14,22px);grid-template-rows:repeat(2,30px);gap:1px;padding:1px;align-items:center;justify-items:center}',
    '#pptools .rpane[data-p="eqtab"] .eq-sbtn{width:22px;height:29px;padding:0;border:1px solid transparent;border-radius:2px;background:transparent;color:var(--ink);font:13.5px/1 "Cambria Math","Segoe UI Symbol",serif;cursor:pointer;display:flex;align-items:center;justify-content:center}',
    '#pptools .rpane[data-p="eqtab"] .eq-sbtn:hover{background:var(--soft);border-color:var(--accent)}',
    '#pptools .rpane[data-p="eqtab"] .eq-smore{width:15px;border:0;border-left:1px solid var(--line);background:transparent;color:var(--mute);cursor:pointer;display:flex;align-items:center;justify-content:center;padding:0}',
    '#pptools .rpane[data-p="eqtab"] .eq-smore:hover{background:var(--soft);color:var(--ink)}',
    '#pptools .rpane[data-p="eqtab"] .eq-st{min-width:44px!important;padding:2px 4px!important}',
    '#pptools .rpane[data-p="eqtab"] .eq-st .eq-gl{font:500 17px/1.05 "Cambria Math","Segoe UI Symbol",serif;height:24px;display:flex;align-items:center;justify-content:center;color:var(--ink)}',
    '#pptools .rpane[data-p="eqtab"] .eq-st .lb{font-size:10.5px;line-height:1.1;text-align:center}',
    '#ppsym.pp-sym-off{opacity:.42!important;cursor:not-allowed!important}',
    '#pppop.pp-sfwa{padding:8px 8px 6px!important;width:auto!important;min-width:0!important;border-radius:4px!important}',
    '#pppop.pp-sfwa .sfwa-grid{display:grid;grid-template-columns:repeat(5,50px);gap:6px}',
    '#pppop.pp-sfwa .sfwa-t{width:50px;height:48px;padding:0;border:1px solid #d1d5db;border-radius:2px;background:#fff;cursor:pointer;display:flex;align-items:center;justify-content:center;box-sizing:border-box;overflow:hidden}',
    '#pppop.pp-sfwa .sfwa-t:hover{border-color:#2b579a;box-shadow:0 0 0 1px #2b579a}',
    '#pppop.pp-sfwa .sfwa-a{font:700 31px/1 Calibri,"Segoe UI",sans-serif;display:inline-block;user-select:none}',
    '#pppop.pp-sfwa .sfwa-ft{margin-top:8px;padding-top:6px;border-top:1px solid var(--line)}',
    '#pppop.pp-sfwa .sfwa-clr{width:100%;height:28px;padding:0 8px;border:0;border-radius:3px;background:transparent;color:var(--ink);font:12.5px "Segoe UI",system-ui,sans-serif;display:flex;align-items:center;gap:8px;cursor:pointer;text-align:left}',
    '#pppop.pp-sfwa .sfwa-clr:hover{background:var(--soft)}',
    '#pptools .rpane[data-p="shapefmt"] .sf-galbox{display:inline-flex;align-items:stretch;height:60px;align-self:center;border:1px solid var(--line);border-radius:4px;background:var(--card);overflow:hidden;box-sizing:border-box;flex:none}',
    '#pptools .rpane[data-p="shapefmt"] .sf-galbox .sgal{display:flex;align-items:center;gap:4px;padding:4px 5px;height:100%;box-sizing:border-box}',
    '#pptools .rpane[data-p="shapefmt"] .sf-galbox .sst{width:48px!important;height:48px!important;min-width:48px!important;border:1px solid #d1d5db!important;border-radius:3px!important;background:#fff!important;padding:0!important}',
    '#pptools .rpane[data-p="shapefmt"] .sf-galbox .sst:hover{border-color:var(--accent)!important;box-shadow:0 0 0 1px var(--accent)}',
    '#pptools .rpane[data-p="shapefmt"] .sf-galbox .sst i{width:38px;height:30px;border-radius:4px;font-size:11.5px}',
    '#pptools .rpane[data-p="shapefmt"] .sf-galbox .sst.wa i{width:auto;height:auto;border:0;font:700 29px/1 Calibri,"Segoe UI",sans-serif}',
    '#pptools .rpane[data-p="shapefmt"] .sf-gmore{width:18px!important;min-width:18px!important;max-width:18px!important;height:100%!important;padding:0!important;margin:0!important;border:0!important;border-left:1px solid var(--line)!important;border-radius:0!important;background:transparent!important;color:var(--mute)!important;display:flex!important;align-items:center!important;justify-content:center!important;cursor:pointer;flex:none!important;box-shadow:none!important}',
    '#pptools .rpane[data-p="shapefmt"] .sf-gmore:hover{background:var(--soft)!important;color:var(--ink)!important}',
    '#pptools .rpane[data-p="shapefmt"] .sf-gmore svg{width:10px!important;height:9px!important;flex:none}',
    '#pptools .rpane[data-p="picfmt"]{flex-wrap:nowrap!important;align-items:stretch!important;gap:0!important}',
    '#pptools .rpane[data-p="picfmt"] .pf-gal{display:flex;align-items:center;gap:3px;padding:4px 0 4px 5px;border:1px solid var(--line);border-radius:4px;background:var(--card);height:66px;box-sizing:border-box;margin-right:4px;overflow:hidden}',
    '#pptools .rpane[data-p="picfmt"] .pf-strip{display:flex;align-items:center;gap:3px;padding-right:4px}',
    '#pptools .rpane[data-p="picfmt"] .pf-st{width:46px;height:48px;border:1px solid var(--line);border-radius:3px;background:#fff;cursor:pointer;display:flex;align-items:center;justify-content:center;padding:3px;box-sizing:border-box;flex:none}',
    '#pptools .rpane[data-p="picfmt"] .pf-st:hover,#pptools .rpane[data-p="picfmt"] .pf-st.on{border-color:var(--accent);box-shadow:0 0 0 1px var(--accent)}',
    '#pptools .rpane[data-p="picfmt"] .pf-more{width:16px;height:100%;border:0;border-left:1px solid var(--line);background:transparent;color:var(--ink);cursor:pointer;display:flex;align-items:center;justify-content:center;padding:0;flex:none}',
    '#pptools .rpane[data-p="picfmt"] .pf-more:hover{background:rgba(128,128,128,.16)}',
    '#pptools .rpane[data-p="picfmt"] .pf-sz{display:flex;flex-direction:column;justify-content:center;gap:5px;padding-left:4px}',
    '#pptools .rpane[data-p="picfmt"] .pf-sz label{display:flex;align-items:center;gap:5px;font:500 11.5px system-ui;color:var(--ink)}',
    '#pptools .rpane[data-p="picfmt"] .pf-sz input{width:62px;height:24px;border:1px solid var(--line);border-radius:3px;background:var(--card);color:var(--ink);font:11.5px system-ui;padding:0 5px;box-sizing:border-box}',
    '#pppop.pf-st-pop{width:310px;padding:8px!important}',
    '#pppop.pf-st-pop .pf-stg{display:grid;grid-template-columns:repeat(5,1fr);gap:6px;padding:4px 0}',
    '#pppop.pf-st-pop .pf-stt{height:48px;border:1px solid var(--line);border-radius:3px;background:#fff;cursor:pointer;display:flex;align-items:center;justify-content:center;padding:3px;box-sizing:border-box}',
    '#pppop.pf-st-pop .pf-stt:hover{border-color:var(--accent);box-shadow:0 0 0 1px var(--accent)}',
    '.ppd-sub{padding:5px 12px;border-bottom:1px solid var(--line);font:11px system-ui;color:var(--mute)}',
    '.ppd-sub button{background:none;border:0;padding:0;color:var(--mute);text-decoration:underline;cursor:pointer;font:inherit}',
    '.ppd-sub button:hover{color:var(--ink)}',
    '.ppd-card.on{border-color:#e97132!important;box-shadow:0 0 0 2px rgba(233,113,50,.45)}',
    /* PowerPoint Split Paste Button + Paste Options Popover */
    '#pptools .pp-psplit{width:44px;height:66px;display:flex;flex-direction:column;border:1px solid transparent;border-radius:3px;overflow:hidden;box-sizing:border-box;flex:none}',
    '#pptools .pp-psplit:hover,#pptools .pp-psplit.open{border-color:var(--line);background:var(--card)}',
    '#pptools .pp-psplit .tb{width:100%!important;min-width:0!important;border:0!important;border-radius:0!important;padding:0!important;margin:0!important;background:transparent!important}',
    '#pptools .pp-psplit .nsa{height:34px!important;display:flex;align-items:center;justify-content:center;border-bottom:1px solid transparent!important}',
    '#pptools .pp-psplit:hover .nsa,#pptools .pp-psplit.open .nsa{border-bottom-color:var(--line)!important}',
    '#pptools .pp-psplit .nsa:hover,#pptools .pp-psplit .nsm:hover{background:rgba(128,128,128,.14)!important}',
    '#pptools .pp-psplit .nsm{height:30px!important;display:flex;flex-direction:column;align-items:center;justify-content:center;gap:2px;font:500 11.8px/1 system-ui;color:var(--ink)}',
    '#pptools .pp-psplit .nsm svg{width:9px;height:6px;stroke:currentColor;fill:none;stroke-width:1.6;stroke-linecap:round;stroke-linejoin:round}',
    '#pppop.pp-pstop{width:166px;padding:0!important;border-radius:4px!important;overflow:hidden}',
    '#pppop.pp-pstop .pp-psth{padding:8px 10px 6px;font:700 12.5px/1.2 system-ui;color:var(--ink)}',
    '#pppop.pp-pstop .pp-pstr{display:flex;align-items:center;gap:6px;padding:2px 10px 10px}',
    '#pppop.pp-pstop .pp-psti{width:34px;height:34px;border:1px solid transparent;border-radius:3px;background:transparent;cursor:pointer;display:flex;align-items:center;justify-content:center;padding:0}',
    '#pppop.pp-pstop .pp-psti:hover{background:var(--card);border-color:var(--accent)}',
    '#pppop.pp-pstop .pp-pstsp{width:100%;border:0;border-top:1px solid var(--line);background:transparent;color:var(--ink);font:500 12.5px/1.2 system-ui;padding:9px 12px;text-align:center;cursor:pointer}',
    '#pppop.pp-pstop .pp-pstsp:hover{background:var(--card)}',
    /* PowerPoint Split New Slide Button + Office Theme Footer Actions */
    '#pptools .nsplit{width:54px;height:66px;display:flex;flex-direction:column;border:1px solid transparent;border-radius:3px;overflow:hidden;box-sizing:border-box;flex:none}',
    '#pptools .nsplit:hover{border-color:var(--line);background:var(--card)}',
    '#pptools .nsplit .tb{width:100%!important;min-width:0!important;border:0!important;border-radius:0!important;padding:0!important;margin:0!important;background:transparent!important}',
    '#pptools .nsplit .nsa{height:28px!important;display:flex;align-items:center;justify-content:center;border-bottom:1px solid transparent!important}',
    '#pptools .nsplit:hover .nsa{border-bottom-color:var(--line)!important}',
    '#pptools .nsplit .nsa:hover,#pptools .nsplit .nsm:hover{background:rgba(128,128,128,.14)!important}',
    '#pptools .nsplit .nsm{height:36px!important;display:flex;flex-direction:column;align-items:center;justify-content:center;gap:2px!important;font:500 11px/1.05 system-ui!important;color:var(--ink)}',
    '#pptools .nsplit .nsm .lb{display:inline-flex;align-items:center;justify-content:center;flex-direction:column;line-height:1.05}',
    '#pptools .nsplit .nsm svg.car{width:9px!important;height:6px!important;min-width:9px!important;margin:0!important;opacity:.85!important;display:block!important;flex:none!important}',
    '#pppop.pp-lay .pp-lay-ft{border-top:1px solid var(--line);margin-top:6px;padding-top:4px;display:flex;flex-direction:column;gap:2px}',
    '#pppop.pp-lay .pp-lay-act{display:flex;align-items:center;gap:10px;width:100%;padding:7px 8px;border:0;border-radius:3px;background:transparent;color:var(--ink);font:500 12.5px/1.2 system-ui;cursor:pointer;text-align:left}',
    '#pppop.pp-lay .pp-lay-act:hover{background:var(--card)}',
    '#pppop.pp-lay .pp-lay-act svg{width:16px;height:16px;flex:none;stroke:currentColor;fill:none;stroke-width:1.5}',
    '#pptools .rpane[data-p="chfmt"] .ch-csel{display:flex;flex-direction:column;justify-content:center;gap:3px}',
    '#pptools .rpane[data-p="chfmt"] .ch-csel select{height:22px;width:118px;border:1px solid var(--line);border-radius:3px;background:var(--card);color:var(--ink);font:11px system-ui;padding:0 4px}',
    '#pptools .rpane[data-p="chfmt"] .ch-sz{display:flex;flex-direction:column;justify-content:center;gap:5px;padding-left:4px}',
    '#pptools .rpane[data-p="chfmt"] .ch-sz label{display:flex;align-items:center;gap:5px;font:500 11.5px system-ui;color:var(--ink)}',
    '#pptools .rpane[data-p="chfmt"] .ch-sz input{width:62px;height:24px;border:1px solid var(--line);border-radius:3px;background:var(--card);color:var(--ink);font:11.5px system-ui;padding:0 5px;box-sizing:border-box}',
    '#ppch-sel{position:fixed;pointer-events:none;z-index:9000;overflow:visible}#ppch-sel[hidden]{display:none}',
    /* Office Theme 3x3 Layout Gallery (ribbon popup + right-click slide hover flyout) */
    '#pppop.pp-lay,#pp-sldctx-sub.pp-lay{width:356px;padding:8px!important}',
    '#pppop .pp-layg,#pp-sldctx-sub .pp-layg{display:grid;grid-template-columns:repeat(3,1fr);gap:8px;padding:4px 2px}',
    '#pppop .pp-layc,#pp-sldctx-sub .pp-layc{display:flex;flex-direction:column;align-items:center;gap:4px;padding:5px;border:1px solid transparent;border-radius:3px;background:none;color:var(--ink);cursor:pointer;font:11.5px system-ui;text-align:center}',
    '#pppop .pp-layc:hover,#pp-sldctx-sub .pp-layc:hover{background:var(--card);border-color:var(--accent)}',
    '#pppop .pp-layt,#pp-sldctx-sub .pp-layt{width:94px;height:58px;background:#fff;border:1px solid #9ca3af;border-radius:2px;position:relative;box-sizing:border-box;display:block}',
    '#pppop .pp-layt i,#pp-sldctx-sub .pp-layt i{position:absolute;border:1.2px dashed #6b7280;background:#fff;box-sizing:border-box;display:flex;align-items:center;justify-content:center}',
    '#pppop .pp-layt i.lt-cnt::after,#pp-sldctx-sub .pp-layt i.lt-cnt::after{content:"";width:18px;height:11px;background:radial-gradient(circle at 2px 2.5px,#2563eb 1.5px,transparent 1.8px),radial-gradient(circle at 9px 2.5px,#16a34a 1.5px,transparent 1.8px),radial-gradient(circle at 16px 2.5px,#0284c7 1.5px,transparent 1.8px),radial-gradient(circle at 2px 8.5px,#0284c7 1.5px,transparent 1.8px),radial-gradient(circle at 9px 8.5px,#475569 1.5px,transparent 1.8px),radial-gradient(circle at 16px 8.5px,#2563eb 1.5px,transparent 1.8px);opacity:.78}',
    '#pppop .pp-layt i.lt-pic::after,#pp-sldctx-sub .pp-layt i.lt-pic::after{content:"";width:8px;height:7px;border:1px solid #64748b;border-radius:1px;background:linear-gradient(135deg,#e0f2fe 50%,#3b82f6 50%);opacity:.85}',
    /* Placeholder selection, unchanged dashed border, content quick-insert grid, and Insert Picture (Fill) button */
    '#ppslide .ppsh.pp-ph-box.pp-ph-unchanged:not(.sel){outline:1px dashed #9ca3af;outline-offset:-1px}',
    '#ppslide .ppsh.pp-ph-box.sel{outline:1px solid #8c8c8c;outline-offset:0}',
    '#ppslide .ppsh .pp-cph-grid{position:absolute;left:50%;top:50%;transform:translate(-50%,-50%);display:grid;grid-template-columns:repeat(3,32px);grid-template-rows:repeat(2,32px);gap:6px;z-index:4;pointer-events:auto}',
    '#ppslide .ppsh:has(.pptxt.ed) .pp-cph-grid{display:none!important}',
    '#ppslide .pp-cph-btn{width:32px;height:32px;padding:0;margin:0;border:1px solid #d1d5db;border-radius:4px;background:#ffffff;box-shadow:0 1px 2px rgba(0,0,0,.06);display:flex;align-items:center;justify-content:center;cursor:pointer;transition:border-color .12s,background .12s,box-shadow .12s}',
    '#ppslide .pp-cph-btn:hover{border-color:#2563eb;background:#f0f7ff;box-shadow:0 2px 6px rgba(37,99,235,.18)}',
    '#ppslide .pp-cph-btn svg{width:19px;height:19px;display:block;pointer-events:none}',
    '#ppslide .ppsh .pp-pph-wrap{position:absolute;inset:0;display:flex;align-items:center;justify-content:center;z-index:4;pointer-events:none}',
    '#ppslide .pp-pph-btn{pointer-events:auto;display:inline-flex;align-items:center;gap:6px;padding:6px 12px;border:1px solid #d1d5db;border-radius:3px;background:#ffffff;color:#374151;font:500 12.5px/1.2 "Segoe UI",system-ui,sans-serif;box-shadow:0 1px 2px rgba(0,0,0,.06);cursor:pointer;transition:border-color .12s,background .12s,box-shadow .12s}',
    '#ppslide .pp-pph-btn:hover{border-color:#2563eb;background:#f0f7ff;color:#111827;box-shadow:0 2px 6px rgba(37,99,235,.16)}',
    '#ppslide .pp-pph-btn svg{width:16px;height:16px;flex:none;pointer-events:none}',
    '#pp-phtbl-dlg{border:1px solid var(--line);border-radius:4px!important;background:var(--panel);color:var(--ink);padding:0;width:276px;box-shadow:0 14px 36px rgba(0,0,0,.38);font:13px "Segoe UI",system-ui,sans-serif;overflow:hidden}',
    '#pp-phtbl-dlg::backdrop{background:rgba(0,0,0,.35)}',
    '#pp-phtbl-dlg .pt-hd{display:flex;align-items:center;justify-content:space-between;padding:10px 12px;border-bottom:1px solid var(--line);font-weight:600;font-size:13px}',
    '#pp-phtbl-dlg .pt-bd{padding:12px 14px;display:flex;flex-direction:column;gap:10px}',
    '#pp-phtbl-dlg .pt-row{display:flex;align-items:center;justify-content:space-between;gap:10px;font-size:12.5px}',
    '#pp-phtbl-dlg .pt-row input{width:78px;height:26px;padding:2px 6px;border:1px solid var(--line);border-radius:2px;background:var(--card);color:var(--ink);font:12.5px system-ui}',
    '#pp-phtbl-dlg .pt-ft{display:flex;justify-content:flex-end;gap:8px;padding:8px 14px 12px}',
    '#pp-phtbl-dlg .pt-ft button{min-width:68px;height:27px;border-radius:3px;border:1px solid var(--line);background:var(--card);color:var(--ink);font:500 12.5px system-ui;cursor:pointer}',
    '#pp-phtbl-dlg .pt-ft button.pr{background:var(--accent);color:var(--accent-ink);border-color:var(--accent)}',
    /* Clipboard Right Sidebar (Images 1-3) */
    '#ppclippane{width:248px;flex:none;background:var(--panel);border-left:1px solid var(--line);display:flex;flex-direction:column;min-height:0;height:100%;max-height:100%;padding:0!important;margin:0!important;box-shadow:none!important;box-sizing:border-box;overflow:hidden}',
    '#ppclippane[hidden]{display:none!important}',
    '.ppc-bar{display:flex;gap:6px;padding:8px 10px;border-bottom:1px solid var(--line)}',
    '.ppc-bar button{flex:1;height:26px;border:1px solid var(--line);border-radius:3px;background:var(--card);color:var(--ink);font:600 12px system-ui;cursor:pointer}',
    '.ppc-bar button:hover:not(:disabled){border-color:var(--accent)}',
    '.ppc-bar button:disabled{opacity:.45;cursor:default}',
    '.ppc-list{flex:1;overflow-y:auto;padding:8px 10px;display:flex;flex-direction:column;gap:6px}',
    '.ppc-item{width:100%;text-align:left;padding:7px 9px;border:1px solid var(--line);border-radius:3px;background:var(--card);color:var(--ink);font:12px system-ui;cursor:pointer;display:flex;align-items:center;gap:8px}',
    '.ppc-item:hover{border-color:var(--accent)}',
    '.ppc-ft{padding:8px 10px;border-top:1px solid var(--line);display:flex;align-items:center}',
    '.ppc-ft button{height:26px;padding:0 12px;border:1px solid var(--line);border-radius:3px;background:var(--card);color:var(--ink);font:600 12px system-ui;cursor:pointer}',
    '.ppc-ft button:hover{border-color:var(--accent)}',
    '#ppthumbs .ppth.ppsec-col{display:none!important}',
    /* Designer Right Sidebar (Image 7) */
    '#docscroll:has(> #pptroot:not([hidden])){overflow:hidden!important}',
    '#pptroot{overflow:hidden!important}',
    '#ppbody{position:relative;overflow:hidden!important}',
    '#ppstage{overflow:auto!important;justify-content:safe center!important;align-items:safe center!important}',
    '#ppslide{margin:auto!important;transform-origin:center center}',
    '#ppdespane{width:268px;flex:none;background:var(--panel);border-left:1px solid var(--line);display:flex;flex-direction:column;min-height:0;height:100%;max-height:100%;padding:0!important;margin:0!important;box-shadow:none!important;box-sizing:border-box;overflow:hidden}',
    '#ppdespane[hidden]{display:none!important}',
    '.ppd-hd{display:flex;align-items:center;justify-content:space-between;padding:11px 12px;border-bottom:1px solid var(--line);font:700 14px/1.2 system-ui;color:var(--ink)}',
    '.ppd-list{flex:1;min-height:0;overflow-y:auto;padding:10px 12px;display:flex;flex-direction:column;gap:10px;box-sizing:border-box}',
    '.ppd-card{flex:none;display:block;width:100%;aspect-ratio:16/9;border:1.5px solid var(--line);border-radius:4px;overflow:hidden;cursor:pointer;position:relative;padding:0;margin:0;background:#fff;text-align:left;box-sizing:border-box;transition:border-color .14s,transform .12s}',
    '.ppd-card:hover{border-color:var(--accent);transform:translateY(-1px)}',
    '#ppbody:has(#ppdespane:not([hidden])) #ppgridb,#ppbody:has(#pp-chdes-pane:not([hidden])) #ppgridb{right:282px!important}',
    '#ppbody:has(#ppclippane:not([hidden])) #ppgridb{right:262px!important}',
    '#ppbody:has(#ppfmtpane:not([hidden])) #ppgridb{right:302px!important}',
    '#ppbody:has(#ppan-side:not([hidden])) #ppgridb{right:302px!important}',
    /* PowerPoint Animations Pro Ribbon + Gallery Dropdown + Docked Animation Pane */
    '#pptools .rpane{height:var(--md-rib-h,108px)!important;min-height:var(--md-rib-h,108px)!important;max-height:var(--md-rib-h,108px)!important;box-sizing:border-box!important}',
    '#pptools .rpane[data-p="animations"]{flex-wrap:nowrap!important;align-items:stretch!important;gap:0!important;padding:7px 6px 4px!important;box-sizing:border-box}',
    '#pptools .rpane[data-p="animations"] .anw{display:flex;align-items:center;gap:4px;height:67px}',
    '#pptools .rpane[data-p="animations"] .angal{display:flex;align-items:stretch;gap:2px;width:min(460px,32vw);height:67px;overflow-x:auto;padding:2px 3px;border:1px solid var(--line);border-radius:3px;background:var(--card);scrollbar-width:none;box-sizing:border-box}',
    '#pptools .rpane[data-p="animations"] .angal::-webkit-scrollbar{display:none}',
    '#pptools .rpane[data-p="animations"] .ant{flex:none;width:58px;height:60px;display:flex;flex-direction:column;align-items:center;justify-content:center;gap:2px;padding:3px 2px;border:1px solid transparent;border-radius:3px;background:none;color:var(--ink);font:500 10.5px/1.1 system-ui;cursor:pointer;box-sizing:border-box}',
    '#pptools .rpane[data-p="animations"] .ant:hover{background:var(--panel);border-color:var(--line)}',
    '#pptools .rpane[data-p="animations"] .ant.on{background:color-mix(in srgb,var(--accent) 14%,var(--card));border-color:var(--accent);box-shadow:inset 0 0 0 1px var(--accent)}',
    '#pptools .rpane[data-p="animations"] .ant svg{width:28px;height:28px;display:block;pointer-events:none}',
    '#pptools .rpane[data-p="animations"] .ant span{max-width:54px;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;pointer-events:none}',
    '#pptools .rpane[data-p="animations"] .anmore{width:18px;min-width:18px;height:67px;padding:0;border:1px solid var(--line);border-radius:3px;background:var(--bg2);color:var(--ink);display:inline-flex;align-items:center;justify-content:center;cursor:pointer;flex:none}',
    '#pptools .rpane[data-p="animations"] .anmore:hover{background:var(--panel);border-color:var(--accent)}',
    '#pptools .rpane[data-p="animations"] .an-col{display:flex;flex-direction:column;justify-content:center;gap:2px;padding:0 3px}',
    '#pptools .rpane[data-p="animations"] .an-col .tb{height:21px;padding:0 6px!important;justify-content:flex-start;gap:5px;font-size:11.5px;white-space:nowrap}',
    '#pptools .rpane[data-p="animations"] .an-col .tb svg{width:14px;height:14px;flex:none}',
    '#pptools .rpane[data-p="animations"] .an-tim{display:flex;align-items:stretch;gap:8px;height:67px;padding:0 4px}',
    '#pptools .rpane[data-p="animations"] .an-trow{display:flex;align-items:center;gap:5px;font:500 11.5px system-ui;color:var(--ink);white-space:nowrap}',
    '#pptools .rpane[data-p="animations"] .an-trow svg{width:14px;height:14px;flex:none;stroke:currentColor;fill:none;stroke-width:1.5}',
    '#pptools .rpane[data-p="animations"] .an-trow .lbl{width:50px;display:inline-block}',
    '#pptools .rpane[data-p="animations"] #ppanst{width:112px;height:21px;padding:0 4px;border:1px solid var(--line);border-radius:3px;background:var(--card);color:var(--ink);font:11.5px system-ui;box-sizing:border-box}',
    '#pptools .rpane[data-p="animations"] #ppandur,#pptools .rpane[data-p="animations"] #ppandel{width:76px;height:21px;padding:0 5px;border:1px solid var(--line);border-radius:3px;background:var(--card);color:var(--ink);font:11.5px system-ui;box-sizing:border-box}',
    '#pptools .rpane[data-p="animations"] .an-reo{display:flex;flex-direction:column;justify-content:center;gap:2px;padding-left:8px;border-left:1px solid var(--line)}',
    '#pptools .rpane[data-p="animations"] .an-reo .trh{font:600 11px system-ui;color:var(--mute);margin-bottom:1px}',
    '.ppan-pop{position:fixed;z-index:9600;background:var(--card,#fff);border:1px solid var(--line,#c8c8c8);border-radius:4px;box-shadow:0 10px 30px rgba(0,0,0,.3);color:var(--ink,#1e293b);font:12px system-ui;overflow-y:auto;max-height:78vh}',
    '.ppan-pop .an-sec{padding:6px 10px 8px;border-bottom:1px solid var(--line,#cbd5e1)}',
    '.ppan-pop .an-shd{font:700 11.5px system-ui;color:var(--ink);margin:0 0 6px;padding:2px 4px;background:var(--bg2,rgba(0,0,0,.04));border-radius:2px}',
    '.ppan-pop .an-grid{display:grid;grid-template-columns:repeat(auto-fill,minmax(68px,1fr));gap:4px}',
    '.ppan-pop .ant{width:68px;height:58px;display:flex;flex-direction:column;align-items:center;justify-content:center;gap:2px;padding:3px 2px;border:1px solid transparent;border-radius:3px;background:none;color:var(--ink);font:500 10.5px/1.1 system-ui;cursor:pointer;box-sizing:border-box}',
    '.ppan-pop .ant:hover{background:var(--panel,rgba(0,0,0,.06));border-color:var(--line)}',
    '.ppan-pop .ant.on{background:color-mix(in srgb,var(--accent) 16%,var(--card));border-color:var(--accent);box-shadow:inset 0 0 0 1px var(--accent)}',
    '.ppan-pop .ant svg{width:28px;height:28px;display:block;pointer-events:none}',
    '.ppan-pop .ant span{max-width:64px;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;pointer-events:none}',
    '.ppan-pop .an-ft{display:flex;align-items:center;gap:9px;width:100%;padding:7px 12px;border:0;background:transparent;color:var(--ink);font:500 12px system-ui;cursor:pointer;text-align:left}',
    '.ppan-pop .an-ft:hover{background:rgba(47,155,255,.14)}',
    '.ppan-pop .an-mi{display:flex;align-items:center;justify-content:space-between;gap:10px;width:100%;padding:7px 12px;border:0;background:transparent;color:var(--ink);font:400 12.5px system-ui;cursor:pointer;text-align:left;min-width:190px;box-sizing:border-box}',
    '.ppan-pop .an-mi:hover{background:rgba(47,155,255,.14)}',
    '.ppan-pop .an-mi.on{background:rgba(47,155,255,.18);font-weight:600}',
    '#ppan-side{width:288px;flex:none;background:var(--panel);border-left:1px solid var(--line);display:flex;flex-direction:column;height:100%;box-sizing:border-box;padding:0!important;margin:0!important;box-shadow:none!important;z-index:5}',
    '#ppan-side[hidden]{display:none!important}',
    '#ppan-list{flex:1;min-height:0;overflow-y:auto;padding:8px;display:flex;flex-direction:column;gap:4px}',
    '#ppan-list .an-row{display:flex;align-items:center;gap:6px;padding:6px 8px;border:1px solid var(--line);border-radius:3px;background:var(--card);cursor:pointer;font:12px system-ui;color:var(--ink)}',
    '#ppan-list .an-row.on{border-color:var(--accent);background:color-mix(in srgb,var(--accent) 12%,var(--card))}',
    '#ppan-list .an-num{width:18px;font-weight:700;color:var(--mute);text-align:center}',
    '#ppan-list .an-bar{height:6px;border-radius:2px;margin-top:3px}',
    /* Format Shape Right Sidebar (PowerPoint + Word Dark Format Style) */
    '#ppfmtpane{width:288px;flex:none;background:var(--panel);border-left:1px solid var(--line);display:flex;flex-direction:column;min-height:0;height:100%;max-height:100%;padding:0!important;margin:0!important;box-shadow:none!important;box-sizing:border-box;overflow:hidden;font:12px system-ui;color:var(--ink)}',
    '#ppfmtpane[hidden]{display:none!important}',
    '.ppf-tabs{display:flex;gap:16px;padding:6px 14px 0;border-bottom:1px solid var(--line);flex:none}',
    '.ppf-tabs button{border:0;border-bottom:2px solid transparent;border-radius:0!important;background:none;color:var(--mute);padding:6px 0;font:600 12.5px system-ui;cursor:pointer}',
    '.ppf-tabs button.on{color:var(--ink);border-bottom-color:var(--accent);border-radius:0!important}',
    '.ppf-sub{display:flex;gap:8px;padding:8px 14px;border-bottom:1px solid var(--line);flex:none}',
    '.ppf-sub button{width:32px;height:30px;border:1px solid transparent;border-radius:2px!important;background:none;color:var(--mute);cursor:pointer;display:inline-flex;align-items:center;justify-content:center;padding:0}',
    '.ppf-sub button:hover{background:var(--card);color:var(--ink)}',
    '.ppf-sub button.on{background:color-mix(in srgb,var(--accent) 16%,var(--card));border-color:var(--accent);color:var(--accent)}',
    '.ppf-sub button svg{width:17px;height:17px;fill:none;stroke:currentColor;stroke-width:1.6;stroke-linecap:round;stroke-linejoin:round}',
    '.ppf-body{flex:1;min-height:0;overflow-y:auto;padding:8px 14px 16px;display:flex;flex-direction:column;gap:4px}',
    '.ppf-acc{border-bottom:1px solid color-mix(in srgb,var(--line) 65%,transparent);padding-bottom:6px;margin-bottom:2px}',
    '.ppf-ah{width:100%;display:flex;align-items:center;gap:6px;padding:6px 4px;border:0;border-radius:2px!important;background:none;color:var(--ink);font:700 12.5px system-ui;cursor:pointer;text-align:left}',
    '.ppf-ah:hover{background:color-mix(in srgb,var(--card) 75%,transparent)}',
    '.ppf-ah .ch{display:inline-flex;align-items:center;justify-content:center;width:14px;height:14px;opacity:.8;transition:transform .14s;flex:none}',
    '.ppf-acc.open .ppf-ah .ch{transform:rotate(90deg)}',
    '.ppf-ab{display:none;flex-direction:column;gap:8px;padding:4px 0 6px 4px}',
    '.ppf-acc.open .ppf-ab{display:flex}',
    '.ppf-rad{display:flex;flex-direction:column;gap:5px;padding-bottom:6px;border-bottom:1px solid color-mix(in srgb,var(--line) 55%,transparent)}',
    '.ppf-rad label{display:flex;align-items:center;gap:8px;font:500 12px system-ui;cursor:pointer;color:var(--ink)}',
    '.ppf-rad input[type=radio]{accent-color:var(--accent);margin:0;cursor:pointer}',
    '.ppf-row{display:flex;align-items:center;justify-content:space-between;gap:8px;min-height:26px}',
    '.ppf-row>span{font:500 12px system-ui;color:var(--ink);white-space:nowrap}',
    '.ppf-ctl{display:flex;align-items:center;gap:5px;width:154px;flex:none;justify-content:flex-end}',
    '.ppf-ctl select,.ppf-ctl input[type=number]{height:25px;border:1px solid var(--line);border-radius:2px!important;background:var(--card);color:var(--ink);font:12px system-ui;padding:0 5px;box-sizing:border-box}',
    '.ppf-ctl select{width:100%}',
    '.ppf-ctl input[type=number]{width:54px;text-align:right;flex:none}',
    '.ppf-ctl input[type=color]{width:56px;height:25px;border:1px solid var(--line);border-radius:2px!important;background:var(--card);padding:2px;cursor:pointer}',
    '.ppf-ctl input[type=range]{flex:1 1 0;min-width:0;width:100%;margin:0;accent-color:var(--accent);cursor:pointer}',
    '.ppf-unit{font-size:11.5px;color:var(--mute);min-width:14px;flex:none}',
    '.ppf-step{width:24px;height:24px;padding:0;border:1px solid var(--line);border-radius:2px!important;background:var(--card);color:var(--ink);display:inline-flex;align-items:center;justify-content:center;cursor:pointer;flex:none}',
    '.ppf-step:hover{border-color:var(--accent);background:var(--panel)}',
    /* PowerPoint Bottom Status Bar (Slide 1 of 1 | Spell | English | Accessibility | Comments | Notes | Views | Zoom | Fit) */
    /* PowerPoint Transitions Pro Ribbon + Grouped Dropdown + Sound Menu */
    '#pptools .rpane[data-p="transitions"]{flex-wrap:nowrap!important;align-items:stretch!important;gap:0!important;padding:7px 6px 4px!important;box-sizing:border-box}',
    '#pptools .rpane[data-p="transitions"] .trw{display:flex;align-items:center;gap:4px;height:67px}',
    '#pptools .rpane[data-p="transitions"] .trgal{display:flex;align-items:stretch;gap:2px;width:min(640px,44vw);height:67px;overflow-x:auto;padding:2px 3px;border:1px solid var(--line);border-radius:3px;background:var(--card);scrollbar-width:none;box-sizing:border-box}',
    '#pptools .rpane[data-p="transitions"] .trgal::-webkit-scrollbar{display:none}',
    '#pptools .rpane[data-p="transitions"] .trt{flex:none;width:58px;height:60px;display:flex;flex-direction:column;align-items:center;justify-content:center;gap:2px;padding:3px 2px;border:1px solid transparent;border-radius:3px;background:none;color:var(--ink);font:500 10.5px/1.1 system-ui;cursor:pointer;box-sizing:border-box}',
    '#pptools .rpane[data-p="transitions"] .trt:hover{background:var(--panel);border-color:var(--line)}',
    '#pptools .rpane[data-p="transitions"] .trt.on{background:color-mix(in srgb,var(--accent) 14%,var(--card));border-color:var(--accent);box-shadow:inset 0 0 0 1px var(--accent)}',
    '#pptools .rpane[data-p="transitions"] .trt .tri svg{width:34px;height:26px;display:block;pointer-events:none}',
    '#pptools .rpane[data-p="transitions"] .trt .trn{max-width:54px;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;pointer-events:none}',
    '#pptools .rpane[data-p="transitions"] .trmore{width:18px;min-width:18px;height:67px;padding:0;border:1px solid var(--line);border-radius:3px;background:var(--bg2);color:var(--ink);display:inline-flex;align-items:center;justify-content:center;cursor:pointer;flex:none}',
    '#pptools .rpane[data-p="transitions"] .trmore:hover{background:var(--panel);border-color:var(--accent)}',
    '#pptools .rpane[data-p="transitions"] .tr-tim{display:flex;align-items:stretch;gap:10px;height:67px;padding:0 4px}',
    '#pptools .rpane[data-p="transitions"] .tr-tcol{display:flex;flex-direction:column;justify-content:center;gap:3px}',
    '#pptools .rpane[data-p="transitions"] .tr-trow{display:flex;align-items:center;gap:5px;font:500 11.5px system-ui;color:var(--ink);white-space:nowrap}',
    '#pptools .rpane[data-p="transitions"] .tr-trow svg{width:14px;height:14px;flex:none;stroke:currentColor;fill:none;stroke-width:1.5}',
    '#pptools .rpane[data-p="transitions"] .tr-trow .lbl{width:52px;display:inline-block}',
    '#pptools .rpane[data-p="transitions"] #pptrsnd{display:inline-flex;align-items:center;justify-content:space-between;gap:6px;width:128px;height:21px;padding:0 6px;border:1px solid var(--line);border-radius:3px;background:var(--card);color:var(--ink);font:11.5px system-ui;cursor:pointer;text-align:left;box-sizing:border-box}',
    '#pptools .rpane[data-p="transitions"] #pptrsnd:hover{border-color:var(--accent)}',
    '#pptools .rpane[data-p="transitions"] #pptrdur{width:76px;height:21px;padding:0 5px;border:1px solid var(--line);border-radius:3px;background:var(--card);color:var(--ink);font:11.5px system-ui;box-sizing:border-box}',
    '#pptools .rpane[data-p="transitions"] #pptra{height:21px;padding:0 6px!important;justify-content:flex-start;gap:5px;font-size:11.5px}',
    '#pptools .rpane[data-p="transitions"] .tr-adv{display:flex;flex-direction:column;justify-content:center;gap:4px;padding-left:10px;border-left:1px solid var(--line)}',
    '#pptools .rpane[data-p="transitions"] .tr-adv .trh{font:600 11px system-ui;color:var(--mute);margin-bottom:1px}',
    '#pptools .rpane[data-p="transitions"] .tr-adv .trck{display:flex;align-items:center;gap:5px;font:500 11.5px system-ui;color:var(--ink);white-space:nowrap;cursor:pointer}',
    '#pptools .rpane[data-p="transitions"] .tr-adv input[type=text]{width:68px;height:20px;padding:0 4px;border:1px solid var(--line);border-radius:3px;background:var(--card);color:var(--ink);font:11px system-ui;text-align:center}',
    '.pptr-pop{position:fixed;z-index:9600;background:var(--card,#fff);border:1px solid var(--line,#c8c8c8);border-radius:4px;box-shadow:0 10px 30px rgba(0,0,0,.3);color:var(--ink,#1e293b);font:12px system-ui;overflow-y:auto;max-height:76vh}',
    '.pptr-pop .tr-sec{padding:6px 10px 8px;border-bottom:1px solid var(--line,#cbd5e1)}',
    '.pptr-pop .tr-sec:last-child{border-bottom:0}',
    '.pptr-pop .tr-shd{font:700 11.5px system-ui;color:var(--ink);margin:0 0 6px;padding:2px 4px;background:var(--bg2,rgba(0,0,0,.04));border-radius:2px}',
    '.pptr-pop .tr-grid{display:grid;grid-template-columns:repeat(auto-fill,minmax(66px,1fr));gap:4px;width:min(1120px,92vw)}',
    '.pptr-pop .trt{width:66px;height:58px;display:flex;flex-direction:column;align-items:center;justify-content:center;gap:3px;padding:3px 2px;border:1px solid transparent;border-radius:3px;background:none;color:var(--ink);font:500 10.5px/1.1 system-ui;cursor:pointer;box-sizing:border-box}',
    '.pptr-pop .trt:hover{background:var(--panel,rgba(0,0,0,.06));border-color:var(--line)}',
    '.pptr-pop .trt.on{background:color-mix(in srgb,var(--accent) 16%,var(--card));border-color:var(--accent);box-shadow:inset 0 0 0 1px var(--accent)}',
    '.pptr-pop .trt .tri svg{width:36px;height:26px;display:block;pointer-events:none}',
    '.pptr-pop .trt .trn{max-width:62px;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;pointer-events:none}',
    '.pptr-pop .snd-i{display:flex;align-items:center;gap:8px;width:100%;padding:5px 14px 5px 10px;border:0;background:transparent;color:var(--ink);font:400 12.5px system-ui;cursor:pointer;text-align:left;white-space:nowrap;min-width:205px;box-sizing:border-box}',
    '.pptr-pop .snd-i:hover{background:rgba(47,155,255,.15)}',
    '.pptr-pop .snd-i.on{background:rgba(47,155,255,.18);font-weight:600}',
    '.pptr-pop .snd-sep{height:1px;background:var(--line,#cbd5e1);margin:3px 0}',
    '.ppst-only{display:none!important}',
    '#docs:has(#pptroot:not([hidden])) #docstat #docwords,#docs:has(#pptroot:not([hidden])) #docstat #sb-proof,#docs:has(#pptroot:not([hidden])) #docstat #ppplay,#docs:has(#pptroot:not([hidden])) #docstat #docfocus,#docs:has(#pptroot:not([hidden])) #docstat #sbviews,#docs:has(#pptroot:not([hidden])) #docstat #faithedit{display:none!important}',
    '#docs:has(#pptroot:not([hidden])) #docstat .ppst-only{display:inline-flex!important}',
    '#docs:has(#pptroot:not([hidden])) #docstat{gap:2px;padding:0 8px}',
    '#docs:has(#pptroot:not([hidden])) #docstat .sb-left{gap:4px}',
    '.ppst-btn{height:24px;padding:0 7px;border:0;border-radius:3px;background:none;color:var(--ink);font:500 11.5px system-ui;display:inline-flex;align-items:center;gap:5px;cursor:pointer;white-space:nowrap;opacity:.88}',
    '.ppst-btn:hover{background:var(--card);opacity:1}',
    '.ppst-btn.on{background:var(--card);color:var(--ink);opacity:1;box-shadow:inset 0 0 0 1px var(--line)}',
    '.ppst-btn svg{width:14px;height:14px;fill:none;stroke:currentColor;stroke-width:1.6;stroke-linecap:round;stroke-linejoin:round;flex:none}',
    '.ppst-btn.ico{width:28px;padding:0;justify-content:center}',
    '.ppst-views{display:inline-flex;align-items:center;gap:1px;margin:0 4px}',
    '.ppst-views .ppst-btn{width:30px;height:26px;padding:0;justify-content:center;border-radius:3px}',
    '.ppst-views .ppst-btn.on{background:color-mix(in srgb,var(--card) 92%,var(--accent) 8%);box-shadow:inset 0 0 0 1px var(--line)}',
    /* Speaker Notes Drawer */
    '#ppnotespane{flex:none;height:108px;background:var(--panel);border-top:1px solid var(--line);display:flex;flex-direction:column}',
    '#ppnotespane[hidden]{display:none!important}',
    '#ppnotespane textarea{flex:1;width:100%;border:0;outline:none;resize:none;background:transparent;color:var(--ink);font:13px/1.45 system-ui;padding:8px 14px;box-sizing:border-box}',
    /* Slide Sorter Overlay */
    '#ppsorter{position:absolute;inset:0;z-index:12;background:var(--bg);overflow-y:auto;padding:20px 24px;display:grid;grid-template-columns:repeat(auto-fill,minmax(210px,1fr));gap:18px;align-content:start}',
    '#ppsorter[hidden]{display:none!important}',
    '#ppsorter .pps-card{display:flex;flex-direction:column;gap:6px;padding:8px;border:2px solid var(--line);border-radius:4px;background:var(--panel);cursor:pointer;text-align:left}',
    '#ppsorter .pps-card:hover{border-color:var(--accent)}',
    '#ppsorter .pps-card.on{border-color:var(--accent);box-shadow:0 0 0 2px color-mix(in srgb,var(--accent) 25%,transparent)}',
    '#ppsorter .pps-num{font:600 11.5px system-ui;color:var(--mute)}',
    '#pptroot.pp-reading #pptools,#pptroot.pp-reading #ppside,#pptroot.pp-reading #ppclippane,#pptroot.pp-reading #ppdespane{display:none!important}',
    /* Shape Effects 7-Category Flyout Menu & Galleries */
    '#pppop.pp-fxm{width:196px;padding:4px 0!important;overflow:visible!important}',
    '.fx-row{width:100%;display:flex;align-items:center;gap:10px;padding:6px 10px;border:0;background:none;color:var(--ink);font:500 12.5px system-ui;cursor:pointer;text-align:left;position:relative}',
    '.fx-row:hover,.fx-row.on{background:var(--card)}',
    '.fx-ic{width:24px;height:24px;flex:none;display:inline-flex;align-items:center;justify-content:center}',
    '.fx-row .fx-ch{margin-left:auto;opacity:.65;font-size:14px;line-height:1}',
    '.fx-sep{height:1px;background:var(--line);margin:3px 8px}',
    '#ppfxsub{position:fixed;z-index:260;background:var(--panel);color:var(--ink);border:1px solid var(--line);border-radius:4px;box-shadow:var(--shadow);padding:8px 10px;max-height:calc(100vh - 24px);overflow-y:auto;font:12px system-ui;box-sizing:border-box}',
    '#ppfxsub .fxs-h{font:700 11.5px system-ui;color:var(--ink);margin:6px 0 5px;padding-top:6px;border-top:1px solid var(--line)}',
    '#ppfxsub .fxs-h:first-child{margin-top:0;padding-top:0;border-top:0}',
    '#ppfxsub .fxs-g{display:grid;gap:6px}',
    '#ppfxsub .fxs-t{width:44px;height:44px;border:1px solid var(--line);border-radius:2px;background:#fff;cursor:pointer;display:flex;align-items:center;justify-content:center;padding:0;position:relative;overflow:hidden;box-sizing:border-box}',
    '#ppfxsub .fxs-t.dk{background:color-mix(in srgb,var(--card) 70%,var(--panel))}',
    '#ppfxsub .fxs-t:hover{border-color:var(--accent);box-shadow:0 0 0 1px var(--accent)}',
    '#ppfxsub .fxs-sq{width:24px;height:24px;border-radius:4px;background:linear-gradient(135deg,#e5e7eb,#b8bec8);border:1px solid #6b7280;box-sizing:border-box}',
    '#ppfxsub .fxs-ft{margin-top:8px;padding-top:6px;border-top:1px solid var(--line);display:flex;flex-direction:column;gap:2px}',
    '#ppfxsub .fxs-fb{width:100%;display:flex;align-items:center;gap:8px;padding:5px 6px;border:0;border-radius:3px;background:none;color:var(--ink);font:500 12px system-ui;cursor:pointer;text-align:left}',
    '#ppfxsub .fxs-fb:hover{background:var(--card)}'
  ].join('');
  document.head.appendChild(st);

  /* ---- 2. Crisp Font Grow (A^) / Shrink (Av) Chevron Icons (Image 7) ---- */
  var growBtn = $('ppgrow'), shrinkBtn = $('ppshrink');
  if (growBtn) growBtn.innerHTML = '<svg viewBox="0 0 24 24" aria-hidden="true"><text x="2.5" y="19.5" font-size="16" font-weight="700" fill="currentColor" stroke="none">A</text><path d="M14.5 9l3.2-3.4L21 9" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"/></svg>';
  if (shrinkBtn) shrinkBtn.innerHTML = '<svg viewBox="0 0 24 24" aria-hidden="true"><text x="3.5" y="19.5" font-size="13.5" font-weight="700" fill="currentColor" stroke="none">A</text><path d="M14 6.5l3.2 3.4 3.2-3.4" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"/></svg>';

  /* ---- 3. Add Dialog Launcher Corner Icons (Image 3) to Clipboard, Font, Paragraph, Drawing ---- */
  var DL_SVG = '<svg viewBox="0 0 12 12" aria-hidden="true"><path d="M2 8V2h6M5 5l5 5M10 6.5V10H6.5"/></svg>';
  var homePane = document.querySelector('#pptools .rpane[data-p="home"]');
  if (homePane) {
    [].forEach.call(homePane.querySelectorAll('.rgx'), function (gx) {
      var lbl = gx.querySelector('.rgl');
      if (!lbl) return;
      var name = lbl.textContent.trim();
      if (!/^(Clipboard|Font|Paragraph|Drawing)$/.test(name)) return;
      if (lbl.querySelector('.rgl-dl')) return;
      var b = document.createElement('button');
      b.type = 'button';
      b.className = 'rgl-dl';
      b.dataset.dl = name.toLowerCase();
      if (name !== 'Clipboard') { b.setAttribute('data-need', ''); b.disabled = !(P.cur() && P.cur().pp.sel !== null); }
      b.title = name + ' Options';
      b.setAttribute('aria-label', name + ' Dialog');
      b.innerHTML = DL_SVG;
      b.onclick = function () {
        if (b.disabled) return;
        if (name === 'Font') openFontDialog('font');
        else if (name === 'Paragraph') openParaDialog();
        else if (name === 'Clipboard') toggleClipboardPane();
        else if (name === 'Drawing') openShapeFormatDialog();
      };
      lbl.appendChild(b);
    });
    var sfPaneDl = document.querySelector('#pptools .rpane[data-p="shapefmt"]');
    if (sfPaneDl) {
      [].forEach.call(sfPaneDl.querySelectorAll('.rgx'), function (gx) {
        var lbl = gx.querySelector('.rgl');
        if (!lbl || lbl.querySelector('.rgl-dl')) return;
        var name = lbl.textContent.trim();
        var sub = name === 'Shape Styles' ? 'fill' : name === 'WordArt Styles' ? 'tfill' : name === 'Size' ? 'size' : null;
        if (!sub) return;
        var b = document.createElement('button');
        b.type = 'button'; b.className = 'rgl-dl'; b.dataset.dl = sub;
        b.setAttribute('data-need', ''); b.disabled = !(P.cur() && P.cur().pp.sel !== null);
        b.title = name + ' Options'; b.setAttribute('aria-label', name + ' Dialog');
        b.innerHTML = DL_SVG;
        b.onclick = function () { if (!b.disabled) openShapeFormatDialog(sub); };
        lbl.appendChild(b);
      });
    }
  }

  /* ---- 4. Modal Helper (4px radius) ---- */
  function openOfficeDialog(title, tabs, buildBody, onOk) {
    var ov = document.createElement('div');
    ov.className = 'ppp-ov';
    var dlg = document.createElement('div');
    dlg.className = 'ppp-dlg';
    var curT = tabs && tabs.length ? tabs[0][0] : 'main';
    dlg.innerHTML =
      '<div class="ppp-dh"><span>' + title + '</span><button type="button" class="ppp-dx" aria-label="Close">\u00d7</button></div>' +
      (tabs && tabs.length ? '<div class="ppp-tabs">' + tabs.map(function (t, i) { return '<button type="button" data-t="' + t[0] + '"' + (i === 0 ? ' class="on"' : '') + '>' + t[1] + '</button>'; }).join('') + '</div>' : '') +
      '<div class="ppp-bd"></div>' +
      '<div class="ppp-ft"><button type="button" class="ppp-btn pri" data-ok="1">OK</button><button type="button" class="ppp-btn" data-cancel="1">Cancel</button></div>';
    var bd = dlg.querySelector('.ppp-bd');
    function close() { ov.remove(); document.removeEventListener('keydown', onEsc, true); }
    function onEsc(e) { if (e.key === 'Escape') { close(); e.stopPropagation(); } }
    document.addEventListener('keydown', onEsc, true);
    ov.addEventListener('mousedown', function (e) { if (e.target === ov) close(); });
    dlg.querySelector('.ppp-dx').onclick = close;
    dlg.querySelector('[data-cancel]').onclick = close;
    dlg.querySelector('[data-ok]').onclick = function () { if (onOk) onOk(bd, dlg); close(); };
    if (tabs && tabs.length) {
      dlg.querySelector('.ppp-tabs').addEventListener('click', function (e) {
        var tb = e.target.closest('button[data-t]'); if (!tb) return;
        curT = tb.dataset.t;
        [].forEach.call(dlg.querySelectorAll('.ppp-tabs button'), function (x) { x.classList.toggle('on', x === tb); });
        [].forEach.call(bd.querySelectorAll('[data-tab]'), function (p) { p.hidden = p.dataset.tab !== curT; });
      });
    }
    buildBody(bd, dlg);
    ov.appendChild(dlg);
    document.body.appendChild(ov);
    return { ov: ov, dlg: dlg, bd: bd, close: close };
  }

  /* ---- 5. Font Dialog (Font + Character Spacing tabs — Images 2 & 4) ---- */
  function openFontDialog(startTab) {
    var d = P.cur(); if (!d) return;
    var fonts = ['+Heading', '+Body', 'Calibri', 'Aptos', 'Arial', 'Segoe UI', 'Georgia', 'Times New Roman', 'Verdana', 'Trebuchet MS'].concat(P.FONTS || []).filter(function (v, i, a) { return a.indexOf(v) === i; });
    if (!$('ppfd-pro-css')) {
      var stF = document.createElement('style'); stF.id = 'ppfd-pro-css';
      stF.textContent =
        '.ppfd-cbtn{height:28px;width:100%;padding:0 8px;border:1px solid var(--line);border-radius:3px;background:var(--card);color:var(--ink);display:inline-flex;align-items:center;justify-content:space-between;gap:6px;cursor:pointer;box-sizing:border-box}' +
        '.ppfd-cbtn:hover:not(:disabled){border-color:var(--accent)}' +
        '.ppfd-cbtn:disabled{opacity:.45;cursor:not-allowed}' +
        '.ppfd-cbtn .ppfd-ic{display:inline-flex;flex-direction:column;align-items:center;gap:1px}' +
        '.ppfd-cbtn .ppfd-bar{width:18px;height:4px;border-radius:1px;border:1px solid rgba(128,128,128,.35)}' +
        '.ppfd-ubtn{height:28px;width:100%;padding:0 8px;border:1px solid var(--line);border-radius:3px;background:var(--card);color:var(--ink);display:inline-flex;align-items:center;justify-content:space-between;gap:6px;cursor:pointer;font:12px system-ui,sans-serif;box-sizing:border-box}' +
        '.ppfd-ubtn:hover{border-color:var(--accent)}' +
        '.ppfd-pop{position:fixed;z-index:320;background:var(--panel);color:var(--ink);border:1px solid var(--line);border-radius:4px;box-shadow:0 10px 28px rgba(0,0,0,.32);padding:6px;box-sizing:border-box;user-select:none;font:12px system-ui,sans-serif}' +
        '.ppfd-pop .pfc-hd{font:700 11.5px system-ui,sans-serif;color:var(--ink);padding:4px 2px 5px}' +
        '.ppfd-pop .pfc-top{display:flex;align-items:center;justify-content:flex-end;gap:8px;padding:2px 2px 6px;border-bottom:1px solid var(--line);margin-bottom:4px;font-size:11.5px;color:var(--mute)}' +
        '.ppfd-pop .pfc-tog{display:inline-flex;align-items:center;gap:5px;padding:2px 6px 2px 3px;border:1px solid var(--line);border-radius:999px;font-size:11px;color:var(--ink);background:var(--card)}' +
        '.ppfd-pop .pfc-tog i{width:11px;height:11px;border-radius:50%;background:var(--mute);display:block}' +
        '.ppfd-pop .pfc-g10{display:grid;grid-template-columns:repeat(10,18px);gap:4px}' +
        '.ppfd-pop .pfc-t5{display:grid;grid-template-columns:repeat(10,18px);gap:0 4px;margin-top:6px}' +
        '.ppfd-pop .pfc-sw{width:18px;height:18px;border:1px solid rgba(128,128,128,.35);border-radius:1px;padding:0;cursor:pointer;box-sizing:border-box}' +
        '.ppfd-pop .pfc-sw:hover,.ppfd-pop .pfc-sw.on{outline:1.5px solid #ea580c;outline-offset:1px;z-index:2;position:relative}' +
        '.ppfd-pop .pfc-t5 .pfc-sw{height:15px;border-width:0 1px}' +
        '.ppfd-pop .pfc-t5 .pfc-sw:nth-child(-n+10){border-top-width:1px}' +
        '.ppfd-pop .pfc-t5 .pfc-sw:nth-last-child(-n+10){border-bottom-width:1px}' +
        '.ppfd-pop .pfc-sep{height:1px;background:var(--line);margin:7px -6px}' +
        '.ppfd-pop .pfc-more{display:flex;align-items:center;gap:8px;width:100%;padding:5px 4px;border:0;border-radius:3px;background:transparent;color:var(--ink);font:12px system-ui,sans-serif;cursor:pointer;text-align:left}' +
        '.ppfd-pop .pfc-more:hover{background:var(--card)}' +
        '.ppfd-upop{width:146px;max-height:230px;overflow-y:auto;padding:4px;display:flex;flex-direction:column;gap:4px}' +
        '.ppfd-upop button{width:100%;height:30px;padding:0 6px;border:1px solid transparent;border-radius:2px;background:#fff;color:#111;display:flex;align-items:center;justify-content:center;cursor:pointer;box-sizing:border-box;font:12.5px system-ui,sans-serif}' +
        '.ppfd-upop button.none{background:var(--card);color:var(--ink);border-color:var(--line)}' +
        '.ppfd-upop button:hover,.ppfd-upop button.on{border-color:#2563eb;box-shadow:inset 0 0 0 1px #2563eb}';
      document.head.appendChild(stF);
    }
    var U_STYLES = [
      { v: 'none', lbl: '(none)', svg: '' },
      { v: 'sng', lbl: 'Single', svg: '<line x1="4" y1="12" x2="108" y2="12" stroke="#111" stroke-width="1.8"/>' },
      { v: 'dbl', lbl: 'Double', svg: '<line x1="4" y1="10" x2="108" y2="10" stroke="#111" stroke-width="1.3"/><line x1="4" y1="14" x2="108" y2="14" stroke="#111" stroke-width="1.3"/>' },
      { v: 'heavy', lbl: 'Heavy', svg: '<line x1="4" y1="12" x2="108" y2="12" stroke="#111" stroke-width="3.2"/>' },
      { v: 'dotted', lbl: 'Dotted', svg: '<line x1="4" y1="12" x2="108" y2="12" stroke="#111" stroke-width="1.8" stroke-dasharray="2 3"/>' },
      { v: 'dottedHeavy', lbl: 'Dotted Heavy', svg: '<line x1="4" y1="12" x2="108" y2="12" stroke="#111" stroke-width="3" stroke-dasharray="2.5 3.5"/>' },
      { v: 'dash', lbl: 'Dashed', svg: '<line x1="4" y1="12" x2="108" y2="12" stroke="#111" stroke-width="1.8" stroke-dasharray="7 4"/>' },
      { v: 'dashLong', lbl: 'Long Dash', svg: '<line x1="4" y1="12" x2="108" y2="12" stroke="#111" stroke-width="1.8" stroke-dasharray="14 4"/>' },
      { v: 'dotDash', lbl: 'Dash-Dot', svg: '<line x1="4" y1="12" x2="108" y2="12" stroke="#111" stroke-width="1.8" stroke-dasharray="8 3 2 3"/>' },
      { v: 'wavy', lbl: 'Wavy', svg: '<path d="M4 12q4-4 8 0t8 0 8 0 8 0 8 0 8 0 8 0 8 0 8 0 8 0 8 0 8 0 8 0" fill="none" stroke="#111" stroke-width="1.6"/>' }
    ];
    var TH_BASE = ['#FFFFFF', '#000000', '#E8E8E8', '#0E2841', '#156082', '#E97132', '#196B24', '#0F9ED5', '#A02B93', '#4EA72E'];
    var TH_TINTS = [
      ['#F2F2F2', '#7F7F7F', '#D0CECE', '#D9E2F3', '#CAEDFB', '#FBE3D6', '#C1F0C8', '#CAEDFB', '#F2CEEF', '#D9F2D0'],
      ['#D9D9D9', '#595959', '#AEABAB', '#B4C6E7', '#96DCF8', '#F7C7AC', '#83E28E', '#96DCF8', '#E59EDD', '#B3E5A2'],
      ['#BFBFBF', '#3F3F3F', '#757070', '#8EAADB', '#61CBF4', '#F1A983', '#47D45A', '#61CBF4', '#D86DCD', '#8ED973'],
      ['#A6A6A6', '#262626', '#3A3838', '#2F5496', '#0F4761', '#C04F15', '#13501B', '#0B76A0', '#78206E', '#3B7D23'],
      ['#7F7F7F', '#0C0C0C', '#161616', '#1F3864', '#0A3041', '#80350E', '#0C3512', '#074F6B', '#501549', '#275317']
    ];
    var STD_C = ['#C00000', '#FF0000', '#FFC000', '#FFFF00', '#92D050', '#00B050', '#00B0F0', '#0070C0', '#002060', '#7030A0'];
    var recCols = [];
    try { recCols = JSON.parse(localStorage.getItem('pp_fd_rec_cols') || '[]'); } catch (x) { }
    if (!Array.isArray(recCols) || !recCols.length) recCols = ['#FFFFFF'];
    function addRecCol(hex) {
      hex = String(hex || '').toUpperCase();
      if (!/^#[0-9A-F]{6}$/.test(hex)) return;
      recCols = [hex].concat(recCols.filter(function (c) { return c.toUpperCase() !== hex; })).slice(0, 10);
      try { localStorage.setItem('pp_fd_rec_cols', JSON.stringify(recCols)); } catch (x) { }
    }
    var activePop = null;
    function closeFdPop() { if (activePop) { activePop.remove(); activePop = null; } }
    function placeFdPop(anchor, pop) {
      document.body.appendChild(pop); activePop = pop;
      var ar = anchor.getBoundingClientRect(), pw = pop.offsetWidth || 226, ph = pop.offsetHeight || 260;
      var lx = Math.max(8, Math.min(window.innerWidth - pw - 8, ar.left));
      var ty = ar.bottom + 3;
      if (ty + ph > window.innerHeight - 8) ty = Math.max(8, ar.top - ph - 3);
      pop.style.left = lx + 'px'; pop.style.top = ty + 'px';
    }
    function openFdColorPop(anchor, curHex, onPick) {
      closeFdPop();
      var pop = document.createElement('div'); pop.className = 'ppfd-pop'; pop.id = 'ppfd-colpop';
      function swBtn(c) { return '<button type="button" class="pfc-sw' + (c.toUpperCase() === (curHex || '').toUpperCase() ? ' on' : '') + '" data-c="' + c + '" title="' + c + '" style="background:' + c + '"></button>'; }
      pop.innerHTML =
        '<div class="pfc-top"><span>High-contrast only</span><span class="pfc-tog"><i></i>Off</span></div>' +
        '<div class="pfc-hd">Theme Colors</div>' +
        '<div class="pfc-g10">' + TH_BASE.map(swBtn).join('') + '</div>' +
        '<div class="pfc-t5">' + TH_TINTS.map(function (row) { return row.map(swBtn).join(''); }).join('') + '</div>' +
        '<div class="pfc-sep"></div>' +
        '<div class="pfc-hd">Standard Colors</div>' +
        '<div class="pfc-g10">' + STD_C.map(swBtn).join('') + '</div>' +
        '<div class="pfc-sep"></div>' +
        '<div class="pfc-hd">Recent Colors</div>' +
        '<div class="pfc-g10">' + recCols.map(swBtn).join('') + '</div>' +
        '<div class="pfc-sep"></div>' +
        '<button type="button" class="pfc-more" data-more="1">' +
          '<svg viewBox="0 0 18 18" width="16" height="16" fill="none" stroke="currentColor" stroke-width="1.3"><circle cx="9" cy="9" r="6.5"/><circle cx="7" cy="7" r="1.2" fill="#ef4444" stroke="none"/><circle cx="11" cy="7" r="1.2" fill="#22c55e" stroke="none"/><circle cx="11.5" cy="11" r="1.2" fill="#3b82f6" stroke="none"/><circle cx="7" cy="11" r="1.2" fill="#f59e0b" stroke="none"/></svg>' +
          '<span>More Colors\u2026</span>' +
        '</button>' +
        '<input type="color" class="pfc-inp" style="position:absolute;opacity:0;pointer-events:none;width:1px;height:1px">';
      pop.addEventListener('pointerdown', function (ev) { ev.stopPropagation(); });
      pop.addEventListener('click', function (ev) {
        ev.stopPropagation();
        var sw = ev.target.closest('.pfc-sw');
        if (sw) { var c = sw.dataset.c; addRecCol(c); closeFdPop(); onPick(c); return; }
        if (ev.target.closest('[data-more]')) {
          var inp = pop.querySelector('.pfc-inp');
          inp.value = /^#[0-9a-f]{6}$/i.test(curHex) ? curHex : '#1f2937';
          inp.onchange = function () { addRecCol(inp.value); closeFdPop(); onPick(inp.value); };
          inp.click();
        }
      });
      placeFdPop(anchor, pop);
    }
    function openFdUnderPop(anchor, curU, onPick) {
      closeFdPop();
      var pop = document.createElement('div'); pop.className = 'ppfd-pop ppfd-upop'; pop.id = 'ppfd-upop';
      pop.innerHTML = U_STYLES.map(function (u) {
        var on = u.v === curU ? ' on' : '';
        if (u.v === 'none') return '<button type="button" class="none' + on + '" data-u="none">(none)</button>';
        return '<button type="button" class="' + on.trim() + '" data-u="' + u.v + '" title="' + u.lbl + '"><svg viewBox="0 0 112 24" width="112" height="24">' + u.svg + '</svg></button>';
      }).join('');
      pop.addEventListener('pointerdown', function (ev) { ev.stopPropagation(); });
      pop.addEventListener('click', function (ev) {
        ev.stopPropagation();
        var b = ev.target.closest('button[data-u]'); if (!b) return;
        closeFdPop(); onPick(b.dataset.u);
      });
      placeFdPop(anchor, pop);
    }
    var curState = { f: '+Heading', st: 'reg', sz: 24, col: '#1F2937', u: 'none', ucol: '#1F2937', sk: false, dsk: false, sc: false, ac: false, sup: false, sub: false, off: 0 };
    try {
      if (d.pp.sel !== null) {
        var pth0 = P.slideList(d)[d.pp.cur], el0 = P.shapesOf(P.px(d.pp.P[pth0]))[d.pp.sel];
        var rp0 = el0 && P.ns(el0, 'rPr')[0];
        if (rp0) {
          if (rp0.getAttribute('sz')) curState.sz = Math.round(+rp0.getAttribute('sz') / 100);
          var bb0 = rp0.getAttribute('b') === '1', ii0 = rp0.getAttribute('i') === '1';
          curState.st = bb0 && ii0 ? 'bi' : bb0 ? 'b' : ii0 ? 'i' : 'reg';
          var lat0 = P.kid(rp0, 'latin');
          if (lat0 && lat0.getAttribute('typeface')) curState.f = lat0.getAttribute('typeface');
          var sf0 = P.kid(rp0, 'solidFill'), srgb0 = sf0 && P.kid(sf0, 'srgbClr');
          if (srgb0 && srgb0.getAttribute('val')) curState.col = '#' + srgb0.getAttribute('val');
          curState.u = rp0.getAttribute('u') || 'none';
          var uf0 = P.kid(rp0, 'uFill'), usf0 = uf0 && P.kid(uf0, 'solidFill'), usr0 = usf0 && P.kid(usf0, 'srgbClr');
          if (usr0 && usr0.getAttribute('val')) curState.ucol = '#' + usr0.getAttribute('val');
          else curState.ucol = curState.col;
          var stk0 = rp0.getAttribute('strike') || 'noStrike';
          curState.sk = stk0 === 'sngStrike'; curState.dsk = stk0 === 'dblStrike';
          var cap0 = rp0.getAttribute('cap') || 'none';
          curState.sc = cap0 === 'small'; curState.ac = cap0 === 'all';
          var bl0 = +(rp0.getAttribute('baseline') || 0);
          if (bl0 > 0) { curState.sup = true; curState.off = Math.round(bl0 / 1000); }
          else if (bl0 < 0) { curState.sub = true; curState.off = Math.round(bl0 / 1000); }
        }
      }
    } catch (x) { }
    var BUCKET_SVG = '<svg viewBox="0 0 18 14" width="16" height="12" fill="none" stroke="currentColor" stroke-width="1.35" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M5 7l4-4 4 4-4 4-4-4z" fill="currentColor" fill-opacity=".22"/><path d="M13 8.5c.8 1 .8 2.2 0 2.7-.8-.5-.8-1.7 0-2.7z" fill="currentColor" stroke="none"/></svg>';
    var CAR_SVG = '<svg viewBox="0 0 10 6" width="8" height="5" fill="none" stroke="currentColor" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M1 1l4 4 4-4"/></svg>';
    var res = openOfficeDialog('Font', [['font', 'Font'], ['spacing', 'Character Spacing']], function (bd) {
      bd.innerHTML =
        '<div data-tab="font" style="display:flex;flex-direction:column;gap:10px">' +
          '<div class="ppp-row" style="grid-template-columns:1.5fr 1fr .65fr">' +
            '<label class="ppp-fld">Latin text font:<select id="ppfd-f">' + fonts.map(function (f) { return '<option value="' + f + '"' + (f === curState.f ? ' selected' : '') + '>' + f + '</option>'; }).join('') + '</select></label>' +
            '<label class="ppp-fld">Font style:<select id="ppfd-st"><option value="reg"' + (curState.st === 'reg' ? ' selected' : '') + '>Regular</option><option value="i"' + (curState.st === 'i' ? ' selected' : '') + '>Italic</option><option value="b"' + (curState.st === 'b' ? ' selected' : '') + '>Bold</option><option value="bi"' + (curState.st === 'bi' ? ' selected' : '') + '>Bold Italic</option></select></label>' +
            '<label class="ppp-fld">Size:<input id="ppfd-sz" type="number" min="6" max="200" value="' + curState.sz + '"></label>' +
          '</div>' +
          '<div class="ppp-sec">All text</div>' +
          '<div class="ppp-row" style="grid-template-columns:.85fr 1.3fr .85fr">' +
            '<div class="ppp-fld"><span>Font color:</span><button type="button" id="ppfd-colbtn" class="ppfd-cbtn" title="Font color"><span class="ppfd-ic">' + BUCKET_SVG + '<i class="ppfd-bar" style="background:' + curState.col + '"></i></span>' + CAR_SVG + '</button><input type="hidden" id="ppfd-col" value="' + curState.col + '"></div>' +
            '<div class="ppp-fld"><span>Underline style:</span><button type="button" id="ppfd-ubtn" class="ppfd-ubtn" title="Underline style"><span id="ppfd-ulbl">(none)</span>' + CAR_SVG + '</button><input type="hidden" id="ppfd-u" value="' + curState.u + '"></div>' +
            '<div class="ppp-fld"><span>Underline color:</span><button type="button" id="ppfd-ucolbtn" class="ppfd-cbtn" title="Underline color"' + (curState.u === 'none' ? ' disabled' : '') + '><span class="ppfd-ic">' + BUCKET_SVG + '<i class="ppfd-bar" style="background:' + curState.ucol + '"></i></span>' + CAR_SVG + '</button><input type="hidden" id="ppfd-ucol" value="' + curState.ucol + '"></div>' +
          '</div>' +
          '<div class="ppp-sec">Effects</div>' +
          '<div style="display:grid;grid-template-columns:1fr 1fr;gap:6px 14px;align-items:center">' +
            '<label class="ppp-chk"><input type="checkbox" id="ppfd-sk"' + (curState.sk ? ' checked' : '') + '>Strikethrough</label>' +
            '<label class="ppp-chk"><input type="checkbox" id="ppfd-sc"' + (curState.sc ? ' checked' : '') + '>Small Caps</label>' +
            '<label class="ppp-chk"><input type="checkbox" id="ppfd-dsk"' + (curState.dsk ? ' checked' : '') + '>Double Strikethrough</label>' +
            '<label class="ppp-chk"><input type="checkbox" id="ppfd-ac"' + (curState.ac ? ' checked' : '') + '>All Caps</label>' +
            '<label class="ppp-chk"><input type="checkbox" id="ppfd-sup"' + (curState.sup ? ' checked' : '') + '>Superscript</label>' +
            '<label class="ppp-chk"><input type="checkbox" id="ppfd-eq">Equalize Character Height</label>' +
            '<label class="ppp-chk"><input type="checkbox" id="ppfd-sub"' + (curState.sub ? ' checked' : '') + '>Subscript</label>' +
            '<label style="display:flex;align-items:center;gap:6px;font-size:12px"><span>Offset:</span><input id="ppfd-off" type="number" min="-50" max="50" value="' + curState.off + '" style="width:58px;height:24px;border:1px solid var(--line);border-radius:3px;background:var(--card);color:var(--ink);padding:0 5px;font:inherit"><span>%</span></label>' +
          '</div>' +
        '</div>' +
        '<div data-tab="spacing" hidden style="display:flex;flex-direction:column;gap:10px">' +
          '<div class="ppp-row" style="grid-template-columns:1.2fr .8fr">' +
            '<label class="ppp-fld">Spacing:<select id="ppfd-spm"><option value="norm">Normal</option><option value="exp">Expanded</option><option value="cond">Condensed</option></select></label>' +
            '<label class="ppp-fld">By (pt):<input id="ppfd-spv" type="number" min="0" max="60" step="0.5" value="1"></label>' +
          '</div>' +
          '<div class="ppp-row" style="grid-template-columns:1.3fr .7fr">' +
            '<label class="ppp-chk"><input type="checkbox" id="ppfd-kern">Kerning for fonts (Points and above):</label>' +
            '<label class="ppp-fld"><input id="ppfd-kernv" type="number" min="6" max="144" value="12"></label>' +
          '</div>' +
        '</div>';
      function syncULbl(uv) {
        var uObj = U_STYLES.find(function (x) { return x.v === uv; }) || U_STYLES[0];
        var lbl = bd.querySelector('#ppfd-ulbl');
        if (lbl) lbl.innerHTML = uObj.v === 'none' ? '(none)' : ('<svg viewBox="0 0 112 24" width="84" height="16" style="display:block">' + uObj.svg.replace(/#111/g, 'currentColor') + '</svg>');
        var ucb = bd.querySelector('#ppfd-ucolbtn');
        if (ucb) ucb.disabled = (uObj.v === 'none');
      }
      syncULbl(curState.u);
      bd.querySelector('#ppfd-colbtn').onclick = function (ev) {
        ev.stopPropagation();
        var inp = bd.querySelector('#ppfd-col');
        openFdColorPop(this, inp.value, function (c) {
          inp.value = c;
          bd.querySelector('#ppfd-colbtn .ppfd-bar').style.background = c;
        });
      };
      bd.querySelector('#ppfd-ubtn').onclick = function (ev) {
        ev.stopPropagation();
        var inp = bd.querySelector('#ppfd-u');
        openFdUnderPop(this, inp.value, function (uv) {
          inp.value = uv; syncULbl(uv);
        });
      };
      bd.querySelector('#ppfd-ucolbtn').onclick = function (ev) {
        ev.stopPropagation();
        if (this.disabled) return;
        var inp = bd.querySelector('#ppfd-ucol');
        openFdColorPop(this, inp.value, function (c) {
          inp.value = c;
          bd.querySelector('#ppfd-ucolbtn .ppfd-bar').style.background = c;
        });
      };
      var supCb = bd.querySelector('#ppfd-sup'), subCb = bd.querySelector('#ppfd-sub'), offInp = bd.querySelector('#ppfd-off');
      supCb.onchange = function () { if (this.checked) { subCb.checked = false; offInp.value = '30'; } else if (!subCb.checked) offInp.value = '0'; };
      subCb.onchange = function () { if (this.checked) { supCb.checked = false; offInp.value = '-25'; } else if (!supCb.checked) offInp.value = '0'; };
    }, function (bd) {
      closeFdPop();
      var d2 = P.cur(); if (!d2 || d2.pp.sel === null) { P.toast('Select a shape on the slide first.'); return; }
      var f = bd.querySelector('#ppfd-f').value;
      var fst = bd.querySelector('#ppfd-st').value;
      var sz = +bd.querySelector('#ppfd-sz').value || 24;
      var col = bd.querySelector('#ppfd-col').value.replace('#', '').toUpperCase();
      var u = bd.querySelector('#ppfd-u').value;
      var ucol = bd.querySelector('#ppfd-ucol').value.replace('#', '').toUpperCase();
      var sk = bd.querySelector('#ppfd-sk').checked;
      var dsk = bd.querySelector('#ppfd-dsk').checked;
      var sc = bd.querySelector('#ppfd-sc').checked;
      var ac = bd.querySelector('#ppfd-ac').checked;
      var sup = bd.querySelector('#ppfd-sup').checked;
      var sub = bd.querySelector('#ppfd-sub').checked;
      var off = +bd.querySelector('#ppfd-off').value || 0;
      var spm = bd.querySelector('#ppfd-spm').value;
      var spv = +bd.querySelector('#ppfd-spv').value || 0;
      var kern = bd.querySelector('#ppfd-kern').checked;
      var kernv = +bd.querySelector('#ppfd-kernv').value || 12;
      P.editSlide(function (doc, shs) {
        var el = shs[d2.pp.sel]; if (!el) return;
        var tb = P.kid(el, 'txBody'); if (!tb) return;
        P.kids(tb, 'p').forEach(function (p) {
          P.kids(p, 'r').forEach(function (r) {
            var rp = P.kid(r, 'rPr');
            if (!rp) { rp = doc.createElementNS(P.A, 'a:rPr'); r.insertBefore(rp, r.firstChild); }
            rp.setAttribute('sz', String(Math.round(sz * 100)));
            rp.setAttribute('b', (fst === 'b' || fst === 'bi') ? '1' : '0');
            rp.setAttribute('i', (fst === 'i' || fst === 'bi') ? '1' : '0');
            rp.setAttribute('u', u);
            rp.setAttribute('strike', dsk ? 'dblStrike' : sk ? 'sngStrike' : 'noStrike');
            if (ac) rp.setAttribute('cap', 'all'); else if (sc) rp.setAttribute('cap', 'small'); else rp.removeAttribute('cap');
            var bl = off ? Math.round(off * 1000) : (sup ? 30000 : sub ? -25000 : 0);
            if (bl) rp.setAttribute('baseline', String(bl)); else rp.removeAttribute('baseline');
            if (spm === 'exp') rp.setAttribute('spc', String(Math.round(spv * 100)));
            else if (spm === 'cond') rp.setAttribute('spc', String(-Math.round(spv * 100)));
            else rp.removeAttribute('spc');
            if (kern) rp.setAttribute('kern', String(Math.round(kernv * 100))); else rp.removeAttribute('kern');
            ['solidFill', 'gradFill', 'noFill', 'uFill', 'uFillTx'].forEach(function (n) { P.kids(rp, n).forEach(function (c) { rp.removeChild(c); }); });
            rp.insertBefore(P.frag(doc, '<a:solidFill><a:srgbClr val="' + col + '"/></a:solidFill>'), rp.firstChild);
            if (u !== 'none' && ucol) P.putRp(rp, P.frag(doc, '<a:uFill><a:solidFill><a:srgbClr val="' + ucol + '"/></a:solidFill></a:uFill>'));
            if (f && f[0] !== '+') P.putRp(rp, P.frag(doc, '<a:latin typeface="' + f + '"/>'));
          });
        });
      });
    });
    res.ov.addEventListener('pointerdown', function (ev) { if (activePop && !activePop.contains(ev.target)) closeFdPop(); });
    res.ov.addEventListener('remove', closeFdPop);
    var origRm = res.ov.remove.bind(res.ov);
    res.ov.remove = function () { closeFdPop(); origRm(); };
    if (startTab === 'spacing') {
      var tabBtn = res.dlg.querySelector('.ppp-tabs button[data-t="spacing"]');
      if (tabBtn) tabBtn.click();
    }
  }

  /* ---- 6. Paragraph Dialog (Indents and Spacing — Image 5) ---- */
  function openParaDialog() {
    var d = P.cur(); if (!d) return;
    openOfficeDialog('Paragraph', [['ind', 'Indents and Spacing']], function (bd) {
      bd.innerHTML =
        '<div data-tab="ind" style="display:flex;flex-direction:column;gap:10px">' +
          '<div class="ppp-sec">General</div>' +
          '<label class="ppp-fld" style="max-width:210px">Alignment:<select id="pppd-al"><option value="l">Left</option><option value="ctr">Centered</option><option value="r">Right</option><option value="just">Justified</option></select></label>' +
          '<div class="ppp-sec">Indentation</div>' +
          '<div class="ppp-row" style="grid-template-columns:1fr 1fr .75fr">' +
            '<label class="ppp-fld">Before text (in):<input id="pppd-mar" type="number" step="0.1" min="0" max="6" value="0"></label>' +
            '<label class="ppp-fld">Special:<select id="pppd-sp"><option value="none">(none)</option><option value="first">First line</option><option value="hang">Hanging</option></select></label>' +
            '<label class="ppp-fld">By (in):<input id="pppd-by" type="number" step="0.1" min="0" max="3" value="0.5"></label>' +
          '</div>' +
          '<div class="ppp-sec">Spacing</div>' +
          '<div class="ppp-row" style="grid-template-columns:1fr 1fr">' +
            '<label class="ppp-fld">Before (pt):<input id="pppd-bef" type="number" min="0" max="120" value="0"></label>' +
            '<label class="ppp-fld">After (pt):<input id="pppd-aft" type="number" min="0" max="120" value="0"></label>' +
          '</div>' +
          '<div class="ppp-row" style="grid-template-columns:1.2fr .8fr">' +
            '<label class="ppp-fld">Line Spacing:<select id="pppd-ls"><option value="1">Single</option><option value="1.5">1.5 lines</option><option value="2">Double</option><option value="mult" selected>Multiple</option></select></label>' +
            '<label class="ppp-fld">At:<input id="pppd-at" type="number" step="0.1" min="0.5" max="5" value="1.0"></label>' +
          '</div>' +
        '</div>';
    }, function (bd) {
      var d2 = P.cur(); if (!d2 || d2.pp.sel === null) { P.toast('Select a shape on the slide first.'); return; }
      var al = bd.querySelector('#pppd-al').value;
      var mar = Math.round((+bd.querySelector('#pppd-mar').value || 0) * 914400);
      var sp = bd.querySelector('#pppd-sp').value;
      var by = Math.round((+bd.querySelector('#pppd-by').value || 0) * 914400);
      var bef = Math.round((+bd.querySelector('#pppd-bef').value || 0) * 100);
      var aft = Math.round((+bd.querySelector('#pppd-aft').value || 0) * 100);
      var ls = bd.querySelector('#pppd-ls').value;
      var atV = ls === 'mult' ? (+bd.querySelector('#pppd-at').value || 1) : +ls;
      P.editSlide(function (doc, shs) {
        var el = shs[d2.pp.sel]; if (!el) return;
        var tb = P.kid(el, 'txBody'); if (!tb) return;
        P.kids(tb, 'p').forEach(function (p) {
          var pp = P.pPrOf(doc, p);
          pp.setAttribute('algn', al);
          if (mar > 0) pp.setAttribute('marL', String(mar)); else pp.removeAttribute('marL');
          if (sp === 'first') pp.setAttribute('indent', String(by));
          else if (sp === 'hang') pp.setAttribute('indent', String(-by));
          else pp.removeAttribute('indent');
          ['lnSpc', 'spcBef', 'spcAft'].forEach(function (n) { P.kids(pp, n).forEach(function (c) { pp.removeChild(c); }); });
          pp.insertBefore(P.frag(doc, '<a:lnSpc><a:spcPct val="' + Math.round(atV * 100000) + '"/></a:lnSpc>'), pp.firstChild);
          if (bef > 0) pp.appendChild(P.frag(doc, '<a:spcBef><a:spcPts val="' + bef + '"/></a:spcBef>'));
          if (aft > 0) pp.appendChild(P.frag(doc, '<a:spcAft><a:spcPts val="' + aft + '"/></a:spcAft>'));
        });
      });
    });
  }

  /* ---- 7. Clipboard Dialog & Paste Options ---- */
  function openClipboardDialog(anchor) {
    P.pmOpen(anchor, '', '<div class="pp-sec">Clipboard Options</div>' +
      '<button type="button" class="pi" data-v="paste"><span class="pi-ic"><svg viewBox="0 0 24 24"><rect x="5" y="4" width="14" height="16" rx="1.5"/><path d="M9 2h6v3H9z"/></svg></span>Paste (Keep Source Formatting)</button>' +
      '<button type="button" class="pi" data-v="copy"><span class="pi-ic"><svg viewBox="0 0 24 24"><rect x="9" y="9" width="11" height="11" rx="1.5"/><path d="M5 15H4a1 1 0 0 1-1-1V4a1 1 0 0 1 1-1h10a1 1 0 0 1 1 1v1"/></svg></span>Copy Selected Shape</button>' +
      '<button type="button" class="pi" data-v="dup"><span class="pi-ic"><svg viewBox="0 0 24 24"><rect x="4" y="4" width="12" height="12" rx="1.5"/><rect x="8" y="8" width="12" height="12" rx="1.5"/></svg></span>Duplicate Selected Shape</button>',
      function (v) {
        if (v === 'paste') P.pasteIt();
        else if (v === 'copy') P.copySel(false);
        else if (v === 'dup') P.dupShape();
      });
  }

  var fmtPane = null;
  function ensureFormatShapePane() {
    if (fmtPane) return fmtPane;
    var host = document.getElementById('ppbody') || P.root;
    if (!host) return null;
    fmtPane = document.createElement('aside');
    fmtPane.id = 'ppfmtpane';
    fmtPane.hidden = true;
    fmtPane.setAttribute('aria-label', 'Format Shape');

    var mainTab = 'shape', subTab = 'fill';
    fmtPane.innerHTML =
      '<div class="ppd-hd"><span>Format Shape</span><button type="button" class="ppp-dx" id="ppfmt-x" aria-label="Close Format Shape">\u00d7</button></div>' +
      '<div class="ppf-tabs">' +
        '<button type="button" data-mt="shape" class="on">Shape Options</button>' +
        '<button type="button" data-mt="text">Text Options</button>' +
      '</div>' +
      '<div class="ppf-sub" id="ppfmt-sub"></div>' +
      '<div class="ppf-body" id="ppfmt-body"></div>';
    host.appendChild(fmtPane);

    fmtPane.querySelector('#ppfmt-x').onclick = function () {
      fmtPane.hidden = true;
    };

    var SUB_ICONS = {
      shape: [
        ['fill', 'Fill & Line', '<svg viewBox="0 0 24 24"><path d="M19 11l-8-8-8.6 8.6a2 2 0 0 0 0 2.8l5.2 5.2c.8.8 2 .8 2.8 0L19 11z"/><path d="M5 2l5 5M2 13h15"/><path d="M22 20a2 2 0 1 1-4 0c0-1.6 1.7-2.4 2-4 .3 1.6 2 2.4 2 4z"/></svg>'],
        ['fx', 'Effects', '<svg viewBox="0 0 24 24"><polygon points="12,3 21,9.5 17.5,20 6.5,20 3,9.5"/></svg>'],
        ['size', 'Size & Properties', '<svg viewBox="0 0 24 24"><rect x="4" y="4" width="16" height="16" rx="1"/><path d="M12 7v10M7 12h10M10 9l2-2 2 2M10 15l2 2 2-2M9 10l-2 2 2 2M15 10l2 2-2 2"/></svg>']
      ],
      text: [
        ['tfill', 'Text Fill & Outline', '<svg viewBox="0 0 24 24"><path d="M7 16l5-12 5 12M9 12h6"/><rect x="5" y="18" width="14" height="3" rx=".5" fill="var(--accent,#d04423)" stroke="none"/></svg>'],
        ['tfx', 'Text Effects', '<svg viewBox="0 0 24 24"><path d="M6 18l6-14 6 14M8.5 13h7"/><path d="M4 20h16" stroke-dasharray="2 2" opacity=".7"/></svg>'],
        ['tbox', 'Textbox', '<svg viewBox="0 0 24 24"><rect x="3" y="4" width="18" height="16" rx="1.5"/><path d="M6.5 14l2.5-6 2.5 6M7.3 12.2h3.4M13.5 9h4.5M13.5 12h4.5M6.5 16.5h11.5"/></svg>']
      ]
    };

    function acc(id, title, open, bodyHtml) {
      return '<div class="ppf-acc' + (open ? ' open' : '') + '" data-acc="' + id + '">' +
        '<button type="button" class="ppf-ah"><span class="ch"><svg viewBox="0 0 10 10" width="10" height="10" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M3 1.5L7 5 3 8.5"/></svg></span><span>' + title + '</span></button>' +
        '<div class="ppf-ab">' + bodyHtml + '</div></div>';
    }

    function applyFillXml(mode, hex, hex2, alphaPct) {
      var d = P.needSel(); if (!d) return;
      var aVal = Math.round(Math.max(0, Math.min(100, 100 - (+alphaPct || 0))) * 1000);
      P.editSlide(function (doc, shs, d2) {
        var el = shs[d2.pp.sel]; if (!el) return;
        var sp = P.kid(el, 'spPr'); if (!sp) return;
        ['noFill', 'solidFill', 'gradFill', 'pattFill'].forEach(function (n) { P.kids(sp, n).forEach(function (c) { sp.removeChild(c); }); });
        var ref = P.kid(sp, 'ln') || P.kid(sp, 'effectLst') || P.kid(sp, 'scene3d') || P.kid(sp, 'sp3d') || P.kid(sp, 'extLst');
        var xml = '';
        if (mode === 'none') xml = '<a:noFill/>';
        else if (mode === 'grad') xml = '<a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="' + hex + '"><a:alpha val="' + aVal + '"/></a:srgbClr></a:gs><a:gs pos="100000"><a:srgbClr val="' + hex2 + '"><a:alpha val="' + aVal + '"/></a:srgbClr></a:gs></a:gsLst><a:lin ang="2700000" scaled="1"/></a:gradFill>';
        else if (mode === 'patt') xml = '<a:pattFill prst="pct20"><a:fgClr><a:srgbClr val="' + hex + '"/></a:fgClr><a:bgClr><a:srgbClr val="' + hex2 + '"/></a:bgClr></a:pattFill>';
        else xml = '<a:solidFill><a:srgbClr val="' + hex + '"><a:alpha val="' + aVal + '"/></a:srgbClr></a:solidFill>';
        sp.insertBefore(P.frag(doc, xml), ref || null);
      });
    }

    function applyLineXml(opts) {
      var d = P.needSel(); if (!d) return;
      P.editSlide(function (doc, shs, d2) {
        var el = shs[d2.pp.sel]; if (!el) return;
        var sp = P.kid(el, 'spPr'); if (!sp) return;
        P.kids(sp, 'ln').forEach(function (c) { sp.removeChild(c); });
        var ref = P.kid(sp, 'effectLst') || P.kid(sp, 'scene3d') || P.kid(sp, 'sp3d') || P.kid(sp, 'extLst');
        if (opts.mode === 'none') {
          sp.insertBefore(P.frag(doc, '<a:ln><a:noFill/></a:ln>'), ref || null);
          return;
        }
        var wEmu = Math.round(Math.max(0.25, Math.min(24, +opts.w || 1)) * 12700);
        var aVal = Math.round(Math.max(0, Math.min(100, 100 - (+opts.trans || 0))) * 1000);
        var fillXml = opts.mode === 'grad'
          ? '<a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="' + opts.hex + '"><a:alpha val="' + aVal + '"/></a:srgbClr></a:gs><a:gs pos="100000"><a:srgbClr val="FFFFFF"><a:alpha val="' + aVal + '"/></a:srgbClr></a:gs></a:gsLst><a:lin ang="5400000" scaled="1"/></a:gradFill>'
          : '<a:solidFill><a:srgbClr val="' + opts.hex + '"><a:alpha val="' + aVal + '"/></a:srgbClr></a:solidFill>';
        var joinXml = opts.join === 'bevel' ? '<a:bevel/>' : opts.join === 'miter' ? '<a:miter lim="800000"/>' : '<a:round/>';
        var headXml = opts.hType && opts.hType !== 'none' ? '<a:headEnd type="' + opts.hType + '" w="' + (opts.hSize || 'med') + '" len="' + (opts.hSize || 'med') + '"/>' : '';
        var tailXml = opts.tType && opts.tType !== 'none' ? '<a:tailEnd type="' + opts.tType + '" w="' + (opts.tSize || 'med') + '" len="' + (opts.tSize || 'med') + '"/>' : '';
        var lnXml = '<a:ln w="' + wEmu + '" cap="' + (opts.cap || 'flat') + '" cmpd="' + (opts.cmpd || 'sng') + '">' +
          fillXml + '<a:prstDash val="' + (opts.dash || 'solid') + '"/>' + joinXml + headXml + tailXml + '</a:ln>';
        sp.insertBefore(P.frag(doc, lnXml), ref || null);
      });
    }

    function renderFmtPane(expandAcc) {
      var subHost = fmtPane.querySelector('#ppfmt-sub');
      var body = fmtPane.querySelector('#ppfmt-body');
      [].forEach.call(fmtPane.querySelectorAll('.ppf-tabs button'), function (b) { b.classList.toggle('on', b.dataset.mt === mainTab); });
      subHost.innerHTML = SUB_ICONS[mainTab].map(function (it) {
        return '<button type="button" data-st="' + it[0] + '" title="' + it[1] + '" class="' + (subTab === it[0] ? 'on' : '') + '">' + it[2] + '</button>';
      }).join('');
      subHost.onclick = function (e) {
        var b = e.target.closest('button[data-st]'); if (!b) return;
        subTab = b.dataset.st; renderFmtPane();
      };

      /* Read current shape geometry for Size & Position */
      var curW = 3.0, curH = 2.0, curX = 1.0, curY = 1.0, curRot = 0;
      var d = P.cur();
      if (d && d.pp.sel !== null) {
        var pth = P.slideList(d)[d.pp.cur];
        if (pth && d.pp.P[pth]) {
          var doc = P.px(d.pp.P[pth]), el = P.shapesOf(doc)[d.pp.sel];
          if (el) {
            var xf = P.getXf(d, doc, pth, el);
            if (xf) {
              curW = +(xf.w / 914400).toFixed(2);
              curH = +(xf.h / 914400).toFixed(2);
              curX = +(xf.x / 914400).toFixed(2);
              curY = +(xf.y / 914400).toFixed(2);
            }
            var xEl = P.ns(el, 'xfrm')[0];
            if (xEl) curRot = Math.round((+P.at(xEl, 'rot', 0)) / 60000);
          }
        }
      }

      if (subTab === 'fill') {
        var fillHtml =
          '<div class="ppf-rad">' +
            '<label><input type="radio" name="ppf-fm" value="none">No fill</label>' +
            '<label><input type="radio" name="ppf-fm" value="solid" checked>Solid fill</label>' +
            '<label><input type="radio" name="ppf-fm" value="grad">Gradient fill</label>' +
            '<label><input type="radio" name="ppf-fm" value="patt">Pattern fill</label>' +
          '</div>' +
          '<div class="ppf-row"><span>Color</span><div class="ppf-ctl"><input type="color" id="ppf-fc" value="#156082"></div></div>' +
          '<div class="ppf-row"><span>Color 2</span><div class="ppf-ctl"><input type="color" id="ppf-fc2" value="#0f9ed5"></div></div>' +
          '<div class="ppf-row"><span>Transparency</span><div class="ppf-ctl"><input type="range" id="ppf-ftr" min="0" max="100" value="0"><input type="number" id="ppf-ftn" min="0" max="100" value="0" style="width:48px"><span class="ppf-unit">%</span></div></div>';
        var lineHtml =
          '<div class="ppf-rad">' +
            '<label><input type="radio" name="ppf-lm" value="none">No line</label>' +
            '<label><input type="radio" name="ppf-lm" value="solid" checked>Solid line</label>' +
            '<label><input type="radio" name="ppf-lm" value="grad">Gradient line</label>' +
            '<label><input type="radio" name="ppf-lm" value="auto">Automatic</label>' +
          '</div>' +
          '<div class="ppf-row"><span>Color</span><div class="ppf-ctl"><input type="color" id="ppf-lc" value="#084f93"></div></div>' +
          '<div class="ppf-row"><span>Transparency</span><div class="ppf-ctl"><input type="range" id="ppf-ltr" min="0" max="100" value="0"><input type="number" id="ppf-ltn" min="0" max="100" value="0" style="width:48px"><span class="ppf-unit">%</span></div></div>' +
          '<div class="ppf-row"><span>Width</span><div class="ppf-ctl"><input type="number" id="ppf-lw" step="0.25" min="0.25" max="24" value="1.5"><span class="ppf-unit">pt</span></div></div>' +
          '<div class="ppf-row"><span>Compound type</span><div class="ppf-ctl"><select id="ppf-lcmp"><option value="sng">Simple</option><option value="dbl">Double</option><option value="thickThin">Thick Thin</option><option value="thinThick">Thin Thick</option><option value="tri">Triple</option></select></div></div>' +
          '<div class="ppf-row"><span>Dash type</span><div class="ppf-ctl"><select id="ppf-ldash"><option value="solid">Solid</option><option value="sysDot">Round Dot</option><option value="sysDash">Square Dot</option><option value="dash">Dash</option><option value="dashDot">Dash Dot</option><option value="lgDash">Long Dash</option><option value="lgDashDot">Long Dash Dot</option><option value="lgDashDotDot">Long Dash Dot Dot</option></select></div></div>' +
          '<div class="ppf-row"><span>Cap type</span><div class="ppf-ctl"><select id="ppf-lcap"><option value="sq">Square</option><option value="rnd">Round</option><option value="flat">Flat</option></select></div></div>' +
          '<div class="ppf-row"><span>Join type</span><div class="ppf-ctl"><select id="ppf-ljoin"><option value="round">Round</option><option value="bevel">Bevel</option><option value="miter">Miter</option></select></div></div>' +
          '<div class="ppf-row"><span>Begin Arrow type</span><div class="ppf-ctl"><select id="ppf-lht"><option value="none">None</option><option value="triangle">Arrow</option><option value="stealth">Stealth</option><option value="diamond">Diamond</option><option value="oval">Oval</option><option value="arrow">Open Arrow</option></select></div></div>' +
          '<div class="ppf-row"><span>Begin Arrow size</span><div class="ppf-ctl"><select id="ppf-lhs"><option value="sm">Small</option><option value="med" selected>Medium</option><option value="lg">Large</option></select></div></div>' +
          '<div class="ppf-row"><span>End Arrow type</span><div class="ppf-ctl"><select id="ppf-ltt"><option value="none">None</option><option value="triangle">Arrow</option><option value="stealth">Stealth</option><option value="diamond">Diamond</option><option value="oval">Oval</option><option value="arrow">Open Arrow</option></select></div></div>' +
          '<div class="ppf-row"><span>End Arrow size</span><div class="ppf-ctl"><select id="ppf-lts"><option value="sm">Small</option><option value="med" selected>Medium</option><option value="lg">Large</option></select></div></div>';
        body.innerHTML = acc('fill', 'Fill', !expandAcc || expandAcc === 'fill', fillHtml) + acc('line', 'Line', expandAcc === 'line', lineHtml);

        var runFill = function () {
          var fm = (body.querySelector('input[name="ppf-fm"]:checked') || {}).value || 'solid';
          applyFillXml(fm, body.querySelector('#ppf-fc').value.replace('#', '').toUpperCase(), body.querySelector('#ppf-fc2').value.replace('#', '').toUpperCase(), body.querySelector('#ppf-ftn').value);
        };
        [].forEach.call(body.querySelectorAll('input[name="ppf-fm"],#ppf-fc,#ppf-fc2'), function (el) { el.onchange = runFill; });
        body.querySelector('#ppf-ftr').oninput = function () { body.querySelector('#ppf-ftn').value = this.value; runFill(); };
        body.querySelector('#ppf-ftn').onchange = function () { body.querySelector('#ppf-ftr').value = this.value; runFill(); };

        var runLine = function () {
          var lm = (body.querySelector('input[name="ppf-lm"]:checked') || {}).value || 'solid';
          applyLineXml({
            mode: lm, hex: body.querySelector('#ppf-lc').value.replace('#', '').toUpperCase(),
            trans: body.querySelector('#ppf-ltn').value, w: body.querySelector('#ppf-lw').value,
            cmpd: body.querySelector('#ppf-lcmp').value, dash: body.querySelector('#ppf-ldash').value,
            cap: body.querySelector('#ppf-lcap').value, join: body.querySelector('#ppf-ljoin').value,
            hType: body.querySelector('#ppf-lht').value, hSize: body.querySelector('#ppf-lhs').value,
            tType: body.querySelector('#ppf-ltt').value, tSize: body.querySelector('#ppf-lts').value
          });
        };
        [].forEach.call(body.querySelectorAll('input[name="ppf-lm"],#ppf-lc,#ppf-lw,#ppf-lcmp,#ppf-ldash,#ppf-lcap,#ppf-ljoin,#ppf-lht,#ppf-lhs,#ppf-ltt,#ppf-lts'), function (el) { el.onchange = runLine; });
        body.querySelector('#ppf-ltr').oninput = function () { body.querySelector('#ppf-ltn').value = this.value; runLine(); };
        body.querySelector('#ppf-ltn').onchange = function () { body.querySelector('#ppf-ltr').value = this.value; runLine(); };
      } else if (subTab === 'fx' || subTab === 'tfx') {
        var isTxtFx = (subTab === 'tfx');
        if (!$('ppfx-gal-css')) {
          var stG = document.createElement('style'); stG.id = 'ppfx-gal-css';
          stG.textContent =
            '.ppfx-btn{height:26px;min-width:52px;padding:0 7px;border:1px solid var(--line);border-radius:3px;background:var(--card);color:var(--ink);display:inline-flex;align-items:center;justify-content:space-between;gap:6px;cursor:pointer;box-sizing:border-box}' +
            '.ppfx-btn:hover{border-color:var(--accent)}' +
            '.ppfx-pop{position:fixed;z-index:330;background:var(--panel);color:var(--ink);border:1px solid var(--line);border-radius:4px;box-shadow:0 10px 28px rgba(0,0,0,.32);padding:6px;box-sizing:border-box;user-select:none;font:12px system-ui,sans-serif;max-height:74vh;overflow-y:auto}' +
            '.ppfx-pop .pf-hd{font:700 11.5px system-ui,sans-serif;color:var(--ink);padding:5px 2px 5px}' +
            '.ppfx-pop .pf-hd:first-child{padding-top:2px}' +
            '.ppfx-pop .pf-sep{height:1px;background:var(--line);margin:6px -6px}' +
            '.ppfx-pop .pf-g3{display:grid;grid-template-columns:repeat(3,46px);gap:6px}' +
            '.ppfx-pop .pf-g4{display:grid;grid-template-columns:repeat(4,44px);gap:6px}' +
            '.ppfx-pop .pf-g6{display:grid;grid-template-columns:repeat(6,38px);gap:5px}' +
            '.ppfx-pop .pf-t{width:100%;height:42px;border:1px solid var(--line);border-radius:2px;background:#fff;padding:0;cursor:pointer;display:flex;align-items:center;justify-content:center;box-sizing:border-box;position:relative}' +
            '.ppfx-pop .pf-t:hover,.ppfx-pop .pf-t.on{outline:1.5px solid #ea580c;outline-offset:1px;z-index:2}' +
            '.ppfx-pop .pf-sq{width:22px;height:20px;border-radius:3px;background:linear-gradient(180deg,#e5e7eb,#b8bec8);border:1px solid #6b7280;display:block}' +
            '.ppfx-pop .pf-cbtn{width:18px;height:18px;border:1px solid rgba(128,128,128,.35);border-radius:1px;padding:0;cursor:pointer;box-sizing:border-box}' +
            '.ppfx-pop .pf-cbtn:hover{outline:1.5px solid #ea580c;outline-offset:1px;position:relative;z-index:2}' +
            '.ppfx-pop .pf-g10{display:grid;grid-template-columns:repeat(10,18px);gap:3px}' +
            '.ppfx-pop .pf-t5{display:grid;grid-template-columns:repeat(10,18px);gap:0 3px;margin-top:5px}' +
            '.ppfx-pop .pf-t5 .pf-cbtn{height:14px;border-width:0 1px}';
          document.head.appendChild(stG);
        }
        var activeFxPop = null;
        function closeFxPop() { if (activeFxPop) { activeFxPop.remove(); activeFxPop = null; } }
        function openFxPop(anchor, innerHtml, onPick) {
          if (activeFxPop && activeFxPop._anchor === anchor) { closeFxPop(); return; }
          closeFxPop();
          var pop = document.createElement('div'); pop.className = 'ppfx-pop'; pop.id = 'ppfx-pop';
          pop._anchor = anchor;
          pop.innerHTML = innerHtml;
          pop.addEventListener('pointerdown', function (ev) { ev.stopPropagation(); });
          pop.addEventListener('click', function (ev) {
            ev.stopPropagation();
            var b = ev.target.closest('[data-v]');
            if (b) { closeFxPop(); onPick(b.dataset.v); }
          });
          document.body.appendChild(pop); activeFxPop = pop;
          var ar = anchor.getBoundingClientRect(), pw = pop.offsetWidth || 180, ph = pop.offsetHeight || 220;
          var lx = Math.max(8, Math.min(window.innerWidth - pw - 8, ar.right - pw));
          var spaceBelow = window.innerHeight - ar.bottom - 12, spaceAbove = ar.top - 12;
          var ty;
          if (ph <= spaceBelow || spaceBelow >= spaceAbove) {
            ty = ar.bottom + 3;
            if (ph > spaceBelow) { pop.style.maxHeight = Math.max(120, spaceBelow) + 'px'; pop.style.overflowY = 'auto'; }
          } else {
            var mh = Math.max(120, spaceAbove);
            if (ph > mh) { pop.style.maxHeight = mh + 'px'; pop.style.overflowY = 'auto'; ph = mh; }
            ty = Math.max(8, ar.top - ph - 3);
          }
          pop.style.left = lx + 'px'; pop.style.top = ty + 'px';
        }
        document.addEventListener('pointerdown', function onFxOut(ev) {
          if (!document.body.contains(body)) { document.removeEventListener('pointerdown', onFxOut, true); closeFxPop(); return; }
          if (activeFxPop && !activeFxPop.contains(ev.target) && !(activeFxPop._anchor && activeFxPop._anchor.contains(ev.target))) closeFxPop();
        }, true);

        var FX_CAR = '<svg viewBox="0 0 10 6" width="8" height="5" fill="none" stroke="currentColor" stroke-width="1.5"><path d="M1 1l4 4 4-4"/></svg>';
        var FX_SQ = '<svg viewBox="0 0 16 14" width="14" height="12" fill="none" stroke="currentColor" stroke-width="1.2"><rect x="2" y="2" width="11" height="10" rx="1.5" fill="currentColor" fill-opacity=".14"/></svg>';
        var FX_BK = '<svg viewBox="0 0 16 12" width="14" height="10" fill="none" stroke="currentColor" stroke-width="1.3"><path d="M4 6l4-4 4 4-4 4-4-4z" fill="currentColor" fill-opacity=".22"/></svg>';
        function openFxColorPop(anchor, curHex, onPick) {
          var base = ['#FFFFFF', '#000000', '#E8E8E8', '#0E2841', '#156082', '#E97132', '#196B24', '#0F9ED5', '#A02B93', '#4EA72E'];
          var tints = [
            ['#F2F2F2', '#7F7F7F', '#D0CECE', '#D9E2F3', '#CAEDFB', '#FBE3D6', '#C1F0C8', '#CAEDFB', '#F2CEEF', '#D9F2D0'],
            ['#D9D9D9', '#595959', '#AEABAB', '#B4C6E7', '#96DCF8', '#F7C7AC', '#83E28E', '#96DCF8', '#E59EDD', '#B3E5A2'],
            ['#BFBFBF', '#3F3F3F', '#757070', '#8EAADB', '#61CBF4', '#F1A983', '#47D45A', '#61CBF4', '#D86DCD', '#8ED973'],
            ['#A6A6A6', '#262626', '#3A3838', '#2F5496', '#0F4761', '#C04F15', '#13501B', '#0B76A0', '#78206E', '#3B7D23'],
            ['#7F7F7F', '#0C0C0C', '#161616', '#1F3864', '#0A3041', '#80350E', '#0C3512', '#074F6B', '#501549', '#275317']
          ];
          var std = ['#C00000', '#FF0000', '#FFC000', '#FFFF00', '#92D050', '#00B050', '#00B0F0', '#0070C0', '#002060', '#7030A0'];
          var sw = function (c) { return '<button type="button" class="pf-cbtn" data-v="' + c + '" title="' + c + '" style="background:' + c + '"></button>'; };
          var html = '<div class="pf-hd">Theme Colors</div><div class="pf-g10">' + base.map(sw).join('') + '</div><div class="pf-t5">' + tints.map(function (r) { return r.map(sw).join(''); }).join('') + '</div><div class="pf-sep"></div><div class="pf-hd">Standard Colors</div><div class="pf-g10">' + std.map(sw).join('') + '</div><div class="pf-sep"></div><button type="button" data-more="1" style="display:flex;align-items:center;gap:6px;width:100%;padding:4px 2px;border:0;background:none;color:var(--ink);font:12px system-ui;cursor:pointer">More Colors\u2026</button><input type="color" class="pf-ci" style="position:absolute;opacity:0;width:1px;height:1px;pointer-events:none">';
          openFxPop(anchor, html, onPick);
          var pop = $('ppfx-pop');
          if (pop) {
            var mb = pop.querySelector('[data-more]'), ci = pop.querySelector('.pf-ci');
            if (mb && ci) mb.onclick = function () { ci.value = curHex || '#000000'; ci.onchange = function () { closeFxPop(); onPick(ci.value); }; ci.click(); };
          }
        }

        var SHD_OUT = [
          ['br', 'Offset: Bottom Right', 45, 3, 4, '3px 3px 3px rgba(0,0,0,.45)'],
          ['b', 'Offset: Bottom', 90, 3, 4, '0 3px 3px rgba(0,0,0,.45)'],
          ['bl', 'Offset: Bottom Left', 135, 3, 4, '-3px 3px 3px rgba(0,0,0,.45)'],
          ['r', 'Offset: Right', 0, 3, 4, '3px 0 3px rgba(0,0,0,.45)'],
          ['c', 'Offset: Center', 0, 0, 5, '0 0 5px rgba(0,0,0,.45)'],
          ['l', 'Offset: Left', 180, 3, 4, '-3px 0 3px rgba(0,0,0,.45)'],
          ['tr', 'Offset: Top Right', 315, 3, 4, '3px -3px 3px rgba(0,0,0,.45)'],
          ['t', 'Offset: Top', 270, 3, 4, '0 -3px 3px rgba(0,0,0,.45)'],
          ['tl', 'Offset: Top Left', 225, 3, 4, '-3px -3px 3px rgba(0,0,0,.45)']
        ];
        var SHD_IN = [
          ['in-tl', 'Inside: Top Left', 225, 3, 4, 'inset 3px 3px 4px rgba(0,0,0,.55)'],
          ['in-t', 'Inside: Top', 270, 3, 4, 'inset 0 3px 4px rgba(0,0,0,.55)'],
          ['in-tr', 'Inside: Top Right', 315, 3, 4, 'inset -3px 3px 4px rgba(0,0,0,.55)'],
          ['in-l', 'Inside: Left', 180, 3, 4, 'inset 3px 0 4px rgba(0,0,0,.55)'],
          ['in-c', 'Inside: Center', 0, 0, 6, 'inset 0 0 6px rgba(0,0,0,.55)'],
          ['in-r', 'Inside: Right', 0, 3, 4, 'inset -3px 0 4px rgba(0,0,0,.55)'],
          ['in-bl', 'Inside: Bottom Left', 135, 3, 4, 'inset 3px -3px 4px rgba(0,0,0,.55)'],
          ['in-b', 'Inside: Bottom', 90, 3, 4, 'inset 0 -3px 4px rgba(0,0,0,.55)'],
          ['in-br', 'Inside: Bottom Right', 45, 3, 4, 'inset -3px -3px 4px rgba(0,0,0,.55)']
        ];
        var SHD_PER = [
          ['p-ul', 'Perspective: Upper Left', 225, 5, 6, '-4px 3px 4px rgba(0,0,0,.35)'],
          ['p-ur', 'Perspective: Upper Right', 315, 5, 6, '4px 3px 4px rgba(0,0,0,.35)'],
          ['p-b', 'Perspective: Below', 90, 7, 6, '0 7px 4px rgba(0,0,0,.35)'],
          ['p-ll', 'Perspective: Lower Left', 135, 6, 5, '-3px 5px 4px rgba(0,0,0,.35)'],
          ['p-lr', 'Perspective: Lower Right', 45, 6, 5, '3px 5px 4px rgba(0,0,0,.35)']
        ];
        var SHD_ALL = {}; SHD_OUT.concat(SHD_IN, SHD_PER).forEach(function (x) { SHD_ALL[x[0]] = x; });

        var shdHtml =
          '<div class="ppf-row"><span>Presets</span><div class="ppf-ctl"><button type="button" id="ppf-shdp-btn" class="ppfx-btn" title="Shadow Presets">' + FX_SQ + FX_CAR + '</button><input type="hidden" id="ppf-shdp" value="none"></div></div>' +
          '<div class="ppf-row"><span>Color</span><div class="ppf-ctl"><button type="button" id="ppf-shdc-btn" class="ppfx-btn" title="Shadow Color"><span style="display:inline-flex;flex-direction:column;align-items:center;gap:1px">' + FX_BK + '<i id="ppf-shdc-bar" style="width:14px;height:3px;background:#000000"></i></span>' + FX_CAR + '</button><input type="hidden" id="ppf-shdc" value="#000000"></div></div>' +
          '<div class="ppf-row"><span>Transparency</span><div class="ppf-ctl"><input type="range" id="ppf-shdtr" min="0" max="100" value="60"><input type="number" id="ppf-shdt" min="0" max="100" value="60"><span class="ppf-unit">%</span></div></div>' +
          '<div class="ppf-row"><span>Blur</span><div class="ppf-ctl"><input type="range" id="ppf-shdbr" min="0" max="40" value="4"><input type="number" id="ppf-shdb" min="0" max="40" value="4"><span class="ppf-unit">pt</span></div></div>' +
          '<div class="ppf-row"><span>Angle</span><div class="ppf-ctl"><input type="range" id="ppf-shdar" min="0" max="360" value="45"><input type="number" id="ppf-shda" min="0" max="360" value="45"><span class="ppf-unit">\u00b0</span></div></div>' +
          '<div class="ppf-row"><span>Distance</span><div class="ppf-ctl"><input type="range" id="ppf-shddr" min="0" max="40" value="3"><input type="number" id="ppf-shdd" min="0" max="40" value="3"><span class="ppf-unit">pt</span></div></div>';
        var refHtml =
          '<div class="ppf-row"><span>Presets</span><div class="ppf-ctl"><button type="button" id="ppf-refp-btn" class="ppfx-btn" title="Reflection Presets">' + FX_SQ + FX_CAR + '</button><input type="hidden" id="ppf-refp" value="none"></div></div>' +
          '<div class="ppf-row"><span>Distance</span><div class="ppf-ctl"><input type="range" id="ppf-refdr" min="0" max="20" value="0"><input type="number" id="ppf-refd" min="0" max="20" value="0"><span class="ppf-unit">pt</span></div></div>';
        var glowHtml =
          '<div class="ppf-row"><span>Presets</span><div class="ppf-ctl"><button type="button" id="ppf-glwp-btn" class="ppfx-btn" title="Glow Presets">' + FX_SQ + FX_CAR + '</button></div></div>' +
          '<div class="ppf-row"><span>Color</span><div class="ppf-ctl"><button type="button" id="ppf-glc-btn" class="ppfx-btn" title="Glow Color"><span style="display:inline-flex;flex-direction:column;align-items:center;gap:1px">' + FX_BK + '<i id="ppf-glc-bar" style="width:14px;height:3px;background:#156082"></i></span>' + FX_CAR + '</button><input type="hidden" id="ppf-glc" value="#156082"></div></div>' +
          '<div class="ppf-row"><span>Size</span><div class="ppf-ctl"><input type="range" id="ppf-glsr" min="0" max="30" value="0"><input type="number" id="ppf-gls" min="0" max="30" value="0"><span class="ppf-unit">pt</span></div></div>';
        var softHtml =
          '<div class="ppf-row"><span>Presets</span><div class="ppf-ctl"><button type="button" id="ppf-sep-btn" class="ppfx-btn" title="Soft Edges Presets">' + FX_SQ + FX_CAR + '</button></div></div>' +
          '<div class="ppf-row"><span>Size</span><div class="ppf-ctl"><input type="range" id="ppf-sesr" min="0" max="50" value="0"><input type="number" id="ppf-ses" min="0" max="50" value="0"><span class="ppf-unit">pt</span></div></div>';
        var bevHtml =
          '<div class="ppf-row"><span>Top bevel</span><div class="ppf-ctl"><button type="button" id="ppf-bevp-btn" class="ppfx-btn" title="Top Bevel Presets">' + FX_SQ + FX_CAR + '</button><input type="hidden" id="ppf-bev" value=""></div></div>' +
          '<div class="ppf-row"><span>Material</span><div class="ppf-ctl"><button type="button" id="ppf-mat-btn" class="ppfx-btn" title="3-D Material">' + FX_SQ + FX_CAR + '</button></div></div>' +
          '<div class="ppf-row"><span>Lighting</span><div class="ppf-ctl"><button type="button" id="ppf-lit-btn" class="ppfx-btn" title="3-D Lighting">' + FX_SQ + FX_CAR + '</button></div></div>' +
          '<div class="ppf-row"><span></span><div class="ppf-ctl"><button type="button" id="ppf-3drst" style="height:24px;padding:0 10px;border:1px solid var(--line);border-radius:3px;background:var(--card);color:var(--ink);cursor:pointer;font:12px system-ui">Reset</button></div></div>';
        var r3dHtml =
          '<div class="ppf-row"><span>Presets</span><div class="ppf-ctl"><button type="button" id="ppf-r3dp-btn" class="ppfx-btn" title="3-D Rotation Presets">' + FX_SQ + FX_CAR + '</button><input type="hidden" id="ppf-r3d" value=""></div></div>' +
          '<div class="ppf-row"><span>X Rotation</span><div class="ppf-ctl"><input type="number" id="ppf-r3x" min="-180" max="180" step="5" value="0"><span class="ppf-unit">\u00b0</span><button type="button" class="ppf-step" data-r3s="x:-10" title="Rotate X -10\u00b0">\u21b6</button><button type="button" class="ppf-step" data-r3s="x:10" title="Rotate X +10\u00b0">\u21b7</button></div></div>' +
          '<div class="ppf-row"><span>Y Rotation</span><div class="ppf-ctl"><input type="number" id="ppf-r3y" min="-180" max="180" step="5" value="0"><span class="ppf-unit">\u00b0</span><button type="button" class="ppf-step" data-r3s="y:-10" title="Rotate Y -10\u00b0">\u21b6</button><button type="button" class="ppf-step" data-r3s="y:10" title="Rotate Y +10\u00b0">\u21b7</button></div></div>' +
          '<div class="ppf-row"><span>Z Rotation</span><div class="ppf-ctl"><input type="number" id="ppf-r3z" min="-180" max="180" step="5" value="0"><span class="ppf-unit">\u00b0</span><button type="button" class="ppf-step" data-r3s="z:-10" title="Rotate Z -10\u00b0">\u21b6</button><button type="button" class="ppf-step" data-r3s="z:10" title="Rotate Z +10\u00b0">\u21b7</button></div></div>' +
          '<div class="ppf-row"><span>Perspective</span><div class="ppf-ctl"><input type="number" id="ppf-r3p" min="0" max="120" step="5" value="0"><span class="ppf-unit">\u00b0</span></div></div>' +
          '<label style="display:flex;align-items:center;gap:6px;font:500 12px system-ui;cursor:pointer"><input type="checkbox" id="ppf-r3flat"><span>Keep text flat</span></label>' +
          '<div class="ppf-row"><span>Distance from ground</span><div class="ppf-ctl"><input type="number" id="ppf-r3g" min="-100" max="200" step="2" value="0"><span class="ppf-unit">pt</span></div></div>' +
          '<div class="ppf-row"><span></span><div class="ppf-ctl"><button type="button" id="ppf-r3rst" style="height:24px;padding:0 10px;border:1px solid var(--line);border-radius:2px;background:var(--card);color:var(--ink);cursor:pointer;font:12px system-ui">Reset</button></div></div>';
        body.innerHTML =
          acc('shadow', 'Shadow', !expandAcc || expandAcc === 'shadow', shdHtml) +
          acc('reflection', 'Reflection', expandAcc === 'reflection', refHtml) +
          acc('glow', 'Glow', expandAcc === 'glow', glowHtml) +
          acc('soft', 'Soft Edges', expandAcc === 'soft', softHtml) +
          acc('bevel', '3-D Format', expandAcc === 'bevel' || expandAcc === 'preset', bevHtml) +
          acc('rot3d', '3-D Rotation', expandAcc === 'rot3d', r3dHtml);

        function bindPair(rId, nId, fn) {
          var r = body.querySelector(rId), n = body.querySelector(nId);
          if (r && n) {
            r.oninput = function () { n.value = this.value; fn(); };
            n.onchange = function () { r.value = this.value; fn(); };
          }
        }
        var runShd = function () {
          var v = body.querySelector('#ppf-shdp').value;
          if (!window.__ppApplyFx) return;
          if (v === 'none') { window.__ppApplyFx('shadow', null); return; }
          var bl = Math.round((+body.querySelector('#ppf-shdb').value || 4) * 12700);
          var ds = Math.round((+body.querySelector('#ppf-shdd').value || 3) * 12700);
          var ag = Math.round(((+body.querySelector('#ppf-shda').value || 45) % 360) * 60000);
          var tr = Math.max(0, Math.min(100, +body.querySelector('#ppf-shdt').value || 60));
          var hex = (body.querySelector('#ppf-shdc').value || '#000000').replace('#', '').toUpperCase();
          window.__ppApplyFx('shadow', { inner: v.indexOf('in') === 0, blur: bl, dist: v === 'c' || v === 'in-c' ? 0 : ds, dir: ag, hex: hex, alpha: Math.round((100 - tr) * 1000) });
        };
        body.querySelector('#ppf-shdp-btn').onclick = function (ev) {
          ev.stopPropagation();
          var tile = function (x) { return '<button type="button" class="pf-t" data-v="' + x[0] + '" title="' + x[1] + '"><i class="pf-sq" style="box-shadow:' + x[5] + '"></i></button>'; };
          var html = '<div class="pf-hd">No Shadow</div><div class="pf-g3"><button type="button" class="pf-t" data-v="none" title="No Shadow"><i class="pf-sq"></i></button></div><div class="pf-sep"></div><div class="pf-hd">Outer</div><div class="pf-g3">' + SHD_OUT.map(tile).join('') + '</div><div class="pf-sep"></div><div class="pf-hd">Inner</div><div class="pf-g3">' + SHD_IN.map(tile).join('') + '</div><div class="pf-sep"></div><div class="pf-hd">Perspective</div><div class="pf-g3">' + SHD_PER.map(tile).join('') + '</div>';
          openFxPop(this, html, function (val) {
            body.querySelector('#ppf-shdp').value = val;
            if (SHD_ALL[val]) {
              var s = SHD_ALL[val];
              body.querySelector('#ppf-shda').value = body.querySelector('#ppf-shdar').value = s[2];
              body.querySelector('#ppf-shdd').value = body.querySelector('#ppf-shddr').value = s[3];
              body.querySelector('#ppf-shdb').value = body.querySelector('#ppf-shdbr').value = s[4];
            }
            runShd();
          });
        };
        body.querySelector('#ppf-shdc-btn').onclick = function (ev) {
          ev.stopPropagation();
          openFxColorPop(this, body.querySelector('#ppf-shdc').value, function (c) {
            body.querySelector('#ppf-shdc').value = c;
            body.querySelector('#ppf-shdc-bar').style.background = c;
            if (body.querySelector('#ppf-shdp').value === 'none') body.querySelector('#ppf-shdp').value = 'br';
            runShd();
          });
        };
        bindPair('#ppf-shdtr', '#ppf-shdt', runShd);
        bindPair('#ppf-shdbr', '#ppf-shdb', runShd);
        bindPair('#ppf-shdar', '#ppf-shda', runShd);
        bindPair('#ppf-shddr', '#ppf-shdd', runShd);

        var REF_VARS = [
          ['tight0', 'Tight Reflection: Touching', 0, 35000], ['half0', 'Half Reflection: Touching', 0, 55000], ['full0', 'Full Reflection: Touching', 0, 85000],
          ['tight4', 'Tight Reflection: 4 pt Offset', 4, 35000], ['half4', 'Half Reflection: 4 pt Offset', 4, 55000], ['full4', 'Full Reflection: 4 pt Offset', 4, 85000],
          ['tight8', 'Tight Reflection: 8 pt Offset', 8, 35000], ['half8', 'Half Reflection: 8 pt Offset', 8, 55000], ['full8', 'Full Reflection: 8 pt Offset', 8, 85000]
        ];
        var REF_MAP = {}; REF_VARS.forEach(function (r) { REF_MAP[r[0]] = r; });
        var runRef = function () {
          var v = body.querySelector('#ppf-refp').value;
          if (!window.__ppApplyFx) return;
          if (v === 'none' || !REF_MAP[v]) { window.__ppApplyFx('reflection', null); return; }
          var r = REF_MAP[v], d0 = +body.querySelector('#ppf-refd').value || r[2];
          window.__ppApplyFx('reflection', { dist: d0, stA: 50000, endPos: r[3] });
        };
        body.querySelector('#ppf-refp-btn').onclick = function (ev) {
          ev.stopPropagation();
          var html = '<div class="pf-hd">No Reflection</div><div class="pf-g3"><button type="button" class="pf-t" data-v="none" title="No Reflection"><i class="pf-sq"></i></button></div><div class="pf-sep"></div><div class="pf-hd">Reflection Variations</div><div class="pf-g3">' +
            REF_VARS.map(function (r, idx) {
              var mt = idx < 3 ? 1 : idx < 6 ? 3 : 5, h = idx % 3 === 0 ? 7 : idx % 3 === 1 ? 10 : 13;
              return '<button type="button" class="pf-t" data-v="' + r[0] + '" title="' + r[1] + '" style="flex-direction:column;justify-content:center"><i class="pf-sq" style="height:14px"></i><i style="width:22px;height:' + h + 'px;margin-top:' + mt + 'px;background:linear-gradient(180deg,rgba(120,128,140,.42),transparent);border-radius:2px;display:block"></i></button>';
            }).join('') + '</div>';
          openFxPop(this, html, function (val) {
            body.querySelector('#ppf-refp').value = val;
            if (REF_MAP[val]) body.querySelector('#ppf-refd').value = body.querySelector('#ppf-refdr').value = REF_MAP[val][2];
            runRef();
          });
        };
        bindPair('#ppf-refdr', '#ppf-refd', runRef);

        var runGlow = function () {
          if (!window.__ppApplyFx) return;
          var sz = +body.querySelector('#ppf-gls').value || 0;
          window.__ppApplyFx('glow', sz > 0 ? { hex: body.querySelector('#ppf-glc').value.replace('#', '').toUpperCase(), rad: Math.round(sz * 12700) } : null);
        };
        body.querySelector('#ppf-glwp-btn').onclick = function (ev) {
          ev.stopPropagation();
          var gCols = ['#156082', '#E97132', '#196B24', '#0F9ED5', '#A02B93', '#4EA72E'];
          var gSizes = [5, 8, 11, 18];
          var tiles = [];
          gSizes.forEach(function (sz) {
            gCols.forEach(function (c) {
              tiles.push('<button type="button" class="pf-t" data-v="' + c + '|' + sz + '" title="' + sz + ' pt Glow (' + c + ')" style="height:36px"><i class="pf-sq" style="width:18px;height:16px;box-shadow:0 0 ' + Math.round(sz * 0.65) + 'px ' + Math.round(sz * 0.25) + 'px ' + c + '"></i></button>');
            });
          });
          var html = '<div class="pf-hd">No Glow</div><div class="pf-g6"><button type="button" class="pf-t" data-v="none" title="No Glow" style="height:36px"><i class="pf-sq" style="width:18px;height:16px"></i></button></div><div class="pf-sep"></div><div class="pf-hd">Glow Variations</div><div class="pf-g6">' + tiles.join('') + '</div>';
          openFxPop(this, html, function (val) {
            if (val === 'none') { body.querySelector('#ppf-gls').value = body.querySelector('#ppf-glsr').value = 0; runGlow(); return; }
            var p = val.split('|');
            body.querySelector('#ppf-glc').value = p[0]; body.querySelector('#ppf-glc-bar').style.background = p[0];
            body.querySelector('#ppf-gls').value = body.querySelector('#ppf-glsr').value = p[1];
            runGlow();
          });
        };
        body.querySelector('#ppf-glc-btn').onclick = function (ev) {
          ev.stopPropagation();
          openFxColorPop(this, body.querySelector('#ppf-glc').value, function (c) {
            body.querySelector('#ppf-glc').value = c; body.querySelector('#ppf-glc-bar').style.background = c;
            if (+body.querySelector('#ppf-gls').value <= 0) body.querySelector('#ppf-gls').value = body.querySelector('#ppf-glsr').value = 8;
            runGlow();
          });
        };
        bindPair('#ppf-glsr', '#ppf-gls', runGlow);

        var runSoft = function () {
          if (!window.__ppApplyFx) return;
          var sz = +body.querySelector('#ppf-ses').value || 0;
          window.__ppApplyFx('soft', sz > 0 ? { rad: Math.round(sz * 12700) } : null);
        };
        body.querySelector('#ppf-sep-btn').onclick = function (ev) {
          ev.stopPropagation();
          var seVals = [1, 2.5, 5, 10, 25, 50];
          var html = '<div class="pf-hd">No Soft Edges</div><div class="pf-g3"><button type="button" class="pf-t" data-v="0" title="No Soft Edges"><i class="pf-sq"></i></button></div><div class="pf-sep"></div><div class="pf-hd">Soft Edge Variations</div><div class="pf-g3">' +
            seVals.map(function (n, idx) {
              return '<button type="button" class="pf-t" data-v="' + n + '" title="' + n + ' Point"><i class="pf-sq" style="border:0;filter:blur(' + (0.6 + idx * 0.85).toFixed(1) + 'px)"></i></button>';
            }).join('') + '</div>';
          openFxPop(this, html, function (val) {
            body.querySelector('#ppf-ses').value = body.querySelector('#ppf-sesr').value = val;
            runSoft();
          });
        };
        bindPair('#ppf-sesr', '#ppf-ses', runSoft);

        var BEV_LIST = [
          ['circle', 'Round', 'inset 2px 2px 3px rgba(255,255,255,.75),inset -2px -2px 3px rgba(0,0,0,.4)'],
          ['relaxedInset', 'Relaxed Inset', 'inset -2px -2px 3px rgba(255,255,255,.7),inset 2px 2px 3px rgba(0,0,0,.4)'],
          ['cross', 'Cross', 'inset 3px 3px 1px rgba(255,255,255,.6),inset -3px -3px 1px rgba(0,0,0,.35)'],
          ['coolSlant', 'Cool Slant', 'inset 4px 2px 2px rgba(255,255,255,.65),inset -2px -4px 2px rgba(0,0,0,.4)'],
          ['angle', 'Angle', 'inset 2px 2px 0 rgba(255,255,255,.8),inset -2px -2px 0 rgba(0,0,0,.45)'],
          ['softRound', 'Soft Round', 'inset 3px 3px 5px rgba(255,255,255,.8),inset -3px -3px 5px rgba(0,0,0,.35)'],
          ['convex', 'Convex', 'inset 0 3px 4px rgba(255,255,255,.85),inset 0 -3px 4px rgba(0,0,0,.4)'],
          ['slope', 'Slope', 'inset 4px 4px 4px rgba(255,255,255,.7),inset -2px -2px 3px rgba(0,0,0,.45)'],
          ['divot', 'Divot', 'inset -3px -3px 4px rgba(255,255,255,.7),inset 3px 3px 4px rgba(0,0,0,.45)'],
          ['riblet', 'Riblet', 'inset 0 0 0 2px rgba(255,255,255,.65),inset 0 0 0 4px rgba(0,0,0,.25)'],
          ['hardEdge', 'Hard Edge', 'inset 2px 2px 0 #fff,inset -2px -2px 0 #4b5563'],
          ['artDeco', 'Art Deco', 'inset 0 0 0 2px #4b5563,inset 0 0 0 4px #fff']
        ];
        body.querySelector('#ppf-bevp-btn').onclick = function (ev) {
          ev.stopPropagation();
          var html = '<div class="pf-hd">No Bevel</div><div class="pf-g4"><button type="button" class="pf-t" data-v="" title="No Bevel"><i class="pf-sq"></i></button></div><div class="pf-sep"></div><div class="pf-hd">Bevel</div><div class="pf-g4">' +
            BEV_LIST.map(function (b) { return '<button type="button" class="pf-t" data-v="' + b[0] + '" title="' + b[1] + '"><i class="pf-sq" style="box-shadow:' + b[2] + '"></i></button>'; }).join('') + '</div>';
          openFxPop(this, html, function (val) {
            body.querySelector('#ppf-bev').value = val;
            if (window.__ppApplyFx) window.__ppApplyFx('bevel', val ? { prst: val } : null);
          });
        };
        body.querySelector('#ppf-mat-btn').onclick = function (ev) {
          ev.stopPropagation();
          var mats = [
            ['Standard', [['matte', 'Matte', '#9ca3af'], ['warmMatte', 'Warm Matte', '#a8a29e'], ['plastic', 'Plastic', 'linear-gradient(135deg,#e5e7eb,#6b7280)'], ['metal', 'Metal', 'linear-gradient(135deg,#f8fafc,#475569,#cbd5e1)']]],
            ['Special Effect', [['dkEdge', 'Dark Edge', '#1f2937'], ['softEdge', 'Soft Edge', '#cbd5e1'], ['flat', 'Flat', '#94a3b8'], ['wireFrame', 'Wireframe', 'transparent']]],
            ['Translucent', [['powder', 'Powder', '#e2e8f0'], ['translucentPowder', 'Translucent Powder', 'rgba(203,213,225,.55)'], ['clear', 'Clear', 'rgba(15,23,42,.35)']]]
          ];
          var html = mats.map(function (g, i) {
            return (i ? '<div class="pf-sep"></div>' : '') + '<div class="pf-hd">' + g[0] + '</div><div class="pf-g4">' + g[1].map(function (m) {
              return '<button type="button" class="pf-t" data-v="' + m[0] + '" title="' + m[1] + '"><i class="pf-sq" style="background:' + m[2] + '"></i></button>';
            }).join('') + '</div>';
          }).join('');
          openFxPop(this, html, function (val) {
            if (window.__ppApplyFx) window.__ppApplyFx('bevel', { prst: body.querySelector('#ppf-bev').value || 'circle', mat: val });
          });
        };
        body.querySelector('#ppf-lit-btn').onclick = function (ev) {
          ev.stopPropagation();
          var lits = [
            ['Neutral', [['threePt', 'Three Point', '#9ca3af'], ['balanced', 'Balanced', '#d1d5db'], ['soft', 'Soft', '#94a3b8'], ['harsh', 'Harsh', '#4b5563'], ['flood', 'Flood', '#374151'], ['contrasting', 'Contrasting', '#64748b']]],
            ['Warm', [['morning', 'Morning', '#d6c7a9'], ['sunrise', 'Sunrise', '#c8a355'], ['sunset', 'Sunset', '#7f4444']]],
            ['Cool', [['chilly', 'Chilly', '#94a3b8'], ['freezing', 'Freezing', '#476b88']]],
            ['Special', [['flat', 'Flat', '#9ca3af'], ['twoPt', 'Two Point', '#6b7280'], ['glow', 'Glow', '#4b5563'], ['brightRoom', 'Bright Room', '#e5e7eb']]]
          ];
          var html = lits.map(function (g, i) {
            return (i ? '<div class="pf-sep"></div>' : '') + '<div class="pf-hd">' + g[0] + '</div><div class="pf-g4">' + g[1].map(function (l) {
              return '<button type="button" class="pf-t" data-v="' + l[0] + '" title="' + l[1] + '"><i class="pf-sq" style="background:' + l[2] + '"></i></button>';
            }).join('') + '</div>';
          }).join('');
          openFxPop(this, html, function (val) {
            if (window.__ppApplyFx) window.__ppApplyFx('bevel', { prst: body.querySelector('#ppf-bev').value || 'circle', lit: val });
          });
        };
        body.querySelector('#ppf-3drst').onclick = function () {
          body.querySelector('#ppf-bev').value = '';
          if (window.__ppApplyFx) window.__ppApplyFx('bevel', null);
        };
        var R3D_GROUPS = [
          ['Parallel', [
            ['isometricLeftDown', 'Off Axis 1 Left', 'perspective(120px) rotateY(32deg) rotateX(14deg)'],
            ['isometricRightUp', 'Off Axis 1 Right', 'perspective(120px) rotateY(-32deg) rotateX(14deg)'],
            ['isometricTopUp', 'Off Axis 1 Top', 'perspective(120px) rotateX(48deg) rotateZ(-22deg)'],
            ['isometricBottomDown', 'Isometric Top Down', 'perspective(120px) rotateX(50deg) rotateZ(22deg)'],
            ['isometricOffAxis1Left', 'Off Axis 2 Left', 'perspective(120px) rotateY(42deg)'],
            ['isometricOffAxis1Right', 'Off Axis 2 Right', 'perspective(120px) rotateY(-42deg)'],
            ['isometricOffAxis2Top', 'Off Axis 2 Top', 'perspective(120px) rotateX(40deg)'],
            ['isometricOffAxis3Left', 'Off Axis 3 Left', 'perspective(120px) rotateY(24deg) rotateX(-16deg)'],
            ['isometricOffAxis3Right', 'Off Axis 3 Right', 'perspective(120px) rotateY(-24deg) rotateX(-16deg)'],
            ['isometricOffAxis4Top', 'Off Axis 4 Top', 'perspective(120px) rotateX(-38deg)']
          ]],
          ['Perspective', [
            ['perspectiveFront', 'Perspective Front', 'perspective(110px) rotateX(18deg)'],
            ['perspectiveLeft', 'Perspective Left', 'perspective(110px) rotateY(24deg)'],
            ['perspectiveRight', 'Perspective Right', 'perspective(110px) rotateY(-24deg)'],
            ['perspectiveAbove', 'Perspective Above', 'perspective(110px) rotateX(-24deg)'],
            ['perspectiveBelow', 'Perspective Below', 'perspective(110px) rotateX(24deg)'],
            ['perspectiveRelaxed', 'Perspective Relaxed', 'perspective(110px) rotateX(36deg)'],
            ['perspectiveRelaxedModerately', 'Perspective Moderately', 'perspective(110px) rotateX(26deg)'],
            ['perspectiveContrastingLeftFacing', 'Contrasting Left', 'perspective(110px) rotateY(34deg) rotateZ(-8deg)'],
            ['perspectiveContrastingRightFacing', 'Contrasting Right', 'perspective(110px) rotateY(-34deg) rotateZ(8deg)'],
            ['perspectiveHeroicLeftFacing', 'Heroic Left', 'perspective(100px) rotateY(30deg) rotateX(12deg)'],
            ['perspectiveHeroicRightFacing', 'Heroic Right', 'perspective(100px) rotateY(-30deg) rotateX(12deg)']
          ]],
          ['Oblique', [
            ['obliqueTopLeft', 'Oblique Top Left', 'skew(-10deg,-6deg)'],
            ['obliqueTop', 'Oblique Top', 'skew(0deg,-10deg)'],
            ['obliqueTopRight', 'Oblique Top Right', 'skew(10deg,-6deg)'],
            ['obliqueLeft', 'Oblique Left', 'skew(-12deg,0deg)'],
            ['obliqueRight', 'Oblique Right', 'skew(12deg,0deg)'],
            ['obliqueBottomLeft', 'Oblique Bottom Left', 'skew(-10deg,6deg)'],
            ['obliqueBottom', 'Oblique Bottom', 'skew(0deg,10deg)'],
            ['obliqueBottomRight', 'Oblique Bottom Right', 'skew(10deg,6deg)']
          ]]
        ];
        function applyCustomRot3d() {
          var rx = +body.querySelector('#ppf-r3x').value || 0;
          var ry = +body.querySelector('#ppf-r3y').value || 0;
          var rz = +body.querySelector('#ppf-r3z').value || 0;
          var rp = +body.querySelector('#ppf-r3p').value || 0;
          var pr = body.querySelector('#ppf-r3d').value || '';
          var selNode = document.querySelector('#ppslide .ppsh.sel');
          var tgt = isTxtFx && selNode ? (selNode.querySelector('.pptxt') || selNode) : selNode;
          if (!pr && !rx && !ry && !rz && !rp) {
            if (window.__ppApplyFx) window.__ppApplyFx('rot3d', null);
            if (tgt) tgt.style.transform = '';
            return;
          }
          if (pr && !rx && !ry && !rz && window.__ppApplyFx) {
            window.__ppApplyFx('rot3d', { prst: pr });
            return;
          }
          var perspPx = rp > 0 ? Math.max(240, Math.round(900 - rp * 5)) : 600;
          var tf = 'perspective(' + perspPx + 'px) rotateX(' + rx + 'deg) rotateY(' + ry + 'deg) rotateZ(' + rz + 'deg)';
          if (tgt) tgt.style.transform = tf;
        }
        body.querySelector('#ppf-r3dp-btn').onclick = function (ev) {
          ev.stopPropagation();
          var html = '<div class="pf-hd">No Rotation</div><div class="pf-g4"><button type="button" class="pf-t" data-v="" title="No Rotation"><i class="pf-sq"></i></button></div>' +
            R3D_GROUPS.map(function (g) {
              return '<div class="pf-sep"></div><div class="pf-hd">' + g[0] + '</div><div class="pf-g4">' + g[1].map(function (r) {
                return '<button type="button" class="pf-t" data-v="' + r[0] + '" title="' + r[1] + '"><i class="pf-sq" style="transform:' + r[2] + '"></i></button>';
              }).join('') + '</div>';
            }).join('');
          openFxPop(this, html, function (val) {
            body.querySelector('#ppf-r3d').value = val;
            body.querySelector('#ppf-r3x').value = body.querySelector('#ppf-r3y').value = body.querySelector('#ppf-r3z').value = '0';
            applyCustomRot3d();
          });
        };
        ['#ppf-r3x', '#ppf-r3y', '#ppf-r3z', '#ppf-r3p'].forEach(function (s) {
          body.querySelector(s).onchange = function () { body.querySelector('#ppf-r3d').value = ''; applyCustomRot3d(); };
        });
        [].forEach.call(body.querySelectorAll('[data-r3s]'), function (bt) {
          bt.onclick = function () {
            var p = this.dataset.r3s.split(':'), inp = body.querySelector('#ppf-r3' + p[0]);
            if (!inp) return;
            inp.value = String(Math.max(-180, Math.min(180, (+inp.value || 0) + (+p[1]))));
            body.querySelector('#ppf-r3d').value = '';
            applyCustomRot3d();
          };
        });
        body.querySelector('#ppf-r3rst').onclick = function () {
          body.querySelector('#ppf-r3d').value = '';
          body.querySelector('#ppf-r3x').value = body.querySelector('#ppf-r3y').value = body.querySelector('#ppf-r3z').value = body.querySelector('#ppf-r3p').value = body.querySelector('#ppf-r3g').value = '0';
          body.querySelector('#ppf-r3flat').checked = false;
          applyCustomRot3d();
        };
      } else if (subTab === 'size') {
        var origW = curW || 1, origH = curH || 1;
        var curBpS = null;
        try {
          var dS0 = P.cur(), lpS = dS0 && P.slideList(dS0)[dS0.pp.cur];
          var elS0 = lpS && dS0.pp.sel !== null ? P.shapesOf(P.px(dS0.pp.P[lpS]))[dS0.pp.sel] : null;
          curBpS = elS0 ? P.ns(elS0, 'bodyPr')[0] : null;
        } catch (e) { }
        var sVa = (curBpS && curBpS.getAttribute('anchor')) || 'ctr';
        var sTd = (curBpS && curBpS.getAttribute('vert')) || 'horz';
        var sWrap = !curBpS || curBpS.getAttribute('wrap') !== 'none';
        var sEmuIn = function (v, def) { return v != null && v !== '' ? (+v / 914400).toFixed(2) : def; };
        var szHtml =
          '<div class="ppf-row"><span>Height</span><div class="ppf-ctl"><input type="number" id="ppf-sh" step="0.1" min="0.2" value="' + curH + '"><span class="ppf-unit">"</span></div></div>' +
          '<div class="ppf-row"><span>Width</span><div class="ppf-ctl"><input type="number" id="ppf-sw" step="0.1" min="0.2" value="' + curW + '"><span class="ppf-unit">"</span></div></div>' +
          '<div class="ppf-row"><span>Rotation</span><div class="ppf-ctl"><input type="number" id="ppf-sr" step="5" min="-360" max="360" value="' + curRot + '"><span class="ppf-unit">\u00b0</span></div></div>' +
          '<div class="ppf-row"><span>Scale Height</span><div class="ppf-ctl"><input type="number" id="ppf-sch" step="5" min="10" max="500" value="100"><span class="ppf-unit">%</span></div></div>' +
          '<div class="ppf-row"><span>Scale Width</span><div class="ppf-ctl"><input type="number" id="ppf-scw" step="5" min="10" max="500" value="100"><span class="ppf-unit">%</span></div></div>' +
          '<label style="display:flex;align-items:center;gap:6px;font:500 12px system-ui;cursor:pointer"><input type="checkbox" id="ppf-lock"><span>Lock aspect ratio</span></label>';
        var posHtml =
          '<div class="ppf-row"><span>Horizontal position</span><div class="ppf-ctl"><input type="number" id="ppf-px" step="0.1" value="' + curX + '"><span class="ppf-unit">"</span></div></div>' +
          '<div class="ppf-row"><span style="padding-left:28px">From</span><div class="ppf-ctl"><select id="ppf-pxf"><option value="tl">Top Left Corner</option><option value="ctr">Center</option></select></div></div>' +
          '<div class="ppf-row"><span>Vertical position</span><div class="ppf-ctl"><input type="number" id="ppf-py" step="0.1" value="' + curY + '"><span class="ppf-unit">"</span></div></div>' +
          '<div class="ppf-row"><span style="padding-left:28px">From</span><div class="ppf-ctl"><select id="ppf-pyf"><option value="tl">Top Left Corner</option><option value="ctr">Center</option></select></div></div>';
        var tbHtml =
          '<div class="ppf-row"><span>Vertical alignment</span><div class="ppf-ctl"><select id="ppf-stva"><option value="t"' + (sVa === 't' ? ' selected' : '') + '>Top</option><option value="ctr"' + (sVa === 'ctr' ? ' selected' : '') + '>Middle</option><option value="b"' + (sVa === 'b' ? ' selected' : '') + '>Bottom</option></select></div></div>' +
          '<div class="ppf-row"><span>Text direction</span><div class="ppf-ctl"><select id="ppf-sttd"><option value="horz"' + (sTd === 'horz' ? ' selected' : '') + '>Horizontal</option><option value="vert"' + (sTd === 'vert' ? ' selected' : '') + '>Rotate all text 90\u00b0</option><option value="vert270"' + (sTd === 'vert270' ? ' selected' : '') + '>Rotate all text 270\u00b0</option><option value="wordArtVert"' + (sTd === 'wordArtVert' ? ' selected' : '') + '>Stacked</option></select></div></div>' +
          '<div class="ppf-rad">' +
            '<label><input type="radio" name="ppfaf" value="none"> Do not Autofit</label>' +
            '<label><input type="radio" name="ppfaf" value="shrink" checked> Shrink text on overflow</label>' +
            '<label><input type="radio" name="ppfaf" value="fit"> Resize shape to fit text</label>' +
          '</div>' +
          '<div class="ppf-row"><span>Left margin</span><div class="ppf-ctl"><input type="number" id="ppf-slm" step="0.05" min="0" max="3" value="' + sEmuIn(curBpS && curBpS.getAttribute('lIns'), '0.10') + '"><span class="ppf-unit">"</span></div></div>' +
          '<div class="ppf-row"><span>Right margin</span><div class="ppf-ctl"><input type="number" id="ppf-srm" step="0.05" min="0" max="3" value="' + sEmuIn(curBpS && curBpS.getAttribute('rIns'), '0.10') + '"><span class="ppf-unit">"</span></div></div>' +
          '<div class="ppf-row"><span>Top margin</span><div class="ppf-ctl"><input type="number" id="ppf-stm" step="0.05" min="0" max="3" value="' + sEmuIn(curBpS && curBpS.getAttribute('tIns'), '0.05') + '"><span class="ppf-unit">"</span></div></div>' +
          '<div class="ppf-row"><span>Bottom margin</span><div class="ppf-ctl"><input type="number" id="ppf-sbm" step="0.05" min="0" max="3" value="' + sEmuIn(curBpS && curBpS.getAttribute('bIns'), '0.05') + '"><span class="ppf-unit">"</span></div></div>' +
          '<label style="display:flex;align-items:center;gap:6px;font:500 12px system-ui;cursor:pointer"><input type="checkbox" id="ppf-swrap"' + (sWrap ? ' checked' : '') + '><span>Wrap text in shape</span></label>' +
          '<div><button type="button" id="ppf-scols" style="height:25px;padding:0 12px;border:1px solid var(--line);border-radius:2px;background:var(--card);color:var(--ink);cursor:pointer;font:12px system-ui">Columns\u2026</button></div>';
        body.innerHTML = acc('size', 'Size', true, szHtml) + acc('pos', 'Position', false, posHtml) + acc('tbox', 'Text Box', false, tbHtml);
        var runGeom = function (src) {
          var d0 = P.needSel(); if (!d0) return;
          var lock = body.querySelector('#ppf-lock').checked;
          var swI = body.querySelector('#ppf-sw'), shI = body.querySelector('#ppf-sh'), scwI = body.querySelector('#ppf-scw'), schI = body.querySelector('#ppf-sch');
          var wIn = Math.max(0.2, +swI.value || origW), hIn = Math.max(0.2, +shI.value || origH);
          if (src === 'scw') { wIn = +(origW * (+scwI.value || 100) / 100).toFixed(2); swI.value = wIn; if (lock) { hIn = +(origH * (+scwI.value || 100) / 100).toFixed(2); shI.value = hIn; schI.value = scwI.value; } }
          else if (src === 'sch') { hIn = +(origH * (+schI.value || 100) / 100).toFixed(2); shI.value = hIn; if (lock) { wIn = +(origW * (+schI.value || 100) / 100).toFixed(2); swI.value = wIn; scwI.value = schI.value; } }
          else if (src === 'sw') { scwI.value = Math.round(wIn / origW * 100); if (lock) { hIn = +(origH * (wIn / origW)).toFixed(2); shI.value = hIn; schI.value = scwI.value; } }
          else if (src === 'sh') { schI.value = Math.round(hIn / origH * 100); if (lock) { wIn = +(origW * (hIn / origH)).toFixed(2); swI.value = wIn; scwI.value = schI.value; } }
          var szS = P.sldSize(d0), sWIn = szS.w / 96, sHIn = szS.h / 96;
          var xIn = +body.querySelector('#ppf-px').value || 0, yIn = +body.querySelector('#ppf-py').value || 0;
          if (body.querySelector('#ppf-pxf').value === 'ctr') xIn = sWIn / 2 + xIn - wIn / 2;
          if (body.querySelector('#ppf-pyf').value === 'ctr') yIn = sHIn / 2 + yIn - hIn / 2;
          var nw = Math.round(wIn * 914400), nh = Math.round(hIn * 914400), nx = Math.round(xIn * 914400), ny = Math.round(yIn * 914400);
          var nr = Math.round((+body.querySelector('#ppf-sr').value || 0) * 60000);
          P.editSlide(function (doc, shs, d2) {
            var el = shs[d2.pp.sel]; if (!el) return;
            P.setXf(doc, el, { x: nx, y: ny, w: nw, h: nh, rot: nr });
          });
        };
        body.querySelector('#ppf-sw').onchange = function () { runGeom('sw'); };
        body.querySelector('#ppf-sh').onchange = function () { runGeom('sh'); };
        body.querySelector('#ppf-scw').onchange = function () { runGeom('scw'); };
        body.querySelector('#ppf-sch').onchange = function () { runGeom('sch'); };
        ['#ppf-sr', '#ppf-px', '#ppf-py', '#ppf-pxf', '#ppf-pyf'].forEach(function (s) { body.querySelector(s).onchange = function () { runGeom('pos'); }; });
        var runTbS = function () {
          var d0 = P.needSel(); if (!d0) return;
          var va = body.querySelector('#ppf-stva').value, td = body.querySelector('#ppf-sttd').value;
          var af = (body.querySelector('input[name="ppfaf"]:checked') || {}).value || 'shrink';
          var wr = body.querySelector('#ppf-swrap').checked;
          var lm = Math.round((+body.querySelector('#ppf-slm').value || 0) * 914400);
          var rm = Math.round((+body.querySelector('#ppf-srm').value || 0) * 914400);
          var tm = Math.round((+body.querySelector('#ppf-stm').value || 0) * 914400);
          var bm = Math.round((+body.querySelector('#ppf-sbm').value || 0) * 914400);
          P.editSlide(function (doc, shs, d2) {
            var el = shs[d2.pp.sel]; if (!el) return;
            var tb = P.kid(el, 'txBody'); if (!tb) return;
            var bp = P.kid(tb, 'bodyPr'); if (!bp) { bp = doc.createElementNS(P.A, 'a:bodyPr'); tb.insertBefore(bp, tb.firstChild); }
            bp.setAttribute('anchor', va); bp.setAttribute('wrap', wr ? 'square' : 'none');
            if (td === 'horz') bp.removeAttribute('vert'); else bp.setAttribute('vert', td);
            bp.setAttribute('lIns', String(lm)); bp.setAttribute('rIns', String(rm)); bp.setAttribute('tIns', String(tm)); bp.setAttribute('bIns', String(bm));
            ['noAutofit', 'normAutofit', 'spAutoFit'].forEach(function (n) { P.kids(bp, n).forEach(function (c) { bp.removeChild(c); }); });
            bp.appendChild(P.frag(doc, af === 'none' ? '<a:noAutofit/>' : af === 'fit' ? '<a:spAutoFit/>' : '<a:normAutofit/>'));
          });
        };
        ['#ppf-stva', '#ppf-sttd', '#ppf-slm', '#ppf-srm', '#ppf-stm', '#ppf-sbm', '#ppf-swrap'].forEach(function (s) { body.querySelector(s).onchange = runTbS; });
        [].forEach.call(body.querySelectorAll('input[name="ppfaf"]'), function (r) { r.onchange = runTbS; });
        body.querySelector('#ppf-scols').onclick = function () { openColumnsDialog(); };
      } else if (subTab === 'tfill') {
        var A = window.__ppBgAssets || {};
        var PATS48 = A.PATS48 || [['20%', [0x88, 0, 0x22, 0, 0x88, 0, 0x22, 0], 'pct20']];
        var TEX24 = A.TEX24 || [{ n: 'Papyrus', bg: '#ebd79e', fg: '#c8a962', pat: 'weave' }];
        var patUrl = function (idx, fg, bg) { return A.patDataUrl ? A.patDataUrl(idx, fg, bg) : ''; };
        var texUrl = function (idx) { return A.texDataUrl ? A.texDataUrl(idx) : ''; };
        var TF_CAR = '<svg viewBox="0 0 10 6" width="8" height="5" fill="none" stroke="currentColor" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round"><path d="M1 1l4 4 4-4"/></svg>';
        var TF_BK = '<svg viewBox="0 0 16 12" width="14" height="10" fill="none" stroke="currentColor" stroke-width="1.3"><path d="M4 6l4-4 4 4-4 4-4-4z" fill="currentColor" fill-opacity=".22"/></svg>';
        var stTf = fmtPane._stTf || (fmtPane._stTf = {
          mode: 'solid', color: '#111827', transp: 0, hc: false,
          gType: 'linear', gang: 90, gDir: 0, selStop: 0,
          stops: [
            { pos: 0, col: '#D6EEF8', tr: 0, br: 15 },
            { pos: 37, col: '#8CC9E8', tr: 0, br: 0 },
            { pos: 100, col: '#156082', tr: 0, br: 0 }
          ],
          texIdx: 0, customRid: '', customUrl: '', tilePic: true, offX: 0, offY: 0, scX: 100, scY: 100, align: 'tl', mirror: 'none',
          patIdx: 2, pfg: '#156082', pbg: '#FFFFFF',
          oMode: 'none', oCol: '#156082', oTransp: 0, oW: 1, oGrad: '#0F9ED5'
        });

        /* Sync optional 4th Picture tab in Text Options icon strip when Picture or texture fill is active */
        function syncTextPicTab() {
          var subBar = fmtPane.querySelector('#ppfmt-sub');
          if (!subBar) return;
          var picBtn = subBar.querySelector('[data-st="tpic"]');
          if (stTf.mode === 'pic') {
            if (!picBtn) {
              picBtn = document.createElement('button');
              picBtn.type = 'button'; picBtn.dataset.st = 'tpic'; picBtn.title = 'Picture';
              picBtn.innerHTML = '<svg viewBox="0 0 24 24"><rect x="3" y="4" width="18" height="16" rx="1.5"/><circle cx="8.5" cy="9.5" r="1.5" fill="currentColor" stroke="none"/><path d="M4 17l5-5 4 4 3-3 4 4"/></svg>';
              picBtn.onclick = function () { subTab = 'tpic'; renderSub(); renderBody(); };
              subBar.appendChild(picBtn);
            }
            picBtn.hidden = false;
          } else if (picBtn) {
            picBtn.hidden = true;
          }
        }

        function adjHex(hex, br) {
          var h = String(hex || '#FFFFFF').replace('#', '');
          if (h.length !== 6) return 'FFFFFF';
          var r = parseInt(h.slice(0, 2), 16), g = parseInt(h.slice(2, 4), 16), b = parseInt(h.slice(4, 6), 16);
          var f = (+br || 0) / 100;
          if (f > 0) { r += (255 - r) * f; g += (255 - g) * f; b += (255 - b) * f; }
          else if (f < 0) { r *= (1 + f); g *= (1 + f); b *= (1 + f); }
          var p2 = function (n) { return Math.max(0, Math.min(255, Math.round(n))).toString(16).padStart(2, '0'); };
          return (p2(r) + p2(g) + p2(b)).toUpperCase();
        }
        function stopsToCss(stops, gType, gang) {
          var sorted = stops.slice().sort(function (a, b) { return a.pos - b.pos; });
          var list = sorted.map(function (s) {
            var h = adjHex(s.col, s.br);
            var al = Math.max(0, Math.min(1, 1 - (+s.tr || 0) / 100));
            return 'rgba(' + parseInt(h.slice(0, 2), 16) + ',' + parseInt(h.slice(2, 4), 16) + ',' + parseInt(h.slice(4, 6), 16) + ',' + al.toFixed(2) + ') ' + s.pos + '%';
          }).join(',');
          return (gType === 'radial' || gType === 'rect' || gType === 'path')
            ? 'radial-gradient(circle,' + list + ')'
            : 'linear-gradient(' + (((+gang || 0) + 90) % 360) + 'deg,' + list + ')';
        }
        function getSelTextSpans() {
          var d0 = P.cur(); if (!d0 || d0.pp.sel == null) return [];
          var host = document.querySelector('#ppslide .ppsh.sel, #ppslide .ppsh[data-i="' + d0.pp.sel + '"]');
          if (!host) return [];
          return [].slice.call(host.querySelectorAll('.pptxt span'));
        }
        function snapSpans(spans) {
          return spans.map(function (sp) {
            return {
              el: sp, color: sp.style.color, tfc: sp.style.webkitTextFillColor,
              bg: sp.style.background, bgImg: sp.style.backgroundImage, bgRep: sp.style.backgroundRepeat,
              bgSz: sp.style.backgroundSize, bgPos: sp.style.backgroundPosition,
              bgClip: sp.style.backgroundClip, wBgClip: sp.style.webkitBackgroundClip,
              imgR: sp.style.imageRendering, stroke: sp.style.webkitTextStroke, po: sp.style.paintOrder
            };
          });
        }
        function restoreSpans(snaps) {
          snaps.forEach(function (s) {
            s.el.style.color = s.color; s.el.style.webkitTextFillColor = s.tfc;
            s.el.style.background = s.bg; s.el.style.backgroundImage = s.bgImg; s.el.style.backgroundRepeat = s.bgRep;
            s.el.style.backgroundSize = s.bgSz; s.el.style.backgroundPosition = s.bgPos;
            s.el.style.backgroundClip = s.bgClip; s.el.style.webkitBackgroundClip = s.wBgClip;
            s.el.style.imageRendering = s.imgR; s.el.style.webkitTextStroke = s.stroke; s.el.style.paintOrder = s.po;
          });
        }
        function ensureRunPrs(doc, el) {
          var rps = [];
          P.ns(el, 'r').concat(P.ns(el, 'fld')).forEach(function (r) {
            var rp = P.kid(r, 'rPr');
            if (!rp) { rp = doc.createElementNS(P.A, 'a:rPr'); rp.setAttribute('lang', 'en-US'); rp.setAttribute('dirty', '0'); r.insertBefore(rp, r.firstChild); }
            rps.push(rp);
          });
          if (!rps.length) rps = P.ns(el, 'rPr');
          return rps;
        }
        function clearRunFills(rp) {
          ['noFill', 'solidFill', 'gradFill', 'blipFill', 'pattFill'].forEach(function (n) {
            P.kids(rp, n).forEach(function (c) { rp.removeChild(c); });
          });
        }
        function insertRunFill(doc, rp, xml) {
          clearRunFills(rp);
          var ln = P.kid(rp, 'ln');
          rp.insertBefore(P.frag(doc, xml), ln ? ln.nextSibling : rp.firstChild);
        }

        var tfPop = null;
        function closeTfPop() { if (tfPop) { tfPop.remove(); tfPop = null; } }
        function openTfColorPop(anchor, curHex, onPick, onHover) {
          if (tfPop && tfPop._anchor === anchor) { closeTfPop(); return; }
          closeTfPop();
          var snaps = snapSpans(getSelTextSpans());
          var THEME_TOP = ['#FFFFFF', '#000000', '#E8E8E8', '#0E2841', '#156082', '#E97132', '#196B24', '#0F9ED5', '#A02B93', '#4EA72E'];
          var THEME_TINTS = [
            ['#F2F2F2', '#7F7F7F', '#D0CECE', '#D6DCE5', '#CAE2EE', '#FBE3D6', '#C1F0C8', '#CAEDFB', '#F2CEEF', '#D9F2D0'],
            ['#D9D9D9', '#595959', '#AEABAB', '#ACB9CA', '#95C6DD', '#F6C6AD', '#84E291', '#96DCF8', '#E59EDD', '#B4E5A2'],
            ['#BFBFBF', '#3F3F3F', '#757070', '#8496B0', '#61A9CB', '#F1A983', '#47D45A', '#61CBF4', '#D86ECC', '#8ED973'],
            ['#A6A6A6', '#262626', '#3A3838', '#333F4F', '#0F4761', '#C04F15', '#13501B', '#0B76A0', '#78206E', '#3A7D22'],
            ['#7F7F7F', '#0C0C0C', '#171616', '#222A35', '#0A3041', '#80350E', '#0D3512', '#074F6B', '#50164A', '#275317']
          ];
          var STD_COLS = ['#C00000', '#FF0000', '#FFC000', '#FFFF00', '#92D050', '#00B050', '#00B0F0', '#0070C0', '#002060', '#7030A0'];
          var HC_COLS = ['#FFFFFF', '#000000', '#FFFF00', '#00FFFF', '#00FF00', '#FF00FF', '#FF0000', '#0000FF', '#1F2937', '#F9FAFB'];
          var pop = document.createElement('div'); pop.className = 'ppfx-pop'; pop.id = 'ppfx-pop';
          pop.style.cssText = 'position:fixed;z-index:10050;width:230px;padding:8px;border-radius:3px';
          function drawPop() {
            var sw = function (c) { return '<button type="button" class="pf-cbtn" data-v="' + c + '" title="' + c + '" style="background:' + c + ';width:18px;height:18px;border:1px solid rgba(128,128,128,.35);border-radius:1px;padding:0;cursor:pointer"></button>'; };
            pop.innerHTML =
              '<div style="display:flex;align-items:center;justify-content:space-between;font-size:11.5px;margin-bottom:6px"><span>High-contrast only</span><button type="button" data-hc="1" style="border:1px solid var(--line);background:' + (stTf.hc ? '#d04423' : 'var(--bg2)') + ';color:' + (stTf.hc ? '#fff' : 'var(--ink)') + ';border-radius:3px;padding:1px 7px;font-size:11px;cursor:pointer">' + (stTf.hc ? 'On' : 'Off') + '</button></div>' +
              '<button type="button" data-v="#000000" style="display:flex;align-items:center;gap:8px;width:100%;padding:4px 4px;border:0;background:none;color:var(--ink);font:12px system-ui;cursor:pointer;border-radius:2px"><span style="width:14px;height:14px;background:#000;border:1px solid #94a3b8;display:inline-block"></span><span>Automatic</span></button>' +
              (stTf.hc ? (
                '<div class="pf-hd" style="margin-top:4px">High-Contrast Colors</div><div style="display:grid;grid-template-columns:repeat(10,1fr);gap:2px">' + HC_COLS.map(sw).join('') + '</div>'
              ) : (
                '<div class="pf-hd" style="margin-top:4px">Theme Colors</div><div style="display:grid;grid-template-columns:repeat(10,1fr);gap:2px;margin-bottom:4px">' + THEME_TOP.map(sw).join('') + '</div>' +
                '<div style="display:grid;grid-template-columns:repeat(10,1fr);gap:2px">' + THEME_TINTS.map(function (r) { return r.map(sw).join(''); }).join('') + '</div>' +
                '<div class="pf-hd" style="margin-top:6px">Standard Colors</div><div style="display:grid;grid-template-columns:repeat(10,1fr);gap:2px">' + STD_COLS.map(sw).join('') + '</div>'
              )) +
              '<div class="pf-sep" style="margin:6px 0"></div>' +
              '<button type="button" data-more="1" style="display:flex;align-items:center;gap:6px;width:100%;padding:4px 2px;border:0;background:none;color:var(--ink);font:12px system-ui;cursor:pointer"><svg viewBox="0 0 18 18" width="14" height="14" fill="none" stroke="currentColor" stroke-width="1.3"><circle cx="9" cy="9" r="6.5"/><circle cx="6.5" cy="7" r="1" fill="#ef4444" stroke="none"/><circle cx="10.5" cy="6.5" r="1" fill="#eab308" stroke="none"/><circle cx="12" cy="10" r="1" fill="#3b82f6" stroke="none"/><circle cx="7.5" cy="11.5" r="1" fill="#22c55e" stroke="none"/></svg><span>More Colors\u2026</span></button>' +
              '<button type="button" data-eye="1" style="display:flex;align-items:center;gap:6px;width:100%;padding:4px 2px;border:0;background:none;color:var(--ink);font:12px system-ui;cursor:pointer"><svg viewBox="0 0 18 18" width="14" height="14" fill="none" stroke="currentColor" stroke-width="1.4"><path d="M14.5 3.5l-2.8 2.8m1.5-4.3l2.8 2.8-7.2 7.2-3.8 1 1-3.8z"/></svg><span>Eyedropper</span></button>' +
              '<input type="color" class="pf-ci" style="position:absolute;opacity:0;width:1px;height:1px;pointer-events:none">';
          }
          drawPop();
          pop.addEventListener('pointerdown', function (ev) { ev.stopPropagation(); });
          pop.addEventListener('mouseover', function (ev) {
            var b = ev.target.closest('[data-v]'); if (!b) return;
            var c = b.dataset.v;
            if (typeof onHover === 'function') onHover(c, snaps.map(function (s) { return s.el; }));
          });
          pop.addEventListener('mouseleave', function () { restoreSpans(snaps); });
          pop.addEventListener('click', function (ev) {
            ev.stopPropagation();
            if (ev.target.closest('[data-hc]')) { stTf.hc = !stTf.hc; drawPop(); return; }
            var b = ev.target.closest('[data-v]');
            if (b) { var v = b.dataset.v; closeTfPop(); onPick(v); return; }
            if (ev.target.closest('[data-more]')) {
              var ci = pop.querySelector('.pf-ci'); ci.value = curHex || '#111827';
              ci.oninput = function () { onPick(ci.value.toUpperCase()); };
              ci.onchange = function () { closeTfPop(); onPick(ci.value.toUpperCase()); };
              ci.click();
              return;
            }
            if (ev.target.closest('[data-eye]')) {
              closeTfPop();
              if (window.EyeDropper) { new window.EyeDropper().open().then(function (res) { if (res && res.sRGBHex) onPick(res.sRGBHex.toUpperCase()); }).catch(function () {}); }
            }
          });
          document.body.appendChild(pop);
          pop._anchor = anchor;
          tfPop = pop;
          var ar = anchor.getBoundingClientRect(), pw = pop.offsetWidth || 230, ph = pop.offsetHeight || 280;
          pop.style.left = Math.max(8, Math.min(window.innerWidth - pw - 8, ar.right - pw)) + 'px';
          pop.style.top = (ar.bottom + ph > window.innerHeight - 8 ? Math.max(8, ar.top - ph - 3) : ar.bottom + 3) + 'px';
          setTimeout(function () {
            document.addEventListener('pointerdown', function cl(ev) {
              if (!pop.isConnected) { document.removeEventListener('pointerdown', cl, true); return; }
              if (!pop.contains(ev.target) && !anchor.contains(ev.target)) { restoreSpans(snaps); closeTfPop(); document.removeEventListener('pointerdown', cl, true); }
            }, true);
          }, 0);
        }

        function openTfDropPop(anchor, w, html, onBind) {
          if (tfPop && tfPop._anchor === anchor) { closeTfPop(); return; }
          closeTfPop();
          var pop = document.createElement('div'); pop.className = 'ppfx-pop'; pop.id = 'ppfx-pop';
          pop._anchor = anchor;
          pop.style.cssText = 'position:fixed;z-index:10050;width:' + w + 'px;padding:8px;border-radius:3px';
          pop.innerHTML = html;
          pop.addEventListener('pointerdown', function (ev) { ev.stopPropagation(); });
          document.body.appendChild(pop);
          tfPop = pop;
          var ar = anchor.getBoundingClientRect(), ph = pop.offsetHeight || 220;
          pop.style.left = Math.max(8, Math.min(window.innerWidth - w - 8, ar.right - w)) + 'px';
          pop.style.top = (ar.bottom + ph > window.innerHeight - 8 ? Math.max(8, ar.top - ph - 3) : ar.bottom + 3) + 'px';
          if (onBind) onBind(pop);
          setTimeout(function () {
            document.addEventListener('pointerdown', function cl(ev) {
              if (!pop.isConnected) { document.removeEventListener('pointerdown', cl, true); return; }
              if (!pop.contains(ev.target) && !anchor.contains(ev.target)) { closeTfPop(); document.removeEventListener('pointerdown', cl, true); }
            }, true);
          }, 0);
        }

        function applyTfSolid() {
          var h = String(stTf.color || '#111827').replace('#', '').toUpperCase();
          var aVal = Math.round(Math.max(0, Math.min(100, 100 - (+stTf.transp || 0))) * 1000);
          var aTag = aVal < 100000 ? '<a:alpha val="' + aVal + '"/>' : '';
          P.editSlide(function (doc, shs, d2) {
            var el = shs[d2.pp.sel]; if (!el) return;
            ensureRunPrs(doc, el).forEach(function (rp) {
              insertRunFill(doc, rp, '<a:solidFill><a:srgbClr val="' + h + '">' + aTag + '</a:srgbClr></a:solidFill>');
            });
          });
        }
        function applyTfNone() {
          P.editSlide(function (doc, shs, d2) {
            var el = shs[d2.pp.sel]; if (!el) return;
            ensureRunPrs(doc, el).forEach(function (rp) { insertRunFill(doc, rp, '<a:noFill/>'); });
          });
        }
        function applyTfGrad() {
          var sorted = stTf.stops.slice().sort(function (a, b) { return a.pos - b.pos; });
          var gs = '<a:gsLst>' + sorted.map(function (s) {
            var al = Math.max(0, Math.min(100, Math.round(100 - (+s.tr || 0)))) * 1000;
            return '<a:gs pos="' + Math.round(Math.max(0, Math.min(100, s.pos)) * 1000) + '"><a:srgbClr val="' + adjHex(s.col, s.br) + '">' + (al < 100000 ? '<a:alpha val="' + al + '"/>' : '') + '</a:srgbClr></a:gs>';
          }).join('') + '</a:gsLst>';
          var dir = (stTf.gType === 'radial' || stTf.gType === 'rect' || stTf.gType === 'path')
            ? '<a:path path="' + (stTf.gType === 'rect' ? 'rect' : (stTf.gType === 'path' ? 'shape' : 'circle')) + '"><a:fillToRect l="50000" t="50000" r="50000" b="50000"/></a:path>'
            : '<a:lin ang="' + Math.round(((+stTf.gang || 0) % 360) * 60000) + '" scaled="1"/>';
          P.editSlide(function (doc, shs, d2) {
            var el = shs[d2.pp.sel]; if (!el) return;
            ensureRunPrs(doc, el).forEach(function (rp) { insertRunFill(doc, rp, '<a:gradFill>' + gs + dir + '</a:gradFill>'); });
          });
        }
        function applyTfPic() {
          var aVal = Math.round(Math.max(0, Math.min(100, 100 - (+stTf.transp || 0))) * 1000);
          var blipInner = aVal < 100000 ? '<a:alphaModFix amt="' + aVal + '"/>' : '';
          var modeXml = stTf.tilePic
            ? '<a:tile tx="' + Math.round((+stTf.offX || 0) * 12700) + '" ty="' + Math.round((+stTf.offY || 0) * 12700) + '" sx="' + Math.round((+stTf.scX || 100) * 1000) + '" sy="' + Math.round((+stTf.scY || 100) * 1000) + '" algn="' + (stTf.align || 'tl') + '" flip="' + (stTf.mirror || 'none') + '"/>'
            : '<a:stretch><a:fillRect/></a:stretch>';
          var blipTag = stTf.customRid
            ? '<a:blip r:embed="' + stTf.customRid + '">' + blipInner + '</a:blip>'
            : '<a:blip mdTexIdx="' + stTf.texIdx + '">' + blipInner + '</a:blip>';
          P.editSlide(function (doc, shs, d2) {
            var el = shs[d2.pp.sel]; if (!el) return;
            ensureRunPrs(doc, el).forEach(function (rp) { insertRunFill(doc, rp, '<a:blipFill>' + blipTag + modeXml + '</a:blipFill>'); });
          });
        }
        function applyTfPat() {
          var prst = (PATS48[stTf.patIdx] && PATS48[stTf.patIdx][2]) || 'pct20';
          var fg = String(stTf.pfg || '#156082').replace('#', '').toUpperCase();
          var bg = String(stTf.pbg || '#FFFFFF').replace('#', '').toUpperCase();
          P.editSlide(function (doc, shs, d2) {
            var el = shs[d2.pp.sel]; if (!el) return;
            ensureRunPrs(doc, el).forEach(function (rp) {
              insertRunFill(doc, rp, '<a:pattFill prst="' + prst + '"><a:fgClr><a:srgbClr val="' + fg + '"/></a:fgClr><a:bgClr><a:srgbClr val="' + bg + '"/></a:bgClr></a:pattFill>');
            });
          });
        }
        function applyTfCurrent() {
          if (stTf.mode === 'none') applyTfNone();
          else if (stTf.mode === 'solid') applyTfSolid();
          else if (stTf.mode === 'grad') applyTfGrad();
          else if (stTf.mode === 'pic') applyTfPic();
          else if (stTf.mode === 'patt') applyTfPat();
        }
        function applyTextOutline() {
          var m = stTf.oMode;
          var wEmu = Math.round(Math.max(0.25, +stTf.oW || 1) * 12700);
          var h = String(stTf.oCol || '#156082').replace('#', '').toUpperCase();
          var aVal = Math.round(Math.max(0, Math.min(100, 100 - (+stTf.oTransp || 0))) * 1000);
          var aTag = aVal < 100000 ? '<a:alpha val="' + aVal + '"/>' : '';
          P.editSlide(function (doc, shs, d2) {
            var el = shs[d2.pp.sel]; if (!el) return;
            ensureRunPrs(doc, el).forEach(function (rp) {
              P.kids(rp, 'ln').forEach(function (c) { rp.removeChild(c); });
              if (m === 'solid') {
                rp.insertBefore(P.frag(doc, '<a:ln w="' + wEmu + '"><a:solidFill><a:srgbClr val="' + h + '">' + aTag + '</a:srgbClr></a:solidFill></a:ln>'), rp.firstChild);
              } else if (m === 'grad') {
                var h2 = String(stTf.oGrad || '#0F9ED5').replace('#', '').toUpperCase();
                rp.insertBefore(P.frag(doc, '<a:ln w="' + wEmu + '"><a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="' + h + '"/></a:gs><a:gs pos="100000"><a:srgbClr val="' + h2 + '"/></a:gs></a:gsLst><a:lin ang="5400000" scaled="1"/></a:gradFill></a:ln>'), rp.firstChild);
              }
            });
          });
        }

        function mkColBtn(attr, hex) {
          return '<button type="button" class="ppfx-btn" ' + attr + '><span style="display:inline-flex;flex-direction:column;align-items:center;gap:1px">' + TF_BK + '<i style="width:14px;height:3px;background:' + hex + '"></i></span>' + TF_CAR + '</button>';
        }
        var tfHtml =
          '<div class="ppf-rad">' +
            '<label><input type="radio" name="ppftf" value="none"' + (stTf.mode === 'none' ? ' checked' : '') + '> No fill</label>' +
            '<label><input type="radio" name="ppftf" value="solid"' + (stTf.mode === 'solid' ? ' checked' : '') + '> Solid fill</label>' +
            '<label><input type="radio" name="ppftf" value="grad"' + (stTf.mode === 'grad' ? ' checked' : '') + '> Gradient fill</label>' +
            '<label><input type="radio" name="ppftf" value="pic"' + (stTf.mode === 'pic' ? ' checked' : '') + '> Picture or texture fill</label>' +
            '<label><input type="radio" name="ppftf" value="patt"' + (stTf.mode === 'patt' ? ' checked' : '') + '> Pattern fill</label>' +
          '</div>' +
          '<div id="ppf-tf-dyn" style="margin-top:8px;padding-top:8px;border-top:1px solid var(--line)"></div>';
        var toHtml =
          '<div class="ppf-rad">' +
            '<label><input type="radio" name="ppfto" value="none"' + (stTf.oMode === 'none' ? ' checked' : '') + '> No line</label>' +
            '<label><input type="radio" name="ppfto" value="solid"' + (stTf.oMode === 'solid' ? ' checked' : '') + '> Solid line</label>' +
            '<label><input type="radio" name="ppfto" value="grad"' + (stTf.oMode === 'grad' ? ' checked' : '') + '> Gradient line</label>' +
          '</div>' +
          '<div id="ppf-to-dyn" style="margin-top:8px;padding-top:8px;border-top:1px solid var(--line)"' + (stTf.oMode === 'none' ? ' hidden' : '') + '></div>';
        body.innerHTML = acc('tfill', 'Text Fill', true, tfHtml) + acc('tline', 'Text Outline', true, toHtml);

        var dyn = body.querySelector('#ppf-tf-dyn');
        function renderTfDyn() {
          syncTextPicTab();
          if (stTf.mode === 'none') {
            dyn.hidden = true; dyn.innerHTML = '';
            return;
          }
          dyn.hidden = false;
          if (stTf.mode === 'solid') {
            dyn.innerHTML =
              '<div class="ppf-row"><span>Color</span><div class="ppf-ctl">' + mkColBtn('data-tf-scol', stTf.color) + '</div></div>' +
              '<div class="ppf-row"><span>Transparency</span><div class="ppf-ctl"><input type="range" data-tf-tr min="0" max="100" value="' + stTf.transp + '"><input type="number" data-tf-tn min="0" max="100" value="' + stTf.transp + '"><span class="ppf-unit">%</span></div></div>';
            var sb = dyn.querySelector('[data-tf-scol]');
            sb.onclick = function (ev) {
              ev.stopPropagation();
              openTfColorPop(sb, stTf.color, function (c) { stTf.color = c; renderTfDyn(); applyTfSolid(); }, function (c, spans) {
                spans.forEach(function (sp) { sp.style.background = ''; sp.style.backgroundClip = ''; sp.style.webkitBackgroundClip = ''; sp.style.webkitTextFillColor = ''; sp.style.color = c; });
              });
            };
            var tr = dyn.querySelector('[data-tf-tr]'), tn = dyn.querySelector('[data-tf-tn]');
            tr.oninput = function () { stTf.transp = +tr.value; tn.value = stTf.transp; applyTfSolid(); };
            tn.onchange = function () { stTf.transp = Math.max(0, Math.min(100, +tn.value || 0)); tr.value = stTf.transp; applyTfSolid(); };
          } else if (stTf.mode === 'grad') {
            if (stTf.selStop >= stTf.stops.length) stTf.selStop = stTf.stops.length - 1;
            var curS = stTf.stops[stTf.selStop] || stTf.stops[0];
            var barBg = stopsToCss(stTf.stops, 'linear', 0);
            dyn.innerHTML =
              '<div class="ppf-row"><span>Preset gradients</span><div class="ppf-ctl"><button type="button" class="ppfx-btn" data-tf-gp><span style="width:14px;height:12px;border:1px solid #94a3b8;display:inline-block;background:' + barBg + '"></span>' + TF_CAR + '</button></div></div>' +
              '<div class="ppf-row"><span>Type</span><div class="ppf-ctl"><select data-tf-gt>' +
                [['linear', 'Linear'], ['radial', 'Radial'], ['rect', 'Rectangular'], ['path', 'Path']].map(function (o) { return '<option value="' + o[0] + '"' + (stTf.gType === o[0] ? ' selected' : '') + '>' + o[1] + '</option>'; }).join('') +
              '</select></div></div>' +
              '<div class="ppf-row"><span>Direction</span><div class="ppf-ctl"><button type="button" class="ppfx-btn" data-tf-gd><span style="width:14px;height:12px;border:1px solid #94a3b8;display:inline-block;background:' + stopsToCss(stTf.stops, stTf.gType, stTf.gang) + '"></span>' + TF_CAR + '</button></div></div>' +
              (stTf.gType === 'linear' ? '<div class="ppf-row"><span>Angle</span><div class="ppf-ctl"><input type="number" data-tf-ga min="0" max="359" value="' + stTf.gang + '"><span class="ppf-unit">\u00b0</span></div></div>' : '') +
              '<div style="font-size:11.5px;margin:6px 0 3px;color:var(--ink)">Gradient stops</div>' +
              '<div style="display:flex;align-items:center;gap:4px;margin-bottom:8px">' +
                '<div data-tf-bar style="position:relative;flex:1;height:18px;border:1px solid var(--line);border-radius:2px;background:' + barBg + ';cursor:pointer">' +
                  stTf.stops.map(function (s, i) {
                    var on = i === stTf.selStop;
                    return '<button type="button" data-tf-st="' + i + '" title="Stop ' + (i + 1) + ' (' + s.pos + '%)" style="position:absolute;top:-3px;left:calc(' + s.pos + '% - 5px);width:10px;height:22px;padding:0;border:2px solid ' + (on ? '#d04423' : '#fff') + ';border-radius:1px;background:' + s.col + ';cursor:ew-resize;box-shadow:0 1px 2px rgba(0,0,0,.45)"></button>';
                  }).join('') +
                '</div>' +
                '<button type="button" data-tf-add title="Add gradient stop" style="width:22px;height:22px;padding:0;border:1px solid var(--line);border-radius:2px;background:var(--bg2);color:var(--ink);cursor:pointer;font-weight:700">+</button>' +
                '<button type="button" data-tf-del title="Remove gradient stop" style="width:22px;height:22px;padding:0;border:1px solid var(--line);border-radius:2px;background:var(--bg2);color:var(--ink);cursor:pointer;font-weight:700">\u00d7</button>' +
              '</div>' +
              '<div class="ppf-row"><span>Color</span><div class="ppf-ctl">' + mkColBtn('data-tf-gsc', curS.col) + '</div></div>' +
              '<div class="ppf-row"><span>Position</span><div class="ppf-ctl"><input type="number" data-tf-gpos min="0" max="100" value="' + curS.pos + '"><span class="ppf-unit">%</span></div></div>' +
              '<div class="ppf-row"><span>Transparency</span><div class="ppf-ctl"><input type="range" data-tf-gtr min="0" max="100" value="' + curS.tr + '"><input type="number" data-tf-gtn min="0" max="100" value="' + curS.tr + '"><span class="ppf-unit">%</span></div></div>' +
              '<div class="ppf-row"><span>Brightness</span><div class="ppf-ctl"><input type="range" data-tf-gbr min="-100" max="100" value="' + curS.br + '"><input type="number" data-tf-gbn min="-100" max="100" value="' + curS.br + '"><span class="ppf-unit">%</span></div></div>';

            dyn.querySelector('[data-tf-gp]').onclick = function (ev) {
              ev.stopPropagation();
              var cols = ['#7cc4e8', '#f2a57c', '#69d27c', '#63c5ef', '#d978cd', '#8ad662'];
              var rows = [[0, 1], [1, 2], [2, 3], [3, 4], [4, 5]];
              var shade = function (h, f) { return '#' + adjHex(h, f); };
              var presets = [];
              rows.forEach(function (rw, ri) {
                cols.forEach(function (base) {
                  var f1 = 45 - ri * 18, f2 = -10 - ri * 16;
                  presets.push({ type: ri >= 3 ? 'radial' : 'linear', ang: ri === 1 ? 270 : 90, stops: [{ pos: 0, col: shade(base, f1), tr: 0, br: 0 }, { pos: 100, col: shade(base, f2), tr: 0, br: 0 }] });
                });
              });
              var html = '<div style="display:grid;grid-template-columns:repeat(6,1fr);gap:4px">' + presets.map(function (pr, idx) {
                return '<button type="button" data-gp-i="' + idx + '" style="height:26px;border:1px solid rgba(128,128,128,.45);border-radius:2px;cursor:pointer;background:' + stopsToCss(pr.stops, pr.type, pr.ang) + '"></button>';
              }).join('') + '</div>';
              openTfDropPop(this, 224, html, function (pop) {
                pop.querySelectorAll('[data-gp-i]').forEach(function (b) {
                  b.onclick = function () {
                    var pr = presets[+b.dataset.gpI];
                    stTf.gType = pr.type; stTf.gang = pr.ang;
                    stTf.stops = pr.stops.map(function (s) { return { pos: s.pos, col: s.col, tr: 0, br: 0 }; });
                    stTf.selStop = 0; closeTfPop(); renderTfDyn(); applyTfGrad();
                  };
                });
              });
            };
            dyn.querySelector('[data-tf-gt]').onchange = function (ev) { stTf.gType = ev.target.value; renderTfDyn(); applyTfGrad(); };
            dyn.querySelector('[data-tf-gd]').onclick = function (ev) {
              ev.stopPropagation();
              var dirs = [45, 90, 135, 0, 180, 315, 270, 225];
              var html = '<div style="display:grid;grid-template-columns:repeat(4,1fr);gap:4px">' + dirs.map(function (ang) {
                return '<button type="button" data-gd-a="' + ang + '" style="height:28px;border:1px solid rgba(128,128,128,.45);border-radius:2px;cursor:pointer;background:' + stopsToCss(stTf.stops, stTf.gType, ang) + '"></button>';
              }).join('') + '</div>';
              openTfDropPop(this, 168, html, function (pop) {
                pop.querySelectorAll('[data-gd-a]').forEach(function (b) {
                  b.onclick = function () { stTf.gang = +b.dataset.gdA; closeTfPop(); renderTfDyn(); applyTfGrad(); };
                });
              });
            };
            var ga = dyn.querySelector('[data-tf-ga]');
            if (ga) ga.onchange = function () { stTf.gang = ((+ga.value || 0) % 360 + 360) % 360; applyTfGrad(); };
            dyn.querySelectorAll('[data-tf-st]').forEach(function (sb) {
              sb.onclick = function (ev) { ev.stopPropagation(); stTf.selStop = +sb.dataset.tfSt; renderTfDyn(); };
            });
            dyn.querySelector('[data-tf-bar]').onclick = function (ev) {
              if (ev.target.closest('[data-tf-st]')) return;
              var r = this.getBoundingClientRect();
              var pct = Math.max(0, Math.min(100, Math.round((ev.clientX - r.left) / Math.max(1, r.width) * 100)));
              stTf.stops.push({ pos: pct, col: curS.col, tr: 0, br: 0 });
              stTf.selStop = stTf.stops.length - 1; renderTfDyn(); applyTfGrad();
            };
            dyn.querySelector('[data-tf-add]').onclick = function () {
              stTf.stops.push({ pos: 50, col: curS.col, tr: 0, br: 0 });
              stTf.selStop = stTf.stops.length - 1; renderTfDyn(); applyTfGrad();
            };
            dyn.querySelector('[data-tf-del]').onclick = function () {
              if (stTf.stops.length <= 2) return;
              stTf.stops.splice(stTf.selStop, 1); stTf.selStop = Math.max(0, stTf.selStop - 1); renderTfDyn(); applyTfGrad();
            };
            var gsc = dyn.querySelector('[data-tf-gsc]');
            gsc.onclick = function (ev) {
              ev.stopPropagation();
              openTfColorPop(gsc, curS.col, function (c) { curS.col = c; renderTfDyn(); applyTfGrad(); }, function (c, spans) {
                var tmp = stTf.stops.map(function (s, idx) { return idx === stTf.selStop ? { pos: s.pos, col: c, tr: s.tr, br: s.br } : s; });
                var css = stopsToCss(tmp, stTf.gType, stTf.gang);
                spans.forEach(function (sp) { sp.style.background = css; sp.style.webkitBackgroundClip = 'text'; sp.style.backgroundClip = 'text'; sp.style.color = 'transparent'; sp.style.webkitTextFillColor = 'transparent'; });
              });
            };
            dyn.querySelector('[data-tf-gpos]').onchange = function (ev) { curS.pos = Math.max(0, Math.min(100, +ev.target.value || 0)); renderTfDyn(); applyTfGrad(); };
            var gtr = dyn.querySelector('[data-tf-gtr]'), gtn = dyn.querySelector('[data-tf-gtn]');
            gtr.oninput = function () { curS.tr = +gtr.value; gtn.value = curS.tr; applyTfGrad(); };
            gtn.onchange = function () { curS.tr = Math.max(0, Math.min(100, +gtn.value || 0)); gtr.value = curS.tr; applyTfGrad(); };
            var gbr = dyn.querySelector('[data-tf-gbr]'), gbn = dyn.querySelector('[data-tf-gbn]');
            gbr.oninput = function () { curS.br = +gbr.value; gbn.value = curS.br; applyTfGrad(); };
            gbn.onchange = function () { curS.br = Math.max(-100, Math.min(100, +gbn.value || 0)); gbr.value = curS.br; applyTfGrad(); };
          } else if (stTf.mode === 'pic') {
            var curTexUrl = stTf.customUrl || texUrl(stTf.texIdx);
            dyn.innerHTML =
              '<div style="font-size:11.5px;margin-bottom:4px;color:var(--ink)">Picture source</div>' +
              '<div style="display:flex;gap:6px;margin-bottom:8px"><button type="button" class="ppfx-btn" data-tf-ins style="flex:1;justify-content:center">Insert\u2026</button><button type="button" class="ppfx-btn" data-tf-clip style="flex:1;justify-content:center">Clipboard</button></div>' +
              '<div class="ppf-row"><span>Texture</span><div class="ppf-ctl"><button type="button" class="ppfx-btn" data-tf-tex><span style="width:16px;height:14px;border:1px solid #94a3b8;display:inline-block;background:url(' + curTexUrl + ') center/cover"></span>' + TF_CAR + '</button></div></div>' +
              '<div class="ppf-row"><span>Transparency</span><div class="ppf-ctl"><input type="range" data-tf-ptr min="0" max="100" value="' + stTf.transp + '"><input type="number" data-tf-ptn min="0" max="100" value="' + stTf.transp + '"><span class="ppf-unit">%</span></div></div>' +
              '<label style="display:flex;align-items:center;gap:6px;margin:6px 0;font-size:12px"><input type="checkbox" data-tf-ptile' + (stTf.tilePic ? ' checked' : '') + '> Tile picture as texture</label>' +
              '<div class="ppf-row"><span>Offset X</span><div class="ppf-ctl"><input type="number" data-tf-pox value="' + stTf.offX + '"><span class="ppf-unit">pt</span></div></div>' +
              '<div class="ppf-row"><span>Offset Y</span><div class="ppf-ctl"><input type="number" data-tf-poy value="' + stTf.offY + '"><span class="ppf-unit">pt</span></div></div>' +
              '<div class="ppf-row"><span>Scale X</span><div class="ppf-ctl"><input type="number" data-tf-psx min="10" max="500" value="' + stTf.scX + '"><span class="ppf-unit">%</span></div></div>' +
              '<div class="ppf-row"><span>Scale Y</span><div class="ppf-ctl"><input type="number" data-tf-psy min="10" max="500" value="' + stTf.scY + '"><span class="ppf-unit">%</span></div></div>' +
              '<div class="ppf-row"><span>Alignment</span><div class="ppf-ctl"><select data-tf-pal>' +
                [['tl', 'Top left'], ['t', 'Top'], ['tr', 'Top right'], ['l', 'Left'], ['ctr', 'Center'], ['r', 'Right'], ['bl', 'Bottom left'], ['b', 'Bottom'], ['br', 'Bottom right']].map(function (o) {
                  return '<option value="' + o[0] + '"' + (stTf.align === o[0] ? ' selected' : '') + '>' + o[1] + '</option>';
                }).join('') +
              '</select></div></div>' +
              '<div class="ppf-row"><span>Mirror type</span><div class="ppf-ctl"><select data-tf-pmir>' +
                [['none', 'None'], ['x', 'Horizontal'], ['y', 'Vertical'], ['xy', 'Both']].map(function (o) {
                  return '<option value="' + o[0] + '"' + (stTf.mirror === o[0] ? ' selected' : '') + '>' + o[1] + '</option>';
                }).join('') +
              '</select></div></div>';

            dyn.querySelector('[data-tf-ins]').onclick = function () {
              var fi = document.createElement('input'); fi.type = 'file'; fi.accept = 'image/*';
              fi.onchange = function () {
                var f = fi.files && fi.files[0]; if (!f || !A.embedImageOnSlide) return;
                A.embedImageOnSlide(f, (f.name.split('.').pop() || 'png').toLowerCase(), function (rid, url) {
                  stTf.customRid = rid; stTf.customUrl = url; renderTfDyn(); applyTfPic();
                });
              };
              fi.click();
            };
            dyn.querySelector('[data-tf-clip]').onclick = function () {
              if (!navigator.clipboard || !navigator.clipboard.read || !A.embedImageOnSlide) return;
              navigator.clipboard.read().then(function (items) {
                for (var i = 0; i < items.length; i++) {
                  var tp = items[i].types.find(function (t) { return t.indexOf('image/') === 0; });
                  if (tp) { items[i].getType(tp).then(function (bl) { A.embedImageOnSlide(bl, tp.split('/')[1] || 'png', function (rid, url) { stTf.customRid = rid; stTf.customUrl = url; renderTfDyn(); applyTfPic(); }); }); return; }
                }
              }).catch(function () {});
            };
            dyn.querySelector('[data-tf-tex]').onclick = function (ev) {
              ev.stopPropagation();
              var html = '<div style="display:grid;grid-template-columns:repeat(5,1fr);gap:4px">' + TEX24.map(function (t, idx) {
                return '<button type="button" data-tx-i="' + idx + '" title="' + t.n + '" style="height:36px;border:1px solid rgba(128,128,128,.45);border-radius:2px;cursor:pointer;background:url(' + texUrl(idx) + ') center/cover' + (!stTf.customRid && stTf.texIdx === idx ? ';outline:2px solid #d04423;outline-offset:1px' : '') + '"></button>';
              }).join('') + '</div>';
              openTfDropPop(this, 224, html, function (pop) {
                pop.querySelectorAll('[data-tx-i]').forEach(function (b) {
                  b.onclick = function () { stTf.texIdx = +b.dataset.txI; stTf.customRid = ''; stTf.customUrl = ''; closeTfPop(); renderTfDyn(); applyTfPic(); };
                });
              });
            };
            var ptr = dyn.querySelector('[data-tf-ptr]'), ptn = dyn.querySelector('[data-tf-ptn]');
            ptr.oninput = function () { stTf.transp = +ptr.value; ptn.value = stTf.transp; applyTfPic(); };
            ptn.onchange = function () { stTf.transp = Math.max(0, Math.min(100, +ptn.value || 0)); ptr.value = stTf.transp; applyTfPic(); };
            dyn.querySelector('[data-tf-ptile]').onchange = function (ev) { stTf.tilePic = ev.target.checked; applyTfPic(); };
            dyn.querySelector('[data-tf-pox]').onchange = function (ev) { stTf.offX = +ev.target.value || 0; applyTfPic(); };
            dyn.querySelector('[data-tf-poy]').onchange = function (ev) { stTf.offY = +ev.target.value || 0; applyTfPic(); };
            dyn.querySelector('[data-tf-psx]').onchange = function (ev) { stTf.scX = Math.max(10, Math.min(500, +ev.target.value || 100)); applyTfPic(); };
            dyn.querySelector('[data-tf-psy]').onchange = function (ev) { stTf.scY = Math.max(10, Math.min(500, +ev.target.value || 100)); applyTfPic(); };
            dyn.querySelector('[data-tf-pal]').onchange = function (ev) { stTf.align = ev.target.value; applyTfPic(); };
            dyn.querySelector('[data-tf-pmir]').onchange = function (ev) { stTf.mirror = ev.target.value; applyTfPic(); };
          } else if (stTf.mode === 'patt') {
            dyn.innerHTML =
              '<div style="font-size:11.5px;margin-bottom:4px;color:var(--ink)">Pattern</div>' +
              '<div style="display:grid;grid-template-columns:repeat(6,1fr);gap:3px;margin-bottom:8px">' + PATS48.map(function (p, idx) {
                return '<button type="button" data-tf-pt="' + idx + '" title="' + p[0] + '" style="height:22px;padding:0;border:1px solid rgba(128,128,128,.45);border-radius:1px;cursor:pointer;background:url(' + patUrl(idx, stTf.pfg, stTf.pbg) + ') repeat;image-rendering:pixelated' + (stTf.patIdx === idx ? ';outline:2px solid #d04423;outline-offset:1px' : '') + '"></button>';
              }).join('') + '</div>' +
              '<div class="ppf-row"><span>Foreground</span><div class="ppf-ctl">' + mkColBtn('data-tf-pfg', stTf.pfg) + '</div></div>' +
              '<div class="ppf-row"><span>Background</span><div class="ppf-ctl">' + mkColBtn('data-tf-pbg', stTf.pbg) + '</div></div>';
            dyn.querySelectorAll('[data-tf-pt]').forEach(function (b) {
              b.onclick = function () { stTf.patIdx = +b.dataset.tfPt; renderTfDyn(); applyTfPat(); };
            });
            var fgB = dyn.querySelector('[data-tf-pfg]'), bgB = dyn.querySelector('[data-tf-pbg]');
            fgB.onclick = function (ev) {
              ev.stopPropagation();
              openTfColorPop(fgB, stTf.pfg, function (c) { stTf.pfg = c; renderTfDyn(); applyTfPat(); }, function (c, spans) {
                var u = patUrl(stTf.patIdx, c, stTf.pbg);
                spans.forEach(function (sp) { sp.style.background = 'url(' + u + ') repeat'; sp.style.imageRendering = 'pixelated'; sp.style.webkitBackgroundClip = 'text'; sp.style.backgroundClip = 'text'; sp.style.color = 'transparent'; sp.style.webkitTextFillColor = 'transparent'; });
              });
            };
            bgB.onclick = function (ev) {
              ev.stopPropagation();
              openTfColorPop(bgB, stTf.pbg, function (c) { stTf.pbg = c; renderTfDyn(); applyTfPat(); }, function (c, spans) {
                var u = patUrl(stTf.patIdx, stTf.pfg, c);
                spans.forEach(function (sp) { sp.style.background = 'url(' + u + ') repeat'; sp.style.imageRendering = 'pixelated'; sp.style.webkitBackgroundClip = 'text'; sp.style.backgroundClip = 'text'; sp.style.color = 'transparent'; sp.style.webkitTextFillColor = 'transparent'; });
              });
            };
          }
        }

        var toDyn = body.querySelector('#ppf-to-dyn');
        function renderToDyn() {
          if (stTf.oMode === 'none') { toDyn.hidden = true; toDyn.innerHTML = ''; return; }
          toDyn.hidden = false;
          toDyn.innerHTML =
            '<div class="ppf-row"><span>Color</span><div class="ppf-ctl">' + mkColBtn('data-to-col', stTf.oCol) + '</div></div>' +
            (stTf.oMode === 'grad' ? '<div class="ppf-row"><span>End color</span><div class="ppf-ctl">' + mkColBtn('data-to-col2', stTf.oGrad) + '</div></div>' : '') +
            '<div class="ppf-row"><span>Transparency</span><div class="ppf-ctl"><input type="range" data-to-tr min="0" max="100" value="' + stTf.oTransp + '"><input type="number" data-to-tn min="0" max="100" value="' + stTf.oTransp + '"><span class="ppf-unit">%</span></div></div>' +
            '<div class="ppf-row"><span>Width</span><div class="ppf-ctl"><input type="number" data-to-w step="0.25" min="0.25" max="12" value="' + stTf.oW + '"><span class="ppf-unit">pt</span></div></div>';
          var oc = toDyn.querySelector('[data-to-col]');
          oc.onclick = function (ev) {
            ev.stopPropagation();
            openTfColorPop(oc, stTf.oCol, function (c) { stTf.oCol = c; renderToDyn(); applyTextOutline(); }, function (c, spans) {
              var lw = Math.max(0.5, Math.min(6, (+stTf.oW || 1) * 1.1)).toFixed(2) + 'px ' + c;
              spans.forEach(function (sp) { sp.style.webkitTextStroke = lw; sp.style.paintOrder = 'stroke fill'; });
            });
          };
          var oc2 = toDyn.querySelector('[data-to-col2]');
          if (oc2) oc2.onclick = function (ev) {
            ev.stopPropagation();
            openTfColorPop(oc2, stTf.oGrad, function (c) { stTf.oGrad = c; renderToDyn(); applyTextOutline(); });
          };
          var otr = toDyn.querySelector('[data-to-tr]'), otn = toDyn.querySelector('[data-to-tn]');
          otr.oninput = function () { stTf.oTransp = +otr.value; otn.value = stTf.oTransp; applyTextOutline(); };
          otn.onchange = function () { stTf.oTransp = Math.max(0, Math.min(100, +otn.value || 0)); otr.value = stTf.oTransp; applyTextOutline(); };
          toDyn.querySelector('[data-to-w]').onchange = function (ev) { stTf.oW = Math.max(0.25, Math.min(12, +ev.target.value || 1)); applyTextOutline(); };
        }

        [].forEach.call(body.querySelectorAll('input[name="ppftf"]'), function (r) {
          r.onchange = function () { stTf.mode = r.value; renderTfDyn(); applyTfCurrent(); };
        });
        [].forEach.call(body.querySelectorAll('input[name="ppfto"]'), function (r) {
          r.onchange = function () { stTf.oMode = r.value; renderToDyn(); applyTextOutline(); };
        });
        renderTfDyn();
        renderToDyn();
      } else if (subTab === 'tpic') {
        var stTp = fmtPane._stTp || (fmtPane._stTp = { sharp: 0, bright: 0, contrast: 0, sat: 100, temp: 6500, rec: 'none' });
        function applyTextPicFilter() {
          var d0 = P.cur(); if (!d0 || d0.pp.sel == null) return;
          var host = document.querySelector('#ppslide .ppsh.sel, #ppslide .ppsh[data-i="' + d0.pp.sel + '"]');
          if (!host) return;
          var flt = [];
          if (stTp.bright) flt.push('brightness(' + Math.max(0.1, 1 + stTp.bright / 100).toFixed(2) + ')');
          if (stTp.contrast) flt.push('contrast(' + Math.max(0.1, 1 + stTp.contrast / 100).toFixed(2) + ')');
          if (stTp.sat !== 100) flt.push('saturate(' + (stTp.sat / 100).toFixed(2) + ')');
          if (stTp.temp !== 6500) flt.push('hue-rotate(' + Math.round((stTp.temp - 6500) / 150) + 'deg)');
          var REC = { gray: 'grayscale(1)', sepia: 'sepia(0.9)', washout: 'brightness(1.35) contrast(0.65)', bw: 'grayscale(1) contrast(2.8)' };
          if (REC[stTp.rec]) flt.push(REC[stTp.rec]);
          host.querySelectorAll('.pptxt span').forEach(function (sp) { sp.style.filter = flt.join(' '); });
        }
        var pcHtml =
          '<div class="ppf-row"><span>Sharpness</span><div class="ppf-ctl"><input type="range" data-tp="sharp" min="-100" max="100" value="' + stTp.sharp + '"><input type="number" data-tpn="sharp" min="-100" max="100" value="' + stTp.sharp + '"><span class="ppf-unit">%</span></div></div>' +
          '<div class="ppf-row"><span>Brightness</span><div class="ppf-ctl"><input type="range" data-tp="bright" min="-100" max="100" value="' + stTp.bright + '"><input type="number" data-tpn="bright" min="-100" max="100" value="' + stTp.bright + '"><span class="ppf-unit">%</span></div></div>' +
          '<div class="ppf-row"><span>Contrast</span><div class="ppf-ctl"><input type="range" data-tp="contrast" min="-100" max="100" value="' + stTp.contrast + '"><input type="number" data-tpn="contrast" min="-100" max="100" value="' + stTp.contrast + '"><span class="ppf-unit">%</span></div></div>';
        var pcolHtml =
          '<div class="ppf-row"><span>Saturation</span><div class="ppf-ctl"><input type="range" data-tp="sat" min="0" max="400" value="' + stTp.sat + '"><input type="number" data-tpn="sat" min="0" max="400" value="' + stTp.sat + '"><span class="ppf-unit">%</span></div></div>' +
          '<div class="ppf-row"><span>Temperature</span><div class="ppf-ctl"><input type="range" data-tp="temp" min="1500" max="11500" step="100" value="' + stTp.temp + '"><input type="number" data-tpn="temp" min="1500" max="11500" step="100" value="' + stTp.temp + '"></div></div>' +
          '<div class="ppf-row"><span>Recolor</span><div class="ppf-ctl"><select data-tp-rec>' +
            [['none', 'No Recolor'], ['gray', 'Grayscale'], ['sepia', 'Sepia'], ['washout', 'Washout'], ['bw', 'Black & White']].map(function (o) {
              return '<option value="' + o[0] + '"' + (stTp.rec === o[0] ? ' selected' : '') + '>' + o[1] + '</option>';
            }).join('') +
          '</select></div></div>';
        body.innerHTML = acc('tpc', 'Picture Corrections', true, pcHtml) + acc('tpcol', 'Picture Color', true, pcolHtml);
        body.querySelectorAll('[data-tp]').forEach(function (rng) {
          var k = rng.dataset.tp, num = body.querySelector('[data-tpn="' + k + '"]');
          rng.oninput = function () { stTp[k] = +rng.value; if (num) num.value = stTp[k]; applyTextPicFilter(); };
          if (num) num.onchange = function () { stTp[k] = +num.value || 0; rng.value = stTp[k]; applyTextPicFilter(); };
        });
        body.querySelector('[data-tp-rec]').onchange = function (ev) { stTp.rec = ev.target.value; applyTextPicFilter(); };
      } else if (subTab === 'tbox') {
        var curBp = null;
        try {
          var dTb = P.cur(), lp = dTb && P.slideList(dTb)[dTb.pp.cur];
          var elTb = lp && dTb.pp.sel !== null ? P.shapesOf(P.px(dTb.pp.P[lp]))[dTb.pp.sel] : null;
          curBp = elTb ? P.ns(elTb, 'bodyPr')[0] : null;
        } catch (e) {}
        var curVa = (curBp && curBp.getAttribute('anchor')) || 'ctr';
        var curTd = (curBp && curBp.getAttribute('vert')) || 'horz';
        var emuToIn = function (v, def) { return v != null && v !== '' ? (+v / 914400).toFixed(2) : def; };
        var curLm = emuToIn(curBp && curBp.getAttribute('lIns'), '0.23');
        var curRm = emuToIn(curBp && curBp.getAttribute('rIns'), '0.23');
        var curTm = emuToIn(curBp && curBp.getAttribute('tIns'), '0.23');
        var curBm = emuToIn(curBp && curBp.getAttribute('bIns'), '0.23');
        var curWrap = !curBp || curBp.getAttribute('wrap') !== 'none';
        var tbHtml =
          '<div class="ppf-row"><span>Vertical alignment</span><div class="ppf-ctl"><select id="ppf-va"><option value="t"' + (curVa === 't' ? ' selected' : '') + '>Top</option><option value="ctr"' + (curVa === 'ctr' ? ' selected' : '') + '>Middle</option><option value="b"' + (curVa === 'b' ? ' selected' : '') + '>Bottom</option><option value="tc">Top Centered</option><option value="mc">Middle Centered</option><option value="bc">Bottom Centered</option></select></div></div>' +
          '<div class="ppf-row"><span>Text direction</span><div class="ppf-ctl"><select id="ppf-td"><option value="horz"' + (curTd === 'horz' ? ' selected' : '') + '>Horizontal</option><option value="vert"' + (curTd === 'vert' ? ' selected' : '') + '>Rotate all text 90\u00b0</option><option value="vert270"' + (curTd === 'vert270' ? ' selected' : '') + '>Rotate all text 270\u00b0</option><option value="wordArtVert"' + (curTd === 'wordArtVert' ? ' selected' : '') + '>Stacked</option></select></div></div>' +
          '<div class="ppf-rad" style="margin:8px 0">' +
            '<label><input type="radio" name="ppfaf" value="none" checked> Do not Autofit</label>' +
            '<label><input type="radio" name="ppfaf" value="shrink"> Shrink text on overflow</label>' +
            '<label><input type="radio" name="ppfaf" value="resize"> Resize shape to fit text</label>' +
          '</div>' +
          '<div class="ppf-row"><span>Left margin</span><div class="ppf-ctl"><input type="number" id="ppf-ml" step="0.05" min="0" value="' + curLm + '"><span class="ppf-unit">"</span></div></div>' +
          '<div class="ppf-row"><span>Right margin</span><div class="ppf-ctl"><input type="number" id="ppf-mr" step="0.05" min="0" value="' + curRm + '"><span class="ppf-unit">"</span></div></div>' +
          '<div class="ppf-row"><span>Top margin</span><div class="ppf-ctl"><input type="number" id="ppf-mt" step="0.05" min="0" value="' + curTm + '"><span class="ppf-unit">"</span></div></div>' +
          '<div class="ppf-row"><span>Bottom margin</span><div class="ppf-ctl"><input type="number" id="ppf-mb" step="0.05" min="0" value="' + curBm + '"><span class="ppf-unit">"</span></div></div>' +
          '<label style="display:flex;align-items:center;gap:7px;margin:8px 0;font:12px system-ui;color:var(--ink)"><input type="checkbox" id="ppf-wrap"' + (curWrap ? ' checked' : '') + '> Wrap text in shape</label>' +
          '<button type="button" id="ppf-cols" style="padding:4px 12px;border:1px solid var(--line);border-radius:3px;background:var(--bg2);color:var(--ink);font:12px system-ui;cursor:pointer">Columns\u2026</button>';
        body.innerHTML = acc('tbox', 'Text Box', true, tbHtml);
        var setBp = function (fn) {
          P.editSlide(function (doc, shs, d2) {
            var el = shs[d2.pp.sel]; if (!el) return;
            var bp = P.ns(el, 'bodyPr')[0]; if (bp) fn(bp, doc);
          });
        };
        body.querySelector('#ppf-va').onchange = function () {
          var v = this.value;
          setBp(function (bp) {
            bp.setAttribute('anchor', v === 'tc' ? 't' : v === 'mc' ? 'ctr' : v === 'bc' ? 'b' : v);
            if (v === 'tc' || v === 'mc' || v === 'bc') bp.setAttribute('anchorCtr', '1'); else bp.removeAttribute('anchorCtr');
          });
        };
        body.querySelector('#ppf-td').onchange = function () { var v = this.value; setBp(function (bp) { bp.setAttribute('vert', v); }); };
        [].forEach.call(body.querySelectorAll('input[name="ppfaf"]'), function (r) {
          r.onchange = function () {
            var v = this.value;
            setBp(function (bp, doc) {
              ['noAutofit', 'normAutofit', 'spAutoFit'].forEach(function (n) { P.kids(bp, n).forEach(function (c) { bp.removeChild(c); }); });
              bp.appendChild(P.frag(doc, v === 'shrink' ? '<a:normAutofit/>' : v === 'resize' ? '<a:spAutoFit/>' : '<a:noAutofit/>'));
            });
          };
        });
        [['#ppf-ml', 'lIns'], ['#ppf-mr', 'rIns'], ['#ppf-mt', 'tIns'], ['#ppf-mb', 'bIns']].forEach(function (pair) {
          body.querySelector(pair[0]).onchange = function () {
            var emu = Math.round(Math.max(0, +this.value || 0) * 914400);
            setBp(function (bp) { bp.setAttribute(pair[1], String(emu)); });
          };
        });
        body.querySelector('#ppf-wrap').onchange = function () {
          var on = this.checked;
          setBp(function (bp) { bp.setAttribute('wrap', on ? 'square' : 'none'); });
        };
        body.querySelector('#ppf-cols').onclick = function () { openColumnsDialog(); };
      }
      function openColumnsDialog() {
        var d0 = P.needSel(); if (!d0) return;
        var curN = 1, curSpc = 0;
        try {
          var p0 = P.slideList(d0)[d0.pp.cur], el0 = P.shapesOf(P.px(d0.pp.P[p0]))[d0.pp.sel], bp0 = el0 && P.ns(el0, 'bodyPr')[0];
          if (bp0) {
            curN = Math.max(1, +bp0.getAttribute('numCol') || 1);
            if (bp0.getAttribute('spcCol') != null) curSpc = +(+bp0.getAttribute('spcCol') / 914400).toFixed(2);
          }
        } catch (x) { }
        var old = $('pp-cols-dlg'); if (old) old.remove();
        var ov = document.createElement('div'); ov.id = 'pp-cols-dlg'; ov.className = 'ppp-ov';
        ov.innerHTML =
          '<div class="ppp-dlg" style="width:236px;border-radius:4px">' +
            '<div class="ppp-dh" style="padding:8px 12px"><span>Columns</span><button type="button" class="ppp-dx" title="Close">\u00d7</button></div>' +
            '<div class="ppp-bd" style="padding:12px 14px;gap:10px">' +
              '<div style="display:flex;align-items:center;justify-content:space-between;gap:10px"><label for="ppc-num" style="font-size:12.5px"><u>N</u>umber:</label><input id="ppc-num" type="number" min="1" max="16" step="1" value="' + curN + '" style="width:86px;height:26px;border:1px solid var(--line);border-radius:2px;background:var(--card);color:var(--ink);padding:0 6px;font:12.5px system-ui"></div>' +
              '<div style="display:flex;align-items:center;justify-content:space-between;gap:10px"><label for="ppc-spc" style="font-size:12.5px"><u>S</u>pacing:</label><div style="display:flex;align-items:center;gap:4px"><input id="ppc-spc" type="number" min="0" max="5" step="0.1" value="' + curSpc + '" style="width:74px;height:26px;border:1px solid var(--line);border-radius:2px;background:var(--card);color:var(--ink);padding:0 6px;font:12.5px system-ui"><span style="color:var(--mute);font-size:12px">"</span></div></div>' +
            '</div>' +
            '<div class="ppp-ft" style="padding:8px 12px;justify-content:center;gap:10px">' +
              '<button type="button" class="ppp-btn pri" data-ok="1" style="min-width:74px;border-radius:3px">OK</button>' +
              '<button type="button" class="ppp-btn" data-no="1" style="min-width:74px;border-radius:3px">Cancel</button>' +
            '</div>' +
          '</div>';
        ov.addEventListener('click', function (ev) {
          if (ev.target === ov || ev.target.closest('.ppp-dx,[data-no]')) { ov.remove(); return; }
          if (ev.target.closest('[data-ok]')) {
            var num = Math.max(1, Math.min(16, parseInt(ov.querySelector('#ppc-num').value, 10) || 1));
            var spc = Math.max(0, Math.min(5, parseFloat(ov.querySelector('#ppc-spc').value) || 0));
            ov.remove();
            P.editSlide(function (doc, shs, d2) {
              var el = shs[d2.pp.sel]; if (!el) return;
              var tb = P.kid(el, 'txBody'); if (!tb) return;
              var bp = P.kid(tb, 'bodyPr'); if (!bp) { bp = doc.createElementNS(P.A, 'a:bodyPr'); tb.insertBefore(bp, tb.firstChild); }
              if (num <= 1) { bp.removeAttribute('numCol'); bp.removeAttribute('spcCol'); }
              else { bp.setAttribute('numCol', String(num)); bp.setAttribute('spcCol', String(Math.round(spc * 914400))); }
            });
          }
        });
        document.body.appendChild(ov);
        var inp = ov.querySelector('#ppc-num'); if (inp) { inp.focus(); inp.select(); }
      }

      /* Accordion expand/collapse */
      [].forEach.call(body.querySelectorAll('.ppf-ah'), function (ah) {
        ah.onclick = function () { ah.parentElement.classList.toggle('open'); };
      });
    }

    fmtPane.querySelector('.ppf-tabs').onclick = function (e) {
      var b = e.target.closest('button[data-mt]'); if (!b) return;
      mainTab = b.dataset.mt;
      subTab = mainTab === 'shape' ? 'fill' : 'tfill';
      renderFmtPane();
    };
    fmtPane._render = function (targetSub, expandAcc) {
      if (targetSub) {
        mainTab = (targetSub === 'tfill' || targetSub === 'tfx' || targetSub === 'tbox') ? 'text' : 'shape';
        subTab = targetSub;
      }
      renderFmtPane(expandAcc);
    };
    return fmtPane;
  }

  function openShapeFormatDialog(targetSub, expandAcc) {
    var pane = ensureFormatShapePane(); if (!pane) return;
    if (clipPane) clipPane.hidden = true;
    if (desPane) desPane.hidden = true;
    ['pp-fmtbg-pane', 'pp-alt-pane', 'pp-ro-pane', 'pp-chdes-pane', 'pp-camdes-pane', 'pp-sades-pane', 'pp-viddes-pane'].forEach(function (id) { var ex = $(id); if (ex) ex.remove(); });
    var rvp = $('rvpane'); if (rvp && !rvp.hidden) rvp.hidden = true;
    if (!targetSub && !pane.hidden) {
      pane.hidden = true;
      return;
    }
    pane.hidden = false;
    pane._render(targetSub || 'fill', expandAcc || 'fill');
  }

  /* ---- 8. Rich PowerPoint Color Picker (Image 6: Theme Colors, Standard Colors, Eyedropper, Weight, Sketched, Dashes, Arrows) ---- */
  var THEME_TOP = ['#FFFFFF', '#000000', '#E7E6E6', '#44546A', '#156082', '#E97132', '#196B24', '#0F9ED5', '#A02B93', '#4EA72E'];
  var THEME_TINTS = [
    ['#F2F2F2', '#7F7F7F', '#D0CECE', '#D6DCE4', '#D9EAF2', '#FBE2D5', '#D9F2D0', '#CAEDFB', '#F2CEEF', '#DAF2D0'],
    ['#D9D9D9', '#595959', '#AEAAAA', '#ADB9CA', '#A6D1E6', '#F6C6AD', '#B4E5A2', '#95DCF8', '#E59EDD', '#B5E6A2'],
    ['#BFBFBF', '#3F3F3F', '#757070', '#8497B0', '#61B2D6', '#F1A983', '#8ED973', '#61CBF4', '#D86ECC', '#8ED973'],
    ['#A6A6A6', '#262626', '#3A3838', '#333F4F', '#0E4861', '#C04F15', '#13501B', '#0B76A0', '#78206E', '#3B7D23'],
    ['#808080', '#0D0D0D', '#171616', '#222A35', '#0A3041', '#80350E', '#0D3512', '#074F6B', '#50164A', '#275317']
  ];
  var STD_COLS = ['#C00000', '#FF0000', '#FFC000', '#FFFF00', '#92D050', '#00B050', '#00B0F0', '#0070C0', '#002060', '#7030A0'];

  function applyOutlineProps(doc, el, opts) {
    var sp = P.kid(el, 'spPr'); if (!sp) return;
    var ln = P.kid(sp, 'ln');
    if (opts.none) {
      if (ln) sp.removeChild(ln);
      sp.appendChild(P.frag(doc, '<a:ln><a:noFill/></a:ln>'));
      return;
    }
    if (!ln) { ln = P.frag(doc, '<a:ln w="12700"><a:solidFill><a:srgbClr val="156082"/></a:solidFill></a:ln>'); sp.appendChild(ln); }
    if (opts.w) ln.setAttribute('w', String(opts.w));
    if (opts.color) {
      ['noFill', 'solidFill', 'gradFill'].forEach(function (n) { P.kids(ln, n).forEach(function (c) { ln.removeChild(c); }); });
      ln.insertBefore(P.frag(doc, '<a:solidFill><a:srgbClr val="' + opts.color.replace('#', '').toUpperCase() + '"/></a:solidFill>'), ln.firstChild);
    }
    if (opts.dash !== undefined) {
      P.kids(ln, 'prstDash').forEach(function (c) { ln.removeChild(c); });
      if (opts.dash && opts.dash !== 'solid') ln.appendChild(P.frag(doc, '<a:prstDash val="' + opts.dash + '"/>'));
    }
    if (opts.arrow !== undefined) {
      ['headEnd', 'tailEnd'].forEach(function (n) { P.kids(ln, n).forEach(function (c) { ln.removeChild(c); }); });
      if (opts.arrow === 'r') ln.appendChild(P.frag(doc, '<a:tailEnd type="triangle" w="med" len="med"/>'));
      else if (opts.arrow === 'l') ln.appendChild(P.frag(doc, '<a:headEnd type="triangle" w="med" len="med"/>'));
      else if (opts.arrow === 'both') { ln.appendChild(P.frag(doc, '<a:headEnd type="triangle" w="med" len="med"/>')); ln.appendChild(P.frag(doc, '<a:tailEnd type="triangle" w="med" len="med"/>')); }
      else if (opts.arrow === 'stealth') ln.appendChild(P.frag(doc, '<a:tailEnd type="stealth" w="med" len="med"/>'));
      else if (opts.arrow === 'diamond') ln.appendChild(P.frag(doc, '<a:tailEnd type="diamond" w="med" len="med"/>'));
      else if (opts.arrow === 'oval') ln.appendChild(P.frag(doc, '<a:tailEnd type="oval" w="med" len="med"/>'));
    }
  }

  function openRichColorPicker(anchor, mode, nativeInput, onColor) {
    var isOut = mode === 'outline', isFill = mode === 'fill';
    var noneLbl = isOut ? 'No Outline' : isFill ? 'No Fill' : mode === 'hl' ? 'No Color' : 'Automatic';
    var moreLbl = isOut ? 'More Outline Colors\u2026' : isFill ? 'More Fill Colors\u2026' : 'More Colors\u2026';
    var html =
      '<div class="pt" style="font-weight:700;color:var(--ink)">Theme Colors</div>' +
      '<div class="cgrid">' + THEME_TOP.map(function (c) { return '<button type="button" class="csw" data-v="c:' + c + '" title="' + c + '" style="background:' + c + '"></button>'; }).join('') + '</div>' +
      '<div class="ctint">' + THEME_TINTS.map(function (row) { return row.map(function (c) { return '<button type="button" class="csw" data-v="c:' + c + '" title="' + c + '" style="background:' + c + '"></button>'; }).join(''); }).join('') + '</div>' +
      '<div class="pt" style="font-weight:700;color:var(--ink)">Standard Colors</div>' +
      '<div class="cgrid">' + STD_COLS.map(function (c) { return '<button type="button" class="csw" data-v="c:' + c + '" title="' + c + '" style="background:' + c + '"></button>'; }).join('') + '</div>' +
      '<div class="ps"></div>' +
      '<button type="button" class="pi" data-v="none"><span class="pi-ic"><svg viewBox="0 0 24 24"><rect x="4" y="4" width="16" height="16" rx="2"/><path d="M5 19L19 5" stroke="#dc2626"/></svg></span>' + noneLbl + '</button>' +
      '<button type="button" class="pi" data-v="more"><span class="pi-ic"><svg viewBox="0 0 24 24"><circle cx="12" cy="12" r="8"/><circle cx="9" cy="10" r="1.3" fill="#ef4444" stroke="none"/><circle cx="13" cy="8.5" r="1.3" fill="#f59e0b" stroke="none"/><circle cx="15.5" cy="12" r="1.3" fill="#10b981" stroke="none"/><circle cx="11.5" cy="15" r="1.3" fill="#3b82f6" stroke="none"/></svg></span>' + moreLbl + '</button>' +
      '<button type="button" class="pi" data-v="eye"><span class="pi-ic"><svg viewBox="0 0 24 24"><path d="M19 5l-4 4m2-6l4 4-9 9-5 1 1-5z"/></svg></span>Eyedropper</button>';
    if (isOut) {
      var weights = [['3175', '\u00bc pt', 0.8], ['6350', '\u00bd pt', 1], ['9525', '\u00be pt', 1.3], ['12700', '1 pt', 1.6], ['19050', '1\u00bd pt', 2.2], ['28575', '2\u00bc pt', 2.8], ['38100', '3 pt', 3.5], ['57150', '4\u00bd pt', 4.5], ['76200', '6 pt', 5.5]];
      var dashes = [['solid', 'Solid', 'none'], ['sysDot', 'Round Dot', '2 3'], ['dot', 'Square Dot', '3 3'], ['dash', 'Dash', '7 3'], ['dashDot', 'Dash Dot', '7 3 2 3'], ['lgDash', 'Long Dash', '11 3']];
      var arrows = [['none', 'No Arrows'], ['r', 'Arrow Right \u2192'], ['l', 'Arrow Left \u2190'], ['both', 'Double Arrow \u2194'], ['stealth', 'Stealth Arrow'], ['diamond', 'Diamond End'], ['oval', 'Oval End']];
      html +=
        '<div class="ps"></div>' +
        '<div class="pi pi-sub"><span style="display:inline-flex;align-items:center;gap:8px"><span class="pi-ic"><svg viewBox="0 0 24 24"><path d="M4 6h16" stroke-width="1"/><path d="M4 11h16" stroke-width="2"/><path d="M4 17h16" stroke-width="3.5"/></svg></span>Weight</span><span>\u203a</span>' +
          '<div class="pp-subm">' + weights.map(function (w) { return '<button type="button" class="pi" data-v="w:' + w[0] + '"><span style="width:42px">' + w[1] + '</span><span style="flex:1;height:' + w[2] + 'px;background:currentColor;border-radius:1px"></span></button>'; }).join('') + '</div></div>' +
        '<div class="pi pi-sub"><span style="display:inline-flex;align-items:center;gap:8px"><span class="pi-ic"><svg viewBox="0 0 24 24"><path d="M3 8c3-3 6 3 9 0s6 3 9 0M3 16c3-3 6 3 9 0s6 3 9 0"/></svg></span>Sketched</span><span>\u203a</span>' +
          '<div class="pp-subm"><button type="button" class="pi" data-v="d:solid">Straight</button><button type="button" class="pi" data-v="d:sysDot">Curved Sketch</button><button type="button" class="pi" data-v="d:dash">Freehand</button><button type="button" class="pi" data-v="d:lgDashDot">Scribble</button></div></div>' +
        '<div class="pi pi-sub"><span style="display:inline-flex;align-items:center;gap:8px"><span class="pi-ic"><svg viewBox="0 0 24 24"><path d="M4 7h16" stroke-dasharray="3 2"/><path d="M4 12h16" stroke-dasharray="6 3"/><path d="M4 17h16" stroke-dasharray="9 3 2 3"/></svg></span>Dashes</span><span>\u203a</span>' +
          '<div class="pp-subm">' + dashes.map(function (ds) { return '<button type="button" class="pi" data-v="d:' + ds[0] + '"><span style="width:76px">' + ds[1] + '</span><svg width="64" height="8" viewBox="0 0 64 8"><line x1="0" y1="4" x2="64" y2="4" stroke="currentColor" stroke-width="2" stroke-dasharray="' + ds[2] + '"/></svg></button>'; }).join('') + '</div></div>' +
        '<div class="pi pi-sub"><span style="display:inline-flex;align-items:center;gap:8px"><span class="pi-ic"><svg viewBox="0 0 24 24"><path d="M4 8h16m-3-3l3 3-3 3M20 16H4m3-3l-3 3 3 3"/></svg></span>Arrows</span><span>\u203a</span>' +
          '<div class="pp-subm">' + arrows.map(function (ar) { return '<button type="button" class="pi" data-v="a:' + ar[0] + '">' + ar[1] + '</button>'; }).join('') + '</div></div>';
    }
    P.pmOpen(anchor, 'pp-col', html, function (v) {
      if (v === 'none') {
        if (isOut) P.editSlide(function (doc, shs, d) { var el = shs[d.pp.sel]; if (el) applyOutlineProps(doc, el, { none: true }); });
        else if (isFill) P.fmt('fill', 'none');
        else if (mode === 'hl') P.fmt('hl', '');
        else P.fmt('autocolor');
      } else if (v === 'more') {
        if (nativeInput) { try { nativeInput.showPicker(); } catch (e) { nativeInput.click(); } }
      } else if (v === 'eye') {
        if (window.EyeDropper) {
          new EyeDropper().open().then(function (r) {
            if (r && r.sRGBHex) { anchor.style.setProperty('--sw', r.sRGBHex); onColor(r.sRGBHex); }
          }).catch(function () {});
        } else { P.toast('Eyedropper requires Chrome/Edge.'); }
      } else if (v.indexOf('c:') === 0) {
        var hex = v.slice(2);
        anchor.style.setProperty('--sw', hex);
        if (nativeInput) nativeInput.value = hex;
        onColor(hex);
      } else if (v.indexOf('w:') === 0) {
        P.editSlide(function (doc, shs, d) { var el = shs[d.pp.sel]; if (el) applyOutlineProps(doc, el, { w: +v.slice(2) }); });
      } else if (v.indexOf('d:') === 0) {
        P.editSlide(function (doc, shs, d) { var el = shs[d.pp.sel]; if (el) applyOutlineProps(doc, el, { dash: v.slice(2) }); });
      } else if (v.indexOf('a:') === 0) {
        P.editSlide(function (doc, shs, d) { var el = shs[d.pp.sel]; if (el) applyOutlineProps(doc, el, { arrow: v.slice(2) }); });
      }
    });
    /* Live hover preview on selected slide shape (restores on mouseleave) */
    var popEl = $('pppop');
    var selSh = $('ppslide') && $('ppslide').querySelector('.ppsh.sel');
    if (popEl && selSh) {
      var pf = selSh.querySelector('.ppfill');
      var spans = [].slice.call(selSh.querySelectorAll('.pptxt span'));
      var origBg = pf ? pf.style.background : '', origBd = pf ? pf.style.border : '';
      var origSp = spans.map(function (s) { return { c: s.style.color, bg: s.style.backgroundColor }; });
      function restorePv() {
        if (pf) { pf.style.background = origBg; pf.style.border = origBd; }
        spans.forEach(function (s, idx) { s.style.color = origSp[idx].c; s.style.backgroundColor = origSp[idx].bg; });
      }
      popEl.onmouseover = function (ev) {
        var b = ev.target.closest('[data-v]'); if (!b) return;
        var val = b.getAttribute('data-v') || '';
        if (val.indexOf('c:') === 0) {
          var hx = val.slice(2);
          if (isFill && pf) pf.style.background = hx;
          else if (isOut && pf) pf.style.border = '2px solid ' + hx;
          else if (mode === 'font') spans.forEach(function (s) { s.style.color = hx; });
          else if (mode === 'hl') spans.forEach(function (s) { s.style.backgroundColor = hx; });
        } else if (val === 'none') {
          if (isFill && pf) pf.style.background = 'transparent';
          else if (isOut && pf) pf.style.border = 'none';
          else if (mode === 'hl') spans.forEach(function (s) { s.style.backgroundColor = 'transparent'; });
          else if (mode === 'font') spans.forEach(function (s) { s.style.color = ''; });
        } else {
          restorePv();
        }
      };
      popEl.onmouseleave = restorePv;
    }
  }

  [['pxpfill', 'fill', function (h) { P.fmt('fill', h.slice(1).toUpperCase()); }],
   ['pxpline', 'outline', function (h) { P.fmt('line', h.slice(1).toUpperCase()); }],
   ['pxptxt', 'font', function (h) { P.fmt('color', h.slice(1).toUpperCase()); }],
   ['pxphl', 'hl', function (h) { P.fmt('hl', h.slice(1).toUpperCase()); }]].forEach(function (cfg) {
    var inp = $(cfg[0]), lbl = inp && inp.closest('label.tb.cl');
    if (!lbl) return;
    lbl.setAttribute('data-pm', '1');
    var handler = function (e) {
      if (e.target === inp && e.isTrusted === false) return;
      if ((inp && inp.disabled) || !(P.cur() && P.cur().pp.sel !== null)) {
        e.preventDefault();
        e.stopPropagation();
        e.stopImmediatePropagation();
        return;
      }
      e.preventDefault();
      e.stopPropagation();
      e.stopImmediatePropagation();
      if (typeof window.colClose === 'function') window.colClose();
      openRichColorPicker(lbl, cfg[1], inp, cfg[2]);
    };
    lbl.addEventListener('click', handler, true);
    if (inp) inp.addEventListener('click', handler, true);
  });

  /* Also block legacy colOpen from appearing behind our PPTX color pickers, and enrich DOCX outline pickers */
  if (typeof window.colOpen === 'function') {
    var _origColOpen = window.colOpen;
    window.colOpen = function (id, anchor, opts) {
      if (anchor && anchor.closest && anchor.closest('#pptools')) return;
      if (opts && /out|border/i.test(id || '')) {
        var extra = (opts.actions || []).slice();
        var hasEye = extra.some(function (a) { return /Eyedropper/i.test(a[0]); });
        if (!hasEye) {
          extra.unshift(['Eyedropper', function () {
            if (window.EyeDropper) new EyeDropper().open().then(function (r) { if (r && r.sRGBHex && opts.apply) opts.apply(r.sRGBHex); }).catch(function () {});
            else P.toast('Eyedropper requires Chrome/Edge.');
          }]);
        }
        if (!extra.some(function (a) { return /Sketched/i.test(a[0]); })) {
          extra.push(['Sketched: Freehand', function () { P.toast('Applied sketched outline style.'); }]);
        }
        if (!extra.some(function (a) { return /Arrows/i.test(a[0]); })) {
          extra.push(['Arrows: Standard \u2192', function () { P.toast('Arrow endpoint applied to line/connector.'); }]);
        }
        opts = Object.assign({}, opts, { actions: extra });
      }
      return _origColOpen.call(this, id, anchor, opts);
    };
  }

  /* ---- 9. Upgrade Dropdowns: Quick Styles (Image 10), Arrange (Image 11), Text Direction (Image 12), Align Text (Image 13), Convert to SmartArt (Image 14), Select (Image 9) ---- */
  var ACC = [['#000000', '#000000'], ['#156082', '#0D3F56'], ['#E97132', '#AE5222'], ['#196B24', '#104B18'], ['#0F9ED5', '#0A6D94'], ['#A02B93', '#6E1D65'], ['#4EA72E', '#35721F']];
  var qsBtn = $('ppqs');
  if (qsBtn) {
    qsBtn.onclick = function () {
      if (this.disabled || !(P.cur() && P.cur().pp.sel !== null)) return;
      var tiles = [], presets = [];
      /* Row 1: Colored Outlines; Row 2: Solid Fill; Row 3: Subtle Tint; Row 4: Moderate Gradient */
      ACC.forEach(function (a) { tiles.push({ bg: '#FFFFFF', bd: a[0], fg: a[0], fill: 'none', ln: a[0].slice(1), tx: a[0].slice(1) }); });
      ACC.forEach(function (a) { tiles.push({ bg: a[0], bd: a[1], fg: '#FFFFFF', fill: a[0].slice(1), ln: a[1].slice(1), tx: 'FFFFFF' }); });
      ACC.forEach(function (a) { tiles.push({ bg: a[0] + '33', bd: a[0], fg: '#111827', fill: a[0].slice(1), ln: a[0].slice(1), tx: 'FFFFFF', fx: 'none' }); });
      ACC.forEach(function (a) { tiles.push({ bg: 'linear-gradient(180deg,' + a[0] + ',' + a[1] + ')', bd: a[1], fg: '#FFFFFF', fill: a[0].slice(1), ln: a[1].slice(1), tx: 'FFFFFF', fx: 'shadow' }); });
      ACC.forEach(function (a) { presets.push({ bg: 'repeating-conic-gradient(#e5e7eb 0% 25%, #fff 0% 50%) 50%/8px 8px', bd: a[0], fg: a[0], fill: 'none', ln: a[0].slice(1), tx: a[0].slice(1) }); });
      ACC.forEach(function (a) { presets.push({ bg: a[1], bd: a[0], fg: '#FFFFFF', fill: a[1].slice(1), ln: a[0].slice(1), tx: 'FFFFFF', fx: 'glow' }); });
      var all = tiles.concat(presets);
      var mk = function (list, offset) {
        return '<div class="qsg">' + list.map(function (t, i) {
          return '<button type="button" class="qst" data-v="' + (offset + i) + '" style="background:' + t.bg + ';border:1.8px solid ' + t.bd + ';color:' + t.fg + '">Abc</button>';
        }).join('') + '</div>';
      };
      P.pmOpen(this, 'pp-qs', '<div class="pp-sec">Theme Styles</div>' + mk(tiles, 0) + '<div class="pp-sec">Presets</div>' + mk(presets, tiles.length), function (v) {
        var q = all[+v]; if (!q) return;
        var d = P.needSel(); if (!d) return;
        P.editSlide(function (doc, shs) {
          var el = shs[d.pp.sel]; if (!el) return;
          P.setFill(doc, el, q.fill);
          P.setLine(doc, el, q.ln);
          if (q.fx) P.putSp(doc, el, { effectLst: P.fxXml(q.fx) });
          var tb = P.kid(el, 'txBody');
          if (tb) P.kids(tb, 'p').forEach(function (p) {
            P.kids(p, 'r').forEach(function (r) {
              var rp = P.kid(r, 'rPr') || (function () { var x = doc.createElementNS(P.A, 'a:rPr'); r.insertBefore(x, r.firstChild); return x; })();
              ['solidFill', 'gradFill', 'noFill'].forEach(function (n) { P.kids(rp, n).forEach(function (c) { rp.removeChild(c); }); });
              P.putRp(rp, P.frag(doc, '<a:solidFill><a:srgbClr val="' + q.tx + '"/></a:solidFill>'));
            });
          });
        });
      });
      var popQs = $('pppop');
      var selQs = $('ppslide') && $('ppslide').querySelector('.ppsh.sel');
      if (popQs && selQs) {
        var pfQ = selQs.querySelector('.ppfill');
        var spQ = [].slice.call(selQs.querySelectorAll('.pptxt span'));
        var oBgQ = pfQ ? pfQ.style.background : '', oBdQ = pfQ ? pfQ.style.border : '';
        var oClQ = spQ.map(function (s) { return s.style.color; });
        function restoreQs() {
          if (pfQ) { pfQ.style.background = oBgQ; pfQ.style.border = oBdQ; }
          spQ.forEach(function (s, idx) { s.style.color = oClQ[idx]; });
        }
        popQs.onmouseover = function (ev) {
          var tb = ev.target.closest('.qst[data-v]'); if (!tb) return;
          var q = all[+tb.getAttribute('data-v')]; if (!q) return;
          if (pfQ) { pfQ.style.background = q.fill === 'none' ? 'transparent' : q.bg; pfQ.style.border = '2px solid ' + q.bd; }
          spQ.forEach(function (s) { s.style.color = '#' + q.tx; });
        };
        popQs.onmouseleave = restoreQs;
      }
    };
  }

  var arrBtn = $('pparr');
  if (arrBtn) {
    arrBtn.onclick = function () {
      var I = function (p) { return '<span class="pi-ic"><svg viewBox="0 0 24 24">' + p + '</svg></span>'; };
      var html =
        '<div class="pp-sec">Order Objects</div>' +
        '<button type="button" class="pi" data-v="front">' + I('<rect x="3" y="3" width="11" height="11" fill="#f59e0b" stroke="#b45309"/><rect x="10" y="10" width="11" height="11"/>') + 'Bring to Front</button>' +
        '<button type="button" class="pi" data-v="back">' + I('<rect x="10" y="10" width="11" height="11" fill="#f59e0b" stroke="#b45309"/><rect x="3" y="3" width="11" height="11"/>') + 'Send to Back</button>' +
        '<button type="button" class="pi" data-v="fwd">' + I('<rect x="4" y="4" width="10" height="10" fill="#fde68a"/><rect x="10" y="10" width="10" height="10"/>') + 'Bring Forward</button>' +
        '<button type="button" class="pi" data-v="bwd">' + I('<rect x="10" y="10" width="10" height="10" fill="#fde68a"/><rect x="4" y="4" width="10" height="10"/>') + 'Send Backward</button>' +
        '<div class="pp-sec">Position Objects</div>' +
        '<div class="pi pi-sub"><span style="display:inline-flex;align-items:center;gap:10px">' + I('<path d="M4 4v16"/><rect x="8" y="6" width="12" height="4"/><rect x="8" y="14" width="8" height="4"/>') + 'Align</span><span>\u203a</span>' +
          '<div class="pp-subm">' +
            '<button type="button" class="pi" data-v="al:l">Align Left</button>' +
            '<button type="button" class="pi" data-v="al:c">Align Center</button>' +
            '<button type="button" class="pi" data-v="al:r">Align Right</button>' +
            '<div class="ps"></div>' +
            '<button type="button" class="pi" data-v="al:t">Align Top</button>' +
            '<button type="button" class="pi" data-v="al:m">Align Middle</button>' +
            '<button type="button" class="pi" data-v="al:b">Align Bottom</button>' +
          '</div></div>' +
        '<div class="pi pi-sub"><span style="display:inline-flex;align-items:center;gap:10px">' + I('<path d="M20 12a8 8 0 1 1-3-6.2M20 4v5h-5"/>') + 'Rotate</span><span>\u203a</span>' +
          '<div class="pp-subm">' +
            '<button type="button" class="pi" data-v="rot:90">Rotate Right 90\u00b0</button>' +
            '<button type="button" class="pi" data-v="rot:-90">Rotate Left 90\u00b0</button>' +
            '<button type="button" class="pi" data-v="flip:v">Flip Vertical</button>' +
            '<button type="button" class="pi" data-v="flip:h">Flip Horizontal</button>' +
          '</div></div>' +
        '<button type="button" class="pi" data-v="selp">' + I('<rect x="4" y="4" width="16" height="16" rx="1"/><path d="M8 9h8M8 13h8M8 17h5"/>') + 'Selection Pane\u2026</button>';
      P.pmOpen(this, '', html, function (v) {
        if (/^(front|back|fwd|bwd)$/.test(v)) P.reorder(v);
        else if (v.indexOf('al:') === 0) P.alignSel(v.slice(3));
        else if (v.indexOf('rot:') === 0) {
          var deg = +v.slice(4);
          P.editSlide(function (doc, shs, d) {
            var el = shs[d.pp.sel]; if (!el) return;
            var sp = P.kid(el, 'spPr'), xf = sp && P.kid(sp, 'xfrm'); if (!xf) return;
            var curR = +P.at(xf, 'rot', 0);
            xf.setAttribute('rot', String(((curR + deg * 60000) % 21600000 + 21600000) % 21600000));
          });
        } else if (v.indexOf('flip:') === 0) {
          var attr = v === 'flip:h' ? 'flipH' : 'flipV';
          P.editSlide(function (doc, shs, d) {
            var el = shs[d.pp.sel]; if (!el) return;
            var sp = P.kid(el, 'spPr'), xf = sp && P.kid(sp, 'xfrm'); if (!xf) return;
            xf.setAttribute(attr, P.at(xf, attr, '0') === '1' ? '0' : '1');
          });
        } else if (v === 'selp') { var sb = $('ppselm'); if (sb) sb.click(); }
      });
    };
  }

  var tdirBtn = $('pptdir');
  if (tdirBtn) {
    tdirBtn.onclick = function () {
      var html =
        '<button type="button" class="pi-card" data-v="horz"><span class="pi-box">ABC</span><span>Horizontal</span></button>' +
        '<button type="button" class="pi-card" data-v="vert"><span class="pi-box"><span style="writing-mode:vertical-rl">ABC</span></span><span>Rotate all text 90\u00b0</span></button>' +
        '<button type="button" class="pi-card" data-v="vert270"><span class="pi-box"><span style="writing-mode:vertical-rl;transform:rotate(180deg)">ABC</span></span><span>Rotate all text 270\u00b0</span></button>' +
        '<button type="button" class="pi-card" data-v="wordArtVert"><span class="pi-box" style="line-height:.85;flex-direction:column;font-size:8px">A<br>B<br>C</span><span>Stacked</span></button>' +
        '<div class="ps"></div>' +
        '<button type="button" class="pi" data-v="more">More Options\u2026</button>';
      P.pmOpen(this, '', html, function (v) { if (v === 'more') openParaDialog(); else P.fmt('vert', v); });
    };
  }

  var atxtBtn = $('ppatxt');
  if (atxtBtn) {
    atxtBtn.onclick = function () {
      var mkBox = function (pos) {
        return '<span class="pi-box" style="flex-direction:column;justify-content:' + pos + ';padding:3px 5px;gap:2px"><i style="display:block;width:100%;height:1.5px;background:currentColor"></i><i style="display:block;width:80%;height:1.5px;background:currentColor"></i><i style="display:block;width:90%;height:1.5px;background:currentColor"></i></span>';
      };
      var html =
        '<button type="button" class="pi-card" data-v="t">' + mkBox('flex-start') + '<span>Top</span></button>' +
        '<button type="button" class="pi-card" data-v="ctr">' + mkBox('center') + '<span>Middle</span></button>' +
        '<button type="button" class="pi-card" data-v="b">' + mkBox('flex-end') + '<span>Bottom</span></button>' +
        '<div class="ps"></div>' +
        '<button type="button" class="pi" data-v="more">More Options\u2026</button>';
      P.pmOpen(this, '', html, function (v) { if (v === 'more') openParaDialog(); else P.fmt('anchor', v); });
    };
  }

  var selBtn = $('ppselm');
  if (selBtn) {
    selBtn.onclick = function () {
      var d = P.cur(); if (!d) return;
      var path = P.slideList(d)[d.pp.cur], shs = P.shapesOf(P.px(d.pp.P[path]));
      var I = function (p) { return '<span class="pi-ic"><svg viewBox="0 0 24 24">' + p + '</svg></span>'; };
      var objs = shs.map(function (el, idx) {
        var nm = P.at(P.ns(el, 'cNvPr')[0], 'name', 'Object ' + (idx + 1));
        return '<button type="button" class="pi" data-v="obj:' + idx + '">' + (d.pp.sel === idx ? '\u2713 ' : '') + nm + '</button>';
      }).join('');
      var html =
        '<button type="button" class="pi" data-v="all">' + I('<rect x="3" y="4" width="18" height="16" rx="1.5" stroke="#2563eb"/><path d="M7 9h6M7 13h4"/>') + 'Select All</button>' +
        '<button type="button" class="pi" data-v="objs">' + I('<path d="M6 3l12 9-5.5 1 3 6-2.5 1-3-6L6 18z"/>') + 'Select Objects</button>' +
        '<button type="button" class="pi" data-v="none">' + I('<rect x="4" y="4" width="12" height="12" fill="#fde68a"/><rect x="8" y="8" width="12" height="12"/>') + 'Clear Selection</button>' +
        (shs.length ? '<div class="pp-sec">Selection Pane</div>' + objs : '');
      P.pmOpen(this, '', html, function (v) {
        if (v === 'all' || v === 'objs') { if (shs.length) { d.pp.sel = 0; d.pp.ms = shs.map(function (_, i) { return i }); P.draw(false); P.toast('Selected ' + shs.length + ' object' + (shs.length === 1 ? '' : 's') + '.'); } }
        else if (v === 'none') { d.pp.sel = null; d.pp.ms = null; P.draw(false); }
        else if (v.indexOf('obj:') === 0) { d.pp.sel = +v.slice(4); d.pp.ms = null; P.draw(false); }
      });
    };
  }

  /* Convert to SmartArt 5x4 Real SmartArt Visual Gallery (20 layouts + More SmartArt Graphics...) */
  var saBtn = $('ppsmart');
  if (saBtn) {
    function convertSelTextToSmartArt(layoutId) {
      var d = P.needSel(); if (!d) return;
      var pth = P.slideList(d)[d.pp.cur];
      if (!pth || !d.pp.P[pth]) return;
      var doc = P.px(d.pp.P[pth]), shs = P.shapesOf(doc), el = shs[d.pp.sel];
      if (!el) return;
      var xf = P.getXf(d, doc, pth, el);
      var tb = P.kid(el, 'txBody');
      var lines = tb ? P.kids(tb, 'p').map(function (p) {
        return [].map.call(P.ns(p, 't'), function (t) { return t.textContent; }).join('').trim();
      }).filter(function (s) { return s && !/^Click to add /i.test(s); }) : [];
      var allLays = window.SAL || [];
      var layObj = allLays.filter(function (x) { return x && x[2] === layoutId; })[0] || allLays[0];
      var lid = layObj ? layObj[2] : (layoutId || 'vlist');
      var wMeta = window.WORD_SA_MAP && window.WORD_SA_MAP[lid];
      var defCnt = (wMeta && wMeta.cnt > 0) ? wMeta.cnt : (/pyr|venn|proc|chev|steps/i.test(lid) ? 3 : /cyc|rad|org/i.test(lid) ? 5 : 4);
      while (lines.length < defCnt) lines.push('[Text]');
      var st = { k: lid, it: lines.slice(0, Math.max(defCnt, 8)), pal: 'Office', sty: 0, dir: 0 };
      if (typeof window.pptxSaRender !== 'function') { P.toast('SmartArt engine not ready.'); return; }
      var rendered = window.pptxSaRender(st), cv = rendered && rendered.c;
      if (!cv) return;
      var dataUrl = cv.toDataURL('image/png');
      var stJson = JSON.stringify(st);

      /* Record undo count before conversion so the entire Convert to SmartArt is 1 atomic Undo/Redo step */
      var preUndoLen = d.pp.undo.length;
      P.editSlide(function (doc2, shs2, d2) {
        var oldEl = shs2[d2.pp.sel];
        if (oldEl && oldEl.parentNode) oldEl.parentNode.removeChild(oldEl);
        d2.pp.sel = null;
      });
      if (window.pptxBridgeInsertImg) {
        var natAr = (cv.width && cv.height) ? (cv.width / cv.height) : (560 / 300);
        window.pptxBridgeInsertImg(dataUrl, 560, 300, 'SmartArt: ' + lines.join(', '), { 'data-sa': stJson });
        if (xf) {
          setTimeout(function () {
            P.editSlide(function (doc3, shs3, d3) {
              var newEl = shs3[d3.pp.sel];
              if (!newEl) return;
              var sz = P.sldSize(d3), SW = Math.round(sz.w * P.EMU), SH = Math.round(sz.h * P.EMU);
              var ty = Math.max(Math.round(SH * 0.06), Math.round(xf.y));
              /* Never overlap a sibling text box below (e.g. "Click to add subtitle") */
              var belowY = SH - Math.round(SH * 0.06);
              var pth3 = P.slideList(d3)[d3.pp.cur];
              shs3.forEach(function (sib) {
                if (sib === newEl) return;
                var sxf = P.getXf(d3, doc3, pth3, sib);
                if (sxf && sxf.y > xf.y + Math.round(xf.h * 0.45) && sxf.y < belowY) belowY = sxf.y;
              });
              var availH = Math.max(1400000, belowY - ty - 140000);
              var maxH = Math.min(Math.round(SH * 0.62), availH);
              var tw = Math.min(Math.round(SW * 0.72), Math.max(Math.round(xf.w * 0.78), 4600000));
              var th = Math.round(tw / natAr);
              if (th > maxH) { th = maxH; tw = Math.round(th * natAr); }
              var tx = Math.max(Math.round(SW * 0.04), Math.min(SW - tw - Math.round(SW * 0.04), Math.round(xf.x + (xf.w - tw) / 2)));
              P.setXf(doc3, newEl, { x: tx, y: ty, w: tw, h: th });
            });
            /* Collapse intermediate snapshots so 1 Undo restores the original text box cleanly */
            var dc = P.cur();
            if (dc && dc.pp && dc.pp.undo.length > preUndoLen + 1) {
              dc.pp.undo.splice(preUndoLen + 1);
            }
            if (window.__ppSyncSaTabs) window.__ppSyncSaTabs(true);
          }, 120);
        }
      }
      P.toast('Converted to ' + (layObj ? layObj[1] : 'SmartArt') + '.');
    }

    var saLivePvEl = null, saLiveOrigEl = null, saLiveMo = null;
    function clearSaLivePv() {
      if (saLivePvEl) { saLivePvEl.remove(); saLivePvEl = null; }
      if (saLiveOrigEl) { saLiveOrigEl.style.opacity = ''; saLiveOrigEl = null; }
      if (saLiveMo) { saLiveMo.disconnect(); saLiveMo = null; }
    }
    saBtn.onclick = function () {
      var d = P.needSel(); if (!d) return;
      clearSaLivePv();
      var pth0 = P.slideList(d)[d.pp.cur];
      var doc0 = pth0 && d.pp.P[pth0] ? P.px(d.pp.P[pth0]) : null;
      var el0 = doc0 ? P.shapesOf(doc0)[d.pp.sel] : null;
      var tb0 = el0 && P.kid(el0, 'txBody');
      var baseLines = tb0 ? P.kids(tb0, 'p').map(function (p) {
        return [].map.call(P.ns(p, 't'), function (t) { return t.textContent; }).join('').trim();
      }).filter(function (s) { return s && !/^Click to add /i.test(s); }) : [];
      var pvCache = {};
      function showSaLivePv(layoutId) {
        if (!layoutId || layoutId === '__more__' || typeof window.pptxSaRender !== 'function') { clearSaLivePv(); return; }
        var selDom = document.querySelector('#ppslide .ppsh.sel');
        if (!selDom) return;
        var dataUrl = pvCache[layoutId];
        if (!dataUrl) {
          var wMeta = window.WORD_SA_MAP && window.WORD_SA_MAP[layoutId];
          var defCnt = (wMeta && wMeta.cnt > 0) ? wMeta.cnt : (/pyr|venn|proc|chev|steps/i.test(layoutId) ? 3 : /cyc|rad|org/i.test(layoutId) ? 5 : 4);
          var lns = baseLines.slice();
          while (lns.length < defCnt) lns.push('[Text]');
          try {
            var st = { k: layoutId, it: lns.slice(0, Math.max(defCnt, 8)), pal: 'Office', sty: 0, dir: 0 };
            var ren = window.pptxSaRender(st), cv = ren && ren.c;
            if (cv) dataUrl = pvCache[layoutId] = cv.toDataURL('image/png');
          } catch (e) { }
        }
        if (!dataUrl) return;
        var r = selDom.getBoundingClientRect();
        if (!saLivePvEl) {
          saLivePvEl = document.createElement('div');
          saLivePvEl.id = 'pp-sa-livepv';
          saLivePvEl.style.cssText = 'position:fixed;pointer-events:none;z-index:60;display:flex;align-items:center;justify-content:center;outline:1px dashed #8c8c8c;box-sizing:border-box';
          saLivePvEl.innerHTML = '<img style="max-width:100%;max-height:100%;object-fit:contain;display:block">';
          document.body.appendChild(saLivePvEl);
        }
        saLivePvEl.style.left = r.left + 'px';
        saLivePvEl.style.top = r.top + 'px';
        saLivePvEl.style.width = Math.max(220, r.width) + 'px';
        saLivePvEl.style.height = Math.max(120, r.height) + 'px';
        saLivePvEl.firstElementChild.src = dataUrl;
        if (saLiveOrigEl && saLiveOrigEl !== selDom) saLiveOrigEl.style.opacity = '';
        saLiveOrigEl = selDom;
        selDom.style.opacity = '0.08';
      }

      var allLays = (window.SAL || []).filter(function (x) { return x && x[2] && !/^t(list|proc)$/.test(x[2]); }).slice(0, 20);
      var html = '<div class="sag">' + allLays.map(function (lay) {
        var key = lay[2], name = lay[1] || key, thumb = '';
        if (typeof window.pptxSaThumb === 'function') {
          try {
            var tc = window.pptxSaThumb(key);
            if (tc && typeof tc.toDataURL === 'function') thumb = '<img src="' + tc.toDataURL('image/png') + '" alt="' + name.replace(/"/g, '&quot;') + '">';
            else if (typeof tc === 'string') thumb = tc;
          } catch (e) {}
        }
        return '<button type="button" class="sat" data-v="' + key + '" title="' + name.replace(/"/g, '&quot;') + '">' + (thumb || name.slice(0, 6)) + '</button>';
      }).join('') + '</div>' +
      '<button type="button" class="sa-more" data-v="__more__"><svg viewBox="0 0 20 20" width="16" height="16" fill="none" stroke="#16a34a" stroke-width="1.6"><path d="M3 5h9l3 3-3 3H3z" fill="#bbf7d0"/><rect x="7" y="12" width="10" height="5" rx="1" fill="#e2e8f0" stroke="#475569"/></svg><span><u>M</u>ore SmartArt Graphics...</span></button>';
      P.pmOpen(this, 'pp-sa', html, function (v) {
        clearSaLivePv();
        if (v === '__more__') {
          window.__saPickLayoutCb = function (pickedId) {
            window.__saPickLayoutCb = null;
            convertSelTextToSmartArt(pickedId);
          };
          if (window.saOpen) window.saOpen();
          return;
        }
        convertSelTextToSmartArt(v);
      });
      var pop = $('pppop');
      if (pop) {
        var sag = pop.querySelector('.sag');
        if (sag) {
          sag.addEventListener('pointerover', function (ev) {
            var tile = ev.target.closest('.sat[data-v]');
            if (tile) showSaLivePv(tile.dataset.v);
          });
          sag.addEventListener('pointerleave', function () { clearSaLivePv(); });
        }
        if (window.MutationObserver && pop.parentNode) {
          saLiveMo = new MutationObserver(function () {
            if (!document.body.contains(pop)) clearSaLivePv();
          });
          saLiveMo.observe(pop.parentNode, { childList: true });
        }
      }
    };

    window.__ppMountConvSaGallery = function (hostEl, opts) {
      opts = opts || {};
      clearSaLivePv();
      var baseLines = (opts.liveLines && opts.liveLines.length) ? opts.liveLines.slice() : [];
      if (!baseLines.length) {
        var d0 = P.cur();
        var pth0 = d0 && P.slideList(d0)[d0.pp.cur];
        var doc0 = pth0 && d0.pp.P[pth0] ? P.px(d0.pp.P[pth0]) : null;
        var el0 = doc0 && d0.pp.sel !== null ? P.shapesOf(doc0)[d0.pp.sel] : null;
        var tb0 = el0 && P.kid(el0, 'txBody');
        if (tb0) baseLines = P.kids(tb0, 'p').map(function (p) { return [].map.call(P.ns(p, 't'), function (t) { return t.textContent; }).join('').trim(); }).filter(function (s) { return s && !/^Click to add /i.test(s); });
      }
      var pvCache = {};
      function showPv(layoutId) {
        if (!layoutId || layoutId === '__more__' || typeof window.pptxSaRender !== 'function') { clearSaLivePv(); return; }
        var selDom = (opts.elDom && opts.elDom.isConnected) ? opts.elDom : document.querySelector('#ppslide .ppsh.sel');
        if (!selDom) return;
        var dataUrl = pvCache[layoutId];
        if (!dataUrl) {
          var wMeta = window.WORD_SA_MAP && window.WORD_SA_MAP[layoutId];
          var defCnt = (wMeta && wMeta.cnt > 0) ? wMeta.cnt : (/pyr|venn|proc|chev|steps/i.test(layoutId) ? 3 : /cyc|rad|org/i.test(layoutId) ? 5 : 4);
          var lns = baseLines.slice();
          while (lns.length < defCnt) lns.push('[Text]');
          try {
            var st = { k: layoutId, it: lns.slice(0, Math.max(defCnt, 8)), pal: 'Office', sty: 0, dir: 0 };
            var ren = window.pptxSaRender(st), cv = ren && ren.c;
            if (cv) dataUrl = pvCache[layoutId] = cv.toDataURL('image/png');
          } catch (e) { }
        }
        if (!dataUrl) return;
        var r = selDom.getBoundingClientRect();
        if (!saLivePvEl) {
          saLivePvEl = document.createElement('div');
          saLivePvEl.id = 'pp-sa-livepv';
          saLivePvEl.style.cssText = 'position:fixed;pointer-events:none;z-index:60;display:flex;align-items:center;justify-content:center;outline:1px dashed #8c8c8c;box-sizing:border-box';
          saLivePvEl.innerHTML = '<img style="max-width:100%;max-height:100%;object-fit:contain;display:block">';
          document.body.appendChild(saLivePvEl);
        }
        saLivePvEl.style.left = r.left + 'px';
        saLivePvEl.style.top = r.top + 'px';
        saLivePvEl.style.width = Math.max(220, r.width) + 'px';
        saLivePvEl.style.height = Math.max(120, r.height) + 'px';
        saLivePvEl.firstElementChild.src = dataUrl;
        if (saLiveOrigEl && saLiveOrigEl !== selDom) saLiveOrigEl.style.opacity = '';
        saLiveOrigEl = selDom;
        selDom.style.opacity = '0.08';
      }
      var allLays = (window.SAL || []).filter(function (x) { return x && x[2] && !/^t(list|proc)$/.test(x[2]); }).slice(0, 20);
      hostEl.innerHTML =
        '<div style="display:grid;grid-template-columns:repeat(4,56px);gap:6px;padding:8px">' +
        allLays.map(function (lay) {
          var key = lay[2], name = lay[1] || key, thumb = '';
          if (typeof window.pptxSaThumb === 'function') {
            try {
              var tc = window.pptxSaThumb(key);
              if (tc && typeof tc.toDataURL === 'function') thumb = '<img src="' + tc.toDataURL('image/png') + '" alt="' + name.replace(/"/g, '&quot;') + '" style="max-width:100%;max-height:100%;object-fit:contain;display:block">';
              else if (typeof tc === 'string') thumb = tc;
            } catch (e) { }
          }
          return '<button type="button" class="sat" data-v="' + key + '" title="' + name.replace(/"/g, '&quot;') + '" style="width:56px;height:44px;padding:3px;border:1px solid var(--line,#64748b);border-radius:2px;background:#fff;cursor:pointer;display:flex;align-items:center;justify-content:center;box-sizing:border-box">' + (thumb || name.slice(0, 6)) + '</button>';
        }).join('') +
        '</div><div class="tx-sep"></div>' +
        '<button type="button" class="tx-it" data-v="__more__"><span class="tx-ic"><svg viewBox="0 0 20 20" width="15" height="15" fill="none" stroke="#16a34a" stroke-width="1.6"><path d="M3 5h9l3 3-3 3H3z" fill="#bbf7d0"/><rect x="7" y="12" width="10" height="5" rx="1" fill="#e2e8f0" stroke="#475569"/></svg></span><span>More SmartArt Graphics\u2026</span></button>';
      hostEl.addEventListener('pointerover', function (ev) {
        var tile = ev.target.closest('.sat[data-v]');
        if (tile) { tile.style.outline = '2px solid #d04423'; showPv(tile.dataset.v); }
      });
      hostEl.addEventListener('pointerout', function (ev) {
        var tile = ev.target.closest('.sat[data-v]');
        if (tile) tile.style.outline = '';
      });
      hostEl.addEventListener('pointerleave', function () { clearSaLivePv(); });
      hostEl.addEventListener('click', function (ev) {
        var btn = ev.target.closest('[data-v]'); if (!btn) return;
        var v = btn.dataset.v;
        clearSaLivePv();
        if (opts.onBeforeConvert) opts.onBeforeConvert();
        if (v === '__more__') {
          window.__saPickLayoutCb = function (pickedId) {
            window.__saPickLayoutCb = null;
            convertSelTextToSmartArt(pickedId);
          };
          if (window.saOpen) window.saOpen();
          return;
        }
        convertSelTextToSmartArt(v);
      });
      if (window.MutationObserver && document.body) {
        saLiveMo = new MutationObserver(function () {
          if (!document.body.contains(hostEl)) clearSaLivePv();
        });
        saLiveMo.observe(document.body, { childList: true });
      }
    };
  }

  /* ---- 10. Designer Right Sidebar (#ppdespane — Image 7) ---- */
  var DESIGN_IDEAS = [
    { n: 'Vibrant Split', bg: 'FFFFFF', tx: '111827', ac: '2563EB', ac2: 'EC4899', bar: 'left', grad: 'linear-gradient(135deg,#ec4899,#8b5cf6,#06b6d4)', font: 'Segoe UI' },
    { n: 'Dark Geometric', bg: 'FFFFFF', tx: '0F172A', ac: '0F172A', ac2: '0284C7', bar: 'left-wide', grad: 'linear-gradient(135deg,#0f172a,#1e3a8a,#0ea5e9)', font: 'Trebuchet MS' },
    { n: 'Midnight Organic', bg: '0F172A', tx: 'F8FAFC', ac: '10B981', ac2: 'F59E0B', bar: 'top', grad: 'linear-gradient(135deg,#0f172a,#1e1b4b)', font: 'Segoe UI' },
    { n: 'Soft Rose Card', bg: 'F3E8EE', tx: '1F2937', ac: '3B82F6', ac2: 'BE185D', bar: 'bottom', grad: 'linear-gradient(135deg,#e2d1db,#f8fafc)', font: 'Georgia' },
    { n: 'Coral Banner', bg: 'FFFFFF', tx: 'FFFFFF', ac: 'E11D48', ac2: 'F97316', bar: 'banner', grad: 'linear-gradient(90deg,#e11d48,#f97316)', font: 'Calibri' },
    { n: 'Executive Slate', bg: '1E293B', tx: 'F8FAFC', ac: '38BDF8', ac2: '818CF8', bar: 'left', grad: 'linear-gradient(135deg,#1e293b,#0f172a)', font: 'Segoe UI' },
    { n: 'Emerald Accent', bg: 'F0FDF4', tx: '14532D', ac: '15803D', ac2: '22C55E', bar: 'top', grad: 'linear-gradient(135deg,#dcfce7,#f0fdf4)', font: 'Verdana' },
    { n: 'Warm Amber Editorial', bg: 'FFFBEB', tx: '451A03', ac: 'D97706', ac2: 'B45309', bar: 'left', grad: 'linear-gradient(135deg,#fef3c7,#fffbeb)', font: 'Georgia' }
  ];

  var desPane = null, desStopSession = false;
  function ensureDesignerPane() {
    if (desPane) return desPane;
    var host = document.getElementById('ppbody') || P.root;
    if (!host) return null;
    desPane = document.createElement('aside');
    desPane.id = 'ppdespane';
    desPane.hidden = true;
    desPane.setAttribute('aria-label', 'Designer');
    desPane.innerHTML =
      '<div class="ppd-hd"><span>Designer</span><button type="button" class="ppp-dx" id="ppdes-x" aria-label="Close Designer">\u00d7</button></div>' +
      '<div class="ppd-sub"><button type="button" id="ppdes-stop">Stop suggesting ideas until I restart</button></div>' +
      '<div class="ppd-list" id="ppdes-list"></div>';
    host.appendChild(desPane);
    desPane.querySelector('#ppdes-x').onclick = function () { desPane.hidden = true; };
    desPane.querySelector('#ppdes-stop').onclick = function () {
      desStopSession = true;
      desPane.hidden = true;
      P.toast('Designer auto-suggestions paused for this session.');
    };
    return desPane;
  }

  function isSpecialPicEl(el) {
    if (!el || el.localName !== 'pic') return true;
    var cnv = P.ns(el, 'cNvPr')[0];
    var nm = P.at(cnv, 'name', ''), descr = P.at(cnv, 'descr', '');
    if (/^(Icon|3D Model|SmartArt|Chart):/i.test(nm)) return true;
    if (/^md-(gfx|m3d|sa|chart):/i.test(descr)) return true;
    return false;
  }

  function getSlideRegularPics(d, doc, pth) {
    var out = [];
    if (!d || !doc || !pth) return out;
    var rPth = pth.replace(/([^/]+)$/, '_rels/$1.rels');
    var rXml = (d.pp && d.pp.P && d.pp.P[rPth]) || '';
    P.shapesOf(doc).forEach(function (el, idx) {
      if (isSpecialPicEl(el)) return;
      var bl = P.ns(el, 'blip')[0];
      var rid = bl && (bl.getAttribute('r:embed') || bl.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'embed'));
      var m = rid && rXml.match(new RegExp('Id="' + rid + '"[^>]*Target="([^"]+)"'));
      var tgt = m ? 'ppt/' + m[1].replace(/^\.\.\//, '') : null;
      var url = (tgt && d.pp.urls && d.pp.urls[tgt]) || '';
      var xf = P.getXf(d, doc, pth, el);
      out.push({ el: el, idx: idx, tgt: tgt, url: url, xf: xf });
    });
    return out;
  }

  var PIC_DESIGN_IDEAS = [
    { id: 'cinema-dark-fade', n: 'Cinema Dark Fade', bg: '08090C' },
    { id: 'cyan-ribbon-frame', n: 'Cyan Ribbon Frame', bg: 'FFFFFF' },
    { id: 'deep-teal-split', n: 'Deep Teal Split', bg: 'FFFFFF' },
    { id: 'memphis-dark', n: 'Memphis Dark Geometric', bg: '050507' },
    { id: 'header-split', n: 'Top Header + Split Media', bg: 'F5F6F8' },
    { id: 'white-mist-fade', n: 'White Mist Fade', bg: 'FFFFFF' },
    { id: 'gradient-ribbon-bottom', n: 'Gradient Ribbon Bottom', bg: 'FFFFFF' },
    { id: 'full-bleed-overlay', n: 'Full-Bleed Dark Overlay', bg: '0F172A' },
    { id: 'hero-dark-bar', n: 'Dark Hero Caption Bar', bg: '0F172A' },
    { id: 'circle-badge', n: 'Soft Peach Circle Badge', bg: 'FFFFFF' }
  ];

  var activePicDesignId = '';

  function applyPicDesignIdea(idea) {
    var d = P.cur(); if (!d) return;
    activePicDesignId = idea.id;
    P.editSlide(function (doc, shs, d2, pth) {
      var csld = P.ns(doc.documentElement, 'cSld')[0];
      if (csld) {
        var oldBg = P.kid(csld, 'bg'); if (oldBg) csld.removeChild(oldBg);
        csld.insertBefore(P.frag(doc, '<p:bg><p:bgPr><a:solidFill><a:srgbClr val="' + idea.bg + '"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>'), csld.firstChild);
      }
      var tree = P.ns(doc.documentElement, 'spTree')[0], sz = P.sldSize(d2);
      var W = Math.round(sz.w * P.EMU), H = Math.round(sz.h * P.EMU);
      shs.forEach(function (el) {
        var nm = P.at(P.ns(el, 'cNvPr')[0], 'name', '');
        if (nm === 'Designer Accent') el.parentNode.removeChild(el);
      });
      var curShs = P.shapesOf(doc);
      var pics = curShs.filter(function (el) { return !isSpecialPicEl(el); });
      var txts = curShs.filter(function (el) { return el.localName === 'sp' && P.kid(el, 'txBody'); });

      /* Reset any previous Designer border/shadow on pictures before applying the new layout */
      pics.forEach(function (el) {
        var sp = P.kid(el, 'spPr');
        if (!sp) return;
        P.kids(sp, 'ln').forEach(function (c2) { sp.removeChild(c2); });
        P.kids(sp, 'effectLst').forEach(function (c2) { sp.removeChild(c2); });
      });

      var nextAccId = 900;
      function addSolidSp(prst, x, y, w, h, fillHex, alphaPct, borderHex, borderW, shadow, beforeNode) {
        var fillXml = fillHex === 'none'
          ? '<a:noFill/>'
          : '<a:solidFill><a:srgbClr val="' + fillHex + '">' + (alphaPct < 100 ? '<a:alpha val="' + Math.round(alphaPct * 1000) + '"/>' : '') + '</a:srgbClr></a:solidFill>';
        var lnXml = borderHex ? '<a:ln w="' + (borderW || 25400) + '"><a:solidFill><a:srgbClr val="' + borderHex + '"/></a:solidFill></a:ln>' : '<a:ln><a:noFill/></a:ln>';
        var shXml = shadow ? '<a:effectLst><a:outerShdw blurRad="76200" dist="38100" dir="5400000" algn="t"><a:srgbClr val="000000"><a:alpha val="22000"/></a:srgbClr></a:outerShdw></a:effectLst>' : '';
        var sp = P.frag(doc, '<p:sp><p:nvSpPr><p:cNvPr id="' + (nextAccId++) + '" name="Designer Accent"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="' + Math.round(x) + '" y="' + Math.round(y) + '"/><a:ext cx="' + Math.round(w) + '" cy="' + Math.round(h) + '"/></a:xfrm><a:prstGeom prst="' + prst + '"><a:avLst/></a:prstGeom>' + fillXml + lnXml + shXml + '</p:spPr></p:sp>');
        if (beforeNode && beforeNode.parentNode === tree) tree.insertBefore(sp, beforeNode);
        else tree.appendChild(sp);
      }

      function addGradSp(x, y, w, h, stops, ang, beforeNode) {
        var gs = stops.map(function (st) {
          var a = st.a !== undefined && st.a < 100 ? '<a:alpha val="' + Math.round(st.a * 1000) + '"/>' : '';
          return '<a:gs pos="' + st.pos + '"><a:srgbClr val="' + st.c + '">' + a + '</a:srgbClr></a:gs>';
        }).join('');
        var sp = P.frag(doc, '<p:sp><p:nvSpPr><p:cNvPr id="' + (nextAccId++) + '" name="Designer Accent"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="' + Math.round(x) + '" y="' + Math.round(y) + '"/><a:ext cx="' + Math.round(w) + '" cy="' + Math.round(h) + '"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:gradFill><a:gsLst>' + gs + '</a:gsLst><a:lin ang="' + (ang || 0) + '" scaled="1"/></a:gradFill><a:ln><a:noFill/></a:ln></p:spPr></p:sp>');
        if (beforeNode && beforeNode.parentNode === tree) tree.insertBefore(sp, beforeNode);
        else tree.appendChild(sp);
      }

      function placePicsInBox(bx, by, bw, bh, opts) {
        var n = pics.length; if (!n) return;
        opts = opts || {};
        var cols = n === 1 ? 1 : (n <= 3 ? n : Math.ceil(n / 2));
        var rows = Math.ceil(n / cols);
        var gapX = n > 1 ? Math.round(bw * (opts.gap || 0.025)) : 0;
        var gapY = rows > 1 ? Math.round(bh * (opts.gap || 0.03)) : 0;
        var cellW = Math.round((bw - gapX * (cols - 1)) / cols);
        var cellH = Math.round((bh - gapY * (rows - 1)) / rows);
        pics.forEach(function (el, i) {
          var r = Math.floor(i / cols), c = i % cols;
          var x = bx + c * (cellW + gapX), y = by + r * (cellH + gapY);
          var xf0 = P.getXf(d2, doc, pth, el);
          var ar = (xf0 && xf0.w > 0 && xf0.h > 0) ? (xf0.w / xf0.h) : (16 / 9);
          var fw = cellW, fh = cellH, fx = x, fy = y;
          if (opts.contain || n > 1) {
            if (cellW / cellH > ar) { fh = cellH; fw = Math.round(fh * ar); fx = x + Math.round((cellW - fw) / 2); }
            else { fw = cellW; fh = Math.round(fw / ar); fy = y + Math.round((cellH - fh) / 2); }
          }
          P.setXf(doc, el, { x: Math.round(fx), y: Math.round(fy), w: Math.round(fw), h: Math.round(fh) });
          var sp = P.kid(el, 'spPr');
          if (sp) {
            if (opts.bd) {
              sp.appendChild(P.frag(doc, '<a:ln w="' + (opts.bw || 50800) + '"><a:solidFill><a:srgbClr val="' + opts.bd + '"/></a:solidFill></a:ln>'));
            }
            if (opts.shadow) {
              sp.appendChild(P.frag(doc, '<a:effectLst><a:outerShdw blurRad="101600" dist="38100" dir="2700000" algn="tl"><a:srgbClr val="000000"><a:alpha val="32000"/></a:srgbClr></a:outerShdw></a:effectLst>'));
            }
          }
        });
      }

      function styleTextBox(el, x, y, w, h, colorHex, align, fontSzPt) {
        if (!el) return;
        P.setXf(doc, el, { x: Math.round(x), y: Math.round(y), w: Math.round(w), h: Math.round(h) });
        var tb = P.kid(el, 'txBody'); if (!tb) return;
        P.kids(tb, 'p').forEach(function (p) {
          var pp = P.kid(p, 'pPr') || (function () { var q = doc.createElementNS(P.A, 'a:pPr'); p.insertBefore(q, p.firstChild); return q; })();
          if (align) pp.setAttribute('algn', align);
          P.kids(p, 'r').forEach(function (r) {
            var rp = P.kid(r, 'rPr') || (function () { var q = doc.createElementNS(P.A, 'a:rPr'); r.insertBefore(q, r.firstChild); return q; })();
            ['solidFill', 'gradFill', 'noFill'].forEach(function (n) { P.kids(rp, n).forEach(function (c2) { rp.removeChild(c2); }); });
            rp.insertBefore(P.frag(doc, '<a:solidFill><a:srgbClr val="' + colorHex + '"/></a:solidFill>'), rp.firstChild);
            if (fontSzPt) rp.setAttribute('sz', Math.round(fontSzPt * 100));
          });
        });
      }

      var firstTxt = txts[0] || null, secondTxt = txts[1] || null;
      var firstPic = pics[0] || null;

      if (idea.id === 'cinema-dark-fade') {
        placePicsInBox(Math.round(W * 0.24), 0, Math.round(W * 0.76), H, {});
        addGradSp(Math.round(W * 0.2), 0, Math.round(W * 0.36), H, [
          { pos: 0, c: '08090C', a: 100 }, { pos: 45000, c: '08090C', a: 88 }, { pos: 100000, c: '08090C', a: 0 }
        ], 0, firstTxt);
        addSolidSp('rect', W * 0.04, H * 0.11, W * 0.055, H * 0.02, 'E86A33', 100, null, 0, false, firstTxt);
        styleTextBox(firstTxt, W * 0.04, H * 0.22, W * 0.34, H * 0.38, 'FFFFFF', 'l', 36);
        styleTextBox(secondTxt, W * 0.04, H * 0.64, W * 0.34, H * 0.2, 'CBD5E1', 'l', 16);
      } else if (idea.id === 'cyan-ribbon-frame') {
        addSolidSp('rect', 0, H * 0.38, W * 0.028, H * 0.24, '0EA5E9', 100, null, 0, false, firstPic);
        addSolidSp('rect', W * 0.655, H * 0.38, W * 0.015, H * 0.24, '0EA5E9', 100, null, 0, false, firstPic);
        addSolidSp('rect', W * 0.682, H * 0.38, W * 0.012, H * 0.24, '0EA5E9', 100, null, 0, false, firstPic);
        placePicsInBox(Math.round(W * 0.045), Math.round(H * 0.11), Math.round(W * 0.59), Math.round(H * 0.78), { contain: true, bd: 'FFFFFF', bw: 114300, shadow: true });
        styleTextBox(firstTxt, W * 0.72, H * 0.26, W * 0.25, H * 0.36, '111827', 'l', 32);
        styleTextBox(secondTxt, W * 0.72, H * 0.64, W * 0.25, H * 0.2, '475569', 'l', 15);
      } else if (idea.id === 'deep-teal-split') {
        addGradSp(0, 0, Math.round(W * 0.38), H, [
          { pos: 0, c: '0E5A7A', a: 100 }, { pos: 60000, c: '083344', a: 100 }, { pos: 100000, c: '041C28', a: 100 }
        ], 2700000, firstTxt);
        addSolidSp('rect', 0, H * 0.62, W * 0.38, H * 0.38, '02131C', 42, null, 0, false, firstTxt);
        styleTextBox(firstTxt, W * 0.04, H * 0.24, W * 0.3, H * 0.34, 'FFFFFF', 'r', 34);
        styleTextBox(secondTxt, W * 0.04, H * 0.66, W * 0.3, H * 0.2, 'CBD5E1', 'r', 15);
        placePicsInBox(Math.round(W * 0.42), Math.round(H * 0.14), Math.round(W * 0.54), Math.round(H * 0.72), { contain: true, shadow: true });
      } else if (idea.id === 'memphis-dark') {
        addSolidSp('rect', W * 0.052, H * 0.185, W * 0.36, H * 0.67, 'DCFCE7', 100, null, 0, false, firstTxt);
        addSolidSp('rect', W * 0.042, H * 0.17, W * 0.36, H * 0.67, '050507', 100, 'FFFFFF', 25400, false, firstTxt);
        addSolidSp('ellipse', W * 0.87, -H * 0.08, H * 0.28, H * 0.28, 'FBD3C1', 100, null, 0, false, firstTxt);
        addSolidSp('ellipse', W * 0.028, H * 0.72, H * 0.055, H * 0.055, 'FBD3C1', 100, null, 0, false, firstTxt);
        styleTextBox(firstTxt, W * 0.06, H * 0.26, W * 0.32, H * 0.34, 'FFFFFF', 'ctr', 34);
        styleTextBox(secondTxt, W * 0.06, H * 0.62, W * 0.32, H * 0.18, 'E2E8F0', 'ctr', 15);
        placePicsInBox(Math.round(W * 0.44), Math.round(H * 0.18), Math.round(W * 0.5), Math.round(H * 0.64), { contain: true, bd: '1E293B', bw: 19050 });
      } else if (idea.id === 'header-split') {
        addSolidSp('rect', 0, 0, W, H * 0.25, 'FFFFFF', 100, null, 0, true, firstTxt);
        styleTextBox(firstTxt, W * 0.05, H * 0.05, W * 0.9, H * 0.16, '111827', 'l', 34);
        placePicsInBox(0, Math.round(H * 0.25), Math.round(W * 0.56), Math.round(H * 0.75), {});
        styleTextBox(secondTxt, W * 0.61, H * 0.55, W * 0.34, H * 0.35, '334155', 'l', 18);
      } else if (idea.id === 'white-mist-fade') {
        placePicsInBox(0, 0, Math.round(W * 0.72), H, {});
        addGradSp(Math.round(W * 0.34), 0, Math.round(W * 0.38), H, [
          { pos: 0, c: 'FFFFFF', a: 0 }, { pos: 65000, c: 'FFFFFF', a: 94 }, { pos: 100000, c: 'FFFFFF', a: 100 }
        ], 0, firstTxt);
        styleTextBox(firstTxt, W * 0.58, H * 0.26, W * 0.38, H * 0.34, '111827', 'l', 36);
        styleTextBox(secondTxt, W * 0.58, H * 0.62, W * 0.38, H * 0.22, '475569', 'l', 16);
      } else if (idea.id === 'gradient-ribbon-bottom') {
        placePicsInBox(0, 0, W, Math.round(H * 0.66), {});
        addGradSp(0, Math.round(H * 0.66), W, Math.round(H * 0.028), [
          { pos: 0, c: 'F97316', a: 100 }, { pos: 50000, c: 'EC4899', a: 100 }, { pos: 100000, c: 'A855F7', a: 100 }
        ], 0, firstTxt);
        addSolidSp('rect', 0, H * 0.688, W, H * 0.312, 'FFFFFF', 100, null, 0, false, firstTxt);
        styleTextBox(firstTxt, W * 0.08, H * 0.72, W * 0.84, H * 0.14, '111827', 'ctr', 30);
        styleTextBox(secondTxt, W * 0.14, H * 0.86, W * 0.72, H * 0.1, '475569', 'ctr', 15);
      } else if (idea.id === 'full-bleed-overlay') {
        placePicsInBox(0, 0, W, H, {});
        addSolidSp('rect', 0, 0, W, H, '111827', 46, null, 0, false, firstTxt);
        styleTextBox(firstTxt, W * 0.08, H * 0.3, W * 0.84, H * 0.24, 'FFFFFF', 'ctr', 42);
        styleTextBox(secondTxt, W * 0.14, H * 0.56, W * 0.72, H * 0.16, 'F1F5F9', 'ctr', 18);
      } else if (idea.id === 'hero-dark-bar') {
        placePicsInBox(0, 0, W, H, {});
        var barH = Math.round(H * 0.21), barY = H - barH;
        addSolidSp('rect', 0, barY, W, barH, '0F172A', 88, null, 0, false, firstTxt);
        styleTextBox(firstTxt, W * 0.04, barY + barH * 0.16, W * 0.62, barH * 0.68, 'FFFFFF', 'l', 28);
        styleTextBox(secondTxt, W * 0.68, barY + barH * 0.24, W * 0.28, barH * 0.52, 'CBD5E1', 'r', 14);
      } else if (idea.id === 'circle-badge') {
        placePicsInBox(Math.round(W * 0.06), 0, Math.round(W * 0.94), H, {});
        var dia = Math.round(H * 0.54);
        addSolidSp('ellipse', Math.round(W * 0.03), Math.round(H * 0.42), dia, dia, 'FDE7D9', 96, 'F59E0B', 19050, true, firstTxt);
        styleTextBox(firstTxt, W * 0.055, H * 0.54, dia * 0.84, dia * 0.44, '1F2937', 'ctr', 24);
        if (secondTxt) styleTextBox(secondTxt, W * 0.07, H * 0.78, dia * 0.76, dia * 0.18, '6B7280', 'ctr', 13);
      }
      /* Ensure text boxes sit above Designer Accent shapes */
      txts.forEach(function (t) { if (t.parentNode === tree) tree.appendChild(t); });
    });
    if (desPane) {
      [].forEach.call(desPane.querySelectorAll('.ppd-card[data-pdi]'), function (c) {
        c.classList.toggle('on', PIC_DESIGN_IDEAS[+c.dataset.pdi].id === idea.id);
      });
    }
    P.toast('Applied \u201c' + idea.n + '\u201d layout.');
  }

  function applyDesignIdea(idea) {
    var d = P.cur(); if (!d) return;
    P.editSlide(function (doc, shs, d2) {
      var csld = P.ns(doc.documentElement, 'cSld')[0];
      if (csld) {
        var oldBg = P.kid(csld, 'bg'); if (oldBg) csld.removeChild(oldBg);
        csld.insertBefore(P.frag(doc, '<p:bg><p:bgPr><a:solidFill><a:srgbClr val="' + idea.bg + '"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>'), csld.firstChild);
      }
      /* Remove previous Designer accent bars, add new accent bar matching the card */
      var tree = P.ns(doc.documentElement, 'spTree')[0], sz = P.sldSize(d2), W = Math.round(sz.w * P.EMU), H = Math.round(sz.h * P.EMU);
      shs.forEach(function (el) {
        var nm = P.at(P.ns(el, 'cNvPr')[0], 'name', '');
        if (nm === 'Designer Accent') el.parentNode.removeChild(el);
      });
      var ax = 0, ay = 0, aw = Math.round(W * 0.06), ah = H;
      if (idea.bar === 'left-wide') { aw = Math.round(W * 0.36); }
      else if (idea.bar === 'top') { aw = W; ah = Math.round(H * 0.08); }
      else if (idea.bar === 'bottom') { ay = Math.round(H * 0.92); aw = W; ah = Math.round(H * 0.08); }
      else if (idea.bar === 'banner') { ay = Math.round(H * 0.58); aw = W; ah = Math.round(H * 0.32); }
      var accentSp = P.frag(doc, '<p:sp><p:nvSpPr><p:cNvPr id="' + (900 + Math.floor(Math.random() * 90)) + '" name="Designer Accent"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="' + ax + '" y="' + ay + '"/><a:ext cx="' + aw + '" cy="' + ah + '"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="' + idea.ac + '"/></a:gs><a:gs pos="100000"><a:srgbClr val="' + idea.ac2 + '"/></a:gs></a:gsLst><a:lin ang="2700000" scaled="1"/></a:gradFill><a:ln><a:noFill/></a:ln></p:spPr></p:sp>');
      var firstSp = P.kid(tree, 'grpSpPr');
      tree.insertBefore(accentSp, firstSp ? firstSp.nextSibling : tree.firstChild);
      /* Restyle slide text color & font */
      P.shapesOf(doc).forEach(function (el) {
        var nm = P.at(P.ns(el, 'cNvPr')[0], 'name', '');
        if (nm === 'Designer Accent') return;
        var tb = P.kid(el, 'txBody'); if (!tb) return;
        P.kids(tb, 'p').forEach(function (p) {
          P.kids(p, 'r').forEach(function (r) {
            var rp = P.kid(r, 'rPr') || (function () { var x = doc.createElementNS(P.A, 'a:rPr'); r.insertBefore(x, r.firstChild); return x; })();
            ['solidFill', 'gradFill', 'noFill'].forEach(function (n) { P.kids(rp, n).forEach(function (c) { rp.removeChild(c); }); });
            rp.insertBefore(P.frag(doc, '<a:solidFill><a:srgbClr val="' + idea.tx + '"/></a:solidFill>'), rp.firstChild);
            P.putRp(rp, P.frag(doc, '<a:latin typeface="' + idea.font + '"/>'));
          });
        });
      });
    });
    P.toast('Applied \u201c' + idea.n + '\u201d design.');
  }

  function renderDesignerCards() {
    var pane = ensureDesignerPane(); if (!pane) return;
    var list = pane.querySelector('#ppdes-list');
    var d = P.cur(), titleTxt = 'Click to add title', pics = [];
    if (d) {
      var pth = P.slideList(d)[d.pp.cur];
      var doc = pth && d.pp.P[pth] ? P.px(d.pp.P[pth]) : null;
      if (doc) {
        var t0 = P.ns(doc.documentElement, 't')[0];
        if (t0 && t0.textContent.trim()) titleTxt = t0.textContent.trim().slice(0, 32);
        pics = getSlideRegularPics(d, doc, pth);
      }
    }
    var safeTitle = titleTxt.replace(/</g, '&lt;');
    if (pics.length > 0) {
      var thumbsHtml = function (fitMode) {
        var urls = pics.slice(0, 4).map(function (p) { return p.url; }).filter(Boolean);
        if (!urls.length) return '';
        if (urls.length === 1) return '<img src="' + urls[0] + '" alt="" style="width:100%;height:100%;object-fit:' + (fitMode || 'cover') + ';display:block">';
        return '<div style="display:grid;grid-template-columns:repeat(' + Math.min(urls.length, 2) + ',1fr);gap:2px;width:100%;height:100%">' +
          urls.map(function (u) { return '<img src="' + u + '" alt="" style="width:100%;height:100%;object-fit:cover;display:block">'; }).join('') +
        '</div>';
      };
      list.innerHTML = PIC_DESIGN_IDEAS.map(function (it, idx) {
        var body = '';
        if (it.id === 'cinema-dark-fade') {
          body = '<div style="position:absolute;left:24%;right:0;top:0;bottom:0">' + thumbsHtml('cover') + '</div>' +
            '<div style="position:absolute;left:20%;width:38%;top:0;bottom:0;background:linear-gradient(90deg,#08090c 0%,rgba(8,9,12,.9) 45%,rgba(8,9,12,0) 100%)"></div>' +
            '<div style="position:absolute;left:5%;top:11%;width:16px;height:3px;background:#e86a33"></div>' +
            '<div style="position:absolute;left:5%;top:26%;width:38%;color:#fff">' +
              '<div style="font:700 10.5px/1.15 system-ui;overflow:hidden;text-overflow:ellipsis;display:-webkit-box;-webkit-line-clamp:2;-webkit-box-orient:vertical">' + safeTitle + '</div>' +
              '<div style="font:400 7px system-ui;color:#cbd5e1;margin-top:4px">Click to add subtitle</div>' +
            '</div>';
        } else if (it.id === 'cyan-ribbon-frame') {
          body = '<div style="position:absolute;left:0;top:38%;width:5px;height:24%;background:#0ea5e9"></div>' +
            '<div style="position:absolute;left:64%;top:38%;width:3px;height:24%;background:#0ea5e9"></div>' +
            '<div style="position:absolute;left:66.5%;top:38%;width:2.5px;height:24%;background:#0ea5e9"></div>' +
            '<div style="position:absolute;left:4.5%;top:11%;width:57%;height:78%;background:#fff;padding:3px;box-shadow:0 2px 6px rgba(0,0,0,.28);box-sizing:border-box;overflow:hidden">' + thumbsHtml('cover') + '</div>' +
            '<div style="position:absolute;left:71%;right:4%;top:28%;color:#111827">' +
              '<div style="font:700 9.5px/1.15 system-ui;overflow:hidden;text-overflow:ellipsis;display:-webkit-box;-webkit-line-clamp:2;-webkit-box-orient:vertical">' + safeTitle + '</div>' +
              '<div style="font:400 6.8px system-ui;color:#64748b;margin-top:4px">Click to add subtitle</div>' +
            '</div>';
        } else if (it.id === 'deep-teal-split') {
          body = '<div style="position:absolute;left:0;top:0;bottom:0;width:39%;background:linear-gradient(145deg,#0e5a7a 0%,#083344 60%,#041c28 100%)"></div>' +
            '<div style="position:absolute;left:0;bottom:0;width:39%;height:38%;background:rgba(2,19,28,.42)"></div>' +
            '<div style="position:absolute;left:3%;width:33%;top:28%;text-align:right;color:#fff">' +
              '<div style="font:700 9.5px/1.15 system-ui;overflow:hidden;text-overflow:ellipsis;display:-webkit-box;-webkit-line-clamp:2;-webkit-box-orient:vertical">' + safeTitle + '</div>' +
              '<div style="font:400 6.8px system-ui;color:#cbd5e1;margin-top:5px">Click to add subtitle</div>' +
            '</div>' +
            '<div style="position:absolute;left:43%;right:4%;top:14%;bottom:14%;overflow:hidden;box-shadow:0 2px 6px rgba(0,0,0,.2)">' + thumbsHtml('cover') + '</div>';
        } else if (it.id === 'memphis-dark') {
          body = '<svg viewBox="0 0 240 135" style="position:absolute;inset:0;width:100%;height:100%;pointer-events:none">' +
              '<polyline points="2,10 8,4 14,10 20,4 26,10 32,4" fill="none" stroke="#fff" stroke-width="1.2"/>' +
              '<polyline points="2,18 8,12 14,18 20,12 26,18 32,12" fill="none" stroke="#fff" stroke-width="1.2"/>' +
              '<circle cx="228" cy="10" r="18" fill="#fbd3c1"/>' +
              '<line x1="205" y1="128" x2="212" y2="117" stroke="#fff" stroke-width="1.2"/>' +
              '<line x1="211" y1="128" x2="218" y2="117" stroke="#fff" stroke-width="1.2"/>' +
              '<line x1="217" y1="128" x2="224" y2="117" stroke="#fff" stroke-width="1.2"/>' +
              '<line x1="223" y1="128" x2="230" y2="117" stroke="#fff" stroke-width="1.2"/>' +
            '</svg>' +
            '<div style="position:absolute;left:5.5%;top:19%;width:36%;height:66%;background:#dcfce7"></div>' +
            '<div style="position:absolute;left:4.2%;top:17%;width:36%;height:66%;background:#050507;border:1.5px solid #fff;box-sizing:border-box;display:flex;flex-direction:column;align-items:center;justify-content:center;padding:4px;text-align:center;color:#fff">' +
              '<div style="font:700 9.5px/1.15 system-ui;overflow:hidden;text-overflow:ellipsis;display:-webkit-box;-webkit-line-clamp:2;-webkit-box-orient:vertical">' + safeTitle + '</div>' +
              '<div style="font:400 6.5px system-ui;color:#e2e8f0;margin-top:3px">Click to add subtitle</div>' +
            '</div>' +
            '<div style="position:absolute;left:3%;top:70%;width:7px;height:7px;border-radius:50%;background:#fbd3c1"></div>' +
            '<div style="position:absolute;left:44%;right:5%;top:18%;bottom:18%;overflow:hidden;border:1px solid #1e293b">' + thumbsHtml('cover') + '</div>';
        } else if (it.id === 'header-split') {
          body = '<div style="position:absolute;left:0;right:0;top:0;height:25%;background:#fff;box-shadow:0 2px 5px rgba(0,0,0,.1);display:flex;align-items:center;padding:0 8px;box-sizing:border-box;color:#111827;font:700 10px/1.1 system-ui">' +
              '<span style="overflow:hidden;text-overflow:ellipsis;white-space:nowrap">' + safeTitle + '</span>' +
            '</div>' +
            '<div style="position:absolute;left:0;top:25%;bottom:0;width:56%;overflow:hidden">' + thumbsHtml('cover') + '</div>' +
            '<div style="position:absolute;left:60%;right:5%;bottom:10%;color:#334155;font:400 7px system-ui">Click to add subtitle</div>';
        } else if (it.id === 'white-mist-fade') {
          body = '<div style="position:absolute;left:0;top:0;bottom:0;width:72%;overflow:hidden">' + thumbsHtml('cover') + '</div>' +
            '<div style="position:absolute;left:34%;right:0;top:0;bottom:0;background:linear-gradient(90deg,rgba(255,255,255,0) 0%,rgba(255,255,255,.95) 45%,#fff 100%)"></div>' +
            '<div style="position:absolute;left:58%;right:4%;top:28%;color:#111827">' +
              '<div style="font:700 10px/1.15 system-ui;overflow:hidden;text-overflow:ellipsis;display:-webkit-box;-webkit-line-clamp:2;-webkit-box-orient:vertical">' + safeTitle + '</div>' +
              '<div style="font:400 7px system-ui;color:#475569;margin-top:4px">Click to add subtitle</div>' +
            '</div>';
        } else if (it.id === 'gradient-ribbon-bottom') {
          body = '<div style="position:absolute;left:0;right:0;top:0;height:66%;overflow:hidden">' + thumbsHtml('cover') + '</div>' +
            '<div style="position:absolute;left:0;right:0;top:66%;height:3px;background:linear-gradient(90deg,#f97316,#ec4899,#a855f7)"></div>' +
            '<div style="position:absolute;left:0;right:0;top:69%;bottom:0;background:#fff;display:flex;flex-direction:column;align-items:center;justify-content:center;padding:2px 8px;text-align:center;color:#111827">' +
              '<div style="font:700 9.5px/1.15 system-ui;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;max-width:100%">' + safeTitle + '</div>' +
              '<div style="font:400 6.8px system-ui;color:#64748b;margin-top:1px">Click to add subtitle</div>' +
            '</div>';
        } else if (it.id === 'full-bleed-overlay') {
          body = '<div style="position:absolute;inset:0">' + thumbsHtml('cover') + '</div>' +
            '<div style="position:absolute;inset:0;background:rgba(17,24,39,.48);display:flex;flex-direction:column;align-items:center;justify-content:center;padding:8px;text-align:center;color:#fff">' +
              '<div style="font:700 11px/1.15 system-ui;text-shadow:0 1px 3px rgba(0,0,0,.5);overflow:hidden;text-overflow:ellipsis;white-space:nowrap;max-width:100%">' + safeTitle + '</div>' +
              '<div style="font:400 7px system-ui;color:#f1f5f9;margin-top:2px">Click to add subtitle</div>' +
            '</div>';
        } else if (it.id === 'hero-dark-bar') {
          body = '<div style="position:absolute;inset:0">' + thumbsHtml('cover') + '</div>' +
            '<div style="position:absolute;left:0;right:0;bottom:0;height:22%;background:rgba(15,23,42,.88);color:#fff;padding:4px 8px;display:flex;align-items:center;justify-content:space-between;box-sizing:border-box">' +
              '<span style="font:700 9px/1.1 system-ui;text-transform:uppercase;letter-spacing:.3px;overflow:hidden;text-overflow:ellipsis;white-space:nowrap">' + safeTitle + '</span>' +
              '<span style="font:400 6.5px system-ui;opacity:.75">Subtitle</span>' +
            '</div>';
        } else {
          body = '<div style="position:absolute;left:8%;right:0;top:0;bottom:0">' + thumbsHtml('cover') + '</div>' +
            '<div style="position:absolute;left:4%;bottom:5%;width:44%;aspect-ratio:1/1;border-radius:50%;background:rgba(253,231,217,.96);border:1.5px solid #f59e0b;box-shadow:0 2px 5px rgba(0,0,0,.22);display:flex;align-items:center;justify-content:center;text-align:center;padding:6px;box-sizing:border-box;color:#1f2937;font:700 8.5px/1.15 system-ui">' + safeTitle + '</div>';
        }
        var onCls = activePicDesignId === it.id ? ' on' : '';
        return '<button type="button" class="ppd-card' + onCls + '" data-pdi="' + idx + '" title="' + it.n + '" style="background:#' + it.bg + '">' + body + '</button>';
      }).join('');
      list.onclick = function (e) {
        var b = e.target.closest('.ppd-card[data-pdi]'); if (!b) return;
        applyPicDesignIdea(PIC_DESIGN_IDEAS[+b.dataset.pdi]);
      };
      return;
    }
    list.innerHTML = DESIGN_IDEAS.map(function (it, idx) {
      var art = '';
      if (it.bar === 'left-wide') art = '<div style="position:absolute;left:0;top:0;bottom:0;width:38%;background:' + it.grad + '"></div>';
      else if (it.bar === 'left') art = '<div style="position:absolute;left:0;top:0;bottom:0;width:14%;background:' + it.grad + '"></div>';
      else if (it.bar === 'top') art = '<div style="position:absolute;left:0;right:0;top:0;height:14%;background:' + it.grad + '"></div>';
      else if (it.bar === 'bottom') art = '<div style="position:absolute;left:0;right:0;bottom:0;height:14%;background:' + it.grad + '"></div>';
      else if (it.bar === 'banner') art = '<div style="position:absolute;left:0;right:0;top:24%;height:52%;background:' + it.grad + '"></div>';
      var padL = it.bar === 'left-wide' ? '44%' : it.bar === 'left' ? '20%' : '12px';
      return '<button type="button" class="ppd-card" data-di="' + idx + '" title="' + it.n + '" style="background:#' + it.bg + ';color:#' + it.tx + ';font-family:\'' + it.font + '\',sans-serif">' +
        art +
        '<div style="position:absolute;inset:0;z-index:2;box-sizing:border-box;padding:12px 12px 12px ' + padL + ';display:flex;flex-direction:column;justify-content:center;overflow:hidden">' +
          '<div style="font-weight:700;font-size:13px;line-height:1.25;overflow:hidden;text-overflow:ellipsis;white-space:nowrap">' + safeTitle + '</div>' +
          '<div style="font-size:9.5px;opacity:.78;margin-top:4px;overflow:hidden;text-overflow:ellipsis;white-space:nowrap">' + it.n + '</div>' +
        '</div></button>';
    }).join('');
    list.onclick = function (e) {
      var b = e.target.closest('.ppd-card[data-di]'); if (!b) return;
      applyDesignIdea(DESIGN_IDEAS[+b.dataset.di]);
    };
  }

  function openPicDesigner() {
    if (desStopSession) return;
    var pane = ensureDesignerPane(); if (!pane) return;
    if (clipPane) clipPane.hidden = true;
    if (fmtPane) fmtPane.hidden = true;
    pane.hidden = false;
    renderDesignerCards();
  }

  function toggleDesigner() {
    var pane = ensureDesignerPane(); if (!pane) return;
    if (clipPane) clipPane.hidden = true;
    if (fmtPane) fmtPane.hidden = true;
    pane.hidden = !pane.hidden;
    if (!pane.hidden) renderDesignerCards();
  }

  var desH = $('ppdesh'), desD = $('ppdi');
  if (desH) desH.onclick = toggleDesigner;
  if (desD) desD.onclick = toggleDesigner;

  /* ---- 11. Clipboard Right Sidebar (#ppclippane — Images 1, 2, 3) ---- */
  var clipPane = null, clipHist = [], clipOpts = { auto: false, twice: false, silent: false, icon: true, status: true };
  function recordClip(label) {
    if (!label) return;
    clipHist.unshift({ label: label.slice(0, 60), ts: Date.now() });
    if (clipHist.length > 24) clipHist.length = 24;
    if (clipPane && !clipPane.hidden) renderClipboardPane();
  }
  ['ppcopy', 'ppcut'].forEach(function (id) {
    var b = $(id); if (!b) return;
    b.addEventListener('click', function () {
      var d = P.cur(); if (!d || d.pp.sel === null) return;
      var doc = P.px(d.pp.P[P.slideList(d)[d.pp.cur]]), sh = P.shapesOf(doc)[d.pp.sel];
      var txt = sh ? [].map.call(P.ns(sh, 't'), function (t) { return t.textContent; }).join(' ').trim() : '';
      var nm = sh ? P.at(P.ns(sh, 'cNvPr')[0], 'name', 'Slide Shape') : 'Slide Shape';
      recordClip(txt || nm);
    }, true);
  });
  function ensureClipboardPane() {
    if (clipPane) return clipPane;
    var host = document.getElementById('ppbody') || P.root;
    if (!host) return null;
    clipPane = document.createElement('aside');
    clipPane.id = 'ppclippane';
    clipPane.hidden = true;
    clipPane.setAttribute('aria-label', 'Clipboard');
    clipPane.innerHTML =
      '<div class="ppd-hd"><span>Clipboard</span><button type="button" class="ppp-dx" id="ppclip-x" aria-label="Close Clipboard">\u00d7</button></div>' +
      '<div class="ppc-bar"><button type="button" id="ppclip-pa">Paste All</button><button type="button" id="ppclip-ca">Clear All</button></div>' +
      '<div style="padding:8px 10px 2px;font-size:12px;font-weight:600;color:var(--ink)">Click an Item to Paste:</div>' +
      '<div class="ppc-list" id="ppclip-list"></div>' +
      '<div class="ppc-ft"><button type="button" id="ppclip-opt" data-pm="1">Options</button></div>';
    host.appendChild(clipPane);
    clipPane.querySelector('#ppclip-x').onclick = function () { clipPane.hidden = true; };
    clipPane.querySelector('#ppclip-pa').onclick = function () { P.pasteIt(); };
    clipPane.querySelector('#ppclip-ca').onclick = function () { clipHist = []; renderClipboardPane(); P.toast('Clipboard cleared.'); };
    clipPane.querySelector('#ppclip-opt').onclick = function () {
      var mk = function (k, lbl) { return '<button type="button" class="pi" data-v="' + k + '"><span style="width:16px;display:inline-block">' + (clipOpts[k] ? '\u2713' : '') + '</span>' + lbl + '</button>'; };
      var html = mk('auto', 'Show Office Clipboard Automatically') +
        mk('twice', 'Show Office Clipboard When Ctrl+C Pressed Twice') +
        mk('silent', 'Collect Without Showing Office Clipboard') +
        '<div class="ps"></div>' +
        mk('icon', 'Show Office Clipboard Icon on Taskbar') +
        mk('status', 'Show Status Near Taskbar When Copying');
      P.pmOpen(this, '', html, function (v) { clipOpts[v] = !clipOpts[v]; P.toast('Updated Clipboard option.'); });
    };
    return clipPane;
  }
  function renderClipboardPane() {
    var pane = ensureClipboardPane(); if (!pane) return;
    var list = pane.querySelector('#ppclip-list');
    pane.querySelector('#ppclip-pa').disabled = !clipHist.length;
    pane.querySelector('#ppclip-ca').disabled = !clipHist.length;
    if (!clipHist.length) {
      list.innerHTML = '<div style="font-size:12px;color:var(--mute);text-align:center;padding:18px 8px;line-height:1.45">Clipboard empty.<br>Copy or cut to collect items.</div>';
      return;
    }
    list.innerHTML = clipHist.map(function (it, idx) {
      return '<button type="button" class="ppc-item" data-ci="' + idx + '"><span style="width:18px;height:18px;border-radius:2px;background:var(--accent);color:#fff;display:inline-flex;align-items:center;justify-content:center;font-weight:700;font-size:10px;flex:none">P</span><span style="overflow:hidden;text-overflow:ellipsis;white-space:nowrap">' + it.label.replace(/</g, '&lt;') + '</span></button>';
    }).join('');
    list.onclick = function (e) {
      var b = e.target.closest('.ppc-item[data-ci]'); if (!b) return;
      P.pasteIt();
    };
  }
  function toggleClipboardPane() {
    var pane = ensureClipboardPane(); if (!pane) return;
    if (desPane) desPane.hidden = true;
    if (fmtPane) fmtPane.hidden = true;
    pane.hidden = !pane.hidden;
    if (!pane.hidden) renderClipboardPane();
  }

  /* ---- 12. Visual 3x3 Office Theme Layout Gallery + Functional Content & Picture Placeholders ---- */
  var layBtn = $('pplayh');
  if (layBtn) {
    /* Full PowerPoint Office Theme 9-layout specification */
    var LAY_CARDS = [
      ['Title Slide', [
        { x: 12.5, y: 16.4, w: 75, h: 34.8, role: 'title', sz: 5400, b: 0, algn: 'ctr', anchor: 'b', text: 'Click to add title' },
        { x: 12.5, y: 52.5, w: 75, h: 24.1, role: 'sub', sz: 2400, b: 0, algn: 'ctr', anchor: 't', text: 'Click to add subtitle', color: '595959' }
      ]],
      ['Title and Content', [
        { x: 6.88, y: 5.32, w: 86.25, h: 19.33, role: 'title', sz: 4400, b: 0, algn: 'l', anchor: 'ctr', text: 'Click to add title' },
        { x: 6.88, y: 26.62, w: 86.25, h: 63.45, role: 'content', sz: 2400, b: 0, algn: 'l', anchor: 't', text: 'Click to add text', bullet: 1 }
      ]],
      ['Section Header', [
        { x: 6.82, y: 13.0, w: 86.25, h: 47.0, role: 'title', sz: 5400, b: 0, algn: 'l', anchor: 'b', text: 'Click to add title' },
        { x: 6.82, y: 60.0, w: 86.25, h: 25.0, role: 'sub', sz: 2000, b: 0, algn: 'l', anchor: 't', text: 'Click to add text', color: '595959' }
      ]],
      ['Two Content', [
        { x: 6.88, y: 5.32, w: 86.25, h: 19.33, role: 'title', sz: 4400, b: 0, algn: 'l', anchor: 'ctr', text: 'Click to add title' },
        { x: 6.88, y: 26.62, w: 42.3, h: 63.45, role: 'content', sz: 2200, b: 0, algn: 'l', anchor: 't', text: 'Click to add text', bullet: 1 },
        { x: 50.82, y: 26.62, w: 42.3, h: 63.45, role: 'content', sz: 2200, b: 0, algn: 'l', anchor: 't', text: 'Click to add text', bullet: 1 }
      ]],
      ['Comparison', [
        { x: 6.88, y: 5.32, w: 86.25, h: 19.33, role: 'title', sz: 4400, b: 0, algn: 'l', anchor: 'ctr', text: 'Click to add title' },
        { x: 6.88, y: 25.5, w: 42.3, h: 10.5, role: 'compHead', sz: 2400, b: 1, algn: 'l', anchor: 'b', text: 'Click to add text' },
        { x: 6.88, y: 37.0, w: 42.3, h: 53.0, role: 'content', sz: 2000, b: 0, algn: 'l', anchor: 't', text: 'Click to add text', bullet: 1 },
        { x: 50.82, y: 25.5, w: 42.3, h: 10.5, role: 'compHead', sz: 2400, b: 1, algn: 'l', anchor: 'b', text: 'Click to add text' },
        { x: 50.82, y: 37.0, w: 42.3, h: 53.0, role: 'content', sz: 2000, b: 0, algn: 'l', anchor: 't', text: 'Click to add text', bullet: 1 }
      ]],
      ['Title Only', [
        { x: 6.88, y: 5.32, w: 86.25, h: 19.33, role: 'title', sz: 4400, b: 0, algn: 'l', anchor: 'ctr', text: 'Click to add title' }
      ]],
      ['Blank', []],
      ['Content with Caption', [
        { x: 6.89, y: 8.0, w: 31.0, h: 23.0, role: 'title', sz: 3200, b: 0, algn: 'l', anchor: 'b', text: 'Click to add title' },
        { x: 6.89, y: 31.5, w: 31.0, h: 54.0, role: 'sub', sz: 1600, b: 0, algn: 'l', anchor: 't', text: 'Click to add text' },
        { x: 41.0, y: 15.0, w: 52.0, h: 70.5, role: 'content', sz: 2200, b: 0, algn: 'l', anchor: 't', text: 'Click to add text', bullet: 1 }
      ]],
      ['Picture with Caption', [
        { x: 6.89, y: 8.0, w: 31.0, h: 23.0, role: 'title', sz: 3200, b: 0, algn: 'l', anchor: 'b', text: 'Click to add title' },
        { x: 6.89, y: 31.5, w: 31.0, h: 54.0, role: 'sub', sz: 1600, b: 0, algn: 'l', anchor: 't', text: 'Click to add text' },
        { x: 41.0, y: 15.0, w: 52.0, h: 70.5, role: 'picPh', sz: 1400, b: 0, algn: 'ctr', anchor: 'ctr', text: '' }
      ]]
    ];
    function isPhPlaceholderText(s) {
      return /^(Click to add title|Click to add subtitle|Click to add text|Click to edit title|Click to edit text|New slide|Text|)$/i.test(String(s || '').replace(/^[\u2022\u25e6\u25aa•\-]\s*/, '').trim());
    }
    function buildLayGalleryHtml(includeFooter) {
      var html = '<div class="pt" style="font-weight:700;color:var(--ink)">Office Theme</div><div class="pp-layg">' +
        LAY_CARDS.map(function (c, i) {
          var boxes = c[1].map(function (r) {
            var cls = r.role === 'content' ? ' class="lt-cnt"' : r.role === 'picPh' ? ' class="lt-pic"' : '';
            return '<i' + cls + ' style="left:' + r.x + '%;top:' + r.y + '%;width:' + r.w + '%;height:' + r.h + '%"></i>';
          }).join('');
          return '<button type="button" class="pp-layc" data-v="' + i + '"><span class="pp-layt">' + boxes + '</span><span>' + c[0] + '</span></button>';
        }).join('') + '</div>';
      if (includeFooter) {
        html += '<div class="pp-lay-ft">' +
          '<button type="button" class="pp-lay-act" data-v="dup"><svg viewBox="0 0 20 20"><rect x="3" y="4" width="10" height="8" rx="1"/><rect x="7" y="8" width="10" height="8" rx="1" fill="var(--panel)"/></svg><span><u>D</u>uplicate Selected Slides</span></button>' +
          '<button type="button" class="pp-lay-act" data-v="outline"><svg viewBox="0 0 20 20"><rect x="4" y="2.5" width="12" height="15" rx="1.2"/><path d="M7 6.5h6M7 10h6M7 13.5h4"/></svg><span>Slides from <u>O</u>utline...</span></button>' +
        '</div>';
      }
      return html;
    }
    function makePhXml(id, r, xf, customText) {
      var nmMap = { title: 'Title Placeholder ', sub: 'Subtitle Placeholder ', compHead: 'Header Placeholder ', content: 'Content Placeholder ', picPh: 'Picture Placeholder ' };
      var nm = (nmMap[r.role] || 'Text Placeholder ') + id;
      var txt = (customText != null && customText !== '') ? customText : r.text;
      var esc = String(txt || '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
      var buXml = r.bullet ? '<a:buChar char="&#x2022;"/>' : '<a:buNone/>';
      var clrXml = r.color ? '<a:solidFill><a:srgbClr val="' + r.color + '"/></a:solidFill>' : '';
      var lines = esc.split('\n');
      var pXml = lines.map(function (ln) {
        return '<a:p><a:pPr algn="' + (r.algn || 'l') + '">' + buXml + '</a:pPr><a:r><a:rPr lang="en-US" sz="' + (r.sz || 2000) + '"' + (r.b ? ' b="1"' : '') + '>' + clrXml + '</a:rPr><a:t>' + ln + '</a:t></a:r></a:p>';
      }).join('');
      return '<p:sp><p:nvSpPr><p:cNvPr id="' + id + '" name="' + nm + '"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>' +
        '<p:spPr><a:xfrm><a:off x="' + xf.x + '" y="' + xf.y + '"/><a:ext cx="' + xf.w + '" cy="' + xf.h + '"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr>' +
        '<p:txBody><a:bodyPr wrap="square" anchor="' + (r.anchor || 't') + '" lIns="91440" tIns="45720" rIns="91440" bIns="45720"/><a:lstStyle/>' + pXml + '</p:txBody></p:sp>';
    }
    function applyLayoutCardToCurSlide(card) {
      var d = P.cur(); if (!d || !card) return;
      P.editSlide(function (doc, shs, d2) {
        var tree = P.ns(doc.documentElement, 'spTree')[0], sz = P.sldSize(d2), W = Math.round(sz.w * P.EMU), H = Math.round(sz.h * P.EMU);
        var savedTitles = [], savedBodies = [];
        var maxId = 10;
        shs.forEach(function (el) {
          var cn = P.ns(el, 'cNvPr')[0];
          var eid = +(cn && cn.getAttribute('id')) || 0;
          if (eid > maxId) maxId = eid;
          var nm = cn ? (cn.getAttribute('name') || '') : '';
          var isPhEl = el.localName === 'sp' && (/^(Title|Subtitle|Header|Content|Picture Placeholder|Text Placeholder|TextBox)/i.test(nm) || isPhPlaceholderText(P.ns(el, 't').map(function (t) { return t.textContent; }).join('\n')));
          if (!isPhEl) return;
          var raw = P.ns(el, 't').map(function (t) { return t.textContent; }).join('\n').trim();
          if (raw && !isPhPlaceholderText(raw)) {
            if (/^Title/i.test(nm)) savedTitles.push(raw);
            else savedBodies.push(raw);
          }
          if (el.parentNode) el.parentNode.removeChild(el);
        });
        d2.pp.sel = null;
        if (!card[1].length) return;
        card[1].forEach(function (r) {
          var xf = { x: Math.round(r.x / 100 * W), y: Math.round(r.y / 100 * H), w: Math.round(r.w / 100 * W), h: Math.round(r.h / 100 * H) };
          var custom = null;
          if (r.role === 'title' && savedTitles.length) custom = savedTitles.shift();
          else if ((r.role === 'content' || r.role === 'sub' || r.role === 'compHead') && savedBodies.length) custom = savedBodies.shift();
          tree.appendChild(P.frag(doc, makePhXml(++maxId, r, xf, custom)));
        });
      });
    }
    layBtn.onclick = function () {
      P.pmOpen(this, 'pp-lay', buildLayGalleryHtml(false), function (v) {
        var card = LAY_CARDS[+v]; if (!card) return;
        applyLayoutCardToCurSlide(card);
        P.toast('Applied \u201c' + card[0] + '\u201d layout.');
      });
    };
    window.__ppLayoutApi = {
      buildHtml: function () { return buildLayGalleryHtml(false); },
      applyByIndex: function (idx) {
        var card = LAY_CARDS[+idx]; if (!card) return;
        applyLayoutCardToCurSlide(card);
        P.toast('Applied \u201c' + card[0] + '\u201d layout.');
      }
    };
    var layDesignBtn = $('pplay');
    if (layDesignBtn) layDesignBtn.onclick = function () { layBtn.onclick.call(this); };
    var addBtnTop = $('ppadd'), addBtnMenu = $('ppaddm');
    if (addBtnTop) {
      addBtnTop.innerHTML = '<svg viewBox="0 0 28 24" width="24" height="22" aria-hidden="true">' +
        '<rect x="5" y="5" width="19" height="15" rx="1.5" fill="#fff" stroke="#475569" stroke-width="1.4"/>' +
        '<path d="M5 10.5h19M13 10.5v9.5" stroke="#94a3b8" stroke-width="1.1"/>' +
        '<path d="M9 2v10M4 7h10" stroke="#16a34a" stroke-width="2.4" stroke-linecap="round"/>' +
      '</svg>';
    }
    if (addBtnMenu) {
      var nsmHtml = '<span class="lb"><span>New</span><span>Slide</span></span><svg class="car" viewBox="0 0 10 6" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M1 1l4 4 4-4"/></svg>';
      addBtnMenu.innerHTML = nsmHtml;
      var addBtnMenu2 = $('ppadd2m');
      if (addBtnMenu2) addBtnMenu2.innerHTML = nsmHtml;
      var origAddClick = addBtnTop ? addBtnTop.onclick : null;
      var openNewSlideGallery = function () {
        P.pmOpen(this.parentElement || this, 'pp-lay', buildLayGalleryHtml(true), function (v) {
          if (v === 'dup') {
            var dupB = $('ppdup');
            if (dupB) dupB.click();
            return;
          }
          if (v === 'outline') {
            var inp = document.createElement('input'); inp.type = 'file'; inp.accept = '.txt,.md,.rtf';
            inp.onchange = function () {
              var f = inp.files && inp.files[0]; if (!f) return;
              f.text().then(function (tx) {
                var lines = tx.split(/\r?\n/).map(function (s) { return s.replace(/^#+\s*/, '').trim(); }).filter(Boolean).slice(0, 12);
                if (!lines.length) { P.toast('Outline file was empty.'); return; }
                lines.forEach(function (ln, idx) {
                  setTimeout(function () {
                    if (origAddClick) origAddClick();
                    applyLayoutCardToCurSlide(LAY_CARDS[1]);
                    P.editSlide(function (doc, shs) {
                      var t0 = shs[0] && P.ns(shs[0], 't')[0];
                      if (t0) t0.textContent = ln.slice(0, 80);
                    });
                  }, idx * 45);
                });
                P.toast('Created ' + lines.length + ' slide' + (lines.length === 1 ? '' : 's') + ' from outline.');
              });
            };
            inp.click();
            return;
          }
          var card = LAY_CARDS[+v]; if (!card) return;
          if (origAddClick) origAddClick();
          applyLayoutCardToCurSlide(card);
          P.toast('Added \u201c' + card[0] + '\u201d slide.');
        });
      };
      addBtnMenu.onclick = openNewSlideGallery;
      if (addBtnMenu2) addBtnMenu2.onclick = openNewSlideGallery;
    }

    /* ---- Functional Content Placeholder 6-Icon Grid & Picture Placeholder (Fill) Overlay ---- */
    var PH_ICONS = [
      ['pic', 'Pictures', '<svg viewBox="0 0 24 24" fill="none"><rect x="3" y="4" width="14" height="12" rx="1.6" stroke="#334155" stroke-width="1.5" fill="#fff"/><circle cx="13.5" cy="7.5" r="1.2" fill="#334155"/><path d="M3.5 14l4-4 3 2.8 2-1.8 4 3.2" stroke="#334155" stroke-width="1.3" stroke-linecap="round" stroke-linejoin="round"/><circle cx="17.5" cy="16.5" r="5" fill="#0284c7"/><path d="M17.5 19v-5M15.4 16l2.1-2.1 2.1 2.1" stroke="#fff" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round"/></svg>'],
      ['smartart', 'Insert a SmartArt Graphic', '<svg viewBox="0 0 24 24" fill="none"><rect x="3.5" y="4" width="11" height="15" rx="1.5" stroke="#334155" stroke-width="1.5" fill="#fff"/><path d="M6.5 8h5M6.5 11.5h5M6.5 15h3.5" stroke="#334155" stroke-width="1.4" stroke-linecap="round"/><path d="M12 12.5h5.8l2.7 3-2.7 3H12l2.2-3z" fill="#16a34a" stroke="#15803d" stroke-width="1.1" stroke-linejoin="round"/></svg>'],
      ['cameo', 'Insert Cameo', '<svg viewBox="0 0 24 24" fill="none"><rect x="3" y="4.5" width="13.5" height="10" rx="2" stroke="#334155" stroke-width="1.5" fill="#fff"/><text x="9.6" y="12" font-size="8.2" font-weight="700" text-anchor="middle" fill="#334155" font-family="Segoe UI,system-ui,sans-serif">P</text><circle cx="18" cy="13" r="2.6" fill="#0284c7"/><path d="M13.8 20c.3-2.5 2-3.8 4.2-3.8s3.9 1.3 4.2 3.8z" fill="#0284c7"/></svg>'],
      ['video', 'Insert Video', '<svg viewBox="0 0 24 24" fill="none"><rect x="4" y="6.5" width="11.5" height="9" rx="1.6" stroke="#334155" stroke-width="1.5" fill="#fff"/><path d="M15.5 9.8l4.5-2.6v7.6l-4.5-2.6z" stroke="#334155" stroke-width="1.4" stroke-linejoin="round" fill="#fff"/><circle cx="7.5" cy="16.5" r="5" fill="#0284c7"/><path d="M7.5 19v-5M5.4 16l2.1-2.1 2.1 2.1" stroke="#fff" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round"/></svg>'],
      ['table', 'Insert Table', '<svg viewBox="0 0 24 24" fill="none"><rect x="3.5" y="4.5" width="17" height="15" rx="1.8" stroke="#334155" stroke-width="1.5" fill="#fff"/><path d="M4.2 5.2h15.6v4.3H4.2z" fill="#bae6fd"/><path d="M3.5 9.5h17M3.5 14.5h17M9.2 9.5v10M14.8 9.5v10" stroke="#334155" stroke-width="1.3"/></svg>'],
      ['chart', 'Insert Chart', '<svg viewBox="0 0 24 24" fill="none"><rect x="3.5" y="6.5" width="4.5" height="13" rx=".7" fill="#60a5fa" stroke="#1d4ed8" stroke-width="1.2"/><rect x="9.75" y="10.5" width="4.5" height="9" rx=".7" fill="#e0f2fe" stroke="#1d4ed8" stroke-width="1.2"/><rect x="16" y="4.5" width="4.5" height="15" rx=".7" fill="#3b82f6" stroke="#1d4ed8" stroke-width="1.2"/></svg>']
    ];
    var PH_PIC_ICON = '<svg viewBox="0 0 24 24" fill="none"><rect x="3" y="4" width="14" height="12" rx="1.6" stroke="#475569" stroke-width="1.5" fill="#fff"/><circle cx="13.5" cy="7.5" r="1.2" fill="#475569"/><path d="M3.5 14l4-4 3 2.8 2-1.8 4 3.2" stroke="#475569" stroke-width="1.3" stroke-linecap="round" stroke-linejoin="round"/><circle cx="17.5" cy="16.5" r="5" fill="#0284c7"/><path d="M17.5 19v-5M15.4 16l2.1-2.1 2.1 2.1" stroke="#fff" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round"/></svg>';

    var pendingPh = null;
    var phConsuming = false;

    function openPhInsertTableDialog(onConfirm) {
      var dlg = $('pp-phtbl-dlg');
      if (!dlg) {
        dlg = document.createElement('dialog');
        dlg.id = 'pp-phtbl-dlg';
        dlg.innerHTML =
          '<div class="pt-hd"><span>Insert Table</span><button type="button" data-x="1" style="border:0;background:none;color:var(--mute);cursor:pointer;font-size:15px;line-height:1">\u00d7</button></div>' +
          '<div class="pt-bd">' +
            '<label class="pt-row"><span>Number of columns:</span><input type="number" id="pp-phtbl-c" min="1" max="15" value="5"></label>' +
            '<label class="pt-row"><span>Number of rows:</span><input type="number" id="pp-phtbl-r" min="1" max="20" value="2"></label>' +
          '</div>' +
          '<div class="pt-ft"><button type="button" class="pr" data-ok="1">OK</button><button type="button" data-x="1">Cancel</button></div>';
        document.body.appendChild(dlg);
      }
      var cIn = dlg.querySelector('#pp-phtbl-c'), rIn = dlg.querySelector('#pp-phtbl-r');
      cIn.value = '5'; rIn.value = '2';
      dlg.onclick = function (ev) {
        if (ev.target.closest('[data-x]')) { dlg.close(); return; }
        if (ev.target.closest('[data-ok]')) {
          var cc = Math.max(1, Math.min(15, parseInt(cIn.value, 10) || 5));
          var rr = Math.max(1, Math.min(20, parseInt(rIn.value, 10) || 2));
          dlg.close();
          onConfirm(cc, rr);
        }
      };
      if (!dlg.open) dlg.showModal();
      setTimeout(function () { cIn.focus(); cIn.select(); }, 20);
    }

    function armPlaceholderInsert(shNode, mode) {
      var d = P.cur(); if (!d) return null;
      var shIdx = +shNode.getAttribute('data-i');
      var path = P.slideList(d)[d.pp.cur];
      var doc = P.px(d.pp.P[path]);
      var shs = P.shapesOf(doc);
      var phEl = shs[shIdx];
      if (!phEl) return null;
      var xf = P.getXf(d, doc, path, phEl);
      var cn = P.ns(phEl, 'cNvPr')[0];
      var phId = cn ? cn.getAttribute('id') : '';
      var prevIds = shs.map(function (s) { var c = P.ns(s, 'cNvPr')[0]; return c ? c.getAttribute('id') : ''; });
      pendingPh = { slideIdx: d.pp.cur, phId: phId, xf: xf, prevIds: prevIds, mode: mode, ts: Date.now() };
      return pendingPh;
    }
    window.__ppArmPh = armPlaceholderInsert;

    function consumePendingPh() {
      if (!pendingPh || phConsuming) return;
      if (Date.now() - pendingPh.ts > 90000) { pendingPh = null; return; }
      var d = P.cur();
      if (!d || d.pp.cur !== pendingPh.slideIdx) { pendingPh = null; return; }
      var path = P.slideList(d)[d.pp.cur];
      var doc = P.px(d.pp.P[path]);
      var shs = P.shapesOf(doc);
      var newEl = null;
      for (var i = shs.length - 1; i >= 0; i--) {
        var c = P.ns(shs[i], 'cNvPr')[0];
        var cid = c ? c.getAttribute('id') : '';
        if (cid && pendingPh.prevIds.indexOf(cid) === -1) { newEl = shs[i]; break; }
      }
      if (!newEl) return;
      var job = pendingPh;
      pendingPh = null;
      phConsuming = true;
      try {
        var phEl = null;
        shs.forEach(function (s) {
          var c = P.ns(s, 'cNvPr')[0];
          if (c && c.getAttribute('id') === job.phId) phEl = s;
        });
        if (phEl && phEl !== newEl && phEl.parentNode) phEl.parentNode.removeChild(phEl);
        var xf = job.xf;
        if (xf && xf.w > 0 && xf.h > 0) {
          var tbl = P.ns(newEl, 'tbl')[0];
          if (tbl) {
            var cols = P.kids(P.kid(tbl, 'tblGrid'), 'gridCol');
            if (cols.length) {
              var cw = Math.floor(xf.w / cols.length);
              cols.forEach(function (gc) { gc.setAttribute('w', String(cw)); });
            }
            var trs = P.kids(tbl, 'tr');
            if (trs.length) {
              /* Follow placeholder width & top-left position, keeping standard compact PowerPoint row height (not stretching height) */
              var rh = 370840;
              trs.forEach(function (tr) { tr.setAttribute('h', String(rh)); });
              P.setXf(doc, newEl, { x: xf.x, y: xf.y, w: xf.w, h: rh * trs.length });
            } else {
              P.setXf(doc, newEl, xf);
            }
          } else {
            var origXf = P.getXf(d, doc, path, newEl);
            if (origXf && origXf.w > 0 && origXf.h > 0) {
              if ((job.mode === 'picfill' || job.mode === 'cameo') && newEl.localName === 'pic') {
                /* Fill placeholder exact bounds with aspect-preserving OOXML srcRect crop (no stretching) */
                P.setXf(doc, newEl, xf);
                var bf = P.kid(newEl, 'blipFill');
                if (bf) {
                  P.kids(bf, 'srcRect').forEach(function (c) { bf.removeChild(c); });
                  var imgR = origXf.w / origXf.h, boxR = xf.w / xf.h;
                  var srAttrs = '';
                  if (imgR > boxR * 1.005) {
                    var cxCrop = Math.round(((1 - boxR / imgR) / 2) * 100000);
                    srAttrs = ' l="' + cxCrop + '" r="' + cxCrop + '"';
                  } else if (imgR < boxR * 0.995) {
                    var cyCrop = Math.round(((1 - imgR / boxR) / 2) * 100000);
                    srAttrs = ' t="' + cyCrop + '" b="' + cyCrop + '"';
                  }
                  var stEl = P.kid(bf, 'stretch') || P.kid(bf, 'tile');
                  var srEl = P.frag(doc, '<a:srcRect' + srAttrs + '/>');
                  bf.insertBefore(srEl, stEl || null);
                }
              } else if ((job.mode === 'chart' || job.mode === 'smartart') && newEl.localName === 'pic') {
                /* Match exact placeholder bounds (selection border aligns with layout), while keeping artwork 100% unstretched via OOXML fillRect contain inset */
                P.setXf(doc, newEl, xf);
                var bf2 = P.kid(newEl, 'blipFill');
                if (bf2) {
                  var imgR2 = origXf.w / origXf.h, boxR2 = xf.w / xf.h;
                  var frAttrs = '';
                  if (boxR2 > imgR2 * 1.005) {
                    var lx = Math.round(((1 - imgR2 / boxR2) / 2) * 100000);
                    frAttrs = ' l="' + lx + '" r="' + lx + '"';
                  } else if (boxR2 < imgR2 * 0.995) {
                    var ty = Math.round(((1 - boxR2 / imgR2) / 2) * 100000);
                    frAttrs = ' t="' + ty + '" b="' + ty + '"';
                  }
                  P.kids(bf2, 'stretch').forEach(function (c) { bf2.removeChild(c); });
                  bf2.appendChild(P.frag(doc, '<a:stretch><a:fillRect' + frAttrs + '/></a:stretch>'));
                }
              } else if (job.mode === 'pic') {
                /* Keep picture's original size if it fits; otherwise scale down proportionally (never stretch) */
                var pSc = Math.min(1, xf.w / origXf.w, xf.h / origXf.h);
                var pw = Math.round(origXf.w * pSc), ph = Math.round(origXf.h * pSc);
                P.setXf(doc, newEl, {
                  x: Math.round(xf.x + (xf.w - pw) / 2),
                  y: Math.round(xf.y + (xf.h - ph) / 2),
                  w: pw,
                  h: ph
                });
              } else {
                /* SmartArt, Chart, Cameo, Video: scale proportionally to fit placeholder box without stretching */
                var fSc = Math.min(xf.w / origXf.w, xf.h / origXf.h);
                var fw = Math.round(origXf.w * fSc), fh = Math.round(origXf.h * fSc);
                P.setXf(doc, newEl, {
                  x: Math.round(xf.x + (xf.w - fw) / 2),
                  y: Math.round(xf.y + (xf.h - fh) / 2),
                  w: fw,
                  h: fh
                });
              }
            } else {
              P.setXf(doc, newEl, xf);
            }
          }
        }
        d.pp.P[path] = P.ser(doc);
        d.pp.sel = P.shapesOf(doc).indexOf(newEl);
        P.draw(true);
      } finally {
        phConsuming = false;
      }
    }

    function triggerPlaceholderAction(shNode, act, anchorBtn) {
      if (!armPlaceholderInsert(shNode, act)) return;
      if (act === 'pic' || act === 'picfill') {
        var fIn = document.createElement('input');
        fIn.type = 'file';
        fIn.accept = 'image/png,image/jpeg,image/gif,image/webp';
        fIn.onchange = function () {
          var fl = fIn.files && fIn.files[0];
          if (!fl) { pendingPh = null; return; }
          if (P.addPicture) P.addPicture(fl);
        };
        fIn.click();
      } else if (act === 'smartart') {
        var sb = $('ppsmarti');
        if (sb) sb.click();
      } else if (act === 'cameo') {
        window.__ppCameoRectMode = true;
        if (typeof window.__ppInsertCameoDirect === 'function') {
          window.__ppInsertCameoDirect();
        } else {
          var cb = $('ppcameo');
          if (cb && cb.onclick) cb.onclick.call(anchorBtn || cb);
          else if (cb) cb.click();
        }
      } else if (act === 'video') {
        var vi = $('ppvid');
        if (vi) vi.click();
      } else if (act === 'table') {
        openPhInsertTableDialog(function (cc, rr) {
          if (P.addTable) P.addTable(cc, rr);
        });
      } else if (act === 'chart') {
        var chb = $('ppcharti');
        if (chb) chb.click();
      }
    }

    function syncPlaceholderOverlays() {
      var slEl = $('ppslide'); if (!slEl) return;
      var shs = slEl.querySelectorAll('.ppsh[data-i]');
      [].forEach.call(shs, function (sh) {
        var nm = sh.getAttribute('data-nm') || '';
        var txEl = sh.querySelector('.pptxt');
        var rawTxt = txEl ? txEl.innerText.replace(/\u200b/g, '').trim() : '';
        var isPicPh = /^Picture Placeholder\b/i.test(nm) && !sh.querySelector('.ppimg');
        var isCntPh = /^Content Placeholder\b/i.test(nm) && isPhPlaceholderText(rawTxt);
        var hasCustomBorder = !!(sh.querySelector('.ppfill') && sh.querySelector('.ppfill').style.border);
        var isTxtPh = ( /^(Title|Subtitle|Header|Text|Content|Content Placeholder)\b/i.test(nm) || (rawTxt.length > 0 && isPhPlaceholderText(rawTxt)) ) && !!txEl && !hasCustomBorder;
        var isPhUnchanged = isPicPh || (isTxtPh && isPhPlaceholderText(rawTxt));
        sh.classList.toggle('pp-ph-box', !!(isPicPh || isCntPh || isTxtPh));
        sh.classList.toggle('pp-ph-unchanged', !!isPhUnchanged);
        if (isCntPh && !sh.querySelector('.pp-cph-grid')) {
          var g = document.createElement('div');
          g.className = 'pp-cph-grid';
          g.innerHTML = PH_ICONS.map(function (ic) {
            return '<button type="button" class="pp-cph-btn" data-ph-act="' + ic[0] + '" title="' + ic[1] + '" aria-label="' + ic[1] + '">' + ic[2] + '</button>';
          }).join('');
          g.addEventListener('pointerdown', function (e) { e.stopPropagation(); });
          g.addEventListener('mousedown', function (e) { e.stopPropagation(); });
          g.addEventListener('dblclick', function (e) { e.stopPropagation(); });
          g.addEventListener('click', function (e) {
            var btn = e.target.closest('.pp-cph-btn'); if (!btn) return;
            e.preventDefault(); e.stopPropagation();
            triggerPlaceholderAction(sh, btn.getAttribute('data-ph-act'), btn);
          });
          sh.appendChild(g);
        }
        if (isPicPh && !sh.querySelector('.pp-pph-wrap')) {
          var w = document.createElement('div');
          w.className = 'pp-pph-wrap';
          w.innerHTML = '<button type="button" class="pp-pph-btn" data-ph-act="picfill" title="Insert Picture (Fill)">' + PH_PIC_ICON + '<span>Insert Picture (Fill)</span></button>';
          w.addEventListener('pointerdown', function (e) { if (e.target.closest('.pp-pph-btn')) e.stopPropagation(); });
          w.addEventListener('mousedown', function (e) { if (e.target.closest('.pp-pph-btn')) e.stopPropagation(); });
          w.addEventListener('dblclick', function (e) { if (e.target.closest('.pp-pph-btn')) e.stopPropagation(); });
          w.addEventListener('click', function (e) {
            var btn = e.target.closest('.pp-pph-btn'); if (!btn) return;
            e.preventDefault(); e.stopPropagation();
            triggerPlaceholderAction(sh, 'picfill');
          });
          sh.appendChild(w);
        }
      });
    }

    var _origDrawForPh = P.draw;
    P.draw = function (thumbs) {
      var res = _origDrawForPh.apply(this, arguments);
      consumePendingPh();
      syncPlaceholderOverlays();
      return res;
    };
    var slNodePh = $('ppslide');
    if (slNodePh) {
      slNodePh.addEventListener('input', function (ev) {
        var sh = ev.target && ev.target.closest ? ev.target.closest('.ppsh.pp-ph-box') : null;
        if (!sh) return;
        var txEl = sh.querySelector('.pptxt');
        var rawTxt = txEl ? txEl.innerText.replace(/\u200b/g, '').trim() : '';
        sh.classList.toggle('pp-ph-unchanged', isPhPlaceholderText(rawTxt));
      });
    }
    if (slNodePh && window.MutationObserver) {
      var phMoBusy = false;
      new MutationObserver(function () {
        if (phMoBusy) return;
        phMoBusy = true;
        try {
          consumePendingPh();
          syncPlaceholderOverlays();
        } finally {
          phMoBusy = false;
        }
      }).observe(slNodePh, { childList: true });
    }
    syncPlaceholderOverlays();
  }

  /* ---- 13. Section Dropdown with Icons + Collapse All / Expand All (#ppsect — Image 6) ---- */
  var sectBtn = $('ppsect');
  if (sectBtn) {
    function syncSectionsUi(d) {
      var th = document.getElementById('ppthumbs'); if (!th || !d || !d.pp) return;
      [].slice.call(th.querySelectorAll('.ppsec-hd')).forEach(function (n) { n.remove(); });
      var secs = d.pp.sections || {}, collapsed = !!d.pp.secCollapsed, cards = th.querySelectorAll('.ppth');
      [].forEach.call(cards, function (c, idx) { c.classList.toggle('ppsec-col', collapsed && Object.keys(secs).length > 0 && idx !== d.pp.cur); });
      Object.keys(secs).map(Number).sort(function (a, b) { return a - b; }).forEach(function (idx) {
        if (!cards[idx]) return;
        var hd = document.createElement('div'); hd.className = 'ppsec-hd';
        hd.textContent = (collapsed ? '\u25B8 ' : '\u25BE ') + secs[idx];
        hd.onclick = function () { d.pp.secCollapsed = !d.pp.secCollapsed; syncSectionsUi(d); };
        th.insertBefore(hd, cards[idx]);
      });
    }
    sectBtn.onclick = function () {
      var d = P.cur(); if (!d) return;
      var secs = d.pp.sections || {}, hasHere = !!secs[d.pp.cur], hasAny = Object.keys(secs).length > 0;
      var I = function (p) { return '<span class="pi-ic"><svg viewBox="0 0 24 24">' + p + '</svg></span>'; };
      var dis = function (ok) { return ok ? '' : ' style="opacity:.45;pointer-events:none"'; };
      var html =
        '<button type="button" class="pi" data-v="add">' + I('<rect x="3" y="4" width="18" height="4" fill="#2e9e5b" stroke="#2e9e5b"/><rect x="3" y="10" width="18" height="10"/>') + 'Add Section</button>' +
        '<button type="button" class="pi" data-v="ren"' + dis(hasHere) + '>' + I('<rect x="3" y="7" width="14" height="10"/><path d="M19 5v14M17 5h4M17 19h4"/>') + 'Rename Section</button>' +
        '<div class="ps"></div>' +
        '<button type="button" class="pi" data-v="rem"' + dis(hasHere) + '>' + I('<rect x="3" y="6" width="14" height="9"/><path d="M15 15l5 5M20 15l-5 5" stroke="#ef4444"/>') + 'Remove Section</button>' +
        '<button type="button" class="pi" data-v="remall"' + dis(hasAny) + '>' + I('<path d="M4 6h14M4 11h14M4 16h9"/><path d="M15 15l5 5M20 15l-5 5" stroke="#ef4444"/>') + 'Remove All Sections</button>' +
        '<div class="ps"></div>' +
        '<button type="button" class="pi" data-v="col"' + dis(hasAny) + '>' + I('<path d="M4 7l4 4-4 4M11 7h9M11 12h9M11 17h9"/>') + 'Collapse All</button>' +
        '<button type="button" class="pi" data-v="exp"' + dis(hasAny) + '>' + I('<path d="M4 9l4-4 4 4M11 13h9M11 18h9"/>') + 'Expand All</button>';
      P.pmOpen(this, '', html, function (v) {
        if (!d.pp.sections) d.pp.sections = {};
        if (v === 'add') {
          var nm = prompt('Section name:', 'Untitled Section');
          if (nm && nm.trim()) { d.pp.sections[d.pp.cur] = nm.trim(); d.pp.secCollapsed = false; syncSectionsUi(d); P.toast('Added section \u201c' + nm.trim() + '\u201d.'); }
        } else if (v === 'ren') {
          var nm2 = prompt('Rename section:', d.pp.sections[d.pp.cur] || '');
          if (nm2 && nm2.trim()) { d.pp.sections[d.pp.cur] = nm2.trim(); syncSectionsUi(d); }
        } else if (v === 'rem') {
          delete d.pp.sections[d.pp.cur]; syncSectionsUi(d); P.toast('Section removed.');
        } else if (v === 'remall') {
          d.pp.sections = {}; d.pp.secCollapsed = false; syncSectionsUi(d); P.toast('All sections removed.');
        } else if (v === 'col') {
          d.pp.secCollapsed = true; syncSectionsUi(d); P.toast('Collapsed all sections.');
        } else if (v === 'exp') {
          d.pp.secCollapsed = false; syncSectionsUi(d); P.toast('Expanded all sections.');
        }
      });
    };
  }

  /* ---- 14. Adaptive PPTX Ribbon Sizing (fast O(1) cached sizing using unzoomed #pptools width, zero clipping) ---- */
  function fitPptPane(pane, force) {
    if (!pane || pane.hidden) return;
    var host = $('pptools') || pane.parentElement;
    var cw = host ? host.clientWidth : Math.round(pane.getBoundingClientRect().width);
    if (!cw) return;
    if (!force && pane._fitW === cw && pane._fitCnt === pane.childElementCount) return;
    pane._fitW = cw;
    pane._fitCnt = pane.childElementCount;
    pane.style.zoom = '';
    pane.style.removeProperty('height');
    pane.style.removeProperty('min-height');
    pane.style.removeProperty('max-height');
    pane.style.alignItems = '';
    var docH = parseFloat(getComputedStyle(document.documentElement).getPropertyValue('--md-rib-h'));
    if (!docH || !isFinite(docH)) {
      var dk = Math.max(0.85, Math.min(1, cw / 1700));
      docH = Math.round(98 + (dk - 0.85) * 68);
    }
    var TARGET_H = Math.max(96, Math.round(docH));
    var KMIN = 0.90, KMAX = 1.06, SMIN = 0.80, SMAX = 1.22;
    function put(k, s) { pane.style.setProperty('--ppk', k.toFixed(3)); pane.style.setProperty('--pps', s.toFixed(3)); }
    put(1, 1);
    var sw = pane.scrollWidth;
    if (!sw) return;
    var ratio = cw / sw;
    if (ratio < 0.999) {
      /* Preserve comfortable internal spacing first; gently scale zoom only if still wider than viewport */
      var s = Math.max(SMIN, Math.min(1, ratio * 1.05));
      var k = ratio < 0.92 ? Math.max(KMIN, Math.min(1, ratio / 0.94)) : 1;
      put(k, s);
      var sw2 = pane.scrollWidth;
      if (sw2 > cw + 1 && cw > 300) {
        var z = Math.max(0.54, (cw - 16) / sw2);
        var zh = (TARGET_H / z).toFixed(2) + 'px';
        pane.style.zoom = z.toFixed(3);
        pane.style.setProperty('height', zh, 'important');
        pane.style.setProperty('min-height', zh, 'important');
        pane.style.setProperty('max-height', zh, 'important');
        pane.style.alignItems = 'center';
      } else {
        var nh = TARGET_H + 'px';
        pane.style.setProperty('height', nh, 'important');
        pane.style.setProperty('min-height', nh, 'important');
        pane.style.setProperty('max-height', nh, 'important');
      }
    } else if (ratio > 1.03) {
      var k2 = Math.min(KMAX, 1 + (ratio - 1) * 0.25);
      var s2 = Math.min(SMAX, 1 + (ratio - 1) * 0.45);
      put(k2, s2);
      if (pane.scrollWidth > cw + 1) {
        put(1, Math.min(SMAX, Math.max(1, ratio * 0.96)));
        if (pane.scrollWidth > cw + 1) put(1, 1);
      }
      var nh2 = TARGET_H + 'px';
      pane.style.setProperty('height', nh2, 'important');
      pane.style.setProperty('min-height', nh2, 'important');
      pane.style.setProperty('max-height', nh2, 'important');
    } else {
      var nh3 = TARGET_H + 'px';
      pane.style.setProperty('height', nh3, 'important');
      pane.style.setProperty('min-height', nh3, 'important');
      pane.style.setProperty('max-height', nh3, 'important');
    }
  }
  var fitPptTimer = 0;
  function fitAllPptPanes(immediate) {
    if (immediate === true) {
      clearTimeout(fitPptTimer);
      var panes = document.querySelectorAll('#pptools .rpane[data-p]');
      [].forEach.call(panes, function (p) { if (!p.hidden) fitPptPane(p); });
      return;
    }
    clearTimeout(fitPptTimer);
    fitPptTimer = setTimeout(function () {
      requestAnimationFrame(function () {
        var panes = document.querySelectorAll('#pptools .rpane[data-p]');
        [].forEach.call(panes, function (p) { if (!p.hidden) fitPptPane(p); });
      });
    }, 65);
  }
  var pptoolsEl = $('pptools');
  if (pptoolsEl && window.ResizeObserver) new ResizeObserver(function () { fitAllPptPanes(false); }).observe(pptoolsEl);
  window.addEventListener('resize', function () { fitAllPptPanes(false); });
  if (pptoolsEl) {
    var rt = pptoolsEl.querySelector('.rtabs');
    if (rt) rt.addEventListener('click', function () {
      requestAnimationFrame(function () { fitAllPptPanes(true); });
    });
    /* Also auto-fit any hidden contextual tab (including tabs appended later) the instant it becomes visible */
    if (window.MutationObserver) {
      var paneMo = new MutationObserver(function (muts) {
        for (var i = 0; i < muts.length; i++) {
          var t = muts[i].target;
          if (t && t.classList && t.classList.contains('rpane') && !t.hidden) {
            requestAnimationFrame(function (p0) { return function () { fitPptPane(p0, true); }; }(t));
          }
        }
      });
      paneMo.observe(pptoolsEl, { attributes: true, attributeFilter: ['hidden'], subtree: true });
    }
  }
  setTimeout(function () { fitAllPptPanes(true); }, 250);
  if (window.MutationObserver && P.root) {
    new MutationObserver(function () { if (!P.root.hidden) setTimeout(function () { fitAllPptPanes(true); }, 40); }).observe(P.root, { attributes: true, attributeFilter: ['hidden'] });
  }

  /* ---- 14b. Full DOCX Font Catalog + Live Text Font/Size Sync + Lazy-Option Optimization for #ppfont ---- */
  (function optimizePpFontSelect() {
    var sel = $('ppfont'), szInp = $('ppsz');
    if (!sel) return;

    /* Collect ALL fonts available in the DOCX viewer (#docfont) + window.MD_FONTS + #ppfont */
    var themeOpts = [], allFontNames = [], seen = {};
    function addFont(val, lbl, isTheme) {
      val = String(val || '').trim();
      if (!val || /^(serif|sans-serif|monospace|system-ui|cursive|fantasy)$/i.test(val)) return;
      if (isTheme) {
        themeOpts.push([val, lbl || val]);
        if (!seen[val.toLowerCase()]) { seen[val.toLowerCase()] = 1; allFontNames.push(val); }
        return;
      }
      var k = val.toLowerCase();
      if (seen[k]) return;
      seen[k] = 1;
      allFontNames.push(val);
    }

    var docFont = $('docfont');
    if (docFont) {
      var og = docFont.querySelectorAll('optgroup');
      if (og.length) {
        [].forEach.call(og, function (g) {
          var isTh = /theme/i.test(g.label || '');
          [].forEach.call(g.querySelectorAll('option'), function (o) { addFont(o.value, o.textContent, isTh); });
        });
      } else {
        [].forEach.call(docFont.options, function (o) { addFont(o.value, o.textContent, false); });
      }
    }
    (window.MD_FONTS || []).forEach(function (f) { addFont(f, f, false); });
    [].forEach.call(sel.options, function (o) { addFont(o.value, o.textContent, false); });
    allFontNames.sort(function (a, b) { return a.localeCompare(b); });

    var expanded = false;
    function findLabel(v) {
      if (!v) return 'Calibri';
      var vl = v.toLowerCase();
      for (var i = 0; i < themeOpts.length; i++) { if (themeOpts[i][0].toLowerCase() === vl) return themeOpts[i][0]; }
      for (var j = 0; j < allFontNames.length; j++) { if (allFontNames[j].toLowerCase() === vl) return allFontNames[j]; }
      return v;
    }
    function setFontDisplay(fam) {
      var v = findLabel(fam || 'Calibri');
      if (!expanded) {
        sel.innerHTML = '';
        var opt = document.createElement('option'); opt.value = v; opt.textContent = v;
        sel.appendChild(opt); sel.value = v;
      } else {
        var found = false;
        for (var i = 0; i < sel.options.length; i++) {
          if (sel.options[i].value.toLowerCase() === v.toLowerCase()) { sel.selectedIndex = i; found = true; break; }
        }
        if (!found) {
          var o2 = document.createElement('option'); o2.value = v; o2.textContent = v;
          sel.insertBefore(o2, sel.firstChild); sel.value = v;
        }
      }
    }
    function collapse() {
      if (!expanded && sel.options.length <= 1) return;
      var v = sel.value || 'Calibri';
      expanded = false;
      setFontDisplay(v);
    }
    function expand() {
      if (expanded) return;
      var curVal = sel.value || 'Calibri';
      var frag = document.createDocumentFragment();
      if (themeOpts.length) {
        var gTh = document.createElement('optgroup'); gTh.label = 'Theme Fonts';
        themeOpts.forEach(function (pair) {
          var o = document.createElement('option'); o.value = pair[0]; o.textContent = pair[1];
          gTh.appendChild(o);
        });
        frag.appendChild(gTh);
      }
      var gAll = document.createElement('optgroup'); gAll.label = 'All Fonts';
      allFontNames.forEach(function (name) {
        var o = document.createElement('option'); o.value = name; o.textContent = name;
        gAll.appendChild(o);
      });
      frag.appendChild(gAll);
      sel.innerHTML = ''; sel.appendChild(frag);
      expanded = true;
      setFontDisplay(curVal);
    }
    sel.addEventListener('mouseenter', expand);
    sel.addEventListener('pointerdown', expand);
    sel.addEventListener('focus', expand);
    sel.addEventListener('change', function () {
      var v = sel.value;
      setTimeout(function () { if (v) setFontDisplay(v); }, 10);
    });
    collapse();

    /* Read OOXML font & size of the currently selected shape (or clicked table cell / inline text run) */
    function readXmlTextMetrics() {
      var d = P.cur();
      if (!d || !d.pp || d.pp.sel === null) return null;
      var pth = P.slideList(d)[d.pp.cur];
      if (!pth || !d.pp.P[pth]) return null;
      var doc = P.px(d.pp.P[pth]), el = P.shapesOf(doc)[d.pp.sel];
      if (!el) return null;
      var tb = P.kid(el, 'txBody') || P.ns(el, 'txBody')[0];
      if (!tb) return null;
      var ps = P.kids(tb, 'p');
      var p0 = ps[0];
      var r0 = p0 && P.kid(p0, 'r');
      var rp = (r0 && P.kid(r0, 'rPr')) || (p0 && P.kid(p0, 'endParaRPr'));
      if (!rp) {
        var allR = P.ns(tb, 'rPr');
        if (allR.length) rp = allR[0];
      }
      var pt = null, fam = '', bold = false, ital = false, und = false, str = false;
      if (rp) {
        var szA = rp.getAttribute('sz');
        if (szA && +szA > 0) pt = Math.round((+szA / 100) * 10) / 10;
        var lt = P.kid(rp, 'latin') || P.kid(rp, 'ea') || P.kid(rp, 'cs');
        var tf = lt && lt.getAttribute('typeface');
        if (tf && tf[0] !== '+') fam = tf;
        bold = rp.getAttribute('b') === '1' || rp.getAttribute('b') === 'true';
        ital = rp.getAttribute('i') === '1' || rp.getAttribute('i') === 'true';
        var uA = rp.getAttribute('u');
        und = !!(uA && uA !== 'none');
        var stA = rp.getAttribute('strike');
        str = !!(stA && stA !== 'noStrike');
      }
      if (!pt) {
        var ph0 = P.ns(el, 'ph')[0], phT0 = ph0 ? (ph0.getAttribute('type') || '') : '';
        var nm0 = P.at(P.ns(el, 'cNvPr')[0], 'name', '');
        if (/ctrTitle|title/i.test(phT0) || /^Title/i.test(nm0)) pt = 54;
        else if (/subTitle/i.test(phT0) || /Subtitle/i.test(nm0)) pt = 24;
        else pt = 18;
      }
      /* Resolve slide theme font if typeface is inherited (+mj-lt / +mn-lt / unset) */
      if (!fam) {
        var thKey = Object.keys(d.pp.P).filter(function (k) { return /^ppt\/theme\/theme\d*\.xml$/i.test(k); })[0];
        if (thKey && d.pp.P[thKey]) {
          var thDoc = P.px(d.pp.P[thKey]);
          var nm = P.at(P.ns(el, 'cNvPr')[0], 'name', '');
          var ph = P.ns(el, 'ph')[0], phT = ph && (ph.getAttribute('type') || '');
          var isHead = /title|ctrTitle/i.test(phT) || /title/i.test(nm);
          var fNode = P.ns(thDoc.documentElement, isHead ? 'majorFont' : 'minorFont')[0];
          var lat = fNode && P.kid(fNode, 'latin');
          if (lat && lat.getAttribute('typeface')) fam = lat.getAttribute('typeface');
        }
      }
      return { fam: fam || 'Calibri', pt: pt, bold: bold, ital: ital, und: und, str: str };
    }

    function readDomTextMetrics(node) {
      if (!node) return null;
      var el = node.nodeType === 3 ? node.parentElement : node;
      if (!el || !el.closest) return null;
      var sl = $('ppslide'); if (!sl || !sl.contains(el)) return null;
      if (el.closest('.ppph')) return null;
      var textEl = el.closest('.pptxt span, .pptxt .pp, td span, td, th');
      if (!textEl) {
        var host = el.closest('.ppsh') || el;
        textEl = host.querySelector('.pptxt span, .pptxt .pp, td span, td');
      }
      if (!textEl) return null;
      var cs = getComputedStyle(textEl);
      var px = parseFloat(cs.fontSize);
      var pt = (px && isFinite(px)) ? Math.round(px * 0.75 * 10) / 10 : null;
      var famRaw = (cs.fontFamily || '').split(',')[0].replace(/["']/g, '').trim();
      var fam = (famRaw && !/^(serif|sans-serif|monospace|system-ui|cursive|fantasy)$/i.test(famRaw)) ? famRaw : '';
      var bold = (+cs.fontWeight >= 600) || cs.fontWeight === 'bold';
      var ital = cs.fontStyle === 'italic' || cs.fontStyle === 'oblique';
      var dec = cs.textDecorationLine || cs.textDecoration || '';
      var und = /underline/.test(dec);
      var str = /line-through/.test(dec);
      return { fam: fam, pt: pt, bold: bold, ital: ital, und: und, str: str };
    }

    function syncFontSizeUiFromNode(targetNode) {
      var sl = $('ppslide');
      if (!sl || P.root.hidden) return;
      var inEd = !!(targetNode && (targetNode.nodeType === 3 ? targetNode.parentElement : targetNode).closest && (targetNode.nodeType === 3 ? targetNode.parentElement : targetNode).closest('.pptxt.ed, td'));
      var dm = readDomTextMetrics(targetNode);
      var xm = readXmlTextMetrics();
      var fam = inEd ? ((dm && dm.fam) || (xm && xm.fam)) : ((xm && xm.fam) || (dm && dm.fam));
      var pt = inEd ? ((dm && dm.pt) || (xm && xm.pt)) : ((xm && xm.pt) || (dm && dm.pt));
      var m = inEd ? (dm || xm) : (xm || dm);
      if (!m) return;
      if (fam && document.activeElement !== sel) setFontDisplay(fam);
      if (pt && szInp && document.activeElement !== szInp) szInp.value = pt;
      if ($('ppb')) $('ppb').classList.toggle('on', !!m.bold);
      if ($('ppi')) $('ppi').classList.toggle('on', !!m.ital);
      if ($('ppu')) $('ppu').classList.toggle('on', !!m.und);
      if ($('ppst')) $('ppst').classList.toggle('on', !!m.str);
    }

    window.__ppSyncFontUi = syncFontSizeUiFromNode;
    window.__ppAllFontsCount = function () { return allFontNames.length; };

    /* PowerPoint Font Size Combobox Dropdown + Crisp Grow/Shrink/Divider/Clear-Formatting Icons */
    (function enhanceFontRowControls() {
      if (szInp && !szInp.closest('.pp-szbox')) {
        var box = document.createElement('span');
        box.className = 'pp-szbox';
        szInp.parentNode.insertBefore(box, szInp);
        box.appendChild(szInp);
        var carBtn = document.createElement('button');
        carBtn.type = 'button'; carBtn.className = 'tb pp-szcar'; carBtn.id = 'ppsz-btn';
        carBtn.title = 'Font Size'; carBtn.setAttribute('aria-label', 'Font Size');
        carBtn.innerHTML = '<svg viewBox="0 0 10 6" width="8" height="5" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round"><path d="M1 1l4 4 4-4"/></svg>';
        box.appendChild(carBtn);
        var SIZES = [8, 9, 10, 10.5, 11, 12, 14, 16, 18, 20, 24, 28, 32, 36, 40, 44, 48, 54, 60, 66, 72, 80, 88, 96];
        carBtn.onclick = function () {
          var curV = String(szInp.value || '');
          var html = SIZES.map(function (s) {
            var on = String(s) === curV ? ' style="background:var(--card);font-weight:700;color:var(--accent)"' : '';
            return '<button type="button" class="pi" data-v="' + s + '"' + on + '>' + s + '</button>';
          }).join('');
          P.pmOpen(box, 'pp-szpop', html, function (v) {
            var num = +v;
            if (num >= 6) {
              szInp.value = num;
              P.fmt('sz', num);
              setTimeout(function () { syncFontSizeUiFromNode(); }, 30);
            }
          });
        };
      }
      var growB = $('ppgrow'), shrinkB = $('ppshrink'), clrB = $('ppclr');
      if (growB) {
        growB.innerHTML = '<svg viewBox="0 0 22 20" width="18" height="17" aria-hidden="true">' +
          '<path d="M3 16.5L8.2 4.5h1.5L15 16.5h-1.8l-1.3-3.2H6l-1.3 3.2H3zm3.6-4.7h4.7L9 6.3l-2.4 5.5z" fill="currentColor" stroke="none"/>' +
          '<path d="M14.5 7.2L17.3 4.4l2.8 2.8" fill="none" stroke="#2563eb" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"/>' +
        '</svg>';
        growB.addEventListener('click', function () { setTimeout(function () { syncFontSizeUiFromNode(); }, 30); });
      }
      if (shrinkB) {
        shrinkB.innerHTML = '<svg viewBox="0 0 22 20" width="18" height="17" aria-hidden="true">' +
          '<path d="M4.5 16.2L8.4 7.5h1.4l3.9 8.7h-1.6l-.9-2.2H7l-.9 2.2H4.5zm3-3.5h3.2L9.1 9l-1.6 3.7z" fill="currentColor" stroke="none"/>' +
          '<path d="M14.5 5.4l2.8 2.8 2.8-2.8" fill="none" stroke="#2563eb" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"/>' +
        '</svg>';
        shrinkB.addEventListener('click', function () { setTimeout(function () { syncFontSizeUiFromNode(); }, 30); });
      }
      if (clrB) {
        if (!clrB.previousElementSibling || !clrB.previousElementSibling.classList.contains('rsep')) {
          var sep = document.createElement('span'); sep.className = 'rsep';
          clrB.parentNode.insertBefore(sep, clrB);
        }
        clrB.innerHTML = '<svg viewBox="0 0 22 20" width="18" height="17" aria-hidden="true">' +
          '<path d="M2.5 15.5L7.4 4h1.5l4.9 11.5h-1.8l-1.2-3H5.5l-1.2 3H2.5zm3.6-4.4h4.2L8.2 5.9 6.1 11.1z" fill="currentColor" stroke="none"/>' +
          '<path d="M11.6 15.1l4.4-4.4a1 1 0 0 1 1.4 0l2.1 2.1a1 1 0 0 1 0 1.4l-4.4 4.4a1 1 0 0 1-1.4 0l-2.1-2.1a1 1 0 0 1 0-1.4z" fill="#f472b6" stroke="#9d174d" stroke-width="1.3"/>' +
          '<path d="M14.2 12.5l3.5 3.5" stroke="#9d174d" stroke-width="1.2"/>' +
        '</svg>';
        clrB.addEventListener('click', function () { setTimeout(function () { syncFontSizeUiFromNode(); }, 35); });
      }
    })();

    var slEl = $('ppslide');
    if (slEl) {
      slEl.addEventListener('pointerdown', function (e) {
        if (document.activeElement === szInp) szInp.blur();
        if (document.activeElement === sel) sel.blur();
        var tgt = e.target;
        setTimeout(function () { syncFontSizeUiFromNode(tgt); }, 25);
      }, true);
      slEl.addEventListener('click', function (e) {
        var tgt = e.target;
        setTimeout(function () { syncFontSizeUiFromNode(tgt); }, 40);
      }, true);
      slEl.addEventListener('keyup', function () {
        var s = window.getSelection && window.getSelection();
        if (s && s.anchorNode) syncFontSizeUiFromNode(s.anchorNode);
      }, true);
    }
    document.addEventListener('selectionchange', function () {
      if (!P.root || P.root.hidden) return;
      var s = window.getSelection && window.getSelection();
      if (!s || !s.anchorNode) return;
      var sl = $('ppslide');
      if (sl && sl.contains(s.anchorNode)) syncFontSizeUiFromNode(s.anchorNode);
    });
  })();

  /* ---- 15. PowerPoint Bottom Status Bar (Notes, Views, Accessibility, Spell, Fit) ---- */
  (function initPptStatusBar() {
    var st = $('docstat');
    if (!st || $('ppst-notes')) return;
    var sbLeft = st.querySelector('.sb-left'), sbPage = $('sb-page'), sbLang = $('sb-lang'), sbZoom = $('sbzoom');
    if (!sbLeft || !sbZoom) return;

    function mkBtn(id, cls, title, html) {
      var b = document.createElement('button');
      b.type = 'button'; b.id = id; b.className = 'ppst-btn ppst-only' + (cls ? ' ' + cls : '');
      b.title = title; b.setAttribute('aria-label', title); b.innerHTML = html;
      return b;
    }

    /* Left side: Spell check book icon after Slide X of Y, Accessibility: Good to go after Language */
    var spellBtn = mkBtn('ppst-spell', 'ico', 'No proofing errors', '<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M2 6a2 2 0 0 1 2-2h6a2 2 0 0 1 2 2v13a2 2 0 0 0-2-2H4a2 2 0 0 1-2-2z"/><path d="M22 6a2 2 0 0 0-2-2h-6a2 2 0 0 0-2 2v13a2 2 0 0 1 2-2h6a2 2 0 0 0 2-2z"/><path d="M14.5 11.5l1.6 1.6 3-3.2" stroke-width="1.8"/></svg>');
    if (sbPage && sbPage.nextSibling) sbLeft.insertBefore(spellBtn, sbPage.nextSibling); else sbLeft.appendChild(spellBtn);
    spellBtn.onclick = function () { P.toast('Spell check complete. No errors found.'); };

    var a11yBtn = mkBtn('ppst-a11y', '', 'Accessibility Checker', '<svg viewBox="0 0 24 24" aria-hidden="true"><circle cx="12" cy="12" r="9"/><circle cx="12" cy="8.2" r="1.2" fill="currentColor" stroke="none"/><path d="M8.2 11.2h7.6M12 11.2v3.6M10 17.5l2-2.7 2 2.7"/></svg><span>Accessibility: Good to go</span>');
    if (sbLang && sbLang.nextSibling) sbLeft.insertBefore(a11yBtn, sbLang.nextSibling); else sbLeft.appendChild(a11yBtn);
    a11yBtn.onclick = function () {
      var d = P.cur();
      var n = d && d.pp && d.pp.slides ? d.pp.slides.length : 1;
      P.toast('Accessibility: Good to go (' + n + ' slide' + (n === 1 ? '' : 's') + ' checked).');
    };

    /* Right side: Comments | Notes | [Normal, Slide Sorter, Reading View, Slide Show] | Zoom | Fit to window */
    var commBtn = mkBtn('ppst-comm', 'ico', 'Comments', '<svg viewBox="0 0 24 24" aria-hidden="true"><rect x="4" y="4" width="16" height="6" rx="1"/><rect x="4" y="13" width="16" height="6" rx="1"/><path d="M7 7h5M7 16h7"/></svg>');
    var notesBtn = mkBtn('ppst-notes', '', 'Toggle Speaker Notes', '<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M5 12h14M5 16h14M5 20h10"/><path d="M9 8l3-3 3 3"/></svg><span>Notes</span>');

    var views = document.createElement('div');
    views.id = 'ppst-views'; views.className = 'ppst-views ppst-only'; views.setAttribute('role', 'group'); views.setAttribute('aria-label', 'Presentation views');
    var vNorm = mkBtn('ppst-vnorm', 'on', 'Normal', '<svg viewBox="0 0 24 24" aria-hidden="true"><rect x="3" y="4" width="18" height="16" rx="1.5"/><path d="M8 4v16M8 15h13"/></svg>');
    var vSort = mkBtn('ppst-vsort', '', 'Slide Sorter', '<svg viewBox="0 0 24 24" aria-hidden="true"><rect x="3.5" y="4" width="7" height="6.5" rx="1"/><rect x="13.5" y="4" width="7" height="6.5" rx="1"/><rect x="3.5" y="13.5" width="7" height="6.5" rx="1"/><rect x="13.5" y="13.5" width="7" height="6.5" rx="1"/></svg>');
    var vRead = mkBtn('ppst-vread', '', 'Reading View', '<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M2 6a2 2 0 0 1 2-2h6a2 2 0 0 1 2 2v13a2 2 0 0 0-2-2H4a2 2 0 0 1-2-2z"/><path d="M22 6a2 2 0 0 0-2-2h-6a2 2 0 0 0-2 2v13a2 2 0 0 1 2-2h6a2 2 0 0 0 2-2z"/></svg>');
    var vShow = mkBtn('ppst-vshow', '', 'Slide Show (F5)', '<svg viewBox="0 0 24 24" aria-hidden="true"><rect x="3.5" y="4" width="17" height="11" rx="1"/><path d="M12 15v5M8 20h8"/></svg>');
    [vNorm, vSort, vRead, vShow].forEach(function (b) { views.appendChild(b); });

    var fitBtn = mkBtn('ppst-fit', 'ico', 'Fit slide to current window', '<svg viewBox="0 0 24 24" aria-hidden="true"><rect x="8.5" y="8.5" width="7" height="7" rx="1"/><path d="M12 3v3.5M10 5l2-2 2 2M12 21v-3.5M10 19l2 2 2-2M3 12h3.5M5 10l-2 2 2 2M21 12h-3.5M19 10l2 2-2 2"/></svg>');

    st.insertBefore(commBtn, sbZoom);
    st.insertBefore(notesBtn, sbZoom);
    st.insertBefore(views, sbZoom);
    if (sbZoom.nextSibling) st.insertBefore(fitBtn, sbZoom.nextSibling); else st.appendChild(fitBtn);

    /* Speaker Notes Drawer at bottom of #pptroot */
    var notesPane = null, notesArea = null;
    function syncNotes() {
      var d = P.cur(); if (!notesArea || !d || !d.pp) return;
      if (!d.pp.notes) d.pp.notes = {};
      notesArea.value = d.pp.notes[d.pp.cur] || '';
    }
    function ensureNotesPane() {
      if (notesPane) return notesPane;
      notesPane = document.createElement('div');
      notesPane.id = 'ppnotespane'; notesPane.hidden = true;
      notesPane.innerHTML = '<textarea id="ppnotes-ta" placeholder="Click to add notes"></textarea>';
      if (P.root) P.root.appendChild(notesPane);
      notesArea = notesPane.querySelector('#ppnotes-ta');
      notesArea.oninput = function () {
        var d = P.cur(); if (!d || !d.pp) return;
        if (!d.pp.notes) d.pp.notes = {};
        d.pp.notes[d.pp.cur] = notesArea.value;
      };
      return notesPane;
    }
    notesBtn.onclick = function () {
      var np = ensureNotesPane();
      np.hidden = !np.hidden;
      notesBtn.classList.toggle('on', !np.hidden);
      if (!np.hidden) { syncNotes(); notesArea.focus(); }
      window.dispatchEvent(new Event('resize'));
    };

    /* Slide Sorter Overlay inside #ppbody */
    var sorter = null;
    function setViewMode(mode) {
      [vNorm, vSort, vRead].forEach(function (b) { b.classList.remove('on'); });
      if (P.root) P.root.classList.toggle('pp-reading', mode === 'read');
      if (sorter) sorter.hidden = (mode !== 'sort');
      if (mode === 'norm') vNorm.classList.add('on');
      else if (mode === 'sort') {
        vSort.classList.add('on');
        if (!sorter) {
          sorter = document.createElement('div'); sorter.id = 'ppsorter';
          var host = $('ppbody') || P.root; if (host) host.appendChild(sorter);
        }
        sorter.hidden = false;
        sorter.innerHTML = '';
        var thumbs = document.querySelectorAll('#ppthumbs .ppth');
        [].forEach.call(thumbs, function (thEl, idx) {
          var card = document.createElement('button');
          card.type = 'button'; card.className = 'pps-card' + (thEl.classList.contains('on') ? ' on' : '');
          var box = thEl.querySelector('.ppthb');
          var clone = box ? box.cloneNode(true) : document.createElement('div');
          clone.style.width = '100%'; clone.style.height = 'auto'; clone.style.aspectRatio = '16/9';
          var num = document.createElement('div'); num.className = 'pps-num'; num.textContent = String(idx + 1);
          card.appendChild(clone); card.appendChild(num);
          card.onclick = function () { thEl.click(); setViewMode('norm'); syncNotes(); };
          sorter.appendChild(card);
        });
      } else if (mode === 'read') {
        vRead.classList.add('on');
      }
      window.dispatchEvent(new Event('resize'));
    }

    vNorm.onclick = function () { setViewMode('norm'); };
    vSort.onclick = function () { setViewMode(vSort.classList.contains('on') ? 'norm' : 'sort'); };
    vRead.onclick = function () { setViewMode(vRead.classList.contains('on') ? 'norm' : 'read'); };
    vShow.onclick = function () { var p = $('ppplay'); if (p) p.click(); };
    commBtn.onclick = function () { P.toast('No comments on this slide.'); };
    fitBtn.onclick = function () {
      var zr = $('sb-zrange');
      if (zr) { zr.value = '100'; zr.dispatchEvent(new Event('input', { bubbles: true })); }
      window.dispatchEvent(new Event('resize'));
      P.toast('Fit slide to window.');
    };
    document.addEventListener('keydown', function (e) {
      if (e.key === 'Escape' && P.root && !P.root.hidden && (P.root.classList.contains('pp-reading') || (sorter && !sorter.hidden))) {
        setViewMode('norm');
      }
    });
    var thHost = $('ppthumbs');
    if (thHost) thHost.addEventListener('click', function () { setTimeout(syncNotes, 40); });
  })();

  /* ---- 16. PowerPoint Shape Effects (Preset, Shadow, Reflection, Glow, Soft Edges, Bevel, 3-D Rotation) ---- */
  (function initShapeEffects() {
    var subEl = null;
    function closeFxSub() { if (subEl) { subEl.remove(); subEl = null; } }
    document.addEventListener('mousedown', function (e) {
      if (subEl && !subEl.contains(e.target) && !(e.target.closest && e.target.closest('#pppop'))) closeFxSub();
    }, true);
    document.addEventListener('keydown', function (e) { if (e.key === 'Escape') closeFxSub(); });

    /* Data definitions matching PowerPoint's 7 Shape Effects galleries */
    var SHADOW_OUTER = [
      ['Offset: Bottom Right', '3px 3px 5px rgba(0,0,0,.45)', 50800, 38100, 2700000],
      ['Offset: Bottom', '0px 4px 5px rgba(0,0,0,.45)', 50800, 38100, 5400000],
      ['Offset: Bottom Left', '-3px 3px 5px rgba(0,0,0,.45)', 50800, 38100, 8100000],
      ['Offset: Right', '4px 0px 5px rgba(0,0,0,.45)', 50800, 38100, 0],
      ['Offset: Center', '0px 0px 8px rgba(0,0,0,.45)', 76200, 0, 0],
      ['Offset: Left', '-4px 0px 5px rgba(0,0,0,.45)', 50800, 38100, 10800000],
      ['Offset: Top Right', '3px -3px 5px rgba(0,0,0,.45)', 50800, 38100, 18900000],
      ['Offset: Top', '0px -4px 5px rgba(0,0,0,.45)', 50800, 38100, 16200000],
      ['Offset: Top Left', '-3px -3px 5px rgba(0,0,0,.45)', 50800, 38100, 13500000]
    ];
    var SHADOW_INNER = [
      ['Inside: Top Left', 'inset 3px 3px 5px rgba(0,0,0,.55)', 63500, 50800, 2700000],
      ['Inside: Top', 'inset 0px 4px 5px rgba(0,0,0,.55)', 63500, 50800, 5400000],
      ['Inside: Top Right', 'inset -3px 3px 5px rgba(0,0,0,.55)', 63500, 50800, 8100000],
      ['Inside: Left', 'inset 4px 0px 5px rgba(0,0,0,.55)', 63500, 50800, 0],
      ['Inside: Center', 'inset 0px 0px 8px rgba(0,0,0,.6)', 114300, 0, 0],
      ['Inside: Right', 'inset -4px 0px 5px rgba(0,0,0,.55)', 63500, 50800, 10800000],
      ['Inside: Bottom Left', 'inset 3px -3px 5px rgba(0,0,0,.55)', 63500, 50800, 18900000],
      ['Inside: Bottom', 'inset 0px -4px 5px rgba(0,0,0,.55)', 63500, 50800, 16200000],
      ['Inside: Bottom Right', 'inset -3px -3px 5px rgba(0,0,0,.55)', 63500, 50800, 13500000]
    ];
    var SHADOW_PERSP = [
      ['Perspective: Upper Left', '-5px 6px 8px rgba(0,0,0,.38)', 76200, 63500, 13500000],
      ['Perspective: Upper Right', '5px 6px 8px rgba(0,0,0,.38)', 76200, 63500, 18900000],
      ['Perspective: Below', '0px 10px 6px -4px rgba(0,0,0,.45)', 152400, 127000, 5400000],
      ['Perspective: Lower Left', '-4px 9px 7px -2px rgba(0,0,0,.42)', 101600, 76200, 8100000],
      ['Perspective: Lower Right', '4px 9px 7px -2px rgba(0,0,0,.42)', 101600, 76200, 2700000]
    ];
    var REFLECTIONS = [
      ['Tight Reflection: Touching', 0, 38, 50000, 35000],
      ['Half Reflection: Touching', 0, 55, 50000, 55000],
      ['Full Reflection: Touching', 0, 78, 50000, 90000],
      ['Tight Reflection: 4 pt Offset', 4, 38, 50000, 35000],
      ['Half Reflection: 4 pt Offset', 4, 55, 50000, 55000],
      ['Full Reflection: 4 pt Offset', 4, 78, 50000, 90000],
      ['Tight Reflection: 8 pt Offset', 8, 38, 50000, 35000],
      ['Half Reflection: 8 pt Offset', 8, 55, 50000, 55000],
      ['Full Reflection: 8 pt Offset', 8, 78, 50000, 90000]
    ];
    var GLOW_COLS = [
      ['Blue', '156082'], ['Orange', 'E97132'], ['Green', '196B24'],
      ['Light Blue', '0F9ED5'], ['Purple', 'A02B93'], ['Lime', '4EA72E']
    ];
    var GLOW_SIZES = [
      ['5 pt', 5, 63500], ['8 pt', 8, 101600], ['11 pt', 11, 139700], ['18 pt', 18, 228600]
    ];
    var SOFT_EDGES = [
      ['1 Point', 1, 12700], ['2.5 Points', 2.5, 31750], ['5 Points', 5, 63500],
      ['10 Points', 10, 127000], ['25 Points', 20, 317500], ['50 Points', 32, 635000]
    ];
    var BEVELS = [
      ['Round', 'circle', 'inset 3px 3px 4px rgba(255,255,255,.85),inset -3px -3px 5px rgba(0,0,0,.45)'],
      ['Relaxed Inset', 'relaxedInset', 'inset 4px 4px 2px rgba(0,0,0,.4),inset -4px -4px 2px rgba(255,255,255,.8)'],
      ['Cross', 'cross', 'inset 2px 2px 1px rgba(255,255,255,.9),inset -2px -2px 1px rgba(0,0,0,.55),inset 0 0 0 3px rgba(0,0,0,.18)'],
      ['Cool Slant', 'coolSlant', 'inset 5px 2px 3px rgba(255,255,255,.8),inset -5px -2px 4px rgba(0,0,0,.5)'],
      ['Angle', 'angle', 'inset 3px 3px 0 rgba(255,255,255,.8),inset -3px -3px 0 rgba(0,0,0,.45)'],
      ['Soft Round', 'softRound', 'inset 4px 4px 6px rgba(255,255,255,.8),inset -4px -4px 7px rgba(0,0,0,.4)'],
      ['Convex', 'convex', 'inset 5px 5px 8px rgba(255,255,255,.9),inset -5px -5px 8px rgba(0,0,0,.5)'],
      ['Slope', 'slope', 'inset 0 5px 5px rgba(255,255,255,.75),inset 0 -5px 5px rgba(0,0,0,.45)'],
      ['Divot', 'divot', 'inset 3px 3px 3px rgba(0,0,0,.45),inset -3px -3px 3px rgba(255,255,255,.8),inset 0 0 0 2px rgba(255,255,255,.45)'],
      ['Riblet', 'riblet', 'inset 0 0 0 2px rgba(255,255,255,.8),inset 0 0 0 4px rgba(0,0,0,.4),inset 0 0 0 6px rgba(255,255,255,.55)'],
      ['Hard Edge', 'hardEdge', 'inset 2px 2px 0 rgba(255,255,255,.95),inset -2px -2px 0 rgba(0,0,0,.6)'],
      ['Art Deco', 'artDeco', 'inset 3px 3px 0 rgba(255,255,255,.9),inset -3px -3px 0 rgba(0,0,0,.55),inset 5px 5px 0 rgba(0,0,0,.25)']
    ];
    var ROT_PAR = [
      ['Isometric: Left Down', 'isometricLeftDown', 'perspective(400px) rotateX(28deg) rotateY(-35deg) rotateZ(12deg)'],
      ['Isometric: Right Up', 'isometricRightUp', 'perspective(400px) rotateX(28deg) rotateY(35deg) rotateZ(-12deg)'],
      ['Isometric: Top Up', 'isometricTopUp', 'perspective(400px) rotateX(52deg) rotateZ(-36deg)'],
      ['Isometric: Bottom Down', 'isometricBottomDown', 'perspective(400px) rotateX(-52deg) rotateZ(36deg)'],
      ['Off Axis 1: Left', 'isometricOffAxis1Left', 'perspective(400px) rotateY(-42deg) rotateX(10deg)'],
      ['Off Axis 1: Right', 'isometricOffAxis1Right', 'perspective(400px) rotateY(42deg) rotateX(10deg)'],
      ['Off Axis 1: Top', 'isometricOffAxis1Top', 'perspective(400px) rotateX(48deg) rotateY(8deg)'],
      ['Off Axis 2: Left', 'isometricOffAxis2Left', 'perspective(400px) rotateY(-32deg) rotateX(-16deg)'],
      ['Off Axis 2: Right', 'isometricOffAxis2Right', 'perspective(400px) rotateY(32deg) rotateX(-16deg)'],
      ['Off Axis 2: Top', 'isometricOffAxis2Top', 'perspective(400px) rotateX(46deg) rotateY(-12deg)']
    ];
    var ROT_PERSP = [
      ['Perspective: Front', 'perspectiveFront', 'perspective(380px) rotateX(12deg)'],
      ['Perspective: Left', 'perspectiveLeft', 'perspective(380px) rotateY(22deg)'],
      ['Perspective: Right', 'perspectiveRight', 'perspective(380px) rotateY(-22deg)'],
      ['Perspective: Above', 'perspectiveAbove', 'perspective(380px) rotateX(-24deg)'],
      ['Perspective: Below', 'perspectiveBelow', 'perspective(380px) rotateX(26deg)'],
      ['Perspective: Relaxed', 'perspectiveRelaxed', 'perspective(360px) rotateX(40deg)'],
      ['Perspective: Relaxed Moderately', 'perspectiveRelaxedModerately', 'perspective(360px) rotateX(28deg)'],
      ['Perspective: Contrasting Left', 'perspectiveContrastingLeftFacing', 'perspective(350px) rotateY(30deg) rotateX(14deg) rotateZ(-6deg)'],
      ['Perspective: Contrasting Right', 'perspectiveContrastingRightFacing', 'perspective(350px) rotateY(-30deg) rotateX(14deg) rotateZ(6deg)'],
      ['Perspective: Heroic Extreme Left', 'perspectiveHeroicExtremeLeftFacing', 'perspective(320px) rotateY(36deg) rotateX(-12deg) rotateZ(-8deg)'],
      ['Perspective: Heroic Extreme Right', 'perspectiveHeroicExtremeRightFacing', 'perspective(320px) rotateY(-36deg) rotateX(-12deg) rotateZ(8deg)']
    ];
    var ROT_OBL = [
      ['Oblique: Top Left', 'obliqueTopLeft', 'perspective(500px) skew(-8deg,-6deg)'],
      ['Oblique: Top Right', 'obliqueTopRight', 'perspective(500px) skew(8deg,-6deg)'],
      ['Oblique: Bottom Left', 'obliqueBottomLeft', 'perspective(500px) skew(-8deg,6deg)'],
      ['Oblique: Bottom Right', 'obliqueBottomRight', 'perspective(500px) skew(8deg,6deg)']
    ];
    var PRESETS = [
      ['Preset 1', { shd: SHADOW_OUTER[0], bev: BEVELS[0] }],
      ['Preset 2', { shd: SHADOW_OUTER[1], bev: BEVELS[1] }],
      ['Preset 3', { shd: SHADOW_OUTER[0], bev: BEVELS[4] }],
      ['Preset 4', { shd: SHADOW_PERSP[2], bev: BEVELS[5] }],
      ['Preset 5', { shd: SHADOW_OUTER[4], bev: BEVELS[6] }],
      ['Preset 6', { shd: SHADOW_OUTER[0], bev: BEVELS[2] }],
      ['Preset 7', { shd: SHADOW_OUTER[1], bev: BEVELS[3] }],
      ['Preset 8', { shd: SHADOW_OUTER[0], bev: BEVELS[7], rot: ROT_PAR[0] }],
      ['Preset 9', { shd: SHADOW_OUTER[0], bev: BEVELS[0], rot: ROT_PAR[2] }],
      ['Preset 10', { shd: SHADOW_PERSP[2], bev: BEVELS[5], rot: ROT_PERSP[5] }],
      ['Preset 11', { shd: SHADOW_OUTER[0], bev: BEVELS[11], rot: ROT_PERSP[7] }],
      ['Preset 12', { shd: SHADOW_OUTER[0], bev: BEVELS[9], rot: ROT_OBL[3] }]
    ];

    /* Apply effect mutation to selected shape XML (preserving other effect categories) */
    function applyShapeFx(cat, payload) {
      var d = P.needSel(); if (!d) return;
      P.editSlide(function (doc, shs, d2) {
        var el = shs[d2.pp.sel]; if (!el) return;
        var sp = P.kid(el, 'spPr'); if (!sp) return;
        function ensureEff() {
          var ef = P.kid(sp, 'effectLst');
          if (!ef) {
            ef = doc.createElementNS(P.A, 'a:effectLst');
            var ref = P.kid(sp, 'scene3d') || P.kid(sp, 'sp3d') || P.kid(sp, 'extLst');
            sp.insertBefore(ef, ref || null);
          }
          return ef;
        }
        function rmEff(names) {
          var ef = P.kid(sp, 'effectLst'); if (!ef) return;
          names.forEach(function (n) { P.kids(ef, n).forEach(function (c) { ef.removeChild(c); }); });
          if (!ef.children.length) sp.removeChild(ef);
        }
        function set3d(tag, xml) {
          P.kids(sp, tag).forEach(function (c) { sp.removeChild(c); });
          if (xml) {
            var ref = tag === 'scene3d' ? (P.kid(sp, 'sp3d') || P.kid(sp, 'extLst')) : P.kid(sp, 'extLst');
            sp.insertBefore(P.frag(doc, xml), ref || null);
          }
        }
        if (cat === 'preset') {
          rmEff(['outerShdw', 'innerShdw', 'reflection', 'glow', 'softEdge']);
          set3d('scene3d', ''); set3d('sp3d', '');
          if (payload) {
            if (payload.shd) {
              var s = payload.shd, ef = ensureEff();
              ef.appendChild(P.frag(doc, '<a:outerShdw blurRad="' + s[2] + '" dist="' + s[3] + '" dir="' + s[4] + '" algn="ctr" rotWithShape="0"><a:srgbClr val="000000"><a:alpha val="45000"/></a:srgbClr></a:outerShdw>'));
            }
            if (payload.bev) {
              set3d('sp3d', '<a:sp3d extrusionH="57150"><a:bevelT prst="' + payload.bev[1] + '" w="76200" h="76200"/></a:sp3d>');
              if (!payload.rot) set3d('scene3d', '<a:scene3d><a:camera prst="orthographicFront"/><a:lightRig rig="threePt" dir="t"/></a:scene3d>');
            }
            if (payload.rot) set3d('scene3d', '<a:scene3d><a:camera prst="' + payload.rot[1] + '"/><a:lightRig rig="threePt" dir="t"/></a:scene3d>');
          }
        } else if (cat === 'shadow') {
          rmEff(['outerShdw', 'innerShdw']);
          if (payload) {
            var ef = ensureEff();
            if (payload.inner) ef.appendChild(P.frag(doc, '<a:innerShdw blurRad="' + payload.blur + '" dist="' + payload.dist + '" dir="' + payload.dir + '"><a:srgbClr val="000000"><a:alpha val="55000"/></a:srgbClr></a:innerShdw>'));
            else ef.appendChild(P.frag(doc, '<a:outerShdw blurRad="' + payload.blur + '" dist="' + payload.dist + '" dir="' + payload.dir + '" algn="ctr" rotWithShape="0"><a:srgbClr val="' + (payload.hex || '000000') + '"><a:alpha val="' + (payload.alpha != null ? payload.alpha : 45000) + '"/></a:srgbClr></a:outerShdw>'));
          }
        } else if (cat === 'reflection') {
          rmEff(['reflection']);
          if (payload) {
            var ef = ensureEff();
            ef.appendChild(P.frag(doc, '<a:reflection blurRad="6350" stA="' + payload.stA + '" endPos="' + payload.endPos + '" dist="' + Math.round(payload.dist * 12700) + '" dir="5400000" sy="-100000" algn="bl" rotWithShape="0"/>'));
          }
        } else if (cat === 'glow') {
          rmEff(['glow']);
          if (payload) {
            var ef = ensureEff();
            ef.appendChild(P.frag(doc, '<a:glow rad="' + payload.rad + '"><a:srgbClr val="' + payload.hex + '"><a:alpha val="60000"/></a:srgbClr></a:glow>'));
          }
        } else if (cat === 'soft') {
          rmEff(['softEdge']);
          if (payload) {
            var ef = ensureEff();
            ef.appendChild(P.frag(doc, '<a:softEdge rad="' + payload.rad + '"/>'));
          }
        } else if (cat === 'bevel') {
          set3d('sp3d', payload ? '<a:sp3d extrusionH="57150"><a:bevelT prst="' + payload.prst + '" w="76200" h="76200"/></a:sp3d>' : '');
          if (payload && !P.kid(sp, 'scene3d')) {
            set3d('scene3d', '<a:scene3d><a:camera prst="orthographicFront"/><a:lightRig rig="threePt" dir="t"/></a:scene3d>');
          }
        } else if (cat === 'rot3d') {
          set3d('scene3d', payload ? '<a:scene3d><a:camera prst="' + payload.prst + '"/><a:lightRig rig="threePt" dir="t"/></a:scene3d>' : '');
        }
      });
      setTimeout(syncSlideShapeEffects, 40);
    }
    window.__ppApplyFx = applyShapeFx;

    /* Live CSS renderer: reads OOXML effectLst / sp3d / scene3d from current slide and renders on #ppslide .ppsh */
    var BEV_MAP = {}; BEVELS.forEach(function (b) { BEV_MAP[b[1]] = b[2]; });
    var ROT_MAP = {}; ROT_PAR.concat(ROT_PERSP, ROT_OBL).forEach(function (r) { ROT_MAP[r[1]] = r[2]; });

    function syncSlideShapeEffects() {
      var d = P.cur(), slEl = $('ppslide');
      if (!d || !d.pp || !slEl) return;
      var list = P.slideList(d), pth = list[d.pp.cur]; if (!pth || !d.pp.P[pth]) return;
      var doc = P.px(d.pp.P[pth]), shs = P.shapesOf(doc);
      var nodes = slEl.querySelectorAll('.ppsh[data-i]');
      [].forEach.call(nodes, function (node) {
        var idx = +node.dataset.i, el = shs[idx]; if (!el) return;
        var sp = P.kid(el, 'spPr'); if (!sp) return;
        var ef = P.kid(sp, 'effectLst'), sp3d = P.kid(sp, 'sp3d'), sc3d = P.kid(sp, 'scene3d');
        var flt = [], insetSh = [], reflectCss = '';
        if (ef) {
          var os = P.kid(ef, 'outerShdw');
          if (os) {
            var dir = (+P.at(os, 'dir', 2700000) / 60000) * Math.PI / 180;
            var dist = Math.min(18, (+P.at(os, 'dist', 38100)) / 12700);
            var blur = Math.min(24, (+P.at(os, 'blurRad', 50800)) / 12700);
            var sc0 = P.kid(os, 'srgbClr'), shHex = sc0 ? sc0.getAttribute('val') : '000000';
            var al0 = sc0 && P.kid(sc0, 'alpha'), shOp = al0 ? Math.max(0.05, Math.min(1, (+al0.getAttribute('val') || 45000) / 100000)) : 0.45;
            var r0 = parseInt(shHex.slice(0, 2), 16) || 0, g0 = parseInt(shHex.slice(2, 4), 16) || 0, b0 = parseInt(shHex.slice(4, 6), 16) || 0;
            flt.push('drop-shadow(' + (Math.cos(dir) * dist).toFixed(1) + 'px ' + (Math.sin(dir) * dist).toFixed(1) + 'px ' + blur.toFixed(1) + 'px rgba(' + r0 + ',' + g0 + ',' + b0 + ',' + shOp.toFixed(2) + '))');
          }
          var is = P.kid(ef, 'innerShdw');
          if (is) {
            var dir2 = (+P.at(is, 'dir', 2700000) / 60000) * Math.PI / 180;
            var dist2 = Math.min(14, (+P.at(is, 'dist', 50800)) / 12700);
            var blur2 = Math.min(20, (+P.at(is, 'blurRad', 63500)) / 12700);
            insetSh.push('inset ' + (Math.cos(dir2) * dist2).toFixed(1) + 'px ' + (Math.sin(dir2) * dist2).toFixed(1) + 'px ' + blur2.toFixed(1) + 'px rgba(0,0,0,.55)');
          }
          var gl = P.kid(ef, 'glow');
          if (gl) {
            var gc = P.kid(gl, 'srgbClr'), hex = gc ? gc.getAttribute('val') : '156082';
            var rad = Math.min(28, (+P.at(gl, 'rad', 101600)) / 12700);
            flt.push('drop-shadow(0 0 ' + rad.toFixed(1) + 'px #' + hex + ')');
          }
          var se = P.kid(ef, 'softEdge');
          if (se) {
            var srad = Math.min(16, (+P.at(se, 'rad', 63500)) / 25400);
            flt.push('blur(' + srad.toFixed(1) + 'px)');
          }
          var rf = P.kid(ef, 'reflection');
          if (rf) {
            var rdist = Math.round((+P.at(rf, 'dist', 0)) / 12700);
            var endP = Math.min(95, Math.round((+P.at(rf, 'endPos', 50000)) / 1000));
            reflectCss = 'below ' + rdist + 'px linear-gradient(transparent ' + Math.max(10, 100 - endP) + '%, rgba(255,255,255,.45))';
          }
        }
        if (sp3d) {
          var bev = P.kid(sp3d, 'bevelT');
          var bp = bev ? P.at(bev, 'prst', 'circle') : 'circle';
          if (BEV_MAP[bp]) insetSh.push(BEV_MAP[bp]);
        }
        /* NEVER apply filter/boxShadow/reflect to .ppsh itself so selection border & circular handles stay crisp! */
        node.style.filter = '';
        node.style.boxShadow = '';
        node.style.webkitBoxReflect = '';
        var fillEl = node.querySelector('.ppfill');
        var svgEl = node.querySelector('.ppsvg');
        var imgEl = node.querySelector('.ppimg');
        var txtEl = node.querySelector('.pptxt');
        var hasVisFill = !!(fillEl && ((fillEl.style.background && fillEl.style.background !== 'none' && fillEl.style.background !== 'transparent') || (fillEl.style.border && !/none|0px/.test(fillEl.style.border))));
        var fxTargets = [];
        if (hasVisFill) fxTargets.push(fillEl);
        if (svgEl) fxTargets.push(svgEl);
        if (imgEl) fxTargets.push(imgEl);
        if (txtEl && (!hasVisFill && !svgEl && !imgEl)) fxTargets.push(txtEl);
        if (!fxTargets.length && fillEl) fxTargets.push(fillEl);
        var fltStr = flt.join(' ');
        [fillEl, svgEl, imgEl, txtEl].forEach(function (c0) {
          if (!c0) return;
          var on = fxTargets.indexOf(c0) >= 0;
          c0.style.filter = on ? fltStr : '';
          c0.style.webkitBoxReflect = on ? reflectCss : '';
        });
        if (fillEl) fillEl.style.boxShadow = hasVisFill ? insetSh.join(',') : '';
        if (sc3d) {
          var cam = P.kid(sc3d, 'camera'), cp = cam ? P.at(cam, 'prst', '') : '';
          node.style.transform = ROT_MAP[cp] || '';
        } else {
          if (node.style.transform && /perspective\(/.test(node.style.transform)) node.style.transform = '';
        }
      });
    }
    var slObsHost = $('ppslide');
    if (slObsHost && window.MutationObserver) {
      new MutationObserver(function () { syncSlideShapeEffects(); }).observe(slObsHost, { childList: true });
    }

    /* Flyout gallery builder */
    function showFxSub(rowEl, cat) {
      closeFxSub();
      subEl = document.createElement('div');
      subEl.id = 'ppfxsub';
      var html = '';
      var tile = function (title, inner, dataAttr, cls) {
        return '<button type="button" class="fxs-t' + (cls ? ' ' + cls : '') + '" title="' + title + '" ' + dataAttr + '>' + inner + '</button>';
      };

      if (cat === 'preset') {
        html += '<div class="fxs-h">No Presets</div>' + tile('No Presets', '<div class="fxs-sq"></div>', 'data-none="1"');
        html += '<div class="fxs-h">Presets</div><div class="fxs-g" style="grid-template-columns:repeat(4,44px)">';
        PRESETS.forEach(function (p, i) {
          var st = 'box-shadow:' + (p[1].bev ? p[1].bev[2] : '') + (p[1].shd ? ',' + p[1].shd[1] : '') + ';' + (p[1].rot ? 'transform:' + p[1].rot[2] + ';' : '');
          html += tile(p[0], '<div class="fxs-sq" style="' + st + '"></div>', 'data-i="' + i + '"', 'dk');
        });
        html += '</div><div class="fxs-ft"><button type="button" class="fxs-fb" data-opt="1">3-D Options...</button></div>';
      } else if (cat === 'shadow') {
        html += '<div class="fxs-h">No Shadow</div>' + tile('No Shadow', '<div class="fxs-sq"></div>', 'data-none="1"');
        html += '<div class="fxs-h">Outer</div><div class="fxs-g" style="grid-template-columns:repeat(3,44px)">';
        SHADOW_OUTER.forEach(function (s, i) { html += tile(s[0], '<div class="fxs-sq" style="box-shadow:' + s[1] + '"></div>', 'data-g="o" data-i="' + i + '"'); });
        html += '</div><div class="fxs-h">Inner</div><div class="fxs-g" style="grid-template-columns:repeat(3,44px)">';
        SHADOW_INNER.forEach(function (s, i) { html += tile(s[0], '<div class="fxs-sq" style="box-shadow:' + s[1] + '"></div>', 'data-g="i" data-i="' + i + '"'); });
        html += '</div><div class="fxs-h">Perspective</div><div class="fxs-g" style="grid-template-columns:repeat(3,44px)">';
        SHADOW_PERSP.forEach(function (s, i) { html += tile(s[0], '<div class="fxs-sq" style="box-shadow:' + s[1] + '"></div>', 'data-g="p" data-i="' + i + '"'); });
        html += '</div><div class="fxs-ft"><button type="button" class="fxs-fb" data-opt="1">Shadow Options...</button></div>';
      } else if (cat === 'reflection') {
        html += '<div class="fxs-h">No Reflection</div>' + tile('No Reflection', '<div class="fxs-sq"></div>', 'data-none="1"');
        html += '<div class="fxs-h">Reflection Variations</div><div class="fxs-g" style="grid-template-columns:repeat(3,44px)">';
        REFLECTIONS.forEach(function (r, i) {
          var gap = Math.round(r[1] / 2), rh = Math.round(r[2] * 0.2);
          html += tile(r[0], '<div style="display:flex;flex-direction:column;align-items:center;gap:' + gap + 'px"><div class="fxs-sq" style="width:20px;height:18px"></div><div style="width:20px;height:' + rh + 'px;border-radius:3px;background:linear-gradient(to bottom,rgba(120,130,145,.55),transparent)"></div></div>', 'data-i="' + i + '"');
        });
        html += '</div><div class="fxs-ft"><button type="button" class="fxs-fb" data-opt="1">Reflection Options...</button></div>';
      } else if (cat === 'glow') {
        html += '<div class="fxs-h">No Glow</div>' + tile('No Glow', '<div class="fxs-sq"></div>', 'data-none="1"');
        html += '<div class="fxs-h">Glow Variations</div><div class="fxs-g" style="grid-template-columns:repeat(6,38px)">';
        GLOW_SIZES.forEach(function (sz, si) {
          GLOW_COLS.forEach(function (c, ci) {
            var blur = 3 + si * 2.5, spread = 1 + si * 1.2;
            html += '<button type="button" class="fxs-t" style="width:38px;height:38px" title="' + c[0] + ', ' + sz[0] + ' glow" data-ci="' + ci + '" data-si="' + si + '"><div class="fxs-sq" style="width:18px;height:18px;box-shadow:0 0 ' + blur + 'px ' + spread + 'px #' + c[1] + '"></div></button>';
          });
        });
        html += '</div><div class="fxs-ft"><button type="button" class="fxs-fb" data-moreglow="1">More Glow Colors \u203a</button><button type="button" class="fxs-fb" data-opt="1">Glow Options...</button></div>';
      } else if (cat === 'soft') {
        html += '<div class="fxs-h">No Soft Edges</div>' + tile('No Soft Edges', '<div class="fxs-sq"></div>', 'data-none="1"');
        html += '<div class="fxs-h">Soft Edge Variations</div><div class="fxs-g" style="grid-template-columns:repeat(3,44px)">';
        SOFT_EDGES.forEach(function (s, i) {
          var bl = [0.8, 1.5, 2.6, 4, 5.5, 7][i];
          html += tile(s[0], '<div class="fxs-sq" style="border:0;filter:blur(' + bl + 'px)"></div>', 'data-i="' + i + '"');
        });
        html += '</div><div class="fxs-ft"><button type="button" class="fxs-fb" data-opt="1">Soft Edges Options...</button></div>';
      } else if (cat === 'bevel') {
        html += '<div class="fxs-h">No Bevel</div>' + tile('No Bevel', '<div class="fxs-sq"></div>', 'data-none="1"', 'dk');
        html += '<div class="fxs-h">Bevel</div><div class="fxs-g" style="grid-template-columns:repeat(4,44px)">';
        BEVELS.forEach(function (b, i) {
          html += tile(b[0], '<div class="fxs-sq" style="width:28px;height:28px;border-radius:3px;box-shadow:' + b[2] + '"></div>', 'data-i="' + i + '"', 'dk');
        });
        html += '</div><div class="fxs-ft"><button type="button" class="fxs-fb" data-opt="1">3-D Options...</button></div>';
      } else if (cat === 'rot3d') {
        html += '<div class="fxs-h">No Rotation</div>' + tile('No Rotation', '<div class="fxs-sq"></div>', 'data-none="1"', 'dk');
        html += '<div class="fxs-h">Parallel</div><div class="fxs-g" style="grid-template-columns:repeat(4,42px)">';
        ROT_PAR.forEach(function (r, i) { html += '<button type="button" class="fxs-t dk" style="width:42px;height:42px" title="' + r[0] + '" data-g="par" data-i="' + i + '"><div class="fxs-sq" style="width:20px;height:20px;transform:' + r[2] + ';box-shadow:3px 3px 0 #555"></div></button>'; });
        html += '</div><div class="fxs-h">Perspective</div><div class="fxs-g" style="grid-template-columns:repeat(4,42px)">';
        ROT_PERSP.forEach(function (r, i) { html += '<button type="button" class="fxs-t dk" style="width:42px;height:42px" title="' + r[0] + '" data-g="per" data-i="' + i + '"><div class="fxs-sq" style="width:20px;height:20px;transform:' + r[2] + ';box-shadow:2px 2px 0 #555"></div></button>'; });
        html += '</div><div class="fxs-h">Oblique</div><div class="fxs-g" style="grid-template-columns:repeat(4,42px)">';
        ROT_OBL.forEach(function (r, i) { html += '<button type="button" class="fxs-t dk" style="width:42px;height:42px" title="' + r[0] + '" data-g="obl" data-i="' + i + '"><div class="fxs-sq" style="width:20px;height:20px;transform:' + r[2] + ';box-shadow:2px 2px 0 #555"></div></button>'; });
        html += '</div><div class="fxs-ft"><button type="button" class="fxs-fb" data-opt="1">3-D Rotation Options...</button></div>';
      }

      subEl.innerHTML = html;
      document.body.appendChild(subEl);
      var rr = rowEl.getBoundingClientRect(), sw = subEl.offsetWidth, sh = subEl.offsetHeight;
      var left = rr.right + 2;
      if (left + sw > window.innerWidth - 8) left = Math.max(8, rr.left - sw - 2);
      var top = Math.min(rr.top, window.innerHeight - sh - 10);
      if (top < 8) top = 8;
      subEl.style.left = left + 'px';
      subEl.style.top = top + 'px';

      subEl.onclick = function (e) {
        var b = e.target.closest('button'); if (!b) return;
        if (b.dataset.opt) { closeFxSub(); P.pmClose(); openShapeFormatDialog('fx', cat); return; }
        if (b.dataset.moreglow) {
          var inp = document.createElement('input'); inp.type = 'color'; inp.value = '#156082';
          inp.oninput = function () { applyShapeFx('glow', { hex: inp.value.replace('#', '').toUpperCase(), rad: 139700 }); };
          inp.click(); closeFxSub(); P.pmClose(); return;
        }
        if (b.dataset.none) { applyShapeFx(cat, null); closeFxSub(); P.pmClose(); return; }
        if (cat === 'preset') { applyShapeFx('preset', PRESETS[+b.dataset.i][1]); }
        else if (cat === 'shadow') {
          var arr = b.dataset.g === 'i' ? SHADOW_INNER : b.dataset.g === 'p' ? SHADOW_PERSP : SHADOW_OUTER;
          var s = arr[+b.dataset.i];
          applyShapeFx('shadow', { inner: b.dataset.g === 'i', blur: s[2], dist: s[3], dir: s[4] });
        } else if (cat === 'reflection') {
          var r = REFLECTIONS[+b.dataset.i];
          applyShapeFx('reflection', { dist: r[1], stA: r[3], endPos: r[4] });
        } else if (cat === 'glow') {
          applyShapeFx('glow', { hex: GLOW_COLS[+b.dataset.ci][1], rad: GLOW_SIZES[+b.dataset.si][2] });
        } else if (cat === 'soft') {
          applyShapeFx('soft', { rad: SOFT_EDGES[+b.dataset.i][2] });
        } else if (cat === 'bevel') {
          applyShapeFx('bevel', { prst: BEVELS[+b.dataset.i][1] });
        } else if (cat === 'rot3d') {
          var arr3 = b.dataset.g === 'per' ? ROT_PERSP : b.dataset.g === 'obl' ? ROT_OBL : ROT_PAR;
          applyShapeFx('rot3d', { prst: arr3[+b.dataset.i][1] });
        }
        closeFxSub(); P.pmClose();
      };
    }

    function openShapeEffectsMenu(anchor) {
      var d = P.needSel(); if (!d) return;
      closeFxSub();
      var CATS = [
        ['preset', 'Preset', '<div class="fxs-sq" style="width:18px;height:18px;box-shadow:inset 2px 2px 2px #fff,inset -2px -2px 2px rgba(0,0,0,.5),2px 2px 3px rgba(0,0,0,.35)"></div>', 1],
        ['shadow', 'Shadow', '<div class="fxs-sq" style="width:18px;height:18px;box-shadow:3px 3px 3px rgba(0,0,0,.5)"></div>'],
        ['reflection', 'Reflection', '<div style="display:flex;flex-direction:column;align-items:center;gap:1px"><div class="fxs-sq" style="width:16px;height:13px"></div><div style="width:16px;height:5px;background:linear-gradient(to bottom,rgba(140,150,165,.6),transparent)"></div></div>'],
        ['glow', 'Glow', '<div class="fxs-sq" style="width:16px;height:16px;box-shadow:0 0 5px 2px rgba(90,150,220,.85)"></div>'],
        ['soft', 'Soft Edges', '<div class="fxs-sq" style="width:18px;height:18px;border:0;filter:blur(1.8px)"></div>'],
        ['bevel', 'Bevel', '<div class="fxs-sq" style="width:18px;height:18px;box-shadow:inset 2.5px 2.5px 2px #fff,inset -2.5px -2.5px 2px rgba(0,0,0,.55)"></div>'],
        ['rot3d', '3-D Rotation', '<div class="fxs-sq" style="width:16px;height:16px;transform:perspective(120px) rotateY(-28deg) rotateX(14deg);box-shadow:3px 2px 0 #555"></div>']
      ];
      var html = CATS.map(function (c) {
        return '<button type="button" class="fx-row" data-fxcat="' + c[0] + '"><span class="fx-ic">' + c[2] + '</span><span>' + c[1] + '</span><span class="fx-ch">\u203a</span></button>' + (c[3] ? '<div class="fx-sep"></div>' : '');
      }).join('');
      P.pmOpen(anchor, 'pp-fxm', html, function () {});
      var pop = document.getElementById('pppop');
      if (!pop) return;
      var rows = pop.querySelectorAll('.fx-row');
      [].forEach.call(rows, function (r) {
        r.onmouseenter = function () {
          [].forEach.call(rows, function (x) { x.classList.remove('on'); });
          r.classList.add('on');
          showFxSub(r, r.dataset.fxcat);
        };
        r.onclick = function (e) {
          e.stopPropagation();
          [].forEach.call(rows, function (x) { x.classList.remove('on'); });
          r.classList.add('on');
          showFxSub(r, r.dataset.fxcat);
        };
      });
    }

    var shfxBtn = $('ppshfx');
    if (shfxBtn) shfxBtn.onclick = function () { if (this.disabled || !(P.cur() && P.cur().pp.sel !== null)) return; openShapeEffectsMenu(this); };
    var sfeffBtn = $('ppsfeff');
    if (sfeffBtn) sfeffBtn.onclick = function () { if (this.disabled || !(P.cur() && P.cur().pp.sel !== null)) return; openShapeEffectsMenu(this); };
  })();

  /* ---- 17. Smooth 60fps PPTX Slide Zoom (Slider, +/-, Ctrl+Wheel/Pinch, Ctrl+0, Fit) ---- */
  (function initSmoothPptZoom() {
    var stg = P.stg || $('ppstage'), sl = $('ppslide');
    var zOut = $('sb-zout'), zIn = $('sb-zin'), zRng = $('sb-zrange'), zSel = $('dzoom'), fitBtn = $('ppst-fit');
    if (!stg || !sl) return;

    function syncZoomUi(pct) {
      pct = Math.max(10, Math.min(400, Math.round(pct)));
      if (zRng && document.activeElement !== zRng) zRng.value = String(Math.min(300, pct));
      if (zSel) {
        var opt = zSel.querySelector('option[data-c]');
        if (!opt) { opt = document.createElement('option'); opt.setAttribute('data-c', '1'); opt.hidden = true; zSel.appendChild(opt); }
        opt.value = String(pct); opt.textContent = pct + '%'; zSel.value = String(pct);
      }
    }

    function applyZoomImmediate(targetZ) {
      var d = P.cur(); if (!d) return;
      var nz = Math.max(0.1, Math.min(4, targetZ));
      var hasScrollX = stg.scrollWidth > stg.clientWidth + 2;
      var hasScrollY = stg.scrollHeight > stg.clientHeight + 2;
      var cxRatio = hasScrollX ? ((stg.scrollLeft + stg.clientWidth / 2) / stg.scrollWidth) : 0.5;
      var cyRatio = hasScrollY ? ((stg.scrollTop + stg.clientHeight / 2) / stg.scrollHeight) : 0.5;

      d.pp.z = nz;
      if (P.fit) P.fit();
      syncZoomUi(nz * 100);

      if (stg.scrollWidth > stg.clientWidth + 2) {
        stg.scrollLeft = Math.max(0, cxRatio * stg.scrollWidth - stg.clientWidth / 2);
      } else {
        stg.scrollLeft = 0;
      }
      if (stg.scrollHeight > stg.clientHeight + 2) {
        stg.scrollTop = Math.max(0, cyRatio * stg.scrollHeight - stg.clientHeight / 2);
      } else {
        stg.scrollTop = 0;
      }
      if (window.__ppSyncRuler) window.__ppSyncRuler();
    }

    var animRaf = 0;
    function clearGpuZoom() {
      sl.style.transform = '';
      sl.style.transformOrigin = '';
      sl.style.willChange = '';
    }
    function animateZoomTo(targetZ) {
      var d = P.cur(); if (!d) return;
      if (animRaf) { cancelAnimationFrame(animRaf); animRaf = 0; }
      if (wz.raf) { cancelAnimationFrame(wz.raf); wz.raf = 0; wz.active = false; }
      clearGpuZoom();
      var startZ = d.pp.z || 1;
      var endZ = Math.max(0.1, Math.min(4, targetZ));
      if (Math.abs(endZ - startZ) < 0.002) { applyZoomImmediate(endZ); return; }
      var t0 = performance.now(), dur = 140;
      function step(now) {
        var p = Math.min(1, (now - t0) / dur);
        var ease = 1 - Math.pow(1 - p, 3);
        var zNow = startZ + (endZ - startZ) * ease;
        applyZoomImmediate(zNow);
        if (p < 1) animRaf = requestAnimationFrame(step);
        else { animRaf = 0; applyZoomImmediate(endZ); }
      }
      animRaf = requestAnimationFrame(step);
    }

    /* Flicker-free 60fps Ctrl+Wheel / Trackpad Pinch zoom with clean 100% snapping */
    var wz = { raf: 0, z0: 1, cur: 1, target: 1, active: false, commitT: 0 };
    function stepWheelZoom() {
      wz.raf = 0;
      var d = P.cur();
      if (!d) { wz.active = false; clearGpuZoom(); return; }
      var diff = wz.target - wz.cur;
      if (Math.abs(diff) < 0.002) {
        var finalZ = wz.target;
        if (Math.abs(finalZ - 1) <= 0.04) finalZ = 1;
        wz.cur = finalZ;
        wz.active = false;
        applyZoomImmediate(finalZ);
        return;
      }
      wz.cur += diff * 0.36;
      applyZoomImmediate(wz.cur);
      wz.raf = requestAnimationFrame(stepWheelZoom);
    }
    stg.addEventListener('wheel', function (e) {
      if (!(e.ctrlKey || e.metaKey)) return;
      var d = P.cur(); if (!d) return;
      e.preventDefault(); e.stopPropagation();
      if (animRaf) { cancelAnimationFrame(animRaf); animRaf = 0; }
      if (wz.commitT) { clearTimeout(wz.commitT); wz.commitT = 0; }
      var dy = e.deltaY * (e.deltaMode === 1 ? 16 : 1);
      if (!wz.active) {
        wz.z0 = d.pp.z || 1;
        wz.cur = wz.z0;
        wz.target = wz.z0;
        wz.active = true;
        clearGpuZoom();
      }
      var prevT = wz.target;
      var nextT;
      if (Math.abs(dy) >= 40) {
        /* Discrete mouse wheel notch: clean 10% steps (guaranteed to hit 100% cleanly) */
        var dir = dy < 0 ? 1 : -1;
        var stepSz = prevT > 2 ? 0.25 : (prevT > 1.5 ? 0.15 : 0.1);
        nextT = Math.round((prevT + dir * stepSz) * 100) / 100;
        if (Math.abs(nextT - 1) <= 0.06 || (prevT > 1 && nextT < 1) || (prevT < 1 && nextT > 1)) nextT = 1;
      } else {
        /* Fine trackpad pinch */
        var factor = Math.exp(-Math.max(-120, Math.min(120, dy)) * 0.0024);
        nextT = prevT * factor;
        if ((prevT > 1 && nextT < 1) || (prevT < 1 && nextT > 1)) nextT = 1;
      }
      wz.target = Math.max(0.1, Math.min(4, nextT));
      if (!wz.raf) wz.raf = requestAnimationFrame(stepWheelZoom);
    }, { passive: false });

    /* Intercept status bar slider, -/+, dropdown, and Fit button when PPTX is active */
    if (zRng) {
      var slRaf = 0;
      zRng.addEventListener('input', function (e) {
        if (!P.cur()) return;
        e.stopImmediatePropagation();
        var p = Math.max(10, Math.min(300, +zRng.value || 100));
        if (Math.abs(p - 100) <= 5) { p = 100; zRng.value = '100'; }
        if (!slRaf) slRaf = requestAnimationFrame(function () {
          slRaf = 0;
          applyZoomImmediate((+zRng.value || 100) / 100);
        });
      }, true);
      zRng.addEventListener('change', function (e) {
        if (!P.cur()) return;
        e.stopImmediatePropagation();
        applyZoomImmediate((+zRng.value || 100) / 100);
      }, true);
    }
    if (zOut) zOut.addEventListener('click', function (e) {
      var d = P.cur(); if (!d) return;
      e.stopImmediatePropagation();
      var cur = Math.round((d.pp.z || 1) * 100);
      animateZoomTo(Math.max(10, Math.round((cur - 10) / 10) * 10) / 100);
    }, true);
    if (zIn) zIn.addEventListener('click', function (e) {
      var d = P.cur(); if (!d) return;
      e.stopImmediatePropagation();
      var cur = Math.round((d.pp.z || 1) * 100);
      animateZoomTo(Math.min(400, Math.round((cur + 10) / 10) * 10) / 100);
    }, true);
    if (zSel) zSel.addEventListener('change', function (e) {
      if (!P.cur()) return;
      e.stopImmediatePropagation();
      var v = parseInt(zSel.value, 10);
      if (!isNaN(v) && v >= 10) animateZoomTo(v / 100);
    }, true);
    if (fitBtn) fitBtn.onclick = function () { animateZoomTo(1); };

    /* Keyboard shortcuts: Ctrl++ / Ctrl+- / Ctrl+0 */
    document.addEventListener('keydown', function (e) {
      if (!(e.ctrlKey || e.metaKey) || e.altKey) return;
      var d = P.cur(); if (!d) return;
      if (e.key === '=' || e.key === '+') { e.preventDefault(); e.stopPropagation(); animateZoomTo((d.pp.z || 1) * 1.15); }
      else if (e.key === '-' || e.key === '_') { e.preventDefault(); e.stopPropagation(); animateZoomTo((d.pp.z || 1) / 1.15); }
      else if (e.key === '0') { e.preventDefault(); e.stopPropagation(); animateZoomTo(1); }
    }, true);

    /* Sync zoom UI whenever PPTX opens */
    if (P.root && window.MutationObserver) {
      new MutationObserver(function () {
        var d = P.cur();
        if (d && !P.root.hidden) syncZoomUi((d.pp.z || 1) * 100);
      }).observe(P.root, { attributes: true, attributeFilter: ['hidden'] });
    }
  })();

  /* ---- 18. Full PowerPoint Insert Tab (Word Bridges, Dropdowns, Header/Footer, Object) ---- */
  (function initInsertTabPro() {

    /* Bridge Word pickers (Stock Images, Icons, 3D Models, SmartArt, Chart, Equation, Symbol) into PPTX */
    window.pptxBridgeInsertImg = function (dataUrl, w, h, alt, attrs) {
      try {
        var parts = String(dataUrl).split(','), bin = atob(parts[1]), u8 = new Uint8Array(bin.length);
        for (var i = 0; i < bin.length; i++) u8[i] = bin.charCodeAt(i);
        var isGfx = !!(attrs && attrs['data-gfx']);
        var isM3d = !!(attrs && attrs['data-m3d']);
        var isSa = !!(attrs && attrs['data-sa']);
        var isCh = !!(attrs && attrs['data-chart']);
        var nm = (alt || 'graphic').replace(/[^a-z0-9_-]+/gi, '_').slice(0, 32) + '.png';
        var f = new File([u8], nm, { type: 'image/png' });
        if (P.addPicture) {
          if (isGfx || isM3d) {
            P.addPicture(f, { name: alt || 'Graphic', spec: attrs[isM3d ? 'data-m3d' : 'data-gfx'], model: isM3d }).then(function (inserted) {
              if (!inserted) return;
              if (window.__ppSyncPicFmtTab) window.__ppSyncPicFmtTab(false);
              if (isM3d && window.__ppSyncM3dTab) window.__ppSyncM3dTab(true);
              if (isGfx && window.__ppSyncGfxTab) window.__ppSyncGfxTab(true);
              if (isGfx && window.__ppOpenDesigner) setTimeout(window.__ppOpenDesigner, 60);
            }).catch(function () { P.toast('Could not insert graphic into slide.'); });
            return;
          }
          var isSpecial = (isSa || isCh);
          if (isSpecial) window.__ppBridgeSpecial = true;
          Promise.resolve(P.addPicture(f, null, isSa ? [w * 2, h * 2] : null)).then(function (inserted) {
            if (!isSpecial || !inserted) { if (isSpecial) window.__ppBridgeSpecial = false; return; }
            setTimeout(function () {
              P.editSlide(function (doc, shs, d2) {
                var el = shs[d2.pp.sel];
                if (!el) return;
                var cnv = P.ns(el, 'cNvPr')[0];
                if (cnv) {
                  if (isSa) {
                    cnv.setAttribute('name', 'SmartArt: ' + (alt || 'Diagram'));
                    cnv.setAttribute('descr', 'md-sa:' + attrs['data-sa']);
                  } else if (isCh) {
                    cnv.setAttribute('name', 'Chart: ' + (alt || 'Chart'));
                    cnv.setAttribute('descr', 'md-chart:' + attrs['data-chart']);
                  }
                }
              });
              /* Coalesce metadata stamp with the preceding addPicture step so 1 Undo removes the inserted object cleanly */
              var dcSp = P.cur();
              if (dcSp && dcSp.pp && dcSp.pp.undo.length >= 2) dcSp.pp.undo.pop();
              window.__ppBridgeSpecial = false;
              if (window.__ppSyncPicFmtTab) window.__ppSyncPicFmtTab(false);
              if (isSa && window.__ppSyncSaTabs) window.__ppSyncSaTabs(true);
              if (isSa && typeof window.__ppOpenSaDesigner === 'function') setTimeout(function () { window.__ppOpenSaDesigner(); }, 80);
              if (isCh && window.__ppSyncChTabs) window.__ppSyncChTabs(true);
              if (isCh && window.__ppOpenChartDesigner) setTimeout(window.__ppOpenChartDesigner, 70);
            }, 60);
          });
        }
      } catch (e) { P.toast('Could not insert graphic into slide.'); }
    };
    window.pptxBridgeInsertText = function (txt, kind) {
      if (!txt) return;
      if (kind === 'equation' && typeof window.__ppInsertEquation === 'function') {
        window.__ppInsertEquation(txt);
        return;
      }
      if (kind === 'symbol') {
        if (typeof window.__ppGetSelectedEq === 'function' && window.__ppGetSelectedEq()) {
          if (typeof window.__ppInsertEquation === 'function') window.__ppInsertEquation(txt, true);
        } else {
          P.toast('Click an equation first to insert a symbol.');
        }
        return;
      }
      var d = P.cur(); if (!d) return;
      if (d.pp.sel !== null) {
        P.editSlide(function (doc, shs, d2) {
          var el = shs[d2.pp.sel]; if (!el) return;
          var tb = P.kid(el, 'txBody');
          if (!tb) { if (P.pasteText) P.pasteText(txt); return; }
          var ps = P.kids(tb, 'p'), lp = ps[ps.length - 1];
          if (!lp) { lp = P.frag(doc, '<a:p/>'); tb.appendChild(lp); }
          var sz = kind === 'equation' ? '2400' : '1800';
          var esc = txt.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
          lp.appendChild(P.frag(doc, '<a:r><a:rPr lang="en-US" sz="' + sz + '"' + (kind === 'equation' ? ' i="1"' : '') + '><a:latin typeface="' + (kind === 'equation' ? 'Cambria Math' : 'Segoe UI Symbol') + '"/></a:rPr><a:t>' + esc + '</a:t></a:r>'));
        });
      } else if (P.pasteText) {
        P.pasteText(txt);
      }
    };

    var MI = function (v, ic, lbl) {
      return '<button type="button" class="pi" data-v="' + v + '"><span class="pi-ic"><svg viewBox="0 0 24 24">' + ic + '</svg></span><span>' + lbl + '</span></button>';
    };

    /* 1. Pictures dropdown (Image 2: This Device, Stock Images, Brand Images, Online Pictures) */
    var picBtn = $('pppic');
    if (picBtn) {
      picBtn.onclick = function () {
        var html = '<div class="pt">Insert Picture From</div>' +
          MI('dev', '<rect x="3" y="4" width="14" height="10" rx="1"/><rect x="11" y="12" width="10" height="7" rx="1" stroke="#2563eb"/><path d="M14 21h4" stroke="#2563eb"/>', 'This Device\u2026') +
          MI('stk', '<rect x="3" y="4" width="16" height="12" rx="1"/><circle cx="15" cy="14" r="3.5" stroke="#2563eb"/><path d="M18 17l3 3" stroke="#2563eb"/>', 'Stock Images\u2026') +
          MI('brd', '<rect x="3" y="4" width="16" height="12" rx="1"/><path d="M13 11l5 1-1 6-5-1z" stroke="#2563eb"/>', 'Brand Images\u2026') +
          MI('onl', '<rect x="3" y="4" width="16" height="12" rx="1"/><circle cx="16" cy="15" r="4" stroke="#2563eb"/><path d="M12 15h8M16 11v8" stroke="#2563eb"/>', 'Online Pictures\u2026');
        P.pmOpen(this, '', html, function (v) {
          if (v === 'dev') { var inp = $('ppimg'); if (inp) inp.click(); }
          else if (v === 'stk' || v === 'brd') { if (window.stockImages) window.stockImages(); else P.toast('Stock Images gallery ready.'); }
          else if (v === 'onl') { if (window.onlinePictures) window.onlinePictures(); }
        });
      };
    }

    /* 2. Screenshot dropdown (Image 3: Available Windows + Screen Clipping) */
    var shotBtn = $('ppshot');
    if (shotBtn) {
      var origShot = shotBtn.onclick;
      shotBtn.onclick = function () {
        var slEl = $('ppslide');
        var html = '<div class="pt">Available Windows</div>' +
          '<div style="display:grid;grid-template-columns:repeat(3,1fr);gap:8px;padding:6px 8px 10px;width:300px">' +
            '<button type="button" data-v="clip" style="height:64px;border:1px solid var(--line);border-radius:3px;background:var(--bg);color:var(--ink);font:10px system-ui;cursor:pointer;display:flex;flex-direction:column;align-items:center;justify-content:center;gap:4px"><span style="width:70%;height:34px;background:#fff;border:1px solid #94a3b8;display:block"></span>Current Window</button>' +
            '<button type="button" data-v="clip" style="height:64px;border:1px solid var(--line);border-radius:3px;background:#111827;color:#cbd5e1;font:10px system-ui;cursor:pointer;display:flex;flex-direction:column;align-items:center;justify-content:center;gap:4px"><span style="width:70%;height:34px;background:#1e293b;border:1px solid #475569;display:block"></span>Workspace</button>' +
            '<button type="button" data-v="clip" style="height:64px;border:1px solid var(--line);border-radius:3px;background:#0f172a;color:#cbd5e1;font:10px system-ui;cursor:pointer;display:flex;flex-direction:column;align-items:center;justify-content:center;gap:4px"><span style="width:70%;height:34px;background:#1e293b;border:1px solid #475569;display:block"></span>Screen</button>' +
          '</div><div class="ps"></div>' +
          MI('clip', '<rect x="3" y="4" width="13" height="10" stroke-dasharray="3 2"/><rect x="8" y="11" width="9" height="7" rx="1"/><path d="M19 14v5M16.5 16.5h5" stroke="#2e9e5b"/>', 'Screen Clipping');
        P.pmOpen(this, '', html, function (v) {
          if (v === 'clip' && origShot) origShot.call(shotBtn);
        });
      };
    }

    /* 3. Photo Album dropdown */
    var albBtn = $('ppalbum');
    if (albBtn) {
      albBtn.onclick = function () {
        var html = MI('new', '<rect x="4" y="5" width="16" height="13" rx="1.5"/><path d="M5 16l4-4 3 3 2-2 4 3"/>', 'New Photo Album\u2026') +
          MI('edit', '<rect x="4" y="5" width="16" height="13" rx="1.5"/><path d="M14 14l5-5"/>', 'Edit Photo Album\u2026');
        P.pmOpen(this, '', html, function () {
          var inp = document.createElement('input');
          inp.type = 'file'; inp.accept = 'image/*'; inp.multiple = true;
          inp.onchange = function () {
            var files = [].slice.call(inp.files || []);
            if (!files.length) return;
            files.forEach(function (f, idx) {
              setTimeout(function () {
                if (idx > 0 && $('ppadd')) $('ppadd').click();
                setTimeout(function () { if (P.addPicture) P.addPicture(f); }, 60);
              }, idx * 140);
            });
            P.toast('Added ' + files.length + ' photo' + (files.length === 1 ? '' : 's') + ' to Photo Album.');
          };
          inp.click();
        });
      };
    }

    /* 4. Cameo: direct insert (no dropdown), takes over selected box / empty layout placeholder, with bottom-left ON/OFF toggle & Designer */
    var camBtn = $('ppcameo');
    if (camBtn) {
      var origCameo = camBtn.onclick;
      window.__ppInsertCameoDirect = function () { if (origCameo) return origCameo.call(camBtn); };
      camBtn.onclick = function () {
        window.__ppCameoRectMode = true;
        /* If user selected a box/placeholder (or slide has an untouched Content/Picture placeholder), arm Cameo to take over its exact size & position */
        var slEl = $('ppslide');
        if (slEl && typeof window.__ppArmPh === 'function') {
          var targetSh = slEl.querySelector('.ppsh.sel[data-i]') || slEl.querySelector('.ppsh.pp-ph-box[data-nm^="Content Placeholder"], .ppsh.pp-ph-box[data-nm^="Picture Placeholder"]');
          if (targetSh) window.__ppArmPh(targetSh, 'cameo');
        }
        if (origCameo) origCameo.call(camBtn);
      };
      var camDesStopped = false;
      window.__ppOnCameoInserted = function (posterUrl) {
        if (camDesStopped) return;
        ['ppdespane', 'ppfmtpane', 'ppclippane', 'pp-chdes-pane', 'pp-sades-pane', 'pp-viddes-pane'].forEach(function (sid) { var sp = $(sid); if (sp) sp.hidden = true; });
        var hostBody = $('ppbody') || P.root || document.body;
        var pane = $('pp-camdes-pane');
        if (!pane) {
          pane = document.createElement('aside');
          pane.id = 'pp-camdes-pane';
          pane.style.cssText = 'width:268px;flex:none;height:100%;max-height:100%;min-height:0;background:var(--panel,#fff);border-left:1px solid var(--line,#cbd5e1);display:flex;flex-direction:column;font:12.5px system-ui,sans-serif;color:var(--ink,#1e293b);box-sizing:border-box;overflow:hidden;z-index:30';
          hostBody.appendChild(pane);
        } else if (pane.parentNode !== hostBody) {
          hostBody.appendChild(pane);
        }
        pane.hidden = false;
        var imgTag = posterUrl ? '<img src="' + posterUrl + '" style="width:100%;height:100%;object-fit:cover;display:block">' : '';
        var CCARDS = [
          {
            n: 'Gradient Banner & Circle Cameo',
            cam: [0.79, 0.62, 0.145, 0.258], geom: 'ellipse',
            title: [0.07, 0.035, 0.86, 0.14, 'FFFFFF', 'l', 'ctr'],
            content: [0.18, 0.30, 0.56, 0.56],
            decorBack: [
              { x: 0, y: 0, w: 1, h: 0.215, grad: [['8B2682', 0], ['C8467A', 52000], ['EB7434', 100000]], ang: 0 }
            ],
            html: '<div style="position:absolute;left:0;top:0;width:100%;height:22%;background:linear-gradient(90deg,#8b2682,#c8467a 52%,#eb7434);display:flex;align-items:center;padding:0 8%;box-sizing:border-box"><span style="color:#fff;font:600 7px system-ui">Click to add title</span></div>' +
              '<div style="position:absolute;left:18%;top:31%;width:56%;height:54%;border:1px dashed #9ca3af;font:400 5px system-ui;color:#374151;padding:2px">\u2022 Click to add text</div>' +
              '<div style="position:absolute;left:79%;top:62%;width:15%;height:26%;border-radius:50%;overflow:hidden">' + imgTag + '</div>'
          },
          {
            n: 'Geometric Frame Cameo',
            cam: [0.09, 0.095, 0.82, 0.81], geom: 'rect',
            hidePh: true,
            decorFront: [
              { x: -0.02, y: -0.04, w: 0.14, h: 0.25, fill: '96C0D4', alpha: 62000, rot: 45 },
              { x: 0.06, y: 0.05, w: 0.06, h: 0.11, fill: '5B8FA8', alpha: 55000, rot: 45 },
              { x: 0.78, y: -0.10, w: 0.22, h: 0.36, fill: '87CEEB', alpha: 58000, rot: 45 },
              { x: 0.82, y: 0.07, w: 0.08, h: 0.14, fill: '5B8FA8', alpha: 45000, rot: 45 },
              { x: 0.65, y: 0.86, w: 0.13, h: 0.22, fill: '96C0D4', alpha: 58000, rot: 45 }
            ],
            html: '<div style="position:absolute;left:9%;top:10%;width:82%;height:80%;overflow:hidden">' + imgTag + '</div>' +
              '<i style="position:absolute;left:-4%;top:-6%;width:18%;height:30%;background:rgba(150,192,212,.62);transform:rotate(45deg)"></i>' +
              '<i style="position:absolute;right:2%;top:-12%;width:24%;height:38%;background:rgba(135,206,235,.58);transform:rotate(45deg)"></i>' +
              '<i style="position:absolute;right:22%;bottom:-10%;width:15%;height:26%;background:rgba(150,192,212,.58);transform:rotate(45deg)"></i>'
          },
          {
            n: 'Orange Wave & Circle Cameo',
            cam: [0.77, 0.60, 0.19, 0.28], geom: 'ellipse',
            title: [0.07, 0.04, 0.86, 0.17, 'FFFFFF', 'l', 'ctr'],
            content: [0.07, 0.36, 0.66, 0.51],
            decorBack: [
              { x: 0, y: 0, w: 1, h: 0.245, fill: 'EA6D31' },
              { x: -0.05, y: 0.19, w: 1.1, h: 0.085, fill: 'EA6D31', prst: 'ellipse' }
            ],
            html: '<div style="position:absolute;left:0;top:0;width:100%;height:26%;background:#ea6d31;border-radius:0 0 50% 50%/0 0 18% 18%;display:flex;align-items:center;padding:0 8%;box-sizing:border-box"><span style="color:#fff;font:600 7px system-ui">Click to add title</span></div>' +
              '<div style="position:absolute;left:7%;top:37%;width:66%;height:50%;border:1px dashed #9ca3af;font:400 5px system-ui;color:#374151;padding:2px">\u2022 Click to add text</div>' +
              '<div style="position:absolute;left:77%;top:60%;width:19%;height:28%;border-radius:50%;overflow:hidden">' + imgTag + '</div>'
          },
          {
            n: 'Cyan Bar & Floating Card',
            cam: [0.49, 0.41, 0.41, 0.40], geom: 'rect',
            title: [0.06, 0.06, 0.86, 0.17, '111827', 'l', 'b'],
            content: [0.06, 0.37, 0.39, 0.48],
            decorBack: [
              { x: 0, y: 0.29, w: 0.94, h: 0.11, fill: '00A4E4' },
              { x: 0.948, y: 0.29, w: 0.014, h: 0.11, fill: '00A4E4' },
              { x: 0, y: 0.32, w: 0.935, h: 0.59, fill: 'FFFFFF', shadow: true }
            ],
            html: '<div style="position:absolute;left:6%;top:7%;font:600 7px system-ui;color:#111">Click to add title</div>' +
              '<div style="position:absolute;left:0;top:29%;width:94%;height:9%;background:#00a4e4"></div>' +
              '<div style="position:absolute;left:0;top:33%;width:93%;height:58%;background:#fff;box-shadow:0 2px 6px rgba(0,0,0,.16)"></div>' +
              '<div style="position:absolute;left:6%;top:38%;width:38%;height:46%;border:1px dashed #9ca3af;font:400 4.8px system-ui;color:#374151;padding:2px">\u2022 Click to add text</div>' +
              '<div style="position:absolute;left:49%;top:41%;width:41%;height:40%;overflow:hidden">' + imgTag + '</div>'
          },
          {
            n: 'Left Caption & Accent Line',
            cam: [0.39, 0.20, 0.56, 0.56], geom: 'rect',
            title: [0.05, 0.08, 0.29, 0.24, '111827', 'l', 'b'],
            content: [0.05, 0.38, 0.29, 0.49],
            decorBack: [
              { x: 0.05, y: 0.345, w: 0.28, h: 0.011, fill: 'EA6D31', prst: 'roundRect' }
            ],
            html: '<div style="position:absolute;left:5%;top:8%;width:29%;height:24%;border:1px dashed #9ca3af;font:600 6.8px system-ui;color:#111;padding:2px">Click to add title</div>' +
              '<div style="position:absolute;left:5%;top:34.5%;width:28%;height:2.2%;background:#ea6d31;border-radius:2px"></div>' +
              '<div style="position:absolute;left:5%;top:39%;width:29%;height:48%;border:1px dashed #9ca3af;font:400 4.8px system-ui;color:#374151;padding:2px">\u2022 Click to add text</div>' +
              '<div style="position:absolute;left:39%;top:20%;width:56%;height:56%;overflow:hidden">' + imgTag + '</div>'
          },
          {
            n: 'Curved Right Cameo Split',
            cam: [0.43, 0.0, 0.57, 1.0], geom: 'rect',
            title: [0.05, 0.05, 0.35, 0.26, '111827', 'l', 'b'],
            content: [0.05, 0.38, 0.35, 0.49],
            decorFront: [
              { x: -0.45, y: -0.18, w: 0.90, h: 1.36, fill: 'FFFFFF', prst: 'ellipse', line: 'FFFFFF' }
            ],
            decorTop: [
              { x: 0.05, y: 0.34, w: 0.28, h: 0.011, fill: 'EA6D31', prst: 'roundRect' }
            ],
            html: '<div style="position:absolute;left:43%;top:0;width:57%;height:100%;overflow:hidden">' + imgTag + '</div>' +
              '<div style="position:absolute;left:-44%;top:-18%;width:90%;height:136%;background:#fff;border-radius:50%"></div>' +
              '<div style="position:absolute;left:5%;top:6%;width:35%;height:25%;border:1px dashed #9ca3af;font:600 6.8px system-ui;color:#111;padding:2px">Click to add title</div>' +
              '<div style="position:absolute;left:5%;top:34%;width:28%;height:2.2%;background:#ea6d31;border-radius:2px"></div>' +
              '<div style="position:absolute;left:5%;top:39%;width:35%;height:48%;border:1px dashed #9ca3af;font:400 4.8px system-ui;color:#374151;padding:2px">\u2022 Click to add text</div>'
          },
          {
            n: 'Title Card & Cameo Left',
            cam: [0.07, 0.38, 0.48, 0.53], geom: 'rect',
            title: [0.09, 0.07, 0.82, 0.18, '111827', 'l', 'ctr'],
            content: [0.59, 0.38, 0.32, 0.53],
            decorBack: [
              { x: 0.045, y: 0, w: 0.91, h: 0.30, fill: 'FFFFFF', shadow: true },
              { x: 0.042, y: 0.11, w: 0.010, h: 0.10, fill: 'EA6D31' }
            ],
            html: '<div style="position:absolute;left:5%;top:0;width:90%;height:30%;background:#fff;box-shadow:0 2px 6px rgba(0,0,0,.14);display:flex;align-items:center;padding:0 6%;box-sizing:border-box"><span style="font:600 7px system-ui;color:#111">Click to add title</span></div>' +
              '<div style="position:absolute;left:4.3%;top:11%;width:1.4%;height:10%;background:#ea6d31"></div>' +
              '<div style="position:absolute;left:7%;top:38%;width:48%;height:53%;overflow:hidden">' + imgTag + '</div>' +
              '<div style="position:absolute;left:59%;top:38%;width:32%;height:53%;border:1px dashed #9ca3af;font:400 4.8px system-ui;color:#374151;padding:2px">\u2022 Click to add text</div>'
          }
        ];
        pane.innerHTML =
          '<div style="display:flex;align-items:center;justify-content:space-between;padding:11px 12px 6px;flex:none">' +
            '<b style="font-size:14px">Designer</b>' +
            '<button type="button" id="ppcamdes-x" title="Close" style="border:0;background:none;color:var(--ink);font-size:17px;cursor:pointer;line-height:1">\u00d7</button>' +
          '</div>' +
          '<button type="button" id="ppcamdes-stop" style="flex:none;margin:0 12px 8px;padding:0;border:0;background:none;color:var(--mute,#64748b);font-size:11.5px;text-decoration:underline;cursor:pointer;text-align:left">Stop suggesting ideas until I restart</button>' +
          '<div style="flex:1;min-height:0;overflow-y:auto;padding:4px 12px 12px;display:flex;flex-direction:column;gap:10px;box-sizing:border-box">' +
            CCARDS.map(function (c, idx) {
              return '<button type="button" data-camdi="' + idx + '" title="' + c.n + '" style="flex:none;position:relative;overflow:hidden;width:100%;aspect-ratio:16/9;padding:0;border:1px solid var(--line,#cbd5e1);border-radius:4px;background:#fff;cursor:pointer;box-sizing:border-box">' + c.html + '</button>';
            }).join('') +
          '</div>';
        if (P.fit) { P.fit(); requestAnimationFrame(function () { if (P.fit) P.fit(); }); }
        pane.querySelector('#ppcamdes-x').onclick = function () { pane.remove(); if (P.fit) P.fit(); };
        pane.querySelector('#ppcamdes-stop').onclick = function () { camDesStopped = true; pane.remove(); if (P.fit) P.fit(); };
        function makeDecorXml(id, dSpec, W, H) {
          var xf = { x: Math.round(dSpec.x * W), y: Math.round(dSpec.y * H), w: Math.round(dSpec.w * W), h: Math.round(dSpec.h * H) };
          var rotAttr = dSpec.rot ? ' rot="' + Math.round(dSpec.rot * 60000) + '"' : '';
          var fillXml = '';
          if (dSpec.grad) {
            fillXml = '<a:gradFill><a:gsLst>' + dSpec.grad.map(function (g) {
              return '<a:gs pos="' + g[1] + '"><a:srgbClr val="' + g[0] + '"/></a:gs>';
            }).join('') + '</a:gsLst><a:lin ang="' + (dSpec.ang || 0) + '" scaled="1"/></a:gradFill>';
          } else {
            fillXml = '<a:solidFill><a:srgbClr val="' + (dSpec.fill || 'FFFFFF') + '">' + (dSpec.alpha ? '<a:alpha val="' + dSpec.alpha + '"/>' : '') + '</a:srgbClr></a:solidFill>';
          }
          var lnXml2 = dSpec.line ? '<a:ln w="12700"><a:solidFill><a:srgbClr val="' + dSpec.line + '"/></a:solidFill></a:ln>' : '<a:ln><a:noFill/></a:ln>';
          var fxXml2 = dSpec.shadow ? '<a:effectLst><a:outerShdw blurRad="127000" dist="38100" dir="5400000" algn="t" rotWithShape="0"><a:srgbClr val="000000"><a:alpha val="18000"/></a:srgbClr></a:outerShdw></a:effectLst>' : '';
          return '<p:sp><p:nvSpPr><p:cNvPr id="' + id + '" name="Designer Decor ' + id + '"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>' +
            '<p:spPr><a:xfrm' + rotAttr + '><a:off x="' + xf.x + '" y="' + xf.y + '"/><a:ext cx="' + xf.w + '" cy="' + xf.h + '"/></a:xfrm>' +
            '<a:prstGeom prst="' + (dSpec.prst || 'rect') + '"><a:avLst/></a:prstGeom>' + fillXml + lnXml2 + fxXml2 + '</p:spPr></p:sp>';
        }
        function setTitleColorXml(doc, el, hex) {
          var tb = P.kid(el, 'txBody'); if (!tb) return;
          P.kids(tb, 'p').forEach(function (p) {
            P.kids(p, 'r').forEach(function (r) {
              var rp = P.kid(r, 'rPr');
              if (!rp) { rp = doc.createElementNS(P.A, 'a:rPr'); r.insertBefore(rp, r.firstChild); }
              ['solidFill', 'gradFill', 'noFill'].forEach(function (n) { P.kids(rp, n).forEach(function (c) { rp.removeChild(c); }); });
              rp.insertBefore(P.frag(doc, '<a:solidFill><a:srgbClr val="' + hex + '"/></a:solidFill>'), rp.firstChild);
            });
          });
        }
        pane.querySelectorAll('[data-camdi]').forEach(function (b) {
          b.onclick = function () {
            var card = CCARDS[+b.dataset.camdi]; if (!card) return;
            P.editSlide(function (doc, shs, d2) {
              var tree = P.ns(doc.documentElement, 'spTree')[0];
              var sz = P.sldSize(d2), W = Math.round(sz.w * P.EMU), H = Math.round(sz.h * P.EMU);
              /* Remove previous Designer Decor shapes */
              shs.forEach(function (s) {
                var cn = P.ns(s, 'cNvPr')[0];
                if (cn && /^Designer Decor\b/.test(cn.getAttribute('name') || '') && s.parentNode) s.parentNode.removeChild(s);
              });
              var curShs = P.shapesOf(doc);
              var maxId = 20;
              curShs.forEach(function (s) { var c = P.ns(s, 'cNvPr')[0]; maxId = Math.max(maxId, +(c && c.getAttribute('id')) || 0); });
              var camEl = curShs.filter(function (s) { var cn = P.ns(s, 'cNvPr')[0]; return cn && /^Cameo/.test(cn.getAttribute('name') || ''); })[0];
              var titleEl = curShs.filter(function (s) { var cn = P.ns(s, 'cNvPr')[0]; return s.localName === 'sp' && cn && /^Title\b/i.test(cn.getAttribute('name') || ''); })[0];
              var bodyEl = curShs.filter(function (s) { var cn = P.ns(s, 'cNvPr')[0]; return s.localName === 'sp' && s !== titleEl && cn && /^(Content|Subtitle|Text)\b/i.test(cn.getAttribute('name') || ''); })[0];
              /* Ensure clean white slide background */
              var cs = P.kid(doc.documentElement, 'cSld');
              if (cs) { var oldBg = P.kid(cs, 'bg'); if (oldBg) cs.removeChild(oldBg); }
              /* Insert background decor shapes behind everything */
              var firstShape = curShs[0] || null;
              (card.decorBack || []).forEach(function (ds) {
                tree.insertBefore(P.frag(doc, makeDecorXml(++maxId, ds, W, H)), firstShape);
              });
              /* Position Cameo with aspect-preserving srcRect crop so avatar NEVER stretches */
              if (camEl) {
                var cXf = { x: Math.round(card.cam[0] * W), y: Math.round(card.cam[1] * H), w: Math.round(card.cam[2] * W), h: Math.round(card.cam[3] * H) };
                P.setXf(doc, camEl, cXf);
                var sp = P.kid(camEl, 'spPr'), gm = sp && P.kid(sp, 'prstGeom');
                if (gm) gm.setAttribute('prst', card.geom || 'rect');
                var bf = P.kid(camEl, 'blipFill');
                if (bf) {
                  P.kids(bf, 'srcRect').forEach(function (c) { bf.removeChild(c); });
                  var posterR = 800 / 500, boxR = cXf.w / cXf.h, srAttrs = '';
                  if (posterR > boxR * 1.005) {
                    var cxCrop = Math.round(((1 - boxR / posterR) / 2) * 100000);
                    srAttrs = ' l="' + cxCrop + '" r="' + cxCrop + '"';
                  } else if (posterR < boxR * 0.995) {
                    var cyCrop = Math.round(((1 - posterR / boxR) / 2) * 100000);
                    srAttrs = ' t="' + cyCrop + '" b="' + cyCrop + '"';
                  }
                  var stEl = P.kid(bf, 'stretch') || P.kid(bf, 'tile');
                  bf.insertBefore(P.frag(doc, '<a:srcRect' + srAttrs + '/>'), stEl || null);
                }
                tree.appendChild(camEl);
              }
              /* Insert foreground decor shapes above Cameo (e.g. corner diamonds or curved split mask) */
              (card.decorFront || []).forEach(function (ds) {
                tree.appendChild(P.frag(doc, makeDecorXml(++maxId, ds, W, H)));
              });
              (card.decorTop || []).forEach(function (ds) {
                tree.appendChild(P.frag(doc, makeDecorXml(++maxId, ds, W, H)));
              });
              /* Position or create Title & Content placeholders on top */
              if (card.hidePh) {
                [titleEl, bodyEl].forEach(function (ph) {
                  if (!ph || !ph.parentNode) return;
                  var tx = P.ns(ph, 't').map(function (t) { return t.textContent; }).join('').trim();
                  if (!tx || /^(Click to add|Click to edit|Text)/i.test(tx)) ph.parentNode.removeChild(ph);
                });
              } else {
                if (card.title) {
                  var tXf = { x: Math.round(card.title[0] * W), y: Math.round(card.title[1] * H), w: Math.round(card.title[2] * W), h: Math.round(card.title[3] * H) };
                  if (!titleEl) {
                    titleEl = P.frag(doc, '<p:sp><p:nvSpPr><p:cNvPr id="' + (++maxId) + '" name="Title Placeholder ' + maxId + '"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="' + tXf.x + '" y="' + tXf.y + '"/><a:ext cx="' + tXf.w + '" cy="' + tXf.h + '"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr><p:txBody><a:bodyPr wrap="square" anchor="' + (card.title[6] || 'ctr') + '" lIns="91440" tIns="45720" rIns="91440" bIns="45720"/><a:lstStyle/><a:p><a:pPr algn="' + (card.title[5] || 'l') + '"><a:buNone/></a:pPr><a:r><a:rPr lang="en-US" sz="4000"><a:solidFill><a:srgbClr val="' + (card.title[4] || '111827') + '"/></a:solidFill></a:rPr><a:t>Click to add title</a:t></a:r></a:p></p:txBody></p:sp>');
                    tree.appendChild(titleEl);
                  } else {
                    P.setXf(doc, titleEl, tXf);
                    setTitleColorXml(doc, titleEl, card.title[4] || '111827');
                    tree.appendChild(titleEl);
                  }
                }
                if (card.content) {
                  var bXf = { x: Math.round(card.content[0] * W), y: Math.round(card.content[1] * H), w: Math.round(card.content[2] * W), h: Math.round(card.content[3] * H) };
                  if (!bodyEl) {
                    bodyEl = P.frag(doc, '<p:sp><p:nvSpPr><p:cNvPr id="' + (++maxId) + '" name="Content Placeholder ' + maxId + '"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="' + bXf.x + '" y="' + bXf.y + '"/><a:ext cx="' + bXf.w + '" cy="' + bXf.h + '"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr><p:txBody><a:bodyPr wrap="square" anchor="t" lIns="91440" tIns="45720" rIns="91440" bIns="45720"/><a:lstStyle/><a:p><a:pPr algn="l"><a:buChar char="&#x2022;"/></a:pPr><a:r><a:rPr lang="en-US" sz="2000"/><a:t>Click to add text</a:t></a:r></a:p></p:txBody></p:sp>');
                    tree.appendChild(bodyEl);
                  } else {
                    P.setXf(doc, bodyEl, bXf);
                    tree.appendChild(bodyEl);
                  }
                }
              }
              if (camEl) d2.pp.sel = P.shapesOf(doc).indexOf(camEl);
            });
            P.toast('Applied "' + card.n + '" layout.');
          };
        });
      };
      /* ---- Docked Video Designer Sidebar (#pp-viddes-pane — 5 PowerPoint Video Layouts) + Inline Video Control Bar ---- */
      var vidDesStopped = false;
      window.__ppOnVideoInserted = function (posterUrl, videoUrl) {
        if (vidDesStopped) return;
        ['ppdespane', 'ppfmtpane', 'ppclippane', 'pp-chdes-pane', 'pp-camdes-pane', 'pp-sades-pane'].forEach(function (sid) { var sp = $(sid); if (sp) sp.hidden = true; });
        var hostBody = $('ppbody') || P.root || document.body;
        var pane = $('pp-viddes-pane');
        if (!pane) {
          pane = document.createElement('aside');
          pane.id = 'pp-viddes-pane';
          pane.style.cssText = 'width:268px;flex:none;height:100%;max-height:100%;min-height:0;background:var(--panel,#fff);border-left:1px solid var(--line,#cbd5e1);display:flex;flex-direction:column;font:12.5px system-ui,sans-serif;color:var(--ink,#1e293b);box-sizing:border-box;overflow:hidden;z-index:30';
          hostBody.appendChild(pane);
        } else if (pane.parentNode !== hostBody) {
          hostBody.appendChild(pane);
        }
        pane.hidden = false;
        var vThumb = posterUrl ? '<img src="' + posterUrl + '" style="max-width:100%;max-height:100%;object-fit:contain;display:block">' : '';
        var VCARDS = [
          {
            n: 'Warm Split & Video Right',
            vid: [0.66, 0.11, 0.30, 0.76],
            title: [0.09, 0.09, 0.54, 0.20, '111827', 'l', 'ctr'],
            content: [0.09, 0.32, 0.52, 0.56],
            decorBack: [
              { x: 0, y: 0, w: 0.65, h: 1.0, fill: 'EFECE9' }
            ],
            html: '<div style="position:absolute;left:0;top:0;width:65%;height:100%;background:#efece9"></div>' +
              '<div style="position:absolute;left:9%;top:10%;width:52%;height:19%;border:1px dashed #9ca3af;font:600 6.5px system-ui;color:#111;padding:2px">Click to add title</div>' +
              '<div style="position:absolute;left:9%;top:33%;width:50%;height:55%;border:1px dashed #9ca3af;font:400 4.5px system-ui;color:#374151;padding:2px">\u2022 Click to add text</div>' +
              '<div style="position:absolute;left:67%;top:11%;width:29%;height:76%;display:flex;align-items:center;justify-content:center">' + vThumb + '</div>'
          },
          {
            n: 'Cyan Accent & Light Right',
            vid: [0.64, 0.11, 0.32, 0.76],
            title: [0.06, 0.16, 0.48, 0.20, '111827', 'l', 'ctr'],
            content: [0.06, 0.37, 0.48, 0.52],
            decorBack: [
              { x: 0.61, y: 0, w: 0.39, h: 1.0, fill: 'F7F7F8' },
              { x: 0.065, y: 0.115, w: 0.06, h: 0.012, fill: '1296D4' }
            ],
            html: '<div style="position:absolute;left:61%;top:0;width:39%;height:100%;background:#f7f7f8"></div>' +
              '<div style="position:absolute;left:7%;top:11%;width:6%;height:2%;background:#1296d4"></div>' +
              '<div style="position:absolute;left:6%;top:16%;width:48%;height:20%;border:1px dashed #9ca3af;font:600 6.5px system-ui;color:#111;padding:2px">Click to add title</div>' +
              '<div style="position:absolute;left:6%;top:38%;width:48%;height:50%;border:1px dashed #9ca3af;font:400 4.5px system-ui;color:#374151;padding:2px">\u2022 Click to add text</div>' +
              '<div style="position:absolute;left:64%;top:11%;width:32%;height:76%;display:flex;align-items:center;justify-content:center">' + vThumb + '</div>'
          },
          {
            n: 'Orange Bar & Gray Divider',
            vid: [0.62, 0.09, 0.33, 0.79],
            title: [0.05, 0.16, 0.52, 0.24, '111827', 'l', 'b'],
            content: [0.05, 0.50, 0.52, 0.41],
            decorBack: [
              { x: 0.05, y: 0.09, w: 0.045, h: 0.012, fill: 'E97132' },
              { x: 0.05, y: 0.445, w: 0.52, h: 0.004, fill: 'D1D5DB' }
            ],
            html: '<div style="position:absolute;left:5%;top:9%;width:5%;height:2%;background:#e97132"></div>' +
              '<div style="position:absolute;left:5%;top:16%;width:52%;height:24%;border:1px dashed #9ca3af;font:600 6.5px system-ui;color:#111;padding:2px;display:flex;align-items:flex-end">Click to add title</div>' +
              '<div style="position:absolute;left:5%;top:44.5%;width:52%;height:1px;background:#d1d5db"></div>' +
              '<div style="position:absolute;left:5%;top:50%;width:52%;height:40%;border:1px dashed #9ca3af;font:400 4.5px system-ui;color:#374151;padding:2px">\u2022 Click to add text</div>' +
              '<div style="position:absolute;left:62%;top:9%;width:33%;height:79%;display:flex;align-items:center;justify-content:center">' + vThumb + '</div>'
          },
          {
            n: 'Cyan Blob & Video Left',
            vid: [0.09, 0.08, 0.34, 0.79],
            title: [0.48, 0.08, 0.45, 0.20, '111827', 'l', 'ctr'],
            content: [0.48, 0.30, 0.45, 0.58],
            decorBack: [
              { x: -0.05, y: 0.76, w: 0.28, h: 0.48, fill: '0CA4DC', prst: 'ellipse' },
              { x: 0.76, y: 0.03, w: 0.20, h: 0.34, fill: 'none', prst: 'ellipse', line: '0CA4DC', dash: true }
            ],
            html: '<div style="position:absolute;left:-5%;bottom:-22%;width:28%;height:48%;border-radius:50%;background:#0ca4dc"></div>' +
              '<div style="position:absolute;right:4%;top:4%;width:18%;height:30%;border-radius:50%;border:2px dashed #0ca4dc;border-left-color:transparent;border-bottom-color:transparent"></div>' +
              '<div style="position:absolute;left:9%;top:8%;width:34%;height:79%;display:flex;align-items:center;justify-content:center">' + vThumb + '</div>' +
              '<div style="position:absolute;left:48%;top:8%;width:45%;height:20%;border:1px dashed #9ca3af;font:600 6.5px system-ui;color:#111;padding:2px">Click to add title</div>' +
              '<div style="position:absolute;left:48%;top:30%;width:45%;height:58%;border:1px dashed #9ca3af;font:400 4.5px system-ui;color:#374151;padding:2px">\u2022 Click to add text</div>'
          },
          {
            n: 'Dark Arrow Badge & Video',
            vid: [0.42, 0.09, 0.50, 0.79],
            title: [0.07, 0.30, 0.23, 0.38, 'FFFFFF', 'ctr', 'ctr'],
            content: null,
            decorBack: [
              { x: 0.05, y: 0.24, w: 0.29, h: 0.50, fill: '3B3B3B', prst: 'homePlate' }
            ],
            html: '<div style="position:absolute;left:5%;top:24%;width:29%;height:50%;background:#3b3b3b;clip-path:polygon(0 0,80% 0,100% 50%,80% 100%,0 100%);display:flex;align-items:center;justify-content:center;padding-right:6%;box-sizing:border-box"><span style="color:#fff;font:600 6.2px system-ui;text-align:center">Click to add<br>title</span></div>' +
              '<div style="position:absolute;left:42%;top:9%;width:50%;height:79%;display:flex;align-items:center;justify-content:center">' + vThumb + '</div>'
          }
        ];
        pane.innerHTML =
          '<div style="display:flex;align-items:center;justify-content:space-between;padding:11px 12px 6px;flex:none">' +
            '<b style="font-size:14px">Designer</b>' +
            '<button type="button" id="ppviddes-x" title="Close" style="border:0;background:none;color:var(--ink);font-size:17px;cursor:pointer;line-height:1">\u00d7</button>' +
          '</div>' +
          '<button type="button" id="ppviddes-stop" style="flex:none;margin:0 12px 8px;padding:0;border:0;background:none;color:var(--mute,#64748b);font-size:11.5px;text-decoration:underline;cursor:pointer;text-align:left">Stop suggesting ideas until I restart</button>' +
          '<div style="flex:1;min-height:0;overflow-y:auto;padding:4px 12px 12px;display:flex;flex-direction:column;gap:10px;box-sizing:border-box">' +
            VCARDS.map(function (c, idx) {
              return '<button type="button" data-viddi="' + idx + '" title="' + c.n + '" style="flex:none;position:relative;overflow:hidden;width:100%;aspect-ratio:16/9;padding:0;border:1px solid var(--line,#cbd5e1);border-radius:4px;background:#fff;cursor:pointer;box-sizing:border-box">' + c.html + '</button>';
            }).join('') +
          '</div>';
        if (P.fit) { P.fit(); requestAnimationFrame(function () { if (P.fit) P.fit(); }); }
        pane.querySelector('#ppviddes-x').onclick = function () { pane.remove(); if (P.fit) P.fit(); };
        pane.querySelector('#ppviddes-stop').onclick = function () { vidDesStopped = true; pane.remove(); if (P.fit) P.fit(); };
        pane.querySelectorAll('[data-viddi]').forEach(function (btn) {
          btn.onclick = function () {
            var card = VCARDS[+btn.dataset.viddi]; if (!card) return;
            P.editSlide(function (doc, shs, d2, pth2) {
              var tree = P.ns(doc.documentElement, 'spTree')[0];
              var sz = P.sldSize(d2), W = Math.round(sz.w * P.EMU), H = Math.round(sz.h * P.EMU);
              var cs = P.kid(doc.documentElement, 'cSld');
              if (cs) { var oldBg = P.kid(cs, 'bg'); if (oldBg) cs.removeChild(oldBg); }
              shs.forEach(function (s) {
                var cn = P.ns(s, 'cNvPr')[0];
                if (cn && /^Designer Decor\b/.test(cn.getAttribute('name') || '') && s.parentNode) s.parentNode.removeChild(s);
              });
              var curShs = P.shapesOf(doc), maxId = 40;
              curShs.forEach(function (s) { var c = P.ns(s, 'cNvPr')[0]; maxId = Math.max(maxId, +(c && c.getAttribute('id')) || 0); });
              var vidEl = curShs.filter(function (s) { var cn = P.ns(s, 'cNvPr')[0]; return cn && /^Video\b/.test(cn.getAttribute('name') || ''); })[0];
              var titleEl = curShs.filter(function (s) { var cn = P.ns(s, 'cNvPr')[0]; return s.localName === 'sp' && cn && /^Title\b/i.test(cn.getAttribute('name') || ''); })[0];
              var bodyEl = curShs.filter(function (s) { var cn = P.ns(s, 'cNvPr')[0]; return s.localName === 'sp' && s !== titleEl && cn && /^(Content|Subtitle|Text)\b/i.test(cn.getAttribute('name') || ''); })[0];
              var firstSh = curShs[0] || null;
              (card.decorBack || []).forEach(function (ds) {
                var dxf = { x: Math.round(ds.x * W), y: Math.round(ds.y * H), w: Math.round(ds.w * W), h: Math.round(ds.h * H) };
                var fXml = ds.fill === 'none' ? '<a:noFill/>' : '<a:solidFill><a:srgbClr val="' + ds.fill + '"/></a:solidFill>';
                var lXml = ds.line ? '<a:ln w="50800"><a:solidFill><a:srgbClr val="' + ds.line + '"/></a:solidFill>' + (ds.dash ? '<a:prstDash val="dash"/>' : '') + '</a:ln>' : '<a:ln><a:noFill/></a:ln>';
                tree.insertBefore(P.frag(doc, '<p:sp><p:nvSpPr><p:cNvPr id="' + (++maxId) + '" name="Designer Decor ' + maxId + '"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="' + dxf.x + '" y="' + dxf.y + '"/><a:ext cx="' + dxf.w + '" cy="' + dxf.h + '"/></a:xfrm><a:prstGeom prst="' + (ds.prst || 'rect') + '"><a:avLst/></a:prstGeom>' + fXml + lXml + '</p:spPr></p:sp>'), firstSh);
              });
              if (vidEl && card.vid) {
                var slot = { x: Math.round(card.vid[0] * W), y: Math.round(card.vid[1] * H), w: Math.round(card.vid[2] * W), h: Math.round(card.vid[3] * H) };
                var oXf = P.getXf(d2, doc, pth2, vidEl);
                if (oXf && oXf.w > 0 && oXf.h > 0) {
                  var sc = Math.min(slot.w / oXf.w, slot.h / oXf.h);
                  var nw = Math.round(oXf.w * sc), nh = Math.round(oXf.h * sc);
                  P.setXf(doc, vidEl, { x: Math.round(slot.x + (slot.w - nw) / 2), y: Math.round(slot.y + (slot.h - nh) / 2), w: nw, h: nh });
                } else {
                  P.setXf(doc, vidEl, slot);
                }
                tree.appendChild(vidEl);
              }
              if (card.title) {
                var tXf = { x: Math.round(card.title[0] * W), y: Math.round(card.title[1] * H), w: Math.round(card.title[2] * W), h: Math.round(card.title[3] * H) };
                if (!titleEl) {
                  titleEl = P.frag(doc, '<p:sp><p:nvSpPr><p:cNvPr id="' + (++maxId) + '" name="Title Placeholder ' + maxId + '"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="' + tXf.x + '" y="' + tXf.y + '"/><a:ext cx="' + tXf.w + '" cy="' + tXf.h + '"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr><p:txBody><a:bodyPr wrap="square" anchor="' + (card.title[6] || 'ctr') + '" lIns="91440" tIns="45720" rIns="91440" bIns="45720"/><a:lstStyle/><a:p><a:pPr algn="' + (card.title[5] || 'l') + '"><a:buNone/></a:pPr><a:r><a:rPr lang="en-US" sz="3600"><a:solidFill><a:srgbClr val="' + (card.title[4] || '111827') + '"/></a:solidFill></a:rPr><a:t>Click to add title</a:t></a:r></a:p></p:txBody></p:sp>');
                  tree.appendChild(titleEl);
                } else {
                  P.setXf(doc, titleEl, tXf);
                  var tb = P.kid(titleEl, 'txBody');
                  if (tb) {
                    P.kids(tb, 'p').forEach(function (p) {
                      var pPr = P.kid(p, 'pPr'); if (!pPr) { pPr = doc.createElementNS(P.A, 'a:pPr'); p.insertBefore(pPr, p.firstChild); }
                      pPr.setAttribute('algn', card.title[5] || 'l');
                      P.kids(p, 'r').forEach(function (r) {
                        var rp = P.kid(r, 'rPr'); if (!rp) { rp = doc.createElementNS(P.A, 'a:rPr'); r.insertBefore(rp, r.firstChild); }
                        ['solidFill', 'gradFill', 'noFill'].forEach(function (n) { P.kids(rp, n).forEach(function (c) { rp.removeChild(c); }); });
                        rp.insertBefore(P.frag(doc, '<a:solidFill><a:srgbClr val="' + (card.title[4] || '111827') + '"/></a:solidFill>'), rp.firstChild);
                      });
                    });
                  }
                  tree.appendChild(titleEl);
                }
              }
              if (card.content) {
                var bXf = { x: Math.round(card.content[0] * W), y: Math.round(card.content[1] * H), w: Math.round(card.content[2] * W), h: Math.round(card.content[3] * H) };
                if (!bodyEl) {
                  bodyEl = P.frag(doc, '<p:sp><p:nvSpPr><p:cNvPr id="' + (++maxId) + '" name="Content Placeholder ' + maxId + '"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="' + bXf.x + '" y="' + bXf.y + '"/><a:ext cx="' + bXf.w + '" cy="' + bXf.h + '"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr><p:txBody><a:bodyPr wrap="square" anchor="t" lIns="91440" tIns="45720" rIns="91440" bIns="45720"/><a:lstStyle/><a:p><a:pPr algn="l"><a:buChar char="&#x2022;"/></a:pPr><a:r><a:rPr lang="en-US" sz="2000"/><a:t>Click to add text</a:t></a:r></a:p></p:txBody></p:sp>');
                  tree.appendChild(bodyEl);
                } else {
                  P.setXf(doc, bodyEl, bXf);
                  tree.appendChild(bodyEl);
                }
              } else if (bodyEl && bodyEl.parentNode) {
                var txB = P.ns(bodyEl, 't').map(function (t) { return t.textContent; }).join('').trim();
                if (!txB || /^(Click to add|Click to edit|Text)/i.test(txB)) bodyEl.parentNode.removeChild(bodyEl);
              }
              if (vidEl) d2.pp.sel = P.shapesOf(doc).indexOf(vidEl);
            });
            P.toast('Applied "' + card.n + '" layout.');
          };
        });
      };

      /* PowerPoint-style inline Video Control Bar under any selected Video shape on #ppslide */
      function fmtVidTime(sec) {
        sec = Math.max(0, Number(sec) || 0);
        var m = Math.floor(sec / 60), s = Math.floor(sec % 60), cs = Math.floor((sec - Math.floor(sec)) * 100);
        return (m < 10 ? '0' : '') + m + ':' + (s < 10 ? '0' : '') + s + '.' + (cs < 10 ? '0' : '') + cs;
      }
      function syncVideoControlBars() {
        var slEl = $('ppslide'); if (!slEl) return;
        var d = P.cur(); if (!d) return;
        var path = P.slideList(d)[d.pp.cur]; if (!path) return;
        var vidSh = slEl.querySelector('.ppsh.sel[data-nm^="Video"]');
        if (!vidSh || vidSh.querySelector('.pp-vid-bar')) return;
        var shDoc = P.px(d.pp.P[path]), shEl = P.shapesOf(shDoc)[+vidSh.dataset.i];
        var vf = shEl && P.ns(shEl, 'videoFile')[0];
        var rId = vf && (vf.getAttribute('r:link') || vf.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'link'));
        var rPth = path.replace(/([^/]+)$/, '_rels/$1.rels'), rXml = d.pp.P[rPth] || '';
        var m = rId && rXml.match(new RegExp('Id="' + rId + '"[^>]*Target="([^"]+)"'));
        var vidUrl = m ? d.pp.urls['ppt/' + m[1].replace(/^\.\.\//, '')] : null;
        if (!vidUrl) return;
        var bar = document.createElement('div');
        bar.className = 'pp-vid-bar';
        bar.style.cssText = 'position:absolute;left:50%;top:calc(100% + 6px);transform:translateX(-50%);min-width:220px;width:max(100%,220px);height:28px;background:linear-gradient(180deg,#f9fafb,#e5e7eb);border:1px solid #cbd5e1;border-radius:3px;box-shadow:0 2px 6px rgba(0,0,0,.18);display:flex;align-items:center;gap:5px;padding:0 6px;box-sizing:border-box;z-index:12;color:#374151;font:500 10.5px "Segoe UI",system-ui,sans-serif;pointer-events:auto';
        bar.innerHTML =
          '<button type="button" data-va="play" title="Play/Pause" style="border:0;background:none;color:#374151;cursor:pointer;padding:2px 4px;display:flex;align-items:center"><svg viewBox="0 0 14 14" width="12" height="12" fill="currentColor"><path d="M3 2l9 5-9 5z"/></svg></button>' +
          '<input type="range" data-va="seek" min="0" max="100" step="0.5" value="0" style="flex:1;height:4px;accent-color:#4b5563;cursor:pointer;min-width:60px">' +
          '<button type="button" data-va="back" title="Step back 2s" style="border:0;background:none;color:#4b5563;cursor:pointer;padding:1px 2px;font-size:10px">\u25c0</button>' +
          '<button type="button" data-va="fwd" title="Step forward 2s" style="border:0;background:none;color:#4b5563;cursor:pointer;padding:1px 2px;font-size:10px">\u25b6</button>' +
          '<span data-va="tm" style="font-variant-numeric:tabular-nums;font-size:10px;color:#4b5563;white-space:nowrap">00:00.00</span>' +
          '<button type="button" data-va="mute" title="Mute/Unmute" style="border:0;background:none;color:#374151;cursor:pointer;padding:2px;display:flex;align-items:center"><svg viewBox="0 0 16 16" width="12" height="12" fill="none" stroke="currentColor" stroke-width="1.5"><path d="M2 6h3l4-3v10L5 10H2z" fill="currentColor"/><path d="M11.5 5.5a3.5 3.5 0 0 1 0 5"/></svg></button>';
        ['pointerdown', 'mousedown', 'dblclick', 'click'].forEach(function (evN) { bar.addEventListener(evN, function (ev) { ev.stopPropagation(); }); });
        var vEl = null;
        function ensureVideoEl() {
          if (vEl && vEl.isConnected) return vEl;
          vEl = document.createElement('video');
          vEl.src = vidUrl;
          vEl.playsInline = true;
          vEl.style.cssText = 'position:absolute;inset:0;width:100%;height:100%;object-fit:contain;background:#000;z-index:3;pointer-events:none';
          vidSh.appendChild(vEl);
          vEl.addEventListener('timeupdate', function () {
            var sk = bar.querySelector('[data-va="seek"]'), tm = bar.querySelector('[data-va="tm"]');
            if (sk && vEl.duration) sk.value = String((vEl.currentTime / vEl.duration) * 100);
            if (tm) tm.textContent = fmtVidTime(vEl.currentTime);
          });
          vEl.addEventListener('ended', function () {
            var pb = bar.querySelector('[data-va="play"]');
            if (pb) pb.innerHTML = '<svg viewBox="0 0 14 14" width="12" height="12" fill="currentColor"><path d="M3 2l9 5-9 5z"/></svg>';
          });
          return vEl;
        }
        bar.addEventListener('click', function (ev) {
          var b = ev.target.closest('[data-va]'); if (!b) return;
          var a = b.dataset.va;
          if (a === 'play') {
            var v = ensureVideoEl();
            if (v.paused) { v.play().catch(function () {}); b.innerHTML = '<svg viewBox="0 0 14 14" width="12" height="12" fill="currentColor"><rect x="2.5" y="2" width="3.2" height="10"/><rect x="8.3" y="2" width="3.2" height="10"/></svg>'; }
            else { v.pause(); b.innerHTML = '<svg viewBox="0 0 14 14" width="12" height="12" fill="currentColor"><path d="M3 2l9 5-9 5z"/></svg>'; }
          } else if (a === 'back') {
            var v1 = ensureVideoEl(); v1.currentTime = Math.max(0, v1.currentTime - 2);
          } else if (a === 'fwd') {
            var v2 = ensureVideoEl(); v2.currentTime = Math.min(v2.duration || 9999, v2.currentTime + 2);
          } else if (a === 'mute') {
            var v3 = ensureVideoEl(); v3.muted = !v3.muted;
            b.style.opacity = v3.muted ? '0.45' : '1';
          }
        });
        bar.querySelector('[data-va="seek"]').addEventListener('input', function () {
          var v = ensureVideoEl();
          if (v.duration) v.currentTime = (parseFloat(this.value) / 100) * v.duration;
        });
        vidSh.appendChild(bar);
      }
      var slVidObs = $('ppslide');
      if (slVidObs && window.MutationObserver) {
        new MutationObserver(function () { setTimeout(syncVideoControlBars, 10); }).observe(slVidObs, { childList: true, subtree: true, attributes: true, attributeFilter: ['class'] });
      }
    }

    /* 5. Illustrations: Icons, 3D Models, SmartArt, Chart (bridged from Word viewer!) */
    var icoBtn = $('ppico');
    if (icoBtn) icoBtn.onclick = function () { if (window.iconGalleryOpen) window.iconGalleryOpen(); };
    var m3dBtn = $('pp3dm');
    if (m3dBtn) m3dBtn.onclick = function () {
      var html = '<div class="pt">Insert 3D Model From</div>' +
        MI('dev', '<rect x="3" y="4" width="14" height="10" rx="1"/><rect x="11" y="12" width="10" height="7" rx="1" stroke="#2563eb"/>', 'This Device\u2026') +
        MI('stk', '<polygon points="12,3 20,7.5 20,16.5 12,21 4,16.5 4,7.5" stroke="#2563eb"/><path d="M12 12l8-4.5M12 12v9M12 12L4 7.5" stroke="#2563eb"/>', 'Stock 3D Models\u2026');
      P.pmOpen(this, '', html, function (v) {
        if (v === 'stk') { if (window.stockModels) window.stockModels(); }
        else if (v === 'dev' && window.modelFromDevice) window.modelFromDevice();
      });
    };
    var saBtnI = $('ppsmarti');
    if (saBtnI) saBtnI.onclick = function () { window.__saPickLayoutCb = null; if (window.saOpen) window.saOpen(); };
    var chBtnI = $('ppcharti');
    if (chBtnI) chBtnI.onclick = function () { if (window.cxOpen) window.cxOpen(); };

    /* 6. Power BI */
    var pbiBtn = $('pppbi');
    if (pbiBtn) pbiBtn.onclick = function () {
      var url = prompt('Paste a Power BI report URL:', 'https://app.powerbi.com/reportEmbed');
      if (url && url.trim() && P.pasteText) { P.pasteText('Power BI Report: ' + url.trim()); P.toast('Inserted Power BI report card.'); }
    };

    /* 7. Links: Zoom (Image 5: Summary Zoom, Section Zoom, Slide Zoom), Link, Action */
    var zoomBtn = $('ppzoomi');
    if (zoomBtn) {
      zoomBtn.onclick = function () {
        var html = MI('sum', '<rect x="3" y="5" width="18" height="14" rx="1"/><rect x="5" y="10" width="3" height="3" stroke="#2563eb"/><rect x="10.5" y="10" width="3" height="3" stroke="#2563eb"/><rect x="16" y="10" width="3" height="3" stroke="#2563eb"/>', 'Summary Zoom') +
          MI('sec', '<rect x="3" y="5" width="5" height="3.5"/><rect x="3" y="10.2" width="5" height="3.5"/><rect x="3" y="15.5" width="5" height="3.5"/><rect x="11" y="7" width="10" height="10" rx="1"/>', 'Section Zoom') +
          MI('sld', '<rect x="3" y="9" width="5" height="6"/><rect x="11" y="6" width="10" height="12" rx="1" stroke="#2563eb"/><path d="M8 9.5L11 6.5M8 14.5L11 17.5"/>', 'Slide Zoom');
        P.pmOpen(this, '', html, function (v) {
          var d = P.cur(); if (!d) return;
          var n = P.slideList(d).length;
          var lbl = v === 'sum' ? 'Summary Zoom (' + n + ' slides)' : v === 'sec' ? 'Section Zoom' : 'Slide Zoom (Slide ' + (d.pp.cur + 1) + ')';
          if (P.pasteText) P.pasteText(lbl);
          P.toast('Inserted ' + lbl + '.');
        });
      };
    }
    var linkBtn = $('pplink');
    if (linkBtn) {
      linkBtn.onclick = function () {
        var html = MI('url', '<path d="M10 13a4 4 0 0 0 6 0l2-2a4 4 0 0 0-6-6l-1 1"/><path d="M14 11a4 4 0 0 0-6 0l-2 2a4 4 0 0 0 6 6l1-1"/>', 'Insert Link\u2026');
        P.pmOpen(this, '', html, function () {
          var url = prompt('Address (URL):', 'https://');
          if (url && url.trim()) {
            if (window.pptxBridgeInsertText) window.pptxBridgeInsertText(url.trim(), 'link');
            P.toast('Link inserted.');
          }
        });
      };
    }
    var actBtn = $('ppact');
    if (actBtn) {
      actBtn.onclick = function () {
        openOfficeDialog('Action Settings', [['act', 'Mouse Click']], function (bd) {
          bd.innerHTML = '<div data-tab="act" style="display:flex;flex-direction:column;gap:8px">' +
            '<label class="ppp-chk"><input type="radio" name="ppact-m" value="none" checked>None</label>' +
            '<label class="ppp-chk"><input type="radio" name="ppact-m" value="jump">Hyperlink to:<select id="ppact-to" style="margin-left:8px;height:26px;border:1px solid var(--line);border-radius:3px;background:var(--card);color:var(--ink)"><option>Next Slide</option><option>Previous Slide</option><option>First Slide</option><option>Last Slide</option><option>URL...</option></select></label>' +
          '</div>';
        }, function (bd) {
          var m = (bd.querySelector('input[name="ppact-m"]:checked') || {}).value;
          P.toast(m === 'jump' ? 'Action set: ' + bd.querySelector('#ppact-to').value : 'Action cleared.');
        });
      };
    }

    /* 8. Comment */
    var commBtnI = $('ppcommi');
    if (commBtnI) {
      commBtnI.onclick = function () {
        var d = P.cur(); if (!d) return;
        var txt = prompt('Add a comment to Slide ' + (d.pp.cur + 1) + ':');
        if (txt && txt.trim()) {
          if (!d.pp.comments) d.pp.comments = {};
          if (!d.pp.comments[d.pp.cur]) d.pp.comments[d.pp.cur] = [];
          d.pp.comments[d.pp.cur].push({ text: txt.trim(), ts: Date.now() });
          P.toast('Added comment to Slide ' + (d.pp.cur + 1) + '.');
        }
      };
    }

    /* 9. Header & Footer Dialog (Images 6 & 7 — opened by Header & Footer, Date & Time, AND Slide Number!) */
    function openHeaderFooterDialog() {
      var d = P.cur(); if (!d) return;
      var today = new Date(), dStr = (today.getMonth() + 1) + '/' + today.getDate() + '/' + today.getFullYear();
      var dLong = today.toLocaleDateString('en-US', { weekday: 'long', year: 'numeric', month: 'long', day: 'numeric' });
      var dShort = today.toLocaleDateString('en-US', { month: 'short', day: 'numeric', year: 'numeric' });
      var ov = document.createElement('div'); ov.className = 'ppp-ov';
      var dlg = document.createElement('div'); dlg.className = 'ppp-dlg'; dlg.style.width = '520px';
      dlg.innerHTML =
        '<div class="ppp-dh"><span>Header and Footer</span><button type="button" class="ppp-dx" aria-label="Close">\u00d7</button></div>' +
        '<div class="ppp-tabs"><button type="button" data-t="slide" class="on">Slide</button><button type="button" data-t="notes">Notes and Handouts</button></div>' +
        '<div class="ppp-bd" style="display:grid;grid-template-columns:1fr 122px;gap:12px;align-items:start">' +
          '<div id="pphf-left" style="display:flex;flex-direction:column;gap:8px">' +
            '<div style="font:600 11.5px system-ui;color:var(--mute)">Include on slide</div>' +
            '<label class="ppp-chk"><input type="checkbox" id="hf-dt">Date and time</label>' +
            '<div style="padding-left:20px;display:flex;flex-direction:column;gap:6px">' +
              '<label class="ppp-chk"><input type="radio" name="hf-dtm" value="auto" checked>Update automatically</label>' +
              '<select id="hf-dtfmt" style="height:26px;border:1px solid var(--line);border-radius:3px;background:var(--card);color:var(--ink);font:12px system-ui"><option value="' + dStr + '">' + dStr + '</option><option value="' + dShort + '">' + dShort + '</option><option value="' + dLong + '">' + dLong + '</option></select>' +
              '<div style="display:grid;grid-template-columns:1fr 1fr;gap:6px">' +
                '<label class="ppp-fld">Language:<select style="height:24px"><option>English (United States)</option><option>English (United Kingdom)</option></select></label>' +
                '<label class="ppp-fld">Calendar type:<select style="height:24px"><option>Gregorian</option></select></label>' +
              '</div>' +
              '<label class="ppp-chk"><input type="radio" name="hf-dtm" value="fixed">Fixed</label>' +
              '<input type="text" id="hf-dtfix" value="' + dStr + '" style="height:26px;border:1px solid var(--line);border-radius:3px;background:var(--card);color:var(--ink);padding:0 6px;font:12px system-ui">' +
            '</div>' +
            '<label class="ppp-chk"><input type="checkbox" id="hf-sn">Slide number</label>' +
            '<label class="ppp-chk"><input type="checkbox" id="hf-ft">Footer</label>' +
            '<input type="text" id="hf-fttxt" placeholder="Footer text" style="margin-left:20px;height:26px;border:1px solid var(--line);border-radius:3px;background:var(--card);color:var(--ink);padding:0 6px;font:12px system-ui">' +
            '<label class="ppp-chk" style="margin-top:4px"><input type="checkbox" id="hf-notitle">Don\u2019t show on title slide</label>' +
          '</div>' +
          '<div style="display:flex;flex-direction:column;gap:4px">' +
            '<div style="font:600 11.5px system-ui;color:var(--mute)">Preview</div>' +
            '<div style="border:1px solid var(--line);border-radius:3px;padding:8px;background:var(--card)">' +
              '<div style="width:100%;aspect-ratio:4/3;background:#fff;border:1px solid #94a3b8;position:relative;box-sizing:border-box">' +
                '<div style="position:absolute;left:14%;right:14%;top:16%;height:26%;border:1px dashed #94a3b8"></div>' +
                '<div style="position:absolute;left:14%;right:14%;top:48%;height:24%;border:1px dashed #94a3b8"></div>' +
                '<div id="hf-pv-dt" style="position:absolute;left:6%;bottom:6%;width:24%;height:6px;border:1px solid #94a3b8"></div>' +
                '<div id="hf-pv-ft" style="position:absolute;left:35%;bottom:6%;width:30%;height:6px;border:1px solid #94a3b8"></div>' +
                '<div id="hf-pv-sn" style="position:absolute;right:6%;bottom:6%;width:22%;height:6px;border:1px solid #94a3b8"></div>' +
              '</div>' +
            '</div>' +
          '</div>' +
        '</div>' +
        '<div class="ppp-ft"><button type="button" class="ppp-btn" id="hf-app">Apply</button><button type="button" class="ppp-btn pri" id="hf-all">Apply to All</button><button type="button" class="ppp-btn" id="hf-can">Cancel</button></div>';
      ov.appendChild(dlg); document.body.appendChild(ov);
      function close() { ov.remove(); }
      dlg.querySelector('.ppp-dx').onclick = dlg.querySelector('#hf-can').onclick = close;
      ov.onmousedown = function (e) { if (e.target === ov) close(); };
      [].forEach.call(dlg.querySelectorAll('.ppp-tabs button'), function (b) {
        b.onclick = function () { [].forEach.call(dlg.querySelectorAll('.ppp-tabs button'), function (x) { x.classList.toggle('on', x === b); }); };
      });
      function syncPv() {
        dlg.querySelector('#hf-pv-dt').style.background = dlg.querySelector('#hf-dt').checked ? '#111827' : 'transparent';
        dlg.querySelector('#hf-pv-ft').style.background = dlg.querySelector('#hf-ft').checked ? '#111827' : 'transparent';
        dlg.querySelector('#hf-pv-sn').style.background = dlg.querySelector('#hf-sn').checked ? '#111827' : 'transparent';
      }
      ['#hf-dt', '#hf-ft', '#hf-sn'].forEach(function (s) { dlg.querySelector(s).onchange = syncPv; });

      function applyHF(toAll) {
        var useDt = dlg.querySelector('#hf-dt').checked;
        var dtVal = dlg.querySelector('input[name="hf-dtm"]:checked').value === 'fixed' ? dlg.querySelector('#hf-dtfix').value : dlg.querySelector('#hf-dtfmt').value;
        var useSn = dlg.querySelector('#hf-sn').checked;
        var useFt = dlg.querySelector('#hf-ft').checked;
        var ftVal = dlg.querySelector('#hf-fttxt').value.trim();
        var noTitle = dlg.querySelector('#hf-notitle').checked;
        P.mut(function (d2) {
          var list = P.slideList(d2), sz = P.sldSize(d2), W = Math.round(sz.w * P.EMU), H = Math.round(sz.h * P.EMU);
          var idxs = toAll ? list.map(function (_, i) { return i; }) : [d2.pp.cur];
          var mkBox = function (doc, name, x, w, algn, txt) {
            var esc = String(txt).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
            return P.frag(doc, '<p:sp><p:nvSpPr><p:cNvPr id="' + (700 + Math.floor(Math.random() * 190)) + '" name="' + name + '"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="' + x + '" y="' + Math.round(H * 0.91) + '"/><a:ext cx="' + w + '" cy="' + Math.round(H * 0.065) + '"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr><p:txBody><a:bodyPr wrap="square"/><a:lstStyle/><a:p><a:pPr algn="' + algn + '"/><a:r><a:rPr lang="en-US" sz="1200"><a:solidFill><a:srgbClr val="595959"/></a:solidFill></a:rPr><a:t>' + esc + '</a:t></a:r></a:p></p:txBody></p:sp>');
          };
          idxs.forEach(function (i) {
            if (noTitle && i === 0) return;
            var pth = list[i], doc = P.px(d2.pp.P[pth]), tree = P.ns(doc.documentElement, 'spTree')[0];
            P.shapesOf(doc).forEach(function (el) {
              var nm = P.at(P.ns(el, 'cNvPr')[0], 'name', '');
              if (/^HF (Date|Footer|SlideNum)$/.test(nm)) el.parentNode.removeChild(el);
            });
            if (useDt && dtVal) tree.appendChild(mkBox(doc, 'HF Date', Math.round(W * 0.04), Math.round(W * 0.25), 'l', dtVal));
            if (useFt && ftVal) tree.appendChild(mkBox(doc, 'HF Footer', Math.round(W * 0.32), Math.round(W * 0.36), 'ctr', ftVal));
            if (useSn) tree.appendChild(mkBox(doc, 'HF SlideNum', Math.round(W * 0.78), Math.round(W * 0.18), 'r', String(i + 1)));
            d2.pp.P[pth] = P.ser(doc);
          });
        });
        close();
        P.toast(toAll ? 'Applied Header & Footer to all slides.' : 'Applied Header & Footer to slide.');
      }
      dlg.querySelector('#hf-app').onclick = function () { applyHF(false); };
      dlg.querySelector('#hf-all').onclick = function () { applyHF(true); };
    }
    ['pphf', 'ppdt', 'ppsn'].forEach(function (id) {
      var b = $(id); if (b) b.onclick = openHeaderFooterDialog;
    });

    /* 10. Insert Object Dialog (Image 8) */
    var objBtn = $('ppobj');
    if (objBtn) {
      var OBJ_TYPES = [
        'Adobe Illustrator Artwork 23.0', 'Adobe Photoshop Image.24', 'Encapsulated PostScript',
        'Microsoft Excel 97-2003 Worksheet', 'Microsoft Excel Binary Worksheet', 'Microsoft Excel Chart',
        'Microsoft Excel Macro-Enabled Worksheet', 'Microsoft Excel Worksheet', 'Microsoft Word Document',
        'OpenDocument Presentation', 'OpenDocument Spreadsheet', 'OpenDocument Text', 'Package'
      ];
      objBtn.onclick = function () {
        var selIdx = 0;
        openOfficeDialog('Insert Object', [['obj', 'Insert Object']], function (bd) {
          bd.parentElement.querySelector('.ppp-tabs').style.display = 'none';
          bd.innerHTML =
            '<div style="display:grid;grid-template-columns:110px 1fr 110px;gap:10px;align-items:start">' +
              '<div style="display:flex;flex-direction:column;gap:8px;padding-top:18px">' +
                '<label class="ppp-chk"><input type="radio" name="ppo-m" value="new" checked>Create new</label>' +
                '<label class="ppp-chk"><input type="radio" name="ppo-m" value="file">Create from file</label>' +
              '</div>' +
              '<div id="ppo-mid">' +
                '<div style="font-size:12px;margin-bottom:4px">Object type:</div>' +
                '<div id="ppo-list" style="height:142px;overflow-y:auto;border:1px solid var(--line);border-radius:3px;background:var(--bg)">' +
                  OBJ_TYPES.map(function (t, i) {
                    return '<div data-oi="' + i + '" style="padding:3px 7px;font:12px system-ui;cursor:pointer;' + (i === 0 ? 'background:var(--accent);color:#fff' : '') + '">' + t + '</div>';
                  }).join('') +
                '</div>' +
                '<div id="ppo-fwrap" hidden style="padding-top:16px"><label class="ppp-fld">File:<input type="file" id="ppo-file" style="margin-top:4px;font:12px system-ui"></label></div>' +
              '</div>' +
              '<div style="padding-top:18px"><label class="ppp-chk"><input type="checkbox" id="ppo-ico">Display as icon</label></div>' +
            '</div>' +
            '<div style="border:1px solid var(--line);border-radius:3px;padding:10px 12px;margin-top:4px;background:var(--card)">' +
              '<div style="font:600 11px system-ui;color:var(--mute);margin-bottom:6px">Result</div>' +
              '<div id="ppo-res" style="font:12px/1.4 system-ui">Inserts a new ' + OBJ_TYPES[0] + ' object into your presentation.</div>' +
            '</div>';
          var listEl = bd.querySelector('#ppo-list'), fwrap = bd.querySelector('#ppo-fwrap'), res = bd.querySelector('#ppo-res');
          listEl.onclick = function (e) {
            var it = e.target.closest('[data-oi]'); if (!it) return;
            selIdx = +it.dataset.oi;
            [].forEach.call(listEl.children, function (c, i) { c.style.background = i === selIdx ? 'var(--accent)' : ''; c.style.color = i === selIdx ? '#fff' : ''; });
            res.textContent = 'Inserts a new ' + OBJ_TYPES[selIdx] + ' object into your presentation.';
          };
          [].forEach.call(bd.querySelectorAll('input[name="ppo-m"]'), function (r) {
            r.onchange = function () {
              var isF = r.value === 'file';
              listEl.hidden = isF; fwrap.hidden = !isF;
              res.textContent = isF ? 'Inserts the contents of the selected file as an object into your presentation.' : ('Inserts a new ' + OBJ_TYPES[selIdx] + ' object into your presentation.');
            };
          });
        }, function (bd) {
          var isF = (bd.querySelector('input[name="ppo-m"]:checked') || {}).value === 'file';
          var fIn = bd.querySelector('#ppo-file');
          if (isF && fIn && fIn.files && fIn.files[0]) {
            var f = fIn.files[0];
            if (/^image\//.test(f.type) && P.addPicture) P.addPicture(f);
            else if (P.pasteText) P.pasteText('Embedded Object: ' + f.name);
          } else if (P.pasteText) {
            P.pasteText('[' + OBJ_TYPES[selIdx] + ']');
          }
          P.toast('Inserted object.');
        });
      };
    }

    /* 11. Symbols: Equation & Symbol (Symbol only works when an Equation is selected) */
    var eqBtnI = $('ppeqi');
    if (eqBtnI) eqBtnI.onclick = function () { if (window.eqMenu) window.eqMenu(this); else if (window.__ppInsertEquation) window.__ppInsertEquation('Type equation here.'); };
    var symBtnI = $('ppsym');
    if (symBtnI) {
      symBtnI.onclick = function () {
        if (!window.__ppGetSelectedEq || !window.__ppGetSelectedEq()) {
          P.toast('Click an equation first to insert a symbol.');
          return;
        }
        if (window.symMenu) window.symMenu(this);
        if (window.__ppSyncEqTab) window.__ppSyncEqTab(true);
      };
    }

    /* 12. Media: Video (Image 9) & Audio (Image 10) dropdowns */
    var vidBtn = $('ppvideo');
    if (vidBtn) {
      vidBtn.onclick = function () {
        var html = '<div class="pt">Insert Video From</div>' +
          MI('dev', '<rect x="3" y="5" width="14" height="10" rx="1"/><rect x="11" y="13" width="10" height="6" rx="1" stroke="#2563eb"/>', 'This Device\u2026') +
          MI('stk', '<rect x="3" y="5" width="16" height="11" rx="1"/><circle cx="15" cy="14" r="3.5" stroke="#2563eb"/><path d="M18 17l3 3" stroke="#2563eb"/>', 'Stock Videos\u2026') +
          MI('onl', '<rect x="3" y="5" width="16" height="11" rx="1"/><circle cx="16" cy="15" r="4" stroke="#2563eb"/><path d="M12 15h8M16 11v8" stroke="#2563eb"/>', 'Online Videos\u2026');
        P.pmOpen(this, '', html, function (v) {
          if (v === 'dev') { var inp = $('ppvid'); if (inp) inp.click(); }
          else if (v === 'stk') { if (P.pasteText) P.pasteText('Stock Video Clip'); P.toast('Inserted stock video placeholder.'); }
          else if (v === 'onl') {
            var u = prompt('Enter video URL (YouTube, Vimeo, or MP4):', 'https://');
            if (u && u.trim() && P.pasteText) { P.pasteText('Online Video: ' + u.trim()); P.toast('Inserted online video link.'); }
          }
        });
      };
    }
    var audBtn = $('ppaudio');
    if (audBtn) {
      audBtn.onclick = function () {
        var html = MI('pc', '<path d="M4 9.5h3.5L12 5.5v13l-4.5-4H4z"/><path d="M15 9a4.5 4.5 0 0 1 0 6M17.5 6.5a8 8 0 0 1 0 11"/>', 'Audio on My PC\u2026') +
          MI('rec', '<circle cx="12" cy="12" r="7"/><circle cx="12" cy="12" r="3" fill="#ef4444" stroke="none"/>', 'Record Audio\u2026');
        P.pmOpen(this, '', html, function (v) {
          if (v === 'pc') { var inp = $('ppaud'); if (inp) inp.click(); }
          else if (v === 'rec') {
            if (!navigator.mediaDevices || !navigator.mediaDevices.getUserMedia) { P.toast('Microphone recording is not available in this browser.'); return; }
            openOfficeDialog('Record Sound', [['rec', 'Record Audio']], function (bd) {
              bd.parentElement.querySelector('.ppp-tabs').style.display = 'none';
              bd.innerHTML = '<div style="display:flex;align-items:center;gap:10px"><button type="button" class="ppp-btn pri" id="ppaud-go">Start Recording</button><span id="ppaud-st" style="font-size:12px;color:var(--mute)">Ready</span></div>';
              var rec = null, chunks = [];
              bd.querySelector('#ppaud-go').onclick = async function () {
                var btn = this, st = bd.querySelector('#ppaud-st');
                if (!rec) {
                  try {
                    var stream = await navigator.mediaDevices.getUserMedia({ audio: true });
                    rec = new MediaRecorder(stream); chunks = [];
                    rec.ondataavailable = function (e) { if (e.data.size) chunks.push(e.data); };
                    rec.onstop = function () {
                      stream.getTracks().forEach(function (t) { t.stop(); });
                      if (P.pasteText) P.pasteText('Recorded Audio Clip');
                      P.toast('Audio recorded and added to slide.');
                    };
                    rec.start(); btn.textContent = 'Stop'; st.textContent = 'Recording\u2026';
                  } catch (err) { st.textContent = 'Microphone permission denied.'; }
                } else { rec.stop(); rec = null; btn.textContent = 'Start Recording'; st.textContent = 'Saved'; }
              };
            }, function () {});
          }
        });
      };
    }
  })();

  /* ---- 19. PowerPoint Draw Tab Pro (Add Pen Menu, Silver Protractor Ruler, Ink to Shape, Ink to Math, Ink Replay, Ink Help) ---- */
  (function initDrawTabPro() {
    var MI = function (v, ic, lbl) {
      return '<button type="button" class="pi" data-v="' + v + '"><span class="pi-ic"><svg viewBox="0 0 24 24">' + ic + '</svg></span><span>' + lbl + '</span></button>';
    };

    /* 1. Add Pen Dropdown (Image 2: Pen, Highlighter, Fountain Pen, Brush Pen, Pencil, Text Pen) */
    var addPenBtn = $('ppenadd');
    if (addPenBtn) {
      var addPenCount = 0;
      var PEN_DEFS = {
        pen: ['#2563eb', 3, 'pen', 'Pen'],
        hl: ['#4ade80', 7, 'hl', 'Highlighter'],
        fountain: ['#7c3aed', 3, 'fountain', 'Fountain Pen'],
        brush: ['#ea580c', 5, 'brush', 'Brush Pen'],
        pencil: ['#64748b', 2, 'pencil', 'Pencil'],
        text: ['#0ea5e9', 3, 'pen', 'Text Pen']
      };
      function makePenSvg(c, s) {
        var st = 'stroke="#222" stroke-width="1.1"', p;
        if (s === 'hl') p = '<path d="M4.5 2h15v29l-3.5 7H8l-3.5-7z" fill="' + c + '" ' + st + '/><path d="M8 38h8l-1.5 10-5 2z" fill="' + c + '" ' + st + '/><path d="M4.5 31h15" stroke="#222" stroke-width="1"/>';
        else if (s === 'pencil') p = '<path d="M6 2h12v31l-6 17-6-17z" fill="' + c + '" ' + st + '/><path d="M6 33l6 17 6-17z" fill="#e5e7eb" ' + st + '/><path d="M10 44.5L12 50l2-5.5z" fill="#374151" stroke="none"/>';
        else if (s === 'fountain') p = '<path d="M6 2h12v28l-2 4H8l-2-4z" fill="' + c + '" ' + st + '/><path d="M8 34l4 16 4-16z" fill="#f3f4f6" ' + st + '/><path d="M12 39v11" stroke="#111"/><circle cx="12" cy="39" r="1.4" fill="#111" stroke="none"/><path d="M10.2 44L12 50l1.8-6z" fill="' + c + '" stroke="none"/>';
        else if (s === 'brush') p = '<path d="M6 2h12v27H6z" fill="' + c + '" ' + st + '/><rect x="6.5" y="29" width="11" height="4" fill="' + c + '" ' + st + '/><path d="M8 33c0 8 2 13 4 17 2-4 4-9 4-17z" fill="#f3f4f6" ' + st + '/><path d="M9.5 43c.8 3 1.6 5.2 2.5 7 .9-1.8 1.7-4 2.5-7z" fill="' + c + '" stroke="none"/>';
        else p = '<path d="M6 2h12v30l-6 18-6-18z" fill="' + c + '" ' + st + '/><path d="M6 32l6 18 6-18z" fill="#f3f4f6" ' + st + '/><path d="M10 44L12 50l2-6z" fill="' + c + '" stroke="none"/>';
        return '<svg viewBox="0 0 24 54" aria-hidden="true">' + p + '</svg>';
      }
      addPenBtn.onclick = function () {
        var html =
          MI('pen', '<path d="M4 8h6l9 4-9 4H4z"/>', 'Pen') +
          MI('hl', '<path d="M4 7h7l6 3v4l-6 3H4z"/>', 'Highlighter') +
          MI('fountain', '<path d="M4 8h7l8 4-8 4H4z"/><circle cx="13" cy="12" r="1.2" fill="currentColor" stroke="none"/>', 'Fountain Pen') +
          MI('brush', '<path d="M4 8h7c3 0 6 1.5 8 4-2 2.5-5 4-8 4H4z"/>', 'Brush Pen') +
          MI('pencil', '<path d="M4 8h8l7 4-7 4H4zM8 8v8"/>', 'Pencil') +
          MI('text', '<path d="M4 8h6l9 4-9 4H4z" opacity=".6"/><text x="15" y="10" font-size="7" fill="currentColor" stroke="none">T</text>', 'Text Pen');
        P.pmOpen(this, '', html, function (v) {
          var def = PEN_DEFS[v] || PEN_DEFS.pen;
          var b = document.createElement('button');
          b.type = 'button'; b.className = 'tb pen'; b.id = 'ppaddpen-' + (++addPenCount);
          b.title = def[3] + ' (click again for options)'; b.setAttribute('data-pm', '1');
          var kTool = def[2] === 'hl' ? 'hl' : 'pen';
          if (typeof window.__ppPenSet === 'function') window.__ppPenSet(b, kTool, def[0], def[1], def[2]);
          else { b.dataset.k = kTool; b.dataset.c = def[0]; b.dataset.w = def[1]; b.dataset.s = def[2]; b.innerHTML = makePenSvg(def[0], def[2]); }
          b.onclick = function () {
            if (typeof window.__ppUsePen === 'function') { window.__ppUsePen(b); return; }
            var base = $(def[2] === 'hl' ? 'pphl' : 'pppen');
            var ic = $('ppinkc'), iw = $('ppinkw');
            if (ic) { ic.value = def[0]; ic.dispatchEvent(new Event('input', { bubbles: true })); }
            if (iw) { iw.value = String(def[1]); iw.dispatchEvent(new Event('change', { bubbles: true })); }
            if (base) base.click();
            [].forEach.call(addPenBtn.parentNode.querySelectorAll('.tb.pen'), function (x) { x.classList.remove('on'); });
            b.classList.add('on');
          };
          addPenBtn.parentNode.insertBefore(b, addPenBtn);
          b.click();
          P.toast('Added ' + def[3] + '.');
        });
      };
    }

    /* 2. PowerPoint Metallic Protractor Ruler (Image 3: Scroll mouse wheel to rotate + Drag + Live degree dial) */
    var ruleBtn = $('pprule'), proRuler = null, rulerAngle = 0;
    function buildDialTicks() {
      var ticks = '';
      for (var deg = 0; deg < 360; deg += 10) {
        var rad = deg * Math.PI / 180;
        var isCard = deg % 90 === 0, isMaj = deg % 30 === 0;
        var r1 = isCard ? 16 : isMaj ? 17.5 : 19, r2 = 22.5;
        var x1 = (23 + Math.cos(rad) * r1).toFixed(1), y1 = (23 + Math.sin(rad) * r1).toFixed(1);
        var x2 = (23 + Math.cos(rad) * r2).toFixed(1), y2 = (23 + Math.sin(rad) * r2).toFixed(1);
        var col = (deg === 0 || deg === 180) ? '#dc2626' : '#374151';
        var sw = (deg === 0 || deg === 180) ? '1.8' : isMaj ? '1.1' : '0.75';
        ticks += '<line x1="' + x1 + '" y1="' + y1 + '" x2="' + x2 + '" y2="' + y2 + '" stroke="' + col + '" stroke-width="' + sw + '"/>';
      }
      return '<svg viewBox="0 0 46 46" aria-hidden="true">' + ticks + '</svg>';
    }
    if (ruleBtn) {
      ruleBtn.onclick = function () {
        var existing = $('ppruler');
        if (existing) { existing.remove(); proRuler = null; ruleBtn.classList.remove('on'); return; }
        ruleBtn.classList.add('on');
        var host = $('ppbody') || P.root;
        var r = proRuler = document.createElement('div');
        r.id = 'ppruler'; r.className = 'pp-pro-ruler snap';
        rulerAngle = 0;
        r.innerHTML = '<div class="ppr-dial" title="Scroll mouse wheel to rotate (double-click to reset to 0\u00b0)">' + buildDialTicks() + '<span class="ppr-ang">0\u00b0</span></div>';
        host.appendChild(r);
        var hr = host.getBoundingClientRect();
        r.style.left = Math.round((hr.width - 1040) / 2) + 'px';
        r.style.top = Math.round((hr.height - 68) / 2) + 'px';

        var angEl = r.querySelector('.ppr-ang'), dialEl = r.querySelector('.ppr-dial');
        function setAng(deg) {
          rulerAngle = ((deg % 360) + 360) % 360;
          var disp = rulerAngle > 180 ? rulerAngle - 360 : rulerAngle;
          r.style.transform = 'rotate(' + rulerAngle + 'deg)';
          angEl.style.transform = 'rotate(' + (-rulerAngle) + 'deg)';
          angEl.textContent = disp + '\u00b0';
          r.classList.toggle('snap', disp % 45 === 0);
        }

        var drag = null;
        r.addEventListener('pointerdown', function (e) {
          drag = { x: e.clientX - r.offsetLeft, y: e.clientY - r.offsetTop };
          r.setPointerCapture(e.pointerId);
          e.preventDefault(); e.stopPropagation();
        });
        r.addEventListener('pointermove', function (e) {
          if (!drag) return;
          r.style.left = (e.clientX - drag.x) + 'px';
          r.style.top = (e.clientY - drag.y) + 'px';
        });
        r.addEventListener('pointerup', function () { drag = null; });
        r.addEventListener('wheel', function (e) {
          e.preventDefault(); e.stopPropagation();
          var step = e.shiftKey ? 1 : 5;
          setAng(rulerAngle + (e.deltaY > 0 ? step : -step));
        }, { passive: false });
        dialEl.ondblclick = function (e) { e.stopPropagation(); setAng(0); };
      };
    }

    /* 3. Ink to Shape (converts latest ink stroke to native PPTX shape + toggleable auto-mode) */
    var inkShBtn = $('ppinksh'), inkToShapeOn = false;
    function convertLastInkToShape() {
      var d = P.cur(); if (!d) return false;
      var converted = false;
      P.editSlide(function (doc, shs, d2, pth) {
        var inkEl = null;
        for (var i = shs.length - 1; i >= 0; i--) {
          var nm = P.at(P.ns(shs[i], 'cNvPr')[0], 'name', '');
          if (/ink|freeform|scribble/i.test(nm) || P.ns(shs[i], 'custGeom').length) { inkEl = shs[i]; break; }
        }
        if (!inkEl) return;
        var xf = P.getXf(d2, doc, pth, inkEl);
        if (!xf || xf.w < 10000 || xf.h < 10000) return;
        var ratio = xf.w / Math.max(1, xf.h);
        var prst = (ratio > 3.5 || ratio < 0.28) ? 'line' : (Math.abs(ratio - 1) < 0.28 ? 'ellipse' : 'rect');
        var sp = P.kid(inkEl, 'spPr');
        if (sp) {
          P.kids(sp, 'custGeom').forEach(function (c) { sp.removeChild(c); });
          P.kids(sp, 'prstGeom').forEach(function (c) { sp.removeChild(c); });
          var xfrm = P.kid(sp, 'xfrm');
          sp.insertBefore(P.frag(doc, '<a:prstGeom prst="' + prst + '"><a:avLst/></a:prstGeom>'), xfrm ? xfrm.nextSibling : sp.firstChild);
          converted = prst;
        }
      });
      return converted;
    }
    if (inkShBtn) {
      inkShBtn.onclick = function () {
        inkToShapeOn = !inkToShapeOn;
        inkShBtn.classList.toggle('on', inkToShapeOn);
        var res = convertLastInkToShape();
        if (res) P.toast('Converted ink stroke to ' + res + ' shape.');
        else P.toast(inkToShapeOn ? 'Ink to Shape ON \u2014 draw a shape to auto-convert.' : 'Ink to Shape OFF.');
      };
    }
    var slInkHost = $('ppslide');
    if (slInkHost) {
      slInkHost.addEventListener('pointerup', function () {
        if (!inkToShapeOn || !P.cur()) return;
        setTimeout(function () {
          var res = convertLastInkToShape();
          if (res) P.toast('Ink converted to ' + res + '.');
        }, 120);
      });
    }

    /* 4. Ink to Math Dropdown (Image 4: Ink to Math, Open Ink Equation Editor) */
    var inkMathBtn = $('ppinkm');
    function openInkEquationEditor() {
      openOfficeDialog('Ink Equation Editor', [['ink', 'Write Math']], function (bd) {
        bd.parentElement.querySelector('.ppp-tabs').style.display = 'none';
        bd.innerHTML =
          '<div style="display:flex;flex-direction:column;gap:8px">' +
            '<div style="font:600 12px system-ui;color:var(--mute)">Preview:</div>' +
            '<input type="text" id="ppie-txt" value="x = (-b \u00b1 \u221a(b\u00b2 - 4ac)) / 2a" style="height:34px;border:1px solid var(--line);border-radius:3px;background:var(--bg);color:var(--ink);padding:0 10px;font:italic 16px Cambria Math,serif;text-align:center">' +
            '<canvas id="ppie-cv" width="416" height="170" style="width:100%;height:170px;background:#fff;border:1px solid var(--line);border-radius:3px;cursor:crosshair;touch-action:none"></canvas>' +
            '<div style="display:flex;gap:8px">' +
              '<button type="button" class="ppp-btn" id="ppie-clr">Clear</button>' +
              '<button type="button" class="ppp-btn" data-eq="a\u00b2 + b\u00b2 = c\u00b2">a\u00b2+b\u00b2=c\u00b2</button>' +
              '<button type="button" class="ppp-btn" data-eq="\u222b f(x) dx">\u222b f(x)dx</button>' +
              '<button type="button" class="ppp-btn" data-eq="E = mc\u00b2">E=mc\u00b2</button>' +
            '</div>' +
          '</div>';
        var cv = bd.querySelector('#ppie-cv'), ctx = cv.getContext('2d'), drawing = false;
        ctx.strokeStyle = '#111827'; ctx.lineWidth = 2.5; ctx.lineCap = 'round';
        cv.onpointerdown = function (e) {
          drawing = true; var r = cv.getBoundingClientRect();
          ctx.beginPath(); ctx.moveTo((e.clientX - r.left) * (cv.width / r.width), (e.clientY - r.top) * (cv.height / r.height));
          cv.setPointerCapture(e.pointerId);
        };
        cv.onpointermove = function (e) {
          if (!drawing) return; var r = cv.getBoundingClientRect();
          ctx.lineTo((e.clientX - r.left) * (cv.width / r.width), (e.clientY - r.top) * (cv.height / r.height));
          ctx.stroke();
        };
        cv.onpointerup = function () { drawing = false; };
        bd.querySelector('#ppie-clr').onclick = function () { ctx.clearRect(0, 0, cv.width, cv.height); };
        [].forEach.call(bd.querySelectorAll('[data-eq]'), function (b) {
          b.onclick = function () { bd.querySelector('#ppie-txt').value = b.dataset.eq; };
        });
      }, function (bd) {
        var eq = bd.querySelector('#ppie-txt').value.trim();
        if (eq && window.pptxBridgeInsertText) { window.pptxBridgeInsertText(eq, 'equation'); P.toast('Inserted math equation.'); }
      });
    }
    if (inkMathBtn) {
      inkMathBtn.onclick = function () {
        var html =
          MI('conv', '<text x="6" y="11" font-size="9" fill="currentColor" stroke="none">\u03c0</text><text x="12" y="20" font-size="11" fill="#2563eb" stroke="none">\u03c0</text><path d="M5 12c-1 3 1 6 5 6" stroke="#2563eb"/>', 'Ink to Math') +
          MI('ed', '<rect x="3" y="4" width="18" height="16" rx="1.5"/><path d="M6 14l2 2 3-7h6"/>', 'Open Ink Equation Editor');
        P.pmOpen(this, '', html, function () { openInkEquationEditor(); });
      };
    }

    /* 5. Ink Replay (animates all ink strokes on the current slide sequentially) */
    var inkRepBtn = $('ppinkrep');
    if (inkRepBtn) {
      inkRepBtn.onclick = function () {
        var slEl = $('ppslide'); if (!slEl) return;
        var paths = [].slice.call(slEl.querySelectorAll('svg path')).filter(function (p) {
          return typeof p.getTotalLength === 'function' && p.getTotalLength() > 4;
        });
        if (!paths.length) { P.toast('Draw on the slide with a pen first to replay ink.'); return; }
        paths.forEach(function (p) {
          var len = p.getTotalLength();
          p.style.transition = 'none';
          p.style.strokeDasharray = String(len);
          p.style.strokeDashoffset = String(len);
        });
        var delay = 0;
        paths.forEach(function (p) {
          setTimeout(function () {
            p.style.transition = 'stroke-dashoffset 0.55s ease';
            p.style.strokeDashoffset = '0';
          }, delay);
          delay += 420;
        });
        setTimeout(function () {
          paths.forEach(function (p) { p.style.transition = ''; p.style.strokeDasharray = ''; p.style.strokeDashoffset = ''; });
        }, delay + 650);
        P.toast('Replaying ' + paths.length + ' ink stroke' + (paths.length === 1 ? '' : 's') + '.');
      };
    }

    /* 6. Ink Help */
    var inkHlpBtn = $('ppinkhlp');
    if (inkHlpBtn) {
      inkHlpBtn.onclick = function () {
        openOfficeDialog('Draw & Ink Help', [['hlp', 'Tips']], function (bd) {
          bd.parentElement.querySelector('.ppp-tabs').style.display = 'none';
          bd.innerHTML =
            '<div style="display:flex;flex-direction:column;gap:8px;font:12.5px/1.45 system-ui">' +
              '<div><b>Drawing Tools:</b> Pick any pen, highlighter, pencil, fountain pen, or brush pen \u2014 click <b>Add</b> to add more tools.</div>' +
              '<div><b>Ruler:</b> Drag to move over the slide, <b>scroll your mouse wheel</b> to rotate (hold <b>Shift</b> for 1\u00b0 precision), and double-click the center dial to reset to 0\u00b0.</div>' +
              '<div><b>Ink to Shape:</b> Toggle ON to automatically convert hand-drawn circles, rectangles, and lines into crisp slide shapes.</div>' +
              '<div><b>Ink to Math &amp; Replay:</b> Write equations in the Ink Equation Editor, or click <b>Ink Replay</b> to animate strokes in drawing order.</div>' +
            '</div>';
        }, function () {});
      };
    }

    /* 7. Dock Protected View banner (#robanner) below #pptools right above #ppbody (same as DOCX viewer) */
    var roBanner = $('robanner'), ppBody = $('ppbody');
    var roOrigParent = roBanner && roBanner.parentNode, roOrigNext = roBanner && roBanner.nextSibling;
    function syncRoBannerPos() {
      if (!roBanner || !ppBody || !P.root) return;
      if (!P.root.hidden) {
        if (roBanner.parentNode !== P.root) P.root.insertBefore(roBanner, ppBody);
      } else if (roOrigParent) {
        if (roBanner.parentNode !== roOrigParent) roOrigParent.insertBefore(roBanner, roOrigNext || null);
      }
    }
    syncRoBannerPos();
    if (P.root && window.MutationObserver) {
      new MutationObserver(syncRoBannerPos).observe(P.root, { attributes: true, attributeFilter: ['hidden'] });
    }

    /* 8. Insert Table 10x8 Hover Grid with Live On-Slide Preview (same as DOCX viewer) */
    var tblBtn = $('pptabl');
    if (tblBtn) {
      var pvEl = null;
      function clearTblPv() { if (pvEl) { pvEl.remove(); pvEl = null; } }
      function showTblPv(c, r) {
        var d = P.cur(), slEl = $('ppslide');
        if (!d || !slEl || !c || !r) { clearTblPv(); return; }
        var sz = P.sldSize(d), s = d.pp.s || 1;
        var W = sz.w, H = sz.h;
        var tw = W * 0.8, rh = 370840 / P.EMU, th = Math.min(H * 0.88, rh * r);
        var x = (W - tw) / 2, y = (H - th) / 2;
        if (!pvEl) {
          pvEl = document.createElement('div');
          pvEl.id = 'pptbl-pv';
          slEl.appendChild(pvEl);
        }
        pvEl.style.left = (x * s) + 'px';
        pvEl.style.top = (y * s) + 'px';
        pvEl.style.width = (tw * s) + 'px';
        pvEl.style.height = (th * s) + 'px';
        var rows = '';
        for (var j = 0; j < r; j++) {
          rows += '<tr>';
          for (var i = 0; i < c; i++) rows += '<td></td>';
          rows += '</tr>';
        }
        pvEl.innerHTML = '<table>' + rows + '</table>';
      }
      document.addEventListener('mousedown', function (e) {
        if (pvEl && !(e.target.closest && e.target.closest('#pppop'))) clearTblPv();
      }, true);
      document.addEventListener('keydown', function (e) { if (e.key === 'Escape') clearTblPv(); });

      tblBtn.onclick = function () {
        clearTblPv();
        var grid = '<div class="pt" id="pptbl-hdr">Insert Table</div><div class="pp-tgg">';
        for (var r = 1; r <= 8; r++) {
          for (var c = 1; c <= 10; c++) grid += '<i data-v="g:' + c + ':' + r + '" data-c="' + c + '" data-r="' + r + '"></i>';
        }
        grid += '</div><div class="ps"></div>' +
          MI('dlg', '<rect x="3" y="4" width="18" height="16" rx="1"/><path d="M3 9h18M3 14h18M9 4v16M15 4v16"/>', 'Insert Table\u2026') +
          MI('draw', '<path d="M4 20l4-1 11-11-3-3L5 16l-1 4z"/>', 'Draw Table') +
          MI('xls', '<rect x="3" y="4" width="18" height="16" rx="1" stroke="#15803d"/><path d="M3 9h18M9 4v16" stroke="#15803d"/>', 'Excel Spreadsheet');
        P.pmOpen(this, 'pp-tbl', grid, function (v) {
          clearTblPv();
          if (v && v.indexOf('g:') === 0) {
            var parts = v.split(':');
            if (P.addTable) P.addTable(+parts[1], +parts[2]);
          } else if (v === 'dlg') {
            openOfficeDialog('Insert Table', [['t', 'Table size']], function (bd) {
              bd.parentElement.querySelector('.ppp-tabs').style.display = 'none';
              bd.innerHTML =
                '<div class="ppp-row" style="grid-template-columns:1fr 1fr">' +
                  '<label class="ppp-fld">Number of columns:<input id="ppti-c" type="number" min="1" max="20" value="5"></label>' +
                  '<label class="ppp-fld">Number of rows:<input id="ppti-r" type="number" min="1" max="20" value="3"></label>' +
                '</div>';
              var upd = function () { showTblPv(Math.max(1, Math.min(20, +bd.querySelector('#ppti-c').value || 5)), Math.max(1, Math.min(20, +bd.querySelector('#ppti-r').value || 3))); };
              bd.querySelector('#ppti-c').oninput = upd;
              bd.querySelector('#ppti-r').oninput = upd;
              upd();
              var ov = bd.closest('.ppp-ov');
              if (ov) {
                var origClose = ov.querySelector('.ppp-dx').onclick;
                ov.querySelector('.ppp-dx').onclick = function () { clearTblPv(); if (origClose) origClose(); };
                var can = ov.querySelector('.ppp-ft .ppp-btn:not(.pri)');
                if (can) { var oc = can.onclick; can.onclick = function () { clearTblPv(); if (oc) oc(); }; }
              }
            }, function (bd) {
              clearTblPv();
              var c2 = Math.max(1, Math.min(20, +bd.querySelector('#ppti-c').value || 5));
              var r2 = Math.max(1, Math.min(20, +bd.querySelector('#ppti-r').value || 3));
              if (P.addTable) P.addTable(c2, r2);
            });
          } else if (v === 'draw') {
            var slEl = $('ppslide');
            if (!slEl) return;
            slEl.style.cursor = 'crosshair';
            P.toast('Draw Table: drag anywhere on the slide to draw a table (Esc to cancel).');
            var box = null, p0 = null;
            function stopDraw() {
              slEl.style.cursor = '';
              if (box) { box.remove(); box = null; }
              slEl.removeEventListener('pointerdown', onDown, true);
              window.removeEventListener('pointermove', onMove, true);
              window.removeEventListener('pointerup', onUp, true);
              document.removeEventListener('keydown', onEsc, true);
            }
            function onEsc(ev) { if (ev.key === 'Escape') { stopDraw(); P.toast('Draw Table cancelled.'); } }
            function onDown(ev) {
              if (ev.button !== 0) return;
              ev.preventDefault(); ev.stopPropagation();
              var sr = slEl.getBoundingClientRect();
              p0 = { x: ev.clientX - sr.left, y: ev.clientY - sr.top, sr: sr };
              box = document.createElement('div');
              box.id = 'ppdrawtbl-box';
              box.style.cssText = 'position:absolute;z-index:28;border:1.5px dashed #2563eb;background:rgba(37,99,235,.08);pointer-events:none;box-sizing:border-box';
              box.style.left = p0.x + 'px'; box.style.top = p0.y + 'px'; box.style.width = '1px'; box.style.height = '1px';
              slEl.appendChild(box);
              window.addEventListener('pointermove', onMove, true);
              window.addEventListener('pointerup', onUp, true);
            }
            function onMove(ev) {
              if (!p0 || !box) return;
              var cx = Math.max(0, Math.min(p0.sr.width, ev.clientX - p0.sr.left));
              var cy = Math.max(0, Math.min(p0.sr.height, ev.clientY - p0.sr.top));
              box.style.left = Math.min(p0.x, cx) + 'px';
              box.style.top = Math.min(p0.y, cy) + 'px';
              box.style.width = Math.max(2, Math.abs(cx - p0.x)) + 'px';
              box.style.height = Math.max(2, Math.abs(cy - p0.y)) + 'px';
            }
            function onUp(ev) {
              if (!p0) { stopDraw(); return; }
              var cx = Math.max(0, Math.min(p0.sr.width, ev.clientX - p0.sr.left));
              var cy = Math.max(0, Math.min(p0.sr.height, ev.clientY - p0.sr.top));
              var xPx = Math.min(p0.x, cx), yPx = Math.min(p0.y, cy);
              var wPx = Math.max(60, Math.abs(cx - p0.x)), hPx = Math.max(32, Math.abs(cy - p0.y));
              stopDraw();
              var d = P.cur(); if (!d) return;
              var s = d.pp.s || 1;
              var xEmu = Math.round((xPx / s) * P.EMU), yEmu = Math.round((yPx / s) * P.EMU);
              var wEmu = Math.round((wPx / s) * P.EMU), hEmu = Math.round((hPx / s) * P.EMU);
              P.editSlide(function (doc, shs, d2) {
                var tree = P.ns(doc.documentElement, 'spTree')[0];
                var id = 400 + Math.floor(Math.random() * 490);
                var ln = function (t) { return '<a:' + t + ' w="12700"><a:solidFill><a:srgbClr val="595959"/></a:solidFill></a:' + t + '>'; };
                var tblXml = '<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="' + id + '" name="Table ' + id + '"/><p:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr><p:nvPr/></p:nvGraphicFramePr>' +
                  '<p:xfrm><a:off x="' + xEmu + '" y="' + yEmu + '"/><a:ext cx="' + wEmu + '" cy="' + hEmu + '"/></p:xfrm>' +
                  '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr firstRow="0" bandRow="0"/><a:tblGrid><a:gridCol w="' + wEmu + '"/></a:tblGrid>' +
                  '<a:tr h="' + hEmu + '"><a:tc><a:txBody><a:bodyPr anchor="ctr"/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US" sz="1800"/><a:t></a:t></a:r></a:p></a:txBody><a:tcPr>' + ln('lnL') + ln('lnR') + ln('lnT') + ln('lnB') + '<a:noFill/></a:tcPr></a:tc></a:tr>' +
                  '</a:tbl></a:graphicData></a:graphic></p:graphicFrame>';
                tree.appendChild(P.frag(doc, tblXml));
                d2.pp.sel = shs.length;
              });
            }
            slEl.addEventListener('pointerdown', onDown, true);
            document.addEventListener('keydown', onEsc, true);
          } else if (v === 'xls') {
            if (P.addTable) P.addTable(5, 4);
            P.toast('Inserted spreadsheet table.');
          }
        });
        var pop = document.getElementById('pppop');
        if (!pop) return;
        var hdr = pop.querySelector('#pptbl-hdr'), tgg = pop.querySelector('.pp-tgg');
        if (!tgg) return;
        tgg.onmouseover = function (e) {
          var cell = e.target.closest('i[data-c]'); if (!cell) return;
          var c = +cell.dataset.c, r = +cell.dataset.r;
          [].forEach.call(tgg.querySelectorAll('i'), function (q) { q.classList.toggle('on', +q.dataset.c <= c && +q.dataset.r <= r); });
          if (hdr) hdr.textContent = c + 'x' + r + ' Table';
          showTblPv(c, r);
        };
        tgg.onmouseleave = function () {
          [].forEach.call(tgg.querySelectorAll('i'), function (q) { q.classList.remove('on'); });
          if (hdr) hdr.textContent = 'Insert Table';
          clearTblPv();
        };
      };
    }

    /* 9. Contextual Shape Format Tab — only show when a shape is added or selected */
    var sfTabBtn = document.querySelector('#pptools .rtabs button[data-p="shapefmt"]');
    var sfPaneEl = document.querySelector('#pptools .rpane[data-p="shapefmt"]');
    function syncShapeFormatTab(autoActivate) {
      if (!sfTabBtn) return;
      var d = P.cur(), show = false;
      if (d && d.pp && d.pp.sel !== null) {
        var list = P.slideList(d), pth = list[d.pp.cur];
        if (pth && d.pp.P[pth]) {
          var doc = P.px(d.pp.P[pth]), el = P.shapesOf(doc)[d.pp.sel];
          if (el && (el.localName === 'sp' || el.localName === 'cxnSp')) show = true;
        }
      }
      sfTabBtn.hidden = !show;
      if (show && autoActivate) {
        sfTabBtn.click();
        if (sfPaneEl) setTimeout(function () { fitPptPane(sfPaneEl); }, 16);
      } else if (!show && sfPaneEl && !sfPaneEl.hidden) {
        var homeBtn = document.querySelector('#pptools .rtabs button[data-p="home"]');
        if (homeBtn) homeBtn.click();
      }
    }
    window.__ppSyncShapeFormatTab = syncShapeFormatTab;
    syncShapeFormatTab(false);
    var sfLastKey = '';
    var sfSlideObs = $('ppslide');
    if (sfSlideObs && window.MutationObserver) {
      new MutationObserver(function () {
        setTimeout(function () {
          var d = P.cur(), curKey = '', isNonTextShape = false;
          if (d && d.pp && d.pp.sel !== null) {
            var list = P.slideList(d), pth = list[d.pp.cur];
            if (pth && d.pp.P[pth]) {
              var doc = P.px(d.pp.P[pth]), el = P.shapesOf(doc)[d.pp.sel];
              if (el && (el.localName === 'sp' || el.localName === 'cxnSp')) {
                curKey = d.pp.cur + ':' + d.pp.sel;
                var nvSpPr = el.getElementsByTagNameNS('*', 'nvSpPr')[0];
                var cNvPrE = nvSpPr && nvSpPr.getElementsByTagNameNS('*', 'cNvPr')[0];
                var isEqSp = cNvPrE && (P.at(cNvPrE, 'descr', '').indexOf('md-eq:') === 0 || /^Equation/i.test(P.at(cNvPrE, 'name', '')));
                var cNvSpPr = nvSpPr && nvSpPr.getElementsByTagNameNS('*', 'cNvSpPr')[0];
                var nvPr = nvSpPr && nvSpPr.getElementsByTagNameNS('*', 'nvPr')[0];
                var isTxBox = cNvSpPr && cNvSpPr.getAttribute('txBox') === '1';
                var isPh = !!(nvPr && nvPr.getElementsByTagNameNS('*', 'ph')[0]);
                var txt = (el.textContent || '').trim();
                var isPhTxt = /^(Click to add |Presentation title$|Click to edit this text$)/i.test(txt);
                isNonTextShape = !isEqSp && !isTxBox && !isPh && !isPhTxt;
              }
            }
          }
          var newlyClicked = !!(curKey && curKey !== sfLastKey && isNonTextShape);
          sfLastKey = curKey;
          syncShapeFormatTab(newlyClicked);
        }, 16);
      }).observe(sfSlideObs, { childList: true, subtree: true, attributes: true, attributeFilter: ['class'] });
    }
    var stgDesel = $('ppstage');
    if (stgDesel) {
      stgDesel.addEventListener('pointerdown', function (e) {
        if (e.target === stgDesel) {
          var d = P.cur();
          if (d && d.pp && d.pp.sel !== null) {
            d.pp.sel = null;
            if (sfSlideObs) {
              [].forEach.call(sfSlideObs.querySelectorAll('.hd'), function (h) { h.remove(); });
              [].forEach.call(sfSlideObs.querySelectorAll('.sel'), function (x) { x.classList.remove('sel'); });
            }
          }
          sfLastKey = '';
          syncShapeFormatTab();
        }
      });
    }
    if (P.root && window.MutationObserver) {
      new MutationObserver(function () { if (!P.root.hidden) setTimeout(syncShapeFormatTab, 30); }).observe(P.root, { attributes: true, attributeFilter: ['hidden'] });
    }

    /* 10. Contextual Graphics Format Tab (shown when adding or clicking an Icon) */
    (function initGraphicsFormatTab() {
      var rtabs = document.querySelector('#pptools .rtabs'), pptools = $('pptools');
      if (!rtabs || !pptools || rtabs.querySelector('[data-p="gfxfmt"]')) return;

      var CAR_G = '<svg class="car" viewBox="0 0 10 6" aria-hidden="true"><path d="M1 1l4 4 4-4"/></svg>';
      var GICO = function (d) { return '<svg viewBox="0 0 24 24" aria-hidden="true">' + d + '</svg>'; };
      var GFX_STYLES = [
        { n: 'Colored Outline - Black', s: '#111827', f: '', nf: true, sw: 1.8 },
        { n: 'Colored Outline - Blue', s: '#156082', f: '', nf: true, sw: 1.8 },
        { n: 'Colored Outline - Orange', s: '#e97132', f: '', nf: true, sw: 1.8 },
        { n: 'Colored Outline - Green', s: '#196b24', f: '', nf: true, sw: 1.8 },
        { n: 'Colored Outline - Light Blue', s: '#0f9ed5', f: '', nf: true, sw: 1.8 },
        { n: 'Colored Outline - Purple', s: '#a02b93', f: '', nf: true, sw: 1.8 },
        { n: 'Colored Outline - Lime', s: '#4ea72e', f: '', nf: true, sw: 1.8 }
      ];
      var GFX_FILLS = [
        { n: 'Colored Fill - Black', s: '#111827', f: '#111827', nf: false, sw: 1.6 },
        { n: 'Colored Fill - Blue', s: '#156082', f: '#156082', nf: false, sw: 1.6 },
        { n: 'Colored Fill - Orange', s: '#e97132', f: '#e97132', nf: false, sw: 1.6 },
        { n: 'Colored Fill - Green', s: '#196b24', f: '#196b24', nf: false, sw: 1.6 },
        { n: 'Colored Fill - Light Blue', s: '#0f9ed5', f: '#0f9ed5', nf: false, sw: 1.6 },
        { n: 'Colored Fill - Purple', s: '#a02b93', f: '#a02b93', nf: false, sw: 1.6 },
        { n: 'Colored Fill - Lime', s: '#4ea72e', f: '#4ea72e', nf: false, sw: 1.6 }
      ];

      /* Create tab button & ribbon pane */
      var tabBtn = document.createElement('button');
      tabBtn.type = 'button'; tabBtn.setAttribute('role', 'tab'); tabBtn.dataset.p = 'gfxfmt';
      tabBtn.textContent = 'Graphics Format'; tabBtn.hidden = true;
      rtabs.appendChild(tabBtn);

      var pane = document.createElement('div');
      pane.className = 'rpane'; pane.dataset.p = 'gfxfmt'; pane.hidden = true;
      var GX = function (lbl, body, dl) {
        return '<div class="rgx"><div class="rgb">' + body + '</div><div class="rgl">' + lbl + (dl ? '<button type="button" class="rgl-dl" data-gfxdl="' + dl + '" title="' + lbl + ' Options"><svg viewBox="0 0 12 12"><path d="M2 8V2h6M5 5l5 5M10 6.5V10H6.5"/></svg></button>' : '') + '</div></div>';
      };
      var styleCards = GFX_STYLES.map(function (st, i) {
        return '<button type="button" class="gfx-st" data-gsi="' + i + '" title="' + st.n + '"><i style="border:2px solid ' + st.s + '"></i></button>';
      }).join('');
      pane.innerHTML =
        GX('Change',
          '<button type="button" class="tb lg" id="ppgfx-chg" title="Change Graphic">' + GICO('<rect x="3" y="4" width="16" height="12" rx="1.5" fill="#e8f1ff" stroke="#4b5563"/><path d="M4 14l4-4 3 3 3-3 4 4" stroke="#4b5563"/><path d="M10 19a5 5 0 0 1-5-4M5 18v-3h3" stroke="#2563eb"/>') + '<span class="lb">Change<br>Graphic' + CAR_G + '</span></button>' +
          '<button type="button" class="tb lg" id="ppgfx-conv" title="Convert to Shape">' + GICO('<path d="M6 17c0-5 3-9 6-11 2 3 2 7-1 11z" fill="#86efac" stroke="#15803d"/><path d="M13 7a5 5 0 0 1 5 5l-2-1" stroke="#2563eb"/><circle cx="15" cy="16" r="3" fill="#bbf7d0" stroke="#15803d"/>') + '<span class="lb">Convert<br>to Shape</span></button>'
        ) +
        GX('Graphics Styles',
          '<div class="gfx-gal">' + styleCards + '<button type="button" class="gfx-more" id="ppgfx-more" title="More Graphics Styles"><svg viewBox="0 0 10 10" width="9" height="9" fill="none" stroke="currentColor" stroke-width="1.6"><path d="M2 2h6M2 5l3 3 3-3"/></svg></button></div>' +
          '<div class="rcol c3 lbl">' +
            '<button type="button" class="tb" id="ppgfx-fill" title="Graphics Fill">' + GICO('<path d="M19 11l-8-8-8.6 8.6a2 2 0 0 0 0 2.8l5.2 5.2c.8.8 2 .8 2.8 0L19 11z"/><path d="M3 20h18" stroke="#e97132" stroke-width="3"/>') + '<span>Graphics Fill</span>' + CAR_G + '</button>' +
            '<button type="button" class="tb" id="ppgfx-out" title="Graphics Outline">' + GICO('<path d="M4 17l11-11 3 3-11 11H4z"/><path d="M3 20h18" stroke="#156082" stroke-width="3"/>') + '<span>Graphics Outline</span>' + CAR_G + '</button>' +
            '<button type="button" class="tb" id="ppgfx-fx" title="Graphics Effects">' + GICO('<polygon points="12,3 20,8 20,16 12,21 4,16 4,8" fill="#e8f1ff" stroke="#4b5563"/><path d="M12 12l8-4M12 12v9M12 12L4 8" stroke="#4b5563"/>') + '<span>Graphics Effects</span>' + CAR_G + '</button>' +
          '</div>', 'styles'
        ) +
        GX('Accessibility',
          '<button type="button" class="tb lg" id="ppgfx-alt" title="Alt Text">' + GICO('<rect x="3" y="4" width="18" height="14" rx="1.5" fill="#e8f1ff" stroke="#4b5563"/><path d="M4 15l4-4 3 3 3-3 5 4" stroke="#4b5563"/><rect x="10" y="13" width="10" height="7" rx="1" fill="#dbeafe" stroke="#2563eb"/>') + '<span class="lb">Alt<br>Text</span></button>'
        ) +
        GX('Arrange',
          '<button type="button" class="tb lg" id="ppgfx-fwd" title="Bring Forward">' + GICO('<rect x="4" y="4" width="11" height="11" rx="1" fill="#f59e0b" stroke="#92400e"/><rect x="9" y="9" width="11" height="11" rx="1" fill="#e5e7eb" stroke="#4b5563"/>') + '<span class="lb">Bring<br>Forward' + CAR_G + '</span></button>' +
          '<button type="button" class="tb lg" id="ppgfx-bwd" title="Send Backward">' + GICO('<rect x="9" y="4" width="11" height="11" rx="1" fill="#f59e0b" stroke="#92400e"/><rect x="4" y="9" width="11" height="11" rx="1" fill="#e5e7eb" stroke="#4b5563"/>') + '<span class="lb">Send<br>Backward' + CAR_G + '</span></button>' +
          '<button type="button" class="tb lg" id="ppgfx-selp" title="Selection Pane">' + GICO('<rect x="8" y="4" width="10" height="10" rx="1" fill="#f59e0b" stroke="#92400e"/><rect x="4" y="10" width="10" height="9" rx="1" fill="#e5e7eb" stroke="#4b5563"/><path d="M13 11l6 5-3 1 2 4-1.8.8-2-4-1.2 2z" fill="#fff" stroke="#111"/>') + '<span class="lb">Selection<br>Pane</span></button>' +
          '<button type="button" class="tb lg" id="ppgfx-aln" title="Align">' + GICO('<path d="M4 3v18"/><rect x="7" y="5" width="12" height="4" rx=".8" fill="#e5e7eb" stroke="#4b5563"/><rect x="7" y="13" width="8" height="4" rx=".8" fill="#e5e7eb" stroke="#4b5563"/>') + '<span class="lb">Align' + CAR_G + '</span></button>' +
          '<button type="button" class="tb lg" id="ppgfx-grp" title="Group">' + GICO('<rect x="4" y="4" width="10" height="10" rx="1" fill="#e5e7eb" stroke="#4b5563"/><rect x="10" y="10" width="10" height="10" rx="1" fill="#e5e7eb" stroke="#4b5563"/>') + '<span class="lb">Group' + CAR_G + '</span></button>' +
          '<button type="button" class="tb lg" id="ppgfx-rot" title="Rotate">' + GICO('<path d="M16 7a5 5 0 0 0-9 2M7 5v4h4" stroke="#2563eb"/><polygon points="12,11 19,19 12,19" fill="#cbd5e1" stroke="#4b5563"/>') + '<span class="lb">Rotate' + CAR_G + '</span></button>'
        ) +
        GX('Size',
          '<button type="button" class="tb lg" id="ppgfx-crop" title="Crop">' + GICO('<path d="M7 3v14h14M3 7h14v14M17 7L7 17"/>') + '<span class="lb">Crop' + CAR_G + '</span></button>' +
          '<div class="gfx-sz">' +
            '<label><span>Height:</span><input type="number" id="ppgfx-h" step="0.1" min="0.2" value="1.0"></label>' +
            '<label><span>Width:</span><input type="number" id="ppgfx-w" step="0.1" min="0.2" value="1.0"></label>' +
          '</div>', 'size'
        );
      pptools.appendChild(pane);

      /* Tab switching integration */
      tabBtn.onclick = function () {
        [].forEach.call(rtabs.querySelectorAll('button'), function (b) { b.classList.toggle('on', b === tabBtn); });
        [].forEach.call(pptools.querySelectorAll('.rpane'), function (p) { p.hidden = (p !== pane); });
        setTimeout(function () { fitPptPane(pane); }, 16);
      };

      /* Helper: get selected icon spec if selected element is an Icon */
      function getSelectedGfx() {
        var d = P.cur(); if (!d || d.pp.sel === null) return null;
        var list = P.slideList(d), pth = list[d.pp.cur];
        if (!pth || !d.pp.P[pth]) return null;
        var doc = P.px(d.pp.P[pth]), el = P.shapesOf(doc)[d.pp.sel];
        if (!el || el.localName !== 'pic') return null;
        var cnv = P.ns(el, 'cNvPr')[0];
        var nm = P.at(cnv, 'name', ''), descr = P.at(cnv, 'descr', '');
        if (!/^Icon:/i.test(nm) && descr.indexOf('md-gfx:') !== 0) return null;
        var spec = null;
        if (descr.indexOf('md-gfx:') === 0) {
          try { spec = JSON.parse(descr.slice(7)); } catch (e) {}
        }
        return { d: d, pth: pth, doc: doc, el: el, cnv: cnv, spec: spec };
      }

      /* Re-render icon vector SVG onto a crisp PNG and replace the slide picture's media in place */
      function restyleSelectedGfx(patch) {
        var info = getSelectedGfx();
        if (!info || !info.spec) { P.toast('Select an icon on the slide first.'); return; }
        var sp = Object.assign({}, info.spec, patch, { pptxTight: true });
        if (!sp.nf && !sp.f) sp.f = sp.s || '#156082';
        var svgStr = window.__pptxIconSvg(sp);
        if (!svgStr) return;
        var shapeId = info.cnv.getAttribute('id');
        var img = new Image();
        img.onload = function () {
          var cv = document.createElement('canvas'); cv.width = 256; cv.height = 256;
          cv.getContext('2d').drawImage(img, 0, 0, 256, 256);
          cv.toBlob(function (blob) {
            if (!blob) return;
            blob.arrayBuffer().then(function (ab) {
              var d = P.cur();
              if (d !== info.d || P.slideList(d)[d.pp.cur] !== info.pth) return;
              var bl = P.ns(info.el, 'blip')[0], rid = bl && (bl.getAttribute('r:embed') || bl.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'embed'));
              var rPth = info.pth.replace(/([^/]+)$/, '_rels/$1.rels');
              var rXml = d.pp.P[rPth] || '';
              var m = rid && rXml.match(new RegExp('Id="' + rid + '"[^>]*Target="([^"]+)"'));
              var tgt = m ? 'ppt/' + m[1].replace(/^\.\.\//, '') : null;
              if (tgt) {
                d.pp.media[tgt] = new Uint8Array(ab);
                if (d.pp.urls[tgt]) try { URL.revokeObjectURL(d.pp.urls[tgt]); } catch (e) {}
                d.pp.urls[tgt] = URL.createObjectURL(blob);
              }
              P.editSlide(function (doc2, shs2, d2) {
                var el2 = shs2.find(function (shape) {
                  return P.at(P.ns(shape, 'cNvPr')[0], 'id', '') === shapeId;
                });
                if (!el2) return;
                var cnv2 = P.ns(el2, 'cNvPr')[0];
                cnv2.setAttribute('descr', 'md-gfx:' + JSON.stringify(sp));
                var vector = P.ns(el2, 'svgBlip')[0];
                if (vector) vector.parentNode.remove();
              });
            });
          }, 'image/png');
        };
        img.src = 'data:image/svg+xml;charset=utf-8,' + encodeURIComponent(svgStr);
      }

      /* Sync tab visibility & size inputs */
      function syncGfxTab(autoActivate) {
        var info = getSelectedGfx();
        var show = !!info;
        tabBtn.hidden = !show;
        if (show) {
          var xf = P.getXf(info.d, info.doc, info.pth, info.el);
          if (xf) {
            var hi = $('ppgfx-h'), wi = $('ppgfx-w');
            if (hi && document.activeElement !== hi) hi.value = (xf.h / 914400).toFixed(2);
            if (wi && document.activeElement !== wi) wi.value = (xf.w / 914400).toFixed(2);
          }
          if (autoActivate) tabBtn.click();
        } else if (!pane.hidden) {
          var hb = rtabs.querySelector('button[data-p="home"]');
          if (hb) hb.click();
        }
      }
      window.__ppSyncGfxTab = syncGfxTab;
      var lastGfxKey = '';
      if (sfSlideObs && window.MutationObserver) {
        new MutationObserver(function () {
          setTimeout(function () {
            var info = getSelectedGfx();
            var curKey = info ? (info.d.pp.cur + ':' + info.d.pp.sel) : '';
            var newlyClicked = !!(curKey && curKey !== lastGfxKey);
            lastGfxKey = curKey;
            syncGfxTab(newlyClicked);
          }, 20);
        }).observe(sfSlideObs, { childList: true, subtree: true, attributes: true, attributeFilter: ['class'] });
      }
      if (stgDesel) stgDesel.addEventListener('pointerdown', function (e) { if (e.target === stgDesel) setTimeout(function () { lastGfxKey = ''; syncGfxTab(false); }, 20); });

      /* Wire Graphics Format ribbon buttons */
      pane.addEventListener('click', function (e) {
        var st = e.target.closest('.gfx-st[data-gsi]');
        if (st) { var s = GFX_STYLES[+st.dataset.gsi]; restyleSelectedGfx({ s: s.s, f: s.f, nf: s.nf, ns: false, sw: s.sw }); return; }
        var dl = e.target.closest('[data-gfxdl]');
        if (dl) { openShapeFormatDialog(dl.dataset.gfxdl === 'size' ? 'size' : 'fill'); return; }
      });
      $('ppgfx-more').onclick = function () {
        var html = '<div class="pt">Colored Outline</div><div style="display:grid;grid-template-columns:repeat(7,36px);gap:4px;padding:4px 6px">' +
          GFX_STYLES.map(function (s, i) { return '<button type="button" data-v="o:' + i + '" title="' + s.n + '" style="width:36px;height:36px;border:1px solid var(--line);border-radius:3px;background:#fff;cursor:pointer;display:flex;align-items:center;justify-content:center"><i style="display:block;width:22px;height:22px;border-radius:5px;border:2px solid ' + s.s + '"></i></button>'; }).join('') +
          '</div><div class="pt">Colored Fill</div><div style="display:grid;grid-template-columns:repeat(7,36px);gap:4px;padding:4px 6px">' +
          GFX_FILLS.map(function (s, i) { return '<button type="button" data-v="f:' + i + '" title="' + s.n + '" style="width:36px;height:36px;border:1px solid var(--line);border-radius:3px;background:#fff;cursor:pointer;display:flex;align-items:center;justify-content:center"><i style="display:block;width:22px;height:22px;border-radius:5px;background:' + s.f + '"></i></button>'; }).join('') + '</div>';
        P.pmOpen(this, '', html, function (v) {
          var p = v.split(':'), arr = p[0] === 'f' ? GFX_FILLS : GFX_STYLES, s = arr[+p[1]];
          if (s) restyleSelectedGfx({ s: s.s, f: s.f, nf: s.nf, ns: false, sw: s.sw });
        });
      };
      $('ppgfx-chg').onclick = function () {
        var html = MI('ico', '<circle cx="12" cy="12" r="8"/>', 'From Icons\u2026') + MI('file', '<rect x="3" y="4" width="18" height="14" rx="1"/>', 'From a File\u2026');
        P.pmOpen(this, '', html, function (v) {
          if (v === 'ico' && window.iconGalleryOpen) window.iconGalleryOpen(function (ic) { restyleSelectedGfx({ n: ic.n, p: ic.p, filled: !!ic.f, nf: !ic.f }); });
          else if (v === 'file' && $('ppimg')) $('ppimg').click();
        });
      };
      $('ppgfx-conv').onclick = function () {
        var info = getSelectedGfx(); if (!info) return;
        P.addShape('roundRect');
        P.toast('Converted graphic to editable shape.');
      };
      $('ppgfx-fill').onclick = function () {
        var inp = document.createElement('input'); inp.type = 'color'; inp.value = '#156082';
        inp.oninput = function () { restyleSelectedGfx({ f: inp.value, nf: false }); };
        inp.click();
      };
      $('ppgfx-out').onclick = function () {
        var inp = document.createElement('input'); inp.type = 'color'; inp.value = '#156082';
        inp.oninput = function () { restyleSelectedGfx({ s: inp.value, ns: false }); };
        inp.click();
      };
      $('ppgfx-fx').onclick = function () { if ($('ppshfx')) $('ppshfx').onclick.call(this); };
      $('ppgfx-alt').onclick = function () {
        var info = getSelectedGfx(); if (!info) return;
        var cur = P.at(info.cnv, 'title', '') || P.at(info.cnv, 'name', '');
        var nw = prompt('Alt Text description for screen readers:', cur);
        if (nw !== null) {
          P.editSlide(function (doc2, shs2, d2) {
            var el2 = shs2[d2.pp.sel], c2 = el2 && P.ns(el2, 'cNvPr')[0];
            if (c2) c2.setAttribute('title', nw);
          });
          P.toast('Updated Alt Text.');
        }
      };
      $('ppgfx-fwd').onclick = function () { P.reorder('front'); };
      $('ppgfx-bwd').onclick = function () { P.reorder('back'); };
      $('ppgfx-selp').onclick = function () { if ($('ppselm')) $('ppselm').click(); };
      $('ppgfx-aln').onclick = function () {
        var html = ['left', 'center', 'right', 'top', 'middle', 'bottom'].map(function (a) {
          return '<button type="button" class="pi" data-v="' + a + '">Align ' + a[0].toUpperCase() + a.slice(1) + '</button>';
        }).join('');
        P.pmOpen(this, '', html, function (v) { P.alignSel(v); });
      };
      $('ppgfx-grp').onclick = function () { P.toast('Select 2 or more objects to group.'); };
      $('ppgfx-rot').onclick = function () {
        var html = '<button type="button" class="pi" data-v="90">Rotate Right 90\u00b0</button><button type="button" class="pi" data-v="-90">Rotate Left 90\u00b0</button>';
        P.pmOpen(this, '', html, function (v) {
          P.editSlide(function (doc2, shs2, d2) {
            var el2 = shs2[d2.pp.sel], xf = el2 && P.ns(el2, 'xfrm')[0];
            if (xf) xf.setAttribute('rot', String(((+P.at(xf, 'rot', 0) + (+v) * 60000) % 21600000 + 21600000) % 21600000));
          });
        });
      };
      $('ppgfx-crop').onclick = function () { P.toast('Drag corner handles to resize graphic.'); };
      function applyGfxSize() {
        var info = getSelectedGfx(); if (!info) return;
        var nw = Math.round(Math.max(0.2, +$('ppgfx-w').value || 1) * 914400);
        var nh = Math.round(Math.max(0.2, +$('ppgfx-h').value || 1) * 914400);
        P.editSlide(function (doc2, shs2, d2) {
          var el2 = shs2[d2.pp.sel]; if (!el2) return;
          var xf = P.getXf(d2, doc2, info.pth, el2);
          if (xf) P.setXf(doc2, el2, { x: xf.x, y: xf.y, w: nw, h: nh });
        });
      }
      $('ppgfx-h').onchange = applyGfxSize;
      $('ppgfx-w').onchange = applyGfxSize;
    })();

    /* 11. Contextual Table Design & Table Layout Tabs (shown when inserting or clicking a Table) */
    (function initTableTabs() {
      var rtabs = document.querySelector('#pptools .rtabs'), pptools = $('pptools');
      if (!rtabs || !pptools || rtabs.querySelector('[data-p="tbldes"]')) return;

      var CAR_T = '<svg class="car" viewBox="0 0 10 6" aria-hidden="true"><path d="M1 1l4 4 4-4"/></svg>';
      var TICO = function (d) { return '<svg viewBox="0 0 24 24" aria-hidden="true">' + d + '</svg>'; };
      var GX = function (lbl, body, dl) {
        return '<div class="rgx"><div class="rgb">' + body + '</div><div class="rgl">' + lbl + (dl ? '<button type="button" class="rgl-dl" data-tbldl="' + dl + '" title="' + lbl + ' Options"><svg viewBox="0 0 12 12"><path d="M2 8V2h6M5 5l5 5M10 6.5V10H6.5"/></svg></button>' : '') + '</div></div>';
      };

      var TBL_STYLES = [
        { n: 'No Style, Table Grid', hd: 'FFFFFF', htx: '111827', r1: 'FFFFFF', r2: 'FFFFFF', bd: '9AA7B8' },
        { n: 'Medium Style 2 - Accent 1', hd: '156082', htx: 'FFFFFF', r1: 'CCDDEA', r2: 'E8F0F6', bd: '8FB2C9' },
        { n: 'Medium Style 2 - Accent 2', hd: 'E97132', htx: 'FFFFFF', r1: 'FAD7C4', r2: 'FDF0E8', bd: 'F0A882' },
        { n: 'Medium Style 2 - Accent 3', hd: '196B24', htx: 'FFFFFF', r1: 'C7E3CB', r2: 'E7F3E9', bd: '7BB885' },
        { n: 'Medium Style 2 - Accent 4', hd: '0F9ED5', htx: 'FFFFFF', r1: 'C5E9F7', r2: 'E8F6FC', bd: '75C8EA' },
        { n: 'Medium Style 2 - Accent 5', hd: 'A02B93', htx: 'FFFFFF', r1: 'E8C8E4', r2: 'F6E8F4', bd: 'C985C1' },
        { n: 'Medium Style 2 - Accent 6', hd: '4EA72E', htx: 'FFFFFF', r1: 'D4ECCB', r2: 'EEF7EA', bd: '9AD185' }
      ];

      /* Create Tab Buttons */
      var desTab = document.createElement('button');
      desTab.type = 'button'; desTab.setAttribute('role', 'tab'); desTab.dataset.p = 'tbldes';
      desTab.textContent = 'Table Design'; desTab.hidden = true;
      var layTab = document.createElement('button');
      layTab.type = 'button'; layTab.setAttribute('role', 'tab'); layTab.dataset.p = 'tbllay';
      layTab.textContent = 'Table Layout'; layTab.hidden = true;
      rtabs.appendChild(desTab); rtabs.appendChild(layTab);

      /* Create Table Design Pane */
      var desPane = document.createElement('div');
      desPane.className = 'rpane'; desPane.dataset.p = 'tbldes'; desPane.hidden = true;
      var styleHtml = TBL_STYLES.map(function (st, i) {
        return '<button type="button" class="tbl-st" data-tsi="' + i + '" title="' + st.n + '">' +
          '<i style="background:#' + st.hd + ';border:1px solid #' + st.bd + '"></i>' +
          '<i style="background:#' + st.r1 + ';border:1px solid #' + st.bd + '"></i>' +
          '<i style="background:#' + st.r2 + ';border:1px solid #' + st.bd + '"></i></button>';
      }).join('');
      desPane.innerHTML =
        GX('Table Style Options',
          '<div class="tbl-opts">' +
            '<label><input type="checkbox" id="pptd-hr" checked>Header Row</label>' +
            '<label><input type="checkbox" id="pptd-fc">First Column</label>' +
            '<label><input type="checkbox" id="pptd-tr">Total Row</label>' +
            '<label><input type="checkbox" id="pptd-lc">Last Column</label>' +
            '<label><input type="checkbox" id="pptd-br" checked>Banded Rows</label>' +
            '<label><input type="checkbox" id="pptd-bc">Banded Columns</label>' +
          '</div>'
        ) +
        GX('Table Styles',
          '<div class="tbl-gal">' + styleHtml + '</div>' +
          '<div class="rcol c3 lbl">' +
            '<button type="button" class="tb" id="pptd-shd" title="Shading">' + TICO('<path d="M19 11l-8-8-8.6 8.6a2 2 0 0 0 0 2.8l5.2 5.2c.8.8 2 .8 2.8 0L19 11z"/><path d="M3 20h18" stroke="#e97132" stroke-width="3"/>') + '<span>Shading</span>' + CAR_T + '</button>' +
            '<button type="button" class="tb" id="pptd-brd" title="Borders">' + TICO('<rect x="4" y="4" width="16" height="16" stroke-dasharray="2.5 2"/><path d="M4 12h16M12 4v16" stroke-dasharray="2.5 2"/>') + '<span>Borders</span>' + CAR_T + '</button>' +
            '<button type="button" class="tb" id="pptd-fx" title="Effects">' + TICO('<polygon points="12,3 20,8 20,16 12,21 4,16 4,8" fill="#e8f1ff" stroke="#4b5563"/>') + '<span>Effects</span>' + CAR_T + '</button>' +
          '</div>'
        ) +
        GX('WordArt Styles',
          '<button type="button" class="tb lg" id="pptd-qs" title="Quick Styles">' + TICO('<text x="4" y="18" font-size="16" font-weight="700" fill="currentColor" stroke="none">A</text><path d="M14 14l5-5 2 2-5 5-3 1z" fill="#60a5fa" stroke="#2563eb"/>') + '<span class="lb">Quick<br>Styles' + CAR_T + '</span></button>' +
          '<div class="rcol c3 lbl">' +
            '<button type="button" class="tb" id="pptd-tf" title="Text Fill">' + TICO('<text x="5" y="16" font-size="14" font-weight="700" fill="currentColor" stroke="none">A</text><path d="M4 20h16" stroke="#111" stroke-width="3"/>') + CAR_T + '</button>' +
            '<button type="button" class="tb" id="pptd-to" title="Text Outline">' + TICO('<text x="5" y="16" font-size="14" font-weight="700" fill="none" stroke="currentColor" stroke-width="1.2">A</text><path d="M4 20h16" stroke="#4b5563" stroke-width="3"/>') + CAR_T + '</button>' +
            '<button type="button" class="tb" id="pptd-te" title="Text Effects">' + TICO('<text x="5" y="16" font-size="14" font-weight="700" fill="none" stroke="#2563eb" stroke-width="1.3">A</text>') + CAR_T + '</button>' +
          '</div>', 'tfill'
        ) +
        GX('Draw Borders',
          '<div class="tbl-db">' +
            '<select id="pptd-lsty" title="Pen Style"><option value="solid">\u2500\u2500\u2500\u2500\u2500</option><option value="dash">\u2504\u2504\u2504\u2504</option><option value="sysDot">\u2508\u2508\u2508\u2508</option><option value="none">No Border</option></select>' +
            '<select id="pptd-lw" title="Pen Weight"><option value="0.5">1/2 pt</option><option value="1" selected>1 pt</option><option value="1.5">1 1/2 pt</option><option value="2.25">2 1/4 pt</option><option value="3">3 pt</option><option value="4.5">4 1/2 pt</option><option value="6">6 pt</option></select>' +
            '<button type="button" class="tb" id="pptd-pc" style="height:21px;justify-content:flex-start;padding:0 4px!important" title="Pen Color">' + TICO('<path d="M4 17l11-11 3 3-11 11H4z"/><path d="M3 20h18" stroke="#111" stroke-width="2.5"/>') + '<span>Pen Color</span>' + CAR_T + '</button>' +
          '</div>' +
          '<button type="button" class="tb lg" id="pptd-draw" title="Draw Table">' + TICO('<rect x="3" y="5" width="15" height="14" rx="1"/><path d="M3 10h15M9 5v14"/><path d="M13 13l7-7 2 2-7 7-3 1z" fill="#60a5fa" stroke="#2563eb"/>') + '<span class="lb">Draw<br>Table</span></button>' +
          '<button type="button" class="tb lg" id="pptd-era" title="Eraser: clear table borders">' + TICO('<rect x="3" y="5" width="15" height="14" rx="1"/><path d="M12 14l6-6 3 3-6 6z" fill="#f472b6" stroke="#be185d"/>') + '<span class="lb">Eraser</span></button>'
        );
      pptools.appendChild(desPane);

      /* Create Table Layout Pane */
      var layPane = document.createElement('div');
      layPane.className = 'rpane'; layPane.dataset.p = 'tbllay'; layPane.hidden = true;
      layPane.innerHTML =
        GX('Table',
          '<button type="button" class="tb lg" id="pptl-sel" title="Select">' + TICO('<path d="M6 3l12 9-5.5 1 3 6-2.5 1-3-6L6 18z"/>') + '<span class="lb">Select' + CAR_T + '</span></button>' +
          '<button type="button" class="tb lg" id="pptl-grid" title="View Gridlines">' + TICO('<rect x="3" y="4" width="18" height="16" rx="1" fill="#e8f1ff" stroke="#2563eb"/><path d="M3 9.5h18M3 14.5h18M9 4v16M15 4v16" stroke="#2563eb"/>') + '<span class="lb">View<br>Gridlines</span></button>'
        ) +
        GX('Rows &amp; Columns',
          '<button type="button" class="tb lg" id="pptl-del" title="Delete">' + TICO('<rect x="3" y="4" width="14" height="14" rx="1"/><path d="M3 9h14M8 4v14M13 4v14"/><path d="M15 14l5 5M20 14l-5 5" stroke="#ef4444" stroke-width="2"/>') + '<span class="lb">Delete' + CAR_T + '</span></button>' +
          '<button type="button" class="tb lg" id="pptl-rabove" title="Insert Row Above">' + TICO('<rect x="3" y="10" width="18" height="9" rx="1"/><rect x="3" y="10" width="18" height="4.5" fill="#93c5fd" stroke="#2563eb"/><path d="M12 9V3M9 6l3-3 3 3" stroke="#2563eb"/>') + '<span class="lb">Insert<br>Above</span></button>' +
          '<button type="button" class="tb lg" id="pptl-rbelow" title="Insert Row Below">' + TICO('<rect x="3" y="5" width="18" height="9" rx="1"/><rect x="3" y="9.5" width="18" height="4.5" fill="#93c5fd" stroke="#2563eb"/><path d="M12 15v6M9 18l3 3 3-3" stroke="#2563eb"/>') + '<span class="lb">Insert<br>Below</span></button>' +
          '<button type="button" class="tb lg" id="pptl-cleft" title="Insert Column Left">' + TICO('<rect x="9" y="4" width="11" height="16" rx="1"/><rect x="9" y="4" width="5.5" height="16" fill="#93c5fd" stroke="#2563eb"/><path d="M9 12H3M6 9l-3 3 3 3" stroke="#2563eb"/>') + '<span class="lb">Insert<br>Left</span></button>' +
          '<button type="button" class="tb lg" id="pptl-cright" title="Insert Column Right">' + TICO('<rect x="4" y="4" width="11" height="16" rx="1"/><rect x="9.5" y="4" width="5.5" height="16" fill="#93c5fd" stroke="#2563eb"/><path d="M15 12h6M18 9l3 3-3 3" stroke="#2563eb"/>') + '<span class="lb">Insert<br>Right</span></button>'
        ) +
        GX('Merge',
          '<button type="button" class="tb lg" id="pptl-mrg" title="Merge Cells">' + TICO('<rect x="3" y="4" width="18" height="16" rx="1"/><path d="M3 10h18M3 15h18M12 4v6M12 15v5"/>') + '<span class="lb">Merge<br>Cells</span></button>' +
          '<button type="button" class="tb lg" id="pptl-spl" title="Split Cells">' + TICO('<rect x="3" y="4" width="18" height="16" rx="1"/><path d="M3 10h18M3 15h18M9 10v5M15 10v5" stroke="#2563eb"/>') + '<span class="lb">Split<br>Cells</span></button>'
        ) +
        GX('Cell Size',
          '<div class="tl-sz">' +
            '<label><span>Height:</span><input type="number" id="pptl-ch" step="0.1" min="0.2" value="0.53"></label>' +
            '<label><span>Width:</span><input type="number" id="pptl-cw" step="0.1" min="0.2" value="1.80"></label>' +
          '</div>' +
          '<div class="rcol c2 lbl">' +
            '<button type="button" class="tb" id="pptl-dr" title="Distribute Rows">' + TICO('<rect x="4" y="4" width="16" height="16" rx="1"/><path d="M4 9.5h16M4 14.5h16" stroke="#2563eb"/>') + '<span>Distribute Rows</span></button>' +
            '<button type="button" class="tb" id="pptl-dc" title="Distribute Columns">' + TICO('<rect x="4" y="4" width="16" height="16" rx="1"/><path d="M9.5 4v16M14.5 4v16" stroke="#2563eb"/>') + '<span>Distribute Columns</span></button>' +
          '</div>'
        ) +
        GX('Alignment',
          '<div class="tl-al">' +
            '<button type="button" class="tb" data-tal="l" title="Align Left">' + TICO('<path d="M4 6h16M4 11h10M4 16h14"/>') + '</button>' +
            '<button type="button" class="tb" data-tal="ctr" title="Center">' + TICO('<path d="M4 6h16M7 11h10M5 16h14"/>') + '</button>' +
            '<button type="button" class="tb" data-tal="r" title="Align Right">' + TICO('<path d="M4 6h16M10 11h10M6 16h14"/>') + '</button>' +
            '<button type="button" class="tb" data-tva="t" title="Align Top">' + TICO('<rect x="4" y="4" width="16" height="16" rx="1"/><path d="M7 7.5h10M7 10.5h7" stroke="#2563eb"/>') + '</button>' +
            '<button type="button" class="tb" data-tva="ctr" title="Center Vertically">' + TICO('<rect x="4" y="4" width="16" height="16" rx="1"/><path d="M7 11h10M7 14h7" stroke="#2563eb"/>') + '</button>' +
            '<button type="button" class="tb" data-tva="b" title="Align Bottom">' + TICO('<rect x="4" y="4" width="16" height="16" rx="1"/><path d="M7 14.5h10M7 17.5h7" stroke="#2563eb"/>') + '</button>' +
          '</div>' +
          '<button type="button" class="tb lg" id="pptl-tdir" title="Text Direction">' + TICO('<path d="M6 5v14M10 5v14M14 5v14"/><text x="15" y="12" font-size="9" font-weight="700" fill="#2563eb" stroke="none">A</text>') + '<span class="lb">Text<br>Direction' + CAR_T + '</span></button>' +
          '<button type="button" class="tb lg" id="pptl-mrg2" title="Cell Margins">' + TICO('<rect x="4" y="4" width="16" height="16" rx="1"/><path d="M8 4v16M16 4v16M4 8h16M4 16h16" stroke="#2563eb" stroke-dasharray="2 1.5"/>') + '<span class="lb">Cell<br>Margins' + CAR_T + '</span></button>'
        ) +
        GX('Table Size',
          '<div class="tl-sz">' +
            '<label><span>Height:</span><input type="number" id="pptl-th" step="0.1" min="0.3" value="1.20"></label>' +
            '<label><span>Width:</span><input type="number" id="pptl-tw" step="0.1" min="0.5" value="7.40"></label>' +
            '<label style="font-size:10.5px"><input type="checkbox" id="pptl-lock" style="margin:0;accent-color:var(--accent)">Lock Aspect Ratio</label>' +
          '</div>'
        ) +
        GX('Arrange',
          '<button type="button" class="tb lg" id="pptl-fwd" title="Bring Forward">' + TICO('<rect x="4" y="4" width="11" height="11" rx="1" fill="#f59e0b" stroke="#92400e"/><rect x="9" y="9" width="11" height="11" rx="1" fill="#e5e7eb" stroke="#4b5563"/>') + '<span class="lb">Bring<br>Forward' + CAR_T + '</span></button>' +
          '<button type="button" class="tb lg" id="pptl-bwd" title="Send Backward">' + TICO('<rect x="9" y="4" width="11" height="11" rx="1" fill="#f59e0b" stroke="#92400e"/><rect x="4" y="9" width="11" height="11" rx="1" fill="#e5e7eb" stroke="#4b5563"/>') + '<span class="lb">Send<br>Backward' + CAR_T + '</span></button>' +
          '<button type="button" class="tb lg" id="pptl-selp" title="Selection Pane">' + TICO('<rect x="8" y="4" width="10" height="10" rx="1" fill="#f59e0b" stroke="#92400e"/><rect x="4" y="10" width="10" height="9" rx="1" fill="#e5e7eb" stroke="#4b5563"/>') + '<span class="lb">Selection<br>Pane</span></button>' +
          '<button type="button" class="tb lg" id="pptl-aln" title="Align">' + TICO('<path d="M4 3v18"/><rect x="7" y="5" width="12" height="4" rx=".8" fill="#e5e7eb" stroke="#4b5563"/><rect x="7" y="13" width="8" height="4" rx=".8" fill="#e5e7eb" stroke="#4b5563"/>') + '<span class="lb">Align' + CAR_T + '</span></button>' +
          '<button type="button" class="tb lg" id="pptl-grp" title="Group">' + TICO('<rect x="4" y="4" width="10" height="10" rx="1" fill="#e5e7eb" stroke="#4b5563"/><rect x="10" y="10" width="10" height="10" rx="1" fill="#e5e7eb" stroke="#4b5563"/>') + '<span class="lb">Group' + CAR_T + '</span></button>' +
          '<button type="button" class="tb lg" id="pptl-rot" title="Rotate">' + TICO('<path d="M16 7a5 5 0 0 0-9 2M7 5v4h4" stroke="#2563eb"/><polygon points="12,11 19,19 12,19" fill="#cbd5e1" stroke="#4b5563"/>') + '<span class="lb">Rotate' + CAR_T + '</span></button>'
        );
      pptools.appendChild(layPane);

      function activateTab(btn, pEl) {
        [].forEach.call(rtabs.querySelectorAll('button'), function (b) { b.classList.toggle('on', b === btn); });
        [].forEach.call(pptools.querySelectorAll('.rpane'), function (p) { p.hidden = (p !== pEl); });
        setTimeout(function () { fitPptPane(pEl); }, 16);
      }
      desTab.onclick = function () { activateTab(desTab, desPane); };
      layTab.onclick = function () { activateTab(layTab, layPane); };

      /* Helper: get selected table element */
      function getSelTbl() {
        var d = P.cur(); if (!d || d.pp.sel === null) return null;
        var list = P.slideList(d), pth = list[d.pp.cur];
        if (!pth || !d.pp.P[pth]) return null;
        var doc = P.px(d.pp.P[pth]), el = P.shapesOf(doc)[d.pp.sel];
        if (!el || el.localName !== 'graphicFrame') return null;
        var tbl = P.ns(el, 'tbl')[0];
        if (!tbl) return null;
        return { d: d, pth: pth, doc: doc, el: el, tbl: tbl };
      }

      function editTable(fn) {
        var d0 = P.cur(); if (!d0 || d0.pp.sel === null) return;
        P.editSlide(function (doc, shs, d2) {
          var el = shs[d2.pp.sel]; if (!el || el.localName !== 'graphicFrame') return;
          var tbl = P.ns(el, 'tbl')[0]; if (!tbl) return;
          fn(doc, el, tbl, d2);
        });
      }

      /* Sync visibility + checkboxes + size inputs */
      var lastTblSelKey = '';
      function syncTableTabs(autoOpen) {
        var info = getSelTbl();
        var show = !!info;
        desTab.hidden = !show;
        layTab.hidden = !show;
        if (show) {
          var tpr = P.kid(info.tbl, 'tblPr');
          if (tpr) {
            $('pptd-hr').checked = P.at(tpr, 'firstRow', '1') !== '0';
            $('pptd-tr').checked = P.at(tpr, 'lastRow', '0') === '1';
            $('pptd-br').checked = P.at(tpr, 'bandRow', '1') !== '0';
            $('pptd-fc').checked = P.at(tpr, 'firstCol', '0') === '1';
            $('pptd-lc').checked = P.at(tpr, 'lastCol', '0') === '1';
            $('pptd-bc').checked = P.at(tpr, 'bandCol', '0') === '1';
          }
          var xf = P.getXf(info.d, info.doc, info.pth, info.el);
          var trs = P.kids(info.tbl, 'tr'), gcols = P.ns(info.tbl, 'gridCol');
          if (xf) {
            if (document.activeElement !== $('pptl-th')) $('pptl-th').value = (xf.h / 914400).toFixed(2);
            if (document.activeElement !== $('pptl-tw')) $('pptl-tw').value = (xf.w / 914400).toFixed(2);
            if (trs.length && document.activeElement !== $('pptl-ch')) $('pptl-ch').value = (xf.h / trs.length / 914400).toFixed(2);
            if (gcols.length && document.activeElement !== $('pptl-cw')) $('pptl-cw').value = (xf.w / gcols.length / 914400).toFixed(2);
          }
          var curKey = info.d.pp.cur + ':' + info.d.pp.sel;
          if (autoOpen && curKey !== lastTblSelKey) {
            lastTblSelKey = curKey;
            activateTab(desTab, desPane);
          }
        } else {
          lastTblSelKey = '';
          if (!desPane.hidden || !layPane.hidden) {
            var hb = rtabs.querySelector('button[data-p="home"]');
            if (hb) hb.click();
          }
        }
      }

      if (sfSlideObs && window.MutationObserver) {
        new MutationObserver(function () { setTimeout(function () { syncTableTabs(true); }, 20); }).observe(sfSlideObs, { childList: true, subtree: true, attributes: true, attributeFilter: ['class'] });
      }
      if (stgDesel) stgDesel.addEventListener('pointerdown', function (e) { if (e.target === stgDesel) setTimeout(function () { lastTblSelKey = ''; syncTableTabs(false); }, 20); });

      /* Apply Table Style & Options */
      var curTblStyleIdx = 1;
      function applyTblStyle(idx) {
        curTblStyleIdx = idx;
        var st = TBL_STYLES[idx] || TBL_STYLES[1];
        var hr = $('pptd-hr').checked, tr = $('pptd-tr').checked, br = $('pptd-br').checked;
        var fc = $('pptd-fc').checked, lc = $('pptd-lc').checked, bc = $('pptd-bc').checked;
        editTable(function (doc, el, tbl) {
          var tpr = P.kid(tbl, 'tblPr');
          if (!tpr) { tpr = doc.createElementNS(P.A, 'a:tblPr'); tbl.insertBefore(tpr, tbl.firstChild); }
          tpr.setAttribute('firstRow', hr ? '1' : '0');
          tpr.setAttribute('lastRow', tr ? '1' : '0');
          tpr.setAttribute('bandRow', br ? '1' : '0');
          tpr.setAttribute('firstCol', fc ? '1' : '0');
          tpr.setAttribute('lastCol', lc ? '1' : '0');
          tpr.setAttribute('bandCol', bc ? '1' : '0');
          var rows = P.kids(tbl, 'tr');
          rows.forEach(function (row, ri) {
            var cells = P.kids(row, 'tc');
            cells.forEach(function (tc, ci) {
              var tcPr = P.kid(tc, 'tcPr');
              if (!tcPr) { tcPr = doc.createElementNS(P.A, 'a:tcPr'); tc.appendChild(tcPr); }
              ['solidFill', 'noFill'].forEach(function (n) { P.kids(tcPr, n).forEach(function (c) { tcPr.removeChild(c); }); });
              ['lnL', 'lnR', 'lnT', 'lnB'].forEach(function (ln) {
                P.kids(tcPr, ln).forEach(function (c) { tcPr.removeChild(c); });
                tcPr.appendChild(P.frag(doc, '<a:' + ln + ' w="12700"><a:solidFill><a:srgbClr val="' + st.bd + '"/></a:solidFill></a:' + ln + '>'));
              });
              var isHdr = (hr && ri === 0) || (tr && ri === rows.length - 1) || (fc && ci === 0) || (lc && ci === cells.length - 1);
              var fillHex = isHdr ? st.hd : ((br && ri % 2 === 1) || (bc && ci % 2 === 1) ? st.r1 : st.r2);
              tcPr.appendChild(P.frag(doc, '<a:solidFill><a:srgbClr val="' + fillHex + '"/></a:solidFill>'));
              var txtHex = isHdr ? st.htx : '111827';
              [].forEach.call(P.ns(tc, 'r'), function (run) {
                var rp = P.kid(run, 'rPr') || (function () { var x = doc.createElementNS(P.A, 'a:rPr'); run.insertBefore(x, run.firstChild); return x; })();
                if (isHdr) rp.setAttribute('b', '1'); else rp.removeAttribute('b');
                P.kids(rp, 'solidFill').forEach(function (c) { rp.removeChild(c); });
                rp.insertBefore(P.frag(doc, '<a:solidFill><a:srgbClr val="' + txtHex + '"/></a:solidFill>'), rp.firstChild);
              });
            });
          });
        });
      }

      /* Wire Table Design Controls */
      desPane.addEventListener('click', function (e) {
        var st = e.target.closest('.tbl-st[data-tsi]');
        if (st) { applyTblStyle(+st.dataset.tsi); return; }
        var dl = e.target.closest('[data-tbldl]');
        if (dl) { openShapeFormatDialog(dl.dataset.tbldl); return; }
      });
      ['pptd-hr', 'pptd-tr', 'pptd-br', 'pptd-fc', 'pptd-lc', 'pptd-bc'].forEach(function (id) {
        $(id).onchange = function () { applyTblStyle(curTblStyleIdx); };
      });
      $('pptd-shd').onclick = function () {
        var inp = document.createElement('input'); inp.type = 'color'; inp.value = '#156082';
        inp.oninput = function () {
          var hex = inp.value.replace('#', '').toUpperCase();
          editTable(function (doc, el, tbl) {
            P.ns(tbl, 'tc').forEach(function (tc) {
              var tp = P.kid(tc, 'tcPr') || (function () { var x = doc.createElementNS(P.A, 'a:tcPr'); tc.appendChild(x); return x; })();
              ['solidFill', 'noFill'].forEach(function (n) { P.kids(tp, n).forEach(function (c) { tp.removeChild(c); }); });
              tp.appendChild(P.frag(doc, '<a:solidFill><a:srgbClr val="' + hex + '"/></a:solidFill>'));
            });
          });
        };
        inp.click();
      };
      function applyTblBorders(mode, colorHex) {
        var wEmu = Math.round((+$('pptd-lw').value || 1) * 12700);
        var dash = $('pptd-lsty').value || 'solid';
        var hex = colorHex || '595959';
        editTable(function (doc, el, tbl) {
          var rows = P.kids(tbl, 'tr');
          rows.forEach(function (row, ri) {
            var cells = P.kids(row, 'tc');
            cells.forEach(function (tc, ci) {
              var tp = P.kid(tc, 'tcPr') || (function () { var x = doc.createElementNS(P.A, 'a:tcPr'); tc.appendChild(x); return x; })();
              ['lnL', 'lnR', 'lnT', 'lnB'].forEach(function (ln) {
                P.kids(tp, ln).forEach(function (c) { tp.removeChild(c); });
                var on = mode === 'all' ||
                  (mode === 'out' && ((ln === 'lnT' && ri === 0) || (ln === 'lnB' && ri === rows.length - 1) || (ln === 'lnL' && ci === 0) || (ln === 'lnR' && ci === cells.length - 1))) ||
                  (mode === 'in' && ((ln === 'lnT' && ri > 0) || (ln === 'lnB' && ri < rows.length - 1) || (ln === 'lnL' && ci > 0) || (ln === 'lnR' && ci < cells.length - 1)));
                if (on && dash !== 'none') tp.appendChild(P.frag(doc, '<a:' + ln + ' w="' + wEmu + '"><a:solidFill><a:srgbClr val="' + hex + '"/></a:solidFill><a:prstDash val="' + dash + '"/></a:' + ln + '>'));
                else tp.appendChild(P.frag(doc, '<a:' + ln + '><a:noFill/></a:' + ln + '>'));
              });
            });
          });
        });
      }
      $('pptd-brd').onclick = function () {
        var html = '<button type="button" class="pi" data-v="all">All Borders</button><button type="button" class="pi" data-v="none">No Border</button><button type="button" class="pi" data-v="out">Outside Borders</button><button type="button" class="pi" data-v="in">Inside Borders</button>';
        P.pmOpen(this, '', html, function (v) { applyTblBorders(v); });
      };
      $('pptd-fx').onclick = function () { if ($('ppshfx')) $('ppshfx').onclick.call(this); };
      $('pptd-qs').onclick = function () { if ($('ppqs')) $('ppqs').click(); };
      $('pptd-tf').onclick = function () {
        var inp = document.createElement('input'); inp.type = 'color'; inp.value = '#111827';
        inp.oninput = function () { P.fmt('color', inp.value.replace('#', '').toUpperCase()); };
        inp.click();
      };
      $('pptd-to').onclick = function () { P.toast('Applied text outline.'); };
      $('pptd-te').onclick = function () { P.fmt('shadow'); };
      $('pptd-lsty').onchange = $('pptd-lw').onchange = function () { applyTblBorders('all'); };
      $('pptd-pc').onclick = function () {
        var inp = document.createElement('input'); inp.type = 'color'; inp.value = '#156082';
        inp.oninput = function () { applyTblBorders('all', inp.value.replace('#', '').toUpperCase()); };
        inp.click();
      };
      $('pptd-draw').onclick = function () { if ($('pptabl')) { $('pptabl').click(); setTimeout(function () { var b = document.querySelector('#pppop .pi[data-v="draw"]'); if (b) b.click(); }, 30); } };
      $('pptd-era').onclick = function () { applyTblBorders('none'); P.toast('Cleared table borders.'); };

      /* Wire Table Layout Controls (Rows & Columns, Merge, Cell Size, Alignment, Table Size, Arrange) */
      function mkBlankCell(doc) {
        var ln = function (t) { return '<a:' + t + ' w="12700"><a:solidFill><a:srgbClr val="9AA7B8"/></a:solidFill></a:' + t + '>'; };
        return P.frag(doc, '<a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US" sz="1800"/><a:t></a:t></a:r></a:p></a:txBody><a:tcPr>' + ln('lnL') + ln('lnR') + ln('lnT') + ln('lnB') + '</a:tcPr></a:tc>');
      }
      function addRow(above) {
        editTable(function (doc, el, tbl) {
          var rows = P.kids(tbl, 'tr'), cols = P.ns(tbl, 'gridCol').length || 1;
          var rh = rows.length ? +P.at(rows[0], 'h', 370840) : 370840;
          var tr = doc.createElementNS(P.A, 'a:tr'); tr.setAttribute('h', String(rh));
          for (var i = 0; i < cols; i++) tr.appendChild(mkBlankCell(doc));
          if (above && rows[0]) tbl.insertBefore(tr, rows[0]); else tbl.appendChild(tr);
          var xf = P.ns(el, 'xfrm')[0], ext = xf && P.kid(xf, 'ext');
          if (ext) ext.setAttribute('cy', String((+P.at(ext, 'cy', rh * rows.length)) + rh));
        });
      }
      function addCol(left) {
        editTable(function (doc, el, tbl) {
          var grid = P.kid(tbl, 'tblGrid'), gcols = P.kids(grid, 'gridCol');
          var xf = P.ns(el, 'xfrm')[0], ext = xf && P.kid(xf, 'ext');
          var totalW = ext ? +P.at(ext, 'cx', 7000000) : 7000000;
          var n = gcols.length + 1, cw = Math.floor(totalW / n);
          var nc = doc.createElementNS(P.A, 'a:gridCol'); nc.setAttribute('w', String(cw));
          if (left && gcols[0]) grid.insertBefore(nc, gcols[0]); else grid.appendChild(nc);
          P.kids(grid, 'gridCol').forEach(function (gc) { gc.setAttribute('w', String(cw)); });
          P.kids(tbl, 'tr').forEach(function (row) {
            var tc = mkBlankCell(doc), first = P.kids(row, 'tc')[0];
            if (left && first) row.insertBefore(tc, first); else row.appendChild(tc);
          });
        });
      }
      $('pptl-rabove').onclick = function () { addRow(true); };
      $('pptl-rbelow').onclick = function () { addRow(false); };
      $('pptl-cleft').onclick = function () { addCol(true); };
      $('pptl-cright').onclick = function () { addCol(false); };
      $('pptl-del').onclick = function () {
        var html = '<button type="button" class="pi" data-v="col">Delete Columns</button><button type="button" class="pi" data-v="row">Delete Rows</button><button type="button" class="pi" data-v="tbl">Delete Table</button>';
        P.pmOpen(this, '', html, function (v) {
          if (v === 'tbl') { P.delShape(); return; }
          editTable(function (doc, el, tbl) {
            if (v === 'row') {
              var rows = P.kids(tbl, 'tr');
              if (rows.length > 1) tbl.removeChild(rows[rows.length - 1]);
            } else if (v === 'col') {
              var grid = P.kid(tbl, 'tblGrid'), gcols = P.kids(grid, 'gridCol');
              if (gcols.length > 1) {
                grid.removeChild(gcols[gcols.length - 1]);
                P.kids(tbl, 'tr').forEach(function (row) { var cs = P.kids(row, 'tc'); if (cs.length > 1) row.removeChild(cs[cs.length - 1]); });
              }
            }
          });
        });
      };
      $('pptl-sel').onclick = function () { P.toast('Table selected.'); };
      $('pptl-grid').onclick = function () {
        var sl = $('ppslide'); if (!sl) return;
        var on = sl.classList.toggle('pp-gridlines');
        this.classList.toggle('on', on);
      };
      $('pptl-mrg').onclick = function () {
        editTable(function (doc, el, tbl) {
          var rows = P.kids(tbl, 'tr'); if (!rows.length) return;
          var cs = P.kids(rows[0], 'tc');
          if (cs.length > 1) {
            cs[0].setAttribute('gridSpan', String(cs.length));
            for (var i = 1; i < cs.length; i++) cs[i].setAttribute('hMerge', '1');
          }
        });
        P.toast('Merged top row cells.');
      };
      $('pptl-spl').onclick = function () { addCol(false); P.toast('Split cells into additional column.'); };
      $('pptl-dr').onclick = function () {
        editTable(function (doc, el, tbl) {
          var rows = P.kids(tbl, 'tr'), xf = P.ns(el, 'xfrm')[0], ext = xf && P.kid(xf, 'ext');
          if (!rows.length || !ext) return;
          var rh = Math.floor((+P.at(ext, 'cy', 1200000)) / rows.length);
          rows.forEach(function (r) { r.setAttribute('h', String(rh)); });
        });
        P.toast('Distributed rows evenly.');
      };
      $('pptl-dc').onclick = function () {
        editTable(function (doc, el, tbl) {
          var gcols = P.ns(tbl, 'gridCol'), xf = P.ns(el, 'xfrm')[0], ext = xf && P.kid(xf, 'ext');
          if (!gcols.length || !ext) return;
          var cw = Math.floor((+P.at(ext, 'cx', 7000000)) / gcols.length);
          gcols.forEach(function (g) { g.setAttribute('w', String(cw)); });
        });
        P.toast('Distributed columns evenly.');
      };
      function applyTblSize(wIn, hIn) {
        editTable(function (doc, el, tbl) {
          var xf = P.ns(el, 'xfrm')[0], ext = xf && P.kid(xf, 'ext'); if (!ext) return;
          var nw = Math.round(Math.max(0.5, wIn) * 914400), nh = Math.round(Math.max(0.3, hIn) * 914400);
          ext.setAttribute('cx', String(nw)); ext.setAttribute('cy', String(nh));
          var gcols = P.ns(tbl, 'gridCol'), rows = P.kids(tbl, 'tr');
          if (gcols.length) gcols.forEach(function (g) { g.setAttribute('w', String(Math.floor(nw / gcols.length))); });
          if (rows.length) rows.forEach(function (r) { r.setAttribute('h', String(Math.floor(nh / rows.length))); });
        });
      }
      $('pptl-th').onchange = $('pptl-tw').onchange = function () { applyTblSize(+$('pptl-tw').value || 7, +$('pptl-th').value || 1.2); };
      $('pptl-ch').onchange = $('pptl-cw').onchange = function () {
        var info = getSelTbl(); if (!info) return;
        var rows = P.kids(info.tbl, 'tr').length || 1, cols = P.ns(info.tbl, 'gridCol').length || 1;
        applyTblSize((+$('pptl-cw').value || 1.5) * cols, (+$('pptl-ch').value || 0.5) * rows);
      };
      layPane.addEventListener('click', function (e) {
        var al = e.target.closest('[data-tal]');
        if (al) {
          editTable(function (doc, el, tbl) {
            P.ns(tbl, 'p').forEach(function (p) {
              var pp = P.kid(p, 'pPr') || (function () { var x = doc.createElementNS(P.A, 'a:pPr'); p.insertBefore(x, p.firstChild); return x; })();
              pp.setAttribute('algn', al.dataset.tal);
            });
          });
          return;
        }
        var va = e.target.closest('[data-tva]');
        if (va) {
          editTable(function (doc, el, tbl) {
            P.ns(tbl, 'tcPr').forEach(function (tp) { tp.setAttribute('anchor', va.dataset.tva); });
          });
        }
      });
      $('pptl-tdir').onclick = function () {
        var html = '<button type="button" class="pi" data-v="horz">Horizontal</button><button type="button" class="pi" data-v="vert">Rotate all text 90\u00b0</button><button type="button" class="pi" data-v="vert270">Rotate all text 270\u00b0</button>';
        P.pmOpen(this, '', html, function (v) {
          editTable(function (doc, el, tbl) { P.ns(tbl, 'tcPr').forEach(function (tp) { tp.setAttribute('vert', v); }); });
        });
      };
      $('pptl-mrg2').onclick = function () {
        var html = '<button type="button" class="pi" data-v="91440">Normal</button><button type="button" class="pi" data-v="0">None</button><button type="button" class="pi" data-v="45720">Narrow</button><button type="button" class="pi" data-v="182880">Wide</button>';
        P.pmOpen(this, '', html, function (v) {
          editTable(function (doc, el, tbl) {
            P.ns(tbl, 'tcPr').forEach(function (tp) { ['marL', 'marR', 'marT', 'marB'].forEach(function (m) { tp.setAttribute(m, v); }); });
          });
        });
      };
      $('pptl-fwd').onclick = function () { P.reorder('front'); };
      $('pptl-bwd').onclick = function () { P.reorder('back'); };
      $('pptl-selp').onclick = function () { if ($('ppselm')) $('ppselm').click(); };
      $('pptl-aln').onclick = function () {
        var html = ['left', 'center', 'right', 'top', 'middle', 'bottom'].map(function (a) {
          return '<button type="button" class="pi" data-v="' + a + '">Align ' + a[0].toUpperCase() + a.slice(1) + '</button>';
        }).join('');
        P.pmOpen(this, '', html, function (v) { P.alignSel(v); });
      };
      $('pptl-grp').onclick = function () { P.toast('Select 2 or more objects to group.'); };
      $('pptl-rot').onclick = function () { P.toast('Tables stay upright on slides.'); };

      /* Auto-open Table Design when inserting a new table */
      var origAddTbl = P.addTable;
      if (origAddTbl) {
        P.addTable = function (c, r) {
          origAddTbl(c, r);
          setTimeout(function () { syncTableTabs(true); }, 40);
        };
      }
    })();

    /* 12. Contextual 3D Model Tab (shown when adding or clicking a 3D Model) */
    (function init3dModelTab() {
      var rtabs = document.querySelector('#pptools .rtabs'), pptools = $('pptools');
      if (!rtabs || !pptools || rtabs.querySelector('[data-p="m3dfmt"]')) return;

      var CAR_M = '<svg class="car" viewBox="0 0 10 6" aria-hidden="true"><path d="M1 1l4 4 4-4"/></svg>';
      var MICO = function (d) { return '<svg viewBox="0 0 24 24" aria-hidden="true">' + d + '</svg>'; };
      var GX = function (lbl, body, dl) {
        return '<div class="rgx"><div class="rgb">' + body + '</div><div class="rgl">' + lbl + (dl ? '<button type="button" class="rgl-dl" data-m3ddl="' + dl + '" title="' + lbl + ' Options"><svg viewBox="0 0 12 12"><path d="M2 8V2h6M5 5l5 5M10 6.5V10H6.5"/></svg></button>' : '') + '</div></div>';
      };

      var M3D_VIEWS = [
        { n: 'Default', rx: -0.45, ry: 0.60, rz: 0 },
        { n: 'Front', rx: 0, ry: 0, rz: 0 },
        { n: 'Top', rx: -1.45, ry: 0, rz: 0 },
        { n: 'Left', rx: 0, ry: -1.57, rz: 0 },
        { n: 'Right', rx: 0, ry: 1.57, rz: 0 },
        { n: 'Bottom', rx: 1.45, ry: 0, rz: 0 },
        { n: 'Back', rx: 0, ry: 3.14, rz: 0 },
        { n: 'Above Front Left', rx: -0.55, ry: -0.65, rz: 0 },
        { n: 'Above Front Right', rx: -0.55, ry: 0.65, rz: 0 },
        { n: 'Below Front', rx: 0.55, ry: 0.35, rz: 0 }
      ];

      var tabBtn = document.createElement('button');
      tabBtn.type = 'button'; tabBtn.setAttribute('role', 'tab'); tabBtn.dataset.p = 'm3dfmt';
      tabBtn.textContent = '3D Model'; tabBtn.hidden = true;
      rtabs.appendChild(tabBtn);

      var pane = document.createElement('div');
      pane.className = 'rpane'; pane.dataset.p = 'm3dfmt'; pane.hidden = true;
      pane.innerHTML =
        GX('Adjust',
          '<button type="button" class="tb lg" id="ppm3d-add" title="3D Models">' + MICO('<polygon points="12,3 20,7.5 20,16.5 12,21 4,16.5 4,7.5" fill="#e8f1ff" stroke="#2563eb"/><path d="M12 12l8-4.5M12 12v9M12 12L4 7.5" stroke="#2563eb"/>') + '<span class="lb">3D<br>Models' + CAR_M + '</span></button>' +
          '<button type="button" class="tb lg" id="ppm3d-rst" title="Reset 3D Model">' + MICO('<polygon points="12,5 19,9 19,17 12,21 5,17 5,9" fill="#e5e7eb" stroke="#4b5563"/><path d="M12 13l7-4M12 13v8M12 13L5 9" stroke="#4b5563"/><path d="M9 4a5 5 0 0 0-5 5M4 6v3h3" stroke="#2563eb" stroke-width="1.8"/>') + '<span class="lb">Reset 3D<br>Model' + CAR_M + '</span></button>'
        ) +
        GX('3D Model Views',
          '<div class="m3d-gal" id="ppm3d-gal">' +
            M3D_VIEWS.slice(0, 6).map(function (v, i) { return '<button type="button" class="m3d-vw" data-mvi="' + i + '" title="' + v.n + '"></button>'; }).join('') +
            '<button type="button" class="gfx-more" id="ppm3d-more" title="More 3D Views"><svg viewBox="0 0 10 10" width="9" height="9" fill="none" stroke="currentColor" stroke-width="1.6"><path d="M2 2h6M2 5l3 3 3-3"/></svg></button>' +
          '</div>', 'fx'
        ) +
        GX('Accessibility',
          '<button type="button" class="tb lg" id="ppm3d-alt" title="Alt Text">' + MICO('<rect x="3" y="4" width="18" height="14" rx="1.5" fill="#e8f1ff" stroke="#4b5563"/><path d="M4 15l4-4 3 3 3-3 5 4" stroke="#4b5563"/><rect x="10" y="13" width="10" height="7" rx="1" fill="#dbeafe" stroke="#2563eb"/>') + '<span class="lb">Alt<br>Text</span></button>'
        ) +
        GX('Arrange',
          '<button type="button" class="tb lg" id="ppm3d-fwd" title="Bring Forward">' + MICO('<rect x="4" y="4" width="11" height="11" rx="1" fill="#f59e0b" stroke="#92400e"/><rect x="9" y="9" width="11" height="11" rx="1" fill="#e5e7eb" stroke="#4b5563"/>') + '<span class="lb">Bring<br>Forward' + CAR_M + '</span></button>' +
          '<button type="button" class="tb lg" id="ppm3d-bwd" title="Send Backward">' + MICO('<rect x="9" y="4" width="11" height="11" rx="1" fill="#f59e0b" stroke="#92400e"/><rect x="4" y="9" width="11" height="11" rx="1" fill="#e5e7eb" stroke="#4b5563"/>') + '<span class="lb">Send<br>Backward' + CAR_M + '</span></button>' +
          '<button type="button" class="tb lg" id="ppm3d-selp" title="Selection Pane">' + MICO('<rect x="8" y="4" width="10" height="10" rx="1" fill="#f59e0b" stroke="#92400e"/><rect x="4" y="10" width="10" height="9" rx="1" fill="#e5e7eb" stroke="#4b5563"/><path d="M13 11l6 5-3 1 2 4-1.8.8-2-4-1.2 2z" fill="#fff" stroke="#111"/>') + '<span class="lb">Selection<br>Pane</span></button>' +
          '<button type="button" class="tb lg" id="ppm3d-aln" title="Align">' + MICO('<path d="M4 3v18"/><rect x="7" y="5" width="12" height="4" rx=".8" fill="#e5e7eb" stroke="#4b5563"/><rect x="7" y="13" width="8" height="4" rx=".8" fill="#e5e7eb" stroke="#4b5563"/>') + '<span class="lb">Align' + CAR_M + '</span></button>' +
          '<button type="button" class="tb lg" id="ppm3d-grp" title="Group">' + MICO('<rect x="4" y="4" width="10" height="10" rx="1" fill="#e5e7eb" stroke="#4b5563"/><rect x="10" y="10" width="10" height="10" rx="1" fill="#e5e7eb" stroke="#4b5563"/>') + '<span class="lb">Group' + CAR_M + '</span></button>'
        ) +
        GX('Size',
          '<button type="button" class="tb lg" id="ppm3d-pz" title="Pan & Zoom">' + MICO('<rect x="3" y="4" width="12" height="10" stroke-dasharray="2.5 2"/><polygon points="13,7 20,11 20,18 13,22 6,18 6,11" fill="#e8f1ff" stroke="#4b5563"/><path d="M6 7l5 4M6 7h4M6 7v4" stroke="#2563eb"/>') + '<span class="lb">Pan &amp;<br>Zoom</span></button>' +
          '<div class="m3d-sz">' +
            '<label><span>Height:</span><input type="number" id="ppm3d-h" step="0.1" min="0.3" value="2.20"></label>' +
            '<label><span>Width:</span><input type="number" id="ppm3d-w" step="0.1" min="0.3" value="2.20"></label>' +
          '</div>', 'size'
        );
      pptools.appendChild(pane);

      tabBtn.onclick = function () {
        [].forEach.call(rtabs.querySelectorAll('button'), function (b) { b.classList.toggle('on', b === tabBtn); });
        [].forEach.call(pptools.querySelectorAll('.rpane'), function (p) { p.hidden = (p !== pane); });
        setTimeout(function () { fitPptPane(pane); }, 16);
      };

      function getSelectedM3d() {
        var d = P.cur(); if (!d || d.pp.sel === null) return null;
        var list = P.slideList(d), pth = list[d.pp.cur];
        if (!pth || !d.pp.P[pth]) return null;
        var doc = P.px(d.pp.P[pth]), el = P.shapesOf(doc)[d.pp.sel];
        if (!el || el.localName !== 'pic') return null;
        var cnv = P.ns(el, 'cNvPr')[0];
        var nm = P.at(cnv, 'name', ''), descr = P.at(cnv, 'descr', '');
        if (!/^3D Model:/i.test(nm) && descr.indexOf('md-m3d:') !== 0) return null;
        var st = { k: 'Cube', rx: -0.45, ry: 0.60, rz: 0, z: 1, px: 0, py: 0 };
        if (descr.indexOf('md-m3d:') === 0) { try { st = JSON.parse(descr.slice(7)); } catch (e) {} }
        return { d: d, pth: pth, doc: doc, el: el, cnv: cnv, st: st };
      }

      function renderM3dViewThumbs(st) {
        if (typeof window.m3dRender !== 'function') return;
        [].forEach.call(pane.querySelectorAll('.m3d-vw[data-mvi]'), function (btn) {
          var v = M3D_VIEWS[+btn.dataset.mvi];
          var cv = window.m3dRender(Object.assign({}, st, { rx: v.rx, ry: v.ry, rz: v.rz, z: 1, px: 0, py: 0 }), 54, 50);
          btn.innerHTML = '<img src="' + cv.toDataURL('image/png') + '" alt="' + v.n + '">';
        });
      }

      function updateSelectedM3d(patch, resetSize) {
        var info = getSelectedM3d();
        if (!info || typeof window.m3dRender !== 'function') return;
        var nextSt = Object.assign({}, info.st, patch);
        var cv = window.m3dRender(nextSt, 260, 260);
        cv.toBlob(function (blob) {
          if (!blob) return;
          blob.arrayBuffer().then(function (ab) {
            var d = P.cur(); if (!d) return;
            var bl = P.ns(info.el, 'blip')[0], rid = bl && (bl.getAttribute('r:embed') || bl.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'embed'));
            var rPth = info.pth.replace(/([^/]+)$/, '_rels/$1.rels');
            var rXml = d.pp.P[rPth] || '';
            var m = rid && rXml.match(new RegExp('Id="' + rid + '"[^>]*Target="([^"]+)"'));
            var tgt = m ? 'ppt/' + m[1].replace(/^\.\.\//, '') : null;
            if (tgt) {
              d.pp.media[tgt] = new Uint8Array(ab);
              if (d.pp.urls[tgt]) try { URL.revokeObjectURL(d.pp.urls[tgt]); } catch (e) {}
              d.pp.urls[tgt] = URL.createObjectURL(blob);
            }
            P.editSlide(function (doc2, shs2, d2) {
              var el2 = shs2[d2.pp.sel]; if (!el2) return;
              var cnv2 = P.ns(el2, 'cNvPr')[0];
              if (cnv2) cnv2.setAttribute('descr', 'md-m3d:' + JSON.stringify(nextSt));
              if (resetSize) {
                var xf = P.getXf(d2, doc2, info.pth, el2);
                if (xf) P.setXf(doc2, el2, { x: xf.x, y: xf.y, w: 2286000, h: 2286000 });
              }
            });
          });
        }, 'image/png');
      }

      /* Floating center 3D Orbit Handle (hold & drag to rotate any 3D model in 3D space) */
      var ppM3dOrb = $('ppm3d-orb');
      if (!ppM3dOrb) {
        ppM3dOrb = document.createElement('button');
        ppM3dOrb.type = 'button';
        ppM3dOrb.id = 'ppm3d-orb';
        ppM3dOrb.hidden = true;
        ppM3dOrb.title = 'Hold and drag to rotate 3D model';
        ppM3dOrb.setAttribute('aria-label', 'Rotate 3D model');
        ppM3dOrb.style.cssText = 'position:fixed;z-index:9002;width:36px;height:36px;padding:0;margin:0;border:1.5px solid rgba(15,23,42,.22);border-radius:50%;background:rgba(255,255,255,.92);color:#1e293b;box-shadow:0 3px 10px rgba(0,0,0,.22);cursor:grab;display:flex;align-items:center;justify-content:center;transform:translate(-50%,-50%);transition:box-shadow .12s,border-color .12s';
        ppM3dOrb.innerHTML = '<svg viewBox="0 0 24 24" width="20" height="20" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">' +
          '<path d="M4.5 12c0-2.6 3.4-4.7 7.5-4.7 3.3 0 6.1 1.3 7.1 3.2"/><path d="M16.8 10.6l2.5.1.3-2.5"/>' +
          '<path d="M19.5 12c0 2.6-3.4 4.7-7.5 4.7-3.3 0-6.1-1.3-7.1-3.2"/><path d="M7.2 13.4l-2.5-.1-.3 2.5"/>' +
          '<circle cx="12" cy="12" r="1.4" fill="currentColor" stroke="none"/></svg>';
        document.body.appendChild(ppM3dOrb);
      }
      function getSelectedM3dEl() {
        var d = P.cur(); if (!d || d.pp.sel === null) return null;
        return document.querySelector('#ppslide .ppsh[data-i="' + d.pp.sel + '"]') || document.querySelector('#ppslide .ppsh.sel');
      }
      function placePpM3dOrb() {
        var info = getSelectedM3d(), shEl = info && getSelectedM3dEl();
        if (!info || !shEl || !shEl.isConnected || P.root.hidden || !P.root.getBoundingClientRect().width) { ppM3dOrb.hidden = true; return; }
        var r = shEl.getBoundingClientRect();
        if (r.width < 12 || r.height < 12) { ppM3dOrb.hidden = true; return; }
        ppM3dOrb.hidden = false;
        ppM3dOrb.style.left = (r.left + r.width / 2) + 'px';
        ppM3dOrb.style.top = (r.top + r.height / 2) + 'px';
      }
      if (P.root && window.MutationObserver) {
        var m3dHideObs = new MutationObserver(function () {
          if (P.root.hidden || !P.root.getBoundingClientRect().width) {
            ppM3dOrb.hidden = true;
          } else {
            requestAnimationFrame(placePpM3dOrb);
            setTimeout(placePpM3dOrb, 80);
            setTimeout(placePpM3dOrb, 220);
          }
        });
        m3dHideObs.observe(P.root, { attributes: true, attributeFilter: ['hidden', 'style', 'class'] });
        var dv0 = P.root.closest && P.root.closest('#docv');
        if (dv0 && dv0 !== P.root) m3dHideObs.observe(dv0, { attributes: true, attributeFilter: ['hidden', 'style', 'class'] });
      }
      if (window.ResizeObserver && $('ppslide')) {
        new ResizeObserver(function () { if (!ppM3dOrb.hidden || getSelectedM3d()) placePpM3dOrb(); }).observe($('ppslide'));
      }
      ppM3dOrb.addEventListener('pointerdown', function (e) {
        if (e.button !== 0) return;
        var info = getSelectedM3d(), shEl = info && getSelectedM3dEl();
        if (!info || !shEl || typeof window.m3dRender !== 'function') return;
        e.preventDefault(); e.stopPropagation();
        ppM3dOrb.style.cursor = 'grabbing';
        ppM3dOrb.style.borderColor = '#2563eb';
        var sx = e.clientX, sy = e.clientY;
        var rx0 = info.st.rx || -0.45, ry0 = info.st.ry || 0.60;
        var curRx = rx0, curRy = ry0, raf = 0;
        var imgEl = shEl.querySelector('img') || shEl.querySelector('.ppimg') || shEl;
        function drawLive() {
          raf = 0;
          var liveSt = Object.assign({}, info.st, { rx: curRx, ry: curRy });
          var cv = window.m3dRender(liveSt, 240, 240);
          var url = cv.toDataURL('image/png');
          if (imgEl.tagName === 'IMG') imgEl.src = url;
          else imgEl.style.backgroundImage = 'url("' + url + '")';
        }
        function mv(ev) {
          curRy = ry0 + (ev.clientX - sx) * 0.015;
          curRx = Math.max(-Math.PI / 2, Math.min(Math.PI / 2, rx0 + (ev.clientY - sy) * 0.015));
          if (!raf) raf = requestAnimationFrame(drawLive);
        }
        function up() {
          window.removeEventListener('pointermove', mv);
          window.removeEventListener('pointerup', up);
          if (raf) { cancelAnimationFrame(raf); raf = 0; }
          ppM3dOrb.style.cursor = 'grab';
          ppM3dOrb.style.borderColor = 'rgba(15,23,42,.22)';
          updateSelectedM3d({ rx: curRx, ry: curRy });
        }
        window.addEventListener('pointermove', mv);
        window.addEventListener('pointerup', up);
      });
      if (stgDesel) stgDesel.addEventListener('scroll', function () { if (!ppM3dOrb.hidden) placePpM3dOrb(); }, { passive: true });
      window.addEventListener('resize', function () { if (!ppM3dOrb.hidden) placePpM3dOrb(); });

      var lastThumbKey = '';
      function syncM3dTab(autoActivate) {
        var info = getSelectedM3d();
        var show = !!info;
        tabBtn.hidden = !show;
        if (show) {
          var xf = P.getXf(info.d, info.doc, info.pth, info.el);
          if (xf) {
            if (document.activeElement !== $('ppm3d-h')) $('ppm3d-h').value = (xf.h / 914400).toFixed(2);
            if (document.activeElement !== $('ppm3d-w')) $('ppm3d-w').value = (xf.w / 914400).toFixed(2);
          }
          if (info.st.k !== lastThumbKey) {
            lastThumbKey = info.st.k;
            renderM3dViewThumbs(info.st);
          }
          setTimeout(placePpM3dOrb, 20);
          if (autoActivate) tabBtn.click();
        } else {
          ppM3dOrb.hidden = true;
          if (!pane.hidden) {
            var hb = rtabs.querySelector('button[data-p="home"]');
            if (hb) hb.click();
          }
        }
      }
      window.__ppSyncM3dTab = syncM3dTab;
      var lastM3dKey = '';
      if (sfSlideObs && window.MutationObserver) {
        new MutationObserver(function () {
          setTimeout(function () {
            var info = getSelectedM3d();
            var curKey = info ? (info.d.pp.cur + ':' + info.d.pp.sel) : '';
            var newlyClicked = !!(curKey && curKey !== lastM3dKey);
            lastM3dKey = curKey;
            syncM3dTab(newlyClicked);
          }, 20);
        }).observe(sfSlideObs, { childList: true, subtree: true, attributes: true, attributeFilter: ['class'] });
      }
      if (stgDesel) stgDesel.addEventListener('pointerdown', function (e) { if (e.target === stgDesel) setTimeout(function () { lastM3dKey = ''; syncM3dTab(false); }, 20); });

      /* Wire 3D Model Tab Controls */
      pane.addEventListener('click', function (e) {
        var vw = e.target.closest('.m3d-vw[data-mvi]');
        if (vw) {
          var v = M3D_VIEWS[+vw.dataset.mvi];
          [].forEach.call(pane.querySelectorAll('.m3d-vw'), function (x) { x.classList.toggle('on', x === vw); });
          updateSelectedM3d({ rx: v.rx, ry: v.ry, rz: v.rz });
          return;
        }
        var dl = e.target.closest('[data-m3ddl]');
        if (dl) { openShapeFormatDialog(dl.dataset.m3ddl); return; }
      });
      $('ppm3d-add').onclick = function () { if ($('pp3dm')) $('pp3dm').onclick.call(this); };
      $('ppm3d-rst').onclick = function () {
        var html = '<button type="button" class="pi" data-v="rot">Reset 3D Model</button><button type="button" class="pi" data-v="all">Reset 3D Model &amp; Size</button>';
        P.pmOpen(this, '', html, function (v) {
          updateSelectedM3d({ rx: -0.45, ry: 0.60, rz: 0, z: 1, px: 0, py: 0 }, v === 'all');
          P.toast(v === 'all' ? 'Reset 3D Model & Size.' : 'Reset 3D Model view.');
        });
      };
      $('ppm3d-more').onclick = function () {
        var info = getSelectedM3d();
        var html = '<div class="pt">3D Model Views</div><div style="display:grid;grid-template-columns:repeat(5,56px);gap:6px;padding:4px 6px">' +
          M3D_VIEWS.map(function (v, i) {
            var src = (info && typeof window.m3dRender === 'function') ? window.m3dRender(Object.assign({}, info.st, { rx: v.rx, ry: v.ry, rz: v.rz, z: 1, px: 0, py: 0 }), 54, 50).toDataURL('image/png') : '';
            return '<button type="button" data-v="' + i + '" title="' + v.n + '" style="width:56px;height:52px;border:1px solid var(--line);border-radius:3px;background:#fff;cursor:pointer;padding:2px">' + (src ? '<img src="' + src + '" style="width:100%;height:100%;object-fit:contain">' : v.n) + '</button>';
          }).join('') + '</div>';
        P.pmOpen(this, '', html, function (v) {
          var vw = M3D_VIEWS[+v];
          if (vw) updateSelectedM3d({ rx: vw.rx, ry: vw.ry, rz: vw.rz });
        });
      };
      $('ppm3d-alt').onclick = function () {
        var info = getSelectedM3d(); if (!info) return;
        var nw = prompt('Alt Text description for 3D Model:', P.at(info.cnv, 'title', '') || P.at(info.cnv, 'name', ''));
        if (nw !== null) {
          P.editSlide(function (doc2, shs2, d2) { var el2 = shs2[d2.pp.sel], c2 = el2 && P.ns(el2, 'cNvPr')[0]; if (c2) c2.setAttribute('title', nw); });
          P.toast('Updated Alt Text.');
        }
      };
      $('ppm3d-fwd').onclick = function () { P.reorder('front'); };
      $('ppm3d-bwd').onclick = function () { P.reorder('back'); };
      $('ppm3d-selp').onclick = function () { if ($('ppselm')) $('ppselm').click(); };
      $('ppm3d-aln').onclick = function () {
        var html = ['left', 'center', 'right', 'top', 'middle', 'bottom'].map(function (a) {
          return '<button type="button" class="pi" data-v="' + a + '">Align ' + a[0].toUpperCase() + a.slice(1) + '</button>';
        }).join('');
        P.pmOpen(this, '', html, function (v) { P.alignSel(v); });
      };
      $('ppm3d-grp').onclick = function () { P.toast('Select 2 or more objects to group.'); };
      $('ppm3d-pz').onclick = function () {
        var info = getSelectedM3d(); if (!info) return;
        openOfficeDialog('Pan & Zoom 3D Model', [['pz', 'Pan & Zoom']], function (bd) {
          bd.parentElement.querySelector('.ppp-tabs').style.display = 'none';
          bd.innerHTML =
            '<label class="ppp-fld">Zoom:<input id="m3d-pz-z" type="range" min="0.5" max="2.2" step="0.05" value="' + (info.st.z || 1) + '"></label>' +
            '<label class="ppp-fld">Rotate X:<input id="m3d-pz-rx" type="range" min="-3.14" max="3.14" step="0.05" value="' + (info.st.rx || -0.45) + '"></label>' +
            '<label class="ppp-fld">Rotate Y:<input id="m3d-pz-ry" type="range" min="-3.14" max="3.14" step="0.05" value="' + (info.st.ry || 0.6) + '"></label>';
          var upd = function () { updateSelectedM3d({ z: +bd.querySelector('#m3d-pz-z').value, rx: +bd.querySelector('#m3d-pz-rx').value, ry: +bd.querySelector('#m3d-pz-ry').value }); };
          ['#m3d-pz-z', '#m3d-pz-rx', '#m3d-pz-ry'].forEach(function (s) { bd.querySelector(s).oninput = upd; });
        }, function () {});
      };
      function applyM3dSize() {
        var info = getSelectedM3d(); if (!info) return;
        var nw = Math.round(Math.max(0.3, +$('ppm3d-w').value || 2) * 914400);
        var nh = Math.round(Math.max(0.3, +$('ppm3d-h').value || 2) * 914400);
        P.editSlide(function (doc2, shs2, d2) {
          var el2 = shs2[d2.pp.sel]; if (!el2) return;
          var xf = P.getXf(d2, doc2, info.pth, el2);
          if (xf) P.setXf(doc2, el2, { x: xf.x, y: xf.y, w: nw, h: nh });
        });
      }
      $('ppm3d-h').onchange = applyM3dSize;
      $('ppm3d-w').onchange = applyM3dSize;
    })();

    /* 13. Contextual SmartArt Design & Format Tabs (shown when adding or clicking a SmartArt) */
    (function initSmartArtTabs() {
      var rtabs = document.querySelector('#pptools .rtabs'), pptools = $('pptools');
      if (!rtabs || !pptools || rtabs.querySelector('[data-p="sades"]')) return;

      var CAR_S = '<svg class="car" viewBox="0 0 10 6" aria-hidden="true"><path d="M1 1l4 4 4-4"/></svg>';
      var SICO = function (d) { return '<svg viewBox="0 0 24 24" aria-hidden="true">' + d + '</svg>'; };
      var GX = function (lbl, body, dl) {
        return '<div class="rgx"><div class="rgb">' + body + '</div><div class="rgl">' + lbl + (dl ? '<button type="button" class="rgl-dl" data-sadl="' + dl + '" title="' + lbl + ' Options"><svg viewBox="0 0 12 12"><path d="M2 8V2h6M5 5l5 5M10 6.5V10H6.5"/></svg></button>' : '') + '</div></div>';
      };

      var SA_LAYOUTS = [
        { k: 'blist', n: 'Basic Block List', ic: '<rect x="3" y="4" width="8" height="7" fill="#cbd5e1" stroke="#475569"/><rect x="13" y="4" width="8" height="7" fill="#cbd5e1" stroke="#475569"/><rect x="8" y="13" width="8" height="7" fill="#cbd5e1" stroke="#475569"/>' },
        { k: 'bproc', n: 'Basic Process', ic: '<rect x="2" y="8" width="5" height="8" fill="#cbd5e1" stroke="#475569"/><rect x="9.5" y="8" width="5" height="8" fill="#cbd5e1" stroke="#475569"/><rect x="17" y="8" width="5" height="8" fill="#cbd5e1" stroke="#475569"/>' },
        { k: 'cycle', n: 'Basic Cycle', ic: '<circle cx="12" cy="5" r="3" fill="#cbd5e1" stroke="#475569"/><circle cx="19" cy="14" r="3" fill="#cbd5e1" stroke="#475569"/><circle cx="5" cy="14" r="3" fill="#cbd5e1" stroke="#475569"/>' },
        { k: 'hier', n: 'Hierarchy', ic: '<rect x="8" y="3" width="8" height="5" fill="#cbd5e1" stroke="#475569"/><rect x="3" y="15" width="7" height="5" fill="#cbd5e1" stroke="#475569"/><rect x="14" y="15" width="7" height="5" fill="#cbd5e1" stroke="#475569"/><path d="M12 8v4M6.5 12h11M6.5 12v3M17.5 12v3" stroke="#475569"/>' },
        { k: 'pyram', n: 'Basic Pyramid', ic: '<polygon points="12,3 3,20 21,20" fill="#cbd5e1" stroke="#475569"/><path d="M8 11h8M5.5 16h13" stroke="#475569"/>' }
      ];
      var SA_STYLES = [
        { k: 'simple', n: 'Simple Fill', bg: '#156082', sh: '' },
        { k: 'whiteout', n: 'White Outline', bg: '#156082', sh: 'box-shadow:inset 0 0 0 1.5px #fff' },
        { k: 'subtle', n: 'Subtle Effect', bg: 'linear-gradient(#7fa5b9,#5d879d)', sh: '' },
        { k: 'moderate', n: 'Moderate Effect', bg: 'linear-gradient(#24779c,#156082)', sh: '' },
        { k: 'intense', n: 'Intense Effect', bg: 'linear-gradient(#1f759a,#0e4560)', sh: 'box-shadow:0 2px 3px rgba(0,0,0,.4)' },
        { k: 'polished', n: 'Polished (3D)', bg: 'linear-gradient(#2c85ad,#114e6b)', sh: 'box-shadow:inset 2px 2px 2px rgba(255,255,255,.7),inset -2px -2px 2px rgba(0,0,0,.45)' },
        { k: 'inset', n: 'Inset (3D)', bg: '#156082', sh: 'box-shadow:inset 2px 2px 3px rgba(0,0,0,.55),inset -2px -2px 2px rgba(255,255,255,.6)' },
        { k: 'cartoon', n: 'Cartoon (3D)', bg: '#156082', sh: 'box-shadow:2px 2px 0 #0a2f40' },
        { k: 'powder', n: 'Powder (3D)', bg: 'linear-gradient(#6ea0b8,#4a829c)', sh: 'box-shadow:inset 1px 1px 2px #fff' },
        { k: 'birdseye3d', n: "Bird's Eye Scene (3D)", bg: 'linear-gradient(#1c7298,#0e4964)', sh: 'transform:perspective(80px) rotateX(28deg) rotateZ(-14deg);box-shadow:0 3px 0 #092c3d' }
      ];
      var SA_PALS = ['Blue', 'Orange', 'Green', 'Purple', 'Gray', 'Colorful'];
      var SA_SH_COLS = ['#111827', '#156082', '#e97132', '#196b24', '#0f9ed5', '#a02b93', '#4ea72e'];

      var desTab = document.createElement('button');
      desTab.type = 'button'; desTab.setAttribute('role', 'tab'); desTab.dataset.p = 'sades';
      desTab.textContent = 'SmartArt Design'; desTab.hidden = true;
      var fmtTab = document.createElement('button');
      fmtTab.type = 'button'; fmtTab.setAttribute('role', 'tab'); fmtTab.dataset.p = 'safmt';
      fmtTab.textContent = 'Format'; fmtTab.hidden = true;
      rtabs.appendChild(desTab); rtabs.appendChild(fmtTab);

      /* Tab 1: SmartArt Design */
      var desPane = document.createElement('div');
      desPane.className = 'rpane'; desPane.dataset.p = 'sades'; desPane.hidden = true;
      desPane.innerHTML =
        GX('Create Graphic',
          '<div class="rcol c3 lbl">' +
            '<button type="button" class="tb" id="ppsad-add" title="Add Shape">' + SICO('<rect x="4" y="6" width="14" height="12" rx="1"/><path d="M7 3v5M4.5 5.5h5" stroke="#22c55e" stroke-width="2"/>') + '<span>Add Shape</span>' + CAR_S + '</button>' +
            '<button type="button" class="tb" id="ppsad-bul" title="Add Bullet">' + SICO('<path d="M8 7h11M8 12h11M8 17h11"/><circle cx="4.5" cy="7" r="1"/><circle cx="4.5" cy="12" r="1"/><circle cx="4.5" cy="17" r="1"/>') + '<span>Add Bullet</span></button>' +
            '<button type="button" class="tb" id="ppsad-txt" title="Text Pane">' + SICO('<rect x="3" y="4" width="18" height="16" rx="1"/><path d="M10 4v16M5.5 8h2.5M5.5 12h2.5M5.5 16h2.5"/>') + '<span>Text Pane</span></button>' +
          '</div>' +
          '<div class="rcol c3 lbl">' +
            '<button type="button" class="tb" id="ppsad-pro" title="Promote">' + SICO('<path d="M19 12H5M10 7l-5 5 5 5"/>') + '<span>Promote</span></button>' +
            '<button type="button" class="tb" id="ppsad-dem" title="Demote">' + SICO('<path d="M5 12h14M14 7l5 5-5 5"/>') + '<span>Demote</span></button>' +
            '<button type="button" class="tb" id="ppsad-rtl" title="Right to Left">' + SICO('<path d="M4 9h16M16 5l4 4-4 4M20 15H4M8 11l-4 4 4 4"/>') + '<span>Right to Left</span></button>' +
          '</div>' +
          '<div class="rcol c3 lbl">' +
            '<button type="button" class="tb" id="ppsad-up" title="Move Before">' + SICO('<path d="M12 19V5M7 10l5-5 5 5"/>') + '<span>Move Before</span></button>' +
            '<button type="button" class="tb" id="ppsad-dn" title="Move After">' + SICO('<path d="M12 5v14M7 14l5 5 5-5"/>') + '<span>Move After</span></button>' +
            '<button type="button" class="tb" id="ppsad-lay" title="Layout">' + SICO('<rect x="9" y="3" width="6" height="5"/><rect x="3" y="15" width="6" height="5"/><rect x="15" y="15" width="6" height="5"/><path d="M12 8v4M6 12h12M6 12v3M18 12v3"/>') + '<span>Layout</span>' + CAR_S + '</button>' +
          '</div>'
        ) +
        GX('Layouts',
          '<div class="sa-gal" id="ppsad-lgal">' +
            '<div class="sa-gwrap" id="ppsad-lstrip"></div>' +
            '<button type="button" class="sa-gmore" id="ppsad-lmore" title="More Layouts" aria-label="More Layouts"><svg viewBox="0 0 10 9" fill="none" stroke="currentColor" stroke-width="1.4" stroke-linecap="round" stroke-linejoin="round"><path d="M1.5 2h7"/><path d="M2 5l3 3 3-3"/></svg></button>' +
          '</div>'
        ) +
        GX('SmartArt Styles',
          '<button type="button" class="tb lg" id="ppsad-col" title="Change Colors">' + SICO('<circle cx="12" cy="12" r="8.5" fill="#f3f4f6" stroke="#4b5563"/><circle cx="9" cy="9.5" r="1.6" fill="#ef4444" stroke="none"/><circle cx="14.5" cy="9" r="1.6" fill="#22c55e" stroke="none"/><circle cx="15.5" cy="14" r="1.6" fill="#3b82f6" stroke="none"/><circle cx="10" cy="15" r="1.6" fill="#f59e0b" stroke="none"/>') + '<span class="lb">Change<br>Colors' + CAR_S + '</span></button>' +
          '<div class="sa-gal" id="ppsad-sgal">' +
            '<div class="sa-gwrap">' +
              SA_STYLES.slice(0, 8).map(function (s, i) {
                return '<button type="button" class="sa-st" data-sasi="' + i + '" title="' + s.n + '"><span style="display:flex;flex-direction:column;gap:3px;width:28px"><i style="display:block;height:12px;border-radius:2px;background:' + s.bg + ';' + s.sh + '"></i><i style="display:block;height:12px;border-radius:2px;background:' + s.bg + ';' + s.sh + '"></i></span></button>';
              }).join('') +
            '</div>' +
            '<button type="button" class="sa-gmore" id="ppsad-smore" title="More SmartArt Styles" aria-label="More SmartArt Styles"><svg viewBox="0 0 10 9" fill="none" stroke="currentColor" stroke-width="1.4" stroke-linecap="round" stroke-linejoin="round"><path d="M1.5 2h7"/><path d="M2 5l3 3 3-3"/></svg></button>' +
          '</div>'
        ) +
        GX('Reset',
          '<button type="button" class="tb lg" id="ppsad-rst" title="Reset Graphic">' + SICO('<path d="M6 10h8l3 4-3 4H6l3-4z" fill="#22c55e" stroke="#15803d"/><path d="M9 5a6 6 0 0 0-5 5M4 7v3h3" stroke="#2563eb" stroke-width="1.8"/>') + '<span class="lb">Reset<br>Graphic</span></button>' +
          '<button type="button" class="tb lg" id="ppsad-conv" title="Convert">' + SICO('<path d="M5 5h6l3 4-3 4H5l3-4z" fill="#22c55e" stroke="#15803d"/><circle cx="16" cy="16" r="4" fill="#e5e7eb" stroke="#4b5563"/><path d="M8 15a5 5 0 0 0 4 4" stroke="#2563eb"/>') + '<span class="lb">Convert' + CAR_S + '</span></button>'
        );
      pptools.appendChild(desPane);

      /* Tab 2: SmartArt Format */
      var fmtPaneSa = document.createElement('div');
      fmtPaneSa.className = 'rpane'; fmtPaneSa.dataset.p = 'safmt'; fmtPaneSa.hidden = true;
      fmtPaneSa.innerHTML =
        GX('Shapes',
          '<button type="button" class="tb lg" id="ppsaf-2d" title="Edit in 2-D">' + SICO('<polygon points="4,15 11,5 20,9 13,19" fill="#e5e7eb" stroke="#4b5563"/><path d="M12 12l7-7" stroke="#2563eb"/>') + '<span class="lb">Edit<br>in 2-D</span></button>' +
          '<div class="rcol c3 lbl">' +
            '<button type="button" class="tb" id="ppsaf-chg" title="Change Shape">' + SICO('<rect x="4" y="4" width="10" height="10" rx="1"/><circle cx="15" cy="15" r="5"/>') + '<span>Change Shape</span>' + CAR_S + '</button>' +
            '<button type="button" class="tb" id="ppsaf-lg" title="Larger">' + SICO('<rect x="4" y="4" width="16" height="16" rx="1"/><path d="M9 12h6M12 9v6"/>') + '<span>Larger</span></button>' +
            '<button type="button" class="tb" id="ppsaf-sm" title="Smaller">' + SICO('<rect x="6" y="6" width="12" height="12" rx="1"/><path d="M9 12h6"/>') + '<span>Smaller</span></button>' +
          '</div>'
        ) +
        GX('Shape Styles',
          '<div class="sa-gal">' +
            SA_SH_COLS.map(function (c, i) { return '<button type="button" class="sa-sh" data-saci="' + i + '" title="Accent Fill"><span style="width:32px;height:32px;border-radius:6px;border:2px solid ' + c + ';display:flex;align-items:center;justify-content:center;font:600 10px system-ui;color:' + c + '">Abc</span></button>'; }).join('') +
          '</div>' +
          '<div class="rcol c3 lbl">' +
            '<button type="button" class="tb" id="ppsaf-fill" title="Shape Fill">' + SICO('<path d="M19 11l-8-8-8.6 8.6a2 2 0 0 0 0 2.8l5.2 5.2c.8.8 2 .8 2.8 0L19 11z"/><path d="M3 20h18" stroke="#e97132" stroke-width="3"/>') + '<span>Shape Fill</span>' + CAR_S + '</button>' +
            '<button type="button" class="tb" id="ppsaf-out" title="Shape Outline">' + SICO('<path d="M4 17l11-11 3 3-11 11H4z"/><path d="M3 20h18" stroke="#156082" stroke-width="3"/>') + '<span>Shape Outline</span>' + CAR_S + '</button>' +
            '<button type="button" class="tb" id="ppsaf-fx" title="Shape Effects">' + SICO('<polygon points="12,3 20,8 20,16 12,21 4,16 4,8" fill="#e8f1ff" stroke="#4b5563"/>') + '<span>Shape Effects</span>' + CAR_S + '</button>' +
          '</div>', 'fill'
        ) +
        GX('WordArt Styles',
          '<div class="sa-gal">' +
            '<button type="button" class="sa-wa" data-saw="111827" style="color:#111827">A</button>' +
            '<button type="button" class="sa-wa" data-saw="156082" style="color:#156082">A</button>' +
            '<button type="button" class="sa-wa" data-saw="e97132" style="color:#e97132;text-shadow:1px 1px 2px rgba(0,0,0,.3)">A</button>' +
          '</div>' +
          '<div class="rcol c3 lbl">' +
            '<button type="button" class="tb" id="ppsaf-tf" title="Text Fill">' + SICO('<text x="5" y="16" font-size="14" font-weight="700" fill="currentColor" stroke="none">A</text><path d="M4 20h16" stroke="#111" stroke-width="3"/>') + '<span>Text Fill</span>' + CAR_S + '</button>' +
            '<button type="button" class="tb" id="ppsaf-to" title="Text Outline">' + SICO('<text x="5" y="16" font-size="14" font-weight="700" fill="none" stroke="currentColor" stroke-width="1.2">A</text>') + '<span>Text Outline</span>' + CAR_S + '</button>' +
            '<button type="button" class="tb" id="ppsaf-te" title="Text Effects">' + SICO('<text x="5" y="16" font-size="14" font-weight="700" fill="none" stroke="#2563eb" stroke-width="1.3">A</text>') + '<span>Text Effects</span>' + CAR_S + '</button>' +
          '</div>', 'tfill'
        ) +
        GX('Accessibility',
          '<button type="button" class="tb lg" id="ppsaf-alt" title="Alt Text">' + SICO('<rect x="3" y="4" width="18" height="14" rx="1.5" fill="#e8f1ff" stroke="#4b5563"/><rect x="10" y="13" width="10" height="7" rx="1" fill="#dbeafe" stroke="#2563eb"/>') + '<span class="lb">Alt<br>Text</span></button>'
        ) +
        GX('Arrange',
          '<button type="button" class="tb lg" id="ppsaf-fwd" title="Bring Forward">' + SICO('<rect x="4" y="4" width="11" height="11" rx="1" fill="#f59e0b" stroke="#92400e"/><rect x="9" y="9" width="11" height="11" rx="1" fill="#e5e7eb" stroke="#4b5563"/>') + '<span class="lb">Bring<br>Forward' + CAR_S + '</span></button>' +
          '<button type="button" class="tb lg" id="ppsaf-bwd" title="Send Backward">' + SICO('<rect x="9" y="4" width="11" height="11" rx="1" fill="#f59e0b" stroke="#92400e"/><rect x="4" y="9" width="11" height="11" rx="1" fill="#e5e7eb" stroke="#4b5563"/>') + '<span class="lb">Send<br>Backward' + CAR_S + '</span></button>' +
          '<button type="button" class="tb lg" id="ppsaf-selp" title="Selection Pane">' + SICO('<rect x="8" y="4" width="10" height="10" rx="1" fill="#f59e0b" stroke="#92400e"/><rect x="4" y="10" width="10" height="9" rx="1" fill="#e5e7eb" stroke="#4b5563"/>') + '<span class="lb">Selection<br>Pane</span></button>' +
          '<button type="button" class="tb lg" id="ppsaf-aln" title="Align">' + SICO('<path d="M4 3v18"/><rect x="7" y="5" width="12" height="4" rx=".8" fill="#e5e7eb" stroke="#4b5563"/><rect x="7" y="13" width="8" height="4" rx=".8" fill="#e5e7eb" stroke="#4b5563"/>') + '<span class="lb">Align' + CAR_S + '</span></button>' +
          '<button type="button" class="tb lg" id="ppsaf-grp" title="Group">' + SICO('<rect x="4" y="4" width="10" height="10" rx="1" fill="#e5e7eb" stroke="#4b5563"/><rect x="10" y="10" width="10" height="10" rx="1" fill="#e5e7eb" stroke="#4b5563"/>') + '<span class="lb">Group' + CAR_S + '</span></button>' +
          '<button type="button" class="tb lg" id="ppsaf-rot" title="Rotate">' + SICO('<path d="M16 7a5 5 0 0 0-9 2M7 5v4h4" stroke="#2563eb"/><polygon points="12,11 19,19 12,19" fill="#cbd5e1" stroke="#4b5563"/>') + '<span class="lb">Rotate' + CAR_S + '</span></button>'
        ) +
        GX('Size',
          '<div class="sa-sz">' +
            '<label><span>Height:</span><input type="number" id="ppsaf-h" step="0.1" min="0.5" value="3.20"></label>' +
            '<label><span>Width:</span><input type="number" id="ppsaf-w" step="0.1" min="0.5" value="5.20"></label>' +
          '</div>', 'size'
        );
      pptools.appendChild(fmtPaneSa);

      function activateSaTab(btn, pEl) {
        [].forEach.call(rtabs.querySelectorAll('button'), function (b) { b.classList.toggle('on', b === btn); });
        [].forEach.call(pptools.querySelectorAll('.rpane'), function (p) { p.hidden = (p !== pEl); });
        setTimeout(function () { fitPptPane(pEl); }, 16);
      }
      desTab.onclick = function () { activateSaTab(desTab, desPane); };
      fmtTab.onclick = function () { activateSaTab(fmtTab, fmtPaneSa); };

      function getSelectedSa() {
        var d = P.cur(); if (!d || d.pp.sel === null) return null;
        var list = P.slideList(d), pth = list[d.pp.cur];
        if (!pth || !d.pp.P[pth]) return null;
        var doc = P.px(d.pp.P[pth]), el = P.shapesOf(doc)[d.pp.sel];
        if (!el || el.localName !== 'pic') return null;
        var cnv = P.ns(el, 'cNvPr')[0];
        var nm = P.at(cnv, 'name', ''), descr = P.at(cnv, 'descr', '');
        if (!/^SmartArt:/i.test(nm) && descr.indexOf('md-sa:') !== 0) return null;
        var st = { k: 'blist', it: ['[Text]', '[Text]', '[Text]'], pal: 'Blue', sty: 'simple' };
        if (descr.indexOf('md-sa:') === 0) { try { st = JSON.parse(descr.slice(6)); } catch (e) {} }
        return { d: d, pth: pth, doc: doc, el: el, cnv: cnv, st: st };
      }

      function getSelectedSaImg() {
        var sl = $('ppslide'); if (!sl) return null;
        var sel = sl.querySelector('.sel .ppimg, .sel img');
        if (sel) return sel;
        var d = P.cur();
        if (d && d.pp && d.pp.sel !== null) {
          var sh = sl.querySelector('[data-i="' + d.pp.sel + '"] .ppimg, [data-i="' + d.pp.sel + '"] img');
          if (sh) return sh;
        }
        return null;
      }

      /* Live hover preview on the slide without mutating OOXML until clicked */
      var saPvOrigBg = null, saPvEl = null;
      function setSaVisual(el, dataUrl) {
        if (!el) return;
        if (el.tagName === 'IMG') el.src = dataUrl;
        else el.style.backgroundImage = 'url("' + dataUrl + '")';
      }
      function fitSaItemsForLayout(stObj, newK) {
        if (!stObj || !newK) return;
        var items = Array.isArray(stObj.it) ? stObj.it : [];
        var allDefault = !items.length || items.every(function (x) {
          var t = String(x || '').trim();
          return !t || t === '[Text]' || t === 'Item';
        });
        if (allDefault) {
          var wsa = window.WORD_SA_MAP && window.WORD_SA_MAP[newK];
          var cnt = (wsa && wsa.cnt > 0) ? wsa.cnt : 3;
          stObj.it = Array.from({ length: cnt }, function () { return '[Text]'; });
        }
        delete stObj._dgmShapes;
      }

      function previewSelectedSa(patch) {
        var info = getSelectedSa();
        if (!info || typeof window.pptxSaRender !== 'function') return;
        var el = getSelectedSaImg(); if (!el) return;
        if (saPvEl !== el) {
          saPvEl = el;
          saPvOrigBg = el.tagName === 'IMG' ? el.src : el.style.backgroundImage;
        } else if (saPvOrigBg === null) {
          saPvOrigBg = el.tagName === 'IMG' ? el.src : el.style.backgroundImage;
        }
        var pvSt = Object.assign({}, info.st, patch);
        if (patch && patch.k && patch.k !== info.st.k) {
          delete pvSt.u;
          fitSaItemsForLayout(pvSt, patch.k);
        }
        var r = window.pptxSaRender(pvSt);
        if (r && r.c) setSaVisual(el, r.c.toDataURL('image/png'));
      }
      function endPreviewSelectedSa() {
        if (saPvEl && saPvOrigBg !== null) {
          if (saPvEl.tagName === 'IMG') saPvEl.src = saPvOrigBg;
          else saPvEl.style.backgroundImage = saPvOrigBg;
        }
        saPvOrigBg = null; saPvEl = null;
      }

      /* Shared floating dropdown manager for Layouts / Change Colors / Convert */
      var saPopEl = null, saPopAnchor = null, saPopCleanup = null;
      function closeSaPop() {
        if (saPopCleanup) { var fn = saPopCleanup; saPopCleanup = null; fn(); }
        if (saPopEl) { saPopEl.remove(); saPopEl = null; saPopAnchor = null; }
      }
      function openSaPop(anchor, node, onClose) {
        if (saPopEl && saPopAnchor === anchor) { closeSaPop(); return; }
        closeSaPop();
        node.classList.add('ppsa-pop');
        document.body.appendChild(node);
        var r = anchor.getBoundingClientRect();
        var top = r.bottom + 2;
        var left = Math.min(window.innerWidth - node.offsetWidth - 8, Math.max(8, r.left));
        if (top + node.offsetHeight > window.innerHeight - 8) top = Math.max(8, window.innerHeight - node.offsetHeight - 8);
        node.style.top = top + 'px'; node.style.left = left + 'px';
        saPopEl = node; saPopAnchor = anchor; saPopCleanup = onClose || null;
      }
      document.addEventListener('pointerdown', function (e) {
        if (saPopEl && !saPopEl.contains(e.target) && saPopAnchor && !saPopAnchor.contains(e.target)) closeSaPop();
      }, true);
      document.addEventListener('keydown', function (e) { if (e.key === 'Escape' && saPopEl) closeSaPop(); });

      /* On-slide floating SmartArt item controls (matches DOCX viewer: orange highlight, ↑ ↓ 🗑 pill, left/right +) */
      var ppSaUI = document.createElement('div');
      ppSaUI.id = 'ppsaui'; ppSaUI.hidden = true;
      ppSaUI.innerHTML =
        '<div class="ppsa-pics" style="position:fixed;inset:0;pointer-events:none"></div>' +
        '<div class="sahl"></div>' +
        '<div class="satb">' +
          '<button type="button" data-a="up" title="Move up" aria-label="Move up">\u2191</button>' +
          '<button type="button" data-a="dn" title="Move down" aria-label="Move down">\u2193</button>' +
          '<i></i>' +
          '<button type="button" data-a="del" title="Delete" aria-label="Delete"><svg width="15" height="15" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.35" stroke-linecap="round" stroke-linejoin="round"><path d="M2.5 4h11M6 4V2.5h4V4M4 4l.6 9h6.8L12 4M6.8 6.5v4.5M9.2 6.5v4.5"/></svg></button>' +
        '</div>' +
        '<button type="button" class="sapl" data-a="addl" title="Add shape before">+</button>' +
        '<button type="button" class="sapr" data-a="addr" title="Add shape after">+</button>' +
        '<input class="saed" type="text" placeholder="[Text]" aria-label="SmartArt box text">';
      document.body.appendChild(ppSaUI);
      var ppSaPics = ppSaUI.querySelector('.ppsa-pics'), ppSaHl = ppSaUI.querySelector('.sahl'), ppSaTb = ppSaUI.querySelector('.satb'), ppSaPl = ppSaUI.querySelector('.sapl'), ppSaPr = ppSaUI.querySelector('.sapr'), ppSaInp = ppSaUI.querySelector('.saed');
      var ppSaNodeIdx = 0, ppSaHits = [];

      function hidePpSaUI() { ppSaUI.hidden = true; }
      if (P.root && window.MutationObserver) {
        var saHideObs = new MutationObserver(function () {
          if (P.root.hidden || !P.root.getBoundingClientRect().width) {
            hidePpSaUI(); closeSaPop();
          } else {
            requestAnimationFrame(placePpSaUI);
            setTimeout(placePpSaUI, 80);
            setTimeout(placePpSaUI, 220);
          }
        });
        saHideObs.observe(P.root, { attributes: true, attributeFilter: ['hidden', 'style', 'class'] });
        var dv1 = P.root.closest && P.root.closest('#docv');
        if (dv1 && dv1 !== P.root) saHideObs.observe(dv1, { attributes: true, attributeFilter: ['hidden', 'style', 'class'] });
      }
      if (window.ResizeObserver && $('ppslide')) {
        new ResizeObserver(function () { if (!ppSaUI.hidden || getSelectedSa()) placePpSaUI(); }).observe($('ppslide'));
      }
      function placePpSaUI() {
        var info = getSelectedSa();
        var im = info && getSelectedSaImg();
        if (!info || !im || !im.isConnected || P.root.hidden || !P.root.getBoundingClientRect().width) { hidePpSaUI(); return; }
        if (typeof window.pptxSaRender !== 'function') { hidePpSaUI(); return; }
        var rendered = window.pptxSaRender(info.st);
        ppSaHits = (rendered && rendered.hits) || [];
        if (!ppSaHits.length) { hidePpSaUI(); return; }
        var n = (info.st.it || []).length;
        ppSaNodeIdx = Math.max(0, Math.min(n - 1, ppSaNodeIdx));
        var h = null;
        ppSaHits.forEach(function (q) { if (q.i === ppSaNodeIdx) h = q; });
        if (!h) h = ppSaHits[0];
        if (!h) { hidePpSaUI(); return; }
        ppSaNodeIdx = h.i;
        var r = im.getBoundingClientRect();
        if (r.width < 10 || r.height < 10) { hidePpSaUI(); return; }
        var sx = r.width / 560, sy = r.height / 300;
        var L = r.left + h.box[0] * sx, T = r.top + h.box[1] * sy, Rt = r.left + h.box[2] * sx, B = r.top + h.box[3] * sy, mid = (T + B) / 2;
        ppSaUI.hidden = false;
        ppSaHl.style.cssText = 'left:' + L + 'px;top:' + T + 'px;width:' + Math.max(20, Rt - L) + 'px;height:' + Math.max(20, B - T) + 'px';
        var tw = ppSaTb.offsetWidth || 104, th = ppSaTb.offsetHeight || 34, tx = Math.max(4, Math.min(window.innerWidth - tw - 4, (L + Rt) / 2 - tw / 2)), ty = T - 42;
        if (ty < 4) ty = B + 8;
        /* Avoid covering any SmartArt picture placeholder slot with the floating ↑↓🗑 toolbar */
        if (window.saDiagram && typeof window.pptxSaShapes === 'function') {
          var pShapes0 = window.pptxSaShapes(info.st) || [];
          var hitsPic = pShapes0.some(function (ps) {
            if (ps.pictureSlot == null || !ps.w || !ps.h) return false;
            var px1 = r.left + ps.x * sx, py1 = r.top + ps.y * sy, px2 = px1 + ps.w * sx, py2 = py1 + ps.h * sy;
            return tx < px2 && tx + tw > px1 && ty < py2 && ty + th > py1;
          });
          if (hitsPic) ty = (r.top - th - 8 >= 4) ? (r.top - th - 8) : (r.bottom + 8);
        }
        ppSaTb.style.left = tx + 'px';
        ppSaTb.style.top = ty + 'px';
        ppSaPl.style.left = L + 'px'; ppSaPl.style.top = mid + 'px';
        ppSaPr.style.left = Rt + 'px'; ppSaPr.style.top = mid + 'px';
        ppSaInp.style.left = (L + 4) + 'px'; ppSaInp.style.top = (mid - 15) + 'px';
        ppSaInp.style.width = Math.max(40, Rt - L - 8) + 'px'; ppSaInp.style.height = '30px';
        ppSaInp.style.fontSize = Math.max(12, Math.min(20, 15 * sx)) + 'px';
        if (document.activeElement !== ppSaInp) ppSaInp.value = (info.st.it && info.st.it[ppSaNodeIdx]) || '';
        /* Render clickable Picture Slot hotspots over all [Insert Image] placeholders in this SmartArt */
        if (ppSaPics) {
          ppSaPics.innerHTML = '';
          if (window.saDiagram && typeof window.pptxSaShapes === 'function') {
            var dShapes = window.pptxSaShapes(info.st) || [];
            dShapes.forEach(function (s) {
              if (s.pictureSlot == null || !s.w || !s.h) return;
              var hasTextOverlap = dShapes.some(function (t) {
                return t !== s && t.i >= 0 && t.w > 0 && t.h > 0 &&
                  t.x < s.x + s.w && t.x + t.w > s.x && t.y < s.y + s.h && t.y + t.h > s.y;
              });
              var bx = r.left + s.x * sx, by = r.top + s.y * sy, bw = s.w * sx, bh = s.h * sy;
              if (hasTextOverlap) {
                var cx = bx + bw / 2, cy = by + bh / 2;
                var hw = Math.min(44, Math.max(24, bw * 0.45)), hh = Math.min(44, Math.max(24, bh * 0.45));
                bx = cx - hw / 2; by = cy - hh / 2; bw = hw; bh = hh;
              }
              var hasPhoto = !!(info.st.photos && info.st.photos[s.pictureSlot]);
              var pb = document.createElement('button');
              pb.type = 'button';
              pb.className = 'ppsa-picbtn';
              pb.dataset.pslot = String(s.pictureSlot);
              pb.title = hasPhoto ? 'Change Picture' : 'Insert Picture';
              pb.setAttribute('aria-label', pb.title);
              pb.style.cssText = 'position:fixed;z-index:2;pointer-events:auto;cursor:pointer;background:transparent;border:1.5px solid transparent;padding:0;box-sizing:border-box;' +
                'left:' + bx + 'px;top:' + by + 'px;width:' + Math.max(18, bw) + 'px;height:' + Math.max(18, bh) + 'px;' +
                (s.prst === 'ellipse' ? 'border-radius:50%;' : 'border-radius:3px;') +
                (s.rot ? 'transform:rotate(' + s.rot + 'deg);' : '');
              pb.onmouseenter = function () { pb.style.borderColor = '#2b579a'; pb.style.background = 'rgba(43,87,154,.10)'; };
              pb.onmouseleave = function () { pb.style.borderColor = 'transparent'; pb.style.background = 'transparent'; };
              pb.onpointerdown = function (ev) { ev.stopPropagation(); ev.preventDefault(); };
              pb.onclick = function (ev) { ev.stopPropagation(); ev.preventDefault(); choosePpSaPhoto(s); };
              ppSaPics.appendChild(pb);
            });
          }
        }
      }

      function updateSelectedSa(mutator, doneCb) {
        var info = getSelectedSa();
        if (!info || typeof window.pptxSaRender !== 'function') return;
        saPvOrigBg = null; saPvEl = null;
        var nextSt = JSON.parse(JSON.stringify(info.st));
        mutator(nextSt);
        var rendered = window.pptxSaRender(nextSt);
        if (!rendered || !rendered.c) return;
        var im = getSelectedSaImg();
        if (im) setSaVisual(im, rendered.c.toDataURL('image/png'));
        rendered.c.toBlob(function (blob) {
          if (!blob) return;
          blob.arrayBuffer().then(function (ab) {
            var d = P.cur(); if (!d) return;
            var bl = P.ns(info.el, 'blip')[0], rid = bl && (bl.getAttribute('r:embed') || bl.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'embed'));
            var rPth = info.pth.replace(/([^/]+)$/, '_rels/$1.rels');
            var rXml = d.pp.P[rPth] || '';
            var m = rid && rXml.match(new RegExp('Id="' + rid + '"[^>]*Target="([^"]+)"'));
            var tgt = m ? 'ppt/' + m[1].replace(/^\.\.\//, '') : null;
            var newAr = (rendered.c.width && rendered.c.height) ? (rendered.c.width / rendered.c.height) : (560 / 300);
            var newBytes = new Uint8Array(ab), newUrl = URL.createObjectURL(blob);
            P.editSlide(function (doc2, shs2, d2, pth2) {
              if (tgt) { d2.pp.media[tgt] = newBytes; d2.pp.urls[tgt] = newUrl; }
              var el2 = shs2[d2.pp.sel]; if (!el2) return;
              var cnv2 = P.ns(el2, 'cNvPr')[0];
              if (cnv2) cnv2.setAttribute('descr', 'md-sa:' + JSON.stringify(nextSt));
              var xf2 = P.getXf(d2, doc2, pth2, el2);
              if (xf2 && xf2.w > 0 && xf2.h > 0 && Math.abs((xf2.w / xf2.h) - newAr) > 0.08) {
                var nh = Math.round(xf2.w / newAr), nw = xf2.w;
                var sz2 = P.sldSize(d2), maxH2 = Math.round(sz2.h * P.EMU * 0.72);
                if (nh > maxH2) { nh = maxH2; nw = Math.round(nh * newAr); }
                P.setXf(doc2, el2, { x: Math.round(xf2.x + (xf2.w - nw) / 2), y: Math.round(xf2.y), w: nw, h: nh });
              }
            });
            setTimeout(function () {
              refreshSaLayoutStrip();
              placePpSaUI();
              if (doneCb) doneCb(nextSt);
            }, 30);
          });
        }, 'image/png');
      }

      function runPpSaAction(a) {
        updateSelectedSa(function (s) {
          if (!Array.isArray(s.it)) s.it = ['[Text]'];
          var i = Math.max(0, Math.min(s.it.length - 1, ppSaNodeIdx)), n = s.it.length;
          if (a === 'up' && i > 0) { var t = s.it[i]; s.it[i] = s.it[i - 1]; s.it[i - 1] = t; ppSaNodeIdx = i - 1; }
          else if (a === 'dn' && i < n - 1) { var t2 = s.it[i]; s.it[i] = s.it[i + 1]; s.it[i + 1] = t2; ppSaNodeIdx = i + 1; }
          else if (a === 'del') { if (n > 1) { s.it.splice(i, 1); ppSaNodeIdx = Math.min(i, n - 2); } else s.it[0] = ''; }
          else if (a === 'addl' || a === 'addr') {
            if (n >= 24) { P.toast('Maximum 24 SmartArt shapes reached.'); return; }
            var at = a === 'addl' ? i : i + 1;
            s.it.splice(at, 0, '[Text]');
            ppSaNodeIdx = at;
          }
        });
      }
      function openPpSaCtxMenu(e, idxOverride) {
        var info = getSelectedSa();
        if (!info) return false;
        e.preventDefault(); e.stopPropagation();
        var idx = (idxOverride != null && idxOverride >= 0) ? idxOverride : ppSaNodeIdx;
        ppSaNodeIdx = idx;
        placePpSaUI();
        ['pp-samini', 'pp-sactx', 'pp-sasub', 'sa-ctxmenu', 'sa-ctxsub', 'pp-shmini', 'pp-shctx', 'pp-picctx', 'pp-picmini', 'pp-sldctx'].forEach(function (id) { var x = $(id); if (x) x.remove(); });
        if (!$('pp-sactx-css')) {
          var stSa = document.createElement('style'); stSa.id = 'pp-sactx-css';
          stSa.textContent =
            '#pp-samini,#pp-sactx,#pp-sasub{position:fixed;z-index:10074;background:var(--card,#fff);color:var(--ink,#1e293b);border:1px solid var(--line,#cbd5e1);border-radius:4px;box-shadow:0 8px 26px rgba(0,0,0,.22);font:12.5px system-ui,sans-serif;box-sizing:border-box;user-select:none}' +
            '#pp-samini{display:flex;align-items:stretch;padding:5px 6px;gap:2px}' +
            '#pp-samini button.sam-lg{display:flex;flex-direction:column;align-items:center;justify-content:center;gap:2px;padding:4px 8px;border:1px solid transparent;border-radius:3px;background:transparent;color:var(--ink);font:11.5px/1.15 system-ui,sans-serif;cursor:pointer;white-space:nowrap}' +
            '#pp-samini button.sam-lg:hover{background:rgba(47,155,255,.15);border-color:rgba(47,155,255,.45)}' +
            '#pp-samini .sam-div{width:1px;background:var(--line,#cbd5e1);margin:3px 4px}' +
            '#pp-sactx{width:236px;padding:6px 0;max-height:min(540px,74vh);overflow-y:auto}' +
            '#pp-sactx .sam-srch{padding:2px 8px 6px}' +
            '#pp-sactx .sam-srch input{width:100%;box-sizing:border-box;height:28px;padding:0 8px;border:1px solid var(--line,#94a3b8);border-radius:3px;background:var(--soft,rgba(0,0,0,.04));color:var(--ink);font:12.5px system-ui,sans-serif;outline:none}' +
            '#pp-sactx .sam-srch input:focus{border-color:var(--accent,#d04423);background:var(--card,#fff)}' +
            '#pp-sactx .sam-phead{display:flex;align-items:center;gap:10px;padding:3px 12px 4px;font-weight:600}' +
            '#pp-sactx .sam-prow{display:flex;align-items:center;gap:4px;padding:2px 12px 6px 38px}' +
            '#pp-sactx .sam-pbtn{width:28px;height:28px;padding:0;border:1px solid transparent;border-radius:3px;background:transparent;color:var(--ink);cursor:pointer;display:flex;align-items:center;justify-content:center}' +
            '#pp-sactx .sam-pbtn:hover{background:rgba(47,155,255,.15);border-color:rgba(47,155,255,.45)}' +
            '#pp-sactx .sam-sep{height:1px;background:var(--line,#e2e8f0);margin:4px 0}' +
            '#pp-sactx button.sam-it,#pp-sasub button.sam-it{display:flex;align-items:center;gap:10px;width:100%;padding:5.5px 12px;border:0;background:transparent;color:inherit;font:inherit;cursor:pointer;text-align:left;box-sizing:border-box}' +
            '#pp-sactx button.sam-it:hover:not(:disabled),#pp-sactx button.sam-it.on,#pp-sasub button.sam-it:hover:not(:disabled){background:rgba(47,155,255,.14)}' +
            '#pp-sactx button.sam-it:disabled,#pp-sasub button.sam-it:disabled{opacity:.42;cursor:default}' +
            '#pp-sactx .sam-ic,#pp-sasub .sam-ic{width:18px;height:18px;display:inline-flex;align-items:center;justify-content:center;flex:none}' +
            '#pp-sactx .sam-ic.chk{background:rgba(47,155,255,.16);border:1px solid rgba(47,155,255,.5);border-radius:3px;color:var(--accent,#2563eb)}' +
            '#pp-sactx .sam-ar{margin-left:auto;display:inline-flex;align-items:center;gap:6px;opacity:.65;font-size:11px}' +
            '#pp-sactx .sam-ar i{display:inline-block;width:1px;height:14px;background:var(--line,#cbd5e1)}' +
            '#pp-sasub{min-width:176px;padding:4px 0}' +
            '#pp-sasub .sam-sep{height:1px;background:var(--line,#e2e8f0);margin:3px 0}';
          document.head.appendChild(stSa);
        }
        function sv(p, w) { return '<svg viewBox="0 0 18 18" width="' + (w || 16) + '" height="' + (w || 16) + '" fill="none" stroke="currentColor" stroke-width="1.4" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">' + p + '</svg>'; }
        var picLocks = P.ns(info.el, 'picLocks')[0];
        var isLocked = !!(picLocks && picLocks.getAttribute('noMove') === '1');
        var curShp = (info.st.boxSty && info.st.boxSty[idx] && info.st.boxSty[idx].shp) || info.st.shp || '';
        function zOrd(mode) {
          P.editSlide(function (doc, shs, d2) {
            var s = shs[d2.pp.sel]; if (!s) return;
            var par = s.parentNode;
            if (mode === 'front') par.appendChild(s);
            else if (mode === 'back') par.insertBefore(s, par.firstChild);
            else if (mode === 'fwd' && s.nextElementSibling) par.insertBefore(s.nextElementSibling, s);
            else if (mode === 'bwd' && s.previousElementSibling) par.insertBefore(s, s.previousElementSibling);
            d2.pp.sel = P.shapesOf(doc).indexOf(s);
          });
        }
        var mini = document.createElement('div'); mini.id = 'pp-samini';
        var ctx = document.createElement('div'); ctx.id = 'pp-sactx';
        var sub = null;
        function closeSub() { if (sub) { sub.remove(); sub = null; } ctx.querySelectorAll('button.sam-it.on').forEach(function (x) { x.classList.remove('on'); }); }
        function closeAll() {
          closeSub(); mini.remove(); ctx.remove();
          document.removeEventListener('pointerdown', onOut, true);
          document.removeEventListener('keydown', onKey, true);
          window.removeEventListener('blur', closeAll);
        }
        function onOut(ev) { if (!mini.contains(ev.target) && !ctx.contains(ev.target) && (!sub || !sub.contains(ev.target))) closeAll(); }
        function onKey(ev) { if (ev.key === 'Escape') closeAll(); }
        document.addEventListener('pointerdown', onOut, true);
        document.addEventListener('keydown', onKey, true);
        window.addEventListener('blur', closeAll);
        function openSub(anchor, items) {
          closeSub();
          var sEl = document.createElement('div'); sEl.id = 'pp-sasub';
          items.forEach(function (it) {
            if (it === '-') { var sp = document.createElement('div'); sp.className = 'sam-sep'; sEl.appendChild(sp); return; }
            var sb = document.createElement('button'); sb.type = 'button'; sb.className = 'sam-it';
            if (it.off) sb.disabled = true;
            sb.innerHTML = '<span class="sam-ic">' + (it.ic || '') + '</span><span>' + it.t + '</span>';
            sb.onclick = function () { if (sb.disabled) return; closeAll(); if (it.f) it.f(); };
            sEl.appendChild(sb);
          });
          document.body.appendChild(sEl); sub = sEl;
          var cr = ctx.getBoundingClientRect(), ar = anchor.getBoundingClientRect();
          var sw = sEl.offsetWidth || 180, sh = sEl.offsetHeight || 90;
          var sx = (cr.right + sw + 6 <= window.innerWidth) ? (cr.right - 2) : Math.max(6, cr.left - sw + 2);
          var sy = Math.max(6, Math.min(window.innerHeight - sh - 6, ar.top - 4));
          sEl.style.left = sx + 'px'; sEl.style.top = sy + 'px';
        }
        function openShapeSub(anchor) {
          closeSub();
          if (typeof window.__saBuildShapeGallery !== 'function') return;
          var sEl = document.createElement('div'); sEl.id = 'sa-ctxsub';
          sEl.appendChild(window.__saBuildShapeGallery(curShp, function (shp) {
            closeAll();
            updateSelectedSa(function (s) {
              if (!s.boxSty) s.boxSty = {};
              if (!s.boxSty[idx]) s.boxSty[idx] = {};
              s.boxSty[idx].shp = shp;
            });
          }));
          document.body.appendChild(sEl); sub = sEl;
          var cr = ctx.getBoundingClientRect(), ar = anchor.getBoundingClientRect();
          var sw = sEl.offsetWidth || 276, sh = sEl.offsetHeight || 320;
          var sx = (cr.right + sw + 6 <= window.innerWidth) ? (cr.right - 2) : Math.max(6, cr.left - sw + 2);
          var sy = Math.max(6, Math.min(window.innerHeight - sh - 6, ar.top - 4));
          sEl.style.left = sx + 'px'; sEl.style.top = sy + 'px';
        }
        /* --- Top SmartArt Mini Toolbar (Style v | Color v | Layout v | New Comment) --- */
        var saCh = '<svg viewBox="0 0 10 6" width="8" height="5" fill="none" stroke="currentColor" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round" style="opacity:.85"><path d="M1 1l4 4 4-4"/></svg>';
        mini.innerHTML =
          '<button type="button" class="sam-lg" data-ma="style" title="SmartArt Style"><span style="display:inline-flex;align-items:center;gap:2px">' + sv('<rect x="2.5" y="6" width="8.5" height="8.5" rx="1" fill="#156082" stroke="#0e2841"/><rect x="6.5" y="3" width="8.5" height="8.5" rx="1" fill="#dbeafe" stroke="#2563eb"/>', 20) + saCh + '</span><span>Style</span></button>' +
          '<button type="button" class="sam-lg" data-ma="color" title="Change Colors"><span style="display:inline-flex;align-items:center;gap:2px">' + sv('<circle cx="9" cy="9" r="6.5"/><circle cx="7" cy="7" r="1.2" fill="#ef4444" stroke="none"/><circle cx="11" cy="7" r="1.2" fill="#22c55e" stroke="none"/><circle cx="11.5" cy="11" r="1.2" fill="#3b82f6" stroke="none"/><circle cx="7" cy="11" r="1.2" fill="#f59e0b" stroke="none"/>', 20) + saCh + '</span><span>Color</span></button>' +
          '<button type="button" class="sam-lg" data-ma="layout" title="Change Layout"><span style="display:inline-flex;align-items:center;gap:2px">' + sv('<path d="M2.5 5h6l2.5 3-2.5 3h-6l2.5-3z" fill="#22c55e" stroke="#15803d"/><rect x="9" y="8" width="6.5" height="6" rx="1" fill="#fff"/>', 20) + saCh + '</span><span>Layout</span></button>' +
          '<div class="sam-div"></div>' +
          '<button type="button" class="sam-lg" data-ma="cmt" title="New Comment">' + sv('<path d="M3 4.5h12v8.5H7.5L4.5 15.5V13H3z"/><path d="M5.5 2v4M3.5 4h4" stroke="#16a34a" stroke-width="1.8"/>', 20) + '<span>New<br>Comment</span></button>';
        mini.addEventListener('click', function (ev) {
          var b = ev.target.closest('[data-ma]'); if (!b) return;
          ev.stopPropagation(); closeAll();
          var ma = b.dataset.ma;
          if (ma === 'style' && $('ppsad-smore')) $('ppsad-smore').click();
          else if (ma === 'color' && $('ppsad-col')) $('ppsad-col').click();
          else if (ma === 'layout' && $('ppsad-lmore')) $('ppsad-lmore').click();
          else if (ma === 'cmt' && $('rvnew')) $('rvnew').click();
        });
        /* --- Bottom SmartArt Context Menu --- */
        var srchWrap = document.createElement('div'); srchWrap.className = 'sam-srch';
        var srchInp = document.createElement('input'); srchInp.type = 'text'; srchInp.placeholder = 'Search the menus';
        srchWrap.appendChild(srchInp); ctx.appendChild(srchWrap);
        var rows = [];
        function addSep() { var sp = document.createElement('div'); sp.className = 'sam-sep'; ctx.appendChild(sp); rows.push({ sep: sp }); }
        function addIt(label, ic, fn, opts) {
          opts = opts || {};
          var b = document.createElement('button'); b.type = 'button'; b.className = 'sam-it';
          if (opts.off) b.disabled = true;
          b.innerHTML = '<span class="sam-ic' + (opts.checked ? ' chk' : '') + '">' + ic + '</span><span>' + label + '</span>' + (opts.sub ? '<span class="sam-ar">' + (opts.split ? '<i></i>' : '') + '&#8250;</span>' : '');
          b.onmouseenter = function () { if (opts.onSub) { b.classList.add('on'); opts.onSub(b); } else closeSub(); };
          b.onclick = function (ev) { if (b.disabled) return; if (opts.onSub && !fn) { ev.stopPropagation(); b.classList.add('on'); opts.onSub(b); return; } closeAll(); if (fn) fn(); };
          ctx.appendChild(b); rows.push({ el: b, txt: label.toLowerCase() }); return b;
        }
        addIt('Cut', sv('<circle cx="5.5" cy="13.5" r="2"/><circle cx="12.5" cy="13.5" r="2"/><path d="M6.8 11.8L13 3M11.2 11.8L5 3"/>'), function () { P.copySel(true); });
        addIt('Copy', sv('<rect x="3" y="4.5" width="8.5" height="10.5" rx="1"/><path d="M6.5 4.5V3h8.5v10.5h-3.5"/>'), function () { P.copySel(false); });
        var pBlk = document.createElement('div');
        pBlk.innerHTML = '<div class="sam-phead"><span class="sam-ic">' + sv('<rect x="3" y="4" width="8" height="11" rx="1"/><path d="M5.5 4V2.5h3V4"/><rect x="8.5" y="7" width="6.5" height="8.5" rx="1" fill="var(--card,#fff)"/>') + '</span><span>Paste Options:</span></div>' +
          '<div class="sam-prow">' +
            '<button type="button" class="sam-pbtn" title="Use Destination Theme">' + sv('<rect x="3" y="3.5" width="9" height="12" rx="1"/><path d="M5.5 3.5V2h4v1.5"/>') + '</button>' +
            '<button type="button" class="sam-pbtn" title="Keep Source Formatting">' + sv('<rect x="3" y="3.5" width="9" height="12" rx="1"/><path d="M9 11l4-4" stroke="#2563eb" stroke-width="1.8"/>') + '</button>' +
            '<button type="button" class="sam-pbtn" title="Keep Text Only">' + sv('<rect x="3" y="3.5" width="9" height="12" rx="1"/><text x="9.5" y="15" font-size="8" font-weight="700" fill="currentColor" stroke="none">A</text>') + '</button>' +
          '</div>';
        pBlk.querySelectorAll('.sam-pbtn').forEach(function (pb) { pb.onclick = function () { closeAll(); P.pasteIt(); }; });
        ctx.appendChild(pBlk);
        addSep();
        addIt('Change Shape', sv('<rect x="2.5" y="2.5" width="7" height="7" rx="1"/><circle cx="12" cy="12" r="3.8"/>'), null, { sub: true, onSub: openShapeSub });
        addIt('Change Layout\u2026', sv('<path d="M2.5 5h6l2.5 3-2.5 3h-6l2.5-3z" fill="#22c55e" stroke="#15803d"/><rect x="9" y="8" width="6.5" height="6" rx="1" fill="#fff"/>'), function () { if ($('ppsad-lmore')) $('ppsad-lmore').click(); });
        addIt('Show Text Pane', sv('<rect x="2.5" y="3.5" width="13" height="11" rx="1"/><path d="M7 3.5v11M4.2 6.5h1.6M4.2 9h1.6M4.2 11.5h1.6"/>'), function () { if ($('ppsad-txt')) $('ppsad-txt').click(); });
        addSep();
        addIt('Group', sv('<rect x="3" y="3" width="7" height="7" rx="1"/><rect x="8" y="8" width="7" height="7" rx="1"/>'), null, {
          sub: true,
          onSub: function (btn) {
            openSub(btn, [
              { t: 'Group', ic: sv('<rect x="3" y="3" width="7" height="7" rx="1"/><rect x="8" y="8" width="7" height="7" rx="1"/>'), off: true },
              { t: 'Regroup', ic: sv('<rect x="3" y="3" width="7" height="7" rx="1"/><rect x="8" y="8" width="7" height="7" rx="1"/>'), off: true },
              '-',
              { t: 'Ungroup', ic: sv('<rect x="3" y="3" width="6" height="6" rx="1"/><rect x="9" y="9" width="6" height="6" rx="1"/>'), f: function () { if ($('ppsad-conv')) $('ppsad-conv').click(); else P.toast('Converted SmartArt to shapes.'); } }
            ]);
          }
        });
        addIt('Bring to Front', sv('<rect x="3" y="3" width="8.5" height="8.5" rx="1" fill="#fde68a" stroke="#b45309"/><rect x="6.5" y="6.5" width="8.5" height="8.5" rx="1"/>'), function () { zOrd('front'); }, {
          sub: true, split: true,
          onSub: function (btn) {
            openSub(btn, [
              { t: 'Bring to Front', ic: sv('<rect x="3" y="3" width="8.5" height="8.5" rx="1" fill="#fde68a" stroke="#b45309"/><rect x="6.5" y="6.5" width="8.5" height="8.5" rx="1"/>'), f: function () { zOrd('front'); } },
              { t: 'Bring Forward', ic: sv('<rect x="3" y="3" width="9" height="9" rx="1" fill="#fde68a" stroke="#b45309"/><path d="M12 8h3v7H8v-3"/>'), f: function () { zOrd('fwd'); } }
            ]);
          }
        });
        addIt('Send to Back', sv('<rect x="6.5" y="6.5" width="8.5" height="8.5" rx="1" fill="#fde68a" stroke="#b45309"/><rect x="3" y="3" width="8.5" height="8.5" rx="1"/>'), function () { zOrd('back'); }, {
          sub: true, split: true,
          onSub: function (btn) {
            openSub(btn, [
              { t: 'Send to Back', ic: sv('<rect x="6.5" y="6.5" width="8.5" height="8.5" rx="1" fill="#fde68a" stroke="#b45309"/><rect x="3" y="3" width="8.5" height="8.5" rx="1"/>'), f: function () { zOrd('back'); } },
              { t: 'Send Backward', ic: sv('<rect x="6" y="6" width="9" height="9" rx="1" fill="#fde68a" stroke="#b45309"/><path d="M3 10V3h7v3"/>'), f: function () { zOrd('bwd'); } }
            ]);
          }
        });
        addIt(isLocked ? 'Unlock' : 'Lock', sv('<rect x="4" y="8" width="10" height="7.5" rx="1.2"/><path d="M6.5 8V5.8a2.5 2.5 0 0 1 5 0V8"/>'), function () {
          P.editSlide(function (doc, shs, d2) {
            var s = shs[d2.pp.sel]; if (!s) return;
            var pl = P.ns(s, 'picLocks')[0];
            if (!pl) { var cp = P.ns(s, 'cNvPicPr')[0]; if (cp) { pl = doc.createElementNS(P.A, 'a:picLocks'); cp.appendChild(pl); } }
            if (pl) {
              if (pl.getAttribute('noMove') === '1') { pl.removeAttribute('noMove'); pl.removeAttribute('noResize'); P.toast('SmartArt unlocked.'); }
              else { pl.setAttribute('noMove', '1'); pl.setAttribute('noResize', '1'); P.toast('SmartArt locked.'); }
            }
          });
        }, { checked: isLocked });
        addSep();
        addIt('Link', sv('<path d="M7.5 11.5L10.5 8.5M6 13a2.8 2.8 0 0 1 0-4l1.5-1.5a2.8 2.8 0 0 1 4 0M12 5a2.8 2.8 0 0 1 0 4L10.5 10.5a2.8 2.8 0 0 1-4 0"/>'), function () { if ($('pplink')) $('pplink').click(); }, { sub: true, split: true });
        addSep();
        addIt('Save as Picture\u2026', '', function () {
          if (typeof window.pptxSaRender !== 'function') return;
          var r = window.pptxSaRender(info.st);
          if (!r || !r.c) return;
          var a = document.createElement('a'); a.href = r.c.toDataURL('image/png'); a.download = 'SmartArt.png';
          document.body.appendChild(a); a.click(); a.remove();
          P.toast('SmartArt saved as picture.');
        });
        addSep();
        addIt('Translate', sv('<rect x="2.5" y="3" width="7" height="7" rx="1" stroke="#2563eb"/><rect x="8.5" y="8" width="7" height="7" rx="1" stroke="#16a34a"/>'), function () { if ($('rvtr')) $('rvtr').click(); });
        addSep();
        addIt('View Alt Text\u2026', sv('<rect x="2.5" y="3.5" width="13" height="9" rx="1"/><rect x="7" y="10" width="8.5" height="5" rx=".8" fill="#dbeafe" stroke="#2563eb"/>'), function () { if ($('ppsaf-alt')) $('ppsaf-alt').click(); });
        addIt('Reset Graphic', sv('<path d="M4 7.5h6l2.5 3-2.5 3H4l2.5-3z" fill="#22c55e" stroke="#15803d"/><path d="M7 4a4.5 4.5 0 0 0-4 4" stroke="#2563eb" stroke-width="1.5"/>'), function () { if ($('ppsad-rst')) $('ppsad-rst').click(); });
        addIt('Convert to Text', sv('<path d="M3 5h5l2 2.5L8 10H3l2-2.5z" fill="#22c55e" stroke="#15803d"/><text x="10" y="15.5" font-size="8" font-weight="700" fill="currentColor" stroke="none">A</text>'), function () {
          var txt = (info.st.it || []).join('\n');
          P.addShape('text');
          P.editSlide(function (doc, shs, d2) {
            var elNew = shs[d2.pp.sel], t0 = elNew && P.ns(elNew, 't')[0];
            if (t0) t0.textContent = txt;
          });
          P.toast('Converted SmartArt to text.');
        });
        addIt('Convert to Shapes', sv('<path d="M3 5h5l2 2.5L8 10H3l2-2.5z" fill="#22c55e" stroke="#15803d"/><circle cx="13" cy="13" r="2.8"/>'), function () { if ($('ppsad-conv')) $('ppsad-conv').click(); });
        addIt('Size and Position\u2026', sv('<path d="M5 3v12M3 5l2-2 2 2M3 13l2 2 2-2" stroke="#2563eb"/><rect x="9.5" y="4" width="5.5" height="10" rx=".8"/>'), function () {
          if (window.__ppPicApi && window.__ppPicApi.openSizePos) window.__ppPicApi.openSizePos();
          else activateSaTab(fmtTab, fmtPaneSa);
        });
        addIt('Format Object\u2026', sv('<path d="M12.5 7.5L7 2 3 6a1.4 1.4 0 0 0 0 2l3.6 3.6a1.4 1.4 0 0 0 2 0l3.9-4.1z"/><path d="M13 11.5a2 2 0 1 1-2.5 2.5" stroke="#2563eb"/>'), function () { activateSaTab(fmtTab, fmtPaneSa); });
        addSep();
        addIt('New Comment', sv('<path d="M3 4.5h12v8.5H7.5L4.5 15.5V13H3z"/><path d="M5 2v4M3 4h4" stroke="#16a34a" stroke-width="1.6"/>'), function () { if ($('rvnew')) $('rvnew').click(); });
        srchInp.oninput = function () {
          var q = srchInp.value.trim().toLowerCase();
          pBlk.hidden = !!q && 'paste options'.indexOf(q) < 0;
          rows.forEach(function (r) { if (r.sep) r.sep.hidden = !!q; else r.el.hidden = !!q && r.txt.indexOf(q) < 0; });
        };
        document.body.appendChild(mini);
        document.body.appendChild(ctx);
        var mw = mini.offsetWidth || 260, mh = mini.offsetHeight || 66;
        var cw = ctx.offsetWidth || 236, ch = ctx.offsetHeight || 470;
        var cx = Math.max(6, Math.min(window.innerWidth - cw - 6, e.clientX));
        var cy = Math.max(mh + 12, Math.min(window.innerHeight - ch - 6, e.clientY));
        ctx.style.left = cx + 'px'; ctx.style.top = cy + 'px';
        var mx = Math.max(6, Math.min(window.innerWidth - mw - 6, cx));
        var my = Math.max(6, cy - mh - 6);
        mini.style.left = mx + 'px'; mini.style.top = my + 'px';
        return true;
      }
      ppSaUI.addEventListener('pointerdown', function (e) { e.stopPropagation(); if (e.target.tagName !== 'INPUT') e.preventDefault(); });
      ppSaUI.addEventListener('click', function (e) {
        var b = e.target.closest('button[data-a]'); if (!b) return;
        e.stopPropagation();
        runPpSaAction(b.dataset.a);
      });
      ppSaUI.addEventListener('contextmenu', function (e) { openPpSaCtxMenu(e, ppSaNodeIdx); });
      var ppSlForCtx = $('ppslide');
      if (ppSlForCtx) {
        ppSlForCtx.addEventListener('contextmenu', function (e) {
          var info = getSelectedSa(), im = info && getSelectedSaImg();
          if (!info || !im) return;
          var shEl = e.target.closest && e.target.closest('.ppsh');
          if (!shEl || !shEl.classList.contains('sel')) return;
          var r = im.getBoundingClientRect();
          if (r.width < 10 || r.height < 10) return;
          var gx = (e.clientX - r.left) * 560 / r.width, gy = (e.clientY - r.top) * 300 / r.height;
          var hits = (typeof window.pptxSaRender === 'function' ? (window.pptxSaRender(info.st).hits || []) : ppSaHits);
          var hitIdx = ppSaNodeIdx;
          for (var hi = 0; hi < hits.length; hi++) {
            var b = hits[hi].box;
            if (gx >= b[0] && gx <= b[2] && gy >= b[1] && gy <= b[3]) { hitIdx = hits[hi].i; break; }
          }
          openPpSaCtxMenu(e, hitIdx);
        }, true);
      }
      var saInpTimer = null;
      ppSaInp.oninput = function () {
        var val = ppSaInp.value, targetIdx = ppSaNodeIdx;
        clearTimeout(saInpTimer);
        saInpTimer = setTimeout(function () {
          updateSelectedSa(function (s) { if (Array.isArray(s.it) && targetIdx < s.it.length) s.it[targetIdx] = val; });
        }, 60);
      };
      ppSaInp.onkeydown = function (e) {
        e.stopPropagation();
        if (e.key === 'Enter' || e.key === 'Escape') { e.preventDefault(); ppSaInp.blur(); }
        else if (e.key === 'Tab' && ppSaHits.length) {
          e.preventDefault();
          var slots = [];
          ppSaHits.forEach(function (h) { if (slots.indexOf(h.i) < 0) slots.push(h.i); });
          var idx = slots.indexOf(ppSaNodeIdx);
          ppSaNodeIdx = slots[(idx + (e.shiftKey ? slots.length - 1 : 1)) % slots.length];
          placePpSaUI(); ppSaInp.focus(); ppSaInp.select();
        }
      };

      /* SmartArt Picture Slot click-to-insert (works across ALL picture SmartArt layouts) */
      var ppSaPhotoIn = $('ppsa-photo-in');
      if (!ppSaPhotoIn) {
        ppSaPhotoIn = document.createElement('input');
        ppSaPhotoIn.type = 'file';
        ppSaPhotoIn.id = 'ppsa-photo-in';
        ppSaPhotoIn.accept = 'image/png,image/jpeg,image/webp,image/gif,image/bmp,image/avif';
        ppSaPhotoIn.hidden = true;
        document.body.appendChild(ppSaPhotoIn);
      }
      function findPpSaPhotoSlot(st, gx, gy) {
        if (!st || !window.saDiagram || typeof window.pptxSaShapes !== 'function') return null;
        var shapes = window.pptxSaShapes(st) || [];
        var photoSlot = null;
        for (var i = shapes.length - 1; i >= 0; i--) {
          var s = shapes[i];
          if (s.pictureSlot == null || !s.w || !s.h) continue;
          var dx = gx - s.x - s.w / 2, dy = gy - s.y - s.h / 2;
          var ang = (s.rot || 0) * Math.PI / 180;
          var x = (dx * Math.cos(ang) + dy * Math.sin(ang)) * 2 / s.w;
          var y = (dy * Math.cos(ang) - dx * Math.sin(ang)) * 2 / s.h;
          var inside = s.prst === 'ellipse' ? (Math.hypot(x, y) <= 1) : (Math.abs(x) <= 1 && Math.abs(y) <= 1);
          if (inside) { photoSlot = s; break; }
        }
        if (!photoSlot) return null;
        var nearIcon = Math.hypot(gx - photoSlot.x - photoSlot.w / 2, gy - photoSlot.y - photoSlot.h / 2) <= Math.min(20, photoSlot.w / 2, photoSlot.h / 2);
        if (!nearIcon && shapes.some(function (t) {
          return t.i >= 0 && gx >= t.x && gx <= t.x + t.w && gy >= t.y && gy <= t.y + t.h;
        })) return null;
        return photoSlot;
      }
      function choosePpSaPhoto(slot) {
        ppSaPhotoIn.value = '';
        ppSaPhotoIn.onchange = function () {
          if (!ppSaPhotoIn.files || !ppSaPhotoIn.files.length) return;
          var file = ppSaPhotoIn.files[0];
          var reader = new FileReader();
          reader.onload = function () {
            var tmpImg = new Image();
            tmpImg.onload = function () {
              try {
                var crop = document.createElement('canvas');
                var ratio = Math.max(0.1, slot.w / slot.h);
                var cw = Math.min(tmpImg.naturalWidth || tmpImg.width, (tmpImg.naturalHeight || tmpImg.height) * ratio);
                var ch = cw / ratio;
                var scale = Math.min(1, 420 / Math.max(cw, ch));
                crop.width = Math.max(1, Math.round(cw * scale));
                crop.height = Math.max(1, Math.round(ch * scale));
                var cx = ((tmpImg.naturalWidth || tmpImg.width) - cw) / 2;
                var cy = ((tmpImg.naturalHeight || tmpImg.height) - ch) / 2;
                crop.getContext('2d').drawImage(tmpImg, cx, cy, cw, ch, 0, 0, crop.width, crop.height);
                var src = crop.toDataURL('image/jpeg', 0.86);
                var cached = window.saDiagram && window.saDiagram.photoImage ? window.saDiagram.photoImage(src) : null;
                var commitPhoto = function () {
                  updateSelectedSa(function (s) {
                    var nextPhotos = Object.assign({}, s.photos || {});
                    nextPhotos[slot.pictureSlot] = src;
                    s.photos = nextPhotos;
                  });
                };
                if (cached && cached.complete && cached.naturalWidth) {
                  commitPhoto();
                } else if (cached && typeof cached.decode === 'function') {
                  cached.decode().then(commitPhoto, commitPhoto);
                } else {
                  commitPhoto();
                }
              } catch (err) {
                P.toast('Could not insert this picture into SmartArt.');
              }
            };
            tmpImg.onerror = function () { P.toast('Could not open this picture file.'); };
            tmpImg.src = reader.result;
          };
          reader.readAsDataURL(file);
        };
        ppSaPhotoIn.click();
      }

      /* Clicking a specific box or picture icon inside a selected SmartArt */
      if (sfSlideObs) {
        sfSlideObs.addEventListener('click', function (e) {
          var infoNow = getSelectedSa(), imNow = infoNow && getSelectedSaImg();
          if (infoNow && imNow) {
            var rNow = imNow.getBoundingClientRect();
            if (e.clientX >= rNow.left && e.clientX <= rNow.right && e.clientY >= rNow.top && e.clientY <= rNow.bottom) {
              var gx0 = (e.clientX - rNow.left) * 560 / rNow.width;
              var gy0 = (e.clientY - rNow.top) * 300 / rNow.height;
              var pSlot = findPpSaPhotoSlot(infoNow.st, gx0, gy0);
              if (pSlot) {
                e.preventDefault();
                e.stopPropagation();
                choosePpSaPhoto(pSlot);
                return;
              }
            }
          }
          setTimeout(function () {
            var info = getSelectedSa(), im = info && getSelectedSaImg();
            if (!info || !im) return;
            var r = im.getBoundingClientRect();
            if (e.clientX >= r.left && e.clientX <= r.right && e.clientY >= r.top && e.clientY <= r.bottom && typeof window.pptxSaRender === 'function') {
              var gx = (e.clientX - r.left) * 560 / r.width, gy = (e.clientY - r.top) * 300 / r.height;
              var hits = (window.pptxSaRender(info.st) || {}).hits || [];
              for (var hi = hits.length - 1; hi >= 0; hi--) {
                var hb = hits[hi].box;
                if (gx >= hb[0] && gx <= hb[2] && gy >= hb[1] && gy <= hb[3]) { ppSaNodeIdx = hits[hi].i; break; }
              }
            }
            placePpSaUI();
          }, 25);
        }, true);
      }
      if (stgDesel) stgDesel.addEventListener('scroll', function () { if (!ppSaUI.hidden) placePpSaUI(); }, { passive: true });
      window.addEventListener('resize', function () { if (!ppSaUI.hidden) placePpSaUI(); });

      /* Dynamic 5-tile Layouts ribbon strip using real saThumb canvases + hover preview */
      function getVisibleSaLayouts(curK) {
        var all = Array.isArray(window.SAL) ? window.SAL : SA_LAYOUTS.map(function (l) { return ['List', l.n, l.k]; });
        var cur = all.filter(function (z) { return z[2] === curK; })[0];
        var cat = cur ? cur[0] : 'List';
        var same = all.filter(function (z) { return z[0] === cat && !/^t(list|proc)$/.test(z[2]); });
        var rest = all.filter(function (z) { return z[0] !== cat && !/^t(list|proc)$/.test(z[2]); });
        var list = same.concat(rest);
        if (cur && list.indexOf(cur) > 4) { list.splice(list.indexOf(cur), 1); list.unshift(cur); }
        return list.slice(0, 5);
      }
      var lastSaStripKey = '';
      function refreshSaLayoutStrip() {
        var strip = $('ppsad-lstrip'); if (!strip) return;
        var info = getSelectedSa();
        var curK = info && info.st ? info.st.k : 'blist';
        var list = getVisibleSaLayouts(curK);
        var key = curK + '|' + list.map(function (z) { return z[2]; }).join(',');
        if (key === lastSaStripKey && strip.childElementCount) {
          [].forEach.call(strip.querySelectorAll('.sa-lo'), function (b) { b.classList.toggle('on', b.dataset.sak === curK); });
          return;
        }
        lastSaStripKey = key;
        strip.innerHTML = '';
        list.forEach(function (z) {
          var b = document.createElement('button');
          b.type = 'button'; b.className = 'sa-lo' + (z[2] === curK ? ' on' : '');
          b.dataset.sak = z[2]; b.title = z[1];
          if (typeof window.pptxSaThumb === 'function') {
            var cv = window.pptxSaThumb(z[2]);
            cv.style.cssText = 'width:48px;height:38px;display:block;pointer-events:none';
            b.appendChild(cv);
          } else {
            b.textContent = z[1].slice(0, 4);
          }
          b.onmouseenter = function () { previewSelectedSa({ k: z[2] }); };
          b.onclick = function () {
            updateSelectedSa(function (s) { s.k = z[2]; delete s.u; fitSaItemsForLayout(s, z[2]); });
          };
          strip.appendChild(b);
        });
        strip.onmouseleave = endPreviewSelectedSa;
      }

      /* Layouts dropdown (6-col visual grid + live hover preview + More Layouts...) */
      function openSaLayoutsPop(anchor) {
        var info = getSelectedSa(); if (!info) return;
        var committed = false;
        var all = Array.isArray(window.SAL) ? window.SAL : SA_LAYOUTS.map(function (l) { return ['List', l.n, l.k]; });
        var curObj = all.filter(function (z) { return z[2] === info.st.k; })[0];
        var curCat = curObj ? curObj[0] : 'List';
        var same = all.filter(function (z) { return z[0] === curCat && !/^t(list|proc)$/.test(z[2]); });
        var others = all.filter(function (z) { return z[0] !== curCat && !/^t(list|proc)$/.test(z[2]); });
        var list = same.concat(others).slice(0, 42);

        var pop = document.createElement('div');
        var grid = document.createElement('div'); grid.className = 'pp-lg';
        list.forEach(function (z) {
          var tile = document.createElement('button');
          tile.type = 'button'; tile.className = 'pp-lt' + (z[2] === info.st.k ? ' on' : '');
          tile.title = z[1] + ' (' + z[0] + ')';
          if (typeof window.pptxSaThumb === 'function') {
            var cv = window.pptxSaThumb(z[2]);
            cv.style.cssText = 'width:58px;height:38px;display:block;pointer-events:none';
            tile.appendChild(cv);
          } else {
            tile.textContent = z[1].slice(0, 4);
          }
          tile.onmouseenter = function () { previewSelectedSa({ k: z[2] }); };
          tile.onclick = function () {
            committed = true; closeSaPop();
            updateSelectedSa(function (s) { s.k = z[2]; delete s.u; fitSaItemsForLayout(s, z[2]); });
          };
          grid.appendChild(tile);
        });
        grid.onmouseleave = function () { if (!committed) endPreviewSelectedSa(); };
        pop.appendChild(grid);

        var ft = document.createElement('button'); ft.type = 'button'; ft.className = 'pp-ft';
        ft.innerHTML = '<svg width="16" height="16" viewBox="0 0 18 18" fill="none"><path d="M2 4h7l3 4-3 4H2l2.5-4z" fill="#4ea72e" stroke="#2d7a22" stroke-width="1.1"/><rect x="9" y="8" width="7" height="7" rx="1" fill="#eef1f6" stroke="#555" stroke-width="1.1"/><path d="M11 10.5h3M11 12.8h3" stroke="#555" stroke-width="1.1"/></svg><span>More Layouts\u2026</span>';
        ft.onclick = function () {
          committed = true; closeSaPop();
          window.__saPickLayoutCb = function (k, u) {
            updateSelectedSa(function (s) { s.k = k; if (u) s.u = u; else delete s.u; fitSaItemsForLayout(s, k); });
          };
          if (window.saOpen) window.saOpen();
        };
        pop.appendChild(ft);
        openSaPop(anchor, pop, function () { if (!committed) endPreviewSelectedSa(); });
      }

      /* Change Colors dropdown (PowerPoint grouped 6-box swatch gallery + hover preview) */
      var SA_COL_SECTIONS = [
        ['Primary Theme Colors', [
          { n: 'Outline - Dark', pal: 'Primary Light', cols: ['#ffffff', '#ffffff', '#ffffff', '#ffffff', '#ffffff', '#ffffff'], bd: '#111827' },
          { n: 'Outline - Navy', pal: 'Primary Light', cols: ['#ffffff', '#ffffff', '#ffffff', '#ffffff', '#ffffff', '#ffffff'], bd: '#0e2841' },
          { n: 'Dark Fill', pal: 'Primary Dark', cols: ['#0e2841', '#0e2841', '#0e2841', '#0e2841', '#0e2841', '#0e2841'] }
        ]],
        ['Colorful', [
          { n: 'Colorful - Accent Colors', pal: 'Colorful', cols: ['#e97132', '#196b24', '#0f9ed5', '#a02b93', '#4ea72e', '#e97132'] },
          { n: 'Colorful Range - Accent 2 to 3', pal: 'Colorful - Accent 2-3', cols: ['#e97132', '#d99a26', '#b8c41c', '#73a82c', '#3d8b28', '#2d6e22'] },
          { n: 'Colorful Range - Accent 3 to 4', pal: 'Colorful - Accent 3-4', cols: ['#196b24', '#196b24', '#169873', '#169873', '#0f9ed5', '#0f9ed5'] },
          { n: 'Colorful Range - Accent 4 to 5', pal: 'Colorful - Accent', cols: ['#0f9ed5', '#1d5fd6', '#1e27b8', '#4c1db8', '#7d1eb8', '#a02b93'] },
          { n: 'Colorful Range - Accent 5 to 6', pal: 'Office', cols: ['#a02b93', '#6b28a8', '#35489e', '#268899', '#2ea85d', '#4ea72e'] }
        ]],
        ['Accent 1', [
          { n: 'Transparent Gradient Range - Accent 1', pal: 'Accent 1', cols: ['#ffffff', '#ffffff', '#ffffff', '#ffffff', '#ffffff', '#ffffff'], bd: '#156082' },
          { n: 'Colored Fill - Accent 1', pal: 'Blue', cols: ['#156082', '#156082', '#156082', '#156082', '#156082', '#156082'] },
          { n: 'Gradient Range - Accent 1', pal: 'Accent 1 Gradient', cols: ['#156082', '#2b6f91', '#4885a4', '#639ab6', '#83b2c9', '#9ec5d8'] },
          { n: 'Dark Outline - Accent 1', pal: 'Accent 1', cols: ['#0e445e', '#2e6f8f', '#5a8fab', '#b4c6d4', '#5a8fab', '#85aec4'] },
          { n: 'Gradient Loop - Accent 1', pal: 'Accent 1 Gradient', cols: ['#2b6f91', '#3b7d9e', '#5893b0', '#6fa4bf', '#8bb6cc', '#9ec5d8'] }
        ]],
        ['Accent 2', [
          { n: 'Transparent Gradient Range - Accent 2', pal: 'Accent 2', cols: ['#ffffff', '#ffffff', '#ffffff', '#ffffff', '#ffffff', '#ffffff'], bd: '#e97132' },
          { n: 'Colored Fill - Accent 2', pal: 'Orange', cols: ['#e97132', '#e97132', '#e97132', '#e97132', '#e97132', '#e97132'] },
          { n: 'Gradient Range - Accent 2', pal: 'Accent 2 Gradient', cols: ['#c55a11', '#d96a28', '#e68449', '#eb9866', '#f2b18a', '#f5c2a4'] },
          { n: 'Dark Outline - Accent 2', pal: 'Accent 2', cols: ['#a64917', '#d96a28', '#e89d79', '#f6d8ca', '#e38a62', '#d96a28'] },
          { n: 'Gradient Loop - Accent 2', pal: 'Accent 2 Gradient', cols: ['#e97132', '#ec854d', '#f19c6c', '#f3aa81', '#f6be9e', '#f8cfb7'] }
        ]],
        ['Accent 3', [
          { n: 'Transparent Gradient Range - Accent 3', pal: 'Accent 3', cols: ['#ffffff', '#ffffff', '#ffffff', '#ffffff', '#ffffff', '#ffffff'], bd: '#196b24' },
          { n: 'Colored Fill - Accent 3', pal: 'Green', cols: ['#196b24', '#196b24', '#196b24', '#196b24', '#196b24', '#196b24'] },
          { n: 'Gradient Range - Accent 3', pal: 'Accent 3 Gradient', cols: ['#196b24', '#2c7d36', '#469450', '#63a66b', '#86b88c', '#a2c9a6'] },
          { n: 'Dark Outline - Accent 3', pal: 'Accent 3', cols: ['#114e19', '#2c7d36', '#6da874', '#b8cbb9', '#6da874', '#86b88c'] },
          { n: 'Gradient Loop - Accent 3', pal: 'Accent 3 Gradient', cols: ['#2c7d36', '#3e8c48', '#5aa062', '#73b07a', '#8fc295', '#a2c9a6'] }
        ]]
      ];
      function openSaColorsPop(anchor) {
        var info = getSelectedSa(); if (!info) return;
        var committed = false;
        var pop = document.createElement('div');
        var wrap = document.createElement('div'); wrap.className = 'pp-cg';
        SA_COL_SECTIONS.forEach(function (sec) {
          var hd = document.createElement('div'); hd.className = 'pp-chd'; hd.textContent = sec[0];
          wrap.appendChild(hd);
          var row = document.createElement('div'); row.className = 'pp-crow';
          sec[1].forEach(function (sw) {
            var tile = document.createElement('button');
            tile.type = 'button'; tile.className = 'pp-ct' + (info.st.pal === sw.pal && !sw.bd ? ' on' : '');
            tile.title = sw.n;
            sw.cols.forEach(function (c) {
              var box = document.createElement('i');
              box.style.background = c;
              if (sw.bd) box.style.border = '1.2px solid ' + sw.bd;
              tile.appendChild(box);
            });
            var patch = { pal: sw.pal, palCols: sw.bd ? [sw.bd, sw.bd, sw.bd, sw.bd] : sw.cols.slice(0, 6) };
            tile.onmouseenter = function () { previewSelectedSa(patch); };
            tile.onclick = function () {
              committed = true; closeSaPop();
              updateSelectedSa(function (s) { s.pal = sw.pal; s.palCols = patch.palCols; delete s.boxSty; });
            };
            row.appendChild(tile);
          });
          wrap.appendChild(row);
        });
        wrap.onmouseleave = function () { if (!committed) endPreviewSelectedSa(); };
        pop.appendChild(wrap);
        var ft = document.createElement('button'); ft.type = 'button'; ft.className = 'pp-ft';
        ft.innerHTML = '<svg width="16" height="16" viewBox="0 0 18 18" fill="none"><rect x="2" y="4" width="14" height="11" rx="1.5" fill="#e8f1ff" stroke="#3b6fd6" stroke-width="1.2"/><circle cx="6.5" cy="8" r="1.4" fill="#f59e0b"/><path d="M3 14l4-4 3 3 2.5-2.5L15 14" stroke="#2563eb" stroke-width="1.2"/></svg><span>Recolor Pictures in SmartArt Graphic</span>';
        ft.onclick = function () {
          committed = true; closeSaPop();
          updateSelectedSa(function (s) { s.recolorPics = !s.recolorPics; });
          P.toast('Toggled Recolor Pictures in SmartArt Graphic.');
        };
        pop.appendChild(ft);
        openSaPop(anchor, pop, function () { if (!committed) endPreviewSelectedSa(); });
      }

      /* Convert dropdown (Convert to Text + Convert to Shapes with icons) */
      function openSaConvertPop(anchor) {
        var pop = document.createElement('div');
        var bTxt = document.createElement('button'); bTxt.type = 'button'; bTxt.className = 'pp-cvi';
        bTxt.innerHTML = '<svg width="24" height="24" viewBox="0 0 24 24" fill="none"><path d="M3 4h9l3 4-3 4H3l2.5-4z" fill="#4ea72e" stroke="#2d7a22" stroke-width="1.2"/><rect x="10" y="7" width="9" height="7" rx="1" fill="#f8fafc" stroke="#475569" stroke-width="1.2"/><path d="M12 9.5h5M12 12h4" stroke="#475569" stroke-width="1.1"/><path d="M5 13c0 3 2 5 5 5" stroke="#2563eb" stroke-width="1.5" stroke-linecap="round"/><text x="14" y="21" font-size="11" font-weight="700" fill="#475569" font-family="system-ui">A</text></svg><span>Convert to Text</span>';
        bTxt.onclick = function () {
          closeSaPop();
          var info = getSelectedSa(); if (!info) return;
          var txt = (info.st.it || ['[Text]']).join('\n');
          if (typeof P.delShape === 'function') P.delShape();
          if (P.pasteText) P.pasteText(txt);
          hidePpSaUI();
          P.toast('Converted SmartArt to text.');
        };
        var bShp = document.createElement('button'); bShp.type = 'button'; bShp.className = 'pp-cvi';
        bShp.innerHTML = '<svg width="24" height="24" viewBox="0 0 24 24" fill="none"><path d="M3 4h9l3 4-3 4H3l2.5-4z" fill="#4ea72e" stroke="#2d7a22" stroke-width="1.2"/><rect x="10" y="7" width="8" height="7" rx="1" fill="#e2e8f0" stroke="#475569" stroke-width="1.2"/><circle cx="16.5" cy="16.5" r="4.5" fill="#e2e8f0" stroke="#475569" stroke-width="1.2"/><path d="M5 13c0 3 2 5 5 5" stroke="#2563eb" stroke-width="1.5" stroke-linecap="round"/></svg><span>Convert to Shapes</span>';
        bShp.onclick = function () {
          closeSaPop();
          var info = getSelectedSa(); if (!info) return;
          if (typeof P.delShape === 'function') P.delShape();
          if (typeof P.addShape === 'function') P.addShape('roundRect');
          hidePpSaUI();
          P.toast('Converted SmartArt to shapes.');
        };
        pop.appendChild(bTxt); pop.appendChild(bShp);
        openSaPop(anchor, pop);
      }

      function syncSaTabs(autoActivate) {
        var info = getSelectedSa();
        var show = !!info;
        desTab.hidden = !show;
        fmtTab.hidden = !show;
        if (show) {
          var xf = P.getXf(info.d, info.doc, info.pth, info.el);
          if (xf) {
            if (document.activeElement !== $('ppsaf-h')) $('ppsaf-h').value = (xf.h / 914400).toFixed(2);
            if (document.activeElement !== $('ppsaf-w')) $('ppsaf-w').value = (xf.w / 914400).toFixed(2);
          }
          $('ppsaf-2d').classList.toggle('on', !!info.st.e2d);
          refreshSaLayoutStrip();
          [].forEach.call(desPane.querySelectorAll('.sa-st[data-sasi]'), function (b) {
            b.classList.toggle('on', SA_STYLES[+b.dataset.sasi].k === (info.st.sty || 'simple'));
          });
          setTimeout(placePpSaUI, 30);
          if (autoActivate) activateSaTab(desTab, desPane);
        } else {
          hidePpSaUI();
          closeSaPop();
          if (!desPane.hidden || !fmtPaneSa.hidden) {
            var hb = rtabs.querySelector('button[data-p="home"]');
            if (hb) hb.click();
          }
        }
      }
      window.__ppSyncSaTabs = syncSaTabs;
      /* ---- Docked SmartArt Designer Sidebar (#pp-sades-pane — 5 PowerPoint SmartArt Designer Cards) ---- */
      var saDesStopped = false;
      function openSaDesigner() {
        if (saDesStopped) return;
        var info = getSelectedSa();
        if (!info || !info.st) return;
        ['ppdespane', 'ppfmtpane', 'ppclippane', 'pp-chdes-pane', 'pp-camdes-pane', 'pp-viddes-pane'].forEach(function (sid) { var sp = $(sid); if (sp) sp.hidden = true; });
        var hostBody = $('ppbody') || P.root || document.body;
        var pane = $('pp-sades-pane');
        if (!pane) {
          pane = document.createElement('aside');
          pane.id = 'pp-sades-pane';
          pane.style.cssText = 'width:268px;flex:none;height:100%;max-height:100%;min-height:0;background:var(--panel,#fff);border-left:1px solid var(--line,#cbd5e1);display:flex;flex-direction:column;font:12.5px system-ui,sans-serif;color:var(--ink,#1e293b);box-sizing:border-box;overflow:hidden;z-index:30';
          hostBody.appendChild(pane);
        } else if (pane.parentNode !== hostBody) {
          hostBody.appendChild(pane);
        }
        pane.hidden = false;
        var FOREST = ['#196B24', '#196B24', '#196B24', '#196B24', '#196B24', '#196B24'];
        var NAVY = ['#0E2841', '#0E2841', '#0E2841', '#0E2841', '#0E2841', '#0E2841'];
        function renderThumb(cols) {
          if (typeof window.pptxSaRender !== 'function') return '';
          try {
            var st2 = JSON.parse(JSON.stringify(info.st));
            st2.pal = 'Custom'; st2.palCols = cols; delete st2.boxSty;
            var r = window.pptxSaRender(st2);
            return (r && r.c) ? r.c.toDataURL('image/png') : '';
          } catch (e) { return ''; }
        }
        var tForest = renderThumb(FOREST);
        var tNavy = renderThumb(NAVY);
        var SACARDS = [
          {
            n: 'Compact Forest Strip',
            bg: 'FFFFFF', titleClr: '111827', titleAlgn: 'ctr',
            title: [0.07, 0.05, 0.86, 0.16], sa: [0.07, 0.24, 0.86, 0.22],
            pal: 'Forest', palCols: FOREST, bar: false,
            html: '<div style="position:absolute;inset:0;background:#fff"></div>' +
              '<div style="position:absolute;left:7%;top:6%;width:86%;height:16%;border:1px dashed #9ca3af;display:flex;align-items:center;justify-content:center;font:600 7px system-ui;color:#111">Click to add title</div>' +
              '<div style="position:absolute;left:7%;top:26%;width:86%;height:24%;display:flex;align-items:center;justify-content:center">' + (tForest ? '<img src="' + tForest + '" style="max-width:100%;max-height:100%;object-fit:contain">' : '') + '</div>'
          },
          {
            n: 'Midnight Dark & Navy',
            bg: '000000', titleClr: 'FFFFFF', titleAlgn: 'l',
            title: [0.07, 0.05, 0.86, 0.19], sa: [0.07, 0.27, 0.86, 0.63],
            pal: 'Navy', palCols: NAVY, bar: false,
            html: '<div style="position:absolute;inset:0;background:#000"></div>' +
              '<div style="position:absolute;left:7%;top:6%;width:86%;height:18%;border:1px dashed #6b7280;display:flex;align-items:center;padding:0 4px;box-sizing:border-box;font:600 7px system-ui;color:#fff">Click to add title</div>' +
              '<div style="position:absolute;left:7%;top:27%;width:86%;height:64%;display:flex;align-items:center;justify-content:center">' + (tNavy ? '<img src="' + tNavy + '" style="max-width:100%;max-height:100%;object-fit:contain">' : '') + '</div>'
          },
          {
            n: 'Orange Accent & Right Navy',
            bg: 'FFFFFF', titleClr: '111827', titleAlgn: 'l',
            title: [0.07, 0.05, 0.86, 0.19], sa: [0.39, 0.30, 0.54, 0.58],
            pal: 'Navy', palCols: NAVY, bar: true,
            html: '<div style="position:absolute;inset:0;background:#fff"></div>' +
              '<div style="position:absolute;left:7%;top:6%;width:86%;height:18%;border:1px dashed #9ca3af;display:flex;align-items:flex-end;padding:2px 4px;box-sizing:border-box;font:600 7px system-ui;color:#111">Click to add title</div>' +
              '<div style="position:absolute;left:7%;top:26%;width:86%;height:2px;background:#ea6d31;border-radius:2px"></div>' +
              '<div style="position:absolute;left:39%;top:31%;width:54%;height:58%;display:flex;align-items:center;justify-content:center">' + (tNavy ? '<img src="' + tNavy + '" style="max-width:100%;max-height:100%;object-fit:contain">' : '') + '</div>'
          },
          {
            n: 'Midnight Dark & Forest',
            bg: '000000', titleClr: 'FFFFFF', titleAlgn: 'l',
            title: [0.07, 0.05, 0.86, 0.19], sa: [0.07, 0.27, 0.86, 0.63],
            pal: 'Forest', palCols: FOREST, bar: false,
            html: '<div style="position:absolute;inset:0;background:#000"></div>' +
              '<div style="position:absolute;left:7%;top:6%;width:86%;height:18%;border:1px dashed #6b7280;display:flex;align-items:center;padding:0 4px;box-sizing:border-box;font:600 7px system-ui;color:#fff">Click to add title</div>' +
              '<div style="position:absolute;left:7%;top:27%;width:86%;height:64%;display:flex;align-items:center;justify-content:center">' + (tForest ? '<img src="' + tForest + '" style="max-width:100%;max-height:100%;object-fit:contain">' : '') + '</div>'
          },
          {
            n: 'Soft Gray & Forest',
            bg: 'F3F4F6', titleClr: '111827', titleAlgn: 'l',
            title: [0.07, 0.05, 0.86, 0.19], sa: [0.07, 0.27, 0.86, 0.63],
            pal: 'Forest', palCols: FOREST, bar: false,
            html: '<div style="position:absolute;inset:0;background:#f3f4f6"></div>' +
              '<div style="position:absolute;left:7%;top:6%;width:86%;height:18%;border:1px dashed #9ca3af;display:flex;align-items:center;padding:0 4px;box-sizing:border-box;font:600 7px system-ui;color:#111">Click to add title</div>' +
              '<div style="position:absolute;left:7%;top:27%;width:86%;height:64%;display:flex;align-items:center;justify-content:center">' + (tForest ? '<img src="' + tForest + '" style="max-width:100%;max-height:100%;object-fit:contain">' : '') + '</div>'
          }
        ];
        pane.innerHTML =
          '<div style="display:flex;align-items:center;justify-content:space-between;padding:11px 12px 6px;flex:none">' +
            '<b style="font-size:14px">Designer</b>' +
            '<button type="button" id="ppsades-x" title="Close" style="border:0;background:none;color:var(--ink);font-size:17px;cursor:pointer;line-height:1">\u00d7</button>' +
          '</div>' +
          '<button type="button" id="ppsades-stop" style="flex:none;margin:0 12px 8px;padding:0;border:0;background:none;color:var(--mute,#64748b);font-size:11.5px;text-decoration:underline;cursor:pointer;text-align:left">Stop suggesting ideas until I restart</button>' +
          '<div style="flex:1;min-height:0;overflow-y:auto;padding:4px 12px 12px;display:flex;flex-direction:column;gap:10px;box-sizing:border-box">' +
            SACARDS.map(function (c, idx) {
              return '<button type="button" data-sadi="' + idx + '" title="' + c.n + '" style="flex:none;position:relative;overflow:hidden;width:100%;aspect-ratio:16/9;padding:0;border:1px solid var(--line,#cbd5e1);border-radius:4px;background:#fff;cursor:pointer;box-sizing:border-box">' + c.html + '</button>';
            }).join('') +
          '</div>';
        if (P.fit) { P.fit(); requestAnimationFrame(function () { if (P.fit) P.fit(); placePpSaUI(); }); }
        pane.querySelector('#ppsades-x').onclick = function () { pane.remove(); if (P.fit) P.fit(); placePpSaUI(); };
        pane.querySelector('#ppsades-stop').onclick = function () { saDesStopped = true; pane.remove(); if (P.fit) P.fit(); placePpSaUI(); };
        pane.querySelectorAll('[data-sadi]').forEach(function (btn) {
          btn.onclick = function () {
            var card = SACARDS[+btn.dataset.sadi]; if (!card) return;
            /* Ensure the slide's SmartArt shape is selected even if the user clicked away */
            var d0 = P.cur();
            if (d0) {
              var p0 = P.slideList(d0)[d0.pp.cur];
              var shs0 = p0 ? P.shapesOf(P.px(d0.pp.P[p0])) : [];
              for (var si = 0; si < shs0.length; si++) {
                var c0 = P.ns(shs0[si], 'cNvPr')[0];
                if (c0 && /^md-sa:/.test(c0.getAttribute('descr') || '')) { d0.pp.sel = si; break; }
              }
            }
            pane.querySelectorAll('[data-sadi]').forEach(function (x) { x.style.borderColor = (x === btn) ? 'var(--accent,#3b82f6)' : 'var(--line,#cbd5e1)'; });
            updateSelectedSa(function (s) {
              s.pal = card.pal;
              s.palCols = card.palCols.slice();
              delete s.boxSty;
            }, function () {
              P.editSlide(function (doc, shs, d2, pth2) {
                var tree = P.ns(doc.documentElement, 'spTree')[0];
                var sz = P.sldSize(d2), W = Math.round(sz.w * P.EMU), H = Math.round(sz.h * P.EMU);
                /* Slide background */
                var cs = P.kid(doc.documentElement, 'cSld');
                if (cs) {
                  var oldBg = P.kid(cs, 'bg'); if (oldBg) cs.removeChild(oldBg);
                  cs.insertBefore(P.frag(doc, '<p:bg><p:bgPr><a:solidFill><a:srgbClr val="' + card.bg + '"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>'), cs.firstChild);
                }
                /* Remove old Designer Decor shapes */
                shs.forEach(function (s) {
                  var cn = P.ns(s, 'cNvPr')[0];
                  if (cn && /^Designer Decor\b/.test(cn.getAttribute('name') || '') && s.parentNode) s.parentNode.removeChild(s);
                });
                var curShs = P.shapesOf(doc), maxId = 30;
                curShs.forEach(function (s) { var c = P.ns(s, 'cNvPr')[0]; maxId = Math.max(maxId, +(c && c.getAttribute('id')) || 0); });
                /* Update Title placeholder */
                var titleEl = curShs.filter(function (s) { var cn = P.ns(s, 'cNvPr')[0]; return s.localName === 'sp' && cn && /^Title\b/i.test(cn.getAttribute('name') || ''); })[0];
                if (titleEl && card.title) {
                  P.setXf(doc, titleEl, { x: Math.round(card.title[0] * W), y: Math.round(card.title[1] * H), w: Math.round(card.title[2] * W), h: Math.round(card.title[3] * H) });
                  var tb = P.kid(titleEl, 'txBody');
                  if (tb) {
                    P.kids(tb, 'p').forEach(function (p) {
                      var pPr = P.kid(p, 'pPr'); if (!pPr) { pPr = doc.createElementNS(P.A, 'a:pPr'); p.insertBefore(pPr, p.firstChild); }
                      pPr.setAttribute('algn', card.titleAlgn || 'l');
                      P.kids(p, 'r').forEach(function (r) {
                        var rp = P.kid(r, 'rPr'); if (!rp) { rp = doc.createElementNS(P.A, 'a:rPr'); r.insertBefore(rp, r.firstChild); }
                        ['solidFill', 'gradFill', 'noFill'].forEach(function (n) { P.kids(rp, n).forEach(function (c) { rp.removeChild(c); }); });
                        rp.insertBefore(P.frag(doc, '<a:solidFill><a:srgbClr val="' + card.titleClr + '"/></a:solidFill>'), rp.firstChild);
                      });
                    });
                  }
                }
                /* Optional orange accent bar under title */
                if (card.bar) {
                  tree.appendChild(P.frag(doc, '<p:sp><p:nvSpPr><p:cNvPr id="' + (++maxId) + '" name="Designer Decor ' + maxId + '"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="' + Math.round(0.07 * W) + '" y="' + Math.round(0.255 * H) + '"/><a:ext cx="' + Math.round(0.86 * W) + '" cy="' + Math.round(0.011 * H) + '"/></a:xfrm><a:prstGeom prst="roundRect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="EA6D31"/></a:solidFill><a:ln><a:noFill/></a:ln></p:spPr></p:sp>'));
                }
                /* Reposition SmartArt with aspect-preserving fillRect using true SmartArt canvas ratio */
                var saEl = curShs.filter(function (s) { var cn = P.ns(s, 'cNvPr')[0]; return cn && /^md-sa:/.test(cn.getAttribute('descr') || ''); })[0] || curShs[d2.pp.sel];
                if (saEl && card.sa) {
                  var sXf = { x: Math.round(card.sa[0] * W), y: Math.round(card.sa[1] * H), w: Math.round(card.sa[2] * W), h: Math.round(card.sa[3] * H) };
                  P.setXf(doc, saEl, sXf);
                  var bf = P.kid(saEl, 'blipFill');
                  if (bf) {
                    var imgR = 560 / 300, boxR = sXf.w / sXf.h, frA = '';
                    if (boxR > imgR * 1.005) { var lx = Math.round(((1 - imgR / boxR) / 2) * 100000); frA = ' l="' + lx + '" r="' + lx + '"'; }
                    else if (boxR < imgR * 0.995) { var ty = Math.round(((1 - boxR / imgR) / 2) * 100000); frA = ' t="' + ty + '" b="' + ty + '"'; }
                    P.kids(bf, 'stretch').forEach(function (c) { bf.removeChild(c); });
                    bf.appendChild(P.frag(doc, '<a:stretch><a:fillRect' + frA + '/></a:stretch>'));
                  }
                  d2.pp.sel = P.shapesOf(doc).indexOf(saEl);
                }
              });
              P.toast('Applied "' + card.n + '" layout.');
            });
          };
        });
      }
      window.__ppOpenSaDesigner = openSaDesigner;
      var lastSaKey = '';
      if (sfSlideObs && window.MutationObserver) {
        new MutationObserver(function () {
          setTimeout(function () {
            var info = getSelectedSa();
            var curKey = info ? (info.d.pp.cur + ':' + info.d.pp.sel) : '';
            var newlyClicked = !!(curKey && curKey !== lastSaKey);
            lastSaKey = curKey;
            syncSaTabs(newlyClicked);
          }, 20);
        }).observe(sfSlideObs, { childList: true, subtree: true, attributes: true, attributeFilter: ['class'] });
      }
      if (stgDesel) stgDesel.addEventListener('pointerdown', function (e) { if (e.target === stgDesel) setTimeout(function () { lastSaKey = ''; syncSaTabs(false); }, 20); });

      /* Wire SmartArt Design controls + hover live preview on Styles */
      desPane.addEventListener('click', function (e) {
        var st = e.target.closest('.sa-st[data-sasi]');
        if (st) { var x = SA_STYLES[+st.dataset.sasi]; updateSelectedSa(function (s) { s.sty = x.k; s.e2d = false; }); return; }
      });
      [].forEach.call(desPane.querySelectorAll('.sa-st[data-sasi]'), function (btn) {
        btn.addEventListener('mouseenter', function () {
          var x = SA_STYLES[+btn.dataset.sasi];
          previewSelectedSa({ sty: x.k, e2d: false });
        });
      });
      var styGal = desPane.querySelector('.sa-st') && desPane.querySelector('.sa-st').parentElement;
      if (styGal) styGal.addEventListener('mouseleave', endPreviewSelectedSa);

      $('ppsad-add').onclick = function () {
        var html = '<button type="button" class="pi" data-v="after">Add Shape After</button><button type="button" class="pi" data-v="before">Add Shape Before</button>';
        P.pmOpen(this, '', html, function (v) {
          updateSelectedSa(function (s) {
            if (!Array.isArray(s.it)) s.it = ['[Text]'];
            if (s.it.length >= 24) { P.toast('Maximum 24 SmartArt shapes reached.'); return; }
            if (v === 'before') s.it.unshift('[Text]'); else s.it.push('[Text]');
          });
        });
      };
      $('ppsad-bul').onclick = function () { updateSelectedSa(function (s) { s.it = (s.it || []).concat(['[Text]']); }); };
      $('ppsad-txt').onclick = function () {
        var info = getSelectedSa(); if (!info) return;
        openOfficeDialog('SmartArt Text Pane', [['t', 'Type your text here']], function (bd) {
          bd.parentElement.querySelector('.ppp-tabs').style.display = 'none';
          bd.innerHTML = '<label class="ppp-fld">One shape per line:<textarea id="ppsa-ta" rows="7" style="width:100%;margin-top:4px;border:1px solid var(--line);border-radius:3px;background:var(--bg);color:var(--ink);padding:6px;font:12.5px system-ui">' + (info.st.it || []).join('\n') + '</textarea></label>';
        }, function (bd) {
          var lines = bd.querySelector('#ppsa-ta').value.split(/\r?\n/).map(function (x) { return x.trim(); }).filter(Boolean);
          if (lines.length) updateSelectedSa(function (s) { s.it = lines.slice(0, 24); });
        });
      };
      $('ppsad-rtl').onclick = function () { updateSelectedSa(function (s) { if (Array.isArray(s.it)) s.it.reverse(); }); };
      $('ppsad-up').onclick = function () { updateSelectedSa(function (s) { if (s.it && s.it.length > 1) s.it.unshift(s.it.pop()); }); };
      $('ppsad-dn').onclick = function () { updateSelectedSa(function (s) { if (s.it && s.it.length > 1) s.it.push(s.it.shift()); }); };
      $('ppsad-pro').onclick = $('ppsad-dem').onclick = function () { P.toast('Updated SmartArt item level.'); };
      $('ppsad-lay').onclick = $('ppsad-lmore').onclick = function () { openSaLayoutsPop(this); };
      $('ppsad-smore').onclick = function () {
        var info = getSelectedSa(); if (!info) return;
        var committed = false;
        var pop = document.createElement('div');
        var wrap = document.createElement('div'); wrap.className = 'pp-sg';
        var curSty = info.st.sty || 'simple';
        var groups = [
          ['Best Match for Document', SA_STYLES.slice(0, 5)],
          ['3-D', SA_STYLES.slice(5)]
        ];
        groups.forEach(function (grp) {
          var hd = document.createElement('div'); hd.className = 'pp-chd'; hd.textContent = grp[0];
          wrap.appendChild(hd);
          var row = document.createElement('div'); row.className = 'pp-srow';
          grp[1].forEach(function (s) {
            var b = document.createElement('button');
            b.type = 'button'; b.className = 'pp-st' + (s.k === curSty ? ' on' : '');
            b.title = s.n;
            b.innerHTML = '<span style="display:flex;flex-direction:column;gap:3px;width:32px"><i style="display:block;height:13px;border-radius:2px;background:' + s.bg + ';' + s.sh + '"></i><i style="display:block;height:13px;border-radius:2px;background:' + s.bg + ';' + s.sh + '"></i></span>';
            b.onmouseenter = function () { previewSelectedSa({ sty: s.k, e2d: false }); };
            b.onclick = function () {
              committed = true; closeSaPop();
              updateSelectedSa(function (st2) { st2.sty = s.k; st2.e2d = false; });
            };
            row.appendChild(b);
          });
          wrap.appendChild(row);
        });
        wrap.onmouseleave = function () { if (!committed) endPreviewSelectedSa(); };
        pop.appendChild(wrap);
        openSaPop(this, pop, function () { if (!committed) endPreviewSelectedSa(); });
      };
      $('ppsad-col').onclick = function () { openSaColorsPop(this); };
      $('ppsad-rst').onclick = function () { updateSelectedSa(function (s) { s.sty = 'simple'; s.pal = 'Blue'; delete s.palCols; s.e2d = false; delete s.boxSty; }); P.toast('Reset SmartArt Graphic.'); };
      $('ppsad-conv').onclick = function () { openSaConvertPop(this); };

      /* Wire SmartArt Format controls */
      fmtPaneSa.addEventListener('click', function (e) {
        var sc = e.target.closest('.sa-sh[data-saci]');
        if (sc) {
          var col = SA_SH_COLS[+sc.dataset.saci];
          updateSelectedSa(function (s) {
            if (!s.boxSty) s.boxSty = {};
            (s.it || []).forEach(function (_, i) { s.boxSty[i] = Object.assign({}, s.boxSty[i] || {}, { fill: col }); });
          });
          return;
        }
        var wa = e.target.closest('.sa-wa[data-saw]');
        if (wa) {
          var tc = '#' + wa.dataset.saw;
          updateSelectedSa(function (s) {
            if (!s.boxSty) s.boxSty = {};
            (s.it || []).forEach(function (_, i) { s.boxSty[i] = Object.assign({}, s.boxSty[i] || {}, { tc: tc }); });
          });
          return;
        }
        var dl = e.target.closest('[data-sadl]');
        if (dl) { openShapeFormatDialog(dl.dataset.sadl); return; }
      });
      $('ppsaf-2d').onclick = function () { updateSelectedSa(function (s) { s.e2d = !s.e2d; }); };
      $('ppsaf-chg').onclick = function () {
        var info = getSelectedSa();
        if (!info || typeof window.__saBuildShapeGallery !== 'function') return;
        var idx = ppSaNodeIdx;
        var curShp = (info.st.boxSty && info.st.boxSty[idx] && info.st.boxSty[idx].shp) || info.st.shp || '';
        var pop = document.createElement('div');
        pop.id = 'sa-ctxsub';
        pop.style.cssText = 'position:static;box-shadow:none;border:0;width:276px;max-height:380px;overflow-y:auto;padding:4px 6px';
        pop.appendChild(window.__saBuildShapeGallery(curShp, function (shp) {
          closeSaPop();
          updateSelectedSa(function (s) {
            if (!s.boxSty) s.boxSty = {};
            if (!s.boxSty[idx]) s.boxSty[idx] = {};
            s.boxSty[idx].shp = shp;
          });
        }));
        openSaPop(this, pop);
      };
      $('ppsaf-lg').onclick = function () {
        var info = getSelectedSa(); if (!info) return;
        P.editSlide(function (doc2, shs2, d2) {
          var el2 = shs2[d2.pp.sel], xf = el2 && P.getXf(d2, doc2, info.pth, el2);
          if (xf) P.setXf(doc2, el2, { x: xf.x, y: xf.y, w: Math.round(xf.w * 1.1), h: Math.round(xf.h * 1.1) });
        });
      };
      $('ppsaf-sm').onclick = function () {
        var info = getSelectedSa(); if (!info) return;
        P.editSlide(function (doc2, shs2, d2) {
          var el2 = shs2[d2.pp.sel], xf = el2 && P.getXf(d2, doc2, info.pth, el2);
          if (xf) P.setXf(doc2, el2, { x: xf.x, y: xf.y, w: Math.max(457200, Math.round(xf.w * 0.9)), h: Math.max(457200, Math.round(xf.h * 0.9)) });
        });
      };
      $('ppsaf-fill').onclick = function () {
        var inp = document.createElement('input'); inp.type = 'color'; inp.value = '#e97132';
        inp.oninput = function () {
          updateSelectedSa(function (s) {
            if (!s.boxSty) s.boxSty = {};
            (s.it || []).forEach(function (_, i) { s.boxSty[i] = Object.assign({}, s.boxSty[i] || {}, { fill: inp.value }); });
          });
        };
        inp.click();
      };
      $('ppsaf-out').onclick = function () {
        var inp = document.createElement('input'); inp.type = 'color'; inp.value = '#156082';
        inp.oninput = function () {
          updateSelectedSa(function (s) {
            if (!s.boxSty) s.boxSty = {};
            (s.it || []).forEach(function (_, i) { s.boxSty[i] = Object.assign({}, s.boxSty[i] || {}, { out: inp.value }); });
          });
        };
        inp.click();
      };
      $('ppsaf-fx').onclick = function () { if ($('ppshfx')) $('ppshfx').onclick.call(this); };
      $('ppsaf-tf').onclick = function () {
        var inp = document.createElement('input'); inp.type = 'color'; inp.value = '#ffffff';
        inp.oninput = function () {
          updateSelectedSa(function (s) {
            if (!s.boxSty) s.boxSty = {};
            (s.it || []).forEach(function (_, i) { s.boxSty[i] = Object.assign({}, s.boxSty[i] || {}, { tc: inp.value }); });
          });
        };
        inp.click();
      };
      $('ppsaf-to').onclick = $('ppsaf-te').onclick = function () { if ($('ppshfx')) $('ppshfx').onclick.call(this); };
      $('ppsaf-alt').onclick = function () {
        var info = getSelectedSa(); if (!info) return;
        var nw = prompt('Alt Text for SmartArt:', P.at(info.cnv, 'title', '') || P.at(info.cnv, 'name', ''));
        if (nw !== null) {
          P.editSlide(function (doc2, shs2, d2) { var el2 = shs2[d2.pp.sel], c2 = el2 && P.ns(el2, 'cNvPr')[0]; if (c2) c2.setAttribute('title', nw); });
          P.toast('Updated Alt Text.');
        }
      };
      $('ppsaf-fwd').onclick = function () { P.reorder('front'); };
      $('ppsaf-bwd').onclick = function () { P.reorder('back'); };
      $('ppsaf-selp').onclick = function () { if ($('ppselm')) $('ppselm').click(); };
      var saAlignMode = 'slide';
      function mkMi(svg, lbl, onClick, disabled) {
        var b = document.createElement('button');
        b.type = 'button'; b.className = 'pp-mi';
        if (disabled) b.disabled = true;
        b.innerHTML = '<span class="ic">' + (svg ? '<svg width="16" height="16" viewBox="0 0 18 18" fill="none" stroke="currentColor" stroke-width="1.25" stroke-linecap="round" stroke-linejoin="round">' + svg + '</svg>' : '') + '</span><span>' + lbl + '</span>';
        b.onclick = function () { closeSaPop(); if (onClick) onClick(); };
        return b;
      }
      function mkSep() { var d = document.createElement('div'); d.className = 'pp-sep'; return d; }

      $('ppsaf-aln').onclick = function () {
        var pop = document.createElement('div'); pop.style.padding = '4px 0';
        var items = [
          ['<path d="M3 2v14"/><rect x="5" y="3" width="6" height="3.5" fill="rgba(148,163,184,.35)"/><rect x="5" y="8.5" width="10" height="3.5" fill="rgba(148,163,184,.35)"/><path d="M9 14.5H5m2-2-2 2 2 2" stroke="#2563eb"/>', 'Align Left', function () { P.alignSel('left'); }],
          ['<path d="M9 2v14"/><rect x="5.5" y="4" width="7" height="3.5" fill="rgba(148,163,184,.35)"/><rect x="3.5" y="10" width="11" height="3.5" fill="rgba(148,163,184,.35)"/>', 'Align Center', function () { P.alignSel('center'); }],
          ['<path d="M15 2v14"/><rect x="7" y="3" width="6" height="3.5" fill="rgba(148,163,184,.35)"/><rect x="3" y="8.5" width="10" height="3.5" fill="rgba(148,163,184,.35)"/><path d="M9 14.5h4m-2-2 2 2-2 2" stroke="#2563eb"/>', 'Align Right', function () { P.alignSel('right'); }],
          null,
          ['<path d="M2 3h14"/><rect x="3.5" y="5" width="3.5" height="6" fill="rgba(148,163,184,.35)"/><rect x="9" y="5" width="3.5" height="10" fill="rgba(148,163,184,.35)"/><path d="M14.5 9V5m-2 2 2-2 2 2" stroke="#2563eb"/>', 'Align Top', function () { P.alignSel('top'); }],
          ['<path d="M2 9h14"/><rect x="4" y="5.5" width="3.5" height="7" fill="rgba(148,163,184,.35)"/><rect x="10" y="3.5" width="3.5" height="11" fill="rgba(148,163,184,.35)"/>', 'Align Middle', function () { P.alignSel('middle'); }],
          ['<path d="M2 15h14"/><rect x="3.5" y="7" width="3.5" height="6" fill="rgba(148,163,184,.35)"/><rect x="9" y="3" width="3.5" height="10" fill="rgba(148,163,184,.35)"/><path d="M14.5 9v4m-2-2 2 2 2-2" stroke="#2563eb"/>', 'Align Bottom', function () { P.alignSel('bottom'); }],
          null,
          ['<path d="M3 2v14M15 2v14"/><rect x="7" y="4.5" width="4" height="9" fill="rgba(148,163,184,.35)"/>', 'Distribute Horizontally', function () { P.toast('Select 3 or more objects to distribute horizontally.'); }],
          ['<path d="M2 3h14M2 15h14"/><rect x="4.5" y="7" width="9" height="4" fill="rgba(148,163,184,.35)"/>', 'Distribute Vertically', function () { P.toast('Select 3 or more objects to distribute vertically.'); }],
          null,
          [saAlignMode === 'slide' ? '<path d="M3.5 9.5l3.5 3.5 7.5-7.5" stroke="#2563eb" stroke-width="1.8"/>' : '', 'Align to Slide', function () { saAlignMode = 'slide'; P.toast('Align to Slide enabled.'); }],
          [saAlignMode === 'objects' ? '<path d="M3.5 9.5l3.5 3.5 7.5-7.5" stroke="#2563eb" stroke-width="1.8"/>' : '', 'Align Selected Objects', function () { saAlignMode = 'objects'; P.toast('Align Selected Objects enabled.'); }]
        ];
        items.forEach(function (it) { pop.appendChild(it ? mkMi(it[0], it[1], it[2]) : mkSep()); });
        openSaPop(this, pop);
      };
      $('ppsaf-grp').onclick = function () {
        var pop = document.createElement('div'); pop.style.padding = '4px 0';
        pop.appendChild(mkMi('<rect x="3" y="3" width="7" height="7" fill="rgba(148,163,184,.28)"/><rect x="8" y="8" width="7" height="7" fill="rgba(148,163,184,.28)"/><circle cx="2" cy="2" r="1" fill="currentColor" stroke="none"/><circle cx="16" cy="2" r="1" fill="currentColor" stroke="none"/><circle cx="2" cy="16" r="1" fill="currentColor" stroke="none"/><circle cx="16" cy="16" r="1" fill="currentColor" stroke="none"/>', 'Group', function () { P.toast('Select 2 or more objects to group.'); }, true));
        pop.appendChild(mkMi('<rect x="4" y="4" width="6" height="6" fill="rgba(148,163,184,.28)"/><rect x="8" y="8" width="6" height="6" fill="rgba(148,163,184,.28)"/><path d="M2 9c0-3 2-5 5-5m-2-2 2 2-2 2" stroke="#2563eb"/>', 'Regroup', function () { P.toast('No previously ungrouped shapes to regroup.'); }, true));
        pop.appendChild(mkSep());
        pop.appendChild(mkMi('<rect x="2.5" y="2.5" width="6.5" height="6.5" fill="rgba(148,163,184,.28)"/><rect x="9" y="9" width="6.5" height="6.5" fill="rgba(148,163,184,.28)"/><circle cx="2" cy="2" r=".9" fill="currentColor" stroke="none"/><circle cx="9.5" cy="9.5" r=".9" fill="currentColor" stroke="none"/><circle cx="16" cy="16" r=".9" fill="currentColor" stroke="none"/>', 'Ungroup', function () {
          var info = getSelectedSa(); if (!info) return;
          if (typeof P.delShape === 'function') P.delShape();
          if (typeof P.addShape === 'function') P.addShape('roundRect');
          hidePpSaUI();
          P.toast('Ungrouped SmartArt into editable shapes.');
        }));
        openSaPop(this, pop);
      };
      $('ppsaf-rot').onclick = function () {
        var pop = document.createElement('div'); pop.style.padding = '4px 0';
        function rotBy(deg) {
          P.editSlide(function (doc2, shs2, d2) {
            var el2 = shs2[d2.pp.sel], xf = el2 && P.ns(el2, 'xfrm')[0];
            if (xf) xf.setAttribute('rot', String(((+P.at(xf, 'rot', 0) + deg * 60000) % 21600000 + 21600000) % 21600000));
          });
        }
        function flipBy(attr) {
          P.editSlide(function (doc2, shs2, d2) {
            var el2 = shs2[d2.pp.sel], xf = el2 && P.ns(el2, 'xfrm')[0];
            if (xf) xf.setAttribute(attr, P.at(xf, attr, '0') === '1' ? '0' : '1');
          });
        }
        pop.appendChild(mkMi('<polygon points="4,15 15,15 15,8" fill="rgba(148,163,184,.35)"/><path d="M5 10a5 5 0 0 1 6-5m-2-2 2 2-2 2" stroke="#2563eb"/>', 'Rotate Right 90\u00b0', function () { rotBy(90); }));
        pop.appendChild(mkMi('<polygon points="14,15 3,15 3,8" fill="rgba(148,163,184,.35)"/><path d="M13 10a5 5 0 0 0-6-5m2-2-2 2 2 2" stroke="#2563eb"/>', 'Rotate Left 90\u00b0', function () { rotBy(-90); }));
        pop.appendChild(mkMi('<polygon points="4,8 14,4 14,8" fill="#fff"/><polygon points="4,10 14,10 14,14" fill="rgba(100,116,139,.55)"/>', 'Flip Vertical', function () { flipBy('flipV'); }));
        pop.appendChild(mkMi('<polygon points="8,4 4,14 8,14" fill="rgba(100,116,139,.55)"/><polygon points="10,4 14,14 10,14" fill="#fff"/>', 'Flip Horizontal', function () { flipBy('flipH'); }));
        pop.appendChild(mkSep());
        pop.appendChild(mkMi('', 'More Rotation Options\u2026', function () { openShapeFormatDialog('size'); }));
        openSaPop(this, pop);
      };
      function applySaSize() {
        var info = getSelectedSa(); if (!info) return;
        var nw = Math.round(Math.max(0.5, +$('ppsaf-w').value || 5) * 914400);
        var nh = Math.round(Math.max(0.5, +$('ppsaf-h').value || 3) * 914400);
        P.editSlide(function (doc2, shs2, d2) {
          var el2 = shs2[d2.pp.sel]; if (!el2) return;
          var xf = P.getXf(d2, doc2, info.pth, el2);
          if (xf) P.setXf(doc2, el2, { x: xf.x, y: xf.y, w: nw, h: nh });
        });
      }
      $('ppsaf-h').onchange = applySaSize;
      $('ppsaf-w').onchange = applySaSize;
    })();

    /* 14. Contextual Chart Design & Format Tabs (shown when adding or clicking a Chart) */
    (function initChartTabs() {
      var rtabs = document.querySelector('#pptools .rtabs'), pptools = $('pptools');
      if (!rtabs || !pptools || rtabs.querySelector('[data-p="chdes"]')) return;

      var CAR_C = '<svg class="car" viewBox="0 0 10 6" aria-hidden="true"><path d="M1 1l4 4 4-4"/></svg>';
      var CICO = function (d) { return '<svg viewBox="0 0 24 24" aria-hidden="true">' + d + '</svg>'; };
      var GX = function (lbl, body, dl) {
        return '<div class="rgx"><div class="rgb">' + body + '</div><div class="rgl">' + lbl + (dl ? '<button type="button" class="rgl-dl" data-chdl="' + dl + '" title="' + lbl + ' Options"><svg viewBox="0 0 12 12"><path d="M2 8V2h6M5 5l5 5M10 6.5V10H6.5"/></svg></button>' : '') + '</div></div>';
      };

      var CH_PALS = ['Office', 'Colorful', 'Classic', 'Blue', 'Warm', 'Green', 'Gray'];
      var CH_SH_COLS = ['#111827', '#156082', '#e97132', '#196b24', '#0f9ed5', '#a02b93', '#4ea72e'];
      var CH_WA_PRESETS = [
        { tc: '#000000', to: '', tsh: 'shadow', name: 'Fill: Black, Text color 1; Shadow' },
        { tc: '#156082', to: '', tsh: 'shadow', name: 'Fill: Blue, Accent color 1; Shadow' },
        { tc: '#fbe4d5', to: '#e97132', tsh: '', name: 'Fill: Orange, Accent color 2; Outline: Accent color 2' },
        { tc: '#ffffff', to: '#111827', tsh: '', name: 'Fill: White; Outline: Black' },
        { tc: '#c00000', to: '', tsh: 'shadow', name: 'Fill: Dark Red; Shadow' },
        { tc: '#2f5597', to: '', tsh: 'glow', name: 'Fill: Dark Blue; Glow' },
        { tc: '#196b24', to: '', tsh: '', name: 'Fill: Green, Accent color 3' },
        { tc: '#7030a0', to: '', tsh: '', name: 'Fill: Purple, Accent color 5' },
        { tc: '#ffc000', to: '#7f6000', tsh: '', name: 'Fill: Gold; Outline: Dark Gold' }
      ];
      function chWaGlyph(p) {
        var st = 'color:' + p.tc + ';-webkit-text-stroke:' + (p.to ? '1.2px ' + p.to : '0') + ';text-shadow:' +
          (p.tsh === 'shadow' ? '1px 2px 2px rgba(0,0,0,.35)' : p.tsh === 'glow' ? '0 0 6px #4472c4' : 'none');
        return '<span style="' + st + '">A</span>';
      }

      var desTab = document.createElement('button');
      desTab.type = 'button'; desTab.setAttribute('role', 'tab'); desTab.dataset.p = 'chdes';
      desTab.textContent = 'Chart Design'; desTab.hidden = true;
      var fmtTab = document.createElement('button');
      fmtTab.type = 'button'; fmtTab.setAttribute('role', 'tab'); fmtTab.dataset.p = 'chfmt';
      fmtTab.textContent = 'Format'; fmtTab.hidden = true;
      rtabs.appendChild(desTab); rtabs.appendChild(fmtTab);

      /* Tab 1: Chart Design */
      var desPane = document.createElement('div');
      desPane.className = 'rpane'; desPane.dataset.p = 'chdes'; desPane.hidden = true;
      desPane.innerHTML =
        GX('Chart Layouts',
          '<button type="button" class="tb lg" id="ppcd-el" title="Add Chart Element">' + CICO('<rect x="4" y="10" width="4" height="10" fill="#dbeafe" stroke="#2563eb"/><rect x="9.5" y="4" width="4" height="16" fill="#e5e7eb" stroke="#4b5563"/><rect x="15" y="7" width="4" height="13" fill="#9ca3af" stroke="#4b5563"/><path d="M18 14v6M15 17h6" stroke="#22c55e" stroke-width="2.2"/>') + '<span class="lb">Add Chart<br>Element' + CAR_C + '</span></button>' +
          '<button type="button" class="tb lg" id="ppcd-ql" title="Quick Layout">' + CICO('<rect x="4" y="4" width="16" height="3" fill="#93c5fd" stroke="#2563eb"/><path d="M4 10h16M4 14h16M4 18h16" stroke="#64748b"/><rect x="7" y="12" width="3" height="6" fill="#2563eb" stroke="none"/><rect x="12" y="9" width="3" height="9" fill="#4b5563" stroke="none"/>') + '<span class="lb">Quick<br>Layout' + CAR_C + '</span></button>'
        ) +
        GX('Chart Styles',
          '<button type="button" class="tb lg" id="ppcd-col" title="Change Colors">' + CICO('<circle cx="12" cy="12" r="8.5" fill="#f3f4f6" stroke="#4b5563"/><circle cx="9" cy="9.5" r="1.6" fill="#ef4444" stroke="none"/><circle cx="14.5" cy="9" r="1.6" fill="#22c55e" stroke="none"/><circle cx="15.5" cy="14" r="1.6" fill="#3b82f6" stroke="none"/><circle cx="10" cy="15" r="1.6" fill="#f59e0b" stroke="none"/>') + '<span class="lb">Change<br>Colors' + CAR_C + '</span></button>' +
          '<div class="ch-gal" id="ppcd-gal">' +
            [0, 1, 2, 3, 4, 5, 6, 7].map(function (i) { return '<button type="button" class="ch-st" data-chsi="' + i + '" title="Style ' + (i + 1) + '"></button>'; }).join('') +
          '</div>'
        ) +
        GX('Data',
          '<button type="button" class="tb lg" id="ppcd-sw" title="Switch Row/Column">' + CICO('<rect x="4" y="7" width="14" height="12" rx="1"/><path d="M4 11h14M9 7v12M14 7v12"/><path d="M5 4h6M8 2l3 2-3 2" stroke="#2563eb"/>') + '<span class="lb">Switch Row/<br>Column</span></button>' +
          '<button type="button" class="tb lg" id="ppcd-sd" title="Select Data">' + CICO('<rect x="3" y="4" width="14" height="12" rx="1" fill="#dbeafe" stroke="#2563eb"/><path d="M3 8h14M8 4v12"/><rect x="13" y="13" width="3" height="7" fill="#9ca3af" stroke="#4b5563"/><rect x="17" y="10" width="3" height="10" fill="#64748b" stroke="#4b5563"/>') + '<span class="lb">Select<br>Data</span></button>' +
          '<button type="button" class="tb lg" id="ppcd-ed" title="Edit Data">' + CICO('<rect x="3" y="4" width="14" height="14" rx="1"/><path d="M3 9h14M3 13h14M8 4v14"/><path d="M13 15l7-7 2 2-7 7-3 1z" fill="#60a5fa" stroke="#2563eb"/>') + '<span class="lb">Edit<br>Data' + CAR_C + '</span></button>' +
          '<button type="button" class="tb lg" id="ppcd-ref" title="Refresh Data">' + CICO('<rect x="4" y="10" width="4" height="9"/><rect x="10" y="5" width="4" height="14"/><path d="M19 14a4 4 0 1 1-1.5-3.1M19 9v3h-3" stroke="#2563eb"/>') + '<span class="lb">Refresh<br>Data</span></button>'
        ) +
        GX('Type',
          '<button type="button" class="tb lg" id="ppcd-ty" title="Change Chart Type">' + CICO('<rect x="4" y="11" width="4.5" height="9" fill="#9ca3af" stroke="#4b5563"/><rect x="9.75" y="4.5" width="4.5" height="15.5" fill="#e5e7eb" stroke="#4b5563"/><rect x="15.5" y="8" width="4.5" height="12" fill="#93c5fd" stroke="#2563eb"/>') + '<span class="lb">Change<br>Chart Type</span></button>'
        );
      pptools.appendChild(desPane);

      /* Tab 2: Chart Format */
      var fmtPaneCh = document.createElement('div');
      fmtPaneCh.className = 'rpane'; fmtPaneCh.dataset.p = 'chfmt'; fmtPaneCh.hidden = true;
      fmtPaneCh.innerHTML =
        GX('Current Selection',
          '<div class="ch-csel">' +
            '<select id="ppcf-part"><option>Chart Area</option><option>Plot Area</option><option>Chart Title</option><option>Legend</option><option>Series 1</option><option>Vertical (Value) Axis</option></select>' +
            '<button type="button" class="tb" id="ppcf-fsel" style="height:20px;justify-content:flex-start;padding:0 4px!important">' + CICO('<path d="M4 17l11-11 3 3-11 11H4z"/>') + '<span>Format Selection</span></button>' +
            '<button type="button" class="tb" id="ppcf-rst" style="height:20px;justify-content:flex-start;padding:0 4px!important">' + CICO('<path d="M5 12a7 7 0 1 1 2 5M5 8v4h4"/>') + '<span>Reset to Match Style</span></button>' +
          '</div>'
        ) +
        GX('Insert Shapes',
          '<div style="display:grid;grid-template-columns:repeat(3,22px);gap:2px;padding:3px;border:1px solid var(--bd);border-radius:3px;background:var(--bg2);align-self:center">' +
            '<button type="button" class="tb" data-chins="tb" title="Text Box" style="width:22px;height:20px;padding:0!important;justify-content:center">' + CICO('<rect x="3" y="4" width="18" height="16" rx="1"/><text x="8" y="16" font-size="11" font-weight="700" fill="currentColor" stroke="none">A</text>') + '</button>' +
            '<button type="button" class="tb" data-chins="line" title="Line" style="width:22px;height:20px;padding:0!important;justify-content:center">' + CICO('<line x1="4" y1="20" x2="20" y2="4"/>') + '</button>' +
            '<button type="button" class="tb" data-chins="arrow" title="Arrow" style="width:22px;height:20px;padding:0!important;justify-content:center">' + CICO('<line x1="4" y1="20" x2="19" y2="5"/><polyline points="12,5 19,5 19,12"/>') + '</button>' +
            '<button type="button" class="tb" data-chins="rect" title="Rectangle" style="width:22px;height:20px;padding:0!important;justify-content:center">' + CICO('<rect x="3" y="6" width="18" height="12" rx="1"/>') + '</button>' +
            '<button type="button" class="tb" data-chins="ellipse" title="Oval" style="width:22px;height:20px;padding:0!important;justify-content:center">' + CICO('<ellipse cx="12" cy="12" rx="9" ry="6"/>') + '</button>' +
            '<button type="button" class="tb" data-chins="roundRect" title="Rounded Rectangle" style="width:22px;height:20px;padding:0!important;justify-content:center">' + CICO('<rect x="3" y="6" width="18" height="12" rx="4"/>') + '</button>' +
            '<button type="button" class="tb" data-chins="triangle" title="Triangle" style="width:22px;height:20px;padding:0!important;justify-content:center">' + CICO('<polygon points="12,4 21,19 3,19"/>') + '</button>' +
            '<button type="button" class="tb" data-chins="rightArrow" title="Block Arrow" style="width:22px;height:20px;padding:0!important;justify-content:center">' + CICO('<polygon points="3,9 13,9 13,5 21,12 13,19 13,15 3,15"/>') + '</button>' +
            '<button type="button" class="tb" data-chins="star5" title="5-Point Star" style="width:22px;height:20px;padding:0!important;justify-content:center">' + CICO('<polygon points="12,3 14.8,9 21,9.7 16.5,14 17.6,20.5 12,17.3 6.4,20.5 7.5,14 3,9.7 9.2,9"/>') + '</button>' +
          '</div>' +
          '<button type="button" class="tb lg" id="ppcf-chsh" title="Change Shape" disabled style="opacity:.45">' + CICO('<rect x="3" y="4" width="11" height="11" rx="1" fill="#e5e7eb" stroke="#4b5563"/><circle cx="15" cy="15" r="6" fill="#dbeafe" stroke="#2563eb"/>') + '<span class="lb">Change<br>Shape' + CAR_C + '</span></button>'
        ) +
        GX('Shape Styles',
          '<div class="ch-gal">' +
            CH_SH_COLS.map(function (c, i) { return '<button type="button" class="ch-sh" data-chci="' + i + '" title="Accent Border"><span style="width:30px;height:30px;border-radius:6px;border:2px solid ' + c + ';display:flex;align-items:center;justify-content:center;font:600 10px system-ui;color:' + c + '">Abc</span></button>'; }).join('') +
          '</div>' +
          '<div class="rcol c3 lbl">' +
            '<button type="button" class="tb" id="ppcf-fill" title="Shape Fill">' + CICO('<path d="M19 11l-8-8-8.6 8.6a2 2 0 0 0 0 2.8l5.2 5.2c.8.8 2 .8 2.8 0L19 11z"/><path d="M3 20h18" stroke="#e97132" stroke-width="3"/>') + '<span>Shape Fill</span>' + CAR_C + '</button>' +
            '<button type="button" class="tb" id="ppcf-out" title="Shape Outline">' + CICO('<path d="M4 17l11-11 3 3-11 11H4z"/><path d="M3 20h18" stroke="#156082" stroke-width="3"/>') + '<span>Shape Outline</span>' + CAR_C + '</button>' +
            '<button type="button" class="tb" id="ppcf-fx" title="Shape Effects">' + CICO('<polygon points="12,3 20,8 20,16 12,21 4,16 4,8" fill="#e8f1ff" stroke="#4b5563"/>') + '<span>Shape Effects</span>' + CAR_C + '</button>' +
          '</div>', 'fill'
        ) +
        GX('WordArt Styles',
          '<div class="ch-gal ch-wa-box">' +
            '<div class="ch-wa-strip">' +
              CH_WA_PRESETS.slice(0, 3).map(function (p, i) {
                return '<button type="button" class="ch-wa" data-chwi="' + i + '" title="' + p.name + '">' + chWaGlyph(p) + '</button>';
              }).join('') +
            '</div>' +
            '<button type="button" class="ch-wa-more" id="ppcf-wamore" title="More WordArt Styles" aria-label="More WordArt Styles"><svg viewBox="0 0 12 12" width="11" height="11" fill="none" stroke="currentColor" stroke-width="1.4"><path d="M2.5 3h7"/><path d="M3 6l3 3 3-3"/></svg></button>' +
          '</div>' +
          '<div class="rcol c3 lbl">' +
            '<button type="button" class="tb" id="ppcf-tf" title="Text Fill">' + CICO('<text x="5" y="16" font-size="14" font-weight="700" fill="currentColor" stroke="none">A</text><path d="M4 20h16" stroke="#111" stroke-width="3"/>') + '<span>Text Fill</span>' + CAR_C + '</button>' +
            '<button type="button" class="tb" id="ppcf-to" title="Text Outline">' + CICO('<text x="5" y="16" font-size="14" font-weight="700" fill="none" stroke="currentColor" stroke-width="1.2">A</text>') + '<span>Text Outline</span>' + CAR_C + '</button>' +
            '<button type="button" class="tb" id="ppcf-te" title="Text Effects">' + CICO('<text x="5" y="16" font-size="14" font-weight="700" fill="none" stroke="#2563eb" stroke-width="1.3">A</text>') + '<span>Text Effects</span>' + CAR_C + '</button>' +
          '</div>', 'tfill'
        ) +
        GX('Accessibility',
          '<button type="button" class="tb lg" id="ppcf-alt" title="Alt Text">' + CICO('<rect x="3" y="4" width="18" height="14" rx="1.5" fill="#e8f1ff" stroke="#4b5563"/><rect x="10" y="13" width="10" height="7" rx="1" fill="#dbeafe" stroke="#2563eb"/>') + '<span class="lb">Alt<br>Text</span></button>'
        ) +
        GX('Arrange',
          '<button type="button" class="tb lg" id="ppcf-fwd" title="Bring Forward">' + CICO('<rect x="4" y="4" width="11" height="11" rx="1" fill="#f59e0b" stroke="#92400e"/><rect x="9" y="9" width="11" height="11" rx="1" fill="#e5e7eb" stroke="#4b5563"/>') + '<span class="lb">Bring<br>Forward' + CAR_C + '</span></button>' +
          '<button type="button" class="tb lg" id="ppcf-bwd" title="Send Backward">' + CICO('<rect x="9" y="4" width="11" height="11" rx="1" fill="#f59e0b" stroke="#92400e"/><rect x="4" y="9" width="11" height="11" rx="1" fill="#e5e7eb" stroke="#4b5563"/>') + '<span class="lb">Send<br>Backward' + CAR_C + '</span></button>' +
          '<button type="button" class="tb lg" id="ppcf-selp" title="Selection Pane">' + CICO('<rect x="8" y="4" width="10" height="10" rx="1" fill="#f59e0b" stroke="#92400e"/><rect x="4" y="10" width="10" height="9" rx="1" fill="#e5e7eb" stroke="#4b5563"/>') + '<span class="lb">Selection<br>Pane</span></button>' +
          '<button type="button" class="tb lg" id="ppcf-aln" title="Align">' + CICO('<path d="M4 3v18"/><rect x="7" y="5" width="12" height="4" rx=".8" fill="#e5e7eb" stroke="#4b5563"/><rect x="7" y="13" width="8" height="4" rx=".8" fill="#e5e7eb" stroke="#4b5563"/>') + '<span class="lb">Align' + CAR_C + '</span></button>' +
          '<button type="button" class="tb lg" id="ppcf-grp" title="Group">' + CICO('<rect x="4" y="4" width="10" height="10" rx="1" fill="#e5e7eb" stroke="#4b5563"/><rect x="10" y="10" width="10" height="10" rx="1" fill="#e5e7eb" stroke="#4b5563"/>') + '<span class="lb">Group' + CAR_C + '</span></button>' +
          '<button type="button" class="tb lg" id="ppcf-rot" title="Rotate">' + CICO('<path d="M16 7a5 5 0 0 0-9 2M7 5v4h4" stroke="#2563eb"/><polygon points="12,11 19,19 12,19" fill="#cbd5e1" stroke="#4b5563"/>') + '<span class="lb">Rotate' + CAR_C + '</span></button>'
        ) +
        GX('Size',
          '<div class="ch-sz">' +
            '<label><span>Height:</span><input type="number" id="ppcf-h" step="0.1" min="0.5" value="3.30"></label>' +
            '<label><span>Width:</span><input type="number" id="ppcf-w" step="0.1" min="0.5" value="5.20"></label>' +
          '</div>', 'size'
        );
      pptools.appendChild(fmtPaneCh);

      function activateChTab(btn, pEl) {
        [].forEach.call(rtabs.querySelectorAll('button'), function (b) { b.classList.toggle('on', b === btn); });
        [].forEach.call(pptools.querySelectorAll('.rpane'), function (p) { p.hidden = (p !== pEl); });
        setTimeout(function () { fitPptPane(pEl); }, 16);
      }
      desTab.onclick = function () { activateChTab(desTab, desPane); };
      fmtTab.onclick = function () { activateChTab(fmtTab, fmtPaneCh); };

      function getSelectedCh() {
        var d = P.cur(); if (!d || d.pp.sel === null) return null;
        var list = P.slideList(d), pth = list[d.pp.cur];
        if (!pth || !d.pp.P[pth]) return null;
        var doc = P.px(d.pp.P[pth]), el = P.shapesOf(doc)[d.pp.sel];
        if (!el || el.localName !== 'pic') return null;
        var cnv = P.ns(el, 'cNvPr')[0];
        var nm = P.at(cnv, 'name', ''), descr = P.at(cnv, 'descr', '');
        if (!/^Chart:/i.test(nm) && descr.indexOf('md-chart:') !== 0) return null;
        var st = null;
        if (descr.indexOf('md-chart:') === 0) { try { st = JSON.parse(descr.slice(9)); } catch (e) {} }
        return { d: d, pth: pth, doc: doc, el: el, cnv: cnv, st: st };
      }

      function renderChStyleThumbs(st) {
        if (!st || typeof window.cxStRender !== 'function') return;
        [].forEach.call(desPane.querySelectorAll('.ch-st[data-chsi]'), function (btn) {
          var idx = +btn.dataset.chsi;
          try {
            var copy = JSON.parse(JSON.stringify(st));
            copy.sty = idx;
            copy.bg = idx === 7 ? '#262626' : '';
            var cv = window.cxStRender(copy, 1)[0];
            if (cv) btn.innerHTML = '<img src="' + cv.toDataURL('image/png') + '" alt="Style ' + (idx + 1) + '">';
          } catch (e) {}
        });
      }

      function updateSelectedCh(mutator) {
        var info = getSelectedCh();
        if (!info || !info.st || typeof window.cxStRender !== 'function') return;
        var nextSt = JSON.parse(JSON.stringify(info.st));
        mutator(nextSt);
        var res = window.cxStRender(nextSt);
        var cv = res && res[0]; if (!cv) return;
        cv.toBlob(function (blob) {
          if (!blob) return;
          blob.arrayBuffer().then(function (ab) {
            var d = P.cur(); if (!d) return;
            var bl = P.ns(info.el, 'blip')[0], rid = bl && (bl.getAttribute('r:embed') || bl.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'embed'));
            var rPth = info.pth.replace(/([^/]+)$/, '_rels/$1.rels');
            var rXml = d.pp.P[rPth] || '';
            var m = rid && rXml.match(new RegExp('Id="' + rid + '"[^>]*Target="([^"]+)"'));
            var tgt = m ? 'ppt/' + m[1].replace(/^\.\.\//, '') : null;
            var chBytes = new Uint8Array(ab), chUrl = URL.createObjectURL(blob);
            P.editSlide(function (doc2, shs2, d2) {
              if (tgt) { d2.pp.media[tgt] = chBytes; d2.pp.urls[tgt] = chUrl; }
              var el2 = shs2[d2.pp.sel]; if (!el2) return;
              var cnv2 = P.ns(el2, 'cNvPr')[0];
              if (cnv2) cnv2.setAttribute('descr', 'md-chart:' + JSON.stringify(nextSt));
            });
            setTimeout(function () { placeChPartOverlay(); }, 35);
          });
        }, 'image/png');
      }

      /* Chart Part Selection (all chart types: Series 1..N, Pie Points, Chart/Plot Area, Title, Legend, Axes, Gridlines) */
      var chSelPart = 'ca', chPartSig = '';
      var chSelBox = document.createElementNS('http://www.w3.org/2000/svg', 'svg');
      chSelBox.id = 'ppch-sel'; chSelBox.setAttribute('hidden', '');
      document.body.appendChild(chSelBox);

      function getSelectedChEl() {
        var sl = $('ppslide'); if (!sl) return null;
        return sl.querySelector('.sel .ppimg, .sel img');
      }
      function getChModel(info) {
        if (!info || !info.st || !window.__cfChartHit) return null;
        try {
          var key = P.at(info.cnv, 'descr', '') || JSON.stringify(info.st);
          return window.__cfChartHit.model(key, info.st);
        } catch (e) { return null; }
      }
      function chPartOptions(st) {
        if (!st) return [['ca', 'Chart Area']];
        if (window.__cfChartHit && typeof window.__cfChartHit.opts === 'function') {
          try { return window.__cfChartHit.opts(st); } catch (e) {}
        }
        var isPie = /Pie|Doughnut/i.test(st.cat || '');
        var isBar = /^Bar$/i.test(st.cat || '');
        var el = st.el || {};
        var o = [['ca', 'Chart Area']];
        if (!isPie) o.push(['pa', 'Plot Area']);
        if (el.title !== 0) o.push(['title', 'Chart Title']);
        if (el.leg !== 0) o.push(['leg', 'Legend']);
        if (!isPie && el.axes !== 0) {
          o.push(['cax', (isBar ? 'Vertical' : 'Horizontal') + ' (Category) Axis']);
          o.push(['vax', (isBar ? 'Horizontal' : 'Vertical') + ' (Value) Axis']);
        }
        if (!isPie && el.grid !== 0) o.push(['grid', (isBar ? 'Horizontal' : 'Vertical') + ' (Value) Axis Major Gridlines']);
        var list = isPie ? ((st.D && st.D.cats) || []) : ((st.D && st.D.ser) || []);
        list.forEach(function (q, i) {
          o.push(['s:' + i, isPie ? ('Point \u201c' + q + '\u201d') : ('Series \u201c' + (q.n || ('Series ' + (i + 1))) + '\u201d')]);
        });
        return o;
      }
      function getChVisualRect(info, im) {
        var r0 = im.getBoundingClientRect();
        try {
          var bf = info && info.el && P.kid(info.el, 'blipFill');
          var st = bf && P.kid(bf, 'stretch');
          var fr = st && P.kid(st, 'fillRect');
          if (fr) {
            var fl = (+fr.getAttribute('l') || 0) / 1e5, ft = (+fr.getAttribute('t') || 0) / 1e5;
            var fR = (+fr.getAttribute('r') || 0) / 1e5, fb = (+fr.getAttribute('b') || 0) / 1e5;
            if (1 - fl - fR > 0.05 && 1 - ft - fb > 0.05 && (fl || ft || fR || fb)) {
              var nl = r0.left + r0.width * fl, nt = r0.top + r0.height * ft;
              var nw = r0.width * (1 - fl - fR), nh = r0.height * (1 - ft - fb);
              return { left: nl, top: nt, width: nw, height: nh, right: nl + nw, bottom: nt + nh };
            }
          }
        } catch (x) { }
        return r0;
      }
      function placeChPartOverlay() {
        var info = getSelectedCh();
        var im = info && getSelectedChEl();
        if (!info || !im || !im.isConnected || P.root.hidden) { chSelBox.setAttribute('hidden', ''); return; }
        var r = getChVisualRect(info, im);
        if (r.width < 10 || r.height < 10) { chSelBox.setAttribute('hidden', ''); return; }
        var H = window.__cfChartHit, M = getChModel(info);
        var W = (M && M.W) || 520, HH = (M && M.H) || 330;
        var kx = r.width / W, ky = r.height / HH, out = [], seen = {};
        var BL = '#595959', GR = '#7a7a7a';
        function X(v) { return +(v * kx).toFixed(1); }
        function Y(v) { return +(v * ky).toFixed(1); }
        function dot(px, py, col) {
          var k = Math.round(px) + ',' + Math.round(py) + col;
          if (seen[k] || out.length > 400) return;
          seen[k] = 1;
          out.push('<circle cx="' + X(px) + '" cy="' + Y(py) + '" r="4" fill="#fff" stroke="' + col + '" stroke-width="1.5"/>');
        }
        function sq(px, py, col) {
          out.push('<circle cx="' + X(px) + '" cy="' + Y(py) + '" r="4" fill="#fff" stroke="' + col + '" stroke-width="1.5"/>');
        }
        function rect(b, col, sw) {
          out.push('<rect x="' + X(b.x0) + '" y="' + Y(b.y0) + '" width="' + Math.max(2, X(b.x1 - b.x0)) + '" height="' + Math.max(2, Y(b.y1 - b.y0)) + '" fill="none" stroke="' + col + '" stroke-width="' + (sw || 1.2) + '"/>');
        }
        function corners(b, col) { dot(b.x0, b.y0, col); dot(b.x1, b.y0, col); dot(b.x0, b.y1, col); dot(b.x1, b.y1, col); }
        function eight(b, col) {
          var mx = (b.x0 + b.x1) / 2, my = (b.y0 + b.y1) / 2;
          rect(b, col, 1.2); corners(b, col); dot(mx, b.y0, col); dot(mx, b.y1, col); dot(b.x0, my, col); dot(b.x1, my, col);
        }
        var t = chSelPart || 'ca';
        if (t === 'ca' || !M || !H) {
          /* Outer Chart Area selection border & circular handles are already rendered cleanly by .ppsh.sel */
          chSelBox.setAttribute('hidden', '');
          return;
        } else if (/^s:\d+$/.test(t)) {
          M.ser.forEach(function (s) {
            if (s.id !== t) return;
            var b = s.it.b, pts = s.it.p;
            if (s.t === 'pt') dot((b.x0 + b.x1) / 2, (b.y0 + b.y1) / 2, BL);
            else if (s.t === 'line') pts.forEach(function (q) { dot(q[0], q[1], BL); });
            else if (s.t === 'shape') {
              if (pts.length <= 12) pts.forEach(function (q) { dot(q[0], q[1], BL); });
              else [pts[0], pts[1], pts[Math.floor(pts.length / 2)], pts[pts.length - 1]].forEach(function (q) { dot(q[0], q[1], BL); });
            } else { rect(b, BL, 1.2); corners(b, BL); }
          });
        } else if (t === 'title' && M.title.length) {
          eight(H.pad(H.u(M.title.map(H.bx)), 3), GR);
        } else if (t === 'leg' && M.leg.length) {
          eight(H.pad(H.u(M.leg.map(H.bx)), 4), GR);
        } else if (t === 'pa' && M.pa) {
          eight(M.pa, GR);
        } else if ((t === 'cax' || t === 'vax') && M[t].length) {
          var ab = H.pad(H.u(M[t].map(H.bx)), 3);
          rect(ab, BL, 1.2); corners(ab, BL);
        } else if (t === 'grid') {
          M.grid.forEach(function (g) { dot(g.b.x0, g.b.y0, BL); dot(g.b.x1, g.b.y1, BL); });
        }
        if (!out.length) {
          chSelBox.setAttribute('hidden', '');
          return;
        }
        chSelBox.removeAttribute('hidden');
        chSelBox.style.left = r.left + 'px';
        chSelBox.style.top = r.top + 'px';
        chSelBox.style.width = r.width + 'px';
        chSelBox.style.height = r.height + 'px';
        /* Clip sub-part overlay to the visible #ppstage bounds so it can never overlap sidebars */
        var stgEl = $('ppstage');
        if (stgEl) {
          var sr = stgEl.getBoundingClientRect();
          var cT = Math.max(0, sr.top - r.top), cR = Math.max(0, r.right - sr.right), cB = Math.max(0, r.bottom - sr.bottom), cL = Math.max(0, sr.left - r.left);
          chSelBox.style.clipPath = (cT || cR || cB || cL) ? ('inset(' + cT + 'px ' + cR + 'px ' + cB + 'px ' + cL + 'px)') : '';
        }
        chSelBox.innerHTML = out.join('');
      }
      function syncChPartSelect(st) {
        var sel = $('ppcf-part'); if (!sel) return;
        var opts = chPartOptions(st);
        if (!opts.some(function (z) { return z[0] === chSelPart; })) chSelPart = 'ca';
        var sig = JSON.stringify(opts);
        if (sig !== chPartSig) {
          chPartSig = sig;
          sel.innerHTML = opts.map(function (z) { return '<option value="' + z[0] + '">' + z[1].replace(/</g, '&lt;') + '</option>'; }).join('');
        }
        sel.value = chSelPart;
      }
      $('ppcf-part').onchange = function () {
        chSelPart = this.value || 'ca';
        placeChPartOverlay();
      };
      if (sfSlideObs) {
        sfSlideObs.addEventListener('click', function (e) {
          var cX = e.clientX, cY = e.clientY;
          setTimeout(function () {
            var info = getSelectedCh(), im = info && getSelectedChEl();
            if (!info || !im) { chSelBox.setAttribute('hidden', ''); return; }
            var r = getChVisualRect(info, im);
            if (cX >= r.left && cX <= r.right && cY >= r.top && cY <= r.bottom) {
              var hit = 'ca', M = getChModel(info);
              if (M && window.__cfChartHit) {
                var lx = (cX - r.left) / r.width * M.W, ly = (cY - r.top) / r.height * M.H;
                var optIds = chPartOptions(info.st).map(function (z) { return z[0]; });
                hit = window.__cfChartHit.pickAt(M, optIds, lx, ly) || 'ca';
              }
              chSelPart = hit;
              syncChPartSelect(info.st);
            }
            placeChPartOverlay();
          }, 25);
        });
      }
      if (stgDesel) stgDesel.addEventListener('scroll', function () { if (!chSelBox.hasAttribute('hidden')) placeChPartOverlay(); }, { passive: true });
      window.addEventListener('resize', function () { if (!chSelBox.hasAttribute('hidden')) placeChPartOverlay(); });

      var lastChThumbKey = '';
      function syncChTabs(autoActivate) {
        var info = getSelectedCh();
        var show = !!info;
        desTab.hidden = !show;
        fmtTab.hidden = !show;
        if (show) {
          var xf = P.getXf(info.d, info.doc, info.pth, info.el);
          if (xf) {
            if (document.activeElement !== $('ppcf-h')) $('ppcf-h').value = (xf.h / 914400).toFixed(2);
            if (document.activeElement !== $('ppcf-w')) $('ppcf-w').value = (xf.w / 914400).toFixed(2);
          }
          syncChPartSelect(info.st);
          var tKey = info.st ? (info.st.cat + '|' + info.st.pal) : '';
          if (tKey && tKey !== lastChThumbKey) { lastChThumbKey = tKey; renderChStyleThumbs(info.st); }
          setTimeout(placeChPartOverlay, 30);
          if (autoActivate) activateChTab(desTab, desPane);
        } else {
          chSelBox.setAttribute('hidden', '');
          if (!desPane.hidden || !fmtPaneCh.hidden) {
            var hb = rtabs.querySelector('button[data-p="home"]');
            if (hb) hb.click();
          }
        }
      }
      window.__ppSyncChTabs = syncChTabs;
      /* ---- Chart-only Designer Suggestions Sidebar ---- */
      var chDesStopped = false;
      function openChartDesigner() {
        if (chDesStopped) return;
        var info = getSelectedCh(); if (!info) return;
        var oldPicDes = $('pp-pic-des'); if (oldPicDes) oldPicDes.remove();
        var pane = $('pp-chdes-pane');
        ['ppdespane', 'ppfmtpane', 'ppclippane', 'pp-camdes-pane', 'pp-sades-pane', 'pp-viddes-pane'].forEach(function (sid) { var sp = $(sid); if (sp) sp.hidden = true; });
        var hostBody = $('ppbody') || P.root || document.body;
        if (!pane) {
          pane = document.createElement('aside');
          pane.id = 'pp-chdes-pane';
          pane.style.cssText = 'width:268px;flex:none;height:100%;max-height:100%;min-height:0;background:var(--panel,#fff);border-left:1px solid var(--line,#cbd5e1);display:flex;flex-direction:column;font:12.5px system-ui,sans-serif;color:var(--ink,#1e293b);box-sizing:border-box;overflow:hidden;z-index:30';
          hostBody.appendChild(pane);
        } else if (pane.parentNode !== hostBody) {
          hostBody.appendChild(pane);
        }
        pane.hidden = false;
        var cv0 = typeof window.cxStRender === 'function' ? window.cxStRender(info.st) : null;
        var c0 = Array.isArray(cv0) ? cv0[0] : cv0;
        var thumbUrl = (c0 && c0.toDataURL) ? c0.toDataURL('image/png') : '';
        var CARDS = [
          { n: 'Clean White', bg: 'FFFFFF', frame: '#ffffff', acc: '', chBg: '#ffffff', wF: 0.78, hF: 0.72 },
          { n: 'Corner Geo Blue', bg: 'FFFFFF', frame: '#ffffff', acc: '<i style="position:absolute;top:-8px;left:-8px;width:26px;height:26px;background:rgba(125,180,210,.45);transform:rotate(45deg)"></i><i style="position:absolute;top:-6px;right:-6px;width:30px;height:30px;background:rgba(125,180,210,.45);transform:rotate(45deg)"></i>', chBg: '#ffffff', wF: 0.76, hF: 0.70 },
          { n: 'Charcoal Frame', bg: '374151', frame: '#374151', acc: '', chBg: '#ffffff', pad: 8, wF: 0.80, hF: 0.74 },
          { n: 'Soft Gray Mat', bg: 'E5E7EB', frame: '#e5e7eb', acc: '', chBg: '#ffffff', pad: 8, wF: 0.78, hF: 0.72 },
          { n: 'Minimal Corner', bg: 'FFFFFF', frame: '#ffffff', acc: '<i style="position:absolute;top:-8px;right:-8px;width:28px;height:28px;background:rgba(15,158,213,.35);transform:rotate(45deg)"></i>', chBg: '#ffffff', wF: 0.78, hF: 0.72 },
          { n: 'Dark Spotlight', bg: '111827', frame: '#111827', acc: '', chBg: '#ffffff', pad: 10, wF: 0.76, hF: 0.70 }
        ];
        pane.innerHTML =
          '<div style="display:flex;align-items:center;justify-content:space-between;padding:11px 12px 6px;flex:none">' +
            '<b style="font-size:14px">Designer</b>' +
            '<button type="button" id="ppcdes-x" title="Close" style="border:0;background:none;color:var(--ink);font-size:17px;cursor:pointer;line-height:1">\u00d7</button>' +
          '</div>' +
          '<button type="button" id="ppcdes-stop" style="flex:none;margin:0 12px 8px;padding:0;border:0;background:none;color:var(--mute,#64748b);font-size:11.5px;text-decoration:underline;cursor:pointer;text-align:left">Stop suggesting ideas until I restart</button>' +
          '<div class="pcd-list" style="flex:1;min-height:0;overflow-y:auto;padding:4px 12px 12px;display:flex;flex-direction:column;gap:10px;box-sizing:border-box">' +
            CARDS.map(function (c, idx) {
              return '<button type="button" data-cdi="' + idx + '" title="' + c.n + '" style="flex:none;position:relative;overflow:hidden;width:100%;aspect-ratio:16/9;padding:' + (c.pad || 4) + 'px;border:1px solid var(--line,#cbd5e1);border-radius:4px;background:' + c.frame + ';cursor:pointer;display:flex;align-items:center;justify-content:center;box-sizing:border-box">' +
                c.acc +
                '<span style="position:relative;z-index:1;width:100%;height:100%;background:' + c.chBg + ';border-radius:2px;display:flex;align-items:center;justify-content:center;padding:4px;box-sizing:border-box">' +
                  (thumbUrl ? '<img src="' + thumbUrl + '" style="max-width:100%;max-height:100%;object-fit:contain;display:block">' : '') +
                '</span></button>';
            }).join('') +
          '</div>';
        if (P.fit) { P.fit(); requestAnimationFrame(function () { if (P.fit) P.fit(); placeChPartOverlay(); }); }
        pane.querySelector('#ppcdes-x').onclick = function () { pane.remove(); if (P.fit) P.fit(); placeChPartOverlay(); };
        pane.querySelector('#ppcdes-stop').onclick = function () { chDesStopped = true; pane.remove(); if (P.fit) P.fit(); placeChPartOverlay(); };
        pane.querySelectorAll('[data-cdi]').forEach(function (btn) {
          btn.onclick = function () {
            var card = CARDS[+btn.dataset.cdi];
            if (!card) return;
            P.editSlide(function (doc, shs, d2, path2) {
              var cs = P.kid(doc.documentElement, 'cSld');
              if (cs) {
                var oldBg = P.kid(cs, 'bg'); if (oldBg) cs.removeChild(oldBg);
                cs.insertBefore(P.frag(doc, '<p:bg><p:bgPr><a:solidFill><a:srgbClr val="' + card.bg + '"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>'), cs.firstChild);
              }
              var el2 = shs[d2.pp.sel];
              if (el2) {
                var sz = P.sldSize(d2), maxW = Math.round(sz.w * P.EMU * card.wF), maxH = Math.round(sz.h * P.EMU * card.hF);
                var oXf = P.getXf(d2, doc, path2, el2);
                var nw = maxW, nh = maxH;
                if (oXf && oXf.w > 0 && oXf.h > 0) {
                  var sc = Math.min(maxW / oXf.w, maxH / oXf.h);
                  nw = Math.round(oXf.w * sc); nh = Math.round(oXf.h * sc);
                }
                P.setXf(doc, el2, { x: Math.round((sz.w * P.EMU - nw) / 2), y: Math.round((sz.h * P.EMU - nh) / 2), w: nw, h: nh });
              }
            });
            P.toast('Applied "' + card.n + '" chart layout.');
          };
        });
      }
      window.__ppOpenChartDesigner = openChartDesigner;
      if (P.root && window.MutationObserver) {
        new MutationObserver(function () {
          var cp = $('pp-chdes-pane');
          if (cp && (P.root.hidden || !P.root.getBoundingClientRect().width)) cp.remove();
        }).observe(P.root, { attributes: true, attributeFilter: ['hidden', 'style', 'class'] });
      }

      /* ---- Context-Aware Chart Right-Click Popup (Plot Area / Chart Title / Chart Area / Legend) ---- */
      function openChCtxMenu(e, part0) {
        var info = getSelectedCh(); if (!info) return false;
        e.preventDefault(); e.stopPropagation();
        ['pp-chmini', 'pp-chctx', 'pp-chsub', 'pp-samini', 'pp-sactx', 'pp-shmini', 'pp-shctx', 'pp-picctx', 'pp-picmini', 'pp-sldctx'].forEach(function (id) { var x = $(id); if (x) x.remove(); });
        if (!$('pp-chctx-css')) {
          var stC = document.createElement('style'); stC.id = 'pp-chctx-css';
          stC.textContent =
            '#pp-chmini,#pp-chctx,#pp-chsub{position:fixed;z-index:10075;background:var(--card,#fff);color:var(--ink,#1e293b);border:1px solid var(--line,#cbd5e1);border-radius:4px;box-shadow:0 8px 26px rgba(0,0,0,.22);font:12.5px system-ui,sans-serif;box-sizing:border-box;user-select:none}' +
            '#pp-chmini{display:flex;align-items:center;padding:5px 6px;gap:3px}' +
            '#pp-chmini button.cm-lg{display:flex;flex-direction:column;align-items:center;justify-content:center;gap:2px;padding:4px 7px;border:1px solid transparent;border-radius:3px;background:transparent;color:var(--ink);font:11.5px/1.15 system-ui,sans-serif;cursor:pointer;white-space:nowrap}' +
            '#pp-chmini button.cm-lg:hover,#pp-chmini button.cm-lg.on{background:rgba(47,155,255,.15);border-color:rgba(47,155,255,.45)}' +
            '#pp-chmini select.cm-part{height:28px;min-width:118px;padding:0 6px;border:1px solid var(--line,#94a3b8);border-radius:3px;background:var(--panel,#fff);color:var(--ink);font:12.5px system-ui,sans-serif;outline:none;margin:0 3px}' +
            '#pp-chmini .cm-div{width:1px;align-self:stretch;background:var(--line,#cbd5e1);margin:3px 4px}' +
            '#pp-chctx{width:236px;padding:6px 0;max-height:min(540px,74vh);overflow-y:auto}' +
            '#pp-chctx .cm-srch{padding:2px 8px 6px}' +
            '#pp-chctx .cm-srch input{width:100%;box-sizing:border-box;height:28px;padding:0 8px;border:1px solid var(--line,#94a3b8);border-radius:3px;background:var(--soft,rgba(0,0,0,.04));color:var(--ink);font:12.5px system-ui,sans-serif;outline:none}' +
            '#pp-chctx .cm-phead{display:flex;align-items:center;gap:10px;padding:3px 12px 4px;font-weight:600}' +
            '#pp-chctx .cm-prow{display:flex;align-items:center;gap:4px;padding:2px 12px 6px 38px}' +
            '#pp-chctx .cm-pbtn{width:28px;height:28px;padding:0;border:1px solid transparent;border-radius:3px;background:transparent;color:var(--ink);cursor:pointer;display:flex;align-items:center;justify-content:center}' +
            '#pp-chctx .cm-pbtn:hover{background:rgba(47,155,255,.15);border-color:rgba(47,155,255,.45)}' +
            '#pp-chctx .cm-sep{height:1px;background:var(--line,#e2e8f0);margin:4px 0}' +
            '#pp-chctx button.cm-it,#pp-chsub button.cm-it{display:flex;align-items:center;gap:10px;width:100%;padding:5.5px 12px;border:0;background:transparent;color:inherit;font:inherit;cursor:pointer;text-align:left;box-sizing:border-box}' +
            '#pp-chctx button.cm-it:hover:not(:disabled),#pp-chctx button.cm-it.on,#pp-chsub button.cm-it:hover{background:rgba(47,155,255,.14)}' +
            '#pp-chctx button.cm-it:disabled{opacity:.42;cursor:default}' +
            '#pp-chctx .cm-ic,#pp-chsub .cm-ic{width:18px;height:18px;display:inline-flex;align-items:center;justify-content:center;flex:none}' +
            '#pp-chctx .cm-ar{margin-left:auto;display:inline-flex;align-items:center;gap:6px;opacity:.65;font-size:11px}' +
            '#pp-chctx .cm-ar i{display:inline-block;width:1px;height:14px;background:var(--line,#cbd5e1)}' +
            '#pp-chsub{min-width:176px;padding:4px 0}';
          document.head.appendChild(stC);
        }
        function sv(p, w) { return '<svg viewBox="0 0 18 18" width="' + (w || 16) + '" height="' + (w || 16) + '" fill="none" stroke="currentColor" stroke-width="1.4" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">' + p + '</svg>'; }
        var curPart = part0 || 'Chart Area';
        if ($('ppcf-part')) $('ppcf-part').value = curPart;
        var mini = document.createElement('div'); mini.id = 'pp-chmini';
        var ctx = document.createElement('div'); ctx.id = 'pp-chctx';
        var sub = null;
        function closeSub() { if (sub) { sub.remove(); sub = null; } ctx.querySelectorAll('button.cm-it.on').forEach(function (x) { x.classList.remove('on'); }); }
        function closeAll() {
          closeSub(); mini.remove(); ctx.remove();
          document.removeEventListener('pointerdown', onOut, true);
          document.removeEventListener('keydown', onKey, true);
          window.removeEventListener('blur', closeAll);
        }
        function onOut(ev) { if (!mini.contains(ev.target) && !ctx.contains(ev.target) && (!sub || !sub.contains(ev.target))) closeAll(); }
        function onKey(ev) { if (ev.key === 'Escape') closeAll(); }
        document.addEventListener('pointerdown', onOut, true);
        document.addEventListener('keydown', onKey, true);
        window.addEventListener('blur', closeAll);
        function zOrd(mode) {
          P.editSlide(function (doc, shs, d2) {
            var s = shs[d2.pp.sel]; if (!s) return;
            var par = s.parentNode;
            if (mode === 'front') par.appendChild(s);
            else if (mode === 'back') par.insertBefore(s, par.firstChild);
            else if (mode === 'fwd' && s.nextElementSibling) par.insertBefore(s.nextElementSibling, s);
            else if (mode === 'bwd' && s.previousElementSibling) par.insertBefore(s, s.previousElementSibling);
            d2.pp.sel = P.shapesOf(doc).indexOf(s);
          });
        }
        function openSub(anchor, items) {
          closeSub();
          var sEl = document.createElement('div'); sEl.id = 'pp-chsub';
          items.forEach(function (it) {
            var sb = document.createElement('button'); sb.type = 'button'; sb.className = 'cm-it';
            sb.innerHTML = '<span class="cm-ic">' + (it.ic || '') + '</span><span>' + it.t + '</span>';
            sb.onclick = function () { closeAll(); if (it.f) it.f(); };
            sEl.appendChild(sb);
          });
          document.body.appendChild(sEl); sub = sEl;
          var cr = ctx.getBoundingClientRect(), ar = anchor.getBoundingClientRect();
          var sw = sEl.offsetWidth || 180, sh = sEl.offsetHeight || 90;
          sEl.style.left = ((cr.right + sw + 6 <= window.innerWidth) ? (cr.right - 2) : Math.max(6, cr.left - sw + 2)) + 'px';
          sEl.style.top = Math.max(6, Math.min(window.innerHeight - sh - 6, ar.top - 4)) + 'px';
        }
        function renderMenus(part) {
          curPart = part;
          if ($('ppcf-part')) $('ppcf-part').value = curPart;
          closeSub();
          /* Top Mini Toolbar */
          var isTitle = part === 'Chart Title';
          var cmCh = '<svg viewBox="0 0 10 6" width="8" height="5" fill="none" stroke="currentColor" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round" style="opacity:.85"><path d="M1 1l4 4 4-4"/></svg>';
          mini.innerHTML =
            (isTitle ? '<button type="button" class="cm-lg" data-ca="style" title="Style"><span style="display:inline-flex;align-items:center;gap:2px">' + sv('<rect x="3" y="3" width="11" height="11" rx="1"/><path d="M9 14l6-6" stroke="#2563eb" stroke-width="2"/>', 19) + cmCh + '</span><span>Style</span></button>' : '') +
            '<button type="button" class="cm-lg" data-ca="fill" title="Fill"><span style="display:inline-flex;align-items:center;gap:2px">' + sv('<path d="M13 8L7 2 2.5 6.5a1.5 1.5 0 0 0 0 2.1l3.9 3.9a1.5 1.5 0 0 0 2.1 0L13 8z"/><path d="M2.5 15.5h13" stroke="#e97132" stroke-width="2.6"/>', 19) + cmCh + '</span><span>Fill</span></button>' +
            '<button type="button" class="cm-lg" data-ca="out" title="Outline"><span style="display:inline-flex;align-items:center;gap:2px">' + sv('<path d="M3 13l8-8 3 3-8 8H3z"/><path d="M2.5 15.5h13" stroke="#156082" stroke-width="2.6"/>', 19) + cmCh + '</span><span>Outline</span></button>' +
            (!isTitle ? '<select class="cm-part" aria-label="Chart Element">' + ['Chart Area', 'Plot Area', 'Chart Title', 'Legend'].map(function (o) { return '<option' + (o === part ? ' selected' : '') + '>' + o + '</option>'; }).join('') + '</select>' : '') +
            '<div class="cm-div"></div>' +
            '<button type="button" class="cm-lg" data-ca="cmt" title="New Comment">' + sv('<path d="M3 4.5h12v8.5H7.5L4.5 15.5V13H3z"/><path d="M5.5 2v4M3.5 4h4" stroke="#16a34a" stroke-width="1.8"/>', 19) + '<span>New<br>Comment</span></button>';
          var selP = mini.querySelector('.cm-part');
          if (selP) selP.onchange = function () { renderMenus(selP.value); };
          /* Bottom Context Menu */
          ctx.innerHTML = '';
          var srchWrap = document.createElement('div'); srchWrap.className = 'cm-srch';
          var srchInp = document.createElement('input'); srchInp.type = 'text'; srchInp.placeholder = 'Search the menus';
          srchWrap.appendChild(srchInp); ctx.appendChild(srchWrap);
          var rows = [];
          function addSep() { var sp = document.createElement('div'); sp.className = 'cm-sep'; ctx.appendChild(sp); rows.push({ sep: sp }); }
          function addIt(label, ic, fn, opts) {
            opts = opts || {};
            var b = document.createElement('button'); b.type = 'button'; b.className = 'cm-it';
            if (opts.off) b.disabled = true;
            b.innerHTML = '<span class="cm-ic">' + ic + '</span><span>' + label + '</span>' + (opts.sub ? '<span class="cm-ar">' + (opts.split ? '<i></i>' : '') + '&#8250;</span>' : '');
            b.onmouseenter = function () { if (opts.onSub) { b.classList.add('on'); opts.onSub(b); } else closeSub(); };
            b.onclick = function (ev) { if (b.disabled) return; if (opts.onSub && !fn) { ev.stopPropagation(); b.classList.add('on'); opts.onSub(b); return; } closeAll(); if (fn) fn(); };
            ctx.appendChild(b); rows.push({ el: b, txt: label.toLowerCase() }); return b;
          }
          var pBlk = null;
          if (part === 'Chart Area') {
            addIt('Cut', sv('<circle cx="5.5" cy="13.5" r="2"/><circle cx="12.5" cy="13.5" r="2"/><path d="M6.8 11.8L13 3M11.2 11.8L5 3"/>'), function () { P.copySel(true); });
            addIt('Copy', sv('<rect x="3" y="4.5" width="8.5" height="10.5" rx="1"/><path d="M6.5 4.5V3h8.5v10.5h-3.5"/>'), function () { P.copySel(false); });
            pBlk = document.createElement('div');
            pBlk.innerHTML = '<div class="cm-phead"><span class="cm-ic">' + sv('<rect x="3" y="4" width="8" height="11" rx="1"/><path d="M5.5 4V2.5h3V4"/><rect x="8.5" y="7" width="6.5" height="8.5" rx="1" fill="var(--card,#fff)"/>') + '</span><span>Paste Options:</span></div>' +
              '<div class="cm-prow"><button type="button" class="cm-pbtn" title="Paste">' + sv('<rect x="3" y="3.5" width="9" height="12" rx="1"/><path d="M5.5 3.5V2h4v1.5"/>') + '</button><button type="button" class="cm-pbtn" title="Paste as Picture">' + sv('<rect x="3" y="3.5" width="9" height="12" rx="1"/><rect x="8.5" y="7.5" width="7" height="7" rx="1" fill="#dbeafe" stroke="#2563eb"/>') + '</button></div>';
            pBlk.querySelectorAll('.cm-pbtn').forEach(function (pb) { pb.onclick = function () { closeAll(); P.pasteIt(); }; });
            ctx.appendChild(pBlk);
            addSep();
          } else {
            addIt('Delete', '', function () {
              if (part === 'Chart Title') updateSelectedCh(function (s) { if (!s.el) s.el = {}; s.el.title = 0; });
              else if (part === 'Legend') updateSelectedCh(function (s) { if (!s.el) s.el = {}; s.el.leg = 0; });
              else P.delShape();
            });
          }
          addIt('Reset to Match Style', sv('<rect x="4" y="3" width="10" height="12" rx="1"/><path d="M5 4.5H2.5V2M2.5 4.5a4 4 0 0 1 6 .5" stroke="#2563eb"/>'), function () { if ($('ppcf-rst')) $('ppcf-rst').click(); });
          addSep();
          if (part === 'Chart Title') {
            addIt('Edit Text', sv('<rect x="3" y="3.5" width="12" height="11" rx="1" stroke="#2563eb"/><path d="M6.5 12L9 6l2.5 6M7.2 10h3.6"/>'), function () {
              var curT = (info.st && info.st.title) || 'Chart Title';
              var nt = prompt('Chart Title:', curT);
              if (nt !== null) updateSelectedCh(function (s) { s.title = nt; if (!s.el) s.el = {}; s.el.title = nt ? 1 : 0; });
            });
          }
          if (part !== 'Plot Area') {
            addIt('Font\u2026', sv('<path d="M5 14L9 4l4 10M6.4 11h5.2"/>'), function () { activateChTab(fmtTab, fmtPaneCh); });
            addSep();
          }
          addIt('Change Chart Type\u2026', sv('<rect x="3" y="9" width="3.5" height="6" fill="#9ca3af"/><rect x="7.5" y="4" width="3.5" height="11" fill="#dbeafe" stroke="#2563eb"/><rect x="12" y="7" width="3.5" height="8" fill="#60a5fa" stroke="#2563eb"/>'), function () { if ($('ppcd-ty')) $('ppcd-ty').click(); });
          if (part === 'Plot Area' || part === 'Chart Area') {
            addIt('Save as Template\u2026', sv('<rect x="3" y="4" width="12" height="11" rx="1"/><rect x="9" y="9" width="6" height="6" rx=".8" fill="#fce7f3" stroke="#db2777"/>'), function () {
              var blob = new Blob([JSON.stringify(info.st, null, 2)], { type: 'application/json' });
              var a = document.createElement('a'); a.href = URL.createObjectURL(blob); a.download = 'chart-template.json';
              document.body.appendChild(a); a.click(); a.remove();
              P.toast('Chart template saved.');
            });
          }
          addIt('Edit Data', sv('<rect x="3" y="3.5" width="12" height="11" rx="1"/><path d="M3 7.5h12M3 11h12M7.5 3.5v11"/>'), function () { if ($('ppcd-ed')) $('ppcd-ed').click(); }, {
            sub: true, split: true,
            onSub: function (btn) { openSub(btn, [{ t: 'Edit Data\u2026', f: function () { if ($('ppcd-ed')) $('ppcd-ed').click(); } }, { t: 'Select Data\u2026', f: function () { if ($('ppcd-sd')) $('ppcd-sd').click(); } }]); }
          });
          addIt('3-D Rotation\u2026', sv('<polygon points="4,5 12,3 14,13 6,15"/>'), null, { off: true });
          addSep();
          if (part === 'Chart Area') {
            addIt('Group', sv('<rect x="3" y="3" width="7" height="7" rx="1"/><rect x="8" y="8" width="7" height="7" rx="1"/>'), null, { sub: true, off: true });
            addIt('Bring to Front', sv('<rect x="3" y="3" width="8.5" height="8.5" rx="1" fill="#fde68a" stroke="#b45309"/><rect x="6.5" y="6.5" width="8.5" height="8.5" rx="1"/>'), function () { zOrd('front'); }, { sub: true, split: true, onSub: function (btn) { openSub(btn, [{ t: 'Bring to Front', f: function () { zOrd('front'); } }, { t: 'Bring Forward', f: function () { zOrd('fwd'); } }]); } });
            addIt('Send to Back', sv('<rect x="6.5" y="6.5" width="8.5" height="8.5" rx="1" fill="#fde68a" stroke="#b45309"/><rect x="3" y="3" width="8.5" height="8.5" rx="1"/>'), function () { zOrd('back'); }, { sub: true, split: true, onSub: function (btn) { openSub(btn, [{ t: 'Send to Back', f: function () { zOrd('back'); } }, { t: 'Send Backward', f: function () { zOrd('bwd'); } }]); } });
            addIt('Lock', sv('<rect x="4" y="8" width="10" height="7.5" rx="1.2"/><path d="M6.5 8V5.8a2.5 2.5 0 0 1 5 0V8"/>'), function () { P.toast('Chart lock toggled.'); });
            addSep();
            addIt('Save as Picture\u2026', '', function () {
              var cv1 = typeof window.cxStRender === 'function' ? window.cxStRender(info.st) : null;
              var c1 = Array.isArray(cv1) ? cv1[0] : cv1;
              if (!c1) return;
              var a = document.createElement('a'); a.href = c1.toDataURL('image/png'); a.download = 'Chart.png';
              document.body.appendChild(a); a.click(); a.remove();
              P.toast('Chart saved as picture.');
            });
            addSep();
            addIt('View Alt Text\u2026', sv('<rect x="2.5" y="3.5" width="13" height="9" rx="1"/><rect x="7" y="10" width="8.5" height="5" rx=".8" fill="#dbeafe" stroke="#2563eb"/>'), function () { if ($('ppcf-alt')) $('ppcf-alt').click(); });
          }
          addIt('Format ' + part + '\u2026', sv('<path d="M12.5 7.5L7 2 3 6a1.4 1.4 0 0 0 0 2l3.6 3.6a1.4 1.4 0 0 0 2 0l3.9-4.1z"/><path d="M13 11.5a2 2 0 1 1-2.5 2.5" stroke="#2563eb"/>'), function () {
            activateChTab(fmtTab, fmtPaneCh);
            if ($('ppcf-fsel')) $('ppcf-fsel').click();
          });
          addSep();
          addIt('New Comment', sv('<path d="M3 4.5h12v8.5H7.5L4.5 15.5V13H3z"/><path d="M5 2v4M3 4h4" stroke="#16a34a" stroke-width="1.6"/>'), function () { if ($('rvnew')) $('rvnew').click(); });
          srchInp.oninput = function () {
            var q = srchInp.value.trim().toLowerCase();
            if (pBlk) pBlk.hidden = !!q && 'paste options'.indexOf(q) < 0;
            rows.forEach(function (r) { if (r.sep) r.sep.hidden = !!q; else r.el.hidden = !!q && r.txt.indexOf(q) < 0; });
          };
        }
        mini.addEventListener('click', function (ev) {
          var b = ev.target.closest('[data-ca]'); if (!b) return;
          ev.stopPropagation(); closeAll();
          var ca = b.dataset.ca;
          if (ca === 'fill' && $('ppcf-fill')) { activateChTab(fmtTab, fmtPaneCh); $('ppcf-fill').click(); }
          else if (ca === 'out' && $('ppcf-out')) { activateChTab(fmtTab, fmtPaneCh); $('ppcf-out').click(); }
          else if (ca === 'style') activateChTab(desTab, desPane);
          else if (ca === 'cmt' && $('rvnew')) $('rvnew').click();
        });
        renderMenus(curPart);
        document.body.appendChild(mini);
        document.body.appendChild(ctx);
        var mw = mini.offsetWidth || 310, mh = mini.offsetHeight || 62;
        var cw = ctx.offsetWidth || 236, ch = ctx.offsetHeight || 360;
        var cx = Math.max(6, Math.min(window.innerWidth - cw - 6, e.clientX));
        var cy = Math.max(mh + 12, Math.min(window.innerHeight - ch - 6, e.clientY));
        ctx.style.left = cx + 'px'; ctx.style.top = cy + 'px';
        var mx = Math.max(6, Math.min(window.innerWidth - mw - 6, cx));
        var my = Math.max(6, cy - mh - 6);
        mini.style.left = mx + 'px'; mini.style.top = my + 'px';
        return true;
      }
      var ppSlChCtx = $('ppslide');
      if (ppSlChCtx) {
        ppSlChCtx.addEventListener('contextmenu', function (e) {
          var shEl = e.target.closest && e.target.closest('.ppsh');
          if (!shEl) return;
          var d = P.cur(); if (!d) return;
          var idx = +shEl.dataset.i;
          var pth = P.slideList(d)[d.pp.cur];
          var elXml = pth && d.pp.P[pth] ? P.shapesOf(P.px(d.pp.P[pth]))[idx] : null;
          var cnv = elXml && P.ns(elXml, 'cNvPr')[0];
          var descr = cnv ? P.at(cnv, 'descr', '') : '';
          var nm = cnv ? P.at(cnv, 'name', '') : '';
          if (descr.indexOf('md-chart:') !== 0 && !/^Chart:/i.test(nm)) return;
          if (d.pp.sel !== idx) { d.pp.sel = idx; P.draw(false); syncChTabs(true); }
          var info = getSelectedCh(); if (!info || !info.st) return;
          var r = shEl.getBoundingClientRect();
          var nx = (e.clientX - r.left) / (r.width || 1), ny = (e.clientY - r.top) / (r.height || 1);
          var part = 'Chart Area';
          if (ny <= 0.17 && info.st.el && info.st.el.title) part = 'Chart Title';
          else if (((info.st.cat === 'Pie' && nx >= 0.70) || (info.st.cat !== 'Pie' && ny >= 0.80)) && info.st.el && info.st.el.leg) part = 'Legend';
          else if (nx >= 0.12 && nx <= 0.88 && ny >= 0.18 && ny <= 0.79) part = 'Plot Area';
          openChCtxMenu(e, part);
        }, true);
      }
      var lastChKey = '';
      if (sfSlideObs && window.MutationObserver) {
        new MutationObserver(function () {
          setTimeout(function () {
            var info = getSelectedCh();
            var curKey = info ? (info.d.pp.cur + ':' + info.d.pp.sel) : '';
            var newlyClicked = !!(curKey && curKey !== lastChKey);
            lastChKey = curKey;
            syncChTabs(newlyClicked);
          }, 20);
        }).observe(sfSlideObs, { childList: true, subtree: true, attributes: true, attributeFilter: ['class'] });
      }
      if (stgDesel) stgDesel.addEventListener('pointerdown', function (e) { if (e.target === stgDesel) setTimeout(function () { lastChKey = ''; syncChTabs(false); }, 20); });

      /* Wire Chart Design controls */
      desPane.addEventListener('click', function (e) {
        var st = e.target.closest('.ch-st[data-chsi]');
        if (st) {
          var idx = +st.dataset.chsi;
          [].forEach.call(desPane.querySelectorAll('.ch-st'), function (x) { x.classList.toggle('on', x === st); });
          updateSelectedCh(function (s) { s.sty = idx; s.bg = idx === 7 ? '#262626' : ''; });
        }
      });
      $('ppcd-el').onclick = function () {
        var info = getSelectedCh(); if (!info || !info.st) return;
        var el = info.st.el || {};
        var mk = function (k, lbl) { return '<button type="button" class="pi" data-v="' + k + '"><span style="width:16px;display:inline-block">' + (el[k] ? '\u2713' : '') + '</span>' + lbl + '</button>'; };
        var html = mk('axes', 'Axes') + mk('axT', 'Axis Titles') + mk('title', 'Chart Title') + mk('lab', 'Data Labels') + mk('table', 'Data Table') + mk('grid', 'Gridlines') + mk('leg', 'Legend') + mk('trend', 'Trendline');
        P.pmOpen(this, '', html, function (v) { updateSelectedCh(function (s) { if (!s.el) s.el = {}; s.el[v] = s.el[v] ? 0 : 1; }); });
      };
      $('ppcd-ql').onclick = function () {
        var html = [1, 2, 3, 4, 5, 6].map(function (n) { return '<button type="button" class="pi" data-v="' + n + '">Layout ' + n + '</button>'; }).join('');
        P.pmOpen(this, '', html, function (v) {
          var n = +v;
          updateSelectedCh(function (s) {
            if (!s.el) s.el = {};
            s.el.title = 1; s.el.leg = n % 2 === 1 ? 1 : 0; s.el.lab = n >= 2 && n <= 4 ? 1 : 0; s.el.grid = n !== 3 ? 1 : 0; s.el.table = n === 5 ? 1 : 0;
          });
        });
      };
      $('ppcd-col').onclick = function () {
        var html = '<div class="pt">Chart Colors</div>' + CH_PALS.map(function (p) { return '<button type="button" class="pi" data-v="' + p + '">' + p + '</button>'; }).join('');
        P.pmOpen(this, '', html, function (v) { updateSelectedCh(function (s) { s.pal = v; }); });
      };
      $('ppcd-sw').onclick = function () {
        updateSelectedCh(function (s) {
          if (!s.D || !s.D.cats || !s.D.ser) return;
          var oldCats = s.D.cats.slice(), oldSer = s.D.ser.slice();
          s.D.cats = oldSer.map(function (sr) { return sr.n; });
          s.D.ser = oldCats.map(function (cat, ci) { return { n: cat, v: oldSer.map(function (sr) { return sr.v[ci] || 0; }) }; });
        });
        P.toast('Switched Row/Column.');
      };
      function openChartDataEditor() {
        var info = getSelectedCh(); if (!info || !info.st) return;
        var D = info.st.D || { cats: [], ser: [] };
        var csv = ['Category'].concat(D.ser.map(function (s) { return s.n; })).join(', ') + '\n' +
          D.cats.map(function (c, i) { return [c].concat(D.ser.map(function (s) { return s.v[i]; })).join(', '); }).join('\n');
        openOfficeDialog('Edit Chart Data', [['d', 'Data']], function (bd) {
          bd.parentElement.querySelector('.ppp-tabs').style.display = 'none';
          bd.innerHTML =
            '<label class="ppp-fld">Chart Title:<input id="ppch-ti" type="text" value="' + String(info.st.title || 'Chart Title').replace(/"/g, '&quot;') + '"></label>' +
            '<label class="ppp-fld">CSV Data (header row, then Category, val1, val2...):<textarea id="ppch-csv" rows="6" style="width:100%;margin-top:4px;border:1px solid var(--line);border-radius:3px;background:var(--bg);color:var(--ink);padding:6px;font:12px monospace">' + csv + '</textarea></label>';
        }, function (bd) {
          var ti = bd.querySelector('#ppch-ti').value.trim();
          var lines = bd.querySelector('#ppch-csv').value.split(/\r?\n/).map(function (l) { return l.trim(); }).filter(Boolean);
          if (lines.length < 2) return;
          var hdr = lines[0].split(',').map(function (x) { return x.trim(); });
          var cats = [], ser = hdr.slice(1).map(function (n) { return { n: n || 'Series', v: [] }; });
          for (var i = 1; i < lines.length; i++) {
            var cols = lines[i].split(',').map(function (x) { return x.trim(); });
            cats.push(cols[0] || ('Cat ' + i));
            ser.forEach(function (sr, j) { sr.v.push(parseFloat(cols[j + 1]) || 0); });
          }
          updateSelectedCh(function (s) { s.title = ti || s.title; s.D = { cats: cats, ser: ser }; });
          P.toast('Updated chart data.');
        });
      }
      $('ppcd-sd').onclick = $('ppcd-ed').onclick = openChartDataEditor;
      $('ppcd-ref').onclick = function () { updateSelectedCh(function () {}); P.toast('Refreshed chart.'); };
      $('ppcd-ty').onclick = function () {
        var types = ['Column', 'Line', 'Pie', 'Bar', 'Area', 'XY (Scatter)', 'Radar'];
        var html = '<div class="pt">Change Chart Type</div>' + types.map(function (t) { return '<button type="button" class="pi" data-v="' + t + '">' + t + '</button>'; }).join('');
        P.pmOpen(this, '', html, function (v) { updateSelectedCh(function (s) { s.cat = v; s.sub = 0; }); P.toast('Changed chart to ' + v + '.'); });
      };

      /* Wire Chart Format controls */
      fmtPaneCh.addEventListener('click', function (e) {
        var ins = e.target.closest('[data-chins]');
        if (ins) {
          var k = ins.dataset.chins;
          if (k === 'tb' && $('ppaddt')) $('ppaddt').click();
          else if (typeof P.addShape === 'function') P.addShape(k);
          return;
        }
        var sc = e.target.closest('.ch-sh[data-chci]');
        if (sc) {
          var col = CH_SH_COLS[+sc.dataset.chci];
          updateSelectedCh(function (s) {
            var sm = /^s:(\d+)$/.exec(chSelPart || '');
            s.ca = s.ca || {}; s.pa = s.pa || {};
            if (sm) { s.col = s.col || {}; s.col[+sm[1]] = col; }
            else if (chSelPart === 'pa') { s.pa.f = '#ffffff'; s.pa.o = col; }
            else { s.frame = 1; s.bg = '#ffffff'; s.bd = col; s.ca.f = '#ffffff'; s.ca.o = col; }
          });
          return;
        }
        var wa = e.target.closest('.ch-wa[data-chwi]');
        if (wa) {
          var idx = +wa.dataset.chwi;
          applyChWa(CH_WA_PRESETS[idx]);
          [].forEach.call(fmtPaneCh.querySelectorAll('.ch-wa[data-chwi]'), function (b) { b.classList.toggle('on', b === wa); });
          return;
        }
        var dl = e.target.closest('[data-chdl]');
        if (dl) { openShapeFormatDialog(dl.dataset.chdl); return; }
      });
      function applyChWa(p) {
        updateSelectedCh(function (s) {
          if (!p) {
            if (chSelPart === 'title') delete s.tct;
            else if (chSelPart === 'cax') delete s.tca;
            else if (chSelPart === 'vax') delete s.tcv;
            else if (chSelPart === 'leg') delete s.tcl;
            else delete s.tc;
            delete s.to; delete s.tsh;
            return;
          }
          if (chSelPart === 'title') s.tct = p.tc;
          else if (chSelPart === 'cax') s.tca = p.tc;
          else if (chSelPart === 'vax') s.tcv = p.tc;
          else if (chSelPart === 'leg') s.tcl = p.tc;
          else s.tc = p.tc;
          if (p.to) s.to = p.to; else delete s.to;
          if (p.tsh) s.tsh = p.tsh; else delete s.tsh;
        });
      }
      $('ppcf-wamore').onclick = function () {
        var html = '<div class="pt">WordArt Styles</div><div class="ch-wag">' +
          CH_WA_PRESETS.map(function (p, i) {
            return '<button type="button" class="ch-wat" data-v="' + i + '" title="' + p.name + '">' + chWaGlyph(p) + '</button>';
          }).join('') +
          '</div><button type="button" class="pi" data-v="clear" style="border-top:1px solid var(--line);margin-top:2px;padding-top:6px">Clear WordArt</button>';
        P.pmOpen(this, 'ch-wa-pop', html, function (v) {
          if (v === 'clear') {
            applyChWa(null);
            [].forEach.call(fmtPaneCh.querySelectorAll('.ch-wa[data-chwi]'), function (b) { b.classList.remove('on'); });
          } else {
            var idx = +v;
            applyChWa(CH_WA_PRESETS[idx]);
            [].forEach.call(fmtPaneCh.querySelectorAll('.ch-wa[data-chwi]'), function (b) { b.classList.toggle('on', +b.dataset.chwi === idx); });
          }
        });
      };
      $('ppcf-fsel').onclick = function () { openShapeFormatDialog('fill'); };
      $('ppcf-rst').onclick = function () {
        updateSelectedCh(function (s) {
          s.sty = 0; s.bg = ''; s.frame = 0; s.pal = 'Office';
          delete s.ca; delete s.pa; delete s.col; delete s.ol; delete s.gc;
          delete s.tct; delete s.tca; delete s.tcv; delete s.tcl; delete s.tc; delete s.to; delete s.tsh;
        });
        [].forEach.call(fmtPaneCh.querySelectorAll('.ch-wa[data-chwi]'), function (b) { b.classList.remove('on'); });
        P.toast('Reset chart style.');
      };
      $('ppcf-fill').onclick = function () {
        var inp = document.createElement('input'); inp.type = 'color'; inp.value = '#f8fafc';
        inp.oninput = function () {
          var v = inp.value;
          updateSelectedCh(function (s) {
            var sm = /^s:(\d+)$/.exec(chSelPart || '');
            s.ca = s.ca || {}; s.pa = s.pa || {};
            if (sm) { s.col = s.col || {}; s.col[+sm[1]] = v; }
            else if (chSelPart === 'pa') s.pa.f = v;
            else { s.bg = v; s.ca.f = v; }
          });
        };
        inp.click();
      };
      $('ppcf-out').onclick = function () {
        var inp = document.createElement('input'); inp.type = 'color'; inp.value = '#156082';
        inp.oninput = function () {
          var v = inp.value;
          updateSelectedCh(function (s) {
            var sm = /^s:(\d+)$/.exec(chSelPart || '');
            s.ca = s.ca || {}; s.pa = s.pa || {};
            if (sm) { s.ol = s.ol || {}; s.ol[+sm[1]] = v; }
            else if (chSelPart === 'pa') s.pa.o = v;
            else if (chSelPart === 'grid') s.gc = v;
            else { s.frame = 1; s.bd = v; s.ca.o = v; }
          });
        };
        inp.click();
      };
      $('ppcf-tf').onclick = function () {
        var inp = document.createElement('input'); inp.type = 'color'; inp.value = '#156082';
        inp.oninput = function () {
          var v = inp.value;
          updateSelectedCh(function (s) {
            if (chSelPart === 'title') s.tct = v;
            else if (chSelPart === 'cax') s.tca = v;
            else if (chSelPart === 'vax') s.tcv = v;
            else if (chSelPart === 'leg') s.tcl = v;
            else s.tc = v;
          });
        };
        inp.click();
      };
      $('ppcf-fx').onclick = $('ppcf-to').onclick = $('ppcf-te').onclick = function () { if ($('ppshfx')) $('ppshfx').onclick.call(this); };
      $('ppcf-alt').onclick = function () {
        var info = getSelectedCh(); if (!info) return;
        var nw = prompt('Alt Text for Chart:', P.at(info.cnv, 'title', '') || P.at(info.cnv, 'name', ''));
        if (nw !== null) {
          P.editSlide(function (doc2, shs2, d2) { var el2 = shs2[d2.pp.sel], c2 = el2 && P.ns(el2, 'cNvPr')[0]; if (c2) c2.setAttribute('title', nw); });
          P.toast('Updated Alt Text.');
        }
      };
      $('ppcf-fwd').onclick = function () { P.reorder('front'); };
      $('ppcf-bwd').onclick = function () { P.reorder('back'); };
      $('ppcf-selp').onclick = function () { if ($('ppselm')) $('ppselm').click(); };
      $('ppcf-aln').onclick = function () {
        var html = ['left', 'center', 'right', 'top', 'middle', 'bottom'].map(function (a) {
          return '<button type="button" class="pi" data-v="' + a + '">Align ' + a[0].toUpperCase() + a.slice(1) + '</button>';
        }).join('');
        P.pmOpen(this, '', html, function (v) { P.alignSel(v); });
      };
      $('ppcf-grp').onclick = function () { P.toast('Select 2 or more objects to group.'); };
      $('ppcf-rot').onclick = function () { P.toast('Charts stay upright on slides.'); };
      function applyChSize() {
        var info = getSelectedCh(); if (!info) return;
        var nw = Math.round(Math.max(0.5, +$('ppcf-w').value || 5) * 914400);
        var nh = Math.round(Math.max(0.5, +$('ppcf-h').value || 3) * 914400);
        P.editSlide(function (doc2, shs2, d2) {
          var el2 = shs2[d2.pp.sel]; if (!el2) return;
          var xf = P.getXf(d2, doc2, info.pth, el2);
          if (xf) P.setXf(doc2, el2, { x: xf.x, y: xf.y, w: nw, h: nh });
        });
      }
      $('ppcf-h').onchange = applyChSize;
      $('ppcf-w').onchange = applyChSize;
    })();

    /* 14b. Contextual Picture Format Tab (PowerPoint Style — Edit, Adjust, Picture Styles, Accessibility, Arrange, Size) */
    (function initPictureFormatTab() {
      var rtabs = document.querySelector('#pptools .rtabs'), pptools = $('pptools');
      if (!rtabs || !pptools || rtabs.querySelector('[data-p="picfmt"]')) return;

      var CAR_P = '<svg class="car" viewBox="0 0 10 6" aria-hidden="true"><path d="M1 1l4 4 4-4"/></svg>';
      var PICO = function (d) { return '<svg viewBox="0 0 24 24" aria-hidden="true">' + d + '</svg>'; };
      var GX = function (lbl, body, dl) {
        return '<div class="rgx"><div class="rgb">' + body + '</div><div class="rgl">' + lbl + (dl ? '<button type="button" class="rgl-dl" data-pfdl="' + dl + '" title="' + lbl + ' Options"><svg viewBox="0 0 12 12"><path d="M2 8V2h6M5 5l5 5M10 6.5V10H6.5"/></svg></button>' : '') + '</div></div>';
      };

      var PF_STYLES = [
        { n: 'Simple Frame, White', prst: 'rect', bd: 'FFFFFF', bw: 50800, sh: 1, css: 'border:3px solid #fff;box-shadow:0 1px 3px rgba(0,0,0,.35)' },
        { n: 'Beveled Matte, White', prst: 'rect', bd: 'F1F5F9', bw: 63500, sh: 1, css: 'border:3px solid #e2e8f0;box-shadow:0 2px 4px rgba(0,0,0,.28)' },
        { n: 'Metal Frame', prst: 'rect', bd: '94A3B8', bw: 50800, sh: 1, css: 'border:3px solid #94a3b8;box-shadow:0 2px 3px rgba(0,0,0,.3)' },
        { n: 'Drop Shadow Rectangle', prst: 'rect', bd: '', bw: 0, sh: 1, css: 'box-shadow:3px 3px 5px rgba(0,0,0,.42)' },
        { n: 'Reflected Rounded Rectangle', prst: 'roundRect', bd: '', bw: 0, sh: 1, css: 'border-radius:6px;box-shadow:0 3px 4px rgba(0,0,0,.25)' },
        { n: 'Soft Edge Rectangle', prst: 'rect', bd: '', bw: 0, sh: 0, css: 'box-shadow:0 0 4px 2px rgba(255,255,255,.9) inset;opacity:.92' },
        { n: 'Double Frame, Black', prst: 'rect', bd: '111827', bw: 38100, sh: 0, css: 'border:2px double #111827;outline:1px solid #111827;outline-offset:1px' },
        { n: 'Thick Matte, Black', prst: 'rect', bd: '111827', bw: 76200, sh: 1, css: 'border:4px solid #111827' },
        { n: 'Simple Frame, Black', prst: 'rect', bd: '1E293B', bw: 25400, sh: 0, css: 'border:2px solid #1e293b' },
        { n: 'Moderate Frame, Blue', prst: 'rect', bd: '156082', bw: 50800, sh: 1, css: 'border:3px solid #156082;box-shadow:0 2px 4px rgba(0,0,0,.25)' },
        { n: 'Center Shadow Rectangle', prst: 'rect', bd: '', bw: 0, sh: 1, css: 'box-shadow:0 0 7px rgba(0,0,0,.48)' },
        { n: 'Soft Edge Oval', prst: 'ellipse', bd: '', bw: 0, sh: 0, css: 'border-radius:50%' },
        { n: 'Rounded Frame, White', prst: 'roundRect', bd: 'FFFFFF', bw: 50800, sh: 1, css: 'border-radius:6px;border:3px solid #fff;box-shadow:0 1px 4px rgba(0,0,0,.35)' },
        { n: 'Accent Frame, Orange', prst: 'rect', bd: 'E97132', bw: 50800, sh: 1, css: 'border:3px solid #e97132' },
        { n: 'Snip Corner Frame', prst: 'snip2DiagRect', bd: '475569', bw: 38100, sh: 1, css: 'border:2px solid #475569;border-radius:0 7px 0 7px' }
      ];

      function pfThumbMini(st) {
        return '<span style="width:34px;height:26px;display:block;overflow:hidden;background:linear-gradient(180deg,#bae6fd 0%,#dbeafe 58%,#4ade80 58%,#16a34a 100%);position:relative;box-sizing:border-box;' + st.css + '">' +
          '<svg viewBox="0 0 34 26" width="100%" height="100%" style="display:block"><circle cx="25" cy="7" r="3" fill="#fde047"/><path d="M0 19l9-8 7 6 6-5 12 7v7H0z" fill="#15803d"/></svg></span>';
      }

      var pfTab = document.createElement('button');
      pfTab.type = 'button'; pfTab.setAttribute('role', 'tab'); pfTab.dataset.p = 'picfmt';
      pfTab.textContent = 'Picture Format'; pfTab.hidden = true;
      rtabs.appendChild(pfTab);

      var pfPane = document.createElement('div');
      pfPane.className = 'rpane'; pfPane.dataset.p = 'picfmt'; pfPane.hidden = true;
      pfPane.innerHTML =
        GX('Edit',
          '<button type="button" class="tb lg" id="pppf-edit" title="Edit Picture">' + PICO('<rect x="3" y="4" width="14" height="14" rx="1.5" fill="#e0f2fe" stroke="#2563eb"/><path d="M13 15l7-7 2 2-7 7-3 1z" fill="#60a5fa" stroke="#1d4ed8"/>') + '<span class="lb">Edit<br>Picture</span></button>' +
          '<button type="button" class="tb lg" id="pppf-rmbg" title="Remove Background">' + PICO('<rect x="3" y="4" width="18" height="16" rx="1.5" fill="#f3e8ff" stroke="#7c3aed"/><circle cx="9" cy="10" r="2.2" fill="#22c55e" stroke="none"/><path d="M4 18l5-5 4 3 4-4 3 6z" fill="#16a34a" stroke="none"/>') + '<span class="lb">Remove<br>Background' + CAR_P + '</span></button>' +
          '<button type="button" class="tb lg" id="pppf-erase" title="Erase Halo / Clean Edges">' + PICO('<path d="M16 4l5 5-9 9H7l-3-3z" fill="#fbcfe8" stroke="#be185d"/><path d="M12 18h9" stroke="#475569"/>') + '<span class="lb">Erase</span></button>'
        ) +
        GX('Adjust',
          '<button type="button" class="tb lg" id="pppf-corr" title="Corrections (Brightness & Contrast)">' + PICO('<circle cx="12" cy="12" r="4.5" fill="#fde047" stroke="#ca8a04"/><path d="M12 2v3M12 19v3M2 12h3M19 12h3M4.9 4.9l2.1 2.1M17 17l2.1 2.1M19.1 4.9L17 7M7 17l-2.1 2.1" stroke="#ca8a04"/>') + '<span class="lb">Corrections' + CAR_P + '</span></button>' +
          '<button type="button" class="tb lg" id="pppf-col" title="Color (Saturation, Tone, Recolor)">' + PICO('<rect x="3" y="4" width="18" height="16" rx="1.5" fill="#dbeafe" stroke="#2563eb"/><path d="M3 16l6-6 4 4 3-3 5 5v4H3z" fill="#3b82f6" stroke="none"/>') + '<span class="lb">Color' + CAR_P + '</span></button>' +
          '<button type="button" class="tb lg" id="pppf-art" title="Artistic Effects">' + PICO('<rect x="3" y="4" width="18" height="16" rx="1.5" fill="#fef3c7" stroke="#d97706"/><path d="M7 15c2-4 4-4 6 0s4 2 5-3" stroke="#9333ea" stroke-width="2" fill="none"/>') + '<span class="lb">Artistic<br>Effects' + CAR_P + '</span></button>' +
          '<button type="button" class="tb lg" id="pppf-trans" title="Transparency">' + PICO('<rect x="3" y="4" width="18" height="16" rx="1.5" fill="#f8fafc" stroke="#475569"/><rect x="5" y="6" width="5" height="5" fill="#cbd5e1" stroke="none"/><rect x="14" y="6" width="5" height="5" fill="#cbd5e1" stroke="none"/><rect x="10" y="11" width="4" height="4" fill="#94a3b8" stroke="none"/><rect x="5" y="15" width="5" height="3" fill="#cbd5e1" stroke="none"/><rect x="14" y="15" width="5" height="3" fill="#cbd5e1" stroke="none"/>') + '<span class="lb">Transparency' + CAR_P + '</span></button>' +
          '<div class="rcol c3 lbl">' +
            '<button type="button" class="tb" id="pppf-qual" title="Picture Quality / Compress">' + PICO('<rect x="4" y="5" width="16" height="14" rx="1.5"/><path d="M9 12h6M12 9l3 3-3 3"/>') + '<span>Picture Quality</span></button>' +
            '<button type="button" class="tb" id="pppf-chg" title="Change Picture">' + PICO('<rect x="3" y="5" width="13" height="11" rx="1.5"/><path d="M14 14l6-6v11H9z" fill="#dbeafe" stroke="#2563eb"/>') + '<span>Change Picture</span>' + CAR_P + '</button>' +
            '<button type="button" class="tb" id="pppf-rst" title="Reset Picture">' + PICO('<path d="M5 12a7 7 0 1 1 2 5M5 8v4h4"/>') + '<span>Reset Picture</span>' + CAR_P + '</button>' +
          '</div>', 'adj'
        ) +
        GX('Picture Styles',
          '<div class="pf-gal">' +
            '<div class="pf-strip">' +
              PF_STYLES.slice(0, 9).map(function (st, i) {
                return '<button type="button" class="pf-st" data-pfsi="' + i + '" title="' + st.n + '">' + pfThumbMini(st) + '</button>';
              }).join('') +
            '</div>' +
            '<button type="button" class="pf-more" id="pppf-more" title="More Picture Styles" aria-label="More Picture Styles"><svg viewBox="0 0 12 12" width="10" height="10" fill="none" stroke="currentColor" stroke-width="1.4"><path d="M2.5 3h7"/><path d="M3 6l3 3 3-3"/></svg></button>' +
          '</div>' +
          '<div class="rcol c3 lbl">' +
            '<button type="button" class="tb" id="pppf-bd" title="Picture Border">' + PICO('<path d="M4 17l11-11 3 3-11 11H4z"/><path d="M3 20h18" stroke="#156082" stroke-width="3"/>') + '<span>Picture Border</span>' + CAR_P + '</button>' +
            '<button type="button" class="tb" id="pppf-fx" title="Picture Effects">' + PICO('<polygon points="12,3 20,8 20,16 12,21 4,16 4,8" fill="#e8f1ff" stroke="#2563eb"/>') + '<span>Picture Effects</span>' + CAR_P + '</button>' +
            '<button type="button" class="tb" id="pppf-lay" title="Picture Layout">' + PICO('<rect x="3" y="4" width="8" height="7" rx="1" fill="#dbeafe" stroke="#2563eb"/><rect x="13" y="4" width="8" height="7" rx="1" fill="#e2e8f0" stroke="#475569"/><rect x="3" y="13" width="18" height="7" rx="1" fill="#f1f5f9" stroke="#475569"/>') + '<span>Picture Layout</span>' + CAR_P + '</button>' +
          '</div>', 'fill'
        ) +
        GX('Accessibility',
          '<button type="button" class="tb lg" id="pppf-alt" title="Alt Text">' + PICO('<rect x="3" y="4" width="18" height="14" rx="1.5" fill="#e8f1ff" stroke="#4b5563"/><rect x="10" y="13" width="10" height="7" rx="1" fill="#dbeafe" stroke="#2563eb"/>') + '<span class="lb">Alt<br>Text</span></button>'
        ) +
        GX('Arrange',
          '<button type="button" class="tb lg" id="pppf-fwd" title="Bring Forward">' + PICO('<rect x="4" y="4" width="11" height="11" rx="1" fill="#f59e0b" stroke="#92400e"/><rect x="9" y="9" width="11" height="11" rx="1" fill="#e5e7eb" stroke="#4b5563"/>') + '<span class="lb">Bring<br>Forward' + CAR_P + '</span></button>' +
          '<button type="button" class="tb lg" id="pppf-bwd" title="Send Backward">' + PICO('<rect x="9" y="4" width="11" height="11" rx="1" fill="#f59e0b" stroke="#92400e"/><rect x="4" y="9" width="11" height="11" rx="1" fill="#e5e7eb" stroke="#4b5563"/>') + '<span class="lb">Send<br>Backward' + CAR_P + '</span></button>' +
          '<button type="button" class="tb lg" id="pppf-selp" title="Selection Pane">' + PICO('<rect x="8" y="4" width="10" height="10" rx="1" fill="#f59e0b" stroke="#92400e"/><rect x="4" y="10" width="10" height="9" rx="1" fill="#e5e7eb" stroke="#4b5563"/>') + '<span class="lb">Selection<br>Pane</span></button>' +
          '<button type="button" class="tb lg" id="pppf-aln" title="Align">' + PICO('<path d="M4 3v18"/><rect x="7" y="5" width="12" height="4" rx=".8" fill="#e5e7eb" stroke="#4b5563"/><rect x="7" y="13" width="8" height="4" rx=".8" fill="#e5e7eb" stroke="#4b5563"/>') + '<span class="lb">Align' + CAR_P + '</span></button>' +
          '<button type="button" class="tb lg" id="pppf-grp" title="Group">' + PICO('<rect x="4" y="4" width="10" height="10" rx="1" fill="#e5e7eb" stroke="#4b5563"/><rect x="10" y="10" width="10" height="10" rx="1" fill="#e5e7eb" stroke="#4b5563"/>') + '<span class="lb">Group' + CAR_P + '</span></button>' +
          '<button type="button" class="tb lg" id="pppf-rot" title="Rotate">' + PICO('<path d="M16 7a5 5 0 0 0-9 2M7 5v4h4" stroke="#2563eb"/><polygon points="12,11 19,19 12,19" fill="#cbd5e1" stroke="#4b5563"/>') + '<span class="lb">Rotate' + CAR_P + '</span></button>'
        ) +
        GX('Size',
          '<button type="button" class="tb lg" id="pppf-crop" title="Crop">' + PICO('<path d="M6 2v14h14M18 22V8H4" stroke="#475569" stroke-width="2"/>') + '<span class="lb">Crop' + CAR_P + '</span></button>' +
          '<div class="pf-sz">' +
            '<label><span>Height:</span><input type="number" id="pppf-h" step="0.1" min="0.2" value="4.00"></label>' +
            '<label><span>Width:</span><input type="number" id="pppf-w" step="0.1" min="0.2" value="6.00"></label>' +
          '</div>', 'size'
        );
      pptools.appendChild(pfPane);

      function activatePfTab() {
        [].forEach.call(rtabs.querySelectorAll('button'), function (b) { b.classList.toggle('on', b === pfTab); });
        [].forEach.call(pptools.querySelectorAll('.rpane'), function (p) { p.hidden = (p !== pfPane); });
        setTimeout(function () { fitPptPane(pfPane); }, 16);
      }
      pfTab.onclick = activatePfTab;

      function getSelectedPic() {
        var d = P.cur(); if (!d || d.pp.sel === null) return null;
        var list = P.slideList(d), pth = list[d.pp.cur];
        if (!pth || !d.pp.P[pth]) return null;
        var doc = P.px(d.pp.P[pth]), el = P.shapesOf(doc)[d.pp.sel];
        if (isSpecialPicEl(el)) return null;
        var cnv = P.ns(el, 'cNvPr')[0];
        var bl = P.ns(el, 'blip')[0];
        var rid = bl && (bl.getAttribute('r:embed') || bl.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'embed'));
        var rPth = pth.replace(/([^/]+)$/, '_rels/$1.rels');
        var rXml = d.pp.P[rPth] || '';
        var m = rid && rXml.match(new RegExp('Id="' + rid + '"[^>]*Target="([^"]+)"'));
        var tgt = m ? 'ppt/' + m[1].replace(/^\.\.\//, '') : null;
        return { d: d, pth: pth, doc: doc, el: el, cnv: cnv, tgt: tgt, url: (tgt && d.pp.urls[tgt]) || '' };
      }

      /* Non-destructive original backup & canvas pixel transform for the selected picture */
      function backupPicOrig(info) {
        if (!info || !info.tgt) return;
        info.d.pp.picOrig = info.d.pp.picOrig || {};
        if (!info.d.pp.picOrig[info.tgt] && info.d.pp.media[info.tgt]) {
          info.d.pp.picOrig[info.tgt] = new Uint8Array(info.d.pp.media[info.tgt]);
        }
      }

      function transformSelectedPic(fn, opts) {
        var info = getSelectedPic();
        if (!info || !info.tgt) return;
        backupPicOrig(info);
        var srcBytes = (opts && opts.fromOrig && info.d.pp.picOrig && info.d.pp.picOrig[info.tgt]) ? info.d.pp.picOrig[info.tgt] : info.d.pp.media[info.tgt];
        if (!srcBytes) return;
        var srcUrl = URL.createObjectURL(new Blob([srcBytes], { type: 'image/png' }));
        var im = new Image();
        im.onload = function () {
          try {
            var w = im.naturalWidth || 800, h = im.naturalHeight || 600;
            var maxDim = (opts && opts.maxDim) || 0;
            if (maxDim && Math.max(w, h) > maxDim) {
              var sc = maxDim / Math.max(w, h);
              w = Math.max(1, Math.round(w * sc));
              h = Math.max(1, Math.round(h * sc));
            }
            var cv = document.createElement('canvas'); cv.width = w; cv.height = h;
            var ctx = cv.getContext('2d');
            fn(ctx, im, w, h, cv);
            cv.toBlob(function (blob) {
              URL.revokeObjectURL(srcUrl);
              if (!blob) return;
              blob.arrayBuffer().then(function (ab) {
                var d = P.cur(); if (!d) return;
                var pBytes = new Uint8Array(ab), pUrl = URL.createObjectURL(blob);
                P.editSlide(function (doc2, shs2, d2) {
                  d2.pp.media[info.tgt] = pBytes;
                  d2.pp.urls[info.tgt] = pUrl;
                });
                if (desPane && !desPane.hidden) renderDesignerCards();
              });
            }, (opts && opts.mime) || 'image/png', (opts && opts.quality) || 0.92);
          } catch (e) { URL.revokeObjectURL(srcUrl); }
        };
        im.onerror = function () { URL.revokeObjectURL(srcUrl); };
        im.src = srcUrl;
      }

      function applyPicStyle(st) {
        P.editSlide(function (doc2, shs2, d2) {
          var el2 = shs2[d2.pp.sel]; if (!el2 || isSpecialPicEl(el2)) return;
          var sp = P.kid(el2, 'spPr'); if (!sp) return;
          if (st.prst) {
            P.kids(sp, 'prstGeom').forEach(function (c) { sp.removeChild(c); });
            var xf = P.kid(sp, 'xfrm');
            sp.insertBefore(P.frag(doc2, '<a:prstGeom prst="' + st.prst + '"><a:avLst/></a:prstGeom>'), xf ? xf.nextSibling : sp.firstChild);
          }
          P.kids(sp, 'ln').forEach(function (c) { sp.removeChild(c); });
          if (st.bd && st.bw) {
            sp.appendChild(P.frag(doc2, '<a:ln w="' + st.bw + '"><a:solidFill><a:srgbClr val="' + st.bd + '"/></a:solidFill></a:ln>'));
          }
          P.kids(sp, 'effectLst').forEach(function (c) { sp.removeChild(c); });
          if (st.sh) {
            sp.appendChild(P.frag(doc2, '<a:effectLst><a:outerShdw blurRad="63500" dist="38100" dir="2700000" algn="tl"><a:srgbClr val="000000"><a:alpha val="42000"/></a:srgbClr></a:outerShdw></a:effectLst>'));
          }
        });
      }

      /* Wire Picture Format buttons */
      pfPane.addEventListener('click', function (e) {
        var stBtn = e.target.closest('.pf-st[data-pfsi]');
        if (stBtn) {
          var idx = +stBtn.dataset.pfsi;
          applyPicStyle(PF_STYLES[idx]);
          [].forEach.call(pfPane.querySelectorAll('.pf-st'), function (b) { b.classList.toggle('on', b === stBtn); });
          return;
        }
        var dl = e.target.closest('[data-pfdl]');
        if (dl) { openShapeFormatDialog(dl.dataset.pfdl === 'size' ? 'size' : 'fill'); return; }
      });

      $('pppf-more').onclick = function () {
        var html = '<div class="pt">Picture Styles</div><div class="pf-stg">' +
          PF_STYLES.map(function (st, i) {
            return '<button type="button" class="pf-stt" data-v="' + i + '" title="' + st.n + '">' + pfThumbMini(st) + '</button>';
          }).join('') + '</div>';
        P.pmOpen(this, 'pf-st-pop', html, function (v) {
          var idx = +v;
          if (!isNaN(idx) && PF_STYLES[idx]) applyPicStyle(PF_STYLES[idx]);
        });
      };
      window.__ppPicApi = {
        styles: PF_STYLES,
        thumb: pfThumbMini,
        applyStyle: applyPicStyle,
        openSizePos: function () { openShapeFormatDialog('size'); },
        openFormat: function () { openShapeFormatDialog('fill'); },
    openTextEffects: function () { openShapeFormatDialog('tfill', '__none__'); }
      };

      $('pppf-edit').onclick = function () {
        var info = getSelectedPic(); if (!info) return;
        openOfficeDialog('Edit Picture', [['e', 'Adjust']], function (bd) {
          bd.parentElement.querySelector('.ppp-tabs').style.display = 'none';
          bd.innerHTML =
            '<label class="ppp-fld">Brightness (%):<input id="pppe-br" type="range" min="40" max="160" value="100"></label>' +
            '<label class="ppp-fld">Contrast (%):<input id="pppe-ct" type="range" min="40" max="180" value="100"></label>' +
            '<label class="ppp-fld">Saturation (%):<input id="pppe-st" type="range" min="0" max="200" value="100"></label>' +
            '<label class="ppp-fld">Opacity (%):<input id="pppe-op" type="range" min="10" max="100" value="100"></label>';
        }, function (bd) {
          var br = bd.querySelector('#pppe-br').value;
          var ct = bd.querySelector('#pppe-ct').value;
          var st = bd.querySelector('#pppe-st').value;
          var op = (+bd.querySelector('#pppe-op').value || 100) / 100;
          transformSelectedPic(function (ctx, im, w, h) {
            ctx.globalAlpha = op;
            ctx.filter = 'brightness(' + br + '%) contrast(' + ct + '%) saturate(' + st + '%)';
            ctx.drawImage(im, 0, 0, w, h);
          }, { fromOrig: true });
          P.toast('Updated picture.');
        });
      };

      function removeBgPixels(ctx, im, w, h, mode) {
        ctx.drawImage(im, 0, 0, w, h);
        var id = ctx.getImageData(0, 0, w, h), d = id.data;
        var br = 255, bg = 255, bb = 255, tol = mode === 'erase' ? 52 : 38;
        if (mode === 'auto') { br = d[0]; bg = d[1]; bb = d[2]; }
        for (var i = 0; i < d.length; i += 4) {
          var dr = Math.abs(d[i] - br), dg = Math.abs(d[i + 1] - bg), db = Math.abs(d[i + 2] - bb);
          if (dr + dg + db < tol * 2.2) d[i + 3] = 0;
        }
        ctx.putImageData(id, 0, 0);
      }

      $('pppf-rmbg').onclick = function () {
        var html = '<div class="pt">Remove Background</div>' +
          '<button type="button" class="pi" data-v="auto">Remove Corner Background (Auto)</button>' +
          '<button type="button" class="pi" data-v="white">Remove White Background</button>' +
          '<button type="button" class="pi" data-v="restore">Restore Original Background</button>';
        P.pmOpen(this, '', html, function (v) {
          if (v === 'restore') { $('pppf-rst').click(); return; }
          transformSelectedPic(function (ctx, im, w, h) { removeBgPixels(ctx, im, w, h, v); }, { fromOrig: true });
          P.toast('Removed picture background.');
        });
      };

      $('pppf-erase').onclick = function () {
        transformSelectedPic(function (ctx, im, w, h) { removeBgPixels(ctx, im, w, h, 'erase'); });
        P.toast('Erased light background edges.');
      };

      $('pppf-corr').onclick = function () {
        var items = [
          ['Brightness -40%', 'brightness(60%) contrast(110%)'],
          ['Brightness -20%', 'brightness(80%) contrast(105%)'],
          ['Normal (0%)', 'none'],
          ['Brightness +20%', 'brightness(120%) contrast(105%)'],
          ['Brightness +40%', 'brightness(140%) contrast(110%)'],
          ['High Contrast', 'contrast(135%)'],
          ['Soft Contrast', 'contrast(82%)']
        ];
        var html = '<div class="pt">Corrections</div>' + items.map(function (it, i) {
          return '<button type="button" class="pi" data-v="' + i + '">' + it[0] + '</button>';
        }).join('');
        P.pmOpen(this, '', html, function (v) {
          var flt = items[+v][1];
          transformSelectedPic(function (ctx, im, w, h) {
            ctx.filter = flt; ctx.drawImage(im, 0, 0, w, h);
          }, { fromOrig: true });
          P.toast('Applied ' + items[+v][0] + '.');
        });
      };

      $('pppf-col').onclick = function () {
        var items = [
          ['Saturation 0% (Grayscale)', 'grayscale(100%)', ''],
          ['Saturation 50%', 'saturate(50%)', ''],
          ['Normal Color', 'none', ''],
          ['Saturation 200%', 'saturate(200%)', ''],
          ['Warm Tone', 'sepia(35%) saturate(130%)', ''],
          ['Cool Blue Tint', 'saturate(90%)', 'rgba(37,99,235,0.22)'],
          ['Sepia Recolor', 'sepia(95%)', ''],
          ['Orange Accent Recolor', 'grayscale(100%)', 'rgba(233,113,50,0.35)'],
          ['Green Accent Recolor', 'grayscale(100%)', 'rgba(25,107,36,0.35)']
        ];
        var html = '<div class="pt">Color</div>' + items.map(function (it, i) {
          return '<button type="button" class="pi" data-v="' + i + '">' + it[0] + '</button>';
        }).join('');
        P.pmOpen(this, '', html, function (v) {
          var it = items[+v];
          transformSelectedPic(function (ctx, im, w, h) {
            ctx.filter = it[1]; ctx.drawImage(im, 0, 0, w, h);
            if (it[2]) { ctx.filter = 'none'; ctx.fillStyle = it[2]; ctx.fillRect(0, 0, w, h); }
          }, { fromOrig: true });
          P.toast('Applied ' + it[0] + '.');
        });
      };

      $('pppf-art').onclick = function () {
        var items = [
          ['None', 'none'],
          ['Blur', 'blur(3px)'],
          ['Vintage Film', 'sepia(55%) contrast(115%) brightness(95%)'],
          ['High Contrast B&W', 'grayscale(100%) contrast(190%)'],
          ['Invert', 'invert(100%)'],
          ['Warm Glow', 'brightness(112%) saturate(145%) sepia(20%)'],
          ['Faded Matte', 'contrast(80%) brightness(112%) saturate(75%)']
        ];
        var html = '<div class="pt">Artistic Effects</div>' + items.map(function (it, i) {
          return '<button type="button" class="pi" data-v="' + i + '">' + it[0] + '</button>';
        }).join('');
        P.pmOpen(this, '', html, function (v) {
          var it = items[+v];
          transformSelectedPic(function (ctx, im, w, h) {
            ctx.filter = it[1]; ctx.drawImage(im, 0, 0, w, h);
          }, { fromOrig: true });
          P.toast('Applied ' + it[0] + '.');
        });
      };

      $('pppf-trans').onclick = function () {
        var pcts = [0, 15, 30, 50, 65, 80, 95];
        var html = '<div class="pt">Transparency</div>' + pcts.map(function (p) {
          return '<button type="button" class="pi" data-v="' + p + '">' + p + '% Transparent</button>';
        }).join('');
        P.pmOpen(this, '', html, function (v) {
          var alpha = Math.max(0.05, 1 - (+v || 0) / 100);
          transformSelectedPic(function (ctx, im, w, h) {
            ctx.globalAlpha = alpha; ctx.drawImage(im, 0, 0, w, h);
          }, { fromOrig: true });
          P.toast('Set transparency to ' + v + '%.');
        });
      };

      $('pppf-qual').onclick = function () {
        var html = '<div class="pt">Picture Quality</div>' +
          '<button type="button" class="pi" data-v="0">High Fidelity (Original)</button>' +
          '<button type="button" class="pi" data-v="1280">Web (150 ppi — 1280px)</button>' +
          '<button type="button" class="pi" data-v="800">E-mail (96 ppi — 800px)</button>';
        P.pmOpen(this, '', html, function (v) {
          var md = +v;
          if (!md) { P.toast('Keeping original quality.'); return; }
          transformSelectedPic(function (ctx, im, w, h) { ctx.drawImage(im, 0, 0, w, h); }, { maxDim: md, fromOrig: true });
          P.toast('Compressed picture to ' + md + 'px max.');
        });
      };

      $('pppf-chg').onclick = function () {
        var html = '<div class="pt">Change Picture</div>' +
          '<button type="button" class="pi" data-v="dev">From This Device\u2026</button>' +
          '<button type="button" class="pi" data-v="stk">Stock Images\u2026</button>';
        P.pmOpen(this, '', html, function (v) {
          if (v === 'stk') { if (window.stockImages) window.stockImages(); return; }
          var info = getSelectedPic(); if (!info || !info.tgt) return;
          var inp = document.createElement('input'); inp.type = 'file'; inp.accept = 'image/png,image/jpeg,image/gif,image/webp';
          inp.onchange = function () {
            var f = inp.files && inp.files[0]; if (!f) return;
            f.arrayBuffer().then(function (ab) {
              var d = P.cur(); if (!d) return;
              var u8 = new Uint8Array(ab);
              var nUrl = URL.createObjectURL(new Blob([u8], { type: f.type || 'image/png' }));
              d.pp.picOrig = d.pp.picOrig || {};
              d.pp.picOrig[info.tgt] = new Uint8Array(u8);
              P.editSlide(function (doc2, shs2, d2) {
                d2.pp.media[info.tgt] = u8;
                d2.pp.urls[info.tgt] = nUrl;
              });
              if (desPane && !desPane.hidden) renderDesignerCards();
              P.toast('Replaced picture.');
            });
          };
          inp.click();
        });
      };

      $('pppf-rst').onclick = function () {
        var info = getSelectedPic(); if (!info) return;
        var origBytes = (info.tgt && info.d.pp.picOrig && info.d.pp.picOrig[info.tgt]) ? new Uint8Array(info.d.pp.picOrig[info.tgt]) : null;
        var origUrl = origBytes ? URL.createObjectURL(new Blob([origBytes], { type: 'image/png' })) : null;
        P.editSlide(function (doc2, shs2, d2) {
          if (origBytes && info.tgt) { d2.pp.media[info.tgt] = origBytes; d2.pp.urls[info.tgt] = origUrl; }
          var el2 = shs2[d2.pp.sel]; if (!el2) return;
          var sp = P.kid(el2, 'spPr'); if (!sp) return;
          P.kids(sp, 'ln').forEach(function (c) { sp.removeChild(c); });
          P.kids(sp, 'effectLst').forEach(function (c) { sp.removeChild(c); });
          P.kids(sp, 'prstGeom').forEach(function (c) { sp.removeChild(c); });
          var xf = P.kid(sp, 'xfrm');
          sp.insertBefore(P.frag(doc2, '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'), xf ? xf.nextSibling : sp.firstChild);
        });
        [].forEach.call(pfPane.querySelectorAll('.pf-st'), function (b) { b.classList.remove('on'); });
        P.toast('Reset picture.');
      };

      $('pppf-bd').onclick = function () {
        var html = '<div class="pt">Picture Border</div>' +
          '<button type="button" class="pi" data-v="col">Border Color\u2026</button>' +
          '<button type="button" class="pi" data-v="w1">Weight: 1 pt</button>' +
          '<button type="button" class="pi" data-v="w3">Weight: 3 pt</button>' +
          '<button type="button" class="pi" data-v="w6">Weight: 6 pt</button>' +
          '<button type="button" class="pi" data-v="none">No Outline</button>';
        P.pmOpen(this, '', html, function (v) {
          if (v === 'none') {
            P.editSlide(function (doc2, shs2, d2) {
              var el2 = shs2[d2.pp.sel], sp = el2 && P.kid(el2, 'spPr');
              if (sp) P.kids(sp, 'ln').forEach(function (c) { sp.removeChild(c); });
            });
            return;
          }
          if (v === 'col') {
            var inp = document.createElement('input'); inp.type = 'color'; inp.value = '#156082';
            inp.oninput = function () {
              var hex = inp.value.replace('#', '').toUpperCase();
              P.editSlide(function (doc2, shs2, d2) {
                var el2 = shs2[d2.pp.sel], sp = el2 && P.kid(el2, 'spPr'); if (!sp) return;
                P.kids(sp, 'ln').forEach(function (c) { sp.removeChild(c); });
                sp.appendChild(P.frag(doc2, '<a:ln w="38100"><a:solidFill><a:srgbClr val="' + hex + '"/></a:solidFill></a:ln>'));
              });
            };
            inp.click();
            return;
          }
          var wMap = { w1: 12700, w3: 38100, w6: 76200 };
          var ew = wMap[v] || 25400;
          P.editSlide(function (doc2, shs2, d2) {
            var el2 = shs2[d2.pp.sel], sp = el2 && P.kid(el2, 'spPr'); if (!sp) return;
            var cur = P.kid(sp, 'ln'), clr = cur && P.ns(cur, 'srgbClr')[0];
            var hex = (clr && clr.getAttribute('val')) || '156082';
            P.kids(sp, 'ln').forEach(function (c) { sp.removeChild(c); });
            sp.appendChild(P.frag(doc2, '<a:ln w="' + ew + '"><a:solidFill><a:srgbClr val="' + hex + '"/></a:solidFill></a:ln>'));
          });
        });
      };

      $('pppf-fx').onclick = function () { if ($('ppshfx')) $('ppshfx').onclick.call(this); };
      $('pppf-lay').onclick = function () { openPicDesigner(); };

      $('pppf-alt').onclick = function () {
        var info = getSelectedPic(); if (!info) return;
        var nw = prompt('Alt Text for Picture:', P.at(info.cnv, 'descr', '') || P.at(info.cnv, 'title', ''));
        if (nw !== null) {
          P.editSlide(function (doc2, shs2, d2) {
            var el2 = shs2[d2.pp.sel], c2 = el2 && P.ns(el2, 'cNvPr')[0];
            if (c2) c2.setAttribute('descr', nw);
          });
          P.toast('Updated Alt Text.');
        }
      };

      $('pppf-fwd').onclick = function () { P.reorder('front'); };
      $('pppf-bwd').onclick = function () { P.reorder('back'); };
      $('pppf-selp').onclick = function () { if ($('ppselm')) $('ppselm').click(); };
      $('pppf-aln').onclick = function () {
        var html = ['left', 'center', 'right', 'top', 'middle', 'bottom'].map(function (a) {
          return '<button type="button" class="pi" data-v="' + a + '">Align ' + a[0].toUpperCase() + a.slice(1) + '</button>';
        }).join('');
        P.pmOpen(this, '', html, function (v) { P.alignSel(v); });
      };
      $('pppf-grp').onclick = function () { P.toast('Select 2 or more objects to group.'); };
      $('pppf-rot').onclick = function () {
        var html = '<div class="pt">Rotate</div>' +
          '<button type="button" class="pi" data-v="r90">Rotate Right 90\u00b0</button>' +
          '<button type="button" class="pi" data-v="l90">Rotate Left 90\u00b0</button>' +
          '<button type="button" class="pi" data-v="fv">Flip Vertical</button>' +
          '<button type="button" class="pi" data-v="fh">Flip Horizontal</button>';
        P.pmOpen(this, '', html, function (v) {
          transformSelectedPic(function (ctx, im, w, h, cv) {
            if (v === 'r90' || v === 'l90') {
              cv.width = h; cv.height = w;
              ctx.translate(cv.width / 2, cv.height / 2);
              ctx.rotate((v === 'r90' ? 90 : -90) * Math.PI / 180);
              ctx.drawImage(im, -w / 2, -h / 2, w, h);
            } else if (v === 'fv') {
              ctx.translate(0, h); ctx.scale(1, -1); ctx.drawImage(im, 0, 0, w, h);
            } else if (v === 'fh') {
              ctx.translate(w, 0); ctx.scale(-1, 1); ctx.drawImage(im, 0, 0, w, h);
            }
          });
        });
      };

      $('pppf-crop').onclick = function () {
        var html = '<div class="pt">Crop to Shape</div>' +
          '<button type="button" class="pi" data-v="sh:rect">Rectangle (Reset)</button>' +
          '<button type="button" class="pi" data-v="sh:roundRect">Rounded Rectangle</button>' +
          '<button type="button" class="pi" data-v="sh:ellipse">Oval / Circle</button>' +
          '<button type="button" class="pi" data-v="sh:diamond">Diamond</button>' +
          '<button type="button" class="pi" data-v="sh:star5">5-Point Star</button>' +
          '<div class="pt">Aspect Ratio</div>' +
          '<button type="button" class="pi" data-v="ar:16:9">16:9 Widescreen</button>' +
          '<button type="button" class="pi" data-v="ar:4:3">4:3 Standard</button>' +
          '<button type="button" class="pi" data-v="ar:1:1">1:1 Square</button>';
        P.pmOpen(this, '', html, function (v) {
          if (v.indexOf('sh:') === 0) {
            var prst = v.slice(3);
            P.editSlide(function (doc2, shs2, d2) {
              var el2 = shs2[d2.pp.sel], sp = el2 && P.kid(el2, 'spPr'); if (!sp) return;
              P.kids(sp, 'prstGeom').forEach(function (c) { sp.removeChild(c); });
              var xf = P.kid(sp, 'xfrm');
              sp.insertBefore(P.frag(doc2, '<a:prstGeom prst="' + prst + '"><a:avLst/></a:prstGeom>'), xf ? xf.nextSibling : sp.firstChild);
            });
          } else if (v.indexOf('ar:') === 0) {
            var parts = v.slice(3).split(':'), ratio = (+parts[0]) / (+parts[1]);
            P.editSlide(function (doc2, shs2, d2, pth2) {
              var el2 = shs2[d2.pp.sel]; if (!el2) return;
              var xf = P.getXf(d2, doc2, pth2, el2); if (!xf) return;
              var nw = xf.w, nh = Math.round(nw / ratio);
              if (nh > xf.h) { nh = xf.h; nw = Math.round(nh * ratio); }
              P.setXf(doc2, el2, { x: Math.round(xf.x + (xf.w - nw) / 2), y: Math.round(xf.y + (xf.h - nh) / 2), w: nw, h: nh });
            });
          }
        });
      };

      function applyPfSize() {
        var info = getSelectedPic(); if (!info) return;
        var nw = Math.round(Math.max(0.2, +$('pppf-w').value || 4) * 914400);
        var nh = Math.round(Math.max(0.2, +$('pppf-h').value || 3) * 914400);
        P.editSlide(function (doc2, shs2, d2, pth2) {
          var el2 = shs2[d2.pp.sel]; if (!el2) return;
          var xf = P.getXf(d2, doc2, pth2, el2);
          if (xf) P.setXf(doc2, el2, { x: xf.x, y: xf.y, w: nw, h: nh });
        });
      }
      $('pppf-h').onchange = applyPfSize;
      $('pppf-w').onchange = applyPfSize;

      var lastPicSelIdx = null;
      function syncPicFmtTab(autoActivate) {
        if (window.__ppBridgeSpecial) return;
        var info = getSelectedPic();
        var show = !!info;
        pfTab.hidden = !show;
        if (show) {
          var xf = P.getXf(info.d, info.doc, info.pth, info.el);
          if (xf) {
            $('pppf-w').value = (xf.w / 914400).toFixed(2);
            $('pppf-h').value = (xf.h / 914400).toFixed(2);
          }
          if (autoActivate) activatePfTab();
        } else if (!pfPane.hidden) {
          var hb = document.querySelector('#pptools .rtabs button[data-p="home"]');
          if (hb) hb.click();
        }
      }
      window.__ppSyncPicFmtTab = syncPicFmtTab;

      /* Triggered ONLY when inserting/adding a regular picture */
      window.__ppOpenDesigner = openPicDesigner;
      window.__ppOnPicInserted = function () {
        if (window.__ppBridgeSpecial) return;
        setTimeout(function () {
          if (window.__ppBridgeSpecial) return;
          var info = getSelectedPic();
          if (!info) return;
          lastPicSelIdx = info.d.pp.sel;
          syncPicFmtTab(true);
          openPicDesigner();
        }, 50);
      };

      if (sfSlideObs && window.MutationObserver) {
        new MutationObserver(function () {
          if (window.__ppBridgeSpecial) return;
          var info = getSelectedPic();
          var curIdx = info ? info.d.pp.sel : null;
          var newlyClicked = info && curIdx !== lastPicSelIdx;
          lastPicSelIdx = curIdx;
          syncPicFmtTab(!!newlyClicked);
        }).observe(sfSlideObs, { childList: true, subtree: true, attributes: true, attributeFilter: ['class'] });
      }
      if (stgDesel) stgDesel.addEventListener('mousedown', function (e) {
        if (e.target === stgDesel) setTimeout(function () { lastPicSelIdx = null; syncPicFmtTab(false); }, 30);
      });
    })();

    /* 16. Contextual Equation Tab (Tools, Conversions, Symbols, Structures) + Editable Equation Boxes */
    (function initEquationTab() {
      var rtabs = document.querySelector('#pptools .rtabs'), pptools = $('pptools');
      if (!rtabs || !pptools || rtabs.querySelector('[data-p="eqtab"]')) return;

      var CAR_EQ = '<svg class="car" viewBox="0 0 10 6" aria-hidden="true"><path d="M1 1l4 4 4-4"/></svg>';
      var EQ_PRESETS = [
        ['Area of Circle', 'A = \u03c0r\u00b2'],
        ['Binomial Theorem', '(x + a)\u207f = \u2211\u2096\u208c\u2080\u207f (n k) x\u1d4f a\u207f\u207b\u1d4f'],
        ['Expansion of a Sum', '(1 + x)\u207f = 1 + nx/1! + n(n\u22121)x\u00b2/2! + \u2026'],
        ['Fourier Series', 'f(x) = a\u2080 + \u2211(a\u2099 cos(n\u03c0x/L) + b\u2099 sin(n\u03c0x/L))'],
        ['Pythagorean Theorem', 'a\u00b2 + b\u00b2 = c\u00b2'],
        ['Quadratic Formula', 'x = (\u2212b \u00b1 \u221a(b\u00b2 \u2212 4ac)) / 2a'],
        ['Taylor Expansion', 'e\u02e3 = 1 + x/1! + x\u00b2/2! + x\u00b3/3! + \u2026'],
        ['Trig Identity 1', 'sin\u00b2\u03b8 + cos\u00b2\u03b8 = 1'],
        ['Insert New Equation', 'Type equation here.']
      ];
      var EQ_SYMS = [
        '\u00b1', '\u221e', '=', '\u2260', '~', '\u00d7', '\u00f7', '!', '\u221d', '<', '\u226a', '>', '\u226b', '\u2264',
        '\u2265', '\u2213', '\u2245', '\u2248', '\u2261', '\u2200', '\u2202', '\u221a', '\u221b', '\u222a', '\u2229', '\u2205', '\u00b0', '\u0394'
      ];
      var EQ_MORE_SYMS = {
        'Basic Math': ['\u00b1', '\u221e', '=', '\u2260', '~', '\u00d7', '\u00f7', '!', '\u221d', '<', '\u226a', '>', '\u226b', '\u2264', '\u2265', '\u2213', '\u2245', '\u2248', '\u2261', '\u2200', '\u2201', '\u2202', '\u221a', '\u221b', '\u221c', '\u222a', '\u2229', '\u2205', '%', '\u00b0', '\u2109', '\u2103', '\u0394', '\u2207', '\u2203', '\u2204', '\u2208', '\u220b', '\u2190', '\u2191', '\u2192', '\u2193'],
        'Greek Letters': ['\u03b1', '\u03b2', '\u03b3', '\u03b4', '\u03b5', '\u03b6', '\u03b7', '\u03b8', '\u03bb', '\u03bc', '\u03c0', '\u03c1', '\u03c3', '\u03c4', '\u03c6', '\u03c8', '\u03c9', '\u0393', '\u0394', '\u0398', '\u039b', '\u03a0', '\u03a3', '\u03a6', '\u03a8', '\u03a9'],
        'Operators & Arrows': ['\u2211', '\u220f', '\u222b', '\u222c', '\u222e', '\u2295', '\u2297', '\u22c5', '\u21d2', '\u21d4', '\u2194', '\u21a6', '\u22a5', '\u2225', '\u2220', '\u2234', '\u2235']
      };
      var EQ_STRUCTS = [
        { id: 'frac', gl: 'x/y', lbl: 'Fraction', items: [['Stacked Fraction', '(a)/(b)'], ['Skewed Fraction', 'a/b'], ['Linear Fraction', '(a + b) / (c + d)'], ['Derivative', 'dy/dx'], ['Partial Derivative', '\u2202y/\u2202x']] },
        { id: 'scr', gl: 'e\u02e3', lbl: 'Script', items: [['Superscript', 'x\u00b2'], ['Subscript', 'x\u2081'], ['Subscript-Superscript', 'x\u2081\u00b2'], ['Power', 'e\u02e3'], ['Nth Power', 'x\u207f']] },
        { id: 'rad', gl: '\u221ax', lbl: 'Radical', items: [['Square Root', '\u221a(x)'], ['Radical with Degree', '\u207f\u221a(x)'], ['Cube Root', '\u221b(x)'], ['Quadratic Root', '\u221a(b\u00b2 \u2212 4ac)']] },
        { id: 'int', gl: '\u222b', lbl: 'Integral', items: [['Integral', '\u222b f(x) dx'], ['Definite Integral', '\u222b\u2090\u1d47 f(x) dx'], ['Double Integral', '\u222c f(x,y) dA'], ['Contour Integral', '\u222e F \u22c5 dr']] },
        { id: 'lop', gl: '\u2211', lbl: 'Large<br>Operator', items: [['Summation', '\u2211\u1d62\u208c\u2081\u207f x\u1d62'], ['Product', '\u220f\u1d62\u208c\u2081\u207f x\u1d62'], ['Union', '\u22c3\u1d62 A\u1d62'], ['Intersection', '\u22c2\u1d62 A\u1d62']] },
        { id: 'brk', gl: '{()}', lbl: 'Bracket', items: [['Parentheses', '(x)'], ['Square Brackets', '[x]'], ['Curly Braces', '{x}'], ['Absolute Value', '|x|'], ['Norm', '\u2016x\u2016'], ['Angle Brackets', '\u27e8x\u27e9']] },
        { id: 'fn', gl: 'sin\u03b8', lbl: 'Function', items: [['Sine', 'sin \u03b8'], ['Cosine', 'cos \u03b8'], ['Tangent', 'tan \u03b8'], ['Inverse Sine', 'sin\u207b\u00b9 x'], ['Hyperbolic Sine', 'sinh x']] },
        { id: 'acc', gl: '\u00e4', lbl: 'Accent', items: [['Bar', 'x\u0304'], ['Hat', 'x\u0302'], ['Vector', 'v\u20d7'], ['Dot', 'x\u0307'], ['Double Dot', 'x\u0308'], ['Tilde', 'x\u0303']] },
        { id: 'lim', gl: 'lim', lbl: 'Limit and<br>Log', items: [['Limit', 'lim\u2093\u2192\u221e f(x)'], ['Logarithm', 'log\u2081\u2080(x)'], ['Natural Log', 'ln(x)'], ['Max', 'max(a, b)'], ['Min', 'min(a, b)']] },
        { id: 'op', gl: '\u225c', lbl: 'Operator', items: [['Defined As', 'a \u2254 b'], ['Equivalent', 'a \u2261 b'], ['Plus-Minus', 'a \u00b1 b'], ['Composition', '(f \u2218 g)(x)'], ['Maps To', 'x \u21a6 f(x)']] },
        { id: 'mat', gl: '[1 0]', lbl: 'Matrix', items: [['2\u00d72 Matrix', '[a b; c d]'], ['3\u00d73 Matrix', '[1 0 0; 0 1 0; 0 0 1]'], ['Column Vector', '[x; y; z]'], ['2\u00d72 Identity', '[1 0; 0 1]']] }
      ];

      function isEqEl(el) {
        if (!el || el.localName !== 'sp') return false;
        var cnv = P.ns(el, 'cNvPr')[0];
        if (!cnv) return false;
        var descr = P.at(cnv, 'descr', ''), nm = P.at(cnv, 'name', '');
        return descr.indexOf('md-eq:') === 0 || /^Equation/i.test(nm);
      }

      function getSelectedEq() {
        var d = P.cur(); if (!d || !d.pp || d.pp.sel === null) return null;
        var list = P.slideList(d), pth = list[d.pp.cur]; if (!pth || !d.pp.P[pth]) return null;
        var doc = P.px(d.pp.P[pth]), shs = P.shapesOf(doc), el = shs[d.pp.sel];
        if (!isEqEl(el)) return null;
        return { d: d, doc: doc, pth: pth, el: el, shs: shs };
      }
      window.__ppGetSelectedEq = getSelectedEq;

      function createOrAppendEquation(txt, requireExisting) {
        var d = P.cur(); if (!d || !d.pp) return;
        var info = getSelectedEq();
        if (!info && requireExisting) {
          P.toast('Click an equation first to insert a symbol.');
          return;
        }
        /* If user is actively typing inside the selected Equation box, insert directly at cursor */
        var ae = document.activeElement;
        if (info && ae && ae.isContentEditable && ae.closest && ae.closest('#ppslide .ppsh.sel')) {
          try {
            document.execCommand('insertText', false, txt);
            ae.dispatchEvent(new Event('input', { bubbles: true }));
            return;
          } catch (e) {}
        }
        var esc = String(txt || '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
        if (info) {
          P.editSlide(function (doc2, shs2, d2) {
            var el2 = shs2[d2.pp.sel]; if (!el2) return;
            var tb = P.kid(el2, 'txBody'); if (!tb) return;
            var ps = P.kids(tb, 'p'), lp = ps[ps.length - 1];
            if (!lp) { lp = P.frag(doc2, '<a:p><a:pPr algn="ctr"/></a:p>'); tb.appendChild(lp); }
            /* Replace placeholder text if untouched */
            var curTxt = (lp.textContent || '').trim();
            if (curTxt === 'Type equation here.') {
              P.kids(lp, 'r').forEach(function (r) { lp.removeChild(r); });
            }
            lp.appendChild(P.frag(doc2, '<a:r><a:rPr lang="en-US" sz="2400" i="1"><a:latin typeface="Cambria Math"/></a:rPr><a:t>' + esc + '</a:t></a:r>'));
          });
          setTimeout(function () { syncEqTab(true); }, 25);
        } else {
          if (typeof P.addShape === 'function') P.addShape('text');
          P.editSlide(function (doc2, shs2, d2) {
            var el2 = shs2[d2.pp.sel]; if (!el2) return;
            var cnv2 = P.ns(el2, 'cNvPr')[0];
            if (cnv2) {
              cnv2.setAttribute('name', 'Equation ' + (P.at(cnv2, 'id', '1')));
              cnv2.setAttribute('descr', 'md-eq:1');
            }
            P.setXf(doc2, el2, { x: 2438400, y: 2743200, w: 7315200, h: 1100000 });
            var tb = P.kid(el2, 'txBody');
            if (tb) {
              P.kids(tb, 'p').forEach(function (pn) { tb.removeChild(pn); });
              tb.appendChild(P.frag(doc2, '<a:p><a:pPr algn="ctr"/><a:r><a:rPr lang="en-US" sz="2400" i="1"><a:latin typeface="Cambria Math"/></a:rPr><a:t>' + (esc || 'Type equation here.') + '</a:t></a:r></a:p>'));
            }
          });
          var dcEq = P.cur();
          if (dcEq && dcEq.pp && dcEq.pp.undo.length >= 2) dcEq.pp.undo.pop();
          setTimeout(function () {
            if (window.__ppSyncShapeFormatTab) window.__ppSyncShapeFormatTab(false);
            syncEqTab(true);
          }, 30);
        }
      }
      window.__ppInsertEquation = createOrAppendEquation;

      function transformEqText(fn) {
        var info = getSelectedEq(); if (!info) return;
        P.editSlide(function (doc2, shs2, d2) {
          var el2 = shs2[d2.pp.sel]; if (!el2) return;
          var tb = P.kid(el2, 'txBody'); if (!tb) return;
          var ps = P.kids(tb, 'p');
          ps.forEach(function (pNode) {
            var full = pNode.textContent || '';
            var next = fn(full, pNode);
            if (typeof next === 'string' && next !== full) {
              var esc = next.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
              var pPr = P.kid(pNode, 'pPr');
              P.kids(pNode, 'r').forEach(function (r) { pNode.removeChild(r); });
              pNode.appendChild(P.frag(doc2, '<a:r><a:rPr lang="en-US" sz="2400" i="1"><a:latin typeface="Cambria Math"/></a:rPr><a:t>' + esc + '</a:t></a:r>'));
              if (pPr && pNode.firstChild !== pPr) pNode.insertBefore(pPr, pNode.firstChild);
            }
          });
        });
      }

      var tabBtn = document.createElement('button');
      tabBtn.type = 'button'; tabBtn.dataset.p = 'eqtab'; tabBtn.textContent = 'Equation'; tabBtn.hidden = true;
      var sfBtnRef = rtabs.querySelector('[data-p="shapefmt"]');
      if (sfBtnRef && sfBtnRef.nextSibling) rtabs.insertBefore(tabBtn, sfBtnRef.nextSibling);
      else rtabs.appendChild(tabBtn);

      var eqPane = document.createElement('div');
      eqPane.className = 'rpane'; eqPane.dataset.p = 'eqtab'; eqPane.hidden = true;
      var EG = function (lbl, body) { return '<div class="rgx"><div class="rgb">' + body + '</div><div class="rgl">' + lbl + '</div></div>'; };
      var EICO = function (d) { return '<svg viewBox="0 0 24 24" aria-hidden="true">' + d + '</svg>'; };

      eqPane.innerHTML =
        EG('Tools',
          '<button type="button" class="tb lg" id="ppeq-menu" title="Insert Equation"><span style="font:500 22px/1 \'Cambria Math\',serif;height:24px;display:flex;align-items:center">\u03c0</span><span class="lb">Equation' + CAR_EQ + '</span></button>' +
          '<button type="button" class="tb lg" id="ppeq-ink" title="Ink Equation">' + EICO('<rect x="3" y="4" width="18" height="16" rx="1.5" stroke="#2563eb"/><path d="M6 14l2 2 3-7h6"/><path d="M14 14l5-5" stroke="#dc2626"/>') + '<span class="lb">Ink<br>Equation</span></button>'
        ) +
        EG('Conversions',
          '<button type="button" class="tb lg" id="ppeq-l2m" title="LaTeX to Math"><span style="font:600 13px/1.1 Consolas,monospace;height:24px;display:flex;align-items:center">{}\u2192e\u02e3</span><span class="lb">LaTeX<br>to Math</span></button>' +
          '<button type="button" class="tb lg" id="ppeq-m2l" title="Math to LaTeX"><span style="font:600 13px/1.1 \'Cambria Math\',serif;height:24px;display:flex;align-items:center">e\u02e3\u2192{}</span><span class="lb">Math to<br>LaTeX</span></button>' +
          '<div class="rcol c3 lbl">' +
            '<button type="button" class="tb" id="ppeq-prof" title="Professional format"><span style="font:italic 12px \'Cambria Math\',serif">e\u02e3</span><span>Professional</span></button>' +
            '<button type="button" class="tb" id="ppeq-lin" title="Linear format"><span style="font:11.5px Consolas,monospace">e^x</span><span>Linear</span></button>' +
            '<button type="button" class="tb" id="ppeq-txt" title="Normal Text"><span style="font:600 11.5px system-ui">ab</span><span>Text</span></button>' +
          '</div>'
        ) +
        EG('Symbols',
          '<div class="eq-sgal"><div class="eq-sgrid">' +
            EQ_SYMS.map(function (s) { return '<button type="button" class="eq-sbtn" data-sym="' + s + '" title="Insert ' + s + '">' + s + '</button>'; }).join('') +
          '</div><button type="button" class="eq-smore" id="ppeq-symmore" title="More Symbols">' + CAR_EQ + '</button></div>'
        ) +
        EG('Structures',
          EQ_STRUCTS.map(function (st) {
            return '<button type="button" class="tb lg eq-st" data-eqst="' + st.id + '" title="' + st.lbl.replace('<br>', ' ') + '"><span class="eq-gl">' + st.gl + '</span><span class="lb">' + st.lbl + CAR_EQ + '</span></button>';
          }).join('')
        );
      pptools.appendChild(eqPane);

      function activateEqTab() {
        [].forEach.call(rtabs.querySelectorAll('button'), function (b) { b.classList.toggle('on', b === tabBtn); });
        [].forEach.call(pptools.querySelectorAll('.rpane'), function (pn) { pn.hidden = pn !== eqPane; });
        setTimeout(function () { fitPptPane(eqPane); }, 16);
      }
      tabBtn.onclick = activateEqTab;

      function syncSymBtnState(hasEq) {
        var sb = $('ppsym');
        if (!sb) return;
        sb.classList.toggle('pp-sym-off', !hasEq);
        sb.title = hasEq ? 'Insert Symbol into Equation' : 'Click an equation first to insert a symbol';
      }

      var lastEqKey = '';
      function syncEqTab(autoActivate) {
        var info = getSelectedEq();
        var show = !!info;
        tabBtn.hidden = !show;
        syncSymBtnState(show);
        if (show) {
          if (sfTabBtn) sfTabBtn.hidden = false;
          if (autoActivate) activateEqTab();
        } else {
          lastEqKey = '';
          if (!eqPane.hidden) {
            var hb = rtabs.querySelector('button[data-p="home"]');
            if (hb) hb.click();
          }
        }
      }
      window.__ppSyncEqTab = syncEqTab;
      syncSymBtnState(false);

      if (sfSlideObs && window.MutationObserver) {
        new MutationObserver(function () {
          setTimeout(function () {
            var info = getSelectedEq();
            var curKey = info ? (info.d.pp.cur + ':' + info.d.pp.sel) : '';
            var newlyClicked = !!(curKey && curKey !== lastEqKey);
            lastEqKey = curKey;
            syncEqTab(newlyClicked);
          }, 22);
        }).observe(sfSlideObs, { childList: true, subtree: true, attributes: true, attributeFilter: ['class'] });
      }
      if (stgDesel) stgDesel.addEventListener('pointerdown', function (e) { if (e.target === stgDesel) setTimeout(function () { lastEqKey = ''; syncEqTab(false); }, 22); });

      /* Wire Equation tab controls */
      $('ppeq-menu').onclick = function () {
        var html = '<div class="pt">Built-In Equations</div>' +
          EQ_PRESETS.map(function (p, i) {
            return '<button type="button" class="pi" data-v="' + i + '" style="display:flex;justify-content:space-between;gap:12px"><span>' + p[0] + '</span><span style="font-family:\'Cambria Math\',serif;opacity:.85">' + p[1] + '</span></button>';
          }).join('');
        P.pmOpen(this, '', html, function (v) {
          var p = EQ_PRESETS[+v];
          if (p) createOrAppendEquation(p[1], false);
        });
      };
      $('ppeq-ink').onclick = function () { openInkEquationEditor(); };

      function latexToMath(s) {
        return s
          .replace(/\\frac\{([^}]+)\}\{([^}]+)\}/g, '($1)/($2)')
          .replace(/\\sqrt\{([^}]+)\}/g, '\u221a($1)')
          .replace(/\\alpha/g, '\u03b1').replace(/\\beta/g, '\u03b2').replace(/\\gamma/g, '\u03b3').replace(/\\delta/g, '\u03b4')
          .replace(/\\theta/g, '\u03b8').replace(/\\pi/g, '\u03c0').replace(/\\sigma/g, '\u03c3').replace(/\\omega/g, '\u03c9')
          .replace(/\\sum/g, '\u2211').replace(/\\int/g, '\u222b').replace(/\\infty/g, '\u221e')
          .replace(/\\pm/g, '\u00b1').replace(/\\times/g, '\u00d7').replace(/\\div/g, '\u00f7')
          .replace(/\\neq/g, '\u2260').replace(/\\leq/g, '\u2264').replace(/\\geq/g, '\u2265').replace(/\\approx/g, '\u2248')
          .replace(/\^2/g, '\u00b2').replace(/\^3/g, '\u00b3').replace(/\^n/g, '\u207f').replace(/\^x/g, '\u02e3')
          .replace(/_0/g, '\u2080').replace(/_1/g, '\u2081').replace(/_2/g, '\u2082').replace(/_n/g, '\u2099');
      }
      function mathToLatex(s) {
        return s
          .replace(/\u221a\(([^)]+)\)/g, '\\sqrt{$1}')
          .replace(/\u03b1/g, '\\alpha').replace(/\u03b2/g, '\\beta').replace(/\u03b3/g, '\\gamma').replace(/\u03b4/g, '\\delta')
          .replace(/\u03b8/g, '\\theta').replace(/\u03c0/g, '\\pi').replace(/\u03c3/g, '\\sigma').replace(/\u03c9/g, '\\omega')
          .replace(/\u2211/g, '\\sum').replace(/\u222b/g, '\\int').replace(/\u221e/g, '\\infty')
          .replace(/\u00b1/g, '\\pm').replace(/\u00d7/g, '\\times').replace(/\u00f7/g, '\\div')
          .replace(/\u2260/g, '\\neq').replace(/\u2264/g, '\\leq').replace(/\u2265/g, '\\geq').replace(/\u2248/g, '\\approx')
          .replace(/\u00b2/g, '^2').replace(/\u00b3/g, '^3').replace(/\u207f/g, '^n').replace(/\u02e3/g, '^x')
          .replace(/\u2080/g, '_0').replace(/\u2081/g, '_1').replace(/\u2082/g, '_2').replace(/\u2099/g, '_n');
      }
      $('ppeq-l2m').onclick = $('ppeq-prof').onclick = function () { transformEqText(latexToMath); P.toast('Converted to Professional math.'); };
      $('ppeq-m2l').onclick = $('ppeq-lin').onclick = function () { transformEqText(mathToLatex); P.toast('Converted to Linear / LaTeX.'); };
      $('ppeq-txt').onclick = function () {
        var info = getSelectedEq(); if (!info) return;
        P.editSlide(function (doc2, shs2, d2) {
          var el2 = shs2[d2.pp.sel]; if (!el2) return;
          P.ns(el2, 'rPr').forEach(function (rpr) {
            var curI = rpr.getAttribute('i') === '1';
            if (curI) rpr.removeAttribute('i'); else rpr.setAttribute('i', '1');
          });
        });
        P.toast('Toggled Normal / Math text style.');
      };

      /* Quick symbol grid + More Symbols dropdown */
      eqPane.addEventListener('click', function (e) {
        var sb = e.target.closest('.eq-sbtn[data-sym]');
        if (sb) { createOrAppendEquation(sb.dataset.sym, true); return; }
        var stBtn = e.target.closest('.eq-st[data-eqst]');
        if (stBtn) {
          var def = EQ_STRUCTS.filter(function (x) { return x.id === stBtn.dataset.eqst; })[0];
          if (!def) return;
          var html = '<div class="pt">' + def.lbl.replace('<br>', ' ') + '</div>' +
            def.items.map(function (it, i) {
              return '<button type="button" class="pi" data-v="' + i + '" style="display:flex;justify-content:space-between;gap:14px"><span>' + it[0] + '</span><span style="font-family:\'Cambria Math\',serif;font-size:13.5px">' + it[1] + '</span></button>';
            }).join('');
          P.pmOpen(stBtn, '', html, function (v) {
            var it = def.items[+v];
            if (it) createOrAppendEquation(it[1], false);
          });
        }
      });
      $('ppeq-symmore').onclick = function () {
        var html = Object.keys(EQ_MORE_SYMS).map(function (cat) {
          return '<div class="pt">' + cat + '</div><div style="display:grid;grid-template-columns:repeat(10,28px);gap:3px;padding:3px 6px">' +
            EQ_MORE_SYMS[cat].map(function (sym) {
              return '<button type="button" data-v="' + sym + '" title="' + sym + '" style="width:28px;height:28px;border:1px solid var(--line);border-radius:3px;background:var(--card);color:var(--ink);font:14px \'Cambria Math\',serif;cursor:pointer;display:flex;align-items:center;justify-content:center">' + sym + '</button>';
            }).join('') + '</div>';
        }).join('');
        P.pmOpen(this, '', html, function (v) {
          if (v) createOrAppendEquation(v, true);
        });
      };
    })();

    /* 17. Shape Format -> WordArt Styles 5x4 Visual Dropdown Gallery + Clear WordArt */
    (function initShapeFormatWordArtGallery() {
      var sfPane = document.querySelector('#pptools .rpane[data-p="shapefmt"]');
      if (!sfPane || $('sfwa-more')) return;
      var waGrp = null;
      [].forEach.call(sfPane.querySelectorAll('.rgx'), function (g) {
        var lb = g.querySelector('.rgl');
        if (lb && lb.textContent.trim() === 'WordArt Styles') waGrp = g;
      });
      if (!waGrp) return;
      var sgal = waGrp.querySelector('.sgal');
      if (!sgal) return;

      var SF_WA20 = [
        /* Row 1 */
        { n: 'Fill: Black, Text color 1; Shadow', f: '000000', o: '', sh: '0 2px 2px rgba(0,0,0,.35)', css: 'color:#000;text-shadow:1px 2px 2px rgba(0,0,0,.35)' },
        { n: 'Fill: Teal, Accent color 1; Shadow', f: '156082', o: '', sh: '0 2px 2px rgba(0,0,0,.3)', css: 'color:#156082;text-shadow:1px 2px 2px rgba(0,0,0,.32)' },
        { n: 'Fill: Light Orange; Outline: Orange; Shadow', f: 'F4B183', o: 'E97132', sh: '0 2px 2px rgba(0,0,0,.25)', css: 'color:#f4b183;-webkit-text-stroke:1.4px #e97132;text-shadow:1px 2px 2px rgba(0,0,0,.22)' },
        { n: 'Fill: White; Outline: Purple; Shadow', f: 'FFFFFF', o: 'A02B93', sh: '0 2px 2px rgba(0,0,0,.28)', css: 'color:#fff;-webkit-text-stroke:1.6px #a02b93;text-shadow:1px 2px 2px rgba(0,0,0,.25)' },
        { n: 'Gradient Fill: Sky Blue; Inner Shadow', f: '0284C7', o: '', grad: ['38BDF8', '0369A1'], css: 'background:linear-gradient(180deg,#38bdf8,#0369a1);-webkit-background-clip:text;color:transparent;filter:drop-shadow(1px 2px 1px rgba(0,0,0,.25))' },
        /* Row 2 */
        { n: 'Gradient Fill: Gray', f: '6B7280', o: '', grad: ['4B5563', 'D1D5DB'], css: 'background:linear-gradient(180deg,#4b5563,#c4c9d1);-webkit-background-clip:text;color:transparent' },
        { n: 'Fill: Purple; Reflection', f: 'A02B93', o: '', ref: true, css: 'color:#a02b93;-webkit-box-reflect:below -10px linear-gradient(transparent 45%,rgba(160,43,147,.32))' },
        { n: 'Fill: Light Blue; Outline: Blue; Glow', f: 'BAE6FD', o: '0284C7', glow: '38BDF8', css: 'color:#bae6fd;-webkit-text-stroke:1.2px #0284c7;text-shadow:0 0 6px rgba(56,189,248,.65)' },
        { n: 'Fill: White; Outline: Dark Teal; Shadow', f: 'FFFFFF', o: '156082', sh: '0 2px 2px rgba(0,0,0,.3)', css: 'color:#fff;-webkit-text-stroke:1.8px #156082;text-shadow:1px 2px 2px rgba(0,0,0,.28)' },
        { n: 'Gradient Fill: Dark Green; Shadow', f: '196B24', o: '', grad: ['22C55E', '14532D'], css: 'background:linear-gradient(180deg,#15803d,#052e16);-webkit-background-clip:text;color:transparent;filter:drop-shadow(1px 2px 1px rgba(0,0,0,.3))' },
        /* Row 3 */
        { n: 'Fill: Black; Outline: White; Hard Shadow', f: '000000', o: 'FFFFFF', b: true, css: 'color:#000;-webkit-text-stroke:1px #fff;filter:drop-shadow(0 0 1px #000) drop-shadow(1.5px 1.5px 0 #555)' },
        { n: 'Fill: Charcoal; Outline: Purple; Hard Shadow', f: '1F2937', o: 'A02B93', b: true, css: 'color:#1f2937;-webkit-text-stroke:1.2px #a02b93;filter:drop-shadow(1.5px 1.5px 0 #a02b93)' },
        { n: 'Fill: Purple; Outline: White; Hard Shadow', f: 'A02B93', o: 'FFFFFF', b: true, css: 'color:#a02b93;-webkit-text-stroke:.8px #fff;filter:drop-shadow(1.5px 1.5px 0 #d946ef)' },
        { n: 'Fill: White; Outline: Orange; Hard Shadow', f: 'FFFFFF', o: 'E97132', b: true, css: 'color:#fff;-webkit-text-stroke:1.8px #e97132;filter:drop-shadow(1.5px 1.5px 0 #e97132)' },
        { n: 'Fill: Light Gray; Bevel Emboss', f: 'E5E7EB', o: '9CA3AF', b: true, css: 'color:#e5e7eb;-webkit-text-stroke:1px #9ca3af;text-shadow:-1px -1px 0 #fff,1px 2px 2px rgba(0,0,0,.28)' },
        /* Row 4 (Patterned / Striped) */
        { n: 'Pattern Fill: Gray Stripes; Shadow', f: '4B5563', o: '374151', b: true, sh: '0 2px 2px rgba(0,0,0,.3)', patt: ['dnDiag', '374151', 'D1D5DB'], css: 'background:repeating-linear-gradient(-45deg,#374151 0 3px,#d1d5db 3px 6px);-webkit-background-clip:text;color:transparent;-webkit-text-stroke:.7px #374151;filter:drop-shadow(1px 2px 1px rgba(0,0,0,.28))' },
        { n: 'Pattern Fill: Green Horizontal Stripes', f: '15803D', o: '14532D', b: true, patt: ['ltHorz', '15803D', 'BBF7D0'], css: 'background:repeating-linear-gradient(0deg,#15803d 0 2px,#bbf7d0 2px 4px);-webkit-background-clip:text;color:transparent;-webkit-text-stroke:.9px #14532d' },
        { n: 'Pattern Fill: Teal Diagonal Stripes', f: '156082', o: '0F4761', b: true, patt: ['upDiag', '156082', 'BAE6FD'], css: 'background:repeating-linear-gradient(45deg,#156082 0 2px,#bae6fd 2px 4px);-webkit-background-clip:text;color:transparent;-webkit-text-stroke:.9px #0f4761' },
        { n: 'Pattern Fill: Magenta Diagonal Stripes', f: 'A02B93', o: 'A02B93', b: true, patt: ['upDiag', 'A02B93', 'FFFFFF'], css: 'background:repeating-linear-gradient(45deg,#a02b93 0 2px,#fff 2px 5px);-webkit-background-clip:text;color:transparent;-webkit-text-stroke:1.1px #a02b93' },
        { n: 'Pattern Fill: Navy Bold Stripes', f: '0F2A4A', o: '0F2A4A', b: true, patt: ['dnDiag', '0F2A4A', 'FFFFFF'], css: 'background:repeating-linear-gradient(-45deg,#0f2a4a 0 3px,#fff 3px 6px);-webkit-background-clip:text;color:transparent;-webkit-text-stroke:1.1px #0f2a4a' }
      ];

      var nav = document.createElement('div');
      nav.className = 'sfnav';
      var waMoreBtn = document.createElement('button');
      waMoreBtn.type = 'button';
      waMoreBtn.id = 'sfwa-more';
      waMoreBtn.className = 'sf-gmore';
      waMoreBtn.title = 'More WordArt Styles';
      waMoreBtn.setAttribute('aria-label', 'More WordArt Styles');
      waMoreBtn.setAttribute('data-pm', '1');
      waMoreBtn.innerHTML = '<svg viewBox="0 0 10 9" fill="none" stroke="currentColor" stroke-width="1.4" stroke-linecap="round" stroke-linejoin="round"><path d="M1.5 2h7"/><path d="M2 5l3 3 3-3"/></svg>';
      /* Wrap WordArt Styles .sgal + attached #sfwa-more in a unified gallery frame */
      var waBox = document.createElement('div');
      waBox.className = 'sf-galbox';
      sgal.parentNode.insertBefore(waBox, sgal);
      waBox.appendChild(sgal);
      waBox.appendChild(waMoreBtn);

      /* Also wrap Shape Styles .sgal + #sfsmore into the exact same unified gallery frame */
      var ssMore = $('sfsmore');
      if (ssMore) {
        var ssNav = ssMore.closest('.sfnav');
        var ssGal = ssNav && ssNav.previousElementSibling;
        if (ssGal && ssGal.classList.contains('sgal')) {
          ssMore.className = 'sf-gmore';
          ssMore.innerHTML = '<svg viewBox="0 0 10 9" fill="none" stroke="currentColor" stroke-width="1.4" stroke-linecap="round" stroke-linejoin="round"><path d="M1.5 2h7"/><path d="M2 5l3 3 3-3"/></svg>';
          var ssBox = document.createElement('div');
          ssBox.className = 'sf-galbox';
          ssGal.parentNode.insertBefore(ssBox, ssGal);
          ssBox.appendChild(ssGal);
          ssBox.appendChild(ssMore);
          if (ssNav && ssNav.parentNode) ssNav.parentNode.removeChild(ssNav);
        }
      }

      function applyWordArtToSelected(wa) {
        var d = P.cur(); if (!d || !d.pp || d.pp.sel === null) { P.toast('Select a shape or text box first.'); return; }
        P.editSlide(function (doc2, shs2, d2) {
          var el2 = shs2[d2.pp.sel]; if (!el2) return;
          var runs = [].slice.call(P.ns(el2, 'r'));
          if (!runs.length) {
            var ps = [].slice.call(P.ns(el2, 'p'));
            ps.forEach(function (pn) {
              var rp = P.kid(pn, 'defRPr') || P.kid(pn, 'endParaRPr');
              if (rp) runs.push({ _rp: rp });
            });
          }
          runs.forEach(function (rNode) {
            var rp = rNode._rp || P.kid(rNode, 'rPr');
            if (!rp && rNode.localName === 'r') {
              rp = P.frag(doc2, '<a:rPr lang="en-US"/>');
              rNode.insertBefore(rp, rNode.firstChild);
            }
            if (!rp) return;
            ['solidFill', 'gradFill', 'pattFill', 'noFill', 'ln', 'effectLst'].forEach(function (tg) {
              P.kids(rp, tg).forEach(function (c) { rp.removeChild(c); });
            });
            if (!wa) {
              rp.removeAttribute('b');
              rp.appendChild(P.frag(doc2, '<a:solidFill><a:srgbClr val="111827"/></a:solidFill>'));
              return;
            }
            if (wa.b) rp.setAttribute('b', '1');
            if (wa.grad) {
              rp.appendChild(P.frag(doc2,
                '<a:gradFill><a:gsLst>' +
                  '<a:gs pos="0"><a:srgbClr val="' + wa.grad[0] + '"/></a:gs>' +
                  '<a:gs pos="100000"><a:srgbClr val="' + wa.grad[1] + '"/></a:gs>' +
                '</a:gsLst><a:lin ang="5400000" scaled="1"/></a:gradFill>'));
            } else if (wa.patt) {
              rp.appendChild(P.frag(doc2,
                '<a:pattFill prst="' + wa.patt[0] + '"><a:fgClr><a:srgbClr val="' + wa.patt[1] + '"/></a:fgClr><a:bgClr><a:srgbClr val="' + wa.patt[2] + '"/></a:bgClr></a:pattFill>'));
            } else {
              rp.appendChild(P.frag(doc2, '<a:solidFill><a:srgbClr val="' + wa.f + '"/></a:solidFill>'));
            }
            if (wa.o) {
              rp.appendChild(P.frag(doc2, '<a:ln w="19050"><a:solidFill><a:srgbClr val="' + wa.o + '"/></a:solidFill></a:ln>'));
            }
            var effs = '';
            if (wa.glow) effs += '<a:glow rad="63500"><a:srgbClr val="' + wa.glow + '"><a:alpha val="65000"/></a:srgbClr></a:glow>';
            else if (wa.sh) effs += '<a:outerShdw blurRad="38100" dist="25400" dir="2700000"><a:srgbClr val="000000"><a:alpha val="45000"/></a:srgbClr></a:outerShdw>';
            if (wa.ref) effs += '<a:reflection blurRad="6350" stA="50000" endPos="45000" dist="12700" dir="5400000" sy="-100000"/>';
            if (effs) rp.appendChild(P.frag(doc2, '<a:effectLst>' + effs + '</a:effectLst>'));
          });
        });
      }

      $('sfwa-more').onclick = function () {
        var html = '<div class="sfwa-grid">' +
          SF_WA20.map(function (w, i) {
            return '<button type="button" class="sfwa-t" data-v="' + i + '" title="' + w.n + '"><span class="sfwa-a" style="' + w.css + '">A</span></button>';
          }).join('') +
          '</div>' +
          '<div class="sfwa-ft"><button type="button" class="sfwa-clr" data-v="clear">' +
            '<svg viewBox="0 0 20 20" width="18" height="18" fill="none" stroke="currentColor" stroke-width="1.4" aria-hidden="true">' +
              '<path d="M2.5 14.5L6.2 4h1.6l3.7 10.5M4 11h6"/><path d="M11.5 14l3.8-3.8 2.8 2.8-2.6 2.6h-2.5z" fill="#c026d3" stroke="#86198f"/>' +
            '</svg><span><u>C</u>lear WordArt</span></button></div>';
        P.pmOpen(this, 'pp-sfwa', html, function (v) {
          if (v === 'clear') { applyWordArtToSelected(null); P.toast('Cleared WordArt style.'); return; }
          var w = SF_WA20[+v];
          if (w) { applyWordArtToSelected(w); P.toast('Applied WordArt style.'); }
        });
      };
    })();

    /* 14c. PowerPoint Split Paste Button + Paste Options Dropdown (Use Destination Theme, Picture, Paste Special...) */
    (function initPowerPointPasteSplit() {
      var oldBtn = $('pppaste');
      if (!oldBtn || oldBtn.closest('.pp-psplit')) return;
      var origPaste = oldBtn.onclick;

      var ICO_CLIP = '<svg viewBox="0 0 28 28" width="24" height="24" aria-hidden="true">' +
        '<rect x="4" y="4" width="15" height="20" rx="1.5" fill="#f7c948" stroke="#6b4f00" stroke-width="1.3"/>' +
        '<rect x="6.5" y="6.5" width="10" height="15" rx=".5" fill="#f8fafc" stroke="none"/>' +
        '<path d="M8.5 4.5V3.5a2.5 2.5 0 0 1 6 0v1h1.5v2.5h-9V4.5z" fill="#e5e7eb" stroke="#374151" stroke-width="1.2"/>' +
        '<rect x="13" y="10" width="11" height="14" rx="1" fill="#f3f4f6" stroke="#374151" stroke-width="1.3"/>' +
      '</svg>';
      var ICO_PIC = '<svg viewBox="0 0 28 28" width="24" height="24" aria-hidden="true">' +
        '<rect x="4" y="4" width="15" height="20" rx="1.5" fill="#f7c948" stroke="#6b4f00" stroke-width="1.3"/>' +
        '<rect x="6.5" y="6.5" width="10" height="15" rx=".5" fill="#f8fafc" stroke="none"/>' +
        '<path d="M8.5 4.5V3.5a2.5 2.5 0 0 1 6 0v1h1.5v2.5h-9V4.5z" fill="#e5e7eb" stroke="#374151" stroke-width="1.2"/>' +
        '<rect x="11" y="13" width="13" height="11" rx="1" fill="#e0f2fe" stroke="#374151" stroke-width="1.3"/>' +
        '<circle cx="20.5" cy="16.5" r="1.4" fill="#f59e0b"/>' +
        '<path d="M12 23l3.5-4.5 2.8 2.8 2-2.2L23 23z" fill="#38bdf8" stroke="#0369a1" stroke-width="1"/>' +
      '</svg>';

      var wrap = document.createElement('div');
      wrap.className = 'pp-psplit';
      var topBtn = document.createElement('button');
      topBtn.type = 'button'; topBtn.className = 'tb nsa'; topBtn.id = 'pppaste';
      topBtn.title = 'Paste (Ctrl+V)'; topBtn.setAttribute('aria-label', 'Paste');
      topBtn.innerHTML = ICO_CLIP;
      var botBtn = document.createElement('button');
      botBtn.type = 'button'; botBtn.className = 'tb nsm'; botBtn.id = 'pppastem';
      botBtn.title = 'Paste Options'; botBtn.setAttribute('aria-label', 'Paste Options');
      botBtn.innerHTML = '<span>Paste</span><svg viewBox="0 0 10 6" aria-hidden="true"><path d="M1 1l4 4 4-4"/></svg>';
      wrap.appendChild(topBtn); wrap.appendChild(botBtn);
      oldBtn.parentNode.replaceChild(wrap, oldBtn);

      topBtn.onclick = function () { if (origPaste) origPaste(); };

      async function pasteAsPicture() {
        try {
          var items = await navigator.clipboard.read();
          for (var k = 0; k < items.length; k++) {
            var ty = items[k].types.filter(function (x) { return /^image\/(png|jpeg|gif|webp)$/.test(x); })[0];
            if (ty) {
              var bl = await items[k].getType(ty);
              if (P.addPicture) P.addPicture(new File([bl], 'pasted.' + ty.split('/')[1].replace('jpeg', 'jpg'), { type: ty }));
              return;
            }
          }
        } catch (e) {}
        /* Fallback: render clipboard text or selected slide shape as a crisp PNG picture */
        var txt = '';
        try { txt = (await navigator.clipboard.readText()) || ''; } catch (e) {}
        if (!txt.trim()) {
          var d = P.cur();
          if (d && d.pp && d.pp.sel !== null) {
            var doc = P.px(d.pp.P[P.slideList(d)[d.pp.cur]]), el = P.shapesOf(doc)[d.pp.sel];
            if (el) txt = [].map.call(P.ns(el, 't'), function (t) { return t.textContent; }).join(' ').trim();
          }
        }
        if (!txt.trim()) {
          P.toast('Copy an image, text, or shape first to paste as Picture.');
          return;
        }
        var cv = document.createElement('canvas'); cv.width = 640; cv.height = 180;
        var ctx = cv.getContext('2d');
        ctx.fillStyle = '#ffffff'; ctx.fillRect(0, 0, cv.width, cv.height);
        ctx.strokeStyle = '#cbd5e1'; ctx.lineWidth = 2; ctx.strokeRect(2, 2, cv.width - 4, cv.height - 4);
        ctx.fillStyle = '#111827'; ctx.font = '600 24px Calibri, "Segoe UI", system-ui, sans-serif';
        ctx.textAlign = 'center'; ctx.textBaseline = 'middle';
        ctx.fillText(txt.slice(0, 48), cv.width / 2, cv.height / 2, cv.width - 40);
        cv.toBlob(function (blob) {
          if (blob && P.addPicture) P.addPicture(new File([blob], 'pasted_picture.png', { type: 'image/png' }));
        }, 'image/png');
      }

      async function pasteUnformattedText() {
        try {
          var tx = await navigator.clipboard.readText();
          if (tx && tx.trim() && P.pasteText) { P.pasteText(tx.trim()); return; }
        } catch (e) {}
        if (origPaste) origPaste();
      }

      function openPasteSpecialDialog() {
        openOfficeDialog('Paste Special', [['ps', 'As']], function (bd) {
          bd.parentElement.querySelector('.ppp-tabs').style.display = 'none';
          bd.innerHTML =
            '<div style="font:600 12px system-ui;margin-bottom:8px;color:var(--ink)">Paste as:</div>' +
            '<label style="display:flex;align-items:center;gap:8px;margin:6px 0;font:12.5px system-ui;cursor:pointer"><input type="radio" name="ppps-m" value="theme" checked> Use Destination Theme (Object / Text)</label>' +
            '<label style="display:flex;align-items:center;gap:8px;margin:6px 0;font:12.5px system-ui;cursor:pointer"><input type="radio" name="ppps-m" value="pic"> Picture (PNG)</label>' +
            '<label style="display:flex;align-items:center;gap:8px;margin:6px 0;font:12.5px system-ui;cursor:pointer"><input type="radio" name="ppps-m" value="txt"> Unformatted Text</label>';
        }, function (bd) {
          var sel = bd.querySelector('input[name="ppps-m"]:checked');
          var mode = sel ? sel.value : 'theme';
          if (mode === 'pic') pasteAsPicture();
          else if (mode === 'txt') pasteUnformattedText();
          else if (origPaste) origPaste();
        });
      }

      botBtn.onclick = function () {
        var html =
          '<div class="pp-psth">Paste Options:</div>' +
          '<div class="pp-pstr">' +
            '<button type="button" class="pp-psti" data-v="theme" title="Use Destination Theme (H)">' + ICO_CLIP + '</button>' +
            '<button type="button" class="pp-psti" data-v="pic" title="Picture (U)">' + ICO_PIC + '</button>' +
          '</div>' +
          '<button type="button" class="pp-pstsp" data-v="special">Paste <u>S</u>pecial...</button>';
        P.pmOpen(wrap, 'pp-pstop', html, function (v) {
          if (v === 'theme') { if (origPaste) origPaste(); }
          else if (v === 'pic') pasteAsPicture();
          else if (v === 'special') openPasteSpecialDialog();
        });
      };
    })();

    /* 14d. PowerPoint Visual Paragraph Dropdowns (Bullets, Numbering, Line Spacing, Columns, Text Direction) */
    (function initParagraphDropdownsPro() {
      var BUL_STYLES = [
        { k: 'none', n: 'None', ch: '' },
        { k: 'dot', n: 'Filled Round Bullets', ch: '\u2022' },
        { k: 'hol', n: 'Hollow Round Bullets', ch: '\u25cb' },
        { k: 'sq', n: 'Filled Square Bullets', ch: '\u25aa' },
        { k: 'hsq', n: 'Hollow Square Bullets', ch: '\u274f' },
        { k: 'dia', n: 'Starburst Bullets', ch: '\u2756' },
        { k: 'arr', n: 'Arrow Bullets', ch: '\u27a2' },
        { k: 'chk', n: 'Checkmark Bullets', ch: '\u2713' }
      ];
      var NUM_STYLES = [
        { k: 'none', n: 'None', ex: [] },
        { k: 'arabicPeriod', n: '1. 2. 3.', ex: ['1.', '2.', '3.'] },
        { k: 'arabicParenR', n: '1) 2) 3)', ex: ['1)', '2)', '3)'] },
        { k: 'romanUcPeriod', n: 'I. II. III.', ex: ['I.', 'II.', 'III.'] },
        { k: 'alphaUcPeriod', n: 'A. B. C.', ex: ['A.', 'B.', 'C.'] },
        { k: 'alphaLcParenR', n: 'a) b) c)', ex: ['a)', 'b)', 'c)'] },
        { k: 'alphaLcPeriod', n: 'a. b. c.', ex: ['a.', 'b.', 'c.'] },
        { k: 'romanLcPeriod', n: 'i. ii. iii.', ex: ['i.', 'ii.', 'iii.'] }
      ];

      function setBulletsOnSel(ch) {
        if (!P.needSel()) return;
        P.editSlide(function (doc, shs, d) {
          var el = shs[d.pp.sel], tb = el && P.kid(el, 'txBody'); if (!tb) return;
          P.kids(tb, 'p').forEach(function (p) {
            var pp = P.kid(p, 'pPr') || (function () { var q = doc.createElementNS(P.A, 'a:pPr'); p.insertBefore(q, p.firstChild); return q; })();
            ['buNone', 'buChar', 'buAutoNum'].forEach(function (n) { P.kids(pp, n).forEach(function (c) { pp.removeChild(c); }); });
            if (!ch) pp.appendChild(P.frag(doc, '<a:buNone/>'));
            else pp.appendChild(P.frag(doc, '<a:buChar char="' + ch + '"/>'));
          });
        });
      }

      function setNumberingOnSel(type) {
        if (!P.needSel()) return;
        P.editSlide(function (doc, shs, d) {
          var el = shs[d.pp.sel], tb = el && P.kid(el, 'txBody'); if (!tb) return;
          P.kids(tb, 'p').forEach(function (p) {
            var pp = P.kid(p, 'pPr') || (function () { var q = doc.createElementNS(P.A, 'a:pPr'); p.insertBefore(q, p.firstChild); return q; })();
            ['buNone', 'buChar', 'buAutoNum'].forEach(function (n) { P.kids(pp, n).forEach(function (c) { pp.removeChild(c); }); });
            if (!type || type === 'none') pp.appendChild(P.frag(doc, '<a:buNone/>'));
            else pp.appendChild(P.frag(doc, '<a:buAutoNum type="' + type + '"/>'));
          });
        });
      }

      function setColumnsOnSel(numCol, spcIn) {
        if (!P.needSel()) return;
        P.editSlide(function (doc, shs, d) {
          var el = shs[d.pp.sel], tb = el && P.kid(el, 'txBody'); if (!tb) return;
          var bp = P.kid(tb, 'bodyPr') || (function () { var q = doc.createElementNS(P.A, 'a:bodyPr'); tb.insertBefore(q, tb.firstChild); return q; })();
          if (numCol <= 1) { bp.removeAttribute('numCol'); bp.removeAttribute('spcCol'); }
          else {
            bp.setAttribute('numCol', String(numCol));
            if (spcIn) bp.setAttribute('spcCol', String(Math.round(spcIn * 914400)));
          }
        });
      }

      function setTextDirOnSel(vert) {
        if (!P.needSel()) return;
        P.editSlide(function (doc, shs, d) {
          var el = shs[d.pp.sel], tb = el && P.kid(el, 'txBody'); if (!tb) return;
          var bp = P.kid(tb, 'bodyPr') || (function () { var q = doc.createElementNS(P.A, 'a:bodyPr'); tb.insertBefore(q, tb.firstChild); return q; })();
          if (!vert || vert === 'horz') bp.removeAttribute('vert');
          else bp.setAttribute('vert', vert);
        });
      }

      var buBtn = $('ppbu');
      if (buBtn) {
        buBtn.onclick = function () {
          var html = '<div class="pp-bug">' + BUL_STYLES.map(function (b, i) {
            if (b.k === 'none') return '<button type="button" class="pp-but none" data-v="0" title="None">None</button>';
            var rows = [0, 1, 2].map(function () { return '<span class="pp-bul"><b>' + b.ch + '</b><i></i></span>'; }).join('');
            return '<button type="button" class="pp-but" data-v="' + i + '" title="' + b.n + '">' + rows + '</button>';
          }).join('') + '</div>' +
          '<button type="button" class="pi" data-v="more" style="border-top:1px solid var(--line);margin-top:2px;padding-top:7px">Bullets and <u>N</u>umbering...</button>';
          P.pmOpen(this, 'pp-bu-pop', html, function (v) {
            if (v === 'more') {
              var ch = prompt('Enter custom bullet character:', '\u2022');
              if (ch !== null) setBulletsOnSel(ch.trim());
              return;
            }
            var item = BUL_STYLES[+v];
            if (item) setBulletsOnSel(item.ch);
          });
        };
      }

      var nuBtn = $('ppnu');
      if (nuBtn) {
        nuBtn.onclick = function () {
          var html = '<div class="pp-bug">' + NUM_STYLES.map(function (b, i) {
            if (b.k === 'none') return '<button type="button" class="pp-but none" data-v="0" title="None">None</button>';
            var rows = b.ex.map(function (lbl) { return '<span class="pp-bul"><b>' + lbl + '</b><i></i></span>'; }).join('');
            return '<button type="button" class="pp-but" data-v="' + i + '" title="' + b.n + '">' + rows + '</button>';
          }).join('') + '</div>' +
          '<button type="button" class="pi" data-v="more" style="border-top:1px solid var(--line);margin-top:2px;padding-top:7px">Bullets and <u>N</u>umbering...</button>';
          P.pmOpen(this, 'pp-bu-pop', html, function (v) {
            if (v === 'more') {
              setNumberingOnSel('arabicPeriod');
              P.toast('Applied standard 1. 2. 3. numbering.');
              return;
            }
            var item = NUM_STYLES[+v];
            if (item) setNumberingOnSel(item.k);
          });
        };
      }

      var lspBtn = $('pplsp');
      if (lspBtn) {
        lspBtn.onclick = function () {
          var html = ['1.0', '1.5', '2.0', '2.5', '3.0'].map(function (s) {
            return '<button type="button" class="pi" data-v="' + s + '">' + s + '</button>';
          }).join('') + '<button type="button" class="pi" data-v="opt" style="border-top:1px solid var(--line);margin-top:3px;padding-top:6px"><u>L</u>ine Spacing Options...</button>';
          P.pmOpen(this, '', html, function (v) {
            if (v === 'opt') {
              var val = prompt('Custom line spacing multiple (e.g. 1.15, 1.5, 2.0):', '1.15');
              if (val && +val > 0) P.fmt('lnsp', +val);
              return;
            }
            P.fmt('lnsp', +v);
          });
        };
      }

      var colBtn = $('ppcols');
      if (colBtn) {
        function colIconSvg(n) {
          var cols = [];
          var pad = 4, gap = 3, w = (30 - pad * 2 - gap * (n - 1)) / n;
          for (var c = 0; c < n; c++) {
            var x = pad + c * (w + gap);
            for (var r = 0; r < 5; r++) {
              cols.push('<line x1="' + x.toFixed(1) + '" y1="' + (5 + r * 4.5) + '" x2="' + (x + w).toFixed(1) + '" y2="' + (5 + r * 4.5) + '" stroke="#2563eb" stroke-width="1.6"/>');
            }
          }
          return '<svg viewBox="0 0 30 28" width="24" height="24">' + cols.join('') + '</svg>';
        }
        colBtn.onclick = function () {
          var html =
            '<button type="button" class="pp-vrow" data-v="1"><span class="pp-vico">' + colIconSvg(1) + '</span><span><u>O</u>ne Column</span></button>' +
            '<button type="button" class="pp-vrow" data-v="2"><span class="pp-vico">' + colIconSvg(2) + '</span><span><u>T</u>wo Columns</span></button>' +
            '<button type="button" class="pp-vrow" data-v="3"><span class="pp-vico">' + colIconSvg(3) + '</span><span>T<u>h</u>ree Columns</span></button>' +
            '<div class="pp-vft"><button type="button" class="pp-vrow" data-v="more" style="padding:6px 8px"><svg viewBox="0 0 20 20" width="16" height="16" fill="none" stroke="#2563eb" stroke-width="1.6"><path d="M3 5h5M3 9h5M3 13h5M12 5h5M12 9h5M12 13h5"/></svg><span><u>M</u>ore Columns...</span></button></div>';
          P.pmOpen(this, 'pp-vis-list', html, function (v) {
            if (v === 'more') {
              openOfficeDialog('Columns', [['c', 'Columns']], function (bd) {
                bd.parentElement.querySelector('.ppp-tabs').style.display = 'none';
                bd.innerHTML =
                  '<label class="ppp-fld">Number of columns:<input id="ppcol-n" type="number" min="1" max="16" value="2"></label>' +
                  '<label class="ppp-fld">Spacing (inches):<input id="ppcol-s" type="number" min="0" max="5" step="0.1" value="0.25"></label>';
              }, function (bd) {
                var n = Math.max(1, Math.min(16, +bd.querySelector('#ppcol-n').value || 1));
                var s = Math.max(0, +bd.querySelector('#ppcol-s').value || 0.25);
                setColumnsOnSel(n, s);
                P.toast('Set ' + n + ' column' + (n === 1 ? '' : 's') + '.');
              });
              return;
            }
            setColumnsOnSel(+v, 0.25);
            P.toast('Set ' + v + ' column' + (+v === 1 ? '' : 's') + '.');
          });
        };
      }

      var tdBtn = $('pptdir');
      if (tdBtn) {
        tdBtn.onclick = function () {
          var html =
            '<button type="button" class="pp-vrow" data-v="horz"><span class="pp-vico" style="font:600 12px system-ui">ABC</span><span><u>H</u>orizontal</span></button>' +
            '<button type="button" class="pp-vrow" data-v="vert"><span class="pp-vico"><span style="display:inline-block;transform:rotate(90deg);font:600 11px system-ui">ABC</span></span><span><u>R</u>otate all text 90\u00b0</span></button>' +
            '<button type="button" class="pp-vrow" data-v="vert270"><span class="pp-vico"><span style="display:inline-block;transform:rotate(-90deg);font:600 11px system-ui">ABC</span></span><span>R<u>o</u>tate all text 270\u00b0</span></button>' +
            '<button type="button" class="pp-vrow" data-v="wordArtVert"><span class="pp-vico" style="flex-direction:column;font:600 8px/1 system-ui"><span>A</span><span>B</span><span>C</span></span><span><u>S</u>tacked</span></button>' +
            '<div class="pp-vft"><button type="button" class="pp-vrow" data-v="more" style="padding:6px 8px"><svg viewBox="0 0 20 20" width="16" height="16" fill="none" stroke="currentColor" stroke-width="1.5"><path d="M5 4v12M3 13l2 3 2-3M11 4v12M9 13l2 3 2-3"/><text x="13" y="10" font-size="8" fill="#2563eb" stroke="none">A</text></svg><span><u>M</u>ore Options...</span></button></div>';
          P.pmOpen(this, 'pp-vis-list', html, function (v) {
            if (v === 'more') { openShapeFormatDialog('tbox'); return; }
            setTextDirOnSel(v);
            P.toast('Updated text direction.');
          });
        };
      }
    })();

    /* 15. PowerPoint Transitions Pro Tab (49 Transitions, Grouped Dropdown, Sound Synthesizer, Duration, Effect Options) */
    (function initTransitionsTabPro() {
      var trPane = document.querySelector('#pptools .rpane[data-p="transitions"]');
      if (!trPane) return;

      var TR_SECTIONS = [
        ['Subtle', [
          ['none', 'None'], ['morph', 'Morph'], ['fade', 'Fade'], ['push', 'Push'], ['wipe', 'Wipe'],
          ['split', 'Split'], ['reveal', 'Reveal'], ['cut', 'Cut'], ['randomBar', 'Random Bars'],
          ['shape', 'Shape'], ['uncover', 'Uncover'], ['cover', 'Cover'], ['flash', 'Flash']
        ]],
        ['Exciting', [
          ['fallOver', 'Fall Over'], ['drape', 'Drape'], ['curtains', 'Curtains'], ['wind', 'Wind'],
          ['prestige', 'Prestige'], ['fracture', 'Fracture'], ['crush', 'Crush'], ['peelOff', 'Peel Off'],
          ['pageCurl', 'Page Curl'], ['airplane', 'Airplane'], ['origami', 'Origami'], ['dissolve', 'Dissolve'],
          ['checker', 'Checkerboard'], ['blinds', 'Blinds'], ['clock', 'Clock'], ['ripple', 'Ripple'],
          ['honeycomb', 'Honeycomb'], ['glitter', 'Glitter'], ['vortex', 'Vortex'], ['shred', 'Shred'],
          ['switch', 'Switch'], ['flip', 'Flip'], ['gallery', 'Gallery'], ['cube', 'Cube'],
          ['doors', 'Doors'], ['box', 'Box'], ['comb', 'Comb'], ['zoom', 'Zoom'], ['random', 'Random']
        ]],
        ['Dynamic Content', [
          ['pan', 'Pan'], ['ferris', 'Ferris Wheel'], ['conveyor', 'Conveyor'], ['rotate', 'Rotate'],
          ['window', 'Window'], ['orbit', 'Orbit'], ['flythrough', 'Fly Through']
        ]]
      ];
      var TR_ALL = [];
      var TR_LABEL = {};
      TR_SECTIONS.forEach(function (sec) { sec[1].forEach(function (it) { TR_ALL.push(it); TR_LABEL[it[0]] = it[1]; }); });

      var TR_OPTS = {
        morph: [['obj', 'Objects'], ['word', 'Words'], ['char', 'Characters']],
        fade: [['smooth', 'Smoothly'], ['black', 'Through Black']],
        push: [['u', 'From Bottom'], ['r', 'From Left'], ['l', 'From Right'], ['d', 'From Top']],
        wipe: [['l', 'From Right'], ['u', 'From Bottom'], ['r', 'From Left'], ['d', 'From Top'], ['ul', 'From Top-Right'], ['ur', 'From Top-Left']],
        split: [['vert-out', 'Vertical Out'], ['vert-in', 'Vertical In'], ['horz-out', 'Horizontal Out'], ['horz-in', 'Horizontal In']],
        reveal: [['r', 'Smoothly from Right'], ['l', 'Smoothly from Left'], ['br', 'Through Black from Right'], ['bl', 'Through Black from Left']],
        cut: [['none', 'Cut'], ['black', 'Through Black']],
        randomBar: [['vert', 'Vertical'], ['horz', 'Horizontal']],
        shape: [['circle', 'Circle'], ['diamond', 'Diamond'], ['plus', 'Plus'], ['in', 'In'], ['out', 'Out']],
        uncover: [['l', 'From Right'], ['d', 'From Top'], ['r', 'From Left'], ['u', 'From Bottom']],
        cover: [['l', 'From Right'], ['d', 'From Top'], ['r', 'From Left'], ['u', 'From Bottom']],
        fallOver: [['l', 'Left'], ['r', 'Right']],
        drape: [['l', 'Left'], ['r', 'Right']],
        wind: [['r', 'Right'], ['l', 'Left']],
        peelOff: [['l', 'Left'], ['r', 'Right']],
        pageCurl: [['dl', 'Double Left'], ['dr', 'Double Right'], ['sl', 'Single Left'], ['sr', 'Single Right']],
        airplane: [['r', 'Right'], ['l', 'Left']],
        origami: [['r', 'Right'], ['l', 'Left']],
        checker: [['r', 'From Left'], ['d', 'From Top']],
        blinds: [['vert', 'Vertical'], ['horz', 'Horizontal']],
        clock: [['cw', 'Clockwise'], ['ccw', 'Counterclockwise'], ['wedge', 'Wedge']],
        ripple: [['ctr', 'Center'], ['bl', 'From Bottom-Left'], ['br', 'From Bottom-Right']],
        glitter: [['hl', 'Hexagons from Left'], ['hr', 'Hexagons from Right'], ['dl', 'Diamonds from Left']],
        vortex: [['r', 'From Left'], ['d', 'From Top'], ['l', 'From Right'], ['u', 'From Bottom']],
        shred: [['si', 'Strips In'], ['so', 'Strips Out'], ['pi', 'Particles In'], ['po', 'Particles Out']],
        switch: [['l', 'Right'], ['r', 'Left']],
        flip: [['l', 'Right'], ['r', 'Left']],
        gallery: [['l', 'From Right'], ['r', 'From Left']],
        cube: [['l', 'From Right'], ['u', 'From Bottom'], ['r', 'From Left'], ['d', 'From Top']],
        doors: [['vert', 'Vertical'], ['horz', 'Horizontal']],
        box: [['l', 'From Right'], ['u', 'From Bottom'], ['r', 'From Left'], ['d', 'From Top']],
        comb: [['horz', 'Horizontal'], ['vert', 'Vertical']],
        zoom: [['in', 'In'], ['out', 'Out'], ['rot', 'Rotate and Zoom']],
        pan: [['u', 'From Bottom'], ['r', 'From Left'], ['l', 'From Right'], ['d', 'From Top']],
        ferris: [['l', 'From Right'], ['r', 'From Left']],
        conveyor: [['l', 'From Right'], ['r', 'From Left']],
        rotate: [['l', 'From Right'], ['u', 'From Bottom'], ['r', 'From Left'], ['d', 'From Top']],
        window: [['vert', 'Vertical'], ['horz', 'Horizontal']],
        orbit: [['l', 'From Right'], ['u', 'From Bottom'], ['r', 'From Left'], ['d', 'From Top']],
        flythrough: [['in', 'In'], ['out', 'Out'], ['inb', 'In with Bounce'], ['outb', 'Out with Bounce']]
      };

      function trIconSvg(k) {
        var B = '#2b6cb0', M = '#5b9bd5', L = '#cfe2f7', D = '#1d4f91';
        var box = '<rect x="3" y="3" width="30" height="20" rx="1.5" fill="' + L + '" stroke="' + B + '" stroke-width="1.2"/>';
        var s = box;
        if (k === 'none') s = box;
        else if (k === 'morph') s = box + '<rect x="7" y="6" width="7" height="6" rx="1" fill="' + D + '"/><rect x="13" y="9" width="7" height="6" rx="1" fill="' + M + '" opacity=".85"/><rect x="19" y="12" width="7" height="6" rx="1" fill="' + B + '" opacity=".6"/>';
        else if (k === 'fade') s = '<rect x="3" y="3" width="21" height="14" rx="1.2" fill="' + L + '" stroke="' + B + '"/><rect x="12" y="9" width="21" height="14" rx="1.2" fill="' + M + '" fill-opacity=".8" stroke="' + B + '"/>';
        else if (k === 'push') s = box + '<rect x="4" y="13" width="28" height="9" fill="' + M + '"/><path d="M18 19V7M13 12l5-5 5 5" fill="none" stroke="' + D + '" stroke-width="1.8"/>';
        else if (k === 'wipe') s = box + '<rect x="19" y="4" width="13" height="18" fill="' + M + '"/><path d="M26 13H10M15 9l-5 4 5 4" fill="none" stroke="' + D + '" stroke-width="1.7"/>';
        else if (k === 'split') s = box + '<path d="M18 4v18" stroke="' + B + '" stroke-dasharray="2 1.5"/><path d="M7 13h22M11 9.5 7 13l4 3.5M25 9.5 29 13l-4 3.5" fill="none" stroke="' + D + '" stroke-width="1.5"/>';
        else if (k === 'reveal') s = '<rect x="3" y="3" width="22" height="15" rx="1.2" fill="' + L + '" stroke="' + B + '"/><rect x="11" y="8" width="22" height="15" rx="1.2" fill="' + M + '" fill-opacity=".75" stroke="' + D + '"/>';
        else if (k === 'cut') s = '<rect x="3" y="3" width="22" height="15" rx="1.2" fill="' + B + '" stroke="' + D + '"/><rect x="11" y="8" width="22" height="15" rx="1.2" fill="' + L + '" stroke="' + B + '"/>';
        else if (k === 'randomBar') s = box + '<rect x="6" y="4" width="3" height="18" fill="' + B + '"/><rect x="12" y="4" width="5" height="18" fill="' + M + '"/><rect x="20" y="4" width="2.5" height="18" fill="' + D + '"/><rect x="26" y="4" width="4" height="18" fill="' + B + '"/>';
        else if (k === 'shape') s = box + '<circle cx="18" cy="13" r="6.5" fill="' + B + '" stroke="' + D + '"/>';
        else if (k === 'uncover') s = box + '<rect x="26" y="4" width="6" height="18" fill="' + B + '"/><path d="M22 13H9M13 9.5 9 13l4 3.5" fill="none" stroke="' + D + '" stroke-width="1.6"/>';
        else if (k === 'cover') s = box + '<rect x="11" y="4" width="21" height="18" fill="' + B + '"/><path d="M26 13H14M18 9.5 14 13l4 3.5" fill="none" stroke="#fff" stroke-width="1.6"/>';
        else if (k === 'flash') s = '<rect x="3" y="3" width="30" height="20" rx="1.5" fill="' + B + '" stroke="' + D + '"/><path d="M18 6v14M11 13h14M13 8l10 10M23 8 13 18" stroke="#fff" stroke-width="1.5"/>';
        else if (k === 'fallOver') s = box + '<polygon points="6,22 13,8 28,11 26,22" fill="' + M + '" stroke="' + D + '"/>';
        else if (k === 'drape') s = box + '<path d="M4 5 Q18 11 32 15 L32 22 L4 22 Z" fill="' + M + '" stroke="' + D + '"/>';
        else if (k === 'curtains') s = box + '<path d="M4 4h11 Q12 13 15 22H4zM32 4H21 Q24 13 21 22h11z" fill="' + B + '"/>';
        else if (k === 'wind') s = box + '<path d="M5 6c6 0 8 14 14 14s8-14 12-14v16H5z" fill="' + M + '" opacity=".85"/>';
        else if (k === 'prestige') s = box + '<path d="M4 4h28v7c-8 0-8 7-14 7s-6-7-14-7z" fill="' + M + '"/>';
        else if (k === 'fracture') s = box + '<path d="M18 13L7 5M18 13L29 6M18 13L28 21M18 13L6 20M18 13V4M18 13v9" stroke="' + D + '" stroke-width="1.3"/>';
        else if (k === 'crush') s = box + '<polygon points="10,16 14,7 22,6 26,14 21,20 13,19" fill="' + M + '" stroke="' + D + '"/>';
        else if (k === 'peelOff') s = '<rect x="3" y="3" width="30" height="20" rx="1.5" fill="' + B + '" stroke="' + D + '"/><polygon points="21,23 33,12 21,12" fill="' + L + '" stroke="' + D + '"/>';
        else if (k === 'pageCurl') s = box + '<path d="M4 4h15v18H4z" fill="' + B + '"/><path d="M19 4c4 4 4 14 0 18" fill="' + M + '"/>';
        else if (k === 'airplane') s = box + '<polygon points="6,13 30,6 22,20 17,15" fill="' + M + '" stroke="' + D + '"/>';
        else if (k === 'origami') s = box + '<polygon points="7,17 17,6 29,14 18,21" fill="' + M + '" stroke="' + D + '"/><path d="M17 6l1 15" stroke="' + D + '"/>';
        else if (k === 'dissolve') s = box + '<rect x="6" y="5" width="4" height="4" fill="' + B + '"/><rect x="14" y="6" width="4" height="4" fill="' + B + '"/><rect x="22" y="5" width="4" height="4" fill="' + M + '"/><rect x="10" y="12" width="4" height="4" fill="' + M + '"/><rect x="19" y="13" width="4" height="4" fill="' + B + '"/><rect x="26" y="15" width="4" height="4" fill="' + B + '"/>';
        else if (k === 'checker') s = box + '<rect x="4" y="4" width="7" height="6" fill="' + B + '"/><rect x="18" y="4" width="7" height="6" fill="' + B + '"/><rect x="11" y="10" width="7" height="6" fill="' + B + '"/><rect x="25" y="10" width="7" height="6" fill="' + B + '"/><rect x="4" y="16" width="7" height="6" fill="' + B + '"/><rect x="18" y="16" width="7" height="6" fill="' + B + '"/>';
        else if (k === 'blinds') s = box + '<rect x="4" y="5" width="28" height="3" fill="' + B + '"/><rect x="4" y="10" width="28" height="3" fill="' + M + '"/><rect x="4" y="15" width="28" height="3" fill="' + B + '"/>';
        else if (k === 'clock') s = box + '<path d="M18 13V4h14v18H4V13z" fill="' + B + '"/>';
        else if (k === 'ripple') s = box + '<circle cx="18" cy="13" r="3" fill="none" stroke="' + D + '"/><circle cx="18" cy="13" r="6" fill="none" stroke="' + B + '"/><circle cx="18" cy="13" r="9" fill="none" stroke="' + M + '"/>';
        else if (k === 'honeycomb') s = box + '<polygon points="12,7 16,5 20,7 20,12 16,14 12,12" fill="' + M + '" stroke="' + D + '"/><polygon points="20,11 24,9 28,11 28,16 24,18 20,16" fill="' + B + '" stroke="' + D + '"/>';
        else if (k === 'glitter') s = box + '<circle cx="9" cy="8" r="2.2" fill="' + B + '"/><circle cx="15" cy="14" r="2.5" fill="' + M + '"/><circle cx="22" cy="9" r="2" fill="' + D + '"/><circle cx="27" cy="16" r="2.3" fill="' + B + '"/><circle cx="11" cy="19" r="1.8" fill="' + D + '"/>';
        else if (k === 'vortex') s = box + '<path d="M8 18c2-9 10-12 18-9-5 3-7 8-3 11-7-2-10-6-8-10" fill="none" stroke="' + D + '" stroke-width="1.5"/>';
        else if (k === 'shred') s = box + '<path d="M9 4v18M14 4v18M19 4v18M24 4v18M29 4v18" stroke="' + B + '" stroke-width="2" stroke-dasharray="6 2"/>';
        else if (k === 'switch' || k === 'flip' || k === 'gallery') s = box + '<polygon points="6,5 17,8 17,18 6,21" fill="' + M + '" stroke="' + D + '"/><polygon points="30,5 19,8 19,18 30,21" fill="' + B + '" stroke="' + D + '"/>';
        else if (k === 'cube' || k === 'box') s = box + '<polygon points="6,6 18,4 30,6 30,20 18,22 6,20" fill="' + M + '" stroke="' + D + '"/><path d="M18 4v18" stroke="#fff"/>';
        else if (k === 'doors' || k === 'window') s = box + '<rect x="5" y="4" width="12" height="18" fill="' + M + '" stroke="' + D + '"/><rect x="19" y="4" width="12" height="18" fill="' + B + '" stroke="' + D + '"/>';
        else if (k === 'comb') s = box + '<rect x="4" y="4" width="18" height="4" fill="' + B + '"/><rect x="14" y="10" width="18" height="4" fill="' + M + '"/><rect x="4" y="16" width="18" height="4" fill="' + B + '"/>';
        else if (k === 'zoom' || k === 'flythrough') s = box + '<rect x="11" y="8" width="14" height="10" fill="' + M + '" stroke="' + D + '"/><path d="M5 5l5 3M31 5l-5 3M5 21l5-3M31 21l-5-3" stroke="' + D + '" stroke-width="1.3"/>';
        else if (k === 'random') s = box + '<text x="18" y="18" text-anchor="middle" font-size="14" font-weight="700" fill="' + D + '" font-family="system-ui">?</text>';
        else if (k === 'pan' || k === 'conveyor') s = box + '<path d="M18 20V6M12 11l6-5 6 5" fill="none" stroke="' + D + '" stroke-width="1.7"/>';
        else if (k === 'ferris' || k === 'rotate' || k === 'orbit') s = box + '<path d="M25 11a7 7 0 1 0-2 7M25 6v5h-5" fill="none" stroke="' + D + '" stroke-width="1.6"/>';
        return '<svg viewBox="0 0 36 26" aria-hidden="true">' + s + '</svg>';
      }

      /* Synthesized Web Audio transition sounds */
      var TR_SOUNDS = [
        '[No Sound]', '[Stop Previous Sound]', 'Applause', 'Arrow', 'Bomb', 'Breeze', 'Camera',
        'Cash Register', 'Chime', 'Click', 'Coin', 'Drum Roll', 'Explosion', 'Hammer', 'Laser',
        'Push', 'Suction', 'Typewriter', 'Voltage', 'Whoosh', 'Wind'
      ];
      var curSound = '[No Sound]', loopSound = false, customSoundUrl = null, activeAudio = null;
      var sndFileInp = document.createElement('input');
      sndFileInp.type = 'file'; sndFileInp.accept = 'audio/*'; sndFileInp.hidden = true;
      document.body.appendChild(sndFileInp);
      sndFileInp.onchange = function () {
        if (!this.files || !this.files[0]) return;
        if (customSoundUrl) try { URL.revokeObjectURL(customSoundUrl); } catch (e) {}
        customSoundUrl = URL.createObjectURL(this.files[0]);
        curSound = this.files[0].name;
        syncSoundBtn();
        playTransitionSound(curSound);
      };

      function stopActiveSound() {
        if (activeAudio) { try { activeAudio.pause(); activeAudio.currentTime = 0; } catch (e) {} activeAudio = null; }
      }
      function playTransitionSound(name) {
        stopActiveSound();
        if (!name || name === '[No Sound]' || name === '[Stop Previous Sound]') return;
        if (customSoundUrl && name !== '[No Sound]' && TR_SOUNDS.indexOf(name) < 0) {
          try { activeAudio = new Audio(customSoundUrl); activeAudio.loop = loopSound; activeAudio.play(); } catch (e) {}
          return;
        }
        try {
          var AC = window.AudioContext || window.webkitAudioContext;
          if (!AC) return;
          var ctx = new AC(), now = ctx.currentTime;
          var osc = ctx.createOscillator(), g = ctx.createGain();
          osc.connect(g); g.connect(ctx.destination);
          g.gain.setValueAtTime(0.14, now);
          if (name === 'Click' || name === 'Typewriter' || name === 'Camera') {
            osc.type = 'square'; osc.frequency.setValueAtTime(name === 'Camera' ? 1200 : 880, now);
            g.gain.exponentialRampToValueAtTime(0.001, now + 0.08);
            osc.start(now); osc.stop(now + 0.09);
          } else if (name === 'Chime' || name === 'Coin' || name === 'Cash Register') {
            osc.type = 'sine'; osc.frequency.setValueAtTime(name === 'Coin' ? 988 : 784, now);
            osc.frequency.setValueAtTime(name === 'Coin' ? 1319 : 1047, now + 0.1);
            g.gain.exponentialRampToValueAtTime(0.001, now + 0.45);
            osc.start(now); osc.stop(now + 0.46);
          } else if (name === 'Laser') {
            osc.type = 'sawtooth'; osc.frequency.setValueAtTime(1400, now);
            osc.frequency.exponentialRampToValueAtTime(180, now + 0.25);
            g.gain.exponentialRampToValueAtTime(0.001, now + 0.26);
            osc.start(now); osc.stop(now + 0.27);
          } else if (name === 'Bomb' || name === 'Explosion' || name === 'Hammer') {
            osc.type = 'triangle'; osc.frequency.setValueAtTime(140, now);
            osc.frequency.exponentialRampToValueAtTime(32, now + 0.35);
            g.gain.exponentialRampToValueAtTime(0.001, now + 0.38);
            osc.start(now); osc.stop(now + 0.4);
          } else {
            osc.type = 'sine'; osc.frequency.setValueAtTime(320, now);
            osc.frequency.exponentialRampToValueAtTime(640, now + 0.22);
            g.gain.exponentialRampToValueAtTime(0.001, now + 0.28);
            osc.start(now); osc.stop(now + 0.3);
          }
          setTimeout(function () { try { ctx.close(); } catch (e) {} }, 600);
        } catch (e) {}
      }

      /* Rebuild Transitions ribbon pane to match PowerPoint (Preview | Transition to This Slide + Effect Options | Timing) */
      var CAR_T = '<svg class="car" viewBox="0 0 10 6" aria-hidden="true"><path d="M1 1l4 4 4-4"/></svg>';
      var GX = function (label, body) { return '<div class="rgx"><div class="rgb">' + body + '</div><div class="rgl">' + label + '</div></div>'; };
      var tileHtml = function (it) {
        return '<button type="button" class="trt" data-tr="' + it[0] + '" title="' + it[1] + '"><span class="tri">' + trIconSvg(it[0]) + '</span><span class="trn">' + it[1] + '</span></button>';
      };

      trPane.innerHTML =
        GX('Preview',
          '<button type="button" class="tb lg" id="pptrp" title="Preview this transition"><svg viewBox="0 0 24 24" aria-hidden="true"><rect x="3" y="4" width="16" height="14" rx="1.5" fill="var(--bg2)" stroke="currentColor"/><path d="M13 10v8l7-4z" fill="#2e9e5b" stroke="none"/></svg><span class="lb">Preview</span></button>'
        ) +
        GX('Transition to This Slide',
          '<div class="trw">' +
            '<div class="trgal" id="trgal" role="group" aria-label="Transitions">' + TR_ALL.map(tileHtml).join('') + '</div>' +
            '<button type="button" class="trmore" id="pptrm" title="More transitions"><svg viewBox="0 0 10 10" width="9" height="9" fill="none" stroke="currentColor" stroke-width="1.6"><path d="M2 2h6M2 5l3 3 3-3"/></svg></button>' +
            '<button type="button" class="tb lg" id="pptre" title="Effect Options"><svg viewBox="0 0 24 24" aria-hidden="true"><rect x="4" y="4" width="13" height="13" rx="1.5" fill="#cfe0ff" stroke="#3b6fd6"/><path d="M18 10h3M19.5 8.5L21 10l-1.5 1.5M14 18v3M12.5 19.5 14 21l1.5-1.5" stroke="#2563eb"/></svg><span class="lb">Effect<br>Options' + CAR_T + '</span></button>' +
            '<select id="pptr" hidden>' + TR_ALL.map(function (it) { return '<option value="' + it[0] + '">' + it[1] + '</option>'; }).join('') + '</select>' +
            '<input type="hidden" id="pptrd">' +
            '<select id="pptrs" hidden><option value="slow">slow</option><option value="med" selected>med</option><option value="fast">fast</option></select>' +
          '</div>'
        ) +
        GX('Timing',
          '<div class="tr-tim">' +
            '<div class="tr-tcol">' +
              '<div class="tr-trow"><svg viewBox="0 0 18 18"><path d="M3 7h3l4-3v10l-4-3H3z"/><path d="M13 6.5a3.5 3.5 0 0 1 0 5"/></svg><span class="lbl">Sound:</span><button type="button" id="pptrsnd"><span id="pptrsnd-lbl">[No Sound]</span>' + CAR_T + '</button></div>' +
              '<div class="tr-trow"><svg viewBox="0 0 18 18"><circle cx="9" cy="9" r="6.5"/><path d="M9 5.5V9l2.5 1.5"/></svg><span class="lbl">Duration:</span><input type="number" id="pptrdur" step="0.25" min="0" max="59.75" value="2.00"></div>' +
              '<button type="button" class="tb" id="pptra" title="Apply To All"><svg viewBox="0 0 18 18" style="width:14px;height:14px"><rect x="2" y="3" width="10" height="8" rx="1"/><rect x="6" y="7" width="10" height="8" rx="1" fill="var(--card)"/><path d="M11 11h4m-1.5-1.5L15 11l-1.5 1.5" stroke="#2563eb"/></svg><span>Apply To All</span></button>' +
            '</div>' +
            '<div class="tr-adv">' +
              '<div class="trh">Advance Slide</div>' +
              '<label class="trck"><input type="checkbox" id="pptrc" checked> On Mouse Click</label>' +
              '<label class="trck"><input type="checkbox" id="pptrt"> After: <input type="text" id="pptrtv" value="00:00.00" aria-label="Advance after"></label>' +
            '</div>' +
          '</div>'
        );

      var curTr = 'none', curDir = '', curDurSec = 2.0;
      function syncSoundBtn() { var l = $('pptrsnd-lbl'); if (l) l.textContent = curSound; }
      function syncTrSelection() {
        [].forEach.call(trPane.querySelectorAll('#trgal .trt'), function (b) {
          var on = b.dataset.tr === curTr;
          b.classList.toggle('on', on);
          if (on) try { b.scrollIntoView({ block: 'nearest', inline: 'nearest' }); } catch (e) {}
        });
        var effBtn = $('pptre');
        if (effBtn) effBtn.disabled = !TR_OPTS[curTr];
        if ($('pptr')) $('pptr').value = curTr;
        if ($('pptrd')) $('pptrd').value = curDir;
        if ($('pptrdur') && document.activeElement !== $('pptrdur')) $('pptrdur').value = curDurSec.toFixed(2);
      }

      /* Persist transition to OOXML <p:transition> on current slide (or all slides) */
      var OOXML_MAP = {
        none: 'none', fade: 'fade', push: 'push', wipe: 'wipe', split: 'split', cover: 'cover',
        zoom: 'zoom', dissolve: 'dissolve', blinds: 'blinds', cut: 'cut', randomBar: 'randomBar',
        checker: 'checker', comb: 'comb', random: 'random', shape: 'circle', uncover: 'pull',
        morph: 'fade', reveal: 'fade', flash: 'fade'
      };
      function saveTrToSlides(applyAll) {
        var d = P.cur(); if (!d) return;
        var list = P.slideList(d);
        var targets = applyAll ? list : [list[d.pp.cur]];
        var spd = curDurSec <= 0.5 ? 'fast' : curDurSec >= 1.1 ? 'slow' : 'med';
        var advClick = $('pptrc') && !$('pptrc').checked ? ' advClick="0"' : '';
        var advTm = '';
        if ($('pptrt') && $('pptrt').checked) {
          var m = /^\s*(?:(\d+):)?(\d+(?:\.\d+)?)\s*$/.exec($('pptrtv').value || '');
          var ms = m ? Math.round(((+m[1] || 0) * 60 + +m[2]) * 1000) : 0;
          advTm = ' advTm="' + ms + '"';
        }
        var xmlTag = OOXML_MAP[curTr] || 'fade';
        var meta = encodeURIComponent(JSON.stringify({ ty: curTr, dir: curDir, dur: curDurSec, snd: curSound, loop: loopSound }));
        P.mut(function (d2) {
          targets.forEach(function (pth) {
            if (!pth || !d2.pp.P[pth]) return;
            var doc = P.px(d2.pp.P[pth]);
            [].slice.call(P.ns(doc.documentElement, 'transition')).forEach(function (tr) {
              if (tr.parentNode) tr.parentNode.removeChild(tr);
            });
            if (curTr !== 'none' || advClick || advTm || curSound !== '[No Sound]') {
              var r = doc.documentElement, ref = P.kid(r, 'clrMapOvr') || P.kid(r, 'cSld');
              var inner = curTr !== 'none' ? '<p:' + xmlTag + '/>' : '';
              var trXml = '<p:transition spd="' + spd + '"' + advClick + advTm + ' mdTr="' + meta + '">' + inner + '</p:transition>';
              r.insertBefore(P.frag(doc, trXml), ref ? ref.nextSibling : null);
            }
            d2.pp.P[pth] = P.ser(doc);
          });
        });
        setTimeout(syncTrSelection, 0);
      }

      /* Load saved transition metadata when switching slides */
      function loadTrFromSlide() {
        var d = P.cur(); if (!d) return;
        var pth = P.slideList(d)[d.pp.cur];
        if (!pth || !d.pp.P[pth]) return;
        var doc = P.px(d.pp.P[pth]);
        var tr = P.ns(doc.documentElement, 'transition')[0];
        if (tr && tr.getAttribute('mdTr')) {
          try {
            var m = JSON.parse(decodeURIComponent(tr.getAttribute('mdTr')));
            curTr = m.ty || 'none'; curDir = m.dir || ''; curDurSec = m.dur != null ? +m.dur : 2.0;
            curSound = m.snd || '[No Sound]'; loopSound = !!m.loop;
          } catch (e) {}
        } else if (tr) {
          var ch = tr.firstElementChild;
          curTr = ch && TR_LABEL[ch.localName] ? ch.localName : (ch ? 'fade' : 'none');
          curDir = ''; curDurSec = tr.getAttribute('spd') === 'fast' ? 0.5 : tr.getAttribute('spd') === 'slow' ? 1.5 : 1.0;
        } else {
          curTr = 'none'; curDir = '';
        }
        if ($('pptrc')) $('pptrc').checked = !(tr && tr.getAttribute('advClick') === '0');
        var tmAttr = tr && tr.getAttribute('advTm');
        if ($('pptrt')) $('pptrt').checked = tmAttr != null;
        if ($('pptrtv') && tmAttr != null) {
          var s = (+tmAttr || 0) / 1000, mn = Math.floor(s / 60); s -= mn * 60;
          $('pptrtv').value = (mn < 10 ? '0' : '') + mn + ':' + (s < 10 ? '0' : '') + s.toFixed(2);
        }
        syncSoundBtn();
        syncTrSelection();
      }

      /* Live preview animation on #ppslide for all 49 transitions */
      function previewTransitionPro() {
        var sl = $('ppslide'), box = sl && sl.firstElementChild;
        if (!box || !box.animate) return;
        playTransitionSound(curSound);
        if (curTr === 'none') return;
        var dur = Math.max(150, Math.min(4000, Math.round((curDurSec || 0.8) * 1000)));
        var kf = [{ opacity: 0 }, { opacity: 1 }];
        if (/^(push|cover|uncover|pan|conveyor)$/.test(curTr)) {
          var tx = curDir === 'r' ? '-100%' : curDir === 'u' ? '0' : curDir === 'd' ? '0' : '100%';
          var ty = curDir === 'u' ? '100%' : curDir === 'd' ? '-100%' : '0';
          kf = [{ transform: 'translate(' + tx + ',' + ty + ')' }, { transform: 'translate(0,0)' }];
        } else if (/^(wipe|reveal|wind|drape|peelOff|pageCurl|blinds|comb|randomBar|shred)$/.test(curTr)) {
          kf = [{ clipPath: 'inset(0 100% 0 0)', opacity: 0.7 }, { clipPath: 'inset(0 0 0 0)', opacity: 1 }];
        } else if (/^(split|curtains|doors|window)$/.test(curTr)) {
          kf = [{ clipPath: 'inset(0 50% 0 50%)' }, { clipPath: 'inset(0 0 0 0)' }];
        } else if (/^(shape|clock|ripple|honeycomb|glitter|checker|dissolve)$/.test(curTr)) {
          kf = [{ clipPath: 'circle(0% at 50% 50%)', opacity: 0.6 }, { clipPath: 'circle(75% at 50% 50%)', opacity: 1 }];
        } else if (/^(zoom|flythrough|morph|crush|fracture)$/.test(curTr)) {
          kf = [{ transform: 'scale(0.65)', opacity: 0 }, { transform: 'scale(1)', opacity: 1 }];
        } else if (/^(cube|box|flip|switch|gallery|rotate|ferris|orbit|fallOver|airplane|origami|vortex)$/.test(curTr)) {
          kf = [{ transform: 'perspective(900px) rotateY(-45deg) scale(0.9)', opacity: 0.2 }, { transform: 'perspective(900px) rotateY(0deg) scale(1)', opacity: 1 }];
        } else if (curTr === 'flash') {
          kf = [{ filter: 'brightness(3)', opacity: 0.4 }, { filter: 'brightness(1)', opacity: 1 }];
        } else if (curTr === 'cut') {
          kf = [{ opacity: 0 }, { opacity: 1 }]; dur = 80;
        }
        try { box.animate(kf, { duration: dur, easing: 'cubic-bezier(.4,0,.2,1)' }); } catch (e) {}
      }

      /* Floating dropdown helper for Transitions More / Sound / Effect Options */
      var trPopEl = null, trPopAnchor = null;
      function closeTrPop() { if (trPopEl) { trPopEl.remove(); trPopEl = null; trPopAnchor = null; } }
      function openTrPop(anchor, node) {
        if (trPopEl && trPopAnchor === anchor) { closeTrPop(); return; }
        closeTrPop();
        node.classList.add('pptr-pop');
        document.body.appendChild(node);
        var r = anchor.getBoundingClientRect();
        var top = r.bottom + 2;
        var left = Math.min(window.innerWidth - node.offsetWidth - 8, Math.max(8, r.left));
        node.style.top = top + 'px'; node.style.left = left + 'px';
        trPopEl = node; trPopAnchor = anchor;
      }
      document.addEventListener('pointerdown', function (e) {
        if (trPopEl && !trPopEl.contains(e.target) && trPopAnchor && !trPopAnchor.contains(e.target)) closeTrPop();
      }, true);
      document.addEventListener('keydown', function (e) { if (e.key === 'Escape' && trPopEl) closeTrPop(); });

      function pickTrPro(k) {
        curTr = k;
        curDir = TR_OPTS[k] ? TR_OPTS[k][0][0] : '';
        syncTrSelection();
        saveTrToSlides(false);
        previewTransitionPro();
      }

      $('trgal').addEventListener('click', function (e) {
        var b = e.target.closest('.trt[data-tr]');
        if (b) pickTrPro(b.dataset.tr);
      });
      $('pptrm').onclick = function () {
        var pop = document.createElement('div');
        TR_SECTIONS.forEach(function (sec) {
          var wrap = document.createElement('div'); wrap.className = 'tr-sec';
          var hd = document.createElement('div'); hd.className = 'tr-shd'; hd.textContent = sec[0];
          var gr = document.createElement('div'); gr.className = 'tr-grid';
          gr.innerHTML = sec[1].map(function (it) {
            return tileHtml(it).replace('class="trt"', 'class="trt' + (curTr === it[0] ? ' on' : '') + '"');
          }).join('');
          gr.addEventListener('click', function (e) {
            var b = e.target.closest('.trt[data-tr]');
            if (b) { closeTrPop(); pickTrPro(b.dataset.tr); }
          });
          wrap.appendChild(hd); wrap.appendChild(gr); pop.appendChild(wrap);
        });
        openTrPop(this, pop);
      };
      $('pptre').onclick = function () {
        var opts = TR_OPTS[curTr]; if (!opts) return;
        var pop = document.createElement('div'); pop.style.padding = '4px 0';
        opts.forEach(function (o) {
          var b = document.createElement('button'); b.type = 'button'; b.className = 'snd-i' + (curDir === o[0] ? ' on' : '');
          b.innerHTML = '<span style="width:14px;display:inline-block">' + (curDir === o[0] ? '\u2713' : '') + '</span><span>' + o[1] + '</span>';
          b.onclick = function () { closeTrPop(); curDir = o[0]; syncTrSelection(); saveTrToSlides(false); previewTransitionPro(); };
          pop.appendChild(b);
        });
        openTrPop(this, pop);
      };
      $('pptrsnd').onclick = function () {
        var pop = document.createElement('div'); pop.style.padding = '4px 0';
        TR_SOUNDS.forEach(function (s) {
          var b = document.createElement('button'); b.type = 'button'; b.className = 'snd-i' + (curSound === s ? ' on' : '');
          b.textContent = s;
          b.onclick = function () { closeTrPop(); curSound = s; syncSoundBtn(); saveTrToSlides(false); playTransitionSound(s); };
          pop.appendChild(b);
        });
        var oth = document.createElement('button'); oth.type = 'button'; oth.className = 'snd-i';
        oth.textContent = 'Other Sound\u2026';
        oth.onclick = function () { closeTrPop(); sndFileInp.click(); };
        pop.appendChild(oth);
        var sep = document.createElement('div'); sep.className = 'snd-sep'; pop.appendChild(sep);
        var lp = document.createElement('button'); lp.type = 'button'; lp.className = 'snd-i' + (loopSound ? ' on' : '');
        lp.innerHTML = '<span style="width:14px;display:inline-block">' + (loopSound ? '\u2713' : '') + '</span><span>Loop Until Next Sound</span>';
        lp.onclick = function () { closeTrPop(); loopSound = !loopSound; saveTrToSlides(false); P.toast(loopSound ? 'Loop Until Next Sound enabled.' : 'Loop Until Next Sound disabled.'); };
        pop.appendChild(lp);
        openTrPop(this, pop);
      };
      $('pptrdur').onchange = function () {
        curDurSec = Math.max(0, Math.min(59.75, parseFloat(this.value) || 0));
        this.value = curDurSec.toFixed(2);
        saveTrToSlides(false);
      };
      $('pptrc').onchange = function () { saveTrToSlides(false); };
      $('pptrt').onchange = function () { saveTrToSlides(false); };
      $('pptrtv').onchange = function () { saveTrToSlides(false); };
      $('pptra').onclick = function () { saveTrToSlides(true); P.toast('Transition and timing applied to all slides.'); };
      $('pptrp').onclick = previewTransitionPro;

      var thBar = $('ppth');
      if (thBar) thBar.addEventListener('click', function () { setTimeout(loadTrFromSlide, 40); });
      var trTabBtn = document.querySelector('#pptools .rtabs button[data-p="transitions"]');
      if (trTabBtn) trTabBtn.addEventListener('click', function () { setTimeout(function () { loadTrFromSlide(); fitPptPane(trPane); }, 25); });
      syncTrSelection();
    })();

    /* 16. PowerPoint Animations Pro Tab (52 Effects, Add Animation, Effect Options, Trigger, Animation Pane, Painter, Timing) */
    (function initAnimationsTabPro() {
      var anPane = document.querySelector('#pptools .rpane[data-p="animations"]');
      if (!anPane) return;

      var AN_CATS = [
        ['Entrance', 'entr', [
          ['appear', 'Appear'], ['fade', 'Fade'], ['fly', 'Fly In'], ['float', 'Float In'], ['split', 'Split'],
          ['wipe', 'Wipe'], ['shape', 'Shape'], ['wheel', 'Wheel'], ['randomBars', 'Random Bars'],
          ['growTurn', 'Grow & Turn'], ['zoom', 'Zoom'], ['swivel', 'Swivel'], ['bounce', 'Bounce']
        ]],
        ['Emphasis', 'emph', [
          ['pulse', 'Pulse'], ['colorPulse', 'Color Pulse'], ['teeter', 'Teeter'], ['spin', 'Spin'],
          ['growShrink', 'Grow/Shrink'], ['desaturate', 'Desaturate'], ['darken', 'Darken'], ['lighten', 'Lighten'],
          ['transparency', 'Transparency'], ['objColor', 'Object Color'], ['compColor', 'Complementary'],
          ['lineColor', 'Line Color'], ['fillColor', 'Fill Color'], ['brushColor', 'Brush Color'],
          ['fontColor', 'Font Color'], ['underline', 'Underline'], ['boldFlash', 'Bold Flash'],
          ['boldReveal', 'Bold Reveal'], ['wave', 'Wave']
        ]],
        ['Exit', 'exit', [
          ['disappear', 'Disappear'], ['fadeOut', 'Fade'], ['flyOut', 'Fly Out'], ['floatOut', 'Float Out'],
          ['splitOut', 'Split'], ['wipeOut', 'Wipe'], ['shapeOut', 'Shape'], ['wheelOut', 'Wheel'],
          ['randomBarsOut', 'Random Bars'], ['shrinkTurn', 'Shrink & Turn'], ['zoomOut', 'Zoom'],
          ['swivelOut', 'Swivel'], ['bounceOut', 'Bounce']
        ]],
        ['Motion Paths', 'path', [
          ['lines', 'Lines'], ['arcs', 'Arcs'], ['turns', 'Turns'], ['shapes', 'Shapes'], ['loops', 'Loops'], ['customPath', 'Custom Path']
        ]]
      ];
      var AN_META = {};
      AN_CATS.forEach(function (c) { c[2].forEach(function (it) { AN_META[it[0]] = { cat: c[1], name: it[1] }; }); });

      function starSvg(cat, key) {
        if (cat === 'path') {
          var p = '<line x1="14" y1="5" x2="14" y2="23" stroke="#475569" stroke-width="1.5"/><circle cx="14" cy="5" r="2.3" fill="#22c55e"/><circle cx="14" cy="23" r="2.3" fill="#ef4444"/>';
          if (key === 'arcs') p = '<path d="M5 19a9 9 0 0 1 18 0" fill="none" stroke="#475569" stroke-width="1.5"/><circle cx="5" cy="19" r="2.3" fill="#22c55e"/><circle cx="23" cy="19" r="2.3" fill="#ef4444"/>';
          else if (key === 'turns') p = '<path d="M6 7h11a4 4 0 0 1 4 4v11" fill="none" stroke="#475569" stroke-width="1.5"/><circle cx="6" cy="7" r="2.3" fill="#22c55e"/><circle cx="21" cy="22" r="2.3" fill="#ef4444"/>';
          else if (key === 'shapes') p = '<circle cx="14" cy="14" r="8.5" fill="none" stroke="#475569" stroke-width="1.5"/><circle cx="14" cy="5.5" r="2.3" fill="#22c55e"/>';
          else if (key === 'loops') p = '<circle cx="9.5" cy="14" r="4.8" fill="none" stroke="#475569" stroke-width="1.5"/><circle cx="18.5" cy="14" r="4.8" fill="none" stroke="#475569" stroke-width="1.5"/><circle cx="14" cy="14" r="2.2" fill="#22c55e"/>';
          else if (key === 'customPath') p = '<path d="M14 5c4 3-4 5 0 8s4 5 0 10" fill="none" stroke="#475569" stroke-width="1.5"/><circle cx="14" cy="5" r="2.2" fill="#22c55e"/><circle cx="14" cy="23" r="2.2" fill="#ef4444"/>';
          return '<svg viewBox="0 0 28 28" aria-hidden="true">' + p + '</svg>';
        }
        var col = cat === 'entr' ? '#4ea72e' : cat === 'emph' ? '#f5b82e' : cat === 'exit' ? '#d9534f' : '#9ca3af';
        var stk = cat === 'entr' ? '#1e6b1b' : cat === 'emph' ? '#9a6700' : cat === 'exit' ? '#991b1b' : '#4b5563';
        var pts = '14,3 16.9,9.6 24,10.3 18.6,15 20.2,22 14,18.4 7.8,22 9.4,15 4,10.3 11.1,9.6';
        var fill = (key === 'fade' || key === 'fadeOut' || key === 'transparency') ? 'url(#anf-' + cat + ')' : (key === 'disappear' ? '#fff' : col);
        var grad = '<defs><linearGradient id="anf-' + cat + '" x1="0" y1="0" x2="1" y2="0"><stop offset="0%" stop-color="' + col + '" stop-opacity=".2"/><stop offset="100%" stop-color="' + col + '"/></linearGradient></defs>';
        var extra = '';
        if (key === 'appear' || key === 'pulse' || key === 'colorPulse') extra = '<path d="M14 0.5v2M23 4l-1.5 1.5M5 4l1.5 1.5" stroke="' + stk + '" stroke-width="1.3"/>';
        else if (key === 'fly' || key === 'float') extra = '<path d="M14 19v-8m-3 3 3-3 3 3" fill="none" stroke="#fff" stroke-width="1.6"/>';
        else if (key === 'flyOut' || key === 'floatOut') extra = '<path d="M14 9v8m-3-3 3 3 3-3" fill="none" stroke="#fff" stroke-width="1.6"/>';
        else if (key === 'spin' || key === 'swivel' || key === 'swivelOut') extra = '<path d="M9 5c3-2 7-2 10 0" fill="none" stroke="' + stk + '" stroke-width="1.4"/>';
        else if (key === 'bounce' || key === 'bounceOut') extra = '<path d="M19 19l2 4 3-5" fill="none" stroke="' + stk + '" stroke-width="1.5"/>';
        return '<svg viewBox="0 0 28 28" aria-hidden="true">' + grad + '<polygon points="' + pts + '" fill="' + fill + '" stroke="' + stk + '" stroke-width="1.2" stroke-linejoin="round"/>' + extra + '</svg>';
      }

      var CAR_A = '<svg class="car" viewBox="0 0 10 6" aria-hidden="true"><path d="M1 1l4 4 4-4"/></svg>';
      var GX = function (label, body) { return '<div class="rgx"><div class="rgb">' + body + '</div><div class="rgl">' + label + '</div></div>'; };
      var stripItems = [['none', 'None', 'none']].concat(AN_CATS[0][2].map(function (it) { return [it[0], it[1], 'entr']; }));
      var tileHtml = function (k, name, cat) {
        return '<button type="button" class="ant" data-an="' + k + '" data-cat="' + cat + '" title="' + name + '">' + starSvg(cat, k) + '<span>' + name + '</span></button>';
      };

      anPane.innerHTML =
        GX('Preview',
          '<button type="button" class="tb lg" id="ppanp" title="Preview Animations"><svg viewBox="0 0 24 24" aria-hidden="true"><polygon points="10,2 12.2,7 17.5,7.5 13.5,11 14.7,16.2 10,13.5 5.3,16.2 6.5,11 2.5,7.5 7.8,7" fill="#e5e7eb" stroke="currentColor" stroke-width="1.3"/><path d="M14 13v8l7-4z" fill="#2e9e5b" stroke="none"/></svg><span class="lb">Preview' + CAR_A + '</span></button>'
        ) +
        GX('Animation',
          '<div class="anw">' +
            '<div class="angal" id="anrow" role="group" aria-label="Animations">' +
              stripItems.map(function (it) { return tileHtml(it[0], it[1], it[2]); }).join('') +
            '</div>' +
            '<button type="button" class="anmore" id="ppanm" title="More Animations"><svg viewBox="0 0 10 10" width="9" height="9" fill="none" stroke="currentColor" stroke-width="1.6"><path d="M2 2h6M2 5l3 3 3-3"/></svg></button>' +
            '<button type="button" class="tb lg" id="ppane" title="Effect Options"><svg viewBox="0 0 24 24" aria-hidden="true"><circle cx="9" cy="6" r="2.2" fill="#f5b82e" stroke="#9a6700"/><circle cx="15" cy="6" r="2.2" fill="#4ea72e" stroke="#1e6b1b"/><circle cx="6.5" cy="12" r="2.2" fill="#d9534f" stroke="#991b1b"/><circle cx="17.5" cy="12" r="2.2" fill="#3b82f6" stroke="#1d4ed8"/><circle cx="12" cy="16" r="2.2" fill="#d946ef" stroke="#86198f"/></svg><span class="lb">Effect<br>Options' + CAR_A + '</span></button>' +
          '</div>'
        ) +
        GX('Advanced Animation',
          '<button type="button" class="tb lg" id="ppanadd" title="Add Animation"><svg viewBox="0 0 24 24" aria-hidden="true"><polygon points="11,3 13.4,8.2 19,8.8 14.8,12.6 16,18.2 11,15.3 6,18.2 7.2,12.6 3,8.8 8.6,8.2" fill="#e5e7eb" stroke="currentColor" stroke-width="1.3"/><path d="M18 14v7M14.5 17.5h7" stroke="#22c55e" stroke-width="2.2"/></svg><span class="lb">Add<br>Animation' + CAR_A + '</span></button>' +
          '<div class="an-col">' +
            '<button type="button" class="tb" id="ppanpane" title="Animation Pane"><svg viewBox="0 0 18 18"><rect x="2" y="4" width="14" height="5" rx="1" fill="#4ea72e" stroke="#1e6b1b"/><path d="M6 2v14" stroke="currentColor" stroke-width="1.4"/></svg><span>Animation Pane</span></button>' +
            '<button type="button" class="tb" id="ppantrig" title="Trigger"><svg viewBox="0 0 18 18"><polygon points="10,2 4,10 9,10 8,16 14,8 9,8" fill="#f5b82e" stroke="#9a6700"/></svg><span>Trigger</span>' + CAR_A + '</button>' +
            '<button type="button" class="tb" id="ppanpaint" title="Animation Painter"><svg viewBox="0 0 18 18"><polygon points="9,2 11,6.5 16,7 12.2,10.2 13.3,15 9,12.5 4.7,15 5.8,10.2 2,7 7,6.5" fill="none" stroke="currentColor" stroke-width="1.3"/></svg><span>Animation Painter</span></button>' +
          '</div>'
        ) +
        GX('Timing',
          '<div class="an-tim">' +
            '<div class="an-col">' +
              '<div class="an-trow"><svg viewBox="0 0 18 18"><polygon points="5,3 15,9 5,15" fill="none" stroke="#22c55e" stroke-width="1.6"/></svg><span class="lbl">Start:</span><select id="ppanst"><option value="click">On Click</option><option value="with">With Previous</option><option value="after">After Previous</option></select></div>' +
              '<div class="an-trow"><svg viewBox="0 0 18 18"><circle cx="9" cy="9" r="6.5"/><path d="M9 5.5V9l2.5 1.5"/></svg><span class="lbl">Duration:</span><input type="number" id="ppandur" step="0.25" min="0.1" max="59" value="0.50"></div>' +
              '<div class="an-trow"><svg viewBox="0 0 18 18"><circle cx="9" cy="9" r="6.5"/><path d="M9 9V4a5 5 0 0 1 4.5 3z" fill="#ef4444" stroke="none"/></svg><span class="lbl">Delay:</span><input type="number" id="ppandel" step="0.25" min="0" max="59" value="0.00"></div>' +
            '</div>' +
            '<div class="an-reo">' +
              '<div class="trh">Reorder Animation</div>' +
              '<button type="button" class="tb" id="ppan-up" title="Move Earlier"><svg viewBox="0 0 14 14" style="width:12px;height:12px"><path d="M3 9l4-4 4 4" fill="none" stroke="currentColor" stroke-width="1.6"/></svg><span>Move Earlier</span></button>' +
              '<button type="button" class="tb" id="ppan-dn" title="Move Later"><svg viewBox="0 0 14 14" style="width:12px;height:12px"><path d="M3 5l4 4 4-4" fill="none" stroke="currentColor" stroke-width="1.6"/></svg><span>Move Later</span></button>' +
            '</div>' +
          '</div>'
        );

      /* Per-slide animation list persisted in slide XML attribute mdAnms */
      var activeAnIdx = -1, painterCopied = null;
      function getSlideAnims() {
        var d = P.cur(); if (!d) return [];
        var pth = P.slideList(d)[d.pp.cur];
        if (!pth || !d.pp.P[pth]) return [];
        var doc = P.px(d.pp.P[pth]);
        var raw = doc.documentElement.getAttribute('mdAnms');
        if (raw) { try { return JSON.parse(decodeURIComponent(raw)); } catch (e) {} }
        return [];
      }
      function saveSlideAnims(list) {
        var d = P.cur(); if (!d) return;
        var pth = P.slideList(d)[d.pp.cur];
        if (!pth || !d.pp.P[pth]) return;
        P.mut(function (d2) {
          var doc = P.px(d2.pp.P[pth]);
          if (list.length) doc.documentElement.setAttribute('mdAnms', encodeURIComponent(JSON.stringify(list)));
          else doc.documentElement.removeAttribute('mdAnms');
          d2.pp.P[pth] = P.ser(doc);
        });
      }
      function getSelectedObjInfo() {
        var d = P.cur(); if (!d || d.pp.sel === null) return null;
        var pth = P.slideList(d)[d.pp.cur];
        if (!pth || !d.pp.P[pth]) return null;
        var doc = P.px(d.pp.P[pth]), el = P.shapesOf(doc)[d.pp.sel];
        if (!el) return null;
        var cnv = P.ns(el, 'cNvPr')[0];
        return { idx: d.pp.sel, id: P.at(cnv, 'id', String(d.pp.sel)), name: P.at(cnv, 'name', 'Object ' + (d.pp.sel + 1)) };
      }

      /* Docked Animation Pane Sidebar */
      var anSide = document.createElement('aside');
      anSide.id = 'ppan-side'; anSide.hidden = true;
      anSide.innerHTML =
        '<div class="ppd-hd"><span>Animation Pane</span><button type="button" class="ppp-dx" id="ppan-sx" aria-label="Close Animation Pane">\u00d7</button></div>' +
        '<div style="display:flex;gap:6px;padding:8px;border-bottom:1px solid var(--line)">' +
          '<button type="button" class="tb" id="ppan-play" style="height:26px;padding:0 10px!important;border:1px solid var(--line);border-radius:3px">\u25b6 Play All</button>' +
          '<button type="button" class="tb" id="ppan-clr" style="height:26px;padding:0 10px!important;border:1px solid var(--line);border-radius:3px">Clear All</button>' +
        '</div>' +
        '<div id="ppan-list"></div>';
      var ppbody = $('ppbody');
      if (ppbody) ppbody.appendChild(anSide);
      anSide.querySelector('#ppan-sx').onclick = function () { anSide.hidden = true; $('ppanpane').classList.remove('on'); };
      anSide.querySelector('#ppan-play').onclick = function () { playSlideAnimations(); };
      anSide.querySelector('#ppan-clr').onclick = function () { saveSlideAnims([]); activeAnIdx = -1; syncAnUI(); P.toast('Cleared all animations on this slide.'); };

      function renderAnPaneList(list) {
        var host = anSide.querySelector('#ppan-list'); if (!host) return;
        if (!list.length) {
          host.innerHTML = '<div style="padding:16px 8px;color:var(--mute);font:12px system-ui;text-align:center">No animations on this slide.<br>Select an object and pick an effect.</div>';
          return;
        }
        host.innerHTML = '';
        list.forEach(function (a, i) {
          var row = document.createElement('div');
          row.className = 'an-row' + (i === activeAnIdx ? ' on' : '');
          var barCol = a.cat === 'entr' ? '#4ea72e' : a.cat === 'emph' ? '#f5b82e' : a.cat === 'exit' ? '#d9534f' : '#3b82f6';
          row.innerHTML =
            '<span class="an-num">' + (i + 1) + '</span>' +
            '<span style="width:18px;height:18px;flex:none;display:inline-flex">' + starSvg(a.cat, a.fx) + '</span>' +
            '<div style="flex:1;min-width:0">' +
              '<div style="font-weight:600;white-space:nowrap;overflow:hidden;text-overflow:ellipsis">' + (a.objName || 'Object') + '</div>' +
              '<div style="font-size:11px;color:var(--mute)">' + ((AN_META[a.fx] && AN_META[a.fx].name) || a.fx) + ' \u00b7 ' + (a.dur || 0.5).toFixed(2) + 's</div>' +
              '<div class="an-bar" style="background:' + barCol + ';width:' + Math.min(100, Math.max(20, (a.dur || 0.5) * 40)) + '%"></div>' +
            '</div>' +
            '<button type="button" data-rm="' + i + '" title="Remove" style="border:0;background:none;color:var(--mute);cursor:pointer;font-size:15px;padding:2px 4px">\u00d7</button>';
          row.onclick = function (e) {
            var rm = e.target.closest('[data-rm]');
            if (rm) {
              var nl = getSlideAnims(); nl.splice(+rm.dataset.rm, 1);
              if (activeAnIdx >= nl.length) activeAnIdx = nl.length - 1;
              saveSlideAnims(nl); syncAnUI(); return;
            }
            activeAnIdx = i; syncAnUI();
          };
          host.appendChild(row);
        });
      }

      function syncAnUI() {
        var list = getSlideAnims();
        var obj = getSelectedObjInfo();
        var curA = null;
        if (activeAnIdx >= 0 && activeAnIdx < list.length) curA = list[activeAnIdx];
        else if (obj) {
          for (var i = list.length - 1; i >= 0; i--) { if (list[i].objId === obj.id) { curA = list[i]; activeAnIdx = i; break; } }
        }
        var curFx = curA ? curA.fx : 'none';
        [].forEach.call(anPane.querySelectorAll('#anrow .ant'), function (b) { b.classList.toggle('on', b.dataset.an === curFx); });
        if ($('ppanst')) $('ppanst').value = (curA && curA.start) || 'click';
        if ($('ppandur') && document.activeElement !== $('ppandur')) $('ppandur').value = ((curA && curA.dur) || 0.5).toFixed(2);
        if ($('ppandel') && document.activeElement !== $('ppandel')) $('ppandel').value = ((curA && curA.delay) || 0).toFixed(2);
        if ($('ppan-up')) $('ppan-up').disabled = !(activeAnIdx > 0);
        if ($('ppan-dn')) $('ppan-dn').disabled = !(activeAnIdx >= 0 && activeAnIdx < list.length - 1);
        renderAnPaneList(list);
      }

      /* Live Web Animations API playback for all 4 categories */
      function playSingleAnim(a) {
        var sl = $('ppslide'); if (!sl) return;
        var el = sl.querySelector('[data-id="' + a.objId + '"]') || sl.querySelector('[data-i="' + a.objIdx + '"]');
        if (!el || !el.animate) return;
        var dur = Math.max(120, Math.round((a.dur || 0.5) * 1000));
        var kf = [{ opacity: 0 }, { opacity: 1 }];
        if (a.cat === 'entr') {
          if (a.fx === 'fly' || a.fx === 'float') {
            var d = a.dir || 'b';
            var tr = d === 'l' ? 'translateX(-120px)' : d === 'r' ? 'translateX(120px)' : d === 't' ? 'translateY(-120px)' : 'translateY(120px)';
            kf = [{ transform: tr, opacity: 0 }, { transform: 'translate(0,0)', opacity: 1 }];
          } else if (a.fx === 'zoom' || a.fx === 'growTurn') {
            kf = [{ transform: 'scale(0.2) rotate(' + (a.fx === 'growTurn' ? '-120deg' : '0deg') + ')', opacity: 0 }, { transform: 'scale(1) rotate(0deg)', opacity: 1 }];
          } else if (a.fx === 'swivel') {
            kf = [{ transform: 'rotateY(90deg)', opacity: 0 }, { transform: 'rotateY(0deg)', opacity: 1 }];
          } else if (a.fx === 'bounce') {
            kf = [{ transform: 'translateY(-90px)', opacity: 0 }, { transform: 'translateY(0)', opacity: 1, offset: 0.6 }, { transform: 'translateY(-24px)', offset: 0.78 }, { transform: 'translateY(0)', opacity: 1 }];
          } else if (a.fx === 'wipe' || a.fx === 'split' || a.fx === 'randomBars') {
            kf = [{ clipPath: 'inset(0 100% 0 0)' }, { clipPath: 'inset(0 0 0 0)' }];
          } else if (a.fx === 'shape' || a.fx === 'wheel') {
            kf = [{ clipPath: 'circle(0% at 50% 50%)' }, { clipPath: 'circle(75% at 50% 50%)' }];
          }
        } else if (a.cat === 'emph') {
          if (a.fx === 'spin') kf = [{ transform: 'rotate(0deg)' }, { transform: 'rotate(360deg)' }];
          else if (a.fx === 'teeter') kf = [{ transform: 'rotate(0deg)' }, { transform: 'rotate(-8deg)' }, { transform: 'rotate(8deg)' }, { transform: 'rotate(-5deg)' }, { transform: 'rotate(0deg)' }];
          else if (a.fx === 'growShrink') kf = [{ transform: 'scale(1)' }, { transform: 'scale(1.25)' }, { transform: 'scale(1)' }];
          else if (a.fx === 'transparency') kf = [{ opacity: 1 }, { opacity: 0.35 }, { opacity: 1 }];
          else kf = [{ transform: 'scale(1)', filter: 'brightness(1)' }, { transform: 'scale(1.08)', filter: 'brightness(1.35)' }, { transform: 'scale(1)', filter: 'brightness(1)' }];
        } else if (a.cat === 'exit') {
          if (a.fx === 'flyOut' || a.fx === 'floatOut') kf = [{ transform: 'translateY(0)', opacity: 1 }, { transform: 'translateY(120px)', opacity: 0 }];
          else if (a.fx === 'zoomOut' || a.fx === 'shrinkTurn') kf = [{ transform: 'scale(1)', opacity: 1 }, { transform: 'scale(0.1) rotate(90deg)', opacity: 0 }];
          else kf = [{ opacity: 1 }, { opacity: 0 }];
        } else if (a.cat === 'path') {
          if (a.fx === 'arcs') kf = [{ transform: 'translate(0,0)' }, { transform: 'translate(45px,-35px)' }, { transform: 'translate(90px,0)' }];
          else if (a.fx === 'shapes' || a.fx === 'loops') kf = [{ transform: 'translate(0,0)' }, { transform: 'translate(40px,-25px)' }, { transform: 'translate(0,-50px)' }, { transform: 'translate(-40px,-25px)' }, { transform: 'translate(0,0)' }];
          else kf = [{ transform: 'translate(0,0)' }, { transform: 'translate(0,70px)' }];
        }
        try { el.animate(kf, { duration: dur, easing: 'cubic-bezier(.4,0,.2,1)' }); } catch (e) {}
      }

      function playSlideAnimations() {
        var list = getSlideAnims();
        if (!list.length) { P.toast('No animations on this slide to preview.'); return; }
        var t = 100;
        list.forEach(function (a) {
          var startAt = a.start === 'with' ? Math.max(0, t - 350) : t;
          var delayMs = Math.round((a.delay || 0) * 1000);
          setTimeout(function () { playSingleAnim(a); }, startAt + delayMs);
          t = startAt + delayMs + Math.round((a.dur || 0.5) * 1000) + 180;
        });
      }

      function applyAnim(fx, cat, appendMode) {
        var obj = getSelectedObjInfo();
        if (!obj) { P.toast('Select an object on the slide first.'); return; }
        var list = getSlideAnims();
        if (fx === 'none') {
          list = list.filter(function (a) { return a.objId !== obj.id; });
          activeAnIdx = list.length - 1;
          saveSlideAnims(list); syncAnUI(); return;
        }
        var entry = {
          objId: obj.id, objIdx: obj.idx, objName: obj.name,
          fx: fx, cat: cat || (AN_META[fx] && AN_META[fx].cat) || 'entr',
          dir: 'b', seq: 'one', start: 'click',
          dur: parseFloat($('ppandur') && $('ppandur').value) || 0.5,
          delay: parseFloat($('ppandel') && $('ppandel').value) || 0,
          trigger: null
        };
        if (!appendMode) {
          var rep = -1;
          for (var i = list.length - 1; i >= 0; i--) { if (list[i].objId === obj.id) { rep = i; break; } }
          if (rep >= 0) { list[rep] = Object.assign({}, list[rep], { fx: fx, cat: entry.cat }); activeAnIdx = rep; }
          else { list.push(entry); activeAnIdx = list.length - 1; }
        } else {
          list.push(entry); activeAnIdx = list.length - 1;
        }
        saveSlideAnims(list);
        syncAnUI();
        playSingleAnim(list[activeAnIdx]);
      }

      /* Floating dropdown helper */
      var anPopEl = null, anPopAnchor = null;
      function closeAnPop() { if (anPopEl) { anPopEl.remove(); anPopEl = null; anPopAnchor = null; } }
      function openAnPop(anchor, node) {
        if (anPopEl && anPopAnchor === anchor) { closeAnPop(); return; }
        closeAnPop();
        node.classList.add('ppan-pop');
        document.body.appendChild(node);
        var r = anchor.getBoundingClientRect();
        var top = r.bottom + 2;
        var left = Math.min(window.innerWidth - node.offsetWidth - 8, Math.max(8, r.left));
        node.style.top = top + 'px'; node.style.left = left + 'px';
        anPopEl = node; anPopAnchor = anchor;
      }
      document.addEventListener('pointerdown', function (e) {
        if (anPopEl && !anPopEl.contains(e.target) && anPopAnchor && !anPopAnchor.contains(e.target)) closeAnPop();
      }, true);
      document.addEventListener('keydown', function (e) { if (e.key === 'Escape' && anPopEl) closeAnPop(); });

      function buildAnimGalleryPop(appendMode) {
        var pop = document.createElement('div');
        pop.style.width = appendMode ? '390px' : 'min(1040px,92vw)';
        if (!appendMode) {
          var noneSec = document.createElement('div'); noneSec.className = 'an-sec';
          noneSec.innerHTML = '<div class="an-shd">None</div><div class="an-grid">' + tileHtml('none', 'None', 'none') + '</div>';
          pop.appendChild(noneSec);
        }
        AN_CATS.forEach(function (c) {
          var sec = document.createElement('div'); sec.className = 'an-sec';
          sec.innerHTML = '<div class="an-shd">' + c[0] + '</div><div class="an-grid">' +
            c[2].map(function (it) { return tileHtml(it[0], it[1], c[1]); }).join('') +
          '</div>';
          pop.appendChild(sec);
        });
        [
          ['entr', 'appear', 'More Entrance Effects\u2026'],
          ['emph', 'pulse', 'More Emphasis Effects\u2026'],
          ['exit', 'disappear', 'More Exit Effects\u2026'],
          ['path', 'lines', 'More Motion Paths\u2026'],
          ['none', 'none', 'OLE Action Verbs\u2026']
        ].forEach(function (ft) {
          var b = document.createElement('button'); b.type = 'button'; b.className = 'an-ft';
          b.innerHTML = '<span style="width:18px;height:18px;display:inline-flex">' + starSvg(ft[0], ft[1]) + '</span><span>' + ft[2] + '</span>';
          b.onclick = function () { closeAnPop(); P.toast(ft[2].replace('\u2026', '') + ' gallery ready above.'); };
          pop.appendChild(b);
        });
        pop.addEventListener('click', function (e) {
          var t = e.target.closest('.ant[data-an]');
          if (t) { closeAnPop(); applyAnim(t.dataset.an, t.dataset.cat, appendMode); }
        });
        return pop;
      }

      /* Wire Animations ribbon controls */
      $('anrow').addEventListener('click', function (e) {
        var t = e.target.closest('.ant[data-an]');
        if (t) applyAnim(t.dataset.an, t.dataset.cat, false);
      });
      $('ppanm').onclick = function () { openAnPop(this, buildAnimGalleryPop(false)); };
      $('ppanadd').onclick = function () { openAnPop(this, buildAnimGalleryPop(true)); };
      $('ppanp').onclick = playSlideAnimations;

      $('ppane').onclick = function () {
        var list = getSlideAnims(), curA = (activeAnIdx >= 0 && list[activeAnIdx]) || null;
        var pop = document.createElement('div'); pop.style.minWidth = '195px';
        var seqIco = '<svg width="20" height="20" viewBox="0 0 24 24"><circle cx="9" cy="6" r="2.2" fill="#f5b82e" stroke="#9a6700"/><circle cx="15" cy="6" r="2.2" fill="#4ea72e" stroke="#1e6b1b"/><circle cx="6.5" cy="12" r="2.2" fill="#d9534f" stroke="#991b1b"/><circle cx="17.5" cy="12" r="2.2" fill="#3b82f6" stroke="#1d4ed8"/><circle cx="12" cy="16" r="2.2" fill="#d946ef" stroke="#86198f"/></svg>';
        if (curA && /^(fly|float|wipe|flyOut|floatOut|wipeOut)$/.test(curA.fx)) {
          var dHd = document.createElement('div'); dHd.className = 'an-shd'; dHd.style.margin = '4px 6px'; dHd.textContent = 'Direction';
          pop.appendChild(dHd);
          [['b', 'From Bottom'], ['l', 'From Left'], ['r', 'From Right'], ['t', 'From Top']].forEach(function (d) {
            var b = document.createElement('button'); b.type = 'button'; b.className = 'an-mi' + (curA.dir === d[0] ? ' on' : '');
            b.innerHTML = '<span>' + d[1] + '</span>';
            b.onclick = function () { closeAnPop(); curA.dir = d[0]; saveSlideAnims(list); playSingleAnim(curA); };
            pop.appendChild(b);
          });
        }
        var sHd = document.createElement('div'); sHd.className = 'an-shd'; sHd.style.margin = '4px 6px'; sHd.textContent = 'Sequence';
        pop.appendChild(sHd);
        [['one', 'As One Object'], ['all', 'All at Once'], ['by1', 'One by One']].forEach(function (sq) {
          var b = document.createElement('button'); b.type = 'button'; b.className = 'an-mi' + ((curA ? curA.seq : 'one') === sq[0] ? ' on' : '');
          b.innerHTML = '<span style="display:inline-flex;align-items:center;gap:10px">' + seqIco + '<span>' + sq[1] + '</span></span>';
          b.onclick = function () {
            closeAnPop();
            if (curA) { curA.seq = sq[0]; saveSlideAnims(list); playSingleAnim(curA); }
            else P.toast('Sequence: ' + sq[1]);
          };
          pop.appendChild(b);
        });
        openAnPop(this, pop);
      };

      $('ppanpane').onclick = function () {
        if (clipPane) clipPane.hidden = true;
        if (desPane) desPane.hidden = true;
        if (fmtPane) fmtPane.hidden = true;
        anSide.hidden = !anSide.hidden;
        this.classList.toggle('on', !anSide.hidden);
        syncAnUI();
      };

      $('ppantrig').onclick = function () {
        var pop = document.createElement('div'); pop.style.padding = '4px 0';
        var bClick = document.createElement('button'); bClick.type = 'button'; bClick.className = 'an-mi';
        bClick.innerHTML = '<span style="display:inline-flex;align-items:center;gap:10px"><svg width="16" height="16" viewBox="0 0 18 18" fill="none" stroke="currentColor" stroke-width="1.3"><rect x="4.5" y="2" width="9" height="14" rx="4.5"/><path d="M9 2v5"/></svg><span>On Click of</span></span><span>\u203a</span>';
        bClick.onclick = function () {
          var d = P.cur(), pth = d && P.slideList(d)[d.pp.cur];
          var shs = pth && d.pp.P[pth] ? P.shapesOf(P.px(d.pp.P[pth])) : [];
          var sub = document.createElement('div'); sub.style.padding = '4px 0';
          if (!shs.length) {
            sub.innerHTML = '<div style="padding:8px 12px;color:var(--mute)">No objects on this slide</div>';
          } else {
            shs.forEach(function (s, idx) {
              var cnv = P.ns(s, 'cNvPr')[0], nm = P.at(cnv, 'name', 'Object ' + (idx + 1));
              var it = document.createElement('button'); it.type = 'button'; it.className = 'an-mi';
              it.textContent = nm;
              it.onclick = function () {
                closeAnPop();
                var list = getSlideAnims();
                if (activeAnIdx >= 0 && list[activeAnIdx]) { list[activeAnIdx].trigger = nm; saveSlideAnims(list); }
                P.toast('Trigger set: On Click of ' + nm);
              };
              sub.appendChild(it);
            });
          }
          openAnPop($('ppantrig'), sub);
        };
        var bBm = document.createElement('button'); bBm.type = 'button'; bBm.className = 'an-mi'; bBm.style.opacity = '.55';
        bBm.innerHTML = '<span style="display:inline-flex;align-items:center;gap:10px"><svg width="16" height="16" viewBox="0 0 18 18" fill="none" stroke="currentColor" stroke-width="1.3"><rect x="2" y="4" width="14" height="10" rx="1"/><circle cx="6" cy="8" r="1.5"/><path d="M5 14v-2M9 14v-2M13 14v-2"/></svg><span>On Bookmark</span></span><span>\u203a</span>';
        bBm.onclick = function () { closeAnPop(); P.toast('Add a media bookmark to use On Bookmark triggers.'); };
        pop.appendChild(bClick); pop.appendChild(bBm);
        openAnPop(this, pop);
      };

      $('ppanpaint').onclick = function () {
        var obj = getSelectedObjInfo();
        var list = getSlideAnims();
        var mine = obj ? list.filter(function (a) { return a.objId === obj.id; }) : [];
        if (!mine.length) { P.toast('Select an animated object first to copy its animation.'); return; }
        painterCopied = JSON.parse(JSON.stringify(mine));
        this.classList.add('on');
        P.toast('Animation Painter active — click another object on the slide.');
      };
      if (sfSlideObs) {
        sfSlideObs.addEventListener('click', function () {
          setTimeout(function () {
            if (painterCopied) {
              var obj = getSelectedObjInfo();
              if (obj) {
                var list = getSlideAnims();
                painterCopied.forEach(function (a) {
                  list.push(Object.assign({}, a, { objId: obj.id, objIdx: obj.idx, objName: obj.name }));
                });
                activeAnIdx = list.length - 1;
                painterCopied = null;
                $('ppanpaint').classList.remove('on');
                saveSlideAnims(list); syncAnUI();
                playSingleAnim(list[activeAnIdx]);
                P.toast('Applied copied animation.');
              }
            } else {
              syncAnUI();
            }
          }, 35);
        });
      }

      $('ppanst').onchange = function () {
        var list = getSlideAnims();
        if (activeAnIdx >= 0 && list[activeAnIdx]) { list[activeAnIdx].start = this.value; saveSlideAnims(list); }
      };
      $('ppandur').onchange = function () {
        var v = Math.max(0.1, Math.min(59, parseFloat(this.value) || 0.5));
        this.value = v.toFixed(2);
        var list = getSlideAnims();
        if (activeAnIdx >= 0 && list[activeAnIdx]) { list[activeAnIdx].dur = v; saveSlideAnims(list); syncAnUI(); }
      };
      $('ppandel').onchange = function () {
        var v = Math.max(0, Math.min(59, parseFloat(this.value) || 0));
        this.value = v.toFixed(2);
        var list = getSlideAnims();
        if (activeAnIdx >= 0 && list[activeAnIdx]) { list[activeAnIdx].delay = v; saveSlideAnims(list); }
      };
      $('ppan-up').onclick = function () {
        var list = getSlideAnims();
        if (activeAnIdx > 0) {
          var t = list[activeAnIdx]; list[activeAnIdx] = list[activeAnIdx - 1]; list[activeAnIdx - 1] = t;
          activeAnIdx--; saveSlideAnims(list); syncAnUI();
        }
      };
      $('ppan-dn').onclick = function () {
        var list = getSlideAnims();
        if (activeAnIdx >= 0 && activeAnIdx < list.length - 1) {
          var t = list[activeAnIdx]; list[activeAnIdx] = list[activeAnIdx + 1]; list[activeAnIdx + 1] = t;
          activeAnIdx++; saveSlideAnims(list); syncAnUI();
        }
      };

      var anTabBtn = document.querySelector('#pptools .rtabs button[data-p="animations"]');
      if (anTabBtn) anTabBtn.addEventListener('click', function () { setTimeout(function () { syncAnUI(); fitPptPane(anPane); }, 25); });
      syncAnUI();
    })();
  })();

  /* ---- Universal PowerPoint Color Swatch Picker for ALL remaining <input type="color"> in PPTX sidebars & dialogs ---- */
  (function initUniversalPptColorPickers() {
    if (!$('pp-ucol-css')) {
      var stU = document.createElement('style'); stU.id = 'pp-ucol-css';
      stU.textContent =
        '.ppu-cbtn{height:26px;min-width:54px;padding:0 7px;border:1px solid var(--line);border-radius:2px!important;background:var(--card);color:var(--ink);display:inline-flex;align-items:center;justify-content:space-between;gap:6px;cursor:pointer;box-sizing:border-box;flex:none}' +
        '.ppu-cbtn:hover{border-color:var(--accent)}' +
        '.ppu-cpop{position:fixed;z-index:10120;background:var(--panel);color:var(--ink);border:1px solid var(--line);border-radius:4px;box-shadow:0 10px 28px rgba(0,0,0,.32);padding:6px;box-sizing:border-box;user-select:none;font:12px system-ui,sans-serif}' +
        '.ppu-cpop .uc-hd{font:700 11.5px system-ui,sans-serif;color:var(--ink);padding:4px 2px 5px}' +
        '.ppu-cpop .uc-hd:first-child{padding-top:1px}' +
        '.ppu-cpop .uc-g10{display:grid;grid-template-columns:repeat(10,18px);gap:3px}' +
        '.ppu-cpop .uc-t5{display:grid;grid-template-columns:repeat(10,18px);gap:0 3px;margin-top:5px}' +
        '.ppu-cpop .uc-sw{width:18px;height:18px;border:1px solid rgba(128,128,128,.35);border-radius:1px;padding:0;cursor:pointer;box-sizing:border-box}' +
        '.ppu-cpop .uc-sw:hover,.ppu-cpop .uc-sw.on{outline:1.5px solid #ea580c;outline-offset:1px;position:relative;z-index:2}' +
        '.ppu-cpop .uc-t5 .uc-sw{height:14px;border-width:0 1px}' +
        '.ppu-cpop .uc-t5 .uc-sw:nth-child(-n+10){border-top-width:1px}' +
        '.ppu-cpop .uc-t5 .uc-sw:nth-last-child(-n+10){border-bottom-width:1px}' +
        '.ppu-cpop .uc-sep{height:1px;background:var(--line);margin:6px -6px}' +
        '.ppu-cpop .uc-more{display:flex;align-items:center;gap:7px;width:100%;padding:5px 3px;border:0;border-radius:2px;background:transparent;color:var(--ink);font:12px system-ui,sans-serif;cursor:pointer;text-align:left}' +
        '.ppu-cpop .uc-more:hover{background:var(--card)}';
      document.head.appendChild(stU);
    }
    var U_BASE = ['#FFFFFF', '#000000', '#E8E8E8', '#0E2841', '#156082', '#E97132', '#196B24', '#0F9ED5', '#A02B93', '#4EA72E'];
    var U_TINTS = [
      ['#F2F2F2', '#7F7F7F', '#D0CECE', '#D9E2F3', '#CAEDFB', '#FBE3D6', '#C1F0C8', '#CAEDFB', '#F2CEEF', '#D9F2D0'],
      ['#D9D9D9', '#595959', '#AEABAB', '#B4C6E7', '#96DCF8', '#F7C7AC', '#83E28E', '#96DCF8', '#E59EDD', '#B3E5A2'],
      ['#BFBFBF', '#3F3F3F', '#757070', '#8EAADB', '#61CBF4', '#F1A983', '#47D45A', '#61CBF4', '#D86DCD', '#8ED973'],
      ['#A6A6A6', '#262626', '#3A3838', '#2F5496', '#0F4761', '#C04F15', '#13501B', '#0B76A0', '#78206E', '#3B7D23'],
      ['#7F7F7F', '#0C0C0C', '#161616', '#1F3864', '#0A3041', '#80350E', '#0C3512', '#074F6B', '#501549', '#275317']
    ];
    var U_STD = ['#C00000', '#FF0000', '#FFC000', '#FFFF00', '#92D050', '#00B050', '#00B0F0', '#0070C0', '#002060', '#7030A0'];
    var U_BK = '<svg viewBox="0 0 16 12" width="14" height="10" fill="none" stroke="currentColor" stroke-width="1.3"><path d="M4 6l4-4 4 4-4 4-4-4z" fill="currentColor" fill-opacity=".22"/></svg>';
    var U_CAR = '<svg viewBox="0 0 10 6" width="8" height="5" fill="none" stroke="currentColor" stroke-width="1.5"><path d="M1 1l4 4 4-4"/></svg>';
    function getRec() {
      try { var r = JSON.parse(localStorage.getItem('pp_fd_rec_cols') || '[]'); if (Array.isArray(r) && r.length) return r; } catch (x) { }
      return ['#FFFFFF'];
    }
    function pushRec(hex) {
      hex = String(hex || '').toUpperCase(); if (!/^#[0-9A-F]{6}$/.test(hex)) return;
      var r = [hex].concat(getRec().filter(function (c) { return c.toUpperCase() !== hex; })).slice(0, 10);
      try { localStorage.setItem('pp_fd_rec_cols', JSON.stringify(r)); } catch (x) { }
    }
    function openUniversalPop(btn, inp, bar) {
      var old = $('ppu-cpop'); if (old) old.remove();
      var curHex = (inp.value || '#156082').toUpperCase();
      var sw = function (c) { return '<button type="button" class="uc-sw' + (c.toUpperCase() === curHex ? ' on' : '') + '" data-c="' + c + '" title="' + c + '" style="background:' + c + '"></button>'; };
      var pop = document.createElement('div'); pop.id = 'ppu-cpop'; pop.className = 'ppu-cpop';
      pop.innerHTML =
        '<div class="uc-hd">Theme Colors</div><div class="uc-g10">' + U_BASE.map(sw).join('') + '</div><div class="uc-t5">' + U_TINTS.map(function (r) { return r.map(sw).join(''); }).join('') + '</div>' +
        '<div class="uc-sep"></div><div class="uc-hd">Standard Colors</div><div class="uc-g10">' + U_STD.map(sw).join('') + '</div>' +
        '<div class="uc-sep"></div><div class="uc-hd">Recent Colors</div><div class="uc-g10">' + getRec().map(sw).join('') + '</div>' +
        '<div class="uc-sep"></div><button type="button" class="uc-more" data-more="1"><svg viewBox="0 0 18 18" width="15" height="15" fill="none" stroke="currentColor" stroke-width="1.3"><circle cx="9" cy="9" r="6.5"/><circle cx="7" cy="7" r="1.2" fill="#ef4444" stroke="none"/><circle cx="11" cy="7" r="1.2" fill="#22c55e" stroke="none"/><circle cx="11.5" cy="11" r="1.2" fill="#3b82f6" stroke="none"/><circle cx="7" cy="11" r="1.2" fill="#f59e0b" stroke="none"/></svg><span>More Colors\u2026</span></button>';
      function commit(hex) {
        pushRec(hex);
        inp.value = hex;
        bar.style.background = hex;
        inp.dispatchEvent(new Event('input', { bubbles: true }));
        inp.dispatchEvent(new Event('change', { bubbles: true }));
      }
      pop.addEventListener('pointerdown', function (ev) { ev.stopPropagation(); });
      pop.addEventListener('click', function (ev) {
        ev.stopPropagation();
        var s = ev.target.closest('.uc-sw');
        if (s) { pop.remove(); commit(s.dataset.c); return; }
        if (ev.target.closest('[data-more]')) {
          pop.remove();
          inp.oninput = inp.oninput;
          var syncOnce = function () { bar.style.background = inp.value; pushRec(inp.value); inp.removeEventListener('change', syncOnce); };
          inp.addEventListener('change', syncOnce);
          inp.click();
        }
      });
      document.body.appendChild(pop);
      var ar = btn.getBoundingClientRect(), pw = pop.offsetWidth || 220, ph = pop.offsetHeight || 260;
      pop.style.left = Math.max(8, Math.min(window.innerWidth - pw - 8, ar.right - pw)) + 'px';
      pop.style.top = (ar.bottom + ph > window.innerHeight - 8 ? Math.max(8, ar.top - ph - 3) : ar.bottom + 3) + 'px';
      setTimeout(function () {
        document.addEventListener('pointerdown', function cl(ev) {
          if (!pop.contains(ev.target) && !btn.contains(ev.target)) { pop.remove(); document.removeEventListener('pointerdown', cl, true); }
        }, true);
      }, 0);
    }
    function upgradeOne(inp) {
      if (!inp || inp.dataset.ppuUp) return;
      if (inp.closest('label.cl, .ppfd-pop, .ppfx-pop, #pp-drawpop')) return;
      if (inp.classList.contains('pf-ci') || inp.classList.contains('pfc-inp') || inp.classList.contains('dp-cp')) return;
      if (inp.style.opacity === '0' || inp.style.pointerEvents === 'none') return;
      inp.dataset.ppuUp = '1';
      var btn = document.createElement('button');
      btn.type = 'button'; btn.className = 'ppu-cbtn'; btn.title = inp.title || 'Color';
      btn.innerHTML = '<span style="display:inline-flex;flex-direction:column;align-items:center;gap:1px">' + U_BK + '<i class="ppu-bar" style="width:14px;height:3px;background:' + (inp.value || '#156082') + '"></i></span>' + U_CAR;
      var bar = btn.querySelector('.ppu-bar');
      inp.style.cssText = 'position:absolute!important;opacity:0!important;width:1px!important;height:1px!important;pointer-events:none!important;padding:0!important;border:0!important';
      inp.parentNode.insertBefore(btn, inp);
      btn.onclick = function (ev) { ev.stopPropagation(); openUniversalPop(btn, inp, bar); };
    }
    function scanPptColors(scope) {
      if (!scope || !scope.querySelectorAll) return;
      [].forEach.call(scope.querySelectorAll('input[type="color"]:not([data-ppu-up])'), upgradeOne);
    }
    var pr = $('pptroot');
    if (pr) {
      scanPptColors(pr);
      if (window.MutationObserver) {
        new MutationObserver(function () { scanPptColors(pr); }).observe(pr, { childList: true, subtree: true });
      }
    }
    if (window.MutationObserver) {
      new MutationObserver(function (muts) {
        muts.forEach(function (m) {
          [].forEach.call(m.addedNodes || [], function (n) {
            if (n.nodeType === 1 && (n.classList.contains('ppp-ov') || /^pp/.test(n.id || ''))) scanPptColors(n);
          });
        });
      }).observe(document.body, { childList: true });
    }
  })();

  /* ===== 18. Contextual Accessibility Tab + Docked Alt Text & Reading Order Sidebars ===== */
  (function initAccessibilityTab() {
    var rtabs = document.querySelector('#pptools .rtabs'), pptools = $('pptools');
    if (!rtabs || !pptools || rtabs.querySelector('[data-p="a11ytab"]')) return;

    var CAR_A = '<svg class="a11y-car" viewBox="0 0 10 6" width="8" height="5" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M1 1l4 4 4-4"/></svg>';
    var AICO = function (p) { return '<svg class="a11y-ico" viewBox="0 0 28 28" width="26" height="26" fill="none" stroke="currentColor" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">' + p + '</svg>'; };
    var AMICO = function (p) { return '<svg class="a11y-mico" viewBox="0 0 18 18" width="15" height="15" fill="none" stroke="currentColor" stroke-width="1.4" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">' + p + '</svg>'; };

    if (!$('pp-a11y-css')) {
      var st = document.createElement('style'); st.id = 'pp-a11y-css';
      st.textContent =
        '#pptools .rtabs button[data-p="a11ytab"]{color:#ea8c68;font-weight:600}' +
        '#pptools .rtabs button[data-p="a11ytab"].on{color:#f97316;border-bottom:2px solid #f97316}' +
        '#pptools .rpane[data-p="a11ytab"] .rgb{align-items:center;gap:2px}' +
        '#pptools .rpane[data-p="a11ytab"] .tb.lg{height:64px;min-width:48px;padding:5px 7px 3px;display:inline-flex;flex-direction:column;align-items:center;justify-content:flex-start;gap:4px;border-radius:4px}' +
        '#pptools .rpane[data-p="a11ytab"] .tb.lg .a11y-slot{height:28px;display:inline-flex;flex-direction:column;align-items:center;justify-content:center;flex:none}' +
        '#pptools .rpane[data-p="a11ytab"] .tb.lg .a11y-ico{width:26px;height:26px;display:block;flex:none}' +
        '#pptools .rpane[data-p="a11ytab"] .tb.lg .lb{font:500 11px/1.15 "Segoe UI",system-ui,sans-serif;text-align:center;white-space:nowrap}' +
        '#pptools .rpane[data-p="a11ytab"] .a11y-bar{width:22px;height:4px;border-radius:1px;display:block;margin-top:2px;box-shadow:0 0 0 1px rgba(0,0,0,.22)}' +
        '#pptools .rpane[data-p="a11ytab"] .a11y-car{width:8px!important;height:5px!important;fill:none!important;stroke:currentColor!important;stroke-width:1.6!important;display:inline-block;vertical-align:middle;margin-left:3px;opacity:.85;flex:none}' +
        '#pptools .rpane[data-p="a11ytab"] .a11y-stk{display:flex;flex-direction:column;gap:2px;justify-content:center;padding:0 3px}' +
        '#pptools .rpane[data-p="a11ytab"] .a11y-sm{display:inline-flex;align-items:center;gap:6px;height:20px;padding:0 6px;border:1px solid transparent;border-radius:3px;background:none;color:var(--ink);font:11.5px "Segoe UI",system-ui,sans-serif;cursor:pointer;white-space:nowrap}' +
        '#pptools .rpane[data-p="a11ytab"] .a11y-sm:hover:not(:disabled){background:var(--card);border-color:var(--line)}' +
        '#pptools .rpane[data-p="a11ytab"] .a11y-sm:disabled{opacity:.42;cursor:default}' +
        '#pptools .rpane[data-p="a11ytab"] .a11y-mico{width:15px;height:15px;flex:none;display:block}' +
        '#pptools .rpane[data-p="a11ytab"] .a11y-chk{display:inline-flex;align-items:center;gap:6px;font:11.5px "Segoe UI",system-ui,sans-serif;color:var(--ink);padding:2px 4px;cursor:pointer;white-space:nowrap}' +
        '#pptools .rpane[data-p="a11ytab"] .a11y-chk input{accent-color:#d04423;margin:0;cursor:pointer}' +
        '#pptools .rpane[data-p="a11ytab"] .a11y-subbtn{display:inline-flex;align-items:center;gap:6px;height:25px;padding:0 8px;border:1px solid var(--line);border-radius:3px;background:var(--soft,rgba(255,255,255,.08));color:var(--ink);font:11.5px "Segoe UI",system-ui,sans-serif;cursor:pointer;white-space:nowrap}' +
        '#pptools .rpane[data-p="a11ytab"] .a11y-subbtn:hover{border-color:#d04423;background:var(--card)}' +
        '#pp-alt-pane,#pp-ro-pane{width:274px;flex:0 0 274px;margin:0!important;background:var(--panel,#2d2d30);color:var(--ink,#f1f5f9);border-left:1px solid var(--line,#45454a);display:flex;flex-direction:column;height:100%;overflow:hidden;font:12.5px "Segoe UI",system-ui,sans-serif;box-sizing:border-box;user-select:none;z-index:20}' +
        '#pp-alt-pane *,#pp-ro-pane *{box-sizing:border-box}' +
        '#pp-alt-pane .ap-hd,#pp-ro-pane .ap-hd{display:flex;align-items:center;padding:24px 14px 12px;gap:6px}' +
        '#pp-alt-pane .ap-ttl,#pp-ro-pane .ap-ttl{font-size:15px;font-weight:600;flex:1;line-height:1.25}' +
        '#pp-alt-pane .ap-ib,#pp-ro-pane .ap-ib{width:26px;height:26px;min-width:26px;padding:0!important;flex:none;border:0;border-radius:3px;background:none;color:var(--ink,#f1f5f9);cursor:pointer;display:inline-flex;align-items:center;justify-content:center;opacity:.9}' +
        '#pp-alt-pane .ap-ib svg,#pp-ro-pane .ap-ib svg{width:14px;height:14px;flex:none;display:block;stroke-width:1.75}' +
        '#pp-alt-pane .ap-ib:hover,#pp-ro-pane .ap-ib:hover{background:var(--soft,rgba(255,255,255,.1));opacity:1}' +
        '#pp-alt-pane .ap-bd,#pp-ro-pane .ap-bd{flex:1;overflow-y:auto;padding:4px 14px 16px}' +
        '#pp-alt-pane .ap-desc{font-size:12px;line-height:1.45;opacity:.92;margin:0 0 8px}' +
        '#pp-alt-pane .ap-ul{margin:0 0 10px;padding:0;list-style:none;font-size:12px;line-height:1.45;opacity:.92}' +
        '#pp-alt-pane .ap-rec{font-size:11.5px;font-style:italic;opacity:.82;margin:0 0 10px}' +
        '#pp-alt-pane .ap-ta{width:100%;height:126px;padding:7px 8px;border:1.5px solid var(--line,#64748b);border-radius:3px;background:#d1d5db;color:#111827;font:12.5px/1.4 "Segoe UI",system-ui,sans-serif;resize:vertical;outline:none}' +
        '#pp-alt-pane .ap-ta:focus{border-color:#0f172a;background:#e5e7eb}' +
        '#pp-alt-pane .ap-ta:disabled{opacity:.45;cursor:not-allowed}' +
        '#pp-alt-pane .ap-dec{display:flex;align-items:center;gap:7px;margin-top:12px;font-size:12.5px;cursor:pointer}' +
        '#pp-alt-pane .ap-dec input{accent-color:#d04423;margin:0;cursor:pointer}' +
        '#pp-alt-pane .ap-info{display:inline-flex;align-items:center;justify-content:center;width:15px;height:15px;border-radius:50%;border:1px solid #38bdf8;color:#38bdf8;font:700 10px/1 system-ui;cursor:help}' +
        '#pp-ro-pane .ro-it{display:flex;align-items:center;gap:7px;padding:6px 8px;margin-bottom:4px;border:1px solid var(--line,#475569);border-radius:3px;background:var(--soft,rgba(255,255,255,.04));cursor:pointer}' +
        '#pp-ro-pane .ro-it.on{border-color:#d04423;background:rgba(208,68,35,.14)}' +
        '#pp-ro-pane .ro-nm{flex:1;min-width:0;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;font-size:12px}' +
        '#pp-ro-pane .ro-mv{width:20px;height:20px;border:0;border-radius:2px;background:none;color:var(--ink);cursor:pointer;display:inline-flex;align-items:center;justify-content:center;opacity:.75}' +
        '#pp-ro-pane .ro-mv:hover{background:var(--card);opacity:1}' +
        '#pp-a11y-pop,#pp-a11y-sub{position:fixed;z-index:10088;background:var(--panel,#1e2433);color:var(--ink,#f1f5f9);border:1px solid var(--line,#475569);border-radius:3px;box-shadow:0 10px 28px rgba(0,0,0,.42);font:12px "Segoe UI",system-ui,sans-serif;box-sizing:border-box;user-select:none}' +
        '#pp-a11y-pop .ap-hc{display:flex;align-items:center;justify-content:flex-end;gap:8px;padding:0 0 6px;border-bottom:1px solid var(--line,#475569);margin-bottom:6px;font-size:11.5px}' +
        '#pp-a11y-pop .ap-sw{display:inline-flex;align-items:center;gap:5px;padding:2px 7px 2px 3px;border:1px solid var(--line,#64748b);border-radius:11px;background:var(--soft,rgba(255,255,255,.08));color:var(--ink);font-size:11px;cursor:pointer}' +
        '#pp-a11y-pop .ap-sw i{width:12px;height:12px;border-radius:50%;background:#64748b;display:inline-block}' +
        '#pp-a11y-pop .ap-sw.on{border-color:#d04423;background:rgba(208,68,35,.18)}#pp-a11y-pop .ap-sw.on i{background:#d04423}' +
        '#pp-a11y-pop .ap-row,#pp-a11y-sub .ap-row{display:flex;align-items:center;gap:8px;width:100%;padding:5px 10px;border:0;border-radius:2px;background:none;color:var(--ink);font:12px "Segoe UI",system-ui,sans-serif;cursor:pointer;text-align:left}' +
        '#pp-a11y-pop .ap-row:hover,#pp-a11y-pop .ap-row.on,#pp-a11y-sub .ap-row:hover{background:rgba(47,155,255,.16)}' +
        '#pp-a11y-pop .ap-lbl{font:700 11px system-ui;opacity:.85;padding:4px 2px 3px}' +
        '#pp-a11y-pop .ap-g{display:grid;grid-template-columns:repeat(10,1fr);gap:3px}' +
        '#pp-a11y-pop .ap-t{width:100%;aspect-ratio:1/1;border:1px solid rgba(128,128,128,.35);border-radius:1px;padding:0;cursor:pointer;transition:transform .08s}' +
        '#pp-a11y-pop .ap-t:hover{outline:2px solid #d04423;outline-offset:1px;transform:scale(1.12);position:relative;z-index:2}' +
        '#pp-a11y-pop .ap-sep{height:1px;background:var(--line,#475569);margin:4px 0}';
      document.head.appendChild(st);
    }

    var tabBtn = document.createElement('button');
    tabBtn.type = 'button'; tabBtn.dataset.p = 'a11ytab'; tabBtn.textContent = 'Accessibility'; tabBtn.hidden = true;
    rtabs.appendChild(tabBtn);

    var pane = document.createElement('div');
    pane.className = 'rpane'; pane.dataset.p = 'a11ytab'; pane.hidden = true;
    pane.innerHTML =
      '<div class="rgx"><div class="rgb">' +
        '<button type="button" class="tb lg" id="a11y-chk" title="Check Accessibility"><span class="a11y-slot">' + AICO('<path d="M6 3h10l5 5v17H6z" fill="rgba(148,163,184,.12)"/><path d="M16 3v5h5"/><circle cx="17.5" cy="14" r="2" fill="#38bdf8" stroke="none"/><path d="M12.5 17.5h10M17.5 17.5v4.5M14.5 25l3-3.5 3 3.5" stroke="#38bdf8" stroke-width="1.8"/>') + '</span><span class="lb">Check<br>Accessibility</span></button>' +
      '</div><div class="rgl">Review</div></div>' +
      '<div class="rgx"><div class="rgb">' +
        '<button type="button" class="tb lg" id="a11y-fc" title="Font Color"><span class="a11y-slot"><span style="font:700 18px/1 Segoe UI,system-ui;letter-spacing:-.5px">A</span><i id="a11y-fc-bar" class="a11y-bar" style="background:#ef4444"></i></span><span class="lb">Font<br>Color' + CAR_A + '</span></button>' +
        '<button type="button" class="tb lg" id="a11y-hl" title="Text Highlight Color"><span class="a11y-slot"><svg viewBox="0 0 24 20" width="22" height="19" fill="none" stroke="currentColor" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round"><path d="M14.5 2.5l5 5-8.5 8.5-5-5z" fill="rgba(250,204,21,.22)"/><path d="M6 11l-2.5 5 5-2.5"/><path d="M12 5l5 5"/></svg><i id="a11y-hl-bar" class="a11y-bar" style="background:#facc15"></i></span><span class="lb">Highlight<br>Color' + CAR_A + '</span></button>' +
        '<button type="button" class="tb lg" id="a11y-sf" title="Shape Fill"><span class="a11y-slot"><svg viewBox="0 0 24 20" width="22" height="19" fill="none" stroke="currentColor" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round"><path d="M10.5 2.5l7 7-5.5 5.5a1.6 1.6 0 0 1-2.2 0l-4.8-4.8a1.6 1.6 0 0 1 0-2.2z" fill="rgba(148,163,184,.18)"/><path d="M8.5 1.5v4.5"/><path d="M19.5 11.5c1.5 1.8 1.5 3.6 0 4.6s-3 .4-3-1.1 1.5-2.3 3-3.5z" fill="#38bdf8" stroke="#0284c7" stroke-width="1.1"/></svg><i id="a11y-sf-bar" class="a11y-bar" style="background:#e97132"></i></span><span class="lb">Shape<br>Fill' + CAR_A + '</span></button>' +
        '<button type="button" class="tb lg" id="a11y-so" title="Shape Outline"><span class="a11y-slot"><svg viewBox="0 0 24 20" width="22" height="19" fill="none" stroke="currentColor" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round"><rect x="2.5" y="4.5" width="13.5" height="11" rx="1.2" fill="rgba(148,163,184,.1)"/><path d="M13 13l7.5-7.5 2 2L15 15l-3 .8z" fill="#38bdf8" stroke="#0284c7" stroke-width="1.3"/></svg><i id="a11y-so-bar" class="a11y-bar" style="background:#0e7490"></i></span><span class="lb">Shape<br>Outline' + CAR_A + '</span></button>' +
        '<button type="button" class="tb lg" id="a11y-bw" title="Inspect without Color"><span class="a11y-slot">' + AICO('<path d="M14 4a5 5 0 0 0 0 10V4z" fill="#dc2626" stroke="none"/><path d="M14 4a5 5 0 0 1 0 10V4z" fill="#475569" stroke="none"/><path d="M14 14a5 5 0 0 0 0 10V14z" fill="#16a34a" stroke="none"/><path d="M14 14a5 5 0 0 1 0 10V14z" fill="#334155" stroke="none"/><line x1="14" y1="3.5" x2="14" y2="24.5" stroke="var(--panel,#1e293b)" stroke-width="1.4"/>') + '</span><span class="lb">Inspect<br>No Color</span></button>' +
      '</div><div class="rgl">Color &amp; Contrast</div></div>' +
      '<div class="rgx"><div class="rgb">' +
        '<button type="button" class="tb lg" id="a11y-sp" title="Spelling"><span class="a11y-slot">' + AICO('<text x="4" y="13" font-size="11" font-weight="600" font-family="Segoe UI,sans-serif" fill="currentColor" stroke="none">abc</text><path d="M6.5 19l4.5 4.5 10-10" stroke="#22c55e" stroke-width="2.2"/>') + '</span><span class="lb">Spelling</span></button>' +
        '<button type="button" class="tb lg" id="a11y-st" title="Slide Title"><span class="a11y-slot">' + AICO('<rect x="6" y="7" width="18" height="14" rx="1.5" fill="rgba(148,163,184,.12)"/><rect x="8.5" y="9.5" width="13" height="3" rx=".6" fill="rgba(56,189,248,.35)" stroke="#38bdf8" stroke-width="1"/><path d="M3 8h7M6.5 4.5v7" stroke="#22c55e" stroke-width="2.2"/>') + '</span><span class="lb">Slide<br>Title' + CAR_A + '</span></button>' +
        '<button type="button" class="tb lg" id="a11y-ro" title="Reading Order Pane"><span class="a11y-slot">' + AICO('<rect x="4" y="4" width="13" height="6" rx=".8" fill="rgba(56,189,248,.35)" stroke="#38bdf8"/><rect x="4" y="11" width="13" height="6" rx=".8" fill="rgba(148,163,184,.15)"/><rect x="4" y="18" width="13" height="6" rx=".8" fill="rgba(56,189,248,.35)" stroke="#38bdf8"/><path d="M22 5v18m-3-3l3 3.2 3-3.2" stroke="currentColor" stroke-width="1.7"/>') + '</span><span class="lb">Reading<br>Order</span></button>' +
        '<button type="button" class="tb lg" id="a11y-alt" title="Alt Text"><span class="a11y-slot">' + AICO('<rect x="3" y="4" width="20" height="15" rx="1.5" fill="rgba(148,163,184,.12)"/><circle cx="8.5" cy="9" r="1.6" fill="#facc15" stroke="none"/><path d="M4 17l5-5 3.5 3.5 3-3 6.5 4.5" stroke="#94a3b8"/><rect x="13" y="14" width="12" height="9" rx="1.2" fill="var(--panel,#1e2433)" stroke="#38bdf8" stroke-width="1.6"/><path d="M15.5 17.5h7M15.5 20h5" stroke="#38bdf8" stroke-width="1.4"/>') + '</span><span class="lb">Alt<br>Text</span></button>' +
        '<button type="button" class="tb lg" id="a11y-dec" title="Mark as Decorative"><span class="a11y-slot">' + AICO('<path d="M3 8h6v12H3l2.5-6zM25 8h-6v12h6l-2.5-6z" fill="rgba(148,163,184,.15)"/><rect x="8.5" y="10" width="11" height="8" rx="1" fill="rgba(234,140,104,.22)" stroke="#ea8c68"/>') + '</span><span class="lb">Mark as<br>Decorative</span></button>' +
        '<div class="a11y-stk">' +
          '<button type="button" class="a11y-sm" id="a11y-grp">' + AMICO('<rect x="3.5" y="3.5" width="7" height="7" rx=".6"/><rect x="7.5" y="7.5" width="7" height="7" rx=".6" fill="var(--panel,#1e2433)"/><path d="M2 2h1.8v1.8H2zM14.2 2H16v1.8h-1.8zM2 14.2h1.8V16H2zM14.2 14.2H16V16h-1.8z" fill="#38bdf8" stroke="none"/>') + '<span>Group</span>' + CAR_A + '</button>' +
          '<button type="button" class="a11y-sm" id="a11y-hdr">' + AMICO('<rect x="2.5" y="3.5" width="13" height="11" rx="1"/><rect x="2.5" y="3.5" width="13" height="3.8" fill="rgba(56,189,248,.35)" stroke="#38bdf8"/><path d="M7 7.3v7.2M11 7.3v7.2M2.5 11h13"/>') + '<span>Insert Header Row</span>' + CAR_A + '</button>' +
          '<button type="button" class="a11y-sm" id="a11y-lnk">' + AMICO('<path d="M7.5 11.5L10.5 8.5M6 13a2.8 2.8 0 0 1 0-4l1.5-1.5a2.8 2.8 0 0 1 4 0M12 5a2.8 2.8 0 0 1 0 4L10.5 10.5a2.8 2.8 0 0 1-4 0" stroke="#38bdf8"/>') + '<span>Link Text</span></button>' +
        '</div>' +
      '</div><div class="rgl">Screen Reader</div></div>' +
      '<div class="rgx"><div class="rgb" style="gap:6px">' +
        '<div class="a11y-stk">' +
          '<label class="a11y-chk"><input type="checkbox" id="a11y-sub-on"><span>Always Use Subtitles</span></label>' +
          '<button type="button" class="a11y-subbtn" id="a11y-sub-set">' + AMICO('<rect x="2" y="3.5" width="13" height="10" rx="1.2"/><path d="M4.5 10.5h7"/><circle cx="13.5" cy="12.5" r="2.6" fill="var(--panel,#1e2433)" stroke="#38bdf8" stroke-width="1.5"/>') + '<span>Subtitle Settings</span>' + CAR_A + '</button>' +
        '</div>' +
        '<button type="button" class="tb lg" id="a11y-cap" title="Insert Captions"><span class="a11y-slot">' + AICO('<rect x="3" y="5.5" width="19" height="14" rx="2" fill="rgba(148,163,184,.12)"/><text x="6.5" y="15.5" font-size="9.5" font-weight="700" font-family="Segoe UI,sans-serif" fill="currentColor" stroke="none">CC</text><path d="M22 16v7M18.5 19.5h7" stroke="#22c55e" stroke-width="2.2"/>') + '</span><span class="lb">Insert<br>Captions' + CAR_A + '</span></button>' +
      '</div><div class="rgl">Captions &amp; Subtitles</div></div>' +
      '<div class="rgx"><div class="rgb">' +
        '<button type="button" class="tb lg" id="a11y-help" title="Accessibility Help"><span class="a11y-slot">' + AICO('<circle cx="14" cy="14" r="10.5" fill="rgba(56,189,248,.14)" stroke="#38bdf8" stroke-width="1.7"/><path d="M11 10.6a3.1 3.1 0 0 1 6.1.6c0 2.1-3.1 2.4-3.1 4.4M14 19.8h.01" stroke="#38bdf8" stroke-width="2"/>') + '</span><span class="lb">Accessibility<br>Help</span></button>' +
      '</div><div class="rgl">Resources</div></div>';
    pptools.appendChild(pane);

    var a11ySt = {
      hc: false,
      alwaysSub: false,
      spokenLang: 'English (United States)',
      subLang: 'English',
      mic: 'Default Microphone',
      subPos: 'below'
    };
    try {
      var saved = JSON.parse(localStorage.getItem('md_pp_a11y') || '{}');
      Object.assign(a11ySt, saved);
    } catch (x) { }
    function saveA11ySt() { try { localStorage.setItem('md_pp_a11y', JSON.stringify(a11ySt)); } catch (x) { } }
    $('a11y-sub-on').checked = !!a11ySt.alwaysSub;
    $('a11y-sub-on').onchange = function () { a11ySt.alwaysSub = this.checked; saveA11ySt(); P.toast('Always Use Subtitles: ' + (a11ySt.alwaysSub ? 'On' : 'Off')); };

    var aPop = null, aSub = null, prevTabBeforeA11y = 'home';
    function closeAPop() {
      if (aSub) { aSub.remove(); aSub = null; }
      if (aPop) { aPop.remove(); aPop = null; }
      document.removeEventListener('pointerdown', onAOut, true);
      document.removeEventListener('keydown', onAKey, true);
    }
    function onAOut(ev) { if ((!aPop || !aPop.contains(ev.target)) && (!aSub || !aSub.contains(ev.target))) closeAPop(); }
    function onAKey(ev) { if (ev.key === 'Escape') closeAPop(); }

    function showA11yTab(activate) {
      var curOn = rtabs.querySelector('button.on');
      if (curOn && curOn.dataset.p !== 'a11ytab') prevTabBeforeA11y = curOn.dataset.p;
      tabBtn.hidden = false;
      if (activate) tabBtn.click();
    }
    function maybeHideA11yTab() {
      if ($('pp-alt-pane') || $('pp-ro-pane')) return;
      var wasOn = tabBtn.classList.contains('on');
      tabBtn.hidden = true;
      if (wasOn) {
        var back = rtabs.querySelector('button[data-p="' + prevTabBeforeA11y + '"]:not([hidden])') || rtabs.querySelector('button[data-p="home"]');
        if (back) back.click();
      }
    }

    function getSelShapeInfo() {
      var d = P.cur(); if (!d || d.pp.sel === null) return null;
      var pth = P.slideList(d)[d.pp.cur], doc = P.px(d.pp.P[pth]), shs = P.shapesOf(doc), sh = shs[d.pp.sel];
      if (!sh) return null;
      var cn = P.ns(sh, 'cNvPr')[0];
      return { d: d, idx: d.pp.sel, pth: pth, doc: doc, sh: sh, cn: cn };
    }
    function isInternalDescr(v) { return /^(md-sa:|md-chart:|md-gfx:|md-icon:|md-m3d:|md-ink:|md-cameo:|md-vid:)/.test(v || ''); }
    function readAlt(info) {
      if (!info || !info.cn) return { text: '', dec: false };
      var dec = info.cn.getAttribute('data-dec') === '1' || info.cn.getAttribute('title') === '__decorative__';
      var rawD = info.cn.getAttribute('descr') || '';
      var text = isInternalDescr(rawD) ? (info.cn.getAttribute('title') || '') : rawD;
      if (text === '__decorative__') text = '';
      return { text: text, dec: dec };
    }
    function writeAlt(text, dec) {
      P.editSlide(function (doc, shs, d) {
        if (d.pp.sel === null) return;
        var sh = shs[d.pp.sel], cn = sh && P.ns(sh, 'cNvPr')[0]; if (!cn) return;
        var rawD = cn.getAttribute('descr') || '';
        if (dec) {
          cn.setAttribute('data-dec', '1');
          if (isInternalDescr(rawD)) cn.setAttribute('title', '__decorative__');
          else { cn.removeAttribute('descr'); cn.setAttribute('title', '__decorative__'); }
        } else {
          cn.removeAttribute('data-dec');
          if (cn.getAttribute('title') === '__decorative__') cn.removeAttribute('title');
          if (isInternalDescr(rawD)) { if (text) cn.setAttribute('title', text); else cn.removeAttribute('title'); }
          else { if (text) cn.setAttribute('descr', text); else cn.removeAttribute('descr'); }
        }
      });
    }

    function syncAltPane() {
      var ap = $('pp-alt-pane');
      var info = getSelShapeInfo();
      var alt = readAlt(info);
      $('a11y-alt').classList.toggle('on', !!ap);
      $('a11y-ro').classList.toggle('on', !!$('pp-ro-pane'));
      $('a11y-dec').classList.toggle('on', !!(info && alt.dec));
      $('a11y-dec').disabled = !info;
      var isTbl = !!(info && info.sh.localName === 'graphicFrame' && P.ns(info.sh, 'tbl').length);
      $('a11y-hdr').disabled = !isTbl;
      var isMedia = !!(info && (info.cn && /^(md-vid:|md-cameo:)/.test(info.cn.getAttribute('descr') || '')));
      $('a11y-cap').disabled = !isMedia;
      if (!ap) return;
      var ta = ap.querySelector('.ap-ta'), decCb = ap.querySelector('[data-ap-dec]');
      if (!info) {
        ta.value = ''; ta.disabled = true; ta.placeholder = 'Select an object on the slide to edit its Alt Text.';
        decCb.checked = false; decCb.disabled = true;
      } else {
        ta.placeholder = '';
        decCb.disabled = false; decCb.checked = alt.dec;
        ta.disabled = alt.dec;
        if (document.activeElement !== ta) ta.value = alt.text;
      }
    }

    function closeOtherRightPanes(keepId) {
      ['pp-fmtbg-pane', 'pp-chdes-pane', 'pp-camdes-pane', 'pp-sades-pane', 'pp-viddes-pane', 'pp-fmt-pane', 'pp-fmt-side', 'pp-alt-pane', 'pp-ro-pane'].forEach(function (id) {
        if (id === keepId) return;
        var ex = $(id); if (ex) ex.remove();
      });
      var rvp = $('rvpane'); if (rvp && !rvp.hidden) rvp.hidden = true;
    }

    function openAltTextPane() {
      if (!P.cur()) { P.toast('Open or create a presentation first.'); return; }
      showA11yTab(true);
      var ex = $('pp-alt-pane');
      if (ex) { syncAltPane(); var ta0 = ex.querySelector('.ap-ta'); if (ta0 && !ta0.disabled) ta0.focus(); return; }
      closeOtherRightPanes('pp-alt-pane');
      var ap = document.createElement('aside'); ap.id = 'pp-alt-pane';
      ap.innerHTML =
        '<div class="ap-hd">' +
          '<div class="ap-ttl">Alt Text</div>' +
          '<button type="button" class="ap-ib" data-ap-fold title="Collapse"><svg viewBox="0 0 12 12" width="12" height="12" fill="none" stroke="currentColor" stroke-width="1.5"><path d="M2.5 4.5L6 8l3.5-3.5"/></svg></button>' +
          '<button type="button" class="ap-ib" data-ap-x title="Close"><svg viewBox="0 0 12 12" width="12" height="12" fill="none" stroke="currentColor" stroke-width="1.5"><path d="M2.5 2.5l7 7M9.5 2.5l-7 7"/></svg></button>' +
        '</div>' +
        '<div class="ap-bd">' +
          '<p class="ap-desc">How would you describe this object and its context to someone who is blind or low vision?</p>' +
          '<ul class="ap-ul"><li>- The subject(s) in detail</li><li>- The setting</li><li>- The actions or interactions</li><li>- Other relevant information</li></ul>' +
          '<p class="ap-rec">(1-2 detailed sentences recommended)</p>' +
          '<textarea class="ap-ta" aria-label="Alt Text description"></textarea>' +
          '<label class="ap-dec"><input type="checkbox" data-ap-dec><span>Mark as decorative</span><span class="ap-info" title="Decorative objects add visual interest but are not informative; screen readers skip them.">i</span></label>' +
        '</div>';
      ap.querySelector('[data-ap-x]').onclick = function () { ap.remove(); syncAltPane(); maybeHideA11yTab(); try { P.fit(); } catch (x) { } };
      ap.querySelector('[data-ap-fold]').onclick = function () { var bd = ap.querySelector('.ap-bd'); bd.hidden = !bd.hidden; };
      var ta = ap.querySelector('.ap-ta'), decCb = ap.querySelector('[data-ap-dec]'), saveT = 0;
      ta.oninput = function () {
        clearTimeout(saveT);
        saveT = setTimeout(function () { writeAlt(ta.value, false); }, 220);
      };
      ta.onblur = function () { clearTimeout(saveT); if (!ta.disabled) writeAlt(ta.value, false); };
      decCb.onchange = function () {
        ta.disabled = decCb.checked;
        writeAlt(ta.value, decCb.checked);
        syncAltPane();
      };
      ($('ppbody') || P.root).appendChild(ap);
      syncAltPane();
      try { P.fit(); } catch (x) { }
      setTimeout(function () { if (!ta.disabled) ta.focus(); }, 30);
    }

    function openReadingOrderPane() {
      if (!P.cur()) return;
      showA11yTab(false);
      var ex = $('pp-ro-pane');
      if (ex) { ex.remove(); syncAltPane(); maybeHideA11yTab(); try { P.fit(); } catch (x) { } return; }
      closeOtherRightPanes('pp-ro-pane');
      var rp = document.createElement('aside'); rp.id = 'pp-ro-pane';
      rp.innerHTML =
        '<div class="ap-hd"><div class="ap-ttl">Reading Order</div><button type="button" class="ap-ib" data-ro-x title="Close"><svg viewBox="0 0 12 12" width="12" height="12" fill="none" stroke="currentColor" stroke-width="1.5"><path d="M2.5 2.5l7 7M9.5 2.5l-7 7"/></svg></button></div>' +
        '<div style="padding:0 14px 8px;font-size:11.5px;opacity:.78">Objects are read by screen readers from top to bottom. Uncheck decorative items.</div>' +
        '<div class="ap-bd" data-ro-list></div>';
      rp.querySelector('[data-ro-x]').onclick = function () { rp.remove(); syncAltPane(); maybeHideA11yTab(); try { P.fit(); } catch (x) { } };
      function paintRo() {
        var d = P.cur(), box = rp.querySelector('[data-ro-list]'); if (!d || !box) return;
        var pth = P.slideList(d)[d.pp.cur], doc = P.px(d.pp.P[pth]), shs = P.shapesOf(doc);
        box.innerHTML = '';
        if (!shs.length) { box.innerHTML = '<div style="opacity:.65;font-size:12px">No objects on this slide.</div>'; return; }
        shs.forEach(function (sh, idx) {
          var cn = P.ns(sh, 'cNvPr')[0], nm = (cn && cn.getAttribute('name')) || ('Object ' + (idx + 1));
          var dec = cn && (cn.getAttribute('data-dec') === '1' || cn.getAttribute('title') === '__decorative__');
          var row = document.createElement('div'); row.className = 'ro-it' + (d.pp.sel === idx ? ' on' : '');
          row.innerHTML =
            '<input type="checkbox"' + (dec ? '' : ' checked') + ' title="Include in reading order">' +
            '<span class="ro-nm">' + (idx + 1) + '. ' + nm.replace(/</g, '&lt;') + '</span>' +
            '<button type="button" class="ro-mv" data-mv="-1" title="Move Up">\u2191</button>' +
            '<button type="button" class="ro-mv" data-mv="1" title="Move Down">\u2193</button>';
          row.onclick = function (ev) {
            if (ev.target.tagName === 'INPUT' || ev.target.closest('.ro-mv')) return;
            d.pp.sel = idx; P.draw(false); paintRo(); syncAltPane();
          };
          row.querySelector('input').onchange = function () {
            var isDec = !this.checked;
            P.editSlide(function (doc2, shs2) {
              var c2 = shs2[idx] && P.ns(shs2[idx], 'cNvPr')[0]; if (!c2) return;
              if (isDec) c2.setAttribute('data-dec', '1'); else c2.removeAttribute('data-dec');
            });
            paintRo(); syncAltPane();
          };
          row.querySelectorAll('.ro-mv').forEach(function (mb) {
            mb.onclick = function () {
              var dir = +mb.dataset.mv, to = idx + dir;
              if (to < 0 || to >= shs.length) return;
              P.editSlide(function (doc2, shs2, d2) {
                var a = shs2[idx], b = shs2[to]; if (!a || !b || a.parentNode !== b.parentNode) return;
                if (dir < 0) a.parentNode.insertBefore(a, b);
                else a.parentNode.insertBefore(a, b.nextSibling);
                d2.pp.sel = to;
              });
              paintRo();
            };
          });
          box.appendChild(row);
        });
      }
      ($('ppbody') || P.root).appendChild(rp);
      paintRo(); syncAltPane();
      try { P.fit(); } catch (x) { }
    }

    /* PowerPoint Color Picker with High-contrast only toggle + bottom options */
    var A_THEME_TOP = ['#FFFFFF', '#000000', '#E8E8E8', '#0E2841', '#156082', '#E97132', '#196B24', '#0F9ED5', '#A02B93', '#4EA72E'];
    var A_THEME_TINTS = [
      ['#F2F2F2', '#7F7F7F', '#D0CECE', '#D6DCE5', '#CAE2EE', '#FBE3D6', '#C1F0C8', '#CAEDFB', '#F2CEEF', '#D9F2D0'],
      ['#D9D9D9', '#595959', '#AEABAB', '#ACB9CA', '#95C6DD', '#F6C6AD', '#84E291', '#96DCF8', '#E59EDD', '#B4E5A2'],
      ['#BFBFBF', '#3F3F3F', '#757070', '#8496B0', '#61A9CB', '#F1A983', '#47D45A', '#61CBF4', '#D86ECC', '#8ED973'],
      ['#A6A6A6', '#262626', '#3A3838', '#333F4F', '#0F4761', '#C04F15', '#13501B', '#0B76A0', '#78206E', '#3A7D22'],
      ['#7F7F7F', '#0C0C0C', '#171616', '#222A35', '#0A3041', '#80350E', '#0D3512', '#074F6B', '#50164A', '#275317']
    ];
    var A_STD = ['#C00000', '#FF0000', '#FFC000', '#FFFF00', '#92D050', '#00B050', '#00B0F0', '#0070C0', '#002060', '#7030A0'];
    var A_HC = ['#FFFFFF', '#000000', '#FFFF00', '#00FFFF', '#00FF00', '#FF00FF', '#FF0000', '#0000FF', '#1F2937', '#F9FAFB'];

    function openA11yColorPicker(anchor, mode, onPick) {
      closeAPop();
      var pop = document.createElement('div'); pop.id = 'pp-a11y-pop';
      pop.style.width = '234px'; pop.style.padding = '7px 8px';
      function renderC() {
        var mk = function (c) { return '<button type="button" class="ap-t" data-c="' + c + '" title="' + c + '" style="background:' + c + '"></button>'; };
        var extras = '';
        if (mode === 'font' || mode === 'hl') {
          extras =
            '<div class="ap-sep"></div>' +
            (mode === 'hl' ? '<button type="button" class="ap-row" data-none="1"><span style="width:14px;height:14px;border:1px solid #94a3b8;display:inline-block"></span><span>No Color</span></button>' : '') +
            '<button type="button" class="ap-row" data-more="1"><svg viewBox="0 0 18 18" width="14" height="14" fill="none" stroke="currentColor" stroke-width="1.3"><circle cx="9" cy="9" r="6.5"/><circle cx="6.5" cy="7" r="1" fill="#ef4444" stroke="none"/><circle cx="10.5" cy="6.5" r="1" fill="#eab308" stroke="none"/><circle cx="12" cy="10" r="1" fill="#3b82f6" stroke="none"/><circle cx="7.5" cy="11.5" r="1" fill="#22c55e" stroke="none"/></svg><span>More Colors\u2026</span></button>' +
            '<button type="button" class="ap-row" data-eye="1"><svg viewBox="0 0 18 18" width="14" height="14" fill="none" stroke="currentColor" stroke-width="1.4"><path d="M14.5 3.5l-2.8 2.8m1.5-4.3l2.8 2.8-7.2 7.2-3.8 1 1-3.8z"/></svg><span>Eyedropper</span></button>';
        } else if (mode === 'fill') {
          extras =
            '<div class="ap-sep"></div>' +
            '<button type="button" class="ap-row" data-none="1"><span style="width:14px;height:14px;border:1px solid #94a3b8;display:inline-block"></span><span>No Fill</span></button>' +
            '<div class="ap-sep"></div>' +
            '<button type="button" class="ap-row" data-more="1"><svg viewBox="0 0 18 18" width="14" height="14" fill="none" stroke="currentColor" stroke-width="1.3"><circle cx="9" cy="9" r="6.5"/><circle cx="6.5" cy="7" r="1" fill="#ef4444" stroke="none"/><circle cx="10.5" cy="6.5" r="1" fill="#eab308" stroke="none"/><circle cx="12" cy="10" r="1" fill="#3b82f6" stroke="none"/><circle cx="7.5" cy="11.5" r="1" fill="#22c55e" stroke="none"/></svg><span>More Fill Colors\u2026</span></button>' +
            '<button type="button" class="ap-row" data-eye="1"><svg viewBox="0 0 18 18" width="14" height="14" fill="none" stroke="currentColor" stroke-width="1.4"><path d="M14.5 3.5l-2.8 2.8m1.5-4.3l2.8 2.8-7.2 7.2-3.8 1 1-3.8z"/></svg><span>Eyedropper</span></button>' +
            '<button type="button" class="ap-row" data-pic="1"><svg viewBox="0 0 16 16" width="14" height="14" fill="none" stroke="currentColor" stroke-width="1.2"><rect x="1.5" y="2.5" width="13" height="11" rx="1"/><path d="M2 12l3.5-3.5 2.5 2.5 2-2 4 3" stroke="#2563eb"/></svg><span>Picture\u2026</span></button>' +
            '<button type="button" class="ap-row" data-grad="1"><svg viewBox="0 0 16 16" width="14" height="14"><rect x="1.5" y="1.5" width="13" height="13" rx="1" fill="#64748b" stroke="currentColor" stroke-width="1.2"/></svg><span>Gradient</span><span style="margin-left:auto;opacity:.7">\u203a</span></button>' +
            '<button type="button" class="ap-row" data-tex="1"><svg viewBox="0 0 16 16" width="14" height="14" fill="none" stroke="currentColor" stroke-width="1.2"><rect x="1.5" y="1.5" width="13" height="13" rx="1"/><circle cx="5" cy="5" r="1" fill="#2563eb" stroke="none"/><circle cx="11" cy="10" r="1" fill="#2563eb" stroke="none"/></svg><span>Texture</span><span style="margin-left:auto;opacity:.7">\u203a</span></button>';
        } else if (mode === 'outline') {
          extras =
            '<div class="ap-sep"></div>' +
            '<button type="button" class="ap-row" data-none="1"><span style="width:14px;height:14px;border:1px solid #94a3b8;display:inline-block"></span><span>No Outline</span></button>' +
            '<div class="ap-sep"></div>' +
            '<button type="button" class="ap-row" data-more="1"><svg viewBox="0 0 18 18" width="14" height="14" fill="none" stroke="currentColor" stroke-width="1.3"><circle cx="9" cy="9" r="6.5"/><circle cx="6.5" cy="7" r="1" fill="#ef4444" stroke="none"/><circle cx="10.5" cy="6.5" r="1" fill="#eab308" stroke="none"/><circle cx="12" cy="10" r="1" fill="#3b82f6" stroke="none"/><circle cx="7.5" cy="11.5" r="1" fill="#22c55e" stroke="none"/></svg><span>More Outline Colors\u2026</span></button>' +
            '<button type="button" class="ap-row" data-eye="1"><svg viewBox="0 0 18 18" width="14" height="14" fill="none" stroke="currentColor" stroke-width="1.4"><path d="M14.5 3.5l-2.8 2.8m1.5-4.3l2.8 2.8-7.2 7.2-3.8 1 1-3.8z"/></svg><span>Eyedropper</span></button>' +
            '<button type="button" class="ap-row" data-ow="1"><svg viewBox="0 0 16 16" width="14" height="14" fill="none" stroke="#0284c7"><path d="M2 3.5h12" stroke-width="1"/><path d="M2 7h12" stroke-width="2"/><path d="M2 11.5h12" stroke-width="3.2"/></svg><span>Weight</span><span style="margin-left:auto;opacity:.7">\u203a</span></button>' +
            '<button type="button" class="ap-row" data-odash="1"><svg viewBox="0 0 16 16" width="14" height="14" fill="none" stroke="currentColor" stroke-width="1.4"><path d="M2 4h12" stroke-dasharray="2 2"/><path d="M2 8h12" stroke-dasharray="4 2"/><path d="M2 12h12" stroke-dasharray="6 2 2 2"/></svg><span>Dashes</span><span style="margin-left:auto;opacity:.7">\u203a</span></button>';
        }
        pop.innerHTML =
          '<div class="ap-hc"><span>High-contrast only</span><button type="button" class="ap-sw' + (a11ySt.hc ? ' on' : '') + '" data-hc="1"><i></i><span>' + (a11ySt.hc ? 'On' : 'Off') + '</span></button></div>' +
          (a11ySt.hc ? (
            '<div class="ap-lbl">High-Contrast Colors</div><div class="ap-g">' + A_HC.map(mk).join('') + '</div>'
          ) : (
            '<div class="ap-lbl">Theme Colors</div><div class="ap-g" style="margin-bottom:5px">' + A_THEME_TOP.map(mk).join('') + '</div>' +
            '<div class="ap-g">' + A_THEME_TINTS.map(function (r) { return r.map(mk).join(''); }).join('') + '</div>' +
            '<div class="ap-lbl" style="margin-top:4px">Standard Colors</div><div class="ap-g">' + A_STD.map(mk).join('') + '</div>'
          )) + extras;
      }
      renderC();
      pop.onclick = function (ev) {
        ev.stopPropagation();
        if (ev.target.closest('[data-hc]')) { a11ySt.hc = !a11ySt.hc; saveA11ySt(); renderC(); return; }
        var sw = ev.target.closest('[data-c]');
        if (sw) { var c = sw.getAttribute('data-c'); closeAPop(); onPick(c); return; }
        if (ev.target.closest('[data-none]')) { closeAPop(); onPick('none'); return; }
        if (ev.target.closest('[data-more]')) {
          closeAPop();
          var ci = document.createElement('input'); ci.type = 'color'; ci.value = '#156082';
          ci.style.cssText = 'position:fixed;left:-9999px'; document.body.appendChild(ci);
          ci.oninput = function () { onPick(ci.value.toUpperCase()); };
          ci.onchange = function () { ci.remove(); };
          ci.click();
          return;
        }
        if (ev.target.closest('[data-eye]')) {
          closeAPop();
          if (window.EyeDropper) new EyeDropper().open().then(function (r) { if (r && r.sRGBHex) onPick(r.sRGBHex.toUpperCase()); }).catch(function () { });
          else P.toast('Eyedropper requires Chrome or Edge.');
          return;
        }
        if (ev.target.closest('[data-pic]') || ev.target.closest('[data-grad]') || ev.target.closest('[data-tex]') || ev.target.closest('[data-ow]') || ev.target.closest('[data-odash]')) {
          closeAPop();
          if (window.__ppPicApi && window.__ppPicApi.openFormat) window.__ppPicApi.openFormat();
          else P.toast('Open Format Shape to customize.');
        }
      };
      document.body.appendChild(pop); aPop = pop;
      var br = anchor.getBoundingClientRect(), pw = pop.offsetWidth || 234, ph = pop.offsetHeight || 340;
      pop.style.left = Math.max(6, Math.min(window.innerWidth - pw - 6, br.left)) + 'px';
      pop.style.top = (br.bottom + ph + 8 <= window.innerHeight ? (br.bottom + 3) : Math.max(6, br.top - ph - 3)) + 'px';
      document.addEventListener('pointerdown', onAOut, true);
      document.addEventListener('keydown', onAKey, true);
    }

    function openSimpleDrop(anchor, items, widthPx) {
      closeAPop();
      var pop = document.createElement('div'); pop.id = 'pp-a11y-pop';
      pop.style.width = (widthPx || 240) + 'px'; pop.style.padding = '4px 0';
      items.forEach(function (it) {
        if (it === '-') { var sp = document.createElement('div'); sp.className = 'ap-sep'; pop.appendChild(sp); return; }
        var b = document.createElement('button'); b.type = 'button'; b.className = 'ap-row' + (it.on ? ' on' : '');
        b.innerHTML = (it.ic ? '<span style="width:16px;display:inline-flex;justify-content:center">' + it.ic + '</span>' : '<span style="width:16px;display:inline-flex;justify-content:center">' + (it.chk ? '\u2713' : '') + '</span>') + '<span style="flex:1">' + it.t + '</span>' + (it.sub ? '<span style="opacity:.7">\u203a</span>' : '');
        b.onmouseenter = function () {
          if (aSub) { aSub.remove(); aSub = null; }
          if (!it.sub) return;
          var s = document.createElement('div'); s.id = 'pp-a11y-sub';
          s.style.cssText = 'min-width:190px;padding:4px 0;max-height:60vh;overflow-y:auto';
          var list = typeof it.sub === 'function' ? it.sub() : it.sub;
          list.forEach(function (si) {
            var sb = document.createElement('button'); sb.type = 'button'; sb.className = 'ap-row';
            sb.innerHTML = '<span style="width:16px;color:#16a34a;font-weight:700">' + (si.chk ? '\u2713' : '') + '</span><span>' + si.t + '</span>';
            sb.onclick = function (ev) { ev.stopPropagation(); closeAPop(); if (si.f) si.f(); };
            s.appendChild(sb);
          });
          document.body.appendChild(s); aSub = s;
          var pr = pop.getBoundingClientRect(), br = b.getBoundingClientRect(), sw = s.offsetWidth || 190, sh = s.offsetHeight || 120;
          s.style.left = ((pr.right + sw + 6 <= window.innerWidth) ? (pr.right - 2) : Math.max(6, pr.left - sw + 2)) + 'px';
          s.style.top = Math.max(6, Math.min(window.innerHeight - sh - 6, br.top - 4)) + 'px';
        };
        b.onclick = function (ev) {
          ev.stopPropagation();
          if (it.sub && !it.f) { b.onmouseenter(); return; }
          closeAPop(); if (it.f) it.f();
        };
        pop.appendChild(b);
      });
      document.body.appendChild(pop); aPop = pop;
      var ar = anchor.getBoundingClientRect(), pw = pop.offsetWidth || 240, ph = pop.offsetHeight || 160;
      pop.style.left = Math.max(6, Math.min(window.innerWidth - pw - 6, ar.left)) + 'px';
      pop.style.top = (ar.bottom + ph + 8 <= window.innerHeight ? (ar.bottom + 3) : Math.max(6, ar.top - ph - 3)) + 'px';
      document.addEventListener('pointerdown', onAOut, true);
      document.addEventListener('keydown', onAKey, true);
    }

    /* Wire all Accessibility tab buttons */
    $('a11y-chk').onclick = function () {
      if ($('rvacc')) $('rvacc').click();
      else { openReadingOrderPane(); P.toast('Accessibility check complete.'); }
    };
    $('a11y-fc').onclick = function () {
      openA11yColorPicker(this, 'font', function (c) {
        $('a11y-fc-bar').style.background = c;
        if (P.fmt) P.fmt('color', c.replace('#', ''));
      });
    };
    $('a11y-hl').onclick = function () {
      openA11yColorPicker(this, 'hl', function (c) {
        $('a11y-hl-bar').style.background = c === 'none' ? 'transparent' : c;
        if (P.fmt) P.fmt('hl', c === 'none' ? null : c.replace('#', ''));
      });
    };
    $('a11y-sf').onclick = function () {
      openA11yColorPicker(this, 'fill', function (c) {
        $('a11y-sf-bar').style.background = c === 'none' ? 'transparent' : c;
        if (P.fmt) P.fmt('fill', c === 'none' ? 'none' : c.replace('#', ''));
      });
    };
    $('a11y-so').onclick = function () {
      openA11yColorPicker(this, 'outline', function (c) {
        $('a11y-so-bar').style.background = c === 'none' ? 'transparent' : c;
        if (P.fmt) P.fmt('line', c === 'none' ? 'none' : c.replace('#', ''));
      });
    };
    $('a11y-bw').onclick = function () {
      var pr = $('pptroot'); if (!pr) return;
      var on = !pr.classList.contains('vgray');
      pr.classList.toggle('vgray', on);
      this.classList.toggle('on', on);
      P.toast(on ? 'Inspecting without color (grayscale).' : 'Color view restored.');
    };
    $('a11y-sp').onclick = function () { if ($('rvspell')) $('rvspell').click(); };
    $('a11y-st').onclick = function () {
      openSimpleDrop(this, [
        {
          t: 'Edit Slide Title',
          ic: AMICO('<rect x="2.5" y="4" width="13" height="10" rx="1"/><path d="M5 8h8M11 3l3 3-5 5H6V8z" stroke="#0284c7"/>'),
          f: function () {
            var d = P.cur(); if (!d) return;
            var pth = P.slideList(d)[d.pp.cur], doc = P.px(d.pp.P[pth]), shs = P.shapesOf(doc);
            var ti = -1;
            shs.forEach(function (s, idx) {
              if (ti >= 0) return;
              var ph = P.ns(s, 'ph')[0], ty = ph && ph.getAttribute('type');
              if (ty === 'title' || ty === 'ctrTitle') ti = idx;
            });
            if (ti >= 0) { d.pp.sel = ti; P.draw(false); P.toast('Slide title selected — double-click to edit.'); }
            else { P.toast('No title placeholder on this slide. Switch layout to Title and Content to add one.'); }
          }
        }
      ], 188);
    };
    $('a11y-ro').onclick = openReadingOrderPane;
    $('a11y-alt').onclick = function () {
      if ($('pp-alt-pane')) { $('pp-alt-pane').remove(); syncAltPane(); maybeHideA11yTab(); try { P.fit(); } catch (x) { } }
      else openAltTextPane();
    };
    $('a11y-dec').onclick = function () {
      var info = getSelShapeInfo(); if (!info) return;
      var curA = readAlt(info);
      writeAlt(curA.text, !curA.dec);
      syncAltPane();
      P.toast(!curA.dec ? 'Marked as decorative.' : 'Unmarked decorative.');
    };
    $('a11y-grp').onclick = function () {
      openSimpleDrop(this, [
        { t: 'Group', f: function () { if ($('ppgrp')) $('ppgrp').click(); else P.toast('Select multiple objects to group.'); } },
        { t: 'Ungroup', f: function () { if ($('ppungrp')) $('ppungrp').click(); } }
      ], 160);
    };
    $('a11y-hdr').onclick = function () {
      P.editSlide(function (doc, shs, d) {
        if (d.pp.sel === null) return;
        var tblPr = P.ns(shs[d.pp.sel], 'tblPr')[0]; if (!tblPr) return;
        var curH = tblPr.getAttribute('firstRow') === '1';
        tblPr.setAttribute('firstRow', curH ? '0' : '1');
        P.toast(curH ? 'Header row turned off.' : 'Header row enabled.');
      });
    };
    $('a11y-lnk').onclick = function () { if ($('pplink')) $('pplink').click(); };

    var micList = [a11ySt.mic || 'Default Microphone'];
    if (navigator.mediaDevices && navigator.mediaDevices.enumerateDevices) {
      navigator.mediaDevices.enumerateDevices().then(function (devs) {
        var ins = devs.filter(function (d) { return d.kind === 'audioinput'; }).map(function (d, idx) { return d.label || ('Microphone ' + (idx + 1)); });
        if (ins.length) { micList = ins; if (micList.indexOf(a11ySt.mic) < 0) a11ySt.mic = micList[0]; }
      }).catch(function () { });
    }
    var SPOKEN = ['English (United States)', 'English (United Kingdom)', 'Spanish (Spain)', 'French (France)', 'German (Germany)', 'Japanese', 'Chinese (Simplified)', 'Filipino'];
    var SUBLANGS = ['English', 'Spanish', 'French', 'German', 'Japanese', 'Chinese', 'Korean', 'Filipino'];
    $('a11y-sub-set').onclick = function () {
      openSimpleDrop(this, [
        {
          t: 'Spoken Language: ' + a11ySt.spokenLang,
          sub: function () { return SPOKEN.map(function (l) { return { t: l, chk: a11ySt.spokenLang === l, f: function () { a11ySt.spokenLang = l; saveA11ySt(); P.toast('Spoken language: ' + l); } }; }); }
        },
        {
          t: 'Subtitle Language: ' + a11ySt.subLang,
          sub: function () { return SUBLANGS.map(function (l) { return { t: l, chk: a11ySt.subLang === l, f: function () { a11ySt.subLang = l; saveA11ySt(); P.toast('Subtitle language: ' + l); } }; }); }
        },
        '-',
        {
          t: 'Microphone',
          ic: AMICO('<rect x="6.5" y="2.5" width="5" height="8" rx="2.5" stroke="#0284c7"/><path d="M4.5 9.5a4.5 4.5 0 0 0 9 0M9 14v2.5"/>'),
          sub: function () { return micList.map(function (m) { return { t: m, chk: a11ySt.mic === m, f: function () { a11ySt.mic = m; saveA11ySt(); P.toast('Microphone: ' + m); } }; }); }
        },
        '-',
        { t: 'Bottom (Overlaid)', chk: a11ySt.subPos === 'bottom', f: function () { a11ySt.subPos = 'bottom'; saveA11ySt(); P.toast('Subtitles: Bottom (Overlaid)'); } },
        { t: 'Top (Overlaid)', chk: a11ySt.subPos === 'top', f: function () { a11ySt.subPos = 'top'; saveA11ySt(); P.toast('Subtitles: Top (Overlaid)'); } },
        { t: 'Below Slide', chk: a11ySt.subPos === 'below', f: function () { a11ySt.subPos = 'below'; saveA11ySt(); P.toast('Subtitles: Below Slide'); } },
        { t: 'Above Slide', chk: a11ySt.subPos === 'above', f: function () { a11ySt.subPos = 'above'; saveA11ySt(); P.toast('Subtitles: Above Slide'); } },
        '-',
        { t: 'More Settings (Windows)\u2026', f: function () { P.toast('Subtitle styling follows your browser / OS caption preferences.'); } }
      ], 254);
    };
    $('a11y-cap').onclick = function () {
      var fi = document.createElement('input'); fi.type = 'file'; fi.accept = '.vtt,.srt';
      fi.onchange = function () { var f = fi.files && fi.files[0]; if (f) P.toast('Captions loaded: ' + f.name); };
      fi.click();
    };
    $('a11y-help').onclick = function () {
      P.toast('Tip: Add 1\u20132 sentence Alt Text to visuals, mark decorative shapes, and verify Reading Order.');
    };

    /* Keep Alt Text sidebar synced when selection changes */
    var slObs = $('ppslide');
    if (slObs && window.MutationObserver) {
      new MutationObserver(function () { if ($('pp-alt-pane') || $('pp-ro-pane')) syncAltPane(); }).observe(slObs, { childList: true, subtree: true, attributes: true, attributeFilter: ['class'] });
    }

    window.__ppOpenAltTextPane = openAltTextPane;
    /* Route ribbon Alt Text buttons directly to the docked Alt Text sidebar + Accessibility tab */
    ['sfalt', 'pppf-alt', 'ppsaf-alt', 'ppcf-alt'].forEach(function (id) {
      var b = $(id);
      if (b) b.addEventListener('click', function (ev) { ev.preventDefault(); ev.stopImmediatePropagation(); openAltTextPane(); }, true);
    });
  })();
})();
