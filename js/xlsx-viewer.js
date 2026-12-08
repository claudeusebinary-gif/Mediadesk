/* Mediadesk — Excel (.xlsx) Viewer with Excel-style Ribbon Tabs (viewer-only mode) */
(function () {
  'use strict';

  var EXCEL_TABS = [
    ['home', 'Home'],
    ['insert', 'Insert'],
    ['pagelayout', 'Page Layout'],
    ['formulas', 'Formulas'],
    ['data', 'Data'],
    ['review', 'Review'],
    ['view', 'View'],
    ['automate', 'Automate'],
    ['developer', 'Developer'],
    ['help', 'Help']
  ];

  var DEFAULT_THEME = [
    'FFFFFF', '000000', 'E7E6E6', '44546A', '4472C4', 'ED7D31',
    'A5A5A5', 'FFC000', '5B9BD5', '70AD47', '0563C1', '954F72'
  ];

  var INDEXED_COLORS = {
    0: '000000', 1: 'FFFFFF', 2: 'FF0000', 3: '00FF00', 4: '0000FF', 5: 'FFFF00',
    6: 'FF00FF', 7: '00FFFF', 8: '000000', 9: 'FFFFFF', 10: 'FF0000', 11: '00FF00',
    12: '0000FF', 13: 'FFFF00', 14: 'FF00FF', 15: '00FFFF', 16: '800000', 17: '008000',
    18: '000080', 19: '808000', 20: '800080', 21: '008080', 22: 'C0C0C0', 23: '808080',
    24: '9999FF', 25: '993366', 26: 'FFFFCC', 27: 'CCFFFF', 28: '660066', 29: 'FF8080',
    30: '0066CC', 31: 'CCCCFF', 32: '000080', 33: 'FF00FF', 34: 'FFFF00', 35: '00FFFF',
    36: '800080', 37: '800000', 38: '008080', 39: '0000FF', 40: '00CCFF', 41: 'CCFFFF',
    42: 'CCFFCC', 43: 'FFFF99', 44: '99CCFF', 45: 'FF99CC', 46: 'CC99FF', 47: 'FFCC99',
    48: '3366FF', 49: '33CCCC', 50: '99CC00', 51: 'FFCC00', 52: 'FF9900', 53: 'FF6600',
    54: '666699', 55: '969696', 56: '003366', 57: '339966', 58: '003300', 59: '333300',
    60: '993300', 61: '993366', 62: '333399', 63: '333333', 64: '000000', 65: 'FFFFFF'
  };

  function colToName(n) {
    var s = '', k = n + 1;
    while (k > 0) {
      var m = (k - 1) % 26;
      s = String.fromCharCode(65 + m) + s;
      k = Math.floor((k - 1) / 26);
    }
    return s;
  }

  function nameToCol(letters) {
    var n = 0;
    for (var i = 0; i < letters.length; i++) n = n * 26 + (letters.charCodeAt(i) - 64);
    return n - 1;
  }

  function parseRef(ref) {
    var m = /^([A-Z]+)(\d+)$/i.exec(ref || '');
    return m ? { c: nameToCol(m[1].toUpperCase()), r: parseInt(m[2], 10) - 1 } : null;
  }

  function applyTint(hex, tint) {
    if (!hex || hex.length !== 6 || !tint) return hex;
    var r = parseInt(hex.slice(0, 2), 16);
    var g = parseInt(hex.slice(2, 4), 16);
    var b = parseInt(hex.slice(4, 6), 16);
    var fn = function (ch) {
      return Math.max(0, Math.min(255, Math.round(tint < 0 ? ch * (1 + tint) : ch + (255 - ch) * tint)));
    };
    return [fn(r), fn(g), fn(b)].map(function (v) { return (v < 16 ? '0' : '') + v.toString(16); }).join('');
  }

  function resolveColor(el, themeColors) {
    if (!el) return '';
    var rgb = el.getAttribute('rgb');
    if (rgb) {
      var h = rgb.length === 8 ? rgb.slice(2) : rgb;
      return '#' + h;
    }
    var th = el.getAttribute('theme');
    if (th !== null && th !== '') {
      var base = (themeColors && themeColors[+th]) || DEFAULT_THEME[+th] || '';
      var tint = parseFloat(el.getAttribute('tint') || '0');
      if (base) return '#' + applyTint(base, isNaN(tint) ? 0 : tint);
    }
    var idx = el.getAttribute('indexed');
    if (idx !== null && idx !== '' && INDEXED_COLORS[+idx]) {
      if (+idx === 64 || +idx === 65) return '';
      return '#' + INDEXED_COLORS[+idx];
    }
    return '';
  }

  function escHtml(s) {
    return String(s == null ? '' : s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
  }

  function excelDateToStr(serial, fmt) {
    if (!isFinite(serial)) return String(serial);
    var epoch = Date.UTC(1899, 11, 30);
    var d = new Date(epoch + Math.round(serial * 86400000));
    var y = d.getUTCFullYear(), mo = d.getUTCMonth() + 1, da = d.getUTCDate();
    if (/h|s|AM\/PM/i.test(fmt || '') && !/y|d/i.test(fmt || '')) {
      var hh = d.getUTCHours(), mm = d.getUTCMinutes();
      return (hh < 10 ? '0' : '') + hh + ':' + (mm < 10 ? '0' : '') + mm;
    }
    return y + '-' + (mo < 10 ? '0' : '') + mo + '-' + (da < 10 ? '0' : '') + da;
  }

  function formatNumber(val, numFmtId, numFmts) {
    var num = parseFloat(val);
    if (isNaN(num)) return String(val);
    var fmt = (numFmts && numFmts[numFmtId]) || '';
    if ((numFmtId >= 14 && numFmtId <= 22) || (numFmtId >= 45 && numFmtId <= 47) || (fmt && /[ymd]/i.test(fmt.replace(/"[^"]*"/g, '')) && !/[#0?]/.test(fmt))) {
      return excelDateToStr(num, fmt);
    }
    if (numFmtId === 9 || (fmt && fmt.indexOf('%') >= 0 && !/\.0/.test(fmt))) return Math.round(num * 100) + '%';
    if (numFmtId === 10 || (fmt && fmt.indexOf('%') >= 0)) return (num * 100).toFixed(2) + '%';
    if (numFmtId === 3 || numFmtId === 37 || numFmtId === 38) return Math.round(num).toLocaleString();
    if (numFmtId === 4 || numFmtId === 39 || numFmtId === 40 || (fmt && /#,##0\.00/.test(fmt))) {
      var prefix = fmt && /\$/.test(fmt) ? '$' : (fmt && /\u20ac/.test(fmt) ? '\u20ac' : (fmt && /\u00a3/.test(fmt) ? '\u00a3' : ''));
      return prefix + num.toLocaleString(undefined, { minimumFractionDigits: 2, maximumFractionDigits: 2 });
    }
    if (numFmtId === 2) return num.toFixed(2);
    if (Math.abs(num - Math.round(num)) < 1e-10) return String(Math.round(num));
    return String(Number(num.toPrecision(12)));
  }

  function kidsByName(el, local) {
    if (!el) return [];
    var out = [];
    for (var i = 0; i < el.children.length; i++) {
      if (el.children[i].localName === local) out.push(el.children[i]);
    }
    return out;
  }

  function firstKid(el, local) {
    if (!el) return null;
    for (var i = 0; i < el.children.length; i++) {
      if (el.children[i].localName === local) return el.children[i];
    }
    return null;
  }

  async function parseXlsxBuffer(buf) {
    if (!window.JSZip) throw new Error('JSZip not loaded');
    var zip = await window.JSZip.loadAsync(buf);
    var dp = new DOMParser();
    var readXml = async function (p) {
      var f = zip.file(p) || zip.file(p.replace(/^\//, ''));
      if (!f) return null;
      return dp.parseFromString(await f.async('string'), 'application/xml');
    };

    /* 1. Theme colors */
    var themeColors = DEFAULT_THEME.slice();
    var thDoc = await readXml('xl/theme/theme1.xml');
    if (thDoc) {
      var clrScheme = thDoc.getElementsByTagNameNS('*', 'clrScheme')[0];
      if (clrScheme) {
        var order = ['lt1', 'dk1', 'lt2', 'dk2', 'accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6', 'hlink', 'folHlink'];
        order.forEach(function (nm, idx) {
          var node = clrScheme.getElementsByTagNameNS('*', nm)[0];
          var c = node && node.firstElementChild;
          if (c) {
            var v = c.getAttribute('lastClr') || c.getAttribute('val');
            if (v && /^[0-9A-Fa-f]{6}$/.test(v)) themeColors[idx] = v.toUpperCase();
          }
        });
      }
    }

    /* 2. Shared strings */
    var sharedStrings = [];
    var ssDoc = await readXml('xl/sharedStrings.xml');
    if (ssDoc) {
      var sis = ssDoc.getElementsByTagNameNS('*', 'si');
      for (var i = 0; i < sis.length; i++) {
        var ts = sis[i].getElementsByTagNameNS('*', 't');
        var s = '';
        for (var j = 0; j < ts.length; j++) s += ts[j].textContent || '';
        sharedStrings.push(s);
      }
    }

    /* 3. Styles */
    var numFmts = {}, fonts = [], fills = [], borders = [], xfs = [];
    var stDoc = await readXml('xl/styles.xml');
    if (stDoc) {
      var nfNodes = stDoc.getElementsByTagNameNS('*', 'numFmt');
      for (var ni = 0; ni < nfNodes.length; ni++) {
        numFmts[+nfNodes[ni].getAttribute('numFmtId')] = nfNodes[ni].getAttribute('formatCode') || '';
      }
      var fontsEl = stDoc.getElementsByTagNameNS('*', 'fonts')[0];
      kidsByName(fontsEl, 'font').forEach(function (fn) {
        var sz = firstKid(fn, 'sz'), col = firstKid(fn, 'color'), nm = firstKid(fn, 'name');
        fonts.push({
          b: !!firstKid(fn, 'b'),
          i: !!firstKid(fn, 'i'),
          u: !!firstKid(fn, 'u'),
          strike: !!firstKid(fn, 'strike'),
          sz: sz ? parseFloat(sz.getAttribute('val') || '11') : 11,
          color: resolveColor(col, themeColors),
          name: nm ? nm.getAttribute('val') : ''
        });
      });
      var fillsEl = stDoc.getElementsByTagNameNS('*', 'fills')[0];
      kidsByName(fillsEl, 'fill').forEach(function (fl) {
        var pf = firstKid(fl, 'patternFill');
        var pt = pf && pf.getAttribute('patternType');
        var bg = '';
        if (pt && pt !== 'none' && pt !== 'gray125') {
          bg = resolveColor(firstKid(pf, 'fgColor'), themeColors) || resolveColor(firstKid(pf, 'bgColor'), themeColors);
        }
        fills.push(bg);
      });
      var bdsEl = stDoc.getElementsByTagNameNS('*', 'borders')[0];
      kidsByName(bdsEl, 'border').forEach(function (bd) {
        var mk = function (side) {
          var el = firstKid(bd, side);
          var st = el && el.getAttribute('style');
          if (!st || st === 'none') return '';
          var c = resolveColor(firstKid(el, 'color'), themeColors) || '#94a3b8';
          var w = /thick|medium/i.test(st) ? '2px' : '1px';
          var sty = /dash/i.test(st) ? 'dashed' : /dot/i.test(st) ? 'dotted' : /double/i.test(st) ? 'double' : 'solid';
          return w + ' ' + sty + ' ' + c;
        };
        borders.push({ t: mk('top'), r: mk('right'), b: mk('bottom'), l: mk('left') });
      });
      var cxfs = stDoc.getElementsByTagNameNS('*', 'cellXfs')[0];
      kidsByName(cxfs, 'xf').forEach(function (xf) {
        var al = firstKid(xf, 'alignment');
        xfs.push({
          numFmtId: +(xf.getAttribute('numFmtId') || 0),
          fontId: +(xf.getAttribute('fontId') || 0),
          fillId: +(xf.getAttribute('fillId') || 0),
          borderId: +(xf.getAttribute('borderId') || 0),
          hAlign: al ? al.getAttribute('horizontal') || '' : '',
          vAlign: al ? al.getAttribute('vertical') || '' : '',
          wrap: al ? al.getAttribute('wrapText') === '1' : false
        });
      });
    }

    /* 4. Workbook & Sheets */
    var wbDoc = await readXml('xl/workbook.xml');
    var relDoc = await readXml('xl/_rels/workbook.xml.rels');
    var relMap = {};
    if (relDoc) {
      var rels = relDoc.getElementsByTagNameNS('*', 'Relationship');
      for (var ri = 0; ri < rels.length; ri++) {
        relMap[rels[ri].getAttribute('Id')] = rels[ri].getAttribute('Target');
      }
    }
    var sheets = [];
    var sheetNodes = wbDoc ? wbDoc.getElementsByTagNameNS('*', 'sheet') : [];
    for (var si2 = 0; si2 < sheetNodes.length; si2++) {
      var sn = sheetNodes[si2];
      var name = sn.getAttribute('name') || ('Sheet' + (si2 + 1));
      var rid = sn.getAttribute('r:id') || sn.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'id');
      var target = relMap[rid] || ('worksheets/sheet' + (si2 + 1) + '.xml');
      var fullPath = target.indexOf('xl/') === 0 ? target : ('xl/' + target.replace(/^\//, ''));
      var sDoc = await readXml(fullPath);
      var sheetData = { name: name, cells: {}, colWidths: {}, rowHeights: {}, merges: [], maxR: 0, maxC: 0 };

      if (sDoc) {
        var colNodes = sDoc.getElementsByTagNameNS('*', 'col');
        for (var ci = 0; ci < colNodes.length; ci++) {
          var cMin = +(colNodes[ci].getAttribute('min') || 1) - 1;
          var cMax = +(colNodes[ci].getAttribute('max') || cMin + 1) - 1;
          var cW = parseFloat(colNodes[ci].getAttribute('width') || '0');
          if (cW > 0) {
            for (var cc = cMin; cc <= Math.min(cMax, cMin + 50); cc++) {
              sheetData.colWidths[cc] = Math.max(36, Math.min(420, Math.round(cW * 7.5 + 10)));
            }
          }
        }
        var mergeNodes = sDoc.getElementsByTagNameNS('*', 'mergeCell');
        for (var mi = 0; mi < mergeNodes.length; mi++) {
          var mr = (mergeNodes[mi].getAttribute('ref') || '').split(':');
          if (mr.length === 2) {
            var a = parseRef(mr[0]), b = parseRef(mr[1]);
            if (a && b) {
              sheetData.merges.push({ r0: a.r, c0: a.c, r1: b.r, c1: b.c });
              if (b.r > sheetData.maxR) sheetData.maxR = b.r;
              if (b.c > sheetData.maxC) sheetData.maxC = b.c;
            }
          }
        }
        var rowNodes = sDoc.getElementsByTagNameNS('*', 'row');
        for (var rwi = 0; rwi < rowNodes.length; rwi++) {
          var rowEl = rowNodes[rwi];
          var rIdx = +(rowEl.getAttribute('r') || (rwi + 1)) - 1;
          var rHt = parseFloat(rowEl.getAttribute('ht') || '0');
          if (rHt > 0) sheetData.rowHeights[rIdx] = Math.max(18, Math.round(rHt * 1.333));
          var cNodes = kidsByName(rowEl, 'c');
          for (var cni = 0; cni < cNodes.length; cni++) {
            var cel = cNodes[cni];
            var ref = cel.getAttribute('r');
            var pos = ref ? parseRef(ref) : { r: rIdx, c: cni };
            if (!pos) continue;
            var t = cel.getAttribute('t') || '';
            var sIdx = +(cel.getAttribute('s') || -1);
            var vEl = firstKid(cel, 'v');
            var fEl = firstKid(cel, 'f');
            var isEl = firstKid(cel, 'is');
            var raw = vEl ? (vEl.textContent || '') : '';
            var formula = fEl ? ('=' + (fEl.textContent || '')) : '';
            var text = '';
            var isNum = false;
            if (t === 's') {
              text = sharedStrings[+raw] != null ? sharedStrings[+raw] : '';
            } else if (t === 'inlineStr' && isEl) {
              var ts2 = isEl.getElementsByTagNameNS('*', 't');
              for (var ti = 0; ti < ts2.length; ti++) text += ts2[ti].textContent || '';
            } else if (t === 'b') {
              text = raw === '1' ? 'TRUE' : 'FALSE';
            } else if (t === 'str' || t === 'e') {
              text = raw;
            } else if (raw !== '') {
              isNum = !isNaN(parseFloat(raw));
              var xfObj = sIdx >= 0 ? xfs[sIdx] : null;
              text = isNum ? formatNumber(raw, xfObj ? xfObj.numFmtId : 0, numFmts) : raw;
            }
            if (text !== '' || formula || sIdx > 0) {
              sheetData.cells[pos.r + ',' + pos.c] = { text: text, raw: raw, formula: formula, s: sIdx, isNum: isNum };
              if (pos.r > sheetData.maxR) sheetData.maxR = pos.r;
              if (pos.c > sheetData.maxC) sheetData.maxC = pos.c;
            }
          }
        }
      }
      sheets.push(sheetData);
    }

    if (!sheets.length) {
      sheets.push({ name: 'Sheet1', cells: {}, colWidths: {}, rowHeights: {}, merges: [], maxR: 0, maxC: 0 });
    }
    return { sheets: sheets, styles: { fonts: fonts, fills: fills, borders: borders, xfs: xfs } };
  }

  async function buildBlankXlsxBytes() {
    var zip = new window.JSZip();
    zip.file('[Content_Types].xml',
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      '<Default Extension="xml" ContentType="application/xml"/>' +
      '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
      '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' +
      '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>' +
      '</Types>');
    zip.file('_rels/.rels',
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>' +
      '</Relationships>');
    zip.file('xl/workbook.xml',
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
      '<sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>');
    zip.file('xl/_rels/workbook.xml.rels',
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>' +
      '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>' +
      '</Relationships>');
    zip.file('xl/styles.xml',
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
      '<fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>' +
      '<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>' +
      '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>' +
      '<cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellXfs>' +
      '</styleSheet>');
    zip.file('xl/worksheets/sheet1.xml',
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData/></worksheet>');
    return await zip.generateAsync({ type: 'uint8array' });
  }

  /* ---- Inject CSS for Excel Viewer ---- */
  function injectStyles() {
    if (document.getElementById('xl-viewer-css')) return;
    var s = document.createElement('style');
    s.id = 'xl-viewer-css';
    s.textContent = [
      '#docscroll:has(> #xlroot:not([hidden])){overflow:hidden!important;padding:0!important;position:relative!important;flex:1!important;width:100%!important}',
      '#docs:has(#xlroot:not([hidden])) #robanner{display:none!important}',
      '#xlroot{position:absolute;inset:0;z-index:6;display:flex;flex-direction:column;background:var(--bg);color:var(--ink);font-family:Segoe UI,system-ui,sans-serif}',
      '#xlroot[hidden]{display:none!important}',
      /* Excel Ribbon Tab Bar (matches screenshot: Home..Help with Excel green active underline) */
      '#xltools{flex:none;background:var(--panel);border-bottom:1px solid var(--line);user-select:none}',
      '#xltools .xl-tabs{display:flex;align-items:center;gap:2px;padding:4px 12px 0;height:34px;box-sizing:border-box;overflow-x:auto;scrollbar-width:none}',
      '#xltools .xl-tabs::-webkit-scrollbar{display:none}',
      '#xltools .xl-tabs button{position:relative;height:30px;padding:0 11px;border:0;border-radius:3px 3px 0 0;background:transparent;color:var(--mute);font:500 13px/1 Segoe UI,system-ui,sans-serif;cursor:pointer;white-space:nowrap;transition:color .12s,background .12s}',
      '#xltools .xl-tabs button:hover{color:var(--ink);background:color-mix(in srgb,var(--card) 55%,transparent)}',
      '#xltools .xl-tabs button.on{color:var(--ink);font-weight:600}',
      '#xltools .xl-tabs button.on::after{content:"";position:absolute;left:9px;right:9px;bottom:0;height:2.5px;border-radius:2px;background:#33a867}',
      /* Empty Ribbon Pane Body (viewer-only mode) */
      '#xltools .xl-pane{height:76px;background:var(--card);border-top:1px solid var(--line);display:flex;align-items:center;padding:0 14px;box-sizing:border-box}',
      '#xltools .xl-pane[hidden]{display:none}',
      /* Formula Bar */
      '#xlfbar{flex:none;display:flex;align-items:center;height:28px;background:var(--panel);border-bottom:1px solid var(--line);padding:0 8px;gap:6px;box-sizing:border-box}',
      '#xlname{width:76px;height:21px;padding:0 6px;border:1px solid var(--line);border-radius:3px;background:var(--card);color:var(--ink);font:600 12px/21px Segoe UI,system-ui,sans-serif;text-align:center;box-sizing:border-box;flex:none}',
      '#xlfx{font:italic 700 13px Georgia,serif;color:var(--mute);padding:0 6px;border-left:1px solid var(--line);border-right:1px solid var(--line);line-height:20px;user-select:none;flex:none}',
      '#xlformula{flex:1;min-width:0;height:21px;padding:0 8px;border:1px solid var(--line);border-radius:3px;background:var(--card);color:var(--ink);font:12.5px/21px Segoe UI,system-ui,sans-serif;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;box-sizing:border-box}',
      /* Spreadsheet Viewport */
      '#xlwrap{flex:1;min-height:0;overflow:auto;background:#ffffff;position:relative}',
      '#xltbl{border-collapse:collapse;table-layout:fixed;background:#ffffff;color:#111827;font:11pt Calibri,Segoe UI,system-ui,sans-serif;user-select:text}',
      '#xltbl th{background:#f3f4f6;color:#374151;font:500 11.5px Segoe UI,system-ui,sans-serif;border:1px solid #d1d5db;padding:0 4px;text-align:center;user-select:none;box-sizing:border-box}',
      '#xltbl thead th{position:sticky;top:0;z-index:3;height:22px}',
      '#xltbl thead th.xl-corner{left:0;z-index:5;width:44px;background:#e5e7eb}',
      '#xltbl tbody th.xl-rh{position:sticky;left:0;z-index:2;width:44px}',
      '#xltbl th.xl-hi{background:#d7efe1;color:#166534;font-weight:700;border-color:#86efac}',
      '#xltbl td{border:1px solid #e2e8f0;padding:1px 6px;height:21px;box-sizing:border-box;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;vertical-align:bottom;position:relative;cursor:cell}',
      '#xltbl td.xl-num{text-align:right}',
      '#xltbl td.xl-wrap{white-space:pre-wrap;word-break:break-word;overflow-wrap:anywhere}',
      '#xltbl td.xl-sel{outline:2px solid #217346;outline-offset:-2px;z-index:1}',
      /* Bottom Sheet Tabs Bar */
      '#xlsheets{flex:none;display:flex;align-items:center;justify-content:space-between;height:30px;background:var(--panel);border-top:1px solid var(--line);padding:0 10px;gap:8px;user-select:none;box-sizing:border-box}',
      '#xlsheets .xl-stabs{display:flex;align-items:stretch;gap:2px;height:100%;overflow-x:auto;scrollbar-width:none}',
      '#xlsheets .xl-stabs::-webkit-scrollbar{display:none}',
      '#xlsheets .xl-stab{padding:0 14px;border:0;border-bottom:2.5px solid transparent;background:transparent;color:var(--mute);font:500 12px Segoe UI,system-ui,sans-serif;cursor:pointer;white-space:nowrap}',
      '#xlsheets .xl-stab:hover{color:var(--ink);background:color-mix(in srgb,var(--card) 55%,transparent)}',
      '#xlsheets .xl-stab.on{background:var(--card);color:#217346;font-weight:700;border-bottom-color:#217346}',
      '#xlsheets .xl-meta{font:11.5px Segoe UI,system-ui,sans-serif;color:var(--mute);white-space:nowrap}'
    ].join('\n');
    document.head.appendChild(s);
  }

  /* ---- Build Root UI inside #docscroll ---- */
  var xlRoot = null, curWb = null, curSheetIdx = 0, selR = 0, selC = 0;

  function ensureRoot() {
    if (xlRoot) return xlRoot;
    injectStyles();
    var host = document.getElementById('docscroll');
    if (!host) return null;

    xlRoot = document.createElement('div');
    xlRoot.id = 'xlroot';
    xlRoot.hidden = true;
    xlRoot.innerHTML =
      '<div id="xltools" role="toolbar" aria-label="Excel ribbon">' +
        '<div class="xl-tabs" role="tablist">' +
          EXCEL_TABS.map(function (t, i) {
            return '<button type="button" role="tab" data-xlt="' + t[0] + '"' + (i === 0 ? ' class="on" aria-selected="true"' : ' aria-selected="false"') + '>' + t[1] + '</button>';
          }).join('') +
        '</div>' +
        EXCEL_TABS.map(function (t, i) {
          return '<div class="xl-pane" data-xlp="' + t[0] + '"' + (i === 0 ? '' : ' hidden') + '></div>';
        }).join('') +
      '</div>' +
      '<div id="xlfbar">' +
        '<div id="xlname" title="Name Box">A1</div>' +
        '<span id="xlfx" title="Formula Bar">fx</span>' +
        '<div id="xlformula" title="Cell value or formula"></div>' +
      '</div>' +
      '<div id="xlwrap" tabindex="0"><table id="xltbl"></table></div>' +
      '<div id="xlsheets">' +
        '<div class="xl-stabs" id="xlstabs" role="tablist"></div>' +
        '<div class="xl-meta" id="xlmeta">Ready</div>' +
      '</div>';
    host.appendChild(xlRoot);

    /* Ribbon tab switching */
    var tabsBar = xlRoot.querySelector('.xl-tabs');
    tabsBar.addEventListener('click', function (e) {
      var b = e.target.closest('button[data-xlt]'); if (!b) return;
      var id = b.dataset.xlt;
      [].forEach.call(tabsBar.querySelectorAll('button'), function (x) {
        var on = x === b;
        x.classList.toggle('on', on);
        x.setAttribute('aria-selected', on ? 'true' : 'false');
      });
      [].forEach.call(xlRoot.querySelectorAll('.xl-pane'), function (p) {
        p.hidden = p.dataset.xlp !== id;
      });
    });

    /* Cell selection */
    var tbl = xlRoot.querySelector('#xltbl');
    tbl.addEventListener('click', function (e) {
      var td = e.target.closest('td[data-r]'); if (!td) return;
      selectCell(+td.dataset.r, +td.dataset.c);
    });

    /* Keyboard arrow navigation */
    xlRoot.querySelector('#xlwrap').addEventListener('keydown', function (e) {
      if (xlRoot.hidden || !curWb) return;
      var dr = 0, dc = 0;
      if (e.key === 'ArrowDown' || e.key === 'Enter') dr = 1;
      else if (e.key === 'ArrowUp') dr = -1;
      else if (e.key === 'ArrowRight' || e.key === 'Tab') dc = 1;
      else if (e.key === 'ArrowLeft') dc = -1;
      else return;
      e.preventDefault();
      var sh = curWb.sheets[curSheetIdx];
      var maxR = Math.max(39, sh.maxR + 10), maxC = Math.max(19, sh.maxC + 4);
      selectCell(Math.max(0, Math.min(maxR, selR + dr)), Math.max(0, Math.min(maxC, selC + dc)));
    });

    return xlRoot;
  }

  function selectCell(r, c) {
    if (!xlRoot || !curWb) return;
    selR = r; selC = c;
    var tbl = xlRoot.querySelector('#xltbl');
    [].forEach.call(tbl.querySelectorAll('.xl-sel,.xl-hi'), function (el) { el.classList.remove('xl-sel', 'xl-hi'); });
    var td = tbl.querySelector('td[data-r="' + r + '"][data-c="' + c + '"]');
    if (td) {
      td.classList.add('xl-sel');
      try { td.scrollIntoView({ block: 'nearest', inline: 'nearest' }); } catch (e) {}
    }
    var ch = tbl.querySelector('thead th[data-c="' + c + '"]');
    var rh = tbl.querySelector('tbody th[data-r="' + r + '"]');
    if (ch) ch.classList.add('xl-hi');
    if (rh) rh.classList.add('xl-hi');

    var ref = colToName(c) + (r + 1);
    xlRoot.querySelector('#xlname').textContent = ref;
    var sh = curWb.sheets[curSheetIdx];
    var cell = sh && sh.cells[r + ',' + c];
    xlRoot.querySelector('#xlformula').textContent = cell ? (cell.formula || cell.text || '') : '';
  }

  function renderSheet(idx) {
    if (!xlRoot || !curWb) return;
    curSheetIdx = Math.max(0, Math.min(curWb.sheets.length - 1, idx));
    var sh = curWb.sheets[curSheetIdx];
    var st = curWb.styles;

    /* Render sheet tabs */
    var tabsHost = xlRoot.querySelector('#xlstabs');
    tabsHost.innerHTML = curWb.sheets.map(function (s, i) {
      return '<button type="button" class="xl-stab' + (i === curSheetIdx ? ' on' : '') + '" data-si="' + i + '">' + escHtml(s.name) + '</button>';
    }).join('');
    tabsHost.onclick = function (e) {
      var b = e.target.closest('.xl-stab[data-si]');
      if (b) renderSheet(+b.dataset.si);
    };

    /* Merge maps */
    var mergeTop = {}, mergeSkip = {};
    sh.merges.forEach(function (m) {
      mergeTop[m.r0 + ',' + m.c0] = { rs: m.r1 - m.r0 + 1, cs: m.c1 - m.c0 + 1 };
      for (var r = m.r0; r <= m.r1; r++) {
        for (var c = m.c0; c <= m.c1; c++) {
          if (r !== m.r0 || c !== m.c0) mergeSkip[r + ',' + c] = 1;
        }
      }
    });

    var rows = Math.max(40, Math.min(500, sh.maxR + 12));
    var cols = Math.max(20, Math.min(80, sh.maxC + 5));

    var colgroup = '<colgroup><col style="width:44px">';
    for (var c0 = 0; c0 < cols; c0++) {
      colgroup += '<col style="width:' + (sh.colWidths[c0] || 92) + 'px">';
    }
    colgroup += '</colgroup>';

    var thead = '<thead><tr><th class="xl-corner"></th>';
    for (var c1 = 0; c1 < cols; c1++) {
      thead += '<th data-c="' + c1 + '">' + colToName(c1) + '</th>';
    }
    thead += '</tr></thead>';

    var bodyParts = ['<tbody>'];
    var nonEmptyCount = 0;
    for (var r = 0; r < rows; r++) {
      var rh = sh.rowHeights[r];
      bodyParts.push('<tr' + (rh ? ' style="height:' + rh + 'px"' : '') + '><th class="xl-rh" data-r="' + r + '">' + (r + 1) + '</th>');
      for (var c = 0; c < cols; c++) {
        var key = r + ',' + c;
        if (mergeSkip[key]) continue;
        var cell = sh.cells[key];
        var mg = mergeTop[key];
        var attrs = ' data-r="' + r + '" data-c="' + c + '"';
        if (mg) {
          if (mg.rs > 1) attrs += ' rowspan="' + mg.rs + '"';
          if (mg.cs > 1) attrs += ' colspan="' + mg.cs + '"';
        }
        var cls = [];
        var css = [];
        if (cell) {
          if (cell.text !== '') nonEmptyCount++;
          if (cell.isNum) cls.push('xl-num');
          var xf = cell.s >= 0 ? st.xfs[cell.s] : null;
          if (xf) {
            var fn = st.fonts[xf.fontId];
            if (fn) {
              if (fn.b) css.push('font-weight:700');
              if (fn.i) css.push('font-style:italic');
              if (fn.u || fn.strike) css.push('text-decoration:' + [fn.u ? 'underline' : '', fn.strike ? 'line-through' : ''].filter(Boolean).join(' '));
              if (fn.sz && fn.sz !== 11) css.push('font-size:' + fn.sz + 'pt');
              if (fn.color) css.push('color:' + fn.color);
              if (fn.name) css.push('font-family:' + fn.name + ',Calibri,sans-serif');
            }
            var fl = st.fills[xf.fillId];
            if (fl) css.push('background:' + fl);
            var bd = st.borders[xf.borderId];
            if (bd) {
              if (bd.t) css.push('border-top:' + bd.t);
              if (bd.r) css.push('border-right:' + bd.r);
              if (bd.b) css.push('border-bottom:' + bd.b);
              if (bd.l) css.push('border-left:' + bd.l);
            }
            if (xf.hAlign) css.push('text-align:' + (xf.hAlign === 'center' ? 'center' : xf.hAlign === 'right' ? 'right' : 'left'));
            if (xf.vAlign) css.push('vertical-align:' + (xf.vAlign === 'top' ? 'top' : xf.vAlign === 'center' ? 'middle' : 'bottom'));
            if (xf.wrap) cls.push('xl-wrap');
          }
        }
        bodyParts.push('<td' + attrs + (cls.length ? ' class="' + cls.join(' ') + '"' : '') + (css.length ? ' style="' + css.join(';') + '"' : '') + '>' + (cell ? escHtml(cell.text) : '') + '</td>');
      }
      bodyParts.push('</tr>');
    }
    bodyParts.push('</tbody>');

    xlRoot.querySelector('#xltbl').innerHTML = colgroup + thead + bodyParts.join('');
    xlRoot.querySelector('#xlmeta').textContent = 'Sheet ' + (curSheetIdx + 1) + ' of ' + curWb.sheets.length + (nonEmptyCount ? ' \u00b7 ' + nonEmptyCount + ' cells' : ' \u00b7 Ready');
    selectCell(0, 0);
  }

  window.xlsxViewer = {
    parse: parseXlsxBuffer,
    blankBytes: buildBlankXlsxBytes,
    show: function (wb) {
      var r = ensureRoot(); if (!r) return;
      curWb = wb;
      r.hidden = false;
      renderSheet(0);
    },
    hide: function () {
      if (xlRoot) xlRoot.hidden = true;
    },
    sheetCount: function (wb) {
      return (wb && wb.sheets && wb.sheets.length) || 0;
    }
  };
})();
