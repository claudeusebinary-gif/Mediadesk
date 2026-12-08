/* Mediadesk — Native Browser Parsers for ODT, ODS, ODP, RTF, XLS, PPT, and CSV */
(function () {
  'use strict';

  function escHtml(s) {
    return String(s == null ? '' : s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
  }
  function escXml(s) { return escHtml(s); }

  function emptyStyles() {
    return {
      fonts: [{ b: false, i: false, u: false, strike: false, sz: 11, color: '', name: 'Calibri' }],
      fills: ['', ''],
      borders: [{}],
      xfs: [{ numFmtId: 0, fontId: 0, fillId: 0, borderId: 0, hAlign: '', vAlign: '', wrap: false }]
    };
  }

  /* ============================================================================
     1. CSV -> xlsxViewer Workbook
     ============================================================================ */
  function parseCsv(text, fileName) {
    var s = String(text || '').replace(/^\uFEFF/, '');
    var rows = [], row = [], cur = '', inQ = false;
    for (var i = 0; i < s.length; i++) {
      var ch = s[i];
      if (inQ) {
        if (ch === '"' && s[i + 1] === '"') { cur += '"'; i++; }
        else if (ch === '"') inQ = false;
        else cur += ch;
      } else {
        if (ch === '"') inQ = true;
        else if (ch === ',') { row.push(cur); cur = ''; }
        else if (ch === '\r' || ch === '\n') {
          if (ch === '\r' && s[i + 1] === '\n') i++;
          row.push(cur); rows.push(row); row = []; cur = '';
        } else cur += ch;
      }
    }
    if (cur !== '' || row.length) { row.push(cur); rows.push(row); }
    while (rows.length && rows[rows.length - 1].length === 1 && rows[rows.length - 1][0] === '') rows.pop();

    var sheet = { name: (fileName || 'Sheet1').replace(/\.csv$/i, '').slice(0, 31) || 'Sheet1', cells: {}, colWidths: {}, rowHeights: {}, merges: [], maxR: 0, maxC: 0 };
    var maxLens = {};
    rows.forEach(function (rArr, r) {
      rArr.forEach(function (val, c) {
        if (val === '') return;
        var trimmed = val.trim();
        var isNum = trimmed !== '' && /^-?\d+(\.\d+)?$/.test(trimmed.replace(/,/g, ''));
        sheet.cells[r + ',' + c] = { text: val, raw: val, formula: '', s: 0, isNum: isNum };
        if (r > sheet.maxR) sheet.maxR = r;
        if (c > sheet.maxC) sheet.maxC = c;
        if (val.length > (maxLens[c] || 0)) maxLens[c] = val.length;
      });
    });
    Object.keys(maxLens).forEach(function (c) {
      sheet.colWidths[+c] = Math.max(76, Math.min(320, maxLens[c] * 8 + 22));
    });
    return { sheets: [sheet], styles: emptyStyles() };
  }

  /* ============================================================================
     2. ODS (OpenDocument Spreadsheet) -> xlsxViewer Workbook
     ============================================================================ */
  async function parseOds(buf) {
    if (!window.JSZip) throw new Error('JSZip not loaded');
    var zip = await window.JSZip.loadAsync(buf);
    var cf = zip.file('content.xml');
    if (!cf) throw new Error('Invalid ODS file: missing content.xml');
    var doc = new DOMParser().parseFromString(await cf.async('string'), 'application/xml');
    var tables = doc.getElementsByTagNameNS('*', 'table');
    var sheets = [];

    for (var ti = 0; ti < tables.length; ti++) {
      var tbl = tables[ti];
      var name = tbl.getAttribute('table:name') || tbl.getAttribute('name') || ('Sheet' + (ti + 1));
      var sh = { name: name, cells: {}, colWidths: {}, rowHeights: {}, merges: [], maxR: 0, maxC: 0 };
      var rowIdx = 0;
      for (var ri = 0; ri < tbl.children.length; ri++) {
        var child = tbl.children[ri];
        if (child.localName !== 'table-row') continue;
        var rowRep = +(child.getAttribute('table:number-rows-repeated') || child.getAttribute('number-rows-repeated') || 1);
        if (rowRep > 500) rowRep = 1;
        var colIdx = 0;
        var rowHasData = false;
        var rowCells = [];
        for (var ci = 0; ci < child.children.length; ci++) {
          var cel = child.children[ci];
          if (cel.localName !== 'table-cell' && cel.localName !== 'covered-table-cell') continue;
          var colRep = +(cel.getAttribute('table:number-columns-repeated') || cel.getAttribute('number-columns-repeated') || 1);
          if (colRep > 200) colRep = 1;
          if (cel.localName === 'covered-table-cell') { colIdx += colRep; continue; }
          var cs = +(cel.getAttribute('table:number-columns-spanned') || cel.getAttribute('number-columns-spanned') || 1);
          var rs = +(cel.getAttribute('table:number-rows-spanned') || cel.getAttribute('number-rows-spanned') || 1);
          var vType = cel.getAttribute('office:value-type') || cel.getAttribute('value-type') || '';
          var rawVal = cel.getAttribute('office:value') || cel.getAttribute('value') || '';
          var fRaw = cel.getAttribute('table:formula') || cel.getAttribute('formula') || '';
          var formula = fRaw ? fRaw.replace(/^of:/i, '') : '';
          var ps = cel.getElementsByTagNameNS('*', 'p');
          var txt = '';
          for (var pi = 0; pi < ps.length; pi++) txt += (pi ? '\n' : '') + (ps[pi].textContent || '');
          if (!txt && rawVal) txt = rawVal;
          var isNum = /^(float|currency|percentage)$/i.test(vType);
          if (txt !== '' || formula) {
            rowHasData = true;
            for (var k = 0; k < colRep; k++) {
              rowCells.push({ c: colIdx + k, text: txt, raw: rawVal || txt, formula: formula, isNum: isNum, cs: cs, rs: rs });
            }
          }
          colIdx += colRep;
        }
        if (rowHasData) {
          for (var rr = 0; rr < Math.min(rowRep, 100); rr++) {
            var rCur = rowIdx + rr;
            rowCells.forEach(function (rc) {
              sh.cells[rCur + ',' + rc.c] = { text: rc.text, raw: rc.raw, formula: rc.formula, s: 0, isNum: rc.isNum };
              if (rCur > sh.maxR) sh.maxR = rCur;
              if (rc.c > sh.maxC) sh.maxC = rc.c;
              if ((rc.cs > 1 || rc.rs > 1) && rr === 0) {
                sh.merges.push({ r0: rCur, c0: rc.c, r1: rCur + rc.rs - 1, c1: rc.c + rc.cs - 1 });
              }
            });
          }
        }
        rowIdx += rowRep;
        if (rowIdx > 1000) break;
      }
      sheets.push(sh);
    }
    if (!sheets.length) sheets.push({ name: 'Sheet1', cells: {}, colWidths: {}, rowHeights: {}, merges: [], maxR: 0, maxC: 0 });
    return { sheets: sheets, styles: emptyStyles() };
  }

  /* ============================================================================
     3. Pure-JS OLE2 CFBF (Compound File Binary Format) Reader (for .xls & .ppt)
     ============================================================================ */
  function readOle2(ab) {
    var u8 = new Uint8Array(ab);
    var dv = new DataView(ab);
    if (u8.length < 512 || u8[0] !== 0xD0 || u8[1] !== 0xCF || u8[2] !== 0x11 || u8[3] !== 0xE0) return null;
    var secShift = dv.getUint16(30, true);
    var miniShift = dv.getUint16(32, true);
    var secSize = 1 << secShift;
    var miniSize = 1 << miniShift;
    var firstDirSec = dv.getInt32(48, true);
    var miniCutoff = dv.getUint32(56, true);
    var firstMiniFatSec = dv.getInt32(60, true);
    var firstDifatSec = dv.getInt32(68, true);

    var secOff = function (s) { return (s + 1) * secSize; };
    var difat = [];
    for (var i = 0; i < 109; i++) {
      var s = dv.getInt32(76 + i * 4, true);
      if (s >= 0) difat.push(s);
    }
    var ds = firstDifatSec, guard = 0;
    while (ds >= 0 && guard++ < 256) {
      var off = secOff(ds);
      if (off + secSize > u8.length) break;
      for (var j = 0; j < secSize / 4 - 1; j++) {
        var v = dv.getInt32(off + j * 4, true);
        if (v >= 0) difat.push(v);
      }
      ds = dv.getInt32(off + secSize - 4, true);
    }

    var fat = [];
    difat.forEach(function (fs) {
      var off = secOff(fs);
      if (off + secSize > u8.length) return;
      for (var k = 0; k < secSize / 4; k++) fat.push(dv.getInt32(off + k * 4, true));
    });

    function readChain(startSec, maxLen) {
      var chunks = [], cur = startSec, total = 0, seen = 0;
      while (cur >= 0 && seen++ < 65536) {
        var off = secOff(cur);
        if (off < 0 || off + secSize > u8.length) break;
        chunks.push(u8.subarray(off, off + secSize));
        total += secSize;
        if (maxLen && total >= maxLen) break;
        cur = fat[cur] !== undefined ? fat[cur] : -2;
      }
      var len = maxLen ? Math.min(maxLen, total) : total;
      var out = new Uint8Array(len), pos = 0;
      for (var ci = 0; ci < chunks.length && pos < len; ci++) {
        var take = Math.min(chunks[ci].length, len - pos);
        out.set(chunks[ci].subarray(0, take), pos);
        pos += take;
      }
      return out;
    }

    var dirBytes = readChain(firstDirSec, 0);
    var dirDv = new DataView(dirBytes.buffer, dirBytes.byteOffset, dirBytes.byteLength);
    var entries = [];
    for (var dOff = 0; dOff + 128 <= dirBytes.length; dOff += 128) {
      var nameLen = dirDv.getUint16(dOff + 64, true);
      var type = dirBytes[dOff + 66];
      if (type === 0) continue;
      var nm = '';
      for (var ni = 0; ni + 2 < nameLen && ni < 64; ni += 2) {
        var ch = dirDv.getUint16(dOff + ni, true);
        if (ch) nm += String.fromCharCode(ch);
      }
      var startSec = dirDv.getInt32(dOff + 116, true);
      var size = dirDv.getUint32(dOff + 120, true);
      entries.push({ name: nm, type: type, startSec: startSec, size: size });
    }

    var rootEntry = entries.filter(function (e) { return e.type === 5; })[0];
    var miniStream = rootEntry && rootEntry.startSec >= 0 ? readChain(rootEntry.startSec, rootEntry.size) : new Uint8Array(0);
    var miniFatBytes = firstMiniFatSec >= 0 ? readChain(firstMiniFatSec, 0) : new Uint8Array(0);
    var miniFat = [];
    if (miniFatBytes.length >= 4) {
      var mDv = new DataView(miniFatBytes.buffer, miniFatBytes.byteOffset, miniFatBytes.byteLength);
      for (var mfi = 0; mfi < miniFatBytes.length / 4; mfi++) miniFat.push(mDv.getInt32(mfi * 4, true));
    }

    function readMiniChain(startSec, size) {
      var out = new Uint8Array(size), pos = 0, cur = startSec, seen = 0;
      while (cur >= 0 && pos < size && seen++ < 65536) {
        var off = cur * miniSize;
        if (off + miniSize > miniStream.length) break;
        var take = Math.min(miniSize, size - pos);
        out.set(miniStream.subarray(off, off + take), pos);
        pos += take;
        cur = miniFat[cur] !== undefined ? miniFat[cur] : -2;
      }
      return out;
    }

    var streams = {};
    entries.forEach(function (e) {
      if (e.type !== 2) return;
      streams[e.name.toLowerCase()] = (e.size < miniCutoff && miniStream.length) ? readMiniChain(e.startSec, e.size) : readChain(e.startSec, e.size);
    });
    return streams;
  }

  /* ============================================================================
     4. XLS (Legacy BIFF8 Excel 97-2003) -> xlsxViewer Workbook
     ============================================================================ */
  function decodeRk(rk) {
    var val;
    if (rk & 2) {
      val = rk >> 2;
    } else {
      var buf = new ArrayBuffer(8), dv = new DataView(buf);
      dv.setUint32(0, 0, true);
      dv.setUint32(4, rk & 0xFFFFFFFC, true);
      val = dv.getFloat64(0, true);
    }
    if (rk & 1) val /= 100;
    return val;
  }

  function parseXls(ab) {
    var streams = readOle2(ab);
    if (!streams) {
      /* Some .xls files are actually HTML tables or CSV/XML exported with .xls extension */
      var txt = new TextDecoder('utf-8', { fatal: false }).decode(ab);
      if (/<table/i.test(txt)) {
        var hdoc = new DOMParser().parseFromString(txt, 'text/html');
        var shH = { name: 'Sheet1', cells: {}, colWidths: {}, rowHeights: {}, merges: [], maxR: 0, maxC: 0 };
        [].forEach.call(hdoc.querySelectorAll('tr'), function (tr, r) {
          [].forEach.call(tr.querySelectorAll('th,td'), function (td, c) {
            var v = (td.textContent || '').trim();
            if (v !== '') {
              shH.cells[r + ',' + c] = { text: v, raw: v, formula: '', s: 0, isNum: /^-?\d+(\.\d+)?$/.test(v.replace(/,/g, '')) };
              if (r > shH.maxR) shH.maxR = r;
              if (c > shH.maxC) shH.maxC = c;
            }
          });
        });
        return { sheets: [shH], styles: emptyStyles() };
      }
      return parseCsv(txt, 'Sheet1');
    }

    var wb = streams['workbook'] || streams['book'];
    if (!wb || wb.length < 8) throw new Error('Invalid XLS workbook stream');
    var dv = new DataView(wb.buffer, wb.byteOffset, wb.byteLength);

    var sst = [], sheetDefs = [];
    var pos = 0;

    function readBiffStr(u8, d, off, cch) {
      if (off >= u8.length) return { s: '', next: off };
      var flags = u8[off++];
      var isUtf16 = !!(flags & 1), hasExt = !!(flags & 4), hasRich = !!(flags & 8);
      var richRuns = 0, extSize = 0;
      if (hasRich && off + 2 <= u8.length) { richRuns = d.getUint16(off, true); off += 2; }
      if (hasExt && off + 4 <= u8.length) { extSize = d.getUint32(off, true); off += 4; }
      var s = '';
      if (isUtf16) {
        for (var i = 0; i < cch && off + 2 <= u8.length; i++, off += 2) s += String.fromCharCode(d.getUint16(off, true));
      } else {
        for (var j = 0; j < cch && off < u8.length; j++, off++) s += String.fromCharCode(u8[off]);
      }
      off += richRuns * 4 + extSize;
      return { s: s, next: off };
    }

    /* Pass 1: Read globals (BOUNDSHEET + SST) */
    while (pos + 4 <= wb.length) {
      var rec = dv.getUint16(pos, true), len = dv.getUint16(pos + 2, true);
      var dataStart = pos + 4;
      if (dataStart + len > wb.length) break;
      if (rec === 0x0085 && len >= 8) { /* BOUNDSHEET */
        var bofOff = dv.getUint32(dataStart, true);
        var cch = wb[dataStart + 6];
        var nm = readBiffStr(wb, dv, dataStart + 7, cch).s || ('Sheet' + (sheetDefs.length + 1));
        sheetDefs.push({ name: nm, off: bofOff });
      } else if (rec === 0x00FC && len >= 8) { /* SST */
        /* Merge consecutive CONTINUE (0x003C) records */
        var parts = [wb.subarray(dataStart, dataStart + len)];
        var p2 = dataStart + len;
        while (p2 + 4 <= wb.length && dv.getUint16(p2, true) === 0x003C) {
          var cl = dv.getUint16(p2 + 2, true);
          parts.push(wb.subarray(p2 + 4, p2 + 4 + cl));
          p2 += 4 + cl;
        }
        var tot = parts.reduce(function (a, b) { return a + b.length; }, 0);
        var bufSst = new Uint8Array(tot), q = 0;
        parts.forEach(function (pt) { bufSst.set(pt, q); q += pt.length; });
        var sDv = new DataView(bufSst.buffer);
        var uniq = sDv.getUint32(4, true);
        var so = 8;
        for (var si = 0; si < uniq && so + 3 <= bufSst.length; si++) {
          var nCh = sDv.getUint16(so, true); so += 2;
          var rObj = readBiffStr(bufSst, sDv, so, nCh);
          sst.push(rObj.s);
          so = rObj.next;
        }
        pos = p2;
        continue;
      } else if (rec === 0x000A) { /* EOF of workbook globals */
        break;
      }
      pos = dataStart + len;
    }

    if (!sheetDefs.length) sheetDefs.push({ name: 'Sheet1', off: pos });

    /* Pass 2: Read each worksheet's records */
    var sheets = sheetDefs.map(function (sd) {
      var sh = { name: sd.name, cells: {}, colWidths: {}, rowHeights: {}, merges: [], maxR: 0, maxC: 0 };
      var sp = sd.off;
      var put = function (r, c, txt, isNum) {
        sh.cells[r + ',' + c] = { text: String(txt), raw: String(txt), formula: '', s: 0, isNum: !!isNum };
        if (r > sh.maxR) sh.maxR = r;
        if (c > sh.maxC) sh.maxC = c;
      };
      while (sp + 4 <= wb.length) {
        var rId = dv.getUint16(sp, true), rLen = dv.getUint16(sp + 2, true);
        var d0 = sp + 4;
        if (d0 + rLen > wb.length) break;
        if (rId === 0x000A) break; /* EOF */
        if (rId === 0x00FD && rLen >= 10) { /* LABELSST */
          var r1 = dv.getUint16(d0, true), c1 = dv.getUint16(d0 + 2, true), ix = dv.getUint32(d0 + 6, true);
          if (sst[ix] !== undefined) put(r1, c1, sst[ix], false);
        } else if (rId === 0x0204 && rLen >= 9) { /* LABEL */
          var r2 = dv.getUint16(d0, true), c2 = dv.getUint16(d0 + 2, true), lc = dv.getUint16(d0 + 6, true);
          put(r2, c2, readBiffStr(wb, dv, d0 + 8, lc).s, false);
        } else if (rId === 0x0203 && rLen >= 14) { /* NUMBER */
          var r3 = dv.getUint16(d0, true), c3 = dv.getUint16(d0 + 2, true), nv = dv.getFloat64(d0 + 6, true);
          put(r3, c3, Number(nv.toPrecision(12)), true);
        } else if (rId === 0x027E && rLen >= 10) { /* RK */
          var r4 = dv.getUint16(d0, true), c4 = dv.getUint16(d0 + 2, true), rv = decodeRk(dv.getInt32(d0 + 6, true));
          put(r4, c4, Number(rv.toPrecision(12)), true);
        } else if (rId === 0x00BD && rLen >= 12) { /* MULRK */
          var r5 = dv.getUint16(d0, true), cFirst = dv.getUint16(d0 + 2, true), cLast = dv.getUint16(d0 + rLen - 2, true);
          for (var mc = cFirst, mo = d0 + 4; mc <= cLast && mo + 6 <= d0 + rLen - 2; mc++, mo += 6) {
            put(r5, mc, Number(decodeRk(dv.getInt32(mo + 2, true)).toPrecision(12)), true);
          }
        } else if (rId === 0x0006 && rLen >= 14) { /* FORMULA (cached numeric result) */
          var r6 = dv.getUint16(d0, true), c6 = dv.getUint16(d0 + 2, true);
          if (wb[d0 + 12] !== 0xFF || wb[d0 + 13] !== 0xFF) {
            var fv = dv.getFloat64(d0 + 6, true);
            if (isFinite(fv)) put(r6, c6, Number(fv.toPrecision(12)), true);
          }
        } else if (rId === 0x00E5 && rLen >= 2) { /* MERGEDCELLS */
          var cnt = dv.getUint16(d0, true);
          for (var mi = 0; mi < cnt && d0 + 2 + (mi + 1) * 8 <= d0 + rLen; mi++) {
            var bo = d0 + 2 + mi * 8;
            sh.merges.push({ r0: dv.getUint16(bo, true), r1: dv.getUint16(bo + 2, true), c0: dv.getUint16(bo + 4, true), c1: dv.getUint16(bo + 6, true) });
          }
        }
        sp = d0 + rLen;
      }
      return sh;
    });

    return { sheets: sheets, styles: emptyStyles() };
  }

  /* ============================================================================
     5. ODT (OpenDocument Text) -> Styled HTML for Word Viewer
     ============================================================================ */
  async function parseOdt(buf) {
    if (!window.JSZip) throw new Error('JSZip not loaded');
    var zip = await window.JSZip.loadAsync(buf);
    var cf = zip.file('content.xml');
    if (!cf) throw new Error('Invalid ODT file: missing content.xml');
    var doc = new DOMParser().parseFromString(await cf.async('string'), 'application/xml');

    /* Map automatic styles (bold, italic, underline, align, color) */
    var styleMap = {};
    var stNodes = doc.getElementsByTagNameNS('*', 'style');
    for (var si = 0; si < stNodes.length; si++) {
      var sn = stNodes[si];
      var sName = sn.getAttribute('style:name') || sn.getAttribute('name');
      if (!sName) continue;
      var css = [];
      var tp = sn.getElementsByTagNameNS('*', 'text-properties')[0];
      if (tp) {
        var fw = tp.getAttribute('fo:font-weight') || tp.getAttribute('font-weight');
        var fs = tp.getAttribute('fo:font-style') || tp.getAttribute('font-style');
        var ul = tp.getAttribute('style:text-underline-style') || tp.getAttribute('text-underline-style');
        var col = tp.getAttribute('fo:color') || tp.getAttribute('color');
        var fsz = tp.getAttribute('fo:font-size') || tp.getAttribute('font-size');
        if (fw === 'bold') css.push('font-weight:700');
        if (fs === 'italic') css.push('font-style:italic');
        if (ul && ul !== 'none') css.push('text-decoration:underline');
        if (col) css.push('color:' + col);
        if (fsz) css.push('font-size:' + fsz);
      }
      var pp = sn.getElementsByTagNameNS('*', 'paragraph-properties')[0];
      if (pp) {
        var ta = pp.getAttribute('fo:text-align') || pp.getAttribute('text-align');
        if (ta) css.push('text-align:' + (ta === 'end' ? 'right' : ta === 'start' ? 'left' : ta));
      }
      if (css.length) styleMap[sName] = css.join(';');
    }

    /* Extract embedded Pictures/* to data URLs */
    var picUrls = {};
    var pKeys = Object.keys(zip.files);
    for (var pk = 0; pk < pKeys.length; pk++) {
      var pn = pKeys[pk];
      if (/^Pictures\//i.test(pn) && !zip.files[pn].dir) {
        var b64 = await zip.file(pn).async('base64');
        var mime = /\.png$/i.test(pn) ? 'image/png' : /\.jpe?g$/i.test(pn) ? 'image/jpeg' : /\.gif$/i.test(pn) ? 'image/gif' : 'image/png';
        picUrls[pn] = 'data:' + mime + ';base64,' + b64;
      }
    }

    function walkInline(node) {
      var out = '';
      for (var i = 0; i < node.childNodes.length; i++) {
        var ch = node.childNodes[i];
        if (ch.nodeType === 3) { out += escHtml(ch.nodeValue); continue; }
        if (ch.nodeType !== 1) continue;
        var ln = ch.localName;
        if (ln === 'span') {
          var st = styleMap[ch.getAttribute('text:style-name') || ch.getAttribute('style-name') || ''];
          out += st ? '<span style="' + st + '">' + walkInline(ch) + '</span>' : walkInline(ch);
        } else if (ln === 's') {
          var cnt = +(ch.getAttribute('text:c') || ch.getAttribute('c') || 1);
          out += '&nbsp;'.repeat(Math.min(20, cnt));
        } else if (ln === 'tab') {
          out += '&emsp;';
        } else if (ln === 'line-break') {
          out += '<br>';
        } else if (ln === 'a') {
          var href = ch.getAttribute('xlink:href') || ch.getAttribute('href') || '#';
          out += '<a href="' + escHtml(href) + '" target="_blank" rel="noopener">' + walkInline(ch) + '</a>';
        } else if (ln === 'frame') {
          var img = ch.getElementsByTagNameNS('*', 'image')[0];
          var ihref = img && (img.getAttribute('xlink:href') || img.getAttribute('href'));
          if (ihref && picUrls[ihref]) out += '<img src="' + picUrls[ihref] + '" style="max-width:100%;height:auto">';
          else out += walkInline(ch);
        } else {
          out += walkInline(ch);
        }
      }
      return out;
    }

    function walkBlock(container) {
      var html = '';
      for (var i = 0; i < container.children.length; i++) {
        var el = container.children[i], ln = el.localName;
        var st = styleMap[el.getAttribute('text:style-name') || el.getAttribute('style-name') || ''];
        var sAttr = st ? ' style="' + st + '"' : '';
        if (ln === 'h') {
          var lv = Math.max(1, Math.min(6, +(el.getAttribute('text:outline-level') || el.getAttribute('outline-level') || 1)));
          html += '<h' + lv + sAttr + '>' + (walkInline(el) || '<br>') + '</h' + lv + '>';
        } else if (ln === 'p') {
          html += '<p' + sAttr + '>' + (walkInline(el) || '<br>') + '</p>';
        } else if (ln === 'list') {
          html += '<ul>';
          for (var li = 0; li < el.children.length; li++) {
            if (el.children[li].localName === 'list-item') html += '<li>' + walkBlock(el.children[li]) + '</li>';
          }
          html += '</ul>';
        } else if (ln === 'table') {
          html += '<table style="border-collapse:collapse;width:100%;margin:8px 0">';
          var trs = el.getElementsByTagNameNS('*', 'table-row');
          for (var ri = 0; ri < trs.length; ri++) {
            html += '<tr>';
            for (var ci = 0; ci < trs[ri].children.length; ci++) {
              var tc = trs[ri].children[ci];
              if (tc.localName !== 'table-cell') continue;
              html += '<td style="border:1px solid #cbd5e1;padding:6px 8px">' + walkBlock(tc) + '</td>';
            }
            html += '</tr>';
          }
          html += '</table>';
        } else if (ln === 'section') {
          html += walkBlock(el);
        }
      }
      return html;
    }

    var body = doc.getElementsByTagNameNS('*', 'text')[0] || doc.documentElement;
    var res = walkBlock(body);
    return res || '<p><br></p>';
  }

  /* ============================================================================
     6. RTF (Rich Text Format) -> Styled HTML for Word Viewer
     ============================================================================ */
  function parseRtf(rtf) {
    var s = String(rtf || '');
    var stack = [];
    var st = { b: false, i: false, u: false, strike: false, skip: false, align: '', fs: 0, uc: 1 };
    var out = [], curP = [], curAlign = '';

    var flushPara = function () {
      var body = curP.join('');
      var sa = curAlign ? ' style="text-align:' + curAlign + '"' : '';
      out.push('<p' + sa + '>' + (body || '<br>') + '</p>');
      curP = [];
    };

    var emitText = function (txt) {
      if (st.skip || !txt) return;
      var h = escHtml(txt);
      var css = [];
      if (st.b) css.push('font-weight:700');
      if (st.i) css.push('font-style:italic');
      if (st.u || st.strike) css.push('text-decoration:' + [st.u ? 'underline' : '', st.strike ? 'line-through' : ''].filter(Boolean).join(' '));
      if (st.fs && st.fs !== 24) css.push('font-size:' + (st.fs / 2) + 'pt');
      curP.push(css.length ? '<span style="' + css.join(';') + '">' + h + '</span>' : h);
    };

    var SKIP_DEST = /^(fonttbl|colortbl|stylesheet|info|pict|object|header|footer|headerl|headerr|headerf|footerl|footerr|footerf|listtable|listoverridetable|rsidtbl|generator|themedata|colorschememapping|datastore|latentstyles|xmlnstbl)$/i;

    for (var i = 0; i < s.length; i++) {
      var ch = s[i];
      if (ch === '{') {
        stack.push(Object.assign({}, st));
        if (s[i + 1] === '\\' && s[i + 2] === '*') { st.skip = true; i += 2; }
      } else if (ch === '}') {
        if (stack.length) st = stack.pop();
      } else if (ch === '\\') {
        var nx = s[i + 1];
        if (!nx) break;
        if (nx === '\\' || nx === '{' || nx === '}') { emitText(nx); i++; }
        else if (nx === '~') { emitText('\u00A0'); i++; }
        else if (nx === '\n' || nx === '\r') { if (!st.skip) flushPara(); i++; }
        else if (nx === "'") {
          var hx = s.slice(i + 2, i + 4);
          var code = parseInt(hx, 16);
          if (!isNaN(code)) emitText(String.fromCharCode(code));
          i += 3;
        } else if (/[a-zA-Z]/.test(nx)) {
          var m = /^\\([a-zA-Z]+)(-?\d+)? ?/.exec(s.slice(i));
          if (!m) continue;
          var word = m[1], param = m[2] !== undefined ? parseInt(m[2], 10) : null;
          i += m[0].length - 1;
          if (SKIP_DEST.test(word)) { st.skip = true; continue; }
          if (st.skip) continue;
          if (word === 'par') { flushPara(); curAlign = st.align; }
          else if (word === 'line') curP.push('<br>');
          else if (word === 'tab') curP.push('&emsp;');
          else if (word === 'pard') { st.b = st.i = st.u = st.strike = false; st.align = ''; curAlign = ''; }
          else if (word === 'b') st.b = param !== 0;
          else if (word === 'i') st.i = param !== 0;
          else if (word === 'ul') st.u = param !== 0;
          else if (word === 'ulnone') st.u = false;
          else if (word === 'strike') st.strike = param !== 0;
          else if (word === 'fs' && param > 0) st.fs = param;
          else if (word === 'ql') { st.align = 'left'; curAlign = 'left'; }
          else if (word === 'qc') { st.align = 'center'; curAlign = 'center'; }
          else if (word === 'qr') { st.align = 'right'; curAlign = 'right'; }
          else if (word === 'qj') { st.align = 'justify'; curAlign = 'justify'; }
          else if (word === 'uc' && param !== null) st.uc = Math.max(0, param);
          else if (word === 'u' && param !== null) {
            var uCode = param < 0 ? param + 65536 : param;
            emitText(String.fromCharCode(uCode));
            i += st.uc;
          } else if (word === 'cell') curP.push(' &emsp;|&emsp; ');
          else if (word === 'row') flushPara();
        } else {
          i++;
        }
      } else if (ch !== '\r' && ch !== '\n') {
        emitText(ch);
      }
    }
    if (curP.length) flushPara();
    return out.length ? out.join('') : '<p><br></p>';
  }

  /* ============================================================================
     7. Multi-slide PPTX Builder (used by ODP & PPT converters)
     ============================================================================ */
  async function buildPptxFromSlides(slidesArr) {
    if (!window.JSZip) throw new Error('JSZip not loaded');
    var zip = new window.JSZip();
    var X = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
    var R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
    var A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
    var P = 'http://schemas.openxmlformats.org/presentationml/2006/main';
    if (!slidesArr.length) slidesArr = [{ items: [{ kind: 'text', x: 838200, y: 2000000, w: 10515600, h: 1200000, text: 'Empty Presentation', sz: 4000, b: 1 }] }];

    var ctSlides = '', presSldIds = '', presRels = '';
    var mediaIdx = 1, hasPng = false, hasJpg = false;

    slidesArr.forEach(function (sl, idx) {
      var n = idx + 1;
      ctSlides += '<Override PartName="/ppt/slides/slide' + n + '.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>';
      presSldIds += '<p:sldId id="' + (255 + n) + '" r:id="rId' + (n + 1) + '"/>';
      presRels += '<Relationship Id="rId' + (n + 1) + '" Type="' + R + '/slide" Target="slides/slide' + n + '.xml"/>';

      var spXml = '', sRels = '<Relationship Id="rId1" Type="' + R + '/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>', rIdNext = 2, shId = 2;
      (sl.items || []).forEach(function (it) {
        var x = Math.max(0, Math.round(it.x || 600000));
        var y = Math.max(0, Math.round(it.y || 600000));
        var w = Math.max(100000, Math.round(it.w || 10000000));
        var h = Math.max(100000, Math.round(it.h || 1000000));
        if (it.kind === 'img' && it.bytes) {
          var ext = it.ext || 'png';
          if (ext === 'jpg') hasJpg = true; else hasPng = true;
          var mp = 'media/mediaODP' + (mediaIdx++) + '.' + ext;
          zip.file('ppt/' + mp, it.bytes);
          var rid = 'rId' + (rIdNext++);
          sRels += '<Relationship Id="' + rid + '" Type="' + R + '/image" Target="../' + mp + '"/>';
          spXml += '<p:pic><p:nvPicPr><p:cNvPr id="' + (shId++) + '" name="Picture ' + shId + '"/><p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="' + rid + '"/><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr><a:xfrm><a:off x="' + x + '" y="' + y + '"/><a:ext cx="' + w + '" cy="' + h + '"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>';
        } else {
          var lines = String(it.text || '').split(/\r?\n/);
          var pXml = lines.map(function (ln) {
            return '<a:p><a:pPr algn="' + (it.algn || 'l') + '"/><a:r><a:rPr lang="en-US" sz="' + (it.sz || 2200) + '"' + (it.b ? ' b="1"' : '') + '/><a:t>' + escXml(ln) + '</a:t></a:r></a:p>';
          }).join('');
          spXml += '<p:sp><p:nvSpPr><p:cNvPr id="' + (shId++) + '" name="TextBox ' + shId + '"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="' + x + '" y="' + y + '"/><a:ext cx="' + w + '" cy="' + h + '"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr><p:txBody><a:bodyPr wrap="square" anchor="t"/><a:lstStyle/>' + pXml + '</p:txBody></p:sp>';
        }
      });

      zip.file('ppt/slides/slide' + n + '.xml', X + '<p:sld xmlns:a="' + A + '" xmlns:p="' + P + '" xmlns:r="' + R + '"><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>' + spXml + '</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>');
      zip.file('ppt/slides/_rels/slide' + n + '.xml.rels', X + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' + sRels + '</Relationships>');
    });

    var mediaDefaults = (hasPng ? '<Default Extension="png" ContentType="image/png"/>' : '') + (hasJpg ? '<Default Extension="jpg" ContentType="image/jpeg"/>' : '');
    zip.file('[Content_Types].xml', X + '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' + mediaDefaults + '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/><Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/><Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/><Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>' + ctSlides + '</Types>');
    zip.file('_rels/.rels', X + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="' + R + '/officeDocument" Target="ppt/presentation.xml"/></Relationships>');
    zip.file('ppt/presentation.xml', X + '<p:presentation xmlns:a="' + A + '" xmlns:p="' + P + '" xmlns:r="' + R + '"><p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst><p:sldIdLst>' + presSldIds + '</p:sldIdLst><p:sldSz cx="12192000" cy="6858000"/><p:notesSz cx="6858000" cy="9144000"/></p:presentation>');
    zip.file('ppt/_rels/presentation.xml.rels', X + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="' + R + '/slideMaster" Target="slideMasters/slideMaster1.xml"/>' + presRels + '</Relationships>');
    zip.file('ppt/slideMasters/slideMaster1.xml', X + '<p:sldMaster xmlns:a="' + A + '" xmlns:p="' + P + '" xmlns:r="' + R + '"><p:cSld><p:bg><p:bgPr><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill><a:effectLst/></p:bgPr></p:bg><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/></p:spTree></p:cSld><p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/><p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst></p:sldMaster>');
    zip.file('ppt/slideMasters/_rels/slideMaster1.xml.rels', X + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="' + R + '/slideLayout" Target="../slideLayouts/slideLayout1.xml"/><Relationship Id="rId2" Type="' + R + '/theme" Target="../theme/theme1.xml"/></Relationships>');
    zip.file('ppt/slideLayouts/slideLayout1.xml', X + '<p:sldLayout xmlns:a="' + A + '" xmlns:p="' + P + '" xmlns:r="' + R + '" type="blank"><p:cSld name="Blank"><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/></p:spTree></p:cSld></p:sldLayout>');
    zip.file('ppt/slideLayouts/_rels/slideLayout1.xml.rels', X + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="' + R + '/slideMaster" Target="../slideMasters/slideMaster1.xml"/></Relationships>');
    zip.file('ppt/theme/theme1.xml', X + '<a:theme xmlns:a="' + A + '" name="Office"><a:themeElements><a:clrScheme name="Office"><a:dk1><a:srgbClr val="111827"/></a:dk1><a:lt1><a:srgbClr val="FFFFFF"/></a:lt1><a:dk2><a:srgbClr val="1F2937"/></a:dk2><a:lt2><a:srgbClr val="F3F4F6"/></a:lt2><a:accent1><a:srgbClr val="0B72D1"/></a:accent1><a:accent2><a:srgbClr val="E97132"/></a:accent2><a:accent3><a:srgbClr val="196B24"/></a:accent3><a:accent4><a:srgbClr val="0F9ED5"/></a:accent4><a:accent5><a:srgbClr val="A02B93"/></a:accent5><a:accent6><a:srgbClr val="4EA72E"/></a:accent6><a:hlink><a:srgbClr val="0563C1"/></a:hlink><a:folHlink><a:srgbClr val="954F72"/></a:folHlink></a:clrScheme><a:fontScheme name="Office"><a:majorFont><a:latin typeface="Calibri"/></a:majorFont><a:minorFont><a:latin typeface="Calibri"/></a:minorFont></a:fontScheme><a:fmtScheme name="Office"><a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst><a:lnStyleLst><a:ln w="12700"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst><a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst><a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:bgFillStyleLst></a:fmtScheme></a:themeElements></a:theme>');

    return await zip.generateAsync({ type: 'uint8array' });
  }

  function unitToEmu(val, def) {
    if (!val) return def;
    var m = /^(-?[\d.]+)\s*(cm|mm|in|pt|px)?$/i.exec(String(val).trim());
    if (!m) return def;
    var n = parseFloat(m[1]), u = (m[2] || 'cm').toLowerCase();
    if (u === 'in') return Math.round(n * 914400);
    if (u === 'cm') return Math.round(n * 360000);
    if (u === 'mm') return Math.round(n * 36000);
    if (u === 'pt') return Math.round(n * 12700);
    return Math.round(n * 9525);
  }

  /* ============================================================================
     8. ODP (OpenDocument Presentation) -> PPTX Uint8Array
     ============================================================================ */
  async function parseOdpToPptx(buf) {
    if (!window.JSZip) throw new Error('JSZip not loaded');
    var zip = await window.JSZip.loadAsync(buf);
    var cf = zip.file('content.xml');
    if (!cf) throw new Error('Invalid ODP file: missing content.xml');
    var doc = new DOMParser().parseFromString(await cf.async('string'), 'application/xml');
    var pages = doc.getElementsByTagNameNS('*', 'page');
    var slides = [];

    for (var pi = 0; pi < pages.length; pi++) {
      var pg = pages[pi];
      var frames = pg.getElementsByTagNameNS('*', 'frame');
      var items = [];
      for (var fi = 0; fi < frames.length; fi++) {
        var fr = frames[fi];
        var x = unitToEmu(fr.getAttribute('svg:x') || fr.getAttribute('x'), 700000);
        var y = unitToEmu(fr.getAttribute('svg:y') || fr.getAttribute('y'), 600000 + fi * 1200000);
        var w = unitToEmu(fr.getAttribute('svg:width') || fr.getAttribute('width'), 10400000);
        var h = unitToEmu(fr.getAttribute('svg:height') || fr.getAttribute('height'), 1400000);
        var imgEl = fr.getElementsByTagNameNS('*', 'image')[0];
        var href = imgEl && (imgEl.getAttribute('xlink:href') || imgEl.getAttribute('href'));
        if (href && zip.file(href)) {
          var bytes = await zip.file(href).async('uint8array');
          var ext = /\.jpe?g$/i.test(href) ? 'jpg' : 'png';
          items.push({ kind: 'img', x: x, y: y, w: w, h: h, bytes: bytes, ext: ext });
        } else {
          var ps = fr.getElementsByTagNameNS('*', 'p');
          var lines = [];
          for (var j = 0; j < ps.length; j++) {
            var t = (ps[j].textContent || '').trim();
            if (t) lines.push(t);
          }
          if (lines.length) {
            var pClass = fr.getAttribute('presentation:class') || fr.getAttribute('class') || '';
            var isTitle = /title/i.test(pClass) || fi === 0;
            items.push({ kind: 'text', x: x, y: y, w: w, h: h, text: lines.join('\n'), sz: isTitle ? 3600 : 2200, b: isTitle ? 1 : 0 });
          }
        }
      }
      slides.push({ items: items });
    }
    return await buildPptxFromSlides(slides);
  }

  /* ============================================================================
     9. PPT (Legacy OLE2 PowerPoint 97-2003) -> PPTX Uint8Array
     ============================================================================ */
  async function parsePptToPptx(ab) {
    var streams = readOle2(ab);
    if (!streams || !streams['powerpoint document']) {
      throw new Error('Could not read PowerPoint 97-2003 stream');
    }
    var buf = streams['powerpoint document'];
    var dv = new DataView(buf.buffer, buf.byteOffset, buf.byteLength);
    var slides = [], curSlide = null;

    function walkPpt(start, end, depth) {
      var p = start;
      while (p + 8 <= end && depth < 16) {
        var verInst = dv.getUint16(p, true);
        var recVer = verInst & 0x0F;
        var recType = dv.getUint16(p + 2, true);
        var recLen = dv.getUint32(p + 4, true);
        var d0 = p + 8, d1 = Math.min(end, d0 + recLen);
        if (recType === 0x03EE) { /* RT_Slide container */
          curSlide = { texts: [] };
          slides.push(curSlide);
          walkPpt(d0, d1, depth + 1);
        } else if (recVer === 0x0F) { /* Container record */
          walkPpt(d0, d1, depth + 1);
        } else if (recType === 0x0FA0 && curSlide) { /* TextCharsAtom (UTF-16LE) */
          var s1 = '';
          for (var i = d0; i + 1 < d1; i += 2) s1 += String.fromCharCode(dv.getUint16(i, true));
          s1 = s1.replace(/\r/g, '\n').trim();
          if (s1) curSlide.texts.push(s1);
        } else if (recType === 0x0FA8 && curSlide) { /* TextBytesAtom (Latin-1) */
          var s2 = '';
          for (var j = d0; j < d1; j++) s2 += String.fromCharCode(buf[j]);
          s2 = s2.replace(/\r/g, '\n').trim();
          if (s2) curSlide.texts.push(s2);
        }
        p = d1;
      }
    }
    walkPpt(0, buf.length, 0);

    var outSlides = slides.filter(function (s) { return s.texts.length > 0; }).map(function (s) {
      var items = [];
      s.texts.forEach(function (txt, idx) {
        var isTitle = idx === 0;
        items.push({
          kind: 'text',
          x: 762000,
          y: isTitle ? 520000 : 1700000 + (idx - 1) * 1400000,
          w: 10668000,
          h: isTitle ? 1050000 : 1300000,
          text: txt,
          sz: isTitle ? 3600 : 2200,
          b: isTitle ? 1 : 0
        });
      });
      return { items: items };
    });

    return await buildPptxFromSlides(outSlides);
  }

  window.officeFormats = {
    parseCsv: parseCsv,
    parseOds: parseOds,
    parseXls: parseXls,
    parseOdt: parseOdt,
    parseRtf: parseRtf,
    parseOdpToPptx: parseOdpToPptx,
    parsePptToPptx: parsePptToPptx
  };
})();
