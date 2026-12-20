/*
 * Ekspor rekap penjualan per outlet ke Excel (.xlsx) dan PDF.
 * Dimuat hanya saat tombol Unduh ditekan. Excel dibuat sendiri (tanpa library); PDF memakai jsPDF + autoTable
 * dari folder vendor/ (MIT License).
 *
 * model = { monthLabel, owner, printedAt, outlets: [ { name, transactions, qty, sub, disc, tax, total,
 *           rows: [ { date: 'yyyy-MM-dd', dateLabel, product, qty, price, disc, tax, sub, discAmt, taxAmt, total, note } ] } ],
 *           grand: { transactions, qty, sub, disc, tax, total } }
 */
(function (global) {
  'use strict';

  var XLSX_MIME = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
  function num(n) { return Number(n || 0); }
  function fmt(n) { return num(n).toLocaleString('id-ID'); }
  function pctText(n) { return n ? String(n).replace('.', ',') : '0'; }

  /* ------------------------------------------------------------------ ZIP tanpa kompresi */
  var crcTable = (function () {
    var t = [], c, n, k;
    for (n = 0; n < 256; n++) {
      c = n;
      for (k = 0; k < 8; k++) c = c & 1 ? 0xEDB88320 ^ (c >>> 1) : c >>> 1;
      t[n] = c >>> 0;
    }
    return t;
  })();
  function crc32(bytes) {
    var c = 0xFFFFFFFF;
    for (var i = 0; i < bytes.length; i++) c = crcTable[(c ^ bytes[i]) & 0xFF] ^ (c >>> 8);
    return (c ^ 0xFFFFFFFF) >>> 0;
  }
  function zip(files, mime) {
    var enc = new TextEncoder();
    var parts = [], central = [], offset = 0;
    var d = new Date();
    var dosTime = (d.getHours() << 11) | (d.getMinutes() << 5) | (d.getSeconds() >> 1);
    var dosDate = ((d.getFullYear() - 1980) << 9) | ((d.getMonth() + 1) << 5) | d.getDate();
    files.forEach(function (f) {
      var name = enc.encode(f.name), data = enc.encode(f.data), crc = crc32(data);
      var lh = new DataView(new ArrayBuffer(30));
      lh.setUint32(0, 0x04034b50, true); lh.setUint16(4, 20, true); lh.setUint16(6, 0x0800, true); lh.setUint16(8, 0, true);
      lh.setUint16(10, dosTime, true); lh.setUint16(12, dosDate, true); lh.setUint32(14, crc, true);
      lh.setUint32(18, data.length, true); lh.setUint32(22, data.length, true);
      lh.setUint16(26, name.length, true); lh.setUint16(28, 0, true);
      parts.push(new Uint8Array(lh.buffer), name, data);
      var ch = new DataView(new ArrayBuffer(46));
      ch.setUint32(0, 0x02014b50, true); ch.setUint16(4, 20, true); ch.setUint16(6, 20, true);
      ch.setUint16(8, 0x0800, true); ch.setUint16(10, 0, true);
      ch.setUint16(12, dosTime, true); ch.setUint16(14, dosDate, true); ch.setUint32(16, crc, true);
      ch.setUint32(20, data.length, true); ch.setUint32(24, data.length, true); ch.setUint16(28, name.length, true);
      ch.setUint32(42, offset, true);
      central.push(new Uint8Array(ch.buffer), name);
      offset += 30 + name.length + data.length;
    });
    var csize = 0;
    central.forEach(function (p) { csize += p.length; });
    var end = new DataView(new ArrayBuffer(22));
    end.setUint32(0, 0x06054b50, true); end.setUint16(8, files.length, true); end.setUint16(10, files.length, true);
    end.setUint32(12, csize, true); end.setUint32(16, offset, true);
    return new Blob(parts.concat(central, [new Uint8Array(end.buffer)]), { type: mime });
  }

  /* ------------------------------------------------------------------ XLSX */
  function colName(i) {
    var s = '';
    i++;
    while (i > 0) { var m = (i - 1) % 26; s = String.fromCharCode(65 + m) + s; i = Math.floor((i - 1) / 26); }
    return s;
  }
  function xe(s) {
    return String(s == null ? '' : s).replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, '')
      .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
  }
  // gaya sel (indeks di cellXfs pada styles.xml)
  var S = { title: 1, muted: 2, head: 3, text: 4, int: 5, date: 6, gen: 7, totLabel: 8, totInt: 9, totBlank: 10, hOrange: 11, hGreen: 12, hCyan: 13, hGray: 14 };

  function cs(ref, text, s) { return '<c r="' + ref + '" s="' + s + '" t="inlineStr"><is><t xml:space="preserve">' + xe(text) + '</t></is></c>'; }
  function cn(ref, n, s) { return '<c r="' + ref + '" s="' + s + '"><v>' + num(n) + '</v></c>'; }
  function cf(ref, formula, v, s) { return '<c r="' + ref + '" s="' + s + '"><f>' + xe(formula) + '</f><v>' + num(v) + '</v></c>'; }
  function cb(ref, s) { return '<c r="' + ref + '" s="' + s + '"/>'; }
  function serial(iso) {
    var p = iso.split('-');
    return Math.round(Date.UTC(Number(p[0]), Number(p[1]) - 1, Number(p[2])) / 86400000) + 25569;
  }

  function sheetXml(rows, widths, freezeAfterRow, merges) {
    var xml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
      '<sheetPr><pageSetUpPr fitToPage="1"/></sheetPr>' +
      '<sheetViews><sheetView workbookViewId="0">' +
      (freezeAfterRow ? '<pane ySplit="' + freezeAfterRow + '" topLeftCell="A' + (freezeAfterRow + 1) + '" activePane="bottomLeft" state="frozen"/>' : '') +
      '</sheetView></sheetViews><sheetFormatPr defaultRowHeight="15"/><cols>' +
      widths.map(function (w, i) { return '<col min="' + (i + 1) + '" max="' + (i + 1) + '" width="' + w + '" customWidth="1"/>'; }).join('') +
      '</cols><sheetData>' +
      rows.map(function (r, i) { return r ? '<row r="' + (i + 1) + '">' + r.join('') + '</row>' : ''; }).join('') +
      '</sheetData>' + (merges && merges.length ? '<mergeCells count="' + merges.length + '">' + merges.map(function (m) { return '<mergeCell ref="' + m + '"/>'; }).join('') + '</mergeCells>' : '') + '<pageMargins left="0.5" right="0.5" top="0.6" bottom="0.6" header="0.3" footer="0.3"/>' +
      '<pageSetup orientation="landscape" paperSize="9" fitToWidth="1" fitToHeight="0"/></worksheet>';
    return xml;
  }

  var STYLES = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
    '<numFmts count="1"><numFmt numFmtId="165" formatCode="dd\\ mmm\\ yyyy"/></numFmts>' +
    '<fonts count="5">' +
    '<font><sz val="11"/><name val="Calibri"/></font>' +
    '<font><b/><sz val="14"/><name val="Calibri"/></font>' +
    '<font><b/><sz val="11"/><name val="Calibri"/></font>' +
    '<font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font>' +
    '<font><i/><sz val="10"/><color rgb="FF667085"/><name val="Calibri"/></font></fonts>' +
    '<fills count="8"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>' +
    '<fill><patternFill patternType="solid"><fgColor rgb="FF1A73E8"/><bgColor indexed="64"/></patternFill></fill>' +
    '<fill><patternFill patternType="solid"><fgColor rgb="FFE8F0FE"/><bgColor indexed="64"/></patternFill></fill>' +
    '<fill><patternFill patternType="solid"><fgColor rgb="FFFFA64D"/><bgColor indexed="64"/></patternFill></fill>' +
    '<fill><patternFill patternType="solid"><fgColor rgb="FF8EDB6B"/><bgColor indexed="64"/></patternFill></fill>' +
    '<fill><patternFill patternType="solid"><fgColor rgb="FF7FE3F0"/><bgColor indexed="64"/></patternFill></fill>' +
    '<fill><patternFill patternType="solid"><fgColor rgb="FFC9CDD4"/><bgColor indexed="64"/></patternFill></fill></fills>' +
    '<borders count="2"><border><left/><right/><top/><bottom/><diagonal/></border>' +
    '<border><left style="thin"><color rgb="FFBFC7D5"/></left><right style="thin"><color rgb="FFBFC7D5"/></right>' +
    '<top style="thin"><color rgb="FFBFC7D5"/></top><bottom style="thin"><color rgb="FFBFC7D5"/></bottom><diagonal/></border></borders>' +
    '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
    '<cellXfs count="15">' +
    '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>' +
    '<xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/>' +
    '<xf numFmtId="0" fontId="4" fillId="0" borderId="0" xfId="0" applyFont="1"/>' +
    '<xf numFmtId="0" fontId="3" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>' +
    '<xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1" applyAlignment="1"><alignment vertical="top" wrapText="1"/></xf>' +
    '<xf numFmtId="3" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1"/>' +
    '<xf numFmtId="165" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left"/></xf>' +
    '<xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1"/>' +
    '<xf numFmtId="0" fontId="2" fillId="3" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1"/>' +
    '<xf numFmtId="3" fontId="2" fillId="3" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1"/>' +
    '<xf numFmtId="0" fontId="2" fillId="3" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1"/>' +
    '<xf numFmtId="0" fontId="2" fillId="4" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>' +
    '<xf numFmtId="0" fontId="2" fillId="5" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>' +
    '<xf numFmtId="0" fontId="2" fillId="6" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>' +
    '<xf numFmtId="0" fontId="2" fillId="7" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>' +
    '</cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>';

  function sheetName(raw, used) {
    var base = String(raw || 'Outlet').replace(/[\[\]:*?\/\\]/g, ' ').replace(/\s+/g, ' ').trim().replace(/^'+|'+$/g, '') || 'Outlet';
    base = base.slice(0, 31).trim();
    var name = base, i = 2;
    while (used[name.toLowerCase()]) {
      var suffix = ' (' + i++ + ')';
      name = base.slice(0, 31 - suffix.length) + suffix;
    }
    used[name.toLowerCase()] = true;
    return name;
  }

  var OUTLET_HEAD = ['Tanggal', 'Produk', 'Qty', 'Harga', 'Disc %', 'Pajak %', 'Subtotal', 'Diskon (Rp)', 'Pajak (Rp)', 'Total', 'Status invoice', 'Catatan'];

  function outletSheet(model, o) {
    var rows = [];
    rows[0] = [cs('A1', 'Rekap Penjualan - ' + o.name, S.title)];
    rows[1] = [cs('A2', 'Bulan: ' + model.monthLabel + (model.kindLabel ? '   |   Jenis: ' + model.kindLabel : '') + (model.productLabel ? '   |   Produk: ' + model.productLabel : '') + (model.owner ? '   |   Sales: ' + model.owner : ''), S.muted)];
    rows[2] = [cs('A3', 'Dibuat: ' + model.printedAt + '   |   Nominal dalam Rupiah', S.muted)];
    rows[4] = OUTLET_HEAD.map(function (h, i) { return cs(colName(i) + '5', h, S.head); });
    var r = 6;
    o.rows.forEach(function (x) {
      var n = String(r);
      rows[r - 1] = [
        cn('A' + n, serial(x.date), S.date), cs('B' + n, x.product, S.text), cn('C' + n, x.qty, S.int),
        cn('D' + n, x.price, S.int), cn('E' + n, x.disc, S.gen), cn('F' + n, x.tax, S.gen),
        cn('G' + n, x.sub, S.int), cn('H' + n, x.discAmt, S.int), cn('I' + n, x.taxAmt, S.int),
        cn('J' + n, x.total, S.int), cs('K' + n, x.invoice || '', S.text), cs('L' + n, x.note || '', S.text)
      ];
      r++;
    });
    var first = 6, last = r - 1, t = String(r);
    function sum(col, v) { return cf(col + t, 'SUM(' + col + first + ':' + col + last + ')', v, S.totInt); }
    rows[r - 1] = [
      cs('A' + t, 'Total', S.totLabel), cb('B' + t, S.totBlank), sum('C', o.qty), cb('D' + t, S.totBlank),
      cb('E' + t, S.totBlank), cb('F' + t, S.totBlank), sum('G', o.sub), sum('H', o.disc), sum('I', o.tax),
      sum('J', o.total), cb('K' + t, S.totBlank), cb('L' + t, S.totBlank)
    ];
    return sheetXml(rows, [13, 34, 8, 13, 9, 9, 15, 14, 14, 15, 15, 28], 5);
  }

  function summarySheet(model) {
    var rows = [];
    rows[0] = [cs('A1', 'Rekap Penjualan per Outlet', S.title)];
    rows[1] = [cs('A2', 'Bulan: ' + model.monthLabel + (model.kindLabel ? '   |   Jenis: ' + model.kindLabel : '') + (model.productLabel ? '   |   Produk: ' + model.productLabel : '') + (model.owner ? '   |   Sales: ' + model.owner : ''), S.muted)];
    rows[2] = [cs('A3', 'Dibuat: ' + model.printedAt + '   |   Nominal dalam Rupiah. Tiap outlet punya sheet sendiri.', S.muted)];
    var head = ['No', 'Outlet', 'Transaksi', 'Item', 'Subtotal', 'Diskon (Rp)', 'Pajak (Rp)', 'Total', 'Sudah invoice (Rp)', 'Belum invoice (Rp)'];
    rows[4] = head.map(function (h, i) { return cs(colName(i) + '5', h, S.head); });
    var r = 6;
    model.outlets.forEach(function (o, i) {
      var n = String(r);
      rows[r - 1] = [cn('A' + n, i + 1, S.int), cs('B' + n, o.name, S.text), cn('C' + n, o.transactions, S.int), cn('D' + n, o.qty, S.int),
        cn('E' + n, o.sub, S.int), cn('F' + n, o.disc, S.int), cn('G' + n, o.tax, S.int), cn('H' + n, o.total, S.int),
        cn('I' + n, o.invDone || 0, S.int), cn('J' + n, o.invPending || 0, S.int)];
      r++;
    });
    var first = 6, last = r - 1, t = String(r), g = model.grand;
    function sum(col, v) { return cf(col + t, 'SUM(' + col + first + ':' + col + last + ')', v, S.totInt); }
    rows[r - 1] = [cs('A' + t, 'Total', S.totLabel), cb('B' + t, S.totBlank), sum('C', g.transactions), sum('D', g.qty),
      sum('E', g.sub), sum('F', g.disc), sum('G', g.tax), sum('H', g.total), sum('I', g.invDone || 0), sum('J', g.invPending || 0)];
    return sheetXml(rows, [6, 36, 11, 9, 15, 14, 14, 16, 18, 18], 5);
  }

  function book(sheets) {
    var ct = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      '<Default Extension="xml" ContentType="application/xml"/>' +
      '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
      '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>' +
      sheets.map(function (s, i) {
        return '<Override PartName="/xl/worksheets/sheet' + (i + 1) + '.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>';
      }).join('') + '</Types>';
    var rels = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>';
    var wb = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" ' +
      'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><bookViews><workbookView/></bookViews><sheets>' +
      sheets.map(function (s, i) { return '<sheet name="' + xe(s.name) + '" sheetId="' + (i + 1) + '" r:id="rId' + (i + 1) + '"/>'; }).join('') +
      '</sheets></workbook>';
    var wbRels = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      sheets.map(function (s, i) {
        return '<Relationship Id="rId' + (i + 1) + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet' + (i + 1) + '.xml"/>';
      }).join('') +
      '<Relationship Id="rId' + (sheets.length + 1) + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>';

    var files = [
      { name: '[Content_Types].xml', data: ct },
      { name: '_rels/.rels', data: rels },
      { name: 'xl/workbook.xml', data: wb },
      { name: 'xl/_rels/workbook.xml.rels', data: wbRels },
      { name: 'xl/styles.xml', data: STYLES }
    ];
    sheets.forEach(function (s, i) { files.push({ name: 'xl/worksheets/sheet' + (i + 1) + '.xml', data: s.xml }); });
    return zip(files, XLSX_MIME);
  }

  function xlsx(model) {
    var used = {};
    var sheets = [{ name: sheetName('Ringkasan', used), xml: summarySheet(model) }];
    model.outlets.forEach(function (o) { sheets.push({ name: sheetName(o.name, used), xml: outletSheet(model, o) }); });
    return book(sheets);
  }

  /* ------------------------------------------------------------------ ESTIMASI (input manual) */
  function estMeta(m) {
    return 'Tampilan: ' + m.filterLabel + (m.owner ? '   |   Sales: ' + m.owner : '') + '   |   Dibuat: ' + m.printedAt;
  }
  var EST_NOTE = 'Estimasi order yang diinput sendiri dan dikejar ke outlet. Total = Qty x Harga.';
  function estSummarySheet(m) {
    var rows = [];
    rows[0] = [cs('A1', 'Rekap Estimasi Produk Baru per Outlet', S.title)];
    rows[1] = [cs('A2', estMeta(m), S.muted)];
    rows[2] = [cs('A3', EST_NOTE + ' Tiap outlet punya sheet sendiri.', S.muted)];
    rows[4] = ['No', 'Outlet', 'Estimasi', 'Qty', 'Qty tercapai', 'Total (Rp)', 'Tercapai (Rp)', 'Sisa (Rp)'].map(function (h, i) { return cs(colName(i) + '5', h, S.head); });
    var r = 6;
    m.outlets.forEach(function (o, i) {
      var n = String(r);
      rows[r - 1] = [cn('A' + n, i + 1, S.int), cs('B' + n, o.name, S.text), cn('C' + n, o.count, S.int), cn('D' + n, o.qty, S.int), cn('E' + n, o.doneQty, S.int), cn('F' + n, o.total, S.int), cn('G' + n, o.doneTotal, S.int),
        cf('H' + n, 'F' + n + '-G' + n, o.total - o.doneTotal, S.int)];
      r++;
    });
    var t = String(r), g = m.grand;
    function sum(col, v) { return cf(col + t, 'SUM(' + col + '6:' + col + (r - 1) + ')', v, S.totInt); }
    rows[r - 1] = [cs('A' + t, 'Total', S.totLabel), cb('B' + t, S.totBlank), sum('C', g.count), sum('D', g.qty), sum('E', g.doneQty), sum('F', g.total), sum('G', g.doneTotal), sum('H', g.total - g.doneTotal)];
    return sheetXml(rows, [6, 38, 11, 10, 13, 18, 18, 18], 5);
  }
  var EST_HEAD = ['Target order', 'Produk', 'Qty', 'Qty tercapai', 'Qty sisa', 'Harga', 'Total', 'Tercapai (Rp)', 'Sisa (Rp)', 'Status', 'Catatan'];
  function estOutletSheet(m, o) {
    var rows = [];
    rows[0] = [cs('A1', 'Estimasi - ' + o.name, S.title)];
    rows[1] = [cs('A2', estMeta(m), S.muted)];
    rows[2] = [cs('A3', EST_NOTE, S.muted)];
    rows[4] = EST_HEAD.map(function (h, i) { return cs(colName(i) + '5', h, S.head); });
    var r = 6;
    o.rows.forEach(function (x) {
      var n = String(r);
      rows[r - 1] = [cn('A' + n, serial(x.date), S.date), cs('B' + n, x.product, S.text), cn('C' + n, x.qty, S.int), cn('D' + n, x.done, S.int),
        cf('E' + n, 'C' + n + '-D' + n, x.qty - x.done, S.int), cn('F' + n, x.price, S.int),
        cf('G' + n, 'C' + n + '*F' + n, x.total, S.int), cf('H' + n, 'D' + n + '*F' + n, x.done * x.price, S.int),
        cf('I' + n, 'G' + n + '-H' + n, x.total - x.done * x.price, S.int), cs('J' + n, x.status, S.text), cs('K' + n, x.note || '', S.text)];
      r++;
    });
    var t = String(r);
    function sum(col, v) { return cf(col + t, 'SUM(' + col + '6:' + col + (r - 1) + ')', v, S.totInt); }
    rows[r - 1] = [cs('A' + t, 'Total', S.totLabel), cb('B' + t, S.totBlank), sum('C', o.qty), sum('D', o.doneQty), sum('E', o.qty - o.doneQty), cb('F' + t, S.totBlank), sum('G', o.total), sum('H', o.doneTotal), sum('I', o.total - o.doneTotal), cb('J' + t, S.totBlank), cb('K' + t, S.totBlank)];
    return sheetXml(rows, [14, 34, 8, 11, 9, 13, 15, 15, 15, 14, 28], 5);
  }
  function xlsxEst(m) {
    if (!m || m.v !== 3) throw new Error('Berkas aplikasi belum diperbarui. Tutup aplikasi lalu buka lagi, kemudian coba unduh.');
    var used = {};
    var sheets = [{ name: sheetName('Ringkasan', used), xml: estSummarySheet(m) }];
    m.outlets.forEach(function (o) { sheets.push({ name: sheetName(o.name, used), xml: estOutletSheet(m, o) }); });
    return book(sheets);
  }

  /* ------------------------------------------------------------------ ESTIMASI SALES (nilai saja) */
  function sMeta(m) {
    return 'Tampilan: ' + m.filterLabel + (m.owner ? '   |   Sales: ' + m.owner : '') + '   |   Dibuat: ' + m.printedAt;
  }
  var SEST_NOTE = 'Estimasi nilai sales (Rp) per outlet yang diinput sendiri dan dikejar.';
  function sSummarySheet(m) {
    var rows = [];
    rows[0] = [cs('A1', 'Rekap Estimasi Sales per Outlet', S.title)];
    rows[1] = [cs('A2', sMeta(m), S.muted)];
    rows[2] = [cs('A3', SEST_NOTE + ' Tiap outlet punya sheet sendiri.', S.muted)];
    rows[4] = ['No', 'Outlet', 'Estimasi', 'Nilai (Rp)', 'Tercapai (Rp)', 'Sisa (Rp)'].map(function (h, i) { return cs(colName(i) + '5', h, S.head); });
    var r = 6;
    m.outlets.forEach(function (o, i) {
      var n = String(r);
      rows[r - 1] = [cn('A' + n, i + 1, S.int), cs('B' + n, o.name, S.text), cn('C' + n, o.count, S.int), cn('D' + n, o.total, S.int), cn('E' + n, o.achieved, S.int),
        cf('F' + n, 'D' + n + '-E' + n, o.total - o.achieved, S.int)];
      r++;
    });
    var t = String(r), g = m.grand;
    function sum(col, v) { return cf(col + t, 'SUM(' + col + '6:' + col + (r - 1) + ')', v, S.totInt); }
    rows[r - 1] = [cs('A' + t, 'Total', S.totLabel), cb('B' + t, S.totBlank), sum('C', g.count), sum('D', g.total), sum('E', g.achieved), sum('F', g.total - g.achieved)];
    return sheetXml(rows, [6, 38, 11, 20, 20, 20], 5);
  }
  function sOutletSheet(m, o) {
    var rows = [];
    rows[0] = [cs('A1', 'Estimasi Sales - ' + o.name, S.title)];
    rows[1] = [cs('A2', sMeta(m), S.muted)];
    rows[2] = [cs('A3', SEST_NOTE, S.muted)];
    rows[4] = ['Target', 'Nilai (Rp)', 'Tercapai (Rp)', 'Sisa (Rp)', 'Status', 'Catatan'].map(function (h, i) { return cs(colName(i) + '5', h, S.head); });
    var r = 6;
    o.rows.forEach(function (x) {
      var n = String(r);
      rows[r - 1] = [cn('A' + n, serial(x.date), S.date), cn('B' + n, x.value, S.int), cn('C' + n, x.achieved, S.int),
        cf('D' + n, 'B' + n + '-C' + n, x.value - x.achieved, S.int), cs('E' + n, x.status, S.text), cs('F' + n, x.note || '', S.text)];
      r++;
    });
    var t = String(r);
    rows[r - 1] = [cs('A' + t, 'Total', S.totLabel), cf('B' + t, 'SUM(B6:B' + (r - 1) + ')', o.total, S.totInt),
      cf('C' + t, 'SUM(C6:C' + (r - 1) + ')', o.achieved, S.totInt), cf('D' + t, 'SUM(D6:D' + (r - 1) + ')', o.total - o.achieved, S.totInt), cb('E' + t, S.totBlank), cb('F' + t, S.totBlank)];
    return sheetXml(rows, [14, 18, 18, 18, 14, 34], 5);
  }
  function xlsxSEst(m) {
    if (!m || m.v !== 3) throw new Error('Berkas aplikasi belum diperbarui. Tutup aplikasi lalu buka lagi, kemudian coba unduh.');
    var used = {};
    var sheets = [{ name: sheetName('Ringkasan', used), xml: sSummarySheet(m) }];
    m.outlets.forEach(function (o) { sheets.push({ name: sheetName(o.name, used), xml: sOutletSheet(m, o) }); });
    return book(sheets);
  }

  /* ------------------------------------------------------------------ PDF */
  function pdf(model) {
    var jsPDF = global.jspdf && global.jspdf.jsPDF;
    if (!jsPDF) throw new Error('Pustaka PDF belum termuat.');
    var doc = new jsPDF({ orientation: 'landscape', unit: 'mm', format: 'a4' });
    if (typeof doc.autoTable !== 'function') throw new Error('Pustaka tabel PDF belum termuat.');
    var W = doc.internal.pageSize.getWidth();
    var M = 14;
    var BLUE = [26, 115, 232], LIGHT = [232, 240, 254];
    var meta = 'Bulan: ' + model.monthLabel + (model.kindLabel ? '   |   Jenis: ' + model.kindLabel : '') + (model.productLabel ? '   |   Produk: ' + model.productLabel : '') + (model.owner ? '   |   Sales: ' + model.owner : '');

    function heading(title, sub1, sub2) {
      doc.setTextColor(20);
      doc.setFont('helvetica', 'bold'); doc.setFontSize(15);
      var lines = doc.splitTextToSize(title, W - 2 * M);
      doc.text(lines, M, 16);
      var y = 16 + (lines.length - 1) * 6.5;
      doc.setFont('helvetica', 'normal'); doc.setFontSize(10); doc.setTextColor(100);
      doc.text(sub1, M, y + 6);
      doc.text(sub2, M, y + 11);
      doc.setTextColor(20);
      return y + 16;
    }
    var common = {
      theme: 'grid', margin: { left: M, right: M, bottom: 14 },
      styles: { font: 'helvetica', fontSize: 8.5, cellPadding: 1.8, lineColor: [191, 199, 213], lineWidth: 0.2, textColor: 20 },
      headStyles: { fillColor: BLUE, textColor: 255, fontStyle: 'bold', halign: 'center', valign: 'middle' },
      footStyles: { fillColor: LIGHT, textColor: 20, fontStyle: 'bold' },
      showFoot: 'lastPage'
    };
    function R(t) { return { content: t, styles: { halign: 'right' } }; }
    function opts(extra) { var o = {}, k; for (k in common) o[k] = common[k]; for (k in extra) o[k] = extra[k]; return o; }

    // halaman 1: ringkasan semua outlet
    var y = heading('Rekap Penjualan per Outlet', meta, 'Dibuat: ' + model.printedAt + '   |   Nominal dalam Rupiah');
    var g = model.grand;
    doc.autoTable(opts({
      startY: y,
      head: [['No', 'Outlet', 'Transaksi', 'Item', 'Subtotal', 'Diskon', 'Pajak', 'Total', 'Sudah invoice', 'Belum invoice']],
      body: model.outlets.map(function (o, i) {
        return [String(i + 1), o.name, fmt(o.transactions), fmt(o.qty), fmt(o.sub), fmt(o.disc), fmt(o.tax), fmt(o.total), fmt(o.invDone || 0), fmt(o.invPending || 0)];
      }),
      foot: [['', 'Total semua outlet', R(fmt(g.transactions)), R(fmt(g.qty)), R(fmt(g.sub)), R(fmt(g.disc)), R(fmt(g.tax)), R(fmt(g.total)), R(fmt(g.invDone || 0)), R(fmt(g.invPending || 0))]],
      columnStyles: { 0: { halign: 'center', cellWidth: 12 }, 2: { halign: 'right' }, 3: { halign: 'right' }, 4: { halign: 'right' },
        5: { halign: 'right' }, 6: { halign: 'right' }, 7: { halign: 'right', fontStyle: 'bold' }, 8: { halign: 'right' }, 9: { halign: 'right' } }
    }));

    // satu tabel per outlet, tiap outlet mulai di halaman baru
    model.outlets.forEach(function (o) {
      doc.addPage();
      var sy = heading(o.name, meta, o.transactions + ' transaksi   |   ' + fmt(o.qty) + ' item   |   Total ' + fmt(o.total) + '   |   Sudah invoice ' + fmt(o.invDone || 0) + '   |   Belum invoice ' + fmt(o.invPending || 0));
      doc.autoTable(opts({
        startY: sy,
        head: [['Tanggal', 'Produk', 'Qty', 'Harga', 'Disc %', 'Pajak %', 'Subtotal', 'Diskon', 'Pajak', 'Total', 'Invoice']],
        body: o.rows.map(function (x) {
          return [x.dateLabel, x.product + (x.note ? '\n(' + x.note + ')' : ''), fmt(x.qty), fmt(x.price), pctText(x.disc), pctText(x.tax),
            fmt(x.sub), fmt(x.discAmt), fmt(x.taxAmt), fmt(x.total), x.invoice || ''];
        }),
        foot: [['Total', '', R(fmt(o.qty)), '', '', '', R(fmt(o.sub)), R(fmt(o.disc)), R(fmt(o.tax)), R(fmt(o.total)), '']],
        columnStyles: { 0: { cellWidth: 24 }, 2: { halign: 'right', cellWidth: 14 }, 3: { halign: 'right', cellWidth: 24 },
          4: { halign: 'right', cellWidth: 16 }, 5: { halign: 'right', cellWidth: 16 }, 6: { halign: 'right', cellWidth: 28 },
          7: { halign: 'right', cellWidth: 24 }, 8: { halign: 'right', cellWidth: 24 }, 9: { halign: 'right', cellWidth: 28, fontStyle: 'bold' }, 10: { cellWidth: 24 } }
      }));
    });

    var pages = doc.getNumberOfPages();
    var H = doc.internal.pageSize.getHeight();
    for (var i = 1; i <= pages; i++) {
      doc.setPage(i);
      doc.setFont('helvetica', 'normal'); doc.setFontSize(8); doc.setTextColor(130);
      doc.text('Rekap Sales', M, H - 7);
      doc.text('Halaman ' + i + ' dari ' + pages, W - M, H - 7, { align: 'right' });
    }
    return doc.output('blob');
  }

  function pdfEst(m) {
    if (!m || m.v !== 3) throw new Error('Berkas aplikasi belum diperbarui. Tutup aplikasi lalu buka lagi, kemudian coba unduh.');
    var jsPDF = global.jspdf && global.jspdf.jsPDF;
    if (!jsPDF) throw new Error('Pustaka PDF belum termuat.');
    var doc = new jsPDF({ orientation: 'landscape', unit: 'mm', format: 'a4' });
    if (typeof doc.autoTable !== 'function') throw new Error('Pustaka tabel PDF belum termuat.');
    var W = doc.internal.pageSize.getWidth(), M = 14;
    var BLUE = [26, 115, 232], LIGHT = [232, 240, 254];
    function heading(title, sub1, sub2) {
      doc.setTextColor(20); doc.setFont('helvetica', 'bold'); doc.setFontSize(15);
      var lines = doc.splitTextToSize(title, W - 2 * M);
      doc.text(lines, M, 16);
      var y = 16 + (lines.length - 1) * 6.5;
      doc.setFont('helvetica', 'normal'); doc.setFontSize(10); doc.setTextColor(100);
      doc.text(sub1, M, y + 6); doc.text(sub2, M, y + 11);
      doc.setTextColor(20);
      return y + 16;
    }
    var common = {
      theme: 'grid', margin: { left: M, right: M, bottom: 14 },
      styles: { font: 'helvetica', fontSize: 8.5, cellPadding: 1.8, lineColor: [191, 199, 213], lineWidth: 0.2, textColor: 20 },
      headStyles: { fillColor: BLUE, textColor: 255, fontStyle: 'bold', halign: 'center', valign: 'middle' },
      footStyles: { fillColor: LIGHT, textColor: 20, fontStyle: 'bold' }, showFoot: 'lastPage'
    };
    function R(t) { return { content: t, styles: { halign: 'right' } }; }
    function opts(extra) { var o = {}, k; for (k in common) o[k] = common[k]; for (k in extra) o[k] = extra[k]; return o; }
    var meta = 'Tampilan: ' + m.filterLabel + (m.owner ? '   |   Sales: ' + m.owner : '');
    var g = m.grand;
    var y = heading('Rekap Estimasi Produk Baru per Outlet', meta, 'Dibuat: ' + m.printedAt + '   |   Nominal dalam Rupiah');
    doc.autoTable(opts({
      startY: y,
      head: [['No', 'Outlet', 'Estimasi', 'Qty', 'Qty tercapai', 'Total', 'Tercapai', 'Sisa']],
      body: m.outlets.map(function (o, i) { return [String(i + 1), o.name, fmt(o.count), fmt(o.qty), fmt(o.doneQty), fmt(o.total), fmt(o.doneTotal), fmt(o.total - o.doneTotal)]; }),
      foot: [['', 'Total semua outlet', R(fmt(g.count)), R(fmt(g.qty)), R(fmt(g.doneQty)), R(fmt(g.total)), R(fmt(g.doneTotal)), R(fmt(g.total - g.doneTotal))]],
      columnStyles: { 0: { halign: 'center', cellWidth: 12 }, 2: { halign: 'right' }, 3: { halign: 'right' }, 4: { halign: 'right' }, 5: { halign: 'right' }, 6: { halign: 'right' }, 7: { halign: 'right', fontStyle: 'bold' } }
    }));
    m.outlets.forEach(function (o) {
      doc.addPage();
      var sy = heading(o.name, meta, o.count + ' estimasi   |   ' + fmt(o.qty) + ' item   |   Total ' + fmt(o.total) + '   |   Tercapai ' + fmt(o.doneTotal) + '   |   Sisa ' + fmt(o.total - o.doneTotal));
      doc.autoTable(opts({
        startY: sy,
        head: [['Target', 'Produk', 'Qty', 'Tercapai', 'Sisa', 'Harga', 'Total', 'Sisa (Rp)', 'Status', 'Catatan']],
        body: o.rows.map(function (x) { return [x.dateLabel, x.product, fmt(x.qty), fmt(x.done), fmt(x.qty - x.done), fmt(x.price), fmt(x.total), fmt(x.total - x.done * x.price), x.status, x.note || '']; }),
        foot: [['Total', '', R(fmt(o.qty)), R(fmt(o.doneQty)), R(fmt(o.qty - o.doneQty)), '', R(fmt(o.total)), R(fmt(o.total - o.doneTotal)), '', '']],
        columnStyles: { 0: { cellWidth: 24 }, 2: { halign: 'right', cellWidth: 13 }, 3: { halign: 'right', cellWidth: 17 }, 4: { halign: 'right', cellWidth: 13 },
          5: { halign: 'right', cellWidth: 22 }, 6: { halign: 'right', cellWidth: 25, fontStyle: 'bold' }, 7: { halign: 'right', cellWidth: 25 }, 8: { cellWidth: 22 } }
      }));
    });
    var pages = doc.getNumberOfPages(), H = doc.internal.pageSize.getHeight();
    for (var i = 1; i <= pages; i++) {
      doc.setPage(i); doc.setFont('helvetica', 'normal'); doc.setFontSize(8); doc.setTextColor(130);
      doc.text('Rekap Sales - Estimasi', M, H - 7);
      doc.text('Halaman ' + i + ' dari ' + pages, W - M, H - 7, { align: 'right' });
    }
    return doc.output('blob');
  }

  function pdfSEst(m) {
    if (!m || m.v !== 3) throw new Error('Berkas aplikasi belum diperbarui. Tutup aplikasi lalu buka lagi, kemudian coba unduh.');
    var jsPDF = global.jspdf && global.jspdf.jsPDF;
    if (!jsPDF) throw new Error('Pustaka PDF belum termuat.');
    var doc = new jsPDF({ orientation: 'landscape', unit: 'mm', format: 'a4' });
    if (typeof doc.autoTable !== 'function') throw new Error('Pustaka tabel PDF belum termuat.');
    var W = doc.internal.pageSize.getWidth(), M = 14;
    var BLUE = [26, 115, 232], LIGHT = [232, 240, 254];
    function heading(title, sub1, sub2) {
      doc.setTextColor(20); doc.setFont('helvetica', 'bold'); doc.setFontSize(15);
      var lines = doc.splitTextToSize(title, W - 2 * M);
      doc.text(lines, M, 16);
      var y = 16 + (lines.length - 1) * 6.5;
      doc.setFont('helvetica', 'normal'); doc.setFontSize(10); doc.setTextColor(100);
      doc.text(sub1, M, y + 6); doc.text(sub2, M, y + 11);
      doc.setTextColor(20);
      return y + 16;
    }
    var common = {
      theme: 'grid', margin: { left: M, right: M, bottom: 14 },
      styles: { font: 'helvetica', fontSize: 8.5, cellPadding: 1.8, lineColor: [191, 199, 213], lineWidth: 0.2, textColor: 20 },
      headStyles: { fillColor: BLUE, textColor: 255, fontStyle: 'bold', halign: 'center', valign: 'middle' },
      footStyles: { fillColor: LIGHT, textColor: 20, fontStyle: 'bold' }, showFoot: 'lastPage'
    };
    function R(t) { return { content: t, styles: { halign: 'right' } }; }
    function opts(extra) { var o = {}, k; for (k in common) o[k] = common[k]; for (k in extra) o[k] = extra[k]; return o; }
    var meta = 'Tampilan: ' + m.filterLabel + (m.owner ? '   |   Sales: ' + m.owner : '');
    var g = m.grand;
    var y = heading('Rekap Estimasi Sales per Outlet', meta, 'Dibuat: ' + m.printedAt + '   |   Nominal dalam Rupiah');
    doc.autoTable(opts({
      startY: y,
      head: [['No', 'Outlet', 'Estimasi', 'Nilai', 'Tercapai', 'Sisa']],
      body: m.outlets.map(function (o, i) { return [String(i + 1), o.name, fmt(o.count), fmt(o.total), fmt(o.achieved), fmt(o.total - o.achieved)]; }),
      foot: [['', 'Total semua outlet', R(fmt(g.count)), R(fmt(g.total)), R(fmt(g.achieved)), R(fmt(g.total - g.achieved))]],
      columnStyles: { 0: { halign: 'center', cellWidth: 12 }, 2: { halign: 'right' }, 3: { halign: 'right' }, 4: { halign: 'right' }, 5: { halign: 'right', fontStyle: 'bold' } }
    }));
    m.outlets.forEach(function (o) {
      doc.addPage();
      var sy = heading(o.name, meta, o.count + ' estimasi   |   Nilai ' + fmt(o.total) + '   |   Tercapai ' + fmt(o.achieved) + '   |   Sisa ' + fmt(o.total - o.achieved));
      doc.autoTable(opts({
        startY: sy,
        head: [['Target', 'Nilai', 'Tercapai', 'Sisa', 'Status', 'Catatan']],
        body: o.rows.map(function (x) { return [x.dateLabel, fmt(x.value), fmt(x.achieved), fmt(x.value - x.achieved), x.status, x.note || '']; }),
        foot: [['Total', R(fmt(o.total)), R(fmt(o.achieved)), R(fmt(o.total - o.achieved)), '', '']],
        columnStyles: { 0: { cellWidth: 30 }, 1: { halign: 'right', cellWidth: 34 }, 2: { halign: 'right', cellWidth: 34 }, 3: { halign: 'right', cellWidth: 34, fontStyle: 'bold' }, 4: { cellWidth: 28 } }
      }));
    });
    var pages = doc.getNumberOfPages(), H = doc.internal.pageSize.getHeight();
    for (var i = 1; i <= pages; i++) {
      doc.setPage(i); doc.setFont('helvetica', 'normal'); doc.setFontSize(8); doc.setTextColor(130);
      doc.text('Rekap Sales - Estimasi Sales', M, H - 7);
      doc.text('Halaman ' + i + ' dari ' + pages, W - M, H - 7, { align: 'right' });
    }
    return doc.output('blob');
  }


  /* ------------------------------------------------------------------ HARGA JADI */
  function priceMeta(m) {
    return 'Diskon umum: ' + String(m.disc).replace('.', ',') + '%   |   PPN umum: ' + String(m.tax).replace('.', ',') + '%' +
      (m.owner ? '   |   Sales: ' + m.owner : '') + '   |   Dibuat: ' + m.printedAt;
  }
  var PRICE_NOTE = 'Harga setelah diskon = Harga - Diskon. Harga jadi = Harga setelah diskon + PPN (dihitung dari harga setelah diskon). Nominal dalam Rupiah.';
  function xlsxPrice(m) {
    if (!m || m.v !== 1) throw new Error('Berkas aplikasi belum diperbarui. Tutup aplikasi lalu buka lagi, kemudian coba unduh.');
    var rows = [];
    rows[0] = [cs('A1', 'Daftar Harga Jadi Produk', S.title)];
    rows[1] = [cs('A2', priceMeta(m), S.muted)];
    rows[2] = [cs('A3', PRICE_NOTE, S.muted)];
    rows[4] = ['No', 'Produk', 'Satuan', 'Harga', 'Diskon (%)', 'Harga setelah diskon', 'PPN (%)', 'Harga jadi (setelah diskon + PPN)']
      .map(function (h, i) { return cs(colName(i) + '5', h, S.head); });
    var r = 6;
    m.rows.forEach(function (x, i) {
      var n = String(r);
      rows[r - 1] = [cn('A' + n, i + 1, S.int), cs('B' + n, x.name, S.text), cs('C' + n, x.unit, S.text), cn('D' + n, x.price, S.int),
        cn('E' + n, x.disc, S.gen), cf('F' + n, 'D' + n + '-ROUND(D' + n + '*E' + n + '/100,0)', x.afterDisc, S.int),
        cn('G' + n, x.tax, S.gen), cf('H' + n, 'F' + n + '+ROUND(F' + n + '*G' + n + '/100,0)', x.final, S.int)];
      r++;
    });
    return book([{ name: 'Harga Jadi', xml: sheetXml(rows, [6, 38, 10, 14, 11, 20, 10, 26], 5) }]);
  }
  function pdfPrice(m) {
    if (!m || m.v !== 1) throw new Error('Berkas aplikasi belum diperbarui. Tutup aplikasi lalu buka lagi, kemudian coba unduh.');
    var jsPDF = global.jspdf && global.jspdf.jsPDF;
    if (!jsPDF) throw new Error('Pustaka PDF belum termuat.');
    var doc = new jsPDF({ orientation: 'landscape', unit: 'mm', format: 'a4' });
    if (typeof doc.autoTable !== 'function') throw new Error('Pustaka tabel PDF belum termuat.');
    var W = doc.internal.pageSize.getWidth(), M = 14, H = doc.internal.pageSize.getHeight();
    doc.setTextColor(20); doc.setFont('helvetica', 'bold'); doc.setFontSize(15);
    doc.text('Daftar Harga Jadi Produk', M, 16);
    doc.setFont('helvetica', 'normal'); doc.setFontSize(9); doc.setTextColor(100);
    doc.text(doc.splitTextToSize(priceMeta(m), W - 2 * M), M, 22);
    doc.text(doc.splitTextToSize(PRICE_NOTE, W - 2 * M), M, 27);
    function pc(n) { return String(n).replace('.', ',') + '%'; }
    doc.autoTable({
      startY: 34, theme: 'grid', margin: { left: M, right: M, bottom: 14 },
      styles: { font: 'helvetica', fontSize: 9, cellPadding: 1.8, lineColor: [191, 199, 213], lineWidth: 0.2, textColor: 20 },
      headStyles: { fillColor: [26, 115, 232], textColor: 255, fontStyle: 'bold', halign: 'center', valign: 'middle' },
      head: [['No', 'Produk', 'Satuan', 'Harga', 'Diskon', 'Harga setelah diskon', 'PPN', 'Harga jadi']],
      body: m.rows.map(function (x, i) { return [String(i + 1), x.name, x.unit, fmt(x.price), pc(x.disc), fmt(x.afterDisc), pc(x.tax), fmt(x.final)]; }),
      columnStyles: { 0: { halign: 'center', cellWidth: 12 }, 2: { cellWidth: 20 }, 3: { halign: 'right' }, 4: { halign: 'right', cellWidth: 20 },
        5: { halign: 'right' }, 6: { halign: 'right', cellWidth: 20 }, 7: { halign: 'right', fontStyle: 'bold' } }
    });
    var pages = doc.getNumberOfPages();
    for (var i = 1; i <= pages; i++) {
      doc.setPage(i); doc.setFont('helvetica', 'normal'); doc.setFontSize(8); doc.setTextColor(130);
      doc.text('Rekap Sales - Harga Jadi', M, H - 7);
      doc.text('Halaman ' + i + ' dari ' + pages, W - M, H - 7, { align: 'right' });
    }
    return doc.output('blob');
  }


  /* ------------------------------------------------------------------ REKAP STOK DISTRIBUTOR (EPM + MBS digabung) */
  var DIST_NOTE = 'Kolom Stok = Baik (EPM) / On Hand (MBS). Kolom Lain = BDP (EPM) / GIT (MBS).';
  function distMeta(m) {
    return m.sources.map(function (x) { return x.dist + ': data per ' + x.date + ' (' + x.file + ')'; }).join('   |   ') + '   |   Dibuat: ' + m.printedAt;
  }
  function xlsxDist(m) {
    if (!m || m.v !== 1) throw new Error('Berkas aplikasi belum diperbarui. Tutup aplikasi lalu buka lagi, kemudian coba unduh.');
    var rows = [], r = 6;
    rows[0] = [cs('A1', 'Rekap Stok Distributor (EPM + MBS)', S.title)];
    rows[1] = [cs('A2', distMeta(m), S.muted)];
    rows[2] = [cs('A3', DIST_NOTE + ' Cabang: ' + m.scope, S.muted)];
    rows[4] = ['No', 'Distributor', 'Kode', 'Produk', 'Grup', 'Lokasi', 'Stok', 'Lain']
      .map(function (h, i) { return cs(colName(i) + '5', h, S.head); });
    m.rows.forEach(function (x, i) {
      var n = String(r);
      rows[r - 1] = [cn('A' + n, i + 1, S.int), cs('B' + n, x.dist, S.text), cs('C' + n, x.code, S.text), cs('D' + n, x.name, S.text),
        cs('E' + n, x.group, S.text), cs('F' + n, x.loc, S.text), cn('G' + n, x.a, S.int), cn('H' + n, x.b, S.int)];
      r++;
    });
    var last = r - 1;
    m.sources.forEach(function (x) {
      var n = String(r);
      rows[r - 1] = [cb('A' + n, S.totBlank), cs('B' + n, 'Total ' + x.dist, S.totLabel), cb('C' + n, S.totBlank), cb('D' + n, S.totBlank), cb('E' + n, S.totBlank), cb('F' + n, S.totBlank),
        cf('G' + n, 'SUMIF(B6:B' + last + ',"' + x.dist + '",G6:G' + last + ')', x.ta, S.totInt),
        cf('H' + n, 'SUMIF(B6:B' + last + ',"' + x.dist + '",H6:H' + last + ')', x.tb, S.totInt)];
      r++;
    });
    var d = [], q = 5;
    d[0] = [cs('A1', 'Rincian per Cabang', S.title)];
    d[1] = [cs('A2', 'Hanya cabang yang ada stoknya. ' + DIST_NOTE, S.muted)];
    d[3] = ['Distributor', 'Produk', 'Kode', 'Cabang', 'Stok', 'Lain'].map(function (h, i) { return cs(colName(i) + '4', h, S.head); });
    m.detail.forEach(function (x) {
      var n = String(q);
      d[q - 1] = [cs('A' + n, x.dist, S.text), cs('B' + n, x.name, S.text), cs('C' + n, x.code, S.text), cs('D' + n, x.branch, S.text), cn('E' + n, x.a, S.int), cn('F' + n, x.b, S.int)];
      q++;
    });
    return book([{ name: 'Rekap Stok', xml: sheetXml(rows, [6, 13, 14, 40, 24, 10, 14, 14], 5) },
                 { name: 'Per Cabang', xml: sheetXml(d, [13, 40, 14, 22, 14, 14], 4) }]);
  }
  function pdfDist(m) {
    if (!m || m.v !== 1) throw new Error('Berkas aplikasi belum diperbarui. Tutup aplikasi lalu buka lagi, kemudian coba unduh.');
    var jsPDF = global.jspdf && global.jspdf.jsPDF;
    if (!jsPDF) throw new Error('Pustaka PDF belum termuat.');
    var doc = new jsPDF({ orientation: 'landscape', unit: 'mm', format: 'a4' });
    if (typeof doc.autoTable !== 'function') throw new Error('Pustaka tabel PDF belum termuat.');
    var W = doc.internal.pageSize.getWidth(), M = 14, H = doc.internal.pageSize.getHeight();
    doc.setTextColor(20); doc.setFont('helvetica', 'bold'); doc.setFontSize(15);
    doc.text('Rekap Stok Distributor (EPM + MBS)', M, 16);
    doc.setFont('helvetica', 'normal'); doc.setFontSize(9); doc.setTextColor(100);
    doc.text(doc.splitTextToSize(distMeta(m), W - 2 * M), M, 22);
    doc.text(doc.splitTextToSize(DIST_NOTE + ' Cabang: ' + m.scope, W - 2 * M), M, 27);
    var styles = { font: 'helvetica', fontSize: 9, cellPadding: 1.8, lineColor: [191, 199, 213], lineWidth: 0.2, textColor: 20 };
    var headStyles = { fillColor: [26, 115, 232], textColor: 255, fontStyle: 'bold', halign: 'center', valign: 'middle' };
    var body = m.rows.map(function (x, i) { return [String(i + 1), x.dist, x.code, x.name + (x.loc ? ' (' + x.loc + ')' : ''), fmt(x.a), fmt(x.b)]; });
    m.sources.forEach(function (x) { body.push([{ content: 'Total ' + x.dist, colSpan: 4, styles: { fontStyle: 'bold', fillColor: [232, 240, 254] } }, { content: fmt(x.ta), styles: { fontStyle: 'bold', halign: 'right', fillColor: [232, 240, 254] } }, { content: fmt(x.tb), styles: { fontStyle: 'bold', halign: 'right', fillColor: [232, 240, 254] } }]); });
    doc.autoTable({
      startY: 34, theme: 'grid', margin: { left: M, right: M, bottom: 14 }, styles: styles, headStyles: headStyles,
      head: [['No', 'Distributor', 'Kode', 'Produk', 'Stok', 'Lain']], body: body,
      columnStyles: { 0: { halign: 'center', cellWidth: 12 }, 1: { cellWidth: 24 }, 2: { cellWidth: 28 }, 4: { halign: 'right', cellWidth: 26 }, 5: { halign: 'right', cellWidth: 26 } }
    });
    if (m.detail.length) {
      doc.addPage();
      doc.setTextColor(20); doc.setFont('helvetica', 'bold'); doc.setFontSize(13);
      doc.text('Rincian per Cabang', M, 16);
      doc.autoTable({
        startY: 21, theme: 'grid', margin: { left: M, right: M, bottom: 14 }, styles: styles, headStyles: headStyles,
        head: [['Distributor', 'Produk', 'Cabang', 'Stok', 'Lain']],
        body: m.detail.map(function (x) { return [x.dist, x.name, x.branch, fmt(x.a), fmt(x.b)]; }),
        columnStyles: { 0: { cellWidth: 24 }, 3: { halign: 'right', cellWidth: 26 }, 4: { halign: 'right', cellWidth: 26 } }
      });
    }
    var pages = doc.getNumberOfPages();
    for (var i = 1; i <= pages; i++) {
      doc.setPage(i); doc.setFont('helvetica', 'normal'); doc.setFontSize(8); doc.setTextColor(130);
      doc.text('Rekap Sales - Stok Distributor', M, H - 7);
      doc.text('Halaman ' + i + ' dari ' + pages, W - M, H - 7, { align: 'right' });
    }
    return doc.output('blob');
  }

  /* ------------------------------------------------------------------ CEK STOK (tata letak seperti form stok outlet) */
  var UNITS = ['Box/Fls', 'Strip', 'Tab'];
  var GFILL = [S.hGreen, S.hCyan];
  function stockMeta(m, o) {
    return 'Tanggal cek: ' + o.dateLabel + (m.owner ? '   |   Sales: ' + m.owner : '') + '   |   ' + m.scope + '   |   Dibuat: ' + m.printedAt;
  }
  function stockSheet(m, o) {
    var G = o.gudangs.length, rows = [], merges = [];
    var lastCol = 2 + G * 3 + 3;                                 // kolom terakhir (1-based) = total
    rows[0] = [cs('A1', 'Cek Stok - ' + o.name, S.title)];
    rows[1] = [cs('A2', stockMeta(m, o), S.muted)];
    var r4 = [cs('A4', 'No', S.hOrange), cs('B4', 'Produk', S.hOrange)], r5 = [cb('A5', S.hOrange), cb('B5', S.hOrange)], r6 = [cb('A6', S.hOrange), cb('B6', S.hOrange)];
    merges.push('A4:A6', 'B4:B6');
    function group(i0, label, style) {
      var c0 = colName(i0), c2 = colName(i0 + 2);
      r4.push(cs(c0 + '4', label, style), cb(colName(i0 + 1) + '4', style), cb(c2 + '4', style));
      r5.push(cs(c0 + '5', 'Unit', style), cb(colName(i0 + 1) + '5', style), cb(c2 + '5', style));
      UNITS.forEach(function (u, k) { r6.push(cs(colName(i0 + k) + '6', u, style)); });
      merges.push(c0 + '4:' + c2 + '4', c0 + '5:' + c2 + '5');
    }
    o.gudangs.forEach(function (g, i) { group(2 + i * 3, g, GFILL[i % 2]); });
    group(2 + G * 3, 'Total Stock', S.hGray);
    rows[3] = r4; rows[4] = r5; rows[5] = r6;
    var r = 7;
    o.products.forEach(function (p, i) {
      var n = String(r), row = [cn('A' + n, i + 1, S.int), cs('B' + n, p.name, S.text)];
      p.cells.forEach(function (c, gi) {
        UNITS.forEach(function (u, k) {
          var ref = colName(2 + gi * 3 + k) + n;
          row.push(c ? cn(ref, c[k], S.int) : cb(ref, S.text));
        });
      });
      UNITS.forEach(function (u, k) {
        var refs = o.gudangs.map(function (g, gi) { return colName(2 + gi * 3 + k) + n; });
        var tot = p.cells.reduce(function (a, c) { return a + (c ? c[k] : 0); }, 0);
        row.push(cf(colName(2 + G * 3 + k) + n, 'SUM(' + refs.join(',') + ')', tot, S.int));
      });
      rows[r - 1] = row; r++;
    });
    var t = String(r), tr = [cs('A' + t, 'Total', S.totLabel), cb('B' + t, S.totBlank)];
    for (var ci = 2; ci < lastCol; ci++) {
      var cl = colName(ci), k = ci % 3 === 2 ? 0 : 0;
      var v = 0;
      o.products.forEach(function (p) {
        var rel = ci - 2, c = rel < G * 3 ? p.cells[Math.floor(rel / 3)] : null;
        if (rel < G * 3) { if (c) v += c[rel % 3]; }
        else v += p.cells.reduce(function (a, cc) { return a + (cc ? cc[rel - G * 3] : 0); }, 0);
      });
      tr.push(cf(cl + t, 'SUM(' + cl + '7:' + cl + (r - 1) + ')', v, S.totInt));
    }
    rows[r - 1] = tr;
    var widths = [6, 38];
    for (var w = 0; w < G * 3 + 3; w++) widths.push(10);
    return sheetXml(rows, widths, 6, merges);
  }
  function xlsxStock(m) {
    if (!m || m.v !== 1) throw new Error('Berkas aplikasi belum diperbarui. Tutup aplikasi lalu buka lagi, kemudian coba unduh.');
    var used = Object.create(null);
    return book(m.outlets.map(function (o) { return { name: sheetName(o.name, used), xml: stockSheet(m, o) }; }));
  }
  function pdfStock(m) {
    if (!m || m.v !== 1) throw new Error('Berkas aplikasi belum diperbarui. Tutup aplikasi lalu buka lagi, kemudian coba unduh.');
    var jsPDF = global.jspdf && global.jspdf.jsPDF;
    if (!jsPDF) throw new Error('Pustaka PDF belum termuat.');
    var doc = new jsPDF({ orientation: 'landscape', unit: 'mm', format: 'a4' });
    if (typeof doc.autoTable !== 'function') throw new Error('Pustaka tabel PDF belum termuat.');
    var W = doc.internal.pageSize.getWidth(), M = 12, H = doc.internal.pageSize.getHeight();
    var FILL = { orange: [255, 166, 77], green: [142, 219, 107], cyan: [127, 227, 240], gray: [201, 205, 212] };
    m.outlets.forEach(function (o, idx) {
      if (idx) doc.addPage();
      var G = o.gudangs.length;
      doc.setTextColor(20); doc.setFont('helvetica', 'bold'); doc.setFontSize(14);
      doc.text('Cek Stok - ' + o.name, M, 14);
      doc.setFont('helvetica', 'normal'); doc.setFontSize(8.5); doc.setTextColor(100);
      doc.text(doc.splitTextToSize(stockMeta(m, o), W - 2 * M), M, 19);
      function hc(text, fill, extra) { return Object.assign({ content: text, styles: { fillColor: FILL[fill], textColor: 20, fontStyle: 'bold', halign: 'center', valign: 'middle' } }, extra || {}); }
      var h1 = [hc('No', 'orange', { rowSpan: 3 }), hc('Produk', 'orange', { rowSpan: 3 })], h2 = [], h3 = [];
      o.gudangs.forEach(function (g, i) {
        var f = i % 2 ? 'cyan' : 'green';
        h1.push(hc(g, f, { colSpan: 3 })); h2.push(hc('Unit', f, { colSpan: 3 }));
        UNITS.forEach(function (u) { h3.push(hc(u, f)); });
      });
      h1.push(hc('Total Stock', 'gray', { colSpan: 3 })); h2.push(hc('Unit', 'gray', { colSpan: 3 }));
      UNITS.forEach(function (u) { h3.push(hc(u, 'gray')); });
      var body = o.products.map(function (p, i) {
        var row = [String(i + 1), p.name];
        p.cells.forEach(function (c) { UNITS.forEach(function (u, k) { row.push(c ? fmt(c[k]) : ''); }); });
        UNITS.forEach(function (u, k) { row.push(fmt(p.cells.reduce(function (a, c) { return a + (c ? c[k] : 0); }, 0))); });
        return row;
      });
      var foot = ['', 'Total'];
      for (var rel = 0; rel < G * 3 + 3; rel++) {
        var v = 0;
        o.products.forEach(function (p) {
          if (rel < G * 3) { var c = p.cells[Math.floor(rel / 3)]; if (c) v += c[rel % 3]; }
          else v += p.cells.reduce(function (a, cc) { return a + (cc ? cc[rel - G * 3] : 0); }, 0);
        });
        foot.push({ content: fmt(v), styles: { halign: 'right' } });
      }
      var cols = { 0: { halign: 'center', cellWidth: 9 } };
      for (var ci = 2; ci < 2 + G * 3 + 3; ci++) cols[ci] = { halign: 'right' };
      doc.autoTable({
        startY: 25, theme: 'grid', margin: { left: M, right: M, bottom: 14 },
        styles: { font: 'helvetica', fontSize: G > 3 ? 7 : 8.5, cellPadding: 1.4, lineColor: [191, 199, 213], lineWidth: 0.2, textColor: 20 },
        footStyles: { fillColor: [232, 240, 254], textColor: 20, fontStyle: 'bold' },
        showHead: 'everyPage', head: [h1, h2, h3], body: body, foot: [foot], columnStyles: cols
      });
    });
    var pages = doc.getNumberOfPages();
    for (var i = 1; i <= pages; i++) {
      doc.setPage(i); doc.setFont('helvetica', 'normal'); doc.setFontSize(8); doc.setTextColor(130);
      doc.text('Rekap Sales - Cek Stok', M, H - 7);
      doc.text('Halaman ' + i + ' dari ' + pages, W - M, H - 7, { align: 'right' });
    }
    return doc.output('blob');
  }

  global.RSExport = { xlsx: xlsx, pdf: pdf, xlsxEst: xlsxEst, pdfEst: pdfEst, xlsxSEst: xlsxSEst, pdfSEst: pdfSEst, xlsxPrice: xlsxPrice, pdfPrice: pdfPrice, xlsxStock: xlsxStock, pdfStock: pdfStock, xlsxDist: xlsxDist, pdfDist: pdfDist };
})(window);
