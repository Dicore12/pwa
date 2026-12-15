/* Pembaca .xlsx sederhana + pengenal format file stok distributor (EPM pivot, MBS datar). Tanpa library. */
(function (root) {
  'use strict';

  function u16(d, o) { return d[o] | (d[o + 1] << 8); }
  function u32(d, o) { return (d[o] | (d[o + 1] << 8) | (d[o + 2] << 16) | (d[o + 3] << 24)) >>> 0; }

  function inflate(bytes) {
    var ds = new DecompressionStream('deflate-raw');
    var w = ds.writable.getWriter();
    w.write(bytes); w.close();
    return new Response(ds.readable).arrayBuffer().then(function (b) { return new Uint8Array(b); });
  }

  /** Isi zip: {nama: Uint8Array-lazy}. */
  function unzip(buf) {
    var d = new Uint8Array(buf), i = d.length - 22, eocd = -1;
    for (; i >= 0 && i > d.length - 70000; i--) if (u32(d, i) === 0x06054b50) { eocd = i; break; }
    if (eocd < 0) throw new Error('Bukan file Excel (.xlsx) yang valid.');
    var n = u16(d, eocd + 10), p = u32(d, eocd + 16), files = Object.create(null), dec = new TextDecoder();
    for (var k = 0; k < n; k++) {
      if (u32(d, p) !== 0x02014b50) throw new Error('File Excel rusak.');
      var method = u16(d, p + 10), csize = u32(d, p + 20), nlen = u16(d, p + 28), xlen = u16(d, p + 30), clen = u16(d, p + 32),
          off = u32(d, p + 42), name = dec.decode(d.subarray(p + 46, p + 46 + nlen));
      files[name] = { method: method, csize: csize, off: off };
      p += 46 + nlen + xlen + clen;
    }
    function get(name) {
      var f = files[name];
      if (!f) return Promise.resolve(null);
      var lo = f.off, start = lo + 30 + u16(d, lo + 26) + u16(d, lo + 28), raw = d.subarray(start, start + f.csize);
      if (f.method === 0) return Promise.resolve(raw);
      if (f.method === 8) return inflate(raw);
      return Promise.reject(new Error('Kompresi file Excel tidak didukung.'));
    }
    return { has: function (n) { return !!files[n]; }, text: function (n) { return get(n).then(function (b) { return b ? dec.decode(b) : null; }); } };
  }

  function unesc(s) {
    return s.replace(/&(#x[0-9a-fA-F]+|#\d+|amp|lt|gt|quot|apos);/g, function (m, e) {
      if (e === 'amp') return '&'; if (e === 'lt') return '<'; if (e === 'gt') return '>';
      if (e === 'quot') return '"'; if (e === 'apos') return "'";
      return String.fromCodePoint(e[1] === 'x' ? parseInt(e.slice(2), 16) : parseInt(e.slice(1), 10));
    });
  }
  function textOf(x) {            // gabungan <t> (tanpa fonetik)
    x = x.replace(/<rPh\b[\s\S]*?<\/rPh>/g, '');
    var out = '', re = /<t\b[^>]*>([\s\S]*?)<\/t>/g, m;
    while ((m = re.exec(x))) out += m[1];
    return unesc(out);
  }
  function colIdx(ref) {
    var s = ref.match(/^[A-Z]+/)[0], n = 0;
    for (var i = 0; i < s.length; i++) n = n * 26 + s.charCodeAt(i) - 64;
    return n - 1;
  }
  function attr(a, name) { var m = new RegExp('\\b' + name + '="([^"]*)"').exec(a); return m ? unesc(m[1]) : null; }

  function parseSheet(xml, sst) {
    var rows = [], re = /<c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g, m, seq = 0;
    while ((m = re.exec(xml))) {
      var ref = attr(m[1], 'r'), t = attr(m[1], 't'), body = m[2] || '', val = null;
      var ci, ri;
      if (ref) { ci = colIdx(ref); ri = parseInt(ref.replace(/^[A-Z]+/, ''), 10) - 1; } else continue;
      if (!body) continue;
      var vm = /<v>([\s\S]*?)<\/v>/.exec(body);
      if (t === 'inlineStr') val = textOf(body);
      else if (vm) {
        if (t === 's') val = sst[parseInt(vm[1], 10)];
        else if (t === 'str' || t === 'e') val = unesc(vm[1]);
        else if (t === 'b') val = vm[1] === '1';
        else { val = Number(vm[1]); if (isNaN(val)) val = null; }
      }
      if (val === null || val === undefined || val === '') continue;
      (rows[ri] || (rows[ri] = []))[ci] = val;
      seq++;
    }
    for (var r = 0; r < rows.length; r++) if (!rows[r]) rows[r] = [];
    return rows;
  }

  /** ArrayBuffer .xlsx -> Promise [{name, rows:[[...]]}] */
  function read(buf) {
    var z = unzip(buf);
    return Promise.all([z.text('xl/workbook.xml'), z.text('xl/_rels/workbook.xml.rels'), z.text('xl/sharedStrings.xml')]).then(function (r) {
      if (!r[0]) throw new Error('Bukan file Excel (.xlsx) yang valid.');
      var rels = Object.create(null), m, re = /<Relationship\b([^>]*)\/?>/g;
      while ((m = re.exec(r[1] || ''))) rels[attr(m[1], 'Id')] = attr(m[1], 'Target');
      var sst = [], sre = /<si\b[^>]*>([\s\S]*?)<\/si>|<si\b[^>]*\/>/g;
      while ((m = sre.exec(r[2] || ''))) sst.push(m[1] ? textOf(m[1]) : '');
      var sheets = [], wre = /<sheet\b([^>]*)\/?>/g;
      while ((m = wre.exec(r[0]))) {
        var tgt = rels[attr(m[1], 'r:id')] || '';
        tgt = tgt.charAt(0) === '/' ? tgt.slice(1) : 'xl/' + tgt;
        sheets.push({ name: attr(m[1], 'name'), path: tgt });
      }
      return sheets.reduce(function (p, s) {
        return p.then(function (acc) {
          return z.text(s.path).then(function (x) { if (x) acc.push({ name: s.name, rows: parseSheet(x, sst) }); return acc; });
        });
      }, Promise.resolve([]));
    });
  }

  /* ---------------- pengenal format stok distributor ---------------- */

  function str(v) { return v === null || v === undefined ? '' : String(v).trim(); }
  function num(v) { var n = Number(v); return isFinite(n) ? Math.round(n * 100) / 100 : 0; }

  function cleanMeasure(h) {
    var s = str(h).replace(/^sum of\s+/i, '').replace(/^unit/i, '');
    var u = s.toUpperCase();
    if (u === 'BAIKGOOD') return 'Baik';
    return u === s ? s : s;
  }

  function findRow(rows, test, max) {
    for (var i = 0; i < Math.min(rows.length, max || 30); i++) {
      var r = rows[i] || [];
      for (var c = 0; c < r.length; c++) if (test(str(r[c]).toUpperCase())) return { row: i, col: c };
    }
    return null;
  }

  /** Pivot EPM: baris judul cabang di atas baris header (KODEPROD, PRODNAME, Sum of ...). */
  function parseEPM(rows) {
    var h = findRow(rows, function (t) { return t === 'KODEPROD'; });
    if (!h) return null;
    var head = rows[h.row], codeC = h.col, nameC = -1, c;
    for (c = 0; c < head.length; c++) if (str(head[c]).toUpperCase() === 'PRODNAME') nameC = c;
    if (nameC < 0) nameC = codeC + 1;
    var brRow = rows[h.row - 1] || [], cur = '', cols = [], measures = [], branches = [], bix = Object.create(null);
    for (c = 0; c < Math.max(head.length, brRow.length); c++) {
      if (str(brRow[c])) cur = str(brRow[c]);
      if (c <= nameC || !str(head[c]) || !cur) continue;
      if (/^total/i.test(cur) || /^total/i.test(str(head[c]))) continue;
      var m = cleanMeasure(head[c]);
      if (measures.indexOf(m) < 0) measures.push(m);
      if (!(cur in bix)) { bix[cur] = branches.length; branches.push(cur); }
      cols.push({ c: c, b: bix[cur], m: measures.indexOf(m) });
    }
    if (!branches.length) return null;
    var M = measures.length, out = [], group = '';
    for (var r = h.row + 1; r < rows.length; r++) {
      var row = rows[r] || [];
      var g = str(row[0]);
      if (/^grand total$/i.test(g)) continue;
      if (g && codeC > 0) group = g;
      var code = str(row[codeC]);
      if (!code) continue;
      var v = new Array(branches.length * M);
      for (var i = 0; i < v.length; i++) v[i] = 0;
      cols.forEach(function (k) { v[k.b * M + k.m] = num(row[k.c]); });
      out.push([group, code, str(row[nameC]), '', 0, v]);
    }
    return { measures: measures, branches: branches, rows: out, locs: [] };
  }

  /** Datar MBS: kolom *_OH (stok) dan *_GIT (barang dalam perjalanan) per cabang. */
  function parseMBS(rows) {
    var h = findRow(rows, function (t) { return t.split(',')[0].trim() === 'PART_NO'; });
    if (!h) return null;
    var names = (rows[h.row] || []).map(function (x) { return str(x).split(',')[0].trim().toUpperCase(); });
    function idx(n) { return names.indexOf(n); }
    var gC = idx('GROUP_NAME'), cC = idx('PART_NO'), nC = idx('PART_DESC'), lC = idx('LOCATION_N'), hC = idx('HNA');
    var branches = [], bix = Object.create(null), oh = [], git = [];
    function key(b) { return b.replace(/\d+$/, '') || b; }
    names.forEach(function (n, c) {
      var m = /^(.+)_(OH|GIT)$/.exec(n);
      if (!m || /^(QTY|SOH|GIT)$/.test(m[1])) return;
      var k = key(m[1]);
      if (!(k in bix)) { bix[k] = branches.length; branches.push(k); }
      (m[2] === 'OH' ? oh : git).push({ c: c, b: bix[k] });
    });
    if (!branches.length) return null;
    var out = [], locs = [];
    for (var r = h.row + 1; r < rows.length; r++) {
      var row = rows[r] || [], code = str(row[cC]);
      if (!code) continue;
      var v = new Array(branches.length * 2);
      for (var i = 0; i < v.length; i++) v[i] = 0;
      oh.forEach(function (k) { v[k.b * 2] = num(row[k.c]); });
      git.forEach(function (k) { v[k.b * 2 + 1] = num(row[k.c]); });
      var loc = lC >= 0 ? str(row[lC]) : '';
      if (loc && locs.indexOf(loc) < 0) locs.push(loc);
      out.push([gC >= 0 ? str(row[gC]) : '', code, str(row[nC]), loc, hC >= 0 ? num(row[hC]) : 0, v]);
    }
    return { measures: ['On Hand', 'GIT'], branches: branches, rows: out, locs: locs };
  }

  /** Tanggal data dari nama file berformat ...DDMMYY... (mis. Distributor141226.xlsx). */
  function dateFromName(name) {
    var m = /(\d{2})(\d{2})(\d{2})(?!\d)/.exec(String(name || ''));
    if (!m) return '';
    var d = +m[1], mo = +m[2], y = 2000 + (+m[3]);
    if (mo < 1 || mo > 12 || d < 1 || d > 31) return '';
    return y + '-' + (mo < 10 ? '0' : '') + mo + '-' + (d < 10 ? '0' : '') + d;
  }

  /** sheets -> {EPM: model, MBS: model} (hanya yang dikenali). */
  function detect(sheets) {
    var res = {};
    sheets.forEach(function (s) {
      if (!res.EPM) { var e = parseEPM(s.rows); if (e && e.rows.length) { e.sheet = s.name; res.EPM = e; return; } }
      if (!res.MBS) { var b = parseMBS(s.rows); if (b && b.rows.length) { b.sheet = s.name; res.MBS = b; } }
    });
    return res;
  }

  root.RSXlsx = { read: read, detect: detect, dateFromName: dateFromName, parseEPM: parseEPM, parseMBS: parseMBS };
})(typeof window !== 'undefined' ? window : globalThis);
