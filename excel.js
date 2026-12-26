/*
 * Reads the cells of an Excel file as text, with no library and nothing sent anywhere.
 * Dates come out as "2026-11-03 17:32:00", which clock.js reads. Formulas give their last result.
 *
 *   const sheets = await Excel.read(arrayBuffer);   // [{ name, rows: [['a', 'b'], ...], path }]
 *   const file = await Excel.addColumns(arrayBuffer, [{ path, columns }]);   // .xlsx only
 *
 * Reads .xlsx, the .xls of Excel 97 to 2003, the .ods of LibreOffice, and the web pages that many
 * systems save under the name .xls. Errors have the message 'old' (before Excel 97), 'locked' (needs a password),
 * 'unsupported' (the browser cannot unpack) or 'unknown' (not an Excel file).
 */
var Excel = (function () {
  'use strict';

  async function read(buffer) {
    var bytes = new Uint8Array(buffer);
    if (bytes[0] === 0xD0 && bytes[1] === 0xCF) {
      try { return oldBook(bytes); } catch (e) { throw e instanceof RangeError ? new Error('unknown') : e; }   // cut short or damaged
    }
    if (bytes[0] !== 0x50 || bytes[1] !== 0x4B) {
      var text = decode(bytes);
      if (/<table[\s>]/i.test(text)) return [{ name: '', rows: htmlRows(text) }];
      throw new Error('unknown');
    }
    var zip = directory(bytes);
    var file = async function (path) { return zip[path] ? decode(await unpack(bytes, zip[path])) : ''; };
    var book = await file('xl/workbook.xml');
    if (!book && zip['content.xml']) return openDocument(await file('content.xml'));
    if (!book) throw new Error('unknown');

    var targets = {};
    tags(await file('xl/_rels/workbook.xml.rels'), 'Relationship').forEach(function (t) {
      targets[t.at.Id] = t.at.Target.charAt(0) === '/' ? t.at.Target.slice(1) : 'xl/' + t.at.Target;
    });
    var strings = tags(await file('xl/sharedStrings.xml'), 'si').map(function (t) { return textOf(t.body); });
    var dated = dateStyles(await file('xl/styles.xml'));
    var shift = shiftOf(book);

    var out = [], sheets = tags(book, 'sheet');
    for (var i = 0; i < sheets.length; i++) {
      var id = sheets[i].at['r:id'] || Object.keys(sheets[i].at).filter(function (k) { return /:id$/.test(k); }).map(function (k) { return sheets[i].at[k]; })[0];
      if (sheets[i].at.state && sheets[i].at.state !== 'visible') continue;
      var xml = await file(targets[id] || '');
      if (xml) out.push({ name: unescape(sheets[i].at.name || ''), rows: sheetRows(xml, strings, dated, shift), path: targets[id] });
    }
    return out;
  }

  /** Unpacks "deflate" data (RFC 1951) without help from the browser. */
  function inflate(src, size) {
    var out = new Uint8Array(Math.min(size || src.length * 4, src.length * 1032 + 64)), n = 0, at = 0, bit = 0, held = 0;
    var LEN = [3, 4, 5, 6, 7, 8, 9, 10, 11, 13, 15, 17, 19, 23, 27, 31, 35, 43, 51, 59, 67, 83, 99, 115, 131, 163, 195, 227, 258], LX = [0, 0, 0, 0, 0, 0, 0, 0, 1, 1, 1, 1, 2, 2, 2, 2, 3, 3, 3, 3, 4, 4, 4, 4, 5, 5, 5, 5, 0];
    var DIST = [1, 2, 3, 4, 5, 7, 9, 13, 17, 25, 33, 49, 65, 97, 129, 193, 257, 385, 513, 769, 1025, 1537, 2049, 3073, 4097, 6145, 8193, 12289, 16385, 24577];
    function bits(k) {
      while (held < k) { if (at >= src.length) throw new Error('unread'); bit |= src[at++] << held; held += 8; }
      var v = bit & (1 << k) - 1;
      bit >>>= k; held -= k;
      return v;
    }
    /** Codes in order of length, as the format defines them: how many of each length, and their symbols. */
    function codes(lengths) {
      var count = new Uint16Array(16), start = new Uint16Array(16), symbols = new Uint16Array(lengths.length), i;
      for (i = 0; i < lengths.length; i++) count[lengths[i]]++;
      count[0] = 0;
      for (i = 1; i < 16; i++) start[i] = start[i - 1] + count[i - 1];
      for (i = 0; i < lengths.length; i++) if (lengths[i]) symbols[start[lengths[i]]++] = i;
      return { count: count, symbols: symbols };
    }
    function next(c) {
      var code = 0, first = 0, index = 0;
      for (var k = 1; k < 16; k++) {
        code |= bits(1);
        if (code - c.count[k] < first) return c.symbols[index + code - first];
        index += c.count[k]; first = first + c.count[k] << 1; code <<= 1;
      }
      throw new Error('unread');
    }
    function room(more) { if (n + more > out.length) { var bigger = new Uint8Array(Math.max(out.length * 2, n + more)); bigger.set(out); out = bigger; } }
    for (var end = 0; !end;) {
      end = bits(1);
      var kind = bits(2), i, texts, spans;
      if (kind === 0) {
        bit = held = 0;
        var many = src[at] | src[at + 1] << 8;
        at += 4; room(many); out.set(src.subarray(at, at + many), n); n += many; at += many;
        continue;
      }
      if (kind === 3) throw new Error('unread');
      var lengths = [];
      if (kind === 1) { for (i = 0; i < 288; i++) lengths.push(i < 144 ? 8 : i < 256 ? 9 : i < 280 ? 7 : 8); texts = codes(lengths); spans = codes(new Array(30).fill(5)); }
      else {
        var a = bits(5) + 257, b = bits(5) + 1, c = bits(4) + 4, first = new Array(19).fill(0);
        for (i = 0; i < c; i++) first[[16, 17, 18, 0, 8, 7, 9, 6, 10, 5, 11, 4, 12, 3, 13, 2, 14, 1, 15][i]] = bits(3);
        first = codes(first);
        while (lengths.length < a + b) {
          var s = next(first), again = s === 16 ? 3 + bits(2) : s === 17 ? 3 + bits(3) : s === 18 ? 11 + bits(7) : 1, v = s === 16 ? lengths[lengths.length - 1] : s > 16 ? 0 : s;
          while (again--) lengths.push(v);
        }
        texts = codes(lengths.slice(0, a)); spans = codes(lengths.slice(a));
      }
      for (var t; (t = next(texts)) !== 256;) {
        if (t < 256) { room(1); out[n++] = t; continue; }
        var len = LEN[t - 257] + bits(LX[t - 257]), d = next(spans), back = DIST[d] + bits(d < 4 ? 0 : (d >> 1) - 1);
        if (!len || back > n) throw new Error('unread');
        room(len);
        for (i = 0; i < len; i++, n++) out[n] = out[n - back];
      }
    }
    return out.subarray(0, n);
  }

  /** The sheets of an OpenDocument file, as LibreOffice saves them. */
  function openDocument(xml) {
    var out = [], reTable = /<table:table(?=[\s>])([^>]*)>([\s\S]*?)<\/table:table>/g, t;
    while ((t = reTable.exec(xml))) {
      var rows = [], waiting = 0, reRow = /<table:table-row(?=[\s/>])([^>]*?)(?:\/>|>([\s\S]*?)<\/table:table-row>)/g, m;
      while ((m = reRow.exec(t[2]))) {
        var row = [], gap = 0, reCell = /<table:(?:covered-)?table-cell(?=[\s/>])([^>]*?)(?:\/>|>([\s\S]*?)<\/table:(?:covered-)?table-cell>)/g, c;
        while ((c = reCell.exec(m[2] || ''))) {
          var at = attributes(c[1]), many = +(at['table:number-columns-repeated'] || 1), v = openValue(at, c[2] || '');
          if (v === '') { gap += many; continue; }   // the empty rest of a row can be 16,000 cells
          while (gap) { row.push(''); gap--; }
          for (var i = 0; i < Math.min(many, 1000); i++) row.push(v);
        }
        var times = +(attributes(m[1])['table:number-rows-repeated'] || 1);
        if (!row.length) { waiting += times; continue; }
        while (waiting) { rows.push([]); waiting--; }
        for (var k = 0; k < Math.min(times, 100000); k++) rows.push(row.slice());
      }
      even(rows);
      out.push({ name: unescape(attributes(t[1])['table:name'] || ''), rows: rows });
    }
    return out;
  }
  function openValue(at, body) {
    var type = at['office:value-type'], d = at['office:date-value'], m;
    // Exactly midnight is saved as a date alone. The text of the cell shows whether it has a time.
    if (type === 'date' && d) return d.replace('T', ' ').replace(/\.\d+$/, '') + (d.length < 11 && /\d:\d\d/.test(body) ? ' 00:00:00' : '');
    if (type === 'time' && (m = /^PT(\d+)H(\d+)M(\d+)/.exec(at['office:time-value'] || ''))) return pad2(m[1]) + ':' + pad2(m[2]) + ':' + pad2(m[3]);
    if (/^(float|percentage|currency)$/.test(type)) return plain(at['office:value']);
    return tags(body, 'p').map(function (p) { return unescape(p.body.replace(/<text:s\/>/g, ' ').replace(/<[^>]+>/g, '')); }).join('\n');
  }
  function pad2(n) { return +n < 10 ? '0' + +n : String(+n); }

  /** Days between the two ways Excel counts them: from 1900, or from 1904 on old Macs. */
  function shiftOf(book) {
    var base = (tags(book, 'workbookPr')[0] || { at: {} }).at.date1904;
    return base === '1' || base === 'true' ? 1462 : 0;
  }

  /* ---------- writing back ---------- */

  /**
   * The person's own workbook with new columns after the last one. Only the sheet itself is
   * rewritten: formats, formulas, other sheets and everything else stay byte for byte.
   * jobs: [{ path, columns: [{ like, both, head, cells, walls }] }]
   *   like   the old column, from 0, whose look the new one takes
   *   both   true when the date was in another column, so the new cells need a date format
   *   head   row of the heading, from 0
   *   cells  the new texts, one for each row, '' for nothing
   *   walls  the same times as numbers, used where the old cell is a real date
   */
  async function addColumns(buffer, jobs) {
    var bytes = new Uint8Array(buffer), zip = directory(bytes), changed = {};
    var file = async function (path) { return zip[path] ? decode(await unpack(bytes, zip[path])) : ''; };
    var shift = shiftOf(await file('xl/workbook.xml')), dateStyle = -1;
    if (jobs.some(function (j) { return j.columns.some(function (c) { return c.both; }); })) {
      var styles = await file('xl/styles.xml');
      changed['xl/styles.xml'] = styles.replace(/<((?:\w+:)?)cellXfs([^>]*)>([\s\S]*?)<\/(?:\w+:)?cellXfs>/, function (all, p, at, body) {
        dateStyle = tags(body, 'xf').length;
        return '<' + p + 'cellXfs' + at.replace(/count="\d+"/, 'count="' + (dateStyle + 1) + '"') + '>' + body +
          '<' + p + 'xf numFmtId="22" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/></' + p + 'cellXfs>';
      });
    }
    for (var i = 0; i < jobs.length; i++) changed[jobs[i].path] = widen(await file(jobs[i].path), jobs[i].columns, shift, dateStyle);
    return pack(bytes, zip, changed);
  }

  function widen(xml, columns, shift, dateStyle) {
    var width = 0, row = 0, col, m, reCell = /<(?:\w+:)?c(?=[\s/>])([^>]*?)(?:\/>|>[\s\S]*?<\/(?:\w+:)?c>)/g;
    var reRow = /<((?:\w+:)?)row(?=[\s/>])([^>]*?)(?:\/>|>([\s\S]*?)<\/(?:\w+:)?row>)/g;
    function cellsOf(body) {
      var out = {};
      col = 0; reCell.lastIndex = 0;
      while ((m = reCell.exec(body || ''))) { var at = attributes(m[1]); if (at.r) col = columnOf(at.r); out[col++] = at; }
      width = Math.max(width, col);
      return out;
    }
    xml.replace(reRow, function (all, p, at, body) { cellsOf(body); return ''; });
    // A merged area can reach past the last cell, and would hide what is written under it.
    tags(xml, 'mergeCell').forEach(function (t) { width = Math.max(width, columnOf((t.at.ref || 'A1').split(':').pop()) + 1); });
    var first = width;
    xml = xml.replace(reRow, function (all, p, at, body) {
      row = +attributes(at).r || row + 1;
      var old = cellsOf(body), extra = columns.map(function (c, i) {
        var text = c.cells[row - 1], wall = c.walls[row - 1], was = old[c.like] || {};
        if (!text) return '';
        var real = row - 1 !== c.head && wall === wall && (!was.t || was.t === 'n') && (!c.both || dateStyle >= 0);
        var style = c.both && real ? dateStyle : was.s;
        return '<' + p + 'c r="' + letters(first + i) + row + '"' + (style === undefined ? '' : ' s="' + style + '"') + (real
          ? '><' + p + 'v>' + ((wall - Date.UTC(1899, 11, 30)) / 86400000 - shift) + '</' + p + 'v>'
          : ' t="inlineStr"><' + p + 'is><' + p + 't>' + escape(text) + '</' + p + 't></' + p + 'is>') + '</' + p + 'c>';
      }).join('');
      // "spans" only helps Excel to load faster, and would now be wrong.
      return '<' + p + 'row' + at.replace(/\s+spans="[^"]*"/, '').replace(/\s+$/, '') + '>' + (body || '') + extra + '</' + p + 'row>';
    });
    return colWidths(xml.replace(/<(?:\w+:)?dimension[^>]*\/>/, ''), first + 1, first + columns.length);
  }

  /** Room for a full date and time. Ranges of columns must not overlap, or Excel calls the file damaged. */
  function colWidths(xml, from, to) {
    var p = (/<((?:\w+:)?)sheetData[\s/>]/.exec(xml) || ['', ''])[1], list = [];
    var found = /<(?:\w+:)?cols>([\s\S]*?)<\/(?:\w+:)?cols>/.exec(xml);
    (found ? found[1].match(/<[^>]+>/g) || [] : []).forEach(function (t) {
      var at = attributes(t), min = +at.min, max = +at.max;
      if (!min) return;
      var piece = function (a, b) { if (a <= b) list.push([a, t.replace(/\bmin="\d+"/, 'min="' + a + '"').replace(/\bmax="\d+"/, 'max="' + b + '"')]); };
      piece(min, Math.min(max, from - 1));
      piece(Math.max(min, to + 1), max);
    });
    list.push([from, '<' + p + 'col min="' + from + '" max="' + to + '" width="21" customWidth="1"/>']);
    var cols = '<' + p + 'cols>' + list.sort(function (a, b) { return a[0] - b[0]; }).map(function (x) { return x[1]; }).join('') + '</' + p + 'cols>';
    return found ? xml.replace(found[0], function () { return cols; }) : xml.replace(/<(?:\w+:)?sheetData[\s/>]/, function (t) { return cols + t; });
  }

  function escape(s) { return s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;'); }
  function letters(n) {
    var s = '';
    for (n++; n > 0; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + (n - 1) % 26) + s;
    return s;
  }

  async function pack(b, zip, changed) {
    var parts = [], list = [], at = 0, names = Object.keys(zip);
    for (var i = 0; i < names.length; i++) {
      var f = zip[names[i]], name = f.name, data, method = f.method, crc = f.crc, full = f.full;
      if (changed[names[i]] === undefined) {
        var v = new DataView(b.buffer, b.byteOffset, b.byteLength), start = f.at + 30 + v.getUint16(f.at + 26, true) + v.getUint16(f.at + 28, true);
        data = b.subarray(start, start + f.size);
      } else {
        var raw = new TextEncoder().encode(changed[names[i]]);
        crc = crc32(raw); full = raw.length; method = 0; data = raw;
        // Where the browser cannot compress, the part goes in as it is: larger, and just as valid.
        try { data = new Uint8Array(await new Response(new Blob([raw]).stream().pipeThrough(new CompressionStream('deflate-raw'))).arrayBuffer()); method = 8; }
        catch (e) { data = raw; }
      }
      var local = new DataView(new ArrayBuffer(30)), central = new DataView(new ArrayBuffer(46));
      [[local, 0x04034b50, 4], [central, 0x02014b50, 6]].forEach(function (x) {
        var h = x[0], o = x[2];
        h.setUint32(0, x[1], true); h.setUint16(o, 20, true); h.setUint16(o + 2, f.flags & 0x800, true); h.setUint16(o + 4, method, true); h.setUint32(o + 6, f.time, true);
        h.setUint32(o + 10, crc, true); h.setUint32(o + 14, data.length, true); h.setUint32(o + 18, full, true); h.setUint16(o + 22, name.length, true);
      });
      central.setUint16(4, 20, true); central.setUint32(42, at, true);
      parts.push(new Uint8Array(local.buffer), name, data);
      list.push(new Uint8Array(central.buffer), name);
      at += 30 + name.length + data.length;
    }
    var size = list.reduce(function (n, x) { return n + x.length; }, 0), end = new DataView(new ArrayBuffer(22));
    end.setUint32(0, 0x06054b50, true); end.setUint16(8, names.length, true); end.setUint16(10, names.length, true); end.setUint32(12, size, true); end.setUint32(16, at, true);
    parts = parts.concat(list, new Uint8Array(end.buffer));
    var out = new Uint8Array(at + size + 22), pos = 0;
    parts.forEach(function (x) { out.set(x, pos); pos += x.length; });
    return out;
  }

  var table;
  function crc32(b) {
    var i, c;
    if (!table) for (table = [], i = 0; i < 256; i++) { for (c = i, table[i] = 0; table[i] < 8; table[i]++) c = c & 1 ? c >>> 1 ^ 0xEDB88320 : c >>> 1; table[i] = c >>> 0; }
    for (c = 0xFFFFFFFF, i = 0; i < b.length; i++) c = c >>> 8 ^ table[(c ^ b[i]) & 255];
    return (c ^ 0xFFFFFFFF) >>> 0;
  }

  /* ---------- the zip around it ---------- */

  function directory(b) {
    var v = new DataView(b.buffer, b.byteOffset, b.byteLength), end = b.length - 22, files = {};
    while (end >= 0 && v.getUint32(end, true) !== 0x06054b50) end--;
    if (end < 0) throw new Error('unknown');
    var count = v.getUint16(end + 10, true), p = v.getUint32(end + 16, true);
    for (var i = 0; i < count && v.getUint32(p, true) === 0x02014b50; i++) {
      var name = v.getUint16(p + 28, true), extra = v.getUint16(p + 30, true), note = v.getUint16(p + 32, true);
      files[decode(b.subarray(p + 46, p + 46 + name)).replace(/\\/g, '/')] = { name: b.slice(p + 46, p + 46 + name), flags: v.getUint16(p + 8, true), method: v.getUint16(p + 10, true),
        time: v.getUint32(p + 12, true), crc: v.getUint32(p + 16, true), size: v.getUint32(p + 20, true), full: v.getUint32(p + 24, true), at: v.getUint32(p + 42, true) };
      p += 46 + name + extra + note;
    }
    return files;
  }

  async function unpack(b, f) {
    var v = new DataView(b.buffer, b.byteOffset, b.byteLength);
    var start = f.at + 30 + v.getUint16(f.at + 26, true) + v.getUint16(f.at + 28, true), data = b.subarray(start, start + f.size);
    if (f.method === 0) return data;
    if (f.method !== 8) throw new Error('unsupported');
    // The browser's own way is fastest. Older phones do not have it, and some have it but fail.
    try { return new Uint8Array(await new Response(new Blob([data]).stream().pipeThrough(new DecompressionStream('deflate-raw'))).arrayBuffer()); }
    catch (e) { return inflate(data, f.full); }
  }

  function decode(b) {
    if (b[0] === 0xFF && b[1] === 0xFE) return new TextDecoder('utf-16le').decode(b);
    return new TextDecoder('utf-8').decode(b);
  }

  /* ---------- the XML inside ---------- */

  // Some programs write <x:c> where Excel writes <c>, so any prefix is allowed.
  function tags(xml, name) {
    var re = new RegExp('<(?:\\w+:)?' + name + '(?=[\\s/>])([^>]*?)(?:/>|>([\\s\\S]*?)</(?:\\w+:)?' + name + '>)', 'g'), out = [], m;
    if (/^(workbookPr|sheet|Relationship|numFmt|xf|mergeCell)$/.test(name)) re = new RegExp('<(?:\\w+:)?' + name + '(?=[\\s/>])([^>]*?)/?>', 'g');
    while ((m = re.exec(xml))) out.push({ at: attributes(m[1]), body: m[2] || '' });
    return out;
  }
  function attributes(s) {
    var out = {}, re = /([\w:.-]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/g, m;
    while ((m = re.exec(s))) out[m[1]] = m[2] === undefined ? m[3] : m[2];
    return out;
  }
  function textOf(xml) {
    // <rPh> holds the reading of Japanese text, which is not part of the cell.
    return tags(xml.replace(/<(\w+:)?rPh[\s>][\s\S]*?<\/(\w+:)?rPh>/g, ''), 't').map(function (t) { return unescape(t.body); }).join('');
  }
  function unescape(s) {
    return s.replace(/&(#x[\da-f]+|#\d+|\w+);/gi, function (all, e) {
      if (e[0] === '#') return String.fromCodePoint(e[1] === 'x' || e[1] === 'X' ? parseInt(e.slice(2), 16) : +e.slice(1));
      return { lt: '<', gt: '>', amp: '&', quot: '"', apos: "'", nbsp: ' ' }[e.toLowerCase()] || all;
    });
  }

  /** For each cell style: does it show a number as a 'date', a 'time' or 'both'? Otherwise ''. */
  function dateStyles(xml) {
    var codes = {};
    tags(xml, 'numFmt').forEach(function (t) { codes[t.at.numFmtId] = unescape(t.at.formatCode || ''); });
    var list = /<(?:\w+:)?cellXfs[\s\S]*?<\/(?:\w+:)?cellXfs>/.exec(xml);
    return tags(list ? list[0] : '', 'xf').map(function (t) { return kindOf(+(t.at.numFmtId || 0), codes); });
  }
  function kindOf(id, codes) {
    if (codes[id] === undefined) {
      return id === 22 ? 'both' : id >= 18 && id <= 21 || id >= 45 && id <= 47 ? 'time' : id >= 14 && id <= 17 || id >= 27 && id <= 36 || id >= 50 && id <= 58 ? 'date' : '';
    }
    // Leave out quoted words, escaped letters, and marks such as [Red] or [$-409]; keep [h].
    var code = codes[id].replace(/"[^"]*"|\\.|_.|\*./g, '').replace(/\[(?!h+\]|m+\]|s+\])[^\]]*\]/gi, '').split(';')[0];
    if (/^general$/i.test(code)) return '';
    var time = /[hs]/i.test(code), date = /[yd]/i.test(code) || !time && /m/i.test(code);
    return date && time ? 'both' : time ? 'time' : date ? 'date' : '';
  }

  function sheetRows(xml, strings, dated, shift) {
    var rows = [], next = 0, reRow = /<(?:\w+:)?row(?=[\s/>])([^>]*?)(?:\/>|>([\s\S]*?)<\/(?:\w+:)?row>)/g, m;
    while ((m = reRow.exec(xml))) {
      var r = +attributes(m[1]).r || next + 1, cells = [], col = 0;
      if (r > 1048576) break;
      while (rows.length < r) rows.push([]);
      next = r;
      var reCell = /<(?:\w+:)?c(?=[\s/>])([^>]*?)(?:\/>|>([\s\S]*?)<\/(?:\w+:)?c>)/g, c;
      while ((c = reCell.exec(m[2] || ''))) {
        var at = attributes(c[1]);
        if (at.r) col = columnOf(at.r);
        while (cells.length < col) cells.push('');
        cells[col++] = value(at, c[2] || '');
      }
      rows[r - 1] = cells;
    }
    return even(rows);

    function value(at, body) {
      if (at.t === 'inlineStr') return textOf(body);
      var v = tags(body, 'v')[0];
      if (!v) return '';
      v = unescape(v.body);
      if (at.t === 's') return strings[+v] || '';
      if (at.t === 'b') return v === '1' ? 'TRUE' : 'FALSE';
      if (at.t === 'd') return v.replace('T', ' ').replace(/(\.\d+)?Z?$/, '');
      if (at.t && at.t !== 'n') return v;
      return dated[+(at.s || 0)] && v !== '' && isFinite(v) ? dateText(+v, dated[+(at.s || 0)], shift) : plain(v);
    }
  }
  /** 8.14 may be stored as 8.140000000000001. Excel shows 15 digits, and so does this. */
  function plain(v) { return v === '' || !isFinite(v) ? String(v) : String(+(+v).toPrecision(15)); }
  function even(rows) {
    var width = rows.reduce(function (w, row) { return Math.max(w, row.length); }, 0);
    rows.forEach(function (row) { while (row.length < width) row.push(''); });
    return rows;
  }
  function columnOf(ref) {
    var n = 0;
    for (var i = 0; i < ref.length && ref[i] >= 'A'; i++) n = n * 26 + ref.charCodeAt(i) - 64;
    return n - 1;
  }

  /**
   * Excel counts days: a number under 1 is a time alone. A whole number is a date alone, unless
   * the cell shows hours too. Then it is midnight, and must not lose its time.
   */
  function dateText(days, kind, shift) {
    if (days < 0 || days > 2958466) return String(days);
    var seconds = Math.round(days * 86400), whole = seconds % 86400 === 0;
    if (days < 1 && (!whole || kind === 'time')) return new Date(seconds * 1000).toISOString().slice(11, 19);
    // Excel believes that 1900 was a leap year, so its first two months are one day off.
    var text = new Date(Date.UTC(1899, 11, 30) + (shift * 86400 + seconds + (!shift && days < 60 ? 86400 : 0)) * 1000).toISOString();
    return whole && kind === 'date' ? text.slice(0, 10) : text.slice(0, 19).replace('T', ' ');
  }

  /* ---------- Excel 97 to 2003 ---------- */

  /** The file is a small disk of its own: sectors, chained by a table, with a directory. */
  function streamOf(b, wanted) {
    var v = new DataView(b.buffer, b.byteOffset, b.byteLength), u32 = function (p) { return v.getUint32(p, true); };
    var size = 1 << v.getUint16(30, true), small = 1 << v.getUint16(32, true), fat = [], tables = [], i, s;
    for (i = 0; i < 109; i++) if (u32(76 + i * 4) < 0xFFFFFFFA) tables.push(u32(76 + i * 4));
    for (s = u32(68), i = u32(72); i > 0 && s < 0xFFFFFFFA; i--) {
      for (var k = 0; k < size / 4 - 1; k++) { var t = u32((s + 1) * size + k * 4); if (t < 0xFFFFFFFA) tables.push(t); }
      s = u32((s + 1) * size + size - 4);
    }
    tables.forEach(function (t) { for (var k = 0; k < size / 4; k++) { var p = (t + 1) * size + k * 4; fat.push(p + 4 <= b.length ? u32(p) : 0xFFFFFFFF); } });
    function follow(start, next, unit, from, length) {
      var out = new Uint8Array(length), at = 0, guard = 0;
      for (var s = start; s < 0xFFFFFFFA && at < length && guard++ < 4e6; s = next[s]) {
        var piece = from(s).subarray(0, Math.min(unit, length - at));
        out.set(piece, at); at += piece.length;
      }
      return out;
    }
    function chainLength(start) { var n = 0; for (var s = start; s < 0xFFFFFFFA && n < 4e6; s = fat[s]) n++; return n * size; }
    var big = function (s) { return b.subarray((s + 1) * size, (s + 2) * size); };
    var dir = follow(u32(48), fat, size, big, chainLength(u32(48))), d = new DataView(dir.buffer), root = null, hit = null;
    for (i = 0; i + 128 <= dir.length; i += 128) {
      var name = new TextDecoder('utf-16le').decode(dir.subarray(i, i + Math.max(0, d.getUint16(i + 64, true) - 2)));
      var entry = { start: d.getUint32(i + 116, true), size: d.getUint32(i + 120, true) };
      if (dir[i + 66] === 5) root = entry;
      if (name === wanted) hit = entry;
    }
    if (!hit) return null;
    if (hit.size >= u32(56)) return follow(hit.start, fat, size, big, hit.size);
    var disk = follow(root.start, fat, size, big, root.size), table = follow(u32(60), fat, size, big, chainLength(u32(60))), mini = [], tv = new DataView(table.buffer);
    for (i = 0; i + 4 <= table.length; i += 4) mini.push(tv.getUint32(i, true));
    return follow(hit.start, mini, small, function (s) { return disk.subarray(s * small, (s + 1) * small); }, hit.size);
  }

  function oldBook(bytes) {
    var b = streamOf(bytes, 'Workbook');
    if (!b) throw new Error(streamOf(bytes, 'EncryptedPackage') ? 'locked' : streamOf(bytes, 'Book') ? 'old' : 'unknown');
    var v = new DataView(b.buffer), u16 = function (p) { return v.getUint16(p, true); }, u32 = function (p) { return v.getUint32(p, true); };
    if (u16(4) !== 0x0600) throw new Error('old');
    var codes = {}, formats = [], sheets = [], strings = [], shift = 0, p, type, len, at;

    for (p = 0; p + 4 <= b.length; p += 4 + len) {
      type = u16(p); len = u16(p + 2); at = p + 4;
      if (type === 0x2F) throw new Error('locked');
      if (type === 0x22) shift = u16(at) ? 1462 : 0;
      else if (type === 0x85 && !b[at + 4] && !b[at + 5]) sheets.push({ at: u32(at), name: text(at + 7, b[at + 6], b[at + 7]) });
      else if (type === 0x41E) codes[u16(at)] = text(at + 4, u16(at + 2), b[at + 4]);
      else if (type === 0xE0) formats.push(u16(at + 2));
      else if (type === 0xFC) strings = shared(p);
      else if (type === 0x0A) break;
    }
    var kinds = formats.map(function (id) { return kindOf(id, codes); });
    return sheets.map(function (s) { return { name: s.name, rows: cells(s.at) }; });

    // `flags` sits just before the letters: bit 0 says whether they take one byte or two.
    function text(flagsAt, count, flags) {
      return flags & 1 ? new TextDecoder('utf-16le').decode(b.subarray(flagsAt + 1, flagsAt + 1 + count * 2)) : latin(b.subarray(flagsAt + 1, flagsAt + 1 + count));
    }
    function latin(x) { var s = ''; for (var i = 0; i < x.length; i++) s += String.fromCharCode(x[i]); return s; }

    /** All texts of the book. They run on over many records, and may be cut in the middle of a word. */
    function shared(p) {
      var parts = [], out = [], i = 0, q, total = u32(p + 8);
      parts.push([p + 12, p + 4 + u16(p + 2)]);
      for (q = p + 4 + u16(p + 2); q + 4 <= b.length && u16(q) === 0x3C; q += 4 + u16(q + 2)) parts.push([q + 4, q + 4 + u16(q + 2)]);
      var pos = parts[0][0];
      function more() { if (pos < parts[i][1]) return true; if (i + 1 >= parts.length) return false; pos = parts[++i][0]; return true; }
      function byte() { return more() ? b[pos++] : 0; }
      function word() { var x = byte(); return x | byte() << 8; }
      while (out.length < total && more()) {
        var count = word(), flags = byte(), runs = flags & 8 ? word() : 0, extra = flags & 4 ? word() | word() << 16 : 0, wide = flags & 1, s = '';
        while (count > 0) {
          if (pos >= parts[i][1]) { if (!more()) break; wide = byte() & 1; }
          s += String.fromCharCode(wide ? word() : byte());
          count--;
        }
        for (var skip = runs * 4 + extra; skip > 0; skip--) byte();
        out.push(s);
      }
      return out;
    }

    function cells(start) {
      var rows = [], depth = 0, wait = null;
      for (var p = start; p + 4 <= b.length;) {
        var type = u16(p), len = u16(p + 2), at = p + 4;
        p += 4 + len;
        if (type === 0x809) depth++;
        else if (type === 0x0A) { if (--depth <= 0) break; }
        if (depth !== 1) continue;
        if (type === 0x203) put(at, number(v.getFloat64(at + 6, true), u16(at + 4)));
        else if (type === 0x27E) put(at, number(rk(u32(at + 6)), u16(at + 4)));
        else if (type === 0xBD) for (var i = 0; i < (len - 6) / 6; i++) set(u16(at), u16(at + 2) + i, number(rk(u32(at + 6 + i * 6)), u16(at + 4 + i * 6)));
        else if (type === 0xFD) put(at, strings[u32(at + 6)] || '');
        else if (type === 0x204 || type === 0xD6) put(at, text(at + 8, u16(at + 6), b[at + 8]));
        else if (type === 0x205) put(at, b[at + 7] ? '' : b[at + 6] ? 'TRUE' : 'FALSE');
        else if (type === 0x06) {
          if (u16(at + 12) !== 0xFFFF) put(at, number(v.getFloat64(at + 6, true), u16(at + 4)));
          else if (b[at + 6] === 0) wait = [u16(at), u16(at + 2)];
          else if (b[at + 6] === 1) put(at, b[at + 8] ? 'TRUE' : 'FALSE');
        } else if (type === 0x207 && wait) { set(wait[0], wait[1], text(at + 2, u16(at), b[at + 2])); wait = null; }
      }
      return even(rows);

      function put(at, x) { set(u16(at), u16(at + 2), x); }
      function set(r, c, x) {
        while (rows.length <= r) rows.push([]);
        while (rows[r].length < c) rows[r].push('');
        rows[r][c] = x;
      }
    }
    function number(x, format) { return kinds[format] ? dateText(x, kinds[format], shift) : plain(x); }
    // A short form of a number: 30 bits, perhaps to be divided by 100.
    function rk(n) {
      var x;
      if (n & 2) x = n >> 2;
      else { var d = new DataView(new ArrayBuffer(8)); d.setUint32(4, (n & 0xFFFFFFFC) >>> 0, true); x = d.getFloat64(0, true); }
      return n & 1 ? x / 100 : x;
    }
  }

  function htmlRows(html) {
    var out = [];
    html.replace(/<(script|style)[\s\S]*?<\/\1>/gi, '').replace(/<tr[\s>][\s\S]*?(?=<tr[\s>]|<\/table|$)/gi, function (row) {
      var cells = [];
      row.replace(/<t[dh](?=[\s>])[^>]*>([\s\S]*?)(?=<t[dh][\s>]|<\/t[dhr]|$)/gi, function (all, body) {
        cells.push(unescape(body.replace(/<br\s*\/?>/gi, ' ').replace(/<[^>]*>/g, '')).replace(/\s+/g, ' ').trim());
        return '';
      });
      if (cells.length) out.push(cells);
      return '';
    });
    return out;
  }

  return { read: read, addColumns: addColumns, inflate: inflate };
})();

if (typeof module !== 'undefined' && module.exports) module.exports = Excel;
