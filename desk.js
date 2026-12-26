/*
 * The work behind the page: opens files, runs the check, repairs, and hands back only what a
 * screen needs to show. The page runs it on a background thread so that a phone never freezes.
 * The command line and the Claude connector use it directly.
 *
 *   const desk = Desk(Clock, Excel);
 *   await desk.open([{ name: 'sales.csv', data: arrayBuffer }]);
 *   desk.look({ zone: 'America/New_York' });   // what was found, as plain data
 *   await desk.save({ tag: 'repaired' });      // [{ filename, data, book }]
 *
 * open() fails with { problem, name }: 'old', 'locked', 'tooOld', 'unread' or 'empty'.
 */
var Desk = function (Clock, Excel) {
  'use strict';
  var source = null;      // { table } or { files }, and { name }
  var base = null;        // the last check, kept while the question stays the same
  var last = null;        // what the last look() decided: { outs, fixed, choices, exact }

  /* ---------- opening ---------- */

  async function open(list) {
    var all = [];
    for (var i = 0; i < list.length; i++) {
      var f = list[i], b = new Uint8Array(f.data), text = new TextDecoder(b[0] === 0xFF && b[1] === 0xFE ? 'utf-16le' : 'utf-8');
      var book = b[0] === 0x50 && b[1] === 0x4B || b[0] === 0xD0 && b[1] === 0xCF;
      try {
        var words = book ? '' : text.decode(b);
        if (!book && !(/\.xls$/i.test(f.name) && /<table[\s>]/i.test(words))) {
          if (!words.trim()) return { problem: 'empty', name: f.name };
          all.push(Object.assign({ name: f.name }, fromJson(words) || Clock.readTable(words)));
          continue;
        }
        var sheets = (await Excel.read(f.data)).filter(function (s) { return s.rows.length; });
        var timed = sheets.filter(function (s) { return Clock.timeColumns(s).length; });
        (timed.length ? timed : sheets.slice(0, 1)).forEach(function (s) {
          all.push({ name: timed.length > 1 ? f.name + ' · ' + s.name : f.name, rows: s.rows, delim: ',', source: s.path ? { data: f.data, path: s.path } : null });
        });
        if (!sheets.length) return { problem: 'empty', name: f.name };
      } catch (e) {
        return { problem: { old: 'old', locked: 'locked', unsupported: 'tooOld' }[e.message] || 'unread', name: f.name };
      }
    }
    var names = {};
    all.forEach(function (f) { names[f.name] = 1; });
    if (Object.keys(names).length < all.length) all.forEach(function (f, i) { f.name = (i + 1) + '. ' + f.name; });
    var withTimes = all.filter(function (f) { return Clock.timeColumns(f).length; });
    if (withTimes.length > 1) return take({ files: all, name: all.map(function (f) { return f.name; }).join(' + ') });
    return take({ table: withTimes[0] || all[0], name: (withTimes[0] || all[0]).name });
  }
  function text(words, name) { return take({ table: fromJson(words) || Clock.readTable(words), name: name || '' }); }
  function rows(list, name) { return take({ table: { rows: list, delim: '\t' }, name: name || '' }); }
  function take(what) { source = what; base = last = null; return { ok: true, name: what.name }; }

  /** Records in JSON, one list or one record to a line, become a table. Anything else gives null. */
  function fromJson(words) {
    var start = words.replace(/^\uFEFF/, '').trimStart(), data;
    if (start[0] !== '[' && start[0] !== '{') return null;
    try { data = JSON.parse(start); } catch (e) {
      try { data = start.trim().split(/\r?\n/).map(function (l) { return JSON.parse(l); }); } catch (e2) { return null; }
    }
    if (!Array.isArray(data)) data = Object.keys(data).map(function (k) { return data[k]; }).filter(Array.isArray).sort(function (a, b) { return b.length - a.length; })[0];
    if (!data || !data.length) return null;
    var show = function (v) { return v === null || v === undefined ? '' : typeof v === 'object' ? JSON.stringify(v) : String(v); };
    if (data.every(Array.isArray)) return { rows: data.map(function (r) { return r.map(show); }), delim: ',' };
    var names = [], known = {}, flat = data.map(function (x) {
      var out = {};
      (function walk(o, before, deep) {
        Object.keys(o || {}).forEach(function (k) {
          var v = o[k], name = before + k;
          if (v && typeof v === 'object' && !Array.isArray(v) && deep < 3) return walk(v, name + '.', deep + 1);
          if (!known['_' + name]) { known['_' + name] = 1; names.push(name); }
          out[name] = show(v);
        });
      })(x, '', 0);
      return out;
    });
    return names.length ? { rows: [names].concat(flat.map(function (o) { return names.map(function (k) { return o[k] === undefined ? '' : o[k]; }); })), delim: ',' } : null;
  }

  /* ---------- looking ---------- */

  function check(ask) {
    var key = [ask.col, ask.order, ask.chosen].join('|'), city = ask.chosen == null ? ask.zone || ask.hint || '' : '';
    // A clear sign does not depend on the city, so a new city needs no new check.
    if (base && base.key === key && (base.city === city || base.result.verdict === 'blocks' && !base.result.unsure)) return base.result;
    var table = source.files ? Clock.joinFiles(source.files, { order: ask.order || undefined }) : source.table;
    var result = Clock.analyse(table, { col: ask.col == null ? undefined : ask.col, order: !source.files && ask.order || undefined, city: city || undefined });
    if (table.pieces && result.column) {
      Object.assign(result.column, { orderUnsure: table.orderUnsure, late: table.late });
      if (result.files) result.files.list.forEach(function (f) { f.label = placeOf(result, f.rowList); });
    }
    // Found again by what it is, since its place in the list can change between checks.
    var which = ask.chosen == null || !result.files ? -1 : result.files.list.findIndex(function (f) { return keyOf(f) === ask.chosen; });
    if (which >= 0) result = Clock.choose(result, which);
    result.blocks.forEach(function (b) { b.margin = b.seen ? 0 : Math.max(5, b.early[1] - b.early[0], b.late[1] - b.late[0]); });
    base = { key: key, city: city, result: result };
    return result;
  }
  function keyOf(f) { return [f.first, f.last, f.rows].join('_'); }

  /** Rows of a joined table, named by the files they came from: { names } or { name, first, last }. */
  function placeOf(result, list) {
    var t = result.table, first = t.index[list[0]], end = t.index[list[list.length - 1]], seen = {}, all = {};
    list.forEach(function (r) { seen[t.index[r][0]] = (seen[t.index[r][0]] || 0) + 1; });
    result.at.forEach(function (r) { all[t.index[r][0]] = (all[t.index[r][0]] || 0) + 1; });
    var inside = Object.keys(seen), names = inside.map(function (p) { return t.pieces[p].name; });
    if (inside.length > 1 || seen[inside[0]] >= all[inside[0]]) return { names: names };
    return { name: names[0], first: first[1] + 1, last: end[1] + 1 };
  }

  /**
   * ask: { zone, hint, col, order, picks, hours, edges, marks, whole ('', 'utc', 'winter'), chosen, also, tag, tagCity, untitled }
   * Everything is optional. Gives plain data: no rows of the table except the few to show.
   */
  function look(ask) {
    ask = Object.assign({ picks: [], hours: [], edges: [], marks: true, whole: '' }, ask);
    var result = check(ask), table = result.table, col = result.column, at = result.at, zone = ask.zone || '';
    var view = { verdict: result.verdict, name: source.name, files: table.pieces ? table.pieces.length : 0, rows: table.rows.length, columns: (table.pieces ? [] : result.columns).map(function (c) { return { id: c.id, name: c.name, col: c.col }; }),
      skipped: table.skipped || [], blocks: [], fileList: [], others: [], outs: [], changed: 0, small: Clock.LIMITS.minRows };
    if (!at) { last = null; return view; }
    var bad = result.verdict === 'blocks', mine = result.chosen != null;
    var moves = !!zone && at.some(function (r) { return Clock.offsetAt(zone, col.wall[r]); });
    var summer = !!zone && !bad && Clock.movesClocks(result, zone);
    var whole = !bad && zone && (ask.whole === 'utc' && moves || ask.whole === 'winter' && summer) ? ask.whole : '';
    var exact = { marks: zone && result.marks && ask.marks ? zone : '', whole: whole ? zone : '', from: whole };
    // Borders that were moved and then taken back need the first guess again.
    if (result.blocks.some(function (b, i) { return b.moved && !ask.edges[i]; })) { base = null; result = check(ask); at = result.at; col = result.column; table = result.table; }
    result.blocks.forEach(function (b, i) { if (ask.edges[i] && (ask.edges[i][0] !== b.first || ask.edges[i][1] !== b.last)) b.moved = Clock.setEdges(result, b, ask.edges[i][0], ask.edges[i][1]) || b.moved; });

    var choices = result.blocks.map(function (b, i) {
      if (+ask.hours[i]) return { hours: +ask.hours[i] };
      if (!zone) return null;
      if (mine) return ask.picks[i] === 'block' ? { from: 'utc', zone: zone, side: 'block' } : null;
      var fit = Clock.utcFit(result, b, zone).fits, side = fit === 'block' ? 'block' : fit && ask.picks[i];
      return side ? { from: 'utc', zone: zone, side: side } : null;
    });
    var wanted = choices.some(Boolean) || !bad && !!(exact.marks || exact.whole), ready = wanted && (!col.orderUnsure || !!ask.order);
    // A column that had zone marks loses them, so its new heading says whose clock it is on.
    var tag = (exact.marks || exact.whole) && ask.tagCity || ask.tag;
    var options = Object.assign({ tag: tag, untitled: ask.untitled, also: ask.also }, exact);
    var fixed = ready ? Clock.repair(result, choices, tag, ask.untitled, exact) : null;
    last = { result: result, choices: choices, options: options, ready: ready, outs: null };

    var rowName = function (r) { return table.index ? table.index[r][1] + 1 : r + 1; };
    var show = function (r) { return { row: rowName(r), now: Clock.textAt(table, col, r), after: fixed ? fixed.cells[r] : '' }; };
    Object.assign(view, {
      col: col.id, colName: col.name, colIndex: col.col, twoColumns: col.date !== undefined, orderUnsure: !!col.orderUnsure, orderMixed: !!col.orderMixed, late: col.late || 0,
      timed: at.length + result.zoned, plain: at.length, zoned: result.zoned, blank: result.blank, unread: result.unread, alone: !!result.alone,
      unsure: !!result.unsure, why: result.why || '', chosen: mine, marks: result.marks ? { rows: result.marks.rows, plain: result.marks.plain, names: result.marks.names, mixed: result.marks.mixed } : null,
      wanted: wanted, ready: ready, changed: fixed ? fixed.changed : 0, moves: moves, summer: summer, whole: whole, exactMarks: !!exact.marks,
      rest: result.rest ? { n: result.rest.n, counts: result.rest.counts, quiet: quietFrom(result.rest.profile) } : null,
      others: wanted || bad ? Clock.otherTimes(result) : []
    });
    view.blocks = result.blocks.map(function (b, i) {
      var fit = zone && !+ask.hours[i] ? Clock.utcFit(result, b, zone) : null, c = choices[i], list = [], j;
      for (j = c && c.side === 'rest' ? 0 : b.from; list.length < 4 && j < at.length; j++) if (!(c && c.side === 'rest') || !result.flagged[j]) list.push(at[j]);
      return { first: b.first, last: b.last, rows: b.rows, label: table.pieces && !mine ? placeOf(result, at.slice(b.from, b.to)) : b.label, scattered: !!b.scattered, seen: b.seen !== false, margin: b.margin || 0,
        why: b.why || '', firm: !!b.firm, range: mine ? null : Clock.range(b), counts: b.counts, fit: fit && { fits: fit.fits, min: fit.min, max: fit.max }, choice: c && { hours: c.hours || 0, side: c.side || 'block' },
        moved: c ? movedCounts(result, b, c) : null, sample: list.map(show), total: c && c.side === 'rest' ? result.rest.n : b.rows };
    });
    if (result.files) {
      view.fileList = result.files.list.map(function (f, i) { return { key: keyOf(f), label: f.label, rows: f.rows, first: f.first, last: f.last, counts: f.counts, start: f.start, end: f.end, chosen: result.chosen === i }; });
      view.filesApart = !!(result.files.scattered || table.pieces);
    }
    if (zone && !bad) {
      var walls = at.map(function (r) { return col.wall[r]; });
      if (walls.length) view.day = { city: Clock.dayOfWork(walls), utc: Clock.dayOfWork(walls.map(function (w) { return w + Clock.offsetAt(zone, w) * 6e4; })) };
      if (summer) { var never = Clock.neverWas(result, zone); view.never = never.length ? { n: never.length, row: rowName(never[0]), cell: Clock.textAt(table, col, never[0]) } : null; }
    }
    if (fixed) {
      var before = hoursOf(col.wall, result), after = hoursOf(fixed.walls, result);
      var partBefore = new Array(24).fill(0), partAfter = new Array(24).fill(0);   // only the rows that change
      col.wall.forEach(function (w, r) { if (r !== col.head && w === w && fixed.cells[r] !== Clock.textAt(table, col, r)) { partBefore[Clock.hourOf(w)]++; partAfter[Clock.hourOf(fixed.walls[r])]++; } });
      view.hours = { before: before, after: after, partBefore: partBefore, partAfter: partAfter, peakBefore: peak(before), peakAfter: peak(after), otherDay: otherDay(col.wall, fixed.walls) };
      view.sample = moved(result, fixed).slice(0, 4).map(show);
      outsNow().forEach(function (o) { view.outs.push({ name: o.name, changed: o.changed, columns: o.columns.length }); });
    }
    view.preview = previewOf(result, fixed, rowName);
    var beside = Clock.nearby(result);
    view.twice = { n: beside.twice.length, rows: beside.twice.slice(0, 3).map(rowName) };
    view.missing = { n: beside.missing.length, days: beside.missing.slice(0, 5).map(function (d) { return new Date(d).toISOString().slice(0, 10); }) };
    view.heads = (table.pieces || [{ table: table, column: col }]).map(function (p) { return p.column.head < 0 ? '' : p.table.rows[p.column.head].join('|'); }).join('||').slice(0, 2000);
    return view;
  }
  function outsNow() {
    if (!last || !last.ready) return [];
    return last.outs || (last.outs = Clock.repairAll(last.result, last.choices, last.options));
  }
  function moved(result, fixed) {
    var out = [], w = result.column.wall;
    for (var r = 0; r < w.length && out.length < 4; r++) if (w[r] === w[r] && fixed.walls[r] !== w[r] || r !== result.column.head && fixed.cells[r] !== Clock.textAt(result.table, result.column, r)) out.push(r);
    return out;
  }
  function movedCounts(result, b, c) {
    var out = new Array(24).fill(0), at = result.at, rest = c.side === 'rest', wall = result.column.wall;
    for (var i = rest ? 0 : b.from; i < (rest ? at.length : b.to); i++) {
      if (rest && result.flagged[i]) continue;
      var w = wall[at[i]];
      out[Clock.hourOf(c.zone ? w + Clock.offsetAt(c.zone, w) * 6e4 : w - c.hours * 36e5)]++;
    }
    return out;
  }
  function hoursOf(wall, result) {
    var out = new Array(24).fill(0);
    result.at.concat(result.marks ? result.marks.list : []).forEach(function (r) { out[Clock.hourOf(wall[r])]++; });
    return out;
  }
  function otherDay(a, b) {
    var n = 0;
    for (var r = 0; r < a.length; r++) if (a[r] === a[r] && Math.floor(a[r] / 864e5) !== Math.floor(b[r] / 864e5)) n++;
    return n;
  }
  function peak(c) { return c.indexOf(Math.max.apply(null, c)); }
  function quietFrom(p) {
    var best = 0, sum = function (h) { return [0, 1, 2, 3, 4, 5].reduce(function (s, k) { return s + p[(h + k) % 24]; }, 0); };
    for (var h = 1; h < 24; h++) if (sum(h) < sum(best)) best = h;
    return best;
  }

  /** A piece of the person's own table around the first wrong row: two rows that are fine, then four that are not. */
  function previewOf(result, fixed, rowName) {
    var table = result.table, col = result.column, b = result.blocks[0], at = result.at, odd = {}, list = [], i;
    if (b) for (i = b.from; i < b.to; i++) odd[at[i]] = 1;
    else if (result.marks) result.marks.list.forEach(function (r) { odd[r] = 1; });
    if (b && !b.scattered) { for (i = Math.max(0, b.from - 2); i < Math.min(at.length, b.from + 4); i++) list.push(at[i]); if (b.from < 2) for (i = b.to; i < Math.min(at.length, b.to + 2); i++) list.push(at[i]); }
    else {
      var fine = at.filter(function (r) { return !odd[r]; }).slice(0, 2), off = Object.keys(odd).slice(0, 4).map(Number);
      list = fine.concat(off).sort(function (x, y) { return x - y; });
      if (!off.length) list = at.slice(0, 5);
    }
    var width = Math.min(8, table.rows[list[0] || 0] ? table.rows[list[0] || 0].length : 0), cols = [];
    // The time, what stands before it, and what stands after it: three or four columns fit a phone.
    if (col.col < width) cols.push(col.col);
    if (col.date !== undefined && col.date < width) cols.push(col.date);
    for (i = 0; i < width && cols.length < 3; i++) if (cols.indexOf(i) < 0) cols.push(i);
    if (cols.indexOf(col.col) < 0) cols.push(col.col);
    cols.sort(function (x, y) { return x - y; });
    var cut = function (v) { v = String(v == null ? '' : v); return v.length > 40 ? v.slice(0, 39) + '…' : v; };
    return { head: col.head < 0 ? null : cols.map(function (c) { return cut(table.rows[col.head][c]); }), time: cols.indexOf(col.col),
      rows: list.map(function (r) { return { row: rowName(r), odd: !!odd[r], cells: cols.map(function (c) { return cut(table.rows[r][c]); }), after: fixed && fixed.cells[r] !== Clock.textAt(table, col, r) ? cut(fixed.cells[r]) : '' }; }) };
  }

  /* ---------- taking it away ---------- */

  function copy(i) {
    var o = outsNow()[i || 0], cols = o.columns;
    return { text: cols[0].cells.map(function (c, r) { return cols.map(function (x) { return x.cells[r]; }).join('\t'); }).join('\n'), rows: cols[0].cells.length, columns: cols.length };
  }
  /** One file for each file that was wrong. An .xlsx comes back as the same workbook. */
  async function save(sampleName) {
    var books = [], out = [], outs = outsNow();
    var named = function (name, ext) { return (name || source.name || sampleName || 'table').replace(/ · .*$/, '').replace(/\.(xlsx?|ods|csv|tsv|txt|jsonl?|ndjson)$/i, '').replace(/[\\/:*?"<>|]+/g, '-') + '-repaired.' + ext; };
    var plain = function (o, name) { out.push({ filename: named(name, 'csv'), type: 'text/csv', data: new TextEncoder().encode(Clock.csvOf(o)) }); };
    outs.forEach(function (o) {
      var src = o.table.source;
      if (!src) return plain(o, o.name);
      var b = books.filter(function (x) { return x.data === src.data; })[0];
      if (!b) books.push(b = { data: src.data, name: o.name || source.name, jobs: [], outs: [] });
      b.outs.push(o);
      b.jobs.push({ path: src.path, columns: o.columns.map(function (c) { return { like: c.column.col, both: c.column.date !== undefined, head: c.column.head, cells: c.cells, walls: c.walls }; }) });
    });
    for (var i = 0; i < books.length; i++) {
      try {
        out.push({ filename: named(books[i].name, 'xlsx'), book: true, type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', data: new Uint8Array(await Excel.addColumns(books[i].data, books[i].jobs)) });
      } catch (e) { books[i].outs.forEach(function (o) { plain(o, o.name.replace(/ · /, ' - ')); }); }
    }
    return out;
  }
  /** For the sidebar in Google Sheets: only the cells that change, and the old ones, to be sure nothing moved since. */
  function writes() {
    var table = last.result.table, read = function (c) { return { col: c, old: table.rows.map(function (r) { return r[c]; }) }; };
    return outsNow()[0].columns.map(function (x) {
      var c = x.column, two = c.date !== undefined, moved = [];
      x.cells.forEach(function (v, r) { if (r !== c.head && v !== (two ? '' : table.rows[r][c.col])) moved.push([r, v, x.walls[r]]); });
      return { col: c.col, date: two ? c.date : null, watch: [read(c.col)].concat(two ? [read(c.date)] : []), moved: moved, head: c.head, heading: c.head < 0 ? '' : x.cells[c.head] };
    });
  }

  return { open: open, text: text, rows: rows, look: look, copy: copy, save: save, writes: writes };
};

if (typeof module !== 'undefined' && module.exports) module.exports = Desk;
