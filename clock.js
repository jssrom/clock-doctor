/*
 * ClockDoctor engine.
 *
 * Finds a run of rows in a table whose times were written in another time zone,
 * using only the daily rhythm of people: quiet at night, busy by day.
 *
 * It never decides a repair by itself. `analyse` only reports. `utcFit` needs the
 * person's answer to one question (where were the other rows recorded?), and
 * `repair` only does what it is told.
 *
 * Plain script, no dependencies: runs in a page, in Node, and in Apps Script.
 *
 * Words used below
 *   wall time  what the cell says, held as milliseconds as if it were UTC
 *   shift k    how many hours the block runs ahead of the other rows (minus = behind)
 *   profile    share of rows in each hour of the day, smoothed
 */
var Clock = (function () {
  'use strict';

  var HOUR = 3600000, DAY = 24 * HOUR;

  /* Every tuned number lives here. test/measure.js shows what they give. */
  var LIMITS = {
    minRows: 300,      // fewer timed rows than this: no verdict
    minPart: 150,      // smallest block, and smallest remainder, that can be judged
    maxShare: 0.55,    // of two near-equal halves either may be the odd one, so a little over half
    maxCuts: 500,      // more natural borders than this is noise, not pasted files
    pairCuts: 80,      // up to this many, neighbouring files are also tried together
    quietShare: 0.16,  // the quietest 6 hours must hold less than this, or there is no night
    minShift: 3,       // hours; closer than this, rhythm cannot see it
    minGain: 0.10,     // how much better, per row, the block must fit once moved
    maxLeft: 0.20,     // how badly the moved block may still fit
    maxLeftShare: 0.28,// the same, as a share of how badly it fitted before
    near: 0.10,        // when looking: shifts this share of the gain below the best tie with it
    wide: 0.25,        // when answering: the same, wider, because the true gap must be inside
    sideGap: 0.30,     // near 12 hours: both sides fit unless one is this share worse
    strict: 0.7,       // for groups of mixed rows: how much less misfit is forgiven
    alike: 0.06,       // the other groups may differ this much from each other
    overlap: 0.35,     // share of the day the odd group must have in common with the others
    minHint: 2,        // with the city known: the least shift, gain and misfit for a weak sign
    hintGain: 0.06,
    hintLeft: 0.35,
    looseGain: 0.12,   // stricter minGain when the borders are guessed, not seen
    maxBlocks: 400,
    fewDays: 4,        // rows over fewer days than this: the edges of a day can pass for a shift
    looseDays: 8,      // the same where borders are guessed, since the guess will pick the worst edges
    looseShare: 0.02,  // and there a part must be this share of the table: a long table always has odd stretches
    patchy: 4          // and there a run must differ this many times more than other runs of its length
  };

  /* ---------- reading a table ---------- */

  function splitLine(text, delim) {
    // Whole-text CSV reader: quotes may hold delimiters, quotes and line breaks.
    var rows = [], row = [], cell = '', quoted = false, i = 0, n = text.length, c;
    while (i < n) {
      c = text[i];
      if (quoted) {
        if (c === '"') {
          if (text[i + 1] === '"') { cell += '"'; i++; } else quoted = false;
        } else cell += c;
      } else if (c === '"' && cell === '') quoted = true;
      else if (c === delim) { row.push(cell); cell = ''; }
      else if (c === '\n' || c === '\r') {
        if (c === '\r' && text[i + 1] === '\n') i++;
        row.push(cell); rows.push(row); row = []; cell = '';
      } else cell += c;
      i++;
    }
    if (cell !== '' || row.length) { row.push(cell); rows.push(row); }
    return rows;
  }

  function pickDelimiter(text) {
    var lines = text.split(/\r\n|\n|\r/, 60).filter(function (l) { return l.trim(); });
    if (lines.some(function (l) { return l.indexOf('\t') >= 0; })) return '\t';
    // One pasted column: "Nov 3, 2026 5:32 PM" holds a comma that separates nothing.
    var whole = lines.filter(function (l) { return readTime(l); }).length;
    if (whole >= Math.max(1, (lines.length - 1) * 0.6)) return null;
    var best = null, most = 0;
    [',', ';', '|'].forEach(function (d) {
      var hits = lines.filter(function (l) { return l.indexOf(d) >= 0; }).length;
      var total = lines.reduce(function (s, l) { return s + l.split(d).length - 1; }, 0);
      if (hits >= lines.length * 0.8 && total > most) { most = total; best = d; }
    });
    return best;
  }

  /** Text (pasted cells or a CSV file) to { rows, delim }. Row 1 of the sheet is rows[0]. */
  function readTable(text) {
    text = String(text).replace(/^\uFEFF/, '');
    var delim = pickDelimiter(text);
    var rows = delim ? splitLine(text, delim)
      : text.split(/\r\n|\n|\r/).map(function (l) { return [l]; });
    while (rows.length && rows[rows.length - 1].every(function (c) { return !c.trim(); })) rows.pop();
    return { rows: rows, delim: delim };
  }

  /* ---------- reading and rewriting one time ---------- */

  var MONTHS = ['jan', 'feb', 'mar', 'apr', 'may', 'jun', 'jul', 'aug', 'sep', 'oct', 'nov', 'dec'];
  // Arabic month names differ by region: Gulf and Egypt, the Levant and Iraq, Algeria and Tunisia, Morocco.
  var MONTHS_AR = [
    ['يناير', 'فبراير', 'مارس', 'أبريل', 'مايو', 'يونيو', 'يوليو', 'أغسطس', 'سبتمبر', 'أكتوبر', 'نوفمبر', 'ديسمبر'],
    ['كانون الثاني', 'شباط', 'آذار', 'نيسان', 'أيار', 'حزيران', 'تموز', 'آب', 'أيلول', 'تشرين الأول', 'تشرين الثاني', 'كانون الأول'],
    ['جانفي', 'فيفري', 'مارس', 'أفريل', 'ماي', 'جوان', 'جويلية', 'أوت', 'سبتمبر', 'أكتوبر', 'نوفمبر', 'ديسمبر'],
    ['يناير', 'فبراير', 'مارس', 'أبريل', 'ماي', 'يونيو', 'يوليوز', 'غشت', 'شتنبر', 'أكتوبر', 'نونبر', 'دجنبر'],
    ['يناير', 'فبراير', 'مارس', 'إبريل', 'مايو', 'يونيه', 'يوليه', 'أغسطس', 'سبتمبر', 'أكتوبر', 'نوفمبر', 'ديسمبر']
  ];
  function bare(s) { return s.replace(/[أإآ]/g, 'ا'); }   // many people leave the hamza out
  var MON = '(jan(?:uary)?|feb(?:ruary)?|mar(?:ch)?|apr(?:il)?|may|june?|july?|aug(?:ust)?|sept?(?:ember)?|oct(?:ober)?|nov(?:ember)?|dec(?:ember)?|' + [].concat.apply([], MONTHS_AR).map(function (m) {
    return m.replace(/[أإآ]/g, '[أإآا]');
  }).join('|') + ')';
  var GAP = '(T|[,،]? +)';
  var TIME = [['h', '(\\d{1,2})'], ['', '(:)'], ['m', '(\\d{2})'], ['', '(:|)'], ['s', '(\\d{2}|)'],
    ['', '((?:[.,]\\d+)?)'], ['', '( *)'], ['ap', '(am|pm|a\\.m\\.|p\\.m\\.|ص|م|)'], ['', '( *)'],
    ['zone', '((?:utc|gmt)[+-]\\d{1,2}(?::?\\d{2})?|z|utc|gmt|est|edt|cdt|mst|mdt|pst|pdt|cet|cest|eet|eest|msk|jst|gst|[+-]\\d{2}(?::?\\d{2})?|)']];

  // Names that mean one thing everywhere. CST, IST, BST and AST do not, so they are not read.
  var MARKS = { Z: 0, UTC: 0, GMT: 0, EST: -300, EDT: -240, CDT: -300, MST: -420, MDT: -360, PST: -480, PDT: -420, CET: 60, CEST: 120, EET: 120, EEST: 180, MSK: 180, JST: 540, GST: 240 };
  /** Minutes ahead of UTC that the cell itself names, or null when it names nothing. */
  function markOf(t) {
    var mark = t ? part(t, 'zone').toUpperCase() : '';
    if (!mark) return null;
    if (MARKS[mark] !== undefined) return MARKS[mark];
    var m = /([+-])(\d{1,2}):?(\d{2})?$/.exec(mark);
    return (m[1] === '-' ? -1 : 1) * (+m[2] * 60 + +(m[3] || 0));
  }

  var DAYS = ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'];
  var DAYS_AR = ['الأحد', 'الاثنين', 'الثلاثاء', 'الأربعاء', 'الخميس', 'الجمعة', 'السبت'];
  var WEEKDAY = '(sun(?:day)?|mon(?:day)?|tue(?:s(?:day)?)?|wed(?:nesday)?|thu(?:r(?:s(?:day)?)?)?|fri(?:day)?|sat(?:urday)?|' +
    'ال[أا]حد|ال[إا]ثنين|الثلاثاء|ال[أا]ربعاء|الخميس|الجمعة|السبت|)';

  function shape(name, parts) {
    parts = [['', '( *)'], ['W', WEEKDAY], ['', '(\\.?[,،]? *)']].concat(parts, TIME, [['', '( *)']]);
    return {
      name: name,
      keys: parts.map(function (p) { return p[0]; }),
      re: new RegExp('^' + parts.map(function (p) { return p[1]; }).join('') + '$', 'i')
    };
  }

  // Every character sits in some group, so a cell can be rebuilt piece by piece.
  var SHAPES = [
    shape('ymd', [['Y', '(\\d{4})'], ['', '([-/.])'], ['M', '(\\d{1,2})'], ['', '([-/.])'], ['D', '(\\d{1,2})'], ['', GAP]]),
    shape('num', [['A', '(\\d{1,2})'], ['', '([-/.])'], ['B', '(\\d{1,2})'], ['', '([-/.])'], ['Y', '(\\d{4}|\\d{2})'], ['', GAP]]),
    shape('dMy', [['D', '(\\d{1,2})'], ['', '([- ]+)'], ['Mon', MON], ['', '([-,، ]+)'], ['Y', '(\\d{4}|\\d{2})'], ['', GAP]]),
    shape('Mdy', [['Mon', MON], ['', '( +)'], ['D', '(\\d{1,2})'], ['', '([,،]? +)'], ['Y', '(\\d{4})'], ['', GAP]])
  ];

  function plainDigits(s) {
    return s.replace(/[\u0660-\u0669]/g, function (c) { return String(c.charCodeAt(0) - 0x660); })
      .replace(/[\u200e\u200f\u202a-\u202e\u00a0\u202f]/g, ' ');
  }

  /** One cell to its pieces, or null when it does not hold a date and a time. */
  function readTime(cell) {
    if (cell.length > 60 || cell.length < 10) return null;
    var plain = plainDigits(cell), i, m;
    for (i = 0; i < SHAPES.length; i++) {
      m = SHAPES[i].re.exec(plain);
      if (m) return { shape: SHAPES[i], parts: m.slice(1), cell: cell };
    }
    return null;
  }

  function part(t, key) { return t.parts[t.shape.keys.indexOf(key)]; }

  function wallOf(t, order) {
    var Y = +part(t, 'Y'), M, D, h = +part(t, 'h'), mi = +part(t, 'm'), s = +(part(t, 's') || 0);
    var ap = part(t, 'ap').toLowerCase();
    if (Y < 100) Y += 2000;
    if (t.shape.name === 'num') {
      M = +part(t, order === 'mdy' ? 'A' : 'B');
      D = +part(t, order === 'mdy' ? 'B' : 'A');
    } else {
      D = +part(t, 'D');
      M = t.shape.name === 'ymd' ? +part(t, 'M') : monthOf(part(t, 'Mon'));
    }
    if (ap) {
      if (h < 1 || h > 12) return NaN;
      h = h % 12 + (ap[0] === 'p' || ap[0] === 'م' ? 12 : 0);
    }
    if (M < 1 || M > 12 || D < 1 || D > 31 || h > 23 || mi > 59 || s > 59) return NaN;
    var ms = Date.UTC(Y, M - 1, D, h, mi, s);
    return new Date(ms).getUTCDate() === D ? ms : NaN;
  }

  function monthOf(name) {
    var m = MONTHS.indexOf(name.slice(0, 3).toLowerCase()) + 1;
    for (var i = 0; !m && i < MONTHS_AR.length; i++) m = MONTHS_AR[i].map(bare).indexOf(bare(name)) + 1;
    return m;
  }

  /** The same cell, in the same style, at another wall time. */
  function writeTime(t, wall, order, padded, bareTime) {
    var d = new Date(wall), h = d.getUTCHours(), at = 0;
    var ap = part(t, 'ap'), arabic = /[\u0660-\u0669]/.test(t.cell);
    var mon = d.getUTCMonth() + 1, day = d.getUTCDate();
    var text = t.shape.keys.map(function (key, i) {
      var old = t.cell.substr(at, t.parts[i].length), v = null;
      at += t.parts[i].length;
      if (bareTime && key === 'zone') return '';   // the time is on the city's own clock now
      if (!key || !old) return old;
      if (key === 'W') return dayLike(old, d.getUTCDay());
      if (key === 'Y') v = old.length === 2 ? pad(d.getUTCFullYear() % 100) : String(d.getUTCFullYear());
      else if (key === 'M') v = num(mon, 'M');
      else if (key === 'D') v = num(day, 'D');
      else if (key === 'A') v = num(order === 'mdy' ? mon : day, 'A');
      else if (key === 'B') v = num(order === 'mdy' ? day : mon, 'B');
      else if (key === 'h') v = num(ap ? (h % 12 || 12) : h, 'h');
      else if (key === 'm') v = pad(d.getUTCMinutes());
      else if (key === 's') v = pad(d.getUTCSeconds());
      else if (key === 'Mon') return monthLike(old, mon, padded);
      else if (key === 'ap') return halfLike(old, h >= 12);
      if (v === null) return old;
      return arabic ? v.replace(/\d/g, function (c) { return String.fromCharCode(0x660 + +c); }) : v;
    }).join('');
    return bareTime ? text.replace(/\s+$/, '') : text;
    function num(v, key) { return padded[t.shape.name + key] ? pad(v) : String(v); }
  }

  function pad(n) { return (n < 10 ? '0' : '') + n; }

  var LONG = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'];
  function monthLike(old, mon, style) {
    if (/[\u0600-\u06ff]/.test(old)) {
      var ar = MONTHS_AR[style.region || 0][mon - 1];
      return style.bare ? bare(ar) : ar;
    }
    var name = LONG[mon - 1];
    if (old.length <= 4 && old.toLowerCase() !== 'june' && old.toLowerCase() !== 'july') name = name.slice(0, 3);
    if (old === old.toUpperCase()) return name.toUpperCase();
    return old === old.toLowerCase() ? name.toLowerCase() : name;
  }
  function dayLike(old, day) {
    if (/[\u0600-\u06ff]/.test(old)) return DAYS_AR[day];
    var name = /day$/i.test(old) ? DAYS[day] : DAYS[day].slice(0, 3);
    return old === old.toUpperCase() ? name.toUpperCase() : old === old.toLowerCase() ? name.toLowerCase() : name;
  }
  function halfLike(old, pm) {
    if (old === 'ص' || old === 'م') return pm ? 'م' : 'ص';
    return old.replace(/^[ap]/i, function (c) {
      var v = pm ? 'p' : 'a';
      return c === c.toUpperCase() ? v.toUpperCase() : v;
    });
  }

  /* ---------- finding the time column ---------- */

  /**
   * Where the times are, best first: [{ id, col, date, name, count }].
   * `col` is the column with the time. `date` is set when the date sits in another column,
   * as in most attendance exports; the two are then read as one cell.
   */
  function timeColumns(table) {
    var rows = table.rows, width = 0, both = [], dates = [], times = [], out, c, r, step = Math.max(1, Math.floor(rows.length / 400));
    rows.forEach(function (row) { if (row.length > width) width = row.length; });
    for (c = 0; c < width; c++) {
      var full = 0, hit = 0, day = 0, clock = 0, seen = {}, top = 0, t;
      for (r = 0; r < rows.length; r += step) {
        var cell = rows[r][c];
        if (cell === undefined || !cell.trim()) continue;
        full++;
        if ((t = readTime(cell))) hit++;
        else if (readTime(cell.trim() + ' 00:00')) { day++; continue; }
        else if (/:/.test(cell) && (t = readTime('2026-01-01 ' + cell.trim()))) clock++;
        else continue;
        var at = ['h', 'm', 's', 'ap'].map(function (key) { return part(t, key); }).join(':');
        seen[at] = (seen[at] || 0) + 1;
        top = Math.max(top, seen[at]);
      }
      var most = Math.max(hit, day, clock);
      if (most && most >= (full - 1) * 0.6) (most === hit ? both : most === day ? dates : times).push({ id: String(c), col: c, count: most, same: most > 20 && top > most * 0.9 });
    }
    out = both;
    times.forEach(function (t) {
      // The date that belongs to a time is the closest one on its left, or else on its right.
      var left = dates.filter(function (d) { return d.col < t.col; }), d = left.length ? left[left.length - 1] : dates[0];
      if (d) out.push({ id: d.col + '+' + t.col, col: t.col, date: d.col, count: Math.min(t.count, d.count), same: t.same });
    });
    out.forEach(function (x) {
      if (x.date !== undefined) x.chain = out.filter(function (y) { return y.date === x.date && y.col < x.col; }).map(function (y) { return y.col; });
    });
    // A full repaired column of ours is the one to trust, so it goes before the old one.
    out.forEach(function (x) {
      x.name = headerOf(table, x);
      x.ours = /\((repaired|مصحَّح)([,،].*)?\)\s*$/.test(x.name);
    });
    // "Duration: 1:33:00" beside a date is a length, not a time of day.
    out = out.filter(function (x) { return x.date === undefined || !/\b(duration|elapsed|length|runtime)\b|مدة/i.test(x.name); });
    return out.sort(function (a, b) {
      // One and the same time in every row (00:00, 23:59:59) means that only the date is real.
      return a.same - b.same || b.count - a.count || b.ours - a.ours || (a.date !== undefined) - (b.date !== undefined) || a.col - b.col;
    });
  }

  /** The text that holds the time: one cell, or a date cell and a time cell read as one. */
  function textAt(table, where, r) {
    var row = table.rows[r], time = row[where.col] || '';
    if (where.date === undefined) return time;
    var date = row[where.date] || '';
    return date.trim() && time.trim() ? date.trim() + ' ' + time.trim() : '';
  }

  function headerRow(table, where) {
    var first = 0, r;
    while (first < table.rows.length && !readTime(textAt(table, where, first))) first++;
    // The first rows of data may hold no time ("NA", or a year the page cannot read), so look above them.
    for (r = first - 1; r >= 0; r--) {
      var cell = (table.rows[r][where.col] || '').trim();
      if (/[a-z\u00c0-\uffff]/i.test(cell) && !/^[-+]?\d/.test(cell) && !/^(n\/?a|nan|nat|null|nil|none|unknown)$/i.test(cell)) return r;
    }
    return first < 30 ? first - 1 : -1;
  }
  function headerOf(table, where) {
    var r = headerRow(table, where);
    return r >= 0 ? (table.rows[r][where.col] || '').trim() : '';
  }

  /** Read one column into wall times, settling day/month order from the data. */
  function readColumn(table, where, order) {
    var head = headerRow(table, where), cells = [], padded = {}, arabic = [], late = 0, r, t;
    var aBig = 0, bBig = 0, nums = 0, zoned = 0, unread = 0;
    for (r = 0; r < table.rows.length; r++) {
      var raw = textAt(table, where, r);
      t = r > head ? readTime(raw) : null;
      if (t) {
        if (/[\u0600-\u06ff]/.test(part(t, 'Mon') || '')) arabic.push(part(t, 'Mon'));
        t.shape.keys.forEach(function (key, i) {
          if (!/^[MDABh]$/.test(key)) return;
          var id = t.shape.name + key;
          if (padded[id] === undefined) padded[id] = true;
          if (t.parts[i].length === 1) padded[id] = false;
        });
        if (t.shape.name === 'num') {
          nums++;
          if (+part(t, 'A') > 12) aBig++;
          if (+part(t, 'B') > 12) bBig++;
        }
        if (part(t, 'zone')) zoned++;
      } else if (r > head && raw.trim()) unread++;
      cells.push(t);
    }
    if (arabic.length) {
      // The region whose names fit most cells, and whether they are written with the hamza.
      var fits = MONTHS_AR.map(function (names) { return arabic.filter(function (m) { return names.map(bare).indexOf(bare(m)) >= 0; }).length; });
      padded.region = fits.indexOf(Math.max.apply(null, fits));
      padded.bare = !arabic.some(function (m) { return /[أإآ]/.test(m); }) && arabic.some(function (m) { return !MONTHS_AR.some(function (names) { return names.indexOf(m) >= 0; }); });
    }
    var unsure = nums > 0 && !aBig && !bBig;
    if (!order) {
      if (unsure) order = span(cells, 'mdy') < span(cells, 'dmy') ? 'mdy' : 'dmy';
      else order = bBig > aBig ? 'mdy' : 'dmy';
    }
    var wall = cells.map(function (x) { return x ? wallOf(x, order) : NaN; });
    if (where.chain && where.chain.length) wall.forEach(function (w, r) {
      var days = w === w ? nightsBefore(table.rows[r], where) : 0;
      if (days) { wall[r] += days * DAY; late++; }
    });
    return { id: where.id, col: where.col, date: where.date, head: head, name: headerOf(table, where), cells: cells, wall: wall, order: order,
      orderUnsure: unsure, orderMixed: aBig > 0 && bBig > 0, padded: padded, zoned: zoned, unread: unread, late: late };
  }

  /**
   * One date for "in" and "out": an out at 06:00 after an in at 22:00 is on the next day.
   * Only a shift of up to 12 hours counts, so that columns in another order are left alone.
   */
  function nightsBefore(row, where) {
    var days = 0, last = null;
    where.chain.concat(where.col).forEach(function (c) {
      var t = readTime('2026-01-01 ' + (row[c] || '').trim()), at = t ? wallOf(t, 'dmy') % DAY : NaN;
      if (at !== at) return;
      if (last !== null && at < last && at + DAY - last <= 12 * HOUR) days++;
      last = at;
    });
    return days;
  }
  function span(cells, order) {
    var lo = Infinity, hi = -Infinity;
    cells.forEach(function (t) {
      var w = t ? wallOf(t, order) : NaN;
      if (w < lo) lo = w;
      if (w > hi) hi = w;
    });
    return hi - lo;
  }

  /* ---------- natural borders between pasted files ---------- */

  /**
   * Rows (as positions in `at`) where one file likely ends and the next begins:
   * the clock jumps back, a label column changes, or the way of writing times changes.
   */
  function findCuts(table, column, at) {
    var n = at.length, most = Math.min(400, Math.max(40, n / 100)), wall = column.wall, cuts = {}, i, up = 0, down = 0, d;
    var lo = Infinity, hi = -Infinity;
    for (i = 0; i < n; i++) { lo = Math.min(lo, wall[at[i]]); hi = Math.max(hi, wall[at[i]]); }
    for (i = 1; i < n; i++) { d = wall[at[i]] - wall[at[i - 1]]; if (d > 0) up++; else if (d < 0) down++; }
    if (Math.min(up, down) <= 0.12 * (up + down)) {
      var sign = up >= down ? 1 : -1, jump = Math.max(16 * HOUR, (hi - lo) * 0.05);
      take(function (a, b) { return (wall[b] - wall[a]) * sign < -jump; });
    }
    take(function (a, b) { return style(a) !== style(b); });
    var width = 0;
    at.forEach(function (r) { width = Math.max(width, table.rows[r].length); });
    for (var c = 0; c < width; c++) if (c !== column.col && c !== column.date) labelCuts(c);
    return Object.keys(cuts).map(Number).sort(function (a, b) { return a - b; });

    function style(r) {
      var t = column.cells[r];
      return t.shape.name + (part(t, 's') ? 's' : '') + (part(t, 'ap') ? 'p' : '') + (/T/.test(t.cell) ? 'T' : '');
    }
    function labelCuts(c) {
      var seen = {}, kinds = 0;
      for (var j = 0; j < n; j++) {
        var v = table.rows[at[j]][c] || '';
        if (!seen['$' + v]) { seen['$' + v] = 1; if (++kinds > most) return; }
      }
      if (kinds > 1) take(function (a, b) { return (table.rows[a][c] || '') !== (table.rows[b][c] || ''); });
    }
    function take(isBorder) {
      var found = [];
      for (var j = 1; j < n; j++) if (isBorder(at[j - 1], at[j])) { found.push(j); if (found.length > most) return; }
      found.forEach(function (j) { cuts[j] = 1; });
    }
  }

  /* ---------- the rhythm ---------- */

  function hourOf(ms) { return Math.floor(((ms % DAY) + DAY) % DAY / HOUR); }
  function mod24(x) { return ((x % 24) + 24) % 24; }

  function profile(counts) {
    var total = 0, out = [], h;
    for (h = 0; h < 24; h++) total += counts[h];
    for (h = 0; h < 24; h++) {
      var s = (counts[mod24(h - 1)] + 2 * counts[h] + counts[mod24(h + 1)]) / 4;
      out.push(0.96 * (total ? s / total : 1 / 24) + 0.04 / 24);
    }
    return out;
  }

  function quietest(p) {
    var best = 1, h, k, s;
    for (h = 0; h < 24; h++) {
      for (s = 0, k = 0; k < 6; k++) s += p[mod24(h + k)];
      best = Math.min(best, s);
    }
    return best;
  }

  /** How well the block fits the others at each shift, and the shifts that are about as good. */
  function compare(blockCounts, restCounts) {
    var p = profile(restCounts), q = profile(blockCounts), n = 0, own = 0, fit = [], h, k, best = 0;
    for (h = 0; h < 24; h++) { n += blockCounts[h]; }
    for (h = 0; h < 24; h++) own += blockCounts[h] / n * Math.log(q[h]);
    for (k = 0; k < 24; k++) {
      fit[k] = 0;
      for (h = 0; h < 24; h++) fit[k] += blockCounts[h] / n * Math.log(p[mod24(h - k)]);
      if (fit[k] > fit[best]) best = k;
    }
    var mid = best > 12 ? best - 24 : best, gain = fit[best] - fit[0];
    var near = reach(LIMITS.near * gain + 5 / n), slack = LIMITS.wide * gain + 8 / n, far = reach(slack);
    return { n: n, p: p, fit: fit, best: mid, near: near, lo: far[0], hi: far[1], slack: slack,
      gain: gain, left: own - fit[best], before: own - fit[0], quiet: quietest(p) };

    function reach(slack) {
      var lo = 0, hi = 0, least = fit[best] - slack;
      while (lo > -12 && fit[mod24(best + lo - 1)] >= least) lo--;
      while (hi < 12 && fit[mod24(best + hi + 1)] >= least) hi++;
      return [mid + lo, mid + hi];
    }
  }

  /** Is this block on another clock? `ease` above 1 forgives a poorer fit. */
  function outOfStep(c, loose, ease) {
    var clear = c.near[1] <= -LIMITS.minShift || c.near[0] >= LIMITS.minShift;
    return clear && c.quiet < LIMITS.quietShare &&
      c.gain >= (loose ? LIMITS.looseGain : LIMITS.minGain) &&
      c.left <= LIMITS.maxLeft * (ease || 1) && c.left <= c.before * LIMITS.maxLeftShare * (ease || 1);
  }

  /**
   * A weaker sign, looked for only when the city is known and nothing else was found: the
   * block is clearly off, and the city's own distance from UTC is among the hours that fit.
   */
  function fitsHint(c, k, ease) {
    var near = k < 0 ? c.near[1] <= -LIMITS.minHint : c.near[0] >= LIMITS.minHint;
    var there = Math.max(c.fit[mod24(Math.floor(k))], c.fit[mod24(Math.ceil(k))]);
    return near && there >= c.fit[mod24(c.best)] - c.slack && c.quiet < LIMITS.quietShare &&
      c.gain >= LIMITS.hintGain && c.left <= LIMITS.maxLeft * ease && c.left <= c.before * LIMITS.hintLeft * ease;
  }

  /* ---------- finding the block ---------- */

  function analyse(table, options) {
    options = options || {};
    var columns = timeColumns(table);
    if (!columns.length) return { verdict: 'notime', blocks: [], columns: columns, table: table };
    var where = columns.filter(function (x) { return x.id === String(options.col); })[0] || columns[0];
    var column = readColumn(table, where, options.order), at = [], r;
    var marked = [];
    for (r = 0; r < column.wall.length; r++) {
      if (column.wall[r] === column.wall[r]) (part(column.cells[r], 'zone') ? marked : at).push(r);
    }
    // Many cells at exactly 00:00 mean "no time given", not midnight.
    var timed = function (list) {
      var start = list.filter(function (r) { return column.wall[r] % DAY === 0; }).length;
      var zero = list.filter(function (r) { return hourOf(column.wall[r]) === 0; }).length;
      return start > list.length * 0.03 && start > zero * 0.6 ? list.filter(function (r) { return column.wall[r] % DAY !== 0; }) : list;
    };
    var named = null, blank = at.length + marked.length;
    at = timed(at); marked = timed(marked);
    blank -= at.length + marked.length;
    var result = { verdict: 'ok', blocks: [], columns: columns, column: column, table: table, at: at,
      zoned: marked.length, blank: blank, unread: column.unread };
    if (marked.length) {
      result.marks = marksIn(column, marked, at.length);
      named = at.length ? 'marks' : 'zoned';
    }
    if (at.length < LIMITS.minRows) {
      result.verdict = named || 'few';
      return result;
    }

    var dayOf = function (r) { return Math.floor(column.wall[r] / DAY); };
    var hours = at.map(function (r) { return hourOf(column.wall[r]); }), days = at.map(dayOf);
    var cuts = [0].concat(findCuts(table, column, at), [at.length]);
    if (cuts.length > LIMITS.maxCuts) cuts = [0, at.length];

    var found = search(hours, cuts, cuts.length > LIMITS.pairCuts ? 'files' : 'runs', undefined, days);
    if (!found.blocks.length) {
      // No run of rows is off. Rows of several files may be mixed, as after sorting by time.
      var mixed = byLabel(table, column, at, columns);
      result.alone = cuts.length === 2 && !mixed.labels;
      // `city` is a zone name. `ahead`, its hours ahead of UTC, serves where Intl is missing.
      var k = options.city ? -offsetAt(options.city, column.wall[at[at.length >> 1]]) / 60 : -(options.ahead || 0);
      if (!mixed.found && Math.abs(k) >= LIMITS.minShift) {
        var hinted = function (c, ease) { return fitsHint(c, k, ease || 1) || fitsHint(c, -k, ease || 1); };
        var weak = search(hours, cuts, cuts.length > LIMITS.pairCuts ? 'files' : 'runs', hinted);
        if (weak.blocks.length) found = weak;
        else mixed = byLabel(table, column, at, columns, hinted);
        if (weak.blocks.length || mixed.found) result.why = 'city';
      }
      if (mixed.found) { found = mixed.found; result.at = at = mixed.at; }
    }
    result.files = filesOf(table, column, result.at, columns, found.cuts || cuts, found);
    var rest = countsOf(found.hours, 0, at.length, found.flagged);
    result.rest = { n: sum(rest), counts: rest, profile: profile(rest) };
    result.flagged = found.flagged;
    result.blocks = found.blocks;
    if (!result.blocks.length) result.verdict = named || (quietest(profile(rest)) >= LIMITS.quietShare ? 'flat' : 'ok');
    if (result.blocks.length) {
      result.verdict = 'blocks';
      result.blocks.forEach(function (b) {
        b.first = at[b.from] + 1;   // row numbers as the spreadsheet shows them
        b.last = at[b.to - 1] + 1;
        b.rows = b.to - b.from;
        b.scattered = !!found.label;
        b.label = found.label ? found.label(b) : labelOf(table, column, at, b);
      });
      // A firm alarm needs borders that can be seen, and enough days on both sides of them.
      days = at.map(dayOf);
      var others = distinct(days.filter(function (d, i) { return !result.flagged[i]; }), 0, Infinity);
      result.blocks.forEach(function (b) {
        b.why = result.why || (others < LIMITS.fewDays || distinct(days, b.from, b.to) < LIMITS.fewDays ? 'days' : b.seen ? '' : 'edges');
        b.firm = !b.why;
      });
      result.unsure = !result.blocks.some(function (b) { return b.firm; });
      result.why = result.unsure ? result.blocks[0].why : '';
    }
    return result;
  }

  /**
   * Every block that is out of step.
   *   'runs'    neighbouring files may form one block, and a block may lack clear borders
   *   'files'   many files: each is judged alone, then odd neighbours are joined
   *   'labels'  groups of mixed rows: judged alone, more strictly, and never joined
   */
  function search(hours, cuts, mode, test, days) {
    var n = hours.length, flagged = new Uint8Array(n), blocks = [], found, i, x;
    while (blocks.length < LIMITS.maxBlocks && (found = nextBlock(hours, cuts, flagged, mode, test, days))) {
      for (i = found.from; i < found.to; i++) flagged[i] = 1;
      blocks.push(found);
    }
    if (sum(countsOf(hours, 0, n, flagged)) < n / 2) blocks = swapSides(blocks, hours, flagged, mode === 'runs' ? null : cuts, test);

    // Judge every block again now that the other odd blocks are out of the remainder.
    var rest = countsOf(hours, 0, n, flagged);
    for (i = 0; i < blocks.length; i++) {
      var b = blocks[i];
      b.counts = countsOf(hours, b.from, b.to);
      b.match = compare(b.counts, rest);
      if (judge(b.match, mode === 'labels' ? 1 : 1.5, test)) continue;
      for (x = b.from; x < b.to; x++) flagged[x] = 0;
      blocks.splice(i, 1);
      rest = countsOf(hours, 0, n, flagged);
      i = -1;
    }
    blocks.sort(function (a, b) { return a.from - b.from; });
    if (mode === 'files') for (i = 1; i < blocks.length; i++) {
      var p = blocks[i - 1], q = blocks[i];
      if (p.to !== q.from || q.match.best < p.match.near[0] || q.match.best > p.match.near[1]) continue;
      p.to = q.to;
      p.counts = countsOf(hours, p.from, p.to);
      p.match = compare(p.counts, rest);
      blocks.splice(i--, 1);
    }
    return { blocks: blocks, flagged: flagged, hours: hours, cuts: mode === 'labels' ? cuts : null };
  }

  /**
   * Rows that name their zone need no rhythm: they can be converted exactly.
   *   list    their rows          names   the marks they carry, the commonest first
   *   plain   how many rows carry none
   *   mixed   the marks cannot all be one place in summer and in winter
   */
  function marksIn(column, list, plain) {
    var kinds = {}, lo = Infinity, hi = -Infinity;
    list.forEach(function (r) {
      var name = part(column.cells[r], 'zone').toUpperCase().replace(/^Z$/, 'UTC'), m = markOf(column.cells[r]);
      kinds[name] = (kinds[name] || 0) + 1;
      lo = Math.min(lo, m); hi = Math.max(hi, m);
    });
    return { list: list, rows: list.length, plain: plain, mixed: plain > 0 || hi - lo > 60,
      names: Object.keys(kinds).sort(function (a, b) { return kinds[b] - kinds[a]; }) };
  }

  /** How many different days, counted only as far as it matters. */
  function distinct(days, from, to) {
    var seen = {}, n = 0;
    for (var i = from; i < Math.min(to, days.length) && n < 30; i++) if (!seen[days[i]]) { seen[days[i]] = 1; n++; }
    return n;
  }

  function judge(match, ease, test) { return test ? test(match, ease) : outOfStep(match, false, ease); }

  /** Try each column that could name a source ("Branch", "System") and put its groups side by side. */
  function byLabel(table, column, at, columns, test) {
    var best = null, labels = 0, width = 0, top = 0;
    at.forEach(function (r) { width = Math.max(width, table.rows[r].length); });
    for (var c = 0; c < width; c++) {
      if (c === column.col || columns.some(function (x) { return x.col === c || x.date === c; })) continue;
      var groups = groupBy(table, at, c);
      if (!groups) continue;
      labels++;
      var order = [], cuts = [0];
      groups.forEach(function (g) { order = order.concat(g.at); cuts.push(order.length); });
      var hours = order.map(function (r) { return hourOf(column.wall[r]); });
      var found = search(hours, cuts, 'labels', test);
      if (!sameLife(found, cuts)) continue;
      var score = found.blocks.reduce(function (s, b) { return s + b.match.gain * b.match.n; }, 0);
      if (score > top) { top = score; best = { at: order, found: found, col: c }; }
    }
    if (best) {
      var name = column.head >= 0 ? (table.rows[column.head][best.col] || '').trim() : '';
      best.found.label = function (b) {
        var v = (table.rows[best.at[b.from]][best.col] || '').trim() || '?';
        return name ? name + ': ' + v : v;
      };
      return { found: best.found, at: best.at, labels: labels };
    }
    return { labels: labels };
  }

  /**
   * "Shift", "Meal" or "Product" columns follow the clock for an honest reason. They give
   * themselves away: their groups differ from each other, or fill the hours the others leave.
   * Files from different systems do neither.
   */
  function sameLife(found, cuts) {
    if (!found.blocks.length) return false;
    var hours = found.hours, rest = countsOf(hours, 0, hours.length, found.flagged), p = profile(rest), i, h;
    var before = Math.min.apply(null, found.blocks.map(function (b) { return b.match.before; }));
    for (i = 0; i + 1 < cuts.length; i++) {
      if (found.flagged[cuts[i]]) continue;
      var c = countsOf(hours, cuts[i], cuts[i + 1]), others = minus(rest, c);
      if (sum(c) < LIMITS.minPart || sum(others) < LIMITS.minPart) continue;
      if (compare(c, others).before > Math.max(LIMITS.alike, before * 0.35)) return false;
    }
    return found.blocks.every(function (b) {
      var q = profile(b.counts), shared = 0;
      for (h = 0; h < 24; h++) shared += Math.min(p[h], q[h]);
      return shared >= LIMITS.overlap;
    });
  }

  /**
   * The table's files side by side, for the gaps that no rhythm can prove. A person who knows
   * that the shop opens at nine can see that one file opens at eight.
   * [{ from, to, rows, first, last, label, counts, start, end }], where nine tenths of the
   * rows fall between `start` and `end`, in minutes of the day.
   */
  function filesOf(table, column, at, columns, cuts, found) {
    var name = found.label;
    if (cuts.length === 2) {
      for (var c = 0, width = table.rows[at[0]].length; c < width; c++) {
        if (c === column.col || c === column.date || columns.some(function (x) { return x.col === c || x.date === c; })) continue;
        var groups = groupBy(table, at, c);
        if (!groups || groups.length > 20) continue;
        return { list: build(groups.map(function (g) { return g.at; }), labelIn(c)), scattered: true };
      }
      return { list: [] };
    }
    if (cuts.length > 42) return { list: [] };
    var runs = [];
    for (var i = 0; i + 1 < cuts.length; i++) runs.push(at.slice(cuts[i], cuts[i + 1]));
    return { list: build(runs, name ? function (rows) { return name({ from: at.indexOf(rows[0]) }); } : function (rows) {
      var from = at.indexOf(rows[0]);
      return labelOf(table, column, at, { from: from, to: from + rows.length });
    }) , scattered: !!name };

    function labelIn(c) {
      var title = column.head >= 0 ? (table.rows[column.head][c] || '').trim() : '';
      return function (rows) { var v = (table.rows[rows[0]][c] || '').trim() || '?'; return title ? title + ': ' + v : v; };
    }
    function build(runs, label) {
      // Every file is measured from the same quiet hour, so that their days can be compared.
      var all = profile(countsOf(at.map(function (r) { return hourOf(column.wall[r]); }), 0, at.length)), dawn = 0, best = 9, h;
      for (h = 0; h < 24; h++) { var s = all[h] + all[mod24(h + 1)] + all[mod24(h + 2)] + all[mod24(h + 3)]; if (s < best - 1e-9) { best = s; dawn = h + 2; } }
      return runs.filter(function (rows) { return rows.length >= 30; }).map(function (rows) {
        var minutes = rows.map(function (r) { return ((column.wall[r] - dawn * HOUR) % DAY + DAY) % DAY / 60000; }).sort(function (a, b) { return a - b; });
        var tenth = function (q) { return Math.round((minutes[Math.floor((minutes.length - 1) * q)] + dawn * 60) % 1440); };
        return { rowList: rows, rows: rows.length, first: rows[0] + 1, last: rows[rows.length - 1] + 1, label: label(rows),
          counts: countsOf(rows.map(function (r) { return hourOf(column.wall[r]); }), 0, rows.length), start: tenth(0.05), end: tenth(0.95) };
      });
    }
  }

  /** The person says which file is wrong: judge it as a block, whatever the rhythm says. */
  function choose(result, index) {
    var file = result.files.list[index], column = result.column, inside = {}, at, out = {}, k;
    for (k in result) out[k] = result[k];
    file.rowList.forEach(function (r) { inside[r] = 1; });
    at = result.at.filter(function (r) { return !inside[r]; });
    var from = 0, contiguous = result.at.indexOf(file.rowList[file.rows - 1]) - result.at.indexOf(file.rowList[0]) === file.rows - 1;
    if (contiguous) { at = result.at; from = at.indexOf(file.rowList[0]); } else at = file.rowList.concat(at);
    var hours = at.map(function (r) { return hourOf(column.wall[r]); }), flagged = new Uint8Array(at.length);
    for (k = from; k < from + file.rows; k++) flagged[k] = 1;
    var rest = countsOf(hours, 0, at.length, flagged), counts = countsOf(hours, from, from + file.rows);
    out.at = at; out.flagged = flagged; out.verdict = 'blocks'; out.chosen = index; out.unsure = false; out.why = '';
    out.rest = { n: sum(rest), counts: rest, profile: profile(rest) };
    out.blocks = [{ from: from, to: from + file.rows, rows: file.rows, first: file.first, last: file.last, label: file.label,
      scattered: !contiguous, seen: true, counts: counts, match: compare(counts, rest) }];
    return out;
  }

  function groupBy(table, at, c) {
    var index = {}, groups = [];
    for (var i = 0; i < at.length; i++) {
      var v = '$' + (table.rows[at[i]][c] || '').trim();
      if (index[v] === undefined) {
        if (groups.length >= 60) return null;
        index[v] = groups.length;
        groups.push({ at: [] });
      }
      groups[index[v]].at.push(at[i]);
    }
    return groups.length > 1 && groups.some(function (g) { return g.at.length >= LIMITS.minPart && g.at.length <= at.length - LIMITS.minPart; }) ? groups : null;
  }

  function countsOf(hours, from, to, skip) {
    var c = new Array(24).fill(0);
    for (var i = from; i < to; i++) if (!skip || !skip[i]) c[hours[i]]++;
    return c;
  }
  function sum(a) { return a.reduce(function (s, x) { return s + x; }, 0); }
  function minus(a, b) { return a.map(function (x, i) { return x - b[i]; }); }

  function nextBlock(hours, cuts, flagged, mode, test, days) {
    var n = hours.length, total = countsOf(hours, 0, n, flagged), rows = sum(total), best = null, i, j;
    var part = [];
    for (i = 0; i + 1 < cuts.length; i++) part.push(countsOf(hours, cuts[i], cuts[i + 1], flagged));
    for (i = 0; i < part.length; i++) {
      var c = new Array(24).fill(0);
      for (j = i; j < part.length; j++) {
        if (flagged[cuts[j]]) break;
        c = c.map(function (x, h) { return x + part[j][h]; });
        var size = sum(c);
        if (size > rows * LIMITS.maxShare) break;
        if (size < LIMITS.minPart || rows - size < LIMITS.minPart) { if (mode !== 'runs') break; continue; }
        var m = compare(c, minus(total, c)), score = m.gain * size;
        if (judge(m, mode === 'labels' ? LIMITS.strict : 1, test) && allAgree(part, i, j, m) && (!best || score > best.score)) {
          best = { from: cuts[i], to: cuts[j + 1], score: score, seen: true };
        }
        if (mode !== 'runs') break;
      }
    }
    if (test || mode === 'labels' || mode === 'files' && best) return best;
    var loose = freeBlock(hours, flagged, total, days);
    if (loose && cuts.length > 2) loose = settle(loose, hours, cuts, flagged, total);
    if (loose && (!best || loose.score > best.score * 1.12 + 25)) return loose;
    return best;
  }

  /**
   * Several files wrong the same way can outvote each other's neighbours, so that the
   * larger group gets flagged. The fewer rows are the odd ones, if they hold up as such.
   */
  function swapSides(blocks, hours, flagged, cuts, test) {
    var n = hours.length, most = minus(countsOf(hours, 0, n), countsOf(hours, 0, n, flagged)), runs = [], i, from = -1;
    for (i = 0; i <= n; i++) {
      if (from >= 0 && (i === n || flagged[i] || cuts && cuts.indexOf(i) >= 0)) { runs.push({ from: from, to: i, seen: true }); from = -1; }
      if (i < n && !flagged[i] && from < 0) from = i;
    }
    var edges = {};
    blocks.forEach(function (b) { if (!b.seen) { edges[b.from] = b.early; edges[b.to] = b.late; } });
    var hold = runs.length && runs.every(function (r) {
      if (edges[r.from] || edges[r.to]) { r.seen = false; r.early = edges[r.from] || [r.from, r.from]; r.late = edges[r.to] || [r.to, r.to]; }
      return r.to - r.from >= LIMITS.minPart && judge(compare(countsOf(hours, r.from, r.to), most), 1.5, test);
    });
    if (!hold) return blocks;
    for (i = 0; i < n; i++) flagged[i] = 1 - flagged[i];
    return runs;
  }

  /** In a block made of several files, each file must lean the same way by itself. */
  function allAgree(part, i, j, m) {
    if (i === j) return true;
    for (var x = i; x <= j; x++) {
      var n = sum(part[x]), gain = 0, h;
      for (h = 0; h < 24; h++) gain += part[x][h] * (Math.log(m.p[mod24(h - m.best)]) - Math.log(m.p[h]));
      if (n >= 30 && gain / n < m.gain * 0.5) return false;
    }
    return true;
  }

  /**
   * A guessed block that is nearly one whole file is that file: move its edges there,
   * or drop it if the whole file does not hold up. Otherwise keep the guess.
   */
  function settle(block, hours, cuts, flagged, total) {
    var best = null, most = 0.6, i, j;
    for (i = 0; i < cuts.length; i++) for (j = i + 1; j < cuts.length; j++) {
      var both = Math.min(block.to, cuts[j]) - Math.max(block.from, cuts[i]);
      var share = both / (Math.max(block.to, cuts[j]) - Math.min(block.from, cuts[i]));
      if (share >= most) { most = share; best = [cuts[i], cuts[j]]; }
    }
    if (!best) return block;
    for (i = best[0]; i < best[1]; i++) if (flagged[i]) return null;
    var c = countsOf(hours, best[0], best[1]), rest = minus(total, c);
    if (sum(rest) < LIMITS.minPart || sum(c) > sum(total) * LIMITS.maxShare) return null;
    var m = compare(c, rest);
    return outOfStep(m, false, 1.4) ? { from: best[0], to: best[1], score: m.gain * m.n, seen: true } : null;
  }

  /** Best run of rows at any border, for tables that show no border at all. */
  function freeBlock(hours, flagged, total, days) {
    var n = hours.length, best = null, k;
    for (k = -11; k <= 12; k++) {
      if (Math.abs(k) < LIMITS.minShift) continue;
      var run = null, base = total, round;
      for (round = 0; round < 6; round++) {
        var p = profile(base), w = [], h;
        for (h = 0; h < 24; h++) w.push(Math.log(p[mod24(h - k)]) - Math.log(p[h]));
        var next = heaviest(hours, w, flagged);
        if (!next || next.to - next.from < LIMITS.minPart) { run = null; break; }
        var same = run && run.from === next.from && run.to === next.to;
        run = next;
        base = minus(total, countsOf(hours, run.from, run.to));
        if (sum(base) < LIMITS.minPart) { run = null; break; }
        if (same) break;
      }
      if (!run || run.to - run.from > sum(total) * LIMITS.maxShare || run.to - run.from < n * LIMITS.looseShare) continue;
      var m = compare(countsOf(hours, run.from, run.to), base), score = m.gain * m.n;
      if (outOfStep(m, true) && (!best || score > best.score) && distinct(days, run.from, run.to) >= LIMITS.looseDays) {
        best = { from: run.from, to: run.to, score: score, seen: false, early: run.early, late: run.late };
      }
    }
    return best && standsOut(best, hours, flagged, total) ? best : null;
  }

  /**
   * Some tables are patchy by nature: rows kept driver by driver, or shift by shift. There a
   * run that is unlike the rest means little. It must differ far more than other runs of its
   * own length do, counted without what chance alone would give.
   */
  function standsOut(block, hours, flagged, total) {
    var size = block.to - block.from, free = [], other = [], i, k;
    var rest = minus(total, countsOf(hours, block.from, block.to)), beyondLuck = function (c) { return compare(c, rest).before - 12 / size; };
    for (i = 0; i < hours.length; i++) if (!flagged[i] && (i < block.from || i >= block.to)) free.push(hours[i]);
    k = Math.min(60, Math.floor(free.length / size));
    if (k < 4) return true;   // too few runs of this length to know what is usual here
    for (i = 0; i < k; i++) { var start = Math.floor(i * free.length / k); other.push(beyondLuck(countsOf(free, start, Math.min(free.length, start + size)))); }
    other.sort(function (a, b) { return a - b; });
    return beyondLuck(countsOf(hours, block.from, block.to)) > LIMITS.patchy * other[Math.floor(k * 0.8)];
  }

  /** Heaviest run (Kadane), plus how far each edge could move at little cost. */
  function heaviest(hours, w, flagged) {
    var n = hours.length, s = 0, start = 0, top = 0, from = -1, to = -1, i;
    for (i = 0; i < n; i++) {
      s += flagged[i] ? -1e9 : w[hours[i]];
      if (s <= 0) { s = 0; start = i + 1; }
      else if (s > top) { top = s; from = start; to = i + 1; }
    }
    if (from < 0) return null;
    return { from: from, to: to, early: edge(from, 1), late: edge(to, -1) };

    // Positions around `pos` whose total is within 4 of the best: the border may be any of them.
    function edge(pos) {
      var a = pos, b = pos, x, t;
      for (t = 0, x = pos; x < n && x < pos + 400; x++) { t += (pos === from ? 1 : -1) * w[hours[x]]; if (t < 4 && t > -4) b = x + 1; if (Math.abs(t) > 25) break; }
      for (t = 0, x = pos - 1; x >= 0 && x > pos - 400; x--) { t += (pos === from ? -1 : 1) * w[hours[x]]; if (t < 4 && t > -4) a = x; if (Math.abs(t) > 25) break; }
      return [a, b];
    }
  }

  /** "Branch: Queens", when a column names exactly this block and nothing else. */
  function labelOf(table, column, at, block) {
    var width = table.rows[at[block.from]].length;
    for (var c = 0; c < width; c++) {
      if (c === column.col || c === column.date) continue;
      var v = (table.rows[at[block.from]][c] || '').trim(), ok = !!v && v.length < 40;
      for (var i = 0; ok && i < at.length; i++) {
        var same = (table.rows[at[i]][c] || '').trim() === v;
        if (same !== (i >= block.from && i < block.to)) ok = false;
      }
      if (ok) {
        var name = column.head >= 0 ? (table.rows[column.head][c] || '').trim() : '';
        return name ? name + ': ' + v : v;
      }
    }
    return '';
  }

  /* ---------- the answer, and what follows from it ---------- */

  /** Plausible hours for a block: { lo, hi, side }. Rhythm gives a range, never a number. */
  function range(block) {
    var m = block.match, lo = m.lo, hi = m.hi;
    if (hi >= 12 || lo <= -12) return { lo: Math.min(Math.abs(lo), Math.abs(hi)), hi: 12, side: 'apart' };
    return lo > 0 ? { lo: lo, hi: hi, side: 'ahead' } : { lo: -hi, hi: -lo, side: 'behind' };
  }

  var formats = {}, offsets = {};
  /** Minutes that `zone` is ahead of UTC at a UTC instant. */
  function offsetAt(zone, utc) {
    var slot = Math.floor(utc / 900000), memo = offsets[zone] || (offsets[zone] = {});
    if (memo[slot] !== undefined) return memo[slot];
    var f = formats[zone] || (formats[zone] = new Intl.DateTimeFormat('en-US', { timeZone: zone, hourCycle: 'h23',
      year: 'numeric', month: 'numeric', day: 'numeric', hour: 'numeric', minute: 'numeric' }));
    var v = {}, base = slot * 900000;
    f.formatToParts(new Date(base)).forEach(function (x) { v[x.type] = +x.value; });
    return (memo[slot] = Math.round((Date.UTC(v.year, v.month - 1, v.day, v.hour, v.minute) - base) / 60000));
  }

  /**
   * Given where the other rows were recorded, does UTC explain the gap?
   * fits: 'block'   the block is in UTC
   *       'rest'    the other way round: the block is local and the other rows are UTC
   *       'either'  about 12 hours apart, so both readings fit
   *       null      UTC does not explain it
   */
  function utcFit(result, block, zone) {
    var wall = result.column.wall, at = result.at, p = result.rest.profile, m = block.match;
    var asBlock = 0, asRest = 0, lo = Infinity, hi = -Infinity, i;
    for (i = block.from; i < block.to; i++) {
      var w = wall[at[i]], off = offsetAt(zone, w);
      lo = Math.min(lo, off); hi = Math.max(hi, off);
      asBlock += Math.log(p[hourOf(w + off * 60000)]);
      asRest += Math.log(p[hourOf(w - off * 60000)]);
    }
    asBlock /= block.rows; asRest /= block.rows;
    var floor = m.fit[mod24(m.best)] - m.slack, top = Math.max(asBlock, asRest), fits = null;
    if (top >= floor) fits = Math.abs(asBlock - asRest) < LIMITS.sideGap * m.gain ? 'either' : asBlock > asRest ? 'block' : 'rest';
    return { fits: fits, zone: zone, min: lo, max: hi };
  }

  /**
   * Build the new column. `choices[i]` belongs to `result.blocks[i]`:
   *   { from: 'utc', zone: 'Asia/Muscat' }          the block is UTC, bring it to the zone
   *   { from: 'utc', zone: 'Asia/Muscat', side: 'rest' }  the other rows are UTC instead
   *   { hours: 5 }                                   the block runs 5 hours ahead, take them off
   *   null                                           leave it alone
   *
   * `exact` holds what needs no rhythm, each a zone name to convert to:
   *   marks   rows that name their own zone
   *   whole   every other row, when the person knows that all of it is UTC
   *   from    'winter' instead, when the clock never moved for summer time
   *
   * Returns { cells, walls, changed }. The table itself is never touched. `walls` has the
   * same times as numbers. When date and time sat in two columns, the new one holds both.
   * `tag` and `untitled` put the new heading in another language.
   */
  function repair(result, choices, tag, untitled, exact) {
    var moved = movesOf(result, choices, exact);
    return rewrite(result.table, result.column, function (r) { return moved[r]; }, tag, untitled);
  }

  /** Which rows move, and by which choice. */
  function movesOf(result, choices, exact) {
    var at = result.at, moved = {};
    exact = exact || {};
    if (exact.whole) at.forEach(function (r) { moved[r] = { from: exact.from || 'utc', zone: exact.whole }; });
    if (exact.marks && result.marks) result.marks.list.forEach(function (r) { moved[r] = { zone: exact.marks, mark: true }; });
    result.blocks.forEach(function (b, i) {
      var c = choices[i], j;
      if (!c) return;
      if (c.side === 'rest') {
        for (j = 0; j < at.length; j++) if (!result.flagged[j]) moved[at[j]] = c;
      } else for (j = b.from; j < b.to; j++) moved[at[j]] = c;
    });
    return moved;
  }

  function rewrite(table, col, choice, tag, untitled) {
    var walls = col.wall.slice(), changed = 0;
    var cells = table.rows.map(function (row, r) {
      var old = textAt(table, col, r), w = col.wall[r], c = w === w ? choice(r) : null;
      if (r === col.head) return ((row[col.col] || '').trim() || untitled || 'Time') + ' (' + (tag || 'repaired') + ')';
      if (!c) return col.late && w === w ? writeTime(col.cells[r], w, col.order, col.padded) : old;
      var mark = markOf(col.cells[r]);
      if (mark === null && c.mark) return old;   // another time in the same row, which names no zone
      if (mark !== null) {
        if (!c.zone) return old;
        w -= mark * 60000;
      }
      if (c.from === 'winter' && mark === null) w -= winterOf(c.zone, w) * 60000;
      walls[r] = c.zone ? w + offsetAt(c.zone, w) * 60000 : w - c.hours * HOUR;
      var next = writeTime(col.cells[r], walls[r], col.order, col.padded, mark !== null);
      if (next !== old) changed++;
      return next;
    });
    return { column: col, cells: cells, walls: walls, changed: changed };
  }

  /* ---------- several files, and several time columns ---------- */

  /**
   * Files that nobody has pasted together yet, as one table: file name, time, and the other
   * columns when all files have the same ones. Each file settles its own way of writing dates.
   * `files` is [{ name, rows, delim }]. The original files stay in `pieces`, for `repairAll`.
   */
  function joinFiles(files, options) {
    options = options || {};
    var pieces = [], skipped = [], rows, index = [null];
    files.forEach(function (f) {
      var columns = timeColumns(f);
      if (!columns.length) { skipped.push(f.name); return; }
      var column = readColumn(f, columns[0]);
      if (column.orderUnsure && options.order) column = readColumn(f, columns[0], options.order);
      pieces.push({ name: f.name, table: f, column: column, columns: columns });
    });
    var headings = pieces.map(function (p) { return p.column.head < 0 ? '' : p.column.id + JSON.stringify(p.table.rows[p.column.head]); });
    var alike = headings[0] && headings.every(function (h) { return h === headings[0]; });
    var rest = function (p, row) {
      var used = {};
      p.columns.forEach(function (c) { used[c.col] = used[c.date] = 1; });
      return row.filter(function (x, c) { return !used[c]; });
    };
    rows = [[options.file || 'File', options.time || 'Time'].concat(alike ? rest(pieces[0], pieces[0].table.rows[pieces[0].column.head]) : [])];
    pieces.forEach(function (p, i) {
      p.table.rows.forEach(function (row, r) {
        if (r <= p.column.head) return;
        var w = p.column.wall[r], text = textAt(p.table, p.column, r);
        if (!text.trim()) return;
        var plain = w === w && !part(p.column.cells[r], 'zone');
        rows.push([p.name, plain ? new Date(w).toISOString().slice(0, 19).replace('T', ' ') : text].concat(alike ? rest(p, row) : []));
        index.push([i, r]);
      });
    });
    return { rows: rows, delim: ',', pieces: pieces, index: index, skipped: skipped,
      orderUnsure: pieces.some(function (p) { return p.column.orderUnsure; }),
      late: pieces.reduce(function (n, p) { return n + p.column.late; }, 0) };
  }

  /**
   * The repair for every file it touches: [{ name, table, changed, columns: [{ column, cells, walls, changed }] }].
   * With `also`, the other time columns of the same rows are repaired the same way, since a
   * system that writes "in" on another clock writes "out" on it too.
   */
  function repairAll(result, choices, options) {
    options = options || {};
    var moved = movesOf(result, choices, options), pieces = result.table.pieces, out = [];
    if (!pieces) pieces = [{ name: '', table: result.table, column: result.column, columns: result.columns }];
    var inPiece = pieces.map(function () { return {}; });
    Object.keys(moved).forEach(function (r) {
      if (result.table.index) inPiece[result.table.index[r][0]][result.table.index[r][1]] = moved[r];
      else inPiece[0][r] = moved[r];
    });
    pieces.forEach(function (p, i) {
      if (!Object.keys(inPiece[i]).length) return;
      var choice = function (r) { return inPiece[i][r]; };
      var columns = [rewrite(p.table, p.column, choice, options.tag, options.untitled)];
      if (options.also) othersOf(p).forEach(function (c) {
        columns.push(rewrite(p.table, readColumn(p.table, c, p.column.orderUnsure ? p.column.order : undefined), choice, options.tag, options.untitled));
      });
      columns.sort(function (a, b) { return a.column.col - b.column.col; });
      out.push({ name: p.name, table: p.table, changed: Object.keys(inPiece[i]).length, columns: columns });
    });
    return out;
  }
  function othersOf(p) { return p.columns.filter(function (c) { return c.id !== p.column.id && !c.ours; }); }

  /** Minutes ahead of UTC in a zone's winter, in the year of `wall`. */
  function winterOf(zone, wall) {
    var y = new Date(wall).getUTCFullYear();
    return Math.min(offsetAt(zone, Date.UTC(y, 0, 1)), offsetAt(zone, Date.UTC(y, 6, 1)));
  }
  /** Does this place move its clocks in the time that these rows cover? */
  function movesClocks(result, zone) {
    var wall = result.column.wall;
    return result.at.some(function (r) { return offsetAt(zone, wall[r]) !== winterOf(zone, wall[r]); });
  }
  /**
   * Rows with a time that never was: in spring the clock jumps from 02:00 to 03:00, so on that
   * day no clock in the city shows 02:30. One such row proves that this clock was not the city's.
   */
  function neverWas(result, zone) {
    var wall = result.column.wall;
    return result.at.filter(function (r) {
      var w = wall[r], before = offsetAt(zone, w - DAY), after = offsetAt(zone, w + DAY);
      return after > before && [before, after].every(function (o) { return offsetAt(zone, w - o * 60000) !== o; });
    });
  }

  /**
   * Things to look at beside the clock: rows that are there twice, and days with no row at all
   * although the same weekday has rows in every other week.
   */
  function nearby(result) {
    var table = result.table, col = result.column, seen = {}, twice = [], days = {}, missing = [], lo = Infinity, hi = -Infinity;
    if (!result.at) return { twice: twice, missing: missing };
    result.at.concat(result.marks ? result.marks.list : []).forEach(function (r) {
      var key = table.rows[r].join('\u0001'), d = Math.floor(col.wall[r] / DAY);
      // Two sales in the same minute are common. A table of times alone cannot tell them from a copy.
      if (table.rows[r].length > 2) { if (seen[key]) twice.push(r); else seen[key] = 1; }
      days[d] = (days[d] || 0) + 1;
      lo = Math.min(lo, d); hi = Math.max(hi, d);
    });
    if (hi - lo >= 20 && hi - lo < 1500) for (var w = 0; w < 7; w++) {
      var all = 0, empty = [];
      for (var d = lo + w; d <= hi; d += 7) { all++; if (!days[d]) empty.push(d * DAY); }
      if (empty.length && empty.length <= all / 4) missing = missing.concat(empty);
    }
    return { twice: twice, missing: missing.sort(function (a, b) { return a - b; }) };
  }

  /** When nine tenths of these times happen, in minutes of the day: { start, end }. */
  function dayOfWork(walls) {
    var counts = new Array(24).fill(0), dawn = 0, best = Infinity, h;
    walls.forEach(function (w) { counts[hourOf(w)]++; });
    for (h = 0; h < 24; h++) {
      var s = counts[h] + counts[mod24(h + 1)] + counts[mod24(h + 2)] + counts[mod24(h + 3)];
      if (s < best) { best = s; dawn = h + 2; }
    }
    var minutes = walls.map(function (w) { return ((w - dawn * HOUR) % DAY + DAY) % DAY / 60000; }).sort(function (a, b) { return a - b; });
    var tenth = function (q) { return Math.round((minutes[Math.floor((minutes.length - 1) * q)] + dawn * 60) % 1440); };
    return { start: tenth(0.05), end: tenth(0.95) };
  }

  /** Names of the other time columns that `also` would repair. */
  function otherTimes(result) {
    var names = {};
    (result.table.pieces || [{ column: result.column, columns: result.columns }]).forEach(function (p) {
      othersOf(p).forEach(function (c) { names[c.name || String(c.col + 1)] = 1; });
    });
    return Object.keys(names);
  }

  /** The whole table as CSV, each new column right after its old one. */
  function toCSV(result, cells) { return csvOf({ table: result.table, columns: [{ column: result.column, cells: cells }] }); }
  function csvOf(file) {
    var d = file.table.delim === ';' ? ';' : ',';
    var columns = file.columns.slice().sort(function (a, b) { return b.column.col - a.column.col; });
    return '\uFEFF' + file.table.rows.map(function (row, r) {
      var out = row.slice();
      columns.forEach(function (c) {
        while (out.length <= c.column.col) out.push('');
        out.splice(c.column.col + 1, 0, c.cells[r]);
      });
      return out.map(function (v) { return /["\r\n,;]/.test(v) ? '"' + v.replace(/"/g, '""') + '"' : v; }).join(d);
    }).join('\r\n') + '\r\n';
  }

  /** Move a guessed border, by spreadsheet row number, and judge the block again. */
  function setEdges(result, block, first, last) {
    var at = result.at, from = 0, to = at.length, i;
    while (from < at.length && at[from] + 1 < first) from++;
    while (to > 0 && at[to - 1] + 1 > last) to--;
    if (to - from < 1) return false;
    for (i = from; i < to; i++) if (result.flagged[i] && (i < block.from || i >= block.to)) return false;
    for (i = block.from; i < block.to; i++) result.flagged[i] = 0;
    for (i = from; i < to; i++) result.flagged[i] = 1;
    block.from = from; block.to = to; block.rows = to - from;
    block.first = at[from] + 1; block.last = at[to - 1] + 1;
    var hours = at.map(function (r) { return hourOf(result.column.wall[r]); });
    var rest = countsOf(hours, 0, at.length, result.flagged);
    result.rest = { n: sum(rest), counts: rest, profile: profile(rest) };
    block.counts = countsOf(hours, from, to);
    block.match = compare(block.counts, rest);
    return true;
  }

  return { readTable: readTable, timeColumns: timeColumns, readTime: readTime, analyse: analyse, range: range,
    utcFit: utcFit, repair: repair, toCSV: toCSV,
    joinFiles: joinFiles, repairAll: repairAll, otherTimes: otherTimes, csvOf: csvOf, dayOfWork: dayOfWork, movesClocks: movesClocks, neverWas: neverWas, nearby: nearby, textAt: textAt, setEdges: setEdges, choose: choose, offsetAt: offsetAt, hourOf: hourOf,
    compare: compare, LIMITS: LIMITS };
})();

if (typeof module !== 'undefined' && module.exports) module.exports = Clock;
