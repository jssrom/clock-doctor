/**
 * ClockDoctor for Google Sheets
 * @OnlyCurrentDoc
 */

// Made by "npm run build" from clock.js, words.js, shell.html and addon/menu.js. Do not edit it here.

/*
 * ClockDoctor inside Google Sheets: the part that runs on Google's side.
 * It reads the sheet, runs the check, and writes the new column when told to.
 * The question and the repair happen in the sidebar, on the person's own screen.
 */

/* global Clock, WORDS, SIDEBAR, SpreadsheetApp, HtmlService, Session, Utilities */

var PASTE_MIN = 50;       // smaller edits are typing, not pasted files
var PASTE_MAX = 60000;    // above this many rows the quiet check could pass Google's 30 seconds
var REPAIRED = /\((repaired|مصحَّح)([,،].*)?\)\s*$/;

function onInstall(e) { onOpen(e); }

function onOpen() {
  SpreadsheetApp.getUi().createMenu('ClockDoctor').addItem(words().menuCheck, 'checkTheClock').addItem(words().menuCompare, 'openSidebar').addToUi();
}

function words() { return WORDS[lang()]; }
function lang() {
  try { return /^ar/.test(Session.getActiveUserLocale()) ? 'ar' : 'en'; } catch (err) { return 'en'; }
}

/** The menu item. Nothing wrong: one line that goes away. Otherwise the sidebar opens. */
function checkTheClock() {
  var sheet = SpreadsheetApp.getActiveSheet(), T = words();
  var result = Clock.analyse({ rows: readRows(sheet), delim: '\t' }, { ahead: hoursAhead(sheet) });
  if (result.verdict !== 'blocks' && !(result.marks && result.marks.mixed)) {
    var say = T[result.verdict](result.at ? result.at.length : 0, Clock.LIMITS.minRows, result.marks);
    SpreadsheetApp.getActive().toast(result.verdict !== 'ok' ? say[0] + ' ' + say[1] : say[0] + (result.alone ? ' ' + T.noteAlone : ''), 'ClockDoctor', 8);
    return;
  }
  openSidebar();
}

/** Also a menu item of its own: the sidebar shows each file's day, for gaps too small to prove. */
function openSidebar() {
  SpreadsheetApp.getUi().showSidebar(HtmlService.createHtmlOutput(SIDEBAR).setTitle('ClockDoctor'));
}

/** After a paste: check quietly, and speak only when it is sure. A weak sign waits for the menu. */
function onEdit(e) {
  if (!e || !e.range || e.range.getNumRows() < PASTE_MIN) return;
  var sheet = e.range.getSheet();
  if (sheet.getLastRow() > PASTE_MAX) return;
  var rows = readRows(sheet), result = Clock.analyse({ rows: rows, delim: '\t' });
  var fresh = result.blocks.filter(function (b) { return b.firm && !alreadyRepaired(rows, result, result.at.slice(b.from, b.to)); });
  var T = words(), marks = result.marks;
  if (!fresh.length) {
    if (marks && marks.mixed && !alreadyRepaired(rows, result, marks.list)) e.source.toast(T[marks.plain ? 'marks' : 'zoned'](0, 0, marks)[0] + ' ' + T.openMenu, 'ClockDoctor', 20);
    return;
  }
  var b = fresh[0], r = Clock.range(b);
  var what = fresh.length > 1 ? T.parts(fresh.length) : b.scattered ? T.scattered(b.label, b.rows, r) : T.headline(b.first, b.last, r);
  e.source.toast(what + ' ' + T.openMenu, 'ClockDoctor', 20);
}

/** The next column is our own, and every one of these rows has a time in it. */
function alreadyRepaired(rows, result, list) {
  var column = result.column;
  if (column.head < 0 || !REPAIRED.test(rows[column.head][column.col + 1] || '')) return false;
  return list.every(function (r) { return rows[r][column.col + 1]; });
}

/* ---------- reading ---------- */

/** Hours between the spreadsheet's own zone and UTC, today. */
function hoursAhead(sheet) {
  var z = Utilities.formatDate(new Date(), sheet.getParent().getSpreadsheetTimeZone(), 'Z');   // "+0400"
  return (z.charAt(0) === '-' ? -1 : 1) * (+z.slice(1, 3) + z.slice(3, 5) / 60);
}

/** The sheet as text, row 1 first. Real dates become "2026-11-03 17:32:00". */
function readRows(sheet) {
  var range = sheet.getDataRange(), zone = sheet.getParent().getSpreadsheetTimeZone();
  var values = range.getValues(), shown = range.getDisplayValues();
  return values.map(function (row, r) {
    return row.map(function (v, c) { return v instanceof Date ? dateText(v, shown[r][c], zone) : shown[r][c]; });
  });
}

/**
 * A cell holds a wall time, but a script gets it as a moment in the spreadsheet's zone.
 * In the hour a clock change skips there is no such moment, and the script sees the time
 * moved. The displayed text still has it right, so its hour and minute win.
 */
function dateText(value, shown, zone) {
  var text = Utilities.formatDate(value, zone, 'yyyy-MM-dd HH:mm:ss');
  if (text < '1901') return shown;   // a time with no date is kept as a time in 1899
  if (!/\d:\d/.test(shown)) return text.slice(11) === '00:00:00' ? text.slice(0, 10) : text;
  var m = /(\d{1,2}):(\d{2})(?::\d{2})?\s*([ap]\.?m|ص|م)?/i.exec(shown);
  if (!m) return text;
  var h = +m[1];
  if (m[3]) h = h % 12 + (/^(p|م)/i.test(m[3]) ? 12 : 0);
  var hm = (h < 10 ? '0' : '') + h + ':' + m[2];
  return hm === text.slice(11, 16) ? text : text.slice(0, 11) + hm + text.slice(16);
}

/** Called by the sidebar. */
function readForSidebar() {
  var sheet = SpreadsheetApp.getActiveSheet();
  return { id: sheet.getSheetId(), name: sheet.getName(), rows: readRows(sheet), lang: lang(), zone: sheet.getParent().getSpreadsheetTimeZone() };
}

/* ---------- writing ---------- */

/**
 * Called by the sidebar once the person has answered and pressed the button.
 *   job.id       which sheet
 *   job.changed  how many rows are repaired
 *   job.columns  one for each time column to repair:
 *     col        the old time column, from 0
 *     date       the date column, when the date is not in the same cell as the time, or null
 *     watch      [{ col, old }] those columns as the sidebar read them, to be sure nothing moved since
 *     heading    heading for the new column, or ''
 *     head       row of the heading, from 0, or -1
 *     moved      [[row from 0, new text, new time as a number], ...]
 * The old columns are never written to. Everything is checked before anything is written.
 */
function writeColumns(job) {
  var sheet = SpreadsheetApp.getActive().getSheets().filter(function (s) { return s.getSheetId() === job.id; })[0];
  if (!sheet) return { ok: false };
  var now = readRows(sheet);
  var same = job.columns.every(function (c) {
    return c.watch.every(function (w) {
      return w.old.length === now.length && w.old.every(function (v, r) { return now[r][w.col] === v; });
    });
  });
  if (!same) return { ok: false };
  // From right to left, so that a new column never shifts one that is still to come.
  var columns = job.columns.slice().sort(function (a, b) { return b.col - a.col; });
  var dated = columns.map(function (c) { return datesIn(sheet, c, now.length); });
  columns.forEach(function (c, i) { writeColumn(sheet, c, dated[i], now.length); });
  var names = columns.reverse().map(function (c, i) { return sheet.getRange(1, c.col + 2 + i).getA1Notation().replace(/\d+/g, ''); });
  return { ok: true, column: names.join(', '), changed: job.changed };
}

/** For each row: are the old cells real dates, or text? */
function datesIn(sheet, c, rows) {
  var all = c.watch.map(function (w) {
    return sheet.getRange(1, w.col + 1, rows, 1).getValues().map(function (v) { return v[0] instanceof Date; });
  });
  return all[0].map(function (v, r) { return all.every(function (d) { return d[r]; }); });
}

function writeColumn(sheet, c, isDate, rows) {
  var col = c.col + 1, two = c.date !== null;
  sheet.insertColumnAfter(col);
  var from = sheet.getRange(1, col, rows, 1), to = sheet.getRange(1, col + 1, rows, 1);
  from.copyTo(to, SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
  if (!two) from.copyTo(to, SpreadsheetApp.CopyPasteType.PASTE_VALUES, false);
  if (c.head >= 0) sheet.getRange(c.head + 1, col + 1).setValue(c.heading);

  // Neighbouring rows of one kind go in one write: thousands of single writes would be slow.
  for (var i = 0; i < c.moved.length;) {
    var j = i, first = c.moved[i][0], kind = isDate[first], out = [];
    while (j < c.moved.length && c.moved[j][0] === first + (j - i) && isDate[c.moved[j][0]] === kind) {
      out.push([kind ? serial(c.moved[j][2]) : c.moved[j][1]]);
      j++;
    }
    var part = sheet.getRange(first + 1, col + 1, out.length, 1);
    if (!kind) part.setNumberFormat('@');   // text stays text
    else if (two) part.setNumberFormat('yyyy-mm-dd hh:mm:ss');
    part.setValues(out);
    i = j;
  }
}

/** Days since 30 December 1899, which is what a date cell really holds. No zone involved. */
function serial(wall) { return (wall - Date.UTC(1899, 11, 30)) / 86400000; }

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
    if (exact.whole) at.forEach(function (r) { moved[r] = { from: 'utc', zone: exact.whole }; });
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
    joinFiles: joinFiles, repairAll: repairAll, otherTimes: otherTimes, csvOf: csvOf, dayOfWork: dayOfWork, setEdges: setEdges, choose: choose, offsetAt: offsetAt, hourOf: hourOf,
    compare: compare, LIMITS: LIMITS };
})();

if (typeof module !== 'undefined' && module.exports) module.exports = Clock;

/* Everything the page says, in English and Arabic. Both lists must hold the same keys. */
var WORDS = (function () {
  'use strict';
  // Plain code instead of Intl, so that the same file works inside Google Apps Script.
  function n(x) { return String(x).replace(/\B(?=(\d{3})+$)/g, ','); }
  // Keeps a Latin name or a date in its own order inside Arabic text.
  function own(s) { return '\u2068' + s + '\u2069'; }

  /** Zone marks, at most four of them. */
  function few(names) { return names.slice(0, 4).concat(names.length > 4 ? '…' : []); }

  /* ---------- English ---------- */
  function list(names) { return few(names).join(', '); }
  function some(x, word) { return n(x) + ' ' + word + (x === 1 ? '' : 's'); }
  function span(min) {
    var h = Math.floor(min / 60), m = Math.round(min % 60);
    return (h ? some(h, 'hour') : '') + (h && m ? ' ' : '') + (m ? m + ' minutes' : '');
  }
  function gap(lo, hi) { return lo === hi ? span(lo) : span(lo) + ' to ' + span(hi); }

  var en = {
    other: 'العربية',
    menuCheck: 'Check the clock', openMenu: 'Open the ClockDoctor menu and choose "Check the clock".',
    reading: 'Reading the sheet…', recheck: 'Check this sheet again', write: 'Add the repaired column', ready: function (k) { return some(k, 'row') + ' ready to repair. Nothing is written until you press the button, and your old column stays as it is.'; }, writing: 'Adding the column…',
    written: function (k, col) { return (/,/.test(col) ? 'Columns ' : 'Column ') + col + ' added, with ' + some(k, 'row') + ' repaired. Your old column is unchanged. To undo, delete the new column.'; },
    moved: 'The sheet has changed since it was read, so nothing was written. Check it again first.',
    failed: 'Google Sheets refused, and nothing is certain to have been written. Look at the sheet, then try again.',
    tagline: "Finds the rows in your spreadsheet that are on another country's clock.",
    pasteLabel: 'Paste your table',
    placeholder: 'Copy the cells in Excel or Google Sheets, header row included, and paste them here. Or open one or more files below.',
    open: 'Open Excel or CSV files', trySample: 'Try a sample',
    stays: 'Your table stays on this device. Remove names before you paste if you like: only the time column is needed.',
    timeColumn: 'Time column', again: 'Check another table',
    looksTitle: 'What it looks for',
    looks: 'People sleep at night and are busy by day. A run of rows that is busy while all the others sleep was probably written on another clock.',
    needsTitle: 'What it needs',
    needs: 'A few hundred rows from each source, with a date and a time. They can be in one column or two.',
    blindTitle: 'What it cannot see',
    blind: 'Gaps of one or two hours, and machines that run day and night. One person who works late can look like a wrong clock.',
    whereQ: 'Where were the other rows recorded?', orderQ: 'How are the dates written?',
    copy: 'Copy the repaired column', save: 'Save the repaired file', copyOf: function (name) { return 'Copy for ' + name; },
    dontKnow: 'I do not know', device: 'This device', cities: 'Large cities', places: 'All places', choose: 'Choose',
    dayFirst: 'Day first (03/11 is 3 November)', monthFirst: 'Month first (03/11 is March 11)',
    pasted: 'Pasted table', sampleName: 'Sample: invented sales from five New York branches',
    column: function (i) { return 'Column ' + i; },
    size: function (rows, timed) { return some(rows, 'row') + (timed === null ? '' : ', ' + n(timed) + ' with a time') + '. Row 1 is the first line of the table.'; },
    headline: function (first, last, r) {
      return 'Rows ' + n(first) + ' to ' + n(last) + ' run about ' + (r.lo === r.hi ? some(r.lo, 'hour') : r.lo + ' to ' + r.hi + ' hours') +
        ' ' + (r.side === 'apart' ? 'off' : r.side) + '.';
    },
    scattered: function (label, rows, r) {
      return 'The ' + n(rows) + ' rows with ' + label + ' run about ' + (r.lo === r.hi ? some(r.lo, 'hour') : r.lo + ' to ' + r.hi + ' hours') + ' ' + (r.side === 'apart' ? 'off' : r.side) + '.';
    },
    file: 'File', time: 'Time',
    sizeFiles: function (files, all) { return some(files, 'file') + ' compared, ' + some(all, 'row') + ' with a time in all.'; },
    skipped: function (names) { return 'No date with a time was found in ' + names + ', so it was left out.'; },
    fileRuns: function (label, k, r) { return label + ' (' + some(k, 'row') + ') runs about ' + (r.lo === r.hi ? some(r.lo, 'hour') : r.lo + ' to ' + r.hi + ' hours') + ' ' + (r.side === 'apart' ? 'off' : r.side) + '.'; },
    inFile: function (name, a, b) { return name + ', rows ' + n(a) + ' to ' + n(b); },
    repairedIn: function (k, names) { return some(k, 'row') + ' repaired, in ' + names + '. Your own file is not changed: save a copy that has the new column.'; },
    also: function (names) { return 'Repair these times in the same rows too: ' + names; },
    opening: 'Opening…',
    oldExcel: function (name) { return name + ' comes from a very old Excel, before 1997. Open it in Excel or Google Sheets, save it as .xlsx or CSV, and try again.'; },
    locked: function (name) { return name + ' is locked with a password. Save a copy without the password and try again.'; },
    unread: function (name) { return name + ' could not be read. Try saving it as .xlsx or CSV.'; },
    tooOld: 'This browser is too old to open Excel files. Save the file as CSV, or update the browser.',
    replyTitle: 'Did someone send you this page?',
    replyText: 'Answer these, then copy the summary and send it to them. It holds no names, no file names and no times from your table. You can read all of it here first.',
    askKnew: 'Did you already know about this?', askRight: 'Is the page right? Check one row you remember.', askNext: 'Would you check next month\'s table too?',
    yes: 'Yes', no: 'No', unsureYet: 'Not sure', replyCopy: 'Copy the summary', replyDone: 'Copied. Paste it into your chat with them.',
    reply: function (x) {
      return ['ClockDoctor', 'Table: ' + some(x.rows, 'row') + ' with a time' + (x.files > 1 ? ', from ' + x.files + ' files' : ''),
        'Found: ' + (x.found.length ? x.found.map(function (f) { return some(f.rows, 'row') + (f.range ? ', about ' + (f.range.lo === f.range.hi ? some(f.range.lo, 'hour') : f.range.lo + ' to ' + f.range.hi + ' hours') + ' ' + (f.range.side === 'apart' ? 'off' : f.range.side) : ''); }).join('; ') +
          (x.how === 'weak' ? ' (weak sign)' : x.how === 'hand' ? ' (marked by hand)' : '') : x.why),
        x.city ? 'City chosen: ' + x.city + (x.utc === null ? '' : x.utc ? '. UTC explains it' : '. UTC does not explain it') : '',
        x.knew ? 'Knew already: ' + x.knew : '', x.right ? 'Page was right: ' + x.right : '', x.next ? 'Next month: ' + x.next : ''].filter(Boolean).join('\n');
    },
    weak: function (line) { return 'A weak sign: ' + line.charAt(0).toLowerCase() + line.slice(1); },
    weakText: function (city) { return 'This is less certain than a normal alarm. It was looked for because it matches the gap between ' + city + ' and UTC. People who keep different hours could look the same, so check one row you know before you use the result.'; },
    weakDays: 'These rows cover only a few days. A busy weekend, or one event, can look the same, so check one row you know before you use the result.',
    weakEdges: 'Nothing in the table marks where these rows begin and end. People who stay up late for a while could look the same, so check one row you know before you use the result.',
    whereMost: 'Where were most of these rows recorded?',
    sharper: function (city) { return 'The check is sharper when it knows the city. This time it used ' + city + '.'; },
    filesTitle: 'Compare the files yourself',
    filesText: 'For gaps too small to prove. Each bar is one day, darker where there are more rows. If a shop opens at nine and its file starts at eight, that file may be an hour off. Only someone who knows the shop can tell.',
    rowsFrom: function (a, b, k) { return 'Rows ' + n(a) + ' to ' + n(b) + ' (' + n(k) + ')'; },
    rowCount: function (k) { return some(k, 'row'); },
    between: function (a, b) { return 'Nine in ten rows fall between ' + a + ' and ' + b; },
    wrongOne: 'This one is wrong', takeBack: 'Take back my choice',
    chosen: function (label, first, last, k) { return 'You marked ' + (label ? label + ', ' + some(k, 'row') : 'rows ' + n(first) + ' to ' + n(last)) + '.'; },
    chosenText: 'The rhythm does not prove this, so it rests on what you know. Answer below, then check one row you remember.',
    chosenUtc: function (city, lo, hi, utcAhead) { return 'If these rows were written in UTC, they run ' + gap(lo, hi) + (utcAhead ? ' ahead of ' : ' behind ') + city + '.'; },
    noteLate: function (k) { return some(k, 'row') + (k === 1 ? ' ends' : ' end') + ' after midnight: the time out is earlier than the time in. ' + (k === 1 ? 'It was' : 'They were') + ' read as the next day.'; },
    menuCompare: 'Compare the files',
    noteTwo: 'The date and the time are in two columns here, so the new column holds both. A repair can move a row to another day.',
    noteAlone: 'If you pasted several files and then sorted them by time, the table looks like this too. Keep a column that says which file each row came from, and mixed rows can be checked.',
    parts: function (k) { return k + ' parts of this table are out of step.'; },
    thisIs: function (label) { return 'This is ' + label + '. '; },
    explain: 'On this clock, these rows are busy when the rest of the table is quiet. The rhythm shows that something is off, but not the exact number of hours. A night shift, a branch with other opening hours, or one person who works late can look the same.',
    ok: function (k) { return ['No part stands out.', 'All ' + n(k) + ' times seem to follow the same day. Large gaps show best: one of 3 or 4 hours can slip through, and one or two hours cannot be proved this way.']; },
    few: function (k, min) { return ['Too few rows to tell.', 'It takes at least ' + min + ' rows with a date and a time. This column has ' + n(k) + '.']; },
    flat: function () { return ['These times have no night in them.', 'The rows are spread around the clock, so there is no rhythm to compare. Machines and round-the-clock services cannot be checked this way.']; },
    notime: function () { return ['No date with a time was found.', 'The time column should look like 2026-11-03 17:32, 03/11/2026 5:32 PM or 3 Nov 2026 17:32. A date column and a time column work too.']; },
    zoned: function (k, min, m) {
      return m.mixed ? ['These times name different zones.', 'The marks are ' + list(m.names) + '. Nothing has to be guessed: choose a city, and every row is converted exactly.']
        : ['These times already say their zone.', 'They say ' + list(m.names) + ', so there is nothing to guess. To see them on a city\'s clock, choose the city, and every row is converted exactly.'];
    },
    marks: function (k, min, m) {
      return ['Some rows name their own zone.', some(m.rows, 'row') + (m.rows === 1 ? ' says ' : ' say ') + list(m.names) + ', and the other ' + n(m.plain) + (m.plain === 1 ? ' says' : ' say') + ' nothing. Rows that name their zone are converted exactly, with no guessing.'];
    },
    whereMarks: 'On which city\'s clock should the column be?',
    bring: function (k, city) { return 'Bring the ' + n(k) + (k === 1 ? ' row that names its' : ' rows that name their') + ' zone to ' + city + ' time.'; },
    wholeQ: 'What do these times show?', plainQ: 'What do the rows without a zone show?',
    asCity: function (city, a, b) { return city + ' time' + (a ? '. Nine in ten rows then fall between ' + a + ' and ' + b : '') + '.'; },
    asUtc: function (city, a, b) { return 'UTC' + (a ? '. In ' + city + ' that is between ' + a + ' and ' + b : '') + '.'; },
    repaired: function (k) { return some(k, 'row') + ' repaired. Your old column stays as it is, and the new one goes beside it.'; },
    needOrder: 'Say how the dates are written, because some repairs cross midnight.',
    nothing: 'Nothing is changed until you answer.',
    noteZoned: function (k) { return some(k, 'row') + ' already ' + (k === 1 ? 'says its' : 'say their') + ' own zone, and took no part in the comparison.'; },
    noteBlank: function (k) { return some(k, 'row') + (k === 1 ? ' says' : ' say') + ' exactly 00:00, which usually means that no time was recorded. Left out, and never changed.'; },
    noteUnread: function (k) { return some(k, 'cell') + ' in this column could not be read as a time.'; },
    noteMixed: 'Some dates here are written day first and others month first. Check the dates near midnight by hand.',
    setByYou: function (hours) { return 'Set by you: ' + span(Math.abs(hours) * 60) + ' ' + (hours > 0 ? 'taken off' : 'added to') + ' every one of these rows.'; },
    fitsBlock: function (city, lo, hi, utcAhead) {
      return 'These rows fit UTC, which is ' + gap(lo, hi) + (utcAhead ? ' ahead of ' : ' behind ') + city + ' on those days. They are repaired from UTC row by row, clock changes included. ' +
        'A place within two hours of UTC would look the same, so check one row you know.';
    },
    fitsRest: function (city, lo, hi, utcAhead, these, others) {
      return 'These rows do not fit UTC, but all the others do. If these ' + n(these) + ' rows are ' + city + ' time, it is the other ' + n(others) + ' that were written in UTC, ' +
        gap(lo, hi) + (utcAhead ? ' ahead of ' : ' behind ') + city + '.';
    },
    fitsEither: function (lo, hi) { return 'UTC explains the gap, but at ' + gap(lo, hi) + ' apart the rhythm cannot tell which side is UTC.'; },
    fitsNone: function (city) { return 'If the other rows are ' + city + ' time, UTC does not explain this gap. If you know the difference, set it below.'; },
    edges: function (k) { return 'The table shows no clear border here, so the first and last row are a guess, give or take about ' + some(k, 'row') + '. Correct them if you know better.'; },
    first: 'First row', last: 'Last row',
    whatToRepair: 'What should be repaired?', nothingYet: 'Nothing yet',
    these: function (k) { return 'These ' + n(k) + ' rows'; }, others: function (k) { return 'The other ' + n(k) + ' rows'; },
    ownQ: 'Or set the difference yourself: these rows are',
    ownChoice: function (hours) { return span(Math.abs(hours) * 60) + (hours > 0 ? ' ahead' : ' behind'); },
    lineRest: 'All other rows', lineOdd: 'These rows as they stand', lineFixed: 'These rows repaired', lineRestFixed: 'The other rows repaired',
    asleep: 'others quiet', chartLabel: 'Share of rows in each hour of the day. The numbers are in the table below the chart.',
    hourSpan: function (h) { return h + ':00 to ' + (h + 1) + ':00'; },
    numbers: 'Share of rows in each hour, as numbers', hour: 'Hour', row: 'Row', now: 'Now', after: 'Repaired',
    more: function (k) { return 'and ' + some(k, 'more row'); },
    tag: 'repaired', untitled: 'Time',
    copied: function (k, cols) { return 'Copied ' + some(k, 'row') + ', heading included. Paste ' + (cols > 1 ? 'them into ' + cols + ' empty columns' : 'it into an empty column') + ', starting at row 1.'; },
    copyFailed: 'This browser refused the copy. Save the file instead.',
    saved: function (name, book) { return 'Saved ' + name + '.' + (book ? ' It is your own workbook, with the new column at the end.' : ''); }, notSaved: 'The file was not saved.'
  };

  /* ---------- Arabic ---------- */
  // forms: one, two, 3 to 10, 11 to 99, and round hundreds
  function count(x, forms) {
    if (x === 1) return forms[0];
    if (x === 2) return forms[1];
    var tail = x % 100;
    return n(x) + ' ' + (tail >= 3 && tail <= 10 ? forms[2] : tail >= 11 ? forms[3] : forms[4]);
  }
  function listAr(names) { return few(names).map(own).join('، '); }
  function rows(x) { return count(x, ['صف واحد', 'صفان', 'صفوف', 'صفًا', 'صف']); }
  function rowsOf(x) { return count(x, ['صف واحد', 'صفين', 'صفوف', 'صفًا', 'صف']); }
  function hoursAr(x, subject) { return count(x, ['ساعة واحدة', subject ? 'ساعتان' : 'ساعتين', 'ساعات', 'ساعة', 'ساعة']); }
  function spanAr(min, subject) {
    var h = Math.floor(min / 60), m = Math.round(min % 60);
    return (h ? hoursAr(h, subject) : '') + (h && m ? ' و' : '') + (m ? m + ' دقيقة' : '');
  }
  function gapAr(lo, hi) { return lo === hi ? spanAr(lo) : 'من ' + spanAr(lo) + ' إلى ' + spanAr(hi); }
  function utcSide(city, lo, hi, ahead) { return ahead ? 'متقدم ' + gapAr(lo, hi) + ' على ' + city : 'متأخر ' + gapAr(lo, hi) + ' عن ' + city; }

  var ar = {
    other: 'English',
    menuCheck: 'افحص الساعات', openMenu: 'افتح قائمة ClockDoctor واختر «افحص الساعات».',
    reading: 'جارٍ قراءة الجدول…', recheck: 'افحص هذا الجدول من جديد', write: 'أضف العمود المصحَّح', ready: function (k) { return 'التصحيح جاهز، ويشمل ' + rowsOf(k) + '. لن يُكتب شيء قبل أن تضغط الزر، وعمودك القديم يبقى كما هو.'; }, writing: 'جارٍ إضافة العمود…',
    written: function (k, col) { return (/,/.test(col) ? 'أُضيفت الأعمدة ' : 'أُضيف العمود ') + own(col) + '، والصفوف: ' + rowsOf(k) + ' بعد التصحيح. عمودك القديم لم يتغير. للتراجع احذف العمود الجديد.'; },
    moved: 'تغيّر الجدول بعد قراءته، فلم يُكتب شيء. افحصه من جديد أولًا.',
    failed: 'رفض Google Sheets الكتابة، وقد لا يكون العمود كاملًا. راجع الجدول ثم حاول من جديد.',
    tagline: 'يدلك على صفوف في جدولك بتوقيت بلد آخر.',
    pasteLabel: 'الصق جدولك',
    placeholder: 'انسخ الخلايا من Excel أو Google Sheets مع صف العناوين والصقها هنا، أو افتح ملفًا أو أكثر من الزر في الأسفل.',
    open: 'افتح ملفات Excel أو CSV', trySample: 'جرّب مثالًا',
    stays: 'الجدول يبقى في جهازك. احذف الأسماء قبل اللصق إن أردت، فالصفحة لا تحتاج إلا عمود الوقت.',
    timeColumn: 'عمود الوقت', again: 'افحص جدولًا آخر',
    looksTitle: 'عمّ تبحث؟',
    looks: 'الناس ينامون ليلًا وينشطون نهارًا. إذا نشطت صفوف متتالية حين ينام الباقون، فالأرجح أنها كُتبت بتوقيت آخر.',
    needsTitle: 'ماذا تحتاج؟',
    needs: 'بضع مئات من الصفوف من كل نظام، فيها تاريخ ووقت، في عمود واحد أو عمودين.',
    blindTitle: 'ما الذي لا تراه؟',
    blind: 'فرق ساعة أو ساعتين، وبيانات الآلات التي تعمل ليلًا ونهارًا. وقد يبدو شخص واحد يسهر كأن ساعته خاطئة.',
    whereQ: 'أين سُجّلت بقية الصفوف؟', orderQ: 'كيف كُتبت التواريخ؟',
    copy: 'انسخ العمود المصحَّح', save: 'احفظ الملف المصحَّح', copyOf: function (name) { return 'انسخ لملف ' + own(name); },
    dontKnow: 'لا أعرف', device: 'هذا الجهاز', cities: 'مدن كبيرة', places: 'كل الأماكن (بالإنجليزية)', choose: 'اختر',
    dayFirst: 'اليوم أولًا (03/11 يعني 3 نوفمبر)', monthFirst: 'الشهر أولًا (03/11 يعني 11 مارس)',
    pasted: 'جدول ملصوق', sampleName: 'مثال: مبيعات مخترعة من خمسة فروع في نيويورك',
    column: function (i) { return 'العمود ' + i; },
    size: function (all, timed) { return rows(all) + (timed === null ? '' : '، منها ' + n(timed) + ' فيها وقت') + '. الصف 1 هو أول سطر في الجدول.'; },
    headline: function (first, last, r) {
      var much = r.lo === r.hi ? 'نحو ' + hoursAr(r.lo) : 'من ' + r.lo + ' إلى ' + hoursAr(r.hi) + ' تقريبًا';
      return 'الصفوف ' + n(first) + ' إلى ' + n(last) + ' ' + (r.side === 'ahead' ? 'متقدمة ' : r.side === 'behind' ? 'متأخرة ' : 'تختلف عن الباقي ') + much + '.';
    },
    scattered: function (label, all, r) {
      var much = r.lo === r.hi ? 'نحو ' + hoursAr(r.lo) : 'من ' + r.lo + ' إلى ' + hoursAr(r.hi) + ' تقريبًا';
      return 'صفوف (' + own(label) + ')، وعددها ' + n(all) + '، ' + (r.side === 'ahead' ? 'متقدمة ' : r.side === 'behind' ? 'متأخرة ' : 'تختلف عن الباقي ') + much + '.';
    },
    file: 'الملف', time: 'الوقت',
    sizeFiles: function (files, all) { return 'قورنت ' + count(files, ['ملف واحد', 'ملفان', 'ملفات', 'ملفًا', 'ملف']) + '، وفيها كلها ' + rows(all) + ' فيها وقت.'; },
    skipped: function (names) { return 'لم أجد تاريخًا ومعه وقت في ' + own(names) + '، فلم يدخل في المقارنة.'; },
    fileRuns: function (label, k, r) {
      var much = r.lo === r.hi ? 'نحو ' + hoursAr(r.lo) : 'من ' + r.lo + ' إلى ' + hoursAr(r.hi) + ' تقريبًا';
      return own(label) + ' (' + rows(k) + ') ' + (r.side === 'ahead' ? 'متقدم ' : r.side === 'behind' ? 'متأخر ' : 'يختلف عن الباقي ') + much + '.';
    },
    inFile: function (name, a, b) { return own(name) + '، الصفوف ' + n(a) + ' إلى ' + n(b); },
    repairedIn: function (k, names) { return 'صُحّح ' + rows(k) + ' في ' + own(names) + '. ملفك الأصلي لم يتغير: احفظ نسخة فيها العمود الجديد.'; },
    also: function (names) { return 'صحح أيضًا هذه الأوقات في الصفوف نفسها: ' + own(names); },
    opening: 'جارٍ فتح الملف…',
    oldExcel: function (name) { return own(name) + ' من نسخة Excel قديمة جدًا، قبل عام 1997. افتحه في Excel أو Google Sheets واحفظه بصيغة ' + own('.xlsx') + ' أو CSV، ثم حاول من جديد.'; },
    locked: function (name) { return own(name) + ' محمي بكلمة مرور. احفظ نسخة بلا كلمة مرور ثم حاول من جديد.'; },
    unread: function (name) { return 'تعذّرت قراءة ' + own(name) + '. جرّب حفظه بصيغة ' + own('.xlsx') + ' أو CSV.'; },
    tooOld: 'هذا المتصفح قديم ولا يستطيع فتح ملفات Excel. احفظ الملف بصيغة CSV، أو حدّث المتصفح.',
    replyTitle: 'هل أرسل إليك أحد هذه الصفحة؟',
    replyText: 'أجب عن هذه الأسئلة، ثم انسخ الملخص وأرسله إليه. ليس فيه أسماء ولا أسماء ملفات ولا أوقات من جدولك. يمكنك أن تقرأه كله هنا أولًا.',
    askKnew: 'هل كنت تعرف هذا من قبل؟', askRight: 'هل كلام الصفحة صحيح؟ راجع صفًا تتذكر وقته.', askNext: 'هل ستفحص جدول الشهر القادم أيضًا؟',
    yes: 'نعم', no: 'لا', unsureYet: 'لا أدري', replyCopy: 'انسخ الملخص', replyDone: 'نُسخ. الصقه في محادثتك معه.',
    reply: function (x) {
      return ['ClockDoctor', 'الجدول: ' + rows(x.rows) + ' فيها وقت' + (x.files > 1 ? '، عدد الملفات: ' + x.files : ''),
        'النتيجة: ' + (x.found.length ? x.found.map(function (f) { return rows(f.rows) + (f.range ? '، ' + (f.range.side === 'ahead' ? 'متقدمة ' : f.range.side === 'behind' ? 'متأخرة ' : 'تختلف ') + (f.range.lo === f.range.hi ? 'نحو ' + hoursAr(f.range.lo) : 'من ' + f.range.lo + ' إلى ' + hoursAr(f.range.hi)) : ''); }).join('؛ ') +
          (x.how === 'weak' ? ' (إشارة ضعيفة)' : x.how === 'hand' ? ' (حددها المستخدم بنفسه)' : '') : x.why),
        x.city ? 'المدينة المختارة: ' + x.city + (x.utc === null ? '' : x.utc ? '. توقيت UTC يفسر الفرق' : '. توقيت UTC لا يفسر الفرق') : '',
        x.knew ? 'كان يعرف من قبل: ' + x.knew : '', x.right ? 'كلام الصفحة صحيح: ' + x.right : '', x.next ? 'الشهر القادم: ' + x.next : ''].filter(Boolean).join('\n');
    },
    weak: function (line) { return 'إشارة ضعيفة: ' + line; },
    weakText: function (city) { return 'هذا أقل يقينًا من التنبيه المعتاد. بحثت الصفحة عنه لأنه يطابق الفرق بين ' + city + ' وتوقيت UTC. وقد يبدو مثله أناس لهم ساعات مختلفة، فراجع صفًا تعرف وقته الحقيقي قبل أن تعتمد النتيجة.'; },
    weakDays: 'هذه الصفوف تغطي أيامًا قليلة فقط. وقد يبدو مثلها عطلة مزدحمة أو مناسبة واحدة، فراجع صفًا تعرف وقته الحقيقي قبل أن تعتمد النتيجة.',
    weakEdges: 'لا شيء في الجدول يدل على أول هذه الصفوف وآخرها. وقد يبدو مثلها أناس يسهرون فترة من الزمن، فراجع صفًا تعرف وقته الحقيقي قبل أن تعتمد النتيجة.',
    whereMost: 'أين سُجّل معظم هذه الصفوف؟',
    sharper: function (city) { return 'الفحص أدق حين يعرف المدينة. هذه المرة استعمل ' + city + '.'; },
    filesTitle: 'قارن الملفات بنفسك',
    filesText: 'للفروق الصغيرة التي لا يمكن إثباتها. كل شريط يوم واحد، ويصير أغمق حيث تكثر الصفوف. إذا كان المتجر يفتح في التاسعة وملفه يبدأ في الثامنة، فقد يكون الملف متقدمًا أو متأخرًا ساعة. لا يعرف ذلك إلا من يعرف المتجر.',
    rowsFrom: function (a, b, k) { return 'الصفوف ' + n(a) + ' إلى ' + n(b) + ' (' + n(k) + ')'; },
    rowCount: rows,
    between: function (a, b) { return 'تسعة من كل عشرة صفوف بين ' + a + ' و' + b; },
    wrongOne: 'هذا الملف هو الخاطئ', takeBack: 'تراجع عن اختياري',
    chosen: function (label, first, last, k) { return label ? 'حددتَ (' + own(label) + ')، وفيه ' + rows(k) + '.' : 'حددتَ الصفوف ' + n(first) + ' إلى ' + n(last) + '.'; },
    chosenText: 'الإيقاع لا يثبت هذا، فالأمر يعتمد على معرفتك أنت. أجب في الأسفل، ثم راجع صفًا تتذكر وقته.',
    chosenUtc: function (city, lo, hi, ahead) { return 'لو كُتبت هذه الصفوف بتوقيت UTC، فهو ' + utcSide(city, lo, hi, ahead) + '.'; },
    noteLate: function (k) { return 'صفوف تنتهي بعد منتصف الليل: ' + n(k) + '. وقت الانصراف فيها أبكر من وقت الحضور، فقُرئت على أنها في اليوم التالي.'; },
    menuCompare: 'قارن الملفات',
    noteTwo: 'التاريخ والوقت هنا في عمودين، لذلك يجمعهما العمود الجديد. فالتصحيح قد ينقل صفًا إلى يوم آخر.',
    noteAlone: 'إذا لصقت عدة ملفات ثم رتبتها حسب الوقت، فقد يبدو الجدول هكذا أيضًا. أبقِ عمودًا يذكر من أي ملف جاء كل صف، فيمكن فحص الصفوف المختلطة.',
    parts: function (k) { return k === 2 ? 'جزآن من هذا الجدول لا يناسبان الباقي.' : count(k, ['', '', 'أجزاء', 'جزءًا', 'جزء']) + ' من هذا الجدول لا تناسب الباقي.'; },
    thisIs: function (label) { return 'هذا الجزء هو (' + own(label) + '). '; },
    explain: 'حسب الوقت المكتوب، تنشط هذه الصفوف حين تهدأ بقية الجدول. الإيقاع يكشف أن هناك خللًا، لكنه لا يعطي عدد الساعات بالضبط. وقد يكون السبب وردية ليلية، أو فرعًا يفتح في ساعات أخرى، أو شخصًا واحدًا يسهر.',
    ok: function (k) { return ['لم يظهر جزء مختلف عن الباقي.', 'تبدو كل الأوقات (' + n(k) + ') على إيقاع يوم واحد. الفروق الكبيرة أوضح: فرق 3 أو 4 ساعات قد يفوت الفحص، وفرق ساعة أو ساعتين لا يمكن إثباته بهذه الطريقة.']; },
    few: function (k, min) { return ['الصفوف قليلة ولا تكفي للحكم.', 'يلزم ' + min + ' صف على الأقل فيها تاريخ ووقت. عددها في هذا العمود: ' + n(k) + '.']; },
    flat: function () { return ['لا ليل في هذه الأوقات.', 'الصفوف موزعة على مدار اليوم، فلا إيقاع يمكن مقارنته. الآلات والخدمات التي تعمل على مدار الساعة لا يمكن فحصها بهذه الطريقة.']; },
    notime: function () {
      return ['لم أجد تاريخًا ومعه وقت.', 'يجب أن يشبه عمود الوقت أحد هذه الأشكال: ' + own('2026-11-03 17:32') + ' أو ' + own('03/11/2026 05:32 م') + ' أو ' + own('3 Nov 2026 17:32') +
        '. ويصح أيضًا أن يكون التاريخ في عمود والوقت في عمود آخر.'];
    },
    zoned: function (k, min, m) {
      return m.mixed ? ['هذه الأوقات مكتوبة بأكثر من توقيت.', 'التوقيت المكتوب بجانبها: ' + listAr(m.names) + '. لا شيء يحتاج إلى تخمين: اختر مدينة، فيُحوَّل كل صف بدقة.']
        : ['هذه الأوقات مكتوب معها توقيتها.', 'التوقيت المكتوب بجانبها: ' + listAr(m.names) + '، فلا شيء يحتاج إلى تخمين. إن أردت أن تراها بتوقيت مدينة، فاختر المدينة، ويُحوَّل كل صف بدقة.'];
    },
    marks: function (k, min, m) {
      return ['بعض الصفوف مكتوب معها توقيتها.', 'صفوف كُتب معها ' + listAr(m.names) + ': ' + n(m.rows) + '. صفوف لم يُكتب معها شيء: ' + n(m.plain) + '. ما كُتب معه توقيته يُحوَّل بدقة، بلا تخمين.'];
    },
    whereMarks: 'بتوقيت أي مدينة تريد العمود؟',
    bring: function (k, city) { return 'حوّل الصفوف المكتوب معها توقيتها (' + n(k) + ') إلى توقيت ' + city + '.'; },
    wholeQ: 'بأي توقيت كُتبت هذه الأوقات؟', plainQ: 'بأي توقيت كُتبت الصفوف التي لا توقيت معها؟',
    asCity: function (city, a, b) { return 'بتوقيت ' + city + (a ? '. تسعة من كل عشرة صفوف تقع إذن بين ' + a + ' و' + b : '') + '.'; },
    asUtc: function (city, a, b) { return 'بتوقيت UTC' + (a ? '. وهذا في ' + city + ' بين ' + a + ' و' + b : '') + '.'; },
    repaired: function (k) { return 'صُحّح ' + rows(k) + '. العمود القديم يبقى كما هو، والجديد يُضاف بجانبه.'; },
    needOrder: 'حدد كيف كُتبت التواريخ، لأن التصحيح قد ينقل بعض الصفوف إلى يوم آخر.',
    nothing: 'لن يتغير شيء قبل أن تجيب.',
    noteZoned: function (k) { return 'صفوف مكتوب معها توقيتها: ' + n(k) + '. لم تدخل في المقارنة.'; },
    noteBlank: function (k) { return 'صفوف وقتها 00:00 بالضبط: ' + n(k) + '. هذا يعني غالبًا أن الوقت لم يُسجَّل، فلم تدخل في الفحص ولن تتغير.'; },
    noteUnread: function (k) { return 'خلايا في هذا العمود تعذّرت قراءتها كوقت: ' + n(k) + '.'; },
    noteMixed: 'بعض التواريخ هنا تبدأ باليوم وبعضها بالشهر. راجع بنفسك التواريخ القريبة من منتصف الليل.',
    setByYou: function (hours) { return hours > 0 ? 'كما حددت: طُرحت ' + spanAr(hours * 60, true) + ' من كل صف في هذا الجزء.' : 'كما حددت: أُضيفت ' + spanAr(-hours * 60, true) + ' إلى كل صف في هذا الجزء.'; },
    fitsBlock: function (city, lo, hi, ahead) {
      return 'هذه الصفوف تناسب توقيت UTC، وهو ' + utcSide(city, lo, hi, ahead) + ' في تلك الأيام. صُحّحت من UTC صفًا صفًا، مع مراعاة التوقيت الصيفي. ' +
        'لو سُجّلت في مكان قريب من UTC بساعة أو ساعتين لبدت مثله، فراجع صفًا تعرف وقته الحقيقي.';
    },
    fitsRest: function (city, lo, hi, ahead, these, others) {
      return 'هذه الصفوف لا تناسب توقيت UTC، لكن بقية الصفوف تناسبه. إذا كانت هذه الصفوف (' + n(these) + ') بتوقيت ' + city + '، فالبقية (' + n(others) + ') هي المكتوبة بتوقيت UTC، وهو ' + utcSide(city, lo, hi, ahead) + '.';
    },
    fitsEither: function (lo, hi) { return 'توقيت UTC يفسر الفرق. لكن حين يكون الفرق ' + gapAr(lo, hi) + '، لا يستطيع الإيقاع أن يحدد أي الجزأين بتوقيت UTC.'; },
    fitsNone: function (city) { return 'إذا كانت بقية الصفوف بتوقيت ' + city + '، فتوقيت UTC لا يفسر هذا الفرق. إن كنت تعرف الفرق، فحدده في الأسفل.'; },
    edges: function (k) { return 'لا حدود واضحة لهذا الجزء في الجدول، فأول صف وآخر صف تخمين، بفارق نحو ' + rowsOf(k) + '. صححهما إن كنت تعرف.'; },
    first: 'أول صف', last: 'آخر صف',
    whatToRepair: 'ما الذي تريد تصحيحه؟', nothingYet: 'لا شيء الآن',
    these: function (k) { return 'هذه الصفوف (' + n(k) + ')'; }, others: function (k) { return 'بقية الصفوف (' + n(k) + ')'; },
    ownQ: 'أو حدد الفرق بنفسك: هذه الصفوف',
    ownChoice: function (hours) { return (hours > 0 ? 'متقدمة ' : 'متأخرة ') + spanAr(Math.abs(hours) * 60); },
    lineRest: 'بقية الصفوف', lineOdd: 'هذه الصفوف كما هي', lineFixed: 'هذه الصفوف بعد التصحيح', lineRestFixed: 'بقية الصفوف بعد التصحيح',
    asleep: 'هدوء الباقي', chartLabel: 'نسبة الصفوف في كل ساعة من اليوم. الأرقام في الجدول تحت الرسم.',
    hourSpan: function (h) { return 'من ' + h + ':00 إلى ' + (h + 1) + ':00'; },
    numbers: 'نسبة الصفوف في كل ساعة، بالأرقام', hour: 'الساعة', row: 'الصف', now: 'الآن', after: 'بعد التصحيح',
    more: function (k) { return 'وبقية الصفوف: ' + n(k); },
    tag: 'مصحَّح', untitled: 'الوقت',
    copied: function (k, cols) {
      return cols > 1 ? 'نُسخت الأعمدة كاملة مع العناوين (' + rows(k) + '). الصقها في أعمدة فارغة (' + cols + ') بدءًا من الصف 1.'
        : 'نُسخ العمود كاملًا مع العنوان (' + rows(k) + '). الصقه في عمود فارغ بدءًا من الصف 1.';
    },
    copyFailed: 'رفض المتصفح النسخ. احفظ الملف بدلًا منه.',
    saved: function (name, book) { return 'حُفظ ' + own(name) + '.' + (book ? ' هو ملف Excel نفسه، وفي آخره العمود الجديد.' : ''); }, notSaved: 'لم يُحفظ الملف.'
  };

  var cityAr = {
    'Asia/Muscat': 'مسقط', 'Asia/Dubai': 'دبي', 'Asia/Riyadh': 'الرياض', 'Asia/Kuwait': 'الكويت', 'Asia/Qatar': 'قطر', 'Asia/Bahrain': 'البحرين', 'Asia/Baghdad': 'بغداد',
    'Asia/Amman': 'عمّان', 'Africa/Cairo': 'القاهرة', 'Africa/Casablanca': 'الدار البيضاء', 'Asia/Kolkata': 'الهند (كولكاتا)', 'Asia/Karachi': 'كراتشي', 'Asia/Dhaka': 'دكا',
    'Asia/Manila': 'مانيلا', 'Asia/Singapore': 'سنغافورة', 'Asia/Shanghai': 'شنغهاي', 'Asia/Tokyo': 'طوكيو', 'Australia/Sydney': 'سيدني', 'Africa/Johannesburg': 'جوهانسبرغ',
    'Europe/London': 'لندن', 'Europe/Berlin': 'برلين', 'Europe/Istanbul': 'إسطنبول', 'America/New_York': 'نيويورك', 'America/Chicago': 'شيكاغو', 'America/Denver': 'دنفر',
    'America/Los_Angeles': 'لوس أنجلوس', 'America/Sao_Paulo': 'ساو باولو'
  };
  // The sample's own words, so that the example reads as one language.
  var sampleAr = { 'Branch,Sold at,Amount': 'الفرع,وقت البيع,المبلغ', Bronx: 'برونكس', Brooklyn: 'بروكلين', Queens: 'كوينز', Manhattan: 'مانهاتن', 'Staten Island': 'ستاتن آيلاند' };

  return {
    en: en, ar: ar, cities: Object.keys(cityAr),
    city: function (zone, lang) {
      if (lang === 'ar' && cityAr[zone]) return cityAr[zone];
      var plain = zone.split('/').pop().replace(/_/g, ' ');
      return lang === 'ar' ? own(plain) : plain;
    },
    sample: function (text, lang) {
      if (lang !== 'ar') return text;
      return text.split('\n').map(function (l, i) {
        if (!i) return sampleAr[l] || l;
        var cut = l.indexOf(',');
        return (sampleAr[l.slice(0, cut)] || l.slice(0, cut)) + l.slice(cut);
      }).join('\n');
    }
  };
})();

if (typeof module !== 'undefined' && module.exports) module.exports = WORDS;

// The sidebar: the same page as index.html, without the sample.
var SIDEBAR = [
  "<!DOCTYPE html>",
  "<html lang=\"en\">",
  "<head>",
  "<meta charset=\"utf-8\">",
  "<meta name=\"viewport\" content=\"width=device-width, initial-scale=1\">",
  "<title>ClockDoctor</title>",
  "<meta name=\"claude:search\" content=\"A spreadsheet checker that finds rows written in another time zone. Paste a table or open a CSV, and it points to the run of rows whose daily rhythm is hours off, asks where the other rows were recorded, then adds a repaired time column. In English and Arabic. Deep teal header over a white tool with a line chart of the day.\">",
  "<style>",
  ":root{color-scheme:light dark;--bg:light-dark(#fff,#101a1c);--ink:light-dark(#14252a,#e8efef);--soft:light-dark(#51646a,#a3b5b8);--line:light-dark(#d5dddf,#2c3d41);--deep:light-dark(#14343b,#0a2126);--act:light-dark(#0f5c68,#7fd0dc);--on:light-dark(#fff,#0a2126);--odd:light-dark(#c4451c,#e8693f);--fix:light-dark(#0b63a5,#3f95d8);--rest:light-dark(#6b7a80,#93a3a7);--night:light-dark(#eef2f3,#18272a)}",
  ":root[data-theme=light]{color-scheme:light}:root[data-theme=dark]{color-scheme:dark}",
  "*{box-sizing:border-box;min-width:0}",
  "[hidden]{display:none!important}",
  "body{margin:0;background:var(--bg);color:var(--ink);font:16px/1.55 \"IBM Plex Sans\",Inter,system-ui,-apple-system,\"Segoe UI\",Roboto,sans-serif;overflow-x:clip}",
  ".in{max-width:860px;margin:0 auto;padding-inline:20px}",
  "h1,h2,p{margin:0}",
  "button,select,input,textarea{font:inherit;color:inherit}",
  "button,.file{min-height:46px;padding:10px 18px;border-radius:8px;border:1px solid var(--line);background:transparent;font-weight:600;cursor:pointer;display:inline-flex;align-items:center}",
  "button.main{background:var(--act);color:var(--on);border-color:var(--act)}",
  "button:disabled{opacity:.45;cursor:not-allowed}",
  "select,input[type=number]{width:100%;min-height:46px;padding:8px 12px;border:1px solid var(--line);border-radius:8px;background:var(--bg)}",
  ":focus-visible,.file:focus-within{outline:3px solid var(--fix);outline-offset:2px}",
  ".row{display:flex;flex-wrap:wrap;gap:10px}",
  "[dir=rtl] body{line-height:1.75}[dir=rtl] h1,[dir=rtl] h2{letter-spacing:0!important}[dir=rtl] main h2{line-height:1.4!important}",
  ".soft{color:var(--soft)}",
  "@media (prefers-reduced-motion:reduce){*,*::before,*::after{animation:none!important;transition:none!important}}",
  "</style>",
  "</head>",
  "<body>",
  "",
  "<style>",
  "header{background:var(--deep);color:#fff;padding-block:36px 40px}",
  "header h1{font-size:clamp(34px,8vw,48px);line-height:1.05;letter-spacing:-.02em}",
  ".top{display:flex;align-items:center;justify-content:space-between;gap:12px}",
  "#lang{flex:none;min-height:44px;padding:8px 14px;border-color:#5b7f86;color:#fff;font-weight:500}",
  "header p{margin-top:10px;max-width:34em;color:#cfe0e2;font-size:17px}",
  "#start{margin-top:24px}",
  "#start textarea{display:block;width:100%;height:148px;resize:vertical;border:0;border-radius:10px;padding:14px;background:#fff;color:#14252a;font-size:16px}",
  "#start textarea::placeholder{color:#5f7278}",
  "#start .row{margin-top:12px}",
  "#start button,#start .file{border-color:#5b7f86;color:#fff}",
  "#start .file input{position:absolute;opacity:0;width:1px;height:1px}",
  "#start small,#loaded small{display:block;margin-top:14px;color:#cfe0e2;font-size:14px}",
  "#trouble{margin-top:14px;padding:12px 14px;border-radius:8px;background:#fff;color:#8c2a0c;font-size:16px}",
  "#loaded{margin-top:22px;display:grid;gap:12px}",
  "#loaded b{font-size:18px}",
  "#loaded select{background:#fff;color:#14252a}",
  "#loaded label{display:grid;gap:4px;max-width:340px;color:#cfe0e2;font-size:14px}",
  "body.sheet header{padding-block:16px 18px}body.sheet h1{font-size:24px}body.sheet .in{padding-inline:14px}body.sheet main{padding-block:20px 40px}body.sheet main h2{font-size:21px}body.sheet .chart svg{height:190px}body.sheet table{font-size:13px}",
  "#loaded button{border-color:#5b7f86;color:#fff;justify-self:start}",
  "</style>",
  "<header><div class=\"in\">",
  "  <div class=\"top\"><h1>ClockDoctor</h1><button id=\"lang\" type=\"button\" lang=\"ar\">العربية</button></div>",
  "  <p data-t=\"tagline\">Finds the rows in your spreadsheet that are on another country's clock.</p>",
  "  <div id=\"start\">",
  "    <textarea id=\"paste\" aria-label=\"Paste your table\" spellcheck=\"false\" autocomplete=\"off\" placeholder=\"Copy the cells in Excel or Google Sheets, header row included, and paste them here.\"></textarea>",
  "    <div class=\"row\">",
  "      <label class=\"file\" for=\"file\"><span data-t=\"open\">Open Excel or CSV files</span><input id=\"file\" type=\"file\" multiple accept=\".xlsx,.xls,.csv,.tsv,.txt,text/csv,text/plain,application/vnd.ms-excel,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet\"></label>",
  "      <button id=\"sample\" type=\"button\" data-t=\"trySample\">Try a sample</button>",
  "    </div>",
  "    <p id=\"trouble\" role=\"alert\" hidden></p>",
  "    <small data-t=\"stays\">Your table stays on this device. Remove names before you paste if you like: only the time column is needed.</small>",
  "  </div>",
  "  <div id=\"loaded\" hidden>",
  "    <div><b id=\"what\"></b><small id=\"extra\"></small></div>",
  "    <label id=\"colBox\" for=\"col\"><span data-t=\"timeColumn\">Time column</span><select id=\"col\"></select></label>",
  "    <button id=\"again\" type=\"button\" data-t=\"again\">Check another table</button>",
  "  </div>",
  "</div></header>",
  "",
  "<style>",
  "main{padding-block:32px 64px}",
  "main h2{font-size:clamp(24px,5.4vw,32px);line-height:1.18;letter-spacing:-.01em;text-wrap:balance}",
  "#verdict p{margin-top:10px;max-width:62ch}",
  "#ask{margin-top:26px;display:grid;gap:16px;grid-template-columns:repeat(auto-fit,minmax(min(100%,260px),1fr))}",
  "#ask label{display:grid;gap:6px;font-weight:600;align-content:start}",
  ".block{margin-top:34px;padding-top:30px;border-top:1px solid var(--line)}",
  ".block:first-child{margin-top:26px;padding-top:0;border:0}",
  ".block h3{margin:0 0 4px;font-size:19px}",
  ".says{margin-top:14px;max-width:62ch}",
  ".edges{margin-top:14px;display:grid;grid-template-columns:1fr 1fr;gap:12px;max-width:420px}",
  ".edges p{grid-column:1/-1}",
  ".edges label{font-size:14px;display:grid;gap:4px}",
  "fieldset{border:0;padding:0;margin:14px 0 0;display:grid;gap:4px}",
  "legend{font-weight:600;padding:0;margin-bottom:4px}",
  "fieldset label{display:flex;gap:12px;align-items:center;min-height:44px}",
  "fieldset input{width:20px;height:20px;flex:none;accent-color:var(--act)}",
  ".chart{position:relative;margin-top:20px}",
  ".chart svg{display:block;width:100%;height:220px;touch-action:pan-y;direction:ltr}",
  ".chart text{fill:var(--soft);font-size:13px}",
  ".keys{display:flex;flex-wrap:wrap;gap:4px 18px;font-size:14px;margin-top:6px}",
  ".keys i{display:inline-block;width:18px;height:3px;border-radius:2px;vertical-align:middle;margin-inline-end:7px}",
  ".tip{position:absolute;top:0;pointer-events:none;background:var(--bg);border:1px solid var(--line);border-radius:8px;padding:8px 10px;font-size:13px;line-height:1.5;box-shadow:0 4px 14px #0002;white-space:nowrap}",
  ".tip b{font-size:14px}",
  "table{border-collapse:collapse;width:100%;margin-top:18px;font-variant-numeric:tabular-nums;font-size:15px}",
  "th,td{text-align:start;padding-block:9px;padding-inline:0 10px;border-bottom:1px solid var(--line);vertical-align:top}",
  "th{font-size:14px;color:var(--soft);font-weight:600}",
  "td.new{font-weight:600}",
  "details{margin-top:12px}summary{cursor:pointer;color:var(--soft);min-height:32px}",
  "details table{font-size:13px;margin-top:4px}",
  "#take{margin-top:28px}",
  "#files{margin-top:34px;padding-top:22px;border-top:1px solid var(--line)}",
  "#files summary{font-size:19px;font-weight:700;color:var(--ink);min-height:44px}",
  "#files>details>p{max-width:62ch}",
  ".f{padding-block:16px;border-bottom:1px solid var(--line)}",
  ".f b{display:block}",
  ".day{direction:ltr;display:grid;grid-template-columns:repeat(24,1fr);height:26px;margin-top:8px;border-radius:4px;overflow:hidden;background:var(--night)}",
  ".hrs{direction:ltr;display:grid;grid-template-columns:repeat(4,1fr);font-size:13px;color:var(--soft)}",
  ".f .row{margin-top:8px;align-items:center;justify-content:space-between}",
  ".f button,#undo{font-weight:500;min-height:44px;padding:8px 14px}",
  "#copies:not(:empty){margin-top:10px}",
  "#reply{margin-top:40px;padding:24px 20px;border-radius:10px;background:var(--night)}",
  "#reply h2{font-size:21px!important}",
  "#reply p{margin-top:8px;max-width:62ch}",
  "#reply fieldset{margin-top:18px}",
  "#reply .row{gap:4px 24px}",
  "#reply button{margin-top:4px}",
  "#summary{margin:18px 0 12px;padding:14px;border-radius:8px;background:var(--bg);font:inherit;font-size:15px;white-space:pre-wrap;overflow-wrap:anywhere}",
  "#hint{font-size:14px;font-weight:400;color:var(--soft)}",
  "#take p{margin-top:12px}",
  "#exact:not(:empty){margin-top:16px}",
  "#what,h2,h3,#verdict p,.f b,#take{overflow-wrap:anywhere}",
  ".pick{display:flex;gap:12px;align-items:center;min-height:44px;margin-bottom:12px}",
  ".pick input{width:20px;height:20px;flex:none;accent-color:var(--act)}",
  "#notes{margin-top:26px;font-size:14px;color:var(--soft);display:grid;gap:6px;max-width:66ch}",
  "#idle{display:grid;gap:22px;grid-template-columns:repeat(auto-fit,minmax(min(100%,220px),1fr))}",
  "#idle h2{font-size:19px;margin-bottom:6px}",
  "@media(max-width:480px){table{font-size:14px}th,td{padding-inline-end:8px}}",
  "</style>",
  "<main class=\"in\">",
  "  <section id=\"idle\">",
  "    <div><h2 data-t=\"looksTitle\">What it looks for</h2><p data-t=\"looks\">People sleep at night and are busy by day. A run of rows that is busy while all the others sleep was probably written on another clock.</p></div>",
  "    <div><h2 data-t=\"needsTitle\">What it needs</h2><p data-t=\"needs\">A few hundred rows from each source, with the date and time in one column.</p></div>",
  "    <div><h2 data-t=\"blindTitle\">What it cannot see</h2><p data-t=\"blind\">Gaps of one or two hours, and machines that run day and night. One person who works late can look like a wrong clock.</p></div>",
  "  </section>",
  "  <section id=\"result\" hidden aria-live=\"polite\">",
  "    <div id=\"verdict\"><h2></h2><p></p></div>",
  "    <div id=\"ask\">",
  "      <label for=\"zone\"><b id=\"where\" data-t=\"whereQ\">Where were the other rows recorded?</b><select id=\"zone\"></select><small id=\"hint\"></small></label>",
  "      <label for=\"order\" id=\"orderBox\"><b data-t=\"orderQ\">How are the dates written?</b><select id=\"order\"></select></label>",
  "    </div>",
  "    <div id=\"exact\"></div>",
  "    <div id=\"blocks\"></div>",
  "    <div id=\"take\">",
  "      <label id=\"alsoBox\" class=\"pick\"><input id=\"also\" type=\"checkbox\"><span></span></label>",
  "      <div class=\"row\"><button id=\"copy\" class=\"main\" type=\"button\" data-t=\"copy\">Copy the repaired column</button><button id=\"save\" type=\"button\" data-t=\"save\">Save the repaired file</button></div>",
  "      <div id=\"copies\" class=\"row\"></div>",
  "      <p id=\"status\" class=\"soft\" role=\"status\"></p>",
  "    </div>",
  "    <div id=\"files\"></div>",
  "    <div id=\"notes\"></div>",
  "    <section id=\"reply\">",
  "      <h2 data-t=\"replyTitle\">Did someone send you this page?</h2>",
  "      <p data-t=\"replyText\"></p>",
  "      <div id=\"asks\"></div>",
  "      <pre id=\"summary\"></pre>",
  "      <button id=\"replyCopy\" type=\"button\" data-t=\"replyCopy\">Copy the summary</button>",
  "      <p id=\"replySaid\" class=\"soft\" role=\"status\"></p>",
  "    </section>",
  "  </section>",
  "</main>",
  "",
  "<script>",
  "/*",
  " * ClockDoctor engine.",
  " *",
  " * Finds a run of rows in a table whose times were written in another time zone,",
  " * using only the daily rhythm of people: quiet at night, busy by day.",
  " *",
  " * It never decides a repair by itself. `analyse` only reports. `utcFit` needs the",
  " * person's answer to one question (where were the other rows recorded?), and",
  " * `repair` only does what it is told.",
  " *",
  " * Plain script, no dependencies: runs in a page, in Node, and in Apps Script.",
  " *",
  " * Words used below",
  " *   wall time  what the cell says, held as milliseconds as if it were UTC",
  " *   shift k    how many hours the block runs ahead of the other rows (minus = behind)",
  " *   profile    share of rows in each hour of the day, smoothed",
  " */",
  "var Clock = (function () {",
  "  'use strict';",
  "",
  "  var HOUR = 3600000, DAY = 24 * HOUR;",
  "",
  "  /* Every tuned number lives here. test/measure.js shows what they give. */",
  "  var LIMITS = {",
  "    minRows: 300,      // fewer timed rows than this: no verdict",
  "    minPart: 150,      // smallest block, and smallest remainder, that can be judged",
  "    maxShare: 0.55,    // of two near-equal halves either may be the odd one, so a little over half",
  "    maxCuts: 500,      // more natural borders than this is noise, not pasted files",
  "    pairCuts: 80,      // up to this many, neighbouring files are also tried together",
  "    quietShare: 0.16,  // the quietest 6 hours must hold less than this, or there is no night",
  "    minShift: 3,       // hours; closer than this, rhythm cannot see it",
  "    minGain: 0.10,     // how much better, per row, the block must fit once moved",
  "    maxLeft: 0.20,     // how badly the moved block may still fit",
  "    maxLeftShare: 0.28,// the same, as a share of how badly it fitted before",
  "    near: 0.10,        // when looking: shifts this share of the gain below the best tie with it",
  "    wide: 0.25,        // when answering: the same, wider, because the true gap must be inside",
  "    sideGap: 0.30,     // near 12 hours: both sides fit unless one is this share worse",
  "    strict: 0.7,       // for groups of mixed rows: how much less misfit is forgiven",
  "    alike: 0.06,       // the other groups may differ this much from each other",
  "    overlap: 0.35,     // share of the day the odd group must have in common with the others",
  "    minHint: 2,        // with the city known: the least shift, gain and misfit for a weak sign",
  "    hintGain: 0.06,",
  "    hintLeft: 0.35,",
  "    looseGain: 0.12,   // stricter minGain when the borders are guessed, not seen",
  "    maxBlocks: 400,",
  "    fewDays: 4,        // rows over fewer days than this: the edges of a day can pass for a shift",
  "    looseDays: 8,      // the same where borders are guessed, since the guess will pick the worst edges",
  "    looseShare: 0.02,  // and there a part must be this share of the table: a long table always has odd stretches",
  "    patchy: 4          // and there a run must differ this many times more than other runs of its length",
  "  };",
  "",
  "  /* ---------- reading a table ---------- */",
  "",
  "  function splitLine(text, delim) {",
  "    // Whole-text CSV reader: quotes may hold delimiters, quotes and line breaks.",
  "    var rows = [], row = [], cell = '', quoted = false, i = 0, n = text.length, c;",
  "    while (i < n) {",
  "      c = text[i];",
  "      if (quoted) {",
  "        if (c === '\"') {",
  "          if (text[i + 1] === '\"') { cell += '\"'; i++; } else quoted = false;",
  "        } else cell += c;",
  "      } else if (c === '\"' && cell === '') quoted = true;",
  "      else if (c === delim) { row.push(cell); cell = ''; }",
  "      else if (c === '\\n' || c === '\\r') {",
  "        if (c === '\\r' && text[i + 1] === '\\n') i++;",
  "        row.push(cell); rows.push(row); row = []; cell = '';",
  "      } else cell += c;",
  "      i++;",
  "    }",
  "    if (cell !== '' || row.length) { row.push(cell); rows.push(row); }",
  "    return rows;",
  "  }",
  "",
  "  function pickDelimiter(text) {",
  "    var lines = text.split(/\\r\\n|\\n|\\r/, 60).filter(function (l) { return l.trim(); });",
  "    if (lines.some(function (l) { return l.indexOf('\\t') >= 0; })) return '\\t';",
  "    // One pasted column: \"Nov 3, 2026 5:32 PM\" holds a comma that separates nothing.",
  "    var whole = lines.filter(function (l) { return readTime(l); }).length;",
  "    if (whole >= Math.max(1, (lines.length - 1) * 0.6)) return null;",
  "    var best = null, most = 0;",
  "    [',', ';', '|'].forEach(function (d) {",
  "      var hits = lines.filter(function (l) { return l.indexOf(d) >= 0; }).length;",
  "      var total = lines.reduce(function (s, l) { return s + l.split(d).length - 1; }, 0);",
  "      if (hits >= lines.length * 0.8 && total > most) { most = total; best = d; }",
  "    });",
  "    return best;",
  "  }",
  "",
  "  /** Text (pasted cells or a CSV file) to { rows, delim }. Row 1 of the sheet is rows[0]. */",
  "  function readTable(text) {",
  "    text = String(text).replace(/^\\uFEFF/, '');",
  "    var delim = pickDelimiter(text);",
  "    var rows = delim ? splitLine(text, delim)",
  "      : text.split(/\\r\\n|\\n|\\r/).map(function (l) { return [l]; });",
  "    while (rows.length && rows[rows.length - 1].every(function (c) { return !c.trim(); })) rows.pop();",
  "    return { rows: rows, delim: delim };",
  "  }",
  "",
  "  /* ---------- reading and rewriting one time ---------- */",
  "",
  "  var MONTHS = ['jan', 'feb', 'mar', 'apr', 'may', 'jun', 'jul', 'aug', 'sep', 'oct', 'nov', 'dec'];",
  "  // Arabic month names differ by region: Gulf and Egypt, the Levant and Iraq, Algeria and Tunisia, Morocco.",
  "  var MONTHS_AR = [",
  "    ['يناير', 'فبراير', 'مارس', 'أبريل', 'مايو', 'يونيو', 'يوليو', 'أغسطس', 'سبتمبر', 'أكتوبر', 'نوفمبر', 'ديسمبر'],",
  "    ['كانون الثاني', 'شباط', 'آذار', 'نيسان', 'أيار', 'حزيران', 'تموز', 'آب', 'أيلول', 'تشرين الأول', 'تشرين الثاني', 'كانون الأول'],",
  "    ['جانفي', 'فيفري', 'مارس', 'أفريل', 'ماي', 'جوان', 'جويلية', 'أوت', 'سبتمبر', 'أكتوبر', 'نوفمبر', 'ديسمبر'],",
  "    ['يناير', 'فبراير', 'مارس', 'أبريل', 'ماي', 'يونيو', 'يوليوز', 'غشت', 'شتنبر', 'أكتوبر', 'نونبر', 'دجنبر'],",
  "    ['يناير', 'فبراير', 'مارس', 'إبريل', 'مايو', 'يونيه', 'يوليه', 'أغسطس', 'سبتمبر', 'أكتوبر', 'نوفمبر', 'ديسمبر']",
  "  ];",
  "  function bare(s) { return s.replace(/[أإآ]/g, 'ا'); }   // many people leave the hamza out",
  "  var MON = '(jan(?:uary)?|feb(?:ruary)?|mar(?:ch)?|apr(?:il)?|may|june?|july?|aug(?:ust)?|sept?(?:ember)?|oct(?:ober)?|nov(?:ember)?|dec(?:ember)?|' + [].concat.apply([], MONTHS_AR).map(function (m) {",
  "    return m.replace(/[أإآ]/g, '[أإآا]');",
  "  }).join('|') + ')';",
  "  var GAP = '(T|[,،]? +)';",
  "  var TIME = [['h', '(\\\\d{1,2})'], ['', '(:)'], ['m', '(\\\\d{2})'], ['', '(:|)'], ['s', '(\\\\d{2}|)'],",
  "    ['', '((?:[.,]\\\\d+)?)'], ['', '( *)'], ['ap', '(am|pm|a\\\\.m\\\\.|p\\\\.m\\\\.|ص|م|)'], ['', '( *)'],",
  "    ['zone', '((?:utc|gmt)[+-]\\\\d{1,2}(?::?\\\\d{2})?|z|utc|gmt|est|edt|cdt|mst|mdt|pst|pdt|cet|cest|eet|eest|msk|jst|gst|[+-]\\\\d{2}(?::?\\\\d{2})?|)']];",
  "",
  "  // Names that mean one thing everywhere. CST, IST, BST and AST do not, so they are not read.",
  "  var MARKS = { Z: 0, UTC: 0, GMT: 0, EST: -300, EDT: -240, CDT: -300, MST: -420, MDT: -360, PST: -480, PDT: -420, CET: 60, CEST: 120, EET: 120, EEST: 180, MSK: 180, JST: 540, GST: 240 };",
  "  /** Minutes ahead of UTC that the cell itself names, or null when it names nothing. */",
  "  function markOf(t) {",
  "    var mark = t ? part(t, 'zone').toUpperCase() : '';",
  "    if (!mark) return null;",
  "    if (MARKS[mark] !== undefined) return MARKS[mark];",
  "    var m = /([+-])(\\d{1,2}):?(\\d{2})?$/.exec(mark);",
  "    return (m[1] === '-' ? -1 : 1) * (+m[2] * 60 + +(m[3] || 0));",
  "  }",
  "",
  "  var DAYS = ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'];",
  "  var DAYS_AR = ['الأحد', 'الاثنين', 'الثلاثاء', 'الأربعاء', 'الخميس', 'الجمعة', 'السبت'];",
  "  var WEEKDAY = '(sun(?:day)?|mon(?:day)?|tue(?:s(?:day)?)?|wed(?:nesday)?|thu(?:r(?:s(?:day)?)?)?|fri(?:day)?|sat(?:urday)?|' +",
  "    'ال[أا]حد|ال[إا]ثنين|الثلاثاء|ال[أا]ربعاء|الخميس|الجمعة|السبت|)';",
  "",
  "  function shape(name, parts) {",
  "    parts = [['', '( *)'], ['W', WEEKDAY], ['', '(\\\\.?[,،]? *)']].concat(parts, TIME, [['', '( *)']]);",
  "    return {",
  "      name: name,",
  "      keys: parts.map(function (p) { return p[0]; }),",
  "      re: new RegExp('^' + parts.map(function (p) { return p[1]; }).join('') + '$', 'i')",
  "    };",
  "  }",
  "",
  "  // Every character sits in some group, so a cell can be rebuilt piece by piece.",
  "  var SHAPES = [",
  "    shape('ymd', [['Y', '(\\\\d{4})'], ['', '([-/.])'], ['M', '(\\\\d{1,2})'], ['', '([-/.])'], ['D', '(\\\\d{1,2})'], ['', GAP]]),",
  "    shape('num', [['A', '(\\\\d{1,2})'], ['', '([-/.])'], ['B', '(\\\\d{1,2})'], ['', '([-/.])'], ['Y', '(\\\\d{4}|\\\\d{2})'], ['', GAP]]),",
  "    shape('dMy', [['D', '(\\\\d{1,2})'], ['', '([- ]+)'], ['Mon', MON], ['', '([-,، ]+)'], ['Y', '(\\\\d{4}|\\\\d{2})'], ['', GAP]]),",
  "    shape('Mdy', [['Mon', MON], ['', '( +)'], ['D', '(\\\\d{1,2})'], ['', '([,،]? +)'], ['Y', '(\\\\d{4})'], ['', GAP]])",
  "  ];",
  "",
  "  function plainDigits(s) {",
  "    return s.replace(/[\\u0660-\\u0669]/g, function (c) { return String(c.charCodeAt(0) - 0x660); })",
  "      .replace(/[\\u200e\\u200f\\u202a-\\u202e\\u00a0\\u202f]/g, ' ');",
  "  }",
  "",
  "  /** One cell to its pieces, or null when it does not hold a date and a time. */",
  "  function readTime(cell) {",
  "    if (cell.length > 60 || cell.length < 10) return null;",
  "    var plain = plainDigits(cell), i, m;",
  "    for (i = 0; i < SHAPES.length; i++) {",
  "      m = SHAPES[i].re.exec(plain);",
  "      if (m) return { shape: SHAPES[i], parts: m.slice(1), cell: cell };",
  "    }",
  "    return null;",
  "  }",
  "",
  "  function part(t, key) { return t.parts[t.shape.keys.indexOf(key)]; }",
  "",
  "  function wallOf(t, order) {",
  "    var Y = +part(t, 'Y'), M, D, h = +part(t, 'h'), mi = +part(t, 'm'), s = +(part(t, 's') || 0);",
  "    var ap = part(t, 'ap').toLowerCase();",
  "    if (Y < 100) Y += 2000;",
  "    if (t.shape.name === 'num') {",
  "      M = +part(t, order === 'mdy' ? 'A' : 'B');",
  "      D = +part(t, order === 'mdy' ? 'B' : 'A');",
  "    } else {",
  "      D = +part(t, 'D');",
  "      M = t.shape.name === 'ymd' ? +part(t, 'M') : monthOf(part(t, 'Mon'));",
  "    }",
  "    if (ap) {",
  "      if (h < 1 || h > 12) return NaN;",
  "      h = h % 12 + (ap[0] === 'p' || ap[0] === 'م' ? 12 : 0);",
  "    }",
  "    if (M < 1 || M > 12 || D < 1 || D > 31 || h > 23 || mi > 59 || s > 59) return NaN;",
  "    var ms = Date.UTC(Y, M - 1, D, h, mi, s);",
  "    return new Date(ms).getUTCDate() === D ? ms : NaN;",
  "  }",
  "",
  "  function monthOf(name) {",
  "    var m = MONTHS.indexOf(name.slice(0, 3).toLowerCase()) + 1;",
  "    for (var i = 0; !m && i < MONTHS_AR.length; i++) m = MONTHS_AR[i].map(bare).indexOf(bare(name)) + 1;",
  "    return m;",
  "  }",
  "",
  "  /** The same cell, in the same style, at another wall time. */",
  "  function writeTime(t, wall, order, padded, bareTime) {",
  "    var d = new Date(wall), h = d.getUTCHours(), at = 0;",
  "    var ap = part(t, 'ap'), arabic = /[\\u0660-\\u0669]/.test(t.cell);",
  "    var mon = d.getUTCMonth() + 1, day = d.getUTCDate();",
  "    var text = t.shape.keys.map(function (key, i) {",
  "      var old = t.cell.substr(at, t.parts[i].length), v = null;",
  "      at += t.parts[i].length;",
  "      if (bareTime && key === 'zone') return '';   // the time is on the city's own clock now",
  "      if (!key || !old) return old;",
  "      if (key === 'W') return dayLike(old, d.getUTCDay());",
  "      if (key === 'Y') v = old.length === 2 ? pad(d.getUTCFullYear() % 100) : String(d.getUTCFullYear());",
  "      else if (key === 'M') v = num(mon, 'M');",
  "      else if (key === 'D') v = num(day, 'D');",
  "      else if (key === 'A') v = num(order === 'mdy' ? mon : day, 'A');",
  "      else if (key === 'B') v = num(order === 'mdy' ? day : mon, 'B');",
  "      else if (key === 'h') v = num(ap ? (h % 12 || 12) : h, 'h');",
  "      else if (key === 'm') v = pad(d.getUTCMinutes());",
  "      else if (key === 's') v = pad(d.getUTCSeconds());",
  "      else if (key === 'Mon') return monthLike(old, mon, padded);",
  "      else if (key === 'ap') return halfLike(old, h >= 12);",
  "      if (v === null) return old;",
  "      return arabic ? v.replace(/\\d/g, function (c) { return String.fromCharCode(0x660 + +c); }) : v;",
  "    }).join('');",
  "    return bareTime ? text.replace(/\\s+$/, '') : text;",
  "    function num(v, key) { return padded[t.shape.name + key] ? pad(v) : String(v); }",
  "  }",
  "",
  "  function pad(n) { return (n < 10 ? '0' : '') + n; }",
  "",
  "  var LONG = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'];",
  "  function monthLike(old, mon, style) {",
  "    if (/[\\u0600-\\u06ff]/.test(old)) {",
  "      var ar = MONTHS_AR[style.region || 0][mon - 1];",
  "      return style.bare ? bare(ar) : ar;",
  "    }",
  "    var name = LONG[mon - 1];",
  "    if (old.length <= 4 && old.toLowerCase() !== 'june' && old.toLowerCase() !== 'july') name = name.slice(0, 3);",
  "    if (old === old.toUpperCase()) return name.toUpperCase();",
  "    return old === old.toLowerCase() ? name.toLowerCase() : name;",
  "  }",
  "  function dayLike(old, day) {",
  "    if (/[\\u0600-\\u06ff]/.test(old)) return DAYS_AR[day];",
  "    var name = /day$/i.test(old) ? DAYS[day] : DAYS[day].slice(0, 3);",
  "    return old === old.toUpperCase() ? name.toUpperCase() : old === old.toLowerCase() ? name.toLowerCase() : name;",
  "  }",
  "  function halfLike(old, pm) {",
  "    if (old === 'ص' || old === 'م') return pm ? 'م' : 'ص';",
  "    return old.replace(/^[ap]/i, function (c) {",
  "      var v = pm ? 'p' : 'a';",
  "      return c === c.toUpperCase() ? v.toUpperCase() : v;",
  "    });",
  "  }",
  "",
  "  /* ---------- finding the time column ---------- */",
  "",
  "  /**",
  "   * Where the times are, best first: [{ id, col, date, name, count }].",
  "   * `col` is the column with the time. `date` is set when the date sits in another column,",
  "   * as in most attendance exports; the two are then read as one cell.",
  "   */",
  "  function timeColumns(table) {",
  "    var rows = table.rows, width = 0, both = [], dates = [], times = [], out, c, r, step = Math.max(1, Math.floor(rows.length / 400));",
  "    rows.forEach(function (row) { if (row.length > width) width = row.length; });",
  "    for (c = 0; c < width; c++) {",
  "      var full = 0, hit = 0, day = 0, clock = 0, seen = {}, top = 0, t;",
  "      for (r = 0; r < rows.length; r += step) {",
  "        var cell = rows[r][c];",
  "        if (cell === undefined || !cell.trim()) continue;",
  "        full++;",
  "        if ((t = readTime(cell))) hit++;",
  "        else if (readTime(cell.trim() + ' 00:00')) { day++; continue; }",
  "        else if (/:/.test(cell) && (t = readTime('2026-01-01 ' + cell.trim()))) clock++;",
  "        else continue;",
  "        var at = ['h', 'm', 's', 'ap'].map(function (key) { return part(t, key); }).join(':');",
  "        seen[at] = (seen[at] || 0) + 1;",
  "        top = Math.max(top, seen[at]);",
  "      }",
  "      var most = Math.max(hit, day, clock);",
  "      if (most && most >= (full - 1) * 0.6) (most === hit ? both : most === day ? dates : times).push({ id: String(c), col: c, count: most, same: most > 20 && top > most * 0.9 });",
  "    }",
  "    out = both;",
  "    times.forEach(function (t) {",
  "      // The date that belongs to a time is the closest one on its left, or else on its right.",
  "      var left = dates.filter(function (d) { return d.col < t.col; }), d = left.length ? left[left.length - 1] : dates[0];",
  "      if (d) out.push({ id: d.col + '+' + t.col, col: t.col, date: d.col, count: Math.min(t.count, d.count), same: t.same });",
  "    });",
  "    out.forEach(function (x) {",
  "      if (x.date !== undefined) x.chain = out.filter(function (y) { return y.date === x.date && y.col < x.col; }).map(function (y) { return y.col; });",
  "    });",
  "    // A full repaired column of ours is the one to trust, so it goes before the old one.",
  "    out.forEach(function (x) {",
  "      x.name = headerOf(table, x);",
  "      x.ours = /\\((repaired|مصحَّح)([,،].*)?\\)\\s*$/.test(x.name);",
  "    });",
  "    // \"Duration: 1:33:00\" beside a date is a length, not a time of day.",
  "    out = out.filter(function (x) { return x.date === undefined || !/\\b(duration|elapsed|length|runtime)\\b|مدة/i.test(x.name); });",
  "    return out.sort(function (a, b) {",
  "      // One and the same time in every row (00:00, 23:59:59) means that only the date is real.",
  "      return a.same - b.same || b.count - a.count || b.ours - a.ours || (a.date !== undefined) - (b.date !== undefined) || a.col - b.col;",
  "    });",
  "  }",
  "",
  "  /** The text that holds the time: one cell, or a date cell and a time cell read as one. */",
  "  function textAt(table, where, r) {",
  "    var row = table.rows[r], time = row[where.col] || '';",
  "    if (where.date === undefined) return time;",
  "    var date = row[where.date] || '';",
  "    return date.trim() && time.trim() ? date.trim() + ' ' + time.trim() : '';",
  "  }",
  "",
  "  function headerRow(table, where) {",
  "    var first = 0, r;",
  "    while (first < table.rows.length && !readTime(textAt(table, where, first))) first++;",
  "    // The first rows of data may hold no time (\"NA\", or a year the page cannot read), so look above them.",
  "    for (r = first - 1; r >= 0; r--) {",
  "      var cell = (table.rows[r][where.col] || '').trim();",
  "      if (/[a-z\\u00c0-\\uffff]/i.test(cell) && !/^[-+]?\\d/.test(cell) && !/^(n\\/?a|nan|nat|null|nil|none|unknown)$/i.test(cell)) return r;",
  "    }",
  "    return first < 30 ? first - 1 : -1;",
  "  }",
  "  function headerOf(table, where) {",
  "    var r = headerRow(table, where);",
  "    return r >= 0 ? (table.rows[r][where.col] || '').trim() : '';",
  "  }",
  "",
  "  /** Read one column into wall times, settling day/month order from the data. */",
  "  function readColumn(table, where, order) {",
  "    var head = headerRow(table, where), cells = [], padded = {}, arabic = [], late = 0, r, t;",
  "    var aBig = 0, bBig = 0, nums = 0, zoned = 0, unread = 0;",
  "    for (r = 0; r < table.rows.length; r++) {",
  "      var raw = textAt(table, where, r);",
  "      t = r > head ? readTime(raw) : null;",
  "      if (t) {",
  "        if (/[\\u0600-\\u06ff]/.test(part(t, 'Mon') || '')) arabic.push(part(t, 'Mon'));",
  "        t.shape.keys.forEach(function (key, i) {",
  "          if (!/^[MDABh]$/.test(key)) return;",
  "          var id = t.shape.name + key;",
  "          if (padded[id] === undefined) padded[id] = true;",
  "          if (t.parts[i].length === 1) padded[id] = false;",
  "        });",
  "        if (t.shape.name === 'num') {",
  "          nums++;",
  "          if (+part(t, 'A') > 12) aBig++;",
  "          if (+part(t, 'B') > 12) bBig++;",
  "        }",
  "        if (part(t, 'zone')) zoned++;",
  "      } else if (r > head && raw.trim()) unread++;",
  "      cells.push(t);",
  "    }",
  "    if (arabic.length) {",
  "      // The region whose names fit most cells, and whether they are written with the hamza.",
  "      var fits = MONTHS_AR.map(function (names) { return arabic.filter(function (m) { return names.map(bare).indexOf(bare(m)) >= 0; }).length; });",
  "      padded.region = fits.indexOf(Math.max.apply(null, fits));",
  "      padded.bare = !arabic.some(function (m) { return /[أإآ]/.test(m); }) && arabic.some(function (m) { return !MONTHS_AR.some(function (names) { return names.indexOf(m) >= 0; }); });",
  "    }",
  "    var unsure = nums > 0 && !aBig && !bBig;",
  "    if (!order) {",
  "      if (unsure) order = span(cells, 'mdy') < span(cells, 'dmy') ? 'mdy' : 'dmy';",
  "      else order = bBig > aBig ? 'mdy' : 'dmy';",
  "    }",
  "    var wall = cells.map(function (x) { return x ? wallOf(x, order) : NaN; });",
  "    if (where.chain && where.chain.length) wall.forEach(function (w, r) {",
  "      var days = w === w ? nightsBefore(table.rows[r], where) : 0;",
  "      if (days) { wall[r] += days * DAY; late++; }",
  "    });",
  "    return { id: where.id, col: where.col, date: where.date, head: head, name: headerOf(table, where), cells: cells, wall: wall, order: order,",
  "      orderUnsure: unsure, orderMixed: aBig > 0 && bBig > 0, padded: padded, zoned: zoned, unread: unread, late: late };",
  "  }",
  "",
  "  /**",
  "   * One date for \"in\" and \"out\": an out at 06:00 after an in at 22:00 is on the next day.",
  "   * Only a shift of up to 12 hours counts, so that columns in another order are left alone.",
  "   */",
  "  function nightsBefore(row, where) {",
  "    var days = 0, last = null;",
  "    where.chain.concat(where.col).forEach(function (c) {",
  "      var t = readTime('2026-01-01 ' + (row[c] || '').trim()), at = t ? wallOf(t, 'dmy') % DAY : NaN;",
  "      if (at !== at) return;",
  "      if (last !== null && at < last && at + DAY - last <= 12 * HOUR) days++;",
  "      last = at;",
  "    });",
  "    return days;",
  "  }",
  "  function span(cells, order) {",
  "    var lo = Infinity, hi = -Infinity;",
  "    cells.forEach(function (t) {",
  "      var w = t ? wallOf(t, order) : NaN;",
  "      if (w < lo) lo = w;",
  "      if (w > hi) hi = w;",
  "    });",
  "    return hi - lo;",
  "  }",
  "",
  "  /* ---------- natural borders between pasted files ---------- */",
  "",
  "  /**",
  "   * Rows (as positions in `at`) where one file likely ends and the next begins:",
  "   * the clock jumps back, a label column changes, or the way of writing times changes.",
  "   */",
  "  function findCuts(table, column, at) {",
  "    var n = at.length, most = Math.min(400, Math.max(40, n / 100)), wall = column.wall, cuts = {}, i, up = 0, down = 0, d;",
  "    var lo = Infinity, hi = -Infinity;",
  "    for (i = 0; i < n; i++) { lo = Math.min(lo, wall[at[i]]); hi = Math.max(hi, wall[at[i]]); }",
  "    for (i = 1; i < n; i++) { d = wall[at[i]] - wall[at[i - 1]]; if (d > 0) up++; else if (d < 0) down++; }",
  "    if (Math.min(up, down) <= 0.12 * (up + down)) {",
  "      var sign = up >= down ? 1 : -1, jump = Math.max(16 * HOUR, (hi - lo) * 0.05);",
  "      take(function (a, b) { return (wall[b] - wall[a]) * sign < -jump; });",
  "    }",
  "    take(function (a, b) { return style(a) !== style(b); });",
  "    var width = 0;",
  "    at.forEach(function (r) { width = Math.max(width, table.rows[r].length); });",
  "    for (var c = 0; c < width; c++) if (c !== column.col && c !== column.date) labelCuts(c);",
  "    return Object.keys(cuts).map(Number).sort(function (a, b) { return a - b; });",
  "",
  "    function style(r) {",
  "      var t = column.cells[r];",
  "      return t.shape.name + (part(t, 's') ? 's' : '') + (part(t, 'ap') ? 'p' : '') + (/T/.test(t.cell) ? 'T' : '');",
  "    }",
  "    function labelCuts(c) {",
  "      var seen = {}, kinds = 0;",
  "      for (var j = 0; j < n; j++) {",
  "        var v = table.rows[at[j]][c] || '';",
  "        if (!seen['$' + v]) { seen['$' + v] = 1; if (++kinds > most) return; }",
  "      }",
  "      if (kinds > 1) take(function (a, b) { return (table.rows[a][c] || '') !== (table.rows[b][c] || ''); });",
  "    }",
  "    function take(isBorder) {",
  "      var found = [];",
  "      for (var j = 1; j < n; j++) if (isBorder(at[j - 1], at[j])) { found.push(j); if (found.length > most) return; }",
  "      found.forEach(function (j) { cuts[j] = 1; });",
  "    }",
  "  }",
  "",
  "  /* ---------- the rhythm ---------- */",
  "",
  "  function hourOf(ms) { return Math.floor(((ms % DAY) + DAY) % DAY / HOUR); }",
  "  function mod24(x) { return ((x % 24) + 24) % 24; }",
  "",
  "  function profile(counts) {",
  "    var total = 0, out = [], h;",
  "    for (h = 0; h < 24; h++) total += counts[h];",
  "    for (h = 0; h < 24; h++) {",
  "      var s = (counts[mod24(h - 1)] + 2 * counts[h] + counts[mod24(h + 1)]) / 4;",
  "      out.push(0.96 * (total ? s / total : 1 / 24) + 0.04 / 24);",
  "    }",
  "    return out;",
  "  }",
  "",
  "  function quietest(p) {",
  "    var best = 1, h, k, s;",
  "    for (h = 0; h < 24; h++) {",
  "      for (s = 0, k = 0; k < 6; k++) s += p[mod24(h + k)];",
  "      best = Math.min(best, s);",
  "    }",
  "    return best;",
  "  }",
  "",
  "  /** How well the block fits the others at each shift, and the shifts that are about as good. */",
  "  function compare(blockCounts, restCounts) {",
  "    var p = profile(restCounts), q = profile(blockCounts), n = 0, own = 0, fit = [], h, k, best = 0;",
  "    for (h = 0; h < 24; h++) { n += blockCounts[h]; }",
  "    for (h = 0; h < 24; h++) own += blockCounts[h] / n * Math.log(q[h]);",
  "    for (k = 0; k < 24; k++) {",
  "      fit[k] = 0;",
  "      for (h = 0; h < 24; h++) fit[k] += blockCounts[h] / n * Math.log(p[mod24(h - k)]);",
  "      if (fit[k] > fit[best]) best = k;",
  "    }",
  "    var mid = best > 12 ? best - 24 : best, gain = fit[best] - fit[0];",
  "    var near = reach(LIMITS.near * gain + 5 / n), slack = LIMITS.wide * gain + 8 / n, far = reach(slack);",
  "    return { n: n, p: p, fit: fit, best: mid, near: near, lo: far[0], hi: far[1], slack: slack,",
  "      gain: gain, left: own - fit[best], before: own - fit[0], quiet: quietest(p) };",
  "",
  "    function reach(slack) {",
  "      var lo = 0, hi = 0, least = fit[best] - slack;",
  "      while (lo > -12 && fit[mod24(best + lo - 1)] >= least) lo--;",
  "      while (hi < 12 && fit[mod24(best + hi + 1)] >= least) hi++;",
  "      return [mid + lo, mid + hi];",
  "    }",
  "  }",
  "",
  "  /** Is this block on another clock? `ease` above 1 forgives a poorer fit. */",
  "  function outOfStep(c, loose, ease) {",
  "    var clear = c.near[1] <= -LIMITS.minShift || c.near[0] >= LIMITS.minShift;",
  "    return clear && c.quiet < LIMITS.quietShare &&",
  "      c.gain >= (loose ? LIMITS.looseGain : LIMITS.minGain) &&",
  "      c.left <= LIMITS.maxLeft * (ease || 1) && c.left <= c.before * LIMITS.maxLeftShare * (ease || 1);",
  "  }",
  "",
  "  /**",
  "   * A weaker sign, looked for only when the city is known and nothing else was found: the",
  "   * block is clearly off, and the city's own distance from UTC is among the hours that fit.",
  "   */",
  "  function fitsHint(c, k, ease) {",
  "    var near = k < 0 ? c.near[1] <= -LIMITS.minHint : c.near[0] >= LIMITS.minHint;",
  "    var there = Math.max(c.fit[mod24(Math.floor(k))], c.fit[mod24(Math.ceil(k))]);",
  "    return near && there >= c.fit[mod24(c.best)] - c.slack && c.quiet < LIMITS.quietShare &&",
  "      c.gain >= LIMITS.hintGain && c.left <= LIMITS.maxLeft * ease && c.left <= c.before * LIMITS.hintLeft * ease;",
  "  }",
  "",
  "  /* ---------- finding the block ---------- */",
  "",
  "  function analyse(table, options) {",
  "    options = options || {};",
  "    var columns = timeColumns(table);",
  "    if (!columns.length) return { verdict: 'notime', blocks: [], columns: columns, table: table };",
  "    var where = columns.filter(function (x) { return x.id === String(options.col); })[0] || columns[0];",
  "    var column = readColumn(table, where, options.order), at = [], r;",
  "    var marked = [];",
  "    for (r = 0; r < column.wall.length; r++) {",
  "      if (column.wall[r] === column.wall[r]) (part(column.cells[r], 'zone') ? marked : at).push(r);",
  "    }",
  "    // Many cells at exactly 00:00 mean \"no time given\", not midnight.",
  "    var timed = function (list) {",
  "      var start = list.filter(function (r) { return column.wall[r] % DAY === 0; }).length;",
  "      var zero = list.filter(function (r) { return hourOf(column.wall[r]) === 0; }).length;",
  "      return start > list.length * 0.03 && start > zero * 0.6 ? list.filter(function (r) { return column.wall[r] % DAY !== 0; }) : list;",
  "    };",
  "    var named = null, blank = at.length + marked.length;",
  "    at = timed(at); marked = timed(marked);",
  "    blank -= at.length + marked.length;",
  "    var result = { verdict: 'ok', blocks: [], columns: columns, column: column, table: table, at: at,",
  "      zoned: marked.length, blank: blank, unread: column.unread };",
  "    if (marked.length) {",
  "      result.marks = marksIn(column, marked, at.length);",
  "      named = at.length ? 'marks' : 'zoned';",
  "    }",
  "    if (at.length < LIMITS.minRows) {",
  "      result.verdict = named || 'few';",
  "      return result;",
  "    }",
  "",
  "    var dayOf = function (r) { return Math.floor(column.wall[r] / DAY); };",
  "    var hours = at.map(function (r) { return hourOf(column.wall[r]); }), days = at.map(dayOf);",
  "    var cuts = [0].concat(findCuts(table, column, at), [at.length]);",
  "    if (cuts.length > LIMITS.maxCuts) cuts = [0, at.length];",
  "",
  "    var found = search(hours, cuts, cuts.length > LIMITS.pairCuts ? 'files' : 'runs', undefined, days);",
  "    if (!found.blocks.length) {",
  "      // No run of rows is off. Rows of several files may be mixed, as after sorting by time.",
  "      var mixed = byLabel(table, column, at, columns);",
  "      result.alone = cuts.length === 2 && !mixed.labels;",
  "      // `city` is a zone name. `ahead`, its hours ahead of UTC, serves where Intl is missing.",
  "      var k = options.city ? -offsetAt(options.city, column.wall[at[at.length >> 1]]) / 60 : -(options.ahead || 0);",
  "      if (!mixed.found && Math.abs(k) >= LIMITS.minShift) {",
  "        var hinted = function (c, ease) { return fitsHint(c, k, ease || 1) || fitsHint(c, -k, ease || 1); };",
  "        var weak = search(hours, cuts, cuts.length > LIMITS.pairCuts ? 'files' : 'runs', hinted);",
  "        if (weak.blocks.length) found = weak;",
  "        else mixed = byLabel(table, column, at, columns, hinted);",
  "        if (weak.blocks.length || mixed.found) result.why = 'city';",
  "      }",
  "      if (mixed.found) { found = mixed.found; result.at = at = mixed.at; }",
  "    }",
  "    result.files = filesOf(table, column, result.at, columns, found.cuts || cuts, found);",
  "    var rest = countsOf(found.hours, 0, at.length, found.flagged);",
  "    result.rest = { n: sum(rest), counts: rest, profile: profile(rest) };",
  "    result.flagged = found.flagged;",
  "    result.blocks = found.blocks;",
  "    if (!result.blocks.length) result.verdict = named || (quietest(profile(rest)) >= LIMITS.quietShare ? 'flat' : 'ok');",
  "    if (result.blocks.length) {",
  "      result.verdict = 'blocks';",
  "      result.blocks.forEach(function (b) {",
  "        b.first = at[b.from] + 1;   // row numbers as the spreadsheet shows them",
  "        b.last = at[b.to - 1] + 1;",
  "        b.rows = b.to - b.from;",
  "        b.scattered = !!found.label;",
  "        b.label = found.label ? found.label(b) : labelOf(table, column, at, b);",
  "      });",
  "      // A firm alarm needs borders that can be seen, and enough days on both sides of them.",
  "      days = at.map(dayOf);",
  "      var others = distinct(days.filter(function (d, i) { return !result.flagged[i]; }), 0, Infinity);",
  "      result.blocks.forEach(function (b) {",
  "        b.why = result.why || (others < LIMITS.fewDays || distinct(days, b.from, b.to) < LIMITS.fewDays ? 'days' : b.seen ? '' : 'edges');",
  "        b.firm = !b.why;",
  "      });",
  "      result.unsure = !result.blocks.some(function (b) { return b.firm; });",
  "      result.why = result.unsure ? result.blocks[0].why : '';",
  "    }",
  "    return result;",
  "  }",
  "",
  "  /**",
  "   * Every block that is out of step.",
  "   *   'runs'    neighbouring files may form one block, and a block may lack clear borders",
  "   *   'files'   many files: each is judged alone, then odd neighbours are joined",
  "   *   'labels'  groups of mixed rows: judged alone, more strictly, and never joined",
  "   */",
  "  function search(hours, cuts, mode, test, days) {",
  "    var n = hours.length, flagged = new Uint8Array(n), blocks = [], found, i, x;",
  "    while (blocks.length < LIMITS.maxBlocks && (found = nextBlock(hours, cuts, flagged, mode, test, days))) {",
  "      for (i = found.from; i < found.to; i++) flagged[i] = 1;",
  "      blocks.push(found);",
  "    }",
  "    if (sum(countsOf(hours, 0, n, flagged)) < n / 2) blocks = swapSides(blocks, hours, flagged, mode === 'runs' ? null : cuts, test);",
  "",
  "    // Judge every block again now that the other odd blocks are out of the remainder.",
  "    var rest = countsOf(hours, 0, n, flagged);",
  "    for (i = 0; i < blocks.length; i++) {",
  "      var b = blocks[i];",
  "      b.counts = countsOf(hours, b.from, b.to);",
  "      b.match = compare(b.counts, rest);",
  "      if (judge(b.match, mode === 'labels' ? 1 : 1.5, test)) continue;",
  "      for (x = b.from; x < b.to; x++) flagged[x] = 0;",
  "      blocks.splice(i, 1);",
  "      rest = countsOf(hours, 0, n, flagged);",
  "      i = -1;",
  "    }",
  "    blocks.sort(function (a, b) { return a.from - b.from; });",
  "    if (mode === 'files') for (i = 1; i < blocks.length; i++) {",
  "      var p = blocks[i - 1], q = blocks[i];",
  "      if (p.to !== q.from || q.match.best < p.match.near[0] || q.match.best > p.match.near[1]) continue;",
  "      p.to = q.to;",
  "      p.counts = countsOf(hours, p.from, p.to);",
  "      p.match = compare(p.counts, rest);",
  "      blocks.splice(i--, 1);",
  "    }",
  "    return { blocks: blocks, flagged: flagged, hours: hours, cuts: mode === 'labels' ? cuts : null };",
  "  }",
  "",
  "  /**",
  "   * Rows that name their zone need no rhythm: they can be converted exactly.",
  "   *   list    their rows          names   the marks they carry, the commonest first",
  "   *   plain   how many rows carry none",
  "   *   mixed   the marks cannot all be one place in summer and in winter",
  "   */",
  "  function marksIn(column, list, plain) {",
  "    var kinds = {}, lo = Infinity, hi = -Infinity;",
  "    list.forEach(function (r) {",
  "      var name = part(column.cells[r], 'zone').toUpperCase().replace(/^Z$/, 'UTC'), m = markOf(column.cells[r]);",
  "      kinds[name] = (kinds[name] || 0) + 1;",
  "      lo = Math.min(lo, m); hi = Math.max(hi, m);",
  "    });",
  "    return { list: list, rows: list.length, plain: plain, mixed: plain > 0 || hi - lo > 60,",
  "      names: Object.keys(kinds).sort(function (a, b) { return kinds[b] - kinds[a]; }) };",
  "  }",
  "",
  "  /** How many different days, counted only as far as it matters. */",
  "  function distinct(days, from, to) {",
  "    var seen = {}, n = 0;",
  "    for (var i = from; i < Math.min(to, days.length) && n < 30; i++) if (!seen[days[i]]) { seen[days[i]] = 1; n++; }",
  "    return n;",
  "  }",
  "",
  "  function judge(match, ease, test) { return test ? test(match, ease) : outOfStep(match, false, ease); }",
  "",
  "  /** Try each column that could name a source (\"Branch\", \"System\") and put its groups side by side. */",
  "  function byLabel(table, column, at, columns, test) {",
  "    var best = null, labels = 0, width = 0, top = 0;",
  "    at.forEach(function (r) { width = Math.max(width, table.rows[r].length); });",
  "    for (var c = 0; c < width; c++) {",
  "      if (c === column.col || columns.some(function (x) { return x.col === c || x.date === c; })) continue;",
  "      var groups = groupBy(table, at, c);",
  "      if (!groups) continue;",
  "      labels++;",
  "      var order = [], cuts = [0];",
  "      groups.forEach(function (g) { order = order.concat(g.at); cuts.push(order.length); });",
  "      var hours = order.map(function (r) { return hourOf(column.wall[r]); });",
  "      var found = search(hours, cuts, 'labels', test);",
  "      if (!sameLife(found, cuts)) continue;",
  "      var score = found.blocks.reduce(function (s, b) { return s + b.match.gain * b.match.n; }, 0);",
  "      if (score > top) { top = score; best = { at: order, found: found, col: c }; }",
  "    }",
  "    if (best) {",
  "      var name = column.head >= 0 ? (table.rows[column.head][best.col] || '').trim() : '';",
  "      best.found.label = function (b) {",
  "        var v = (table.rows[best.at[b.from]][best.col] || '').trim() || '?';",
  "        return name ? name + ': ' + v : v;",
  "      };",
  "      return { found: best.found, at: best.at, labels: labels };",
  "    }",
  "    return { labels: labels };",
  "  }",
  "",
  "  /**",
  "   * \"Shift\", \"Meal\" or \"Product\" columns follow the clock for an honest reason. They give",
  "   * themselves away: their groups differ from each other, or fill the hours the others leave.",
  "   * Files from different systems do neither.",
  "   */",
  "  function sameLife(found, cuts) {",
  "    if (!found.blocks.length) return false;",
  "    var hours = found.hours, rest = countsOf(hours, 0, hours.length, found.flagged), p = profile(rest), i, h;",
  "    var before = Math.min.apply(null, found.blocks.map(function (b) { return b.match.before; }));",
  "    for (i = 0; i + 1 < cuts.length; i++) {",
  "      if (found.flagged[cuts[i]]) continue;",
  "      var c = countsOf(hours, cuts[i], cuts[i + 1]), others = minus(rest, c);",
  "      if (sum(c) < LIMITS.minPart || sum(others) < LIMITS.minPart) continue;",
  "      if (compare(c, others).before > Math.max(LIMITS.alike, before * 0.35)) return false;",
  "    }",
  "    return found.blocks.every(function (b) {",
  "      var q = profile(b.counts), shared = 0;",
  "      for (h = 0; h < 24; h++) shared += Math.min(p[h], q[h]);",
  "      return shared >= LIMITS.overlap;",
  "    });",
  "  }",
  "",
  "  /**",
  "   * The table's files side by side, for the gaps that no rhythm can prove. A person who knows",
  "   * that the shop opens at nine can see that one file opens at eight.",
  "   * [{ from, to, rows, first, last, label, counts, start, end }], where nine tenths of the",
  "   * rows fall between `start` and `end`, in minutes of the day.",
  "   */",
  "  function filesOf(table, column, at, columns, cuts, found) {",
  "    var name = found.label;",
  "    if (cuts.length === 2) {",
  "      for (var c = 0, width = table.rows[at[0]].length; c < width; c++) {",
  "        if (c === column.col || c === column.date || columns.some(function (x) { return x.col === c || x.date === c; })) continue;",
  "        var groups = groupBy(table, at, c);",
  "        if (!groups || groups.length > 20) continue;",
  "        return { list: build(groups.map(function (g) { return g.at; }), labelIn(c)), scattered: true };",
  "      }",
  "      return { list: [] };",
  "    }",
  "    if (cuts.length > 42) return { list: [] };",
  "    var runs = [];",
  "    for (var i = 0; i + 1 < cuts.length; i++) runs.push(at.slice(cuts[i], cuts[i + 1]));",
  "    return { list: build(runs, name ? function (rows) { return name({ from: at.indexOf(rows[0]) }); } : function (rows) {",
  "      var from = at.indexOf(rows[0]);",
  "      return labelOf(table, column, at, { from: from, to: from + rows.length });",
  "    }) , scattered: !!name };",
  "",
  "    function labelIn(c) {",
  "      var title = column.head >= 0 ? (table.rows[column.head][c] || '').trim() : '';",
  "      return function (rows) { var v = (table.rows[rows[0]][c] || '').trim() || '?'; return title ? title + ': ' + v : v; };",
  "    }",
  "    function build(runs, label) {",
  "      // Every file is measured from the same quiet hour, so that their days can be compared.",
  "      var all = profile(countsOf(at.map(function (r) { return hourOf(column.wall[r]); }), 0, at.length)), dawn = 0, best = 9, h;",
  "      for (h = 0; h < 24; h++) { var s = all[h] + all[mod24(h + 1)] + all[mod24(h + 2)] + all[mod24(h + 3)]; if (s < best - 1e-9) { best = s; dawn = h + 2; } }",
  "      return runs.filter(function (rows) { return rows.length >= 30; }).map(function (rows) {",
  "        var minutes = rows.map(function (r) { return ((column.wall[r] - dawn * HOUR) % DAY + DAY) % DAY / 60000; }).sort(function (a, b) { return a - b; });",
  "        var tenth = function (q) { return Math.round((minutes[Math.floor((minutes.length - 1) * q)] + dawn * 60) % 1440); };",
  "        return { rowList: rows, rows: rows.length, first: rows[0] + 1, last: rows[rows.length - 1] + 1, label: label(rows),",
  "          counts: countsOf(rows.map(function (r) { return hourOf(column.wall[r]); }), 0, rows.length), start: tenth(0.05), end: tenth(0.95) };",
  "      });",
  "    }",
  "  }",
  "",
  "  /** The person says which file is wrong: judge it as a block, whatever the rhythm says. */",
  "  function choose(result, index) {",
  "    var file = result.files.list[index], column = result.column, inside = {}, at, out = {}, k;",
  "    for (k in result) out[k] = result[k];",
  "    file.rowList.forEach(function (r) { inside[r] = 1; });",
  "    at = result.at.filter(function (r) { return !inside[r]; });",
  "    var from = 0, contiguous = result.at.indexOf(file.rowList[file.rows - 1]) - result.at.indexOf(file.rowList[0]) === file.rows - 1;",
  "    if (contiguous) { at = result.at; from = at.indexOf(file.rowList[0]); } else at = file.rowList.concat(at);",
  "    var hours = at.map(function (r) { return hourOf(column.wall[r]); }), flagged = new Uint8Array(at.length);",
  "    for (k = from; k < from + file.rows; k++) flagged[k] = 1;",
  "    var rest = countsOf(hours, 0, at.length, flagged), counts = countsOf(hours, from, from + file.rows);",
  "    out.at = at; out.flagged = flagged; out.verdict = 'blocks'; out.chosen = index; out.unsure = false; out.why = '';",
  "    out.rest = { n: sum(rest), counts: rest, profile: profile(rest) };",
  "    out.blocks = [{ from: from, to: from + file.rows, rows: file.rows, first: file.first, last: file.last, label: file.label,",
  "      scattered: !contiguous, seen: true, counts: counts, match: compare(counts, rest) }];",
  "    return out;",
  "  }",
  "",
  "  function groupBy(table, at, c) {",
  "    var index = {}, groups = [];",
  "    for (var i = 0; i < at.length; i++) {",
  "      var v = '$' + (table.rows[at[i]][c] || '').trim();",
  "      if (index[v] === undefined) {",
  "        if (groups.length >= 60) return null;",
  "        index[v] = groups.length;",
  "        groups.push({ at: [] });",
  "      }",
  "      groups[index[v]].at.push(at[i]);",
  "    }",
  "    return groups.length > 1 && groups.some(function (g) { return g.at.length >= LIMITS.minPart && g.at.length <= at.length - LIMITS.minPart; }) ? groups : null;",
  "  }",
  "",
  "  function countsOf(hours, from, to, skip) {",
  "    var c = new Array(24).fill(0);",
  "    for (var i = from; i < to; i++) if (!skip || !skip[i]) c[hours[i]]++;",
  "    return c;",
  "  }",
  "  function sum(a) { return a.reduce(function (s, x) { return s + x; }, 0); }",
  "  function minus(a, b) { return a.map(function (x, i) { return x - b[i]; }); }",
  "",
  "  function nextBlock(hours, cuts, flagged, mode, test, days) {",
  "    var n = hours.length, total = countsOf(hours, 0, n, flagged), rows = sum(total), best = null, i, j;",
  "    var part = [];",
  "    for (i = 0; i + 1 < cuts.length; i++) part.push(countsOf(hours, cuts[i], cuts[i + 1], flagged));",
  "    for (i = 0; i < part.length; i++) {",
  "      var c = new Array(24).fill(0);",
  "      for (j = i; j < part.length; j++) {",
  "        if (flagged[cuts[j]]) break;",
  "        c = c.map(function (x, h) { return x + part[j][h]; });",
  "        var size = sum(c);",
  "        if (size > rows * LIMITS.maxShare) break;",
  "        if (size < LIMITS.minPart || rows - size < LIMITS.minPart) { if (mode !== 'runs') break; continue; }",
  "        var m = compare(c, minus(total, c)), score = m.gain * size;",
  "        if (judge(m, mode === 'labels' ? LIMITS.strict : 1, test) && allAgree(part, i, j, m) && (!best || score > best.score)) {",
  "          best = { from: cuts[i], to: cuts[j + 1], score: score, seen: true };",
  "        }",
  "        if (mode !== 'runs') break;",
  "      }",
  "    }",
  "    if (test || mode === 'labels' || mode === 'files' && best) return best;",
  "    var loose = freeBlock(hours, flagged, total, days);",
  "    if (loose && cuts.length > 2) loose = settle(loose, hours, cuts, flagged, total);",
  "    if (loose && (!best || loose.score > best.score * 1.12 + 25)) return loose;",
  "    return best;",
  "  }",
  "",
  "  /**",
  "   * Several files wrong the same way can outvote each other's neighbours, so that the",
  "   * larger group gets flagged. The fewer rows are the odd ones, if they hold up as such.",
  "   */",
  "  function swapSides(blocks, hours, flagged, cuts, test) {",
  "    var n = hours.length, most = minus(countsOf(hours, 0, n), countsOf(hours, 0, n, flagged)), runs = [], i, from = -1;",
  "    for (i = 0; i <= n; i++) {",
  "      if (from >= 0 && (i === n || flagged[i] || cuts && cuts.indexOf(i) >= 0)) { runs.push({ from: from, to: i, seen: true }); from = -1; }",
  "      if (i < n && !flagged[i] && from < 0) from = i;",
  "    }",
  "    var edges = {};",
  "    blocks.forEach(function (b) { if (!b.seen) { edges[b.from] = b.early; edges[b.to] = b.late; } });",
  "    var hold = runs.length && runs.every(function (r) {",
  "      if (edges[r.from] || edges[r.to]) { r.seen = false; r.early = edges[r.from] || [r.from, r.from]; r.late = edges[r.to] || [r.to, r.to]; }",
  "      return r.to - r.from >= LIMITS.minPart && judge(compare(countsOf(hours, r.from, r.to), most), 1.5, test);",
  "    });",
  "    if (!hold) return blocks;",
  "    for (i = 0; i < n; i++) flagged[i] = 1 - flagged[i];",
  "    return runs;",
  "  }",
  "",
  "  /** In a block made of several files, each file must lean the same way by itself. */",
  "  function allAgree(part, i, j, m) {",
  "    if (i === j) return true;",
  "    for (var x = i; x <= j; x++) {",
  "      var n = sum(part[x]), gain = 0, h;",
  "      for (h = 0; h < 24; h++) gain += part[x][h] * (Math.log(m.p[mod24(h - m.best)]) - Math.log(m.p[h]));",
  "      if (n >= 30 && gain / n < m.gain * 0.5) return false;",
  "    }",
  "    return true;",
  "  }",
  "",
  "  /**",
  "   * A guessed block that is nearly one whole file is that file: move its edges there,",
  "   * or drop it if the whole file does not hold up. Otherwise keep the guess.",
  "   */",
  "  function settle(block, hours, cuts, flagged, total) {",
  "    var best = null, most = 0.6, i, j;",
  "    for (i = 0; i < cuts.length; i++) for (j = i + 1; j < cuts.length; j++) {",
  "      var both = Math.min(block.to, cuts[j]) - Math.max(block.from, cuts[i]);",
  "      var share = both / (Math.max(block.to, cuts[j]) - Math.min(block.from, cuts[i]));",
  "      if (share >= most) { most = share; best = [cuts[i], cuts[j]]; }",
  "    }",
  "    if (!best) return block;",
  "    for (i = best[0]; i < best[1]; i++) if (flagged[i]) return null;",
  "    var c = countsOf(hours, best[0], best[1]), rest = minus(total, c);",
  "    if (sum(rest) < LIMITS.minPart || sum(c) > sum(total) * LIMITS.maxShare) return null;",
  "    var m = compare(c, rest);",
  "    return outOfStep(m, false, 1.4) ? { from: best[0], to: best[1], score: m.gain * m.n, seen: true } : null;",
  "  }",
  "",
  "  /** Best run of rows at any border, for tables that show no border at all. */",
  "  function freeBlock(hours, flagged, total, days) {",
  "    var n = hours.length, best = null, k;",
  "    for (k = -11; k <= 12; k++) {",
  "      if (Math.abs(k) < LIMITS.minShift) continue;",
  "      var run = null, base = total, round;",
  "      for (round = 0; round < 6; round++) {",
  "        var p = profile(base), w = [], h;",
  "        for (h = 0; h < 24; h++) w.push(Math.log(p[mod24(h - k)]) - Math.log(p[h]));",
  "        var next = heaviest(hours, w, flagged);",
  "        if (!next || next.to - next.from < LIMITS.minPart) { run = null; break; }",
  "        var same = run && run.from === next.from && run.to === next.to;",
  "        run = next;",
  "        base = minus(total, countsOf(hours, run.from, run.to));",
  "        if (sum(base) < LIMITS.minPart) { run = null; break; }",
  "        if (same) break;",
  "      }",
  "      if (!run || run.to - run.from > sum(total) * LIMITS.maxShare || run.to - run.from < n * LIMITS.looseShare) continue;",
  "      var m = compare(countsOf(hours, run.from, run.to), base), score = m.gain * m.n;",
  "      if (outOfStep(m, true) && (!best || score > best.score) && distinct(days, run.from, run.to) >= LIMITS.looseDays) {",
  "        best = { from: run.from, to: run.to, score: score, seen: false, early: run.early, late: run.late };",
  "      }",
  "    }",
  "    return best && standsOut(best, hours, flagged, total) ? best : null;",
  "  }",
  "",
  "  /**",
  "   * Some tables are patchy by nature: rows kept driver by driver, or shift by shift. There a",
  "   * run that is unlike the rest means little. It must differ far more than other runs of its",
  "   * own length do, counted without what chance alone would give.",
  "   */",
  "  function standsOut(block, hours, flagged, total) {",
  "    var size = block.to - block.from, free = [], other = [], i, k;",
  "    var rest = minus(total, countsOf(hours, block.from, block.to)), beyondLuck = function (c) { return compare(c, rest).before - 12 / size; };",
  "    for (i = 0; i < hours.length; i++) if (!flagged[i] && (i < block.from || i >= block.to)) free.push(hours[i]);",
  "    k = Math.min(60, Math.floor(free.length / size));",
  "    if (k < 4) return true;   // too few runs of this length to know what is usual here",
  "    for (i = 0; i < k; i++) { var start = Math.floor(i * free.length / k); other.push(beyondLuck(countsOf(free, start, Math.min(free.length, start + size)))); }",
  "    other.sort(function (a, b) { return a - b; });",
  "    return beyondLuck(countsOf(hours, block.from, block.to)) > LIMITS.patchy * other[Math.floor(k * 0.8)];",
  "  }",
  "",
  "  /** Heaviest run (Kadane), plus how far each edge could move at little cost. */",
  "  function heaviest(hours, w, flagged) {",
  "    var n = hours.length, s = 0, start = 0, top = 0, from = -1, to = -1, i;",
  "    for (i = 0; i < n; i++) {",
  "      s += flagged[i] ? -1e9 : w[hours[i]];",
  "      if (s <= 0) { s = 0; start = i + 1; }",
  "      else if (s > top) { top = s; from = start; to = i + 1; }",
  "    }",
  "    if (from < 0) return null;",
  "    return { from: from, to: to, early: edge(from, 1), late: edge(to, -1) };",
  "",
  "    // Positions around `pos` whose total is within 4 of the best: the border may be any of them.",
  "    function edge(pos) {",
  "      var a = pos, b = pos, x, t;",
  "      for (t = 0, x = pos; x < n && x < pos + 400; x++) { t += (pos === from ? 1 : -1) * w[hours[x]]; if (t < 4 && t > -4) b = x + 1; if (Math.abs(t) > 25) break; }",
  "      for (t = 0, x = pos - 1; x >= 0 && x > pos - 400; x--) { t += (pos === from ? -1 : 1) * w[hours[x]]; if (t < 4 && t > -4) a = x; if (Math.abs(t) > 25) break; }",
  "      return [a, b];",
  "    }",
  "  }",
  "",
  "  /** \"Branch: Queens\", when a column names exactly this block and nothing else. */",
  "  function labelOf(table, column, at, block) {",
  "    var width = table.rows[at[block.from]].length;",
  "    for (var c = 0; c < width; c++) {",
  "      if (c === column.col || c === column.date) continue;",
  "      var v = (table.rows[at[block.from]][c] || '').trim(), ok = !!v && v.length < 40;",
  "      for (var i = 0; ok && i < at.length; i++) {",
  "        var same = (table.rows[at[i]][c] || '').trim() === v;",
  "        if (same !== (i >= block.from && i < block.to)) ok = false;",
  "      }",
  "      if (ok) {",
  "        var name = column.head >= 0 ? (table.rows[column.head][c] || '').trim() : '';",
  "        return name ? name + ': ' + v : v;",
  "      }",
  "    }",
  "    return '';",
  "  }",
  "",
  "  /* ---------- the answer, and what follows from it ---------- */",
  "",
  "  /** Plausible hours for a block: { lo, hi, side }. Rhythm gives a range, never a number. */",
  "  function range(block) {",
  "    var m = block.match, lo = m.lo, hi = m.hi;",
  "    if (hi >= 12 || lo <= -12) return { lo: Math.min(Math.abs(lo), Math.abs(hi)), hi: 12, side: 'apart' };",
  "    return lo > 0 ? { lo: lo, hi: hi, side: 'ahead' } : { lo: -hi, hi: -lo, side: 'behind' };",
  "  }",
  "",
  "  var formats = {}, offsets = {};",
  "  /** Minutes that `zone` is ahead of UTC at a UTC instant. */",
  "  function offsetAt(zone, utc) {",
  "    var slot = Math.floor(utc / 900000), memo = offsets[zone] || (offsets[zone] = {});",
  "    if (memo[slot] !== undefined) return memo[slot];",
  "    var f = formats[zone] || (formats[zone] = new Intl.DateTimeFormat('en-US', { timeZone: zone, hourCycle: 'h23',",
  "      year: 'numeric', month: 'numeric', day: 'numeric', hour: 'numeric', minute: 'numeric' }));",
  "    var v = {}, base = slot * 900000;",
  "    f.formatToParts(new Date(base)).forEach(function (x) { v[x.type] = +x.value; });",
  "    return (memo[slot] = Math.round((Date.UTC(v.year, v.month - 1, v.day, v.hour, v.minute) - base) / 60000));",
  "  }",
  "",
  "  /**",
  "   * Given where the other rows were recorded, does UTC explain the gap?",
  "   * fits: 'block'   the block is in UTC",
  "   *       'rest'    the other way round: the block is local and the other rows are UTC",
  "   *       'either'  about 12 hours apart, so both readings fit",
  "   *       null      UTC does not explain it",
  "   */",
  "  function utcFit(result, block, zone) {",
  "    var wall = result.column.wall, at = result.at, p = result.rest.profile, m = block.match;",
  "    var asBlock = 0, asRest = 0, lo = Infinity, hi = -Infinity, i;",
  "    for (i = block.from; i < block.to; i++) {",
  "      var w = wall[at[i]], off = offsetAt(zone, w);",
  "      lo = Math.min(lo, off); hi = Math.max(hi, off);",
  "      asBlock += Math.log(p[hourOf(w + off * 60000)]);",
  "      asRest += Math.log(p[hourOf(w - off * 60000)]);",
  "    }",
  "    asBlock /= block.rows; asRest /= block.rows;",
  "    var floor = m.fit[mod24(m.best)] - m.slack, top = Math.max(asBlock, asRest), fits = null;",
  "    if (top >= floor) fits = Math.abs(asBlock - asRest) < LIMITS.sideGap * m.gain ? 'either' : asBlock > asRest ? 'block' : 'rest';",
  "    return { fits: fits, zone: zone, min: lo, max: hi };",
  "  }",
  "",
  "  /**",
  "   * Build the new column. `choices[i]` belongs to `result.blocks[i]`:",
  "   *   { from: 'utc', zone: 'Asia/Muscat' }          the block is UTC, bring it to the zone",
  "   *   { from: 'utc', zone: 'Asia/Muscat', side: 'rest' }  the other rows are UTC instead",
  "   *   { hours: 5 }                                   the block runs 5 hours ahead, take them off",
  "   *   null                                           leave it alone",
  "   *",
  "   * `exact` holds what needs no rhythm, each a zone name to convert to:",
  "   *   marks   rows that name their own zone",
  "   *   whole   every other row, when the person knows that all of it is UTC",
  "   *",
  "   * Returns { cells, walls, changed }. The table itself is never touched. `walls` has the",
  "   * same times as numbers. When date and time sat in two columns, the new one holds both.",
  "   * `tag` and `untitled` put the new heading in another language.",
  "   */",
  "  function repair(result, choices, tag, untitled, exact) {",
  "    var moved = movesOf(result, choices, exact);",
  "    return rewrite(result.table, result.column, function (r) { return moved[r]; }, tag, untitled);",
  "  }",
  "",
  "  /** Which rows move, and by which choice. */",
  "  function movesOf(result, choices, exact) {",
  "    var at = result.at, moved = {};",
  "    exact = exact || {};",
  "    if (exact.whole) at.forEach(function (r) { moved[r] = { from: 'utc', zone: exact.whole }; });",
  "    if (exact.marks && result.marks) result.marks.list.forEach(function (r) { moved[r] = { zone: exact.marks, mark: true }; });",
  "    result.blocks.forEach(function (b, i) {",
  "      var c = choices[i], j;",
  "      if (!c) return;",
  "      if (c.side === 'rest') {",
  "        for (j = 0; j < at.length; j++) if (!result.flagged[j]) moved[at[j]] = c;",
  "      } else for (j = b.from; j < b.to; j++) moved[at[j]] = c;",
  "    });",
  "    return moved;",
  "  }",
  "",
  "  function rewrite(table, col, choice, tag, untitled) {",
  "    var walls = col.wall.slice(), changed = 0;",
  "    var cells = table.rows.map(function (row, r) {",
  "      var old = textAt(table, col, r), w = col.wall[r], c = w === w ? choice(r) : null;",
  "      if (r === col.head) return ((row[col.col] || '').trim() || untitled || 'Time') + ' (' + (tag || 'repaired') + ')';",
  "      if (!c) return col.late && w === w ? writeTime(col.cells[r], w, col.order, col.padded) : old;",
  "      var mark = markOf(col.cells[r]);",
  "      if (mark === null && c.mark) return old;   // another time in the same row, which names no zone",
  "      if (mark !== null) {",
  "        if (!c.zone) return old;",
  "        w -= mark * 60000;",
  "      }",
  "      walls[r] = c.zone ? w + offsetAt(c.zone, w) * 60000 : w - c.hours * HOUR;",
  "      var next = writeTime(col.cells[r], walls[r], col.order, col.padded, mark !== null);",
  "      if (next !== old) changed++;",
  "      return next;",
  "    });",
  "    return { column: col, cells: cells, walls: walls, changed: changed };",
  "  }",
  "",
  "  /* ---------- several files, and several time columns ---------- */",
  "",
  "  /**",
  "   * Files that nobody has pasted together yet, as one table: file name, time, and the other",
  "   * columns when all files have the same ones. Each file settles its own way of writing dates.",
  "   * `files` is [{ name, rows, delim }]. The original files stay in `pieces`, for `repairAll`.",
  "   */",
  "  function joinFiles(files, options) {",
  "    options = options || {};",
  "    var pieces = [], skipped = [], rows, index = [null];",
  "    files.forEach(function (f) {",
  "      var columns = timeColumns(f);",
  "      if (!columns.length) { skipped.push(f.name); return; }",
  "      var column = readColumn(f, columns[0]);",
  "      if (column.orderUnsure && options.order) column = readColumn(f, columns[0], options.order);",
  "      pieces.push({ name: f.name, table: f, column: column, columns: columns });",
  "    });",
  "    var headings = pieces.map(function (p) { return p.column.head < 0 ? '' : p.column.id + JSON.stringify(p.table.rows[p.column.head]); });",
  "    var alike = headings[0] && headings.every(function (h) { return h === headings[0]; });",
  "    var rest = function (p, row) {",
  "      var used = {};",
  "      p.columns.forEach(function (c) { used[c.col] = used[c.date] = 1; });",
  "      return row.filter(function (x, c) { return !used[c]; });",
  "    };",
  "    rows = [[options.file || 'File', options.time || 'Time'].concat(alike ? rest(pieces[0], pieces[0].table.rows[pieces[0].column.head]) : [])];",
  "    pieces.forEach(function (p, i) {",
  "      p.table.rows.forEach(function (row, r) {",
  "        if (r <= p.column.head) return;",
  "        var w = p.column.wall[r], text = textAt(p.table, p.column, r);",
  "        if (!text.trim()) return;",
  "        var plain = w === w && !part(p.column.cells[r], 'zone');",
  "        rows.push([p.name, plain ? new Date(w).toISOString().slice(0, 19).replace('T', ' ') : text].concat(alike ? rest(p, row) : []));",
  "        index.push([i, r]);",
  "      });",
  "    });",
  "    return { rows: rows, delim: ',', pieces: pieces, index: index, skipped: skipped,",
  "      orderUnsure: pieces.some(function (p) { return p.column.orderUnsure; }),",
  "      late: pieces.reduce(function (n, p) { return n + p.column.late; }, 0) };",
  "  }",
  "",
  "  /**",
  "   * The repair for every file it touches: [{ name, table, changed, columns: [{ column, cells, walls, changed }] }].",
  "   * With `also`, the other time columns of the same rows are repaired the same way, since a",
  "   * system that writes \"in\" on another clock writes \"out\" on it too.",
  "   */",
  "  function repairAll(result, choices, options) {",
  "    options = options || {};",
  "    var moved = movesOf(result, choices, options), pieces = result.table.pieces, out = [];",
  "    if (!pieces) pieces = [{ name: '', table: result.table, column: result.column, columns: result.columns }];",
  "    var inPiece = pieces.map(function () { return {}; });",
  "    Object.keys(moved).forEach(function (r) {",
  "      if (result.table.index) inPiece[result.table.index[r][0]][result.table.index[r][1]] = moved[r];",
  "      else inPiece[0][r] = moved[r];",
  "    });",
  "    pieces.forEach(function (p, i) {",
  "      if (!Object.keys(inPiece[i]).length) return;",
  "      var choice = function (r) { return inPiece[i][r]; };",
  "      var columns = [rewrite(p.table, p.column, choice, options.tag, options.untitled)];",
  "      if (options.also) othersOf(p).forEach(function (c) {",
  "        columns.push(rewrite(p.table, readColumn(p.table, c, p.column.orderUnsure ? p.column.order : undefined), choice, options.tag, options.untitled));",
  "      });",
  "      columns.sort(function (a, b) { return a.column.col - b.column.col; });",
  "      out.push({ name: p.name, table: p.table, changed: Object.keys(inPiece[i]).length, columns: columns });",
  "    });",
  "    return out;",
  "  }",
  "  function othersOf(p) { return p.columns.filter(function (c) { return c.id !== p.column.id && !c.ours; }); }",
  "",
  "  /** When nine tenths of these times happen, in minutes of the day: { start, end }. */",
  "  function dayOfWork(walls) {",
  "    var counts = new Array(24).fill(0), dawn = 0, best = Infinity, h;",
  "    walls.forEach(function (w) { counts[hourOf(w)]++; });",
  "    for (h = 0; h < 24; h++) {",
  "      var s = counts[h] + counts[mod24(h + 1)] + counts[mod24(h + 2)] + counts[mod24(h + 3)];",
  "      if (s < best) { best = s; dawn = h + 2; }",
  "    }",
  "    var minutes = walls.map(function (w) { return ((w - dawn * HOUR) % DAY + DAY) % DAY / 60000; }).sort(function (a, b) { return a - b; });",
  "    var tenth = function (q) { return Math.round((minutes[Math.floor((minutes.length - 1) * q)] + dawn * 60) % 1440); };",
  "    return { start: tenth(0.05), end: tenth(0.95) };",
  "  }",
  "",
  "  /** Names of the other time columns that `also` would repair. */",
  "  function otherTimes(result) {",
  "    var names = {};",
  "    (result.table.pieces || [{ column: result.column, columns: result.columns }]).forEach(function (p) {",
  "      othersOf(p).forEach(function (c) { names[c.name || String(c.col + 1)] = 1; });",
  "    });",
  "    return Object.keys(names);",
  "  }",
  "",
  "  /** The whole table as CSV, each new column right after its old one. */",
  "  function toCSV(result, cells) { return csvOf({ table: result.table, columns: [{ column: result.column, cells: cells }] }); }",
  "  function csvOf(file) {",
  "    var d = file.table.delim === ';' ? ';' : ',';",
  "    var columns = file.columns.slice().sort(function (a, b) { return b.column.col - a.column.col; });",
  "    return '\\uFEFF' + file.table.rows.map(function (row, r) {",
  "      var out = row.slice();",
  "      columns.forEach(function (c) {",
  "        while (out.length <= c.column.col) out.push('');",
  "        out.splice(c.column.col + 1, 0, c.cells[r]);",
  "      });",
  "      return out.map(function (v) { return /[\"\\r\\n,;]/.test(v) ? '\"' + v.replace(/\"/g, '\"\"') + '\"' : v; }).join(d);",
  "    }).join('\\r\\n') + '\\r\\n';",
  "  }",
  "",
  "  /** Move a guessed border, by spreadsheet row number, and judge the block again. */",
  "  function setEdges(result, block, first, last) {",
  "    var at = result.at, from = 0, to = at.length, i;",
  "    while (from < at.length && at[from] + 1 < first) from++;",
  "    while (to > 0 && at[to - 1] + 1 > last) to--;",
  "    if (to - from < 1) return false;",
  "    for (i = from; i < to; i++) if (result.flagged[i] && (i < block.from || i >= block.to)) return false;",
  "    for (i = block.from; i < block.to; i++) result.flagged[i] = 0;",
  "    for (i = from; i < to; i++) result.flagged[i] = 1;",
  "    block.from = from; block.to = to; block.rows = to - from;",
  "    block.first = at[from] + 1; block.last = at[to - 1] + 1;",
  "    var hours = at.map(function (r) { return hourOf(result.column.wall[r]); });",
  "    var rest = countsOf(hours, 0, at.length, result.flagged);",
  "    result.rest = { n: sum(rest), counts: rest, profile: profile(rest) };",
  "    block.counts = countsOf(hours, from, to);",
  "    block.match = compare(block.counts, rest);",
  "    return true;",
  "  }",
  "",
  "  return { readTable: readTable, timeColumns: timeColumns, readTime: readTime, analyse: analyse, range: range,",
  "    utcFit: utcFit, repair: repair, toCSV: toCSV,",
  "    joinFiles: joinFiles, repairAll: repairAll, otherTimes: otherTimes, csvOf: csvOf, dayOfWork: dayOfWork, setEdges: setEdges, choose: choose, offsetAt: offsetAt, hourOf: hourOf,",
  "    compare: compare, LIMITS: LIMITS };",
  "})();",
  "",
  "if (typeof module !== 'undefined' && module.exports) module.exports = Clock;",
  "</script>",
  "<script>",
  "/* Everything the page says, in English and Arabic. Both lists must hold the same keys. */",
  "var WORDS = (function () {",
  "  'use strict';",
  "  // Plain code instead of Intl, so that the same file works inside Google Apps Script.",
  "  function n(x) { return String(x).replace(/\\B(?=(\\d{3})+$)/g, ','); }",
  "  // Keeps a Latin name or a date in its own order inside Arabic text.",
  "  function own(s) { return '\\u2068' + s + '\\u2069'; }",
  "",
  "  /** Zone marks, at most four of them. */",
  "  function few(names) { return names.slice(0, 4).concat(names.length > 4 ? '…' : []); }",
  "",
  "  /* ---------- English ---------- */",
  "  function list(names) { return few(names).join(', '); }",
  "  function some(x, word) { return n(x) + ' ' + word + (x === 1 ? '' : 's'); }",
  "  function span(min) {",
  "    var h = Math.floor(min / 60), m = Math.round(min % 60);",
  "    return (h ? some(h, 'hour') : '') + (h && m ? ' ' : '') + (m ? m + ' minutes' : '');",
  "  }",
  "  function gap(lo, hi) { return lo === hi ? span(lo) : span(lo) + ' to ' + span(hi); }",
  "",
  "  var en = {",
  "    other: 'العربية',",
  "    menuCheck: 'Check the clock', openMenu: 'Open the ClockDoctor menu and choose \"Check the clock\".',",
  "    reading: 'Reading the sheet…', recheck: 'Check this sheet again', write: 'Add the repaired column', ready: function (k) { return some(k, 'row') + ' ready to repair. Nothing is written until you press the button, and your old column stays as it is.'; }, writing: 'Adding the column…',",
  "    written: function (k, col) { return (/,/.test(col) ? 'Columns ' : 'Column ') + col + ' added, with ' + some(k, 'row') + ' repaired. Your old column is unchanged. To undo, delete the new column.'; },",
  "    moved: 'The sheet has changed since it was read, so nothing was written. Check it again first.',",
  "    failed: 'Google Sheets refused, and nothing is certain to have been written. Look at the sheet, then try again.',",
  "    tagline: \"Finds the rows in your spreadsheet that are on another country's clock.\",",
  "    pasteLabel: 'Paste your table',",
  "    placeholder: 'Copy the cells in Excel or Google Sheets, header row included, and paste them here. Or open one or more files below.',",
  "    open: 'Open Excel or CSV files', trySample: 'Try a sample',",
  "    stays: 'Your table stays on this device. Remove names before you paste if you like: only the time column is needed.',",
  "    timeColumn: 'Time column', again: 'Check another table',",
  "    looksTitle: 'What it looks for',",
  "    looks: 'People sleep at night and are busy by day. A run of rows that is busy while all the others sleep was probably written on another clock.',",
  "    needsTitle: 'What it needs',",
  "    needs: 'A few hundred rows from each source, with a date and a time. They can be in one column or two.',",
  "    blindTitle: 'What it cannot see',",
  "    blind: 'Gaps of one or two hours, and machines that run day and night. One person who works late can look like a wrong clock.',",
  "    whereQ: 'Where were the other rows recorded?', orderQ: 'How are the dates written?',",
  "    copy: 'Copy the repaired column', save: 'Save the repaired file', copyOf: function (name) { return 'Copy for ' + name; },",
  "    dontKnow: 'I do not know', device: 'This device', cities: 'Large cities', places: 'All places', choose: 'Choose',",
  "    dayFirst: 'Day first (03/11 is 3 November)', monthFirst: 'Month first (03/11 is March 11)',",
  "    pasted: 'Pasted table', sampleName: 'Sample: invented sales from five New York branches',",
  "    column: function (i) { return 'Column ' + i; },",
  "    size: function (rows, timed) { return some(rows, 'row') + (timed === null ? '' : ', ' + n(timed) + ' with a time') + '. Row 1 is the first line of the table.'; },",
  "    headline: function (first, last, r) {",
  "      return 'Rows ' + n(first) + ' to ' + n(last) + ' run about ' + (r.lo === r.hi ? some(r.lo, 'hour') : r.lo + ' to ' + r.hi + ' hours') +",
  "        ' ' + (r.side === 'apart' ? 'off' : r.side) + '.';",
  "    },",
  "    scattered: function (label, rows, r) {",
  "      return 'The ' + n(rows) + ' rows with ' + label + ' run about ' + (r.lo === r.hi ? some(r.lo, 'hour') : r.lo + ' to ' + r.hi + ' hours') + ' ' + (r.side === 'apart' ? 'off' : r.side) + '.';",
  "    },",
  "    file: 'File', time: 'Time',",
  "    sizeFiles: function (files, all) { return some(files, 'file') + ' compared, ' + some(all, 'row') + ' with a time in all.'; },",
  "    skipped: function (names) { return 'No date with a time was found in ' + names + ', so it was left out.'; },",
  "    fileRuns: function (label, k, r) { return label + ' (' + some(k, 'row') + ') runs about ' + (r.lo === r.hi ? some(r.lo, 'hour') : r.lo + ' to ' + r.hi + ' hours') + ' ' + (r.side === 'apart' ? 'off' : r.side) + '.'; },",
  "    inFile: function (name, a, b) { return name + ', rows ' + n(a) + ' to ' + n(b); },",
  "    repairedIn: function (k, names) { return some(k, 'row') + ' repaired, in ' + names + '. Your own file is not changed: save a copy that has the new column.'; },",
  "    also: function (names) { return 'Repair these times in the same rows too: ' + names; },",
  "    opening: 'Opening…',",
  "    oldExcel: function (name) { return name + ' comes from a very old Excel, before 1997. Open it in Excel or Google Sheets, save it as .xlsx or CSV, and try again.'; },",
  "    locked: function (name) { return name + ' is locked with a password. Save a copy without the password and try again.'; },",
  "    unread: function (name) { return name + ' could not be read. Try saving it as .xlsx or CSV.'; },",
  "    tooOld: 'This browser is too old to open Excel files. Save the file as CSV, or update the browser.',",
  "    replyTitle: 'Did someone send you this page?',",
  "    replyText: 'Answer these, then copy the summary and send it to them. It holds no names, no file names and no times from your table. You can read all of it here first.',",
  "    askKnew: 'Did you already know about this?', askRight: 'Is the page right? Check one row you remember.', askNext: 'Would you check next month\\'s table too?',",
  "    yes: 'Yes', no: 'No', unsureYet: 'Not sure', replyCopy: 'Copy the summary', replyDone: 'Copied. Paste it into your chat with them.',",
  "    reply: function (x) {",
  "      return ['ClockDoctor', 'Table: ' + some(x.rows, 'row') + ' with a time' + (x.files > 1 ? ', from ' + x.files + ' files' : ''),",
  "        'Found: ' + (x.found.length ? x.found.map(function (f) { return some(f.rows, 'row') + (f.range ? ', about ' + (f.range.lo === f.range.hi ? some(f.range.lo, 'hour') : f.range.lo + ' to ' + f.range.hi + ' hours') + ' ' + (f.range.side === 'apart' ? 'off' : f.range.side) : ''); }).join('; ') +",
  "          (x.how === 'weak' ? ' (weak sign)' : x.how === 'hand' ? ' (marked by hand)' : '') : x.why),",
  "        x.city ? 'City chosen: ' + x.city + (x.utc === null ? '' : x.utc ? '. UTC explains it' : '. UTC does not explain it') : '',",
  "        x.knew ? 'Knew already: ' + x.knew : '', x.right ? 'Page was right: ' + x.right : '', x.next ? 'Next month: ' + x.next : ''].filter(Boolean).join('\\n');",
  "    },",
  "    weak: function (line) { return 'A weak sign: ' + line.charAt(0).toLowerCase() + line.slice(1); },",
  "    weakText: function (city) { return 'This is less certain than a normal alarm. It was looked for because it matches the gap between ' + city + ' and UTC. People who keep different hours could look the same, so check one row you know before you use the result.'; },",
  "    weakDays: 'These rows cover only a few days. A busy weekend, or one event, can look the same, so check one row you know before you use the result.',",
  "    weakEdges: 'Nothing in the table marks where these rows begin and end. People who stay up late for a while could look the same, so check one row you know before you use the result.',",
  "    whereMost: 'Where were most of these rows recorded?',",
  "    sharper: function (city) { return 'The check is sharper when it knows the city. This time it used ' + city + '.'; },",
  "    filesTitle: 'Compare the files yourself',",
  "    filesText: 'For gaps too small to prove. Each bar is one day, darker where there are more rows. If a shop opens at nine and its file starts at eight, that file may be an hour off. Only someone who knows the shop can tell.',",
  "    rowsFrom: function (a, b, k) { return 'Rows ' + n(a) + ' to ' + n(b) + ' (' + n(k) + ')'; },",
  "    rowCount: function (k) { return some(k, 'row'); },",
  "    between: function (a, b) { return 'Nine in ten rows fall between ' + a + ' and ' + b; },",
  "    wrongOne: 'This one is wrong', takeBack: 'Take back my choice',",
  "    chosen: function (label, first, last, k) { return 'You marked ' + (label ? label + ', ' + some(k, 'row') : 'rows ' + n(first) + ' to ' + n(last)) + '.'; },",
  "    chosenText: 'The rhythm does not prove this, so it rests on what you know. Answer below, then check one row you remember.',",
  "    chosenUtc: function (city, lo, hi, utcAhead) { return 'If these rows were written in UTC, they run ' + gap(lo, hi) + (utcAhead ? ' ahead of ' : ' behind ') + city + '.'; },",
  "    noteLate: function (k) { return some(k, 'row') + (k === 1 ? ' ends' : ' end') + ' after midnight: the time out is earlier than the time in. ' + (k === 1 ? 'It was' : 'They were') + ' read as the next day.'; },",
  "    menuCompare: 'Compare the files',",
  "    noteTwo: 'The date and the time are in two columns here, so the new column holds both. A repair can move a row to another day.',",
  "    noteAlone: 'If you pasted several files and then sorted them by time, the table looks like this too. Keep a column that says which file each row came from, and mixed rows can be checked.',",
  "    parts: function (k) { return k + ' parts of this table are out of step.'; },",
  "    thisIs: function (label) { return 'This is ' + label + '. '; },",
  "    explain: 'On this clock, these rows are busy when the rest of the table is quiet. The rhythm shows that something is off, but not the exact number of hours. A night shift, a branch with other opening hours, or one person who works late can look the same.',",
  "    ok: function (k) { return ['No part stands out.', 'All ' + n(k) + ' times seem to follow the same day. Large gaps show best: one of 3 or 4 hours can slip through, and one or two hours cannot be proved this way.']; },",
  "    few: function (k, min) { return ['Too few rows to tell.', 'It takes at least ' + min + ' rows with a date and a time. This column has ' + n(k) + '.']; },",
  "    flat: function () { return ['These times have no night in them.', 'The rows are spread around the clock, so there is no rhythm to compare. Machines and round-the-clock services cannot be checked this way.']; },",
  "    notime: function () { return ['No date with a time was found.', 'The time column should look like 2026-11-03 17:32, 03/11/2026 5:32 PM or 3 Nov 2026 17:32. A date column and a time column work too.']; },",
  "    zoned: function (k, min, m) {",
  "      return m.mixed ? ['These times name different zones.', 'The marks are ' + list(m.names) + '. Nothing has to be guessed: choose a city, and every row is converted exactly.']",
  "        : ['These times already say their zone.', 'They say ' + list(m.names) + ', so there is nothing to guess. To see them on a city\\'s clock, choose the city, and every row is converted exactly.'];",
  "    },",
  "    marks: function (k, min, m) {",
  "      return ['Some rows name their own zone.', some(m.rows, 'row') + (m.rows === 1 ? ' says ' : ' say ') + list(m.names) + ', and the other ' + n(m.plain) + (m.plain === 1 ? ' says' : ' say') + ' nothing. Rows that name their zone are converted exactly, with no guessing.'];",
  "    },",
  "    whereMarks: 'On which city\\'s clock should the column be?',",
  "    bring: function (k, city) { return 'Bring the ' + n(k) + (k === 1 ? ' row that names its' : ' rows that name their') + ' zone to ' + city + ' time.'; },",
  "    wholeQ: 'What do these times show?', plainQ: 'What do the rows without a zone show?',",
  "    asCity: function (city, a, b) { return city + ' time' + (a ? '. Nine in ten rows then fall between ' + a + ' and ' + b : '') + '.'; },",
  "    asUtc: function (city, a, b) { return 'UTC' + (a ? '. In ' + city + ' that is between ' + a + ' and ' + b : '') + '.'; },",
  "    repaired: function (k) { return some(k, 'row') + ' repaired. Your old column stays as it is, and the new one goes beside it.'; },",
  "    needOrder: 'Say how the dates are written, because some repairs cross midnight.',",
  "    nothing: 'Nothing is changed until you answer.',",
  "    noteZoned: function (k) { return some(k, 'row') + ' already ' + (k === 1 ? 'says its' : 'say their') + ' own zone, and took no part in the comparison.'; },",
  "    noteBlank: function (k) { return some(k, 'row') + (k === 1 ? ' says' : ' say') + ' exactly 00:00, which usually means that no time was recorded. Left out, and never changed.'; },",
  "    noteUnread: function (k) { return some(k, 'cell') + ' in this column could not be read as a time.'; },",
  "    noteMixed: 'Some dates here are written day first and others month first. Check the dates near midnight by hand.',",
  "    setByYou: function (hours) { return 'Set by you: ' + span(Math.abs(hours) * 60) + ' ' + (hours > 0 ? 'taken off' : 'added to') + ' every one of these rows.'; },",
  "    fitsBlock: function (city, lo, hi, utcAhead) {",
  "      return 'These rows fit UTC, which is ' + gap(lo, hi) + (utcAhead ? ' ahead of ' : ' behind ') + city + ' on those days. They are repaired from UTC row by row, clock changes included. ' +",
  "        'A place within two hours of UTC would look the same, so check one row you know.';",
  "    },",
  "    fitsRest: function (city, lo, hi, utcAhead, these, others) {",
  "      return 'These rows do not fit UTC, but all the others do. If these ' + n(these) + ' rows are ' + city + ' time, it is the other ' + n(others) + ' that were written in UTC, ' +",
  "        gap(lo, hi) + (utcAhead ? ' ahead of ' : ' behind ') + city + '.';",
  "    },",
  "    fitsEither: function (lo, hi) { return 'UTC explains the gap, but at ' + gap(lo, hi) + ' apart the rhythm cannot tell which side is UTC.'; },",
  "    fitsNone: function (city) { return 'If the other rows are ' + city + ' time, UTC does not explain this gap. If you know the difference, set it below.'; },",
  "    edges: function (k) { return 'The table shows no clear border here, so the first and last row are a guess, give or take about ' + some(k, 'row') + '. Correct them if you know better.'; },",
  "    first: 'First row', last: 'Last row',",
  "    whatToRepair: 'What should be repaired?', nothingYet: 'Nothing yet',",
  "    these: function (k) { return 'These ' + n(k) + ' rows'; }, others: function (k) { return 'The other ' + n(k) + ' rows'; },",
  "    ownQ: 'Or set the difference yourself: these rows are',",
  "    ownChoice: function (hours) { return span(Math.abs(hours) * 60) + (hours > 0 ? ' ahead' : ' behind'); },",
  "    lineRest: 'All other rows', lineOdd: 'These rows as they stand', lineFixed: 'These rows repaired', lineRestFixed: 'The other rows repaired',",
  "    asleep: 'others quiet', chartLabel: 'Share of rows in each hour of the day. The numbers are in the table below the chart.',",
  "    hourSpan: function (h) { return h + ':00 to ' + (h + 1) + ':00'; },",
  "    numbers: 'Share of rows in each hour, as numbers', hour: 'Hour', row: 'Row', now: 'Now', after: 'Repaired',",
  "    more: function (k) { return 'and ' + some(k, 'more row'); },",
  "    tag: 'repaired', untitled: 'Time',",
  "    copied: function (k, cols) { return 'Copied ' + some(k, 'row') + ', heading included. Paste ' + (cols > 1 ? 'them into ' + cols + ' empty columns' : 'it into an empty column') + ', starting at row 1.'; },",
  "    copyFailed: 'This browser refused the copy. Save the file instead.',",
  "    saved: function (name, book) { return 'Saved ' + name + '.' + (book ? ' It is your own workbook, with the new column at the end.' : ''); }, notSaved: 'The file was not saved.'",
  "  };",
  "",
  "  /* ---------- Arabic ---------- */",
  "  // forms: one, two, 3 to 10, 11 to 99, and round hundreds",
  "  function count(x, forms) {",
  "    if (x === 1) return forms[0];",
  "    if (x === 2) return forms[1];",
  "    var tail = x % 100;",
  "    return n(x) + ' ' + (tail >= 3 && tail <= 10 ? forms[2] : tail >= 11 ? forms[3] : forms[4]);",
  "  }",
  "  function listAr(names) { return few(names).map(own).join('، '); }",
  "  function rows(x) { return count(x, ['صف واحد', 'صفان', 'صفوف', 'صفًا', 'صف']); }",
  "  function rowsOf(x) { return count(x, ['صف واحد', 'صفين', 'صفوف', 'صفًا', 'صف']); }",
  "  function hoursAr(x, subject) { return count(x, ['ساعة واحدة', subject ? 'ساعتان' : 'ساعتين', 'ساعات', 'ساعة', 'ساعة']); }",
  "  function spanAr(min, subject) {",
  "    var h = Math.floor(min / 60), m = Math.round(min % 60);",
  "    return (h ? hoursAr(h, subject) : '') + (h && m ? ' و' : '') + (m ? m + ' دقيقة' : '');",
  "  }",
  "  function gapAr(lo, hi) { return lo === hi ? spanAr(lo) : 'من ' + spanAr(lo) + ' إلى ' + spanAr(hi); }",
  "  function utcSide(city, lo, hi, ahead) { return ahead ? 'متقدم ' + gapAr(lo, hi) + ' على ' + city : 'متأخر ' + gapAr(lo, hi) + ' عن ' + city; }",
  "",
  "  var ar = {",
  "    other: 'English',",
  "    menuCheck: 'افحص الساعات', openMenu: 'افتح قائمة ClockDoctor واختر «افحص الساعات».',",
  "    reading: 'جارٍ قراءة الجدول…', recheck: 'افحص هذا الجدول من جديد', write: 'أضف العمود المصحَّح', ready: function (k) { return 'التصحيح جاهز، ويشمل ' + rowsOf(k) + '. لن يُكتب شيء قبل أن تضغط الزر، وعمودك القديم يبقى كما هو.'; }, writing: 'جارٍ إضافة العمود…',",
  "    written: function (k, col) { return (/,/.test(col) ? 'أُضيفت الأعمدة ' : 'أُضيف العمود ') + own(col) + '، والصفوف: ' + rowsOf(k) + ' بعد التصحيح. عمودك القديم لم يتغير. للتراجع احذف العمود الجديد.'; },",
  "    moved: 'تغيّر الجدول بعد قراءته، فلم يُكتب شيء. افحصه من جديد أولًا.',",
  "    failed: 'رفض Google Sheets الكتابة، وقد لا يكون العمود كاملًا. راجع الجدول ثم حاول من جديد.',",
  "    tagline: 'يدلك على صفوف في جدولك بتوقيت بلد آخر.',",
  "    pasteLabel: 'الصق جدولك',",
  "    placeholder: 'انسخ الخلايا من Excel أو Google Sheets مع صف العناوين والصقها هنا، أو افتح ملفًا أو أكثر من الزر في الأسفل.',",
  "    open: 'افتح ملفات Excel أو CSV', trySample: 'جرّب مثالًا',",
  "    stays: 'الجدول يبقى في جهازك. احذف الأسماء قبل اللصق إن أردت، فالصفحة لا تحتاج إلا عمود الوقت.',",
  "    timeColumn: 'عمود الوقت', again: 'افحص جدولًا آخر',",
  "    looksTitle: 'عمّ تبحث؟',",
  "    looks: 'الناس ينامون ليلًا وينشطون نهارًا. إذا نشطت صفوف متتالية حين ينام الباقون، فالأرجح أنها كُتبت بتوقيت آخر.',",
  "    needsTitle: 'ماذا تحتاج؟',",
  "    needs: 'بضع مئات من الصفوف من كل نظام، فيها تاريخ ووقت، في عمود واحد أو عمودين.',",
  "    blindTitle: 'ما الذي لا تراه؟',",
  "    blind: 'فرق ساعة أو ساعتين، وبيانات الآلات التي تعمل ليلًا ونهارًا. وقد يبدو شخص واحد يسهر كأن ساعته خاطئة.',",
  "    whereQ: 'أين سُجّلت بقية الصفوف؟', orderQ: 'كيف كُتبت التواريخ؟',",
  "    copy: 'انسخ العمود المصحَّح', save: 'احفظ الملف المصحَّح', copyOf: function (name) { return 'انسخ لملف ' + own(name); },",
  "    dontKnow: 'لا أعرف', device: 'هذا الجهاز', cities: 'مدن كبيرة', places: 'كل الأماكن (بالإنجليزية)', choose: 'اختر',",
  "    dayFirst: 'اليوم أولًا (03/11 يعني 3 نوفمبر)', monthFirst: 'الشهر أولًا (03/11 يعني 11 مارس)',",
  "    pasted: 'جدول ملصوق', sampleName: 'مثال: مبيعات مخترعة من خمسة فروع في نيويورك',",
  "    column: function (i) { return 'العمود ' + i; },",
  "    size: function (all, timed) { return rows(all) + (timed === null ? '' : '، منها ' + n(timed) + ' فيها وقت') + '. الصف 1 هو أول سطر في الجدول.'; },",
  "    headline: function (first, last, r) {",
  "      var much = r.lo === r.hi ? 'نحو ' + hoursAr(r.lo) : 'من ' + r.lo + ' إلى ' + hoursAr(r.hi) + ' تقريبًا';",
  "      return 'الصفوف ' + n(first) + ' إلى ' + n(last) + ' ' + (r.side === 'ahead' ? 'متقدمة ' : r.side === 'behind' ? 'متأخرة ' : 'تختلف عن الباقي ') + much + '.';",
  "    },",
  "    scattered: function (label, all, r) {",
  "      var much = r.lo === r.hi ? 'نحو ' + hoursAr(r.lo) : 'من ' + r.lo + ' إلى ' + hoursAr(r.hi) + ' تقريبًا';",
  "      return 'صفوف (' + own(label) + ')، وعددها ' + n(all) + '، ' + (r.side === 'ahead' ? 'متقدمة ' : r.side === 'behind' ? 'متأخرة ' : 'تختلف عن الباقي ') + much + '.';",
  "    },",
  "    file: 'الملف', time: 'الوقت',",
  "    sizeFiles: function (files, all) { return 'قورنت ' + count(files, ['ملف واحد', 'ملفان', 'ملفات', 'ملفًا', 'ملف']) + '، وفيها كلها ' + rows(all) + ' فيها وقت.'; },",
  "    skipped: function (names) { return 'لم أجد تاريخًا ومعه وقت في ' + own(names) + '، فلم يدخل في المقارنة.'; },",
  "    fileRuns: function (label, k, r) {",
  "      var much = r.lo === r.hi ? 'نحو ' + hoursAr(r.lo) : 'من ' + r.lo + ' إلى ' + hoursAr(r.hi) + ' تقريبًا';",
  "      return own(label) + ' (' + rows(k) + ') ' + (r.side === 'ahead' ? 'متقدم ' : r.side === 'behind' ? 'متأخر ' : 'يختلف عن الباقي ') + much + '.';",
  "    },",
  "    inFile: function (name, a, b) { return own(name) + '، الصفوف ' + n(a) + ' إلى ' + n(b); },",
  "    repairedIn: function (k, names) { return 'صُحّح ' + rows(k) + ' في ' + own(names) + '. ملفك الأصلي لم يتغير: احفظ نسخة فيها العمود الجديد.'; },",
  "    also: function (names) { return 'صحح أيضًا هذه الأوقات في الصفوف نفسها: ' + own(names); },",
  "    opening: 'جارٍ فتح الملف…',",
  "    oldExcel: function (name) { return own(name) + ' من نسخة Excel قديمة جدًا، قبل عام 1997. افتحه في Excel أو Google Sheets واحفظه بصيغة ' + own('.xlsx') + ' أو CSV، ثم حاول من جديد.'; },",
  "    locked: function (name) { return own(name) + ' محمي بكلمة مرور. احفظ نسخة بلا كلمة مرور ثم حاول من جديد.'; },",
  "    unread: function (name) { return 'تعذّرت قراءة ' + own(name) + '. جرّب حفظه بصيغة ' + own('.xlsx') + ' أو CSV.'; },",
  "    tooOld: 'هذا المتصفح قديم ولا يستطيع فتح ملفات Excel. احفظ الملف بصيغة CSV، أو حدّث المتصفح.',",
  "    replyTitle: 'هل أرسل إليك أحد هذه الصفحة؟',",
  "    replyText: 'أجب عن هذه الأسئلة، ثم انسخ الملخص وأرسله إليه. ليس فيه أسماء ولا أسماء ملفات ولا أوقات من جدولك. يمكنك أن تقرأه كله هنا أولًا.',",
  "    askKnew: 'هل كنت تعرف هذا من قبل؟', askRight: 'هل كلام الصفحة صحيح؟ راجع صفًا تتذكر وقته.', askNext: 'هل ستفحص جدول الشهر القادم أيضًا؟',",
  "    yes: 'نعم', no: 'لا', unsureYet: 'لا أدري', replyCopy: 'انسخ الملخص', replyDone: 'نُسخ. الصقه في محادثتك معه.',",
  "    reply: function (x) {",
  "      return ['ClockDoctor', 'الجدول: ' + rows(x.rows) + ' فيها وقت' + (x.files > 1 ? '، عدد الملفات: ' + x.files : ''),",
  "        'النتيجة: ' + (x.found.length ? x.found.map(function (f) { return rows(f.rows) + (f.range ? '، ' + (f.range.side === 'ahead' ? 'متقدمة ' : f.range.side === 'behind' ? 'متأخرة ' : 'تختلف ') + (f.range.lo === f.range.hi ? 'نحو ' + hoursAr(f.range.lo) : 'من ' + f.range.lo + ' إلى ' + hoursAr(f.range.hi)) : ''); }).join('؛ ') +",
  "          (x.how === 'weak' ? ' (إشارة ضعيفة)' : x.how === 'hand' ? ' (حددها المستخدم بنفسه)' : '') : x.why),",
  "        x.city ? 'المدينة المختارة: ' + x.city + (x.utc === null ? '' : x.utc ? '. توقيت UTC يفسر الفرق' : '. توقيت UTC لا يفسر الفرق') : '',",
  "        x.knew ? 'كان يعرف من قبل: ' + x.knew : '', x.right ? 'كلام الصفحة صحيح: ' + x.right : '', x.next ? 'الشهر القادم: ' + x.next : ''].filter(Boolean).join('\\n');",
  "    },",
  "    weak: function (line) { return 'إشارة ضعيفة: ' + line; },",
  "    weakText: function (city) { return 'هذا أقل يقينًا من التنبيه المعتاد. بحثت الصفحة عنه لأنه يطابق الفرق بين ' + city + ' وتوقيت UTC. وقد يبدو مثله أناس لهم ساعات مختلفة، فراجع صفًا تعرف وقته الحقيقي قبل أن تعتمد النتيجة.'; },",
  "    weakDays: 'هذه الصفوف تغطي أيامًا قليلة فقط. وقد يبدو مثلها عطلة مزدحمة أو مناسبة واحدة، فراجع صفًا تعرف وقته الحقيقي قبل أن تعتمد النتيجة.',",
  "    weakEdges: 'لا شيء في الجدول يدل على أول هذه الصفوف وآخرها. وقد يبدو مثلها أناس يسهرون فترة من الزمن، فراجع صفًا تعرف وقته الحقيقي قبل أن تعتمد النتيجة.',",
  "    whereMost: 'أين سُجّل معظم هذه الصفوف؟',",
  "    sharper: function (city) { return 'الفحص أدق حين يعرف المدينة. هذه المرة استعمل ' + city + '.'; },",
  "    filesTitle: 'قارن الملفات بنفسك',",
  "    filesText: 'للفروق الصغيرة التي لا يمكن إثباتها. كل شريط يوم واحد، ويصير أغمق حيث تكثر الصفوف. إذا كان المتجر يفتح في التاسعة وملفه يبدأ في الثامنة، فقد يكون الملف متقدمًا أو متأخرًا ساعة. لا يعرف ذلك إلا من يعرف المتجر.',",
  "    rowsFrom: function (a, b, k) { return 'الصفوف ' + n(a) + ' إلى ' + n(b) + ' (' + n(k) + ')'; },",
  "    rowCount: rows,",
  "    between: function (a, b) { return 'تسعة من كل عشرة صفوف بين ' + a + ' و' + b; },",
  "    wrongOne: 'هذا الملف هو الخاطئ', takeBack: 'تراجع عن اختياري',",
  "    chosen: function (label, first, last, k) { return label ? 'حددتَ (' + own(label) + ')، وفيه ' + rows(k) + '.' : 'حددتَ الصفوف ' + n(first) + ' إلى ' + n(last) + '.'; },",
  "    chosenText: 'الإيقاع لا يثبت هذا، فالأمر يعتمد على معرفتك أنت. أجب في الأسفل، ثم راجع صفًا تتذكر وقته.',",
  "    chosenUtc: function (city, lo, hi, ahead) { return 'لو كُتبت هذه الصفوف بتوقيت UTC، فهو ' + utcSide(city, lo, hi, ahead) + '.'; },",
  "    noteLate: function (k) { return 'صفوف تنتهي بعد منتصف الليل: ' + n(k) + '. وقت الانصراف فيها أبكر من وقت الحضور، فقُرئت على أنها في اليوم التالي.'; },",
  "    menuCompare: 'قارن الملفات',",
  "    noteTwo: 'التاريخ والوقت هنا في عمودين، لذلك يجمعهما العمود الجديد. فالتصحيح قد ينقل صفًا إلى يوم آخر.',",
  "    noteAlone: 'إذا لصقت عدة ملفات ثم رتبتها حسب الوقت، فقد يبدو الجدول هكذا أيضًا. أبقِ عمودًا يذكر من أي ملف جاء كل صف، فيمكن فحص الصفوف المختلطة.',",
  "    parts: function (k) { return k === 2 ? 'جزآن من هذا الجدول لا يناسبان الباقي.' : count(k, ['', '', 'أجزاء', 'جزءًا', 'جزء']) + ' من هذا الجدول لا تناسب الباقي.'; },",
  "    thisIs: function (label) { return 'هذا الجزء هو (' + own(label) + '). '; },",
  "    explain: 'حسب الوقت المكتوب، تنشط هذه الصفوف حين تهدأ بقية الجدول. الإيقاع يكشف أن هناك خللًا، لكنه لا يعطي عدد الساعات بالضبط. وقد يكون السبب وردية ليلية، أو فرعًا يفتح في ساعات أخرى، أو شخصًا واحدًا يسهر.',",
  "    ok: function (k) { return ['لم يظهر جزء مختلف عن الباقي.', 'تبدو كل الأوقات (' + n(k) + ') على إيقاع يوم واحد. الفروق الكبيرة أوضح: فرق 3 أو 4 ساعات قد يفوت الفحص، وفرق ساعة أو ساعتين لا يمكن إثباته بهذه الطريقة.']; },",
  "    few: function (k, min) { return ['الصفوف قليلة ولا تكفي للحكم.', 'يلزم ' + min + ' صف على الأقل فيها تاريخ ووقت. عددها في هذا العمود: ' + n(k) + '.']; },",
  "    flat: function () { return ['لا ليل في هذه الأوقات.', 'الصفوف موزعة على مدار اليوم، فلا إيقاع يمكن مقارنته. الآلات والخدمات التي تعمل على مدار الساعة لا يمكن فحصها بهذه الطريقة.']; },",
  "    notime: function () {",
  "      return ['لم أجد تاريخًا ومعه وقت.', 'يجب أن يشبه عمود الوقت أحد هذه الأشكال: ' + own('2026-11-03 17:32') + ' أو ' + own('03/11/2026 05:32 م') + ' أو ' + own('3 Nov 2026 17:32') +",
  "        '. ويصح أيضًا أن يكون التاريخ في عمود والوقت في عمود آخر.'];",
  "    },",
  "    zoned: function (k, min, m) {",
  "      return m.mixed ? ['هذه الأوقات مكتوبة بأكثر من توقيت.', 'التوقيت المكتوب بجانبها: ' + listAr(m.names) + '. لا شيء يحتاج إلى تخمين: اختر مدينة، فيُحوَّل كل صف بدقة.']",
  "        : ['هذه الأوقات مكتوب معها توقيتها.', 'التوقيت المكتوب بجانبها: ' + listAr(m.names) + '، فلا شيء يحتاج إلى تخمين. إن أردت أن تراها بتوقيت مدينة، فاختر المدينة، ويُحوَّل كل صف بدقة.'];",
  "    },",
  "    marks: function (k, min, m) {",
  "      return ['بعض الصفوف مكتوب معها توقيتها.', 'صفوف كُتب معها ' + listAr(m.names) + ': ' + n(m.rows) + '. صفوف لم يُكتب معها شيء: ' + n(m.plain) + '. ما كُتب معه توقيته يُحوَّل بدقة، بلا تخمين.'];",
  "    },",
  "    whereMarks: 'بتوقيت أي مدينة تريد العمود؟',",
  "    bring: function (k, city) { return 'حوّل الصفوف المكتوب معها توقيتها (' + n(k) + ') إلى توقيت ' + city + '.'; },",
  "    wholeQ: 'بأي توقيت كُتبت هذه الأوقات؟', plainQ: 'بأي توقيت كُتبت الصفوف التي لا توقيت معها؟',",
  "    asCity: function (city, a, b) { return 'بتوقيت ' + city + (a ? '. تسعة من كل عشرة صفوف تقع إذن بين ' + a + ' و' + b : '') + '.'; },",
  "    asUtc: function (city, a, b) { return 'بتوقيت UTC' + (a ? '. وهذا في ' + city + ' بين ' + a + ' و' + b : '') + '.'; },",
  "    repaired: function (k) { return 'صُحّح ' + rows(k) + '. العمود القديم يبقى كما هو، والجديد يُضاف بجانبه.'; },",
  "    needOrder: 'حدد كيف كُتبت التواريخ، لأن التصحيح قد ينقل بعض الصفوف إلى يوم آخر.',",
  "    nothing: 'لن يتغير شيء قبل أن تجيب.',",
  "    noteZoned: function (k) { return 'صفوف مكتوب معها توقيتها: ' + n(k) + '. لم تدخل في المقارنة.'; },",
  "    noteBlank: function (k) { return 'صفوف وقتها 00:00 بالضبط: ' + n(k) + '. هذا يعني غالبًا أن الوقت لم يُسجَّل، فلم تدخل في الفحص ولن تتغير.'; },",
  "    noteUnread: function (k) { return 'خلايا في هذا العمود تعذّرت قراءتها كوقت: ' + n(k) + '.'; },",
  "    noteMixed: 'بعض التواريخ هنا تبدأ باليوم وبعضها بالشهر. راجع بنفسك التواريخ القريبة من منتصف الليل.',",
  "    setByYou: function (hours) { return hours > 0 ? 'كما حددت: طُرحت ' + spanAr(hours * 60, true) + ' من كل صف في هذا الجزء.' : 'كما حددت: أُضيفت ' + spanAr(-hours * 60, true) + ' إلى كل صف في هذا الجزء.'; },",
  "    fitsBlock: function (city, lo, hi, ahead) {",
  "      return 'هذه الصفوف تناسب توقيت UTC، وهو ' + utcSide(city, lo, hi, ahead) + ' في تلك الأيام. صُحّحت من UTC صفًا صفًا، مع مراعاة التوقيت الصيفي. ' +",
  "        'لو سُجّلت في مكان قريب من UTC بساعة أو ساعتين لبدت مثله، فراجع صفًا تعرف وقته الحقيقي.';",
  "    },",
  "    fitsRest: function (city, lo, hi, ahead, these, others) {",
  "      return 'هذه الصفوف لا تناسب توقيت UTC، لكن بقية الصفوف تناسبه. إذا كانت هذه الصفوف (' + n(these) + ') بتوقيت ' + city + '، فالبقية (' + n(others) + ') هي المكتوبة بتوقيت UTC، وهو ' + utcSide(city, lo, hi, ahead) + '.';",
  "    },",
  "    fitsEither: function (lo, hi) { return 'توقيت UTC يفسر الفرق. لكن حين يكون الفرق ' + gapAr(lo, hi) + '، لا يستطيع الإيقاع أن يحدد أي الجزأين بتوقيت UTC.'; },",
  "    fitsNone: function (city) { return 'إذا كانت بقية الصفوف بتوقيت ' + city + '، فتوقيت UTC لا يفسر هذا الفرق. إن كنت تعرف الفرق، فحدده في الأسفل.'; },",
  "    edges: function (k) { return 'لا حدود واضحة لهذا الجزء في الجدول، فأول صف وآخر صف تخمين، بفارق نحو ' + rowsOf(k) + '. صححهما إن كنت تعرف.'; },",
  "    first: 'أول صف', last: 'آخر صف',",
  "    whatToRepair: 'ما الذي تريد تصحيحه؟', nothingYet: 'لا شيء الآن',",
  "    these: function (k) { return 'هذه الصفوف (' + n(k) + ')'; }, others: function (k) { return 'بقية الصفوف (' + n(k) + ')'; },",
  "    ownQ: 'أو حدد الفرق بنفسك: هذه الصفوف',",
  "    ownChoice: function (hours) { return (hours > 0 ? 'متقدمة ' : 'متأخرة ') + spanAr(Math.abs(hours) * 60); },",
  "    lineRest: 'بقية الصفوف', lineOdd: 'هذه الصفوف كما هي', lineFixed: 'هذه الصفوف بعد التصحيح', lineRestFixed: 'بقية الصفوف بعد التصحيح',",
  "    asleep: 'هدوء الباقي', chartLabel: 'نسبة الصفوف في كل ساعة من اليوم. الأرقام في الجدول تحت الرسم.',",
  "    hourSpan: function (h) { return 'من ' + h + ':00 إلى ' + (h + 1) + ':00'; },",
  "    numbers: 'نسبة الصفوف في كل ساعة، بالأرقام', hour: 'الساعة', row: 'الصف', now: 'الآن', after: 'بعد التصحيح',",
  "    more: function (k) { return 'وبقية الصفوف: ' + n(k); },",
  "    tag: 'مصحَّح', untitled: 'الوقت',",
  "    copied: function (k, cols) {",
  "      return cols > 1 ? 'نُسخت الأعمدة كاملة مع العناوين (' + rows(k) + '). الصقها في أعمدة فارغة (' + cols + ') بدءًا من الصف 1.'",
  "        : 'نُسخ العمود كاملًا مع العنوان (' + rows(k) + '). الصقه في عمود فارغ بدءًا من الصف 1.';",
  "    },",
  "    copyFailed: 'رفض المتصفح النسخ. احفظ الملف بدلًا منه.',",
  "    saved: function (name, book) { return 'حُفظ ' + own(name) + '.' + (book ? ' هو ملف Excel نفسه، وفي آخره العمود الجديد.' : ''); }, notSaved: 'لم يُحفظ الملف.'",
  "  };",
  "",
  "  var cityAr = {",
  "    'Asia/Muscat': 'مسقط', 'Asia/Dubai': 'دبي', 'Asia/Riyadh': 'الرياض', 'Asia/Kuwait': 'الكويت', 'Asia/Qatar': 'قطر', 'Asia/Bahrain': 'البحرين', 'Asia/Baghdad': 'بغداد',",
  "    'Asia/Amman': 'عمّان', 'Africa/Cairo': 'القاهرة', 'Africa/Casablanca': 'الدار البيضاء', 'Asia/Kolkata': 'الهند (كولكاتا)', 'Asia/Karachi': 'كراتشي', 'Asia/Dhaka': 'دكا',",
  "    'Asia/Manila': 'مانيلا', 'Asia/Singapore': 'سنغافورة', 'Asia/Shanghai': 'شنغهاي', 'Asia/Tokyo': 'طوكيو', 'Australia/Sydney': 'سيدني', 'Africa/Johannesburg': 'جوهانسبرغ',",
  "    'Europe/London': 'لندن', 'Europe/Berlin': 'برلين', 'Europe/Istanbul': 'إسطنبول', 'America/New_York': 'نيويورك', 'America/Chicago': 'شيكاغو', 'America/Denver': 'دنفر',",
  "    'America/Los_Angeles': 'لوس أنجلوس', 'America/Sao_Paulo': 'ساو باولو'",
  "  };",
  "  // The sample's own words, so that the example reads as one language.",
  "  var sampleAr = { 'Branch,Sold at,Amount': 'الفرع,وقت البيع,المبلغ', Bronx: 'برونكس', Brooklyn: 'بروكلين', Queens: 'كوينز', Manhattan: 'مانهاتن', 'Staten Island': 'ستاتن آيلاند' };",
  "",
  "  return {",
  "    en: en, ar: ar, cities: Object.keys(cityAr),",
  "    city: function (zone, lang) {",
  "      if (lang === 'ar' && cityAr[zone]) return cityAr[zone];",
  "      var plain = zone.split('/').pop().replace(/_/g, ' ');",
  "      return lang === 'ar' ? own(plain) : plain;",
  "    },",
  "    sample: function (text, lang) {",
  "      if (lang !== 'ar') return text;",
  "      return text.split('\\n').map(function (l, i) {",
  "        if (!i) return sampleAr[l] || l;",
  "        var cut = l.indexOf(',');",
  "        return (sampleAr[l.slice(0, cut)] || l.slice(0, cut)) + l.slice(cut);",
  "      }).join('\\n');",
  "    }",
  "  };",
  "})();",
  "",
  "if (typeof module !== 'undefined' && module.exports) module.exports = WORDS;",
  "</script>",
  "<script>",
  "",
  "</script>",
  "<script type=\"text/plain\" id=\"sampleData\"></script>",
  "<script>",
  "{",
  "const $ = id => document.getElementById(id);",
  "const el = (tag, text, cls) => { const e = document.createElement(tag); if (text != null) e.textContent = text; if (cls) e.className = cls; return e; };",
  "const num = n => n.toLocaleString('en-US');",
  "",
  "// Inside Google Sheets the same page is the sidebar: it reads the open sheet and writes a column.",
  "const sheet = window.google && google.script && google.script.run ? google.script : null;",
  "",
  "const state = { text: '', table: null, files: null, also: false, name: '', sample: false, col: null, zone: '', order: '', picks: [], hours: [], edges: [], marks: true, whole: false, chosen: null };",
  "let result = null, fixed = null, outs = [], saver = null, lang = 'en', T = WORDS.en;",
  "const city = z => WORDS.city(z, lang);",
  "const device = () => { const z = Intl.DateTimeFormat().resolvedOptions().timeZone; return z && z.includes('/') && !z.startsWith('Etc/') ? z : ''; };",
  "const hinted = () => state.zone || state.home || device();   // the city the check may lean on",
  "",
  "/* ---- language: the link (#ar or #en), then the last choice, then the browser ---- */",
  "function wanted() {",
  "  const h = location.hash.slice(1);",
  "  if (WORDS[h] === WORDS.en || WORDS[h] === WORDS.ar) return h;",
  "  let kept = null;",
  "  try { kept = localStorage.getItem('clockdoctor-lang'); } catch {}",
  "  return kept === 'ar' || kept === 'en' ? kept : /^ar\\b/i.test(navigator.language || '') ? 'ar' : 'en';",
  "}",
  "function speak(next) {",
  "  lang = next; T = WORDS[lang];",
  "  document.documentElement.lang = lang; document.documentElement.dir = lang === 'ar' ? 'rtl' : 'ltr';",
  "  document.querySelectorAll('[data-t]').forEach(e => { e.textContent = T[e.dataset.t]; });",
  "  $('paste').placeholder = T.placeholder; $('paste').setAttribute('aria-label', T.pasteLabel);",
  "  $('lang').textContent = T.other; $('lang').lang = lang === 'ar' ? 'en' : 'ar';",
  "  fillZones();",
  "  $('order').replaceChildren(new Option(T.choose, ''), new Option(T.dayFirst, 'dmy'), new Option(T.monthFirst, 'mdy'));",
  "  if (state.sample) state.text = WORDS.sample($('sampleData').textContent, lang);",
  "  if (sheet) { $('copy').textContent = T.write; $('again').textContent = T.recheck; }",
  "  if (state.text || state.table || state.files) check();",
  "}",
  "",
  "/* ---- choices ---- */",
  "function fillZones() {",
  "  const s = $('zone'), all = Intl.supportedValuesOf ? Intl.supportedValuesOf('timeZone') : WORDS.cities;",
  "  const here = device();",
  "  const group = (label, list, name) => { const g = el('optgroup'); g.label = label; list.forEach(z => { const o = el('option', name(z)); o.value = z; g.append(o); }); s.append(g); };",
  "  s.replaceChildren(new Option(T.dontKnow, ''));",
  "  if (here) group(T.device, [here], city);",
  "  group(T.cities, WORDS.cities.filter(z => z !== here), city);",
  "  group(T.places, all.filter(z => z.includes('/')), z => z.replace(/_/g, ' '));",
  "  s.value = state.zone;",
  "}",
  "",
  "/* ---- loading a table ---- */",
  "function load(text, name, sample) {",
  "  if (text.trim()) start({ text, name, sample: !!sample });",
  "}",
  "function start(what) {",
  "  $('trouble').hidden = true;",
  "  Object.assign(state, { text: '', table: null, files: null, name: '', sample: false, also: false, col: null, zone: '', order: '', picks: [], hours: [], edges: [], marks: true, whole: false, chosen: null }, what);",
  "  check();",
  "}",
  "/** Files from the picker or dropped on the page. Each sheet that holds times counts as a file. */",
  "async function openFiles(list) {",
  "  const all = [];",
  "  $('trouble').hidden = false; $('trouble').textContent = T.opening;",
  "  for (const f of list) {",
  "    try {",
  "      const data = await f.arrayBuffer(), b = new Uint8Array(data), text = () => new TextDecoder(b[0] === 0xFF && b[1] === 0xFE ? 'utf-16le' : 'utf-8').decode(b);",
  "      const zip = b[0] === 0x50 && b[1] === 0x4B || b[0] === 0xD0 && b[1] === 0xCF, page = !zip && /\\.xls$/i.test(f.name) && /<table[\\s>]/i.test(text());",
  "      if (!zip && !page) { all.push({ name: f.name, ...Clock.readTable(text()) }); continue; }",
  "      const sheets = (await Excel.read(data)).filter(s => s.rows.length), timed = sheets.filter(s => Clock.timeColumns(s).length);",
  "      (timed.length ? timed : sheets.slice(0, 1)).forEach(s => all.push({ name: timed.length > 1 ? f.name + ' · ' + s.name : f.name, rows: s.rows, delim: ',', source: s.path ? { data, path: s.path } : null }));",
  "    } catch (e) {",
  "      $('trouble').textContent = e.message === 'old' ? T.oldExcel(f.name) : e.message === 'locked' ? T.locked(f.name) : e.message === 'unsupported' ? T.tooOld : T.unread(f.name);",
  "      return;",
  "    }",
  "  }",
  "  $('trouble').hidden = true;",
  "  const names = new Set(all.map(f => f.name));",
  "  if (names.size < all.length) all.forEach((f, i) => { f.name = (i + 1) + '. ' + f.name; });",
  "  if (all.filter(f => Clock.timeColumns(f).length).length > 1) start({ files: all });",
  "  else if (all.length) { const one = all.find(f => Clock.timeColumns(f).length) || all[0]; start({ table: one, name: one.name }); }",
  "}",
  "function check() {",
  "  $('start').hidden = $('idle').hidden = true;",
  "  $('loaded').hidden = $('result').hidden = false;",
  "  const table = state.files ? Clock.joinFiles(state.files, { order: state.order || undefined, file: T.file, time: T.time }) : state.table || Clock.readTable(state.text);",
  "  result = Clock.analyse(table, { col: state.col == null ? undefined : state.col, order: !state.files && state.order || undefined, city: state.chosen == null ? hinted() || undefined : undefined });",
  "  // Found again by what it is, since its place in the list can change between checks.",
  "  if (table.pieces) {",
  "    Object.assign(result.column, { orderUnsure: table.orderUnsure, late: table.late });",
  "    result.files.list.forEach(f => { f.label = inFiles(f.rowList); });",
  "  }",
  "  const which = state.chosen == null ? -1 : result.files.list.findIndex(f => fileKey(f) === state.chosen);",
  "  if (which >= 0) result = Clock.choose(result, which); else state.chosen = null;",
  "  result.blocks.forEach((b, i) => { b.margin = b.seen ? 0 : Math.max(5, b.early[1] - b.early[0], b.late[1] - b.late[0]); if (state.edges[i]) Clock.setEdges(result, b, ...state.edges[i]); });",
  "  if (table.pieces) result.blocks.forEach(b => { b.label = inFiles(result.at.slice(b.from, b.to)); });",
  "  const c = table.pieces ? [] : result.columns;",
  "  $('what').textContent = table.pieces ? table.pieces.map(p => p.name).join(' + ') : state.sample ? T.sampleName : state.name || T.pasted;",
  "  const timed = result.at ? result.at.length + result.zoned : null;",
  "  $('extra').textContent = table.pieces ? T.sizeFiles(table.pieces.length, timed) : T.size(table.rows.length, timed);",
  "  $('colBox').hidden = c.length < 2;",
  "  $('col').replaceChildren(...c.map(x => new Option(x.name || T.column(x.col + 1), x.id)));",
  "  if (result.column) $('col').value = result.column.id;",
  "  $('zone').value = state.zone;",
  "  draw();",
  "}",
  "",
  "/* ---- what the page says ---- */",
  "/** Rows of the joined table, named by the files they came from. */",
  "function inFiles(rowList) {",
  "  const t = result.table, first = t.index[rowList[0]], last = t.index[rowList[rowList.length - 1]], seen = {};",
  "  rowList.forEach(r => { const p = t.index[r][0]; seen[p] = (seen[p] || 0) + 1; });",
  "  const inside = Object.keys(seen), whole = inside.every(p => seen[p] >= result.at.filter(r => t.index[r][0] === +p).length);",
  "  if (whole) return inside.map(p => t.pieces[p].name).join(' + ');",
  "  return inside.length === 1 ? T.inFile(t.pieces[inside[0]].name, first[1] + 1, last[1] + 1) : inside.map(p => t.pieces[p].name).join(' + ');",
  "}",
  "const rowName = r => result.table.index ? result.table.index[r][1] + 1 : r + 1;   // the row in the person's own file",
  "const headline = b => result.table.pieces ? T.fileRuns(b.label, b.rows, Clock.range(b)) : b.scattered ? T.scattered(b.label, b.rows, Clock.range(b)) : T.headline(b.first, b.last, Clock.range(b));",
  "function draw() {",
  "  const bad = result.verdict === 'blocks', blocks = result.blocks, many = blocks.length > 1, col = result.column;",
  "  const mine = result.chosen != null, b0 = blocks[0], weak = t => result.unsure ? T.weak(t) : t, say = T[result.verdict];",
  "  const why = { city: () => T.weakText(city(hinted())), days: () => T.weakDays, edges: () => T.weakEdges }[result.why] || (() => T.explain);",
  "  const [title, text] = mine ? [T.chosen(b0.label, b0.first, b0.last, b0.rows), T.chosenText] : bad",
  "    ? [weak(many ? T.parts(blocks.length) : headline(b0)), (!many && b0.label && !b0.scattered && !result.table.pieces ? T.thisIs(b0.label) : '') + why()]",
  "    : say(result.at ? result.at.length : 0, Clock.LIMITS.minRows, result.marks);",
  "  $('verdict').firstElementChild.textContent = title;",
  "  $('verdict').lastElementChild.textContent = text;",
  "  const ok = result.verdict === 'ok', named = result.marks && !bad, exact = exactly(bad);",
  "  const choices = bad ? blocks.map(choiceFor) : [], wanted = choices.some(Boolean) || !bad && !!(exact.marks || exact.whole);",
  "  const ready = wanted && (!col.orderUnsure || state.order);",
  "  $('blocks').hidden = !bad;",
  "  $('take').hidden = !bad && !wanted;",
  "  $('ask').hidden = !result.at || !result.at.length && !result.marks;",
  "  $('where').textContent = named ? T.whereMarks : bad ? T.whereQ : T.whereMost;",
  "  $('hint').textContent = ok && hinted() ? T.sharper(city(hinted())) : '';",
  "  filesView(ok || result.chosen != null);",
  "",
  "  $('orderBox').hidden = !((bad || wanted) && col.orderUnsure);",
  "  $('order').value = state.order;",
  "",
  "  // A column that had zone marks loses them, so its new heading says whose clock it is on.",
  "  const tag = exact.marks || exact.whole ? T.tag + (lang === 'ar' ? '، ' : ', ') + city(state.zone) : T.tag;",
  "  fixed = ready ? Clock.repair(result, choices, tag, T.untitled, exact) : null;",
  "  exactView(bad, exact);",
  "  const others = bad || wanted ? Clock.otherTimes(result) : [];",
  "  $('alsoBox').hidden = !others.length;",
  "  $('alsoBox').lastElementChild.textContent = T.also(others.join(', '));",
  "  $('also').checked = state.also;",
  "  outs = ready ? Clock.repairAll(result, choices, { tag, untitled: T.untitled, also: state.also, ...exact }) : [];",
  "  // Copying must work for every file: whoever opens a shared link may not be allowed to save.",
  "  $('copy').hidden = outs.length > 1;",
  "  $('copies').replaceChildren(...(outs.length > 1 ? outs : []).map(o => { const k = el('button', T.copyOf(o.name)); k.type = 'button'; k.onclick = () => copyOut(o); return k; }));",
  "  if (bad) $('blocks').replaceChildren(...blocks.map((b, i) => blockView(b, i, choices[i], many)));",
  "  $('copy').disabled = $('save').disabled = !fixed;",
  "  status(fixed ? result.table.pieces ? T.repairedIn(fixed.changed, outs.map(o => o.name).join(', ')) : (sheet ? T.ready : T.repaired)(fixed.changed) : wanted ? T.needOrder : T.nothing);",
  "",
  "  const notes = [];",
  "  if (result.table.skipped && result.table.skipped.length) notes.push(T.skipped(result.table.skipped.join(', ')));",
  "  if (bad && col.late) notes.push(T.noteLate(col.late));",
  "  if (result.zoned && bad) notes.push(T.noteZoned(result.zoned));",
  "  if (result.blank) notes.push(T.noteBlank(result.blank));",
  "  if (result.unread && result.at) notes.push(T.noteUnread(result.unread));",
  "  if (col && col.orderMixed) notes.push(T.noteMixed);",
  "  if ((bad || wanted) && col.date !== undefined) notes.push(T.noteTwo);",
  "  if (result.verdict === 'ok' && result.alone) notes.push(T.noteAlone);",
  "  $('notes').replaceChildren(...notes.map(n => el('p', n)));",
  "  replyView();",
  "}",
  "/** What needs no rhythm: rows that name their zone, and a table that the person knows is all in UTC. */",
  "function exactly(bad) {",
  "  if (!state.zone) return {};",
  "  return { marks: result.marks && state.marks ? state.zone : '', whole: !bad && state.whole && result.at.length && moves(state.zone) ? state.zone : '' };",
  "}",
  "const moves = zone => result.at.some(r => Clock.offsetAt(zone, result.column.wall[r]));",
  "const clock = m => String(Math.floor(m / 60)).padStart(2, '0') + ':' + String(m % 60).padStart(2, '0');",
  "function exactView(bad, exact) {",
  "  const box = $('exact'), { at, column, marks } = result;",
  "  box.replaceChildren();",
  "  if (!state.zone || !at) return;",
  "  const here = city(state.zone);",
  "  if (marks) {",
  "    const l = el('label', null, 'pick'), i = el('input');",
  "    i.type = 'checkbox'; i.id = 'marks'; i.checked = state.marks;",
  "    i.onchange = () => { state.marks = i.checked; draw(); $('marks').focus(); };",
  "    l.append(i, el('span', T.bring(marks.rows, here))); box.append(l);",
  "  }",
  "  if (bad) return;",
  "  if (at.length && moves(state.zone)) {",
  "    const f = el('fieldset'), day = walls => { if (result.verdict === 'flat') return []; const d = Clock.dayOfWork(walls); return [clock(d.start), clock(d.end)]; };",
  "    const walls = at.map(r => column.wall[r]);",
  "    f.append(el('legend', marks ? T.plainQ : T.wholeQ));",
  "    [[false, T.asCity(here, ...day(walls))], [true, T.asUtc(here, ...day(walls.map(w => w + Clock.offsetAt(state.zone, w) * 6e4)))]].forEach(([v, t]) => {",
  "      const l = el('label'), i = el('input');",
  "      i.type = 'radio'; i.name = 'whole'; i.id = v ? 'inUtc' : 'inCity'; i.checked = state.whole === v;",
  "      i.onchange = () => { state.whole = v; draw(); $(i.id).focus(); };",
  "      l.append(i, t); f.append(l);",
  "    });",
  "    box.append(f);",
  "  }",
  "  const list = (exact.marks ? marks.list : []).concat(exact.whole ? at : []).sort((a, b) => a - b);",
  "  if (list.length) box.append(rowsTable(list.slice(0, 4), list.length));",
  "}",
  "function choiceFor(b, i) {",
  "  if (state.hours[i]) return { hours: +state.hours[i] };",
  "  if (!state.zone) return null;",
  "  if (result.chosen != null) return state.picks[i] === 'block' ? { from: 'utc', zone: state.zone, side: 'block' } : null;",
  "  const fit = Clock.utcFit(result, b, state.zone).fits;",
  "  const side = fit === 'block' ? 'block' : fit && state.picks[i];",
  "  return side ? { from: 'utc', zone: state.zone, side } : null;",
  "}",
  "function says(b, i, choice) {",
  "  if (choice && choice.hours) return T.setByYou(choice.hours);",
  "  if (!state.zone) return '';",
  "  const f = Clock.utcFit(result, b, state.zone), here = city(state.zone), a = Math.abs(f.min), z = Math.abs(f.max);",
  "  const lo = Math.min(a, z), hi = Math.max(a, z), ahead = f.max <= 0;",
  "  if (result.chosen != null) return hi ? T.chosenUtc(here, lo, hi, ahead) : T.fitsNone(here);",
  "  if (f.fits === 'block') return T.fitsBlock(here, lo, hi, ahead);",
  "  if (f.fits === 'rest') return T.fitsRest(here, lo, hi, ahead, b.rows, result.rest.n);",
  "  return f.fits === 'either' ? T.fitsEither(lo, hi) : T.fitsNone(here);",
  "}",
  "",
  "/* ---- one block ---- */",
  "function blockView(b, i, choice, many) {",
  "  const box = el('div', null, 'block');",
  "  if (many) { box.append(el('h3', headline(b))); if (b.label && !b.scattered) box.append(el('p', b.label, 'soft')); }",
  "  if (!b.seen) {",
  "    const e = el('div', null, 'edges');",
  "    e.append(el('p', T.edges(b.margin), 'soft'));",
  "    [[T.first, 'first'], [T.last, 'last']].forEach(([t, k]) => {",
  "      const l = el('label', t), n = el('input');",
  "      n.type = 'number'; n.inputMode = 'numeric'; n.min = 1; n.value = b[k]; n.id = k + i; l.htmlFor = n.id;",
  "      n.onchange = () => {",
  "        const v = k === 'first' ? [+n.value, b.last] : [b.first, +n.value];",
  "        if (v[1] > v[0] && Clock.setEdges(result, b, ...v)) state.edges[i] = [b.first, b.last];",
  "        draw();",
  "      };",
  "      l.append(n); e.append(l);",
  "    });",
  "    box.append(e);",
  "  }",
  "  if (b.why === 'days' && !result.unsure) box.append(el('p', T.weakDays, 'soft'));",
  "  const line = says(b, i, choice);",
  "  if (line) box.append(el('p', line, 'says'));",
  "  const mine = result.chosen != null, fit = state.zone && !state.hours[i] ? Clock.utcFit(result, b, state.zone) : null;",
  "  if (fit && (mine ? fit.min || fit.max : fit.fits === 'rest' || fit.fits === 'either')) {",
  "    const f = el('fieldset');",
  "    f.append(el('legend', T.whatToRepair));",
  "    [['', T.nothingYet], (mine || fit.fits === 'either') && ['block', T.these(b.rows)], !mine && ['rest', T.others(result.rest.n)]].filter(Boolean).forEach(([v, t]) => {",
  "      const l = el('label'), r = el('input');",
  "      r.type = 'radio'; r.name = 'side' + i; r.id = 'side' + i + (v || 'none'); r.checked = (state.picks[i] || '') === v;",
  "      r.onchange = () => { state.picks[i] = v; draw(); $(r.id).focus(); };",
  "      l.append(r, t); f.append(l);",
  "    });",
  "    box.append(f);",
  "  }",
  "  const own = el('label'), pick = el('select');",
  "  own.style.cssText = 'display:grid;gap:6px;margin-top:16px;font-weight:600;max-width:420px';",
  "  pick.id = 'hours' + i;",
  "  pick.append(new Option(T.choose, ''));",
  "  for (let h = 14; h >= -14; h -= 0.5) if (h) pick.append(new Option(T.ownChoice(h), h));",
  "  pick.value = state.hours[i] || '';",
  "  pick.onchange = () => { state.hours[i] = pick.value; draw(); $(pick.id).focus(); };",
  "  own.append(T.ownQ, pick);",
  "  box.append(own, chart(b, choice), rowsView(b, choice));",
  "  return box;",
  "}",
  "",
  "/* ---- the files side by side ---- */",
  "const fileKey = f => [f.first, f.last, f.rows].join('|');   // not the label, which changes with the language",
  "function filesView(open) {",
  "  const box = $('files'), list = result.files ? result.files.list : [];",
  "  box.hidden = list.length < 2;",
  "  box.replaceChildren();",
  "  if (list.length < 2) return;",
  "  const d = el('details');",
  "  d.open = open;",
  "  d.append(el('summary', T.filesTitle), el('p', T.filesText));",
  "  list.forEach((f, i) => {",
  "    const row = el('div', null, 'f'), day = el('div', null, 'day'), hrs = el('div', null, 'hrs'), foot = el('div', null, 'row'), top = Math.max(...f.counts);",
  "    row.append(el('b', f.label || T.rowsFrom(f.first, f.last, f.rows)));",
  "    if (f.label) row.append(el('span', result.files.scattered || result.table.pieces ? T.rowCount(f.rows) : T.rowsFrom(f.first, f.last, f.rows), 'soft'));",
  "    f.counts.forEach(c => { const h = el('i'); h.style.cssText = `background:var(--act);opacity:${(c / top).toFixed(2)}`; day.append(h); });",
  "    day.setAttribute('aria-hidden', 'true');",
  "    ['0:00', '6:00', '12:00', '18:00'].forEach(t => hrs.append(el('span', t)));",
  "    const pick = el('button', result.chosen === i ? T.takeBack : T.wrongOne);",
  "    pick.type = 'button'; pick.id = 'file' + i;",
  "    pick.onclick = () => { Object.assign(state, { chosen: result.chosen === i ? null : fileKey(f), picks: [], hours: [], edges: [] }); check(); $('verdict').scrollIntoView({ block: 'start' }); };",
  "    foot.append(el('span', T.between(clock(f.start), clock(f.end)), 'soft'), pick);",
  "    row.append(day, hrs, foot); d.append(row);",
  "  });",
  "  box.append(d);",
  "}",
  "",
  "/* ---- the day, hour by hour ---- */",
  "function movedCounts(b, choice) {",
  "  const out = Array(24).fill(0), { at, flagged, column } = result, rest = choice.side === 'rest';",
  "  for (let i = rest ? 0 : b.from; i < (rest ? at.length : b.to); i++) {",
  "    if (rest && flagged[i]) continue;",
  "    const w = column.wall[at[i]];",
  "    out[Clock.hourOf(choice.zone ? w + Clock.offsetAt(choice.zone, w) * 6e4 : w - choice.hours * 36e5)]++;",
  "  }",
  "  return out;",
  "}",
  "function chart(b, choice) {",
  "  const share = c => { const t = c.reduce((s, x) => s + x, 0); return c.map(x => x / t * 100); };",
  "  const lines = [[T.lineRest, 'var(--rest)', share(result.rest.counts)], [T.lineOdd, 'var(--odd)', share(b.counts)]];",
  "  if (choice) lines.push([choice.side === 'rest' ? T.lineRestFixed : T.lineFixed, 'var(--fix)', share(movedCounts(b, choice))]);",
  "  const p = result.rest.profile, sum6 = h => [0, 1, 2, 3, 4, 5].reduce((s, k) => s + p[(h + k) % 24], 0);",
  "  let quiet = 0; for (let h = 1; h < 24; h++) if (sum6(h) < sum6(quiet)) quiet = h;",
  "",
  "  const wrap = el('div', null, 'chart'), NS = 'http://www.w3.org/2000/svg', svg = document.createElementNS(NS, 'svg'), tip = el('div', null, 'tip');",
  "  const add = (tag, at, text) => { const e = document.createElementNS(NS, tag); for (const k in at) e.setAttribute(k, at[k]); if (text) e.textContent = text; svg.append(e); return e; };",
  "  tip.hidden = true;",
  "  svg.setAttribute('role', 'img');",
  "  svg.setAttribute('aria-label', T.chartLabel);",
  "  const top = Math.ceil(Math.max(...lines.flatMap(l => l[2])) / 2) * 2, H = 220, A = 26, B = 192;",
  "  let W = 0, cross = null;",
  "  const x = h => 2 + h / 23 * (W - 4), y = v => B - v / top * (B - A);",
  "  const paint = () => {",
  "    W = svg.clientWidth; if (!W) return;",
  "    svg.replaceChildren(); svg.setAttribute('viewBox', `0 0 ${W} ${H}`);",
  "    const step = (W - 4) / 23, bands = quiet + 5 > 23 ? [[quiet, 23], [0, (quiet + 5) % 24]] : [[quiet, quiet + 5]];",
  "    const wide = bands.reduce((m, z) => z[1] - z[0] > m[1] - m[0] ? z : m);",
  "    bands.forEach(([a, z]) => { const l = Math.max(0, x(a) - step / 2), r = Math.min(W, x(z) + step / 2); add('rect', { x: l, y: A - 22, width: r - l, height: B - A + 22, fill: 'var(--night)' }); });",
  "    add('text', { x: Math.max(6, x(wide[0]) - step / 2 + 8), y: A - 6 }, T.asleep);",
  "    add('line', { x1: 0, x2: W, y1: B, y2: B, stroke: 'var(--line)' });",
  "    [0, 6, 12, 18].forEach(h => add('text', { x: x(h), y: B + 20, 'text-anchor': h ? 'middle' : 'start' }, h + ':00'));",
  "    lines.forEach(([, colour, v], n) => add('path', { d: v.map((s, h) => (h ? 'L' : 'M') + x(h).toFixed(1) + ' ' + y(s).toFixed(1)).join(''), fill: 'none', stroke: colour, 'stroke-width': n ? 2.5 : 2, 'stroke-linejoin': 'round' }));",
  "    cross = add('line', { y1: A - 22, y2: B, stroke: 'var(--soft)', visibility: 'hidden' });",
  "  };",
  "  const ro = new ResizeObserver(paint); ro.observe(svg);",
  "  svg.onpointermove = svg.onpointerdown = e => {",
  "    const h = Math.max(0, Math.min(23, Math.round((e.offsetX - 2) / (W - 4) * 23)));",
  "    cross.setAttribute('x1', x(h)); cross.setAttribute('x2', x(h)); cross.setAttribute('visibility', 'visible');",
  "    tip.replaceChildren(el('b', T.hourSpan(h)), ...lines.map(([t, c, v]) => { const d = el('div'), k = el('i'); k.style.cssText = `display:inline-block;width:14px;height:3px;margin-inline-end:7px;vertical-align:middle;background:${c}`; d.append(k, el('b', v[h].toFixed(1) + '%'), ' ' + t); return d; }));",
  "    tip.hidden = false;",
  "    tip.style.left = Math.max(0, Math.min(W - tip.offsetWidth, x(h) + (x(h) > W / 2 ? -tip.offsetWidth - 12 : 12))) + 'px';",
  "  };",
  "  svg.onpointerleave = () => { tip.hidden = true; if (cross) cross.setAttribute('visibility', 'hidden'); };",
  "",
  "  const keys = el('div', null, 'keys');",
  "  lines.forEach(([t, c]) => { const k = el('span'), i = el('i'); i.style.background = c; k.append(i, t); keys.append(k); });",
  "  const more = el('details'), t = el('table');",
  "  more.append(el('summary', T.numbers), t);",
  "  t.append(line('th', [T.hour, ...lines.map(l => l[0])]), ...Array.from({ length: 24 }, (_, h) => line('td', [h + ':00', ...lines.map(l => l[2][h].toFixed(1) + '%')])));",
  "  wrap.append(svg, tip, keys, more);",
  "  return wrap;",
  "}",
  "function line(tag, cells) { const r = el('tr'); cells.forEach(c => { const e = el(tag); e.append(el('bdi', c)); r.append(e); }); return r; }",
  "",
  "function rowsView(b, choice) {",
  "  const rest = choice && choice.side === 'rest', show = [];",
  "  for (let i = rest ? 0 : b.from; show.length < 4 && i < result.at.length; i++) if (!rest || !result.flagged[i]) show.push(result.at[i]);",
  "  return rowsTable(show, rest ? result.rest.n : b.rows);",
  "}",
  "function rowsTable(show, all) {",
  "  const t = el('table'), col = result.column;",
  "  t.append(line('th', fixed ? [T.row, T.now, T.after] : [T.row, T.now]));",
  "  show.forEach(r => { const tr = line('td', [num(rowName(r)), col.cells[r].cell, ...(fixed ? [fixed.cells[r]] : [])]); if (fixed) tr.lastChild.className = 'new'; t.append(tr); });",
  "  const n = all - show.length;",
  "  if (n > 0) { const tr = el('tr'), td = el('td', T.more(n), 'soft'); td.colSpan = 3; tr.append(td); t.append(tr); }",
  "  return t;",
  "}",
  "",
  "/* ---- an answer to send back: what was found, never what was in the table ---- */",
  "const answers = {};",
  "function replyView() {",
  "  const bad = result.verdict === 'blocks', mine = result.chosen != null, asks = [bad && !mine && ['knew', T.askKnew], bad && ['right', T.askRight], result.at && ['next', T.askNext]].filter(Boolean);",
  "  $('reply').hidden = !!sheet;",
  "  if (sheet) return;",
  "  $('asks').replaceChildren(...asks.map(([key, text]) => {",
  "    const f = el('fieldset'), row = el('div', null, 'row');",
  "    f.append(el('legend', text), row);",
  "    ['yes', 'no', 'unsureYet'].forEach(v => {",
  "      const l = el('label'), i = el('input');",
  "      i.type = 'radio'; i.name = 'ask-' + key; i.id = 'ask-' + key + '-' + v; i.checked = answers[key] === v;",
  "      i.onchange = () => { answers[key] = v; summary(); };",
  "      l.append(i, T[v]); row.append(l);",
  "    });",
  "    return f;",
  "  }));",
  "  const summary = () => {",
  "    const say = k => asks.some(a => a[0] === k) && answers[k] ? T[answers[k]] : '', fits = bad && state.zone && !mine ? result.blocks.map(b => Clock.utcFit(result, b, state.zone).fits) : [];",
  "    $('replySaid').textContent = '';",
  "    $('summary').textContent = T.reply({",
  "      rows: result.at ? result.at.length + result.zoned : 0, files: result.table.pieces ? result.table.pieces.length : 1, how: mine ? 'hand' : result.unsure ? 'weak' : 'firm',",
  "      found: result.blocks.map(b => ({ rows: b.rows, range: mine ? null : Clock.range(b) })), why: bad ? '' : T[result.verdict](result.at ? result.at.length : 0, Clock.LIMITS.minRows, result.marks)[0],",
  "      city: bad && state.zone ? city(state.zone) : '', utc: fits.length ? fits.some(Boolean) : null, knew: say('knew'), right: say('right'), next: say('next')",
  "    });",
  "  };",
  "  summary();",
  "}",
  "$('replyCopy').onclick = async () => {",
  "  try { await navigator.clipboard.writeText($('summary').textContent); $('replySaid').textContent = T.replyDone; }",
  "  catch { getSelection().selectAllChildren($('summary')); }   // copying refused: at least select it",
  "};",
  "",
  "/* ---- taking it away ---- */",
  "function status(t) { $('status').textContent = t; }",
  "$('copy').onclick = () => sheet ? write() : copyOut(outs[0]);",
  "async function copyOut(o) {",
  "  const cols = o.columns, lines = cols[0].cells.map((c, i) => cols.map(x => x.cells[i]).join('\\t'));",
  "  try { await navigator.clipboard.writeText(lines.join('\\n')); status(T.copied(lines.length, cols.length)); }",
  "  catch { status(T.copyFailed); }",
  "}",
  "/** One file to save for each file that was wrong. An .xlsx comes back as the same workbook. */",
  "async function filesToSave() {",
  "  const books = new Map(), out = [];",
  "  const named = (name, ext) => (name || (state.sample ? 'sample' : state.name) || 'table').replace(/ · .*$/, '').replace(/\\.(xlsx?|csv|tsv|txt)$/i, '').replace(/[\\\\/:*?\"<>|]+/g, '-') + '-repaired.' + ext;",
  "  for (const o of outs) {",
  "    const src = o.table.source;",
  "    if (!src) { out.push({ filename: named(o.name, 'csv'), data: new Blob([Clock.csvOf(o)], { type: 'text/csv' }) }); continue; }",
  "    if (!books.has(src.data)) books.set(src.data, { name: o.name || state.name, jobs: [], outs: [] });",
  "    const b = books.get(src.data);",
  "    b.outs.push(o);",
  "    b.jobs.push({ path: src.path, columns: o.columns.map(c => ({ like: c.column.col, both: c.column.date !== undefined, head: c.column.head, cells: c.cells, walls: c.walls })) });",
  "  }",
  "  for (const [data, b] of books) {",
  "    try { out.push({ filename: named(b.name, 'xlsx'), book: true, data: new Blob([await Excel.addColumns(data, b.jobs)], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }) }); }",
  "    catch { b.outs.forEach(o => out.push({ filename: named(o.name.replace(/ · /, ' - '), 'csv'), data: new Blob([Clock.csvOf(o)], { type: 'text/csv' }) })); }",
  "  }",
  "  return out;",
  "}",
  "$('save').onclick = async () => {",
  "  const files = await filesToSave();",
  "  for (const { filename, data } of files) {",
  "    if (saver) { try { await saver.save({ filename, data }); } catch { status(T.notSaved); return; } continue; }",
  "    const a = el('a'); a.href = URL.createObjectURL(data); a.download = filename; a.click();",
  "    setTimeout(() => URL.revokeObjectURL(a.href), 1e4);",
  "  }",
  "  status(T.saved(files.map(f => f.filename).join(', '), files.some(f => f.book)));",
  "};",
  "// Inside claude.ai a page may only save through its host. Elsewhere this does nothing.",
  "if (window.claude && claude.use) { $('save').hidden = true; claude.use('downloads').then(d => { saver = d; $('save').hidden = !d; }).catch(() => {}); }",
  "",
  "/* ---- events ---- */",
  "$('paste').addEventListener('paste', e => { const t = e.clipboardData && e.clipboardData.getData('text/plain'); if (t && t.includes('\\n')) { e.preventDefault(); load(t, ''); } });",
  "let wait; $('paste').addEventListener('input', () => { clearTimeout(wait); wait = setTimeout(() => { const t = $('paste').value; if (t.split('\\n').length > 5) load(t, ''); }, 700); });",
  "$('file').onchange = async e => { await openFiles([...e.target.files]); e.target.value = ''; };",
  "$('also').onchange = e => { state.also = e.target.checked; draw(); $('also').focus(); };",
  "addEventListener('dragover', e => e.preventDefault());",
  "addEventListener('drop', e => { e.preventDefault(); if (!sheet && e.dataTransfer.files.length) openFiles([...e.dataTransfer.files]); });",
  "$('sample').onclick = () => load(WORDS.sample($('sampleData').textContent, lang), '', true);",
  "$('again').onclick = () => { if (sheet) return pull(); Object.assign(state, { text: '', table: null, files: null, sample: false }); $('paste').value = ''; $('start').hidden = $('idle').hidden = false; $('loaded').hidden = $('result').hidden = true; $('paste').focus(); };",
  "$('col').onchange = e => { Object.assign(state, { col: e.target.value, order: '', picks: [], hours: [], edges: [], marks: true, whole: false, chosen: null }); check(); };",
  "$('zone').onchange = e => { state.zone = e.target.value; state.picks = []; if (state.chosen == null && (result.unsure || result.verdict !== 'blocks')) check(); else draw(); };",
  "$('order').onchange = e => { state.order = e.target.value; state.edges = []; check(); };",
  "",
  "$('lang').onclick = () => {",
  "  const next = lang === 'ar' ? 'en' : 'ar';",
  "  try { localStorage.setItem('clockdoctor-lang', next); } catch {}",
  "  if (sheet || location.hash === '#' + next) speak(next); else location.hash = next;",
  "};",
  "addEventListener('hashchange', () => { if (wanted() !== lang) speak(wanted()); });",
  "speak(wanted());",
  "",
  "/* ---- as a sidebar in Google Sheets ---- */",
  "function pull() {",
  "  $('start').hidden = $('idle').hidden = $('save').hidden = true;",
  "  $('loaded').hidden = false; $('again').disabled = true; $('extra').textContent = T.reading;",
  "  const done = () => { $('again').disabled = false; };",
  "  sheet.run.withSuccessHandler(d => {",
  "    done();",
  "    Object.assign(state, { id: d.id, name: d.name, home: d.zone, table: { rows: d.rows, delim: '\\t' }, col: null, order: '', picks: [], hours: [], edges: [], marks: true, whole: false, chosen: null });",
  "    let kept = null; try { kept = localStorage.getItem('clockdoctor-lang'); } catch {}",
  "    speak(kept || d.lang);",
  "  }).withFailureHandler(() => { done(); $('extra').textContent = T.failed; }).readForSidebar();",
  "}",
  "function write() {",
  "  const rows = result.table.rows, read = c => ({ col: c, old: rows.map(r => r[c]) });",
  "  const columns = outs[0].columns.map(({ column: c, cells, walls }) => {",
  "    const two = c.date !== undefined, moved = [];",
  "    cells.forEach((x, r) => { if (r !== c.head && x !== (two ? '' : rows[r][c.col])) moved.push([r, x, walls[r]]); });",
  "    return { col: c.col, date: two ? c.date : null, watch: [read(c.col), ...(two ? [read(c.date)] : [])], moved, head: c.head, heading: c.head < 0 ? '' : cells[c.head] };",
  "  });",
  "  $('copy').disabled = true; status(T.writing);",
  "  sheet.run.withSuccessHandler(d => status(d.ok ? T.written(d.changed, d.column) : T.moved)).withFailureHandler(() => status(T.failed))",
  "    .writeColumns({ id: state.id, changed: fixed.changed, columns });",
  "}",
  "if (sheet) { document.body.classList.add('sheet'); document.documentElement.dataset.theme = 'light'; pull(); }",
  "",
  "const hot = window.claude && claude.hot;",
  "const boot = d => { if (d && d.text) { Object.assign(state, d); check(); } };",
  "if (hot) { if (hot.snapshot) hot.snapshot(() => state.files || state.table || state.text.length > 2e6 ? {} : state); if (hot.ready) hot.ready(boot); else boot(hot.data); }",
  "}",
  "</script>",
  "</body>",
  "</html>",
  ""
].join("\n");
