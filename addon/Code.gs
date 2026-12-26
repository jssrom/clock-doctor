/**
 * ClockDoctor for Google Sheets
 * @OnlyCurrentDoc
 */

// Made by "npm run build" from clock.js, desk.js, words.js, page.js, shell.html and addon/menu.js. Do not edit it here.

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

/**
 * Says in one cell whether part of a table is on another country's clock.
 * Give it the time column, or the whole table so that it can name the branch or file.
 *
 * @param {A1:B5000} range The time column with its heading, or the whole table.
 * @return {string} What was found, in one line.
 * @customfunction
 */
function CHECKCLOCK(range) {
  if (!Array.isArray(range)) return words().few(0, Clock.LIMITS.minRows)[0];
  var zone = SpreadsheetApp.getActive().getSpreadsheetTimeZone();
  var rows = range.map(function (row) {
    return row.map(function (v) { return v instanceof Date ? Utilities.formatDate(v, zone, 'yyyy-MM-dd HH:mm:ss') : String(v === null || v === undefined ? '' : v); });
  });
  while (rows.length && rows[rows.length - 1].join('') === '') rows.pop();
  return inOneLine(Clock.analyse({ rows: rows, delim: '\t' }), words());
}
function inOneLine(result, T) {
  if (result.verdict === 'blocks') {
    var b = result.blocks[0], r = Clock.range(b);
    var what = result.blocks.length > 1 ? T.parts(result.blocks.length) : b.scattered ? T.scattered(b.label, b.rows, r) : T.headline(b.first, b.last, r);
    return result.unsure ? T.weak(what) : what;
  }
  return T[result.verdict](result.at ? result.at.length : 0, Clock.LIMITS.minRows, result.marks)[0];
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
  function hourName(h) { return (h % 12 || 12) + ' ' + (h < 12 ? 'am' : 'pm'); }

  var en = {
    other: 'العربية',
    menuCheck: 'Check the clock', openMenu: 'Open the ClockDoctor menu and choose "Check the clock".',
    reading: 'Reading the sheet…', recheck: 'Check this sheet again', write: 'Add the repaired column', ready: function (k) { return some(k, 'row') + ' ready to repair. Nothing is written until you press the button, and your old column stays as it is.'; }, writing: 'Adding the column…',
    written: function (k, col) { return (/,/.test(col) ? 'Columns ' : 'Column ') + col + ' added, with ' + some(k, 'row') + ' repaired. Your old column is unchanged. To undo, delete the new column.'; },
    moved: 'The sheet has changed since it was read, so nothing was written. Check it again first.',
    failed: 'Google Sheets refused, and nothing is certain to have been written. Look at the sheet, then try again.',
    hero: 'Your busiest hour may be wrong.',
    tagline: 'Put two exports in one sheet and some rows can sit hours early or late, with nothing to show it. ClockDoctor finds those rows and fixes them.',
    demoA: 'Shop till', demoB: 'Web shop', demoWrong: '5 hours ahead', demoRight: 'repaired', night: 'night',
    demoAlt: 'Two days drawn as strips. The till is busy by day. The web shop looks busy at night, because it is five hours ahead, until it is repaired.',
    steps: ['Add', 'Answer', 'Save'], step: function (i, name) { return 'Step ' + i + ' of 3: ' + name; },
    pasteLabel: 'Paste your table',
    placeholder: 'Copy the cells, header row included, and paste them here.',
    open: 'Open a file', openMore: 'Excel, CSV, OpenDocument or JSON. Open two or more to compare them.', trySample: 'Try it on a sample', orPaste: 'Or paste a table',
    stays: 'No sign-up. Your table never leaves this device: turn on airplane mode and it still works.',
    reading2: 'Reading the file…', checking: 'Looking at the hours…', long: 'A large file can take a minute on a phone.',
    pastTitle: function (k, fixed) { return some(k, 'table') + ' checked on this device, ' + n(fixed) + ' repaired.'; }, pastLast: function (d) { return 'Last time: ' + d + '.'; }, forget: 'Forget this',
    timeColumn: 'Time column', again: 'Check another',
    looksTitle: 'What it looks for',
    looks: 'People sleep at night and are busy by day. A run of rows that is busy while all the others sleep was probably written on another clock.',
    needsTitle: 'What it needs',
    needs: 'A few hundred rows from each source, with a date and a time. They can be in one column or two.',
    blindTitle: 'What it cannot see',
    blind: 'Gaps of one or two hours, and machines that run day and night. One person who works late can look like a wrong clock.',
    whereQ: 'Where were the other rows recorded?',
    guessDevice: function (city) { return 'This device is on ' + city + ' time.'; }, guessLast: function (city) { return 'Last time you chose ' + city + '.'; }, guessSheet: function (city) { return 'This spreadsheet is set to ' + city + ' time.'; },
    yesCity: function (city) { return 'Yes, ' + city; }, otherCity: 'Another city', typeCity: 'Type a city or a country', noPlace: 'No place found. Try the nearest big city, or a country.', change: 'Change', cityIs: function (city) { return city + ' time'; },
    orderQ: 'How are the dates written?',
    copy: 'Copy the column', save: 'Fix it', saveNote: 'Saves a copy with one new column. Your own file is not touched.', share: 'Share the file', copyOf: function (name) { return 'Copy for ' + name; },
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
    unread: function (name) { return name + ' could not be read. Open it in Excel or Google Sheets, save it as .xlsx or CSV, and try again.'; },
    tooOld: 'This browser is too old to open Excel files. Save the file as CSV, or update the browser.',
    empty: function (name) { return name + ' is empty. Open a file that has rows in it.'; },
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
    chip: { clear: 'Clear sign', weak: 'Weak sign', exact: 'Exact', none: 'Nothing found', unknown: 'Cannot tell', yours: 'Your choice' },
    brief: 'They are busy while the rest of the table sleeps, so another system probably wrote them on another clock.',
    briefWeak: 'They could be on another clock, but this is less certain. Check one row you know before you use the result.',
    howSure: 'How sure is this?',
    oddsClear: 'In tests on 1,200 clean tables from many people, a clear sign never appeared by mistake. When each part came mostly from one person, about 1 clean table in 24 gave a false alarm.',
    oddsEdges: 'Tested on real public files with an error put in on purpose: when the page pointed at rows, they were the right ones 757 times in 836.',
    oddsCity: 'In tests, clean tables from many people never gave this sign by mistake. When each part came mostly from one person, about 1 clean table in 19 gave an alarm.',
    oddsDays: 'This kind of sign has not been measured on its own.',
    oddsExact: 'Nothing here is a guess: the zone is written in the cells.',
    inTable: 'In your table', wrongRow: 'out of step', yourRows: 'These rows', otherRows: 'All other rows',
    sideNow: function (r) { return r.lo === r.hi ? some(r.lo, 'hour') + ' ' + (r.side === 'apart' ? 'off' : r.side) : r.lo + ' to ' + r.hi + ' hours ' + (r.side === 'apart' ? 'off' : r.side); },
    peakMoves: function (a, b) { return 'Your busiest hour looked like ' + hourName(a) + '. It is really ' + hourName(b) + '.'; },
    peakStays: function (a) { return 'Your busiest hour stays ' + hourName(a) + '.'; },
    dayMoves: function (k) { return some(k, 'row') + (k === 1 ? ' moves' : ' move') + ' to another day, so daily totals change.'; },
    checkOne: 'Check one you remember', checkRow: function (row, now, after) { return 'Row ' + n(row) + ' says ' + now + '. The page thinks it was really ' + after + '.'; },
    knowIt: 'I know the difference', fixEdges: 'Change the first and last row', moreTitle: 'More details',
    repeatTitle: function (d) { return 'You repaired a table like this on ' + d + '.'; }, repeatGo: 'Do the same again', repeatHow: function (city) { return 'Same answer: ' + city + '.'; },
    doneTitle: function (k) { return some(k, 'row') + ' repaired.'; }, picture: 'Picture of before and after', report: 'Report to print or keep', remind: 'Remind me every month', remindDone: 'Open the saved file to add it to your calendar. It repeats every month.',
    nextTitle: 'What next?', undo: 'Undo', undone: 'Taken back. Your own file was never changed. If you saved a copy, delete it.', back: 'Back to the result',
    stopTitle: 'Stop it from happening again', stopText: function (utc) { return (utc ? 'The system that wrote these rows exports in UTC. ' : 'One of your systems writes another clock. ') + 'Look for a time zone setting in its export, or ask the person who runs it.'; }, stopLink: 'How to do it in Excel, Odoo and Shopify', footGuides: 'Guides', footPrivacy: 'Privacy', footTerms: 'Terms',
    calTitle: 'Check the new export in ClockDoctor',
    twice: function (k, first) { return some(k, 'row') + (k === 1 ? ' is an exact copy of another row' : ' are exact copies of other rows') + '. The first is row ' + n(first) + '.'; },
    missing: function (k, days) { return some(k, 'day') + (k === 1 ? ' has' : ' have') + ' no rows, though that weekday usually does: ' + days.join(', ') + (k > days.length ? '…' : '') + '.'; },
    never: function (k, row, cell, city) { return 'Row ' + n(row) + ' says ' + cell + (k > 1 ? ', and ' + some(k - 1, 'more row') + ' like it' : '') + '. In ' + city + ' the clock skipped that hour for summer time, so this clock did not follow ' + city + '.'; },
    asWinter: function (city) { return city + ' winter time all year. This clock never moved for summer time.'; },
    askAi: 'Copy a question for an AI', askAiNote: 'It holds hour totals only: no rows, no names, no file name.', askAiDone: 'Copied. Paste it into Claude, ChatGPT or another assistant.',
    aiText: function (x) { return 'I joined exports from different systems in one spreadsheet. A checker says: ' + x.title + '\nShare of rows in each hour of the day, from 0:00 to 23:00, in percent.\nThe rows it points at: ' + x.odd + '\nAll other rows: ' + x.rest + '\nExplain in plain words what probably happened, how sure we can be, and what I should ask the person who runs the export.'; },
    reportTitle: 'Time check of a spreadsheet', reportFile: 'File', reportDate: 'Date of this check', reportFound: 'Found', reportFix: 'Repair', reportBusy: 'Effect', reportRows: 'First repaired rows', reportHow: 'How it works', 
    reportHowText: 'People sleep at night. ClockDoctor compares the hours at which rows were written, and marks a part that is busy while the rest is quiet. A person then says where the rows were recorded. The old column is kept.',
    picBefore: 'Before', picAfter: 'After', picRows: function (k) { return some(k, 'row') + ' repaired'; },
    sheetZone: function (sheet, city) { return 'This spreadsheet is set to ' + sheet + ' time, but you chose ' + city + '. Formulas such as NOW() follow the spreadsheet. You can change it under File > Settings.'; },
    weakText: function (city) { return 'This is less certain than a normal alarm. It was looked for because it matches the gap between ' + city + ' and UTC. People who keep different hours could look the same, so check one row you know before you use the result.'; },
    weakDays: 'These rows cover only a few days. A busy weekend, or one event, can look the same, so check one row you know before you use the result.',
    weakEdges: 'Nothing in the table marks where these rows begin and end. People who stay up late for a while could look the same, so check one row you know before you use the result.',
    whereMost: 'Where were most of these rows recorded?',
    sharper: function (city) { return 'The check is sharper when it knows the city. This time it used ' + city + '.'; },
    filesTitle: 'Compare the files yourself',
    filesText: 'For gaps too small to prove. Each strip is one file\'s day, higher where there are more rows. If a shop opens at nine and its file starts at eight, that file may be an hour off. Only someone who knows the shop can tell.',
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
    ok: function (k) { return ['No part stands out.', 'All ' + n(k) + ' times seem to follow the same day. A gap of 3 or 4 hours can still slip through, and one or two hours cannot be proved this way.']; },
    few: function (k, min) { return ['Too few rows to tell.', 'It takes at least ' + min + ' rows with a date and a time, and this column has ' + n(k) + '.' + (k ? ' If you know that all of it is in UTC, choose your city and it is converted anyway.' : ' Choose another time column, or open another file.')]; },
    flat: function () { return ['These times have no night in them.', 'The rows are spread around the clock, so there is no rhythm to compare. Machines and round-the-clock services cannot be checked this way, but a table that you know is in UTC can still be converted.']; },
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
    nothing: 'Answer the question first. Nothing changes until you do.', goAsk: 'Answer one question',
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
  function hourAr(h) { return 'الساعة ' + (h % 12 || 12) + ' ' + (h < 12 ? 'صباحًا' : 'مساءً'); }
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
    hero: 'ساعة الذروة عندك قد تكون خاطئة.',
    tagline: 'حين تجمع ملفين في جدول واحد، قد تسبق بعض الصفوف وقتها أو تتأخر عنه ساعات، ولا شيء يدلك على ذلك. ClockDoctor يجد هذه الصفوف ويصححها.',
    demoA: 'مبيعات المحل', demoB: 'مبيعات الموقع', demoWrong: 'متقدمة 5 ساعات', demoRight: 'بعد التصحيح', night: 'ليل',
    demoAlt: 'يومان مرسومان كشريطين. المحل نشيط نهارًا. ومبيعات الموقع تبدو نشيطة ليلًا لأنها متقدمة خمس ساعات، إلى أن تُصحَّح.',
    steps: ['أضف', 'أجب', 'احفظ'], step: function (i, name) { return 'الخطوة ' + i + ' من 3: ' + name; },
    pasteLabel: 'الصق جدولك',
    placeholder: 'انسخ الخلايا مع صف العناوين، ثم الصقها هنا.',
    open: 'افتح ملفًا', openMore: 'Excel أو CSV أو OpenDocument أو JSON. افتح ملفين أو أكثر لتقارن بينها.', trySample: 'جرّبه على مثال', orPaste: 'أو الصق جدولًا',
    stays: 'بلا تسجيل. جدولك لا يغادر جهازك: شغّل وضع الطيران وستعمل الصفحة كما هي.',
    reading2: 'جارٍ قراءة الملف…', checking: 'جارٍ فحص الساعات…', long: 'قد يحتاج الملف الكبير إلى دقيقة على الهاتف.',
    pastTitle: function (k, fixed) { return 'على هذا الجهاز: فُحصت ' + count(k, ['جدول واحد', 'جدولان', 'جداول', 'جدولًا', 'جدول']) + '، وصُحّح منها ' + n(fixed) + '.'; }, pastLast: function (d) { return 'آخر مرة: ' + own(d) + '.'; }, forget: 'امسح هذا السجل',
    timeColumn: 'عمود الوقت', again: 'افحص غيره',
    looksTitle: 'عمّ تبحث؟',
    looks: 'الناس ينامون ليلًا وينشطون نهارًا. إذا نشطت صفوف متتالية حين ينام الباقون، فالأرجح أنها كُتبت بتوقيت آخر.',
    needsTitle: 'ماذا تحتاج؟',
    needs: 'بضع مئات من الصفوف من كل نظام، فيها تاريخ ووقت، في عمود واحد أو عمودين.',
    blindTitle: 'ما الذي لا تراه؟',
    blind: 'فرق ساعة أو ساعتين، وبيانات الآلات التي تعمل ليلًا ونهارًا. وقد يبدو شخص واحد يسهر كأن ساعته خاطئة.',
    whereQ: 'أين سُجّلت بقية الصفوف؟',
    guessDevice: function (city) { return 'هذا الجهاز على توقيت ' + city + '.'; }, guessLast: function (city) { return 'في المرة الماضية اخترت ' + city + '.'; }, guessSheet: function (city) { return 'هذا الجدول مضبوط على توقيت ' + city + '.'; },
    yesCity: function (city) { return 'نعم، ' + city; }, otherCity: 'مدينة أخرى', typeCity: 'اكتب مدينة أو دولة', noPlace: 'لم أجد هذا المكان. جرّب أقرب مدينة كبيرة، أو اسم الدولة.', change: 'غيّر', cityIs: function (city) { return 'توقيت ' + city; },
    orderQ: 'كيف كُتبت التواريخ؟',
    copy: 'انسخ العمود', save: 'صحّحه', saveNote: 'تُحفظ نسخة فيها عمود جديد واحد. ملفك الأصلي لا يتغير.', share: 'شارك الملف', copyOf: function (name) { return 'انسخ لملف ' + own(name); },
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
    unread: function (name) { return 'تعذّرت قراءة ' + own(name) + '. افتحه في Excel أو Google Sheets واحفظه بصيغة ' + own('.xlsx') + ' أو CSV، ثم حاول من جديد.'; },
    tooOld: 'هذا المتصفح قديم ولا يستطيع فتح ملفات Excel. احفظ الملف بصيغة CSV، أو حدّث المتصفح.',
    empty: function (name) { return own(name) + ' فارغ. افتح ملفًا فيه صفوف.'; },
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
    chip: { clear: 'إشارة واضحة', weak: 'إشارة ضعيفة', exact: 'مؤكد', none: 'لا شيء', unknown: 'لا يمكن الحكم', yours: 'اختيارك أنت' },
    brief: 'تنشط هذه الصفوف حين ينام باقي الجدول، فالأرجح أن نظامًا آخر كتبها بتوقيت آخر.',
    briefWeak: 'قد تكون بتوقيت آخر، لكن هذا أقل يقينًا. راجع صفًا تعرف وقته الحقيقي قبل أن تعتمد النتيجة.',
    howSure: 'ما مدى دقة هذا؟',
    oddsClear: 'في اختبار 1,200 جدول سليم من أناس كثيرين، لم تظهر إشارة واضحة خطأً ولا مرة. وحين كان كل جزء من شخص واحد غالبًا، أخطأت الصفحة في جدول من كل 24 تقريبًا.',
    oddsEdges: 'جُرّبت على ملفات عامة حقيقية أُدخل فيها خطأ عمدًا: حين دلّت الصفحة على صفوف، كانت هي الصحيحة 757 مرة من 836.',
    oddsCity: 'في الاختبارات لم تظهر هذه الإشارة خطأً في جداول سليمة من أناس كثيرين. وحين كان كل جزء من شخص واحد غالبًا، ظهر تنبيه في جدول سليم من كل 19 تقريبًا.',
    oddsDays: 'هذا النوع من الإشارات لم يُقَس وحده بعد.',
    oddsExact: 'لا تخمين هنا: التوقيت مكتوب في الخلايا نفسها.',
    inTable: 'في جدولك', wrongRow: 'لا يناسب الباقي', yourRows: 'هذه الصفوف', otherRows: 'بقية الصفوف',
    sideNow: function (r) { return (r.side === 'ahead' ? 'متقدمة ' : r.side === 'behind' ? 'متأخرة ' : 'تختلف ') + (r.lo === r.hi ? hoursAr(r.lo) : 'من ' + r.lo + ' إلى ' + hoursAr(r.hi)); },
    peakMoves: function (a, b) { return 'بدت ساعة الذروة عندك ' + hourAr(a) + '، وهي في الحقيقة ' + hourAr(b) + '.'; },
    peakStays: function (a) { return 'ساعة الذروة عندك تبقى ' + hourAr(a) + '.'; },
    dayMoves: function (k) { return 'صفوف تنتقل إلى يوم آخر: ' + n(k) + '. فمجاميع الأيام ستتغير.'; },
    checkOne: 'راجع صفًا تتذكره', checkRow: function (row, now, after) { return 'الصف ' + n(row) + ' مكتوب فيه ' + own(now) + '، والصفحة ترى أن وقته الحقيقي ' + own(after) + '.'; },
    knowIt: 'أعرف مقدار الفرق', fixEdges: 'غيّر أول صف وآخر صف', moreTitle: 'تفاصيل أكثر',
    repeatTitle: function (d) { return 'صححتَ جدولًا مثل هذا في ' + own(d) + '.'; }, repeatGo: 'كرّر التصحيح نفسه', repeatHow: function (city) { return 'بالجواب نفسه: ' + city + '.'; },
    doneTitle: function (k) { return 'تم التصحيح: ' + rows(k) + '.'; }, picture: 'صورة قبل وبعد', report: 'تقرير للطباعة أو الحفظ', remind: 'ذكّرني كل شهر', remindDone: 'افتح الملف المحفوظ لتضيف الموعد إلى تقويمك. يتكرر كل شهر.',
    nextTitle: 'ماذا بعد؟', undo: 'تراجع', undone: 'تم التراجع. ملفك الأصلي لم يتغير أصلًا. إن كنت قد حفظت نسخة، فاحذفها.', back: 'العودة إلى النتيجة',
    stopTitle: 'حتى لا يتكرر هذا', stopText: function (utc) { return (utc ? 'النظام الذي كتب هذه الصفوف يصدّر بتوقيت UTC. ' : 'أحد أنظمتك يكتب بتوقيت آخر. ') + 'ابحث عن خيار المنطقة الزمنية عند التصدير، أو اسأل من يدير النظام.'; }, stopLink: 'الطريقة في Excel و Odoo و Shopify', footGuides: 'أدلة قصيرة', footPrivacy: 'الخصوصية', footTerms: 'الشروط',
    calTitle: 'افحص الملف الجديد في ClockDoctor',
    twice: function (k, first) { return 'صفوف مكررة بالكامل: ' + n(k) + '. أولها الصف ' + n(first) + '.'; },
    missing: function (k, days) { return 'أيام بلا أي صف، مع أن مثلها من الأسبوع فيه صفوف عادةً: ' + n(k) + '. منها ' + own(days.join(', ')) + '.'; },
    never: function (k, row, cell, city) { return 'الصف ' + n(row) + ' مكتوب فيه ' + own(cell) + (k > 1 ? '، ومثله ' + n(k - 1) + ' غيره' : '') + '. في ' + city + ' قفزت الساعة عن هذا الوقت بسبب التوقيت الصيفي، فهذه الساعة لم تكن تتبع ' + city + '.'; },
    asWinter: function (city) { return 'بتوقيت ' + city + ' الشتوي طوال السنة. هذه الساعة لم تتغير في الصيف.'; },
    askAi: 'انسخ سؤالًا لمساعد ذكي', askAiNote: 'فيه مجموع الصفوف في كل ساعة فقط: لا صفوف ولا أسماء ولا اسم الملف.', askAiDone: 'نُسخ. الصقه في Claude أو ChatGPT أو غيرهما.',
    aiText: function (x) { return 'جمعت ملفات من أنظمة مختلفة في جدول واحد. أداة فحص تقول: ' + x.title + '\nنسبة الصفوف في كل ساعة من اليوم، من 0:00 إلى 23:00، بالمئة.\nالصفوف التي أشارت إليها: ' + x.odd + '\nبقية الصفوف: ' + x.rest + '\nاشرح لي بكلام بسيط ما الذي حدث على الأرجح، وما مدى اليقين، وماذا أسأل من يدير النظام.'; },
    reportTitle: 'فحص الأوقات في جدول', reportFile: 'الملف', reportDate: 'تاريخ الفحص', reportFound: 'النتيجة', reportFix: 'التصحيح', reportBusy: 'الأثر', reportRows: 'أول الصفوف المصحَّحة', reportHow: 'كيف يعمل الفحص', 
    reportHowText: 'الناس ينامون ليلًا. يقارن ClockDoctor الساعات التي كُتبت فيها الصفوف، ويحدد جزءًا ينشط حين يهدأ الباقي. ثم يقول شخص أين سُجّلت الصفوف. العمود القديم يبقى كما هو.',
    picBefore: 'قبل', picAfter: 'بعد', picRows: function (k) { return 'صُحّح ' + rows(k); },
    sheetZone: function (sheet, city) { return 'هذا الجدول مضبوط على توقيت ' + sheet + '، لكنك اخترت ' + city + '. الدوال مثل NOW() تتبع توقيت الجدول. يمكنك تغييره من ملف > الإعدادات.'; },
    weakText: function (city) { return 'هذا أقل يقينًا من التنبيه المعتاد. بحثت الصفحة عنه لأنه يطابق الفرق بين ' + city + ' وتوقيت UTC. وقد يبدو مثله أناس لهم ساعات مختلفة، فراجع صفًا تعرف وقته الحقيقي قبل أن تعتمد النتيجة.'; },
    weakDays: 'هذه الصفوف تغطي أيامًا قليلة فقط. وقد يبدو مثلها عطلة مزدحمة أو مناسبة واحدة، فراجع صفًا تعرف وقته الحقيقي قبل أن تعتمد النتيجة.',
    weakEdges: 'لا شيء في الجدول يدل على أول هذه الصفوف وآخرها. وقد يبدو مثلها أناس يسهرون فترة من الزمن، فراجع صفًا تعرف وقته الحقيقي قبل أن تعتمد النتيجة.',
    whereMost: 'أين سُجّل معظم هذه الصفوف؟',
    sharper: function (city) { return 'الفحص أدق حين يعرف المدينة. هذه المرة استعمل ' + city + '.'; },
    filesTitle: 'قارن الملفات بنفسك',
    filesText: 'للفروق الصغيرة التي لا يمكن إثباتها. كل شريط هو يوم ملف واحد، ويعلو حيث تكثر الصفوف. إذا كان المتجر يفتح في التاسعة وملفه يبدأ في الثامنة، فقد يكون الملف متقدمًا أو متأخرًا ساعة. لا يعرف ذلك إلا من يعرف المتجر.',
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
    few: function (k, min) { return ['الصفوف قليلة ولا تكفي للحكم.', 'يلزم ' + min + ' صف على الأقل فيها تاريخ ووقت. عددها في هذا العمود: ' + n(k) + '.' + (k ? ' إن كنت تعرف أنها كلها بتوقيت UTC، فاختر مدينتك وتُحوَّل مع ذلك.' : ' اختر عمود وقت آخر، أو افتح ملفًا آخر.')]; },
    flat: function () { return ['لا ليل في هذه الأوقات.', 'الصفوف موزعة على مدار اليوم، فلا إيقاع يمكن مقارنته. الآلات والخدمات التي تعمل على مدار الساعة لا تُفحص بهذه الطريقة، لكن الجدول الذي تعرف أنه بتوقيت UTC يمكن تحويله.']; },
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
    nothing: 'أجب عن السؤال أولًا. لن يتغير شيء قبل ذلك.', goAsk: 'أجب عن سؤال واحد',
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
  "<meta name=\"viewport\" content=\"width=device-width, initial-scale=1, viewport-fit=cover\">",
  "<title>ClockDoctor: fix sheet times</title>",
  "",
  "<style>",
  ":root{color-scheme:light dark;--bg:light-dark(#fff,#101a1c);--ink:light-dark(#14252a,#e8efef);--soft:light-dark(#51646a,#a3b5b8);--line:light-dark(#d5dddf,#2c3d41);--deep:light-dark(#14343b,#0a2126);--act:light-dark(#0f5c68,#7fd0dc);--on:light-dark(#fff,#0a2126);--odd:light-dark(#b5401a,#ff8f66);--fix:light-dark(#0b63a5,#6fb6ee);--rest:light-dark(#6b7a80,#93a3a7);--night:light-dark(#e9eff0,#1b2c30)}",
  ":root[data-theme=light]{color-scheme:light}:root[data-theme=dark]{color-scheme:dark}",
  "*{box-sizing:border-box;min-width:0}",
  "[hidden]{display:none!important}",
  "body{margin:0;background:var(--bg);color:var(--ink);font:1rem/1.55 \"IBM Plex Sans\",Inter,system-ui,-apple-system,\"Segoe UI\",Roboto,sans-serif;overflow-x:clip;overflow-wrap:break-word}",
  ".in{max-width:760px;margin:0 auto;padding-inline:20px}",
  "h1,h2,h3,p,ul,ol{margin:0;padding:0}ul,ol{list-style:none}",
  "button,select,input,textarea{font:inherit;color:inherit}",
  "button,.file{min-height:46px;padding:10px 18px;border-radius:8px;border:1px solid var(--line);background:transparent;font-weight:600;cursor:pointer;display:inline-flex;align-items:center;justify-content:center;text-align:center}",
  ".main{background:var(--act);color:var(--on);border-color:var(--act)}",
  "button:disabled{opacity:.45;cursor:not-allowed}",
  "select,input[type=number],input[type=text]{width:100%;min-height:46px;padding:8px 12px;border:1px solid var(--line);border-radius:8px;background:var(--bg)}",
  ":focus-visible,.file:focus-within{outline:3px solid var(--fix);outline-offset:2px}",
  "[tabindex=\"-1\"]:focus{outline:none}",
  ".row{display:flex;flex-wrap:wrap;gap:10px}",
  ".soft{color:var(--soft)}.small{font-size:.875rem}",
  ".link{border:0;padding:0;min-height:44px;color:var(--act);font-weight:500;text-decoration:underline;text-underline-offset:3px;text-align:start}",
  "a{color:var(--act);text-underline-offset:3px}",
  "/* Arabic letters are taller and join up: more room between lines, no tightened letters, its own faces. */",
  "[dir=rtl] body{font-family:\"IBM Plex Sans Arabic\",\"SF Arabic\",system-ui,\"Segoe UI\",\"Noto Sans Arabic\",Tahoma,sans-serif;font-size:1.0625rem;line-height:1.8}",
  "[dir=rtl] h1,[dir=rtl] h2,[dir=rtl] h3{letter-spacing:0!important;line-height:1.45!important}",
  "",
  "header{background:var(--deep);color:#fff;padding-block:18px 28px}",
  ".top{display:flex;align-items:center;justify-content:space-between;gap:12px}",
  ".brand{display:flex;align-items:center;gap:10px;font-weight:700;font-size:1.0625rem;direction:ltr}",
  ".brand svg{width:34px;height:34px;flex:none}",
  "#lang{flex:none;min-height:44px;padding:8px 14px;border-color:#5b7f86;font-weight:500}",
  "#hero h1{margin-top:22px;font-size:clamp(2rem,8.6vw,3.25rem);line-height:1.06;letter-spacing:-.025em;font-weight:750;text-wrap:balance}",
  "[dir=rtl] #hero h1{font-size:clamp(1.8rem,7.4vw,2.9rem)}",
  "#hero p{margin-top:12px;max-width:36em;color:#cfe0e2;font-size:1.0625rem}",
  "#demo{margin-top:24px;--night:#0c262c;--rest:#9dbac0;--odd:#ff8f66;--fix:#79bff5;--soft:#b9ced2;--bg:var(--deep);--strip:#1f474f}",
  "#loaded{margin-top:14px;display:grid;grid-template-columns:1fr auto;gap:10px 16px;align-items:start}#colBox{grid-column:1/-1}",
  "#loaded b{font-size:1.125rem;overflow-wrap:anywhere}",
  "#loaded small{display:block;color:#cfe0e2;font-size:.875rem}",
  "#loaded select{background:#fff;color:#14252a}",
  "#loaded label{display:grid;gap:4px;max-width:340px;color:#cfe0e2;font-size:.875rem}",
  "#again{color:#fff;font-size:.9375rem;min-height:32px}",
  "#steps{display:flex;gap:8px 20px;margin-top:20px;flex-wrap:wrap;font-size:.9375rem;color:#b9ced2}",
  "#steps li{display:flex;align-items:center;gap:8px}",
  "#steps i{font-style:normal;width:26px;height:26px;border-radius:50%;border:1px solid #5b7f86;display:grid;place-items:center;font-size:.8125rem;line-height:1}",
  "#steps li[aria-current]{color:#fff;font-weight:700}#steps li[aria-current] i{background:#fff;color:#14343b;border-color:#fff}",
  "#steps li.past i{background:#5b7f86;color:#fff}",
  "",
  "/* A day as a strip: 24 bars, darker where the others are quiet. Orange is wrong, blue is repaired, everywhere. */",
  ".strip{margin-top:12px}",
  ".strip .name{display:flex;flex-wrap:wrap;justify-content:space-between;gap:0 12px;font-size:.9375rem;font-weight:600}",
  ".strip .state{position:relative;color:var(--odd);white-space:nowrap}.strip.fixed .state{color:var(--fix)}",
  ".track{position:relative;direction:ltr;height:52px;margin-top:5px;border-radius:7px;overflow:hidden;background:var(--strip,light-dark(#f6f8f8,#152326));border:1px solid var(--line)}",
  "#demo .track{border-color:transparent}",
  ".dark{position:absolute;inset-block:0;background:var(--night)}",
  ".bars{position:absolute;inset-block:5px 0;left:-100%;width:300%;display:flex;align-items:flex-end}",
  ".bars i{flex:1;margin-inline:1px;border-radius:2px 2px 0 0;background:var(--rest)}",
  ".strip.odd .bars i{background:var(--odd)}.strip.fixed .bars i{background:var(--fix)}",
  ".scale{direction:ltr;display:grid;grid-template-columns:repeat(4,1fr);font-size:.8125rem;color:var(--soft);margin-top:3px}",
  ".slide .bars{animation:slide 1.1s .35s cubic-bezier(.6,0,.2,1) both}",
  ".slide .bars i{animation:mend 1.1s .35s both}",
  "@keyframes slide{from{transform:translateX(calc(var(--by)*100%/72))}to{transform:none}}",
  "@keyframes mend{from{background:var(--odd)}to{background:var(--fix)}}",
  "#demo .slide .bars{animation-duration:1.6s;animation-delay:1.8s}#demo .slide .bars i{animation-duration:1.6s;animation-delay:1.8s}",
  "#demo .state span{animation:come .4s 3.3s both}#demo .state span:first-child{position:absolute;inset-inline-end:0;color:var(--odd);animation:go .4s 1.9s both}",
  "@keyframes come{from{opacity:0}to{opacity:1}}@keyframes go{from{opacity:1}to{opacity:0}}",
  "@media (prefers-reduced-motion:reduce){*,*::before,*::after{animation:none!important;transition:none!important}#demo .state span:first-child{display:none}}",
  "",
  "main{padding-block:26px 64px}",
  "main h1,main h2{font-size:clamp(1.5rem,5.4vw,2rem);line-height:1.2;letter-spacing:-.01em;text-wrap:balance;overflow-wrap:anywhere}",
  "main h3{font-size:1.1875rem;line-height:1.35}",
  "#start .row>*{flex:1 1 170px}",
  ".file{position:relative}.file{overflow:hidden}.file input{position:absolute;inset:0;width:100%;height:100%;opacity:0;cursor:pointer}   /* Safari draws a button in it that must not stick out */",
  "#start textarea{display:block;width:100%;height:64px;resize:vertical;border:1px solid var(--line);border-radius:8px;padding:12px 14px;background:var(--bg);margin-top:6px}",
  "#start textarea:focus{height:128px}#start textarea::placeholder{color:var(--soft)}",
  "#start>label,#start>.small{display:block;margin-top:14px}#start>label{font-weight:600}",
  "#trouble{margin-bottom:16px;padding:12px 14px;border-radius:8px;background:var(--night);border-inline-start:4px solid var(--odd)}",
  "#past{margin-bottom:18px;display:flex;flex-wrap:wrap;gap:0 18px;align-items:center;justify-content:space-between}",
  "#facts{display:grid;gap:20px;margin-top:36px;padding-top:26px;border-top:1px solid var(--line);grid-template-columns:repeat(auto-fit,minmax(min(100%,210px),1fr))}",
  "#facts h2{font-size:1.125rem;letter-spacing:0;margin-bottom:4px}",
  "#working{padding-block:36px}#working progress{width:100%;height:10px;margin-top:14px;accent-color:var(--act)}",
  "#line{position:fixed;inset:0 0 auto;height:4px;background:var(--act);z-index:3;animation:pass 1.2s infinite ease-in-out}",
  "@keyframes pass{0%{transform:scaleX(0)}100%{transform:scaleX(1);opacity:0}}",
  "",
  ".chip{display:inline-flex;align-items:center;gap:7px;padding:3px 11px 3px 9px;border-radius:99px;border:1.5px solid currentColor;font-size:.875rem;font-weight:700;color:var(--soft);margin-bottom:10px}",
  ".chip::before{content:\"\";width:9px;height:9px;border-radius:50%;background:currentColor}",
  ".chip.clear,.chip.yours{color:var(--odd)}.chip.weak{color:var(--odd)}.chip.weak::before{background:none;border:2px solid currentColor}",
  ".chip.exact{color:var(--fix)}.chip.none{color:var(--act)}",
  "#verdict p{margin-top:8px;max-width:60ch}",
  ".card{margin-top:20px;padding:18px;border-radius:10px;background:var(--night)}",
  ".card>.row{margin-top:12px}",
  "#repeat{margin:0 0 24px}",
  ".block{margin-top:24px}.block+.block{padding-top:24px;border-top:1px solid var(--line)}",
  ".says{margin-top:14px;max-width:62ch}",
  ".look{margin-top:22px;overflow-x:auto}",
  "table{border-collapse:collapse;width:100%;margin-top:8px;font-variant-numeric:tabular-nums;font-size:.9375rem}",
  "th,td{text-align:start;padding:8px 10px 8px 0;border-bottom:1px solid var(--line);vertical-align:top}",
  "[dir=rtl] th,[dir=rtl] td{padding:8px 0 8px 10px}",
  "th{font-size:.8125rem;color:var(--soft);font-weight:600}",
  ".look table{font-size:.875rem}.look td,.look th{white-space:nowrap;overflow:hidden;text-overflow:ellipsis;max-width:6.5em}.look td.when,.look th.when{max-width:none;overflow:visible}",
  ".look td:first-child,.look th:first-child{padding-inline-start:10px}.look td:last-child,.look th:last-child{padding-inline-end:4px}",
  ".look tr.odd td{background:color-mix(in srgb,var(--odd) 11%,transparent)}",
  ".look tr.odd td:first-child{box-shadow:inset 4px 0 var(--odd)}[dir=rtl] .look tr.odd td:first-child{box-shadow:inset -4px 0 var(--odd)}",
  ".look tr.fixed td{background:color-mix(in srgb,var(--fix) 10%,transparent)}",
  ".look tr.fixed td:first-child{box-shadow:inset 4px 0 var(--fix)}[dir=rtl] .look tr.fixed td:first-child{box-shadow:inset -4px 0 var(--fix)}",
  ".look .odd .t{color:var(--odd);font-weight:600}.look .fixed .t{color:var(--soft);font-weight:400;text-decoration:line-through}",
  ".look .new{display:block;color:var(--fix);font-weight:700}",
  ".sr{position:absolute;width:1px;height:1px;overflow:hidden;clip-path:inset(50%)}",
  "#ask h3{margin-bottom:4px}#guesses:not(:empty){margin-top:10px}",
  "#cityWrap{position:relative;margin-top:12px}",
  "#cityList{position:absolute;z-index:2;inset-inline:0;top:100%;margin-top:4px;background:var(--bg);border:1px solid var(--line);border-radius:8px;box-shadow:0 8px 24px #0003;overflow:hidden}",
  "#cityList li{padding:11px 14px;cursor:pointer;display:flex;justify-content:space-between;gap:12px}",
  "#cityList li[aria-selected=true]{background:var(--night)}#cityList li span:last-child{color:var(--soft)}",
  "#cityIs{display:flex;align-items:center;justify-content:space-between;gap:12px;margin-top:6px}#cityIs b{font-size:1.125rem}",
  "#orderBox{display:grid;gap:6px;font-weight:600;margin-top:18px;max-width:420px}",
  "fieldset{border:0;padding:0;margin:16px 0 0;display:grid;gap:4px}",
  "legend{font-weight:600;padding:0;margin-bottom:4px}",
  "fieldset label,.pick{display:flex;gap:12px;align-items:center;min-height:44px}",
  "fieldset input,.pick input{width:20px;height:20px;flex:none;accent-color:var(--act)}",
  "details{margin-top:14px}summary{cursor:pointer;min-height:44px;display:flex;align-items:center;gap:8px;font-weight:600;list-style:none}",
  "summary::-webkit-details-marker{display:none}",
  "summary::before{content:\"\";width:8px;height:8px;border:solid var(--soft);border-width:0 2px 2px 0;transform:rotate(-45deg);flex:none;margin-inline:3px}[dir=rtl] summary::before{transform:rotate(135deg)}details[open]>summary::before{transform:rotate(45deg)}",
  "details .own{display:grid;gap:6px;max-width:420px}",
  ".edges{display:grid;grid-template-columns:1fr 1fr;gap:12px;max-width:420px}.edges p{grid-column:1/-1}.edges label{font-size:.875rem;display:grid;gap:4px}",
  "#effect ul{display:grid;gap:8px;margin-top:20px}#effect li{padding-inline-start:16px;border-inline-start:3px solid var(--fix)}",
  "#effect p{margin-top:16px;max-width:62ch}",
  "#alsoBox{margin-top:16px}",
  "#more{margin-top:26px;border-top:1px solid var(--line);padding-top:8px}",
  "#more h3{margin-top:24px}#more>div>h3:first-child{margin-top:8px}#more p{max-width:64ch}",
  "#notes{display:grid;gap:8px;margin-top:20px;color:var(--soft);font-size:.9375rem}",
  ".chart{position:relative;margin-top:20px}",
  ".chart svg{display:block;width:100%;height:220px;touch-action:pan-y;direction:ltr}",
  ".chart text{fill:var(--soft);font-size:13px}",
  ".keys{display:flex;flex-wrap:wrap;gap:4px 18px;font-size:.875rem;margin-top:6px}",
  ".keys i{display:inline-block;width:18px;height:3px;border-radius:2px;vertical-align:middle;margin-inline-end:7px}",
  ".tip{position:absolute;top:0;pointer-events:none;background:var(--bg);border:1px solid var(--line);border-radius:8px;padding:8px 10px;font-size:.8125rem;line-height:1.5;box-shadow:0 4px 14px #0002;white-space:nowrap}",
  "details table{font-size:.8125rem;margin-top:4px}",
  ".f{padding-block:16px;border-bottom:1px solid var(--line)}.f b{display:block;overflow-wrap:anywhere}",
  ".f .track{height:40px;margin-top:8px}",
  ".f .row{margin-top:8px;align-items:center;justify-content:space-between}.f button{font-weight:500;min-height:44px;padding:8px 14px}",
  "#take{position:sticky;bottom:0;z-index:1;margin:26px -20px 0;padding:12px 20px calc(12px + env(safe-area-inset-bottom));background:var(--bg);border-top:1px solid var(--line)}",
  "#take .row>button{flex:1 1 130px}#take #save{flex-grow:2}",
  ".typing #take{display:none}.typing main{padding-bottom:60vh}#ask{scroll-margin-top:12px}#goAsk{width:100%}#status:not(:empty){margin-bottom:10px}#status{font-size:.9375rem;overflow-wrap:anywhere}",
  "#copies:not(:empty){margin-top:10px}",
  "#done h1{overflow-wrap:anywhere}#done>p{margin-top:8px;overflow-wrap:anywhere}",
  "#pic{display:block;width:100%;height:auto;margin-top:18px;border-radius:10px;border:1px solid var(--line)}",
  "#done>h3{margin-top:28px}#done .row{margin-top:12px}#done .row>button{flex:1 1 160px}#done .link{flex:none!important}",
  "#reply{margin-top:36px}#reply .row{gap:4px 24px}#reply p{margin-top:6px;max-width:62ch}",
  "#summary{margin:18px 0 12px;padding:14px;border-radius:8px;background:var(--bg);font:inherit;font-size:.9375rem;white-space:pre-wrap;overflow-wrap:anywhere}",
  "footer{padding-block:0 40px;font-size:.875rem;color:var(--soft)}",
  "body.sheet header{padding-block:12px 14px}body.sheet .in{padding-inline:14px}body.sheet main{padding-block:18px 0}body.sheet main h1,body.sheet main h2{font-size:1.3rem}body.sheet table{font-size:.8125rem}body.sheet #take{margin-inline:-14px;padding-inline:14px}body.sheet #steps,body.sheet .brand svg{display:none}",
  "#report{display:none}",
  "@media print{body>*{display:none!important}body{background:#fff;color:#000}body>#report{display:block!important;font-size:11pt;padding:0 6mm}#report h1{font-size:20pt}#report h2{font-size:12pt;margin-top:14pt}#report img{width:100%;max-width:130mm;margin-top:8pt}}",
  "</style>",
  "</head>",
  "<body>",
  "<header><div class=\"in\">",
  "  <div class=\"top\"><span class=\"brand\"><svg xmlns=\"http://www.w3.org/2000/svg\" viewBox=\"0 0 64 64\" aria-hidden=\"true\"><g><circle cx=\"32\" cy=\"32\" r=\"27\" fill=\"#fff\"/><circle cx=\"32\" cy=\"32\" r=\"27\" fill=\"none\" stroke=\"#7fd0dc\" stroke-width=\"5\"/><path d=\"M32 16v17l-11 7\" fill=\"none\" stroke=\"#14343b\" stroke-width=\"5\" stroke-linecap=\"round\" stroke-linejoin=\"round\"/><g transform=\"rotate(-38 45 46)\"><rect x=\"25\" y=\"37.5\" width=\"40\" height=\"17\" rx=\"8.5\" fill=\"#ff8f66\" stroke=\"#14343b\" stroke-width=\"2.5\"/><rect x=\"37\" y=\"38.8\" width=\"16\" height=\"14.4\" fill=\"#ffd3bf\"/><g fill=\"#14343b\"><circle cx=\"41.5\" cy=\"43.5\" r=\"1.5\"/><circle cx=\"48.5\" cy=\"43.5\" r=\"1.5\"/><circle cx=\"41.5\" cy=\"49\" r=\"1.5\"/><circle cx=\"48.5\" cy=\"49\" r=\"1.5\"/></g></g></g></svg>ClockDoctor</span><button id=\"lang\" type=\"button\" lang=\"ar\">العربية</button></div>",
  "  <div id=\"hero\">",
  "    <h1 data-t=\"hero\">Your busiest hour may be wrong.</h1>",
  "    <p data-t=\"tagline\"></p>",
  "    <div id=\"demo\" role=\"img\"></div>",
  "  </div>",
  "  <div id=\"loaded\" hidden>",
  "    <div><b id=\"what\"></b><small id=\"extra\"></small></div><button id=\"again\" class=\"link\" type=\"button\" data-t=\"again\">Check another</button>",
  "    <label id=\"colBox\" for=\"col\"><span data-t=\"timeColumn\">Time column</span><select id=\"col\"></select></label>",
  "      </div>",
  "  <ol id=\"steps\"></ol>",
  "</div></header>",
  "",
  "<main class=\"in\">",
  "  <p id=\"trouble\" role=\"alert\" hidden></p>",
  "  <section id=\"idle\">",
  "    <div id=\"past\" hidden><span id=\"pastText\"></span><button id=\"forget\" class=\"link\" type=\"button\" data-t=\"forget\">Forget this</button></div>",
  "    <div id=\"start\">",
  "      <div class=\"row\">",
  "        <button id=\"sample\" type=\"button\" data-t=\"trySample\">Try it on a sample</button>",
  "        <label class=\"file main\" for=\"file\"><span data-t=\"open\">Open a file</span><input id=\"file\" type=\"file\" multiple accept=\".xlsx,.xls,.ods,.csv,.tsv,.txt,.json,.jsonl,.ndjson,text/csv,text/plain,application/json,application/vnd.ms-excel,application/vnd.oasis.opendocument.spreadsheet,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet\"></label>",
  "      </div>",
  "      <p class=\"soft small\" data-t=\"openMore\"></p>",
  "      <label for=\"paste\" data-t=\"orPaste\">Or paste a table</label>",
  "      <textarea id=\"paste\" spellcheck=\"false\" autocomplete=\"off\"></textarea>",
  "      <p class=\"small\" data-t=\"stays\"></p>",
  "    </div>",
  "    <div id=\"facts\">",
  "      <div><h2 data-t=\"looksTitle\"></h2><p data-t=\"looks\"></p></div>",
  "      <div><h2 data-t=\"needsTitle\"></h2><p data-t=\"needs\"></p></div>",
  "      <div><h2 data-t=\"blindTitle\"></h2><p data-t=\"blind\"></p></div>",
  "    </div>",
  "  </section>",
  "",
  "  <section id=\"working\" hidden><p id=\"stage\" role=\"status\"></p><progress id=\"bar\" max=\"3\" value=\"1\"></progress><p class=\"soft small\" data-t=\"long\"></p></section>",
  "  <div id=\"line\" hidden></div>",
  "",
  "  <section id=\"result\" hidden>",
  "    <div id=\"repeat\" class=\"card\" hidden><p id=\"repeatText\"></p><div class=\"row\"><button id=\"repeatGo\" class=\"main\" type=\"button\" data-t=\"repeatGo\"></button></div></div>",
  "    <div id=\"verdict\"><span id=\"chip\" class=\"chip\"></span><h1 tabindex=\"-1\"></h1><p></p></div>",
  "    <button id=\"toFiles\" class=\"link\" type=\"button\" data-t=\"filesTitle\" hidden></button>",
  "    <div id=\"strips\"></div>",
  "    <div id=\"ask\" class=\"card\">",
  "      <h3 id=\"where\"></h3>",
  "      <div id=\"open\"><p id=\"guess\"></p><div id=\"guesses\" class=\"row\"></div>",
  "        <div id=\"cityWrap\"><input id=\"city\" type=\"text\" role=\"combobox\" aria-expanded=\"false\" aria-controls=\"cityList\" aria-autocomplete=\"list\" autocomplete=\"off\" autocapitalize=\"words\" spellcheck=\"false\" enterkeyhint=\"done\"><ul id=\"cityList\" role=\"listbox\" hidden></ul></div>",
  "      </div>",
  "      <div id=\"cityIs\" hidden><b></b><button id=\"cityChange\" class=\"link\" type=\"button\" data-t=\"change\"></button></div>",
  "      <div id=\"exact\"></div>",
  "    </div>",
  "    <label for=\"order\" id=\"orderBox\"><span data-t=\"orderQ\"></span><select id=\"order\"></select></label>",
  "    <div id=\"blocks\"></div>",
  "    <div id=\"effect\"></div>",
  "    <div id=\"look\" class=\"look\"></div>",
  "    <label id=\"alsoBox\" class=\"pick\"><input id=\"also\" type=\"checkbox\"><span></span></label>",
  "    <details id=\"more\"><summary data-t=\"moreTitle\"></summary><div id=\"moreIn\"></div></details>",
  "    <div id=\"take\">",
  "      <p id=\"status\" role=\"status\"></p>",
  "      <button id=\"goAsk\" class=\"main\" type=\"button\" data-t=\"goAsk\"></button>",
  "      <div class=\"row\"><button id=\"save\" class=\"main\" type=\"button\" data-t=\"save\"></button><button id=\"copy\" type=\"button\" data-t=\"copy\"></button></div>",
  "      <div id=\"copies\" class=\"row\"></div>",
  "    </div>",
  "  </section>",
  "",
  "  <section id=\"done\" hidden>",
  "    <span class=\"chip exact\" id=\"doneChip\"></span>",
  "    <h1 id=\"doneTitle\" tabindex=\"-1\"></h1><p id=\"doneText\" role=\"status\"></p>",
  "    <img id=\"pic\" alt=\"\">",
  "    <div id=\"keep\" class=\"row\"></div>",
  "    <div id=\"stop\" class=\"card\"><h3 data-t=\"stopTitle\"></h3><p id=\"stopText\"></p></div>",
  "    <h3 data-t=\"nextTitle\"></h3>",
  "    <div id=\"next\" class=\"row\"></div>",
  "  </section>",
  "",
  "  <section id=\"reply\" class=\"card\" hidden>",
  "    <h3 data-t=\"replyTitle\"></h3><p data-t=\"replyText\"></p>",
  "    <div id=\"asks\"></div><pre id=\"summary\"></pre>",
  "    <button id=\"replyCopy\" type=\"button\" data-t=\"replyCopy\"></button><p id=\"replySaid\" class=\"soft\" role=\"status\"></p>",
  "  </section>",
  "</main>",
  "",
  "<section id=\"report\"></section>",
  "",
  "<script id=\"clockCode\">",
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
  "   *   from    'winter' instead, when the clock never moved for summer time",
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
  "    if (exact.whole) at.forEach(function (r) { moved[r] = { from: exact.from || 'utc', zone: exact.whole }; });",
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
  "      if (c.from === 'winter' && mark === null) w -= winterOf(c.zone, w) * 60000;",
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
  "  /** Minutes ahead of UTC in a zone's winter, in the year of `wall`. */",
  "  function winterOf(zone, wall) {",
  "    var y = new Date(wall).getUTCFullYear();",
  "    return Math.min(offsetAt(zone, Date.UTC(y, 0, 1)), offsetAt(zone, Date.UTC(y, 6, 1)));",
  "  }",
  "  /** Does this place move its clocks in the time that these rows cover? */",
  "  function movesClocks(result, zone) {",
  "    var wall = result.column.wall;",
  "    return result.at.some(function (r) { return offsetAt(zone, wall[r]) !== winterOf(zone, wall[r]); });",
  "  }",
  "  /**",
  "   * Rows with a time that never was: in spring the clock jumps from 02:00 to 03:00, so on that",
  "   * day no clock in the city shows 02:30. One such row proves that this clock was not the city's.",
  "   */",
  "  function neverWas(result, zone) {",
  "    var wall = result.column.wall;",
  "    return result.at.filter(function (r) {",
  "      var w = wall[r], before = offsetAt(zone, w - DAY), after = offsetAt(zone, w + DAY);",
  "      return after > before && [before, after].every(function (o) { return offsetAt(zone, w - o * 60000) !== o; });",
  "    });",
  "  }",
  "",
  "  /**",
  "   * Things to look at beside the clock: rows that are there twice, and days with no row at all",
  "   * although the same weekday has rows in every other week.",
  "   */",
  "  function nearby(result) {",
  "    var table = result.table, col = result.column, seen = {}, twice = [], days = {}, missing = [], lo = Infinity, hi = -Infinity;",
  "    if (!result.at) return { twice: twice, missing: missing };",
  "    result.at.concat(result.marks ? result.marks.list : []).forEach(function (r) {",
  "      var key = table.rows[r].join('\\u0001'), d = Math.floor(col.wall[r] / DAY);",
  "      // Two sales in the same minute are common. A table of times alone cannot tell them from a copy.",
  "      if (table.rows[r].length > 2) { if (seen[key]) twice.push(r); else seen[key] = 1; }",
  "      days[d] = (days[d] || 0) + 1;",
  "      lo = Math.min(lo, d); hi = Math.max(hi, d);",
  "    });",
  "    if (hi - lo >= 20 && hi - lo < 1500) for (var w = 0; w < 7; w++) {",
  "      var all = 0, empty = [];",
  "      for (var d = lo + w; d <= hi; d += 7) { all++; if (!days[d]) empty.push(d * DAY); }",
  "      if (empty.length && empty.length <= all / 4) missing = missing.concat(empty);",
  "    }",
  "    return { twice: twice, missing: missing.sort(function (a, b) { return a - b; }) };",
  "  }",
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
  "    joinFiles: joinFiles, repairAll: repairAll, otherTimes: otherTimes, csvOf: csvOf, dayOfWork: dayOfWork, movesClocks: movesClocks, neverWas: neverWas, nearby: nearby, textAt: textAt, setEdges: setEdges, choose: choose, offsetAt: offsetAt, hourOf: hourOf,",
  "    compare: compare, LIMITS: LIMITS };",
  "})();",
  "",
  "if (typeof module !== 'undefined' && module.exports) module.exports = Clock;",
  "</script>",
  "<script id=\"excelCode\">",
  "",
  "</script>",
  "<script id=\"deskCode\">",
  "/*",
  " * The work behind the page: opens files, runs the check, repairs, and hands back only what a",
  " * screen needs to show. The page runs it on a background thread so that a phone never freezes.",
  " * The command line and the Claude connector use it directly.",
  " *",
  " *   const desk = Desk(Clock, Excel);",
  " *   await desk.open([{ name: 'sales.csv', data: arrayBuffer }]);",
  " *   desk.look({ zone: 'America/New_York' });   // what was found, as plain data",
  " *   await desk.save({ tag: 'repaired' });      // [{ filename, data, book }]",
  " *",
  " * open() fails with { problem, name }: 'old', 'locked', 'tooOld', 'unread' or 'empty'.",
  " */",
  "var Desk = function (Clock, Excel) {",
  "  'use strict';",
  "  var source = null;      // { table } or { files }, and { name }",
  "  var base = null;        // the last check, kept while the question stays the same",
  "  var last = null;        // what the last look() decided: { outs, fixed, choices, exact }",
  "",
  "  /* ---------- opening ---------- */",
  "",
  "  async function open(list) {",
  "    var all = [];",
  "    for (var i = 0; i < list.length; i++) {",
  "      var f = list[i], b = new Uint8Array(f.data), text = new TextDecoder(b[0] === 0xFF && b[1] === 0xFE ? 'utf-16le' : 'utf-8');",
  "      var book = b[0] === 0x50 && b[1] === 0x4B || b[0] === 0xD0 && b[1] === 0xCF;",
  "      try {",
  "        var words = book ? '' : text.decode(b);",
  "        if (!book && !(/\\.xls$/i.test(f.name) && /<table[\\s>]/i.test(words))) {",
  "          if (!words.trim()) return { problem: 'empty', name: f.name };",
  "          all.push(Object.assign({ name: f.name }, fromJson(words) || Clock.readTable(words)));",
  "          continue;",
  "        }",
  "        var sheets = (await Excel.read(f.data)).filter(function (s) { return s.rows.length; });",
  "        var timed = sheets.filter(function (s) { return Clock.timeColumns(s).length; });",
  "        (timed.length ? timed : sheets.slice(0, 1)).forEach(function (s) {",
  "          all.push({ name: timed.length > 1 ? f.name + ' · ' + s.name : f.name, rows: s.rows, delim: ',', source: s.path ? { data: f.data, path: s.path } : null });",
  "        });",
  "        if (!sheets.length) return { problem: 'empty', name: f.name };",
  "      } catch (e) {",
  "        return { problem: { old: 'old', locked: 'locked', unsupported: 'tooOld' }[e.message] || 'unread', name: f.name };",
  "      }",
  "    }",
  "    var names = {};",
  "    all.forEach(function (f) { names[f.name] = 1; });",
  "    if (Object.keys(names).length < all.length) all.forEach(function (f, i) { f.name = (i + 1) + '. ' + f.name; });",
  "    var withTimes = all.filter(function (f) { return Clock.timeColumns(f).length; });",
  "    if (withTimes.length > 1) return take({ files: all, name: all.map(function (f) { return f.name; }).join(' + ') });",
  "    return take({ table: withTimes[0] || all[0], name: (withTimes[0] || all[0]).name });",
  "  }",
  "  function text(words, name) { return take({ table: fromJson(words) || Clock.readTable(words), name: name || '' }); }",
  "  function rows(list, name) { return take({ table: { rows: list, delim: '\\t' }, name: name || '' }); }",
  "  function take(what) { source = what; base = last = null; return { ok: true, name: what.name }; }",
  "",
  "  /** Records in JSON, one list or one record to a line, become a table. Anything else gives null. */",
  "  function fromJson(words) {",
  "    var start = words.replace(/^\\uFEFF/, '').trimStart(), data;",
  "    if (start[0] !== '[' && start[0] !== '{') return null;",
  "    try { data = JSON.parse(start); } catch (e) {",
  "      try { data = start.trim().split(/\\r?\\n/).map(function (l) { return JSON.parse(l); }); } catch (e2) { return null; }",
  "    }",
  "    if (!Array.isArray(data)) data = Object.keys(data).map(function (k) { return data[k]; }).filter(Array.isArray).sort(function (a, b) { return b.length - a.length; })[0];",
  "    if (!data || !data.length) return null;",
  "    var show = function (v) { return v === null || v === undefined ? '' : typeof v === 'object' ? JSON.stringify(v) : String(v); };",
  "    if (data.every(Array.isArray)) return { rows: data.map(function (r) { return r.map(show); }), delim: ',' };",
  "    var names = [], known = {}, flat = data.map(function (x) {",
  "      var out = {};",
  "      (function walk(o, before, deep) {",
  "        Object.keys(o || {}).forEach(function (k) {",
  "          var v = o[k], name = before + k;",
  "          if (v && typeof v === 'object' && !Array.isArray(v) && deep < 3) return walk(v, name + '.', deep + 1);",
  "          if (!known['_' + name]) { known['_' + name] = 1; names.push(name); }",
  "          out[name] = show(v);",
  "        });",
  "      })(x, '', 0);",
  "      return out;",
  "    });",
  "    return names.length ? { rows: [names].concat(flat.map(function (o) { return names.map(function (k) { return o[k] === undefined ? '' : o[k]; }); })), delim: ',' } : null;",
  "  }",
  "",
  "  /* ---------- looking ---------- */",
  "",
  "  function check(ask) {",
  "    var key = [ask.col, ask.order, ask.chosen].join('|'), city = ask.chosen == null ? ask.zone || ask.hint || '' : '';",
  "    // A clear sign does not depend on the city, so a new city needs no new check.",
  "    if (base && base.key === key && (base.city === city || base.result.verdict === 'blocks' && !base.result.unsure)) return base.result;",
  "    var table = source.files ? Clock.joinFiles(source.files, { order: ask.order || undefined }) : source.table;",
  "    var result = Clock.analyse(table, { col: ask.col == null ? undefined : ask.col, order: !source.files && ask.order || undefined, city: city || undefined });",
  "    if (table.pieces && result.column) {",
  "      Object.assign(result.column, { orderUnsure: table.orderUnsure, late: table.late });",
  "      if (result.files) result.files.list.forEach(function (f) { f.label = placeOf(result, f.rowList); });",
  "    }",
  "    // Found again by what it is, since its place in the list can change between checks.",
  "    var which = ask.chosen == null || !result.files ? -1 : result.files.list.findIndex(function (f) { return keyOf(f) === ask.chosen; });",
  "    if (which >= 0) result = Clock.choose(result, which);",
  "    result.blocks.forEach(function (b) { b.margin = b.seen ? 0 : Math.max(5, b.early[1] - b.early[0], b.late[1] - b.late[0]); });",
  "    base = { key: key, city: city, result: result };",
  "    return result;",
  "  }",
  "  function keyOf(f) { return [f.first, f.last, f.rows].join('_'); }",
  "",
  "  /** Rows of a joined table, named by the files they came from: { names } or { name, first, last }. */",
  "  function placeOf(result, list) {",
  "    var t = result.table, first = t.index[list[0]], end = t.index[list[list.length - 1]], seen = {}, all = {};",
  "    list.forEach(function (r) { seen[t.index[r][0]] = (seen[t.index[r][0]] || 0) + 1; });",
  "    result.at.forEach(function (r) { all[t.index[r][0]] = (all[t.index[r][0]] || 0) + 1; });",
  "    var inside = Object.keys(seen), names = inside.map(function (p) { return t.pieces[p].name; });",
  "    if (inside.length > 1 || seen[inside[0]] >= all[inside[0]]) return { names: names };",
  "    return { name: names[0], first: first[1] + 1, last: end[1] + 1 };",
  "  }",
  "",
  "  /**",
  "   * ask: { zone, hint, col, order, picks, hours, edges, marks, whole ('', 'utc', 'winter'), chosen, also, tag, tagCity, untitled }",
  "   * Everything is optional. Gives plain data: no rows of the table except the few to show.",
  "   */",
  "  function look(ask) {",
  "    ask = Object.assign({ picks: [], hours: [], edges: [], marks: true, whole: '' }, ask);",
  "    var result = check(ask), table = result.table, col = result.column, at = result.at, zone = ask.zone || '';",
  "    var view = { verdict: result.verdict, name: source.name, files: table.pieces ? table.pieces.length : 0, rows: table.rows.length, columns: (table.pieces ? [] : result.columns).map(function (c) { return { id: c.id, name: c.name, col: c.col }; }),",
  "      skipped: table.skipped || [], blocks: [], fileList: [], others: [], outs: [], changed: 0, small: Clock.LIMITS.minRows };",
  "    if (!at) { last = null; return view; }",
  "    var bad = result.verdict === 'blocks', mine = result.chosen != null;",
  "    var moves = !!zone && at.some(function (r) { return Clock.offsetAt(zone, col.wall[r]); });",
  "    var summer = !!zone && !bad && Clock.movesClocks(result, zone);",
  "    var whole = !bad && zone && (ask.whole === 'utc' && moves || ask.whole === 'winter' && summer) ? ask.whole : '';",
  "    var exact = { marks: zone && result.marks && ask.marks ? zone : '', whole: whole ? zone : '', from: whole };",
  "    // Borders that were moved and then taken back need the first guess again.",
  "    if (result.blocks.some(function (b, i) { return b.moved && !ask.edges[i]; })) { base = null; result = check(ask); at = result.at; col = result.column; table = result.table; }",
  "    result.blocks.forEach(function (b, i) { if (ask.edges[i] && (ask.edges[i][0] !== b.first || ask.edges[i][1] !== b.last)) b.moved = Clock.setEdges(result, b, ask.edges[i][0], ask.edges[i][1]) || b.moved; });",
  "",
  "    var choices = result.blocks.map(function (b, i) {",
  "      if (+ask.hours[i]) return { hours: +ask.hours[i] };",
  "      if (!zone) return null;",
  "      if (mine) return ask.picks[i] === 'block' ? { from: 'utc', zone: zone, side: 'block' } : null;",
  "      var fit = Clock.utcFit(result, b, zone).fits, side = fit === 'block' ? 'block' : fit && ask.picks[i];",
  "      return side ? { from: 'utc', zone: zone, side: side } : null;",
  "    });",
  "    var wanted = choices.some(Boolean) || !bad && !!(exact.marks || exact.whole), ready = wanted && (!col.orderUnsure || !!ask.order);",
  "    // A column that had zone marks loses them, so its new heading says whose clock it is on.",
  "    var tag = (exact.marks || exact.whole) && ask.tagCity || ask.tag;",
  "    var options = Object.assign({ tag: tag, untitled: ask.untitled, also: ask.also }, exact);",
  "    var fixed = ready ? Clock.repair(result, choices, tag, ask.untitled, exact) : null;",
  "    last = { result: result, choices: choices, options: options, ready: ready, outs: null };",
  "",
  "    var rowName = function (r) { return table.index ? table.index[r][1] + 1 : r + 1; };",
  "    var show = function (r) { return { row: rowName(r), now: Clock.textAt(table, col, r), after: fixed ? fixed.cells[r] : '' }; };",
  "    Object.assign(view, {",
  "      col: col.id, colName: col.name, colIndex: col.col, twoColumns: col.date !== undefined, orderUnsure: !!col.orderUnsure, orderMixed: !!col.orderMixed, late: col.late || 0,",
  "      timed: at.length + result.zoned, plain: at.length, zoned: result.zoned, blank: result.blank, unread: result.unread, alone: !!result.alone,",
  "      unsure: !!result.unsure, why: result.why || '', chosen: mine, marks: result.marks ? { rows: result.marks.rows, plain: result.marks.plain, names: result.marks.names, mixed: result.marks.mixed } : null,",
  "      wanted: wanted, ready: ready, changed: fixed ? fixed.changed : 0, moves: moves, summer: summer, whole: whole, exactMarks: !!exact.marks,",
  "      rest: result.rest ? { n: result.rest.n, counts: result.rest.counts, quiet: quietFrom(result.rest.profile) } : null,",
  "      others: wanted || bad ? Clock.otherTimes(result) : []",
  "    });",
  "    view.blocks = result.blocks.map(function (b, i) {",
  "      var fit = zone && !+ask.hours[i] ? Clock.utcFit(result, b, zone) : null, c = choices[i], list = [], j;",
  "      for (j = c && c.side === 'rest' ? 0 : b.from; list.length < 4 && j < at.length; j++) if (!(c && c.side === 'rest') || !result.flagged[j]) list.push(at[j]);",
  "      return { first: b.first, last: b.last, rows: b.rows, label: table.pieces && !mine ? placeOf(result, at.slice(b.from, b.to)) : b.label, scattered: !!b.scattered, seen: b.seen !== false, margin: b.margin || 0,",
  "        why: b.why || '', firm: !!b.firm, range: mine ? null : Clock.range(b), counts: b.counts, fit: fit && { fits: fit.fits, min: fit.min, max: fit.max }, choice: c && { hours: c.hours || 0, side: c.side || 'block' },",
  "        moved: c ? movedCounts(result, b, c) : null, sample: list.map(show), total: c && c.side === 'rest' ? result.rest.n : b.rows };",
  "    });",
  "    if (result.files) {",
  "      view.fileList = result.files.list.map(function (f, i) { return { key: keyOf(f), label: f.label, rows: f.rows, first: f.first, last: f.last, counts: f.counts, start: f.start, end: f.end, chosen: result.chosen === i }; });",
  "      view.filesApart = !!(result.files.scattered || table.pieces);",
  "    }",
  "    if (zone && !bad) {",
  "      var walls = at.map(function (r) { return col.wall[r]; });",
  "      if (walls.length) view.day = { city: Clock.dayOfWork(walls), utc: Clock.dayOfWork(walls.map(function (w) { return w + Clock.offsetAt(zone, w) * 6e4; })) };",
  "      if (summer) { var never = Clock.neverWas(result, zone); view.never = never.length ? { n: never.length, row: rowName(never[0]), cell: Clock.textAt(table, col, never[0]) } : null; }",
  "    }",
  "    if (fixed) {",
  "      var before = hoursOf(col.wall, result), after = hoursOf(fixed.walls, result);",
  "      var partBefore = new Array(24).fill(0), partAfter = new Array(24).fill(0);   // only the rows that change",
  "      col.wall.forEach(function (w, r) { if (r !== col.head && w === w && fixed.cells[r] !== Clock.textAt(table, col, r)) { partBefore[Clock.hourOf(w)]++; partAfter[Clock.hourOf(fixed.walls[r])]++; } });",
  "      view.hours = { before: before, after: after, partBefore: partBefore, partAfter: partAfter, peakBefore: peak(before), peakAfter: peak(after), otherDay: otherDay(col.wall, fixed.walls) };",
  "      view.sample = moved(result, fixed).slice(0, 4).map(show);",
  "      outsNow().forEach(function (o) { view.outs.push({ name: o.name, changed: o.changed, columns: o.columns.length }); });",
  "    }",
  "    view.preview = previewOf(result, fixed, rowName);",
  "    var beside = Clock.nearby(result);",
  "    view.twice = { n: beside.twice.length, rows: beside.twice.slice(0, 3).map(rowName) };",
  "    view.missing = { n: beside.missing.length, days: beside.missing.slice(0, 5).map(function (d) { return new Date(d).toISOString().slice(0, 10); }) };",
  "    view.heads = (table.pieces || [{ table: table, column: col }]).map(function (p) { return p.column.head < 0 ? '' : p.table.rows[p.column.head].join('|'); }).join('||').slice(0, 2000);",
  "    return view;",
  "  }",
  "  function outsNow() {",
  "    if (!last || !last.ready) return [];",
  "    return last.outs || (last.outs = Clock.repairAll(last.result, last.choices, last.options));",
  "  }",
  "  function moved(result, fixed) {",
  "    var out = [], w = result.column.wall;",
  "    for (var r = 0; r < w.length && out.length < 4; r++) if (w[r] === w[r] && fixed.walls[r] !== w[r] || r !== result.column.head && fixed.cells[r] !== Clock.textAt(result.table, result.column, r)) out.push(r);",
  "    return out;",
  "  }",
  "  function movedCounts(result, b, c) {",
  "    var out = new Array(24).fill(0), at = result.at, rest = c.side === 'rest', wall = result.column.wall;",
  "    for (var i = rest ? 0 : b.from; i < (rest ? at.length : b.to); i++) {",
  "      if (rest && result.flagged[i]) continue;",
  "      var w = wall[at[i]];",
  "      out[Clock.hourOf(c.zone ? w + Clock.offsetAt(c.zone, w) * 6e4 : w - c.hours * 36e5)]++;",
  "    }",
  "    return out;",
  "  }",
  "  function hoursOf(wall, result) {",
  "    var out = new Array(24).fill(0);",
  "    result.at.concat(result.marks ? result.marks.list : []).forEach(function (r) { out[Clock.hourOf(wall[r])]++; });",
  "    return out;",
  "  }",
  "  function otherDay(a, b) {",
  "    var n = 0;",
  "    for (var r = 0; r < a.length; r++) if (a[r] === a[r] && Math.floor(a[r] / 864e5) !== Math.floor(b[r] / 864e5)) n++;",
  "    return n;",
  "  }",
  "  function peak(c) { return c.indexOf(Math.max.apply(null, c)); }",
  "  function quietFrom(p) {",
  "    var best = 0, sum = function (h) { return [0, 1, 2, 3, 4, 5].reduce(function (s, k) { return s + p[(h + k) % 24]; }, 0); };",
  "    for (var h = 1; h < 24; h++) if (sum(h) < sum(best)) best = h;",
  "    return best;",
  "  }",
  "",
  "  /** A piece of the person's own table around the first wrong row: two rows that are fine, then four that are not. */",
  "  function previewOf(result, fixed, rowName) {",
  "    var table = result.table, col = result.column, b = result.blocks[0], at = result.at, odd = {}, list = [], i;",
  "    if (b) for (i = b.from; i < b.to; i++) odd[at[i]] = 1;",
  "    else if (result.marks) result.marks.list.forEach(function (r) { odd[r] = 1; });",
  "    if (b && !b.scattered) { for (i = Math.max(0, b.from - 2); i < Math.min(at.length, b.from + 4); i++) list.push(at[i]); if (b.from < 2) for (i = b.to; i < Math.min(at.length, b.to + 2); i++) list.push(at[i]); }",
  "    else {",
  "      var fine = at.filter(function (r) { return !odd[r]; }).slice(0, 2), off = Object.keys(odd).slice(0, 4).map(Number);",
  "      list = fine.concat(off).sort(function (x, y) { return x - y; });",
  "      if (!off.length) list = at.slice(0, 5);",
  "    }",
  "    var width = Math.min(8, table.rows[list[0] || 0] ? table.rows[list[0] || 0].length : 0), cols = [];",
  "    // The time, what stands before it, and what stands after it: three or four columns fit a phone.",
  "    if (col.col < width) cols.push(col.col);",
  "    if (col.date !== undefined && col.date < width) cols.push(col.date);",
  "    for (i = 0; i < width && cols.length < 3; i++) if (cols.indexOf(i) < 0) cols.push(i);",
  "    if (cols.indexOf(col.col) < 0) cols.push(col.col);",
  "    cols.sort(function (x, y) { return x - y; });",
  "    var cut = function (v) { v = String(v == null ? '' : v); return v.length > 40 ? v.slice(0, 39) + '…' : v; };",
  "    return { head: col.head < 0 ? null : cols.map(function (c) { return cut(table.rows[col.head][c]); }), time: cols.indexOf(col.col),",
  "      rows: list.map(function (r) { return { row: rowName(r), odd: !!odd[r], cells: cols.map(function (c) { return cut(table.rows[r][c]); }), after: fixed && fixed.cells[r] !== Clock.textAt(table, col, r) ? cut(fixed.cells[r]) : '' }; }) };",
  "  }",
  "",
  "  /* ---------- taking it away ---------- */",
  "",
  "  function copy(i) {",
  "    var o = outsNow()[i || 0], cols = o.columns;",
  "    return { text: cols[0].cells.map(function (c, r) { return cols.map(function (x) { return x.cells[r]; }).join('\\t'); }).join('\\n'), rows: cols[0].cells.length, columns: cols.length };",
  "  }",
  "  /** One file for each file that was wrong. An .xlsx comes back as the same workbook. */",
  "  async function save(sampleName) {",
  "    var books = [], out = [], outs = outsNow();",
  "    var named = function (name, ext) { return (name || source.name || sampleName || 'table').replace(/ · .*$/, '').replace(/\\.(xlsx?|ods|csv|tsv|txt|jsonl?|ndjson)$/i, '').replace(/[\\\\/:*?\"<>|]+/g, '-') + '-repaired.' + ext; };",
  "    var plain = function (o, name) { out.push({ filename: named(name, 'csv'), type: 'text/csv', data: new TextEncoder().encode(Clock.csvOf(o)) }); };",
  "    outs.forEach(function (o) {",
  "      var src = o.table.source;",
  "      if (!src) return plain(o, o.name);",
  "      var b = books.filter(function (x) { return x.data === src.data; })[0];",
  "      if (!b) books.push(b = { data: src.data, name: o.name || source.name, jobs: [], outs: [] });",
  "      b.outs.push(o);",
  "      b.jobs.push({ path: src.path, columns: o.columns.map(function (c) { return { like: c.column.col, both: c.column.date !== undefined, head: c.column.head, cells: c.cells, walls: c.walls }; }) });",
  "    });",
  "    for (var i = 0; i < books.length; i++) {",
  "      try {",
  "        out.push({ filename: named(books[i].name, 'xlsx'), book: true, type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', data: new Uint8Array(await Excel.addColumns(books[i].data, books[i].jobs)) });",
  "      } catch (e) { books[i].outs.forEach(function (o) { plain(o, o.name.replace(/ · /, ' - ')); }); }",
  "    }",
  "    return out;",
  "  }",
  "  /** For the sidebar in Google Sheets: only the cells that change, and the old ones, to be sure nothing moved since. */",
  "  function writes() {",
  "    var table = last.result.table, read = function (c) { return { col: c, old: table.rows.map(function (r) { return r[c]; }) }; };",
  "    return outsNow()[0].columns.map(function (x) {",
  "      var c = x.column, two = c.date !== undefined, moved = [];",
  "      x.cells.forEach(function (v, r) { if (r !== c.head && v !== (two ? '' : table.rows[r][c.col])) moved.push([r, v, x.walls[r]]); });",
  "      return { col: c.col, date: two ? c.date : null, watch: [read(c.col)].concat(two ? [read(c.date)] : []), moved: moved, head: c.head, heading: c.head < 0 ? '' : x.cells[c.head] };",
  "    });",
  "  }",
  "",
  "  return { open: open, text: text, rows: rows, look: look, copy: copy, save: save, writes: writes };",
  "};",
  "",
  "if (typeof module !== 'undefined' && module.exports) module.exports = Desk;",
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
  "  function hourName(h) { return (h % 12 || 12) + ' ' + (h < 12 ? 'am' : 'pm'); }",
  "",
  "  var en = {",
  "    other: 'العربية',",
  "    menuCheck: 'Check the clock', openMenu: 'Open the ClockDoctor menu and choose \"Check the clock\".',",
  "    reading: 'Reading the sheet…', recheck: 'Check this sheet again', write: 'Add the repaired column', ready: function (k) { return some(k, 'row') + ' ready to repair. Nothing is written until you press the button, and your old column stays as it is.'; }, writing: 'Adding the column…',",
  "    written: function (k, col) { return (/,/.test(col) ? 'Columns ' : 'Column ') + col + ' added, with ' + some(k, 'row') + ' repaired. Your old column is unchanged. To undo, delete the new column.'; },",
  "    moved: 'The sheet has changed since it was read, so nothing was written. Check it again first.',",
  "    failed: 'Google Sheets refused, and nothing is certain to have been written. Look at the sheet, then try again.',",
  "    hero: 'Your busiest hour may be wrong.',",
  "    tagline: 'Put two exports in one sheet and some rows can sit hours early or late, with nothing to show it. ClockDoctor finds those rows and fixes them.',",
  "    demoA: 'Shop till', demoB: 'Web shop', demoWrong: '5 hours ahead', demoRight: 'repaired', night: 'night',",
  "    demoAlt: 'Two days drawn as strips. The till is busy by day. The web shop looks busy at night, because it is five hours ahead, until it is repaired.',",
  "    steps: ['Add', 'Answer', 'Save'], step: function (i, name) { return 'Step ' + i + ' of 3: ' + name; },",
  "    pasteLabel: 'Paste your table',",
  "    placeholder: 'Copy the cells, header row included, and paste them here.',",
  "    open: 'Open a file', openMore: 'Excel, CSV, OpenDocument or JSON. Open two or more to compare them.', trySample: 'Try it on a sample', orPaste: 'Or paste a table',",
  "    stays: 'No sign-up. Your table never leaves this device: turn on airplane mode and it still works.',",
  "    reading2: 'Reading the file…', checking: 'Looking at the hours…', long: 'A large file can take a minute on a phone.',",
  "    pastTitle: function (k, fixed) { return some(k, 'table') + ' checked on this device, ' + n(fixed) + ' repaired.'; }, pastLast: function (d) { return 'Last time: ' + d + '.'; }, forget: 'Forget this',",
  "    timeColumn: 'Time column', again: 'Check another',",
  "    looksTitle: 'What it looks for',",
  "    looks: 'People sleep at night and are busy by day. A run of rows that is busy while all the others sleep was probably written on another clock.',",
  "    needsTitle: 'What it needs',",
  "    needs: 'A few hundred rows from each source, with a date and a time. They can be in one column or two.',",
  "    blindTitle: 'What it cannot see',",
  "    blind: 'Gaps of one or two hours, and machines that run day and night. One person who works late can look like a wrong clock.',",
  "    whereQ: 'Where were the other rows recorded?',",
  "    guessDevice: function (city) { return 'This device is on ' + city + ' time.'; }, guessLast: function (city) { return 'Last time you chose ' + city + '.'; }, guessSheet: function (city) { return 'This spreadsheet is set to ' + city + ' time.'; },",
  "    yesCity: function (city) { return 'Yes, ' + city; }, otherCity: 'Another city', typeCity: 'Type a city or a country', noPlace: 'No place found. Try the nearest big city, or a country.', change: 'Change', cityIs: function (city) { return city + ' time'; },",
  "    orderQ: 'How are the dates written?',",
  "    copy: 'Copy the column', save: 'Fix it', saveNote: 'Saves a copy with one new column. Your own file is not touched.', share: 'Share the file', copyOf: function (name) { return 'Copy for ' + name; },",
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
  "    unread: function (name) { return name + ' could not be read. Open it in Excel or Google Sheets, save it as .xlsx or CSV, and try again.'; },",
  "    tooOld: 'This browser is too old to open Excel files. Save the file as CSV, or update the browser.',",
  "    empty: function (name) { return name + ' is empty. Open a file that has rows in it.'; },",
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
  "    chip: { clear: 'Clear sign', weak: 'Weak sign', exact: 'Exact', none: 'Nothing found', unknown: 'Cannot tell', yours: 'Your choice' },",
  "    brief: 'They are busy while the rest of the table sleeps, so another system probably wrote them on another clock.',",
  "    briefWeak: 'They could be on another clock, but this is less certain. Check one row you know before you use the result.',",
  "    howSure: 'How sure is this?',",
  "    oddsClear: 'In tests on 1,200 clean tables from many people, a clear sign never appeared by mistake. When each part came mostly from one person, about 1 clean table in 24 gave a false alarm.',",
  "    oddsEdges: 'Tested on real public files with an error put in on purpose: when the page pointed at rows, they were the right ones 757 times in 836.',",
  "    oddsCity: 'In tests, clean tables from many people never gave this sign by mistake. When each part came mostly from one person, about 1 clean table in 19 gave an alarm.',",
  "    oddsDays: 'This kind of sign has not been measured on its own.',",
  "    oddsExact: 'Nothing here is a guess: the zone is written in the cells.',",
  "    inTable: 'In your table', wrongRow: 'out of step', yourRows: 'These rows', otherRows: 'All other rows',",
  "    sideNow: function (r) { return r.lo === r.hi ? some(r.lo, 'hour') + ' ' + (r.side === 'apart' ? 'off' : r.side) : r.lo + ' to ' + r.hi + ' hours ' + (r.side === 'apart' ? 'off' : r.side); },",
  "    peakMoves: function (a, b) { return 'Your busiest hour looked like ' + hourName(a) + '. It is really ' + hourName(b) + '.'; },",
  "    peakStays: function (a) { return 'Your busiest hour stays ' + hourName(a) + '.'; },",
  "    dayMoves: function (k) { return some(k, 'row') + (k === 1 ? ' moves' : ' move') + ' to another day, so daily totals change.'; },",
  "    checkOne: 'Check one you remember', checkRow: function (row, now, after) { return 'Row ' + n(row) + ' says ' + now + '. The page thinks it was really ' + after + '.'; },",
  "    knowIt: 'I know the difference', fixEdges: 'Change the first and last row', moreTitle: 'More details',",
  "    repeatTitle: function (d) { return 'You repaired a table like this on ' + d + '.'; }, repeatGo: 'Do the same again', repeatHow: function (city) { return 'Same answer: ' + city + '.'; },",
  "    doneTitle: function (k) { return some(k, 'row') + ' repaired.'; }, picture: 'Picture of before and after', report: 'Report to print or keep', remind: 'Remind me every month', remindDone: 'Open the saved file to add it to your calendar. It repeats every month.',",
  "    nextTitle: 'What next?', undo: 'Undo', undone: 'Taken back. Your own file was never changed. If you saved a copy, delete it.', back: 'Back to the result',",
  "    stopTitle: 'Stop it from happening again', stopText: function (utc) { return (utc ? 'The system that wrote these rows exports in UTC. ' : 'One of your systems writes another clock. ') + 'Look for a time zone setting in its export, or ask the person who runs it.'; }, stopLink: 'How to do it in Excel, Odoo and Shopify', footGuides: 'Guides', footPrivacy: 'Privacy', footTerms: 'Terms',",
  "    calTitle: 'Check the new export in ClockDoctor',",
  "    twice: function (k, first) { return some(k, 'row') + (k === 1 ? ' is an exact copy of another row' : ' are exact copies of other rows') + '. The first is row ' + n(first) + '.'; },",
  "    missing: function (k, days) { return some(k, 'day') + (k === 1 ? ' has' : ' have') + ' no rows, though that weekday usually does: ' + days.join(', ') + (k > days.length ? '…' : '') + '.'; },",
  "    never: function (k, row, cell, city) { return 'Row ' + n(row) + ' says ' + cell + (k > 1 ? ', and ' + some(k - 1, 'more row') + ' like it' : '') + '. In ' + city + ' the clock skipped that hour for summer time, so this clock did not follow ' + city + '.'; },",
  "    asWinter: function (city) { return city + ' winter time all year. This clock never moved for summer time.'; },",
  "    askAi: 'Copy a question for an AI', askAiNote: 'It holds hour totals only: no rows, no names, no file name.', askAiDone: 'Copied. Paste it into Claude, ChatGPT or another assistant.',",
  "    aiText: function (x) { return 'I joined exports from different systems in one spreadsheet. A checker says: ' + x.title + '\\nShare of rows in each hour of the day, from 0:00 to 23:00, in percent.\\nThe rows it points at: ' + x.odd + '\\nAll other rows: ' + x.rest + '\\nExplain in plain words what probably happened, how sure we can be, and what I should ask the person who runs the export.'; },",
  "    reportTitle: 'Time check of a spreadsheet', reportFile: 'File', reportDate: 'Date of this check', reportFound: 'Found', reportFix: 'Repair', reportBusy: 'Effect', reportRows: 'First repaired rows', reportHow: 'How it works', ",
  "    reportHowText: 'People sleep at night. ClockDoctor compares the hours at which rows were written, and marks a part that is busy while the rest is quiet. A person then says where the rows were recorded. The old column is kept.',",
  "    picBefore: 'Before', picAfter: 'After', picRows: function (k) { return some(k, 'row') + ' repaired'; },",
  "    sheetZone: function (sheet, city) { return 'This spreadsheet is set to ' + sheet + ' time, but you chose ' + city + '. Formulas such as NOW() follow the spreadsheet. You can change it under File > Settings.'; },",
  "    weakText: function (city) { return 'This is less certain than a normal alarm. It was looked for because it matches the gap between ' + city + ' and UTC. People who keep different hours could look the same, so check one row you know before you use the result.'; },",
  "    weakDays: 'These rows cover only a few days. A busy weekend, or one event, can look the same, so check one row you know before you use the result.',",
  "    weakEdges: 'Nothing in the table marks where these rows begin and end. People who stay up late for a while could look the same, so check one row you know before you use the result.',",
  "    whereMost: 'Where were most of these rows recorded?',",
  "    sharper: function (city) { return 'The check is sharper when it knows the city. This time it used ' + city + '.'; },",
  "    filesTitle: 'Compare the files yourself',",
  "    filesText: 'For gaps too small to prove. Each strip is one file\\'s day, higher where there are more rows. If a shop opens at nine and its file starts at eight, that file may be an hour off. Only someone who knows the shop can tell.',",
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
  "    ok: function (k) { return ['No part stands out.', 'All ' + n(k) + ' times seem to follow the same day. A gap of 3 or 4 hours can still slip through, and one or two hours cannot be proved this way.']; },",
  "    few: function (k, min) { return ['Too few rows to tell.', 'It takes at least ' + min + ' rows with a date and a time, and this column has ' + n(k) + '.' + (k ? ' If you know that all of it is in UTC, choose your city and it is converted anyway.' : ' Choose another time column, or open another file.')]; },",
  "    flat: function () { return ['These times have no night in them.', 'The rows are spread around the clock, so there is no rhythm to compare. Machines and round-the-clock services cannot be checked this way, but a table that you know is in UTC can still be converted.']; },",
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
  "    nothing: 'Answer the question first. Nothing changes until you do.', goAsk: 'Answer one question',",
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
  "  function hourAr(h) { return 'الساعة ' + (h % 12 || 12) + ' ' + (h < 12 ? 'صباحًا' : 'مساءً'); }",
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
  "    hero: 'ساعة الذروة عندك قد تكون خاطئة.',",
  "    tagline: 'حين تجمع ملفين في جدول واحد، قد تسبق بعض الصفوف وقتها أو تتأخر عنه ساعات، ولا شيء يدلك على ذلك. ClockDoctor يجد هذه الصفوف ويصححها.',",
  "    demoA: 'مبيعات المحل', demoB: 'مبيعات الموقع', demoWrong: 'متقدمة 5 ساعات', demoRight: 'بعد التصحيح', night: 'ليل',",
  "    demoAlt: 'يومان مرسومان كشريطين. المحل نشيط نهارًا. ومبيعات الموقع تبدو نشيطة ليلًا لأنها متقدمة خمس ساعات، إلى أن تُصحَّح.',",
  "    steps: ['أضف', 'أجب', 'احفظ'], step: function (i, name) { return 'الخطوة ' + i + ' من 3: ' + name; },",
  "    pasteLabel: 'الصق جدولك',",
  "    placeholder: 'انسخ الخلايا مع صف العناوين، ثم الصقها هنا.',",
  "    open: 'افتح ملفًا', openMore: 'Excel أو CSV أو OpenDocument أو JSON. افتح ملفين أو أكثر لتقارن بينها.', trySample: 'جرّبه على مثال', orPaste: 'أو الصق جدولًا',",
  "    stays: 'بلا تسجيل. جدولك لا يغادر جهازك: شغّل وضع الطيران وستعمل الصفحة كما هي.',",
  "    reading2: 'جارٍ قراءة الملف…', checking: 'جارٍ فحص الساعات…', long: 'قد يحتاج الملف الكبير إلى دقيقة على الهاتف.',",
  "    pastTitle: function (k, fixed) { return 'على هذا الجهاز: فُحصت ' + count(k, ['جدول واحد', 'جدولان', 'جداول', 'جدولًا', 'جدول']) + '، وصُحّح منها ' + n(fixed) + '.'; }, pastLast: function (d) { return 'آخر مرة: ' + own(d) + '.'; }, forget: 'امسح هذا السجل',",
  "    timeColumn: 'عمود الوقت', again: 'افحص غيره',",
  "    looksTitle: 'عمّ تبحث؟',",
  "    looks: 'الناس ينامون ليلًا وينشطون نهارًا. إذا نشطت صفوف متتالية حين ينام الباقون، فالأرجح أنها كُتبت بتوقيت آخر.',",
  "    needsTitle: 'ماذا تحتاج؟',",
  "    needs: 'بضع مئات من الصفوف من كل نظام، فيها تاريخ ووقت، في عمود واحد أو عمودين.',",
  "    blindTitle: 'ما الذي لا تراه؟',",
  "    blind: 'فرق ساعة أو ساعتين، وبيانات الآلات التي تعمل ليلًا ونهارًا. وقد يبدو شخص واحد يسهر كأن ساعته خاطئة.',",
  "    whereQ: 'أين سُجّلت بقية الصفوف؟',",
  "    guessDevice: function (city) { return 'هذا الجهاز على توقيت ' + city + '.'; }, guessLast: function (city) { return 'في المرة الماضية اخترت ' + city + '.'; }, guessSheet: function (city) { return 'هذا الجدول مضبوط على توقيت ' + city + '.'; },",
  "    yesCity: function (city) { return 'نعم، ' + city; }, otherCity: 'مدينة أخرى', typeCity: 'اكتب مدينة أو دولة', noPlace: 'لم أجد هذا المكان. جرّب أقرب مدينة كبيرة، أو اسم الدولة.', change: 'غيّر', cityIs: function (city) { return 'توقيت ' + city; },",
  "    orderQ: 'كيف كُتبت التواريخ؟',",
  "    copy: 'انسخ العمود', save: 'صحّحه', saveNote: 'تُحفظ نسخة فيها عمود جديد واحد. ملفك الأصلي لا يتغير.', share: 'شارك الملف', copyOf: function (name) { return 'انسخ لملف ' + own(name); },",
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
  "    unread: function (name) { return 'تعذّرت قراءة ' + own(name) + '. افتحه في Excel أو Google Sheets واحفظه بصيغة ' + own('.xlsx') + ' أو CSV، ثم حاول من جديد.'; },",
  "    tooOld: 'هذا المتصفح قديم ولا يستطيع فتح ملفات Excel. احفظ الملف بصيغة CSV، أو حدّث المتصفح.',",
  "    empty: function (name) { return own(name) + ' فارغ. افتح ملفًا فيه صفوف.'; },",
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
  "    chip: { clear: 'إشارة واضحة', weak: 'إشارة ضعيفة', exact: 'مؤكد', none: 'لا شيء', unknown: 'لا يمكن الحكم', yours: 'اختيارك أنت' },",
  "    brief: 'تنشط هذه الصفوف حين ينام باقي الجدول، فالأرجح أن نظامًا آخر كتبها بتوقيت آخر.',",
  "    briefWeak: 'قد تكون بتوقيت آخر، لكن هذا أقل يقينًا. راجع صفًا تعرف وقته الحقيقي قبل أن تعتمد النتيجة.',",
  "    howSure: 'ما مدى دقة هذا؟',",
  "    oddsClear: 'في اختبار 1,200 جدول سليم من أناس كثيرين، لم تظهر إشارة واضحة خطأً ولا مرة. وحين كان كل جزء من شخص واحد غالبًا، أخطأت الصفحة في جدول من كل 24 تقريبًا.',",
  "    oddsEdges: 'جُرّبت على ملفات عامة حقيقية أُدخل فيها خطأ عمدًا: حين دلّت الصفحة على صفوف، كانت هي الصحيحة 757 مرة من 836.',",
  "    oddsCity: 'في الاختبارات لم تظهر هذه الإشارة خطأً في جداول سليمة من أناس كثيرين. وحين كان كل جزء من شخص واحد غالبًا، ظهر تنبيه في جدول سليم من كل 19 تقريبًا.',",
  "    oddsDays: 'هذا النوع من الإشارات لم يُقَس وحده بعد.',",
  "    oddsExact: 'لا تخمين هنا: التوقيت مكتوب في الخلايا نفسها.',",
  "    inTable: 'في جدولك', wrongRow: 'لا يناسب الباقي', yourRows: 'هذه الصفوف', otherRows: 'بقية الصفوف',",
  "    sideNow: function (r) { return (r.side === 'ahead' ? 'متقدمة ' : r.side === 'behind' ? 'متأخرة ' : 'تختلف ') + (r.lo === r.hi ? hoursAr(r.lo) : 'من ' + r.lo + ' إلى ' + hoursAr(r.hi)); },",
  "    peakMoves: function (a, b) { return 'بدت ساعة الذروة عندك ' + hourAr(a) + '، وهي في الحقيقة ' + hourAr(b) + '.'; },",
  "    peakStays: function (a) { return 'ساعة الذروة عندك تبقى ' + hourAr(a) + '.'; },",
  "    dayMoves: function (k) { return 'صفوف تنتقل إلى يوم آخر: ' + n(k) + '. فمجاميع الأيام ستتغير.'; },",
  "    checkOne: 'راجع صفًا تتذكره', checkRow: function (row, now, after) { return 'الصف ' + n(row) + ' مكتوب فيه ' + own(now) + '، والصفحة ترى أن وقته الحقيقي ' + own(after) + '.'; },",
  "    knowIt: 'أعرف مقدار الفرق', fixEdges: 'غيّر أول صف وآخر صف', moreTitle: 'تفاصيل أكثر',",
  "    repeatTitle: function (d) { return 'صححتَ جدولًا مثل هذا في ' + own(d) + '.'; }, repeatGo: 'كرّر التصحيح نفسه', repeatHow: function (city) { return 'بالجواب نفسه: ' + city + '.'; },",
  "    doneTitle: function (k) { return 'تم التصحيح: ' + rows(k) + '.'; }, picture: 'صورة قبل وبعد', report: 'تقرير للطباعة أو الحفظ', remind: 'ذكّرني كل شهر', remindDone: 'افتح الملف المحفوظ لتضيف الموعد إلى تقويمك. يتكرر كل شهر.',",
  "    nextTitle: 'ماذا بعد؟', undo: 'تراجع', undone: 'تم التراجع. ملفك الأصلي لم يتغير أصلًا. إن كنت قد حفظت نسخة، فاحذفها.', back: 'العودة إلى النتيجة',",
  "    stopTitle: 'حتى لا يتكرر هذا', stopText: function (utc) { return (utc ? 'النظام الذي كتب هذه الصفوف يصدّر بتوقيت UTC. ' : 'أحد أنظمتك يكتب بتوقيت آخر. ') + 'ابحث عن خيار المنطقة الزمنية عند التصدير، أو اسأل من يدير النظام.'; }, stopLink: 'الطريقة في Excel و Odoo و Shopify', footGuides: 'أدلة قصيرة', footPrivacy: 'الخصوصية', footTerms: 'الشروط',",
  "    calTitle: 'افحص الملف الجديد في ClockDoctor',",
  "    twice: function (k, first) { return 'صفوف مكررة بالكامل: ' + n(k) + '. أولها الصف ' + n(first) + '.'; },",
  "    missing: function (k, days) { return 'أيام بلا أي صف، مع أن مثلها من الأسبوع فيه صفوف عادةً: ' + n(k) + '. منها ' + own(days.join(', ')) + '.'; },",
  "    never: function (k, row, cell, city) { return 'الصف ' + n(row) + ' مكتوب فيه ' + own(cell) + (k > 1 ? '، ومثله ' + n(k - 1) + ' غيره' : '') + '. في ' + city + ' قفزت الساعة عن هذا الوقت بسبب التوقيت الصيفي، فهذه الساعة لم تكن تتبع ' + city + '.'; },",
  "    asWinter: function (city) { return 'بتوقيت ' + city + ' الشتوي طوال السنة. هذه الساعة لم تتغير في الصيف.'; },",
  "    askAi: 'انسخ سؤالًا لمساعد ذكي', askAiNote: 'فيه مجموع الصفوف في كل ساعة فقط: لا صفوف ولا أسماء ولا اسم الملف.', askAiDone: 'نُسخ. الصقه في Claude أو ChatGPT أو غيرهما.',",
  "    aiText: function (x) { return 'جمعت ملفات من أنظمة مختلفة في جدول واحد. أداة فحص تقول: ' + x.title + '\\nنسبة الصفوف في كل ساعة من اليوم، من 0:00 إلى 23:00، بالمئة.\\nالصفوف التي أشارت إليها: ' + x.odd + '\\nبقية الصفوف: ' + x.rest + '\\nاشرح لي بكلام بسيط ما الذي حدث على الأرجح، وما مدى اليقين، وماذا أسأل من يدير النظام.'; },",
  "    reportTitle: 'فحص الأوقات في جدول', reportFile: 'الملف', reportDate: 'تاريخ الفحص', reportFound: 'النتيجة', reportFix: 'التصحيح', reportBusy: 'الأثر', reportRows: 'أول الصفوف المصحَّحة', reportHow: 'كيف يعمل الفحص', ",
  "    reportHowText: 'الناس ينامون ليلًا. يقارن ClockDoctor الساعات التي كُتبت فيها الصفوف، ويحدد جزءًا ينشط حين يهدأ الباقي. ثم يقول شخص أين سُجّلت الصفوف. العمود القديم يبقى كما هو.',",
  "    picBefore: 'قبل', picAfter: 'بعد', picRows: function (k) { return 'صُحّح ' + rows(k); },",
  "    sheetZone: function (sheet, city) { return 'هذا الجدول مضبوط على توقيت ' + sheet + '، لكنك اخترت ' + city + '. الدوال مثل NOW() تتبع توقيت الجدول. يمكنك تغييره من ملف > الإعدادات.'; },",
  "    weakText: function (city) { return 'هذا أقل يقينًا من التنبيه المعتاد. بحثت الصفحة عنه لأنه يطابق الفرق بين ' + city + ' وتوقيت UTC. وقد يبدو مثله أناس لهم ساعات مختلفة، فراجع صفًا تعرف وقته الحقيقي قبل أن تعتمد النتيجة.'; },",
  "    weakDays: 'هذه الصفوف تغطي أيامًا قليلة فقط. وقد يبدو مثلها عطلة مزدحمة أو مناسبة واحدة، فراجع صفًا تعرف وقته الحقيقي قبل أن تعتمد النتيجة.',",
  "    weakEdges: 'لا شيء في الجدول يدل على أول هذه الصفوف وآخرها. وقد يبدو مثلها أناس يسهرون فترة من الزمن، فراجع صفًا تعرف وقته الحقيقي قبل أن تعتمد النتيجة.',",
  "    whereMost: 'أين سُجّل معظم هذه الصفوف؟',",
  "    sharper: function (city) { return 'الفحص أدق حين يعرف المدينة. هذه المرة استعمل ' + city + '.'; },",
  "    filesTitle: 'قارن الملفات بنفسك',",
  "    filesText: 'للفروق الصغيرة التي لا يمكن إثباتها. كل شريط هو يوم ملف واحد، ويعلو حيث تكثر الصفوف. إذا كان المتجر يفتح في التاسعة وملفه يبدأ في الثامنة، فقد يكون الملف متقدمًا أو متأخرًا ساعة. لا يعرف ذلك إلا من يعرف المتجر.',",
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
  "    few: function (k, min) { return ['الصفوف قليلة ولا تكفي للحكم.', 'يلزم ' + min + ' صف على الأقل فيها تاريخ ووقت. عددها في هذا العمود: ' + n(k) + '.' + (k ? ' إن كنت تعرف أنها كلها بتوقيت UTC، فاختر مدينتك وتُحوَّل مع ذلك.' : ' اختر عمود وقت آخر، أو افتح ملفًا آخر.')]; },",
  "    flat: function () { return ['لا ليل في هذه الأوقات.', 'الصفوف موزعة على مدار اليوم، فلا إيقاع يمكن مقارنته. الآلات والخدمات التي تعمل على مدار الساعة لا تُفحص بهذه الطريقة، لكن الجدول الذي تعرف أنه بتوقيت UTC يمكن تحويله.']; },",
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
  "    nothing: 'أجب عن السؤال أولًا. لن يتغير شيء قبل ذلك.', goAsk: 'أجب عن سؤال واحد',",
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
  "<script type=\"text/plain\" id=\"sampleData\"></script>",
  "<script>",
  "/* The screen: what the person sees and presses. All the work on tables happens in desk.js. */",
  "{",
  "const $ = id => document.getElementById(id);",
  "const el = (tag, text, cls) => { const e = document.createElement(tag); if (text != null) e.textContent = text; if (cls) e.className = cls; return e; };",
  "const button = (text, onclick, cls) => { const b = el('button', text, cls); b.type = 'button'; b.onclick = onclick; return b; };",
  "const num = n => n.toLocaleString('en-US');",
  "const today = () => new Date().toLocaleDateString(lang === 'ar' ? 'ar-u-nu-latn' : 'en-GB', { day: 'numeric', month: 'long', year: 'numeric' });",
  "",
  "// Inside Google Sheets the same page is the sidebar: it reads the open sheet and writes a column.",
  "const sheet = window.google && google.script && google.script.run ? google.script : null;",
  "const params = new URLSearchParams(sheet ? '' : location.search);",
  "",
  "const fresh = () => ({ col: null, zone: '', order: '', picks: [], hours: [], edges: [], marks: true, whole: '', chosen: null, also: false });",
  "let state = fresh(), view = null, loaded = null, turn = 0, counted = false, lang = 'en', T = WORDS.en, sheetHome = '', saved = null, busyTimer = 0;",
  "const answers = {}, openParts = {};",
  "const city = z => WORDS.city(z, lang);",
  "const device = () => { const z = Intl.DateTimeFormat().resolvedOptions().timeZone; return z && z.includes('/') && !z.startsWith('Etc/') ? z : ''; };",
  "",
  "/* ---- what this device remembers: the city, the last repair and two counters. Never a table. ---- */",
  "const memory = {",
  "  get(k) { try { return JSON.parse(localStorage.getItem('clockdoctor-' + k)); } catch { return null; } },",
  "  set(k, v) { try { v === null ? localStorage.removeItem('clockdoctor-' + k) : localStorage.setItem('clockdoctor-' + k, JSON.stringify(v)); } catch {} }",
  "};",
  "const lastCity = () => (memory.get('last') || {}).zone || '';",
  "const hint = () => state.zone || sheetHome || lastCity() || device();   // the city the check may lean on",
  "",
  "/* ---- the desk: on a background thread, or right here when the browser allows none ---- */",
  "const call = (() => {",
  "  const here = () => { const d = Desk(Clock, typeof Excel === 'undefined' ? null : Excel); return async (name, ...args) => d[name](...args); };",
  "  if (sheet || !window.Worker) return here();",
  "  let worker = null, alive = false, spare = null, id = 0;",
  "  const waiting = new Map();",
  "  const code = ['clockCode', 'excelCode', 'deskCode'].map(x => $(x).textContent).join('\\n') +",
  "    '\\nconst desk = Desk(Clock, Excel); onmessage = async e => { const { id, name, args } = e.data; if (!name) return postMessage({ hello: 1 }); try { postMessage({ id, value: await desk[name](...args) }); } catch (x) { postMessage({ id, error: String(x && x.message || x) }); } };';",
  "  const giveUp = () => {",
  "    if (alive) { waiting.forEach(w => w.no(new Error('worker'))); waiting.clear(); return; }",
  "    spare = spare || here(); worker = null;",
  "    waiting.forEach(w => spare(w.name, ...w.args).then(w.yes, w.no)); waiting.clear();",
  "  };",
  "  try {",
  "    worker = new Worker(URL.createObjectURL(new Blob([code], { type: 'text/javascript' })));",
  "    worker.onerror = e => { e.preventDefault(); giveUp(); };",
  "    worker.onmessage = ({ data }) => {",
  "      alive = true;",
  "      if (data.hello) return;",
  "      const w = waiting.get(data.id); waiting.delete(data.id);",
  "      if (w) data.error ? w.no(new Error(data.error)) : w.yes(data.value);",
  "    };",
  "    worker.postMessage({});",
  "  } catch { return here(); }",
  "  return (name, ...args) => spare ? spare(name, ...args) : new Promise((yes, no) => { waiting.set(++id, { name, args, yes, no }); worker.postMessage({ id, name, args }); });",
  "})();",
  "",
  "/* ---- language: the link (#ar or #en), then the last choice, then the browser ---- */",
  "function wanted() {",
  "  const h = location.hash.slice(1);",
  "  if (h === 'ar' || h === 'en') return h;",
  "  let kept = null;",
  "  try { kept = localStorage.getItem('clockdoctor-lang'); } catch {}",
  "  return kept === 'ar' || kept === 'en' ? kept : /^ar\\b/i.test(navigator.language || '') ? 'ar' : 'en';",
  "}",
  "function speak(next) {",
  "  lang = next; T = WORDS[lang];",
  "  document.documentElement.lang = lang; document.documentElement.dir = lang === 'ar' ? 'rtl' : 'ltr';",
  "  document.querySelectorAll('[data-t]').forEach(e => { e.textContent = T[e.dataset.t]; });",
  "  $('paste').placeholder = T.placeholder; $('city').placeholder = T.typeCity; $('city').setAttribute('aria-label', T.typeCity);",
  "  $('lang').textContent = T.other; $('lang').lang = lang === 'ar' ? 'en' : 'ar';",
  "  $('order').replaceChildren(new Option(T.choose, ''), new Option(T.dayFirst, 'dmy'), new Option(T.monthFirst, 'mdy'));",
  "  ['stopLink', 'toGuides', 'toPrivacy', 'toTerms'].forEach(id => { if ($(id)) $(id).href = $(id).href.replace(/(en|ar)\\.html$/, lang + '.html'); });",
  "  if (sheet) { $('save').textContent = T.write; $('again').textContent = T.recheck; }",
  "  demo(); idle(); steps();",
  "  if (loaded && loaded.sample) begin({ sample: true }, true);",
  "  else if (view) refresh().then(() => { if (!$('done').hidden) finish(saved); });",
  "}",
  "",
  "/* ---- moving between the screens ---- */",
  "function only(id) { ['idle', 'working', 'result', 'done'].forEach(x => { $(x).hidden = x !== id; }); $('again').hidden = id === 'done'; $('hero').hidden = id !== 'idle' && id !== 'working' || !!sheet; $('loaded').hidden = id === 'idle' || id === 'working'; steps(); }",
  "function steps() {",
  "  const at = !$('done').hidden ? 2 : !$('result').hidden ? 1 : 0;",
  "  $('steps').replaceChildren(...T.steps.map((name, i) => {",
  "    const li = el('li', null, i < at ? 'past' : ''), n = el('i', i < at ? '✓' : i + 1);",
  "    n.setAttribute('aria-hidden', 'true');",
  "    if (i === at) li.setAttribute('aria-current', 'step');",
  "    li.append(n, name); return li;",
  "  }));",
  "}",
  "/** Quick jobs show nothing. Slow ones say what is happening, so that a big file never looks stuck. */",
  "function busy(text, part) {",
  "  clearTimeout(busyTimer);",
  "  document.body.setAttribute('aria-busy', String(!!text));",
  "  if (!text) { $('line').hidden = true; return; }",
  "  busyTimer = setTimeout(() => { $('stage').textContent = text; $('bar').value = part; if (view && !$('result').hidden) $('line').hidden = false; else only('working'); }, 220);",
  "}",
  "function idle() {",
  "  const past = memory.get('past'), known = !sheet && past && past.n;",
  "  $('past').hidden = !known;",
  "  if (known) $('pastText').textContent = T.pastTitle(past.n, past.fixed) + (past.last ? ' ' + T.pastLast(past.last) : '');",
  "  $('demo').hidden = !!known;   // someone who has been here knows how it works",
  "}",
  "$('forget').onclick = () => { memory.set('past', null); memory.set('last', null); idle(); $('sample').focus(); };",
  "",
  "/* ---- loading ---- */",
  "async function begin(what, keep) {",
  "  const before = turn;",
  "  $('trouble').hidden = true;",
  "  busy(T.reading2, 1);",
  "  let got = null;",
  "  try {",
  "    if (what.sample) got = await call('text', WORDS.sample($('sampleData').textContent, lang), '');",
  "    else if (what.text != null) got = await call('text', what.text, '');",
  "    else if (what.rows) got = await call('rows', what.rows, what.name);",
  "    else got = await call('open', await Promise.all(what.files.map(async f => ({ name: f.name, data: await f.arrayBuffer() }))));",
  "  } catch { got = { problem: 'unread', name: what.files ? what.files.map(f => f.name).join(', ') : T.pasted }; }",
  "  if (got.problem) {",
  "    busy();",
  "    if (view) only('result'); else only('idle');",
  "    $('trouble').textContent = { old: T.oldExcel, locked: T.locked, tooOld: () => T.tooOld, empty: T.empty, unread: T.unread }[got.problem](got.name);",
  "    $('trouble').hidden = false;",
  "    return;",
  "  }",
  "  loaded = { sample: !!what.sample, name: got.name };",
  "  if (!keep) { state = fresh(); counted = false; saved = null; Object.keys(openParts).forEach(k => delete openParts[k]); }",
  "  view = keep ? view : null;",
  "  busy(T.checking, 2);",
  "  if (before === turn) await refresh();",
  "  if (!keep) { scrollTo(0, 0); $('verdict').querySelector('h1').focus({ preventScroll: true }); }",
  "}",
  "async function refresh(focus) {",
  "  const my = ++turn;",
  "  busy(T.checking, 2);",
  "  const v = await call('look', { ...state, hint: hint(), tag: T.tag, tagCity: state.zone ? T.tag + (lang === 'ar' ? '، ' : ', ') + city(state.zone) : '', untitled: T.untitled });",
  "  if (my !== turn) return;",
  "  view = v;",
  "  v.blocks.forEach((b, i) => { if (state.edges[i]) state.edges[i] = [b.first, b.last]; });",
  "  if (!v.chosen) state.chosen = null;",
  "  if (!counted && !sheet && !loaded.sample) { counted = true; const p = memory.get('past') || { n: 0, fixed: 0 }; memory.set('past', { n: p.n + 1, fixed: p.fixed, last: today() }); }",
  "  const held = focus || document.activeElement && document.activeElement.id;",
  "  if ($('done').hidden) only('result');",
  "  draw();",
  "  if (held && $(held) && document.activeElement !== $(held)) $(held).focus({ preventScroll: true });",
  "  busy();",
  "}",
  "const change = (part, focus) => { Object.assign(state, part); return refresh(focus); };",
  "",
  "/* ---- a day as a strip ---- */",
  "function strip(name, counts, { cls = '', by = 0, note = '', quiet = 0, was = '' } = {}) {",
  "  const box = el('div', null, 'strip ' + cls + (by ? ' slide' : '')), top = Math.max(...counts, 1), head = el('div', null, 'name'), track = el('div', null, 'track'), bars = el('div', null, 'bars'), scale = el('div', null, 'scale');",
  "  head.append(el('span', name));",
  "  if (note) { const s = el('span', null, 'state'); if (was) s.append(el('span', was)); s.append(el('span', note)); head.append(s); }",
  "  // Six quiet hours, which may run past midnight.",
  "  for (const [a, z] of quiet > 18 ? [[quiet, 24], [0, quiet - 18]] : [[quiet, quiet + 6]]) { const d = el('div', null, 'dark'); d.style.cssText = `left:${a / 24 * 100}%;width:${(z - a) / 24 * 100}%`; track.append(d); }",
  "  for (let k = 0; k < 72; k++) { const b = el('i'); b.style.height = Math.max(2, counts[k % 24] / top * 100) + '%'; bars.append(b); }",
  "  bars.style.setProperty('--by', by);",
  "  ['0:00', '6:00', '12:00', '18:00'].forEach(t => scale.append(el('span', t)));",
  "  track.append(bars); track.setAttribute('aria-hidden', 'true');",
  "  box.append(head, track, scale);",
  "  return box;",
  "}",
  "function demo() {",
  "  const day = [3, 2, 1, 1, 1, 2, 6, 14, 26, 38, 46, 52, 60, 56, 50, 48, 54, 64, 70, 60, 44, 30, 17, 8], web = [6, 3, 2, 1, 1, 2, 5, 10, 18, 28, 36, 40, 44, 42, 40, 42, 48, 58, 66, 70, 64, 48, 28, 14];",
  "  $('demo').replaceChildren(strip(T.demoA, day), strip(T.demoB, web, { cls: 'fixed', by: 5, note: T.demoRight, was: T.demoWrong }));",
  "  $('demo').setAttribute('aria-label', T.demoAlt);",
  "}",
  "",
  "/* ---- what the page says ---- */",
  "const named = p => !p ? '' : typeof p === 'string' ? p : p.names ? p.names.join(' + ') : T.inFile(p.name, p.first, p.last);",
  "const headline = b => view.files ? T.fileRuns(named(b.label), b.rows, b.range) : b.scattered ? T.scattered(b.label, b.rows, b.range) : T.headline(b.first, b.last, b.range);",
  "const chipOf = () => { const v = view.verdict; return view.chosen ? 'yours' : v === 'blocks' ? view.unsure ? 'weak' : 'clear' : v === 'marks' || v === 'zoned' ? 'exact' : v === 'ok' ? 'none' : 'unknown'; };",
  "function title() {",
  "  const b0 = view.blocks[0], many = view.blocks.length > 1;",
  "  if (view.chosen) return T.chosen(named(b0.label), b0.first, b0.last, b0.rows);",
  "  if (view.verdict === 'blocks') return many ? T.parts(view.blocks.length) : headline(b0);",
  "  return T[view.verdict](view.plain || 0, view.small, view.marks)[0];",
  "}",
  "function draw() {",
  "  const v = view, bad = v.verdict === 'blocks', b0 = v.blocks[0], many = v.blocks.length > 1, sure = chipOf(), noTime = v.timed === undefined;",
  "  $('what').textContent = loaded.sample ? T.sampleName : v.name || T.pasted;",
  "  $('extra').textContent = v.files ? T.sizeFiles(v.files, v.timed) : T.size(v.rows, noTime ? null : v.timed);",
  "  $('colBox').hidden = v.columns.length < 2;",
  "  $('col').replaceChildren(...v.columns.map(x => new Option(x.name || T.column(x.col + 1), x.id)));",
  "  if (v.col != null) $('col').value = v.col;",
  "",
  "  $('chip').className = 'chip ' + sure; $('chip').textContent = T.chip[sure];",
  "  const [h, p] = [$('verdict').querySelector('h1'), $('verdict').querySelector('p')];",
  "  h.textContent = title();",
  "  p.textContent = v.chosen ? T.chosenText : bad ? (!many && typeof b0.label === 'string' && b0.label && !b0.scattered ? T.thisIs(b0.label) : '') + (v.unsure ? T.briefWeak : T.brief) : T[v.verdict](v.plain || 0, v.small, v.marks)[1];",
  "  $('toFiles').hidden = v.fileList.length < 2 || bad;",
  "  repeat();",
  "",
  "  // The person's own day: the rest of the table, and the part that is off, sliding into place once repaired.",
  "  const quiet = v.rest ? v.rest.quiet : 0;",
  "  $('strips').replaceChildren(...(bad && !many ? stripsOf(b0, quiet) : !bad && v.hours ? [strip(T.yourRows, v.hours.after, { cls: 'fixed', by: shiftOf(v.hours.before, v.hours.after), note: T.after, quiet: 0 })] : []));",
  "  look();",
  "  question(noTime);",
  "  $('orderBox').hidden = !((bad || v.wanted) && v.orderUnsure);",
  "  $('order').value = state.order;",
  "  $('blocks').replaceChildren(...v.blocks.map((b, i) => blockView(b, i, many)));",
  "  effect();",
  "  $('alsoBox').hidden = !v.others.length || !v.wanted;",
  "  $('alsoBox').lastElementChild.textContent = T.also(v.others.join(', '));",
  "  $('also').checked = state.also;",
  "  more();",
  "",
  "  $('take').hidden = !bad && !v.wanted;",
  "  const asks = bad && !v.wanted && !state.zone && !state.hours.some(Boolean);   // first the question, then the buttons",
  "  $('goAsk').hidden = !asks;",
  "  $('save').hidden = asks;",
  "  $('save').disabled = $('copy').disabled = !v.ready;",
  "  $('copy').hidden = asks || v.outs.length > 1 || !!sheet;",
  "  // Copying must work for every file: a phone may have no good place to save to.",
  "  $('copies').replaceChildren(...(v.outs.length > 1 ? v.outs : []).map((o, i) => button(T.copyOf(o.name), () => copyOut(i))));",
  "  status(v.ready ? v.files ? T.repairedIn(v.changed, v.outs.map(o => o.name).join(', ')) : sheet ? T.ready(v.changed) : T.saveNote : v.wanted ? T.needOrder : asks ? '' : T.nothing);",
  "  replyView();",
  "}",
  "/** How far to slide: the shift that best lays the old day over the new one. */",
  "function shiftOf(before, after) {",
  "  let best = 0, most = -1;",
  "  for (let k = -12; k <= 12; k++) { const s = after.reduce((t, x, h) => t + x * before[(h + k + 24) % 24], 0); if (s > most) { most = s; best = k; } }",
  "  return best;",
  "}",
  "function stripsOf(b, quiet) {",
  "  const rest = view.rest, c = b.choice, other = c && c.side === 'rest', note = b.range ? T.sideNow(b.range) : '';",
  "  const fixed = (name, was, now) => strip(name, now, { cls: 'fixed', by: shiftOf(was, now), note: T.after, quiet: other ? null : quiet });",
  "  if (!rest) return [];",
  "  return [other ? strip(T.otherRows, b.moved, { cls: 'fixed', by: shiftOf(rest.counts, b.moved), note: T.after, quiet: (quiet - shiftOf(rest.counts, b.moved) + 24) % 24 }) : strip(T.otherRows, rest.counts, { quiet }),",
  "    c && !other ? strip(T.yourRows, b.moved, { cls: 'fixed', by: shiftOf(b.counts, b.moved), note: T.after, quiet }) : strip(T.yourRows, b.counts, { cls: other ? '' : 'odd', note: other ? '' : note, quiet: other ? (quiet - shiftOf(rest.counts, b.moved) + 24) % 24 : quiet })];",
  "}",
  "/** A piece of the person's own table, with the wrong rows marked in it. */",
  "function look() {",
  "  const { head, rows, time } = view.preview || { rows: [] }, box = $('look');",
  "  box.replaceChildren();",
  "  if (!rows.some(r => r.odd || r.after)) return;",
  "  const t = el('table'), top = el('tr');",
  "  top.append(el('th', T.row), ...(rows[0].cells.map((c, i) => el('th', head ? head[i] : '', i === time ? 'when' : ''))));",
  "  t.append(top);",
  "  rows.forEach(r => {",
  "    const tr = el('tr', null, r.after ? 'fixed' : r.odd ? 'odd' : ''), first = el('td', num(r.row));",
  "    if (r.odd && !r.after) first.append(el('span', ' ' + T.wrongRow, 'sr'));",
  "    tr.append(first, ...r.cells.map((c, i) => { const td = el('td', null, i === time ? 'when' : ''), b = el('bdi', c, i === time ? 't' : ''); td.append(b); if (i === time && r.after) { const n = el('bdi', r.after, 'new'); td.append(n); } return td; }));",
  "    t.append(tr);",
  "  });",
  "  box.append(el('h3', T.inTable), t);",
  "}",
  "",
  "/* ---- the one question: where? ---- */",
  "function question(noTime) {",
  "  const v = view, bad = v.verdict === 'blocks', named = v.marks && !bad;",
  "  $('ask').hidden = noTime || !v.plain && !v.marks;",
  "  $('where').textContent = named ? T.whereMarks : bad ? T.whereQ : T.whereMost;",
  "  $('open').hidden = !!state.zone; $('cityIs').hidden = !state.zone;",
  "  if (state.zone) $('cityIs').firstElementChild.textContent = T.cityIs(city(state.zone));",
  "  const offers = [[lastCity(), T.guessLast], [sheetHome, T.guessSheet], [device(), T.guessDevice]].filter(([z], i, all) => z && all.findIndex(o => o[0] === z) === i).slice(0, 2);",
  "  $('guess').textContent = offers.map(([z, say]) => say(city(z))).join(' ');",
  "  $('guesses').replaceChildren(...offers.map(([z], i) => { const b = button(i ? city(z) : T.yesCity(city(z)), () => pick(z), i ? '' : 'main'); b.id = 'guess' + i; return b; }));",
  "",
  "  const box = $('exact');",
  "  box.replaceChildren();",
  "  if (!state.zone) return;",
  "  const here = city(state.zone);",
  "  if (v.marks) {",
  "    const l = el('label', null, 'pick'), i = el('input');",
  "    i.type = 'checkbox'; i.id = 'marks'; i.checked = state.marks;",
  "    i.onchange = () => change({ marks: i.checked });",
  "    l.append(i, el('span', T.bring(v.marks.rows, here))); box.append(l);",
  "  }",
  "  if (bad || !v.plain || !(v.moves || v.summer)) return;",
  "  const f = el('fieldset'), at = d => v.verdict === 'flat' || v.plain < 20 ? [] : [clock(d.start), clock(d.end)];",
  "  f.append(el('legend', v.marks ? T.plainQ : T.wholeQ));",
  "  [['', T.asCity(here, ...at(v.day.city))], v.moves && ['utc', T.asUtc(here, ...at(v.day.utc))], v.summer && ['winter', T.asWinter(here)]].filter(Boolean).forEach(([way, text]) => {",
  "    const l = el('label'), i = el('input');",
  "    i.type = 'radio'; i.name = 'whole'; i.id = 'in-' + (way || 'city'); i.checked = state.whole === way;",
  "    i.onchange = () => change({ whole: way });",
  "    l.append(i, el('span', text)); f.append(l);",
  "  });",
  "  box.append(f);",
  "  if (v.never) box.append(el('p', T.never(v.never.n, v.never.row, v.never.cell, here), 'says'));",
  "}",
  "const clock = m => String(Math.floor(m / 60)).padStart(2, '0') + ':' + String(m % 60).padStart(2, '0');",
  "function pick(zone, more) { closeCities(); $('city').value = ''; change({ zone, picks: [], ...more }, 'cityChange'); }",
  "$('cityChange').onclick = () => change({ zone: '', picks: [], whole: '' }, 'city');",
  "",
  "/* ---- finding a place by typing ---- */",
  "const plain = s => s.toLowerCase().normalize('NFD').replace(/[\\u0300-\\u036f\\u064b-\\u0652]/g, '').replace(/[أإآ]/g, 'ا').replace(/ة/g, 'ه').replace(/ى/g, 'ي').replace(/[_/-]/g, ' ').trim();",
  "let places = null, options = [], active = 0;",
  "function allPlaces() {",
  "  if (places) return places;",
  "  const land = {};",
  "  try {   // which country a zone belongs to, in both languages, where the browser knows it",
  "    const say = ['en', 'ar'].map(l => new Intl.DisplayNames([l], { type: 'region', fallback: 'none' }));",
  "    for (let a = 65; a < 91; a++) for (let b = 65; b < 91; b++) {",
  "      const code = String.fromCharCode(a, b), en = say[0].of(code);",
  "      if (!en) continue;",
  "      const l = new Intl.Locale('und-' + code), zones = l.getTimeZones ? l.getTimeZones() : l.timeZones;",
  "      (zones || []).forEach(z => { land[z] = land[z] || { en, ar: say[1].of(code) }; });",
  "    }",
  "  } catch {}",
  "  const all = [...new Set([...WORDS.cities, ...(Intl.supportedValuesOf ? Intl.supportedValuesOf('timeZone') : [])])].filter(z => z.includes('/') && z !== 'Asia/Calcutta' && !z.startsWith('Etc/'));",
  "  return (places = all.map((zone, i) => { const c = land[zone] || (zone === 'Asia/Kolkata' ? land['Asia/Calcutta'] : null); return { zone, big: i < WORDS.cities.length, land: c, words: [WORDS.city(zone, 'en'), WORDS.city(zone, 'ar').replace(/[\\u2068\\u2069]/g, ''), c && c.en, c && c.ar].filter(Boolean).map(plain) }; }));",
  "}",
  "function findPlaces(typed) {",
  "  const q = plain(typed);",
  "  if (!q) return [];",
  "  const score = p => { const s = Math.max(...p.words.map((w, i) => w === q ? 5 : w.startsWith(q) ? 4 : (' ' + w).includes(' ' + q) ? 3 : 0)); return s && s + (p.big ? 1.5 : 0); };",
  "  let found = allPlaces().map(p => [score(p), p]).filter(x => x[0]);",
  "  // A whole sentence, such as \"all of this is UTC, show it in Muscat\": look for a place inside it.",
  "  if (!found.length && q.includes(' ')) found = allPlaces().map(p => [Math.max(0, ...p.words.filter(w => w.length > 2 && (' ' + q + ' ').match(new RegExp('[ ,.،بفو]' + w.replace(/[.*+?^${}()|[\\]\\\\]/g, '\\\\$&') + '[ ,.،]'))).map(w => w.length)) + (p.big ? .5 : 0), p]).filter(x => x[0] >= 1);",
  "  return found.sort((a, b) => b[0] - a[0]).slice(0, 6).map(x => x[1]);",
  "}",
  "const allUtc = typed => view && view.verdict !== 'blocks' && /utc|gmt/i.test(typed) && /\\b(all|every|whole|this)\\b|كل|هذ/i.test(typed);",
  "function showCities() {",
  "  const typed = $('city').value, list = $('cityList');",
  "  options = findPlaces(typed); active = 0;",
  "  list.replaceChildren(...options.map((p, i) => {",
  "    const li = el('li'); li.id = 'place' + i; li.setAttribute('role', 'option'); li.setAttribute('aria-selected', String(i === active));",
  "    li.append(el('span', city(p.zone)), el('span', p.land ? p.land[lang] : p.zone.split('/')[0]));",
  "    li.onpointerdown = e => { e.preventDefault(); choosePlace(p); };",
  "    return li;",
  "  }));",
  "  if (typed.trim() && !options.length) list.append(el('li', T.noPlace, 'soft'));",
  "  list.hidden = !typed.trim();",
  "  mark();",
  "}",
  "function mark() {",
  "  const open = !$('cityList').hidden && options.length;",
  "  $('city').setAttribute('aria-expanded', String(!$('cityList').hidden));",
  "  if (open) $('city').setAttribute('aria-activedescendant', 'place' + active); else $('city').removeAttribute('aria-activedescendant');",
  "  [...$('cityList').children].forEach((li, i) => li.setAttribute('aria-selected', String(i === active)));",
  "}",
  "function choosePlace(p) { pick(p.zone, allUtc($('city').value) ? { whole: 'utc' } : {}); }",
  "function closeCities() { $('cityList').hidden = true; mark(); }",
  "$('city').oninput = showCities;",
  "$('city').onfocus = () => { allPlaces(); document.body.classList.add('typing'); $('ask').scrollIntoView({ block: 'start' }); if ($('city').value) showCities(); };",
  "$('city').onblur = () => { document.body.classList.remove('typing'); closeCities(); };",
  "$('city').onkeydown = e => {",
  "  if (e.key === 'Enter') { e.preventDefault(); if (options[active] && !$('cityList').hidden) choosePlace(options[active]); }",
  "  else if (e.key === 'Escape') closeCities();",
  "  else if (/^Arrow(Up|Down)$/.test(e.key) && options.length) { e.preventDefault(); active = (active + (e.key === 'ArrowDown' ? 1 : -1) + options.length) % options.length; mark(); }",
  "};",
  "",
  "/* ---- each part that is off ---- */",
  "function says(b, i) {",
  "  if (b.choice && b.choice.hours) return T.setByYou(b.choice.hours);",
  "  if (!state.zone || !b.fit) return '';",
  "  const here = city(state.zone), a = Math.abs(b.fit.min), z = Math.abs(b.fit.max), lo = Math.min(a, z), hi = Math.max(a, z), ahead = b.fit.max <= 0;",
  "  if (view.chosen) return hi ? T.chosenUtc(here, lo, hi, ahead) : T.fitsNone(here);",
  "  if (b.fit.fits === 'block') return T.fitsBlock(here, lo, hi, ahead);",
  "  if (b.fit.fits === 'rest') return T.fitsRest(here, lo, hi, ahead, b.rows, view.rest.n);",
  "  return b.fit.fits === 'either' ? T.fitsEither(lo, hi) : T.fitsNone(here);",
  "}",
  "function fold(id, text, open, ...inside) {",
  "  const d = el('details'); d.id = id;",
  "  d.open = id in openParts ? openParts[id] : open;",
  "  d.ontoggle = () => { if (d.isConnected) openParts[id] = d.open; };",
  "  d.append(el('summary', text), ...inside); return d;",
  "}",
  "function blockView(b, i, many) {",
  "  const box = el('div', null, 'block');",
  "  if (many) { box.append(el('h3', headline(b))); if (typeof b.label === 'string' && b.label && !b.scattered) box.append(el('p', b.label, 'soft')); if (b.why === 'days' && !view.unsure) box.append(el('p', T.weakDays, 'soft')); box.append(...stripsOf(b, view.rest.quiet)); }",
  "  const line = says(b, i);",
  "  if (line) box.append(el('p', line, 'says'));",
  "  const mine = view.chosen, fit = b.fit;",
  "  if (fit && (mine ? fit.min || fit.max : fit.fits === 'rest' || fit.fits === 'either')) {",
  "    const f = el('fieldset');",
  "    f.append(el('legend', T.whatToRepair));",
  "    [['', T.nothingYet], (mine || fit.fits === 'either') && ['block', T.these(b.rows)], !mine && ['rest', T.others(view.rest.n)]].filter(Boolean).forEach(([v, t]) => {",
  "      const l = el('label'), r = el('input');",
  "      r.type = 'radio'; r.name = 'side' + i; r.id = 'side' + i + (v || 'none'); r.checked = (state.picks[i] || '') === v;",
  "      r.onchange = () => { state.picks[i] = v; refresh(r.id); };",
  "      l.append(r, t); f.append(l);",
  "    });",
  "    box.append(f);",
  "  }",
  "  if (!b.seen) {",
  "    const e = el('div', null, 'edges');",
  "    e.append(el('p', T.edges(b.margin), 'soft'));",
  "    [[T.first, 'first'], [T.last, 'last']].forEach(([t, k]) => {",
  "      const l = el('label', t), n = el('input');",
  "      n.type = 'number'; n.inputMode = 'numeric'; n.min = 1; n.value = b[k]; n.id = k + i; l.htmlFor = n.id;",
  "      n.onchange = () => { const v = k === 'first' ? [+n.value, b.last] : [b.first, +n.value]; if (v[1] > v[0]) state.edges[i] = v; refresh(n.id); };",
  "      l.append(n); e.append(l);",
  "    });",
  "    box.append(fold('edges' + i, T.fixEdges, !!state.zone, e));",
  "  }",
  "  const own = el('label', T.ownQ, 'own'), pick = el('select');",
  "  pick.id = 'hours' + i;",
  "  pick.append(new Option(T.choose, ''));",
  "  for (let h = 14; h >= -14; h -= 0.5) if (h) pick.append(new Option(T.ownChoice(h), h));",
  "  pick.value = state.hours[i] || '';",
  "  pick.onchange = () => { state.hours[i] = pick.value; refresh(pick.id); };",
  "  own.append(pick);",
  "  box.append(fold('own' + i, T.knowIt, mine || !!state.hours[i] || !!(fit && !fit.fits), own));",
  "  return box;",
  "}",
  "",
  "/* ---- what the repair changes ---- */",
  "function effectLines() {",
  "  const h = view.hours, out = [];",
  "  if (!h) return out;",
  "  out.push(h.peakBefore === h.peakAfter ? T.peakStays(h.peakAfter) : T.peakMoves(h.peakBefore, h.peakAfter));",
  "  if (h.otherDay) out.push(T.dayMoves(h.otherDay));",
  "  return out;",
  "}",
  "const tight = s => s.replace(/-/g, '\\u2011').replace(/ /g, '\\u00a0');   // a date never breaks over two lines",
  "function effect() {",
  "  const box = $('effect'), one = view.sample && view.sample[0];",
  "  box.replaceChildren();",
  "  if (!view.ready || !view.hours) return;",
  "  const list = el('ul'); effectLines().forEach(t => list.append(el('li', t)));",
  "  box.append(list);",
  "  if (one) { const p = el('p'); p.append(el('b', T.checkOne + ': '), T.checkRow(one.row, tight(one.now), tight(one.after))); box.append(p); }",
  "}",
  "",
  "/* ---- more details: how sure, the files side by side, the numbers, the notes ---- */",
  "function more() {",
  "  const v = view, bad = v.verdict === 'blocks', box = $('moreIn'), parts = [], notes = [];",
  "  if (bad && !v.chosen) {",
  "    const why = { city: T.weakText(city(hint() || 'Etc/UTC')), days: T.weakDays, edges: T.weakEdges }[v.why] || T.explain, odds = { city: T.oddsCity, days: T.oddsDays, edges: T.oddsEdges }[v.why] || T.oddsClear;",
  "    parts.push(el('h3', T.howSure), el('p', why), el('p', odds));",
  "  } else if (v.marks) parts.push(el('h3', T.howSure), el('p', T.oddsExact));",
  "  if (v.verdict === 'ok' && hint()) notes.push(T.sharper(city(hint())));",
  "  if (v.fileList.length > 1) parts.push(filesView());",
  "  if (bad) v.blocks.forEach(b => parts.push(chart(b)));",
  "  if (v.skipped.length) notes.push(T.skipped(v.skipped.join(', ')));",
  "  if (bad && v.late) notes.push(T.noteLate(v.late));",
  "  if (v.zoned && bad) notes.push(T.noteZoned(v.zoned));",
  "  if (v.blank) notes.push(T.noteBlank(v.blank));",
  "  if (v.unread) notes.push(T.noteUnread(v.unread));",
  "  if (v.orderMixed) notes.push(T.noteMixed);",
  "  if ((bad || v.wanted) && v.twoColumns) notes.push(T.noteTwo);",
  "  if (v.verdict === 'ok' && v.alone) notes.push(T.noteAlone);",
  "  if (v.twice && v.twice.n) notes.push(T.twice(v.twice.n, v.twice.rows[0]));",
  "  if (v.missing && v.missing.n) notes.push(T.missing(v.missing.n, v.missing.days));",
  "  if (sheetHome && state.zone && Clock.offsetAt(sheetHome, Date.now()) !== Clock.offsetAt(state.zone, Date.now())) notes.push(T.sheetZone(city(sheetHome), city(state.zone)));",
  "  if (notes.length) { const n = el('div'); n.id = 'notes'; n.append(...notes.map(t => el('p', t))); parts.push(n); }",
  "  if (bad && !v.chosen && !sheet) {",
  "    const said = el('p', T.askAiNote, 'soft small'), b = button(T.askAi, async () => { try { await navigator.clipboard.writeText(aiText()); said.textContent = T.askAiDone; } catch { said.textContent = T.copyFailed; } });",
  "    b.id = 'askAi'; b.style.marginTop = '24px'; said.setAttribute('role', 'status'); parts.push(b, said);",
  "  }",
  "  box.replaceChildren(...parts);",
  "  $('more').hidden = !parts.length;",
  "  if (v.chosen) $('more').open = true;",
  "}",
  "const share = c => { const t = c.reduce((s, x) => s + x, 0) || 1; return c.map(x => x / t * 100); };",
  "const aiText = () => { const b = view.blocks[0], line = c => share(c).map(x => x.toFixed(1)).join(' '); return T.aiText({ title: num(b.rows) + ' / ' + num(view.timed) + ' · ' + T.sideNow(b.range), odd: line(b.counts), rest: line(view.rest.counts) }); };",
  "$('goAsk').onclick = () => { $('ask').scrollIntoView({ block: 'center', behavior: matchMedia('(prefers-reduced-motion:reduce)').matches ? 'auto' : 'smooth' }); ($('guess0') || $('city')).focus({ preventScroll: true }); };",
  "$('toFiles').onclick = () => { $('more').open = true; $('files').scrollIntoView({ block: 'start' }); };",
  "function filesView() {",
  "  const box = el('div'); box.id = 'files';",
  "  box.append(el('h3', T.filesTitle), el('p', T.filesText));",
  "  view.fileList.forEach((f, i) => {",
  "    const row = el('div', null, 'f'), foot = el('div', null, 'row'), name = named(f.label), s = strip('', f.counts, { quiet: view.rest ? view.rest.quiet : 0, cls: f.chosen ? 'odd' : '' });",
  "    row.append(el('b', name || T.rowsFrom(f.first, f.last, f.rows)));",
  "    if (name) row.append(el('span', view.filesApart ? T.rowCount(f.rows) : T.rowsFrom(f.first, f.last, f.rows), 'soft'));",
  "    const b = button(f.chosen ? T.takeBack : T.wrongOne, () => change({ chosen: f.chosen ? null : f.key, picks: [], hours: [], edges: [] }).then(() => $('verdict').scrollIntoView({ block: 'start' })));",
  "    b.id = 'file' + i;",
  "    foot.append(el('span', T.between(clock(f.start), clock(f.end)), 'soft'), b);",
  "    s.firstElementChild.remove();",
  "    row.append(s, foot); box.append(row);",
  "  });",
  "  return box;",
  "}",
  "",
  "/* ---- the day, hour by hour ---- */",
  "function chart(b) {",
  "  const lines = [[T.lineRest, 'var(--rest)', share(view.rest.counts)], [T.lineOdd, 'var(--odd)', share(b.counts)]];",
  "  if (b.moved) lines.push([b.choice.side === 'rest' ? T.lineRestFixed : T.lineFixed, 'var(--fix)', share(b.moved)]);",
  "  const quiet = view.rest.quiet, wrap = el('div', null, 'chart'), NS = 'http://www.w3.org/2000/svg', svg = document.createElementNS(NS, 'svg'), tip = el('div', null, 'tip');",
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
  "  new ResizeObserver(paint).observe(svg);",
  "  svg.onpointermove = svg.onpointerdown = e => {",
  "    const h = Math.max(0, Math.min(23, Math.round((e.offsetX - 2) / (W - 4) * 23)));",
  "    cross.setAttribute('x1', x(h)); cross.setAttribute('x2', x(h)); cross.setAttribute('visibility', 'visible');",
  "    tip.replaceChildren(el('b', T.hourSpan(h)), ...lines.map(([t, c, v]) => { const d = el('div'), k = el('i'); k.style.cssText = `display:inline-block;width:14px;height:3px;margin-inline-end:7px;vertical-align:middle;background:${c}`; d.append(k, el('b', v[h].toFixed(1) + '%'), ' ' + t); return d; }));",
  "    tip.hidden = false;",
  "    tip.style.left = Math.max(0, Math.min(W - tip.offsetWidth, x(h) + (x(h) > W / 2 ? -tip.offsetWidth - 12 : 12))) + 'px';",
  "  };",
  "  svg.onpointerleave = () => { tip.hidden = true; if (cross) cross.setAttribute('visibility', 'hidden'); };",
  "  const keys = el('div', null, 'keys');",
  "  lines.forEach(([t, c]) => { const k = el('span'), i = el('i'); i.style.background = c; k.append(i, t); keys.append(k); });",
  "  const more = el('details'), t = el('table'), line = (tag, cells) => { const r = el('tr'); cells.forEach(c => { const e = el(tag); e.append(el('bdi', c)); r.append(e); }); return r; };",
  "  more.append(el('summary', T.numbers), t);",
  "  t.append(line('th', [T.hour, ...lines.map(l => l[0])]), ...Array.from({ length: 24 }, (_, h) => line('td', [h + ':00', ...lines.map(l => l[2][h].toFixed(1) + '%')])));",
  "  wrap.append(svg, tip, keys, more);",
  "  return wrap;",
  "}",
  "",
  "/* ---- the same repair as last time ---- */",
  "const mark2 = () => view.verdict + '|' + view.blocks.map(b => named(b.label)).join('|');",
  "function repeat() {",
  "  const last = memory.get('last'), same = !sheet && !loaded.sample && last && last.zone && !state.zone && !state.chosen && last.heads && last.heads === view.heads && last.mark === mark2();",
  "  $('repeat').hidden = !same;",
  "  if (!same) return;",
  "  $('repeatText').textContent = T.repeatTitle(last.d) + ' ' + T.repeatHow(city(last.zone));",
  "  $('repeatGo').onclick = () => change({ zone: last.zone, picks: last.picks || [], hours: last.hours || [], whole: last.whole || '', marks: last.marks !== false, also: !!last.also }, 'cityChange');",
  "}",
  "function remember() {",
  "  if (sheet || loaded.sample) return;",
  "  const p = memory.get('past') || { n: 1, fixed: 0 };",
  "  if (!saved) memory.set('past', { ...p, fixed: p.fixed + 1 });",
  "  memory.set('last', { d: today(), zone: state.zone || lastCity(), heads: view.heads, mark: mark2(), picks: state.picks, hours: state.hours, whole: state.whole, marks: state.marks, also: state.also });",
  "}",
  "",
  "/* ---- taking it away ---- */",
  "function status(t) { $('status').textContent = t; }",
  "async function copyOut(i, where) {",
  "  const say = where || status, c = await call('copy', i);",
  "  try { await navigator.clipboard.writeText(c.text); say(T.copied(c.rows, c.columns)); remember(); saved = saved || { text: T.copied(c.rows, c.columns), files: [] }; return true; }",
  "  catch { say(T.copyFailed); return false; }",
  "}",
  "$('copy').onclick = async () => { if (await copyOut(0)) finish({ text: $('status').textContent, files: [] }); };",
  "function download(filename, blob) { const a = el('a'); a.href = URL.createObjectURL(blob); a.download = filename; a.click(); setTimeout(() => URL.revokeObjectURL(a.href), 2e4); }",
  "$('save').onclick = async () => {",
  "  if (sheet) return write();",
  "  $('save').disabled = true;",
  "  const files = (await call('save', 'sample')).map(f => ({ ...f, data: new Blob([f.data], { type: f.type }) }));",
  "  files.forEach(f => download(f.filename, f.data));",
  "  $('save').disabled = false;",
  "  remember();",
  "  finish({ text: T.saved(files.map(f => f.filename).join(', '), files.some(f => f.book)), files });",
  "};",
  "",
  "/* ---- done ---- */",
  "let picture = null;",
  "function finish(what) {",
  "  if (!what) return;",
  "  saved = what;",
  "  $('doneChip').textContent = T.after; $('doneTitle').textContent = T.doneTitle(view.changed);",
  "  $('doneText').textContent = what.text;",
  "  const say = t => { $('doneText').textContent = t; }, asFiles = () => what.files.map(f => new File([f.data], f.filename, { type: f.type }));",
  "  const can = list => { try { return !!(navigator.canShare && list.length && navigator.canShare({ files: list })); } catch { return false; } };",
  "  const give = async (list, title) => { try { await navigator.share({ files: list, title }); } catch (e) { if (e.name !== 'AbortError') list.forEach(f => download(f.name, f)); } };",
  "  drawPicture().then(blob => {",
  "    picture = new File([blob], 'clockdoctor.png', { type: 'image/png' });",
  "    $('pic').src = URL.createObjectURL(blob); $('pic').alt = T.doneTitle(view.changed) + ' ' + effectLines().join(' ');",
  "  });",
  "  const keep = [[T.picture, () => can([picture]) && matchMedia('(pointer:coarse)').matches ? give([picture], 'ClockDoctor') : download('clockdoctor.png', picture), 'doPicture'], [T.report, report, 'doReport'], [T.remind, () => { reminder(); say(T.remindDone); }, 'doRemind']];",
  "  if (what.files.length && can(asFiles())) keep.unshift([T.share, () => give(asFiles(), 'ClockDoctor'), 'doShare', 'main']);",
  "  if (view.outs.length < 2) keep.splice(1, 0, [T.copy, () => copyOut(0, say), 'doCopy']);",
  "  $('keep').replaceChildren(...keep.map(([t, go, id, cls]) => { const b = button(t, go, cls); b.id = id; return b; }));",
  "  const utc = view.whole === 'utc' || view.blocks.some(b => b.choice && !b.choice.hours) || view.exactMarks && view.marks.names[0] === 'UTC';",
  "  $('stopText').textContent = T.stopText(utc);",
  "  const acts = [[T.again, again, 'main', 'doAgain'], [T.back, () => { only('result'); $('verdict').querySelector('h1').focus(); scrollTo(0, 0); }, '', 'doBack'], [T.undo, undo, '', 'doUndo']];",
  "  $('next').replaceChildren(...acts.map(([t, go, cls, id]) => { const b = button(t, go, cls); b.id = id; return b; }));",
  "  if (!$('done').hidden) return;",
  "  only('done'); scrollTo(0, 0); $('doneTitle').focus({ preventScroll: true });",
  "}",
  "async function undo() {",
  "  saved = null; only('result');",
  "  await change({ zone: '', picks: [], hours: [], edges: [], whole: '', also: false });",
  "  status(T.undone); $('verdict').querySelector('h1').focus({ preventScroll: true }); $('take').hidden = false;",
  "}",
  "function again() {",
  "  if (sheet) return pull();",
  "  view = null; loaded = null; saved = null; turn++; state = fresh();",
  "  $('paste').value = ''; $('trouble').hidden = true; $('repeat').hidden = true; idle(); only('idle'); scrollTo(0, 0); $('sample').focus({ preventScroll: true });",
  "}",
  "$('again').onclick = again;",
  "",
  "/** Two days drawn one over the other: as the table said, and as it was. */",
  "function drawPicture() {",
  "  const c = document.createElement('canvas'), g = c.getContext('2d'), W = c.width = 1200, H = c.height = 900, face = getComputedStyle(document.body).fontFamily, right = lang === 'ar', X = right ? W - 70 : 70;",
  "  const text = (t, x, y, size, colour, weight = 600, align = 'start') => { g.font = `${weight} ${size}px ${face}`; g.fillStyle = colour; g.direction = right ? 'rtl' : 'ltr'; g.textAlign = align; let s = size; while (g.measureText(t).width > W - 140 && s > 20) { s -= 2; g.font = `${weight} ${s}px ${face}`; } g.fillText(t, x, y); };",
  "  g.fillStyle = '#14343b'; g.fillRect(0, 0, W, H);",
  "  const { partBefore: before, partAfter: after } = view.hours, lines = effectLines();",
  "  text(T.doneTitle(view.changed), X, 112, 60, '#fff', 750);",
  "  text(lines[lines.length - 1], X, 172, 34, '#cfe0e2', 500);",
  "  [[T.picBefore, before, '#ff8f66', 250], [T.picAfter, after, '#79bff5', 540]].forEach(([name, counts, colour, y]) => {",
  "    const top = Math.max(...counts), w = (W - 140) / 24;",
  "    g.fillStyle = '#0c262c'; g.fillRect(70, y + 20, W - 140, 200);",
  "    counts.forEach((v, h) => { g.fillStyle = colour; g.fillRect(70 + h * w + 3, y + 220 - v / top * 184, w - 6, v / top * 184); });",
  "    text(name, X, y, 34, colour, 700);",
  "  });",
  "  [0, 6, 12, 18].forEach(h => { g.direction = 'ltr'; g.textAlign = 'left'; g.font = `500 26px ${face}`; g.fillStyle = '#b9ced2'; g.fillText(h + ':00', 70 + h * (W - 140) / 24, 796); });",
  "  g.direction = 'ltr'; g.textAlign = 'left'; g.font = `600 26px ${face}`; g.fillStyle = '#b9ced2'; g.fillText('ClockDoctor · jssrom.github.io/clock-doctor', 70, 854);",
  "  return new Promise(ok => c.toBlob(ok, 'image/png'));",
  "}",
  "/** A page for a manager or an accountant. The browser prints it or keeps it as a PDF. */",
  "function report() {",
  "  const box = $('report'), v = view, add = (h, ...lines) => { box.append(el('h2', h), ...lines.filter(Boolean).map(t => el('p', t))); };",
  "  box.replaceChildren(el('h1', T.reportTitle));",
  "  add(T.reportFile, loaded.sample ? T.sampleName : v.name || T.pasted, $('extra').textContent);",
  "  add(T.reportDate, today());",
  "  add(T.reportFound, T.chip[chipOf()] + '. ' + title());",
  "  add(T.reportFix, T.doneTitle(v.changed), state.zone ? T.cityIs(city(state.zone)) : '', ...v.blocks.map((b, i) => says(b, i)));",
  "  add(T.reportBusy, ...effectLines());",
  "  const img = el('img'); img.src = $('pic').src; img.alt = ''; box.append(img, el('h2', T.reportRows));",
  "  const t = el('table'), line = (tag, cells) => { const r = el('tr'); cells.forEach(c => { const e = el(tag); e.append(el('bdi', c)); r.append(e); }); return r; };",
  "  t.append(line('th', [T.row, T.now, T.after]), ...(v.sample || []).map(s => line('td', [num(s.row), s.now, s.after])));",
  "  box.append(t); add(T.reportHow, T.reportHowText);",
  "  print();",
  "}",
  "/** A monthly event for the phone's own calendar. No account, nothing sent. */",
  "function reminder() {",
  "  const d = new Date(), day = Math.min(28, d.getDate()), next = new Date(d.getFullYear(), d.getMonth() + 1, day), p = n => String(n).padStart(2, '0'), stamp = d.toISOString().replace(/[-:]|\\.\\d+/g, '');",
  "  const start = `${next.getFullYear()}${p(next.getMonth() + 1)}${p(day)}`;",
  "  const text = ['BEGIN:VCALENDAR', 'VERSION:2.0', 'PRODID:-//ClockDoctor//EN', 'BEGIN:VEVENT', `UID:${stamp}@clockdoctor`, `DTSTAMP:${stamp}`, `DTSTART:${start}T090000`, `DTEND:${start}T091500`, 'RRULE:FREQ=MONTHLY', 'SUMMARY:' + T.calTitle, 'URL:https://jssrom.github.io/clock-doctor/', 'END:VEVENT', 'END:VCALENDAR'].join('\\r\\n') + '\\r\\n';",
  "  download('clockdoctor-reminder.ics', new Blob([text], { type: 'text/calendar' }));",
  "}",
  "",
  "/* ---- an answer to send back, for a link that ends in ?ask: what was found, never what was in the table ---- */",
  "function replyView() {",
  "  $('reply').hidden = !params.has('ask');",
  "  if ($('reply').hidden) return;",
  "  const v = view, bad = v.verdict === 'blocks', mine = v.chosen, asks = [bad && !mine && ['knew', T.askKnew], bad && ['right', T.askRight], v.timed !== undefined && ['next', T.askNext]].filter(Boolean);",
  "  const summary = () => {",
  "    const say = k => asks.some(a => a[0] === k) && answers[k] ? T[answers[k]] : '', fits = bad && state.zone && !mine ? v.blocks.map(b => b.fit && b.fit.fits) : [];",
  "    $('replySaid').textContent = '';",
  "    $('summary').textContent = T.reply({ rows: v.timed || 0, files: v.files || 1, how: mine ? 'hand' : v.unsure ? 'weak' : 'firm', found: v.blocks.map(b => ({ rows: b.rows, range: b.range })), why: bad ? '' : title(),",
  "      city: bad && state.zone ? city(state.zone) : '', utc: fits.length ? fits.some(Boolean) : null, knew: say('knew'), right: say('right'), next: say('next') });",
  "  };",
  "  $('asks').replaceChildren(...asks.map(([key, text]) => {",
  "    const f = el('fieldset'), row = el('div', null, 'row');",
  "    f.append(el('legend', text), row);",
  "    ['yes', 'no', 'unsureYet'].forEach(a => {",
  "      const l = el('label'), i = el('input');",
  "      i.type = 'radio'; i.name = 'ask-' + key; i.id = 'ask-' + key + '-' + a; i.checked = answers[key] === a;",
  "      i.onchange = () => { answers[key] = a; summary(); };",
  "      l.append(i, T[a]); row.append(l);",
  "    });",
  "    return f;",
  "  }));",
  "  summary();",
  "}",
  "$('replyCopy').onclick = async () => {",
  "  try { await navigator.clipboard.writeText($('summary').textContent); $('replySaid').textContent = T.replyDone; }",
  "  catch { getSelection().selectAllChildren($('summary')); }   // copying refused: at least select it",
  "};",
  "",
  "/* ---- events ---- */",
  "const openFiles = list => { if (list.length) begin({ files: [...list] }); };",
  "addEventListener('paste', e => {",
  "  if ($('idle').hidden || sheet || e.target.closest && e.target.closest('input')) return;",
  "  const files = e.clipboardData && [...e.clipboardData.files], t = e.clipboardData && e.clipboardData.getData('text/plain');",
  "  if (t && t.includes('\\n')) { e.preventDefault(); begin({ text: t }); } else if (files && files.length) { e.preventDefault(); openFiles(files); }",
  "});",
  "let wait; $('paste').addEventListener('input', () => { clearTimeout(wait); wait = setTimeout(() => { const t = $('paste').value; if (t.split('\\n').length > 5) begin({ text: t }); }, 700); });",
  "$('file').onchange = async e => { const list = [...e.target.files]; e.target.value = ''; openFiles(list); };",
  "$('also').onchange = e => change({ also: e.target.checked });",
  "addEventListener('dragover', e => e.preventDefault());",
  "addEventListener('drop', e => { e.preventDefault(); if (!sheet) openFiles(e.dataTransfer.files); });",
  "$('sample').onclick = () => begin({ sample: true });",
  "$('col').onchange = e => change({ ...fresh(), zone: state.zone, col: e.target.value });",
  "$('order').onchange = e => change({ order: e.target.value, edges: [] });",
  "$('more').addEventListener('toggle', () => { openParts.more = $('more').open; });",
  "$('lang').onclick = () => {",
  "  const next = lang === 'ar' ? 'en' : 'ar';",
  "  try { localStorage.setItem('clockdoctor-lang', next); } catch {}",
  "  if (sheet || location.hash === '#' + next) speak(next); else location.hash = next;",
  "};",
  "addEventListener('hashchange', () => { if (wanted() !== lang) speak(wanted()); });",
  "",
  "/* ---- as a sidebar in Google Sheets ---- */",
  "let sheetId = null;",
  "function pull() {",
  "  only('working'); $('loaded').hidden = false; $('colBox').hidden = true;",
  "  $('again').disabled = true; $('stage').textContent = T.reading;",
  "  const done = () => { $('again').disabled = false; };",
  "  sheet.run.withSuccessHandler(d => {",
  "    done(); sheetId = d.id; sheetHome = d.zone || ''; view = null;",
  "    let kept = null; try { kept = localStorage.getItem('clockdoctor-lang'); } catch {}",
  "    speak(kept || d.lang);",
  "    begin({ rows: d.rows, name: d.name });",
  "  }).withFailureHandler(() => { done(); $('stage').textContent = T.failed; }).readForSidebar();",
  "}",
  "async function write() {",
  "  const columns = await call('writes');",
  "  $('save').disabled = true; status(T.writing);",
  "  sheet.run.withSuccessHandler(d => status(d.ok ? T.written(d.changed, d.column) : T.moved)).withFailureHandler(() => status(T.failed)).writeColumns({ id: sheetId, changed: view.changed, columns });",
  "}",
  "",
  "speak(wanted());",
  "if (sheet) { document.body.classList.add('sheet'); document.documentElement.dataset.theme = 'light'; pull(); }",
  "else {",
  "  only('idle');",
  "  if (/^https?:$/.test(location.protocol) && 'serviceWorker' in navigator) {",
  "    // Works with no internet after the first visit, and as an app on the Home Screen.",
  "    [['manifest', 'app.webmanifest'], ['apple-touch-icon', 'icons/apple-touch-icon.png']].forEach(([rel, href]) => { const l = el('link'); l.rel = rel; l.href = href; document.head.append(l); });",
  "    navigator.serviceWorker.register('sw.js').catch(() => {});",
  "    // A file shared to the app from Mail or WhatsApp waits here (Android), or comes with the launch (computers).",
  "    if (params.has('shared')) caches.open('clockdoctor-shared').then(async c => {",
  "      const files = [];",
  "      for (const r of await c.keys()) { const x = await c.match(r); files.push(new File([await x.blob()], decodeURIComponent(x.headers.get('x-name') || 'file'))); await c.delete(r); }",
  "      history.replaceState(null, '', location.pathname + location.hash);",
  "      openFiles(files);",
  "    }).catch(() => {});",
  "    if ('launchQueue' in window) launchQueue.setConsumer(async p => { if (p.files && p.files.length) openFiles(await Promise.all(p.files.map(f => f.getFile()))); });",
  "  }",
  "}",
  "}",
  "</script>",
  "</body>",
  "</html>",
  ""
].join("\n");
