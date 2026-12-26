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
