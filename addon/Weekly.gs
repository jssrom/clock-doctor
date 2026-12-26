/**
 * Optional: a check every Monday, and one email to yourself only when something is off.
 *
 * It is kept apart from Code.gs because it needs two more permissions: to send email as you, and
 * to run while you are away. Without this file the add-on never asks for them.
 *
 *   1. In Extensions > Apps Script, press + beside Files, choose Script, and paste this in.
 *   2. Choose startWeeklyCheck in the bar at the top and press Run. Google asks for permission once.
 *   3. To stop, run stopWeeklyCheck in the same way.
 */

/* global Clock, SpreadsheetApp, ScriptApp, MailApp, Session, readRows, hoursAhead, alreadyRepaired, inOneLine, words */

function startWeeklyCheck() {
  stopWeeklyCheck();
  ScriptApp.newTrigger('weeklyCheck').timeBased().onWeekDay(ScriptApp.WeekDay.MONDAY).atHour(7).create();
}
function stopWeeklyCheck() {
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'weeklyCheck') ScriptApp.deleteTrigger(t); });
}

/** Looks at every sheet. A weak sign is not worth an email: the menu shows it. */
function weeklyCheck() {
  var book = SpreadsheetApp.getActive(), T = words(), found = [];
  book.getSheets().forEach(function (sheet) {
    if (sheet.getLastRow() < 2) return;
    var rows = readRows(sheet), result = Clock.analyse({ rows: rows, delim: '\t' });
    var firm = result.blocks.some(function (b) { return b.firm && !alreadyRepaired(rows, result, result.at.slice(b.from, b.to)); });
    var mixed = result.marks && result.marks.mixed && !alreadyRepaired(rows, result, result.marks.list);
    if (firm || mixed) found.push(sheet.getName() + ': ' + (firm ? inOneLine(result, T) : T[result.marks.plain ? 'marks' : 'zoned'](0, 0, result.marks)[0]));
  });
  if (!found.length) return;
  MailApp.sendEmail(Session.getEffectiveUser().getEmail(), 'ClockDoctor: ' + book.getName(), found.join('\n') + '\n\n' + T.openMenu + '\n' + book.getUrl());
}
