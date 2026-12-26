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
