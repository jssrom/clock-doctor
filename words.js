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
