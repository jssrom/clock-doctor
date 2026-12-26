'use strict';
const test = require('node:test'), assert = require('node:assert'), fs = require('fs'), path = require('path');
const Clock = require('../clock.js'), { open, toSerial, wallOf, iso } = require('./fake-sheets.js');
const NY = 'America/New_York';
const lines = fs.readFileSync(path.join(__dirname, '../sample/two-systems.csv'), 'utf8').trim().split('\n').map(l => l.split(','));
const dates = (rows, f = 'iso') => rows.map((c, i) => c.map((v, j) => i && j === 1 ? { v: toSerial(v), f } : i && j === 2 ? { v: +v, f: '' } : { v, f: '' }));
const texts = rows => rows.map(c => c.map(v => ({ v, f: '' })));
const local = lines.map((c, i) => i && c[0] === 'Queens' ? [c[0], iso(wallOf(toSerial(c[1])) - 5 * 36e5).slice(0, 16), c[2]] : c);

/** What the sidebar does after "New York" and the button. */
function answer(g, zone = NY, also = false) {
  const d = g.run.readForSidebar(), r = Clock.analyse({ rows: d.rows, delim: '\t' }), read = c => ({ col: c, old: d.rows.map(x => x[c]) });
  const [file] = Clock.repairAll(r, r.blocks.map(() => ({ from: 'utc', zone })), { also });
  return { id: d.id, changed: file.changed, columns: file.columns.map(({ column: c, cells, walls }) => {
    const two = c.date !== undefined, moved = [];
    cells.forEach((x, i) => { if (i !== c.head && x !== (two ? '' : d.rows[i][c.col])) moved.push([i, x, walls[i]]); });
    return { col: c.col, date: two ? c.date : null, watch: [read(c.col), ...(two ? [read(c.date)] : [])], moved, head: c.head, heading: cells[c.head] };
  }) };
}

test('five clean sheets: one line each, no sidebar, and silence after a paste', () => {
  const clean = [
    dates(local), dates(local, 'us'), texts(local),
    dates(local.filter(c => c[0] !== 'Bronx' && c[0] !== 'Queens')),
    dates([local[0], ...local.slice(1).sort((a, b) => a[1] < b[1] ? -1 : 1)])
  ];
  clean.forEach((grid, i) => {
    const g = open(grid);
    g.paste(2, 700);
    assert.deepEqual(g.log.toasts, [], 'sheet ' + (i + 1) + ' must stay silent');
    g.script.checkTheClock();
    assert.deepEqual([g.log.toasts, g.log.sidebars, g.log.writes], [['No part stands out.'], 0, 0], 'sheet ' + (i + 1));
  });
});

test('a bad sheet opens the sidebar, and a paste says so in one line', () => {
  const g = open(dates(lines));
  g.script.checkTheClock();
  assert.deepEqual([g.log.sidebars, g.log.toasts.length, g.log.writes], [1, 0, 0]);
  g.paste(1402, 700);
  assert.match(g.log.toasts[0], /^Rows 1,402 to 2,101 run about \d+ to \d+ hours ahead\. Open the ClockDoctor menu/);
  const a = open(dates(lines), { locale: 'ar' });
  a.paste(1402, 700);
  assert.match(a.log.toasts[0], /^الصفوف 1,402 إلى 2,101 متقدمة/);
  a.script.onOpen();
  assert.deepEqual(a.log.menus, [['ClockDoctor', 'افحص الساعات', 'checkTheClock'], ['ClockDoctor', 'قارن الملفات', 'openSidebar']]);
});

test('typing in a cell never starts a check', () => {
  const g = open(dates(lines));
  g.paste(1500, 1);
  assert.deepEqual(g.log.toasts, []);
});

test('the answer adds one column beside the old one, as real dates', () => {
  const g = open(dates(lines)), before = JSON.stringify(g.grid.map(r => [r[0], r[1], r[2]]));
  const done = g.run.writeColumns(answer(g));
  assert.deepEqual({ ...done }, { ok: true, column: 'C', changed: 700 });
  assert.equal(JSON.stringify(g.grid.map(r => [r[0], r[1], r[3]])), before);
  assert.equal(g.grid[0][2].v, 'Sold at (repaired)');
  g.grid.forEach((r, i) => { if (i) { assert.equal(iso(wallOf(r[2].v)).slice(0, 16), local[i][1]); assert.equal(r[2].f, 'iso'); } });
  // It has been repaired, so neither the menu nor a paste complains again.
  g.script.checkTheClock();
  g.paste(1402, 700);
  assert.deepEqual([g.log.toasts, g.log.sidebars], [['No part stands out.'], 0]);
});

test('times kept as text stay text', () => {
  const g = open(texts(lines));
  g.run.writeColumns(answer(g));
  assert.deepEqual(g.grid[1401][2], { v: '2026-11-02 00:08', f: '@' });
  assert.equal(g.grid[1401][1].v, '2026-11-02 05:08');
});

test('if the sheet changed meanwhile, nothing is written', () => {
  const g = open(dates(lines)), job = answer(g);
  g.grid.splice(10, 1);
  assert.deepEqual({ ...g.run.writeColumns(job) }, { ok: false });
  assert.equal(g.log.writes, 0);
  assert.equal(g.grid[0].length, 3);
});

test('the hour that a clock change skips is read as it is shown', () => {
  // 8 March 2026, 02:30 does not exist in New York, but a UTC export holds it.
  const spring = lines.map(c => c.slice());
  spring[1401][1] = '2026-03-08 02:30';
  for (const f of ['iso', 'us']) {
    const g = open(dates(spring, f));
    assert.equal(g.run.readForSidebar().rows[1401][1], '2026-03-08 02:30:00', f);
    g.run.writeColumns(answer(g));
    assert.equal(iso(wallOf(g.grid[1401][2].v)), '2026-03-07 21:30:00', f);
  }
});

test('a date alone or a time alone is not mistaken for both', () => {
  for (const f of ['date', 'time']) {
    const grid = dates(local, f);
    grid.forEach((r, i) => { if (i) r[1].v = f === 'date' ? Math.floor(r[1].v) : r[1].v % 1; });
    const g = open(grid);
    g.script.checkTheClock();
    assert.match(g.log.toasts[0], /^No date with a time/, f);
  }
});

test('date and time in two columns: the new column holds both, as real dates', () => {
  const split = (rows, d, t) => rows.map((c, i) => i ? [{ v: c[0], f: '' }, d(c[1]), t(c[1])] : [{ v: 'Branch', f: '' }, { v: 'Day', f: '' }, { v: 'In', f: '' }]);
  const g = open(split(lines, x => ({ v: Math.floor(toSerial(x)), f: 'date' }), x => ({ v: toSerial(x) % 1, f: 'time' })));
  g.script.checkTheClock();
  assert.equal(g.log.sidebars, 1);
  const before = JSON.stringify(g.grid.map(r => r.slice(0, 3)));
  assert.deepEqual({ ...g.run.writeColumns(answer(g)) }, { ok: true, column: 'D', changed: 700 });
  assert.equal(JSON.stringify(g.grid.map(r => r.slice(0, 3))), before);
  assert.equal(g.grid[0][3].v, 'In (repaired)');
  g.grid.forEach((r, i) => { if (i) assert.equal(iso(wallOf(r[3].v)).slice(0, 16), local[i][1]); });
  g.script.checkTheClock();
  assert.deepEqual([g.log.toasts, g.log.sidebars], [['No part stands out.'], 1]);
  // The same as text.
  const t = open(split(lines, x => ({ v: x.slice(0, 10), f: '' }), x => ({ v: x.slice(11), f: '' })));
  t.run.writeColumns(answer(t));
  assert.deepEqual(t.grid[1401][3], { v: '2026-11-02 00:08', f: '@' });
});

test('a sheet sorted by time is repaired too, and then stays silent', () => {
  const rows = [lines[0], ...lines.slice(1).sort((a, b) => a[1] < b[1] ? -1 : 1)], g = open(dates(rows));
  g.paste(2, 3500);
  assert.match(g.log.toasts[0], /^The 700 rows with Branch: Queens run about/);
  assert.equal(g.run.writeColumns(answer(g)).changed, 700);
  g.grid.forEach((r, i) => { if (i) assert.equal(r[2].v === r[1].v, r[0].v !== 'Queens'); });
  g.paste(2, 3500);
  assert.equal(g.log.toasts.length, 1);
});

test('time in and time out are repaired together, each beside its own column', () => {
  const later = t => iso(wallOf(toSerial(t)) + 8 * 36e5), cell = (v, f) => ({ v, f });
  const rows = [['Branch', 'Day', 'In', 'Out'].map(v => cell(v, '')), ...lines.slice(1).map(c => { const a = toSerial(c[1]), b = toSerial(later(c[1])); return [cell(c[0], ''), cell(Math.floor(a), 'date'), cell(a % 1, 'time'), cell(b % 1, 'time')]; })];
  const g = open(rows), before = JSON.stringify(g.grid);
  assert.deepEqual(g.run.writeColumns(answer(g, NY, true)), { ok: true, column: 'D, F', changed: 700 });
  assert.deepEqual(g.grid[0].map(c => c.v), ['Branch', 'Day', 'In', 'In (repaired)', 'Out', 'Out (repaired)']);
  assert.equal(JSON.stringify(g.grid.map(r => [r[0], r[1], r[2], r[4]])), before);
  g.grid.forEach((r, i) => {
    if (!i) return;
    assert.equal(iso(wallOf(r[3].v)).slice(0, 16), local[i][1]);
    assert.equal(iso(wallOf(r[5].v)).slice(0, 16), later(local[i][1]).slice(0, 16));
  });
});

test('the menu may show a weak sign, but the quiet check never does', () => {
  const move = (t, h) => iso(wallOf(toSerial(t)) + h * 36e5).slice(0, 16);
  let weak = 0;
  for (const share of [90, 80, 70, 60, 50]) {
    const rows = local.map((c, i) => i && c[0] === 'Queens' && i * 7 % 100 < share ? [c[0], move(c[1], 5), c[2]] : c), g = open(dates(rows));
    g.paste(2, 700);
    const quiet = !g.log.toasts.length;
    g.script.checkTheClock();
    if (quiet && g.log.sidebars) weak++;
  }
  assert.ok(weak > 0);
});

test('marks that disagree are said after a paste, until they are repaired', () => {
  const mixed = local.map((c, i) => i && c[0] === 'Queens' ? [c[0], lines[i][1] + ' UTC', c[2]] : c), g = open(texts(mixed));
  g.paste(1402, 700);
  assert.match(g.log.toasts[0], /^Some rows name their own zone\. Open the ClockDoctor menu/);
  g.script.checkTheClock();
  assert.equal(g.log.sidebars, 1);
  const d = g.run.readForSidebar(), r = Clock.analyse({ rows: d.rows, delim: '\t' }), [file] = Clock.repairAll(r, [], { marks: NY, tag: 'repaired, New York' });
  const { column: c, cells, walls } = file.columns[0], moved = [];
  cells.forEach((x, i) => { if (i !== c.head && x !== d.rows[i][c.col]) moved.push([i, x, walls[i]]); });
  const done = g.run.writeColumns({ id: d.id, changed: file.changed, columns: [{ col: c.col, date: null, watch: [{ col: c.col, old: d.rows.map(x => x[c.col]) }], moved, head: c.head, heading: cells[c.head] }] });
  assert.deepEqual({ ...done }, { ok: true, column: 'C', changed: 700 });
  assert.equal(g.grid[0][2].v, 'Sold at (repaired, New York)');
  g.grid.forEach((x, i) => { if (i) assert.equal(x[2].v, local[i][1]); });
  g.log.toasts.length = 0;
  g.paste(1402, 700);
  g.script.checkTheClock();
  assert.deepEqual([g.log.toasts, g.log.sidebars], [['No part stands out.'], 1]);
  // Every row in UTC is no mix: one line from the menu, silence after a paste.
  const all = open(texts(local.map((x, i) => i ? [x[0], x[1] + 'Z', x[2]] : x)));
  all.paste(2, 700);
  all.script.checkTheClock();
  assert.match(all.log.toasts.join('|'), /^These times already say their zone\.[^|]*$/);
});

test('the formula answers in one cell', () => {
  const g = open(dates(lines)), seen = r => g.script.CHECKCLOCK(r), all = g.sheet.getDataRange().getValues();
  assert.match(seen(all), /^Rows 1,402 to 2,101 run about \d to \d hours ahead\.$/);
  assert.match(seen(all.map(r => [r[1]]).concat(Array(300).fill(['']))), /^Rows 1,40\d to 2,1\d\d run|^A weak sign/);   // a whole column, empty below
  assert.equal(seen(open(dates(local)).sheet.getDataRange().getValues()), 'No part stands out.');
  assert.equal(seen([['a'], ['b']]), 'No date with a time was found.');
  assert.equal(seen('x'), 'Too few rows to tell.');
});

test('the weekly check writes only when something is off, only to the person, and can be stopped', () => {
  const fs = require('fs'), path = require('path'), vm = require('vm'), code = fs.readFileSync(path.join(__dirname, '../addon/Weekly.gs'), 'utf8');
  const start = grid => {
    const g = open(grid), mail = [], triggers = [];
    g.script.MailApp = { sendEmail: (...a) => mail.push(a) };
    g.script.Session.getEffectiveUser = () => ({ getEmail: () => 'me@example.com' });
    const timer = name => { const t = { getHandlerFunction: () => name, timeBased: () => t, onWeekDay: () => t, atHour: () => t, create: () => triggers.push(t) }; return t; };
    g.script.ScriptApp = { WeekDay: { MONDAY: 1 }, newTrigger: timer, getProjectTriggers: () => triggers.slice(), deleteTrigger: t => triggers.splice(triggers.indexOf(t), 1) };
    vm.runInContext(code, g.script);
    return { g, mail, triggers };
  };
  const bad = start(dates(lines));
  bad.g.script.startWeeklyCheck(); bad.g.script.startWeeklyCheck();
  assert.equal(bad.triggers.length, 1);
  bad.g.script.weeklyCheck();
  assert.deepEqual([bad.mail.length, bad.mail[0][0]], [1, 'me@example.com']);
  assert.match(bad.mail[0][2], /^Sales: Rows 1,402 to 2,101 run about/);
  bad.g.script.stopWeeklyCheck();
  assert.equal(bad.triggers.length, 0);
  const good = start(dates(local));
  good.g.script.weeklyCheck();
  assert.equal(good.mail.length, 0);
  assert.doesNotMatch(fs.readFileSync(path.join(__dirname, '../addon/Code.gs'), 'utf8'), /MailApp|ScriptApp/, 'the add-on itself asks for no more than one spreadsheet');
});

test('installing is one file, limited to one spreadsheet, with the page inside', () => {
  const code = fs.readFileSync(path.join(__dirname, '../addon/Code.gs'), 'utf8');
  assert.match(code.slice(0, 120), /^\/\*\*[^]*@OnlyCurrentDoc[^]*\*\//);
  const g = open(dates(lines));
  g.script.checkTheClock();
  assert.match(g.log.html, /^<!DOCTYPE html>/);
  assert.match(g.log.html, /readForSidebar\(\)/);
  assert.ok(g.log.html.includes(fs.readFileSync(path.join(__dirname, '../clock.js'), 'utf8').trim()), 'the engine arrives intact');
  assert.ok(Math.max(...code.split('\n').map(l => l.length)) < 2000);
});
