'use strict';
const test = require('node:test'), assert = require('node:assert'), fs = require('fs'), path = require('path');
const Clock = require('../clock.js');
const sample = fs.readFileSync(path.join(__dirname, '../sample/two-systems.csv'), 'utf8');
const NY = 'America/New_York';

/** The sample's times, rewritten in another style. */
function restyle(write) {
  return sample.trim().split('\n').map((l, i) => {
    const c = l.split(',');
    if (i) c[1] = write(...c[1].match(/\d+/g).map(Number));
    return c.join('\t');
  }).join('\n');
}
const p2 = n => String(n).padStart(2, '0');

test('the worked example: rows 1,402 to 2,101 are UTC, 700 rows change', () => {
  const r = Clock.analyse(Clock.readTable(sample));
  assert.equal(r.blocks.length, 1);
  const b = r.blocks[0];
  assert.deepEqual([b.first, b.last, b.label, b.seen], [1402, 2101, 'Branch: Queens', true]);
  const g = Clock.range(b);
  assert.ok(g.side === 'ahead' && g.lo <= 5 && g.hi >= 5);
  assert.equal(Clock.utcFit(r, b, NY).fits, 'block');
  const f = Clock.repair(r, [{ from: 'utc', zone: NY }]);
  assert.equal(f.changed, 700);
  assert.equal(f.cells[0], 'Sold at (repaired)');
  assert.equal(r.table.rows[1401][1], '2026-11-02 05:08');
  assert.equal(f.cells[1401], '2026-11-02 00:08');
  assert.equal(f.cells[1400], r.table.rows[1400][1]);
});

test('nothing changes without an answer', () => {
  const r = Clock.analyse(Clock.readTable(sample)), f = Clock.repair(r, [null]);
  assert.equal(f.changed, 0);
  assert.deepEqual(f.cells.slice(1), r.table.rows.slice(1).map(x => x[1]));
});

test('a wrong city is not repaired as if the block were UTC', () => {
  const r = Clock.analyse(Clock.readTable(sample)), b = r.blocks[0];
  assert.equal(Clock.utcFit(r, b, 'Asia/Tokyo').fits, null);
  assert.equal(Clock.utcFit(r, b, 'Europe/London').fits, null);
  assert.notEqual(Clock.utcFit(r, b, 'Asia/Muscat').fits, 'block');
});

test('the same table without the odd branch is clean', () => {
  const clean = sample.split('\n').filter(l => !l.startsWith('Queens')).join('\n');
  assert.equal(Clock.analyse(Clock.readTable(clean)).verdict, 'ok');
});

test('when most rows are UTC, the other side is named', () => {
  const move = (text, h) => new Date(Date.parse(text.replace(' ', 'T') + 'Z') + h * 36e5).toISOString().slice(0, 16).replace('T', ' ');
  const old = sample.trim().split('\n').map(l => l.split(','));
  // Queens goes back to New York time and every other branch becomes UTC.
  const flip = old.map((c, i) => i ? [c[0], move(c[1], c[0] === 'Queens' ? -5 : 5), c[2]] : c);
  const r = Clock.analyse(Clock.readTable(flip.map(c => c.join(',')).join('\n'))), b = r.blocks[0];
  assert.equal(Clock.range(b).side, 'behind');
  assert.equal(Clock.utcFit(r, b, NY).fits, 'rest');
  const f = Clock.repair(r, [{ from: 'utc', zone: NY, side: 'rest' }]);
  assert.equal(f.changed, 2800);
  assert.equal(f.cells[1], old[1][1]);
  assert.equal(f.cells[1401], flip[1401][1]);
});

test('two odd parts are found apart, and one answer repairs both', () => {
  const move = (text, h) => new Date(Date.parse(text.replace(' ', 'T') + 'Z') + h * 36e5).toISOString().slice(0, 16).replace('T', ' ');
  const old = sample.trim().split('\n').map(l => l.split(','));
  const two = old.map((c, i) => i && c[0] === 'Staten Island' ? [c[0], move(c[1], 5), c[2]] : c);
  const r = Clock.analyse(Clock.readTable(two.map(c => c.join(',')).join('\n')));
  assert.deepEqual(r.blocks.map(b => b.label), ['Branch: Queens', 'Branch: Staten Island']);
  const f = Clock.repair(r, r.blocks.map(b => { assert.equal(Clock.utcFit(r, b, NY).fits, 'block'); return { from: 'utc', zone: NY }; }));
  assert.equal(f.changed, 1400);
  assert.equal(f.cells[3500], old[3500][1]);
});

const sorted = rows => [rows[0], ...rows.slice(1).sort((a, b) => a[1] < b[1] ? -1 : 1)];

test('sorted by time after pasting: the odd branch is still found, and repaired', () => {
  const rows = sorted(sample.trim().split('\n').map(l => l.split(',')));
  const r = Clock.analyse({ rows, delim: ',' }), b = r.blocks[0];
  assert.equal(r.blocks.length, 1);
  assert.deepEqual([b.label, b.rows, b.scattered], ['Branch: Queens', 700, true]);
  assert.equal(Clock.utcFit(r, b, NY).fits, 'block');
  const f = Clock.repair(r, [{ from: 'utc', zone: NY }]);
  assert.equal(f.changed, 700);
  rows.forEach((c, i) => { if (i) assert.equal(f.cells[i] === c[1], c[0] !== 'Queens', 'row ' + (i + 1)); });
});

test('sorted with no column that names the file: it admits what it cannot see', () => {
  const rows = sorted(sample.trim().split('\n').map(l => l.split(','))).map(c => [c[1]]);
  const r = Clock.analyse({ rows, delim: ',' });
  assert.deepEqual([r.verdict, r.alone], ['ok', true]);
});

test('a column that follows the hour is not a wrong clock', () => {
  const clean = sample.trim().split('\n').map(l => l.split(',')).filter(c => c[0] !== 'Queens');
  const names = { shift: h => h < 6 || h >= 22 ? 'night' : h < 14 ? 'early' : 'late', half: h => h < 12 ? 'AM' : 'PM', meal: h => h < 11 ? 'breakfast' : h < 16 ? 'lunch' : 'dinner' };
  for (const [k, f] of Object.entries(names)) {
    const rows = sorted(clean.map((c, i) => [i ? f(+c[1].slice(11, 13)) : k, c[1]]));
    assert.equal(Clock.analyse({ rows, delim: ',' }).blocks.length, 0, k);
  }
});

test('date and time in two columns are read as one', () => {
  const rows = sample.trim().split('\n').map((l, i) => { const [b, t] = l.split(','); return i ? [t.slice(8, 10) + '/' + t.slice(5, 7) + '/2026', b, t.slice(11)] : ['Date', 'Branch', 'Check in']; });
  const r = Clock.analyse({ rows, delim: ',' }), b = r.blocks[0];
  assert.deepEqual([b.first, b.last, b.label, r.column.id], [1402, 2101, 'Branch: Queens', '0+2']);
  const f = Clock.repair(r, [{ from: 'utc', zone: NY }]);
  assert.deepEqual([f.cells[0], f.cells[1], f.cells[1401], f.changed], ['Check in (repaired)', '02/11/2026 08:07', '02/11/2026 00:08', 700]);
  const back = Clock.readTable(Clock.toCSV(r, f.cells)).rows;
  assert.deepEqual(back[1401], ['02/11/2026', 'Queens', rows[1401][2], '02/11/2026 00:08']);
});

test('check in and check out share one date, and either can be chosen', () => {
  const rows = [['Name', 'Date', 'In', 'Out']];
  for (let i = 0; i < 400; i++) rows.push(['P' + i % 20, '2026-11-' + p2(1 + i % 28), p2(7 + i % 3) + ':' + p2(i % 60), p2(16 + i % 3) + ':' + p2(i % 60)]);
  const r = Clock.analyse({ rows, delim: ',' });
  assert.deepEqual(r.columns.map(c => [c.id, c.name]), [['1+2', 'In'], ['1+3', 'Out']]);
  assert.equal(Clock.analyse({ rows, delim: ',' }, { col: '1+3' }).column.name, 'Out');
});

test('Arabic month names from every region are read, and written back the same way', () => {
  const say = (oct, nov, dec, tail = '') => (y, m, d, h, i) => `${d} ${[oct, nov, dec][m - 10]}${tail} ${y} ${h % 12 || 12}:${p2(i)} ${h < 12 ? 'ص' : 'م'}`;
  const styles = {
    gulf: say('أكتوبر', 'نوفمبر', 'ديسمبر'), plain: say('اكتوبر', 'نوفمبر', 'ديسمبر'), comma: say('أكتوبر', 'نوفمبر', 'ديسمبر', '،'),
    levant: say('تشرين الأول', 'تشرين الثاني', 'كانون الأول'), morocco: say('أكتوبر', 'نونبر', 'دجنبر')
  };
  for (const [name, write] of Object.entries(styles)) {
    const text = restyle(write).split('\n');
    // Make one UTC row fall just after midnight on the first, so that its repair changes the month.
    text[1401] = 'Queens\t' + write(2026, 11, 1, 2, 30) + '\t1';
    text[1] = 'Bronx\t' + write(2026, 10, 31, 9, 5) + '\t1';   // shows how this person spells October
    const r = Clock.analyse(Clock.readTable(text.join('\n')));
    assert.deepEqual([r.blocks.length, r.blocks[0].first, r.unread], [1, 1402, 0], name);
    const f = Clock.repair(r, [{ from: 'utc', zone: NY }]);
    assert.equal(f.cells[1401], write(2026, 10, 31, 22, 30), name);
    assert.equal(f.cells[1402], write(2026, 11, 2, 9, 14), name);
  }
});

test('a shift that ends after midnight keeps the right day', () => {
  // 20 people from 16:00 to 23:30 in New York. In UTC that is 21:00 to 04:30 the next day.
  const rows = [['Office', 'Date', 'In', 'Out']], truth = [];
  const add = (office, wallIn, wallOut, shift) => {
    const a = iso(wallIn + shift), b = iso(wallOut + shift);
    rows.push([office, a.slice(0, 10), a.slice(11, 16), b.slice(11, 16)]); truth.push(iso(wallOut).slice(0, 16));
  };
  const iso = w => new Date(w).toISOString().slice(0, 19).replace('T', ' ');
  for (const [office, shift] of [['A', 0], ['B', 0], ['C', 5 * 36e5]]) {
    for (let d = 2; d < 28; d++) for (let p = 0; p < 20; p++) {
      const start = Date.UTC(2026, 10, d, 16, (p * 7 + d * 3) % 50 - 10);
      add(office, start, start + (450 + (p * 13 + d) % 40) * 6e4, shift);
    }
  }
  const r = Clock.analyse({ rows, delim: ',' }, { col: '1+3' }), b = r.blocks[0];
  assert.deepEqual([r.blocks.length, b.label], [1, 'Office: C']);
  assert.ok(r.column.late >= 500);
  const f = Clock.repair(r, [{ from: 'utc', zone: NY }]);
  assert.deepEqual(f.cells.slice(1), truth);
});

test('columns in another order are not taken for night shifts', () => {
  const rows = [['Date', 'Planned end', 'In']];
  for (let i = 0; i < 400; i++) rows.push(['2026-11-' + p2(1 + i % 28), '17:00', p2(7 + i % 3) + ':' + p2(i % 60)]);
  assert.equal(Clock.analyse({ rows, delim: ',' }, { col: '0+2' }).column.late, 0);
});

test('knowing the city adds a weak sign, never a firm one', () => {
  // Queens 4 hours behind, but blurred: half its rows are spread over the busy hours.
  const move = (t, h) => new Date(Date.parse(t.replace(' ', 'T') + 'Z') + h * 36e5).toISOString().slice(0, 16).replace('T', ' ');
  const text = share => sample.trim().split('\n').map((l, i) => { const c = l.split(','); if (i && c[0] === 'Queens') c[1] = move(c[1], -5 + (i * 7 % 100 < share ? -4 : 0)); return c.join(','); }).join('\n');
  let seen = 0;
  for (const share of [100, 90, 80, 70, 60, 50]) {
    const t = Clock.readTable(text(share)), without = Clock.analyse(t), known = Clock.analyse(t, { city: 'Asia/Muscat' });
    if (without.blocks.length) { assert.equal(!!known.unsure, false); continue; }
    if (known.blocks.length) { seen++; assert.equal(known.unsure, true); assert.equal(known.blocks[0].label, 'Branch: Queens'); }
  }
  assert.ok(seen > 0, 'the hint must find something that was missed');
  assert.equal(Clock.analyse(Clock.readTable(text(0)), { city: 'Asia/Muscat' }).verdict, 'ok');
});

test('files can be compared and chosen by hand, down to one hour', () => {
  const rows = [['Shop', 'Time']];
  for (const [shop, open] of [['A', 9], ['B', 8], ['C', 9]]) for (let i = 0; i < 400; i++) rows.push([shop, `2026-11-${p2(1 + i % 28)} ${p2(open + i * 5 % 12)}:${p2(i * 7 % 60)}`].map(String));
  for (const order of ['stacked', 'mixed']) {
    const t = order === 'stacked' ? rows : sorted(rows), r = Clock.analyse({ rows: t, delim: ',' }), list = r.files.list;
    assert.equal(r.verdict, 'ok', order);
    assert.deepEqual(list.map(f => [f.label, f.rows]).sort(), [['Shop: A', 400], ['Shop: B', 400], ['Shop: C', 400]], order);
    const b = list.findIndex(f => f.label === 'Shop: B'), a = list.findIndex(f => f.label === 'Shop: A');
    assert.equal(list[a].start - list[b].start, 60, order);
    const f = Clock.repair(Clock.choose(r, b), [{ hours: -1 }]);
    assert.equal(f.changed, 400, order);
    t.forEach((c, i) => { if (i) assert.equal(+f.cells[i].slice(11, 13) - +c[1].slice(11, 13), c[0] === 'B' ? 1 : 0); });
    assert.equal(r.verdict, 'ok', 'the first result is left as it was');
  }
});

test('many files: every bad part is reported, not just the first few', () => {
  const old = sample.trim().split('\n').map(l => l.split(',')), rows = [old[0]];
  for (let i = 0; i < 10; i++) old.slice(1).forEach(c => rows.push([c[0] + ' ' + i, c[1], c[2]]));
  const r = Clock.analyse({ rows, delim: ',' });
  assert.deepEqual(r.blocks.map(b => b.first), [0, 1, 2, 3, 4, 5, 6, 7, 8, 9].map(i => 1402 + i * 3500));
  assert.ok(r.blocks.every(b => b.rows === 700 && b.seen));
});

test('with no border to see, the edges are a guess that can be corrected', () => {
  // One column in time order, so nothing but the rhythm marks the UTC run.
  const local = sample.trim().split('\n').slice(1).map(l => l.split(',')).filter(c => c[0] !== 'Queens').map(c => c[1]).sort();
  const wrong = local.map((t, i) => i >= 900 && i < 1600 ? new Date(Date.parse(t.replace(' ', 'T') + 'Z') + 5 * 36e5).toISOString().slice(0, 16).replace('T', ' ') : t);
  const r = Clock.analyse(Clock.readTable('Time\n' + wrong.join('\n'))), b = r.blocks[0];
  assert.equal(r.blocks.length, 1);
  assert.ok(Math.abs(b.first - 902) < 60 && Math.abs(b.last - 1601) < 60, b.first + '-' + b.last);
  assert.ok(Clock.setEdges(r, b, 902, 1601));
  assert.deepEqual(Clock.repair(r, [{ from: 'utc', zone: NY }]).cells.slice(1), local);
});

test('times are written back in the style they came in', () => {
  const styles = {
    us: (y, m, d, h, i) => `${m}/${d}/${y} ${h % 12 || 12}:${p2(i)} ${h < 12 ? 'AM' : 'PM'}`,
    eu: (y, m, d, h, i) => `${p2(d)}.${p2(m)}.${y} ${p2(h)}:${p2(i)}:00`,
    iso: (y, m, d, h, i) => `${y}-${p2(m)}-${p2(d)}T${p2(h)}:${p2(i)}:07.250`,
    words: (y, m, d, h, i) => `${['October', 'November', 'December'][m - 10]} ${d}, ${y}, ${h % 12 || 12}:${p2(i)} ${h < 12 ? 'am' : 'pm'}`,
    arabic: (y, m, d, h, i) => `${p2(d)}/${p2(m)}/${y} ${p2(h % 12 || 12)}:${p2(i)} ${h < 12 ? 'ص' : 'م'}`.replace(/\d/g, c => String.fromCharCode(0x660 + +c))
  };
  for (const [name, write] of Object.entries(styles)) {
    const r = Clock.analyse(Clock.readTable(restyle(write)));
    assert.equal(r.blocks.length, 1, name);
    const f = Clock.repair(r, [{ from: 'utc', zone: NY }]);
    assert.equal(f.cells[1401], write(2026, 11, 2, 0, 8), name);
    assert.equal(f.cells[1402], write(2026, 11, 2, 9, 14), name);
  }
});

test('a repair can cross midnight, a month and a clock change', () => {
  const near = (zone, utc) => Clock.offsetAt(zone, Date.parse(utc));
  assert.equal(near(NY, '2026-11-01T05:59:00Z'), -240);
  assert.equal(near(NY, '2026-11-01T06:00:00Z'), -300);
  assert.equal(near('Asia/Kolkata', '2026-11-01T06:00:00Z'), 330);
  const r = Clock.analyse(Clock.readTable(sample));
  r.column.wall[1401] = Date.UTC(2026, 10, 1, 2, 30);
  assert.equal(Clock.repair(r, [{ from: 'utc', zone: NY }]).cells[1401], '2026-10-31 22:30');
});

test('day or month first is settled by the data, or reported as unsure', () => {
  const us = Clock.analyse(Clock.readTable(restyle((y, m, d, h, i) => `${m}/${d}/${y} ${h}:${p2(i)}`)));
  assert.deepEqual([us.column.order, us.column.orderUnsure], ['mdy', false]);
  const early = Clock.analyse(Clock.readTable(restyle((y, m, d, h, i) => `${p2(1 + d % 12)}/${m}/${y} ${h}:${p2(i)}`)));
  assert.equal(early.column.orderUnsure, true);
});

test('it says when it cannot judge', () => {
  const head = sample.split('\n');
  assert.equal(Clock.analyse(Clock.readTable(head.slice(0, 200).join('\n'))).verdict, 'few');
  const none = Clock.analyse(Clock.readTable('a,b\n1,2\n3,4'));
  assert.deepEqual([none.verdict, none.table.rows.length], ['notime', 3]);
  const zoned = restyle((y, m, d, h, i) => `${y}-${m}-${p2(d)}T${p2(h)}:${p2(i)}:00Z`);
  assert.equal(Clock.analyse(Clock.readTable(zoned)).verdict, 'zoned');
  let n = 0;
  const flat = restyle((y, m, d, h, i) => { n++; return `${y}-${m}-${p2(d)} ${p2(n * 7 % 24)}:${p2(i)}`; });
  assert.equal(Clock.analyse(Clock.readTable(flat)).verdict, 'flat');
});

test('one pasted column, quotes, semicolons and line breaks survive', () => {
  const one = sample.trim().split('\n').map(l => l.split(',')[1]).join('\r\n') + '\r\n';
  const r = Clock.analyse(Clock.readTable(one));
  assert.deepEqual([r.table.delim, r.table.rows.length, r.blocks[0].first, r.blocks[0].last], [null, 3501, 1402, 2101]);
  const t = Clock.readTable('a;"b;""x""\ny";c\n1;2;3\n');
  assert.deepEqual(t.rows, [['a', 'b;"x"\ny', 'c'], ['1', '2', '3']]);
});

test('the CSV keeps every old cell and adds one column beside the time', () => {
  const r = Clock.analyse(Clock.readTable(sample)), f = Clock.repair(r, [{ from: 'utc', zone: NY }]);
  const back = Clock.readTable(Clock.toCSV(r, f.cells)).rows;
  assert.equal(back.length, r.table.rows.length);
  back.forEach((row, i) => { assert.equal(row[2], f.cells[i]); row.splice(2, 1); assert.deepEqual(row, r.table.rows[i]); });
});

test('times at exactly 00:00 are treated as "no time given"', () => {
  let n = 0;
  const r = Clock.analyse(Clock.readTable(restyle((y, m, d, h, i) => n++ % 5 ? `${y}-${m}-${p2(d)} ${p2(h)}:${p2(i)}` : `${y}-${m}-${p2(d)} 00:00`)));
  assert.ok(r.blank >= 700);
  const f = Clock.repair(r, r.blocks.map(() => ({ from: 'utc', zone: NY })));
  r.table.rows.forEach((row, i) => { if (/ 00:00$/.test(row[1])) assert.equal(f.cells[i], row[1]); });
});

test('the page says everything in both languages', () => {
  const W = require('../words.js'), page = fs.readFileSync(path.join(__dirname, '../shell.html'), 'utf8');
  assert.deepEqual(Object.keys(W.ar).sort(), Object.keys(W.en).sort());
  Object.keys(W.en).forEach(k => assert.equal(typeof W.ar[k], typeof W.en[k], k));
  const used = [...page.matchAll(/data-t="(\w+)"|\bT\.(\w+)/g)].map(m => m[1] || m[2]);
  used.forEach(k => assert.ok(k in W.en, k));
  assert.equal(W.ar.repaired(700).slice(0, 12), 'صُحّح 700 صف');
  assert.equal(W.ar.headline(2, 9, { lo: 3, hi: 12, side: 'ahead' }), 'الصفوف 2 إلى 9 متقدمة من 3 إلى 12 ساعة تقريبًا.');
  assert.equal(W.ar.ownChoice(-2), 'متأخرة ساعتين');
  assert.equal(W.ar.ownChoice(5.5), 'متقدمة 5 ساعات و30 دقيقة');
});

test('the Arabic sample gives the same answer', () => {
  const W = require('../words.js');
  const r = Clock.analyse(Clock.readTable(W.sample(sample, 'ar')));
  assert.deepEqual([r.blocks[0].first, r.blocks[0].last, r.blocks[0].label], [1402, 2101, 'الفرع: كوينز']);
  const f = Clock.repair(r, [{ from: 'utc', zone: NY }], W.ar.tag);
  assert.deepEqual([f.changed, f.cells[0]], [700, 'وقت البيع (مصحَّح)']);
});

/* ---------- several files ---------- */

const move = (t, h) => new Date(Date.parse(t.replace(' ', 'T') + 'Z') + h * 36e5).toISOString().slice(0, 16).replace('T', ' ');
const branch = name => sample.trim().split('\n').map(l => l.split(',')).filter(c => c[0] === name);

test('two files with different columns and date styles are compared as they are', () => {
  const us = t => { const [y, m, d, h, i] = t.match(/\d+/g).map(Number); return `${m}/${d}/${y} ${h % 12 || 12}:${p2(i)} ${h < 12 ? 'AM' : 'PM'}`; };
  const shop = { name: 'shop.csv', delim: ',', rows: [['Sold at', 'Amount'], ...branch('Bronx').map(c => [us(c[1]), c[2]])] };
  const web = { name: 'web.csv', delim: ';', rows: [['Orders'], ['id', 'total', 'created'], ...branch('Queens').map((c, i) => [String(i), c[2], c[1]])] };
  const other = { name: 'notes.txt', delim: null, rows: [['hello']] };
  const t = Clock.joinFiles([shop, web, other]), r = Clock.analyse(t);
  assert.deepEqual([t.skipped, t.rows.length, r.blocks.length], [['notes.txt'], 1401, 1]);
  // Equal halves: either may be named, and the city settles which one is UTC.
  const fit = Clock.utcFit(r, r.blocks[0], NY).fits, isWeb = t.index[r.at[r.blocks[0].from]][0] === 1;
  assert.equal(fit, isWeb ? 'block' : 'rest');
  const out = Clock.repairAll(r, [{ from: 'utc', zone: NY, side: fit }]);
  assert.deepEqual(out.map(o => [o.name, o.changed]), [['web.csv', 700]]);
  const back = Clock.readTable(Clock.csvOf(out[0]));
  assert.deepEqual(back.rows.slice(0, 3), [['Orders', '', '', ''], ['id', 'total', 'created', 'created (repaired)'], ['0', '13.53', '2026-11-02 05:08', '2026-11-02 00:08']]);
});

test('files with the same columns can hold a wrong branch inside one of them', () => {
  const head = ['Branch', 'Sold at', 'Amount'];
  const a = { name: 'a.xlsx', delim: ',', rows: [head, ...branch('Bronx'), ...branch('Brooklyn')] }, b = { name: 'b.xlsx', delim: ',', rows: [head, ...branch('Manhattan'), ...branch('Queens'), ...branch('Staten Island')] };
  const t = Clock.joinFiles([a, b]), r = Clock.analyse(t);
  assert.equal(r.blocks.length, 1);
  assert.deepEqual([t.index[r.at[r.blocks[0].from]], t.index[r.at[r.blocks[0].to - 1]]], [[1, 701], [1, 1400]]);
  const out = Clock.repairAll(r, [{ from: 'utc', zone: NY }]);
  assert.deepEqual([out.length, out[0].name, out[0].changed, out[0].columns[0].cells[701]], [1, 'b.xlsx', 700, '2026-11-02 00:08']);
});

test('the other time columns of the same rows can be repaired with them', () => {
  const rows = sample.trim().split('\n').map((l, i) => { const c = l.split(','); return i ? [c[0], c[1], 'x', move(c[1], 8)] : ['Branch', 'In', 'Note', 'Out']; });
  const r = Clock.analyse({ rows, delim: ',' });
  assert.deepEqual(Clock.otherTimes(r), ['Out']);
  const choice = [{ from: 'utc', zone: NY }];
  assert.equal(Clock.repairAll(r, choice)[0].columns.length, 1);
  const [file] = Clock.repairAll(r, choice, { also: true });
  const back = Clock.readTable(Clock.csvOf(file)).rows;
  assert.deepEqual(back[0], ['Branch', 'In', 'In (repaired)', 'Note', 'Out', 'Out (repaired)']);
  assert.deepEqual(back[1401], ['Queens', '2026-11-02 05:08', '2026-11-02 00:08', 'x', '2026-11-02 13:08', '2026-11-02 08:08']);
  assert.deepEqual(back[1], ['Bronx', '2026-11-02 08:07', '2026-11-02 08:07', 'x', '2026-11-02 16:07', '2026-11-02 16:07']);
});

test('the name of the weekday moves with the date', () => {
  const D = ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'], A = ['الأحد', 'الاثنين', 'الثلاثاء', 'الأربعاء', 'الخميس', 'الجمعة', 'السبت'];
  const day = (y, m, d) => new Date(Date.UTC(y, m - 1, d)).getUTCDay();
  const styles = {
    short: (y, m, d, h, i) => `${D[day(y, m, d)].slice(0, 3)} ${d} ${['Oct', 'Nov'][m - 10]} ${y} ${p2(h)}:${p2(i)}`,
    long: (y, m, d, h, i) => `${D[day(y, m, d)]}, ${['October', 'November'][m - 10]} ${d}, ${y} ${h % 12 || 12}:${p2(i)} ${h < 12 ? 'AM' : 'PM'}`,
    arabic: (y, m, d, h, i) => `${A[day(y, m, d)]}، ${d} ${['أكتوبر', 'نوفمبر'][m - 10]} ${y} ${p2(h)}:${p2(i)}`
  };
  for (const [name, write] of Object.entries(styles)) {
    const text = restyle(write).split('\n');
    text[1401] = 'Queens\t' + write(2026, 11, 1, 2, 30) + '\t1';
    const r = Clock.analyse(Clock.readTable(text.join('\n'))), f = Clock.repair(r, [{ from: 'utc', zone: NY }]);
    assert.deepEqual([f.changed, f.cells[1401]], [700, write(2026, 10, 31, 22, 30)], name);
  }
});

/* A busy city: thousands of rows a day, commuters on weekdays and late nights at the weekend. */
function busyCity(days, perDay) {
  const week = [2, 1, 1, 1, 1, 3, 6, 8, 8, 5, 4, 4, 5, 5, 6, 8, 10, 11, 11, 9, 8, 7, 5, 3], end = [9, 9, 8, 6, 4, 1, 1, 1, 2, 3, 4, 5, 5, 5, 5, 5, 6, 7, 8, 9, 8, 8, 9, 10];
  const out = [];
  for (let d = 0; d < days; d++) {
    const w = d % 7, line = h => w === 5 && h >= 18 || w === 6 || w === 0 && h < 6 ? end[h] * 1.4 : week[h], all = Array.from({ length: 24 }, (_, h) => line(h)).reduce((a, b) => a + b);
    for (let h = 0; h < 24; h++) for (let i = 0, n = Math.round(line(h) / all * perDay); i < n; i++) out.push([Date.UTC(2026, 5, 7 + d) + h * 36e5 + Math.floor(i * 3600 / n) * 1e3, d]);
  }
  return out;
}
const written = t => new Date(t).toISOString().slice(0, 19).replace('T', ' ');

test('busy Saturday nights are not a wrong clock', () => {
  const rows = busyCity(28, 2500).map(([t]) => written(t));
  assert.equal(Clock.analyse(Clock.readTable('Time\n' + rows.join('\n'))).verdict, 'ok');
});

test('a part that covers only a few days is a weak sign, never a firm one', () => {
  const at = (days, first, h) => Array.from({ length: 700 }, (_, i) => written(Date.UTC(2026, 9, first + i % days) + (9 + (i * 7 % 13) + h) * 36e5 + i * 1000)).sort();
  const table = days => Clock.readTable('Time\n' + at(30, 1, 0).concat(at(30, 1, 0), at(days, 1, 8)).join('\n'));
  const two = Clock.analyse(table(2)), many = Clock.analyse(table(30));
  assert.deepEqual([two.blocks.length, two.unsure, two.why, two.blocks[0].firm], [1, true, 'days', false]);
  assert.deepEqual([many.blocks.length, many.unsure, many.blocks[0].firm], [1, false, true]);
});

test('zone marks are read, and ones with two meanings are not', () => {
  const back = (cell, zone) => { const r = Clock.analyse(Clock.readTable('Time\n' + Array(3).fill(cell).join('\n'))); return Clock.repair(r, [], 'x', '', { marks: zone }).cells[1]; };
  const same = { '2026-11-03T17:32:00Z': '2026-11-03T21:32:00', '2026-11-03 17:32 EST': '2026-11-04 02:32', '2026-07-03 17:32 EDT': '2026-07-04 01:32', '2026-11-03 17:32+04': '2026-11-03 17:32',
    '2026-11-03 5:32 PM UTC+1': '2026-11-03 8:32 PM', '2026-11-03T17:32:00.250+0530': '2026-11-03T16:02:00.250', '3 Nov 2026 17:32 GMT': '3 Nov 2026 21:32', '2026-11-03 17:32:00 UTC': '2026-11-03 21:32:00' };
  for (const [cell, want] of Object.entries(same)) assert.equal(back(cell, 'Asia/Muscat'), want, cell);
  for (const name of ['CST', 'IST', 'BST', 'AST']) assert.equal(Clock.readTime('2026-11-03 17:32 ' + name), null, name);
});

test('one column with US Eastern and UTC in it comes out on one clock, exactly', () => {
  const real = Array.from({ length: 900 }, (_, i) => Date.UTC(2026, 9, 1) + i * 5417e3);   // moments, across the end of summer time
  const local = t => written(t + Clock.offsetAt(NY, t) * 6e4), summer = t => Clock.offsetAt(NY, t) === -240;
  const cell = (t, i) => i % 3 === 0 ? written(t) + ' UTC' : i % 3 === 1 ? local(t) + (summer(t) ? ' EDT' : ' EST') : local(t);
  const r = Clock.analyse(Clock.readTable('Time,Host\n' + real.map((t, i) => cell(t, i) + ',web' + i % 4).join('\n')));
  assert.deepEqual([r.verdict, r.marks.rows, r.marks.plain, r.marks.mixed], ['marks', 600, 300, true]);
  assert.equal(r.marks.names[0], 'UTC');
  const f = Clock.repair(r, [], 'repaired, New York', '', { marks: NY });
  assert.deepEqual(f.cells, ['Time (repaired, New York)', ...real.map(local)]);
  assert.equal(f.changed, 600);
  // The same rows when the ones without a mark are UTC too.
  const u = Clock.analyse(Clock.readTable('Time,Host\n' + real.map((t, i) => (i % 3 === 2 ? written(t) : cell(t, i)) + ',web').join('\n')));
  assert.deepEqual(Clock.repair(u, [], 'x', '', { marks: NY, whole: NY }).cells.slice(1), real.map(local));
  // Once repaired, the new column is the one that is read, and nothing is left to do.
  const again = Clock.analyse(Clock.readTable('Time,"' + f.cells[0] + '"\n' + real.map((t, i) => cell(t, i) + ',' + f.cells[i + 1]).join('\n')));
  assert.deepEqual([again.column.name, again.marks], [f.cells[0], undefined]);
});

test('summer and winter marks of one place are not a mix', () => {
  const read = (a, b) => Clock.analyse(Clock.readTable('Time\n' + [a, b, a, b].join('\n')));
  assert.deepEqual([read('2026-07-03 17:32 EDT', '2026-12-03 17:32 EST')].map(r => [r.verdict, r.marks.mixed]), [['zoned', false]]);
  assert.equal(read('2026-07-03 17:32 EDT', '2026-07-03 21:32 UTC').marks.mixed, true);
  assert.equal(read('2026-07-03T17:32Z', '2026-07-03T17:32+00:00').marks.mixed, false);
});

test('a file in UTC marks beside a plain one: only the marked file is rewritten', () => {
  const rows = branch => [['Time'], ...sample.trim().split('\n').map(l => l.split(',')).filter(c => c[0] === branch).map(c => [c[1]])];
  const marked = rows('Queens').map((c, i) => i ? [c[0] + 'Z'] : c), plain = rows('Bronx');
  const joined = Clock.joinFiles([{ name: 'q', rows: marked, delim: ',' }, { name: 'b', rows: plain, delim: ',' }]), r = Clock.analyse(joined);
  assert.deepEqual([r.verdict, r.marks.rows, r.marks.plain], ['marks', 700, 700]);
  const out = Clock.repairAll(r, [], { marks: NY });
  assert.deepEqual(out.map(o => [o.name, o.changed]), [['q', 700]]);
  assert.equal(marked[1][0], '2026-11-02 05:08Z');
  assert.equal(out[0].columns[0].cells[1], '2026-11-02 00:08');
});

/* A dispatcher's book: rows kept driver by driver, and every driver has hours of his own. */
test('a table that is patchy by nature raises no alarm over one night driver', () => {
  const rows = [], drivers = [6, 15, 10, 18, 7, 13, 9, 17, 5, 12, 16, 8, 14, 11, 6, 18, 9, 15, 7, 13, 10, 16];
  const drive = (start, n) => { for (let i = 0; i < n; i++) rows.push(written(Date.UTC(2026, 6, 1 + i * 37 % 90) + (start * 3600 + i * 7919 % (9 * 3600)) * 1e3)); };
  drivers.forEach((start, i) => { drive(start, 900); if (i === 11) drive(20, 1100); });
  const r = Clock.analyse(Clock.readTable('Time\n' + rows.join('\n')));
  assert.deepEqual(r.blocks.map(b => [b.first, b.last]), []);
});

test('a few hundred odd rows in a very long table are not called a wrong clock', () => {
  const table = (n, odd) => { const rows = []; for (let i = 0; i < n; i++) rows.push(written(Date.UTC(2026, 6, 1 + i * 37 % 90) + ((i > 5000 && i <= 5000 + odd ? 20 : 8) * 3600 + i * 7919 % (12 * 3600)) * 1e3)); return Clock.analyse(Clock.readTable('Time\n' + rows.join('\n'))); };
  assert.equal(table(40000, 400).verdict, 'ok');
  assert.equal(table(40000, 1500).blocks.length, 1);
});

test('the heading is found above rows that hold no time', () => {
  const head = (...above) => { const r = Clock.analyse(Clock.readTable([...above, ...Array(5).fill('2026-11-03 17:32,x')].join('\n'))); return [r.column.head, r.column.name]; };
  assert.deepEqual(head('When,Note'), [0, 'When']);
  assert.deepEqual(head('When,Note', 'NA,a', 'NA,b'), [0, 'When']);
  assert.deepEqual(head('begin,Note', '-32767-01-01T00:00:00Z,a'), [0, 'begin']);
  assert.deepEqual(head('My report', ',', 'When,Note'), [2, 'When']);
  assert.deepEqual(head(',Note'), [0, '']);
  assert.deepEqual(head(), [-1, '']);
  assert.deepEqual(head('When,Note', ...Array(40).fill(',nothing yet')), [0, 'When']);
});

test('a column with real times goes before one that repeats midnight, and a duration is no time of day', () => {
  const rows = Array.from({ length: 60 }, (_, i) => ['2026-10-01T00:00:00Z', written(Date.UTC(2026, 9, 1 + i % 20, 9 + i % 9, i)), '2026-10-01', '0:' + p2(20 + i % 30) + ':00']);
  const names = head => Clock.timeColumns({ rows: [head, ...rows], delim: ',' }).map(c => c.name);
  assert.deepEqual(names(['Released', 'Updated', 'Date', 'Duration']), ['Updated', 'Released']);
  assert.deepEqual(names(['Released', 'Updated', 'Date', 'Start']), ['Updated', 'Start', 'Released']);
});
