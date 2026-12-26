/* The shared work layer, the command line and the connector. */
'use strict';
const test = require('node:test'), assert = require('node:assert'), fs = require('fs'), os = require('os'), path = require('path'), { spawnSync } = require('child_process');
const Clock = require('../clock.js'), Excel = require('../excel.js'), Desk = require('../desk.js'), zip = require('./zip.js');
const NY = 'America/New_York', text = fs.readFileSync(path.join(__dirname, '../sample/two-systems.csv'), 'utf8'), sample = text.trim().split('\n').map(l => l.split(','));
const buffer = s => { const b = Buffer.from(s); return b.buffer.slice(b.byteOffset, b.byteOffset + b.length); };
const wall = (t, min = 0) => new Date(t + min * 6e4).toISOString().slice(0, 16).replace('T', ' ');
const ask = { zone: NY, tag: 'repaired', tagCity: 'repaired, New York', untitled: 'Time' };

test('a look holds only what a screen shows', () => {
  const desk = Desk(Clock, Excel);
  desk.text(text, 'sales.csv');
  const v = desk.look({ hint: 'Asia/Muscat' });
  assert.deepEqual([v.verdict, v.blocks[0].first, v.blocks[0].last, v.blocks[0].label, v.ready], ['blocks', 1402, 2101, 'Branch: Queens', false]);
  assert.deepEqual(v.preview.rows.map(r => [r.row, r.odd]), [[1400, false], [1401, false], [1402, true], [1403, true], [1404, true], [1405, true]]);
  assert.ok(JSON.stringify(v).length < 8000, 'not the table');
  const r = desk.look(ask);
  assert.deepEqual([r.ready, r.changed, r.hours.otherDay], [true, 700, 162]);
  assert.equal(r.preview.rows[2].after, '2026-11-02 00:08');
  assert.equal(r.hours.partBefore.reduce((a, b) => a + b), 700);
  assert.equal(desk.copy(0).text.split('\n')[1401], '2026-11-02 00:08');
  // The answer is taken back, then borders are moved and put back: everything is as it was.
  assert.deepEqual(desk.look({ hint: 'Asia/Muscat' }), v);
});

test('borders set by a person hold, and go back to the first guess when they are taken away', () => {
  const desk = Desk(Clock, Excel), day = [3, 1, 1, 1, 1, 2, 5, 11, 20, 26, 30, 34, 40, 38, 33, 32, 36, 44, 48, 42, 33, 25, 17, 8];
  const times = []; for (let d = 0; d < 90; d++) day.forEach((n, h) => { for (let i = 0; i < n; i += 9) times.push(Date.UTC(2026, 3, 1 + d, h, (i * 7 + d) % 60)); });
  times.sort((a, b) => a - b);
  desk.text('Time\n' + times.map((t, i) => wall(t, i > 2000 && i <= 3500 ? 300 : 0)).join('\n'), '');
  const v = desk.look({}), b = v.blocks[0];
  assert.equal(v.blocks.length, 1);
  const moved = desk.look({ edges: [[1500, 3000]] }).blocks[0];
  assert.deepEqual([moved.first, moved.last], [1500, 3000]);
  assert.deepEqual([desk.look({}).blocks[0].first, desk.look({}).blocks[0].last], [b.first, b.last]);
});

test('JSON records open as a table, one list or one record to a line', async () => {
  const desk = Desk(Clock, Excel), records = sample.slice(1).map((r, i) => ({ id: i, sale: { at: r[1], amount: +r[2] }, tags: ['a'], note: i ? undefined : null }));
  for (const words of [JSON.stringify(records), JSON.stringify({ total: 3500, orders: records }), records.map(r => JSON.stringify(r)).join('\n')]) {
    assert.ok((await desk.open([{ name: 'x.json', data: buffer(words) }])).ok);
    const v = desk.look({});
    assert.deepEqual([v.colName, v.timed, v.blocks[0].first], ['sale.at', 3500, 1402]);
  }
  desk.look(ask);
  const [file] = await desk.save();
  assert.equal(file.filename, 'x-repaired.csv');
  assert.match(Buffer.from(file.data).toString().split('\r\n')[0], /^\uFEFFid,sale\.at,sale\.at \(repaired\),sale\.amount,tags,note$/);
  assert.deepEqual(await desk.open([{ name: 'list.json', data: buffer('[[]]') }]).then(r => r.ok), true);
});

test('an OpenDocument file opens, with its repeated and empty cells', async () => {
  const cell = (v, at = '') => `<table:table-cell${at}><text:p>${v}</text:p></table:table-cell>`, date = t => `<table:table-cell office:value-type="date" office:date-value="${t.endsWith('00:00') ? t.slice(0, 10) : t.replace(' ', 'T') + ':00'}"><text:p>${t.slice(11)}</text:p></table:table-cell>`;
  const xml = '<office:document-content><office:body><office:spreadsheet><table:table table:name="Till &amp; web"><table:table-column table:number-columns-repeated="9"/>' +
    sample.map((r, i) => '<table:table-row>' + cell(r[0], ' office:value-type="string"') + (i ? date(r[1]) : cell(r[1])) + '<table:table-cell table:number-columns-repeated="2"/>' + (i ? `<table:table-cell office:value-type="float" office:value="${r[2]}"><text:p>1</text:p></table:table-cell>` : cell('Net<text:s/>sum')) + '<table:table-cell table:number-columns-repeated="16000"/></table:table-row>').join('') +
    '<table:table-row table:number-rows-repeated="1000000"><table:table-cell table:number-columns-repeated="16384"/></table:table-row></table:table></office:spreadsheet></office:body></office:document-content>';
  const [s] = await Excel.read(zip({ mimetype: 'application/vnd.oasis.opendocument.spreadsheet', 'content.xml': xml }));
  assert.deepEqual([s.name, s.rows.length, s.rows[0], s.rows[1]], ['Till & web', 3501, ['Branch', 'Sold at', '', '', 'Net sum'], ['Bronx', '2026-11-02 08:07:00', '', '', '3.05']]);
  const desk = Desk(Clock, Excel);
  await desk.open([{ name: 'a.ods', data: zip({ mimetype: 'x', 'content.xml': xml }) }]);
  assert.equal(desk.look(ask).changed, 700);
  assert.equal((await desk.save())[0].filename, 'a-repaired.csv');
});

test('a time that the city skipped proves the clock was not the city\'s, and winter time is repaired', () => {
  const desk = Desk(Clock, Excel), real = Array.from({ length: 1000 }, (_, i) => Date.UTC(2026, 1, 20, 14) + i * 47 * 6e4);
  desk.text('When\n' + real.map(t => wall(t, -300)).join('\n'), '');
  const v = desk.look(ask);
  assert.ok(v.summer && v.never.n >= 1);
  assert.match(v.never.cell, /^2026-03-08 02:/);
  desk.look({ ...ask, whole: 'winter' });
  const got = desk.copy(0).text.split('\n');
  assert.equal(got[0], 'When (repaired, New York)');
  assert.deepEqual(got.slice(1), real.map(t => wall(t, Clock.offsetAt(NY, t))));
  // A clock that did follow the city has no such time, and Muscat has no summer time at all.
  desk.text('When\n' + real.map(t => wall(t, Clock.offsetAt(NY, t))).join('\n'), '');
  assert.equal(desk.look(ask).never, null);
  assert.equal(desk.look({ ...ask, zone: 'Asia/Muscat' }).summer, false);
});

test('copies of rows and days without rows are pointed out, quietly', () => {
  const desk = Desk(Clock, Excel), rows = [];
  for (let d = 0; d < 60; d++) if (d % 7 !== 5 && d !== 24) for (let i = 0; i < 9; i++) rows.push(`${wall(Date.UTC(2026, 8, 1 + d, 9 + i, i))},${d * 9 + i},x`);
  desk.text('Time,Id,What\n' + rows.concat(rows[3], rows[4]).join('\n'), '');
  const v = desk.look({});
  assert.deepEqual([v.twice.n, v.twice.rows[0]], [2, rows.length + 2]);
  assert.deepEqual(v.missing, { n: 1, days: ['2026-09-25'] });   // the closed weekday is no gap
  desk.text('Time\n' + Array(400).fill('2026-09-01 10:00').join('\n'), '');
  assert.equal(desk.look({}).twice.n, 0);   // times alone cannot tell a copy from two sales in one minute
});

test('the command line checks a folder, repairs a copy, and never writes over a file', () => {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'clock-')), run = (...a) => spawnSync(process.execPath, [path.join(__dirname, '../cli.js'), ...a], { encoding: 'utf8' });
  fs.writeFileSync(path.join(dir, 'a.csv'), text); fs.writeFileSync(path.join(dir, 'b.csv'), text.split('\n').slice(0, 1400).join('\n')); fs.writeFileSync(path.join(dir, 'notes.md'), 'x');
  const all = run(dir, '--json'), found = all.stdout.trim().split('\n').map(l => JSON.parse(l));
  assert.deepEqual([all.status, found.map(f => f.sign)], [1, ['clear', 'none']]);
  const file = path.join(dir, 'a.csv');
  assert.match(run(file, '--city', 'new york', '--fix').stdout, /700 rows repaired\. .*a-repaired\.csv/);
  assert.equal(fs.readFileSync(path.join(dir, 'a-repaired.csv'), 'utf8').split('\r\n')[1401], 'Queens,2026-11-02 05:08,2026-11-02 00:08,13.53');
  assert.match(run(file, '--city', 'new york', '--fix').stdout, /already there, so it was not written over/);
  assert.equal(fs.readFileSync(file, 'utf8'), text);
  assert.deepEqual([run(file, '--city', 'Atlantis').status, run(path.join(dir, 'none.csv')).status, run().status], [2, 2, 0]);
  fs.rmSync(dir, { recursive: true });
});

test('the connector answers an assistant, in plain words and as data', () => {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'clock-')), file = path.join(dir, 'a.csv');
  fs.writeFileSync(file, text);
  const send = (...m) => spawnSync(process.execPath, [path.join(__dirname, '../mcp.js')], { encoding: 'utf8', input: m.map(x => typeof x === 'string' ? x : JSON.stringify({ jsonrpc: '2.0', ...x })).join('\n') + '\n' }).stdout.trim().split('\n').map(l => JSON.parse(l)).sort((a, b) => a.id - b.id);
  const tool = (id, name, args) => ({ id, method: 'tools/call', params: { name, arguments: args } });
  const got = send({ id: 1, method: 'initialize', params: { protocolVersion: '2025-06-18' } }, { method: 'notifications/initialized' }, { id: 2, method: 'tools/list' }, tool(3, 'check_table', { files: [file] }), tool(4, 'check_table', { text, city: 'Muscat' }), tool(5, 'repair_table', { file, city: 'New York' }), tool(6, 'check_table', { files: ['/no/such.csv'] }), { id: 7, method: 'nothing' });
  assert.deepEqual(got.map(g => g.id), [1, 2, 3, 4, 5, 6, 7]);
  assert.deepEqual(got[1].result.tools.map(t => t.name), ['check_table', 'repair_table']);
  assert.match(got[2].result.content[0].text, /^Clear sign\. Rows 1,402 to 2,101/);
  assert.equal(got[3].result.structuredContent.parts[0].label, 'Branch: Queens');
  assert.equal(got[4].result.structuredContent.repaired, 700);
  assert.ok(fs.existsSync(path.join(dir, 'a-repaired.csv')));
  assert.deepEqual([got[5].result.isError, got[6].error.code], [true, -32601]);
  assert.equal(send('not json')[0].error.code, -32700);
  fs.rmSync(dir, { recursive: true });
});
