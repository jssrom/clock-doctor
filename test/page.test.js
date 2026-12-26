/*
 * Uses index.html the way a person would, on a phone-sized screen. Any error in the page fails.
 *
 *   npm run test:page          needs Playwright (npm install -g playwright) and Chrome
 *   CHROME=/path/to/chrome     when Chrome is somewhere unusual
 */
'use strict';
const test = require('node:test'), assert = require('node:assert'), fs = require('fs'), path = require('path'), { execSync } = require('child_process');
const zip = require('./zip.js'), Clock = require('../clock.js'), Excel = require('../excel.js');

let playwright = null;
for (const from of ['playwright', () => path.join(execSync('npm root -g').toString().trim(), 'playwright')]) {
  try { playwright = playwright || require(typeof from === 'string' ? from : from()); } catch { /* try the next place */ }
}
const chrome = [process.env.CHROME, '/usr/bin/google-chrome', '/usr/bin/chromium', '/Applications/Google Chrome.app/Contents/MacOS/Google Chrome'].find(p => p && fs.existsSync(p));
const PAGE = 'file://' + path.join(__dirname, '../index.html');
const sample = fs.readFileSync(path.join(__dirname, '../sample/two-systems.csv'), 'utf8').trim().split('\n').map(l => l.split(','));
const move = (t, h) => new Date(Date.parse(t.replace(' ', 'T') + 'Z') + h * 36e5).toISOString().slice(0, 16).replace('T', ' ');
const serial = t => (Date.parse(t.replace(' ', 'T') + 'Z') - Date.UTC(1899, 11, 30)) / 864e5;

/** A workbook of real dates: columns named in `date` hold them. */
function workbook(rows, date) {
  const esc = s => String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;'), col = i => String.fromCharCode(65 + i);
  const xml = rows.map((r, i) => `<row r="${i + 1}">` + r.map((v, j) => i && date.includes(j) ? `<c r="${col(j)}${i + 1}" s="1"><v>${serial(v)}</v></c>` : `<c r="${col(j)}${i + 1}" t="inlineStr"><is><t>${esc(v)}</t></is></c>`).join('') + '</row>').join('');
  return Buffer.from(zip({
    '[Content_Types].xml': '<Types/>', 'xl/workbook.xml': '<workbook><sheets><sheet name="S" sheetId="1" r:id="r1"/></sheets></workbook>', 'xl/_rels/workbook.xml.rels': '<Relationships><Relationship Id="r1" Target="worksheets/sheet1.xml"/></Relationships>',
    'xl/styles.xml': '<styleSheet><cellXfs count="2"><xf numFmtId="0"/><xf numFmtId="22"/></cellXfs></styleSheet>', 'xl/worksheets/sheet1.xml': `<worksheet><sheetData>${xml}</sheetData></worksheet>`
  }));
}

/** One page, one job. Fails on any script error, any request to the network, or a page wider than the screen. */
function visit(name, options, job) {
  test(name, { skip: playwright && chrome ? false : 'Playwright or Chrome is missing' }, async () => {
    const browser = await playwright.chromium.launch({ executablePath: chrome, args: ['--no-sandbox'] });
    try {
      const context = await browser.newContext({ viewport: { width: 390, height: 844 }, timezoneId: 'Asia/Muscat', locale: 'en-US', permissions: ['clipboard-read', 'clipboard-write'], acceptDownloads: true, ...options });
      const page = await context.newPage(), errors = [], outside = [];
      page.on('pageerror', e => errors.push(e.message));
      page.on('request', r => { if (!/^(file|blob|data):/.test(r.url())) outside.push(r.url()); });
      await page.goto(PAGE + '#en');
      const to = {
        page, text: s => page.innerText(s), clip: () => page.evaluate(() => navigator.clipboard.readText()),
        paste: rows => page.evaluate(t => { const d = new DataTransfer(); d.setData('text/plain', t); document.getElementById('paste').dispatchEvent(new ClipboardEvent('paste', { clipboardData: d, bubbles: true, cancelable: true })); }, rows.map(r => r.join('\t')).join('\n')),
        open: async files => { await page.setInputFiles('#file', files); await page.waitForFunction(() => !document.getElementById('result').hidden || !/…/.test(document.getElementById('trouble').textContent)); },
        save: async () => { const [d] = await Promise.all([page.waitForEvent('download'), page.click('#save')]); return { name: d.suggestedFilename(), data: fs.readFileSync(await d.path()) }; }
      };
      await job(to);
      assert.deepEqual(errors, [], 'script errors');
      assert.deepEqual(outside, [], 'nothing leaves the page');
      assert.ok(await page.evaluate(() => document.documentElement.scrollWidth <= innerWidth), 'no sideways scrolling');
    } finally { await browser.close(); }
  });
}

visit('the sample, from alarm to repaired column', {}, async ({ page, text, clip, save }) => {
  await page.click('#sample');
  assert.match(await text('#verdict h2'), /^Rows 1,402 to 2,101 run about \d to \d hours ahead\.$/);
  assert.ok(await page.isDisabled('#copy') && await page.isDisabled('#save'), 'nothing before the answer');
  await page.selectOption('#zone', 'America/New_York');
  await page.click('#copy');
  const lines = (await clip()).split('\n');
  assert.deepEqual([lines.length, lines[0], lines[1401]], [3501, 'Sold at (repaired)', '2026-11-02 00:08']);
  const file = await save();
  assert.equal(file.name, 'sample-repaired.csv');
  assert.deepEqual(Clock.readTable(file.data.toString()).rows[1401], ['Queens', '2026-11-02 05:08', '2026-11-02 00:08', '13.53']);
});

visit('every kind of table that cannot be judged gets a plain answer', {}, async ({ page, text, paste }) => {
  const seen = [];
  for (const rows of [sample.filter(r => r[0] !== 'Queens'), sample.slice(0, 90), [['a', 'b'], ['1', '2'], ['3', '4']], sample.map((r, i) => i ? [r[0], r[1].replace(' ', 'T') + 'Z'] : r), sample.map((r, i) => i ? [r[1].slice(0, 11) + String(i * 7 % 24).padStart(2, '0') + ':10'] : ['t'])]) {
    await paste(rows);
    seen.push(await text('#verdict h2'));
    assert.ok(await page.isHidden('#take'));
    await page.click('#again');
  }
  assert.deepEqual(seen, ['No part stands out.', 'Too few rows to tell.', 'No date with a time was found.', 'These times already say their zone.', 'These times have no night in them.']);
});

visit('two Excel files: the wrong one comes back as the same workbook', {}, async ({ page, text, open, save, clip }) => {
  const till = [['Sold at', 'Amount'], ...sample.filter(r => /Bronx|Brooklyn/.test(r[0])).map(r => [r[1], r[2]])];
  const web = [['id', 'created', 'shipped'], ...sample.filter(r => r[0] === 'Queens').map((r, i) => [i, r[1], move(r[1], 9)])];
  await open([{ name: 'till.xlsx', mimeType: '', buffer: workbook(till, [0]) }, { name: 'web & co.xlsx', mimeType: '', buffer: workbook(web, [1, 2]) }]);
  assert.match(await text('#verdict h2'), /^web & co\.xlsx \(700 rows\) runs about/);
  await page.selectOption('#zone', 'America/New_York');
  await page.check('#also');
  const file = await save();
  assert.equal(file.name, 'web & co-repaired.xlsx');
  const [sheet] = await Excel.read(file.data.buffer.slice(file.data.byteOffset, file.data.byteOffset + file.data.length));
  assert.deepEqual(sheet.rows.slice(0, 2), [['id', 'created', 'shipped', 'created (repaired)', 'shipped (repaired)'], ['0', '2026-11-02 05:08:00', '2026-11-02 14:08:00', '2026-11-02 00:08:00', '2026-11-02 09:08:00']]);
  await page.click('#copy');
  assert.equal((await clip()).split('\n')[1], '2026-11-02 00:08:00\t2026-11-02 09:08:00');
});

visit('two wrong files: each can be copied by itself', {}, async ({ page, text, paste, open, clip }) => {
  const csv = (name, rows) => ({ name, mimeType: 'text/csv', buffer: Buffer.from(rows.map(r => r.join(',')).join('\n')) });
  const one = (b, h) => [['Sold at', 'Amount'], ...sample.filter(r => r[0] === b).map(r => [h ? move(r[1], h) : r[1], r[2]])];
  await open([csv('a.csv', one('Bronx')), csv('b.csv', one('Brooklyn')), csv('c.csv', one('Manhattan')), csv('q.csv', one('Queens')), csv('s.csv', one('Staten Island', 5))]);
  await page.selectOption('#zone', 'America/New_York');
  assert.ok(await page.isHidden('#copy'));
  const buttons = await page.locator('#copies button').allInnerTexts();
  assert.deepEqual(buttons, ['Copy for q.csv', 'Copy for s.csv']);
  await page.click('#copies button >> nth=1');
  const got = (await clip()).split('\n');
  assert.deepEqual([got.length, got[1]], [701, sample.filter(r => r[0] === 'Staten Island')[0][1]]);
});

visit('a small gap: compare, mark the file, set the difference, change language, undo', {}, async ({ page, text, paste }) => {
  await paste(sample.map((r, i) => i && r[0] === 'Queens' ? [r[0], move(r[1], -6)] : r.slice(0, 2)));
  assert.equal(await text('#verdict h2'), 'No part stands out.');
  await page.click('.f:has-text("Queens") button');
  assert.equal(await text('#verdict h2'), 'You marked Branch: Queens, 700 rows.');
  await page.selectOption('#hours0', '-1');
  assert.match(await text('#status'), /^700 rows repaired/);
  await page.click('#lang');
  await page.waitForSelector('html[dir=rtl]');
  assert.match(await text('#verdict h2'), /^حددتَ/);
  assert.match(await text('#status'), /^صُحّح 700 صف/);
  await page.click('.f:has-text("Queens") button');
  assert.equal(await text('#verdict h2'), 'لم يظهر جزء مختلف عن الباقي.');
});

visit('when the other rows are the UTC ones, the person decides', {}, async ({ page, text, paste }) => {
  await paste(sample.map((r, i) => i ? [r[0], move(r[1], r[0] === 'Queens' ? -5 : 5)] : r.slice(0, 2)));
  await page.selectOption('#zone', 'America/New_York');
  assert.match(await text('.says'), /do not fit UTC, but all the others do/);
  assert.ok(await page.isDisabled('#copy'));
  await page.click('text=The other 2,800 rows');
  assert.match(await text('#status'), /^2,800 rows repaired/);
});

visit('dates that could be read two ways need an answer first', {}, async ({ page, text, paste }) => {
  await paste(sample.map((r, i) => i ? [r[0], `0${1 + i % 9}/11/2026 ${r[1].slice(11)}`] : r.slice(0, 2)));
  await page.selectOption('#zone', 'America/New_York');
  assert.ok(await page.isDisabled('#copy'));
  await page.selectOption('#order', 'dmy');
  assert.match(await text('#status'), /^700 rows repaired/);
});

visit('the summary to send back says what was found, and nothing from the table', {}, async ({ page, text, clip }) => {
  await page.click('#sample');
  await page.selectOption('#zone', 'America/New_York');
  await page.check('#ask-knew-no');
  await page.check('#ask-right-yes');
  await page.check('#ask-next-yes');
  await page.click('#replyCopy');
  const sent = await clip();
  assert.match(sent, /^ClockDoctor\nTable: 3,500 rows with a time\nFound: 700 rows, about \d to \d hours ahead\nCity chosen: New York\. UTC explains it\nKnew already: No\nPage was right: Yes\nNext month: Yes$/);
  assert.doesNotMatch(sent, /Queens|2026|13\.53|1,402/);
});

visit('rows that name their zone are converted exactly, and a whole table in UTC too', {}, async ({ page, text, paste, clip }) => {
  const local = sample.map((c, i) => i && c[0] === 'Queens' ? [c[0], move(c[1], -5), c[2]] : c);
  await paste(sample.map((c, i) => i && c[0] === 'Queens' ? [c[0], c[1] + ' UTC', c[2]] : i ? local[i] : c));
  assert.equal(await text('#verdict h2'), 'Some rows name their own zone.');
  assert.match(await text('#extra'), /3,500 with a time/);
  assert.ok(await page.isHidden('#take'), 'nothing before the answer');
  await page.selectOption('#zone', 'America/New_York');
  await page.click('#copy');
  let out = (await clip()).split('\n');
  assert.equal(out[0], 'Sold at (repaired, New York)');
  assert.deepEqual(out.slice(1), local.slice(1).map(c => c[1]));
  await page.uncheck('#marks');
  assert.ok(await page.isHidden('#take'));
  await page.click('#again');
  await paste(local.map((c, i) => i ? [c[0], move(c[1], 5), c[2]] : c));
  assert.equal(await text('#verdict h2'), 'No part stands out.');
  await page.selectOption('#zone', 'America/New_York');
  assert.ok(await page.isHidden('#take'), 'choosing a city alone changes nothing');
  await page.check('#inUtc');
  await page.click('#lang');
  assert.doesNotMatch(await text('main'), /undefined|NaN|\[object/);
  await page.click('#copy');
  out = (await clip()).split('\n');
  assert.deepEqual(out.slice(1), local.slice(1).map(c => c[1]));
});

visit('files that cannot be read say why', {}, async ({ text, open }) => {
  await open([{ name: 'photo.xls', mimeType: '', buffer: Buffer.concat([Buffer.from([0xD0, 0xCF, 0x11, 0xE0]), Buffer.alloc(600)]) }]);
  assert.match(await text('#trouble'), /^photo\.xls could not be read/);
  await open([path.join(__dirname, 'files/old.xls')]);
  assert.equal(await text('#what'), 'old.xls');
  assert.equal(await text('#verdict h2'), 'No part stands out.');
});

visit('an Arabic phone opens in Arabic, and a dark one stays readable', { locale: 'ar-OM', colorScheme: 'dark' }, async ({ page, text }) => {
  await page.goto('about:blank');
  await page.goto(PAGE);
  assert.equal(await page.getAttribute('html', 'lang'), 'ar');
  await page.click('#sample');
  assert.match(await text('#verdict h2'), /^الصفوف 1,402 إلى 2,101 متقدمة/);
  assert.doesNotMatch(await text('main'), /undefined|NaN|\[object/);
});
