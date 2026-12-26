/*
 * Uses index.html the way a person would, on a phone-sized screen. Any error in the page fails.
 *
 *   npm run test:page          needs Playwright (npm install -g playwright) and Chrome
 *   CHROME=/path/to/chrome     when Chrome is somewhere unusual
 *   BROWSER=webkit             the engine of Safari, as an iPhone, or BROWSER=firefox (npx playwright install webkit firefox)
 *
 * Playwright cannot allow the clipboard in those two, so there a stand-in takes what is copied.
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

const own = process.env.BROWSER && process.env.BROWSER !== 'chromium' ? process.env.BROWSER : '', skip = playwright && (own || chrome) ? false : 'Playwright or Chrome is missing';
const launch = () => own ? playwright[own].launch() : playwright.chromium.launch({ executablePath: chrome, args: ['--no-sandbox'] });
async function visitor(browser, options) {
  const phone = own === 'webkit' ? { ...playwright.devices['iPhone 15'], defaultBrowserType: undefined } : {};
  const context = await browser.newContext({ ...phone, viewport: { width: 390, height: 844 }, timezoneId: 'Asia/Muscat', locale: 'en-US', permissions: own ? [] : ['clipboard-read', 'clipboard-write'], acceptDownloads: true, ...options });
  if (own) await context.addInitScript(() => { let held = ''; Object.defineProperty(navigator, 'clipboard', { configurable: true, value: { writeText: async t => { held = t; }, readText: async () => held } }); });
  return context;
}

/** One page, one job. Fails on any script error, any request to the network, or a page wider than the screen. */
function visit(name, options, job) {
  test(name, { skip }, async () => {
    const browser = await launch();
    try {
      const context = await visitor(browser, options), page = await context.newPage(), errors = [], outside = [];
      page.on('pageerror', e => errors.push(e.message));
      page.on('request', r => { if (!/^(file|blob|data):/.test(r.url())) outside.push(r.url()); });
      await page.goto(PAGE + '#en');
      const to = {
        page, text: s => page.innerText(s), clip: () => page.evaluate(() => navigator.clipboard.readText()),
        ready: () => page.waitForFunction(() => document.body.getAttribute('aria-busy') === 'false'),
        where: async name => { await page.fill('#city', name); await page.press('#city', 'Enter'); await to.ready(); },
        paste: async rows => {
          if (own) { await page.fill('#paste', rows.map(r => r.join('\t')).join('\n')); await page.waitForFunction(() => document.getElementById('idle').hidden); return to.ready(); }
          await page.evaluate(t => { const d = new DataTransfer(); d.setData('text/plain', t); document.getElementById('paste').dispatchEvent(new ClipboardEvent('paste', { clipboardData: d, bubbles: true, cancelable: true })); }, rows.map(r => r.join('\t')).join('\n')); await to.ready();
        },
        open: async files => { await page.setInputFiles('#file', files); await page.waitForFunction(() => document.body.hasAttribute('aria-busy')); await to.ready(); },
        save: async () => { const [d] = await Promise.all([page.waitForEvent('download'), page.click('#save')]); return { name: d.suggestedFilename(), data: fs.readFileSync(await d.path()) }; }
      };
      await job(to);
      assert.deepEqual(errors, [], 'script errors');
      assert.deepEqual(outside, [], 'nothing leaves the page');
      assert.ok(await page.evaluate(() => document.documentElement.scrollWidth <= innerWidth), 'no sideways scrolling');
    } finally { await browser.close(); }
  });
}

visit('the sample, from alarm to repaired file, in three steps', {}, async ({ page, text, clip, save, where, ready }) => {
  assert.equal(await text('#hero h1'), 'Your busiest hour may be wrong.');
  await page.click('#sample'); await ready();
  assert.match(await text('#verdict h1'), /^Rows 1,402 to 2,101 run about \d to \d hours ahead\.$/);
  assert.equal(await text('#chip'), 'Clear sign');
  assert.match(await text('#look'), /1,402out of step|1,402\s+out of step/);
  assert.ok(await page.isHidden('#save') && await page.isHidden('#copy'), 'nothing to press before the answer');
  await page.click('#goAsk');
  assert.equal(await page.evaluate(() => document.activeElement.id), 'guess0');
  await where('new york');
  assert.match(await text('#effect'), /162 rows move to another day.*Check one you remember: Row 1,402 says/s);
  const file = await save();
  assert.equal(file.name, 'sample-repaired.csv');
  assert.deepEqual(Clock.readTable(file.data.toString()).rows[1401], ['Queens', '2026-11-02 05:08', '2026-11-02 00:08', '13.53']);
  assert.equal(await text('#doneTitle'), '700 rows repaired.');
  assert.match(await text('#steps [aria-current]'), /Save$/);
  await page.click('#doCopy');
  await page.waitForFunction(() => /^Copied/.test(document.getElementById('doneText').textContent));
  const lines = (await clip()).split('\n');
  assert.deepEqual([lines.length, lines[0], lines[1401]], [3501, 'Sold at (repaired)', '2026-11-02 00:08']);
  await page.click('#doUndo'); await ready();
  assert.match(await text('#status'), /^Taken back/);
  assert.ok(await page.isVisible('#guess0'), 'the question is open again');
});

visit('every kind of table that cannot be judged gets a plain answer', {}, async ({ page, text, paste }) => {
  const seen = [];
  for (const rows of [sample.filter(r => r[0] !== 'Queens'), sample.slice(0, 90), Array.from({ length: 8 }, (_, i) => ['a' + i, i]), sample.map((r, i) => i ? [r[0], r[1].replace(' ', 'T') + 'Z'] : r), sample.map((r, i) => i ? [r[1].slice(0, 11) + String(i * 7 % 24).padStart(2, '0') + ':10'] : ['t'])]) {
    await paste(rows);
    seen.push(await text('#chip') + ': ' + await text('#verdict h1'));
    assert.ok(await page.isHidden('#take'));
    await page.click('#again');
  }
  assert.deepEqual(seen, ['Nothing found: No part stands out.', 'Cannot tell: Too few rows to tell.', 'Cannot tell: No date with a time was found.', 'Exact: These times already say their zone.', 'Cannot tell: These times have no night in them.']);
});

visit('two Excel files: the wrong one comes back as the same workbook', {}, async ({ page, text, open, save, clip, where, ready }) => {
  const till = [['Sold at', 'Amount'], ...sample.filter(r => /Bronx|Brooklyn/.test(r[0])).map(r => [r[1], r[2]])];
  const web = [['id', 'created', 'shipped'], ...sample.filter(r => r[0] === 'Queens').map((r, i) => [i, r[1], move(r[1], 9)])];
  await open([{ name: 'till.xlsx', mimeType: '', buffer: workbook(till, [0]) }, { name: 'web & co.xlsx', mimeType: '', buffer: workbook(web, [1, 2]) }]);
  assert.equal(await page.isVisible('#trouble') && await text('#trouble'), false);
  assert.match(await text('#verdict h1'), /^web & co\.xlsx \(700 rows\) runs about/);
  await where('New York');
  await page.check('#also'); await ready();
  const file = await save();
  assert.equal(file.name.replace(/_/g, ' '), 'web & co-repaired.xlsx');   // Safari's engine writes spaces as underscores
  const [sheet] = await Excel.read(file.data.buffer.slice(file.data.byteOffset, file.data.byteOffset + file.data.length));
  assert.deepEqual(sheet.rows.slice(0, 2), [['id', 'created', 'shipped', 'created (repaired)', 'shipped (repaired)'], ['0', '2026-11-02 05:08:00', '2026-11-02 14:08:00', '2026-11-02 00:08:00', '2026-11-02 09:08:00']]);
  assert.match(await text('#doneText'), /your own workbook/);
  await page.click('#doBack');
  await page.click('#copy');
  await page.waitForSelector('#done:not([hidden])');
  assert.equal((await clip()).split('\n')[1], '2026-11-02 00:08:00\t2026-11-02 09:08:00');
});

visit('two wrong files: each can be copied by itself', {}, async ({ page, open, clip, where }) => {
  const csv = (name, rows) => ({ name, mimeType: 'text/csv', buffer: Buffer.from(rows.map(r => r.join(',')).join('\n')) });
  const one = (b, h) => [['Sold at', 'Amount'], ...sample.filter(r => r[0] === b).map(r => [h ? move(r[1], h) : r[1], r[2]])];
  await open([csv('a.csv', one('Bronx')), csv('b.csv', one('Brooklyn')), csv('c.csv', one('Manhattan')), csv('q.csv', one('Queens')), csv('s.csv', one('Staten Island', 5))]);
  await where('New York');
  assert.ok(await page.isHidden('#copy'));
  assert.deepEqual(await page.locator('#copies button').allInnerTexts(), ['Copy for q.csv', 'Copy for s.csv']);
  await page.click('#copies button >> nth=1');
  await page.waitForFunction(() => /^Copied/.test(document.getElementById('status').textContent));
  const got = (await clip()).split('\n');
  assert.deepEqual([got.length, got[1]], [701, sample.filter(r => r[0] === 'Staten Island')[0][1]]);
});

visit('a small gap: compare, mark the file, set the difference, change language, take it back', {}, async ({ page, text, paste, ready }) => {
  await paste(sample.map((r, i) => i && r[0] === 'Queens' ? [r[0], move(r[1], -6)] : r.slice(0, 2)));
  assert.equal(await text('#verdict h1'), 'No part stands out.');
  await page.click('#toFiles');
  await page.click('.f:has-text("Queens") button'); await ready();
  assert.equal(await text('#verdict h1'), 'You marked Branch: Queens, 700 rows.');
  await page.selectOption('#hours0', '-1'); await ready();
  assert.match(await text('#blocks'), /^Set by you: 1 hour added to/);
  assert.ok(await page.isEnabled('#save'));
  await page.click('#lang');
  await page.waitForSelector('html[dir=rtl]'); await ready();
  assert.match(await text('#verdict h1'), /^حددتَ/);
  assert.match(await text('#blocks'), /^كما حددت/);
  await page.click('.f:has-text("Queens") button'); await ready();
  assert.equal(await text('#verdict h1'), 'لم يظهر جزء مختلف عن الباقي.');
});

visit('when the other rows are the UTC ones, the person decides', {}, async ({ page, text, paste, where, ready }) => {
  await paste(sample.map((r, i) => i ? [r[0], move(r[1], r[0] === 'Queens' ? -5 : 5)] : r.slice(0, 2)));
  await where('New York');
  assert.match(await text('.says'), /do not fit UTC, but all the others do/);
  assert.ok(await page.isDisabled('#save'));
  await page.click('text=The other 2,800 rows'); await ready();
  assert.ok(await page.isEnabled('#save'));
  await page.click('#copy');
  await page.waitForSelector('#done:not([hidden])');
  assert.equal(await text('#doneTitle'), '2,800 rows repaired.');
});

visit('dates that could be read two ways need an answer first', {}, async ({ page, text, paste, where, ready }) => {
  await paste(sample.map((r, i) => i ? [r[0], `0${1 + i % 9}/11/2026 ${r[1].slice(11)}`] : r.slice(0, 2)));
  await where('New York');
  assert.ok(await page.isDisabled('#save'));
  assert.match(await text('#status'), /^Say how the dates are written/);
  await page.selectOption('#order', 'dmy'); await ready();
  assert.ok(await page.isEnabled('#save'));
});

visit('a link that ends in ?ask shows the questions; the summary holds nothing from the table', {}, async ({ page, clip, where, ready }) => {
  await page.click('#sample'); await ready();
  assert.ok(await page.isHidden('#reply'), 'not for everybody');
  await page.goto(PAGE + '?ask#en');
  await page.click('#sample'); await ready();
  await where('New York');
  await page.check('#ask-knew-no');
  await page.check('#ask-right-yes');
  await page.check('#ask-next-yes');
  await page.click('#replyCopy');
  await page.waitForFunction(() => document.getElementById('replySaid').textContent);
  const sent = await clip();
  assert.match(sent, /^ClockDoctor\nTable: 3,500 rows with a time\nFound: 700 rows, about \d to \d hours ahead\nCity chosen: New York\. UTC explains it\nKnew already: No\nPage was right: Yes\nNext month: Yes$/);
  assert.doesNotMatch(sent, /Queens|2026|13\.53|1,402/);
});

visit('rows that name their zone are converted exactly, and a whole table in UTC too', {}, async ({ page, text, paste, clip, where, ready }) => {
  const local = sample.map((c, i) => i && c[0] === 'Queens' ? [c[0], move(c[1], -5), c[2]] : c);
  const copied = async () => { await page.click('#copy'); await page.waitForSelector('#done:not([hidden])'); return (await clip()).split('\n'); };
  await paste(sample.map((c, i) => i && c[0] === 'Queens' ? [c[0], c[1] + ' UTC', c[2]] : i ? local[i] : c));
  assert.equal(await text('#verdict h1'), 'Some rows name their own zone.');
  assert.match(await text('#extra'), /3,500 with a time/);
  assert.ok(await page.isHidden('#take'), 'nothing before the answer');
  await where('New York');
  let out = await copied();
  assert.equal(out[0], 'Sold at (repaired, New York)');
  assert.deepEqual(out.slice(1), local.slice(1).map(c => c[1]));
  await page.click('#doBack');
  await page.uncheck('#marks'); await ready();
  assert.ok(await page.isHidden('#take'));
  await page.click('#again');
  await paste(local.map((c, i) => i ? [c[0], move(c[1], 5), c[2]] : c));
  assert.equal(await text('#verdict h1'), 'No part stands out.');
  // Said in a sentence, in the box for the city.
  await where('all of this is UTC, show it in New York');
  assert.ok(await page.isChecked('#in-utc'));
  await page.click('#lang');
  await page.waitForSelector('html[dir=rtl]'); await ready();
  assert.doesNotMatch(await text('main'), /undefined|NaN|\[object/);
  out = await copied();
  assert.deepEqual(out.slice(1), local.slice(1).map(c => c[1]));
});

visit('a clock that never moved for summer time is found out and repaired', {}, async ({ page, text, paste, clip, where, ready }) => {
  const real = Array.from({ length: 900 }, (_, i) => Date.UTC(2026, 1, 20, 14) + i * 47 * 6e4), wall = (t, min) => new Date(t + min * 6e4).toISOString().slice(0, 16).replace('T', ' ');
  await paste([['When', 'What'], ...real.map((t, i) => [wall(t, -300), 'x' + i])]);
  await where('New York');
  assert.match(await text('#exact'), /In New York the clock skipped that hour for summer time/);
  await page.check('#in-winter'); await ready();
  await page.click('#copy'); await page.waitForSelector('#done:not([hidden])');
  assert.deepEqual((await clip()).split('\n').slice(1), real.map(t => wall(t, Clock.offsetAt('America/New_York', t))));
});

visit('next month: the same table is repaired again with one press, and the page kept only what it says it keeps', {}, async ({ page, text, open, save, where, ready }) => {
  const month = d => ({ name: 'sales.csv', mimeType: 'text/csv', buffer: Buffer.from(sample.map((r, i) => i ? [r[0], move(r[1], d * 24), r[2]].join(',') : r.join(',')).join('\n')) });
  await open([month(0)]);
  await where('New York');
  await save();
  await page.reload();
  assert.equal(await text('#pastText').then(t => t.replace(/ Last time.*/, '')), '1 table checked on this device, 1 repaired.');
  await open([month(28)]);
  assert.match(await text('#repeat'), /^You repaired a table like this on .* Same answer: New York\./);
  await page.click('#repeatGo'); await ready();
  assert.ok(await page.isEnabled('#save'));
  const kept = await page.evaluate(() => JSON.stringify(localStorage));
  assert.doesNotMatch(kept, /13\.53|2026-11|sales\.csv/);
  await page.click('#again');
  await page.click('#forget');
  assert.equal(await page.evaluate(() => localStorage.getItem('clockdoctor-last') || localStorage.getItem('clockdoctor-past')), null);
});

visit('the finish screen: a picture, a report, a reminder and advice', {}, async ({ page, text, save, where, ready, clip }) => {
  await page.click('#sample'); await ready();
  await where('New York');
  await page.click('#more summary');
  await page.click('#askAi');
  await page.waitForFunction(() => /^Copied/.test(document.querySelector('#moreIn [role=status]').textContent));
  assert.doesNotMatch(await clip(), /Queens|2026|13\.53|sample/);
  await save();
  await page.waitForFunction(() => document.getElementById('pic').naturalWidth === 1200);
  const down = async id => { const [d] = await Promise.all([page.waitForEvent('download'), page.click(id)]); return fs.readFileSync(await d.path()); };
  assert.deepEqual([...(await down('#doPicture')).subarray(0, 4)], [0x89, 0x50, 0x4E, 0x47]);
  const cal = (await down('#doRemind')).toString();
  assert.match(cal, /^BEGIN:VCALENDAR\r\n[\s\S]*RRULE:FREQ=MONTHLY\r\n[\s\S]*END:VCALENDAR\r\n$/);
  await page.evaluate(() => { window.print = () => { window.printed = true; }; });
  await page.click('#doReport');
  assert.ok(await page.evaluate(() => window.printed));
  await page.emulateMedia({ media: 'print' });
  assert.match(await text('#report'), /700 rows repaired[\s\S]*New York time[\s\S]*1,402/);
  await page.emulateMedia({ media: 'screen' });
  assert.match(await text('#stopText'), /exports in UTC/);
});

visit('places are found by city or country, in both languages', {}, async ({ page, text, paste, ready }) => {
  await page.click('#sample'); await ready();
  const first = async t => { await page.fill('#city', t); return (await page.locator('#cityList li').first().innerText()).replace(/\s+/g, ' '); };
  assert.equal(await first('mus'), 'Muscat Oman');
  assert.equal(await first('oman'), 'Muscat Oman');
  assert.match(await first('عمان'), /^(Amman|Muscat)/);   // the same letters without the marks: Amman and Oman
  assert.equal(await first('sao'), 'Sao Paulo Brazil');
  assert.equal(await first('zzz'), 'No place found. Try the nearest big city, or a country.');
  await page.fill('#city', 'lon'); await page.press('#city', 'ArrowDown'); await page.press('#city', 'ArrowUp'); await page.press('#city', 'Enter'); await ready();
  assert.equal(await text('#cityIs b'), 'London time');
});

test('as an app: it opens with no internet, and takes a file shared from another app', { skip }, async () => {
  const http = require('http'), root = path.join(__dirname, '..'), kinds = { html: 'text/html', js: 'text/javascript', webmanifest: 'application/manifest+json', png: 'image/png' };
  const server = http.createServer((q, s) => {
    const f = path.join(root, new URL(q.url, 'http://x').pathname.replace(/^\/clock-doctor\//, '').replace(/^$/, 'index.html'));
    if (q.method !== 'GET' || !f.startsWith(root) || !fs.existsSync(f)) { s.writeHead(404); return s.end(); }
    s.writeHead(200, { 'content-type': kinds[f.split('.').pop()] || 'text/plain' }); fs.createReadStream(f).pipe(s);
  });
  await new Promise(ok => server.listen(0, '127.0.0.1', ok));
  const home = `http://127.0.0.1:${server.address().port}/clock-doctor/`, browser = await launch();
  try {
    const context = await visitor(browser), page = await context.newPage(), errors = [];
    page.on('pageerror', e => errors.push(e.message));
    await page.goto(home + '#en');
    await page.evaluate(() => navigator.serviceWorker.ready);
    await page.waitForFunction(() => navigator.serviceWorker.controller);
    const app = JSON.parse(fs.readFileSync(path.join(root, 'app.webmanifest'), 'utf8'));
    for (const i of [...app.icons, ...app.screenshots]) { const b = fs.readFileSync(path.join(root, i.src)); assert.equal(b.readUInt32BE(16) + 'x' + b.readUInt32BE(20), i.sizes, i.src); }
    // A share arrives as a form, the way Android sends it.
    await Promise.all([page.waitForNavigation(), page.evaluate(csv => {
      const form = document.createElement('form'), input = document.createElement('input'), d = new DataTransfer();
      Object.assign(form, { action: 'share', method: 'POST', enctype: 'multipart/form-data' }); Object.assign(input, { type: 'file', name: 'files' });
      d.items.add(new File([csv], 'مبيعات.csv', { type: 'text/csv' })); input.files = d.files; form.append(input); document.body.append(form); form.submit();
    }, sample.map(r => r.join(',')).join('\n'))]);
    await page.waitForSelector('#result:not([hidden])');
    if (own !== 'webkit') assert.equal(await page.innerText('#what'), 'مبيعات.csv');   // it loses the name here, and iPhones offer no sharing to a page anyway
    assert.equal(await page.evaluate(async () => (await (await caches.open('clockdoctor-shared')).keys()).length), 0);
    server.closeAllConnections(); await new Promise(ok => server.close(ok));
    await page.goto('about:blank');
    await page.goto(home + '#en');
    await page.click('#sample');
    await page.waitForSelector('#result:not([hidden])');
    assert.match(await page.innerText('#verdict h1'), /^Rows 1,402 to 2,101/);
    assert.deepEqual(errors, []);
  } finally { await browser.close(); server.close(); }
});

test('the sidebar in Google Sheets: reads, asks, writes, and warns about the spreadsheet\'s own zone', { skip }, async () => {
  const { open, toSerial } = require('./fake-sheets.js'), g = open(sample.map((r, i) => [{ v: r[0], f: '' }, i ? { v: toSerial(r[1] + ':00'), f: 'iso' } : { v: r[1], f: '' }, { v: r[2], f: '' }]), { zone: 'Asia/Muscat' });
  g.script.checkTheClock();
  const browser = await launch();
  try {
    const page = await (await visitor(browser, { viewport: { width: 300, height: 700 } })).newPage(), errors = [];
    page.on('pageerror', e => errors.push(e.message));
    await page.exposeFunction('toGoogle', (name, arg) => g.run[name](arg));
    await page.addInitScript(() => {
      const chain = (ok, no) => ({ withSuccessHandler: f => chain(f, no), withFailureHandler: f => chain(ok, f), ...Object.fromEntries(['readForSidebar', 'writeColumns'].map(n => [n, a => { window.toGoogle(n, a).then(ok, no); }])) });
      window.google = { script: { run: chain() } };
    });
    await page.route('https://sidebar.test/', r => r.fulfill({ contentType: 'text/html', body: g.log.html }));
    await page.goto('https://sidebar.test/');
    await page.waitForSelector('#result:not([hidden])');
    assert.match(await page.innerText('#verdict h1'), /^Rows 1,402 to 2,101/);
    assert.match(await page.innerText('#guess'), /^This spreadsheet is set to Muscat time\./);
    await page.fill('#city', 'New York'); await page.press('#city', 'Enter');
    await page.waitForSelector('#cityIs:not([hidden])');
    await page.click('#more summary');
    assert.match(await page.innerText('#notes'), /This spreadsheet is set to Muscat time, but you chose New York/);
    assert.ok(await page.evaluate(() => document.documentElement.scrollWidth <= innerWidth), 'no sideways scrolling');
    await page.click('#save');
    await page.waitForFunction(() => /^Column C added, with 700 rows repaired/.test(document.getElementById('status').textContent));
    assert.equal(g.grid[0][2].v, 'Sold at (repaired)');
    assert.ok(Math.abs(g.grid[1401][2].v - toSerial('2026-11-02 00:08:00')) < 1e-6);
    assert.deepEqual(errors, []);
  } finally { await browser.close(); }
});

visit('files that cannot be read say what to do, and JSON and OpenDocument open', {}, async ({ text, open }) => {
  await open([{ name: 'photo.xls', mimeType: '', buffer: Buffer.concat([Buffer.from([0xD0, 0xCF, 0x11, 0xE0]), Buffer.alloc(600)]) }]);
  assert.match(await text('#trouble'), /^photo\.xls could not be read\. Open it in Excel/);
  await open([{ name: 'none.csv', mimeType: '', buffer: Buffer.from('\n') }]);
  assert.match(await text('#trouble'), /^none\.csv is empty/);
  await open([path.join(__dirname, 'files/old.xls')]);
  assert.equal(await text('#what'), 'old.xls');
  assert.equal(await text('#verdict h1'), 'No part stands out.');
  await open([{ name: 'sales.json', mimeType: '', buffer: Buffer.from(JSON.stringify({ data: sample.slice(1).map(r => ({ branch: r[0], sale: { at: r[1], amount: +r[2] } })) })) }]);
  assert.match(await text('#verdict h1'), /^Rows 1,402 to 2,101/);
});

visit('twice the text size, and still nothing runs off the screen', {}, async ({ page, text, save, where, ready }) => {
  await page.addStyleTag({ content: 'html{font-size:200%}' });
  const wide = () => page.evaluate(() => document.documentElement.scrollWidth - innerWidth);
  const seen = [await wide()];
  await page.click('#sample'); await ready(); seen.push(await wide());
  await where('New York'); seen.push(await wide());
  await save(); seen.push(await wide());
  assert.deepEqual(seen, [0, 0, 0, 0]);
});

visit('an Arabic phone opens in Arabic, and a dark one stays readable', { locale: 'ar-OM', colorScheme: 'dark' }, async ({ page, text, save, where, ready }) => {
  await page.goto('about:blank');
  await page.goto(PAGE);
  assert.equal(await page.getAttribute('html', 'lang'), 'ar');
  await page.click('#sample'); await ready();
  assert.match(await text('#verdict h1'), /^الصفوف 1,402 إلى 2,101 متقدمة/);
  await where('نيويورك');
  await page.click('#more summary');
  assert.doesNotMatch(await text('main'), /undefined|NaN|\[object/);
  await save();
  assert.doesNotMatch(await text('main'), /undefined|NaN|\[object/);
});
