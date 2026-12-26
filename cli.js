#!/usr/bin/env node
/*
 * ClockDoctor on the command line: checks files, or every spreadsheet in a folder.
 *
 *   clockdoctor sales.xlsx                       says what it finds
 *   clockdoctor exports/ --city Muscat           the same for a folder, sharper with a city
 *   clockdoctor sales.csv --city Muscat --fix    writes sales-repaired.csv beside it
 *
 *   --city NAME   where the correct rows were recorded: Muscat, "New York" or Asia/Muscat
 *   --fix         write a repaired copy. The file itself is never changed, nor an older copy
 *   --utc         with --fix: the whole table is in UTC, bring all of it to the city
 *   --hours N     with --fix: the part that was found is N hours ahead (or behind, with -N)
 *   --json        one line of JSON for each file
 *   --arabic      answer in Arabic
 *
 * Ends with 1 when a file has a clear sign, 2 when a file could not be read, otherwise 0.
 */
'use strict';
const fs = require('fs'), path = require('path');
const Clock = require('./clock.js'), Excel = require('./excel.js'), Desk = require('./desk.js'), WORDS = require('./words.js');
const KINDS = /\.(xlsx|xls|ods|csv|tsv|txt|json|jsonl|ndjson)$/i;

/** "Muscat", "مسقط", "new york" or "Asia/Muscat" become a zone name. */
function zoneOf(name) {
  if (!name) return '';
  const all = [...WORDS.cities, ...Intl.supportedValuesOf('timeZone')], bare = s => s.toLowerCase().replace(/[_\s]+/g, ' ').trim();
  const zone = all.find(z => bare(z) === bare(name) || bare(WORDS.city(z, 'en')) === bare(name) || WORDS.city(z, 'ar') === name.trim());
  if (!zone) throw new Error('No city called "' + name + '". Try the nearest big city, or a name such as Asia/Muscat.');
  return zone;
}
/** Opens files on a desk of their own. Throws in plain words when one cannot be read. */
async function open(files) {
  const desk = Desk(Clock, Excel), got = await desk.open(files.map(f => { const b = fs.readFileSync(f); return { name: path.basename(f), data: b.buffer.slice(b.byteOffset, b.byteOffset + b.length) }; }));
  if (got.problem) throw new Error({ old: WORDS.en.oldExcel, locked: WORDS.en.locked, tooOld: () => WORDS.en.tooOld, empty: WORDS.en.empty, unread: WORDS.en.unread }[got.problem](got.name));
  return desk;
}
/** What was found, in words. */
function describe(v, lang) {
  const T = WORDS[lang || 'en'], named = p => !p ? '' : typeof p === 'string' ? p : p.names ? p.names.join(' + ') : T.inFile(p.name, p.first, p.last);
  if (v.verdict !== 'blocks') return { sign: v.verdict === 'ok' ? 'none' : v.verdict === 'marks' || v.verdict === 'zoned' ? 'exact' : 'unknown', text: T[v.verdict](v.plain || 0, v.small, v.marks).join(' ') };
  const line = b => (v.files ? T.fileRuns(named(b.label), b.rows, b.range) : b.scattered ? T.scattered(b.label, b.rows, b.range) : T.headline(b.first, b.last, b.range)) + (!v.files && !b.scattered && b.label ? ' ' + T.thisIs(named(b.label)).trim() : '');
  return { sign: v.unsure ? 'weak' : 'clear', text: v.blocks.map(line).join(' ') + ' ' + (v.unsure ? T.briefWeak : T.brief) };
}
/**
 * Repairs what look() found, and writes a copy beside the file (or in `folder`).
 * how: { zone, utc, hours }. Gives { changed, files, note }.
 */
async function fix(desk, how, near, lang) {
  const T = WORDS[lang || 'en'], ask = { zone: how.zone, whole: how.utc ? 'utc' : '', tag: T.tag, tagCity: how.zone ? T.tag + ', ' + WORDS.city(how.zone, lang || 'en') : '', untitled: T.untitled, hours: [] };
  let v = desk.look(ask);
  if (how.hours) v = desk.look({ ...ask, hours: v.blocks.map(() => how.hours) });
  if (v.verdict === 'blocks' && !how.hours && v.blocks.some(b => !b.choice)) return { view: v, changed: 0, files: [], note: !how.zone ? 'Say which city the correct rows were recorded in.' : v.blocks.some(b => b.fit && b.fit.fits && b.fit.fits !== 'block') ? 'UTC could explain the other rows instead of these. Open the file on the page and choose which ones to repair.' : 'UTC does not explain the gap for every part, so nothing was written. If you know the difference, give it in hours.' };
  if (v.wanted && !v.ready) return { view: v, changed: 0, files: [], note: 'The dates can be read day first or month first. Open the file on the page and choose.' };
  if (!v.ready) return { view: v, changed: 0, files: [], note: 'There is nothing to repair.' };
  const files = [];
  for (const f of await desk.save('table')) {
    const to = path.join(near, f.filename);
    if (fs.existsSync(to)) return { view: v, changed: 0, files, note: to + ' is already there, so it was not written over.' };
    fs.writeFileSync(to, f.data);
    files.push(to);
  }
  return { view: v, changed: v.changed, files, note: '' };
}
module.exports = { zoneOf, open, describe, fix };

async function main(args) {
  const opt = {}, list = [];
  for (let i = 0; i < args.length; i++) {
    const a = args[i];
    if (a === '--city' || a === '--hours') opt[a.slice(2)] = args[++i];
    else if (a === '--help' || a === '-h') opt.help = true;
    else if (a.startsWith('--')) { if (!['--fix', '--utc', '--json', '--arabic'].includes(a)) throw new Error('No option ' + a + '. See --help.'); opt[a.slice(2)] = true; }
    else list.push(a);
  }
  if (opt.help || !list.length) { console.log(fs.readFileSync(__filename, 'utf8').match(/\/\*\n([\s\S]*?)\*\//)[1].replace(/^ \* ?/gm, '')); return 0; }
  const zone = zoneOf(opt.city), lang = opt.arabic ? 'ar' : 'en', files = [];
  const walk = (f, top) => { if (fs.statSync(f).isDirectory()) fs.readdirSync(f).filter(n => !n.startsWith('.') && n !== 'node_modules').forEach(n => walk(path.join(f, n))); else if (top || KINDS.test(f) && !/-repaired\.\w+$/.test(f)) files.push(f); };
  list.forEach(f => walk(f, true));
  let end = 0;
  for (const f of files) {
    let out;
    try {
      const desk = await open([f]), v = desk.look({ zone }), d = describe(v, lang);
      out = { file: f, sign: d.sign, found: d.text };
      if (opt.fix) { const r = await fix(desk, { zone, utc: opt.utc, hours: +opt.hours || 0 }, path.dirname(f), lang); Object.assign(out, { repaired: r.changed, written: r.files, note: r.note }); }
      if (d.sign === 'clear') end = Math.max(end, 1);
    } catch (e) { out = { file: f, sign: 'error', found: e.message }; end = 2; }
    if (opt.json) console.log(JSON.stringify(out));
    else console.log(`${out.file}\n  ${out.sign === 'error' ? '' : '[' + WORDS[lang].chip[out.sign] + '] '}${out.found}${out.repaired ? '\n  ' + WORDS[lang].doneTitle(out.repaired) + ' ' + out.written.join(', ') : out.note ? '\n  ' + out.note : ''}`);
  }
  return end;
}
if (require.main === module) main(process.argv.slice(2)).then(code => { process.exitCode = code; }, e => { console.error(e.message); process.exitCode = 2; });
