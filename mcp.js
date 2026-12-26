#!/usr/bin/env node
/*
 * A connector for Claude and other assistants that speak MCP: they can check and repair a
 * table on this computer. It runs here, reads only the files it is told to, and sends nothing.
 *
 *   claude mcp add clockdoctor -- node /path/to/clock-doctor/mcp.js
 *
 * or in an app's settings:  { "mcpServers": { "clockdoctor": { "command": "node", "args": ["/path/to/clock-doctor/mcp.js"] } } }
 */
'use strict';
const path = require('path'), readline = require('readline'), Clock = require('./clock.js'), Desk = require('./desk.js'), WORDS = require('./words.js'), { zoneOf, open, describe, fix } = require('./cli.js');

const city = { type: 'string', description: 'Where the correct rows were recorded: a city such as "Muscat" or a zone such as "Asia/Muscat".' };
const tools = [
  { name: 'check_table', title: 'Check a table for rows on another clock', annotations: { readOnlyHint: true, openWorldHint: false },
    description: 'Looks for rows in a spreadsheet that run hours early or late because another system wrote them in another time zone, usually UTC. Give files (.xlsx, .xls, .ods, .csv, .json), two or more to compare them with each other, or the table as text. Needs a few hundred rows from each source. Cannot prove gaps of one or two hours.',
    inputSchema: { type: 'object', properties: { files: { type: 'array', items: { type: 'string' }, description: 'Full paths.' }, text: { type: 'string', description: 'The table itself, as CSV or tab-separated text, with its heading.' }, city, arabic: { type: 'boolean' } } } },
  { name: 'repair_table', title: 'Write a repaired copy', annotations: { readOnlyHint: false, destructiveHint: false, openWorldHint: false },
    description: 'Writes a copy of the file with one new column of repaired times. The file itself is never changed, and an older copy is never written over. Ask the person which city the correct rows were recorded in before you call this: it cannot be known from the table. Afterwards show them one repaired row to check.',
    inputSchema: { type: 'object', required: ['file', 'city'], properties: { file: { type: 'string', description: 'Full path.' }, city, whole_table_is_utc: { type: 'boolean', description: 'True only when the person says that every row is in UTC.' }, hours_ahead: { type: 'number', description: 'When UTC does not explain the gap and the person knows it: how many hours ahead the wrong rows are. Negative when behind.' }, folder: { type: 'string', description: 'Where to write the copy. Beside the file by default.' }, arabic: { type: 'boolean' } } } }
];
const facts = v => ({ verdict: v.verdict, rows: v.rows, rows_with_time: v.timed || 0, time_column: v.colName || '', parts: v.blocks.map(b => ({ first_row: b.first, last_row: b.last, rows: b.rows, label: typeof b.label === 'string' ? b.label : b.label.names ? b.label.names.join(' + ') : b.label.name, hours: b.range, certain_enough: b.firm })), zone_marks: v.marks, copies_of_other_rows: v.twice && v.twice.n, days_without_rows: v.missing && v.missing.days });

async function call(name, a) {
  const lang = a.arabic ? 'ar' : 'en', zone = zoneOf(a.city);
  if (name === 'check_table') {
    let desk;
    if (a.files && a.files.length) desk = await open(a.files); else if (a.text) { desk = Desk(Clock); desk.text(a.text, ''); } else throw new Error('Give files or text.');
    const v = desk.look({ zone }), d = describe(v, lang), odds = v.verdict !== 'blocks' ? '' : ' ' + WORDS[lang][v.unsure ? { city: 'oddsCity', days: 'oddsDays', edges: 'oddsEdges' }[v.why] : 'oddsClear'];
    return { words: `${WORDS[lang].chip[d.sign]}. ${d.text}${odds}`, facts: { sign: d.sign, ...facts(v) } };
  }
  if (name === 'repair_table') {
    const r = await fix(await open([a.file]), { zone, utc: a.whole_table_is_utc, hours: a.hours_ahead }, a.folder || path.dirname(a.file), lang);
    if (!r.changed) return { words: r.note, facts: { repaired: 0 }, failed: true };
    const s = (r.view.sample || [])[0];
    return { words: `${WORDS[lang].doneTitle(r.changed)} ${r.files.join(', ')}${s ? '\n' + WORDS[lang].checkRow(s.row, s.now, s.after) : ''}`, facts: { repaired: r.changed, files: r.files, first_rows: r.view.sample } };
  }
  throw new Error('No tool called ' + name);
}
async function answer(m) {
  if (m.method === 'initialize') return { protocolVersion: (m.params || {}).protocolVersion || '2025-06-18', capabilities: { tools: {} }, serverInfo: { name: 'clockdoctor', title: 'ClockDoctor', version: require('./package.json').version } };
  if (m.method === 'ping') return {};
  if (m.method === 'tools/list') return { tools };
  if (m.method === 'tools/call') {
    try { const r = await call(m.params.name, m.params.arguments || {}); return { content: [{ type: 'text', text: r.words + '\n\n' + JSON.stringify(r.facts) }], structuredContent: r.facts, isError: !!r.failed }; }
    catch (e) { return { content: [{ type: 'text', text: e.message }], isError: true }; }
  }
  throw Object.assign(new Error('Unknown method ' + m.method), { code: -32601 });
}
readline.createInterface({ input: process.stdin }).on('line', async line => {
  if (!line.trim()) return;
  let m;
  const send = x => process.stdout.write(JSON.stringify({ jsonrpc: '2.0', ...x }) + '\n');
  try { m = JSON.parse(line); } catch { return send({ id: null, error: { code: -32700, message: 'Not JSON' } }); }
  if (m.id === undefined) return;   // a notice, which wants no answer
  try { send({ id: m.id, result: await answer(m) }); } catch (e) { send({ id: m.id, error: { code: e.code || -32603, message: e.message } }); }
});
