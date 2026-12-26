/*
 * A stand-in for Google Sheets, just big enough to run addon/Code.gs without Google.
 * Like the real thing, a date cell holds a number of days with no zone, and a script
 * reads it as a moment in the spreadsheet's zone. It cannot prove how Google behaves:
 * the first run in a real sheet still has to be done by hand (see addon/README.md).
 */
'use strict';
const fs = require('fs'), path = require('path'), vm = require('vm');
const Clock = require('../clock.js');
const p2 = n => String(n).padStart(2, '0'), EPOCH = Date.UTC(1899, 11, 30);
const wallOf = s => Math.round((s * 864e5 + EPOCH) / 1000) * 1000;
const iso = w => new Date(w).toISOString().slice(0, 19).replace('T', ' ');
const toSerial = text => (Date.parse(text.replace(' ', 'T') + 'Z') - EPOCH) / 864e5;
const FORMATS = {
  iso: w => iso(w).slice(0, 16),
  us: w => { const d = new Date(w), h = d.getUTCHours(); return `${d.getUTCMonth() + 1}/${d.getUTCDate()}/${d.getUTCFullYear()} ${h % 12 || 12}:${p2(d.getUTCMinutes())} ${h < 12 ? 'AM' : 'PM'}`; },
  date: w => iso(w).slice(0, 10), time: w => iso(w).slice(11, 16), 'yyyy-mm-dd hh:mm:ss': iso
};
const isDate = c => typeof c.v === 'number' && c.f in FORMATS;

function open(grid, { zone = 'America/New_York', locale = 'en' } = {}) {
  const log = { toasts: [], sidebars: 0, menus: [], writes: 0 };
  const moment = w => new Date(w - Clock.offsetAt(zone, w - Clock.offsetAt(zone, w) * 6e4) * 6e4);
  const range = (r, c, h, w) => {
    const each = f => { log.writes++; for (let i = 0; i < h; i++) for (let j = 0; j < w; j++) f(r - 1 + i, c - 1 + j, i, j); };
    const map = f => Array.from({ length: h }, (_, i) => Array.from({ length: w }, (_, j) => f(grid[r - 1 + i][c - 1 + j])));
    return {
      at: [r, c], getNumRows: () => h, getSheet: () => sheet,
      getValues: () => map(x => isDate(x) ? moment(wallOf(x.v)) : x.v),
      getDisplayValues: () => map(x => isDate(x) ? FORMATS[x.f](wallOf(x.v)) : String(x.v)),
      setValue: v => each((i, j) => { grid[i][j].v = v; }),
      setValues: a => { if (a.length !== h || a.some(x => x.length !== w)) throw new Error('size'); each((i, j, x, y) => { grid[i][j].v = a[x][y]; }); },
      setNumberFormat: f => each((i, j) => { grid[i][j].f = f; }),
      copyTo: (to, kind) => { const [tr, tc] = to.at; each((i, j, x, y) => { grid[tr - 1 + x][tc - 1 + y][kind] = grid[i][j][kind]; }); },
      getA1Notation: () => String.fromCharCode(64 + c) + r
    };
  };
  const sheet = {
    getDataRange: () => range(1, 1, grid.length, grid[0].length), getLastRow: () => grid.length, getParent: () => book,
    getSheetId: () => 7, getName: () => 'Sales', getRange: (r, c, h = 1, w = 1) => range(r, c, h, w),
    insertColumnAfter: c => { log.writes++; grid.forEach(row => row.splice(c, 0, { v: '', f: '' })); }
  };
  const book = { getName: () => 'Book', getUrl: () => 'https://docs.google.com/x', getSpreadsheetTimeZone: () => zone, getSheets: () => [sheet], toast: (text, title) => log.toasts.push(text) };
  const menu = name => ({ addItem(label, fn) { log.menus.push([name, label, fn]); return this; }, addToUi() {} });
  const world = {
    SpreadsheetApp: { getActive: () => book, getActiveSheet: () => sheet, CopyPasteType: { PASTE_FORMAT: 'f', PASTE_VALUES: 'v' },
      getUi: () => ({ createMenu: menu, showSidebar: () => log.sidebars++ }) },
    HtmlService: { createHtmlOutput: html => { log.html = html; return { setTitle() { return this; } }; } },
    Session: { getActiveUserLocale: () => locale },
    Utilities: { formatDate: (d, z, f) => { const o = Clock.offsetAt(z, d.getTime()), a = Math.abs(o);
      if (f === 'Z') return (o < 0 ? '-' : '+') + p2(Math.floor(a / 60)) + p2(a % 60);
      if (f !== 'yyyy-MM-dd HH:mm:ss') throw new Error(f); return iso(d.getTime() + Clock.offsetAt(z, d.getTime()) * 6e4); } }
  };
  vm.createContext(world);
  // Google's side must not need Intl, so take it away. Dates must be the same kind on both sides.
  vm.runInContext('Intl = undefined;', world);
  world.Date = Date;
  vm.runInContext(fs.readFileSync(path.join(__dirname, '../addon/Code.gs'), 'utf8'), world);
  // What passes between the sidebar and Google may hold only plain values. A Date makes the call fail.
  const plain = x => {
    if (x === null || typeof x === 'string' || typeof x === 'boolean' || typeof x === 'number' && isFinite(x)) return x;
    if (Array.isArray(x)) return x.map(plain);
    if (typeof x === 'object' && !(x instanceof Date)) return Object.fromEntries(Object.entries(x).map(([k, v]) => [k, plain(v)]));
    throw new Error('Google would refuse to pass ' + String(x));
  };
  const run = { readForSidebar: () => plain(world.readForSidebar()), writeColumns: job => plain(world.writeColumns(plain(job))) };
  return { log, grid, sheet, script: world, run, paste: (r, h) => world.onEdit({ range: range(r, 1, h, 1), source: book }) };
}
module.exports = { open, toSerial, wallOf, iso };
