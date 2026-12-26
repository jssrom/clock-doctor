/* The screen: what the person sees and presses. All the work on tables happens in desk.js. */
{
const $ = id => document.getElementById(id);
const el = (tag, text, cls) => { const e = document.createElement(tag); if (text != null) e.textContent = text; if (cls) e.className = cls; return e; };
const button = (text, onclick, cls) => { const b = el('button', text, cls); b.type = 'button'; b.onclick = onclick; return b; };
const num = n => n.toLocaleString('en-US');
const today = () => new Date().toLocaleDateString(lang === 'ar' ? 'ar-u-nu-latn' : 'en-GB', { day: 'numeric', month: 'long', year: 'numeric' });

// Inside Google Sheets the same page is the sidebar: it reads the open sheet and writes a column.
const sheet = window.google && google.script && google.script.run ? google.script : null;
const params = new URLSearchParams(sheet ? '' : location.search);

const fresh = () => ({ col: null, zone: '', order: '', picks: [], hours: [], edges: [], marks: true, whole: '', chosen: null, also: false });
let state = fresh(), view = null, loaded = null, turn = 0, counted = false, lang = 'en', T = WORDS.en, sheetHome = '', saved = null, busyTimer = 0;
const answers = {}, openParts = {};
const city = z => WORDS.city(z, lang);
const device = () => { const z = Intl.DateTimeFormat().resolvedOptions().timeZone; return z && z.includes('/') && !z.startsWith('Etc/') ? z : ''; };

/* ---- what this device remembers: the city, the last repair and two counters. Never a table. ---- */
const memory = {
  get(k) { try { return JSON.parse(localStorage.getItem('clockdoctor-' + k)); } catch { return null; } },
  set(k, v) { try { v === null ? localStorage.removeItem('clockdoctor-' + k) : localStorage.setItem('clockdoctor-' + k, JSON.stringify(v)); } catch {} }
};
const lastCity = () => (memory.get('last') || {}).zone || '';
const hint = () => state.zone || sheetHome || lastCity() || device();   // the city the check may lean on

/* ---- the desk: on a background thread, or right here when the browser allows none ---- */
const call = (() => {
  const here = () => { const d = Desk(Clock, typeof Excel === 'undefined' ? null : Excel); return async (name, ...args) => d[name](...args); };
  if (sheet || !window.Worker) return here();
  let worker = null, alive = false, spare = null, id = 0;
  const waiting = new Map();
  const code = ['clockCode', 'excelCode', 'deskCode'].map(x => $(x).textContent).join('\n') +
    '\nconst desk = Desk(Clock, Excel); onmessage = async e => { const { id, name, args } = e.data; if (!name) return postMessage({ hello: 1 }); try { postMessage({ id, value: await desk[name](...args) }); } catch (x) { postMessage({ id, error: String(x && x.message || x) }); } };';
  const giveUp = () => {
    if (alive) { waiting.forEach(w => w.no(new Error('worker'))); waiting.clear(); return; }
    spare = spare || here(); worker = null;
    waiting.forEach(w => spare(w.name, ...w.args).then(w.yes, w.no)); waiting.clear();
  };
  try {
    worker = new Worker(URL.createObjectURL(new Blob([code], { type: 'text/javascript' })));
    worker.onerror = e => { e.preventDefault(); giveUp(); };
    worker.onmessage = ({ data }) => {
      alive = true;
      if (data.hello) return;
      const w = waiting.get(data.id); waiting.delete(data.id);
      if (w) data.error ? w.no(new Error(data.error)) : w.yes(data.value);
    };
    worker.postMessage({});
  } catch { return here(); }
  return (name, ...args) => spare ? spare(name, ...args) : new Promise((yes, no) => { waiting.set(++id, { name, args, yes, no }); worker.postMessage({ id, name, args }); });
})();

/* ---- language: the link (#ar or #en), then the last choice, then the browser ---- */
function wanted() {
  const h = location.hash.slice(1);
  if (h === 'ar' || h === 'en') return h;
  let kept = null;
  try { kept = localStorage.getItem('clockdoctor-lang'); } catch {}
  return kept === 'ar' || kept === 'en' ? kept : /^ar\b/i.test(navigator.language || '') ? 'ar' : 'en';
}
function speak(next) {
  lang = next; T = WORDS[lang];
  document.documentElement.lang = lang; document.documentElement.dir = lang === 'ar' ? 'rtl' : 'ltr';
  document.querySelectorAll('[data-t]').forEach(e => { e.textContent = T[e.dataset.t]; });
  $('paste').placeholder = T.placeholder; $('city').placeholder = T.typeCity; $('city').setAttribute('aria-label', T.typeCity);
  $('lang').textContent = T.other; $('lang').lang = lang === 'ar' ? 'en' : 'ar';
  $('order').replaceChildren(new Option(T.choose, ''), new Option(T.dayFirst, 'dmy'), new Option(T.monthFirst, 'mdy'));
  ['stopLink', 'toGuides', 'toPrivacy', 'toTerms'].forEach(id => { if ($(id)) $(id).href = $(id).href.replace(/(en|ar)\.html$/, lang + '.html'); });
  if (sheet) { $('save').textContent = T.write; $('again').textContent = T.recheck; }
  demo(); idle(); steps();
  if (loaded && loaded.sample) begin({ sample: true }, true);
  else if (view) refresh().then(() => { if (!$('done').hidden) finish(saved); });
}

/* ---- moving between the screens ---- */
function only(id) { ['idle', 'working', 'result', 'done'].forEach(x => { $(x).hidden = x !== id; }); $('again').hidden = id === 'done'; $('hero').hidden = id !== 'idle' && id !== 'working' || !!sheet; $('loaded').hidden = id === 'idle' || id === 'working'; steps(); }
function steps() {
  const at = !$('done').hidden ? 2 : !$('result').hidden ? 1 : 0;
  $('steps').replaceChildren(...T.steps.map((name, i) => {
    const li = el('li', null, i < at ? 'past' : ''), n = el('i', i < at ? '✓' : i + 1);
    n.setAttribute('aria-hidden', 'true');
    if (i === at) li.setAttribute('aria-current', 'step');
    li.append(n, name); return li;
  }));
}
/** Quick jobs show nothing. Slow ones say what is happening, so that a big file never looks stuck. */
function busy(text, part) {
  clearTimeout(busyTimer);
  document.body.setAttribute('aria-busy', String(!!text));
  if (!text) { $('line').hidden = true; return; }
  busyTimer = setTimeout(() => { $('stage').textContent = text; $('bar').value = part; if (view && !$('result').hidden) $('line').hidden = false; else only('working'); }, 220);
}
function idle() {
  const past = memory.get('past'), known = !sheet && past && past.n;
  $('past').hidden = !known;
  if (known) $('pastText').textContent = T.pastTitle(past.n, past.fixed) + (past.last ? ' ' + T.pastLast(past.last) : '');
  $('demo').hidden = !!known;   // someone who has been here knows how it works
}
$('forget').onclick = () => { memory.set('past', null); memory.set('last', null); idle(); $('sample').focus(); };

/* ---- loading ---- */
async function begin(what, keep) {
  const before = turn;
  $('trouble').hidden = true;
  busy(T.reading2, 1);
  let got = null;
  try {
    if (what.sample) got = await call('text', WORDS.sample($('sampleData').textContent, lang), '');
    else if (what.text != null) got = await call('text', what.text, '');
    else if (what.rows) got = await call('rows', what.rows, what.name);
    else got = await call('open', await Promise.all(what.files.map(async f => ({ name: f.name, data: await f.arrayBuffer() }))));
  } catch { got = { problem: 'unread', name: what.files ? what.files.map(f => f.name).join(', ') : T.pasted }; }
  if (got.problem) {
    busy();
    if (view) only('result'); else only('idle');
    $('trouble').textContent = { old: T.oldExcel, locked: T.locked, tooOld: () => T.tooOld, empty: T.empty, unread: T.unread }[got.problem](got.name);
    $('trouble').hidden = false;
    return;
  }
  loaded = { sample: !!what.sample, name: got.name };
  if (!keep) { state = fresh(); counted = false; saved = null; Object.keys(openParts).forEach(k => delete openParts[k]); }
  view = keep ? view : null;
  busy(T.checking, 2);
  if (before === turn) await refresh();
  if (!keep) { scrollTo(0, 0); $('verdict').querySelector('h2').focus({ preventScroll: true }); }
}
async function refresh(focus) {
  const my = ++turn;
  busy(T.checking, 2);
  const v = await call('look', { ...state, hint: hint(), tag: T.tag, tagCity: state.zone ? T.tag + (lang === 'ar' ? '، ' : ', ') + city(state.zone) : '', untitled: T.untitled });
  if (my !== turn) return;
  view = v;
  v.blocks.forEach((b, i) => { if (state.edges[i]) state.edges[i] = [b.first, b.last]; });
  if (!v.chosen) state.chosen = null;
  if (!counted && !sheet && !loaded.sample) { counted = true; const p = memory.get('past') || { n: 0, fixed: 0 }; memory.set('past', { n: p.n + 1, fixed: p.fixed, last: today() }); }
  const held = focus || document.activeElement && document.activeElement.id;
  if ($('done').hidden) only('result');
  draw();
  if (held && $(held) && document.activeElement !== $(held)) $(held).focus({ preventScroll: true });
  busy();
}
const change = (part, focus) => { Object.assign(state, part); return refresh(focus); };

/* ---- a day as a strip ---- */
function strip(name, counts, { cls = '', by = 0, note = '', quiet = 0, was = '' } = {}) {
  const box = el('div', null, 'strip ' + cls + (by ? ' slide' : '')), top = Math.max(...counts, 1), head = el('div', null, 'name'), track = el('div', null, 'track'), bars = el('div', null, 'bars'), scale = el('div', null, 'scale');
  head.append(el('span', name));
  if (note) { const s = el('span', null, 'state'); if (was) s.append(el('span', was)); s.append(el('span', note)); head.append(s); }
  // Six quiet hours, which may run past midnight.
  for (const [a, z] of quiet > 18 ? [[quiet, 24], [0, quiet - 18]] : [[quiet, quiet + 6]]) { const d = el('div', null, 'dark'); d.style.cssText = `left:${a / 24 * 100}%;width:${(z - a) / 24 * 100}%`; track.append(d); }
  for (let k = 0; k < 72; k++) { const b = el('i'); b.style.height = Math.max(2, counts[k % 24] / top * 100) + '%'; bars.append(b); }
  bars.style.setProperty('--by', by);
  ['0:00', '6:00', '12:00', '18:00'].forEach(t => scale.append(el('span', t)));
  track.append(bars); track.setAttribute('aria-hidden', 'true');
  box.append(head, track, scale);
  return box;
}
function demo() {
  const day = [3, 2, 1, 1, 1, 2, 6, 14, 26, 38, 46, 52, 60, 56, 50, 48, 54, 64, 70, 60, 44, 30, 17, 8], web = [6, 3, 2, 1, 1, 2, 5, 10, 18, 28, 36, 40, 44, 42, 40, 42, 48, 58, 66, 70, 64, 48, 28, 14];
  $('demo').replaceChildren(strip(T.demoA, day), strip(T.demoB, web, { cls: 'fixed', by: 5, note: T.demoRight, was: T.demoWrong }));
  $('demo').setAttribute('aria-label', T.demoAlt);
}

/* ---- what the page says ---- */
const named = p => !p ? '' : typeof p === 'string' ? p : p.names ? p.names.join(' + ') : T.inFile(p.name, p.first, p.last);
const headline = b => view.files ? T.fileRuns(named(b.label), b.rows, b.range) : b.scattered ? T.scattered(b.label, b.rows, b.range) : T.headline(b.first, b.last, b.range);
const chipOf = () => { const v = view.verdict; return view.chosen ? 'yours' : v === 'blocks' ? view.unsure ? 'weak' : 'clear' : v === 'marks' || v === 'zoned' ? 'exact' : v === 'ok' ? 'none' : 'unknown'; };
function title() {
  const b0 = view.blocks[0], many = view.blocks.length > 1;
  if (view.chosen) return T.chosen(named(b0.label), b0.first, b0.last, b0.rows);
  if (view.verdict === 'blocks') return many ? T.parts(view.blocks.length) : headline(b0);
  return T[view.verdict](view.plain || 0, view.small, view.marks)[0];
}
function draw() {
  const v = view, bad = v.verdict === 'blocks', b0 = v.blocks[0], many = v.blocks.length > 1, sure = chipOf(), noTime = v.timed === undefined;
  $('what').textContent = loaded.sample ? T.sampleName : v.name || T.pasted;
  $('extra').textContent = v.files ? T.sizeFiles(v.files, v.timed) : T.size(v.rows, noTime ? null : v.timed);
  $('colBox').hidden = v.columns.length < 2;
  $('col').replaceChildren(...v.columns.map(x => new Option(x.name || T.column(x.col + 1), x.id)));
  if (v.col != null) $('col').value = v.col;

  $('chip').className = 'chip ' + sure; $('chip').textContent = T.chip[sure];
  const [h, p] = [$('verdict').querySelector('h2'), $('verdict').querySelector('p')];
  h.textContent = title();
  p.textContent = v.chosen ? T.chosenText : bad ? (!many && typeof b0.label === 'string' && b0.label && !b0.scattered ? T.thisIs(b0.label) : '') + (v.unsure ? T.briefWeak : T.brief) : T[v.verdict](v.plain || 0, v.small, v.marks)[1];
  $('toFiles').hidden = v.fileList.length < 2 || bad;
  repeat();

  // The person's own day: the rest of the table, and the part that is off, sliding into place once repaired.
  const quiet = v.rest ? v.rest.quiet : 0;
  $('strips').replaceChildren(...(bad && !many ? stripsOf(b0, quiet) : !bad && v.hours ? [strip(T.yourRows, v.hours.after, { cls: 'fixed', by: shiftOf(v.hours.before, v.hours.after), note: T.after, quiet: 0 })] : []));
  look();
  question(noTime);
  $('orderBox').hidden = !((bad || v.wanted) && v.orderUnsure);
  $('order').value = state.order;
  $('blocks').replaceChildren(...v.blocks.map((b, i) => blockView(b, i, many)));
  effect();
  $('alsoBox').hidden = !v.others.length || !v.wanted;
  $('alsoBox').lastElementChild.textContent = T.also(v.others.join(', '));
  $('also').checked = state.also;
  more();

  $('take').hidden = !bad && !v.wanted;
  const asks = bad && !v.wanted && !state.zone && !state.hours.some(Boolean);   // first the question, then the buttons
  $('goAsk').hidden = !asks;
  $('save').hidden = asks;
  $('save').disabled = $('copy').disabled = !v.ready;
  $('copy').hidden = asks || v.outs.length > 1 || !!sheet;
  // Copying must work for every file: a phone may have no good place to save to.
  $('copies').replaceChildren(...(v.outs.length > 1 ? v.outs : []).map((o, i) => button(T.copyOf(o.name), () => copyOut(i))));
  status(v.ready ? v.files ? T.repairedIn(v.changed, v.outs.map(o => o.name).join(', ')) : sheet ? T.ready(v.changed) : T.saveNote : v.wanted ? T.needOrder : asks ? '' : T.nothing);
  replyView();
}
/** How far to slide: the shift that best lays the old day over the new one. */
function shiftOf(before, after) {
  let best = 0, most = -1;
  for (let k = -12; k <= 12; k++) { const s = after.reduce((t, x, h) => t + x * before[(h + k + 24) % 24], 0); if (s > most) { most = s; best = k; } }
  return best;
}
function stripsOf(b, quiet) {
  const rest = view.rest, c = b.choice, other = c && c.side === 'rest', note = b.range ? T.sideNow(b.range) : '';
  const fixed = (name, was, now) => strip(name, now, { cls: 'fixed', by: shiftOf(was, now), note: T.after, quiet: other ? null : quiet });
  if (!rest) return [];
  return [other ? strip(T.otherRows, b.moved, { cls: 'fixed', by: shiftOf(rest.counts, b.moved), note: T.after, quiet: (quiet - shiftOf(rest.counts, b.moved) + 24) % 24 }) : strip(T.otherRows, rest.counts, { quiet }),
    c && !other ? strip(T.yourRows, b.moved, { cls: 'fixed', by: shiftOf(b.counts, b.moved), note: T.after, quiet }) : strip(T.yourRows, b.counts, { cls: other ? '' : 'odd', note: other ? '' : note, quiet: other ? (quiet - shiftOf(rest.counts, b.moved) + 24) % 24 : quiet })];
}
/** A piece of the person's own table, with the wrong rows marked in it. */
function look() {
  const { head, rows, time } = view.preview || { rows: [] }, box = $('look');
  box.replaceChildren();
  if (!rows.some(r => r.odd || r.after)) return;
  const t = el('table'), top = el('tr');
  top.append(el('th', T.row), ...(rows[0].cells.map((c, i) => el('th', head ? head[i] : '', i === time ? 'when' : ''))));
  t.append(top);
  rows.forEach(r => {
    const tr = el('tr', null, r.after ? 'fixed' : r.odd ? 'odd' : ''), first = el('td', num(r.row));
    if (r.odd && !r.after) first.append(el('span', ' ' + T.wrongRow, 'sr'));
    tr.append(first, ...r.cells.map((c, i) => { const td = el('td', null, i === time ? 'when' : ''), b = el('bdi', c, i === time ? 't' : ''); td.append(b); if (i === time && r.after) { const n = el('bdi', r.after, 'new'); td.append(n); } return td; }));
    t.append(tr);
  });
  box.append(el('h3', T.inTable), t);
}

/* ---- the one question: where? ---- */
function question(noTime) {
  const v = view, bad = v.verdict === 'blocks', named = v.marks && !bad;
  $('ask').hidden = noTime || !v.plain && !v.marks;
  $('where').textContent = named ? T.whereMarks : bad ? T.whereQ : T.whereMost;
  $('open').hidden = !!state.zone; $('cityIs').hidden = !state.zone;
  if (state.zone) $('cityIs').firstElementChild.textContent = T.cityIs(city(state.zone));
  const offers = [[lastCity(), T.guessLast], [sheetHome, T.guessSheet], [device(), T.guessDevice]].filter(([z], i, all) => z && all.findIndex(o => o[0] === z) === i).slice(0, 2);
  $('guess').textContent = offers.map(([z, say]) => say(city(z))).join(' ');
  $('guesses').replaceChildren(...offers.map(([z], i) => { const b = button(i ? city(z) : T.yesCity(city(z)), () => pick(z), i ? '' : 'main'); b.id = 'guess' + i; return b; }));

  const box = $('exact');
  box.replaceChildren();
  if (!state.zone) return;
  const here = city(state.zone);
  if (v.marks) {
    const l = el('label', null, 'pick'), i = el('input');
    i.type = 'checkbox'; i.id = 'marks'; i.checked = state.marks;
    i.onchange = () => change({ marks: i.checked });
    l.append(i, el('span', T.bring(v.marks.rows, here))); box.append(l);
  }
  if (bad || !v.plain || !(v.moves || v.summer)) return;
  const f = el('fieldset'), at = d => v.verdict === 'flat' || v.plain < 20 ? [] : [clock(d.start), clock(d.end)];
  f.append(el('legend', v.marks ? T.plainQ : T.wholeQ));
  [['', T.asCity(here, ...at(v.day.city))], v.moves && ['utc', T.asUtc(here, ...at(v.day.utc))], v.summer && ['winter', T.asWinter(here)]].filter(Boolean).forEach(([way, text]) => {
    const l = el('label'), i = el('input');
    i.type = 'radio'; i.name = 'whole'; i.id = 'in-' + (way || 'city'); i.checked = state.whole === way;
    i.onchange = () => change({ whole: way });
    l.append(i, el('span', text)); f.append(l);
  });
  box.append(f);
  if (v.never) box.append(el('p', T.never(v.never.n, v.never.row, v.never.cell, here), 'says'));
}
const clock = m => String(Math.floor(m / 60)).padStart(2, '0') + ':' + String(m % 60).padStart(2, '0');
function pick(zone, more) { closeCities(); $('city').value = ''; change({ zone, picks: [], ...more }, 'cityChange'); }
$('cityChange').onclick = () => change({ zone: '', picks: [], whole: '' }, 'city');

/* ---- finding a place by typing ---- */
const plain = s => s.toLowerCase().normalize('NFD').replace(/[\u0300-\u036f\u064b-\u0652]/g, '').replace(/[أإآ]/g, 'ا').replace(/ة/g, 'ه').replace(/ى/g, 'ي').replace(/[_/-]/g, ' ').trim();
let places = null, options = [], active = 0;
function allPlaces() {
  if (places) return places;
  const land = {};
  try {   // which country a zone belongs to, in both languages, where the browser knows it
    const say = ['en', 'ar'].map(l => new Intl.DisplayNames([l], { type: 'region', fallback: 'none' }));
    for (let a = 65; a < 91; a++) for (let b = 65; b < 91; b++) {
      const code = String.fromCharCode(a, b), en = say[0].of(code);
      if (!en) continue;
      const l = new Intl.Locale('und-' + code), zones = l.getTimeZones ? l.getTimeZones() : l.timeZones;
      (zones || []).forEach(z => { land[z] = land[z] || { en, ar: say[1].of(code) }; });
    }
  } catch {}
  const all = [...new Set([...WORDS.cities, ...(Intl.supportedValuesOf ? Intl.supportedValuesOf('timeZone') : [])])].filter(z => z.includes('/') && z !== 'Asia/Calcutta' && !z.startsWith('Etc/'));
  return (places = all.map((zone, i) => { const c = land[zone] || (zone === 'Asia/Kolkata' ? land['Asia/Calcutta'] : null); return { zone, big: i < WORDS.cities.length, land: c, words: [WORDS.city(zone, 'en'), WORDS.city(zone, 'ar').replace(/[\u2068\u2069]/g, ''), c && c.en, c && c.ar].filter(Boolean).map(plain) }; }));
}
function findPlaces(typed) {
  const q = plain(typed);
  if (!q) return [];
  const score = p => { const s = Math.max(...p.words.map((w, i) => w === q ? 5 : w.startsWith(q) ? 4 : (' ' + w).includes(' ' + q) ? 3 : 0)); return s && s + (p.big ? 1.5 : 0); };
  let found = allPlaces().map(p => [score(p), p]).filter(x => x[0]);
  // A whole sentence, such as "all of this is UTC, show it in Muscat": look for a place inside it.
  if (!found.length && q.includes(' ')) found = allPlaces().map(p => [Math.max(0, ...p.words.filter(w => w.length > 2 && (' ' + q + ' ').match(new RegExp('[ ,.،بفو]' + w.replace(/[.*+?^${}()|[\]\\]/g, '\\$&') + '[ ,.،]'))).map(w => w.length)) + (p.big ? .5 : 0), p]).filter(x => x[0] >= 1);
  return found.sort((a, b) => b[0] - a[0]).slice(0, 6).map(x => x[1]);
}
const allUtc = typed => view && view.verdict !== 'blocks' && /utc|gmt/i.test(typed) && /\b(all|every|whole|this)\b|كل|هذ/i.test(typed);
function showCities() {
  const typed = $('city').value, list = $('cityList');
  options = findPlaces(typed); active = 0;
  list.replaceChildren(...options.map((p, i) => {
    const li = el('li'); li.id = 'place' + i; li.setAttribute('role', 'option'); li.setAttribute('aria-selected', String(i === active));
    li.append(el('span', city(p.zone)), el('span', p.land ? p.land[lang] : p.zone.split('/')[0]));
    li.onpointerdown = e => { e.preventDefault(); choosePlace(p); };
    return li;
  }));
  if (typed.trim() && !options.length) list.append(el('li', T.noPlace, 'soft'));
  list.hidden = !typed.trim();
  mark();
}
function mark() {
  const open = !$('cityList').hidden && options.length;
  $('city').setAttribute('aria-expanded', String(!$('cityList').hidden));
  if (open) $('city').setAttribute('aria-activedescendant', 'place' + active); else $('city').removeAttribute('aria-activedescendant');
  [...$('cityList').children].forEach((li, i) => li.setAttribute('aria-selected', String(i === active)));
}
function choosePlace(p) { pick(p.zone, allUtc($('city').value) ? { whole: 'utc' } : {}); }
function closeCities() { $('cityList').hidden = true; mark(); }
$('city').oninput = showCities;
$('city').onfocus = () => { allPlaces(); document.body.classList.add('typing'); $('ask').scrollIntoView({ block: 'start' }); if ($('city').value) showCities(); };
$('city').onblur = () => { document.body.classList.remove('typing'); closeCities(); };
$('city').onkeydown = e => {
  if (e.key === 'Enter') { e.preventDefault(); if (options[active] && !$('cityList').hidden) choosePlace(options[active]); }
  else if (e.key === 'Escape') closeCities();
  else if (/^Arrow(Up|Down)$/.test(e.key) && options.length) { e.preventDefault(); active = (active + (e.key === 'ArrowDown' ? 1 : -1) + options.length) % options.length; mark(); }
};

/* ---- each part that is off ---- */
function says(b, i) {
  if (b.choice && b.choice.hours) return T.setByYou(b.choice.hours);
  if (!state.zone || !b.fit) return '';
  const here = city(state.zone), a = Math.abs(b.fit.min), z = Math.abs(b.fit.max), lo = Math.min(a, z), hi = Math.max(a, z), ahead = b.fit.max <= 0;
  if (view.chosen) return hi ? T.chosenUtc(here, lo, hi, ahead) : T.fitsNone(here);
  if (b.fit.fits === 'block') return T.fitsBlock(here, lo, hi, ahead);
  if (b.fit.fits === 'rest') return T.fitsRest(here, lo, hi, ahead, b.rows, view.rest.n);
  return b.fit.fits === 'either' ? T.fitsEither(lo, hi) : T.fitsNone(here);
}
function fold(id, text, open, ...inside) {
  const d = el('details'); d.id = id;
  d.open = id in openParts ? openParts[id] : open;
  d.ontoggle = () => { if (d.isConnected) openParts[id] = d.open; };
  d.append(el('summary', text), ...inside); return d;
}
function blockView(b, i, many) {
  const box = el('div', null, 'block');
  if (many) { box.append(el('h3', headline(b))); if (typeof b.label === 'string' && b.label && !b.scattered) box.append(el('p', b.label, 'soft')); if (b.why === 'days' && !view.unsure) box.append(el('p', T.weakDays, 'soft')); box.append(...stripsOf(b, view.rest.quiet)); }
  const line = says(b, i);
  if (line) box.append(el('p', line, 'says'));
  const mine = view.chosen, fit = b.fit;
  if (fit && (mine ? fit.min || fit.max : fit.fits === 'rest' || fit.fits === 'either')) {
    const f = el('fieldset');
    f.append(el('legend', T.whatToRepair));
    [['', T.nothingYet], (mine || fit.fits === 'either') && ['block', T.these(b.rows)], !mine && ['rest', T.others(view.rest.n)]].filter(Boolean).forEach(([v, t]) => {
      const l = el('label'), r = el('input');
      r.type = 'radio'; r.name = 'side' + i; r.id = 'side' + i + (v || 'none'); r.checked = (state.picks[i] || '') === v;
      r.onchange = () => { state.picks[i] = v; refresh(r.id); };
      l.append(r, t); f.append(l);
    });
    box.append(f);
  }
  if (!b.seen) {
    const e = el('div', null, 'edges');
    e.append(el('p', T.edges(b.margin), 'soft'));
    [[T.first, 'first'], [T.last, 'last']].forEach(([t, k]) => {
      const l = el('label', t), n = el('input');
      n.type = 'number'; n.inputMode = 'numeric'; n.min = 1; n.value = b[k]; n.id = k + i; l.htmlFor = n.id;
      n.onchange = () => { const v = k === 'first' ? [+n.value, b.last] : [b.first, +n.value]; if (v[1] > v[0]) state.edges[i] = v; refresh(n.id); };
      l.append(n); e.append(l);
    });
    box.append(fold('edges' + i, T.fixEdges, !!state.zone, e));
  }
  const own = el('label', T.ownQ, 'own'), pick = el('select');
  pick.id = 'hours' + i;
  pick.append(new Option(T.choose, ''));
  for (let h = 14; h >= -14; h -= 0.5) if (h) pick.append(new Option(T.ownChoice(h), h));
  pick.value = state.hours[i] || '';
  pick.onchange = () => { state.hours[i] = pick.value; refresh(pick.id); };
  own.append(pick);
  box.append(fold('own' + i, T.knowIt, mine || !!state.hours[i] || !!(fit && !fit.fits), own));
  return box;
}

/* ---- what the repair changes ---- */
function effectLines() {
  const h = view.hours, out = [];
  if (!h) return out;
  out.push(h.peakBefore === h.peakAfter ? T.peakStays(h.peakAfter) : T.peakMoves(h.peakBefore, h.peakAfter));
  if (h.otherDay) out.push(T.dayMoves(h.otherDay));
  return out;
}
const tight = s => s.replace(/-/g, '\u2011').replace(/ /g, '\u00a0');   // a date never breaks over two lines
function effect() {
  const box = $('effect'), one = view.sample && view.sample[0];
  box.replaceChildren();
  if (!view.ready || !view.hours) return;
  const list = el('ul'); effectLines().forEach(t => list.append(el('li', t)));
  box.append(list);
  if (one) { const p = el('p'); p.append(el('b', T.checkOne + ': '), T.checkRow(one.row, tight(one.now), tight(one.after))); box.append(p); }
}

/* ---- more details: how sure, the files side by side, the numbers, the notes ---- */
function more() {
  const v = view, bad = v.verdict === 'blocks', box = $('moreIn'), parts = [], notes = [];
  if (bad && !v.chosen) {
    const why = { city: T.weakText(city(hint() || 'Etc/UTC')), days: T.weakDays, edges: T.weakEdges }[v.why] || T.explain, odds = { city: T.oddsCity, days: T.oddsDays, edges: T.oddsEdges }[v.why] || T.oddsClear;
    parts.push(el('h3', T.howSure), el('p', why), el('p', odds));
  } else if (v.marks) parts.push(el('h3', T.howSure), el('p', T.oddsExact));
  if (v.verdict === 'ok' && hint()) notes.push(T.sharper(city(hint())));
  if (v.fileList.length > 1) parts.push(filesView());
  if (bad) v.blocks.forEach(b => parts.push(chart(b)));
  if (v.skipped.length) notes.push(T.skipped(v.skipped.join(', ')));
  if (bad && v.late) notes.push(T.noteLate(v.late));
  if (v.zoned && bad) notes.push(T.noteZoned(v.zoned));
  if (v.blank) notes.push(T.noteBlank(v.blank));
  if (v.unread) notes.push(T.noteUnread(v.unread));
  if (v.orderMixed) notes.push(T.noteMixed);
  if ((bad || v.wanted) && v.twoColumns) notes.push(T.noteTwo);
  if (v.verdict === 'ok' && v.alone) notes.push(T.noteAlone);
  if (v.twice && v.twice.n) notes.push(T.twice(v.twice.n, v.twice.rows[0]));
  if (v.missing && v.missing.n) notes.push(T.missing(v.missing.n, v.missing.days));
  if (sheetHome && state.zone && Clock.offsetAt(sheetHome, Date.now()) !== Clock.offsetAt(state.zone, Date.now())) notes.push(T.sheetZone(city(sheetHome), city(state.zone)));
  if (notes.length) { const n = el('div'); n.id = 'notes'; n.append(...notes.map(t => el('p', t))); parts.push(n); }
  if (bad && !v.chosen && !sheet) {
    const said = el('p', T.askAiNote, 'soft small'), b = button(T.askAi, async () => { try { await navigator.clipboard.writeText(aiText()); said.textContent = T.askAiDone; } catch { said.textContent = T.copyFailed; } });
    b.id = 'askAi'; b.style.marginTop = '24px'; said.setAttribute('role', 'status'); parts.push(b, said);
  }
  box.replaceChildren(...parts);
  $('more').hidden = !parts.length;
  if (v.chosen) $('more').open = true;
}
const share = c => { const t = c.reduce((s, x) => s + x, 0) || 1; return c.map(x => x / t * 100); };
const aiText = () => { const b = view.blocks[0], line = c => share(c).map(x => x.toFixed(1)).join(' '); return T.aiText({ title: num(b.rows) + ' / ' + num(view.timed) + ' · ' + T.sideNow(b.range), odd: line(b.counts), rest: line(view.rest.counts) }); };
$('goAsk').onclick = () => { $('ask').scrollIntoView({ block: 'center', behavior: matchMedia('(prefers-reduced-motion:reduce)').matches ? 'auto' : 'smooth' }); ($('guess0') || $('city')).focus({ preventScroll: true }); };
$('toFiles').onclick = () => { $('more').open = true; $('files').scrollIntoView({ block: 'start' }); };
function filesView() {
  const box = el('div'); box.id = 'files';
  box.append(el('h3', T.filesTitle), el('p', T.filesText));
  view.fileList.forEach((f, i) => {
    const row = el('div', null, 'f'), foot = el('div', null, 'row'), name = named(f.label), s = strip('', f.counts, { quiet: view.rest ? view.rest.quiet : 0, cls: f.chosen ? 'odd' : '' });
    row.append(el('b', name || T.rowsFrom(f.first, f.last, f.rows)));
    if (name) row.append(el('span', view.filesApart ? T.rowCount(f.rows) : T.rowsFrom(f.first, f.last, f.rows), 'soft'));
    const b = button(f.chosen ? T.takeBack : T.wrongOne, () => change({ chosen: f.chosen ? null : f.key, picks: [], hours: [], edges: [] }).then(() => $('verdict').scrollIntoView({ block: 'start' })));
    b.id = 'file' + i;
    foot.append(el('span', T.between(clock(f.start), clock(f.end)), 'soft'), b);
    s.firstElementChild.remove();
    row.append(s, foot); box.append(row);
  });
  return box;
}

/* ---- the day, hour by hour ---- */
function chart(b) {
  const lines = [[T.lineRest, 'var(--rest)', share(view.rest.counts)], [T.lineOdd, 'var(--odd)', share(b.counts)]];
  if (b.moved) lines.push([b.choice.side === 'rest' ? T.lineRestFixed : T.lineFixed, 'var(--fix)', share(b.moved)]);
  const quiet = view.rest.quiet, wrap = el('div', null, 'chart'), NS = 'http://www.w3.org/2000/svg', svg = document.createElementNS(NS, 'svg'), tip = el('div', null, 'tip');
  const add = (tag, at, text) => { const e = document.createElementNS(NS, tag); for (const k in at) e.setAttribute(k, at[k]); if (text) e.textContent = text; svg.append(e); return e; };
  tip.hidden = true;
  svg.setAttribute('role', 'img');
  svg.setAttribute('aria-label', T.chartLabel);
  const top = Math.ceil(Math.max(...lines.flatMap(l => l[2])) / 2) * 2, H = 220, A = 26, B = 192;
  let W = 0, cross = null;
  const x = h => 2 + h / 23 * (W - 4), y = v => B - v / top * (B - A);
  const paint = () => {
    W = svg.clientWidth; if (!W) return;
    svg.replaceChildren(); svg.setAttribute('viewBox', `0 0 ${W} ${H}`);
    const step = (W - 4) / 23, bands = quiet + 5 > 23 ? [[quiet, 23], [0, (quiet + 5) % 24]] : [[quiet, quiet + 5]];
    const wide = bands.reduce((m, z) => z[1] - z[0] > m[1] - m[0] ? z : m);
    bands.forEach(([a, z]) => { const l = Math.max(0, x(a) - step / 2), r = Math.min(W, x(z) + step / 2); add('rect', { x: l, y: A - 22, width: r - l, height: B - A + 22, fill: 'var(--night)' }); });
    add('text', { x: Math.max(6, x(wide[0]) - step / 2 + 8), y: A - 6 }, T.asleep);
    add('line', { x1: 0, x2: W, y1: B, y2: B, stroke: 'var(--line)' });
    [0, 6, 12, 18].forEach(h => add('text', { x: x(h), y: B + 20, 'text-anchor': h ? 'middle' : 'start' }, h + ':00'));
    lines.forEach(([, colour, v], n) => add('path', { d: v.map((s, h) => (h ? 'L' : 'M') + x(h).toFixed(1) + ' ' + y(s).toFixed(1)).join(''), fill: 'none', stroke: colour, 'stroke-width': n ? 2.5 : 2, 'stroke-linejoin': 'round' }));
    cross = add('line', { y1: A - 22, y2: B, stroke: 'var(--soft)', visibility: 'hidden' });
  };
  new ResizeObserver(paint).observe(svg);
  svg.onpointermove = svg.onpointerdown = e => {
    const h = Math.max(0, Math.min(23, Math.round((e.offsetX - 2) / (W - 4) * 23)));
    cross.setAttribute('x1', x(h)); cross.setAttribute('x2', x(h)); cross.setAttribute('visibility', 'visible');
    tip.replaceChildren(el('b', T.hourSpan(h)), ...lines.map(([t, c, v]) => { const d = el('div'), k = el('i'); k.style.cssText = `display:inline-block;width:14px;height:3px;margin-inline-end:7px;vertical-align:middle;background:${c}`; d.append(k, el('b', v[h].toFixed(1) + '%'), ' ' + t); return d; }));
    tip.hidden = false;
    tip.style.left = Math.max(0, Math.min(W - tip.offsetWidth, x(h) + (x(h) > W / 2 ? -tip.offsetWidth - 12 : 12))) + 'px';
  };
  svg.onpointerleave = () => { tip.hidden = true; if (cross) cross.setAttribute('visibility', 'hidden'); };
  const keys = el('div', null, 'keys');
  lines.forEach(([t, c]) => { const k = el('span'), i = el('i'); i.style.background = c; k.append(i, t); keys.append(k); });
  const more = el('details'), t = el('table'), line = (tag, cells) => { const r = el('tr'); cells.forEach(c => { const e = el(tag); e.append(el('bdi', c)); r.append(e); }); return r; };
  more.append(el('summary', T.numbers), t);
  t.append(line('th', [T.hour, ...lines.map(l => l[0])]), ...Array.from({ length: 24 }, (_, h) => line('td', [h + ':00', ...lines.map(l => l[2][h].toFixed(1) + '%')])));
  wrap.append(svg, tip, keys, more);
  return wrap;
}

/* ---- the same repair as last time ---- */
const mark2 = () => view.verdict + '|' + view.blocks.map(b => named(b.label)).join('|');
function repeat() {
  const last = memory.get('last'), same = !sheet && !loaded.sample && last && last.zone && !state.zone && !state.chosen && last.heads && last.heads === view.heads && last.mark === mark2();
  $('repeat').hidden = !same;
  if (!same) return;
  $('repeatText').textContent = T.repeatTitle(last.d) + ' ' + T.repeatHow(city(last.zone));
  $('repeatGo').onclick = () => change({ zone: last.zone, picks: last.picks || [], hours: last.hours || [], whole: last.whole || '', marks: last.marks !== false, also: !!last.also }, 'cityChange');
}
function remember() {
  if (sheet || loaded.sample) return;
  const p = memory.get('past') || { n: 1, fixed: 0 };
  if (!saved) memory.set('past', { ...p, fixed: p.fixed + 1 });
  memory.set('last', { d: today(), zone: state.zone || lastCity(), heads: view.heads, mark: mark2(), picks: state.picks, hours: state.hours, whole: state.whole, marks: state.marks, also: state.also });
}

/* ---- taking it away ---- */
function status(t) { $('status').textContent = t; }
async function copyOut(i, where) {
  const say = where || status, c = await call('copy', i);
  try { await navigator.clipboard.writeText(c.text); say(T.copied(c.rows, c.columns)); remember(); saved = saved || { text: T.copied(c.rows, c.columns), files: [] }; return true; }
  catch { say(T.copyFailed); return false; }
}
$('copy').onclick = async () => { if (await copyOut(0)) finish({ text: $('status').textContent, files: [] }); };
function download(filename, blob) { const a = el('a'); a.href = URL.createObjectURL(blob); a.download = filename; a.click(); setTimeout(() => URL.revokeObjectURL(a.href), 2e4); }
$('save').onclick = async () => {
  if (sheet) return write();
  $('save').disabled = true;
  const files = (await call('save', 'sample')).map(f => ({ ...f, data: new Blob([f.data], { type: f.type }) }));
  files.forEach(f => download(f.filename, f.data));
  $('save').disabled = false;
  remember();
  finish({ text: T.saved(files.map(f => f.filename).join(', '), files.some(f => f.book)), files });
};

/* ---- done ---- */
let picture = null;
function finish(what) {
  if (!what) return;
  saved = what;
  $('doneChip').textContent = T.after; $('doneTitle').textContent = T.doneTitle(view.changed);
  $('doneText').textContent = what.text;
  const say = t => { $('doneText').textContent = t; }, asFiles = () => what.files.map(f => new File([f.data], f.filename, { type: f.type }));
  const can = list => { try { return !!(navigator.canShare && list.length && navigator.canShare({ files: list })); } catch { return false; } };
  const give = async (list, title) => { try { await navigator.share({ files: list, title }); } catch (e) { if (e.name !== 'AbortError') list.forEach(f => download(f.name, f)); } };
  drawPicture().then(blob => {
    picture = new File([blob], 'clockdoctor.png', { type: 'image/png' });
    $('pic').src = URL.createObjectURL(blob); $('pic').alt = T.doneTitle(view.changed) + ' ' + effectLines().join(' ');
  });
  const keep = [[T.picture, () => can([picture]) && matchMedia('(pointer:coarse)').matches ? give([picture], 'ClockDoctor') : download('clockdoctor.png', picture), 'doPicture'], [T.report, report, 'doReport'], [T.remind, () => { reminder(); say(T.remindDone); }, 'doRemind']];
  if (what.files.length && can(asFiles())) keep.unshift([T.share, () => give(asFiles(), 'ClockDoctor'), 'doShare', 'main']);
  if (view.outs.length < 2) keep.splice(1, 0, [T.copy, () => copyOut(0, say), 'doCopy']);
  $('keep').replaceChildren(...keep.map(([t, go, id, cls]) => { const b = button(t, go, cls); b.id = id; return b; }));
  const utc = view.whole === 'utc' || view.blocks.some(b => b.choice && !b.choice.hours) || view.exactMarks && view.marks.names[0] === 'UTC';
  $('stopText').textContent = T.stopText(utc);
  const acts = [[T.again, again, 'main', 'doAgain'], [T.back, () => { only('result'); $('verdict').querySelector('h2').focus(); scrollTo(0, 0); }, '', 'doBack'], [T.undo, undo, '', 'doUndo']];
  $('next').replaceChildren(...acts.map(([t, go, cls, id]) => { const b = button(t, go, cls); b.id = id; return b; }));
  if (!$('done').hidden) return;
  only('done'); scrollTo(0, 0); $('doneTitle').focus({ preventScroll: true });
}
async function undo() {
  saved = null; only('result');
  await change({ zone: '', picks: [], hours: [], edges: [], whole: '', also: false });
  status(T.undone); $('verdict').querySelector('h2').focus({ preventScroll: true }); $('take').hidden = false;
}
function again() {
  if (sheet) return pull();
  view = null; loaded = null; saved = null; turn++; state = fresh();
  $('paste').value = ''; $('trouble').hidden = true; $('repeat').hidden = true; idle(); only('idle'); scrollTo(0, 0); $('sample').focus({ preventScroll: true });
}
$('again').onclick = again;

/** Two days drawn one over the other: as the table said, and as it was. */
function drawPicture() {
  const c = document.createElement('canvas'), g = c.getContext('2d'), W = c.width = 1200, H = c.height = 900, face = getComputedStyle(document.body).fontFamily, right = lang === 'ar', X = right ? W - 70 : 70;
  const text = (t, x, y, size, colour, weight = 600, align = 'start') => { g.font = `${weight} ${size}px ${face}`; g.fillStyle = colour; g.direction = right ? 'rtl' : 'ltr'; g.textAlign = align; let s = size; while (g.measureText(t).width > W - 140 && s > 20) { s -= 2; g.font = `${weight} ${s}px ${face}`; } g.fillText(t, x, y); };
  g.fillStyle = '#14343b'; g.fillRect(0, 0, W, H);
  const { partBefore: before, partAfter: after } = view.hours, lines = effectLines();
  text(T.doneTitle(view.changed), X, 112, 60, '#fff', 750);
  text(lines[lines.length - 1], X, 172, 34, '#cfe0e2', 500);
  [[T.picBefore, before, '#ff8f66', 250], [T.picAfter, after, '#79bff5', 540]].forEach(([name, counts, colour, y]) => {
    const top = Math.max(...counts), w = (W - 140) / 24;
    g.fillStyle = '#0c262c'; g.fillRect(70, y + 20, W - 140, 200);
    counts.forEach((v, h) => { g.fillStyle = colour; g.fillRect(70 + h * w + 3, y + 220 - v / top * 184, w - 6, v / top * 184); });
    text(name, X, y, 34, colour, 700);
  });
  [0, 6, 12, 18].forEach(h => { g.direction = 'ltr'; g.textAlign = 'left'; g.font = `500 26px ${face}`; g.fillStyle = '#b9ced2'; g.fillText(h + ':00', 70 + h * (W - 140) / 24, 796); });
  g.direction = 'ltr'; g.textAlign = 'left'; g.font = `600 26px ${face}`; g.fillStyle = '#b9ced2'; g.fillText('ClockDoctor · jssrom.github.io/clock-doctor', 70, 854);
  return new Promise(ok => c.toBlob(ok, 'image/png'));
}
/** A page for a manager or an accountant. The browser prints it or keeps it as a PDF. */
function report() {
  const box = $('report'), v = view, add = (h, ...lines) => { box.append(el('h2', h), ...lines.filter(Boolean).map(t => el('p', t))); };
  box.replaceChildren(el('h1', T.reportTitle));
  add(T.reportFile, loaded.sample ? T.sampleName : v.name || T.pasted, $('extra').textContent);
  add(T.reportDate, today());
  add(T.reportFound, T.chip[chipOf()] + '. ' + title());
  add(T.reportFix, T.doneTitle(v.changed), state.zone ? T.cityIs(city(state.zone)) : '', ...v.blocks.map((b, i) => says(b, i)));
  add(T.reportBusy, ...effectLines());
  const img = el('img'); img.src = $('pic').src; img.alt = ''; box.append(img, el('h2', T.reportRows));
  const t = el('table'), line = (tag, cells) => { const r = el('tr'); cells.forEach(c => { const e = el(tag); e.append(el('bdi', c)); r.append(e); }); return r; };
  t.append(line('th', [T.row, T.now, T.after]), ...(v.sample || []).map(s => line('td', [num(s.row), s.now, s.after])));
  box.append(t); add(T.reportHow, T.reportHowText);
  print();
}
/** A monthly event for the phone's own calendar. No account, nothing sent. */
function reminder() {
  const d = new Date(), day = Math.min(28, d.getDate()), next = new Date(d.getFullYear(), d.getMonth() + 1, day), p = n => String(n).padStart(2, '0'), stamp = d.toISOString().replace(/[-:]|\.\d+/g, '');
  const start = `${next.getFullYear()}${p(next.getMonth() + 1)}${p(day)}`;
  const text = ['BEGIN:VCALENDAR', 'VERSION:2.0', 'PRODID:-//ClockDoctor//EN', 'BEGIN:VEVENT', `UID:${stamp}@clockdoctor`, `DTSTAMP:${stamp}`, `DTSTART:${start}T090000`, `DTEND:${start}T091500`, 'RRULE:FREQ=MONTHLY', 'SUMMARY:' + T.calTitle, 'URL:https://jssrom.github.io/clock-doctor/', 'END:VEVENT', 'END:VCALENDAR'].join('\r\n') + '\r\n';
  download('clockdoctor-reminder.ics', new Blob([text], { type: 'text/calendar' }));
}

/* ---- an answer to send back, for a link that ends in ?ask: what was found, never what was in the table ---- */
function replyView() {
  $('reply').hidden = !params.has('ask');
  if ($('reply').hidden) return;
  const v = view, bad = v.verdict === 'blocks', mine = v.chosen, asks = [bad && !mine && ['knew', T.askKnew], bad && ['right', T.askRight], v.timed !== undefined && ['next', T.askNext]].filter(Boolean);
  const summary = () => {
    const say = k => asks.some(a => a[0] === k) && answers[k] ? T[answers[k]] : '', fits = bad && state.zone && !mine ? v.blocks.map(b => b.fit && b.fit.fits) : [];
    $('replySaid').textContent = '';
    $('summary').textContent = T.reply({ rows: v.timed || 0, files: v.files || 1, how: mine ? 'hand' : v.unsure ? 'weak' : 'firm', found: v.blocks.map(b => ({ rows: b.rows, range: b.range })), why: bad ? '' : title(),
      city: bad && state.zone ? city(state.zone) : '', utc: fits.length ? fits.some(Boolean) : null, knew: say('knew'), right: say('right'), next: say('next') });
  };
  $('asks').replaceChildren(...asks.map(([key, text]) => {
    const f = el('fieldset'), row = el('div', null, 'row');
    f.append(el('legend', text), row);
    ['yes', 'no', 'unsureYet'].forEach(a => {
      const l = el('label'), i = el('input');
      i.type = 'radio'; i.name = 'ask-' + key; i.id = 'ask-' + key + '-' + a; i.checked = answers[key] === a;
      i.onchange = () => { answers[key] = a; summary(); };
      l.append(i, T[a]); row.append(l);
    });
    return f;
  }));
  summary();
}
$('replyCopy').onclick = async () => {
  try { await navigator.clipboard.writeText($('summary').textContent); $('replySaid').textContent = T.replyDone; }
  catch { getSelection().selectAllChildren($('summary')); }   // copying refused: at least select it
};

/* ---- events ---- */
const openFiles = list => { if (list.length) begin({ files: [...list] }); };
addEventListener('paste', e => {
  if ($('idle').hidden || sheet || e.target.closest && e.target.closest('input')) return;
  const files = e.clipboardData && [...e.clipboardData.files], t = e.clipboardData && e.clipboardData.getData('text/plain');
  if (t && t.includes('\n')) { e.preventDefault(); begin({ text: t }); } else if (files && files.length) { e.preventDefault(); openFiles(files); }
});
let wait; $('paste').addEventListener('input', () => { clearTimeout(wait); wait = setTimeout(() => { const t = $('paste').value; if (t.split('\n').length > 5) begin({ text: t }); }, 700); });
$('file').onchange = async e => { const list = [...e.target.files]; e.target.value = ''; openFiles(list); };
$('also').onchange = e => change({ also: e.target.checked });
addEventListener('dragover', e => e.preventDefault());
addEventListener('drop', e => { e.preventDefault(); if (!sheet) openFiles(e.dataTransfer.files); });
$('sample').onclick = () => begin({ sample: true });
$('col').onchange = e => change({ ...fresh(), zone: state.zone, col: e.target.value });
$('order').onchange = e => change({ order: e.target.value, edges: [] });
$('more').addEventListener('toggle', () => { openParts.more = $('more').open; });
$('lang').onclick = () => {
  const next = lang === 'ar' ? 'en' : 'ar';
  try { localStorage.setItem('clockdoctor-lang', next); } catch {}
  if (sheet || location.hash === '#' + next) speak(next); else location.hash = next;
};
addEventListener('hashchange', () => { if (wanted() !== lang) speak(wanted()); });

/* ---- as a sidebar in Google Sheets ---- */
let sheetId = null;
function pull() {
  only('working'); $('loaded').hidden = false; $('colBox').hidden = true;
  $('again').disabled = true; $('stage').textContent = T.reading;
  const done = () => { $('again').disabled = false; };
  sheet.run.withSuccessHandler(d => {
    done(); sheetId = d.id; sheetHome = d.zone || ''; view = null;
    let kept = null; try { kept = localStorage.getItem('clockdoctor-lang'); } catch {}
    speak(kept || d.lang);
    begin({ rows: d.rows, name: d.name });
  }).withFailureHandler(() => { done(); $('stage').textContent = T.failed; }).readForSidebar();
}
async function write() {
  const columns = await call('writes');
  $('save').disabled = true; status(T.writing);
  sheet.run.withSuccessHandler(d => status(d.ok ? T.written(d.changed, d.column) : T.moved)).withFailureHandler(() => status(T.failed)).writeColumns({ id: sheetId, changed: view.changed, columns });
}

speak(wanted());
if (sheet) { document.body.classList.add('sheet'); document.documentElement.dataset.theme = 'light'; pull(); }
else {
  only('idle');
  if (/^https?:$/.test(location.protocol) && 'serviceWorker' in navigator) {
    // Works with no internet after the first visit, and as an app on the Home Screen.
    [['manifest', 'app.webmanifest'], ['apple-touch-icon', 'icons/apple-touch-icon.png']].forEach(([rel, href]) => { const l = el('link'); l.rel = rel; l.href = href; document.head.append(l); });
    navigator.serviceWorker.register('sw.js').catch(() => {});
    // A file shared to the app from Mail or WhatsApp waits here (Android), or comes with the launch (computers).
    if (params.has('shared')) caches.open('clockdoctor-shared').then(async c => {
      const files = [];
      for (const r of await c.keys()) { const x = await c.match(r); files.push(new File([await x.blob()], decodeURIComponent(x.headers.get('x-name') || 'file'))); await c.delete(r); }
      history.replaceState(null, '', location.pathname + location.hash);
      openFiles(files);
    }).catch(() => {});
    if ('launchQueue' in window) launchQueue.setConsumer(async p => { if (p.files && p.files.length) openFiles(await Promise.all(p.files.map(f => f.getFile()))); });
  }
}
}
