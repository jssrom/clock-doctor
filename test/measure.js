/*
 * How often is ClockDoctor right? Builds tables with a known error and counts.
 *
 *   node test/measure.js                      invented rhythms
 *   node test/measure.js a.tsv b.tsv          real times: many people in every part
 *   node test/measure.js --solo a.tsv b.tsv   real times: each part is one project, often
 *                                             mostly one person (the hard case)
 *
 * A line is "2026-11-03T17:32:00<tab>person". Any git history gives real ones, since a
 * commit carries the wall time where its author sat:
 *   git log --no-merges --format='%aI%x09%ae' | sed -E 's/(Z|[+-][0-9:]{5})\t/\t/'
 *
 * Every table is stacked from parts, each in time order, like pasted exports. One part
 * is then rewritten as if its system had stored another zone. The city given to utcFit
 * is always the right one, so these numbers do not cover a person who picks a wrong city.
 */
'use strict';
var fs = require('fs'), path = require('path');
var Clock = require('../clock.js');

var seed = 20261225;
function rnd() { // mulberry32: same tables on every run
  seed = (seed + 0x6D2B79F5) | 0;
  var t = Math.imul(seed ^ (seed >>> 15), 1 | seed);
  t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t;
  return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
}
function pick(a) { return a[Math.floor(rnd() * a.length)]; }

/* People active from about `open` to `close`, with a peak or two and a trickle at night. */
function invented(n, start, days) {
  var open = 6 + rnd() * 3, close = 20 + rnd() * 4, peak = 10 + rnd() * 9, night = 0.02 + rnd() * 0.05, out = [];
  while (out.length < n) {
    var h = rnd() * 24, inside = h > open && h < close;
    var w = inside ? 0.45 + 0.55 * Math.exp(-Math.pow((h - peak) / 3.2, 2)) : night;
    if (rnd() < w) out.push(start + Math.floor(rnd() * days) * 864e5 + Math.floor(h * 3600) * 1000);
  }
  return out.sort(function (a, b) { return a - b; });
}

var solo = process.argv.indexOf('--solo') > 0;
var files = process.argv.slice(2).filter(function (a) { return a[0] !== '-'; });
var pools = files.map(function (f) {
  var rows = fs.readFileSync(f, 'utf8').split('\n').filter(Boolean).map(function (l) {
    return { t: Date.parse(l.slice(0, 19) + 'Z'), who: l.split('\t')[1] || '' };
  }).filter(function (x) { return x.t === x.t; }).sort(function (a, b) { return a.t - b.t; });
  return { name: path.basename(f).replace(/\..*/, ''), rows: rows };
});
var people = {};
pools.forEach(function (p) {
  p.rows.forEach(function (x) { (people[p.name + x.who] || (people[p.name + x.who] = [])).push(x.t); });
});
people = Object.keys(people).map(function (k) { return people[k]; });

function part(n, same) {
  if (!pools.length) return invented(n, Date.UTC(2026, 9, 5), 60);
  var i, out = [];
  if (solo) {
    var p = same || pick(pools);
    i = Math.floor(rnd() * (p.rows.length - n));
    out = p.rows.slice(i, i + n).map(function (x) { return x.t; });
  } else while (out.length < n) { // a crowd: nobody gives more than 12 rows
    var who = pick(people), take = Math.min(12, who.length, n - out.length);
    for (i = 0; i < take; i++) out.push(pick(who));
  }
  // Keep the hour and minute, but put everything in the same two months.
  var from = Date.UTC(2026, 9, 5);
  return out.map(function (t) { return from + Math.floor(rnd() * 60) * 864e5 + t % 864e5; })
    .sort(function (a, b) { return a - b; });
}

function stamp(ms) { return new Date(ms).toISOString().slice(0, 19).replace('T', ' '); }
function localToUtc(zone, wall) {
  var u = wall - Clock.offsetAt(zone, wall) * 60000;
  return wall - Clock.offsetAt(zone, u) * 60000;
}
function build(parts, label) {
  var lines = [label ? 'Branch,Time' : 'Time'];
  parts.forEach(function (p, i) { p.forEach(function (t) { lines.push((label ? 'B' + i + ',' : '') + stamp(t)); }); });
  return Clock.readTable(lines.join('\n'));
}
function layout() {
  var k = pick([2, 3, 4, 5]), size = pick([300, 500, 700]), same = solo && rnd() < 0.5 ? pick(pools) : null, out = [];
  for (var i = 0; i < k; i++) out.push(part(Math.round(size * (0.8 + rnd() * 0.4)), same));
  return out;
}

var N = 400;
function row(name, a, b, note) {
  console.log(name.padEnd(62) + (a + ' of ' + b).padStart(12) + (note ? '   ' + note : ''));
}
console.log((pools.length ? 'Real times, ' + (solo ? 'one project per part: ' : 'many people per part: ') + pools.map(function (p) { return p.name; }).join(', ') : 'Invented rhythms') + '\n');

/* 1. Clean tables: any alarm is a false alarm. */
[true, false].forEach(function (label) {
  var bad = 0, i;
  for (i = 0; i < N; i++) if (Clock.analyse(build(layout(), label)).blocks.length) bad++;
  row('False alarms, clean tables' + (label ? '' : ', no label column'), bad, N);
});

(function () {
  var bad = 0, i;
  for (i = 0; i < N; i++) if (Clock.analyse(build([part(2000)], false)).blocks.length) bad++;
  row('False alarms, one continuous file', bad, N);
})();

/* 2. One part in UTC. */
['America/New_York', 'America/Los_Angeles', 'America/Sao_Paulo', 'Asia/Muscat', 'Asia/Kolkata', 'Asia/Tokyo', 'Australia/Sydney', 'Europe/Berlin']
  .forEach(function (zone) {
    var found = 0, fit = 0, exact = 0, wrong = 0, inRange = 0, other = 0, i, n = N / 4;
    for (i = 0; i < n; i++) {
      var parts = layout(), j = Math.floor(rnd() * parts.length), truth = parts.map(function (p) { return p.slice(); });
      parts[j] = parts[j].map(function (t) { return localToUtc(zone, t); });
      var from = 0, x;
      for (x = 0; x < j; x++) from += parts[x].length;
      var r = Clock.analyse(build(parts, true));
      if (!r.blocks.length) continue;
      var b = r.blocks[0], swap = parts.length === 2 && b.from !== from;
      if (r.blocks.length > 1 || !swap && (b.from !== from || b.to !== from + parts[j].length)) { other++; if (process.env.DBG) console.log('OTHER', zone, 'truth', from, from + parts[j].length, 'parts', parts.map(function (p) { return p.length; }).join(), 'got', r.blocks.map(function (b) { return b.from + '-' + b.to + (b.seen ? '' : '~') + ' k' + b.match.best + ' g' + b.match.gain.toFixed(2) + ' l' + (b.match.left / b.match.before).toFixed(2); }).join(' ; ')); continue; }
      found++;
      var off = -Clock.offsetAt(zone, parts[j][0]) / 60 * (swap ? -1 : 1), g = b.match;
      if ([off, off - 24, off + 24].some(function (o) { return o >= g.lo - 0.5 && o <= g.hi + 0.5; })) inRange++;
      var f = Clock.utcFit(r, b, zone).fits;
      if (f === null) continue;
      if (f !== 'either' && f !== (swap ? 'rest' : 'block')) { wrong++; continue; }
      fit++;
      var fixed = Clock.repair(r, [{ from: 'utc', zone: zone, side: swap ? 'rest' : 'block' }]);
      var want = [].concat.apply([], truth).map(stamp);
      if (process.env.DBG) want.some(function (w, q) { if (w !== fixed.cells[q + 1] && !lost(zone, w)) { console.log('DBG', zone, q, w, fixed.cells[q + 1], b.from, b.to, from, swap, r.blocks.length, r.at.length, want.length); return true; } });
      if (want.every(function (w, q) { return w === fixed.cells[q + 1] || lost(zone, w); })) exact++;
    }
    row('One part in UTC, ' + zone, found, n, 'UTC recognised ' + fit + ', exact ' + exact + ', wrong side ' + wrong +
      ', true gap in range ' + inRange + ', wrong rows ' + other);
  });
// Wall times that a clock change skips or repeats cannot come back exactly.
function lost(zone, w) {
  var t = Date.parse(w.replace(' ', 'T') + 'Z');
  return Clock.offsetAt(zone, t - 864e5) !== Clock.offsetAt(zone, t + 864e5);
}

(function () {
  var right = 0, wrong = 0, i, n = N / 4;
  for (i = 0; i < n; i++) {
    var parts = [], bad = {}, at = 0, want = [];
    while (parts.length < 5) parts.push(part(700));
    bad[Math.floor(rnd() * 5)] = 1;
    while (Object.keys(bad).length < 2) bad[Math.floor(rnd() * 5)] = 1;
    parts.forEach(function (p, j) {
      if (bad[j]) { parts[j] = p.map(function (t) { return localToUtc('America/New_York', t); }); want.push(at + '-' + (at + p.length)); }
      at += p.length;
    });
    var got = Clock.analyse(build(parts, true)).blocks.map(function (b) { return b.from + '-' + b.to; }).join();
    if (got === want.join() || got === want[0].split('-')[0] + '-' + want[1].split('-')[1]) right++; else if (got) wrong++;
  }
  row('Two of five parts in UTC, America/New_York', right, n, 'only one of them, or wrong rows ' + wrong);
})();

/* 3. One part in some other zone, not UTC: calling it UTC would be a mistake. */
(function () {
  var pairs = [['America/New_York', 'Asia/Tokyo'], ['America/New_York', 'Asia/Kolkata'], ['Asia/Muscat', 'America/New_York'],
    ['Asia/Muscat', 'Australia/Sydney'], ['America/Los_Angeles', 'Europe/Berlin'], ['America/New_York', 'America/Los_Angeles']];
  pairs.forEach(function (pr) {
    var seen = 0, mixed = 0, i, n = N / 4;
    for (i = 0; i < n; i++) {
      var parts = layout(), j = Math.floor(rnd() * parts.length);
      parts[j] = parts[j].map(function (t) { var u = localToUtc(pr[0], t); return u + Clock.offsetAt(pr[1], u) * 60000; });
      var r = Clock.analyse(build(parts, true));
      if (!r.blocks.length) continue;
      seen++;
      if (r.blocks.some(function (b) { return Clock.utcFit(r, b, pr[0]).fits; })) mixed++;
    }
    row('Called UTC, really ' + pr[1] + ' in ' + pr[0], mixed, n, 'alarm raised ' + seen);
  });
})();

/* 4. Same error, no label column and no jump back in time: borders must be guessed. */
(function () {
  var found = 0, off = [], i, n = N / 4;
  for (i = 0; i < n; i++) {
    var p = part(2000).slice(), a = 500 + Math.floor(rnd() * 300), z = a + 600;
    for (var q = a; q < z; q++) p[q] = localToUtc('America/New_York', p[q]);
    var r = Clock.analyse(build([p], false));
    if (r.blocks.length !== 1) continue;
    found++;
    off.push(Math.abs(r.blocks[0].from - a), Math.abs(r.blocks[0].to - z));
  }
  off.sort(function (x, y) { return x - y; });
  row('UTC run inside one continuous file', found, n, 'edge off by ' + off[off.length >> 1] + ' rows (median), ' + off[Math.floor(off.length * 0.95)] + ' (95%)');
})();

/* 5. Rows of several files mixed together, as after sorting by time. Only a column tells them apart. */
(function () {
  function table(rows) {
    rows.sort(function (a, b) { return a[1] - b[1]; });
    return Clock.readTable('Group,Time\n' + rows.map(function (r) { return r[0] + ',' + stamp(r[1]); }).join('\n'));
  }
  function near(h, centre, width) { var d = Math.min(Math.abs(h - centre), 24 - Math.abs(h - centre)); return Math.exp(-Math.pow(d / width, 2)); }
  // Columns that have nothing to do with a clock, or that follow the hour for an honest reason.
  var honest = {
    'a random payment type': function () { return pick(['cash', 'card', 'app']); },
    'morning or afternoon': function (h) { return h < 12 ? 'AM' : 'PM'; },
    'three shifts': function (h) { return h >= 6 && h < 14 ? 'early' : h >= 14 && h < 22 ? 'late' : 'night'; },
    'meals': function (h) { return h >= 5 && h < 11 ? 'breakfast' : h >= 11 && h < 16 ? 'lunch' : 'dinner'; },
    'products with their own hours': function (h) { var c = near(h, 8, 4), d = near(h, 20, 4), x = rnd() * (c + d + 0.5); return x < c ? 'coffee' : x < c + d ? 'dinner' : 'snack'; },
    'weekday or weekend': function (h, t) { var d = new Date(t).getUTCDay(); return d === 0 || d === 6 ? 'weekend' : 'weekday'; }
  };
  Object.keys(honest).forEach(function (k) {
    var bad = 0, i, n = N / 2;
    for (i = 0; i < n; i++) {
      var rows = part(2500).map(function (t) { return [honest[k](Clock.hourOf(t), t), t]; });
      if (Clock.analyse(table(rows)).blocks.length) bad++;
    }
    row('False alarms, mixed rows with ' + k, bad, n);
  });
  (function () {
    var bad = 0, i, n = N / 2;
    for (i = 0; i < n; i++) {
      var rows = [];
      layout().forEach(function (p, j) { p.forEach(function (t) { rows.push(['B' + j, t]); }); });
      if (Clock.analyse(table(rows)).blocks.length) bad++;
    }
    row('False alarms, clean files mixed together', bad, n);
  })();
  ['America/New_York', 'Asia/Muscat', 'Asia/Tokyo'].forEach(function (zone) {
    var right = 0, wrong = 0, i, n = N / 4;
    for (i = 0; i < n; i++) {
      var parts = layout(), j = Math.floor(rnd() * parts.length), rows = [];
      parts.forEach(function (p, x) { p.forEach(function (t) { rows.push(['B' + x, x === j ? localToUtc(zone, t) : t]); }); });
      var got = Clock.analyse(table(rows)).blocks.map(function (b) { return b.label; }).join();
      if (got === 'Group: B' + j || parts.length === 2 && got === 'Group: B' + (1 - j)) right++; else if (got) wrong++;
    }
    row('One mixed file in UTC, ' + zone, right, n, 'wrong rows ' + wrong);
  });
})();

/* 6. The city is known (the page takes it from the device until told otherwise). */
(function () {
  var cities = ['Asia/Muscat', 'Asia/Riyadh', 'America/New_York', 'America/Sao_Paulo', 'Asia/Kolkata', 'Asia/Tokyo'];
  function tally(label, n, make) {
    var firm = 0, weak = 0, wrong = 0, i;
    for (i = 0; i < n; i++) {
      var x = make(), r = Clock.analyse(x.table, { city: x.city });
      if (!r.blocks.length) continue;
      if (x.right && !x.right(r)) { wrong++; continue; }
      if (r.unsure) weak++; else firm++;
    }
    row(label, firm + weak, n, 'firm ' + firm + ', weak ' + weak + (wrong ? ', wrong rows ' + wrong : ''));
  }
  tally('City known, clean files: alarms', N * 3, function () { return { table: build(layout(), true), city: pick(cities) }; });
  tally('City known, clean files mixed together: alarms', N, function () {
    var rows = [];
    layout().forEach(function (p, j) { p.forEach(function (t) { rows.push(['B' + j, t]); }); });
    return { table: mix(rows), city: pick(cities) };
  });
  ['shift', 'meal', 'product'].forEach(function (kind) {
    tally('City known, mixed rows with a ' + kind + ' column: alarms', N / 2, function () {
      return { city: pick(cities), table: mix(part(2500).map(function (t) {
        var h = Clock.hourOf(t), x = rnd();
        return [kind === 'shift' ? (h >= 6 && h < 14 ? 'early' : h >= 14 && h < 22 ? 'late' : 'night') : kind === 'meal' ? (h >= 5 && h < 11 ? 'breakfast' : h < 16 && h >= 11 ? 'lunch' : 'dinner')
          : x < 0.5 * Math.exp(-Math.pow((h - 8) / 4, 2)) ? 'coffee' : x > 1 - 0.5 * Math.exp(-Math.pow((h - 20) / 4, 2)) ? 'dinner' : 'snack', t];
      })) };
    });
  });
  cities.slice(0, 4).forEach(function (zone) {
    [false, true].forEach(function (mixed) {
      tally('City known, one file in UTC' + (mixed ? ', mixed' : '') + ', ' + zone + ': found', N / 4, function () {
        var parts = layout(), j = Math.floor(rnd() * parts.length), rows = [];
        parts[j] = parts[j].map(function (t) { return localToUtc(zone, t); });
        parts.forEach(function (p, x) { p.forEach(function (t) { rows.push(['B' + x, t]); }); });
        return { city: zone, table: mixed ? mix(rows) : build(parts, true), right: function (r) {
          var name = (mixed ? 'Group: B' : 'Branch: B');
          return r.blocks.length === 1 && (r.blocks[0].label === name + j || parts.length === 2 && r.blocks[0].label === name + (1 - j));
        } };
      });
    });
  });
  function mix(rows) {
    rows.sort(function (a, b) { return a[1] - b[1]; });
    return Clock.readTable('Group,Time\n' + rows.map(function (r) { return r[0] + ',' + stamp(r[1]); }).join('\n'));
  }
})();

/* 7. Attendance: a date column and a check-in column, two or three offices, 40 people for a month. */
(function () {
  function office(name, start, zone) {
    var out = [];
    for (var p = 0; p < 40; p++) {
      var usual = start + (rnd() + rnd() - 1) * 1.2;
      for (var d = 0; d < 28; d++) {
        if (d % 7 > 4 || rnd() < 0.05) continue;
        var t = Date.UTC(2026, 10, 1 + d) + Math.round((usual + (rnd() + rnd() + rnd() - 1.5) * 0.5) * 60) * 60000;
        out.push([t, name]);
      }
    }
    out.sort(function (a, b) { return a[0] - b[0]; });
    return out.map(function (x) { var s = stamp(zone ? localToUtc(zone, x[0]) : x[0]); return [s.slice(0, 10), x[1], s.slice(11, 16)]; });
  }
  function run(label, second, zone) {
    var hit = 0, i, n = N / 4;
    for (i = 0; i < n; i++) {
      var rows = [['Date', 'Office', 'Check in']].concat(office('A', 8), office('B', 8 + rnd()), office('C', second, zone));
      if (Clock.analyse({ rows: rows, delim: ',' }).blocks.length) hit++;
    }
    row(label, hit, n);
  }
  if (pools.length) return; // these are invented whatever the files given
  run('Attendance, one office in UTC, Muscat: found', 8, 'Asia/Muscat');
  run('Attendance, one office in UTC, New York: found', 8, 'America/New_York');
  run('Attendance, all fine: false alarms', 8.5);
  run('Attendance, one office starts 2 hours later: false alarms', 10);
  run('Attendance, one office starts 4 hours later: false alarms', 12);
})();
