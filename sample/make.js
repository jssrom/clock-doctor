/*
 * Writes sample/two-systems.csv: five invented shop branches, 700 sales each, stacked
 * the way pasted exports are. Four branches keep New York time. "Queens" comes from a
 * system that stores UTC. Nothing in it is a real sale.
 */
'use strict';
var fs = require('fs'), path = require('path'), Clock = require('../clock.js');
var seed = 1402;
function rnd() {
  seed = (seed + 0x6D2B79F5) | 0;
  var t = Math.imul(seed ^ (seed >>> 15), 1 | seed);
  t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t;
  return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
}
//          midnight ............ 6 .............. noon ............. 18 ...............
var BUSY = [6, 3, 2, 1, 1, 2, 5, 11, 20, 26, 30, 34, 40, 38, 33, 32, 36, 44, 48, 42, 33, 25, 17, 10];
var lines = ['Branch,Sold at,Amount'];
['Bronx', 'Brooklyn', 'Queens', 'Manhattan', 'Staten Island'].forEach(function (branch) {
  var times = [], taste = BUSY.map(function (b) { return b * (0.8 + rnd() * 0.4); });
  while (times.length < 700) {
    var h = Math.floor(rnd() * 24);
    if (rnd() * 58 < taste[h]) times.push(Date.UTC(2026, 10, 2 + Math.floor(rnd() * 28), h, Math.floor(rnd() * 60)));
  }
  times.sort(function (a, b) { return a - b; }).forEach(function (t) {
    if (branch === 'Queens') t -= Clock.offsetAt('America/New_York', t + 5 * 3600000) * 60000;
    lines.push(branch + ',' + new Date(t).toISOString().slice(0, 16).replace('T', ' ') + ',' + (3 + rnd() * rnd() * 120).toFixed(2));
  });
});
fs.writeFileSync(path.join(__dirname, 'two-systems.csv'), lines.join('\n') + '\n');
