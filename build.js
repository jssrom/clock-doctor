/* Puts the engine, the words, the page's script and the sample inside shell.html, so index.html is one file that works offline.
   Builds the Google Sheets add-on from the same parts. */
'use strict';
var fs = require('fs'), path = require('path');
var read = function (f) { return fs.readFileSync(path.join(__dirname, f), 'utf8'); };
var logo = require('./icons.js').logo;
var fill = function (page, parts) { return Object.keys(parts).reduce(function (s, k) { return s.replace('/*' + k + '*/', function () { return parts[k]; }); }, page); };
var shell = fill(read('shell.html'), { LOGO: logo(), ICON: encodeURIComponent(logo('#14343b', 14)), CLOCK: read('clock.js').trim(), DESK: read('desk.js').trim(), WORDS: read('words.js').trim(), PAGE: read('page.js').trim() });
save('index.html', fill(shell, { EXCEL: read('excel.js').trim(), SAMPLE: read('sample/two-systems.csv').trim() }).replace(/<!--\/?WEB-->\n?/g, ''));

// The Google Sheets add-on is one file, so that installing it is one paste. The first comment
// is an order to Google: ask for this spreadsheet only, not for every one the person has.
// The page goes in as text, a line at a time, because Google's editor is slow with huge lines.
var sidebar = shell.replace('/*SAMPLE*/', '').replace('/*EXCEL*/', '').replace(/<!--WEB-->[\s\S]*?<!--\/WEB-->/g, '').split('\n').map(function (l) { return '  ' + JSON.stringify(l); }).join(',\n');
save('addon/Code.gs', [
  '/**\n * ClockDoctor for Google Sheets\n * @OnlyCurrentDoc\n */',
  '// Made by "npm run build" from clock.js, desk.js, words.js, page.js, shell.html and addon/menu.js. Do not edit it here.',
  read('addon/menu.js').trim(), read('clock.js').trim(), read('words.js').trim(),
  '// The sidebar: the same page as index.html, without the sample.\nvar SIDEBAR = [\n' + sidebar + '\n].join("\\n");'
].join('\n\n') + '\n');

function save(f, text) {
  fs.writeFileSync(path.join(__dirname, f), text);
  console.log(f + ' ' + Math.round(text.length / 1024) + ' KB');
}
