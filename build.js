/* Puts clock.js, words.js, excel.js and the sample inside shell.html, so index.html is one file that works offline.
   Builds the Google Sheets add-on from the same parts. */
'use strict';
var fs = require('fs'), path = require('path');
var read = function (f) { return fs.readFileSync(path.join(__dirname, f), 'utf8'); };
var shell = read('shell.html')
  .replace('/*CLOCK*/', function () { return read('clock.js').trim(); })
  .replace('/*WORDS*/', function () { return read('words.js').trim(); });
save('index.html', shell.replace('/*EXCEL*/', function () { return read('excel.js').trim(); }).replace('/*SAMPLE*/', function () { return read('sample/two-systems.csv').trim(); }));

// The Google Sheets add-on is one file, so that installing it is one paste. The first comment
// is an order to Google: ask for this spreadsheet only, not for every one the person has.
// The page goes in as text, a line at a time, because Google's editor is slow with huge lines.
var sidebar = shell.replace('/*SAMPLE*/', '').replace('/*EXCEL*/', '').split('\n').map(function (l) { return '  ' + JSON.stringify(l); }).join(',\n');
save('addon/Code.gs', [
  '/**\n * ClockDoctor for Google Sheets\n * @OnlyCurrentDoc\n */',
  '// Made by "npm run build" from clock.js, words.js, shell.html and addon/menu.js. Do not edit it here.',
  read('addon/menu.js').trim(), read('clock.js').trim(), read('words.js').trim(),
  '// The sidebar: the same page as index.html, without the sample.\nvar SIDEBAR = [\n' + sidebar + '\n].join("\\n");'
].join('\n\n') + '\n');

function save(f, text) {
  fs.writeFileSync(path.join(__dirname, f), text);
  console.log(f + ' ' + Math.round(text.length / 1024) + ' KB');
}
