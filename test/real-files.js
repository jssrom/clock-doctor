/*
 * Ninety real public files, drawn at random, and what ClockDoctor should say about each.
 * Three of them once raised a false alarm ("was"), so they are the ones to beat for any other
 * tool that does this job. The list holds no data: only where each file is and which version.
 *
 *   node test/real-files.js /some/folder     clones what is missing (about 2 GB), then checks all
 */
'use strict';
const fs = require('fs'), path = require('path'), { execFileSync } = require('child_process'), { open, describe } = require('../cli.js');
const { collections, files } = require('./real-files.json'), root = process.argv[2];
if (!root) { console.log('Give a folder to keep the public files in.'); process.exit(2); }
(async () => {
  let wrong = 0;
  for (const f of files) {
    const home = path.join(root, f.from.replace('/', '_')), at = path.join(home, f.file);
    if (!fs.existsSync(home)) { execFileSync('git', ['clone', '-q', '--filter=blob:none', '--no-checkout', 'https://github.com/' + f.from, home]); execFileSync('git', ['-C', home, 'checkout', '-q', collections[f.from], '--', '.']); }
    let sign;
    try { sign = describe((await open([at])).look({ zone: 'America/New_York' })).sign; } catch (e) { sign = 'error: ' + e.message; }
    if (sign !== f.expect) { wrong++; console.log(`${f.from} ${f.file}: ${sign}, expected ${f.expect}`); }
  }
  console.log(`${files.length} files, ${wrong} different from what is expected`);
  process.exitCode = wrong ? 1 : 0;
})();
