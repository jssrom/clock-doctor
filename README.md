# ClockDoctor

**Your busiest hour may be wrong.** ClockDoctor finds the rows in a spreadsheet that run hours early or late because another system wrote them on another clock, and repairs them.

**[Open the page](https://jssrom.github.io/clock-doctor/#en)** · **[افتح الصفحة بالعربية](https://jssrom.github.io/clock-doctor/#ar)** · [Short guides](https://jssrom.github.io/clock-doctor/guides/en.html) · [Privacy](https://jssrom.github.io/clock-doctor/guides/privacy-en.html)

![The same day before and after the repair](icons/preview.png)

Paste two exports into one table and part of it may be hours off, because one system stores local time and the other stores UTC. Nothing looks wrong: 17:32 is a normal time either way. ClockDoctor finds that part from the rhythm of people, who sleep at night and are busy by day.

## Use it

Free, no sign-up, English and Arabic. Your table never leaves your device, and the page works with no internet after the first visit. On a phone, add it to the Home Screen and it opens like an app. On Android you can then share a file to it from Mail or WhatsApp.

1. **Add.** Open a file (`.xlsx`, `.xls`, `.ods`, `.csv` or `.json`), paste a table, or try the sample. Open two or more files to compare them.
2. **Answer.** If some rows are out of step, it shows which ones and by about how much, and asks one question: where were the other rows recorded?
3. **Save.** You get a copy with one new column. An `.xlsx` comes back as the same workbook with the column at the end, everything else untouched. Your own file is never changed.

It also tells you what the repair changes, gives you one row to check, and can keep a picture, a report to print, and a monthly reminder. Next month the same table is repaired with one press.

Rows that name their own zone, such as `17:32 UTC`, `17:32 EST` or `17:32+04:00`, need no guessing: choose a city and every such row is converted exactly. So is a whole table that you know is in UTC, or one from a clock that never moved for summer time, however few rows it has.

To find a wrong part by rhythm, it needs a few hundred rows from each source. It cannot prove a gap of one or two hours, but it shows each file's day side by side so that someone who knows the shop can. It cannot judge machines that run day and night. A branch with other opening hours, or one person who works late, can look like a wrong clock. [RESULTS.md](RESULTS.md) has the measured results, a trial on ninety real public files, and the known limits.

Want to hear from the people you send it to? A link that ends in `?ask` shows them three questions and a summary to send back, with nothing from their table in it.

## Other ways to use it

| Where | How |
|---|---|
| Google Sheets | A menu, a formula `=CHECKCLOCK(A:C)` and an optional weekly check. [How to install it](addon/README.md) |
| Command line | `node cli.js exports/ --city Muscat`, and `--fix` to write repaired copies |
| Claude and other assistants | A connector that runs on your computer. [How to add it](docs/assistants.md) |
| Your own code | See below |

## Files

| File | What it is |
|---|---|
| `clock.js` | The engine: finds and repairs. No dependencies |
| `excel.js` | Reads Excel and OpenDocument files, and adds columns to `.xlsx`, without a library |
| `desk.js` | Opens files, runs the engine, and gives a screen what it needs. The page runs it on a background thread |
| `words.js` | Everything it says, in English and Arabic |
| `shell.html`, `page.js` | The page: its layout, and what happens when you press something |
| `index.html`, `addon/Code.gs` | The finished page and add-on, made by `npm run build`. Do not edit these by hand |
| `cli.js`, `mcp.js` | The command line and the connector |
| `sw.js`, `app.webmanifest`, `icons/` | What makes it an app that opens with no internet |
| `guides/` | Short how-to pages, made by `guides/make.js` |
| `sample/two-systems.csv` | Invented sales, five branches. Rows 1,402 to 2,101 are in UTC |
| `test/` | Tests, the accuracy measurement, and `real-files.json`: 90 public files and the right answer for each |
| `docs/` | A one-minute article, [on the site in English](https://jssrom.github.io/clock-doctor/guides/dawn-en.html) and [Arabic](https://jssrom.github.io/clock-doctor/guides/dawn-ar.html), and notes for assistants |

## Work on it

Needs Node 18 or newer. There is nothing to install.

```sh
npm test           # the engine, the file readers, the add-on, the command line and the connector
npm run test:page  # the page itself, in Chrome. Needs Playwright. BROWSER=webkit or firefox for the others
npm run test:real /some/folder   # the 90 public files (downloads about 2 GB the first time)
npm run build      # rebuild the sample, index.html, the add-on and the guides
npm run measure    # accuracy on invented tables; test/measure.js explains real ones
```

## The engine

```js
const Clock = require('./clock.js');

const result = Clock.analyse(Clock.readTable(text));
const block = result.blocks[0];            // { first: 1402, last: 2101, label: 'Branch: Queens', ... }
Clock.range(block);                        // { lo: 3, hi: 7, side: 'ahead' }
Clock.utcFit(result, block, 'America/New_York').fits;   // 'block', 'rest', 'either' or null
Clock.repair(result, [{ from: 'utc', zone: 'America/New_York' }]);   // { cells, changed: 700 }

// Rows that name their zone, and a whole table known to be in UTC:
result.marks;                              // { rows, plain, names: ['UTC', 'EST'], mixed: true, list } or undefined
Clock.repair(result, [], 'repaired', 'Time', { marks: 'Asia/Muscat', whole: 'Asia/Muscat' });   // and from: 'winter' for a clock without summer time

// Several files at once, each with its own columns:
const joined = Clock.analyse(Clock.joinFiles([{ name: 'till.csv', ...Clock.readTable(a) }, { name: 'web.csv', ...Clock.readTable(b) }]));
Clock.repairAll(joined, choices, { also: true }).map(Clock.csvOf);   // one CSV for each file that was wrong
```

## Licence

[MIT](LICENSE)
