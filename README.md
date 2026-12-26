# ClockDoctor

Finds the rows in your spreadsheet that are on another country's clock.

**[Open the page](https://jssrom.github.io/clock-doctor/#en)** · **[افتح الصفحة بالعربية](https://jssrom.github.io/clock-doctor/#ar)**

Paste two exports into one table and part of it may be hours off, because one system stores local time and the other stores UTC. Nothing looks wrong: 17:32 is a normal time either way. ClockDoctor finds that part from the rhythm of people, who sleep at night and are busy by day.

## Use it

Open the page above, or download `index.html` and open it in a browser. It is one file, works offline and sends nothing anywhere. It speaks English and Arabic: add `#ar` or `#en` to the address to choose.

1. Paste a table, or open Excel files (`.xlsx`, or `.xls` from Excel 97 on) or CSV files, or press **Try a sample**. Open two or more files together to compare them without pasting: they may have different columns and different ways of writing dates.
2. If a run of rows is out of step, it shows which rows and by about how many hours.
3. Answer one question: where were the other rows recorded?
4. Copy the repaired column, or save the file. An `.xlsx` comes back as the same workbook with the new column at the end, everything else untouched. Other files come back as CSV with the new column beside the old one. Other time columns in the same rows, such as a time out, can be repaired with it.

Nothing is changed before you answer, and the old column is never touched.

Rows that name their own zone, such as `17:32 UTC`, `17:32 EST` or `17:32+04:00`, need no guessing. If one column mixes them, choose a city and every such row is converted exactly. A whole table that you know is in UTC can be converted the same way, however few rows it has.

To find a wrong part by rhythm, it needs a few hundred rows from each source, with the date and time in one column or in two. It cannot prove a gap of one or two hours, but it shows each file's day side by side so that someone who knows the shop can. It cannot judge machines that run day and night. A branch with other opening hours, or one person who works late, can look like a wrong clock. [RESULTS.md](RESULTS.md) has the measured results, a trial on real public files, and the known limits.

## Files

| File | What it is |
|---|---|
| `clock.js` | The engine. No dependencies |
| `excel.js` | Reads Excel files in the browser and adds columns to `.xlsx`, without a library |
| `words.js` | Everything the page says, in English and Arabic |
| `shell.html` | The page without the engine, words, Excel reader and sample |
| `index.html` | The finished page, made by `npm run build`, like `addon/Code.gs`. Do not edit these by hand |
| `sample/two-systems.csv` | Invented sales, five branches. Rows 1,402 to 2,101 are in UTC |
| `addon/` | The Google Sheets add-on. [How to install it](addon/README.md) |
| `test/` | Tests, and the accuracy measurement |
| `RESULTS.md` | How often it is right, and what it cannot do |
| `docs/article-ar.md`, `docs/article-en.md` | An article on the problem, and how to find it in Excel by hand |

## Work on it

Needs Node 18 or newer. There is nothing to install.

```sh
npm test           # the engine, the Excel reader and the add-on
npm run test:page  # the page itself, in Chrome. Needs Playwright
npm run build      # rebuild the sample, index.html and the add-on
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
Clock.repair(result, [], 'repaired', 'Time', { marks: 'Asia/Muscat', whole: 'Asia/Muscat' });

// Several files at once, each with its own columns:
const joined = Clock.analyse(Clock.joinFiles([{ name: 'till.csv', ...Clock.readTable(a) }, { name: 'web.csv', ...Clock.readTable(b) }]));
Clock.repairAll(joined, choices, { also: true }).map(Clock.csvOf);   // one CSV for each file that was wrong
```

## Licence

[MIT](LICENSE)
