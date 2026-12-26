# What the tests say

Real times come from the public commit histories of six open source projects that were not used for tuning (Nim, QOwnNotes, devenv, domoticz, fyne, sidekiq). A commit records the wall time where its author sat. One part of each table was then moved to UTC on purpose. Run it again with `npm run measure`.

| Question | Each part from many people | Each part from one project, often mostly one person |
|---|---|---|
| Clean tables: false alarms | 0 of 1,200 | 49 of 1,200 |
| Clean tables sorted by time, with a branch, shift, meal, product or similar column: false alarms | 0 of 1,400 | 1 of 1,400 |
| New York, one part in UTC: found | 94 of 100 | 57 of 100 |
| Muscat, one part in UTC: found | 84 of 100 | 55 of 100 |
| Los Angeles, one part in UTC: found | 100 of 100 | 80 of 100 |
| New York, one file in UTC, then sorted by time: found | 64 of 100 | 22 of 100 |
| Muscat, one file in UTC, then sorted by time: found | 50 of 100 | 29 of 100 |
| São Paulo (3 hours): found | 22 of 100 | 24 of 100 |
| Berlin (1 or 2 hours): found | 1 of 100 | 4 of 100 |
| Once UTC was recognised: repaired exactly | every time | every time |

The page also knows a city: the one the person picks, or the device's own until then. With nothing else found, it then looks for that city's own gap to UTC and reports it as **a weak sign**, in words that say it is less certain. Two other findings are weak signs too: a part with no visible border in the table, and a part that covers fewer than four days. The quiet check in Google Sheets never speaks of a weak sign.

| With the city known | Each part from many people | Each part from one project |
|---|---|---|
| Clean tables: any alarm | 0 of 2,200 | 118 of 2,200 |
| Muscat, one file in UTC: found | 94 of 100 | 62 of 100 |
| Muscat, then sorted by time: found | 68 of 100 | 30 of 100 |
| Riyadh (3 hours): found | 78 of 100 | 44 of 100 |
| São Paulo (3 hours): found | 79 of 100 | 44 of 100 |
| New York: found | 98 of 100 | 60 of 100 |

Attendance, with a date column and a check-in column (invented: three offices, 40 people each, one month):

| Question | Result |
|---|---|
| One office in UTC, Muscat: found | 100 of 100 |
| One office in UTC, New York: found | 99 of 100 |
| All offices on normal hours, or one starting 2 hours later: false alarms | 0 of 200 |
| One office that really starts 4 hours later: false alarms | 100 of 100 |

## What that means

1. **One person can look like a wrong clock.** Someone who works past midnight, or whose habits change from one year to the next, has the same rhythm as a shifted file. About 1 clean table in 24 raised a false alarm when each part was one project, and none did when each part came from many people. An attendance sheet for one employee is a bad use, and a shop's sales are a good one.
2. **Busy weekends can look like a wrong clock.** See the real files below. A part whose borders are a guess must now cover at least eight days, and differ from the rest far more than other parts of the same length do.
3. **UTC and its neighbours look alike.** Rhythm sees a range, not a number. A part recorded in Berlin inside a Los Angeles table was taken for UTC every time. The page says so and asks the person to check one row they know.
4. **A wrong city gives a wrong answer.** The tests always gave the right city.
5. **Other opening hours look like another clock.** An office that starts 4 hours after the rest always sets off the alarm. The page names this as a possible reason, and repairs nothing until someone answers.
6. **Silence is not proof.** A gap of 3 or 4 hours is sometimes missed, more often once the rows are sorted by time. A gap of one or two hours cannot be proved from rhythm at all, because a branch that opens an hour later looks the same. For those, the page shows each file's day side by side, and a person who knows the shop can mark the wrong file and set the difference.
7. **Mixed rows need a column that names their file.** After sorting by time, nothing else tells them apart. Without such a column the page says what it cannot check.

## Ninety real files from the internet

Finding faults in tables you broke yourself proves little about tables you have never seen. So all 8,716 spreadsheets and CSV files in twelve public collections on GitHub (among them TidyTuesday, FiveThirtyEight, Rdatasets, Plotly and pandas) were shuffled, and opened in that order until 30 had at least 300 dates with a time, no more than two from one folder. Then the next 30, and the next. A few are copies of the same data.

| | False alarms before the fix | After |
|---|---|---|
| First 30 | 2 | 0 |
| Next 30, not seen before | 1, a weak sign | 0 |
| Last 30, not seen before, nothing changed in between | 0 | |

**Why it was wrong.** Two files hold Uber trips in New York, up to a million rows a month. So many people ride on a Friday and Saturday night that thousands of rows in a row had the rhythm of another country. It now wants at least eight days before it marks a part whose borders it has to guess. The third file comes from a taxi company. Its trips seem to be kept in groups with different hours, and one group was mostly evenings. It now compares such a part with others of the same length, and wants it to differ at least four times as much.

**Files that name their zone.** In 36 of the 90 every time is marked, or nearly every one, so there was nothing to compare and no alarm to raise. With the marks taken off, three gave a weak sign. Two were odd stretches of about 0.4% of a very long file, so a part with guessed borders must now be at least 2% of the table. The third was fair: it is a list of clock changes around the world in UTC, sorted by place, and more than three quarters of the rows it pointed at are in Asia and Australia, away from the many American ones.

**What else the files showed.**

- Many public files write the zone in every time. One mixes: a list of R packages with 17,673 times marked UTC and 801 with no mark. Another public copy of that list marks 794 of those 801 as UTC, to the second. This kind is now converted exactly.
- Opening the first 60 files in the page itself found more faults, now fixed: the new heading could land in the wrong row when the first rows had no time, a match's length was read as a time of day, a column that repeats midnight was chosen over one with real times, and a long file name made the page too wide.
- All 90 now open in the page. 86 of them have times to convert: each was converted, saved and opened again, with every row still there.
- The largest files, over a million rows, take about 8 seconds on a computer, and the page stays usable meanwhile: it never stopped for more than a tenth of a second. A phone needs longer.

**Broken on purpose.** In 33 of the first 60 files the times follow people's days. A random fifth to two fifths of the rows was moved to UTC, 30 times for each file (New York, Muscat and Tokyo, ten each, with the city known). Only the time column was kept, so nothing showed where the part begins.

| | Of 990 |
|---|---|
| Found, with at least four fifths of the right rows | 757 |
| Of those, repaired with at most 1 row in 100 wrong | 676 |
| Pointed at partly or wholly wrong rows | 79 |
| Missed | 154 |

Nearly all of these were reported as a weak sign, because the borders are a guess. The person can correct the first and last row before repairing.

## What it does not do

- Find a gap of one or two hours by itself. A person can find one by comparing the files.
- Repair anything without asking.
- Read files from before Excel 97, files with a password, or month names in languages other than English and Arabic.
- The page's tests pass in Chrome, Firefox and WebKit, the engine of Safari, set to the size of an iPhone. The first run in WebKit found that Excel files did not open there, and that the start page was too wide. Both are fixed. It has not been tried on a real iPhone.
- An automatic check finds no barriers for people who use a screen reader, in both languages, light and dark. Nobody who uses one has tried it yet.
- The Google Sheets add-on was tested against a stand-in for Google Sheets. It still needs its first run in a real one.
- Workbooks it writes were opened with LibreOffice and openpyxl. They were not yet opened in Microsoft Excel.
