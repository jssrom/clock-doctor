# What the tests say

Real times come from the public commit histories of six open source projects that were not used for tuning (Nim, QOwnNotes, devenv, domoticz, fyne, sidekiq). A commit records the wall time where its author sat. One part of each table was then moved to UTC on purpose. Run it again with `npm run measure`.

| Question | Each part from many people | Each part from one project, often mostly one person |
|---|---|---|
| Clean tables: false alarms | 0 of 1,200 | 53 of 1,200 |
| Clean tables sorted by time, with a branch, shift, meal, product or similar column: false alarms | 0 of 1,400 | 1 of 1,400 |
| New York, one part in UTC: found | 94 of 100 | 57 of 100 |
| Muscat, one part in UTC: found | 84 of 100 | 54 of 100 |
| Los Angeles, one part in UTC: found | 100 of 100 | 80 of 100 |
| New York, one file in UTC, then sorted by time: found | 64 of 100 | 22 of 100 |
| Muscat, one file in UTC, then sorted by time: found | 50 of 100 | 29 of 100 |
| São Paulo (3 hours): found | 22 of 100 | 24 of 100 |
| Berlin (1 or 2 hours): found | 1 of 100 | 4 of 100 |
| Once UTC was recognised: repaired exactly | every time | every time |

The page also knows a city: the one the person picks, or the device's own until then. With nothing else found, it then looks for that city's own gap to UTC and reports it as **a weak sign**, in words that say it is less certain. The quiet check in Google Sheets never does this.

| With the city known | Each part from many people | Each part from one project |
|---|---|---|
| Clean tables: any alarm | 0 of 2,200 | 123 of 2,200 |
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

1. **One person can look like a wrong clock.** Someone who works past midnight, or whose habits change from one year to the next, has the same rhythm as a shifted file. About 1 clean table in 23 raised a false alarm when each part was one project, and none did when each part came from many people. An attendance sheet for one employee is a bad use, and a shop's sales are a good one.
2. **UTC and its neighbours look alike.** Rhythm sees a range, not a number. A part recorded in Berlin inside a Los Angeles table was taken for UTC every time. The page says so and asks the person to check one row they know.
3. **A wrong city gives a wrong answer.** The tests always gave the right city.
4. **Other opening hours look like another clock.** An office that starts 4 hours after the rest always sets off the alarm. The page names this as a possible reason, and repairs nothing until someone answers.
5. **Silence is not proof.** A gap of 3 or 4 hours is sometimes missed, more often once the rows are sorted by time. A gap of one or two hours cannot be proved from rhythm at all, because a branch that opens an hour later looks the same. For those, the page shows each file's day side by side, and a person who knows the shop can mark the wrong file and set the difference.
6. **Mixed rows need a column that names their file.** After sorting by time, nothing else tells them apart. Without such a column the page says what it cannot check.


## What it does not do

- Find a gap of one or two hours by itself. A person can find one by comparing the files.
- Repair anything without asking.
- Read files from before Excel 97, files with a password, or month names in languages other than English and Arabic.
- The Google Sheets add-on was tested against a stand-in for Google Sheets. It still needs its first run in a real one.
- Workbooks it writes were opened with LibreOffice and openpyxl. They were not yet opened in Microsoft Excel.
