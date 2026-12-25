# Why do your customers shop before dawn?

Picture a shop with two sales systems (the story is invented, the problem is not). At the end of the month someone pastes both exports into one sheet to find the busiest hour. The sheet says that many people shop at three in the morning, when the shop is closed.

Nobody typed anything wrong. One system writes local time and the other writes UTC. Once the files were stacked, part of the sheet sat several hours away from the rest.

## An error with no sign

A cell that says 17:32 looks fine either way. No red cell, no warning. So the sheet passes, a rota gets built on it, and someone punctual looks late.

It does happen:

- On the Splunk forum, a user asked about [one column with some times in US Eastern and some in UTC](https://community.splunk.com/t5/Splunk-Search/Why-are-there-two-different-time-formats-in-the-columns/m-p/363877/highlight/true).
- On the Odoo forum, a user complained that [the attendance export comes out in UTC, not local time](https://www.odoo.com/forum/help-1/question/attendance-timing-is-different-when-exporting-the-attendance-28146).

## Find it in Excel

People sleep at night. That is enough to catch it:

1. Add a column for the hour: `=HOUR(B2)`, where B is the time column.
2. Make a pivot table with the hour in rows, the source file in columns, and a count of records as values.
3. Show the values as a share of the column total, so that a big file and a small one can be compared.
4. Look at the quiet hours. If one file goes quiet from 1 to 6 am and the other from 9 pm to 2 am, one of them is on another clock.

## Fix it

First ask whoever exported the file which time zone it uses. That is the best fix, and it takes a minute.

If the answer is UTC and you are in Muscat, add four hours in a new column: `=B2+4/24`. Leave the old column alone. Where the clocks change twice a year, one number will not do for the whole year.

## When it is not an error

- A night shift, or one person who works late. Their rhythm looks exactly like a wrong clock.
- A service that runs around the clock, which has no night in its data.
- A gap of one or two hours, which is too small to show this way.

## If you want a page to check it

I made a small page called [ClockDoctor](https://jssrom.github.io/clock-doctor/#en) that does this comparison. You paste the table, it points to the rows that do not fit, asks you one question, and adds a repaired column beside the old one. Your table stays on your device.

Try it on last month's sheet. If it finds an error you did not know about, tell me.
