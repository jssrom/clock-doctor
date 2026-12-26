# Why do your customers shop before dawn?

A shop has two sales systems. At the end of the month someone pastes both exports into one sheet to find the busiest hour. The sheet says that many customers buy at 3 am, when the shop is closed. (The story is invented. The problem is not.)

Nobody typed anything wrong. One system writes local time and the other writes UTC, the world's common clock. A cell that says 17:32 looks fine either way, so nobody notices, and a rota gets built on it.

It happens to real people. One asked on the Splunk forum about [a column with some times in US Eastern and some in UTC](https://community.splunk.com/t5/Splunk-Search/Why-are-there-two-different-time-formats-in-the-columns/m-p/363877/highlight/true). Another complained on the Odoo forum that [attendance comes out in UTC](https://www.odoo.com/forum/help-1/question/attendance-timing-is-different-when-exporting-the-attendance-28146).

People sleep at night, and that gives it away. Count the rows in each hour, for each file. If one file goes quiet from 1 to 6 am and the other from 9 pm to 2 am, one of them is on another clock.

You can do this [by hand in Excel](https://jssrom.github.io/clock-doctor/guides/excel-en.html), or open the file in [ClockDoctor](https://jssrom.github.io/clock-doctor/#en). It is free, asks one question, and your table stays on your device.
