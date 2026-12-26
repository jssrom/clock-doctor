# ClockDoctor in Google Sheets

Adds a **ClockDoctor** menu to one spreadsheet. **Check the clock** looks for a part that is on another country's clock. If all is well, it says so in one line. If not, a sidebar shows the rows, asks where the others were recorded, and adds a repaired column beside the old one. **Compare the files** opens the same sidebar and shows each file's day side by side, for gaps too small to prove. It also checks quietly after a paste of 50 rows or more, and speaks only when it is sure: a part is clearly on another clock, or some rows name a zone and others do not.

It uses Arabic when your Google account is in Arabic. The sidebar has a language button too.

## Put it in a sheet

One paste. It needs a computer, because the Google Sheets phone app has no script editor. Use a copy of your sheet the first time.

1. On GitHub, open [`Code.gs`](Code.gs) and press the **Copy raw file** button at the top right of the code.
2. In your sheet, open **Extensions > Apps Script**. Select everything in the editor and paste over it.
3. Press the save icon, go back to the sheet and reload it. The **ClockDoctor** menu appears after a few seconds.
4. Choose **ClockDoctor > Check the clock**. Google asks for permission once, and may warn that the app is not verified, because you pasted it yourself.

The script asks for this one spreadsheet only, not for your other files. Copying the spreadsheet copies the script with it, so one prepared sheet can be handed to someone else.

## The formula

`=CHECKCLOCK(A1:C5000)` says in one cell what it finds, and updates when the rows change. Give it the whole table, heading included, so that it can name the branch or file. It repairs nothing.

## A check every Monday

[`Weekly.gs`](Weekly.gs) is optional. It looks at every sheet once a week and sends one email, to you, only when something is off. It is a separate file because it needs two more permissions: to send email as you, and to run while you are away. The steps are at the top of the file.

## Check these by hand the first time

The tests run against a stand-in for Google Sheets, and every call to Google was compared with Google's reference pages on 25 December 2026. Neither proves how it behaves in a real sheet. Import `sample/two-systems.csv` into a new sheet, then:

- [ ] The menu appears, and **Check the clock** opens the sidebar with rows 1,402 to 2,101.
- [ ] After choosing New York and pressing the button, column C is new and shows dates. C1402 is 2026-11-02 00:08.
- [ ] Column B is unchanged.
- [ ] **Check the clock** again says "No part stands out."
- [ ] In an empty cell, `=CHECKCLOCK(A1:C3501)` names rows 1,402 to 2,101.
- [ ] In a new sheet, pasting the sample shows a short message at the bottom right.
- [ ] Pasting the sample without the Queens rows shows nothing.

## Limits

- Tick the box in the sidebar to repair a time out together with its time in.
- When the date and the time are in two columns, the new column holds both, beside the time.
- The quiet check skips sheets above 60,000 rows, since Google stops it after 30 seconds. The menu still works there.
- The formula works on up to about 60,000 rows. Google stops any formula after 30 seconds.
- To undo, delete the new column.
- If the spreadsheet is set to another time zone than the city you choose, the sidebar says so.
- It is not in Google's add-on store. That needs a Google Cloud project, and a review by Google. [`store.md`](store.md) has the text and the settings ready.
