# For Google's add-on store

Not submitted. Google reviews every public add-on, and only the owner of the Google account can start that.

1. In [Google Cloud](https://console.cloud.google.com/), create a project, and set up the consent screen with the texts below.
2. In a new Apps Script project, paste [`Code.gs`](Code.gs), and use [`appsscript.json`](appsscript.json) as the manifest. Leave `Weekly.gs` out: it needs wider permissions, and a longer review.
3. Link the script to the project, deploy it as an add-on, and fill in the store listing.

Google's own steps: [publish](https://developers.google.com/workspace/marketplace/how-to-publish), [what the review looks at](https://developers.google.com/workspace/marketplace/about-app-review).

| Field | English | Arabic |
|---|---|---|
| Name | ClockDoctor: Fix Sheet Times | ClockDoctor: صحّح أوقات الجدول |
| Short description | Finds rows that run hours early or late, and repairs them. | يجد الصفوف التي يختلف وقتها ساعات، ويصححها. |
| Detailed description | Put two exports in one sheet and some rows can sit hours early or late, because one system writes local time and the other writes UTC. ClockDoctor finds those rows from the rhythm of people, who sleep at night. It asks one question and adds a repaired column beside the old one. The old column is never changed. It reads only the spreadsheet it is opened in, and sends nothing anywhere. | حين تجمع ملفين في جدول واحد، قد تسبق بعض الصفوف وقتها أو تتأخر عنه ساعات، لأن نظامًا يكتب الوقت المحلي والآخر يكتب بتوقيت UTC. يجد ClockDoctor هذه الصفوف من إيقاع الناس الذين ينامون ليلًا، ويسألك سؤالًا واحدًا، ثم يضيف عمودًا مصحَّحًا بجانب القديم. العمود القديم لا يتغير أبدًا. لا يقرأ إلا الجدول المفتوح، ولا يرسل شيئًا إلى أي مكان. |
| Privacy policy | https://jssrom.github.io/clock-doctor/guides/privacy-en.html | https://jssrom.github.io/clock-doctor/guides/privacy-ar.html |
| Support | https://github.com/jssrom/clock-doctor/issues | |

Pictures: `icons/icon-512.png` (make it 128 and 32 wide), `icons/preview.png`, and a screenshot of the sidebar in a real sheet.

Why each permission is needed, in the words the form asks for:

- `spreadsheets.currentonly`: reads the open spreadsheet to find rows on another clock, and adds one column when the person presses the button.
- `script.container.ui`: shows the sidebar and the menu.
