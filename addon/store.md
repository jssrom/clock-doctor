# For Google's add-on store

Not submitted. Google reviews every public add-on, and only the owner of the Google account can start that. In this order:

1. **Try it in a real sheet first**, with the checklist in [`README.md`](README.md). Google turns down add-ons that do not work, and this one has only been run against a stand-in.
2. **Own the homepage's address.** Google wants the homepage on a domain that you own and have verified in [Search Console](https://search.google.com/search-console). It is not certain that `jssrom.github.io` is accepted. A domain of your own (about $12 a year) settles it: point it at this repository under Settings > Pages.
3. In [Google Cloud](https://console.cloud.google.com/), create a project and fill in the consent screen with the texts below. The name there and in the listing must be the same. If the console calls one of the two permissions sensitive, it asks for a verification, which comes before the store's own review.
4. In a new Apps Script project, paste [`Code.gs`](Code.gs), and use [`appsscript.json`](appsscript.json) as the manifest. Leave `Weekly.gs` out: it needs wider permissions, and a longer review.
5. Link the script to the project, deploy it as an add-on, turn on the Google Workspace Marketplace SDK, fill in the listing, choose Public, and submit. Public or private cannot be changed later.

Google's own steps: [publish](https://developers.google.com/workspace/marketplace/how-to-publish), [the listing](https://developers.google.com/workspace/marketplace/create-listing), [what the review looks at](https://developers.google.com/workspace/marketplace/about-app-review), [the consent screen](https://support.google.com/cloud/answer/13464321).

| Field | English | Arabic |
|---|---|---|
| Name | ClockDoctor: Fix Sheet Times | ClockDoctor: صحّح أوقات الجدول |
| Short description | Finds rows that run hours early or late, and repairs them. | يجد الصفوف التي يختلف وقتها ساعات، ويصححها. |
| Detailed description | Put two exports in one sheet and some rows can sit hours early or late, because one system writes local time and the other writes UTC. ClockDoctor finds those rows from the rhythm of people, who sleep at night. It asks one question and adds a repaired column beside the old one. The old column is never changed. It reads only the spreadsheet it is opened in, and sends nothing anywhere. | حين تجمع ملفين في جدول واحد، قد تسبق بعض الصفوف وقتها أو تتأخر عنه ساعات، لأن نظامًا يكتب الوقت المحلي والآخر يكتب بتوقيت UTC. يجد ClockDoctor هذه الصفوف من إيقاع الناس الذين ينامون ليلًا، ويسألك سؤالًا واحدًا، ثم يضيف عمودًا مصحَّحًا بجانب القديم. العمود القديم لا يتغير أبدًا. لا يقرأ إلا الجدول المفتوح، ولا يرسل شيئًا إلى أي مكان. |
| Privacy policy | https://jssrom.github.io/clock-doctor/guides/privacy-en.html | https://jssrom.github.io/clock-doctor/guides/privacy-ar.html |
| Terms of service | https://jssrom.github.io/clock-doctor/guides/terms-en.html | https://jssrom.github.io/clock-doctor/guides/terms-ar.html |
| Support | https://github.com/jssrom/clock-doctor/issues | |
| Category, price | Productivity, free of charge | |

Pictures: `icons/store-128.png`, `icons/store-32.png`, `icons/store-card.png` (220 by 140), and at least one screenshot of the sidebar in a real sheet, 1280 by 800.

Why each permission is needed, in the words the form asks for:

- `spreadsheets.currentonly`: reads the open spreadsheet to find rows on another clock, and adds one column when the person presses the button.
- `script.container.ui`: shows the sidebar and the menu.
