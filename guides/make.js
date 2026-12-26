/* Writes the short how-to pages, one for each thing people search for, in English and Arabic:  node guides/make.js */
'use strict';
const fs = require('fs'), path = require('path'), { logo } = require('../icons.js');
const SITE = 'https://jssrom.github.io/clock-doctor/', L = (t, u) => `<a href="${u}">${t}</a>`;
const SRC = {
  odoo1: 'https://www.odoo.com/forum/help-1/how-to-export-date-time-as-per-my-timezone-in-odoo-11-154894', odoo2: 'https://www.odoo.com/forum/help-1/datetime-and-timezone-settings-in-hrattendance-279622',
  shop: 'https://help.shopify.com/en/manual/orders/export-orders', sheets: 'https://support.google.com/docs/answer/58515', pq: 'https://learn.microsoft.com/en-us/powerquery-m/datetimezone-tolocal', pq2: 'https://learn.microsoft.com/en-us/powerquery-m/m-local-fixed-utc-variants'
};
/* The article is written once, in docs/article-en.md and docs/article-ar.md. Here it becomes a page, with links inside the site made short. */
const article = (lang, about) => {
  const [head, ...parts] = fs.readFileSync(path.join(__dirname, `../docs/article-${lang}.md`), 'utf8').trim().split(/\n{2,}/), title = head.replace(/^# /, '');
  const body = parts.map(p => '<p>' + p.replace(/\[([^\]]+)\]\(([^)]+)\)/g, (_, t, u) => L(t, u.replace(SITE + 'guides/', '').replace(SITE, '../'))) + '</p>').join('\n');
  return { title, short: title, about, body: '\n' + body };
};
const pages = {
  dawn: {
    en: article('en', 'Two exports in one sheet, one in local time and one in UTC, can make the busiest hour wrong. How it happens, and how to spot it.'),
    ar: article('ar', 'ملفان في جدول واحد، أحدهما بالتوقيت المحلي والآخر بتوقيت UTC، قد يجعلان ساعة الذروة خاطئة. كيف يحدث هذا، وكيف تكتشفه.')
  },
  excel: {
    en: { title: 'Excel times are hours off: how to find it and fix it', short: 'Excel: times are 3, 4 or 5 hours off', body: `
<p>If a whole export is 4 hours early in Muscat, or 5 hours late in New York, the file is most likely in UTC, the world's common clock. Excel shows the time that is written and does not convert it.</p>
<h2>Fix a whole column</h2>
<ol><li>Find how far your city is from UTC. Muscat is 4 hours ahead.</li><li>In an empty column, write <code>=B2+4/24</code> for a city that is ahead, or <code>=B2-5/24</code> for one that is behind.</li><li>Copy it down, and give the column the same date format as the old one. Keep the old column.</li></ol>
<p>Where the clocks change for summer time, one number is wrong for half of the year. Convert each row by its own date instead. In Power Query on a computer, ${L('DateTimeZone.ToLocal', SRC.pq)} does this. The online version ${L('gives UTC back', SRC.pq2)}.</p>
<h2>Only some rows are off</h2>
<p>This happens when two exports share one sheet. People sleep at night, and that shows it:</p>
<ol><li>Add the hour in a new column: <code>=HOUR(B2)</code>.</li><li>Make a pivot table: the hour in rows, the source file in columns, a count as values.</li><li>Show the values as a share of the column total.</li><li>Compare the quiet hours. If one file sleeps from 1 to 6 am and another from 9 pm to 2 am, one of them is on another clock.</li></ol>` },
    ar: { title: 'الوقت في Excel متقدم أو متأخر ساعات: كيف تكتشفه وتصححه', short: 'Excel: الوقت يختلف 3 أو 4 أو 5 ساعات', body: `
<p>إذا كان ملف كامل متأخرًا 4 ساعات عن وقت مسقط، فالأرجح أنه بتوقيت UTC، وهو التوقيت العالمي المشترك. برنامج Excel يعرض الوقت كما كُتب ولا يحوّله.</p>
<h2>تصحيح عمود كامل</h2>
<ol><li>اعرف الفرق بين مدينتك و UTC. مسقط متقدمة 4 ساعات.</li><li>في عمود فارغ اكتب <code>=B2+4/24</code> إن كانت مدينتك متقدمة، أو <code>=B2-5/24</code> إن كانت متأخرة.</li><li>انسخ المعادلة إلى بقية الصفوف، واجعل تنسيق العمود مثل القديم. وأبقِ العمود القديم.</li></ol>
<p>في البلاد التي تغيّر الساعة صيفًا لا يصلح رقم واحد للسنة كلها، فيجب تحويل كل صف حسب تاريخه. في Power Query على الحاسوب تفعل ذلك الدالة ${L('DateTimeZone.ToLocal', SRC.pq)}، أما النسخة التي تعمل على الإنترنت ${L('فتعيد توقيت UTC', SRC.pq2)}.</p>
<h2>بعض الصفوف فقط خاطئة</h2>
<p>يحدث هذا حين يجتمع ملفان في جدول واحد. والناس ينامون ليلًا، وهذا يكشف الخطأ:</p>
<ol><li>أضف عمودًا للساعة: <code>=HOUR(B2)</code>.</li><li>أنشئ جدولًا محوريًا: الساعة في الصفوف، واسم الملف في الأعمدة، وعدد السجلات في القيم.</li><li>اعرض القيم كنسبة من مجموع العمود.</li><li>قارن ساعات الهدوء. إذا كان ملف ينام من 1 إلى 6 صباحًا وآخر من 9 مساءً إلى 2 صباحًا، فأحدهما بتوقيت آخر.</li></ol>` }
  },
  odoo: {
    en: { title: 'Odoo export shows the wrong time', short: 'Odoo: attendance export is hours off', body: `
<p>Odoo keeps every date and time in UTC and shows it on the screen in your own time zone. The exported file can still hold UTC, so a shift that starts at 8 am in Muscat reads 4 am in Excel.</p>
<p>People report this on Odoo's forum, and the answer there is that ${L('exports are in UTC', SRC.odoo1)} so that users in different countries can share them. Another user found that the ${L('export followed the time zone in his profile', SRC.odoo2)}. It depends on your version and setup, so test it.</p>
<h2>Test it with one record</h2>
<ol><li>Open one attendance record that you know, and note the time on the screen.</li><li>Export that record alone and look at the time in the file.</li><li>If they differ, count the hours. That is what must be added or taken off.</li></ol>
<h2>Stop it</h2>
<ul><li>Check the time zone in your user preferences in Odoo, then export again and repeat the test.</li><li>If nothing changes, ask whoever runs Odoo to add a column in local time to the export.</li><li>Until then, convert the file each month before you use it.</li></ul>` },
    ar: { title: 'ملف Odoo يعرض وقتًا خاطئًا', short: 'Odoo: ملف الحضور يختلف ساعات', body: `
<p>يحفظ Odoo كل تاريخ ووقت بتوقيت UTC، ويعرضه على الشاشة بتوقيتك أنت. لكن الملف الذي تصدّره قد يبقى بتوقيت UTC، فالدوام الذي يبدأ في الثامنة صباحًا في مسقط يظهر في Excel عند الرابعة.</p>
<p>اشتكى مستخدمون من هذا في منتدى Odoo، وكان الجواب أن ${L('الملفات تُصدَّر بتوقيت UTC', SRC.odoo1)} حتى يتبادلها أناس في بلاد مختلفة. ووجد مستخدم آخر أن ${L('الملف اتبع التوقيت المكتوب في حسابه', SRC.odoo2)}. فالأمر يعتمد على النسخة والإعدادات، فجرّب بنفسك.</p>
<h2>جرّب بسجل واحد</h2>
<ol><li>افتح سجل حضور تعرفه، وانظر الوقت على الشاشة.</li><li>صدّر هذا السجل وحده، وانظر الوقت في الملف.</li><li>إن اختلفا، فاحسب الفرق بالساعات. هذا ما يجب أن يُضاف أو يُطرح.</li></ol>
<h2>حتى لا يتكرر</h2>
<ul><li>راجع المنطقة الزمنية في إعدادات حسابك في Odoo، ثم صدّر من جديد وأعد التجربة.</li><li>إن لم يتغير شيء، فاطلب ممن يدير Odoo أن يضيف عمودًا بالتوقيت المحلي إلى الملف.</li><li>وحتى ذلك الحين حوّل الملف كل شهر قبل أن تستعمله.</li></ul>` }
  },
  shopify: {
    en: { title: 'Shopify export and another system do not agree on the time', short: 'Shopify: orders and till do not line up', body: `
<p>Shopify's transaction export writes the time together with its ${L('difference from UTC', SRC.shop)}, for example <code>+0400</code>. That file is safe, as long as the last part stays with the time.</p>
<p>The trouble starts when a tool in between drops that part, or when the other system in your sheet writes UTC.</p>
<h2>Check it</h2>
<ol><li>Look at the last characters of a time. <code>+0400</code> or <code>UTC</code> names the clock. Nothing there means you must ask.</li><li>In Shopify, look at the store's time zone under Settings, General.</li><li>Find one order that you remember, and compare it with the same sale in the other system.</li></ol>
<h2>Keep it right</h2>
<ul><li>Do not cut the <code>+0400</code> off to make the column look tidy.</li><li>If you use an app that copies orders into a sheet, set its reporting time zone to the store's.</li></ul>` },
    ar: { title: 'الوقت في ملف Shopify لا يطابق النظام الآخر', short: 'Shopify: وقت الطلبات لا يطابق الصندوق', body: `
<p>ملف المعاملات من Shopify يكتب الوقت ومعه ${L('الفرق عن UTC', SRC.shop)}، مثل <code>+0400</code>. هذا الملف سليم ما دام هذا الجزء باقيًا بجانب الوقت.</p>
<p>تبدأ المشكلة حين يحذف برنامج وسيط هذا الجزء، أو حين يكتب النظام الآخر في جدولك بتوقيت UTC.</p>
<h2>كيف تتأكد</h2>
<ol><li>انظر إلى آخر خانة الوقت. إن وجدت <code>+0400</code> أو <code>UTC</code> فالتوقيت معروف. وإن لم تجد شيئًا فعليك أن تسأل.</li><li>في Shopify راجع المنطقة الزمنية للمتجر من الإعدادات، ثم عام.</li><li>ابحث عن طلب تتذكره، وقارنه بالبيع نفسه في النظام الآخر.</li></ol>
<h2>حافظ على صحته</h2>
<ul><li>لا تحذف <code>+0400</code> كي يبدو العمود مرتبًا.</li><li>إن كان تطبيق ينقل الطلبات إلى جدولك، فاضبط توقيته على توقيت المتجر.</li></ul>` }
  },
  sheets: {
    en: { title: 'Google Sheets shows the wrong time', short: 'Google Sheets: NOW() is hours off', body: `
<p>Every spreadsheet has a time zone of its own, which may not be yours. Formulas such as <code>NOW()</code> and the times of form answers follow it.</p>
<h2>Fix the setting</h2>
<ol><li>On a computer, open the sheet and choose ${L('File, then Settings', SRC.sheets)}.</li><li>Under General, choose your time zone, and save.</li></ol>
<p>This changes formulas from now on. Times that were pasted in stay as they are.</p>
<h2>Pasted rows are hours off</h2>
<p>Then the system they came from wrote another clock. The free <a href="https://github.com/jssrom/clock-doctor/blob/main/addon/README.md">ClockDoctor menu for Google Sheets</a> finds those rows and adds a repaired column.</p>` },
    ar: { title: 'الوقت خاطئ في Google Sheets', short: 'Google Sheets: الدالة <bdi dir="ltr">NOW()</bdi> تختلف ساعات', body: `
<p>لكل جدول منطقة زمنية خاصة به، وقد لا تكون منطقتك. والدوال مثل <code>NOW()</code> وأوقات إجابات النماذج تتبعها.</p>
<h2>صحح الإعداد</h2>
<ol><li>على الحاسوب افتح الجدول واختر ${L('ملف، ثم الإعدادات', SRC.sheets)}.</li><li>من القسم العام اختر منطقتك الزمنية ثم احفظ.</li></ol>
<p>هذا يغيّر الدوال من الآن فصاعدًا. أما الأوقات التي لُصقت فتبقى كما هي.</p>
<h2>الصفوف الملصوقة مختلفة ساعات</h2>
<p>إذن كتبها النظام الذي جاءت منه بتوقيت آخر. قائمة <a href="https://github.com/jssrom/clock-doctor/blob/main/addon/README.md">ClockDoctor المجانية في Google Sheets</a> تجد هذه الصفوف وتضيف عمودًا مصحَّحًا.</p>` }
  },
  privacy: {
    en: { title: 'Privacy', short: 'Privacy', body: `
<p>ClockDoctor has no server, no account and no tracking.</p>
<ul><li><b>The page:</b> your table is read on your own device and is never sent anywhere. Turn on airplane mode after the page has opened, and it still works.</li>
<li><b>What the page remembers, on your device only:</b> your language, the last city you chose, the headings of the last table you repaired and the names of the part that was off, and how many tables you checked. Never the rows. "Forget this" on the first screen deletes it.</li>
<li><b>The Google Sheets add-on:</b> it runs inside your own Google account and can read only the spreadsheet it was added to. The author sees nothing.</li>
<li><b>The optional weekly check:</b> it sends one email, to you, from your own account, and only when something is off.</li>
<li><b>Hosting:</b> the page is served by GitHub Pages. GitHub may log visits, as every web host can.</li></ul>
<p>Questions: ${L('open an issue on GitHub', 'https://github.com/jssrom/clock-doctor/issues')}.</p>` },
    ar: { title: 'الخصوصية', short: 'الخصوصية', body: `
<p>ليس لأداة ClockDoctor خادم ولا حسابات ولا تتبع.</p>
<ul><li><b>الصفحة:</b> جدولك يُقرأ على جهازك ولا يُرسل إلى أي مكان. شغّل وضع الطيران بعد فتح الصفحة، وستعمل كما هي.</li>
<li><b>ما تتذكره الصفحة، على جهازك فقط:</b> لغتك، وآخر مدينة اخترتها، وعناوين آخر جدول صححته واسم الجزء الخاطئ فيه، وعدد الجداول التي فحصتها. ولا تحفظ الصفوف أبدًا. زر «امسح هذا السجل» في الشاشة الأولى يحذف ذلك كله.</li>
<li><b>إضافة Google Sheets:</b> تعمل داخل حسابك أنت، ولا تقرأ إلا الجدول الذي أُضيفت إليه. ولا يرى صاحب الأداة شيئًا.</li>
<li><b>الفحص الأسبوعي الاختياري:</b> يرسل رسالة واحدة إليك أنت، من حسابك أنت، وفقط حين يجد خللًا.</li>
<li><b>الاستضافة:</b> الصفحة على GitHub Pages، وقد يسجل GitHub الزيارات كما تفعل أي استضافة.</li></ul>
<p>للأسئلة: ${L('افتح موضوعًا على GitHub', 'https://github.com/jssrom/clock-doctor/issues')}.</p>` }
  },
  terms: {
    en: { title: 'Terms of use', short: 'Terms of use', body: `
<p>ClockDoctor is free, for private use and for work. The code is open, under the ${L('MIT license', 'https://github.com/jssrom/clock-doctor/blob/main/LICENSE')}.</p>
<ul><li><b>Check the result.</b> It finds wrong rows from the rhythm of people, so it can miss some and it can be wrong. Before you use a repaired column for pay, tax or anything that matters, compare a few rows with something you know.</li>
<li><b>Your data stays yours.</b> It is not sent to anyone. See the <a href="privacy-en.html">privacy page</a>.</li>
<li><b>No guarantee.</b> It is given as it is. As the license says, the author is not liable for loss that comes from using it.</li>
<li><b>Changes.</b> It may change or stop at any time. Your files keep working without it.</li></ul>
<p>For help, ${L('open an issue on GitHub', 'https://github.com/jssrom/clock-doctor/issues')}.</p>` },
    ar: { title: 'شروط الاستخدام', short: 'شروط الاستخدام', body: `
<p>ClockDoctor مجاني، للاستخدام الشخصي وللعمل. والبرنامج مفتوح المصدر وفق ${L('رخصة MIT', 'https://github.com/jssrom/clock-doctor/blob/main/LICENSE')}.</p>
<ul><li><b>راجع النتيجة.</b> تجد الأداة الصفوف الخاطئة من إيقاع الناس، فقد يفوتها بعضها وقد تخطئ. قبل أن تعتمد العمود المصحَّح في الرواتب أو الضرائب أو أي أمر مهم، قارن بضعة صفوف بشيء تعرفه.</li>
<li><b>بياناتك لك.</b> لا تُرسل إلى أحد. راجع <a href="privacy-ar.html">صفحة الخصوصية</a>.</li>
<li><b>بلا ضمان.</b> الأداة مقدمة كما هي. وكما تنص الرخصة، لا يتحمل صاحبها خسارة تنتج عن استخدامها.</li>
<li><b>التغيير.</b> قد تتغير الأداة أو تتوقف في أي وقت، وملفاتك تعمل من دونها.</li></ul>
<p>للمساعدة: ${L('افتح موضوعًا على GitHub', 'https://github.com/jssrom/clock-doctor/issues')}.</p>` }
  }
};
const say = {
  en: { other: 'العربية', index: 'When the times in your sheet are hours off', lead: 'Short guides. Each takes about a minute.', go: 'Check your file', pitch: 'ClockDoctor finds the rows that are hours off and repairs them. Free, no sign-up, and your table stays on your device.', all: 'All guides' },
  ar: { other: 'English', index: 'حين يختلف الوقت في جدولك ساعات', lead: 'أدلة قصيرة، كل واحد منها يُقرأ في دقيقة.', go: 'افحص ملفك', pitch: 'يجد ClockDoctor الصفوف التي يختلف وقتها ساعات ويصححها. مجاني وبلا تسجيل، وجدولك يبقى على جهازك.', all: 'كل الأدلة' }
};
const CSS = `:root{color-scheme:light dark;--bg:light-dark(#fff,#101a1c);--ink:light-dark(#14252a,#e8efef);--soft:light-dark(#51646a,#a3b5b8);--act:light-dark(#0f5c68,#7fd0dc);--on:light-dark(#fff,#0a2126);--night:light-dark(#e9eff0,#1b2c30)}
*{box-sizing:border-box}body{margin:0;background:var(--bg);color:var(--ink);font:1.0625rem/1.6 "IBM Plex Sans",Inter,system-ui,-apple-system,"Segoe UI",Roboto,sans-serif;overflow-wrap:break-word}
[dir=rtl] body{font-family:"IBM Plex Sans Arabic","SF Arabic",system-ui,"Segoe UI","Noto Sans Arabic",Tahoma,sans-serif;line-height:1.85}
header{background:#14343b;color:#fff}.in{max-width:680px;margin:0 auto;padding:18px 20px}header .in{display:flex;justify-content:space-between;align-items:center}header a{color:#fff;text-decoration:none;display:flex;gap:10px;align-items:center;font-weight:700;min-height:44px}header a[lang]{font-weight:500}header svg{width:32px}
main{padding-bottom:56px!important}h1{font-size:clamp(1.7rem,6vw,2.3rem);line-height:1.2;letter-spacing:-.015em;margin:18px 0 14px;text-wrap:balance}h2{font-size:1.25rem;margin:30px 0 6px}[dir=rtl] h1,[dir=rtl] h2{letter-spacing:0;line-height:1.5}p{margin:0 0 12px}li{margin-bottom:8px}ol,ul{padding-inline-start:24px;margin:8px 0}
a{color:var(--act);text-underline-offset:3px}code{direction:ltr;unicode-bidi:isolate;background:var(--night);padding:2px 6px;border-radius:5px;font-size:.92em}
.go{margin-top:34px;padding:20px;border-radius:10px;background:var(--night)}.go a{display:inline-flex;align-items:center;min-height:46px;padding:10px 20px;border-radius:8px;background:var(--act);color:var(--on);font-weight:600;text-decoration:none}.list{list-style:none;padding:0}.bare{padding:0;background:none}.list a{display:block;padding:11px 0;font-weight:600}`;
const page = (name, lang, title, body, about) => `<!DOCTYPE html>
<html lang="${lang}" dir="${lang === 'ar' ? 'rtl' : 'ltr'}">
<head>
<meta charset="utf-8"><meta name="viewport" content="width=device-width, initial-scale=1">
<title>${title} · ClockDoctor</title>
<meta name="description" content="${about.replace(/<[^>]+>/g, '').replace(/"/g, '&quot;').slice(0, 155)}">
<meta property="og:title" content="${title}"><meta property="og:image" content="${SITE}icons/preview.png"><meta name="twitter:card" content="summary_large_image">
<link rel="canonical" href="${SITE}guides/${name}">
${['en', 'ar'].map(l => `<link rel="alternate" hreflang="${l}" href="${SITE}guides/${other(name, l)}">`).join('\n')}
<link rel="icon" href="../icons/icon-192.png">
<style>${CSS}</style>
</head>
<body>
<header><div class="in"><a href="../#${lang}" dir="ltr">${logo()}ClockDoctor</a><a href="${other(name, lang === 'en' ? 'ar' : 'en')}" lang="${lang === 'en' ? 'ar' : 'en'}">${say[lang].other}</a></div></header>
<main class="in">
<h1>${title}</h1>${body}
</main>
</body>
</html>
`;
const other = (name, lang) => name.replace(/(-|^)(en|ar)\.html$/, `$1${lang}.html`);
const all = [];
for (const lang of ['en', 'ar']) {
  const t = say[lang], go = `\n<div class="go"><p>${t.pitch}</p><a href="../#${lang}">${t.go}</a></div>`;
  for (const k of Object.keys(pages)) {
    const p = pages[k][lang];
    save(`${k}-${lang}.html`, page(`${k}-${lang}.html`, lang, p.title, p.body + (k === 'privacy' || k === 'terms' ? '' : k === 'dawn' ? go.replace(`<p>${t.pitch}</p>`, '').replace('"go"', '"go bare"') : go) + `\n<p style="margin-top:24px"><a href="${lang}.html">${t.all}</a></p>`, p.about || p.body.trim().split('</p>')[0]));
  }
  save(`${lang}.html`, page(`${lang}.html`, lang, t.index, `\n<p>${t.lead}</p>\n<ul class="list">${Object.keys(pages).map(k => `<li><a href="${k}-${lang}.html">${pages[k][lang].short}</a></li>`).join('')}</ul>` + go, t.pitch));
}
fs.writeFileSync(path.join(__dirname, '../sitemap.xml'), `<?xml version="1.0" encoding="UTF-8"?>\n<urlset xmlns="http://www.sitemaps.org/schemas/sitemap/0.9">\n${['', ...all.map(f => 'guides/' + f)].map(f => `  <url><loc>${SITE}${f}</loc></url>`).join('\n')}\n</urlset>\n`);
console.log(all.length + ' pages');
function save(f, html) { all.push(f); fs.writeFileSync(path.join(__dirname, f), html); }
