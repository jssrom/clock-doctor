/*
 * Looks for barriers to people who use a screen reader, large text or a keyboard, on every screen,
 * in both languages, light and dark. Needs Playwright and axe-core. It cannot replace a person
 * who uses VoiceOver every day.
 *
 *   node test/audit.js            BROWSER=webkit by default
 *   PICTURES=1 node test/audit.js also prints small pictures as text, to look at them from a log
 */
'use strict';
const fs = require('fs'), path = require('path'), playwright = require('playwright'), axe = fs.readFileSync(require.resolve('axe-core/axe.min.js'), 'utf8');
const kind = process.env.BROWSER || 'webkit', PAGE = 'file://' + path.join(__dirname, '../index.html');
(async () => {
  const browser = await playwright[kind].launch(), found = new Map();
  for (const lang of ['en', 'ar']) for (const colorScheme of ['light', 'dark']) {
    const context = await browser.newContext({ ...(kind === 'webkit' ? { ...playwright.devices['iPhone 15'], defaultBrowserType: undefined } : {}), viewport: { width: 390, height: 844 }, deviceScaleFactor: 1, colorScheme, reducedMotion: 'reduce', timezoneId: 'Asia/Muscat', acceptDownloads: true });
    const page = await context.newPage(), ready = () => page.waitForFunction(() => document.body.getAttribute('aria-busy') === 'false');
    page.on('pageerror', e => console.log('SCRIPT ERROR', lang, e.message));
    const look = async name => {
      await page.waitForTimeout(150);
      if (!await page.evaluate(() => window.axe)) await page.evaluate(axe);
      const r = await page.evaluate(() => axe.run(document, { resultTypes: ['violations'] }));
      r.violations.forEach(v => v.nodes.forEach(n => { const k = `${v.impact} ${v.id}: ${v.help} | ${n.target.join(' ')} | ${(n.any[0] || n.all[0] || n.none[0] || {}).message || ''}`; found.set(k, (found.get(k) || new Set()).add(`${name}-${lang}-${colorScheme}`)); }));
      if (process.env.PICTURES && (lang === 'en') === (colorScheme === 'light')) console.log(`PICTURE ${kind}-${name}-${lang}-${colorScheme} ${(await page.screenshot({ type: 'jpeg', quality: 55, fullPage: name === 'answered' })).toString('base64')}`);
    };
    await page.goto(PAGE + '#' + lang); await look('start');
    await page.click('#sample'); await ready(); await look('found');
    await page.fill('#city', 'new'); await look('typing');
    await page.press('#city', 'Enter'); await ready(); await page.click('#more summary'); await look('answered');
    await page.click('#save'); await page.waitForFunction(() => document.getElementById('pic').naturalWidth > 0); await look('done');
    await context.close();
  }
  await browser.close();
  for (const [k, where] of found) console.log('BARRIER ' + k + ' | ' + [...where].join(', '));
  console.log(`${found.size} barriers found by axe-core in ${kind}`);
  process.exitCode = found.size ? 1 : 0;
})();
