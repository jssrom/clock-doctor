/* Draws the app icons, the picture that shows when the link is shared, and the two app screenshots.
   Needs Playwright and Chrome:  node icons/make.js */
'use strict';
const path = require('path'), { execSync } = require('child_process'), { logo } = require('../icons.js');
const { chromium } = require(path.join(execSync('npm root -g').toString().trim(), 'playwright'));
const executablePath = process.env.CHROME || '/usr/bin/google-chrome', at = f => path.join(__dirname, f), PAGE = 'file://' + path.join(__dirname, '../index.html#en');
(async () => {
  const browser = await chromium.launch({ executablePath, args: ['--no-sandbox'] }), page = await browser.newPage();
  for (const [name, size] of [['icon-512.png', 512], ['icon-192.png', 192], ['apple-touch-icon.png', 180], ['store-128.png', 128], ['store-32.png', 32]]) {
    await page.setViewportSize({ width: size, height: size });
    await page.setContent(`<style>body{margin:0}svg{display:block;width:${size}px;height:${size}px}</style>` + logo('#14343b', 0));
    await page.screenshot({ path: at(name) });
  }
  const day = [3, 2, 1, 1, 1, 2, 6, 14, 26, 38, 46, 52, 60, 56, 50, 48, 54, 64, 70, 60, 44, 30, 17, 8];
  const bars = (c, by, colour) => `<div class="t"><b></b>${c.map((_, h) => `<i style="height:${c[(h - by + 24) % 24] / 70 * 100}%;background:${colour}"></i>`).join('')}</div>`;
  await page.setViewportSize({ width: 1200, height: 630 });
  await page.setContent(`<style>body{margin:0;background:#14343b;color:#fff;font-family:Inter,"IBM Plex Sans",system-ui,sans-serif;padding:40px 64px;box-sizing:border-box;height:630px}
    p{margin:0}.b{display:flex;gap:16px;align-items:center;font-size:30px;font-weight:700}.b svg{width:56px}h1{font-size:72px;line-height:1.03;letter-spacing:-.03em;margin:16px 0 18px;font-weight:750}
    .t{position:relative;display:flex;align-items:flex-end;gap:5px;height:100px;background:#1f474f;border-radius:10px;padding:8px 6px 0;overflow:hidden}.t i{flex:1;border-radius:3px 3px 0 0;position:relative}.t b{position:absolute;inset:0 75% 0 0;background:#0c262c}
    .n{display:flex;justify-content:space-between;font-size:25px;font-weight:600;margin:14px 0 7px}</style>
    <div class="b">${logo()}ClockDoctor</div><h1>Your busiest hour<br>may be wrong.</h1>
    <div class="n" style="color:#ff8f66"><span>Web shop, as exported</span><span>5 hours ahead</span></div>${bars(day, 5, '#ff8f66')}
    <div class="n" style="color:#79bff5"><span>Web shop, repaired</span></div>${bars(day, 0, '#79bff5')}`);
  await page.screenshot({ path: at('preview.png') });

  // The small card in Google's add-on store.
  await page.setViewportSize({ width: 220, height: 140 });
  await page.setContent(`<style>body{margin:0;background:#14343b;color:#fff;font:700 21px Inter,"IBM Plex Sans",system-ui,sans-serif;height:140px;display:grid;place-content:center;justify-items:center;gap:8px}svg{width:62px}</style>${logo()}ClockDoctor`);
  await page.screenshot({ path: at('store-card.png') });

  const phone = await browser.newContext({ viewport: { width: 390, height: 844 }, deviceScaleFactor: 2, timezoneId: 'America/New_York', acceptDownloads: true }), p = await phone.newPage();
  await p.goto(PAGE); await p.click('#sample'); await p.waitForSelector('#result:not([hidden])'); await p.waitForTimeout(300);
  await p.screenshot({ path: at('shot-2.png') });
  await p.click('#goAsk'); await p.click('#guess0'); await p.waitForSelector('#cityIs:not([hidden])'); await p.click('#save'); await p.waitForFunction(() => document.getElementById('pic').naturalWidth); await p.waitForTimeout(300);
  await p.screenshot({ path: at('shot-1.png') });
  await browser.close();
})();
