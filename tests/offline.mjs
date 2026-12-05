// Offline test: load once online, go offline, reload, use the tools. Usage: node tests/offline.mjs <url> [--full]
import { launch, fx, checker, runTool } from './helpers.mjs';

const BASE = process.argv[2] || 'http://localhost:4199/';
const FULL = process.argv.includes('--full');
const { ok, done } = checker();

const browser = await launch();
const ctx = await browser.newContext({ acceptDownloads: true });
const page = await ctx.newPage();
page.on('dialog', (d) => d.accept());
const status = () => page.locator('#status').textContent();

await page.goto(BASE);
await page.evaluate(() => navigator.serviceWorker.ready);
await page.reload(); // now the page is controlled by the service worker
ok(await page.evaluate(() => !!navigator.serviceWorker.controller), 'service worker controls the page');

// Warm up while online so lazily loaded files (pdf.js worker, fonts, engine) get cached.
await page.setInputFiles('#pdf2img-file', fx('a3.pdf'));
ok(!!(await runTool(page, 'pdf2img-btn')), 'online: PDF -> JPG');
if (FULL) {
  await page.setInputFiles('#office-file', fx('hello.docx'));
  ok(!!(await runTool(page, 'office-btn', 240000)), 'online: Office engine loaded');
}

await ctx.setOffline(true);
await page.reload();
ok((await page.title()) === 'LocalPDF Suite', 'app loads with no network');

await page.setInputFiles('#merge-file', [fx('a3.pdf'), fx('b2.pdf')]);
ok(!!(await runTool(page, 'merge-btn')), 'offline: merge — ' + (await status()));
await page.setInputFiles('#pdf2img-file', fx('a3.pdf'));
ok(!!(await runTool(page, 'pdf2img-btn')), 'offline: PDF -> JPG — ' + (await status()));
await page.setInputFiles('#ed-file', fx('a3.pdf'));
await page.click('#ed-load');
await page.waitForFunction(() => document.getElementById('ed-page').textContent.startsWith('Page 1'));
await page.click('#ed-cover');
ok(!!(await runTool(page, 'ed-flatten')), 'offline: editor flatten — ' + (await status()));
await page.setInputFiles('#p2o-file', fx('table.pdf'));
ok(!!(await runTool(page, 'p2o-word')), 'offline: PDF -> Word — ' + (await status()));
ok(!!(await runTool(page, 'p2o-excel')), 'offline: PDF -> Excel — ' + (await status()));
if (FULL) {
  await page.setInputFiles('#office-file', fx('hello.docx'));
  ok(!!(await runTool(page, 'office-btn', 240000)), 'offline: DOCX -> PDF from cached engine — ' + (await status()));
}

await browser.close();
done('offline');
