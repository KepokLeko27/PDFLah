// Office converter test (full build only). Usage: node tests/office.mjs <url>
// The first run downloads/compiles the ~240 MB engine, so it can take a minute or two.
import fs from 'node:fs';
import { launch, fx, OUT, checker, watchNetwork, pageTexts, runTool, readZipEntry } from './helpers.mjs';

const BASE = process.argv[2] || 'http://localhost:4199/';
const { ok, done } = checker();

const browser = await launch();
const ctx = await browser.newContext({ acceptDownloads: true });
const page = await ctx.newPage();
const net = watchNetwork(ctx, new URL(BASE).origin);
let dialog = '';
page.on('dialog', (d) => { dialog = d.message(); d.accept(); });
await page.goto(BASE);
const status = () => page.locator('#status').textContent();
const secs = (t0) => Math.round((Date.now() - t0) / 1000);

ok(await page.evaluate(() => crossOriginIsolated), 'page is cross-origin isolated (COOP/COEP)');

// A picture in the very first conversion used to hang the fresh engine at "70% (Saving)" forever
// (fixed by a warm-up conversion when the engine starts). Must stay the first conversion of this test.
await page.setInputFiles('#office-file', fx('picture.docx'));
await page.selectOption('#office-format', 'pdf');
let t0 = Date.now();
let f = await runTool(page, 'office-btn', 90000);
ok(/240 MB/.test(dialog), 'asks before downloading the engine: ' + dialog);
ok(!!f && (await pageTexts(f))[0].includes('PICTURETEST'), `first conversion has a picture: done in ${secs(t0)}s, not stuck` + (f ? '' : ' -> ' + (await status())));

// DOCX -> PDF
await page.setInputFiles('#office-file', fx('hello.docx'));
await page.selectOption('#office-format', 'pdf');
t0 = Date.now();
f = await runTool(page, 'office-btn', 240000);
const text = f ? (await pageTexts(f))[0] : '';
ok(text.includes('OFFICETEST'), `DOCX -> PDF (${secs(t0)}s): "${text}"`);

// DOCX -> ODT and RTF (other formats, same engine)
await page.selectOption('#office-format', 'odt');
f = await runTool(page, 'office-btn', 120000);
ok(!!f && f.endsWith('.odt') && readZipEntry(f, 'content.xml').includes('OFFICETEST'), 'DOCX -> ODT keeps the text');
await page.selectOption('#office-format', 'rtf');
f = await runTool(page, 'office-btn', 120000);
ok(!!f && fs.readFileSync(f, 'latin1').startsWith('{\\rtf') && fs.readFileSync(f, 'latin1').includes('OFFICETEST'), 'DOCX -> RTF keeps the text');

// Impossible combination is refused with a clear message
await page.selectOption('#office-format', 'xlsx');
f = await runTool(page, 'office-btn');
ok(!f && /can be converted to/.test(await status()), 'DOCX -> XLSX refused: ' + (await status()));

// Broken input is rejected by the signature check (not "converted" as plain text)
await page.selectOption('#office-format', 'pdf');
await page.setInputFiles('#office-file', { name: 'broken.docx', mimeType: 'application/octet-stream', buffer: Buffer.from('not a docx at all') });
f = await runTool(page, 'office-btn');
ok(!f && /not a real \.docx/.test(await status()), 'broken docx -> ' + (await status()));

// Extra fonts: a fake font is rejected; a real one (if this machine has Arial) restarts the engine with it
await page.setInputFiles('#office-file', fx('hello.docx'));
await page.setInputFiles('#office-fonts', { name: 'fake.ttf', mimeType: 'font/ttf', buffer: Buffer.from('<script>alert(1)</script>') });
f = await runTool(page, 'office-btn');
ok(!f && /not a TrueType\/OpenType font/.test(await status()), 'fake font -> ' + (await status()));
const arial = ['C:/Windows/Fonts/arial.ttf', '/Library/Fonts/Arial.ttf', '/usr/share/fonts/truetype/msttcorefonts/Arial.ttf'].find((p) => fs.existsSync(p));
if (arial) {
  await page.setInputFiles('#office-fonts', arial);
  t0 = Date.now();
  f = await runTool(page, 'office-btn', 240000);
  ok(!!f && /with 1 extra font/.test(await status()), `DOCX -> PDF with an extra font (${secs(t0)}s): ${await status()}`);
} else console.log('SKIP  extra real font (no Arial on this machine)');

// Any file -> PDF uses the same engine: a Word file, an HTML page and a PDF in one go
await page.setInputFiles('#office-fonts', []);
const fxFile = (name) => ({ name, mimeType: '', buffer: fs.readFileSync(fx(name)) });
await page.setInputFiles('#any-file', [
  fxFile('hello.docx'),
  { name: 'page.html', mimeType: 'text/html', buffer: Buffer.from('<html><body><h1>HTMLWORD</h1><img src="https://example.com/tracker.png"><script>document.title="pwned"</script></body></html>') },
  fxFile('a3.pdf'),
]);
t0 = Date.now();
f = await runTool(page, 'any-btn', 240000);
const anyTexts = f ? await pageTexts(f) : [];
ok(anyTexts.length === 5 && anyTexts[0].includes('OFFICETEST') && anyTexts[1].includes('HTMLWORD') && anyTexts[2].includes('A page 1'),
  `any -> PDF with Word + HTML + PDF (${secs(t0)}s): ${anyTexts.length} pages`);
ok((await page.title()) !== 'pwned', 'any -> PDF: the HTML page\'s script never ran in the app');

// Two Office conversions started together run one after the other; the second says it's waiting.
await page.setInputFiles('#office-file', fx('hello.docx'));
await page.selectOption('#office-format', 'pdf');
await page.setInputFiles('#any-file', [fxFile('hello.docx')]);
await page.evaluate(() => {
  window.statusLog = [];
  new MutationObserver(() => window.statusLog.push(document.getElementById('status').textContent))
    .observe(document.getElementById('status'), { childList: true, characterData: true, subtree: true });
});
const both = Promise.all([page.waitForEvent('download', { timeout: 120000 }), page.waitForEvent('download', { timeout: 120000 })]);
await Promise.all([page.click('#office-btn'), page.click('#any-btn')]);
const pair = await both.catch(() => []);
const log = await page.evaluate(() => window.statusLog);
const pairTexts = await Promise.all(pair.map(async (d, k) => { const p = `${OUT}/both-${k}-${d.suggestedFilename()}`; await d.saveAs(p); return (await pageTexts(p))[0]; }));
ok(pairTexts.length === 2 && pairTexts.every((t) => t.includes('OFFICETEST')), 'two Office conversions at once: both files come out right');
ok(log.some((l) => /^Waiting for hello\.docx/.test(l)) && /^Done/.test(log.at(-1)), 'the second conversion waits its turn and says so: ' + log.filter((l) => /Waiting|Done/.test(l)).join(' | '));

ok(net.foreign.length === 0, 'no requests to other origins' + (net.foreign.length ? ': ' + net.foreign.join(', ') : ''));
ok(net.biggestBody() === 0, `no request carried a body (largest: ${net.biggestBody()} bytes)`);
await browser.close();
done('office');
