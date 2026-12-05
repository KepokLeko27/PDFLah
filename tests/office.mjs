// Office <-> PDF test (full build only). Usage: node tests/office.mjs <url>
// The first run downloads/compiles the ~240 MB engine, so it can take a minute or two.
import { launch, fx, checker, watchNetwork, pageTexts, runTool, readZipEntry } from './helpers.mjs';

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

ok(await page.evaluate(() => crossOriginIsolated), 'page is cross-origin isolated (COOP/COEP)');

// DOCX -> PDF
await page.setInputFiles('#office-file', fx('hello.docx'));
const t0 = Date.now();
let f = await runTool(page, 'office-btn', 240000);
ok(/240 MB/.test(dialog), 'asks before downloading the engine: ' + dialog);
const text = f ? (await pageTexts(f))[0] : '';
ok(text.includes('OFFICETEST'), `DOCX -> PDF (${Math.round((Date.now() - t0) / 1000)}s): "${text}"`);

// PDF -> DOCX (text only, via RTF). Check the DOCX XML contains the text incl. special characters.
await page.setInputFiles('#pdf2docx-file', fx('special.pdf'));
f = await runTool(page, 'pdf2docx-btn', 120000);
const docText = f ? readZipEntry(f, 'word/document.xml').replace(/<[^>]+>/g, ' ').replace(/\s+/g, ' ') : '';
ok(docText.includes('{braces}') && docText.includes('café') && docText.includes('Second page text'), `PDF -> DOCX text kept: "${docText.trim()}"`);
const xml = f ? readZipEntry(f, 'word/document.xml') : '';
ok(/w:type="page"|pageBreakBefore/.test(xml), 'PDF -> DOCX keeps the page break');

// Broken input is rejected by the signature check (not "converted" as plain text)
await page.setInputFiles('#office-file', { name: 'broken.docx', mimeType: 'application/octet-stream', buffer: Buffer.from('not a docx at all') });
f = await runTool(page, 'office-btn');
ok(!f && /not a real \.docx/.test(await status()), 'broken docx -> ' + (await status()));

// A plain multi-page PDF
await page.setInputFiles('#pdf2docx-file', fx('a3.pdf'));
f = await runTool(page, 'pdf2docx-btn', 120000);
ok(!!f, 'PDF -> DOCX on a normal PDF: ' + (await status()));

ok(net.foreign.length === 0, 'no requests to other origins' + (net.foreign.length ? ': ' + net.foreign.join(', ') : ''));
ok(net.biggestBody() === 0, `no request carried a body (largest: ${net.biggestBody()} bytes)`);
await browser.close();
done('office');
