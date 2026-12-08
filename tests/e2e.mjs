// Main browser test: every PDF tool, bad files, XSS, network + CSP. Usage: node tests/e2e.mjs <url> [--full]
import fs from 'node:fs';
import path from 'node:path';
import { PDFDocument } from 'pdf-lib';
import { launch, fx, OUT, checker, watchNetwork, pageTexts, zipEntries, readZipEntry } from './helpers.mjs';

const BASE = process.argv[2] || 'http://localhost:4199/';
const FULL = process.argv.includes('--full');
const origin = new URL(BASE).origin;
const { ok, done } = checker();

const browser = await launch();
const ctx = await browser.newContext({ acceptDownloads: true, viewport: { width: 1300, height: 1800 } });
const page = await ctx.newPage();
const net = watchNetwork(ctx, origin);
const consoleErrors = [], csp = [];
page.on('console', (m) => {
  if (m.type() === 'error') consoleErrors.push(m.text());
  if (/Content Security Policy/i.test(m.text())) csp.push(m.text());
});
page.on('pageerror', (e) => consoleErrors.push('pageerror: ' + e.message));

await page.goto(BASE);
const status = () => page.locator('#status').textContent();

// Click a tool button and wait until it's enabled again; optionally save the download.
async function click(btn, { expectDownload = false } = {}) {
  const dl = expectDownload ? page.waitForEvent('download', { timeout: 60000 }) : null;
  await page.click('#' + btn);
  await page.waitForFunction((id) => !document.getElementById(id).disabled, btn, { timeout: 60000 });
  await page.waitForTimeout(50);
  if (!dl) return null;
  const d = await dl;
  const p = path.join(OUT, d.suggestedFilename());
  await d.saveAs(p);
  return p;
}

// ---------- Lite vs full build ----------
const hasOfficeCard = (await page.locator('#office-btn').count()) === 1;
const hasOfficeNote = (await page.locator('#office-note').count()) === 1;
ok(FULL ? hasOfficeCard && !hasOfficeNote : !hasOfficeCard && hasOfficeNote, `${FULL ? 'full' : 'lite'} build: Office card=${hasOfficeCard}, note=${hasOfficeNote}`);

// ---------- Merge ----------
await page.setInputFiles('#merge-file', [fx('a3.pdf'), fx('b2.pdf')]);
await page.click('#merge-list li:nth-child(2) button[title="Move up"]');
let f = await click('merge-btn', { expectDownload: true });
let t = await pageTexts(f);
ok(t.length === 5 && t[0].startsWith('B page 1') && t[2].startsWith('A page 1'), `merge reordered: ${t.length} pages, first="${t[0]}"`);

await page.setInputFiles('#merge-file', [fx('a3.pdf')]);
await click('merge-btn');
ok(/at least 2/.test(await status()), 'merge with 1 file -> ' + (await status()));

await page.setInputFiles('#merge-file', [fx('a3.pdf'), fx('locked.pdf')]);
await click('merge-btn');
ok(/password-protected/.test(await status()), 'merge encrypted -> ' + (await status()));

await page.setInputFiles('#merge-file', [fx('a3.pdf'), fx('fake.pdf')]);
await click('merge-btn');
ok(/not a valid PDF/.test(await status()), 'merge fake pdf -> ' + (await status()));

await page.setInputFiles('#merge-file', [fx('a3.pdf'), fx('empty.pdf')]);
await click('merge-btn');
ok(/empty/.test(await status()), 'merge empty file -> ' + (await status()));

// ---------- Images -> PDF ----------
await page.setInputFiles('#img-file', [fx('img.png')]);
f = await click('img-btn', { expectDownload: true });
let d = await PDFDocument.load(fs.readFileSync(f));
const sz = d.getPage(0).getSize();
ok(d.getPageCount() === 1 && sz.width === 60 && sz.height === 40, `img2pdf page size ${sz.width}x${sz.height}`);

await page.setInputFiles('#img-file', [fx('notimage.png')]);
await click('img-btn');
ok(/not a real JPG or PNG/.test(await status()), 'img2pdf fake png -> ' + (await status()));

await page.setInputFiles('#img-file', [fx('a3.pdf')]);
await click('img-btn');
ok(/only JPG and PNG/.test(await status()), 'img2pdf pdf input -> ' + (await status()));

// ---------- Any file -> PDF ----------
const file = (name, content, mimeType = '') => ({ name, mimeType, buffer: Buffer.from(content) });
const fxFile = (name, mimeType = '') => ({ name, mimeType, buffer: fs.readFileSync(fx(name)) });
const longLine = 'word '.repeat(60);
const mixed = [
  fxFile('a3.pdf', 'application/pdf'),
  fxFile('img.png', 'image/png'),
  file('notes.txt', `TXTWORD café\n${longLine}\n你好\n`, 'text/plain'),
  file('drawing.svg', '<svg xmlns="http://www.w3.org/2000/svg" width="100" height="50"><rect width="100" height="50" fill="red"/><script>alert(1)</script></svg>', 'image/svg+xml'),
  // The Office engine handles HTML in the full build (tested in office.mjs); the lite build keeps its text.
  ...(FULL ? [] : [file('page.html', '<html><body><script>document.title="pwned"</script><h1>HTMLWORD</h1><p>para</p></body></html>', 'text/html')]),
];
await page.setInputFiles('#any-file', mixed);
f = await click('any-btn', { expectDownload: true });
d = await PDFDocument.load(fs.readFileSync(f));
const anyTexts = await pageTexts(f);
ok(path.basename(f) === 'combined.pdf' && d.getPageCount() === (FULL ? 6 : 7), `any -> PDF: ${mixed.length} files in one PDF (${d.getPageCount()} pages)`);
ok(anyTexts[0].includes('A page 1') && d.getPage(3).getSize().width === 60, 'any -> PDF: PDF pages first, then the PNG, in the picked order');
ok(/TXTWORD\s+café/.test(anyTexts[4]) && /notes\.txt\s+·\s+1 \/ 1/.test(anyTexts[4]) && Math.round(d.getPage(4).getSize().width) === 595, 'any -> PDF: text file -> A4 page of real text with a page number');
ok(!anyTexts[4].includes(longLine.trim()) && (anyTexts[4].match(/word/g) || []).length === 60, 'any -> PDF: a long line wraps instead of running off the page');
ok(d.getPage(5).getSize().width === 100 && d.getPage(5).getSize().height === 50, 'any -> PDF: SVG -> page sized to the drawing');
ok(/2 character\(s\)/.test(await status()), 'any -> PDF: characters the PDF fonts lack are reported: ' + (await status()).split('\n').slice(1).join(' | '));
if (!FULL) ok(/HTMLWORD/.test(anyTexts[6]) && !/pwned/.test(anyTexts[6]) && (await page.title()) !== 'pwned', 'any -> PDF (lite): HTML keeps its text, its script never runs');

await page.setInputFiles('#any-file', [file('notes.txt', 'just one')]);
f = await click('any-btn', { expectDownload: true });
ok(path.basename(f) === 'notes.pdf', 'any -> PDF: one file keeps its name: ' + path.basename(f));

await page.setInputFiles('#any-file', [file('archive.zip', Buffer.from([0x50, 0x4b, 0x03, 0x04, 0, 0, 0, 0, 0xff, 0xfe]))]);
await click('any-btn');
ok(/can't be turned into a PDF/.test(await status()), 'any -> PDF binary file -> ' + (await status()));
// HEIC (iPhone photos) and TIFF are images Chrome can't decode: say so, don't call them "not an image".
await page.setInputFiles('#any-file', [file('IMG_0001.heic', Buffer.from([0, 0, 0, 0x18, 0x66, 0x74, 0x79, 0x70, 0x68, 0x65, 0x69, 0x63]), 'application/octet-stream')]);
await click('any-btn');
ok(/can't read this kind of image/.test(await status()), 'any -> PDF HEIC photo -> ' + (await status()));
await page.setInputFiles('#any-file', [file('fake.pdf', '%PDF-1.7 not really')]);
await click('any-btn');
ok(/not a valid PDF/.test(await status()), 'any -> PDF broken PDF -> ' + (await status()));
if (!FULL) {
  await page.setInputFiles('#any-file', [fx('hello.docx')]);
  await click('any-btn');
  ok(/need the full version/.test(await status()), 'any -> PDF (lite) Word file -> ' + (await status()));
}

// ---------- PDF -> JPG ----------
await page.setInputFiles('#pdf2img-file', fx('a3.pdf'));
f = await click('pdf2img-btn', { expectDownload: true });
ok(path.basename(f) === 'a3-pages.zip' && zipEntries(f).join() === 'page-1.jpg,page-2.jpg,page-3.jpg', 'pdf2img zip: ' + zipEntries(f));

for (const [file, re] of [['locked.pdf', /password-protected/], ['empty.pdf', /empty/], ['fake.pdf', /not a valid PDF/]]) {
  await page.setInputFiles('#pdf2img-file', fx(file));
  await click('pdf2img-btn');
  ok(re.test(await status()), `pdf2img ${file} -> ${await status()}`);
}

// ---------- Split ----------
await page.setInputFiles('#split-file', fx('a3.pdf'));
f = await click('split-btn', { expectDownload: true });
ok(zipEntries(f).length === 3, 'split zip: ' + zipEntries(f));

// ---------- Rotate ----------
await page.setInputFiles('#rotate-file', fx('a3.pdf'));
await page.selectOption('#rotate-angle', '90');
f = await click('rotate-btn', { expectDownload: true });
d = await PDFDocument.load(fs.readFileSync(f));
ok(d.getPages().every((p) => p.getRotation().angle === 90), 'rotate 90 all pages');
await page.setInputFiles('#rotate-file', fx('rot90.pdf'));
await page.selectOption('#rotate-angle', '270');
f = await click('rotate-btn', { expectDownload: true });
d = await PDFDocument.load(fs.readFileSync(f));
ok(d.getPage(0).getRotation().angle === 0, 'rotate adds to existing rotation (90+270=0)');

// ---------- Organize ----------
await page.setInputFiles('#org-file', fx('a3.pdf'));
await click('org-load');
ok((await page.locator('.thumb').count()) === 3, 'organizer shows 3 thumbnails');
await page.click('.thumb:nth-child(2) button[title="Delete"]');
await page.click('.thumb:nth-child(2) button[title="Move left"]'); // page 3 -> first
f = await click('org-save', { expectDownload: true });
t = await pageTexts(f);
ok(t.length === 2 && t[0].startsWith('A page 3') && t[1].startsWith('A page 1'), 'organize result: ' + t.join(' | '));

// ---------- Editor ----------
async function stageBox() { return page.locator('#ed-fabric').boundingBox(); }
await page.setInputFiles('#ed-file', fx('a3.pdf'));
await click('ed-load');
ok((await page.locator('#ed-page').textContent()) === 'Page 1 / 3', 'editor loaded, prev disabled=' + (await page.locator('#ed-prev').isDisabled()));
ok(await page.locator('#ed-prev').isDisabled(), 'editor: prev stays disabled on page 1 (tool() after-hook)');

// cover box: created at (40,40) size 160x32 in canvas px. Drag it over the text line (y≈ 100pt*1.5 = 150px from top).
await click('ed-cover');
let b = await stageBox();
await page.mouse.move(b.x + 120, b.y + 56);
await page.mouse.down();
await page.mouse.move(b.x + 120, b.y + 140, { steps: 8 });
await page.mouse.up();
// text
await click('ed-text');
await page.keyboard.type('Hello edit');
await page.mouse.click(b.x + 500, b.y + 400); // click empty area to finish editing
await page.locator('.stage').screenshot({ path: path.join(OUT, 'editor-p1.png') });

// page navigation keeps edits per page
await click('ed-next');
ok((await page.locator('#ed-page').textContent()) === 'Page 2 / 3', 'next -> page 2');
await page.click('#ed-prev'); await page.waitForFunction(() => document.getElementById('ed-page').textContent === 'Page 1 / 3');
await page.locator('.stage').screenshot({ path: path.join(OUT, 'editor-p1-after-nav.png') });

f = await click('ed-save', { expectDownload: true });
t = await pageTexts(f);
ok(t[0].includes('SECRETWORD') && /can still be selected/.test(await status()), 'keep-text save: text still extractable + warning shown');

f = await click('ed-flatten', { expectDownload: true });
t = await pageTexts(f);
ok(t.length === 3 && t[0] === '' && t[1].includes('A page 2 SECRETWORD'), `flatten: page1 text="${t[0]}", page2 kept="${t[1]}"`);
ok(!t[0].includes('SECRETWORD'), 'REGRESSION: covered word not in getTextContent after flatten');
d = await PDFDocument.load(fs.readFileSync(f));
ok(JSON.stringify(d.getPage(0).getSize()) === JSON.stringify({ width: 400, height: 300 }), 'flattened page keeps original size');
fs.copyFileSync(f, path.join(OUT, 'flattened-copy.pdf'));

// reopen the flattened pdf in the editor and screenshot (visual check of the bake)
await page.setInputFiles('#ed-file', path.join(OUT, 'flattened-copy.pdf'));
await click('ed-load');
await page.locator('.stage').screenshot({ path: path.join(OUT, 'flattened-reopened.png') });

// rotated page: overlay alignment check
await page.setInputFiles('#ed-file', fx('rot90.pdf'));
await click('ed-load');
await click('ed-cover');
await page.locator('.stage').screenshot({ path: path.join(OUT, 'rot-before.png') });
f = await click('ed-save', { expectDownload: true });
fs.copyFileSync(f, path.join(OUT, 'rot-edited-copy.pdf'));
await page.setInputFiles('#ed-file', path.join(OUT, 'rot-edited-copy.pdf'));
await click('ed-load');
await page.locator('.stage').screenshot({ path: path.join(OUT, 'rot-after.png') });

// editor errors
await page.setInputFiles('#ed-file', fx('locked.pdf'));
await click('ed-load');
ok(/password-protected/.test(await status()), 'editor encrypted -> ' + (await status()));

// ---------- PDF -> Word / PowerPoint / Excel (pure JS, both builds) ----------
const xmlText = (xml) => xml.replace(/<[^>]+>/g, ' ').replace(/\s+/g, ' ').trim();
await page.setInputFiles('#p2o-file', fx('special.pdf'));
await page.selectOption('#p2o-mode', 'layout');
f = await click('p2o-word', { expectDownload: true });
let xml = readZipEntry(f, 'word/document.xml');
ok(path.basename(f) === 'special.docx', 'PDF -> Word file name: ' + path.basename(f));
ok(xmlText(xml).includes('{braces} backslash café') && xmlText(xml).includes('Second page text'), 'Word (layout) keeps the text: ' + xmlText(xml).slice(0, 80));
ok(/w:ascii="Arial"/.test(xml) && /w:sz w:val="24"/.test(xml), 'Word keeps the font (Helvetica -> Arial) and size 12 pt');
ok(!/w:framePr/.test(xml), 'Word (layout) uses normal paragraphs, no text frames (no dotted edit box)');
ok(/w:pgMar[^>]*w:left="400"/.test(xml) && /w:spacing w:before="\d+"[^>]*w:lineRule="exact"/.test(xml), 'Word (layout) places text at its PDF position (left 20 pt = 400 twips, exact spacing)');
ok((xml.match(/<w:sectPr/g) || []).length === 2 && /w:w="8000" w:h="6000"/.test(xml), 'Word keeps 2 pages at 400x300 pt');

await page.selectOption('#p2o-mode', 'flow');
f = await click('p2o-word', { expectDownload: true });
xml = readZipEntry(f, 'word/document.xml');
ok(!/w:framePr/.test(xml) && xmlText(xml).includes('Line two'), 'Word (flow) uses normal paragraphs');

await page.setInputFiles('#p2o-file', fx('table.pdf'));
f = await click('p2o-word', { expectDownload: true });
xml = readZipEntry(f, 'word/document.xml');
ok(xml.includes('Apples &lt;b&gt;&amp;') && /w:ascii="Times New Roman"/.test(xml) && /<w:b\/>/.test(xml), 'Word escapes markup text, keeps bold Times');

ok(!/<w:tbl>/.test(xml), 'Word: text in columns without ruling lines is not turned into a table');

await page.setInputFiles('#p2o-file', fx('form.pdf'));
await page.selectOption('#p2o-mode', 'layout');
f = await click('p2o-word', { expectDownload: true });
xml = readZipEntry(f, 'word/document.xml');
const tbls = xml.match(/<w:tbl>[\s\S]*?<\/w:tbl>/g) || [];
ok(tbls.length === 3, 'Word (layout): ruled form tables become real Word tables: ' + tbls.length);
const fam = tbls.find((t) => /FAMILY/.test(t)) || '';
const outer = tbls.find((t) => /OFFICE USE/.test(t)) || '';
const inner = tbls.find((t) => /w:tblpX="6000"/.test(t)) || '';
ok((fam.match(/<w:tr>/g) || []).length === 6 && /<w:gridSpan w:val="4"\/>/.test(fam), 'Word table: 6 rows, the title cell spans all 4 columns');
ok(/w:tblpX="800" w:tblpY="2840"/.test(fam) && /<w:trHeight w:val="400" w:hRule="exact"\/>/.test(fam), 'Word table lies on the drawn grid (40 pt, 142 pt; rows 20 pt)');
const famCells = fam.match(/<w:tc>[\s\S]*?<\/w:tc>/g) || [];
ok(famCells.length === 21 && famCells.slice(5).every((c) => !/<w:t[ >]/.test(c)), 'Word table: header in its own cells, 16 empty cells to fill in');
ok(/Relationship/.test(famCells[2] || '') && /FAMILY PARTICULARS/.test(famCells[0] || ''), 'Word table: header text sits inside its cell');
ok(/<w:tblBorders><w:top w:val="nil"\/>/.test(fam), 'Word table has no borders of its own (the page picture draws them)');
ok(/<w:vMerge w:val="restart"\/>/.test(inner) && /Sign here/.test(inner), 'Word table: a cell spanning 2 rows is merged');
ok(outer && !/Sign here/.test(outer), 'Word table inside a table: the inner table gets its own text');
ok(/Applicant form/.test(xmlText(xml.replace(/<w:tbl>[\s\S]*?<\/w:tbl>/g, ''))) && /Notes below the table/.test(xml), 'Word: text outside tables stays page text');

await page.setInputFiles('#p2o-file', fx('table.pdf'));
f = await click('p2o-ppt', { expectDownload: true });
const slide = readZipEntry(f, 'ppt/slides/slide1.xml');
ok(xmlText(slide).includes('Price') && /typeface="Times New Roman"/.test(slide), 'PowerPoint slide keeps text and font');
ok(/<p:sldSz cx="5080000" cy="3810000"/.test(readZipEntry(f, 'ppt/presentation.xml')), 'PowerPoint slide size = page size (400x300 pt)');

f = await click('p2o-excel', { expectDownload: true });
const sheet = readZipEntry(f, 'xl/worksheets/sheet1.xml');
ok(/<c r="C2"[^>]*><v>1234.5<\/v>/.test(sheet) && /<c r="B2"[^>]*><v>12<\/v>/.test(sheet), 'Excel: numbers are real numbers in the right columns');
ok(/<c r="B3"[^>]*t="inlineStr"><is><t[^>]*>007</.test(sheet), 'Excel: leading-zero ID stays text');
ok(readZipEntry(f, 'xl/styles.xml').includes('#,##0.00'), 'Excel: number format keeps "1,234.50" look');

await page.setInputFiles('#p2o-file', fx('locked.pdf'));
await click('p2o-word');
ok(/password-protected/.test(await status()), 'PDF -> Word encrypted -> ' + (await status()));

// ---------- XSS: filename with HTML ----------
await page.setInputFiles('#pdf2img-file', { name: '<img src=x onerror=alert(1)>.pdf', mimeType: 'application/pdf', buffer: fs.readFileSync(fx('fake.pdf')) });
await click('pdf2img-btn');
ok((await page.locator('#status img').count()) === 0 && (await status()).includes('<img'), 'XSS filename shown as text, not HTML');

ok(net.foreign.length === 0, 'no requests to other origins' + (net.foreign.length ? ': ' + net.foreign.join(', ') : ''));
ok(net.biggestBody() === 0, `no request carried a body (largest: ${net.biggestBody()} bytes)`);
ok(csp.length === 0, 'no CSP violations' + (csp.length ? ': ' + csp.join(' | ') : ''));
console.log(`(${consoleErrors.length} console errors, expected: they come from the deliberately broken test files)`);
await browser.close();
done('e2e');
