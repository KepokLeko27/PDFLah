// Shared helpers for the browser tests (run by tests/run.mjs, or directly: node tests/e2e.mjs <url>).
import fs from 'node:fs';
import zlib from 'node:zlib';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { chromium } from 'playwright-core';
import * as pdfjs from 'pdfjs-dist/legacy/build/pdf.mjs';

const here = path.dirname(fileURLToPath(import.meta.url));
export const ROOT = path.resolve(here, '..');
export const fx = (name) => path.join(here, 'fixtures', name);
export const OUT = path.join(here, 'output');
fs.mkdirSync(OUT, { recursive: true });

// Use an installed Chrome/Edge (CHROME_PATH overrides). playwright-core doesn't download browsers.
const CANDIDATES = [
  process.env.CHROME_PATH,
  'C:/Program Files/Google/Chrome/Application/chrome.exe',
  'C:/Program Files (x86)/Google/Chrome/Application/chrome.exe',
  'C:/Program Files (x86)/Microsoft/Edge/Application/msedge.exe',
  '/Applications/Google Chrome.app/Contents/MacOS/Google Chrome',
  '/usr/bin/google-chrome',
  '/usr/bin/chromium',
  '/usr/bin/chromium-browser',
].filter(Boolean);

export async function launch() {
  const executablePath = CANDIDATES.find((p) => fs.existsSync(p));
  if (!executablePath) throw new Error('No Chrome/Edge found. Set CHROME_PATH to your browser executable.');
  return chromium.launch({ executablePath, headless: true });
}

// Tiny pass/fail counter.
export function checker() {
  const c = { pass: 0, fail: 0 };
  c.ok = (cond, msg) => {
    cond ? c.pass++ : c.fail++;
    console.log(`${cond ? 'PASS' : 'FAIL'}  ${msg}`);
  };
  c.done = (name) => {
    console.log(`\n${name}: ${c.pass} passed, ${c.fail} failed`);
    process.exitCode = c.fail ? 1 : 0;
  };
  return c;
}

// Fail the test if the page talks to anything except its own origin.
export function watchNetwork(ctx, origin) {
  const foreign = [];
  let biggestBody = 0;
  ctx.on('request', (r) => {
    const u = r.url();
    if (!u.startsWith(origin) && !/^(blob|data):/.test(u)) foreign.push(`${r.method()} ${u}`);
    biggestBody = Math.max(biggestBody, r.postDataBuffer()?.length || 0);
  });
  return { foreign, biggestBody: () => biggestBody };
}

// Text of every page of a PDF file (pdf.js in Node).
export async function pageTexts(file) {
  const task = pdfjs.getDocument({
    data: new Uint8Array(fs.readFileSync(file)),
    // pdf.js insists on a trailing "/" (path.join would drop it and use "\" on Windows)
    standardFontDataUrl: path.join(ROOT, 'node_modules', 'pdfjs-dist', 'standard_fonts').split(path.sep).join('/') + '/',
    verbosity: 0,
  });
  const doc = await task.promise;
  const out = [];
  for (let i = 1; i <= doc.numPages; i++) {
    out.push((await (await doc.getPage(i)).getTextContent()).items.map((x) => x.str).join(' ').trim());
  }
  await task.destroy();
  return out;
}

// File names inside a ZIP (from its central directory), good enough for our outputs.
export const zipEntries = (file) =>
  [...fs.readFileSync(file).toString('latin1').matchAll(/PK\x01\x02[\s\S]{42}([\x20-\x7e]+?\.(?:jpg|pdf))/g)].map((m) => m[1]);

// Wait until the status line shows "Done" (returns the download) or "Error" (returns null).
export async function runTool(page, btn, timeout = 60000) {
  // Clear the previous message, so an old "Error: …" isn't mistaken for this run's result.
  await page.evaluate(() => { document.getElementById('status').textContent = ''; });
  const dl = page.waitForEvent('download', { timeout }).catch(() => null);
  await page.click('#' + btn);
  const d = await Promise.race([
    dl,
    page.waitForFunction(() => /Error/.test(document.getElementById('status').textContent), null, { timeout }).then(() => null),
  ]);
  if (!d) return null;
  const p = path.join(OUT, d.suggestedFilename());
  await d.saveAs(p);
  return p;
}

// Read one file out of a ZIP (e.g. word/document.xml from a .docx) using the central directory.
export function readZipEntry(file, name) {
  const buf = fs.readFileSync(file);
  for (let i = buf.lastIndexOf('PK\x05\x06') - 1; i >= 0; i--) {
    if (buf.readUInt32LE(i) !== 0x02014b50) continue;
    const nameLen = buf.readUInt16LE(i + 28);
    if (buf.toString('utf8', i + 46, i + 46 + nameLen) !== name) continue;
    const method = buf.readUInt16LE(i + 10);
    const size = buf.readUInt32LE(i + 20);
    const local = buf.readUInt32LE(i + 42);
    const start = local + 30 + buf.readUInt16LE(local + 26) + buf.readUInt16LE(local + 28);
    const data = buf.subarray(start, start + size);
    return (method === 8 ? zlib.inflateRawSync(data) : data).toString('utf8');
  }
  throw new Error(`${name} not found in ${file}`);
}
