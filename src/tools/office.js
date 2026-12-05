// Office <-> PDF using LibreOffice compiled to WebAssembly. Runs fully in a Web Worker in this tab.
import { setStatus, download, getFiles, checkSize, baseName } from '../lib/ui.js';
import { openPdf, closePdf } from '../lib/pdfjs.js';

const BASE = import.meta.env.BASE_URL; // "/" unless the app is hosted in a subfolder
const OFFICE_EXT = ['docx', 'xlsx', 'pptx', 'doc', 'xls', 'ppt', 'odt', 'ods', 'odp'];

let converterPromise = null;
let userAgreed = false;

// Real file signatures: OOXML/ODF files are ZIPs, old .doc/.xls/.ppt are OLE containers.
const ZIP = [0x50, 0x4b, 0x03, 0x04];
const OLE = [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1];
const starts = (bytes, sig) => sig.every((b, i) => bytes[i] === b);

function ext(name) {
  return (name.match(/\.([a-z0-9]+)$/i)?.[1] || '').toLowerCase();
}

async function getConverter() {
  if (converterPromise) return converterPromise;

  if (!window.crossOriginIsolated) {
    throw new Error('Office conversion needs the COOP/COEP headers (cross-origin isolation). Use npm run dev / preview, or the deployed site.');
  }
  if (!userAgreed && !window.confirm('This downloads ~240 MB once (then it is cached). Continue?')) {
    throw new Error('Cancelled: the Office engine was not downloaded.');
  }
  userAgreed = true;

  converterPromise = (async () => {
    // Loaded on demand so the rest of the app doesn't pay for it.
    const { WorkerBrowserConverter, createWasmPaths } = await import('@matbee/libreoffice-converter/browser');
    const c = new WorkerBrowserConverter({
      ...createWasmPaths(`${BASE}wasm/`),
      browserWorkerJs: `${BASE}dist/browser.worker.global.js`,
      onProgress: (i) => setStatus(`Loading Office engine… ${Math.round(i.percent ?? 0)}%${i.message ? ` (${i.message})` : ''}`),
    });
    await c.initialize();
    return c;
  })();

  try {
    return await converterPromise;
  } catch (e) {
    converterPromise = null; // let the user retry
    throw new Error(`Could not start the Office engine: ${e?.message || e}`);
  }
}

async function convert(data, name, outputFormat, inputFormat) {
  const c = await getConverter();
  setStatus(`Converting ${name}…`);
  let result;
  try {
    result = await c.convert(data, { outputFormat, inputFormat }, name);
  } catch (e) {
    if (e?.code === 'PASSWORD_REQUIRED') throw new Error(`${name} is password-protected`);
    if (e?.code === 'CORRUPTED_DOCUMENT' || e?.code === 'LOAD_FAILED') throw new Error(`${name} could not be opened (damaged or unsupported)`);
    throw new Error(`Conversion failed: ${e?.message || e}`);
  }
  if (!result?.data?.length) throw new Error('Conversion produced an empty file');
  download(new Blob([result.data], { type: result.mimeType }), result.filename);
  setStatus(`Done: ${result.filename}`);
}

export async function officeToPdf(inputId) {
  const [file] = getFiles(inputId);
  checkSize(file);
  const e = ext(file.name);
  if (!OFFICE_EXT.includes(e)) throw new Error(`${file.name}: choose a ${OFFICE_EXT.join(', ')} file`);
  const data = new Uint8Array(await file.arrayBuffer());
  const isOld = ['doc', 'xls', 'ppt'].includes(e);
  if (!starts(data, isOld ? OLE : ZIP)) throw new Error(`${file.name} is not a real .${e} file (contents don't match)`);
  await convert(data, file.name, 'pdf', e);
}

// ---------- PDF -> DOCX (experimental, text only) ----------
// LibreOffice opens PDFs in Draw, which can't save Word files. So we pull the text out with pdf.js,
// write it as RTF (one paragraph per line, a page break per page) and let LibreOffice turn that into DOCX.

// Escape text for RTF: backslash/braces, and every non-ASCII UTF-16 unit as \uN? (signed 16-bit).
function rtfEscape(str) {
  let out = '';
  for (let i = 0; i < str.length; i++) {
    const code = str.charCodeAt(i);
    const ch = str[i];
    if (ch === '\\' || ch === '{' || ch === '}') out += '\\' + ch;
    else if (code < 0x20) out += ' '; // control chars from a hostile PDF: drop them
    else if (code < 0x80) out += ch;
    else out += `\\u${code > 0x7fff ? code - 0x10000 : code}?`;
  }
  return out;
}

// Group pdf.js text items into lines (same baseline), top to bottom, left to right.
function pageLines(items) {
  const rows = [];
  for (const it of items) {
    if (!it.str) continue;
    const [, , , , x, y] = it.transform;
    const tol = Math.max(2, (it.height || 10) * 0.5);
    let row = rows.find((r) => Math.abs(r.y - y) <= tol);
    if (!row) rows.push((row = { y, parts: [] }));
    row.parts.push({ x, str: it.str });
  }
  return rows
    .sort((a, b) => b.y - a.y)
    .map((r) => r.parts.sort((a, b) => a.x - b.x).map((p) => p.str).join(' ').replace(/\s+/g, ' ').trim())
    .filter(Boolean);
}

async function pdfToRtf(bytes, name) {
  const pdf = await openPdf(bytes, name);
  const pages = [];
  try {
    for (let n = 1; n <= pdf.numPages; n++) {
      setStatus(`Reading text from page ${n}/${pdf.numPages}…`);
      const page = await pdf.getPage(n);
      pages.push(pageLines((await page.getTextContent()).items));
      page.cleanup();
    }
  } finally {
    await closePdf(pdf);
  }
  if (pages.every((p) => p.length === 0)) {
    throw new Error(`${name} has no selectable text (probably a scanned PDF), so there is nothing to put in a DOCX`);
  }
  const body = pages.map((lines) => lines.map((l) => `${rtfEscape(l)}\\par`).join('\n')).join('\n\\page\n');
  return new TextEncoder().encode(`{\\rtf1\\ansi\\deff0{\\fonttbl{\\f0 Liberation Serif;}}\\f0\\fs22\n${body}\n}`);
}

export async function pdfToDocx(inputId) {
  const [file] = getFiles(inputId);
  checkSize(file);
  if (ext(file.name) !== 'pdf') throw new Error(`${file.name}: choose a .pdf file`);
  const rtf = await pdfToRtf(new Uint8Array(await file.arrayBuffer()), file.name);
  await convert(rtf, `${baseName(file.name)}.rtf`, 'docx', 'rtf');
}
