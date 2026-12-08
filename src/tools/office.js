// Office documents -> PDF or another Office format, using LibreOffice compiled to WebAssembly.
// Runs fully in a Web Worker in this tab. Only included in the full build (VITE_ENABLE_OFFICE=true).
import { setStatus, download, getFiles, checkSize, MAX_MB } from '../lib/ui.js';

const BASE = import.meta.env.BASE_URL; // "/" unless the app is hosted in a subfolder

// What each kind of document can be converted to (matches the engine's own table).
const KIND = {
  docx: 'text', doc: 'text', odt: 'text', rtf: 'text', txt: 'text',
  xlsx: 'sheet', xls: 'sheet', ods: 'sheet', csv: 'sheet',
  pptx: 'slides', ppt: 'slides', odp: 'slides',
};
const OUTPUTS = {
  text: ['pdf', 'docx', 'odt', 'rtf', 'txt', 'png'],
  sheet: ['pdf', 'xlsx', 'ods', 'csv', 'png'],
  slides: ['pdf', 'pptx', 'odp', 'png'],
};
const LABEL = { text: 'a text document', sheet: 'a spreadsheet', slides: 'a presentation' };

// Real file signatures: OOXML/ODF files are ZIPs, old .doc/.xls/.ppt are OLE containers.
const ZIP = [0x50, 0x4b, 0x03, 0x04];
const OLE = [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1];
const RTF = [0x7b, 0x5c, 0x72, 0x74, 0x66]; // {\rtf
const starts = (bytes, sig) => sig.every((b, i) => bytes[i] === b);
const FONT_SIGS = [[0x00, 0x01, 0x00, 0x00], [0x4f, 0x54, 0x54, 0x4f], [0x74, 0x72, 0x75, 0x65], [0x74, 0x74, 0x63, 0x66]]; // TTF, OTF, 'true', TTC

function ext(name) {
  return (name.match(/\.([a-z0-9]+)$/i)?.[1] || '').toLowerCase();
}

function checkSignature(data, e, name) {
  const ok = ['doc', 'xls', 'ppt'].includes(e) ? starts(data, OLE)
    : e === 'rtf' ? starts(data, RTF)
    : ['txt', 'csv'].includes(e) ? true
    : starts(data, ZIP);
  if (!ok) throw new Error(`${name} is not a real .${e} file (contents don't match)`);
}

// ---------- engine ----------

let converter = null; // { promise, fontKey }
let job = null; // the conversion in progress: { name, t0, step }, for the status line
let queue = Promise.resolve(); // conversions run one at a time: one engine, one status line
let lastQueued = null; // { name } of the newest conversion still running or waiting

// Converts with the engine and returns its result. Shared by both Office tools, so they show the same
// progress and the same errors. LibreOffice's save step (writing the PDF) sends no progress while it runs,
// so a timer keeps the elapsed seconds moving: the user can see it's working, not stuck.
function convert(c, file, data, options) {
  const name = options.outputFormat === 'pdf' ? file.name : `${file.name} to ${options.outputFormat.toUpperCase()}`;
  const mine = { name };
  if (lastQueued) setStatus(`Waiting for ${lastQueued.name} to finish, then converting ${name}…`);
  lastQueued = mine;
  const run = async () => {
    job = { name, t0: Date.now(), step: '' };
    const show = () => job && setStatus(`Converting ${job.name}… ${job.step}${Math.round((Date.now() - job.t0) / 1000)} s`);
    show();
    const timer = setInterval(show, 1000);
    let result;
    try {
      result = await c.convert(data, options, file.name);
    } catch (err) {
      if (err?.code === 'PASSWORD_REQUIRED') throw new Error(`${file.name} is password-protected`);
      if (err?.code === 'CORRUPTED_DOCUMENT' || err?.code === 'LOAD_FAILED') throw new Error(`${file.name} could not be opened (damaged or unsupported)`);
      throw new Error(`${file.name}: conversion failed (${err?.message || err})`);
    } finally {
      clearInterval(timer);
      job = null;
    }
    if (!result?.data?.length) throw new Error(`${file.name}: conversion produced an empty file`);
    return result;
  };
  const turn = queue.then(run).finally(() => { if (lastQueued === mine) lastQueued = null; });
  queue = turn.catch(() => {}); // a failed conversion doesn't block the next one
  return turn;
}

let userAgreed = false;

async function readFonts(inputId) {
  const files = [...(document.getElementById(inputId)?.files || [])];
  const fonts = [];
  for (const f of files) {
    checkSize(f);
    const data = new Uint8Array(await f.arrayBuffer());
    if (!['ttf', 'otf', 'ttc'].includes(ext(f.name)) || !FONT_SIGS.some((s) => starts(data, s))) {
      throw new Error(`${f.name} is not a TrueType/OpenType font file`);
    }
    fonts.push({ filename: f.name.replace(/[^\w.-]/g, '_'), data });
  }
  const total = fonts.reduce((s, f) => s + f.data.length, 0);
  if (total > MAX_MB * 1024 * 1024) throw new Error(`The font files add up to more than ${MAX_MB} MB`);
  return fonts;
}

// Fonts are loaded when the engine starts, so a different set of fonts means restarting it
// (fast after the first time: the engine files are cached).
async function getConverter(fonts) {
  const fontKey = fonts.map((f) => `${f.filename}:${f.data.length}`).join('|');
  if (converter && converter.fontKey === fontKey) return converter.promise;

  if (!window.crossOriginIsolated) {
    throw new Error('Office conversion needs the COOP/COEP headers (cross-origin isolation). Use npm run dev:full / preview:full.');
  }
  if (!userAgreed && !window.confirm('This downloads ~240 MB once (then it is cached). Continue?')) {
    throw new Error('Cancelled: the Office engine was not downloaded.');
  }
  userAgreed = true;

  if (converter) {
    setStatus('Restarting the Office engine with the new fonts…');
    const old = await converter.promise.catch(() => null);
    converter = null;
    // destroy() waits for the worker to answer, which a busy/stuck engine may never do: give it 3 s,
    // then terminate the worker outright so it can't keep hundreds of MB alive.
    await Promise.race([old?.destroy?.().catch(() => {}), new Promise((r) => setTimeout(r, 3000))]);
    try { old?.worker?.terminate(); } catch { /* already gone */ }
  }

  const promise = (async () => {
    // Loaded on demand so the rest of the app doesn't pay for it.
    const { WorkerBrowserConverter, createWasmPaths } = await import('@matbee/libreoffice-converter/browser');
    const c = new WorkerBrowserConverter({
      ...createWasmPaths(`${BASE}wasm/`),
      browserWorkerJs: `${BASE}dist/browser.worker.global.js`,
      fonts: fonts.map((f) => ({ filename: f.filename, data: f.data.slice() })), // copies: the worker takes ownership
      // The same callback reports engine start-up and, later, each conversion's steps.
      onProgress: (i) => {
        if (i.phase === 'converting' || i.phase === 'complete') {
          if (job) job.step = `${Math.round(i.percent ?? 0)}%${i.message ? ` (${i.message.replace(/\.+$/, '')})` : ''} · `;
          return;
        }
        setStatus(`Loading Office engine… ${Math.round(i.percent ?? 0)}%${i.message ? ` (${i.message})` : ''}`);
      },
    });
    await c.initialize();
    // Engine bug: when its very first PDF has a picture in it, it can hang forever at "70% (Saving)"
    // (7 of 9 fresh starts in testing). Converting a one-character text file first avoids it.
    setStatus('Starting the Office engine…');
    await c.convert(new TextEncoder().encode(' '), { outputFormat: 'pdf', inputFormat: 'txt' }, 'warm-up.txt').catch(() => {});
    return c;
  })();
  converter = { promise, fontKey };

  try {
    return await promise;
  } catch (e) {
    converter = null; // let the user retry
    throw new Error(`Could not start the Office engine: ${e?.message || e}`);
  }
}

// ---------- convert ----------

// Any Office/OpenDocument/RTF/EPUB/HTML file -> PDF bytes, for "Any file to PDF".
// Uses the same engine (and the same extra fonts, if any were picked in the Office tool).
export async function officePdfBytes(file, data) {
  const e = ext(file.name);
  if (KIND[e]) checkSignature(data, e, file.name);
  else if (['epub', 'odg', 'odf'].includes(e) && !starts(data, ZIP)) throw new Error(`${file.name} is not a real .${e} file (contents don't match)`);
  const c = await getConverter(await readFonts('office-fonts'));
  return (await convert(c, file, data, { outputFormat: 'pdf', inputFormat: e === 'xhtml' ? 'html' : e })).data;
}

export async function convertOffice(inputId, formatId, fontsId) {
  const [file] = getFiles(inputId);
  checkSize(file);
  const e = ext(file.name);
  const kind = KIND[e];
  if (!kind) throw new Error(`${file.name}: choose a ${Object.keys(KIND).join(', ')} file`);
  const outputFormat = document.getElementById(formatId)?.value || 'pdf';
  if (!OUTPUTS[kind].includes(outputFormat)) {
    throw new Error(`${file.name} is ${LABEL[kind]}: it can be converted to ${OUTPUTS[kind].join(', ').toUpperCase()}, not ${outputFormat.toUpperCase()}`);
  }

  const data = new Uint8Array(await file.arrayBuffer());
  checkSignature(data, e, file.name);
  const fonts = await readFonts(fontsId);
  const c = await getConverter(fonts);

  const result = await convert(c, file, data, { outputFormat, inputFormat: e });
  download(new Blob([result.data], { type: result.mimeType }), result.filename);
  setStatus(`Done: ${result.filename}${fonts.length ? ` (with ${fonts.length} extra font file(s))` : ''}`);
}
