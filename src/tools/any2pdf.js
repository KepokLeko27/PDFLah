// Any file(s) -> one PDF, in the order they were picked.
//   PDF                         pages copied as they are
//   JPG / PNG                   embedded as they are (one page per image, page size = image size)
//   WebP, GIF, BMP, AVIF, ICO, SVG   decoded by the browser, embedded as PNG
//   text and code files         A4 pages of real (selectable) text, with page numbers
//   Office, OpenDocument, RTF, EPUB, HTML   LibreOffice engine (full build only); in the lite build HTML
//                               becomes its visible text and the others explain that they need the full version
import { PDFDocument, StandardFonts, rgb } from 'pdf-lib';
import { setStatus, download, getFiles, baseName } from '../lib/ui.js';
import { readBytes, loadPdfBytes, pdfBlob } from '../lib/pdflib.js';

const OFFICE = import.meta.env.VITE_ENABLE_OFFICE === 'true';

const ext = (name) => (name.match(/\.([a-z0-9]+)$/i)?.[1] || '').toLowerCase();
const starts = (bytes, sig) => sig.every((b, i) => bytes[i] === b);

// Office-engine formats (see @matbee/libreoffice-converter's InputFormat), minus the ones handled here.
const OFFICE_EXT = new Set(['doc', 'docx', 'xls', 'xlsx', 'ppt', 'pptx', 'odt', 'ods', 'odp', 'odg', 'odf', 'rtf', 'epub']);
const HTML_EXT = new Set(['html', 'htm', 'xhtml']);
// heic/heif/tif/tiff: Chrome can't decode them, but they are images, and the error should say so.
const IMAGE_EXT = new Set(['webp', 'gif', 'bmp', 'avif', 'ico', 'svg', 'jpg', 'jpeg', 'png', 'jfif', 'heic', 'heif', 'tif', 'tiff']);

// What a file really is, from its contents first (extensions and MIME types are easy to fake).
// Returns { kind } ('pdf', 'jpg', 'png', 'image', 'office', 'html', 'text' or null); text and HTML files also
// carry their decoded text, so it's decoded only once.
function kindOf(file, bytes) {
  const e = ext(file.name);
  if (starts(bytes, [0x25, 0x50, 0x44, 0x46])) return { kind: 'pdf' }; // %PDF
  if (starts(bytes, [0xff, 0xd8, 0xff])) return { kind: 'jpg' };
  if (starts(bytes, [0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a])) return { kind: 'png' };
  if (OFFICE_EXT.has(e)) return { kind: 'office' };
  if (HTML_EXT.has(e)) return { kind: 'html', text: decodeText(bytes) };
  if (IMAGE_EXT.has(e) || /^image\//.test(file.type)) return { kind: 'image' };
  const text = decodeText(bytes);
  return { kind: text === null ? null : 'text', text };
}

// UTF-8 (or UTF-16 with a BOM) text, or null for binary data.
function decodeText(bytes) {
  const head = bytes.subarray(0, 8192);
  if (starts(bytes, [0xff, 0xfe])) return new TextDecoder('utf-16le').decode(bytes);
  if (starts(bytes, [0xfe, 0xff])) return new TextDecoder('utf-16be').decode(bytes);
  if (head.includes(0)) return null;
  try {
    return new TextDecoder('utf-8', { fatal: true }).decode(bytes);
  } catch {
    return null; // not UTF-8: probably binary (or a legacy code page, which we don't guess)
  }
}

// ---------- images ----------

// Draws any image the browser can decode onto a canvas and returns PNG bytes (keeps transparency).
async function imageToPng(file, bytes) {
  const blob = new Blob([bytes], { type: file.type || (ext(file.name) === 'svg' ? 'image/svg+xml' : '') });
  let src, w, h, close = () => {};
  try {
    if (blob.type === 'image/svg+xml') throw new Error('svg'); // createImageBitmap can't size SVGs: use an <img>
    src = await createImageBitmap(blob);
    [w, h] = [src.width, src.height];
    close = () => src.close();
  } catch {
    const url = URL.createObjectURL(blob); // an <img> never runs an SVG's scripts
    try {
      src = new Image();
      src.src = url;
      await src.decode();
    } catch {
      throw new Error(`${file.name}: this browser can't read this kind of image`);
    } finally {
      URL.revokeObjectURL(url);
    }
    [w, h] = [src.naturalWidth || 800, src.naturalHeight || 600];
  }
  const scale = Math.min(1, 6000 / Math.max(w, h)); // keep giant images (and huge SVG sizes) manageable
  const canvas = document.createElement('canvas');
  canvas.width = Math.max(1, Math.round(w * scale));
  canvas.height = Math.max(1, Math.round(h * scale));
  canvas.getContext('2d').drawImage(src, 0, 0, canvas.width, canvas.height);
  close();
  const png = await new Promise((res, rej) => canvas.toBlob((b) => (b ? res(b) : rej(new Error(`${file.name}: could not convert the image`))), 'image/png'));
  canvas.width = canvas.height = 0;
  return { bytes: new Uint8Array(await png.arrayBuffer()), width: w, height: h };
}

async function addImage(doc, file, bytes, kind) {
  let img, w, h;
  try {
    if (kind === 'jpg') img = await doc.embedJpg(bytes);
    else if (kind === 'png') img = await doc.embedPng(bytes);
  } catch {
    img = null; // damaged or unusual JPG/PNG: let the browser try
  }
  if (img) [w, h] = [img.width, img.height];
  else {
    const png = await imageToPng(file, bytes);
    img = await doc.embedPng(png.bytes);
    [w, h] = [png.width, png.height];
  }
  doc.addPage([w, h]).drawImage(img, { x: 0, y: 0, width: w, height: h });
}

// ---------- text ----------

const A4 = [595.28, 841.89];
const MARGIN = 50;
const SIZE = 9.5;
const LEADING = 12;

// Visible text of an HTML page. DOMParser builds an inert document: no scripts run, nothing loads.
function htmlText(source) {
  const d = new DOMParser().parseFromString(source, 'text/html');
  d.querySelectorAll('script, style, noscript, template').forEach((n) => n.remove());
  d.querySelectorAll('br').forEach((n) => n.replaceWith('\n'));
  d.querySelectorAll('p, div, li, tr, h1, h2, h3, h4, h5, h6, section, article, header, footer, pre, blockquote, table')
    .forEach((n) => n.append('\n'));
  d.querySelectorAll('td, th').forEach((n) => n.append('\t'));
  return (d.body?.textContent || '').replace(/[  ]+\n/g, '\n').replace(/\n{3,}/g, '\n\n').trim();
}

// Text on A4 pages in Courier. Characters the built-in PDF fonts don't have (they cover Western European
// languages) become "?"; the count is reported so it's never silent.
async function addText(doc, file, text, fonts) {
  const { body, label } = fonts;
  const supported = fonts.charset;
  let replaced = 0;
  const clean = text.replace(/\r\n?/g, '\n').replace(/\t/g, '    ').replace(/[^\n]/gu, (ch) => {
    if (supported.has(ch.codePointAt(0))) return ch;
    if (/\s/.test(ch)) return ' ';
    replaced++;
    return '?';
  });

  const charW = body.widthOfTextAtSize('M', SIZE);
  const perLine = Math.max(10, Math.floor((A4[0] - 2 * MARGIN) / charW));
  const perPage = Math.floor((A4[1] - 2 * MARGIN - 20) / LEADING);
  const lines = [];
  for (const raw of clean.split('\n')) {
    if (!raw.length) { lines.push(''); continue; }
    // Wrap at a space when there is one near the end, else hard-break (long URLs, minified code).
    let rest = raw;
    while (rest.length > perLine) {
      let cut = rest.lastIndexOf(' ', perLine);
      if (cut < perLine * 0.6) cut = perLine;
      lines.push(rest.slice(0, cut).trimEnd());
      rest = rest.slice(cut).replace(/^ /, '');
    }
    lines.push(rest);
  }
  while (lines.length > 1 && lines.at(-1) === '') lines.pop();

  const pages = Math.max(1, Math.ceil(lines.length / perPage));
  for (let p = 0; p < pages; p++) {
    const page = doc.addPage(A4);
    lines.slice(p * perPage, (p + 1) * perPage).forEach((line, i) => {
      if (line) page.drawText(line, { x: MARGIN, y: A4[1] - MARGIN - SIZE - i * LEADING, size: SIZE, font: body });
    });
    const footer = `${file.name.replace(/[^\n]/gu, (ch) => (supported.has(ch.codePointAt(0)) ? ch : '?'))}  ·  ${p + 1} / ${pages}`;
    page.drawText(footer, { x: MARGIN, y: MARGIN / 2, size: 7.5, font: label, color: rgb(0.45, 0.45, 0.45) });
  }
  return replaced;
}

// ---------- office ----------

async function officeToPdf(file, bytes) {
  if (!OFFICE) {
    throw new Error(`${file.name}: Word, Excel, PowerPoint and OpenDocument files need the full version (npm run dev:full), which has the Office engine`);
  }
  const { officePdfBytes } = await import('./office.js');
  return officePdfBytes(file, bytes);
}

// ---------- main ----------

// Copies every page of a PDF. pdf-lib accepts some broken files (a header and nothing else) and only fails
// when asked for the pages, so that failure gets the same message as any other broken PDF.
async function addPdf(doc, bytes, name) {
  const src = await loadPdfBytes(bytes, name);
  let pages;
  try {
    pages = await doc.copyPages(src, src.getPageIndices());
  } catch {
    throw new Error(`${name} is not a valid PDF (it may be damaged or not a PDF at all)`);
  }
  if (!pages.length) throw new Error(`${name} has no pages`);
  for (const p of pages) doc.addPage(p);
}


export async function anyToPdf(inputId) {
  const files = getFiles(inputId);
  const doc = await PDFDocument.create();
  const notes = [];
  let fonts = null;
  const textFonts = async () => {
    if (!fonts) {
      const body = await doc.embedFont(StandardFonts.Courier);
      fonts = { body, label: await doc.embedFont(StandardFonts.Helvetica), charset: new Set(body.getCharacterSet()) };
    }
    return fonts;
  };

  for (const [i, file] of files.entries()) {
    setStatus(`Adding ${i + 1}/${files.length}: ${file.name}`);
    const bytes = await readBytes(file);
    const { kind, text } = kindOf(file, bytes);
    if (kind === 'pdf') {
      await addPdf(doc, bytes, file.name);
    } else if (kind === 'jpg' || kind === 'png' || kind === 'image') {
      await addImage(doc, file, bytes, kind);
    } else if (kind === 'office' || (kind === 'html' && OFFICE)) {
      await addPdf(doc, await officeToPdf(file, bytes), file.name);
    } else if (kind === 'html' || kind === 'text') {
      if (text === null) throw new Error(`${file.name} is not a text file (it isn't UTF-8 text)`);
      const replaced = await addText(doc, file, kind === 'html' ? htmlText(text) : text, await textFonts());
      if (kind === 'html') notes.push(`${file.name}: only its text was kept (the full version keeps the page's look)`);
      if (replaced) notes.push(`${file.name}: ${replaced} character(s) the built-in PDF fonts don't have became "?"`);
    } else {
      throw new Error(`${file.name} can't be turned into a PDF: it isn't a document, image or text file`);
    }
  }

  setStatus('Saving…');
  const name = files.length === 1 ? `${baseName(files[0].name)}.pdf` : 'combined.pdf';
  download(await pdfBlob(doc), name);
  setStatus(`Done: ${files.length} file(s) → ${name} (${doc.getPageCount()} pages)${notes.length ? `\nNote: ${notes.join('\n')}` : ''}`);
}
