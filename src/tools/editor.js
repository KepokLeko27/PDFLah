// Visual editor: pdf.js renders the page, a transparent Fabric.js canvas sits on top for edits.
import { Canvas, StaticCanvas, IText, Rect, PencilBrush } from 'fabric';
import { PDFDocument, degrees } from 'pdf-lib';
import { setStatus, download, getFiles, baseName } from '../lib/ui.js';
import { readBytes, loadPdfBytes, pdfBlob } from '../lib/pdflib.js';
import { openPdf, renderPage, canvasToBlob, MAX_CANVAS_PIXELS, closePdf } from '../lib/pdfjs.js';

const EDITOR_SCALE = 1.5; // on-screen scale (may be lowered for huge pages)
const FLATTEN_SCALE = 3; // resolution of rasterized pages in the secure save
const OVERLAY_SCALE = 3; // resolution of the overlay PNG in the "keep text" save

let fabricCanvas = null;
let els = null;
let doc = null; // { file, bytes, pdf, pageIndex, pages: Map<index, {json, width, height, scale}> }
let busy = false;

// ---------- setup ----------

export function initEditor(ids) {
  els = Object.fromEntries(Object.entries(ids).map(([k, id]) => [k, document.getElementById(id)]));
  fabricCanvas = new Canvas(els.fabric, { width: 10, height: 10, enableRetinaScaling: false, preserveObjectStacking: true });
  fabricCanvas.freeDrawingBrush = new PencilBrush(fabricCanvas);
  fabricCanvas.freeDrawingBrush.width = 2;
  fabricCanvas.freeDrawingBrush.color = '#111111';

  // Delete key removes the selection (but not while typing inside a text box or an input).
  document.addEventListener('keydown', (e) => {
    if (e.key !== 'Delete' && e.key !== 'Backspace') return;
    if (!doc || e.target.closest?.('input, textarea, select, [contenteditable]')) return;
    const active = fabricCanvas.getActiveObject();
    if (!active || active.isEditing) return;
    e.preventDefault();
    deleteSelected();
  });
  updateNav();
}

export const refreshButtons = () => updateNav();

function updateNav() {
  const loaded = !!doc;
  for (const k of ['text', 'draw', 'cover', 'del', 'save', 'flatten']) els[k].disabled = !loaded;
  els.prev.disabled = !loaded || doc.pageIndex === 0;
  els.next.disabled = !loaded || doc.pageIndex >= doc.pdf.numPages - 1;
  els.pageLabel.textContent = loaded ? `Page ${doc.pageIndex + 1} / ${doc.pdf.numPages}` : 'No PDF loaded';
}

// ---------- loading & page navigation ----------

export async function loadEditor(inputId) {
  const [file] = getFiles(inputId);
  const bytes = await readBytes(file);
  await loadPdfBytes(bytes.slice(0), file.name); // fail now (e.g. encrypted) rather than at save time
  const pdf = await openPdf(bytes.slice(0), file.name);

  if (doc) await closePdf(doc.pdf);
  doc = { file, bytes, pdf, pageIndex: 0, pages: new Map() };
  setDrawing(false);
  await showPage(0, { saveFirst: false });
  setStatus(`${file.name} loaded in the editor.`);
}

// Store the current page's objects as JSON so each page keeps its own edits.
function saveCurrentPage() {
  const active = fabricCanvas.getActiveObject();
  if (active?.isEditing) active.exitEditing();
  fabricCanvas.discardActiveObject();
  if (fabricCanvas.getObjects().length === 0) {
    doc.pages.delete(doc.pageIndex);
    return;
  }
  doc.pages.set(doc.pageIndex, {
    json: fabricCanvas.toJSON(),
    width: fabricCanvas.getWidth(),
    height: fabricCanvas.getHeight(),
    scale: doc.scale,
  });
}

async function showPage(index, { saveFirst = true } = {}) {
  if (busy) return;
  busy = true;
  try {
    if (saveFirst) saveCurrentPage();
    doc.pageIndex = index;
    const page = await doc.pdf.getPage(index + 1);
    const { canvas, viewport } = await renderPage(page, EDITOR_SCALE, els.bg);
    doc.scale = viewport.scale;

    fabricCanvas.clear();
    fabricCanvas.setDimensions({ width: canvas.width, height: canvas.height });
    const saved = doc.pages.get(index);
    if (saved) await fabricCanvas.loadFromJSON(saved.json);
    fabricCanvas.requestRenderAll();
  } finally {
    busy = false;
    updateNav();
  }
}

export const nextPage = () => doc && doc.pageIndex < doc.pdf.numPages - 1 && showPage(doc.pageIndex + 1);
export const prevPage = () => doc && doc.pageIndex > 0 && showPage(doc.pageIndex - 1);

// ---------- toolbar ----------

function centerTop() {
  // Put new objects near the visible top-left of the page.
  return { left: 40, top: 40 + (els.stageWrap?.scrollTop || 0) };
}

export function addText() {
  setDrawing(false);
  const t = new IText('Type here', {
    ...centerTop(),
    originX: 'left', // fabric v7 defaults to 'center'; be explicit
    originY: 'top',
    fontSize: Math.round(14 * doc.scale),
    fontFamily: 'Helvetica, Arial, sans-serif',
    fill: '#111111',
  });
  fabricCanvas.add(t);
  fabricCanvas.setActiveObject(t);
  t.enterEditing();
  t.selectAll();
}

export function addCoverBox() {
  setDrawing(false);
  const r = new Rect({
    ...centerTop(),
    originX: 'left',
    originY: 'top',
    width: 160,
    height: 32,
    fill: '#ffffff',
    strokeWidth: 0,
  });
  fabricCanvas.add(r);
  fabricCanvas.setActiveObject(r);
  fabricCanvas.requestRenderAll();
}

function setDrawing(on) {
  fabricCanvas.isDrawingMode = on;
  els.draw.setAttribute('aria-pressed', String(on));
  els.draw.textContent = on ? 'Stop drawing' : 'Draw / Sign';
}
export const toggleDraw = () => setDrawing(!fabricCanvas.isDrawingMode);

export function deleteSelected() {
  const objs = fabricCanvas.getActiveObjects();
  if (objs.length === 0) return setStatus('Select an object first (click it), then Delete.');
  objs.forEach((o) => fabricCanvas.remove(o));
  fabricCanvas.discardActiveObject();
  fabricCanvas.requestRenderAll();
}

// ---------- export helpers ----------

// Render a stored page's Fabric objects to a canvas, `targetScale` pixels per PDF point.
async function renderOverlay(entry, targetScale) {
  let multiplier = targetScale / entry.scale;
  const px = entry.width * entry.height * multiplier * multiplier;
  if (px > MAX_CANVAS_PIXELS) multiplier *= Math.sqrt(MAX_CANVAS_PIXELS / px);

  const sc = new StaticCanvas(document.createElement('canvas'), {
    width: entry.width,
    height: entry.height,
    enableRetinaScaling: false,
  });
  try {
    await sc.loadFromJSON(entry.json);
    return sc.toCanvasElement(multiplier);
  } finally {
    sc.dispose();
  }
}

async function canvasToPngBytes(canvas) {
  const blob = await canvasToBlob(canvas, 'image/png');
  canvas.width = canvas.height = 0;
  return new Uint8Array(await blob.arrayBuffer());
}

function editedPagesOrThrow() {
  if (!doc) throw new Error('Load a PDF first');
  saveCurrentPage();
  fabricCanvas.requestRenderAll();
  if (doc.pages.size === 0) throw new Error('No edits yet: add text, a drawing or a cover box first');
  return [...doc.pages.entries()].sort((a, b) => a[0] - b[0]);
}

// The visible page area (CropBox) and rotation, as pdf.js shows it.
function pageBox(page) {
  const box = page.getCropBox();
  const rot = (((page.getRotation().angle || 0) % 360) + 360) % 360;
  const sideways = rot === 90 || rot === 270;
  return { ...box, rot, viewW: sideways ? box.height : box.width, viewH: sideways ? box.width : box.height };
}

// ---------- save 1: keep text selectable ----------

export async function saveKeepText() {
  const edited = editedPagesOrThrow();
  const out = await loadPdfBytes(doc.bytes.slice(0), doc.file.name);

  for (const [i, entry] of edited) {
    setStatus(`Applying edits to page ${i + 1}…`);
    const png = await out.embedPng(await canvasToPngBytes(await renderOverlay(entry, OVERLAY_SCALE)));
    const page = out.getPage(i);
    const { x, y, width: w, height: h, rot, viewW, viewH } = pageBox(page);

    // Wrap the original content in q…Q so a page that leaves the graphics state
    // transformed can't shift our overlay, then start a fresh stream after the Q.
    page.translateContent(0, 0);
    page.getContentStream(false);

    // The overlay was drawn in "viewer" orientation. For rotated pages, counter-rotate it
    // so it lines up with what the user saw (pdf-lib rotates counter-clockwise around x,y).
    const anchor = { 0: [x, y], 90: [x + w, y], 180: [x + w, y + h], 270: [x, y + h] }[rot];
    page.drawImage(png, { x: anchor[0], y: anchor[1], width: viewW, height: viewH, rotate: degrees(rot) });
  }

  setStatus('Saving…');
  const name = `${baseName(doc.file.name)}-edited.pdf`;
  download(await pdfBlob(out), name);
  setStatus(
    `Done: ${name}\n⚠ Text under Cover Boxes is only hidden visually: it can still be selected and copied. ` +
      'Use "Flatten & Download" if you need it really gone.',
  );
}

// ---------- save 2: flatten (secure) ----------

// Rasterize one page (pdf.js render + overlay) to PNG bytes. Reference implementation from the spec,
// adapted to use the stored per-page JSON and our canvas size limits.
export async function flattenPage(pdfBytes, entry, pageIndex) {
  const pdf = await openPdf(pdfBytes.slice(0));
  try {
    const page = await pdf.getPage(pageIndex + 1);
    const { canvas: c, viewport } = await renderPage(page, FLATTEN_SCALE);
    const overlay = await renderOverlay(entry, viewport.scale);
    c.getContext('2d').drawImage(overlay, 0, 0, c.width, c.height);
    overlay.width = overlay.height = 0;
    return await canvasToPngBytes(c);
  } finally {
    await closePdf(pdf);
  }
}

export async function saveFlattened() {
  const edited = editedPagesOrThrow();
  const editedSet = new Set(edited.map(([i]) => i));
  const src = await loadPdfBytes(doc.bytes.slice(0), doc.file.name);
  const out = await PDFDocument.create();

  for (let i = 0; i < src.getPageCount(); i++) {
    if (!editedSet.has(i)) {
      const [copied] = await out.copyPages(src, [i]);
      out.addPage(copied);
      continue;
    }
    setStatus(`Flattening page ${i + 1}…`);
    const img = await out.embedPng(await flattenPage(doc.bytes, doc.pages.get(i), i));
    const { viewW, viewH } = pageBox(src.getPage(i));
    const page = out.addPage([viewW, viewH]); // image-only page, same visible size as the original
    page.drawImage(img, { x: 0, y: 0, width: viewW, height: viewH });
  }

  setStatus('Saving & verifying…');
  const bytes = await out.save();
  await verifyNoText(bytes, editedSet); // regression check: flattened pages must have zero text

  const name = `${baseName(doc.file.name)}-flattened.pdf`;
  download(new Blob([bytes], { type: 'application/pdf' }), name);
  setStatus(`Done: ${name}\nEdited pages were turned into images, so covered text is really gone (verified).`);
}

// Reopen the output and make sure the flattened pages contain no extractable text.
async function verifyNoText(bytes, pageIndexes) {
  const pdf = await openPdf(bytes.slice(0));
  try {
    for (const i of pageIndexes) {
      const page = await pdf.getPage(i + 1);
      const { items } = await page.getTextContent();
      if (items.some((it) => it.str?.trim())) {
        throw new Error(`Safety check failed: flattened page ${i + 1} still contains text. Not downloading.`);
      }
    }
  } finally {
    await closePdf(pdf);
  }
}
