// pdf.js setup lives here only. Never call getDocument() anywhere else: use openPdf().
import * as pdfjsLib from 'pdfjs-dist';
// ?url makes Vite bundle the worker as a same-origin file, so no CDN is involved.
import worker from 'pdfjs-dist/build/pdf.worker.mjs?url';

pdfjsLib.GlobalWorkerOptions.workerSrc = worker;

// Biggest canvas we'll ever allocate (pixels). Some browsers (iOS Safari) fail above ~16.7M,
// and a malicious PDF can declare a page that is kilometres wide.
export const MAX_CANVAS_PIXELS = 16_000_000;

// Absolute URL: the worker resolves these, so a relative path would point at the worker's folder.
const ASSETS = new URL(`${import.meta.env.BASE_URL}pdfjs/`, location.href).href;

// Note: pdf.js transfers (detaches) the ArrayBuffer it's given.
// Pass bytes.slice(0) if you need the bytes again afterwards.
export async function openPdf(bytes, name = 'This file') {
  const task = pdfjsLib.getDocument({
    data: bytes,
    // pdfjs-dist v6 no longer has eval-based font code, so this flag is ignored.
    // It's kept as a safety net in case the library is ever downgraded.
    isEvalSupported: false,
    enableXfa: false, // don't render XFA forms (extra parsing surface we don't need)
    maxImageSize: 100_000_000, // skip absurdly large embedded images (decompression bombs)
    fontExtraProperties: true, // real font names (e.g. "Calibri-Bold") for PDF -> Word/PowerPoint
    // Helper files copied into public/pdfjs by scripts/copy-assets.mjs (same origin, no CDN).
    standardFontDataUrl: `${ASSETS}standard_fonts/`,
    cMapUrl: `${ASSETS}cmaps/`,
    wasmUrl: `${ASSETS}wasm/`,
    iccUrl: `${ASSETS}iccs/`,
  });
  try {
    return await task.promise;
  } catch (e) {
    await task.destroy().catch(() => {});
    if (e?.name === 'PasswordException') throw new Error(`${name}: this PDF is password-protected`);
    if (e?.name === 'InvalidPDFException') throw new Error(`${name} is not a valid PDF (it may be damaged or not a PDF at all)`);
    throw e;
  }
}

// Free the worker memory for a document. (pdfjs v6 removed PDFDocumentProxy.destroy().)
export async function closePdf(pdf) {
  await pdf?.loadingTask?.destroy().catch(() => {});
}

// Shrink the scale if the rendered page would be bigger than MAX_CANVAS_PIXELS.
export function safeViewport(page, scale) {
  let vp = page.getViewport({ scale });
  const pixels = vp.width * vp.height;
  if (pixels > MAX_CANVAS_PIXELS) {
    vp = page.getViewport({ scale: scale * Math.sqrt(MAX_CANVAS_PIXELS / pixels) });
  }
  return vp;
}

// Render one page to a fresh canvas. Returns { canvas, viewport }.
export async function renderPage(page, scale, canvas = document.createElement('canvas')) {
  const viewport = safeViewport(page, scale);
  canvas.width = Math.max(1, Math.floor(viewport.width));
  canvas.height = Math.max(1, Math.floor(viewport.height));
  await page.render({ canvas, viewport, background: 'white' }).promise;
  return { canvas, viewport };
}

export function canvasToBlob(canvas, type, quality) {
  return new Promise((resolve, reject) => {
    canvas.toBlob((b) => (b ? resolve(b) : reject(new Error('Could not encode image (page too large?)'))), type, quality);
  });
}

export { pdfjsLib };
