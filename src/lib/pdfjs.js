// pdf.js setup lives here only. Never call getDocument() anywhere else: use openPdf().
import * as pdfjsLib from 'pdfjs-dist';
// ?url makes Vite bundle the worker as a same-origin file, so no CDN is involved.
import worker from 'pdfjs-dist/build/pdf.worker.mjs?url';

pdfjsLib.GlobalWorkerOptions.workerSrc = worker;

// Note: pdf.js transfers (detaches) the ArrayBuffer it's given.
// Pass bytes.slice(0) if you need the bytes again afterwards.
export function openPdf(bytes) {
  return pdfjsLib.getDocument({
    data: bytes,
    // pdfjs-dist v6 no longer has eval-based font code, so this flag is ignored.
    // It's kept as a safety net in case the library is ever downgraded.
    isEvalSupported: false,
    enableXfa: false, // don't render XFA forms (extra parsing surface we don't need)
  }).promise;
}

export { pdfjsLib };
