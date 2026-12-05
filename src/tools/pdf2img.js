// PDF -> JPG: render every page with pdf.js and zip them.
import JSZip from 'jszip';
import { setStatus, download, getFiles, baseName } from '../lib/ui.js';
import { readBytes } from '../lib/pdflib.js';
import { openPdf, renderPage, canvasToBlob, closePdf } from '../lib/pdfjs.js';

export async function pdfToJpgs(inputId) {
  const [file] = getFiles(inputId);
  const bytes = await readBytes(file);
  const pdf = await openPdf(bytes, file.name);
  const zip = new JSZip();
  const canvas = document.createElement('canvas'); // reused for every page to save memory

  try {
    for (let n = 1; n <= pdf.numPages; n++) {
      setStatus(`Rendering page ${n}/${pdf.numPages}…`);
      const page = await pdf.getPage(n);
      await renderPage(page, 2, canvas);
      zip.file(`page-${n}.jpg`, await canvasToBlob(canvas, 'image/jpeg', 0.92));
      page.cleanup();
    }
  } finally {
    await closePdf(pdf);
    canvas.width = canvas.height = 0; // release canvas memory
  }

  setStatus('Zipping…');
  const blob = await zip.generateAsync({ type: 'blob' });
  const name = `${baseName(file.name)}-pages.zip`;
  download(blob, name);
  setStatus(`Done: ${name}`);
}
