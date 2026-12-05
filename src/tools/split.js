// Split: every page becomes its own PDF, all zipped together.
import JSZip from 'jszip';
import { PDFDocument } from 'pdf-lib';
import { setStatus, download, getFiles, baseName } from '../lib/ui.js';
import { loadPdf } from '../lib/pdflib.js';

export async function splitPdf(inputId) {
  const [file] = getFiles(inputId);
  const src = await loadPdf(file);
  const count = src.getPageCount();
  const base = baseName(file.name);
  const pad = String(count).length; // page-01, page-02… so they sort correctly
  const zip = new JSZip();

  for (let i = 0; i < count; i++) {
    setStatus(`Splitting page ${i + 1}/${count}…`);
    const one = await PDFDocument.create();
    const [page] = await one.copyPages(src, [i]);
    one.addPage(page);
    zip.file(`${base}-page-${String(i + 1).padStart(pad, '0')}.pdf`, await one.save());
  }

  setStatus('Zipping…');
  const name = `${base}-split.zip`;
  download(await zip.generateAsync({ type: 'blob' }), name);
  setStatus(`Done: ${count} pages → ${name}`);
}
