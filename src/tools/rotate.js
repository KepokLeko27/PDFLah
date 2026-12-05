// Rotate all pages by 90/180/270 degrees (clockwise, added to each page's current rotation).
import { degrees } from 'pdf-lib';
import { setStatus, download, getFiles, baseName } from '../lib/ui.js';
import { loadPdf, pdfBlob } from '../lib/pdflib.js';

export async function rotatePdf(inputId, angleSelectId) {
  const [file] = getFiles(inputId);
  const angle = Number(document.getElementById(angleSelectId).value);
  if (![90, 180, 270].includes(angle)) throw new Error('Pick 90, 180 or 270 degrees');

  setStatus(`Rotating ${file.name}…`);
  const doc = await loadPdf(file);
  for (const page of doc.getPages()) {
    const current = page.getRotation().angle || 0;
    page.setRotation(degrees((((current + angle) % 360) + 360) % 360));
  }

  const name = `${baseName(file.name)}-rotated.pdf`;
  download(await pdfBlob(doc), name);
  setStatus(`Done: rotated ${doc.getPageCount()} pages by ${angle}° → ${name}`);
}
