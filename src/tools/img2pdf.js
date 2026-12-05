// JPG/PNG -> PDF: one page per image, page size = image size.
import { PDFDocument } from 'pdf-lib';
import { setStatus, download, getFiles } from '../lib/ui.js';
import { readBytes, pdfBlob } from '../lib/pdflib.js';

// Check the real file contents, not just the extension/MIME type (those are easy to fake).
function sniffImage(bytes) {
  if (bytes[0] === 0xff && bytes[1] === 0xd8 && bytes[2] === 0xff) return 'jpg';
  const png = [0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a];
  if (png.every((b, i) => bytes[i] === b)) return 'png';
  return null;
}

export async function imagesToPdf(inputId) {
  const files = getFiles(inputId);
  for (const f of files) {
    if (f.type !== 'image/png' && f.type !== 'image/jpeg') {
      throw new Error(`${f.name}: only JPG and PNG images are supported`);
    }
  }

  const doc = await PDFDocument.create();
  for (const [i, file] of files.entries()) {
    setStatus(`Adding image ${i + 1}/${files.length}: ${file.name}`);
    const bytes = await readBytes(file);
    const kind = sniffImage(bytes);
    if (!kind) throw new Error(`${file.name} is not a real JPG or PNG (contents don't match)`);

    let img;
    try {
      img = kind === 'jpg' ? await doc.embedJpg(bytes) : await doc.embedPng(bytes);
    } catch (e) {
      throw new Error(`${file.name}: image is damaged or unsupported (${e?.message || e})`);
    }
    const page = doc.addPage([img.width, img.height]);
    page.drawImage(img, { x: 0, y: 0, width: img.width, height: img.height });
  }

  setStatus('Saving…');
  download(await pdfBlob(doc), 'images.pdf');
  setStatus(`Done: ${files.length} image(s) → images.pdf`);
}
