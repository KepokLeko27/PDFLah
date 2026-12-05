// pdf-lib loading with friendly errors, shared by every tool that edits PDFs.
import { PDFDocument, EncryptedPDFError } from 'pdf-lib';
import { checkSize } from './ui.js';

// Read a File into bytes after the size check.
export async function readBytes(file) {
  checkSize(file);
  return new Uint8Array(await file.arrayBuffer());
}

// Turn pdf-lib's raw errors into messages a user understands.
export async function loadPdfBytes(bytes, name) {
  try {
    return await PDFDocument.load(bytes, { updateMetadata: false });
  } catch (e) {
    // instanceof alone isn't reliable once bundled (two copies of the class), so check the message too.
    if (e instanceof EncryptedPDFError || /is encrypted/i.test(e?.message || '')) throw new Error(`${name}: this PDF is password-protected`);
    if (/Failed to parse PDF|No PDF header|Invalid object/i.test(e?.message || '')) {
      throw new Error(`${name} is not a valid PDF (it may be damaged or not a PDF at all)`);
    }
    throw new Error(`${name}: could not read PDF (${e?.message || e})`);
  }
}

export async function loadPdf(file) {
  return loadPdfBytes(await readBytes(file), file.name);
}

// Save and wrap as a Blob ready for download().
export async function pdfBlob(doc) {
  return new Blob([await doc.save()], { type: 'application/pdf' });
}
