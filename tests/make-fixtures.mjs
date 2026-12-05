// Regenerates the simple test files in tests/fixtures (they're committed, so you rarely need this).
// locked.pdf (RC4-encrypted copy of a3.pdf, password "pw123") was made with Python's pypdf:
//   w = PdfWriter(clone_from="a3.pdf"); w.encrypt("pw123", algorithm="RC4-128"); w.write("locked.pdf")
// hello.docx is a minimal hand-written DOCX containing "Hello from DOCX OFFICETEST".
import fs from 'node:fs';
import zlib from 'node:zlib';
import { PDFDocument, StandardFonts, degrees } from 'pdf-lib';
import { fx } from './helpers.mjs';

async function pdf(pages, label, rotation = 0) {
  const d = await PDFDocument.create();
  const font = await d.embedFont(StandardFonts.Helvetica);
  for (let i = 0; i < pages; i++) {
    const p = d.addPage([400, 300]);
    p.drawText(`${label} page ${i + 1} SECRETWORD`, { x: 30, y: 200, size: 18, font });
    if (rotation) p.setRotation(degrees(rotation));
  }
  return d.save();
}

fs.writeFileSync(fx('a3.pdf'), await pdf(3, 'A'));
fs.writeFileSync(fx('b2.pdf'), await pdf(2, 'B'));
fs.writeFileSync(fx('rot90.pdf'), await pdf(1, 'R', 90));
fs.writeFileSync(fx('empty.pdf'), new Uint8Array());
fs.writeFileSync(fx('fake.pdf'), 'just some text, not a pdf');
fs.writeFileSync(fx('notimage.png'), 'hello');

// special.pdf: characters that must be escaped when we build RTF for PDF -> DOCX
{
  const d = await PDFDocument.create();
  const font = await d.embedFont(StandardFonts.Helvetica);
  const p = d.addPage([400, 300]);
  p.drawText('Line one {braces} backslash café', { x: 20, y: 250, size: 12, font });
  p.drawText('Line two', { x: 20, y: 230, size: 12, font });
  d.addPage([400, 300]).drawText('Second page text', { x: 20, y: 250, size: 12, font });
  fs.writeFileSync(fx('special.pdf'), await d.save());
}

// table.pdf: a small table for PDF -> Excel/Word (bold Times header, numbers, an ID with a leading zero,
// and markup-like text that must be escaped in the XML we write).
{
  const d = await PDFDocument.create();
  const bold = await d.embedFont(StandardFonts.TimesRomanBold);
  const font = await d.embedFont(StandardFonts.Helvetica);
  const p = d.addPage([400, 300]);
  const rows = [['Item', 'Qty', 'Price'], ['Apples <b>&', '12', '1,234.50'], ['ID 007', '007', '3.50']];
  rows.forEach((r, i) => r.forEach((cell, c) => p.drawText(cell, { x: 20 + c * 120, y: 250 - i * 20, size: 12, font: i ? font : bold })));
  fs.writeFileSync(fx('table.pdf'), await d.save());
}

// img.png: 60x40 gradient, written by hand so we need no image library
{
  const table = Array.from({ length: 256 }, (_, n) => {
    let c = n;
    for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
    return c >>> 0;
  });
  const crc = (b) => { let x = 0xffffffff; for (const v of b) x = table[(x ^ v) & 255] ^ (x >>> 8); return (x ^ 0xffffffff) >>> 0; };
  const chunk = (type, data) => {
    const len = Buffer.alloc(4); len.writeUInt32BE(data.length);
    const td = Buffer.concat([Buffer.from(type), data]);
    const c = Buffer.alloc(4); c.writeUInt32BE(crc(td));
    return Buffer.concat([len, td, c]);
  };
  const w = 60, h = 40, raw = Buffer.alloc((w * 3 + 1) * h);
  for (let y = 0; y < h; y++) for (let x = 0; x < w; x++) {
    const o = y * (w * 3 + 1) + 1 + x * 3;
    raw[o] = 255; raw[o + 1] = x * 4; raw[o + 2] = y * 6;
  }
  const ihdr = Buffer.alloc(13); ihdr.writeUInt32BE(w, 0); ihdr.writeUInt32BE(h, 4); ihdr[8] = 8; ihdr[9] = 2;
  fs.writeFileSync(fx('img.png'), Buffer.concat([
    Buffer.from([137, 80, 78, 71, 13, 10, 26, 10]), chunk('IHDR', ihdr), chunk('IDAT', zlib.deflateSync(raw)), chunk('IEND', Buffer.alloc(0)),
  ]));
}
console.log('fixtures written (locked.pdf and hello.docx are kept as-is)');
