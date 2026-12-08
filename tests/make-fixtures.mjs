// Regenerates the simple test files in tests/fixtures (they're committed, so you rarely need this).
// locked.pdf (RC4-encrypted copy of a3.pdf, password "pw123") was made with Python's pypdf:
//   w = PdfWriter(clone_from="a3.pdf"); w.encrypt("pw123", algorithm="RC4-128"); w.write("locked.pdf")
// hello.docx is a minimal hand-written DOCX containing "Hello from DOCX OFFICETEST".
import fs from 'node:fs';
import zlib from 'node:zlib';
import { PDFDocument, StandardFonts, degrees, rgb } from 'pdf-lib';
import JSZip from 'jszip';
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

// form.pdf: a ruled form table like a job application's "family particulars": a shaded title row across all
// columns, a header row, 4 empty rows to fill in, and a table with a tall merged cell inside another table.
{
  const d = await PDFDocument.create();
  const font = await d.embedFont(StandardFonts.Helvetica);
  const bold = await d.embedFont(StandardFonts.HelveticaBold);
  const p = d.addPage([595, 842]);
  const xs = [40, 160, 280, 440, 555];
  const ys = [700, 680, 660, 640, 620, 600, 580]; // title, header, 4 rows (PDF y goes up)
  p.drawText('Applicant form', { x: 40, y: 760, size: 16, font: bold });
  p.drawRectangle({ x: xs[0], y: ys[1], width: xs.at(-1) - xs[0], height: ys[0] - ys[1], color: rgb(0.8, 1, 1) });
  for (const y of ys) p.drawLine({ start: { x: xs[0], y }, end: { x: xs.at(-1), y }, thickness: 1 });
  p.drawLine({ start: { x: xs[0], y: ys[0] }, end: { x: xs[0], y: ys.at(-1) }, thickness: 1 });
  p.drawLine({ start: { x: xs.at(-1), y: ys[0] }, end: { x: xs.at(-1), y: ys.at(-1) }, thickness: 1 });
  for (const x of xs.slice(1, -1)) p.drawLine({ start: { x, y: ys[1] }, end: { x, y: ys.at(-1) }, thickness: 1 });
  p.drawText('FAMILY PARTICULARS', { x: 230, y: 686, size: 9, font: bold });
  ['Name', 'Relationship', 'Occupation', 'Employer'].forEach((h, i) => p.drawText(h, { x: xs[i] + 6, y: 666, size: 9, font: bold }));
  // A second table below: 2 columns, the left cell spans 2 rows (no rule between them on the left).
  p.drawText('Signature box:', { x: 40, y: 530, size: 9, font });
  for (const [y, x0] of [[520, 300], [490, 420], [460, 300]]) p.drawLine({ start: { x: x0, y }, end: { x: 555, y }, thickness: 1 });
  for (const x of [300, 420, 555]) p.drawLine({ start: { x, y: 520 }, end: { x, y: 460 }, thickness: 1 });
  p.drawText('Sign here', { x: 306, y: 506, size: 9, font });
  // Both inside an outer 2-cell box (a table inside a table's cell, like an "office use only" section).
  p.drawRectangle({ x: 30, y: 440, width: 535, height: 105, borderWidth: 1, borderColor: rgb(0, 0, 0) });
  p.drawLine({ start: { x: 30, y: 535 }, end: { x: 565, y: 535 }, thickness: 1 });
  p.drawText('OFFICE USE', { x: 36, y: 538, size: 7, font });
  p.drawText('Notes below the table.', { x: 40, y: 420, size: 10, font });
  fs.writeFileSync(fx('form.pdf'), await d.save());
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
// picture.docx: "PICTURETEST" and one small PNG (img.png, written above). The Office engine used to hang
// at "70% (Saving)" when its first conversion had a picture in it; office.mjs converts this one first.
{
  const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
  const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const pic = 'http://schemas.openxmlformats.org/drawingml/2006/picture';
  const ext = '<wp:extent cx="762000" cy="508000"/>';
  const drawing = `<w:drawing><wp:inline>${ext}<wp:docPr id="1" name="picture"/><a:graphic><a:graphicData uri="${pic}"><pic:pic>` +
    '<pic:nvPicPr><pic:cNvPr id="1" name="picture"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rIdImg"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>' +
    '<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="762000" cy="508000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing>';
  const z = new JSZip();
  z.file('[Content_Types].xml', '<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>');
  z.file('_rels/.rels', `<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${R}/officeDocument" Target="word/document.xml"/></Relationships>`);
  z.file('word/_rels/document.xml.rels', `<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdImg" Type="${R}/image" Target="media/img.png"/></Relationships>`);
  z.file('word/document.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="${W}" xmlns:r="${R}" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="${pic}"><w:body><w:p><w:r><w:t>PICTURETEST</w:t></w:r></w:p><w:p><w:r>${drawing}</w:r></w:p></w:body></w:document>`);
  z.file('word/media/img.png', fs.readFileSync(fx('img.png')));
  fs.writeFileSync(fx('picture.docx'), await z.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' }));
}
console.log('fixtures written (locked.pdf and hello.docx are kept as-is)');
