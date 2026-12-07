// PDF -> Word / PowerPoint / Excel, built entirely in the browser (no LibreOffice needed,
// so this works in the hosted lite version too).
import { setStatus, download, getFiles, baseName } from '../lib/ui.js';
import { readBytes } from '../lib/pdflib.js';
import { openPdf, closePdf } from '../lib/pdfjs.js';
import { analyzePage, toLines, canvasToBytes } from '../lib/pdfLayout.js';
import { assignItems } from '../lib/tables.js';

export const MAX_PAGES = 300;

// Analyse every page. `withBackground`: also keep a picture of the non-text content.
// `withTables`: find ruled tables; the text inside their cells moves out of `lines` into the cells.
async function readLayout(file, { withBackground, withTables = false, label }) {
  const bytes = await readBytes(file);
  const pdf = await openPdf(bytes, file.name);
  const pages = [];
  try {
    if (pdf.numPages > MAX_PAGES) throw new Error(`${file.name} has ${pdf.numPages} pages: the limit for conversion is ${MAX_PAGES}`);
    for (let n = 1; n <= pdf.numPages; n++) {
      setStatus(`${label}: reading page ${n}/${pdf.numPages}…`);
      const page = await pdf.getPage(n);
      const a = await analyzePage(page, { withBackground, withTables });
      const background = a.background ? await canvasToBytes(a.background) : null;
      if (a.background) a.background.width = a.background.height = 0;
      const { tables, rest } = assignItems(a.tables, a.items);
      for (const t of tables) for (const row of t.rows) for (const c of row) c.lines = toLines(c.items);
      pages.push({ width: a.width, height: a.height, items: a.items, lines: toLines(rest), tables, background });
      page.cleanup();
    }
  } finally {
    await closePdf(pdf);
  }
  return pages;
}

function warnIfNoText(pages, name) {
  if (pages.every((p) => p.items.length === 0)) {
    return `\nNote: ${name} has no selectable text (probably a scan), so the pages were kept as pictures.`;
  }
  return '';
}

export async function pdfToWord(inputId, modeId) {
  const [file] = getFiles(inputId);
  const mode = document.getElementById(modeId)?.value === 'flow' ? 'flow' : 'layout';
  const pages = await readLayout(file, { withBackground: mode === 'layout', withTables: mode === 'layout', label: 'PDF → Word' });
  setStatus('PDF → Word: writing the document…');
  const { buildDocx } = await import('../lib/docx.js');
  const name = `${baseName(file.name)}.docx`;
  download(await buildDocx(pages, mode), name);
  setStatus(`Done: ${name}${warnIfNoText(pages, file.name)}`);
}

export async function pdfToPowerPoint(inputId) {
  const [file] = getFiles(inputId);
  const pages = await readLayout(file, { withBackground: true, label: 'PDF → PowerPoint' });
  setStatus('PDF → PowerPoint: writing the presentation…');
  const { buildPptx } = await import('../lib/pptx.js');
  const name = `${baseName(file.name)}.pptx`;
  download(await buildPptx(pages), name);
  setStatus(`Done: ${name}${warnIfNoText(pages, file.name)}`);
}

export async function pdfToExcel(inputId) {
  const [file] = getFiles(inputId);
  const pages = await readLayout(file, { withBackground: false, label: 'PDF → Excel' });
  if (pages.every((p) => p.items.length === 0)) throw new Error(`${file.name} has no selectable text (probably a scan), so there is nothing to put in cells`);
  setStatus('PDF → Excel: writing the workbook…');
  const { buildXlsx } = await import('../lib/xlsx.js');
  const name = `${baseName(file.name)}.xlsx`;
  download(await buildXlsx(pages), name);
  setStatus(`Done: ${name}`);
}
