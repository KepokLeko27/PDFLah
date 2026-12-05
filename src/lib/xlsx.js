// XLSX writer for PDF -> Excel: one sheet per page. Each text line becomes a row; text that starts
// at the same horizontal position (table columns) lines up in the same column. Numbers become numbers.
import JSZip from 'jszip';
import { esc, XML_HEAD, NS, REL, rels, contentTypes } from './ooxml.js';

const colName = (i) => {
  let s = '';
  for (i += 1; i > 0; i = Math.floor((i - 1) / 26)) s = String.fromCharCode(65 + ((i - 1) % 26)) + s;
  return s;
};

// "1,234.50" -> { value: 1234.5, format: "#,##0.00" } ; anything that isn't a plain number -> null (kept as text)
function asNumber(str) {
  const t = str.trim();
  if (!/^-?(\d{1,3}(,\d{3})+|\d+)(\.\d+)?$/.test(t)) return null;
  if (/^-?0\d/.test(t)) return null; // keep leading zeros (IDs, phone numbers) as text
  const value = Number(t.replace(/,/g, ''));
  if (!Number.isFinite(value)) return null;
  const decimals = (t.split('.')[1] || '').length;
  // Same look as in the PDF: keep trailing zeros ("3.50") and thousands separators ("1,234").
  const format = (t.includes(',') ? '#,##0' : '0') + (decimals ? '.' + '0'.repeat(decimals) : '');
  return { value, format: format === '0' ? null : format };
}

// Cluster segment start positions into columns.
function columnsFor(lines) {
  const xs = lines.flatMap((l) => l.segments.map((s) => s.x)).sort((a, b) => a - b);
  const cols = [];
  for (const x of xs) {
    const last = cols.at(-1);
    if (last && x - last.max <= 6) { last.max = x; last.sum += x; last.n++; } else cols.push({ min: x, max: x, sum: x, n: 1 });
  }
  return cols.map((c) => c.min);
}

class Styles {
  constructor() {
    this.fonts = ['<font><sz val="11"/><name val="Calibri"/></font>'];
    this.xfs = ['<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'];
    this.map = new Map();
    this.fontMap = new Map();
    this.numFmts = []; // custom number formats start at id 164
  }
  fontId(run) {
    const key = `${run.family}|${run.bold}|${run.italic}|${Math.round(run.size * 2) / 2}|${run.color}`;
    if (!this.fontMap.has(key)) {
      this.fonts.push(`<font>${run.bold ? '<b/>' : ''}${run.italic ? '<i/>' : ''}<sz val="${Math.round(run.size * 2) / 2}"/>` +
        `<color rgb="FF${run.color || '000000'}"/><name val="${esc(run.family)}"/></font>`);
      this.fontMap.set(key, this.fonts.length - 1);
    }
    return this.fontMap.get(key);
  }
  idFor(run, format = null) {
    const fontId = this.fontId(run);
    let fmtId = 0;
    if (format) {
      let i = this.numFmts.indexOf(format);
      if (i < 0) i = this.numFmts.push(format) - 1;
      fmtId = 164 + i;
    }
    const key = `${fontId}|${fmtId}`;
    if (!this.map.has(key)) {
      this.xfs.push(`<xf numFmtId="${fmtId}" fontId="${fontId}" fillId="0" borderId="0" xfId="0" applyFont="1"${fmtId ? ' applyNumberFormat="1"' : ''}/>`);
      this.map.set(key, this.xfs.length - 1);
    }
    return this.map.get(key);
  }
  xml() {
    const fmts = this.numFmts.length
      ? `<numFmts count="${this.numFmts.length}">${this.numFmts.map((f, i) => `<numFmt numFmtId="${164 + i}" formatCode="${esc(f)}"/>`).join('')}</numFmts>` : '';
    return `${XML_HEAD}<styleSheet xmlns="${NS.ss}">${fmts}<fonts count="${this.fonts.length}">${this.fonts.join('')}</fonts>` +
      '<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>' +
      '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>' +
      '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
      `<cellXfs count="${this.xfs.length}">${this.xfs.join('')}</cellXfs>` +
      '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>';
  }
}

function sheetXml(page, styles) {
  const cols = columnsFor(page.lines);
  const colOf = (x) => {
    let c = 0;
    for (let i = 0; i < cols.length; i++) if (cols[i] <= x + 0.5) c = i;
    return c;
  };
  const widths = cols.map((x, i) => {
    const next = cols[i + 1] ?? Math.max(x + 60, ...page.lines.flatMap((l) => l.segments.filter((s) => colOf(s.x) === i).map((s) => s.x1)));
    return Math.min(100, Math.max(4, (next - x) / 5.4)); // Excel widths are in "characters" (~5.4 pt each)
  });

  let rows = '';
  page.lines.forEach((line, r) => {
    const cells = new Map();
    for (const seg of line.segments) {
      const c = colOf(seg.x);
      const text = seg.runs.map((x) => x.str).join('').trim();
      if (!text) continue;
      const prev = cells.get(c);
      cells.set(c, prev ? { ...prev, text: `${prev.text} ${text}` } : { text, run: seg.runs[0] });
    }
    const ht = Math.max(12, line.size * 1.35);
    rows += `<row r="${r + 1}" ht="${ht.toFixed(1)}" customHeight="1">`;
    for (const [c, cell] of [...cells.entries()].sort((a, b) => a[0] - b[0])) {
      const ref = `${colName(c)}${r + 1}`;
      const n = asNumber(cell.text);
      const s = styles.idFor(cell.run, n?.format);
      rows += n
        ? `<c r="${ref}" s="${s}"><v>${n.value}</v></c>`
        : `<c r="${ref}" s="${s}" t="inlineStr"><is><t xml:space="preserve">${esc(cell.text)}</t></is></c>`;
    }
    rows += '</row>';
  });

  const colXml = widths.length ? `<cols>${widths.map((w, i) => `<col min="${i + 1}" max="${i + 1}" width="${w.toFixed(2)}" customWidth="1"/>`).join('')}</cols>` : '';
  return `${XML_HEAD}<worksheet xmlns="${NS.ss}" xmlns:r="${NS.r}">${colXml}<sheetData>${rows}</sheetData></worksheet>`;
}

/** pages: [{ lines }] */
export async function buildXlsx(pages) {
  const zip = new JSZip();
  const styles = new Styles();
  const overrides = [
    ['/xl/workbook.xml', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml'],
    ['/xl/styles.xml', 'application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml'],
  ];
  const wbRels = [];
  let sheets = '';
  pages.forEach((page, i) => {
    const n = i + 1;
    zip.file(`xl/worksheets/sheet${n}.xml`, sheetXml(page, styles));
    wbRels.push([`rId${n}`, REL.worksheet, `worksheets/sheet${n}.xml`]);
    sheets += `<sheet name="Page ${n}" sheetId="${n}" r:id="rId${n}"/>`;
    overrides.push([`/xl/worksheets/sheet${n}.xml`, 'application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml']);
  });
  wbRels.push(['rIdStyles', REL.styles, 'styles.xml']);

  zip.file('[Content_Types].xml', contentTypes(overrides));
  zip.file('_rels/.rels', rels([['rId1', REL.doc, 'xl/workbook.xml']]));
  zip.file('xl/_rels/workbook.xml.rels', rels(wbRels));
  zip.file('xl/workbook.xml', `${XML_HEAD}<workbook xmlns="${NS.ss}" xmlns:r="${NS.r}"><sheets>${sheets}</sheets></workbook>`);
  zip.file('xl/styles.xml', styles.xml());
  return zip.generateAsync({ type: 'blob', mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', compression: 'DEFLATE' });
}
