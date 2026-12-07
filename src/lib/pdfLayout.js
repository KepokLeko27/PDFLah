// Reads a PDF page's layout: every piece of text with its position, font, size, style and colour,
// plus a picture of everything that ISN'T text (lines, tables, images, shapes).
// Used by the PDF -> Word / PowerPoint / Excel converters.
import { pdfjsLib, safeViewport } from './pdfjs.js';
import { findRules, findTables } from './tables.js';

const { OPS, Util } = pdfjsLib;
const TEXT_OPS = new Set([OPS.showText, OPS.showSpacedText, OPS.nextLineShowText, OPS.nextLineSetSpacingShowText]);

// ---------- font names ----------

// Font names that differ between PDF and Word/Office.
const KNOWN = {
  Arial: 'Arial', Helvetica: 'Arial', HelveticaNeue: 'Helvetica Neue',
  Times: 'Times New Roman', TimesRoman: 'Times New Roman', TimesNewRoman: 'Times New Roman',
  Courier: 'Courier New', CourierNew: 'Courier New', Symbol: 'Symbol', ZapfDingbats: 'Wingdings',
  LiberationSans: 'Arial', LiberationSerif: 'Times New Roman', LiberationMono: 'Courier New',
  Carlito: 'Calibri', Caladea: 'Cambria',
};
// Style words that are part of the Office family name ("Calibri Light", "Segoe UI Semibold").
const FAMILY_STYLES = /^(Light|ExtraLight|UltraLight|Thin|Semilight|Medium|Semibold|SemiBold|Demibold|DemiBold|Condensed|Narrow|Black|Heavy|ExtraBold)$/;

const splitCamel = (s) => s.replace(/([a-z0-9])([A-Z])/g, '$1 $2').replace(/([A-Z]+)([A-Z][a-z])/g, '$1 $2').trim();

// "BCDEEE+TimesNewRomanPS-BoldMT" -> { family: "Times New Roman", bold: true, italic: false }
export function parseFontName(raw, fallbackGeneric = 'sans-serif') {
  let name = String(raw || '').replace(/^[A-Z]{6}\+/, ''); // subset prefix
  let style = '';
  const m = name.match(/^([^,-]+)[,-](.+)$/);
  if (m) [, name, style] = m;
  name = name.replace(/(PS)?MT$/, '').replace(/PS$/, '');
  style = style.replace(/(PS)?MT$/, '');
  // Style words glued to the name, e.g. "ArialBold", "CalibriLight"
  const glued = name.match(/^(.+?)((?:Bold|Italic|Oblique|Light|Semibold|Medium|Black|Regular)+)$/);
  if (glued && !KNOWN[name]) [, name, style] = [null, glued[1], glued[2] + style];

  const words = splitCamel(style).split(/[\s_]+/).filter(Boolean);
  const bold = words.some((w) => /^(Bold|Bd|Heavy|ExtraBold|Black)$/i.test(w)) && !words.some((w) => /^Semi/i.test(w));
  const italic = words.some((w) => /^(Italic|Oblique|It|Ital)$/i.test(w));
  const extra = words.filter((w) => FAMILY_STYLES.test(w) && !/^(Black|Heavy|ExtraBold)$/.test(w)).map((w) => w.replace(/^SemiBold$/, 'Semibold'));

  let family = KNOWN[name] || splitCamel(name);
  if (!family || /^(g_|Font\d|F\d+$|T\d+$)/.test(family)) {
    family = { serif: 'Times New Roman', monospace: 'Courier New' }[fallbackGeneric] || 'Arial';
  }
  if (extra.length) family += ' ' + extra.join(' ');
  return { family, bold, italic };
}

// ---------- rotated text detection ----------

// Walks the operator list and marks showText operations whose text is rotated or skewed.
// Those stay in the background picture (Word/PowerPoint text can't easily be rotated like that).
function rotatedTextOps(opList) {
  const rotated = new Set();
  let ctm = [1, 0, 0, 1, 0, 0];
  let tm = [1, 0, 0, 1, 0, 0];
  const stack = [];
  const { fnArray, argsArray } = opList;
  for (let i = 0; i < fnArray.length; i++) {
    const fn = fnArray[i];
    const args = argsArray[i];
    if (fn === OPS.save) stack.push(ctm);
    else if (fn === OPS.restore) ctm = stack.pop() || [1, 0, 0, 1, 0, 0];
    else if (fn === OPS.transform) ctm = Util.transform(ctm, args);
    else if (fn === OPS.beginText) tm = [1, 0, 0, 1, 0, 0];
    else if (fn === OPS.setTextMatrix) tm = Array.isArray(args[0]) || ArrayBuffer.isView(args[0]) ? [...args[0]] : [...args];
    else if (TEXT_OPS.has(fn)) {
      const m = Util.transform(ctm, tm);
      const scale = Math.hypot(m[0], m[1]) || 1;
      if (Math.abs(m[1]) / scale > 0.02 || Math.abs(m[2]) / scale > 0.02 || m[0] < 0) rotated.add(i);
    }
  }
  return rotated;
}

// ---------- colours ----------

const hex = (r, g, b) => [r, g, b].map((v) => Math.round(v).toString(16).padStart(2, '0')).join('').toUpperCase();

// Compares the full render with the no-text render inside a box: the pixels that changed are the text.
// Returns "RRGGBB", or null when nothing changed (invisible text, e.g. an OCR layer on a scan).
function sampleColor(full, bg, width, box) {
  const x0 = Math.max(0, Math.floor(box.x0)), x1 = Math.min(width - 1, Math.ceil(box.x1));
  const height = full.length / 4 / width;
  const y0 = Math.max(0, Math.floor(box.y0)), y1 = Math.min(height - 1, Math.ceil(box.y1));
  const hits = [];
  let maxD = 0;
  for (let y = y0; y <= y1; y++) {
    for (let x = x0; x <= x1; x++) {
      const i = (y * width + x) * 4;
      const d = Math.abs(full[i] - bg[i]) + Math.abs(full[i + 1] - bg[i + 1]) + Math.abs(full[i + 2] - bg[i + 2]);
      if (d > 40) {
        hits.push(i, d);
        if (d > maxD) maxD = d;
      }
    }
  }
  if (!hits.length) return null;
  // Only the strongest pixels (glyph centres); edges are blended with the background.
  let r = 0, g = 0, b = 0, n = 0;
  for (let k = 0; k < hits.length; k += 2) {
    if (hits[k + 1] < maxD * 0.75) continue;
    const i = hits[k];
    r += full[i]; g += full[i + 1]; b += full[i + 2]; n++;
  }
  r /= n; g /= n; b /= n;
  if (r < 45 && g < 45 && b < 45) return '000000';
  return hex(r, g, b);
}

// ---------- page analysis ----------

const RENDER_SCALE = 2; // background picture resolution (2 px per point = 144 dpi)

async function render(page, viewport, operationsFilter) {
  const canvas = document.createElement('canvas');
  canvas.width = Math.max(1, Math.floor(viewport.width));
  canvas.height = Math.max(1, Math.floor(viewport.height));
  await page.render({ canvas, viewport, background: 'white', ...(operationsFilter && { operationsFilter }) }).promise;
  return canvas;
}

function isBlank(data) {
  for (let i = 0; i < data.length; i += 16) if (data[i] < 250 || data[i + 1] < 250 || data[i + 2] < 250) return false;
  return true;
}

/**
 * Analyse one page. Coordinates are in points, top-left origin, in the page's displayed orientation.
 * Returns { width, height, items: [{ str, x, y (baseline), w, size, ascent, descent, family, bold, italic, color }],
 *           background: HTMLCanvasElement | null, tables: [...] (see tables.js; only with `withTables`) }
 */
export async function analyzePage(page, { withBackground = true, withColors = true, withTables = false } = {}) {
  const vp1 = page.getViewport({ scale: 1 });
  const [opList, tc] = await Promise.all([page.getOperatorList(), page.getTextContent()]);
  const rotatedOps = rotatedTextOps(opList);

  // Real font names + ascent/descent (available after getOperatorList)
  const fontInfo = new Map();
  const fontOf = (id) => {
    if (!fontInfo.has(id)) {
      const f = page.commonObjs.has(id) ? page.commonObjs.get(id) : null;
      const parsed = parseFontName(f?.name, tc.styles[id]?.fontFamily);
      fontInfo.set(id, { ...parsed, ascent: f?.ascent || tc.styles[id]?.ascent || 0.8, descent: Math.abs(f?.descent ?? tc.styles[id]?.descent ?? -0.2) });
    }
    return fontInfo.get(id);
  };

  const items = [];
  for (const it of tc.items) {
    if (!it.str || !it.str.trim()) continue;
    const m = Util.transform(vp1.transform, it.transform);
    const size = Math.hypot(m[2], m[3]);
    if (size < 0.5) continue;
    const rotated = Math.abs(m[1]) / (Math.hypot(m[0], m[1]) || 1) > 0.02 || m[0] < 0;
    if (rotated) continue; // stays in the background picture
    let f = fontOf(it.fontName);
    // Symbol/dingbat fonts: pdf.js already gives real Unicode ("•" U+2022), but Word's Symbol font only has
    // those glyphs at private-use codes, so it would draw empty boxes. Use a normal font for real Unicode.
    if (SYMBOL_FONTS.test(f.family) && !/[-]/.test(it.str)) f = { ...f, family: 'Arial' };
    items.push({ str: it.str, x: m[4], y: m[5], w: it.width * (vp1.scale || 1), size, ...f, color: '000000' });
  }

  let background = null;
  let tables = [];
  if (withBackground || withColors || withTables) {
    const vp = safeViewport(page, RENDER_SCALE);
    const s = vp.scale;
    // Keep rotated text in the background; drop all other text.
    const noText = (i, list) => !TEXT_OPS.has(list.fnArray[i]) || rotatedOps.has(i);
    const bgCanvas = await render(page, vp, noText);
    const bgData = bgCanvas.getContext('2d').getImageData(0, 0, bgCanvas.width, bgCanvas.height).data;

    if (withColors && items.length) {
      const fullCanvas = await render(page, vp);
      const full = fullCanvas.getContext('2d').getImageData(0, 0, fullCanvas.width, fullCanvas.height).data;
      for (const it of items) {
        const c = sampleColor(full, bgData, bgCanvas.width, {
          x0: it.x * s, x1: (it.x + it.w) * s, y0: (it.y - it.size * it.ascent) * s, y1: (it.y + it.size * it.descent * 0.5) * s,
        });
        if (c === null) it.invisible = true;
        else it.color = c;
      }
      fullCanvas.width = fullCanvas.height = 0;
    }
    if (withTables) tables = findTables(findRules(bgData, bgCanvas.width, bgCanvas.height, s));
    if (withBackground && !isBlank(bgData)) background = bgCanvas;
    else bgCanvas.width = bgCanvas.height = 0;
  }

  return { width: vp1.width, height: vp1.height, items: items.filter((i) => !i.invisible), background, tables };
}

// ---------- grouping ----------

// Group items into lines (same baseline), then into segments: runs of text close together.
// Big horizontal gaps (table columns, tab stops) start a new segment.
const SYMBOL_FONTS = /^(Symbol|Wingdings|Webdings|Dingbats|ZapfDingbats)/i;

export function toLines(items) {
  const sorted = [...items].sort((a, b) => a.y - b.y || a.x - b.x);
  const lines = [];
  for (const it of sorted) {
    let line = lines.find((l) => Math.abs(l.y - it.y) <= Math.max(1.5, it.size * 0.25));
    if (!line) lines.push((line = { y: it.y, items: [] }));
    line.items.push(it);
  }
  for (const line of lines) {
    line.items.sort((a, b) => a.x - b.x);
    line.segments = [];
    let seg = null;
    for (const it of line.items) {
      const gap = seg ? it.x - seg.x1 : Infinity;
      // A gap wider than ~0.6 em is not a normal word space (tab, bullet indent, table column): if we merged it we
      // could only put one narrow space there and the rest of the line would slide left.
      if (!seg || gap > Math.max(it.size, seg.size) * 0.6 || gap < -it.size) {
        seg = { x: it.x, x1: it.x + it.w, y: line.y, size: it.size, runs: [] };
        line.segments.push(seg);
      } else if (gap > it.size * 0.15 && !/\s$/.test(seg.runs.at(-1).str) && !/^\s/.test(it.str)) {
        seg.runs.at(-1).str += ' '; // a visual gap without a space character
      }
      const last = seg.runs.at(-1);
      if (last && last.family === it.family && last.bold === it.bold && last.italic === it.italic && last.color === it.color && Math.abs(last.size - it.size) < 0.3) {
        last.str += it.str;
      } else {
        seg.runs.push({ str: it.str, family: it.family, bold: it.bold, italic: it.italic, color: it.color, size: it.size, ascent: it.ascent, descent: it.descent });
      }
      seg.x1 = Math.max(seg.x1, it.x + it.w);
      seg.size = Math.max(seg.size, it.size);
    }
    line.size = Math.max(...line.segments.map((s) => s.size));
  }
  return lines;
}

export async function canvasToBytes(canvas) {
  // PNG keeps lines and text sharp; switch to JPEG when the page is photo-heavy and PNG gets big.
  const toBlob = (type, q) => new Promise((res, rej) => canvas.toBlob((b) => (b ? res(b) : rej(new Error('Could not encode page image'))), type, q));
  let blob = await toBlob('image/png');
  let type = 'png';
  if (blob.size > 1.5 * 1024 * 1024) {
    const jpg = await toBlob('image/jpeg', 0.9);
    if (jpg.size < blob.size) [blob, type] = [jpg, 'jpeg'];
  }
  return { bytes: new Uint8Array(await blob.arrayBuffer()), type };
}
