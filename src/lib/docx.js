// DOCX writer for PDF -> Word.
//   "layout" mode: every page keeps its exact look. Non-text content is a background picture,
//                  each text line is an ordinary paragraph placed at its exact position (no text frames).
//   "flow" mode:   normal flowing paragraphs (easy to edit), keeping fonts, sizes and colours.
import JSZip from 'jszip';
import { esc, XML_HEAD, NS, REL, rels, contentTypes, pt2twip, pt2emu } from './ooxml.js';

const DOC_NS = `xmlns:w="${NS.w}" xmlns:r="${NS.r}" xmlns:wp="${NS.wp}" xmlns:a="${NS.a}" xmlns:pic="${NS.pic}"`;

function runXml(run, extra = '') {
  const f = esc(run.family);
  const half = Math.max(2, Math.round(run.size * 2)); // Word sizes are in half-points
  return `<w:r><w:rPr><w:rFonts w:ascii="${f}" w:hAnsi="${f}" w:cs="${f}" w:eastAsia="${f}"/>` +
    (run.bold ? '<w:b/><w:bCs/>' : '') + (run.italic ? '<w:i/><w:iCs/>' : '') +
    (run.color && run.color !== '000000' ? `<w:color w:val="${run.color}"/>` : '') +
    extra + `<w:sz w:val="${half}"/><w:szCs w:val="${half}"/></w:rPr>` +
    `<w:t xml:space="preserve">${esc(run.str)}</w:t></w:r>`;
}

function sectPr(page, margins = { t: 0, r: 0, b: 0, l: 0 }) {
  const portrait = page.height >= page.width;
  return `<w:sectPr><w:pgSz w:w="${pt2twip(page.width)}" w:h="${pt2twip(page.height)}"${portrait ? '' : ' w:orient="landscape"'}/>` +
    `<w:pgMar w:top="${pt2twip(margins.t)}" w:right="${pt2twip(margins.r)}" w:bottom="${pt2twip(margins.b)}" w:left="${pt2twip(margins.l)}" w:header="0" w:footer="0" w:gutter="0"/></w:sectPr>`;
}

function backgroundXml(page, relId, n) {
  const cx = pt2emu(page.width), cy = pt2emu(page.height);
  return '<w:r><w:drawing>' +
    `<wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="${n}" behindDoc="1" locked="1" layoutInCell="1" allowOverlap="1">` +
    '<wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="page"><wp:posOffset>0</wp:posOffset></wp:positionH>' +
    '<wp:positionV relativeFrom="page"><wp:posOffset>0</wp:posOffset></wp:positionV>' +
    `<wp:extent cx="${cx}" cy="${cy}"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:wrapNone/>` +
    `<wp:docPr id="${n}" name="Page ${n} background"/><wp:cNvGraphicFramePr/>` +
    `<a:graphic><a:graphicData uri="${NS.pic}"><pic:pic><pic:nvPicPr><pic:cNvPr id="${n}" name="page${n}"/><pic:cNvPicPr/></pic:nvPicPr>` +
    `<pic:blipFill><a:blip r:embed="${relId}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>` +
    `<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>` +
    '</pic:pic></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>';
}

// Exact line height (x font size), and where Word puts the baseline inside an "exact" line:
// ~79.75% of the line height, whatever the font (measured by round-tripping through Word:
// PDF -> DOCX -> Word's own PDF export).
const LINE = 1.2;
const WORD_BASELINE = 0.7975;

// A line pinned at an absolute spot. Only used as a fallback (Word shows a frame's outline while you edit it).
function frameXml(line, extraPPr = '') {
  return line.segments.map((seg, i) => {
    const lineH = seg.size * LINE;
    const top = seg.y - lineH * WORD_BASELINE;
    return '<w:p><w:pPr>' +
      `<w:framePr w:hSpace="0" w:vSpace="0" w:wrap="around" w:hAnchor="page" w:vAnchor="page" w:x="${pt2twip(seg.x)}" w:y="${pt2twip(Math.max(0, top))}"/>` +
      `<w:spacing w:before="0" w:after="0" w:line="${pt2twip(lineH)}" w:lineRule="exact"/><w:ind w:left="0" w:right="0"/>` +
      (i === line.segments.length - 1 ? extraPPr : '') + '</w:pPr>' + seg.runs.map((r) => runXml(r)).join('') + '</w:p>';
  }).join('');
}

// "layout" mode: one ordinary paragraph per line (no frames, so it edits like a normal document).
// Each line's left indent and "space before" are computed so its baseline lands exactly where it was in the
// PDF; several pieces on one line (bullet + text, table columns) are separated by tab stops at their positions.
// Lines that would need a negative space before (two columns with offset baselines) fall back to a frame.
function layoutMargins(page) {
  const xs = page.lines.flatMap((l) => l.segments.map((s) => s.x));
  return { t: 0, r: 0, b: 0, l: xs.length ? Math.max(0, Math.min(...xs)) : 36 };
}

// ---------- tables (layout mode) ----------
// A ruled table in the PDF becomes a real Word table lying exactly on the drawn grid: no borders or shading of
// its own (the background picture still shows the PDF's lines and fills), page-positioned, exact row heights.
// Text inside a cell goes in the cell, so the empty cells of a form can be filled in.

const SPACER = '<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="20" w:lineRule="exact"/><w:rPr><w:sz w:val="2"/></w:rPr></w:pPr></w:p>';
const SPACER_PT = 1;

// Lines of text inside a cell, placed like layout-mode paragraphs but measured from the cell's top-left corner.
function cellParas(cell, empty) {
  if (!cell.lines?.length) {
    const f = esc(empty.family), half = Math.max(2, Math.round(empty.size * 2));
    return `<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/><w:ind w:left="60" w:right="0"/>` +
      `<w:rPr><w:rFonts w:ascii="${f}" w:hAnsi="${f}" w:cs="${f}" w:eastAsia="${f}"/><w:sz w:val="${half}"/><w:szCs w:val="${half}"/></w:rPr></w:pPr></w:p>`;
  }
  let prevY = null, prevSpacing = 0, xml = '';
  for (const line of cell.lines) {
    const spacing = line.size * LINE;
    const before = prevY === null
      ? line.y - cell.y0 - WORD_BASELINE * spacing
      : line.y - prevY - (1 - WORD_BASELINE) * prevSpacing - WORD_BASELINE * spacing;
    prevY = line.y;
    prevSpacing = spacing;
    const segs = line.segments;
    const tabs = segs.length > 1
      ? `<w:tabs>${segs.slice(1).map((s) => `<w:tab w:val="left" w:pos="${pt2twip(s.x - cell.x0)}"/>`).join('')}</w:tabs>` : '';
    const runs = segs.map((seg, si) => (si ? '<w:r><w:tab/></w:r>' : '') + seg.runs.map((r) => runXml(r)).join('')).join('');
    xml += `<w:p><w:pPr>${tabs}<w:spacing w:before="${pt2twip(Math.max(0, before))}" w:after="0" w:line="${pt2twip(spacing)}" w:lineRule="exact"/>` +
      `<w:ind w:left="${pt2twip(Math.max(0, segs[0].x - cell.x0))}" w:right="0"/></w:pPr>${runs}</w:p>`;
  }
  return xml;
}

// Font and size for typing into an empty cell: the most common ones in the table, else the page's.
function typingFont(table, page) {
  const pick = (items) => {
    const count = new Map();
    for (const it of items) {
      const k = `${it.family}|${Math.round(it.size * 2) / 2}`;
      count.set(k, (count.get(k) || 0) + it.str.length);
    }
    const best = [...count].sort((a, b) => b[1] - a[1])[0];
    return best && { family: best[0].split('|')[0], size: Math.min(12, Number(best[0].split('|')[1])) };
  };
  return pick(table.rows.flat().flatMap((c) => c.items || [])) || pick(page.items || []) || { family: 'Arial', size: 10 };
}

function tableXml(table, page) {
  const X = table.xs.map(pt2twip), Y = table.ys.map(pt2twip);
  const empty = typingFont(table, page);
  const masters = new Set(table.rows.flat().filter((c) => c.mergeUp).map((c) => c.master));
  const rows = table.rows.map((row, r) => {
    const cells = row.map((c) => {
      const span = c.c1 - c.c0 > 1 ? `<w:gridSpan w:val="${c.c1 - c.c0}"/>` : '';
      const merge = c.mergeUp ? '<w:vMerge/>' : masters.has(c) ? '<w:vMerge w:val="restart"/>' : '';
      const valign = c.mergeUp || c.lines?.length ? '' : '<w:vAlign w:val="center"/>';
      const body = c.mergeUp ? SPACER : cellParas(c, empty);
      return `<w:tc><w:tcPr><w:tcW w:w="${X[c.c1] - X[c.c0]}" w:type="dxa"/>${span}${merge}${valign}</w:tcPr>${body}</w:tc>`;
    }).join('');
    return `<w:tr><w:trPr><w:trHeight w:val="${Math.max(1, Y[r + 1] - Y[r])}" w:hRule="exact"/></w:trPr>${cells}</w:tr>`;
  }).join('');
  const nil = ['top', 'left', 'bottom', 'right', 'insideH', 'insideV'].map((b) => `<w:${b} w:val="nil"/>`).join('');
  return '<w:tbl><w:tblPr>' +
    `<w:tblpPr w:leftFromText="0" w:rightFromText="0" w:topFromText="0" w:bottomFromText="0" w:horzAnchor="page" w:vertAnchor="page" w:tblpX="${X[0]}" w:tblpY="${Y[0]}"/>` +
    `<w:tblOverlap w:val="overlap"/><w:tblW w:w="${X.at(-1) - X[0]}" w:type="dxa"/><w:tblLayout w:type="fixed"/>` +
    `<w:tblBorders>${nil}</w:tblBorders><w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="0" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/><w:right w:w="0" w:type="dxa"/></w:tblCellMar>` +
    `<w:tblLook w:val="0000"/></w:tblPr><w:tblGrid>${X.slice(1).map((x, k) => `<w:gridCol w:w="${x - X[k]}"/>`).join('')}</w:tblGrid>${rows}</w:tbl>`;
}

function layoutPage(page, bgRelId, n, isLast) {
  const lines = page.lines;
  const tables = page.tables || [];
  const margins = layoutMargins(page);
  const left = margins.l;
  const bg = bgRelId ? backgroundXml(page, bgRelId, n) : '';
  const pageSect = isLast ? '' : sectPr(page, margins);

  // Decide paragraph vs frame first, so we know which paragraph is the page's last one (it carries the section).
  // Word moves text out of the way of a floating table, so a line that would touch one is pinned in a frame.
  let prevY = null, prevSpacing = 0;
  const items = lines.map((line) => {
    const spacing = line.size * LINE;
    const top = line.y - WORD_BASELINE * spacing, bottom = top + spacing;
    if (tables.some((t) => bottom > t.y0 && top < t.y1)) return { line, frame: true };
    const before = prevY === null
      ? line.y - WORD_BASELINE * spacing
      : line.y - prevY - (1 - WORD_BASELINE) * prevSpacing - WORD_BASELINE * spacing;
    if (before < -0.5) return { line, frame: true };
    prevY = line.y;
    prevSpacing = spacing;
    return { line, spacing, before: Math.max(0, before) };
  });
  const lastPara = items.findLastIndex((it) => !it.frame);

  // The background picture rides on the first normal paragraph (never a frame or a table cell).
  // A floating table sits in front of a paragraph on its page; its position doesn't depend on which one.
  // Each table gets its own paragraph where possible (two tables in a row would merge into one in Word).
  const anchors = new Map();
  const paras = items.flatMap((it, i) => (it.frame ? [] : [i]));
  const used = new Set();
  for (const t of tables) {
    const i = paras.find((p) => !used.has(p) && items[p].line.y > t.y0) ?? paras.findLast((p) => !used.has(p)) ?? (lastPara >= 0 ? lastPara : -1);
    used.add(i);
    if (!anchors.has(i)) anchors.set(i, []);
    anchors.get(i).push(t);
  }
  // Several tables before one paragraph: a 1 pt spacer between them, taken off that paragraph's space before.
  const tablesBefore = (i) => {
    const list = anchors.get(i) || [];
    if (i >= 0 && list.length > 1) items[i].before = Math.max(0, items[i].before - (list.length - 1) * SPACER_PT);
    return list.map((t) => tableXml(t, page)).join(SPACER);
  };

  let xml = '';
  items.forEach((it, i) => {
    const sect = i === lastPara ? pageSect : '';
    if (it.frame) { xml += frameXml(it.line); return; }
    xml += tablesBefore(i);
    const segs = it.line.segments;
    const tabs = segs.length > 1
      ? `<w:tabs>${segs.slice(1).map((s) => `<w:tab w:val="left" w:pos="${pt2twip(s.x - left)}"/>`).join('')}</w:tabs>` : '';
    const runs = segs.map((seg, si) => (si ? '<w:r><w:tab/></w:r>' : '') + seg.runs.map((r) => runXml(r)).join('')).join('');
    xml += `<w:p><w:pPr>${tabs}<w:spacing w:before="${pt2twip(it.before)}" w:after="0" w:line="${pt2twip(it.spacing)}" w:lineRule="exact"/>` +
      `<w:ind w:left="${pt2twip(segs[0].x - left)}" w:right="0"/>${sect}</w:pPr>${i === paras[0] ? bg : ''}${runs}</w:p>`;
  });

  if (lastPara < 0) {
    // No text, or text only in frames: one tiny paragraph carries the background and the section.
    xml += tablesBefore(-1);
    xml += `<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="20" w:lineRule="exact"/>${pageSect}</w:pPr>${bg}<w:r><w:rPr><w:sz w:val="2"/></w:rPr><w:t></w:t></w:r></w:p>`;
  }
  return xml;
}

// ---------- flow mode ----------

// Page margins for flowing text: around the text, with a little extra room on the right so a
// slightly different line-break decision in Word doesn't push words to the next line.
function flowMargins(page) {
  const lines = page.lines;
  if (!lines.length) return { t: 36, r: 36, b: 36, l: 36 };
  const left = Math.min(...lines.flatMap((l) => l.segments.map((s) => s.x)));
  const right = Math.max(...lines.flatMap((l) => l.segments.map((s) => s.x1)));
  const first = lines[0];
  return { t: Math.max(0, first.y - first.size * LINE * WORD_BASELINE), l: left, r: Math.max(12, page.width - right - 6), b: 24 };
}

function flowPage(page, isLast) {
  const lines = page.lines;
  if (!lines.length) return `<w:p><w:pPr>${isLast ? '' : sectPr(page, flowMargins(page))}</w:pPr></w:p>`;
  const margins = flowMargins(page);
  const left = margins.l;

  // Merge lines into paragraphs: same left edge, similar size, normal line gap.
  const paras = [];
  for (const line of lines) {
    const prev = paras.at(-1);
    const lastLine = prev?.lines.at(-1);
    const gap = lastLine ? line.y - lastLine.y : 0;
    const sameBlock = prev && line.segments.length === 1 && lastLine.segments.length === 1 &&
      Math.abs(line.segments[0].x - lastLine.segments[0].x) < 3 && Math.abs(line.size - lastLine.size) < 0.6 &&
      gap > 0 && gap < line.size * 1.6;
    if (sameBlock) prev.lines.push(line);
    else paras.push({ lines: [line] });
  }
  // Line spacing per paragraph, then the space before it, so every baseline lands where it was:
  // Word puts a baseline at WORD_BASELINE of an exact line, so
  //   first baseline = previous line's baseline + (1 - WORD_BASELINE) * prevSpacing + before + WORD_BASELINE * spacing
  let prevY = null, prevSpacing = 0;
  for (const p of paras) {
    const first = p.lines[0];
    p.spacing = p.lines.length > 1 ? (p.lines.at(-1).y - first.y) / (p.lines.length - 1) : first.size * LINE;
    p.before = prevY === null
      ? first.y - p.spacing * WORD_BASELINE - margins.t
      : first.y - prevY - (1 - WORD_BASELINE) * prevSpacing - WORD_BASELINE * p.spacing;
    p.before = Math.max(0, p.before);
    prevY = p.lines.at(-1).y;
    prevSpacing = p.spacing;
  }

  let xml = '';
  for (const p of paras) {
    const first = p.lines[0];
    const spacing = p.spacing;
    const indent = first.segments[0].x - left;
    // Several segments on one line (table-like): tab stops at each segment's position.
    const tabs = first.segments.length > 1
      ? `<w:tabs>${first.segments.slice(1).map((s) => `<w:tab w:val="left" w:pos="${pt2twip(s.x - left)}"/>`).join('')}</w:tabs>` : '';
    let runs = '';
    p.lines.forEach((line, li) => {
      line.segments.forEach((seg, si) => {
        if (si > 0) runs += '<w:r><w:tab/></w:r>';
        const segRuns = seg.runs.map((r) => ({ ...r }));
        if (li < p.lines.length - 1 && si === line.segments.length - 1) {
          const last = segRuns.at(-1);
          // Join wrapped lines: keep a hyphen-split word together, otherwise add a space.
          if (/[-­]$/.test(last.str)) last.str = last.str.replace(/[-­]$/, '');
          else if (!/\s$/.test(last.str)) last.str += ' ';
        }
        runs += segRuns.map((r) => runXml(r)).join('');
      });
    });
    xml += `<w:p><w:pPr>${tabs}<w:spacing w:before="${pt2twip(p.before)}" w:after="0" w:line="${pt2twip(spacing)}" w:lineRule="exact"/>` +
      `<w:ind w:left="${pt2twip(Math.max(0, indent))}"/></w:pPr>${runs}</w:p>`;
  }
  return xml + (isLast ? '' : `<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="20" w:lineRule="exact"/>${sectPr(page, margins)}</w:pPr></w:p>`);
}

/**
 * pages: [{ width, height, lines, background: { bytes, type } | null }]
 * mode: 'layout' | 'flow'
 */
export async function buildDocx(pages, mode = 'layout') {
  const zip = new JSZip();
  const docRels = [['rIdStyles', REL.styles, 'styles.xml'], ['rIdSettings', REL.settings, 'settings.xml']];
  let body = '';
  pages.forEach((page, i) => {
    const isLast = i === pages.length - 1;
    if (mode === 'flow') {
      body += flowPage(page, isLast);
      return;
    }
    let relId = null;
    if (page.background) {
      relId = `rIdImg${i + 1}`;
      const file = `media/page${i + 1}.${page.background.type}`;
      zip.file(`word/${file}`, page.background.bytes);
      docRels.push([relId, REL.image, file]);
    }
    body += layoutPage(page, relId, i + 1, isLast);
  });
  const last = pages.at(-1);
  const lastMargins = mode === 'flow' ? flowMargins(last) : layoutMargins(last);

  zip.file('[Content_Types].xml', contentTypes([
    ['/word/document.xml', 'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml'],
    ['/word/styles.xml', 'application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml'],
    ['/word/settings.xml', 'application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml'],
  ]));
  zip.file('_rels/.rels', rels([['rId1', REL.doc, 'word/document.xml']]));
  zip.file('word/_rels/document.xml.rels', rels(docRels));
  zip.file('word/document.xml', `${XML_HEAD}<w:document ${DOC_NS}><w:body>${body}${sectPr(last, lastMargins)}</w:body></w:document>`);
  zip.file('word/styles.xml', `${XML_HEAD}<w:styles xmlns:w="${NS.w}"><w:docDefaults>` +
    '<w:rPrDefault><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:cs="Arial" w:eastAsia="Arial"/><w:sz w:val="22"/><w:szCs w:val="22"/><w:lang w:val="en-US"/></w:rPr></w:rPrDefault>' +
    '<w:pPrDefault><w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/></w:pPr></w:pPrDefault>' +
    '</w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style></w:styles>');
  // Word's "compatibility mode" off; no auto-kerning surprises.
  zip.file('word/settings.xml', `${XML_HEAD}<w:settings xmlns:w="${NS.w}"><w:defaultTabStop w:val="720"/><w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat></w:settings>`);
  return zip.generateAsync({ type: 'blob', mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document', compression: 'DEFLATE' });
}
