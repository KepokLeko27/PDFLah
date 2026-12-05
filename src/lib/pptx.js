// PPTX writer for PDF -> PowerPoint: one slide per page, same size. Non-text content is a
// background picture; each text line is an editable text box at its exact position.
import JSZip from 'jszip';
import { esc, XML_HEAD, NS, REL, rels, contentTypes, pt2emu } from './ooxml.js';

const P_NS = `xmlns:a="${NS.a}" xmlns:r="${NS.r}" xmlns:p="${NS.p}"`;
const LINE = 1.2;
// PowerPoint puts the first baseline of an exact-spaced line at this fraction of the line height
// (measured by round-tripping through PowerPoint's own PDF export).
const PPT_BASELINE = 0.767;

const EMPTY_TREE = '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>' +
  '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>';

function runXml(r) {
  const attrs = `lang="en-US" sz="${Math.max(100, Math.round(r.size * 100))}"${r.bold ? ' b="1"' : ''}${r.italic ? ' i="1"' : ''} dirty="0"`;
  const f = esc(r.family);
  return `<a:r><a:rPr ${attrs}><a:solidFill><a:srgbClr val="${r.color || '000000'}"/></a:solidFill>` +
    `<a:latin typeface="${f}"/><a:ea typeface="${f}"/><a:cs typeface="${f}"/></a:rPr><a:t>${esc(r.str)}</a:t></a:r>`;
}

function textBox(seg, id) {
  const lineH = seg.size * LINE;
  const top = seg.y - lineH * PPT_BASELINE;
  const w = (seg.x1 - seg.x) * 1.08 + seg.size; // a little room; text doesn't wrap anyway
  return `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="Text ${id}"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>` +
    `<p:spPr><a:xfrm><a:off x="${pt2emu(seg.x)}" y="${pt2emu(top)}"/><a:ext cx="${pt2emu(w)}" cy="${pt2emu(lineH)}"/></a:xfrm>` +
    '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr>' +
    '<p:txBody><a:bodyPr wrap="none" lIns="0" tIns="0" rIns="0" bIns="0" rtlCol="0" anchor="t"><a:noAutofit/></a:bodyPr><a:lstStyle/>' +
    `<a:p><a:pPr><a:lnSpc><a:spcPts val="${Math.round(lineH * 100)}"/></a:lnSpc><a:spcBef><a:spcPts val="0"/></a:spcBef></a:pPr>` +
    seg.runs.map(runXml).join('') + '</a:p></p:txBody></p:sp>';
}

function picture(page, relId) {
  return '<p:pic><p:nvPicPr><p:cNvPr id="2" name="Page background"/><p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr>' +
    `<p:blipFill><a:blip r:embed="${relId}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>` +
    `<p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${pt2emu(page.width)}" cy="${pt2emu(page.height)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>`;
}

function slideXml(page, bgRelId) {
  let shapes = bgRelId ? picture(page, bgRelId) : '';
  let id = 3;
  for (const line of page.lines) for (const seg of line.segments) shapes += textBox(seg, id++);
  return `${XML_HEAD}<p:sld ${P_NS}><p:cSld><p:spTree>${EMPTY_TREE}${shapes}</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>`;
}

const THEME = `${XML_HEAD}<a:theme xmlns:a="${NS.a}" name="LocalPDF"><a:themeElements>` +
  '<a:clrScheme name="LocalPDF"><a:dk1><a:srgbClr val="000000"/></a:dk1><a:lt1><a:srgbClr val="FFFFFF"/></a:lt1>' +
  '<a:dk2><a:srgbClr val="44546A"/></a:dk2><a:lt2><a:srgbClr val="E7E6E6"/></a:lt2><a:accent1><a:srgbClr val="4472C4"/></a:accent1>' +
  '<a:accent2><a:srgbClr val="ED7D31"/></a:accent2><a:accent3><a:srgbClr val="A5A5A5"/></a:accent3><a:accent4><a:srgbClr val="FFC000"/></a:accent4>' +
  '<a:accent5><a:srgbClr val="5B9BD5"/></a:accent5><a:accent6><a:srgbClr val="70AD47"/></a:accent6><a:hlink><a:srgbClr val="0563C1"/></a:hlink>' +
  '<a:folHlink><a:srgbClr val="954F72"/></a:folHlink></a:clrScheme>' +
  '<a:fontScheme name="LocalPDF"><a:majorFont><a:latin typeface="Arial"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont>' +
  '<a:minorFont><a:latin typeface="Arial"/><a:ea typeface=""/><a:cs typeface=""/></a:minorFont></a:fontScheme>' +
  '<a:fmtScheme name="LocalPDF"><a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst>' +
  '<a:lnStyleLst><a:ln w="6350"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="12700"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="19050"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst>' +
  '<a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst>' +
  '<a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:bgFillStyleLst></a:fmtScheme>' +
  '</a:themeElements><a:objectDefaults/><a:extraClrSchemeLst/></a:theme>';

const MASTER = `${XML_HEAD}<p:sldMaster ${P_NS}><p:cSld><p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg><p:spTree>${EMPTY_TREE}</p:spTree></p:cSld>` +
  '<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>' +
  '<p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst></p:sldMaster>';

const LAYOUT = `${XML_HEAD}<p:sldLayout ${P_NS} type="blank" preserve="1"><p:cSld name="Blank"><p:spTree>${EMPTY_TREE}</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sldLayout>`;

/** pages: [{ width, height, lines, background: { bytes, type } | null }] */
export async function buildPptx(pages) {
  const zip = new JSZip();
  // PowerPoint allows slide sizes from 1 to 56 inches: scale pages that are bigger (rare).
  const maxPt = 56 * 72;
  const w = Math.min(maxPt, Math.max(72, pages[0].width));
  const h = Math.min(maxPt, Math.max(72, pages[0].height));

  const presRels = [['rIdMaster', REL.slideMaster, 'slideMasters/slideMaster1.xml'], ['rIdTheme', REL.theme, 'theme/theme1.xml']];
  const overrides = [
    ['/ppt/presentation.xml', 'application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml'],
    ['/ppt/slideMasters/slideMaster1.xml', 'application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml'],
    ['/ppt/slideLayouts/slideLayout1.xml', 'application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml'],
    ['/ppt/theme/theme1.xml', 'application/vnd.openxmlformats-officedocument.theme+xml'],
  ];
  let sldIds = '';
  pages.forEach((page, i) => {
    const n = i + 1;
    // Slides share one size; each page is scaled into it if sizes differ.
    const sx = w / page.width, sy = h / page.height;
    const scaled = sx === 1 && sy === 1 ? page : scalePage(page, Math.min(sx, sy));
    const slideRels = [['rIdLayout', REL.slideLayout, '../slideLayouts/slideLayout1.xml']];
    let bgRel = null;
    if (page.background) {
      bgRel = 'rIdBg';
      zip.file(`ppt/media/page${n}.${page.background.type}`, page.background.bytes);
      slideRels.push([bgRel, REL.image, `../media/page${n}.${page.background.type}`]);
    }
    zip.file(`ppt/slides/slide${n}.xml`, slideXml(scaled, bgRel));
    zip.file(`ppt/slides/_rels/slide${n}.xml.rels`, rels(slideRels));
    presRels.push([`rIdSlide${n}`, REL.slide, `slides/slide${n}.xml`]);
    sldIds += `<p:sldId id="${255 + n}" r:id="rIdSlide${n}"/>`;
    overrides.push([`/ppt/slides/slide${n}.xml`, 'application/vnd.openxmlformats-officedocument.presentationml.slide+xml']);
  });

  zip.file('[Content_Types].xml', contentTypes(overrides));
  zip.file('_rels/.rels', rels([['rId1', REL.doc, 'ppt/presentation.xml']]));
  zip.file('ppt/_rels/presentation.xml.rels', rels(presRels));
  zip.file('ppt/presentation.xml', `${XML_HEAD}<p:presentation ${P_NS} saveSubsetFonts="1">` +
    '<p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rIdMaster"/></p:sldMasterIdLst>' +
    `<p:sldIdLst>${sldIds}</p:sldIdLst><p:sldSz cx="${pt2emu(w)}" cy="${pt2emu(h)}"/><p:notesSz cx="6858000" cy="9144000"/></p:presentation>`);
  zip.file('ppt/slideMasters/slideMaster1.xml', MASTER);
  zip.file('ppt/slideMasters/_rels/slideMaster1.xml.rels', rels([['rId1', REL.slideLayout, '../slideLayouts/slideLayout1.xml'], ['rId2', REL.theme, '../theme/theme1.xml']]));
  zip.file('ppt/slideLayouts/slideLayout1.xml', LAYOUT);
  zip.file('ppt/slideLayouts/_rels/slideLayout1.xml.rels', rels([['rId1', REL.slideMaster, '../slideMasters/slideMaster1.xml']]));
  zip.file('ppt/theme/theme1.xml', THEME);
  return zip.generateAsync({ type: 'blob', mimeType: 'application/vnd.openxmlformats-officedocument.presentationml.presentation', compression: 'DEFLATE' });
}

function scalePage(page, k) {
  return {
    ...page,
    width: page.width * k,
    height: page.height * k,
    lines: page.lines.map((l) => ({
      ...l,
      segments: l.segments.map((s) => ({ ...s, x: s.x * k, x1: s.x1 * k, y: s.y * k, size: s.size * k, runs: s.runs.map((r) => ({ ...r, size: r.size * k })) })),
    })),
  };
}
