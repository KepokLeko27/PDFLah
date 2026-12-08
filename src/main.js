// Only wiring here: each button -> a tool function. Logic lives in src/tools/ and src/lib/.
// Fonts are bundled from npm (@fontsource) and served from our own origin: no Google Fonts, no CDN.
import '@fontsource/jost/latin-700.css';
import '@fontsource/karla/latin-400.css';
import '@fontsource/karla/latin-600.css';
import './style.css';
import { tool } from './lib/ui.js';
import { initMergeList, mergePdfs } from './tools/merge.js';
import { imagesToPdf } from './tools/img2pdf.js';
import { pdfToJpgs } from './tools/pdf2img.js';
import { splitPdf } from './tools/split.js';
import { rotatePdf } from './tools/rotate.js';
import { loadOrganizer, saveOrganized } from './tools/organize.js';
import * as editor from './tools/editor.js';

// Phase 2
initMergeList('merge-file', 'merge-list');
tool('merge-btn', mergePdfs);
tool('img-btn', () => imagesToPdf('img-file'));
tool('pdf2img-btn', () => pdfToJpgs('pdf2img-file'));
// Any file -> PDF, loaded on first use (in the full build it can call the Office engine).
tool('any-btn', async () => (await import('./tools/any2pdf.js')).anyToPdf('any-file'));

// Phase 3
tool('split-btn', () => splitPdf('split-file'));
tool('rotate-btn', () => rotatePdf('rotate-file', 'rotate-angle'));
tool('org-load', () => loadOrganizer('org-file', 'org-grid'));
tool('org-save', saveOrganized);

// Phase 4
editor.initEditor({
  bg: 'ed-bg', fabric: 'ed-fabric', stageWrap: 'ed-wrap', pageLabel: 'ed-page',
  text: 'ed-text', draw: 'ed-draw', cover: 'ed-cover', del: 'ed-del',
  prev: 'ed-prev', next: 'ed-next', save: 'ed-save', flatten: 'ed-flatten',
});
const edAfter = { after: editor.refreshButtons };
tool('ed-load', () => editor.loadEditor('ed-file'), edAfter);
tool('ed-text', editor.addText, edAfter);
tool('ed-draw', editor.toggleDraw, edAfter);
tool('ed-cover', editor.addCoverBox, edAfter);
tool('ed-del', editor.deleteSelected, edAfter);
tool('ed-prev', editor.prevPage, edAfter);
tool('ed-next', editor.nextPage, edAfter);
tool('ed-save', editor.saveKeepText, edAfter);
tool('ed-flatten', editor.saveFlattened, edAfter);

// PDF -> Word / PowerPoint / Excel (pure JS, available in every build). Loaded on first use.
const p2o = () => import('./tools/pdf2office.js');
tool('p2o-word', async () => (await p2o()).pdfToWord('p2o-file', 'p2o-mode'));
tool('p2o-ppt', async () => (await p2o()).pdfToPowerPoint('p2o-file'));
tool('p2o-excel', async () => (await p2o()).pdfToExcel('p2o-file'));

// Phase 5: Office tools, only in the full build (VITE_ENABLE_OFFICE=true).
// The flag is replaced at build time, so in the lite build this whole block (and the
// office.js chunk behind the dynamic import) is dropped from the bundle.
if (import.meta.env.VITE_ENABLE_OFFICE === 'true') {
  const office = () => import('./tools/office.js');
  tool('office-btn', async () => (await office()).convertOffice('office-file', 'office-format', 'office-fonts'));
}

// Offline support (production only: a service worker would fight Vite's hot reload in dev).
if (import.meta.env.PROD && 'serviceWorker' in navigator) {
  navigator.serviceWorker.register(`${import.meta.env.BASE_URL}sw.js`).catch((e) => console.warn('Offline mode unavailable:', e));
}
