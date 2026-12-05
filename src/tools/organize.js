// Delete / reorder pages: show thumbnails, user drags (or uses buttons), then rebuild with copyPages.
import { PDFDocument } from 'pdf-lib';
import { setStatus, download, getFiles, baseName } from '../lib/ui.js';
import { readBytes, loadPdfBytes, pdfBlob } from '../lib/pdflib.js';
import { openPdf, renderPage, closePdf } from '../lib/pdfjs.js';

const MAX_THUMB_PAGES = 500; // thumbnails for thousands of pages would eat all memory

let state = null; // { file, bytes, order: [{ index, thumb }] }

function renderGrid(grid) {
  grid.replaceChildren();
  state.order.forEach((item, pos) => {
    const tile = document.createElement('div');
    tile.className = 'thumb';
    tile.draggable = true;
    tile.dataset.pos = pos;

    const label = document.createElement('span');
    label.textContent = `Page ${item.index + 1}`;

    const btns = document.createElement('div');
    btns.className = 'thumb-btns';
    const mk = (text, title, disabled, onClick) => {
      const b = document.createElement('button');
      b.type = 'button';
      b.className = 'mini';
      b.textContent = text;
      b.title = title;
      b.setAttribute('aria-label', `${title} page ${item.index + 1}`);
      b.disabled = disabled;
      b.addEventListener('click', onClick);
      return b;
    };
    const move = (to) => () => {
      const [it] = state.order.splice(pos, 1);
      state.order.splice(to, 0, it);
      renderGrid(grid);
    };
    btns.append(
      mk('◀', 'Move left', pos === 0, move(pos - 1)),
      mk('✕', 'Delete', false, () => { state.order.splice(pos, 1); renderGrid(grid); }),
      mk('▶', 'Move right', pos === state.order.length - 1, move(pos + 1)),
    );

    tile.append(item.thumb, label, btns);

    // Drag & drop reordering (mouse). The buttons above cover touch screens and keyboards.
    tile.addEventListener('dragstart', (e) => {
      e.dataTransfer.setData('text/plain', String(pos));
      tile.classList.add('dragging');
    });
    tile.addEventListener('dragend', () => tile.classList.remove('dragging'));
    tile.addEventListener('dragover', (e) => e.preventDefault());
    tile.addEventListener('drop', (e) => {
      e.preventDefault();
      const from = Number(e.dataTransfer.getData('text/plain'));
      if (!Number.isInteger(from) || from === pos) return;
      const [it] = state.order.splice(from, 1);
      state.order.splice(pos, 0, it);
      renderGrid(grid);
    });

    grid.append(tile);
  });
}

export async function loadOrganizer(inputId, gridId) {
  const [file] = getFiles(inputId);
  const grid = document.getElementById(gridId);
  const bytes = await readBytes(file);
  await loadPdfBytes(bytes.slice(0), file.name); // fail early (e.g. encrypted) before rendering thumbnails

  const pdf = await openPdf(bytes.slice(0), file.name);
  try {
    if (pdf.numPages > MAX_THUMB_PAGES) throw new Error(`Too many pages to organize (max ${MAX_THUMB_PAGES})`);
    const order = [];
    for (let n = 1; n <= pdf.numPages; n++) {
      setStatus(`Making thumbnails ${n}/${pdf.numPages}…`);
      const page = await pdf.getPage(n);
      const scale = 140 / page.getViewport({ scale: 1 }).width; // ~140px wide thumbnails
      const { canvas } = await renderPage(page, scale);
      canvas.className = 'thumb-img';
      order.push({ index: n - 1, thumb: canvas });
      page.cleanup();
    }
    state = { file, bytes, order };
  } finally {
    await closePdf(pdf);
  }
  renderGrid(grid);
  setStatus(`${file.name}: drag pages to reorder, ✕ to delete, then Save.`);
}

export async function saveOrganized() {
  if (!state) throw new Error('Load a PDF first');
  if (state.order.length === 0) throw new Error('You deleted every page: keep at least one');

  setStatus('Rebuilding PDF…');
  const src = await loadPdfBytes(state.bytes.slice(0), state.file.name);
  const out = await PDFDocument.create();
  const pages = await out.copyPages(src, state.order.map((o) => o.index));
  pages.forEach((p) => out.addPage(p));

  const name = `${baseName(state.file.name)}-organized.pdf`;
  download(await pdfBlob(out), name);
  setStatus(`Done: ${out.getPageCount()} pages → ${name}`);
}
