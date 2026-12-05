// Merge PDFs: combine 2+ PDFs in the order the user chose.
import { PDFDocument } from 'pdf-lib';
import { setStatus, download, checkSize } from '../lib/ui.js';
import { loadPdf, pdfBlob } from '../lib/pdflib.js';

let files = []; // current order shown in the list

// Rebuild the reorder list. Filenames go in via textContent only (never innerHTML).
function renderList(listEl) {
  listEl.replaceChildren();
  files.forEach((file, i) => {
    const li = document.createElement('li');
    const name = document.createElement('span');
    name.className = 'name';
    name.textContent = `${i + 1}. ${file.name}`;

    const mk = (label, title, disabled, onClick) => {
      const b = document.createElement('button');
      b.type = 'button';
      b.className = 'mini';
      b.textContent = label;
      b.title = title;
      b.setAttribute('aria-label', `${title}: ${file.name}`);
      b.disabled = disabled;
      b.addEventListener('click', onClick);
      return b;
    };
    const move = (to) => () => {
      [files[i], files[to]] = [files[to], files[i]];
      renderList(listEl);
    };

    li.append(
      name,
      mk('↑', 'Move up', i === 0, move(i - 1)),
      mk('↓', 'Move down', i === files.length - 1, move(i + 1)),
      mk('✕', 'Remove', false, () => { files.splice(i, 1); renderList(listEl); }),
    );
    listEl.append(li);
  });
}

export function initMergeList(inputId, listId) {
  const input = document.getElementById(inputId);
  const listEl = document.getElementById(listId);
  input.addEventListener('change', () => {
    files = [...input.files];
    renderList(listEl);
  });
}

export async function mergePdfs() {
  if (files.length < 2) throw new Error('Please choose at least 2 PDFs to merge');
  files.forEach(checkSize); // fail fast before reading anything

  const out = await PDFDocument.create();
  for (const [i, file] of files.entries()) {
    setStatus(`Merging ${i + 1}/${files.length}: ${file.name}`);
    const src = await loadPdf(file);
    const pages = await out.copyPages(src, src.getPageIndices());
    pages.forEach((p) => out.addPage(p));
  }

  setStatus('Saving…');
  download(await pdfBlob(out), 'merged.pdf');
  setStatus(`Done: merged ${files.length} files (${out.getPageCount()} pages) into merged.pdf`);
}
