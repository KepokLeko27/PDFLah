// Only wiring here: each button -> a tool function. Logic lives in src/tools/ and src/lib/.
import './style.css';
import { tool, setStatus, checkSize } from './lib/ui.js';
import { openPdf } from './lib/pdfjs.js';

// Phase 1 smoke test: open a PDF with pdf.js and show its page count.
tool('info-btn', async () => {
  const file = document.getElementById('info-file').files[0];
  checkSize(file);
  setStatus(`Reading ${file.name}…`);
  const pdf = await openPdf(new Uint8Array(await file.arrayBuffer()));
  try {
    setStatus(`${file.name}: ${pdf.numPages} page(s)`);
  } finally {
    await pdf.destroy(); // free the worker's memory
  }
});
