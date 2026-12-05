// Shared UI helpers. Every tool uses these so errors and downloads behave the same everywhere.

const statusBox = document.getElementById('status');
export const MAX_MB = 100;

// Show a message to the user. Always textContent, never innerHTML:
// filenames and error messages can come from a malicious file.
export function setStatus(msg) {
  if (!statusBox) {
    console.warn('No #status element:', msg);
    return;
  }
  statusBox.style.display = 'block';
  statusBox.dataset.kind = /^Error\b/.test(msg) ? 'error' : 'info'; // errors get the inverted ink style
  statusBox.textContent = msg;
}

// Save a Blob to the user's device. Nothing is uploaded: the object URL only exists in this tab.
export function download(blob, filename) {
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = filename;
  document.body.appendChild(a); // some browsers ignore clicks on detached links
  a.click();
  a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 1000); // don't revoke instantly or the download can fail
}

// Reject empty and oversized files before we read them into memory.
export function checkSize(file) {
  if (!file) throw new Error('No file selected');
  if (file.size === 0) throw new Error(`${file.name} is empty (0 bytes)`);
  if (file.size > MAX_MB * 1024 * 1024) throw new Error(`${file.name} is over ${MAX_MB} MB`);
}

// Files from an <input type="file">, as a real array. Throws if fewer than `min` were picked.
export function getFiles(inputId, min = 1) {
  const files = [...(document.getElementById(inputId)?.files || [])];
  if (files.length < min) throw new Error(min === 1 ? 'Please choose a file first' : `Please choose at least ${min} files`);
  return files;
}

// "report.final.pdf" -> "report.final" (used to name outputs).
export function baseName(filename) {
  return filename.replace(/\.[^.]+$/, '') || 'file';
}

// Wire a button to an async tool function: disables the button while running
// and turns any thrown error into a status message instead of a silent crash.
// `after` runs once the button is re-enabled (e.g. to let a tool re-disable buttons it doesn't want active).
export function tool(btnId, fn, { after } = {}) {
  const btn = document.getElementById(btnId);
  if (!btn) throw new Error(`tool(): no button with id "${btnId}"`);
  btn.addEventListener('click', async () => {
    btn.disabled = true;
    try {
      await fn();
    } catch (e) {
      console.error(e);
      setStatus(`Error: ${e?.message || e}`);
    } finally {
      btn.disabled = false;
      after?.();
    }
  });
}
