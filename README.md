# LocalPDF Suite

A PDF converter and editor that runs **100% in your browser**.

**Your files never leave your device.** There is no backend, no upload, no storage server, no analytics and no CDN.
The site is plain static files. Every tool reads your file in the page, processes it with JavaScript or WebAssembly,
and saves the result with a normal browser download.

## Tools

| Tool | What it does |
| --- | --- |
| Merge PDFs | Combine 2+ PDFs; reorder them with ↑ ↓ before merging |
| JPG / PNG → PDF | One page per image, page size = image size |
| PDF → JPG (ZIP) | Every page rendered at 2× and zipped as `page-1.jpg`, `page-2.jpg`, … |
| Split PDF | Every page as its own PDF, zipped |
| Rotate PDF | Rotate all pages 90° / 180° / 270° clockwise |
| Delete / reorder pages | Thumbnails: drag (or ◀ ▶) to reorder, ✕ to delete |
| Edit PDF | Add text, draw / sign, Cover box, delete objects, per-page edits |
| Office → PDF | DOCX / XLSX / PPTX (and DOC, XLS, PPT, ODT, ODS, ODP) to PDF with LibreOffice WASM |
| PDF → DOCX | Experimental, text only (see limits) |

### Editor: two save buttons

- **Download (keeps text selectable)**: your edits are placed on top of the original page as an image.
  ⚠ A Cover box only *hides* content. The text underneath can still be selected and copied.
- **Flatten & Download (secure)**: edited pages are turned into images, so covered text is really gone.
  The app re-opens the result and checks that the flattened pages contain no extractable text before downloading.
  Unedited pages are copied unchanged.

## Run it

Requires Node.js 20+.

```bash
npm ci            # install exact versions from package-lock.json
npm run dev       # http://localhost:5173 (copies runtime files into public/ first)
```

Production build:

```bash
npm run build     # output in dist/
npm run preview   # serves dist/ with the same headers + CSP as production (vercel.json)
```

`npm run copy-assets` (also `npm run copy-wasm`) copies pdf.js fonts/cmaps/wasm and the LibreOffice engine
from `node_modules` into `public/`. It runs automatically before `dev` and `build`. Those copied files are gitignored.

## Limits

- **Max 100 MB per file.** Very large documents can still use a lot of memory, because everything happens in your tab.
- **Rendered pages are capped at 16 megapixels**, so a malicious "kilometre-wide" page can't crash the tab
  (huge pages are rendered at a lower resolution instead).
- **Password-protected PDFs are not supported.** You get a clear error message.
- **Page organizer:** max 500 pages (thumbnails use memory).
- **Office conversion:** the first use downloads a **~240 MB** engine (you're asked first). It's cached after that.
  Fonts are limited to what the engine ships with (Latin, Arabic, Hebrew, …), so CJK documents may show substitute fonts.
- **PDF → DOCX is text only.** LibreOffice can't save a PDF as Word directly, so the app extracts the text with pdf.js
  (one paragraph per line, one Word page per PDF page) and converts that. Layout, images and fonts are not kept,
  and scanned PDFs (no text) give an error.
- **Flatten** turns edited pages into images: the file gets bigger and text on those pages is no longer selectable.
- **Offline:** after the first visit, a service worker caches the app (and the Office engine once you've used it),
  so every tool works without internet. It only caches the app's own files, never your documents.

## Security notes

- **Threat model:** someone sends you a malicious file, or our dependencies/hosting get tampered with.
  There's no server, so there's nothing to break into on our side. The focus is malicious files, XSS, and data leaving the browser.
- User-controlled strings (filenames, error messages) are only ever shown with `textContent`, never `innerHTML`.
- All PDF parsing goes through `openPdf()` in `src/lib/pdfjs.js`. PDF JavaScript, XFA forms and eval-based fonts are not used.
  Images over 100 MP inside a PDF are skipped.
- File types are checked by their real contents (magic bytes), not just the extension.
- **Content-Security-Policy** (production, see `vercel.json`):
  - The page: `script-src 'self' 'wasm-unsafe-eval'`, `connect-src 'self'`, no plugins, no framing, no forms.
    Even injected code couldn't send data anywhere.
  - The LibreOffice engine workers (`/wasm/*`, `/dist/*`) also get `'unsafe-eval'`, because the engine is compiled
    with Emscripten embind, which generates JavaScript functions at runtime. This is limited to those worker scripts,
    which have no access to the page.
- `Cross-Origin-Opener-Policy` / `Cross-Origin-Embedder-Policy` are required by the Office engine (SharedArrayBuffer).
- Deploy with `npm ci` (lockfile) and run `npm audit` before releases.

## Deploy (Vercel)

GitHub Pages can't set the COOP/COEP headers, so this project targets Vercel (`vercel.json` holds the headers,
`npm ci` install and build settings).

```bash
npm i -g vercel
vercel            # first time: log in and link the project
vercel --prod
```

⚠ **File size:** `soffice.wasm` is ~147 MB. Vercel lists a **100 MB static-file upload limit on the Hobby plan**
(1 GB on Pro). If the deploy is rejected, either use a Pro plan, or deploy without the Office tools
(everything else is small).

After deploying, open DevTools → **Console** (no CSP errors) and **Network** (no request sends file data anywhere;
every request should go to your own domain).

## Tech

Vite (vanilla JS) · [pdf-lib](https://pdf-lib.js.org) · [pdf.js](https://mozilla.github.io/pdf.js/) ·
[JSZip](https://stuk.github.io/jszip/) · [Fabric.js 7](https://fabricjs.com) ·
[@matbee/libreoffice-converter](https://www.npmjs.com/package/@matbee/libreoffice-converter) (LibreOffice WASM, MPL-2.0)
