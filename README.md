# PDFLah!

A PDF converter and editor that runs **100% in your browser**.

**Your files never leave your device.** There is no backend, no upload, no storage server, no analytics and no CDN.
The site is plain static files. Every tool reads your file in the page, processes it with JavaScript or WebAssembly,
and saves the result with a normal browser download.

## Tools

| Tool | What it does |
| --- | --- |
| Merge PDFs | Combine 2+ PDFs; reorder them with ↑ ↓ before merging |
| Any file → PDF | Several files of any kind become one PDF, in the order picked: PDFs as they are; JPG, PNG, WebP, GIF, BMP, AVIF, ICO, SVG one page each; text/code files (TXT, MD, CSV, JSON, XML…) as A4 pages of selectable text. Word, Excel, PowerPoint, OpenDocument, RTF, EPUB and HTML use the Office engine *(full version)*; the lite version keeps an HTML page's text and explains the rest. Non-documents (ZIP, EXE, video) get a clear error |
| JPG / PNG → PDF | One page per image, page size = image size |
| PDF → JPG (ZIP) | Every page rendered at 2× and zipped as `page-1.jpg`, `page-2.jpg`, … |
| Split PDF | Every page as its own PDF, zipped |
| Rotate PDF | Rotate all pages 90° / 180° / 270° clockwise |
| Delete / reorder pages | Thumbnails: drag (or ◀ ▶) to reorder, ✕ to delete |
| Edit PDF | Add text, draw / sign, Cover box, delete objects, per-page edits |
| PDF → Word / PowerPoint / Excel | Keeps fonts, sizes, bold/italic, colours and positions (see below). Works in both versions |
| Office → PDF / other formats *(full version)* | DOCX, XLSX, PPTX, DOC, XLS, PPT, ODT, ODS, ODP, RTF, CSV → PDF, DOCX, ODT, RTF, XLSX, ODS, CSV, PPTX, ODP or PNG, with LibreOffice WASM. You can add your own font files |

### PDF → Word / PowerPoint / Excel: how it keeps the look

Pure JavaScript, no engine download. For every piece of text, pdf.js gives the exact position, size and the
**real font name** embedded in the PDF (e.g. `ABCDEF+Cambria-Bold` → Cambria, bold). The text colour is measured
from the rendered page. The output files are written directly as Office XML:

- **Word, "Keep layout"** (default): every line is a normal paragraph (no text boxes) placed at its exact spot on the page, in its own font and size.
  Lines, shapes, table borders, images and rotated text become one picture behind the text, so the page looks the same
  and the text is still real, editable text. Best for "make it look identical".
  Tables drawn with ruling lines (forms) also become **real Word tables**, lying exactly on the drawn grid with no
  borders of their own: the PDF's text goes into its cells, and the empty cells can be clicked and filled in.
  Merged cells and a table inside another table's cell are kept. Rows keep their exact height, so text longer than
  a box is cut off rather than pushing the page out of shape.
- **Word, "Editable text"**: lines are joined into normal paragraphs that re-flow when you edit. Same fonts and spacing,
  no background picture. Best for rewriting the content.
- **PowerPoint**: one slide per page (slide size = page size), the page graphics as a picture, text in text boxes on top.
- **Excel**: one sheet per page. Text that lines up vertically (table columns) goes into the same column, numbers become
  real numbers with the same look (`1,234.50` stays `1,234.50`), IDs like `007` stay text. Fonts and colours are kept.

Checked by converting Word-made PDFs back through Microsoft Word/PowerPoint and comparing every line's position:
text lands within ~0.1 pt of the original (two-column layout, header/footer, bullets, white-on-colour text, landscape pages).

### Editor: two save buttons

- **Download (keeps text selectable)**: your edits are placed on top of the original page as an image.
  ⚠ A Cover box only *hides* content. The text underneath can still be selected and copied.
- **Flatten & Download (secure)**: edited pages are turned into images, so covered text is really gone.
  The app re-opens the result and checks that the flattened pages contain no extractable text before downloading.
  Unedited pages are copied unchanged.

## Two versions

| | Lite (hosted) | Full (local) |
| --- | --- | --- |
| PDF tools + editor | ✓ | ✓ |
| PDF → Word / PowerPoint / Excel | ✓ | ✓ |
| Office → PDF / other formats (LibreOffice WASM) | — (shows a note instead) | ✓ |
| Size | ~6 MB, no file over 3 MB | ~243 MB (engine: 141 MB + 95 MB) |
| Commands | `npm run dev` · `npm run build` · `npm run preview` | `npm run dev:full` · `npm run build:full` · `npm run preview:full` |
| Output folder | `dist/` | `dist-full/` |

The switch is the env variable **`VITE_ENABLE_OFFICE`**. The `:full` scripts use Vite's `full` mode,
which loads it as `true` from `.env.full`. When it isn't `"true"`:
- the Office card is removed from the page and a short note is shown instead,
- `src/tools/office.js` isn't bundled (it's loaded with a dynamic `import()` behind the flag),
- the LibreOffice files are not served or copied. They live in `office-assets/` (not `public/`) and only get
  copied into the build by the `office-assets` plugin in `vite.config.js` when the flag is on.

## Run it

Requires Node.js 20+.

```bash
npm ci                 # install exact versions from package-lock.json
```

**Lite version** (what gets deployed):

```bash
npm run dev            # http://localhost:5173
npm run build          # -> dist/, then lists the largest files and fails if any is over 100 MB
npm run preview        # serves dist/ with the production headers + CSP from vercel.json
```

**Full local version, with Office tools:**

```bash
npm run dev:full       # http://localhost:5173 with Office tools (first copies the engine into office-assets/)
npm run build:full     # -> dist-full/
npm run preview:full   # serves dist-full/ with the production headers (needed for the engine)
```

`npm run copy-assets` copies pdf.js fonts/cmaps/wasm into `public/` (runs automatically before `dev`/`build`).
`npm run copy-wasm` does that plus the LibreOffice engine into `office-assets/` (runs automatically for the `:full` scripts).
All copied files are gitignored.

## Tests

Browser tests drive a real Chrome/Edge (via `playwright-core`) against a production build served with the
production headers and CSP. Set `CHROME_PATH` if your browser isn't found automatically.

```bash
npm test               # quick logic tests, then build lite + run e2e and offline tests
npm run test:full      # build full + run e2e, office and offline tests (first Office run takes a while)
node tests/run.mjs --no-build          # test the existing dist/ without rebuilding (add --full for dist-full/)
```

| File | What it checks |
| --- | --- |
| `tests/tables.test.mjs` | Quick logic tests (Node's built-in runner, no build or browser) for the table finder behind PDF → Word: grids, merged cells, filled boxes that aren't tables, text into the innermost table. `node --test tests/` |
| `tests/e2e.mjs` | Every PDF tool and the editor; password-protected, 0-byte and fake (`.txt` renamed) PDFs show errors; the flatten regression (covered word not in `getTextContent()`); PDF → Word (both modes) / PowerPoint / Excel keep text, fonts, sizes, positions, page size, numbers, and escape markup-like text; ruled form tables become fillable Word tables; Any file → PDF combines PDFs, images, SVG, text and HTML and rejects binary, broken and unreadable files; a filename with HTML stays text; the right Office card/note for lite vs full; no requests to other origins; no CSP violations |
| `tests/office.mjs` | Full only: DOCX → PDF / ODT / RTF, impossible combinations refused, broken files and fake fonts rejected, an extra real font restarts the engine, the 240 MB prompt, cross-origin isolation, Any file → PDF with Word + HTML + PDF (the HTML's script and outside picture never load), two conversions at once queue up |
| `tests/offline.mjs` | Service worker: reloads with the network off and runs merge, PDF → JPG, editor flatten, PDF → Word / Excel (and Office in full) |
| `tests/fixtures/` | Small test files. `node tests/make-fixtures.mjs` regenerates most of them |
| `tests/run.mjs` | Builds, starts `vite preview` with the production headers, runs the suites |

## Limits

- **Max 100 MB per file.** Very large documents can still use a lot of memory, because everything happens in your tab.
- **Rendered pages are capped at 16 megapixels**, so a malicious "kilometre-wide" page can't crash the tab
  (huge pages are rendered at a lower resolution instead).
- **Password-protected PDFs are not supported.** You get a clear error message.
- **Page organizer:** max 500 pages (thumbnails use memory).
- **Office conversion (full version only):** the first use downloads a **~240 MB** engine (you're asked first). It's cached after that.
  The hosted lite version shows a note instead: use the local full version, or free desktop LibreOffice.
  The engine ships metric-compatible fonts (Carlito = Calibri, Caladea = Cambria, Liberation = Arial/Times/Courier, …),
  so line breaks match. For the exact look (or CJK), add the real font files in "Extra fonts" (on Windows they're in
  `C:\Windows\Fonts`). They stay in your browser like everything else.
- **PDF → Word / PowerPoint / Excel:**
  - The output names the original fonts. They show correctly where those fonts are installed (Windows/Office fonts
    like Calibri, Cambria, Arial, Segoe UI are everywhere on Windows). Elsewhere Office substitutes a similar font.
  - In "Keep layout" and PowerPoint, graphics (images, lines, table borders) are one picture per page: they look
    right but aren't editable objects. Rotated text is part of that picture.
  - Scanned PDFs have no text: Word/PowerPoint give you the page as a picture, Excel gives an error. (No OCR.)
  - Excel works best for real tables. Free-flowing pages (e.g. two text columns) become one row per line.
  - Max 300 pages per conversion.
- **Flatten** turns edited pages into images: the file gets bigger and text on those pages is no longer selectable.
- **Offline:** after the first visit, a service worker caches the whole app (every tool, listed at build time) and
  the Office engine once you've used it, so every tool works without internet. It only caches the app's own files, never your documents.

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

## Deploy the lite version (Vercel)

GitHub Pages can't set the COOP/COEP headers, so this project targets Vercel. `vercel.json` already sets
`npm ci` as the install command, `npm run build` (the **lite** build) as the build command, `dist/` as the output,
and all security headers.

The lite build stays far below Vercel Hobby's 100 MB per-file limit: `npm run build` prints the largest files
and fails if any is over 100 MB. The Office engine (`soffice.wasm` alone is ~141 MB) never ends up in `dist/`.

```bash
npm run build          # optional local check: see the size list at the end
npm i -g vercel
vercel                 # first time: log in and link the project
vercel --prod
```

Or connect the GitHub repo in the Vercel dashboard: it picks up `vercel.json` automatically.
Don't set `VITE_ENABLE_OFFICE` in Vercel's environment variables, or the build would include the engine again.

After deploying, open DevTools → **Console** (no CSP errors) and **Network** (no request sends file data anywhere;
every request should go to your own domain).

## Tech

Vite (vanilla JS) · [pdf-lib](https://pdf-lib.js.org) · [pdf.js](https://mozilla.github.io/pdf.js/) ·
[JSZip](https://stuk.github.io/jszip/) · [Fabric.js 7](https://fabricjs.com) ·
[@matbee/libreoffice-converter](https://www.npmjs.com/package/@matbee/libreoffice-converter) (LibreOffice WASM, MPL-2.0)
· [Jost](https://fontsource.org/fonts/jost) and [Karla](https://fontsource.org/fonts/karla) (SIL OFL, bundled from npm and served from the site itself)

## Design

A workshop look: putty paper, ink rules that box each tool, Jost capitals for heads and Karla for instructions.
Three flat colours each mean one tool group, everywhere they appear: **blue = Convert**, **yellow = Pages**,
**red = Edit**. All colours and fonts are tokens at the top of `src/style.css`. Text contrast is WCAG AA or better
(body 11.5:1, labels 5.9:1, light text on blue 6.7:1 and on red 5.9:1).
