> [!NOTE]
> **This entire codebase — Rust parsers, TypeScript renderers, tests, and tooling — is implemented by AI coding agents, primarily [Claude](https://claude.ai) and [Codex](https://openai.com/codex/)**, through iterative prompting. No human-written application code exists in this repository.

<details>
<summary><b>Why this project exists — a note from the author</b></summary>

<br>

OOXML's behavior is defined by a written specification (ECMA-376 / ISO-29500), and there is a clear answer to compare against: Word, Excel, and PowerPoint themselves. In principle, anyone with enough patience could have built a faithful viewer — the spec says what to implement, and the Office applications show whether you got it right.

In practice, it didn't happen. For more than a decade, no free, open-source library reached a rendering quality good enough for real use. There are a few commercial libraries with decent fidelity (and editing support), but their pricing makes them hard to adopt casually. I think the reason is simply cost: the specification is huge, and reading and implementing it faithfully takes far more effort than volunteers can afford.

Generative AI changed that. A viewer is an unusually good fit for AI-driven iterative development ("vibe coding"): there is a spec to read and a correct output to aim for, so the work comes down to interpreting the specification and refining the rendering until it matches. Limiting the scope to viewing also avoids the most serious risk an Office library can carry — corrupting a user's files.

So I'm building this library with AI coding agents, spec-first, and keeping it free to use. For some documents it already reproduces the desktop Office applications more faithfully than commercial libraries — and sometimes even the official Microsoft 365 web apps.

</details>

<p align="center">
  <img src="docs/images/icon.png" alt="office-open-xml-viewer" width="160" height="160">
</p>

# Office Open XML Viewer

[![npm version](https://img.shields.io/npm/v/@silurus/ooxml.svg)](https://www.npmjs.com/package/@silurus/ooxml)
[![npm downloads](https://img.shields.io/npm/dm/@silurus/ooxml.svg)](https://www.npmjs.com/package/@silurus/ooxml)
[![VS Code Marketplace](https://vsmarketplacebadges.dev/version/silurus.office-open-xml-viewer.svg)](https://marketplace.visualstudio.com/items?itemName=silurus.office-open-xml-viewer)
[![license](https://img.shields.io/npm/l/@silurus/ooxml.svg)](./LICENSE)

**[Live demo](https://ooxml.silurus.dev)**

A browser-based viewer for Office Open XML documents that renders to an HTML Canvas element.
The parsers are written in Rust and compiled to WebAssembly; the renderers use the Canvas 2D API.
Each format also exposes a headless engine (`DocxDocument` / `XlsxWorkbook` / `PptxPresentation`) that renders into any caller-supplied canvas, so you can compose your own UI — scroll views, thumbnail grids, master-detail panes — instead of using the built-in viewer. See the [live framework examples](https://ooxml.silurus.dev/frameworks/) for runnable React, Vue, Svelte, and Solid projects.

Optional, experimental [legacy Office add-on](https://ooxml.silurus.dev/legacy-office/) reads a supported subset of `.doc`, `.xls` and `.ppt` with the same viewers, and an optional, experimental [OpenDocument add-on](https://ooxml.silurus.dev/opendocument/) reads `.odt`, `.odp` and `.ods`.

## Project scope: read-only viewing

This project is intentionally a **read-only viewer**. Editing interfaces, mutation APIs, editable or lossless document models, saving / round-tripping, and partial editing of DOCX, XLSX, or PPTX files are out of scope. Read-only interactions such as selection, copy, search, shape IDs, hit testing, and annotation or external-tool integrations remain in scope, and editing-focused forks are welcome. See [#496](https://github.com/yukiyokotani/office-open-xml-viewer/issues/496) for the rationale.

| DOCX | XLSX | PPTX |
|:---:|:---:|:---:|
| ![docx](docs/images/docx.png) | ![xlsx](docs/images/xlsx.png) | ![pptx](docs/images/pptx.png) |

```bash
npm install @silurus/ooxml
# or
pnpm add @silurus/ooxml
```

> **Bundler note**: the Rust parsers ship as real `.wasm` asset files next to the
> JavaScript, referenced with the standard `new URL('…', import.meta.url)` form
> and fetched (streaming-compiled) at load time. Verified to work with zero
> config: **webpack 5**, **Next.js** (Turbopack, dev and build), **Vite 8**
> (dev and build), **Vite 7 production builds**, and a plain
> `<script type="module">` with no bundler at all. Three setups need extra configuration:
>
> - **Next.js server routes built with webpack** (`next build --webpack`): the
>   engine of `@silurus/ooxml/math` loads only with
>   `serverExternalPackages: ['@silurus/ooxml']` in `next.config`.
> - **Vite 7 dev server**: the dependency optimizer rewrites the asset reference
>   into its own cache path and the load fails (fixed in Vite 8). Add
>   `optimizeDeps: { exclude: ['@silurus/ooxml'] }` to your `vite.config` —
>   production builds are unaffected.
> - **esbuild / Angular CLI** (whose application builder is esbuild-based):
>   `new URL` asset references are not processed
>   ([esbuild#795](https://github.com/evanw/esbuild/issues/795)). Copy the
>   `.wasm` into your served output and point the viewer at it with the
>   `wasmUrl` load option. For Angular CLI, copy the required
>   `*_parser_bg.wasm` asset from `node_modules/@silurus/ooxml/dist` into the
>   served output and pass its public URL to the viewer. PPTX loads with `fonts`
>   then also miss the `pptx-font-demand.mjs` sidecar and fall back to loading
>   every unicode-range subset of the demanded families (same faces, more
>   downloads); serving that file beside the bundled module restores precise
>   demand.
>
> `wasmUrl` also serves the parser WASM from a CDN or any path you control:
>
> ```typescript
> new DocxViewer(canvas, { wasmUrl: 'https://cdn.example.com/docx_parser_bg.wasm' });
> ```

> **Bundle size note**: the package is ESM-only (`.mjs`). npm's *Unpacked Size*
> includes every entry and optional asset, so it is not the size of a
> format-specific application graph. See the current production measurements on
> the stable [Bundle size](https://ooxml.silurus.dev/bundle-size/) page. Import
> only the format and optional renderer entries your application needs. In main
> mode, MathJax, ChartEx, 3-D, Region Map and TIFF implementations remain outside the
> graph unless imported; the separately loaded worker asset is self-contained.

---

## Quick Start

```typescript
import { DocxViewer } from '@silurus/ooxml/docx';
import { XlsxSheetViewer, XlsxViewer, XlsxWorkbook } from '@silurus/ooxml/xlsx';
import { PptxViewer } from '@silurus/ooxml/pptx';

// DOCX — caller provides the <canvas>
const docxCanvas = document.getElementById('docx-canvas') as HTMLCanvasElement;
const docx = new DocxViewer(docxCanvas);
await docx.load('/document.docx');
docx.nextPage();

// XLSX — viewer manages its own <canvas> + tab bar
const container = document.getElementById('xlsx-container') as HTMLElement;
const xlsx = new XlsxViewer(container);
await xlsx.load('/workbook.xlsx');
xlsx.setSelection('B2:D5'); // A1 strings describe geometry; the normalized upper-left is ActiveCell

// Excel keeps Selection and ActiveCell separate. Use structured state when the
// active cell or Shift-extension anchor is not the area's upper-left cell.
xlsx.setSelection({
  areas: [{ kind: 'cells', top: 2, left: 2, bottom: 5, right: 4 }],
  activeAreaIndex: 0,
  activeCell: { row: 3, col: 3 },
  extensionAnchor: { row: 2, col: 2 },
});

// Read-only, serializable context for an AI/MCP request. Populated cells are
// bounded and detached; formulas and Viewer-formatted display text are retained.
const context = xlsx.getSelectionContext({
  maxCells: 1_000,
  maxTextCharacters: 1_048_576,
});

// XLSX active-sheet surface only — caller provides the <canvas>
const sheetCanvas = document.getElementById('xlsx-canvas') as HTMLCanvasElement;
const sheet = new XlsxSheetViewer(sheetCanvas);
await sheet.load('/workbook.xlsx');
await sheet.goToSheet(1);

// Share one parsed workbook across independently scrollable sheet canvases,
// including canvases created in same-origin popup windows.
const workbook = await XlsxWorkbook.load('/workbook.xlsx');
const firstCanvas = document.getElementById('xlsx-first-canvas') as HTMLCanvasElement;
const secondCanvas = document.getElementById('xlsx-second-canvas') as HTMLCanvasElement;
const firstSheet = XlsxSheetViewer.fromWorkbook(firstCanvas, workbook);
const secondSheet = XlsxSheetViewer.fromWorkbook(secondCanvas, workbook);
await Promise.all([
  firstSheet.goToSheet(0),
  secondSheet.goToSheet(1),
]);

// Each viewer borrows the workbook; the caller closes it after the viewers.
firstSheet.destroy();
secondSheet.destroy();
workbook.destroy();

// PPTX — caller provides the <canvas>
const pptxCanvas = document.getElementById('pptx-canvas') as HTMLCanvasElement;
const pptx = new PptxViewer(pptxCanvas);
await pptx.load('/deck.pptx');
pptx.nextSlide();
```

`XlsxSheetViewer` also offers a small delimited-text preview that reuses the
Excel-style sheet surface. It has the same source and ownership lifecycle as
XLSX loading: a string is fetched as a URL, an `ArrayBuffer` is caller-owned, a
successful reload replaces and disposes the previous source, and `destroy()`
releases the active source. There is no format auto-detection or
general-purpose tabular model, and `XlsxWorkbook` / `XlsxViewer` remain
OOXML-only. Every delimited field stays text, so leading zeroes, long
identifiers, dates, and `=...` values are displayed without type or formula
inference. This convenience covers delimiter-based text regardless of filename
extension; fixed-width PRN, DIF, and SYLK remain separate formats and are not
parsed here.

```typescript
const csvFile = document.querySelector('input[type=file]') as HTMLInputElement;
const csvBytes = await (csvFile.files?.[0] as File).arrayBuffer();
await sheet.load(csvBytes, { format: 'csv' });

// String sources are URLs, just like sheet.load('/workbook.xlsx').
await sheet.load('/export.tsv', { format: 'tsv', encoding: 'windows-1252' });

// Extensions such as .txt, .dat, and .psv do not imply one delimiter.
await sheet.load('/report.dat', { format: 'delimited-text', delimiter: '|' });
```

### Rendering equations

OMML equations (`m:oMath` / `m:oMathPara`) in `.docx`, `.pptx` and `.xlsx` are rendered with
[MathJax](https://www.mathjax.org/) + [STIX Two Math](https://github.com/stipub/stixfonts).
That engine is ~4 MB, so it is **opt-in**: import the `math` engine from the separate
`@silurus/ooxml/math` entry and pass it to the viewer. Pass it and equations render;
omit it and the engine asset is not fetched or evaluated (equations are simply skipped;
the on-demand render-worker asset retains a small loader). When you *do* pass it, the ~4 MB engine ships
as a **standalone asset file** next to the bundle rather than an inline data URL, and is
fetched **on demand — only the first time a document actually contains an equation**, so
equation-free documents never download it. It is fully self-contained: served from your own
origin, no cross-origin requests.

Accented Latin letters use STIX Two Math paths in normal, italic, bold and bold-italic
equations. Less common Cyrillic, phonetic and dingbat characters use a system-font
fallback, so their appearance can vary by platform.

```typescript
import { DocxViewer } from '@silurus/ooxml/docx';
import { math } from '@silurus/ooxml/math';

const canvas = document.getElementById('docx-canvas') as HTMLCanvasElement;
const docx = new DocxViewer(canvas, { math }); // ← equations now render
await docx.load('/paper-with-equations.docx');
```

The same `math` engine works for every viewer (`DocxViewer`, `PptxViewer`,
`XlsxViewer`) and every headless engine (`DocxDocument`, `PptxPresentation`,
`XlsxWorkbook`). You inject it **once** where you create the object — the viewer
constructor or the `.load()` options — and every render reuses it; it is never a
per-render argument. (Excel stores "Insert > Equation" as OMML inside the shared
DrawingML `<xdr:txBody>` grammar, so `XlsxViewer` renders equations embedded in
shapes / text boxes the same way.)

The DOCX and PPTX sessions of `@silurus/ooxml/node` take the same option. The engine
draws through `Path2D`, which Node does not have: make the class of your canvas package
global once, before you open a document: a DOCX session converts its equations while it
opens. `skia-canvas` and `@napi-rs/canvas` both export it, and neither installs it. Your
deployment must include the file of the engine, `mathjax-stix2.js`: if it cannot be loaded,
a DOCX with equations does not open with this option.

```javascript
import { Canvas, loadImage, Path2D } from 'skia-canvas';
import { math } from '@silurus/ooxml/math';
import { openDocxDocument } from '@silurus/ooxml/node';

Object.assign(globalThis, { Path2D });
const factory = {
  createCanvas: (width, height) => new Canvas(width, height, { gpu: false }),
  loadImage: (bytes) => loadImage(Buffer.from(bytes)),
};
const session = await openDocxDocument(bytes, { factory, math });
const canvas = await session.renderPage(0, { width: 800 });
await session.close();
```

In TypeScript, such a factory type-checks with `@napi-rs/canvas` 1.2 and with
`skia-canvas` 2.0, 3.0 and 4.0, if the bytes are passed as
`Buffer.from(bytes as Uint8Array)`.

The project tests with `skia-canvas` 4. A factory of version 2 still works, but version 4
measures and draws text and effects as a browser does where version 2 does not. Text that
Word sets without kerning is drawn without it, marks in Japanese lines close up by their
ink, and glows, shadows of shapes and soft edges have their full width instead of half of
it (measured on Linux). Lines can therefore break elsewhere. To move from version 2:

- Install `skia-canvas@4`. Its dependencies need Node.js 20 or later.
- It takes its binary from an optional package `@skia-canvas/<platform>` and runs no
  install script. Do not install with `--omit=optional` or `--no-optional`, and remove
  `skia-canvas` from the build scripts you allow (`allowBuilds` or
  `onlyBuiltDependencies` in pnpm).
- Renew images that your tests compare to the pixel: almost every page with text changes.

Keep `gpu: false` with `skia-canvas` 4. Where there is a GPU, as on every Mac, version 4
draws on it by default, with four samples per pixel. Lines thinner than a quarter of a
pixel can then disappear, and with them the whole glow of a thin line, also from a PDF.
The CPU draws them, and its pixels do not depend on the GPU of the machine. Leave
the option out for another canvas package or an older version.

Without `math`, equations are not drawn and the engine is not loaded, as in the browser.
With `math` but without a global `Path2D`, nothing fails: the place of an equation stays
blank on a DOCX page, and a PPTX slide shows the authored preview of the equation or a
placeholder. `renderSlideNode`
also takes `math`. The XLSX session has no such option: its PDF files leave equations out.

Of the opt-in modules, Node sessions take only `math` and the companion sources for
legacy and OpenDocument files. They have no `threeD`, `regionMap`, `chartEx`, `tiff` or
`fonts` option: 3-D charts are drawn as their 2-D family, ChartEx charts, Region Maps and
TIFF pictures show their placeholder, and text uses the fonts that your canvas package
knows.

### PDF files in Node

With `skia-canvas` 4, the sessions of `@silurus/ooxml/node` write PDF files whose text can
be selected and searched and whose pages have the exact size of the document:

```javascript
import { Canvas, loadImage } from 'skia-canvas';
import {
  openDocxDocument, openPptxPresentation, openXlsxWorkbook,
} from '@silurus/ooxml/node';

const factory = {
  createCanvas: (width, height) => new Canvas(width, height, { gpu: false }),
  loadImage: (bytes) => loadImage(Buffer.from(bytes)),
};
const document = await openDocxDocument(docxBytes, { factory });
const report = await document.toPdf(); // or { pages: [0, 2] }
await document.close();

const presentation = await openPptxPresentation(pptxBytes);
const handout = await presentation.toPdf({ factory }); // or { factory, slides: [0, 2] }

const workbook = await openXlsxWorkbook(xlsxBytes, { factory });
const printed = await workbook.toPdf(); // or { sheets: [0], pages: [0, 2], maxPages: 100 }
await workbook.close();
```

All return a `Uint8Array`, or reject without a partial file. `pages`, `slides` and `sheets`
are zero-based and ascending. Hidden slides and sheets are left out unless you list them. A PPTX session
reads its slides once, so `toPdf()` closes it: open a second session to draw the same deck
as PNG. All take a `signal` to stop between two pages. DOC, PPT, ODT and ODP files work
through their companion sources. XLS and ODS files are an error.

A workbook is divided into pages by its own print settings: paper, margins, scale or fit,
page breaks, print area, repeated titles, grid lines, headers and footers. Column widths and
page breaks depend on the fonts that your canvas package knows, so a sheet can take another
number of pages than in Excel. Rows that state no height get the lines of those fonts, and
Excel makes them higher with some fonts.

- **Pages:** `pages` counts all pages that the chosen sheets print. Page numbers in headers
  and footers stay those of the whole print.
- **Limits:** more than `maxPages` pages (1,000 if absent) are an error before any page is
  drawn. A page full of cells takes about 1.9 MB of memory until the file is written: a few
  dense sheets took 1.4 to 2.2 GB at about 1,000 pages. Set a lower `maxPages` on a server that
  takes files from others. The worksheet limits of the session, such as 250,000 cells, hold
  for each sheet.
- **Headers and footers:** date and time are the UTC moment of the export, as `2027-01-31`
  and `14:05`. File name and path print as nothing. A text longer than 32,767 characters
  is cut.
- **Left out:** chart sheets, row and column headings, cell comments, equations in shapes,
  and the settings for black and white and for drafts. Charts print as the session
  draws them: 3-D charts flat, ChartEx charts and Region Maps as their placeholder.

For all three formats:

- **Memory:** every page is kept until the file is written, so memory grows with the
  number of pages. 0.7 to 1.2 GB was measured at about 150 pages of text and slides. Write
  a long document in several files with `pages`.
- **Equations** in DOCX and PPTX need the `math` option and the global `Path2D` shown above. They are shapes,
  so their text cannot be selected.
- **Shadows, blurs and vertical gradient text** are bitmaps of 72 pixels per inch. EMF and WMF
  pictures are bitmaps too.
- **Pictures:** an ordinary JPEG goes into the file as it is. Other pictures stay lossless,
  and so does a JPEG with an EXIF rotation, CMYK colours or added transparency. That keeps
  screenshots sharp and small but makes photos large: 20 photos of 1600 x 1200 pixels saved as
  PNG gave a file of 106 MB.
- **Thin lines in PPTX** have a least width: 0.5 pt for outlines and table borders, 1 pt for
  underlines and strikethroughs without a width of their own.
- **Arabic and other right-to-left text** can be copied in another word order.
- **Warped WordArt** in PPTX is drawn in narrow strips, so its letters can be copied several
  times. With a gradient or transparent fill it is a bitmap without text.
- There are no links, bookmarks, tags or document properties, and the files are not PDF/A.

### Experimental legacy DOC, XLS, and PPT sources

Legacy binary Office files can be read directly into the ordinary document,
workbook and presentation models through the experimental
`@silurus/ooxml-legacy-office` add-on. Its readers are separate opt-in entries,
one per format, passed in like the other opt-in modules (`{ legacyDoc }`,
`{ legacyXls }` or `{ legacyPpt }`). Install matching versions of both packages:

```sh
npm i @silurus/ooxml @silurus/ooxml-legacy-office
```

Each entry exports a reader for the matching loader or viewer:

```typescript
import { DocxViewer } from '@silurus/ooxml/docx';
import { legacyDoc } from '@silurus/ooxml-legacy-office/doc';

const canvas = document.querySelector('canvas') as HTMLCanvasElement;
const viewer = new DocxViewer(canvas, { legacyDoc });
await viewer.load(docOrDocxBytes);
```

`legacyXls` (`@silurus/ooxml-legacy-office/xls`) and `legacyPpt`
(`@silurus/ooxml-legacy-office/ppt`) work the same way for XLSX and PPTX; for
custom asset URLs create the reader with `createLegacyDoc({ wasmUrl, moduleUrl
})` (likewise `createLegacyXls` and `createLegacyPpt`). A reader claims only
its own binary family; every other input takes the unchanged OOXML path, and
without a source a legacy file still rejects with the typed
`legacy-binary-format` error. Importing a reader fetches nothing: its
self-contained source module and WASM load in the parser worker (or in Node)
only when a claimed file is opened, and no OOXML package is generated. The
readers are experimental and read a subset. Content without a model equivalent
is mostly left out or approximated; damaged files, and some structures of DOC
and XLS files, reject with `OoxmlError.code === 'unsupported-content'`
(`details.format` names the source format); offer conversion for that code. The
readers do not execute macros, fields, formulas, actions or embedded objects.
Resource limits, encryption and parser crashes stay distinct from
`unsupported-content`; some native reader budgets surface as untyped errors.
The package versions must match exactly; upgrade both together. No migration is
required without the add-on. See the [legacy Office
guide](https://ooxml.silurus.dev/legacy-office/) for viewer and Node examples,
and [Experimental legacy Office sources](docs/legacy-office-conversion.md) for
the full support boundaries.

### Experimental OpenDocument sources

OpenDocument files are read directly into the same models through the
experimental `@silurus/ooxml-opendocument` add-on, one opt-in entry per format:
`@silurus/ooxml-opendocument/odt` for `.odt` / `.ott` with the DOCX viewers and
loaders, `@silurus/ooxml-opendocument/odp` for `.odp` / `.otp` with the PPTX
ones, and `@silurus/ooxml-opendocument/ods` for `.ods` / `.ots` with the XLSX
viewers and loaders. Install matching versions of both packages:

```sh
npm i @silurus/ooxml @silurus/ooxml-opendocument
```

```typescript
import { DocxViewer } from '@silurus/ooxml/docx';
import { XlsxViewer } from '@silurus/ooxml/xlsx';
import { odt } from '@silurus/ooxml-opendocument/odt';
import { ods } from '@silurus/ooxml-opendocument/ods';

const canvas = document.querySelector('canvas') as HTMLCanvasElement;
const viewer = new DocxViewer(canvas, { odt });
await viewer.load(odtOrDocxBytes);

const container = document.getElementById('viewer') as HTMLElement;
const sheets = new XlsxViewer(container, { ods });
await sheets.load(odsOrXlsxBytes);
```

The `odp` entry is passed the same way (`new PptxViewer(canvas, { odp })`).
Like the legacy readers, importing an entry fetches nothing, custom asset URLs
go through `createOdt` / `createOdp` / `createOds({ wasmUrl, moduleUrl })`,
and the package versions must match exactly. See
[Experimental OpenDocument sources](docs/opendocument.md) for the supported
content and deployment notes.

### Optional rendering modules

Classic DrawingML 2-D chart families are included in every format entry.
Microsoft ChartEx, model-space 3-D charts and offline country-level Region Maps
are separate entries. TIFF decoding is also a separate entry shared by DOCX,
XLSX and PPTX. Inject the modules once in the same load options object as
`math`; omitting one keeps its main-mode implementation out of the ordinary
format graph. Without `chartEx`, ChartEx families show the standard
unsupported-chart placeholder. Without `threeD`, 3-D chart groups
fall back to their canonical 2-D family. Without `regionMap`, Region Maps show
the standard unsupported-chart placeholder. Without `tiff`, recognized TIFF
images show an unavailable-image placeholder. The code-size boundary applies to
the default main-mode application graph. The separately loaded render-worker
asset stays self-contained for broad bundler compatibility and therefore
contains its built-in optional renderer implementations.

```typescript
import { XlsxViewer } from '@silurus/ooxml/xlsx';
import { threeD } from '@silurus/ooxml/three-d';
import { regionMap } from '@silurus/ooxml/region-map';
import { chartEx } from '@silurus/ooxml/chart-ex';
import { tiff } from '@silurus/ooxml/tiff';

const container = document.getElementById('xlsx-container') as HTMLElement;
const workbookViewer = new XlsxViewer(container, {
  threeD,
  regionMap,
  chartEx,
  tiff,
  mode: 'worker',
});
await workbookViewer.load('/workbook-with-advanced-charts.xlsx');
```

The Region Map renderer is deterministic and network-free. It uses a pinned
Natural Earth country dataset, supports authored world projections and
two/three-stop value ramps, and fails closed for cached identities or
sub-country/view-specific layouts that the bounded offline model cannot yet
represent safely.

The bounded TIFF 6.0 codec decodes the first IFD/page of stripped, top-left
images in the bilevel, 8-bit grayscale, RGB, RGBA and process-CMYK classes,
uncompressed, PackBits- or LZW-compressed (8-bit LZW optionally with the
horizontal differencing predictor), plus 1-bit CCITT Group 4. Unsupported or
malformed first-page classes fail with `TiffDecodeError` in DOCX and PPTX; XLSX
shows the unavailable-image placeholder for that picture. It is not a
general-purpose TIFF library, but as a small
by-product the same `tiff.render()` method can provide a simple preview of a
supported standalone TIFF file. Its optional `TiffRenderOptions` argument can
request a bounded display-sized bitmap; the Office viewers supply those targets
automatically for layout-backed image paints. Try Yours and the VS Code extension enable
every first-party optional module; library applications can choose only the entries they need.
See [Production decisions](https://ooxml.silurus.dev/production/) for the full
module list and [Bundle size](https://ooxml.silurus.dev/bundle-size/) for current
measurements.

### Stand-alone EMF and WMF pictures

Documents draw their EMF and WMF pictures without an extra import. As a small
by-product, `@silurus/ooxml/metafile` renders a stand-alone EMF or WMF file to a
bitmap. It is not a viewer option.

```typescript
import { metafile } from '@silurus/ooxml/metafile';

const bitmap = await metafile.render(bytes, { targetWidthPx: 800 });
```

With one of `targetWidthPx` and `targetHeightPx` the bitmap keeps the aspect
ratio of the size the file states, and without either it has that size at 96
pixels per inch. A target size that is not a positive finite number rejects with a
`RangeError`. Very large sizes are reduced in proportion. The result is `null`
when the bytes are not an EMF or WMF, whatever the target size, or when the picture
draws nothing. A picture whose records exceed a processing limit, for example on
clip work, rejects with an `OoxmlDecodedImageLimitError`; test for it with
`isOoxmlDecodedImageLimitError(error)`, imported from the same entry. `render()` also
rejects where there is no canvas; in Node, call `installOffscreenCanvasShim` and
`installImageBitmapShim` from `@silurus/ooxml/node` first. In Node the result is a
canvas of the package behind the shims, and its `close()` frees nothing.
The entry exports the types `MetafileRenderer`, for `metafile` itself, and
`MetafileRenderOptions`, for the target size.

### Off-main-thread rendering

By default the headless engines parse in a worker but render on the main thread.
Pass `mode: 'worker'` to `.load()` to normally parse **and** render inside a Web
Worker — the main thread presents the returned `ImageBitmap` via a
`bitmaprenderer` context, keeping it free for scrolling and input. It requires
`Worker` + `OffscreenCanvas`.

```typescript
import { PptxPresentation } from '@silurus/ooxml/pptx';

// Render entirely inside a Web Worker — the main thread only paints bitmaps.
const pres = await PptxPresentation.load('/deck.pptx', { mode: 'worker' });
const canvas = document.getElementById('pptx-canvas') as HTMLCanvasElement;
const bitmap = await pres.renderSlideToBitmap(0, { width: 960, dpr: window.devicePixelRatio });
const ctx = canvas.getContext('bitmaprenderer') as ImageBitmapRenderingContext;
ctx.transferFromImageBitmap(bitmap); // consumes the bitmap
```

The `*ToBitmap` method exists on all three engines —
`PptxPresentation.renderSlideToBitmap(slideIndex, opts)`,
`DocxDocument.renderPageToBitmap(pageIndex, opts)`, and
`XlsxWorkbook.renderViewportToBitmap(sheetIndex, viewport, opts)` (the xlsx
variant **requires** `opts.width` and `opts.height`, since a worker has no DOM
element to measure). They work in **both** modes — in main mode they render to
an internal `OffscreenCanvas` — so you can write mode-agnostic code.

Notes:

- The returned `ImageBitmap` is owned by the caller: `transferFromImageBitmap`
  consumes it, or call `bitmap.close()` when done.
- The canvas-target methods (`renderSlide(canvas)`, `renderPage(canvas)`,
  `renderViewport(canvas)`) are unavailable in worker mode — use the `*ToBitmap`
  variants instead.
- The built-in math, ChartEx, 3-D chart, Region Map and TIFF renderers work in
  both modes through the same `math`, `chartEx`, `threeD`, `regionMap` and
  `tiff` options.
  Custom renderer objects are main-realm code and therefore use the feature's
  documented fallback in `mode: 'worker'`.
- A DOCX load falls back to main mode, with a `console.warn`, when the document
  needs browser-only OpenType vertical-glyph selection or the worker cannot
  register the font probes that size lines in unavailable fonts. Read
  `document.mode` after loading to observe this fallback.
- Trade-off: worker mode keeps the main thread responsive, but each frame is
  transferred back as an `ImageBitmap`, so a single render can be marginally
  slower than `mode: 'main'`. Choose it for non-blocking UI, not raw speed.

### Continuous scroll viewers

`DocxScrollViewer` and `PptxScrollViewer` render the whole document as one
vertically-scrolling, PDF-reader-style surface instead of a single page/slide at
a time. Unlike `DocxViewer` / `PptxViewer` (which take a `<canvas>`), the scroll
viewers take a **container** `<div>` — they own the scroll host, virtualize the
page/slide list (only the visible window plus a small overscan is mounted), and
recycle canvases as you scroll.

```typescript
import { DocxScrollViewer } from '@silurus/ooxml/docx';

const container = document.getElementById('docx-scroll') as HTMLElement;
const viewer = new DocxScrollViewer(container);
await viewer.load('/document.docx');
// viewer.scrollToPage(3);
// viewer.pageCount, viewer.topVisiblePage
```

```typescript
import { PptxScrollViewer } from '@silurus/ooxml/pptx';

const container = document.getElementById('pptx-scroll') as HTMLElement;
const viewer = new PptxScrollViewer(container);
await viewer.load('/deck.pptx');
// viewer.scrollToSlide(2);
// viewer.slideCount, viewer.topVisibleSlide
```

The container must have a bounded height (e.g. `height: 100vh` or a flex child)
so the viewer can size its scroll host to it. Base zoom fits the widest available
DOCX page, or the PPTX slide width, to the container and re-fits on resize. A
progressively loaded DOCX re-fits if a wider page appears; a `0`-width container
defers layout until it has width. Call `destroy()` to tear down (a self-loaded
engine is destroyed with it; a borrowed one is not — see below).

Pass `refitOnResize: false` when the viewport must not determine the document's
physical display size. An explicit pre-load `setScale(1)` then keeps the same
authored font size at roughly the same on-screen size for portrait pages,
landscape pages, and slides; users can still zoom or call `fitWidth()` /
`fitPage()` explicitly.

**Desk appearance.** The viewer paints each page/slide on its own white canvas
with a soft drop shadow, over a transparent "desk". Style the desk and the sheet
gaps without any wrapper CSS:

```typescript
const viewer = new DocxScrollViewer(container, {
  background: '#f3f4f6',            // the desk behind / between pages
  gap: 24,                          // vertical gap between pages
  paddingTop: 32,                   // desk padding above the first page
  pageShadow: '0 0 0 1px #c8ccd0',  // crisp 1px "border" look (box-shadow never shifts layout)
  // pageShadow: false,             // flat pages, no shadow
});
```

`paddingBottom`, `paddingLeft` and `paddingRight` each default to `gap`, so the
sheet sits inside a uniform desk margin; pass `0` for a flush edge.

**Zoom.** `Ctrl`/`⌘` + mouse-wheel (and trackpad pinch) zooms the surface;
bare-wheel still scrolls natively. Zoom is flicker-free — a rapid gesture shows a
CSS preview and settles into a crisp re-render when it pauses. Bounds are the
absolute scale factors `zoomMin` / `zoomMax` (default `0.1` / `4`), and
`setScale(scale)` sets it programmatically. When fitting needs a scale below
`zoomMin`, that fitted scale becomes the effective minimum so users can zoom in
and still return to the original fit. Pass `enableZoom: false` to disable.

**Text selection and find.** Pass `enableTextSelection: true` to overlay a
transparent, selectable text layer per page/slide for native copy. It works in
both `mode: 'main'` and `mode: 'worker'`; worker rendering returns the retained
text-run geometry beside each bitmap. `findText()`, `findNext()`, `findPrev()`,
and `clearFind()` search the complete document, including virtualized pages or
slides outside the mounted window. `findText()` also accepts several terms and
highlights them together, and `{ wholeWord: true }` skips hits inside a longer
word. Pass an array for terms that are navigated and cleared together; create a
session for a search that lives independently. In DOCX and PPTX a match stays
within one text: the body, a shape, a table cell, a note. A term given as `{
text, color, caseSensitive, wholeWord }` (only `text` is required) has its own
highlight colour and options, and each match names its term by `term`, the
index in the list, so one search can show different kinds of hit apart. In
XLSX, the matches of each term in a cell come from the first of the cell's
texts (the full number, then the shorter forms a narrow cell can show) that has
any. `createFindSession()` adds a further search beside these four methods: a
`FindSession` has its own `find()`, `next()`, `prev()`, `clear()` and
`dispose()`, so highlights that an application keeps do not disturb the user's
own search. All sessions are painted together, and the last match that any of
them moved to is the active one. Every session loses its matches when a
document is loaded, when a layout is published, when the display of tracked
changes changes (DOCX) and when `setHiddenSlideMode` (PPTX) or
`setHiddenSheetMode` (XLSX) enters or leaves `'skip'`, in which find leaves
hidden slides and sheets out. Set `findHighlightColors: { match, active }` on
any viewer to override the two overlay backgrounds with CSS colors; use an
alpha color when the canvas text should remain visible through the highlight.

**Selection context for AI/MCP.** Every Viewer exposes one read-only query,
`getSelectionContext()`, for handing the user's current focus to an external
assistant. The result is a detached, JSON-serializable snapshot discriminated by
`format` and `kind`; it never exposes a mutable document model or sends data over
the network. Text, run locators, and populated XLSX cells have hard resource
limits. Check `truncated` / `truncationReasons` before building a prompt.

```typescript
const docx = new DocxViewer(docxCanvas, {
  enableTextSelection: true,
  enableElementSelection: true,
  onSelectionContextChange(context) {
    // kind === 'text' or 'element': selected text or a clicked drawing
    updateAskAiButton(context);
  },
});

const pptx = new PptxViewer(pptxCanvas, {
  enableTextSelection: true,
  enableElementSelection: true,
  onSelectionContextChange(context) {
    // Text selection wins while it exists; otherwise a slide-element click
    // yields kind === 'element' with compact bounds, provenance and content.
    updateAskAiButton(context);
  },
});

const spreadsheet = new XlsxViewer(container, {
  enableElementSelection: true,
  onSelectionContextChange(context) {
    updateAskAiButton(context);
  },
  onContextMenu: async ({ originalEvent, getContext }) => {
    // Browser-menu control must happen synchronously, before the first await.
    originalEvent.preventDefault();
    const { clientX, clientY } = originalEvent;
    const context = await getContext();
    openContextMenu({ clientX, clientY, context });
  },
});
const spreadsheetContext = spreadsheet.getSelectionContext({ maxCells: 1_000 });
// kind === 'range': selection state, values and formulas.
// kind === 'element': a clicked chart, picture or shape.
```

All three formats expose the same `onSelectionContextChange(context)` handoff;
callers may instead query on demand. `enableElementSelection` is an independent,
explicit opt-in because it enables object selection and draws a non-editable outline
around the focused object; adding the callback alone never enables object
hit-testing. XLSX separately retains
`onSelectionStateChange` for canonical UI state such as ActiveCell and multiple
areas. Its context callback is frame-coalesced so drag selection does not build
one snapshot per pointer event.
`onContextMenu` is also common to every Viewer. It receives the real browser
event synchronously so the host can call `preventDefault()`, plus a clearly
asynchronous `getContext()` lookup for the right-click target. The lookup starts
on the first call and is memoized. Omitting the callback installs no listener and leaves
the native browser menu unchanged.
`DocxDocument.getElementContextAt()` and
`PptxPresentation.getElementContextAt()` provide the identical compact element
query for custom/headless page or slide surfaces in both modes.
`DocxDocument.collectPageElements()` and `PptxPresentation.collectSlideElements()`
list every element of a page or slide in paint order, overlapping ones included,
with the same context per element and `point` at the centre of its bounds. PPTX
element provenance is limited to `master | layout | slide`; editor tree indexes,
archive paths, save/round-trip handles, and mutation APIs are not included.
When switching on `kind`, retain a default branch so a future read-only focus kind
can be added without changing the transport envelope.
See the [selection-context guide](https://ooxml.silurus.dev/selection-context/) for the complete
contract, resource bounds, PPTX hit-testing semantics, and extension policy.

**Hyperlinks.** For DOCX/PPTX the link hit regions live on the text-selection
overlay, so hyperlink interaction requires `enableTextSelection: true`; when that
overlay is enabled, links are interactive by default. XLSX hit-tests cells
directly, so links are interactive by default. An external link opens in a
new tab (scheme-sanitized to `http` / `https` / `mailto` / `tel`, `noopener`),
and an internal target navigates within the document (docx bookmark, pptx slide
jump, xlsx defined name or cell reference). XLSX references may switch sheets
and then scroll the destination cell into view; a range navigates to its first
cell. Pass `onHyperlinkClick(target)` to take over the click yourself.
Pass `enableHyperlinks: false` to disable hyperlink interactivity entirely — no
hit-testing, no pointer cursor over links, no default navigation, and
`onHyperlinkClick` is never called; links still render as authored but are inert.
This applies to every viewer that supports hyperlinks (`DocxViewer`,
`DocxScrollViewer`, `PptxViewer`, `PptxScrollViewer`, `XlsxViewer`,
`XlsxSheetViewer`).

**Choose one loading mode.** For the normal one-view case, construct a Viewer and
call `viewer.load(source)`: the Viewer owns the parsed engine, may replace it on a
later load, and destroys it during teardown. For master–detail, multi-pane, or
multi-window UIs, create the Viewer from an already-loaded headless engine so
every view shares **one** parse. The two modes are mutually exclusive: on a
Viewer returned by a `from*()` factory, `load()` is unsupported, the engine's
own `mode` wins, and `destroy()` leaves the borrowed engine intact — the caller
owns its lifecycle.

| Use case | Acquisition | Engine owner |
| --- | --- | --- |
| One Viewer | `new Viewer(target)` then `viewer.load(source)` | Viewer |
| Shared parse | `Engine.load(source)` then `Viewer.fromDocument / fromPresentation / fromWorkbook(...)` | Caller |

```typescript
import { DocxDocument, DocxScrollViewer, DocxViewer } from '@silurus/ooxml/docx';

const document = await DocxDocument.load('/document.docx'); // parse once
const scroll = DocxScrollViewer.fromDocument(container, document);
const page = DocxViewer.fromDocument(canvas, document);
await page.goToPage(0);
// ...also drive a thumbnail grid or more panes from the same document.
page.destroy();
scroll.destroy();  // the borrowed document is NOT destroyed — you own it
document.destroy(); // release it yourself when every pane is gone
```

`PptxViewer` and `PptxScrollViewer` use `fromPresentation(...)`; `XlsxViewer`
and `XlsxSheetViewer` use `fromWorkbook(...)`.

Every open OOXML, ODF or legacy document holds its own WASM memory until
`destroy()`; the browser limits how many a page can hold (about 124 in
Chrome 159).

In the browser, an engine load can be cancelled with `signal` (`LoadSignalOptions`),
accepted by `DocxDocument.load`, `PptxPresentation.load` and `XlsxWorkbook.load`.
The Node sessions have a `signal` option of their own.
Aborting rejects `load()` at once with an `Error` named `AbortError` and
releases the fetch and worker the load had started; a font load the browser
cannot interrupt is released when it settles, at the latest after 15 seconds.
With a signal, `onLayoutComplete` for layout that finished while `load()` was
pending is delivered when `load()` resolves. The signal is observed until
`load()` settles; with `progressiveLayout`, that is when it resolves on the
first published pages. After that, call `destroy()`. Viewers do not take a
`signal`. A newer `viewer.load()` or `viewer.destroy()` discards the load in
progress: DOCX Viewers also stop its acquisition, while PPTX and XLSX Viewers
release the engine once its acquisition has finished.

```typescript
const controller = new AbortController();
const loading = DocxDocument.load('/document.docx', { signal: controller.signal });
controller.abort(); // e.g. the user closed the tab
await loading; // rejects with an AbortError
```

### Progressive DOCX layout

For a large DOCX file, set `progressiveLayout: true` to resolve `load()` when the
opening pages are paintable while the same paginator continues in the background.
It is available on `DocxViewer`, `DocxScrollViewer`, and `DocxDocument.load()` in
both render modes. Pair it with `mode: 'worker'` when the remaining layout and
paint work should also stay off the UI thread. Pages shown before layout
completes are provisional: page breaks may move and content can occasionally
overlap. `DocxViewer` and `DocxScrollViewer` redraw every page once layout
completes; code that calls `DocxDocument.renderPage()` directly must render its
pages again after `waitUntilLayoutComplete()`.

```typescript
import { DocxScrollViewer } from '@silurus/ooxml/docx';

const container = document.querySelector('#document') as HTMLElement;
const pager = document.querySelector('#pager') as HTMLElement;

const viewer = new DocxScrollViewer(container, {
  progressiveLayout: true,
  mode: 'worker',
  onVisiblePageChange(pageIndex, availablePages, layoutComplete) {
    pager.textContent =
      `Page ${pageIndex + 1} of ${availablePages}${layoutComplete ? '' : '…'}`;
    pager.setAttribute('aria-busy', String(!layoutComplete));
  },
});

await viewer.load('/document.docx');

// Print, export, and final-page-count UI need the converged layout.
await viewer.waitUntilLayoutComplete();
console.log('Final page count:', viewer.pageCount);
```

While `layoutComplete` is false, `pageCount` and the callback's `total` argument
mean pages available so far, not the final total. The page callbacks fire again
when that count grows, even if the visible page does not change. Await
`waitUntilLayoutComplete()` before printing, exporting, or snapshotting a final count.
See the [progressive layout guide](https://ooxml.silurus.dev/docx#progressive-layout)
and [DOCX API reference](https://ooxml.silurus.dev/api/docx).

### Progressive PPTX layout

PPTX exposes the same progressive lifecycle on `PptxViewer`,
`PptxScrollViewer`, and `PptxPresentation.load()`:

```typescript
import { PptxScrollViewer } from '@silurus/ooxml/pptx';

const viewer = new PptxScrollViewer(container, {
  progressiveLayout: true,
  mode: 'worker',
  onVisibleSlideChange(slideIndex, slideCount, layoutComplete) {
    pager.textContent = `Slide ${slideIndex + 1} of ${slideCount}`;
    pager.setAttribute('aria-busy', String(!layoutComplete));
  },
});

await viewer.load('/presentation.pptx');
await viewer.waitUntilLayoutComplete();
```

Unlike DOCX pagination, a PPTX bootstrap already provides the final slide list
and uniform dimensions. `slideCount` and the ScrollViewer's scroll extent are
therefore stable from first paint; `availableSlideCount` grows as the paintable
opening prefix is prepared. Scrolling ahead shows a loading state without
changing the scrollbar length. See the [PPTX progressive layout guide](https://ooxml.silurus.dev/pptx#progressive-layout)
and [PPTX API reference](https://ooxml.silurus.dev/api/pptx).

For presentations, `enableMediaPlayback: true` makes embedded audio and video
interactive inside the real viewport plus `mediaOverscan` slides. Other mounted
slides remain static and selectable, avoiding offscreen media blobs and
animation loops.

Both viewers also expose `relayout()` (force a re-fit when the container resizes
in a way a `ResizeObserver` cannot see — e.g. a late web-font load),
`onVisiblePageChange` (fires when the top-most visible page, provisional DOCX
page count, or completion state changes), `onVisibleSlideChange` (fires when the
top-most visible slide or PPTX completion state changes; its slide count is
final from first paint), and `onError` (async per-page render failures are routed
here instead of crashing the scroll loop). The parse/render knobs from the
headless engines (`mode`, `fonts`, `cjkFallback`, `regionalFormat`, `resourceLimits`, the deprecated
`maxZipEntryBytes` alias, `math`, `dpr`) are accepted too.

### Font sources

Documents often name fonts the viewer's machine does not have. By default the
canvas falls back to installed fonts and no font is requested from any network
host. Pass `fonts`, an ordered list of sources, to supply web fonts instead. It
works the same way for every format, engine and Viewer, in main and worker
mode:

```ts
import { DocxViewer, fontFiles, googleFonts, officeFontSubstitutions } from '@silurus/ooxml/docx';

// Google Fonts, or a Google-compatible mirror via googleFonts({ baseUrl }) (stylesheet requests only;
// the mirror's redirects and the font URLs it returns decide where files load from)
new DocxViewer(canvas, { fonts: [googleFonts()] });

// Self-hosted files first, then a mirror for whatever they do not serve
new DocxViewer(canvas, {
  fonts: [
    fontFiles({ faces: [{ family: 'Carlito', url: '/fonts/Carlito-Regular.woff2' }], substitutions: officeFontSubstitutions }),
    googleFonts({ baseUrl: 'https://fonts.internal.example' }),
  ],
});
```

The factories are `googleFonts({ baseUrl?, substitutions?, additionalFamilies? })`,
`fontCssApi({ urlTemplate, … })`, `fontCss({ url })`, `fontFiles({ faces })`
and, for authenticated or private services, `fontResolver(fn)`, which runs on
the main thread (in worker mode the page also fetches the URLs it returns) and
receives the missing family names as `demand.authoredFamilies` and
`demand.fallbackFamilies`.
Every source takes `substitutions`; `fontCssApi`, `fontCss` and `fontFiles` also
take `credentials`. They are exported from `@silurus/ooxml` and from
each format entry. A `FontSource` is opaque: `fonts` accepts only values the
factories returned.

- **Chaining:** sources are consulted per family, in option order. The first
  source that has a face for the family claims it. A failed stylesheet or face
  keeps the host fallback with a `console.warn`, and no other source is tried.
- **Lazy subsets:** for every source kind, only the `unicode-range` subsets
  that intersect the painted text are fetched and loaded, and installed faces
  with the authored name are never replaced. The library fetches the font
  files itself (`fetch()`, with the source's `credentials`; `fontResolver`
  URLs from the page, in both modes), so DOCX can read each face's line
  metrics.
- **Deployment:** cross-origin font URLs need CORS. Stylesheet origins need
  `connect-src` in your CSP, and font file origins need both `connect-src`
  and `font-src` (for Google Fonts: `connect-src https://fonts.googleapis.com
  https://fonts.gstatic.com` and `font-src https://fonts.gstatic.com`). Optionally
  add `<link rel="preconnect" href="https://fonts.gstatic.com" crossorigin>` for
  Google Fonts. A factory input beyond a fixed limit throws
  `OoxmlError('font-source-limit')`; a limit reached while loading fails only
  the families concerned, with a `console.warn`.

`useGoogleFonts` is removed from the option types in 0.91 and ignored at run
time: a value that is still passed prints a
warning once per JavaScript realm and loads no web fonts (no error); `fonts`
always wins. In 0.90 it was an alias of `fonts: [googleFonts()]`. See the
[0.90 migration guide](docs/migration-0.90.md) for every source kind, the
resolver contract, CSP and CORS requirements, and the limits.

### Regional number and date formats

Set `regionalFormat: 'de-DE'` on a document load or viewer to use German
decimal and grouping separators and the German short date. The option also
selects names in untagged date codes. It applies to spreadsheet cells
(including CSV, TSV and ODS), charts in XLSX, DOCX and PPTX, and Node rendering.

The default, `'auto'`, snapshots the first valid tag in `navigator.languages`,
then `navigator.language`, then the default locale reported by
`Intl.DateTimeFormat`. Browser language preferences approximate the reader’s
OS regional settings. The page’s HTML language describes its content and
guides CJK font fallback. Explicit tags use BCP 47 and invalid values throw
`TypeError` at load.

The option does not choose a currency. A built-in currency format (5 to 8, 42
and 44) whose code is missing in the file is shown with `$`.

### CJK fallback region

All document engines and viewers accept `cjkFallback: 'auto' | 'sc' | 'tc' | 'hk' | 'jp' | 'kr'`.
The same Unicode Han character can have different regional glyph shapes. This
option chooses which regional fallback family is tried first when Han text
reaches font fallback and the document has not already identified a region. It
does not replace the document's requested font.

```ts
const viewer = new DocxViewer(canvas, { cjkFallback: 'sc' });
```

Omitting the option is equivalent to `'auto'`: at load time, resolve the first
usable CJK language from `<html lang>`, then `navigator.languages` in order,
then `navigator.language`. If none is available, use `'jp'`. For Chinese,
explicit Hans/Hant maps to SC/TC and takes precedence over region; without an
explicit script, HK/MO maps to HK and TW maps to TC. Bare `zh` maps to SC.
Japanese and Korean map to JP and KR.
The resolved preference is shared with workers and remains fixed for that load.

The requested font remains first. Recognized regional CJK font names, an East
Asian run language where the format provides one, and unambiguous Kana or
Hangul can determine the region before `cjkFallback` is consulted. Text without
Han keeps its existing font route. For example, `cjkFallback: 'sc'` selects SC
for otherwise unqualified Han text, but a Meiryo run or text containing Kana
continues to select JP.

No migration is required. Set an explicit region when the fallback choice must
not depend on the browser locale, server, or Node host. This makes the regional
choice deterministic; it does not by itself guarantee pixel-identical output
across machines because the available fonts still matter. `cjkFallback` does
not download fonts. Configure [`fonts`](#font-sources) (for example
`fonts: [googleFonts()]` or self-hosted files) when the same fallback faces must
be available everywhere.

HK retains the existing sans-only webfont support. This option covers document
text, spreadsheet cells/shapes, and slide text; embedded chart and equation
renderers retain their own font policies. XLSX automatic script inference uses
the shared-string table; inline cell strings and shape text do not contribute
to that workbook-level inference.

### Markdown export

Every headless engine can produce a best-effort, text-focused GitHub-flavoured
markdown projection for LLM ingestion, full-text search, or diffing. Explicit
headings, lists, and tables are preserved where available, but visual layout,
fonts, positioning, and inferred relationships between shapes are intentionally
dropped. Treat the result as full-text extraction, not an authoritative semantic
or reading-order representation.

Review comments are kept out of the document body and collected in a final
`## Review comments` appendix. Comment text is quoted, replies use nested quotes,
and only reliable locations (such as a slide number or worksheet cell) are
reported. Speaker notes remain separate from review comments.

The projection is compiled into each format's existing parser WASM; there is no
separate markdown WASM to load. `toMarkdown()` works in both `mode: 'main'` and
`mode: 'worker'` (it runs off the archive opened at `load()`):

```typescript
import { DocxDocument } from '@silurus/ooxml/docx';

const doc = await DocxDocument.load('/document.docx');
const md = await doc.toMarkdown();
```

`PptxPresentation.toMarkdown()` (title slides → `#` headings, body → nested
bullets, speaker notes kept with their slide) and `XlsxWorkbook.toMarkdown()`
(each sheet → a `## SheetName` pipe table) are the twins.

The repository also contains a low-level adapter and CLI for workspace tooling.
They are internal implementation utilities, not separately published packages;
installed applications should use the format model's `toMarkdown()` method.

---

<details>
<summary><strong>Architecture diagram</strong></summary>

```mermaid
flowchart TB
    subgraph build["🦀  Build-time  (Rust → WebAssembly)"]
        direction LR
        docx_rs["packages/docx/parser/src/lib.rs"]
        xlsx_rs["packages/xlsx/parser/src/lib.rs"]
        pptx_rs["packages/pptx/parser/src/lib.rs"]
        docx_rs -- wasm-pack --> docx_wasm["docx_parser.wasm"]
        xlsx_rs -- wasm-pack --> xlsx_wasm["xlsx_parser.wasm"]
        pptx_rs -- wasm-pack --> pptx_wasm["pptx_parser.wasm"]
    end

    subgraph browser["🌐  Runtime  (Browser)"]
        VIEWER["DOCX / XLSX / PPTX Viewer"] --> ENGINE["format headless engine"]
        ENGINE -->|mode: main| PARSE["parser worker\n〈WASM parse〉"]
        PARSE --> MODEL["validated document model"]
        MODEL --> MAIN["layout + Canvas paint\n〈main thread〉"]
        ENGINE -->|mode: worker| RENDER_WORKER["render-worker.ts\n〈WASM parse + layout + paint〉"]
        RENDER_WORKER --> BITMAP["ImageBitmap"]
        MAIN --> CANVAS["&lt;canvas&gt;"]
        BITMAP --> CANVAS
        CORE["@silurus/ooxml-core\nshared layout and paint primitives"]
        MAIN -. uses .-> CORE
        RENDER_WORKER -. uses .-> CORE
    end

    docx_wasm --> PARSE
    xlsx_wasm --> PARSE
    pptx_wasm --> PARSE
    docx_wasm --> RENDER_WORKER
    xlsx_wasm --> RENDER_WORKER
    pptx_wasm --> RENDER_WORKER
```

All three formats use the same public mode boundary. In the default `main` mode,
WASM parsing runs in a Worker and the validated model is laid out and painted on
the main thread. In `worker` mode, parsing, layout and Canvas paint run in a
render Worker, which returns an `ImageBitmap` for presentation. `@silurus/ooxml-core`
owns the layout, paint and type primitives shared by DOCX, XLSX and PPTX.

### Key files

| File | Role |
|------|------|
| `packages/docx/parser/src/lib.rs` | Rust WASM parser — DOCX ZIP → `Document` JSON |
| `packages/xlsx/parser/src/lib.rs` | Rust WASM parser — XLSX ZIP → `Workbook` JSON |
| `packages/pptx/parser/src/lib.rs` | Rust WASM parser — PPTX ZIP → `Presentation` JSON |
| `packages/docx/src/renderer.ts` | DOCX Canvas 2D paint from retained page geometry |
| `packages/xlsx/src/renderer.ts` | XLSX Canvas 2D viewport rendering |
| `packages/pptx/src/renderer.ts` | PPTX Canvas 2D rendering |
| `packages/*/src/worker.ts` | Main-mode parser Worker entry |
| `packages/*/src/render-worker.ts` | Worker-mode parser, layout and Canvas paint entry |
| `packages/*/src/viewer.ts` | Public Viewer API — canvas lifecycle, navigation |
| `packages/core/src/index.ts` | Cross-format primitives — chart renderer, shape helpers, `autoResize`, shared types |

</details>

---

## Framework Examples

Runnable TypeScript projects are available for
[React](https://ooxml.silurus.dev/frameworks/react/),
[Vue](https://ooxml.silurus.dev/frameworks/vue/),
[Svelte](https://ooxml.silurus.dev/frameworks/svelte/), and
[Solid](https://ooxml.silurus.dev/frameworks/solid/). Each guide embeds the
complete StackBlitz project and supports selecting a local DOCX, XLSX, or PPTX
file without uploading it.

---

## Feature Support

### Word (.docx)

| Category | Feature | Status |
|----------|---------|--------|
| **Document** | Page rendering | ✅ |
| | Page size and margins | ✅ |
| | Headers / footers (default / first / even) | ✅ |
| | Section breaks (continuous / nextPage / nextColumn / oddPage / evenPage) | ✅ |
| | Page borders (`w:pgBorders`, §17.6.10 — standard line styles, offsetFrom / display / zOrder; art borders not yet supported) | ✅ |
| | Line numbering (`w:lnNumType`, §17.6.8) | ✅ |
| | Section vertical alignment (`w:vAlign`, §17.6.22) | ✅ |
| **Text** | Paragraphs | ✅ |
| | Bold, italic, underline, strikethrough | ✅ |
| | Font family, size, color | ✅ |
| | Hyperlinks | ✅ |
| | Superscript / subscript (`w:vertAlign`) | ✅ |
| | Highlight, emphasis marks, small caps, character spacing and scaling | ✅ |
| | Text effects (`w:outline` / `w:shadow` / `w:emboss` / `w:imprint`) | ✅ |
| | Ruby annotations / furigana (`w:ruby`) | ✅ |
| **Formatting** | Paragraph alignment (left / center / right / justify / distribute — CJK `both`/`distribute` spread by inter-character pitch, §17.18.44) | ✅ |
| | Line spacing (auto / atLeast / exact) | ✅ |
| | Document grid (`w:docGrid`, §17.6.5 — line pitch + East Asian character grid / 字詰め) | ✅ |
| | Margin collapsing between paragraphs | ✅ |
| | Indents and tab stops | ✅ |
| | Line breaks beside floating objects (`w:br w:clear`, §17.3.3.1) | ✅ |
| | Multi-column section layout (`w:cols`, §17.6.4 — newspaper-flow columns; full-width floats span all columns) | ✅ |
| | Lists (bullet and numbered, multi-level `%N` markers §17.9.11) | ✅ |
| | Paragraph styles (Heading 1–9, Normal, custom) | ✅ |
| | Table style `w:pPr` cascade (§17.7.6) | ✅ |
| | Table style borders / shading / banding (`tblStylePr`, `cnfStyle`, §17.4.7) | ✅ |
| | Table of contents (TOC field) — dot leaders, right-aligned page numbers | ✅ |
| | keepNext / keepLines / widowControl | ✅ |
| | Right-to-left text — UAX#9 bidi, `w:bidi` / `w:rtl`, complex-script formatting (`w:szCs` / `w:bCs` / `rFonts@cs`, §17.3.2.26), RTL lists and indents | ✅ |
| | Japanese kinsoku line breaking (`w:kinsoku`, §17.15.1.58 — 行頭/行末禁則) | ✅ |
| | Vertical writing (縦書き — UAX#50 vertical glyph forms, 縦中横 tate-chu-yoko runs, 、。 upper-right positioning; §17.3.2 vertical text) | ✅ |
| **Elements** | Tables (with borders, fills, merges, banding, alignment) | ✅ |
| | Table auto-layout by preferred widths (`w:tblLayout` autofit, §17.4.52; min content width) | ✅ |
| | Table indent (`w:tblInd`, §17.4.50) | ✅ |
| | Right-to-left table column order (`w:bidiVisual`, §17.4.1) | ✅ |
| | Charts (embedded DrawingML `c:chart` — bar / line / area / pie / doughnut / pie-of-pie / bar-of-pie / radar / scatter / bubble / stock / surface, via the shared core chart renderer; data labels honour `dLblPos`, §21.2.2.48) | ✅ |
| | ChartEx (waterfall / histogram / Pareto / funnel / box &amp; whisker / treemap / sunburst), 3-D charts and country-level Region Maps ([optional modules](#optional-rendering-modules)) | ✅ opt-in |
| | Math equations (OMML `m:oMath` / `m:oMathPara`, rendered via MathJax — opt-in `@silurus/ooxml/math`) | ✅ |
| | Images (inline and anchored, with text wrap and adaptive display-sized decoding for oversized rasters) | ✅ |
| | TIFF images (opt-in `@silurus/ooxml/tiff`; bounded bilevel, grayscale, RGB(A) and process-CMYK, uncompressed, PackBits or LZW, plus CCITT Group 4) | ✅ |
| | SVG images (`asvg:svgBlip` MS-2016 extension — vector drawn from the embedded `.svg`, raster fallback) | ✅ |
| | Text boxes / drawing shapes (inline and anchored `wps:wsp` / `wps:txbx`, including solid, gradient, and image fills; `a:prstGeom` — 186 preset geometries via the shared engine; connector arrow heads `headEnd` / `tailEnd` (§20.1.8.3) and `prstDash` dash patterns (§20.1.8.48)). Text-box paragraphs run through the **same line-layout engine as body text**, so kinsoku 行頭/行末禁則 (§17.15.1.58–60), UAX#9 bidi (`w:bidi`, §17.3.1.6), justification (§17.18.44) and tab stops (§17.3.1.37) all apply inside a box | ✅ |
| | WMF **and EMF** metafile images (legacy vector, incl. inside text boxes) — rasterized via a built-in player: window→viewport mapping (MS-EMF map modes, world transform), pens/brushes, poly/rect/ellipse, text-out, path clipping, and embedded DIB blits | ✅ |
| | Paragraph text frames (`w:framePr`) — inherited positioning and spacing, with surrounding text wrap | ✅ |
| | Legacy VML content — positioned shapes, text boxes, image previews, horizontal rules (`o:hr`), and authored text wrapping | ✅ |
| | OLE embedded objects (`w:object` — the baked VML `v:imagedata` preview is drawn; the embedded app is not run) | ✅ |
| **Advanced** | Footnotes — numbered markers, authored separators and paragraph continuation across pages; column placement follows document compatibility settings (`w:footnoteReference` / `w:footnoteRef`, §17.11) | ✅ |
| | Endnotes — reference markers + document-end bodies, including paragraph continuation across pages (`w:endnoteReference`, §17.11) | ✅ |
| | Page-number formats (`w:pgNumType` restart / format §17.6.12, §17.18.59 — decimal, roman, letter, hex, dash, and Arabic, Hebrew, Hindi, Thai, Russian, Chinese, Japanese and Korean formats; the PAGE `\*` switches that do not depend on the language) | ✅ |
| | Page references and running headings (`PAGEREF`, computed from the page of the bookmark; `STYLEREF` in headers and footers) — where the result cannot be computed or the field is locked, the stored text is shown | ✅ |
| | Field date/time pictures (`TIME` / `DATE` field `\@` format, §17.16.5.72 / .16) | ✅ |
| | `w:snapToGrid` opt-out of the document grid (§17.3.1.32) | ✅ |
| | Track changes (§17.13.5 `w:ins` / `w:del` / `w:moveFrom` / `w:moveTo`) — the default render is the FINAL state (deletions and moved-away text hidden, deleted paragraph marks and table rows removed); the opt-in markup view (`showTrackedChanges`) draws insertions underlined and deletions struck through, text and line in the author's colour, and moves (a source and destination paired by their named move ranges) with double lines in one fixed green, plus margin change bars, and body-story revision records are available as data | ✅ |
| | Comments (§17.13.4) — opt-in margin balloons (`DocxScrollViewer` with `comments: true`): commented ranges tinted, threaded replies via `commentsExtended.xml`, resolved threads hidden, click-to-select stacking; also available as data (`doc.comments`, `doc.commentAnchorRanges()`) | ✅ |
| | Heading outline (`DocxDocument.getOutline()` — body headings with their level and page, main and worker mode; also on the Node session of `openDocxDocument`) | ✅ |
| | Markdown export (`DocxDocument.toMarkdown()` — headings, lists, tables, footnotes / comments) | ✅ |
| | Mail merge fields | ❌ Not planned |
| **Interaction** | Text selection, including table-cell text (transparent overlay, native copy) | ✅ |
| | Bounded read-only text/element context (`getSelectionContext()`, page/source locators, element selection, AI/MCP callback) | ✅ |
| | In-document find (`findText` / `findNext` / `findPrev` / `clearFind` — full-text search, all hits highlighted, each match tagged with its page) | ✅ |
| | Runtime zoom (`getScale` / `setScale` / `fitWidth` / `fitPage`) | ✅ |
| | Clickable hyperlinks (overlay hit-test, `onHyperlinkClick`; internal bookmark / anchor navigation) | ✅ |
| | Continuous scroll viewer (`DocxScrollViewer` — virtualized page list, desk background / shadow, Ctrl/⌘+wheel zoom, borrowed-engine factory) | ✅ |
| **Loading** | Password-protected files ([MS-OFFCRYPTO] Agile Encryption — `load(bytes, { password })`, decrypted client-side via WebCrypto; legacy Standard / Extensible encryption → typed `unsupported-encryption`) | ✅ |

---

### Excel (.xlsx)

| Category | Feature | Status |
|----------|---------|--------|
| **Workbook** | Multiple sheets, sheet names | ✅ |
| | Hidden sheets (`hiddenSheetMode`: `show` / `skip` / `dim`) | ✅ |
| | Sheet tab colors (`<sheetPr><tabColor>` — theme / tint / indexed / rgb) | ✅ |
| **Cells** | Text, number, boolean, error values | ✅ |
| | Formula results (cached `<v>` only; formulas, including `TODAY()` / `NOW()`, are never recalculated) | ✅ |
| | Dates (ECMA-376 date format codes) | ✅ |
| | Rich text (per-run formatting) | ✅ |
| | East-Asian furigana (`<rPh>` §18.4.6 + `<phoneticPr>` §18.4.3 — drawn when a cell opts in via `ph="1"`; row-level `<row ph>` inheritance) | ✅ |
| **Formatting** | Bold, italic, underline (`single` / `double` / `singleAccounting` / `doubleAccounting`), strikethrough | ✅ |
| | Superscript / subscript (`vertAlign`) | ✅ |
| | Font family, size, color | ✅ |
| | Cell background color (solid + gradient) | ✅ |
| | Pattern fills (`gray125` / `gray0625` / `lightGray` / `mediumGray` / `darkGray` and the 12 `light*` / `dark*` directional hatches) | ✅ |
| | Borders (thin, medium, thick, hair, double, dashed, dotted, dashDotDot, …) | ✅ |
| | Diagonal borders (`diagonalUp` / `diagonalDown`, single + double) | ✅ |
| | Horizontal / vertical alignment, center across selection, text rotation, stacked text, shrink to fit | ✅ |
| | Text wrapping | ✅ |
| | Japanese kinsoku line breaking in wrapped cells (行頭/行末禁則, shared core engine) | ✅ |
| | Number formats (`0.00`, `%`, `#,##0`, currency, accounting, fractions, custom date/time) | ✅ |
| **Structure** | Merged cells | ✅ |
| | Right-to-left sheets (`sheetView rightToLeft`, §18.3.1.87 — mirrored grid, headers, selection, scroll) | ✅ |
| | Frozen panes | ✅ |
| | Row / column sizing (custom widths and heights) | ✅ |
| | Hidden rows / columns | ✅ |
| | Row / column outline grouping (`outlineLevel` / `collapsed` §18.3.1.73 / .13, `<outlinePr>` — gutter brackets, +/− collapse, numbered level buttons; view-only) | ✅ |
| | Tables (table styles with banding, header and total rows; AutoFilter arrows, display only) | ✅ |
| **Elements** | Images (`<xdr:twoCellAnchor>` / `<xdr:oneCellAnchor>` / `<xdr:absoluteAnchor>`, with adaptive display-sized decoding for oversized rasters) | ✅ |
| | TIFF images (opt-in `@silurus/ooxml/tiff`; bounded bilevel, grayscale, RGB(A) and process-CMYK, uncompressed, PackBits or LZW, plus CCITT Group 4) | ✅ |
| | OLE embedded objects (`<oleObjects>` — the legacy VML `v:imagedata` preview keyed by `oleObject@shapeId` is drawn; an image-typed `objectPr` target is preferred when present, and the embedded app is not run) | ✅ |
| | SVG images (`asvg:svgBlip` MS-2016 extension — vector drawn from the embedded `.svg`, raster fallback) | ✅ |
| | Drawing shapes / text boxes (`xdr:sp`, `xdr:txBody`, connectors `xdr:cxnSp` and groups `xdr:grpSp` — 186 preset geometries via the shared engine, with `avLst` adjust handles; bullets and numbering, without picture bullets; vertical text `bodyPr@vert` — vert / vert270 / eaVert / mongolianVert / wordArtVert / wordArtVertRtl; text overflow `vertOverflow` / `horzOverflow`) | ✅ |
| | Math equations in shapes (OMML `m:oMath` / `m:oMathPara` in `xdr:txBody`, incl. `a14:m` / `mc:AlternateContent`; rendered via MathJax — opt-in `@silurus/ooxml/math`) | ✅ |
| | Charts (bar, line, area, pie, doughnut, pie-of-pie, bar-of-pie, radar, scatter / bubble, stock, surface) | ✅ |
| | ChartEx (waterfall / histogram / Pareto / funnel / box &amp; whisker / treemap / sunburst), 3-D charts and country-level Region Maps ([optional modules](#optional-rendering-modules)) | ✅ opt-in |
| | Chart markers (circle / square / diamond / triangle / x / plus / star / dot / dash, per-point `<c:dPt>` overrides; markers-only scatter series draw a marker legend key) | ✅ |
| | Chart data labels (`<c:dLbl>` per-point with CELLRANGE / VALUE / SERIESNAME / CATEGORYNAME field references, position `l`/`r`/`t`/`b`/`ctr`/`outEnd`) | ✅ |
| | Chart error bars (`<c:errBars>` X/Y direction, `cust` / `fixedVal` / `stdErr` / `stdDev` / `percentage`, dashed/styled lines) | ✅ |
| | Chart manual layout (`<c:title><c:layout>` and `<c:plotArea><c:layout>`) | ✅ |
| | Sparklines (`x14:sparklineGroup` — line / column / win-loss, with markers and high/low/first/last/negative highlights) | ✅ |
| **Advanced** | Conditional formatting (`cellIs`, `colorScale`, `dataBar`, `iconSet`, `top10`, `aboveAverage`) | ✅ |
| | Conditional-formatting formulas (`expression`, text / blanks / errors / date-occurring rules, and formula operands of `cellIs` and of scale thresholds), evaluated over the cached values of the workbook: operators, whole columns, other sheets (not in scale thresholds), defined names (with references to a table or one of its columns), element-wise arrays, and logical, lookup, criteria, statistical, rounding, date and text functions, among them `INDIRECT`, `OFFSET`, `SUBTOTAL`, `TEXT` and `XLOOKUP` (exact match). Formula rules of the Office 2010 extension are evaluated too. `TEXT` writes English day and month names and does not take `General` or the codes of another language. Not evaluated: duplicate / unique-value rules; color scales, data bars and icon sets with formula thresholds of that extension; `AGGREGATE`, `TEXTJOIN`, and trigonometric, financial, database, matrix, regression and distribution functions, `LET` / `LAMBDA`, and the functions that return lists (`FILTER`, `UNIQUE`); unions, intersections and array constants in names; areas in the R1C1 notation of `INDIRECT`; other workbooks; other sheets whose cells in the areas that the rules of a worksheet name, or in the whole sheet if `OFFSET` moves on it, together exceed what one worksheet may have (`maxCells`, `maxOwnedUtf8Bytes`), or that the limit on inflated bytes leaves no room for; an `OFFSET`, `INDIRECT` or `A1:INDEX(…)` whose size changes from cell to cell or cannot be read from the formula, as in `LARGE(INDIRECT("A"&ROW()&":C"&ROW()),1)`, except in `SUM`, `COUNT`, `COUNTA`, `AVERAGE`, `MIN`, `MAX`, `ROWS`, `COLUMNS` and as the area of `COUNTIF`; element-wise operations and pattern searches on more than 524,288 cells down to the last row that has a value; and rules whose formula needs more work than the library allows, such as an element-wise comparison with 100,000 rows made separately for each of 500 visible cells, or for which the rules of higher priority on the sheet leave no room, as after some 120 different wildcard searches over 1,000 rows. Such a rule neither formats any cell nor stops lower rules. Single cells are left out of a rule where its formula meets a text that only a locale tells to be a date, a time or an amount of money, or that `INDIRECT` takes for an area or an unknown name, and where a computed position in `INDEX` is 0 or a date function gets a blank cell, or where a count over more than 524,288 cells has a text with `*` or `?` to look for. | ⚠️ Partial |
| | Slicers (static, Office 2010 extension) | ✅ |
| | Pivot tables (the saved cells are drawn with the PivotTable style; read-only metadata is exposed. Refresh, recalculation, filtering, restructuring, and interactivity are unsupported) | ⚠️ Partial |
| | Cell comments / notes (classic `xl/commentsN.xml` + Office-365 threaded comments — red triangle indicator + author / text via the worksheet model; pointer or keyboard users can open the popup, with a polite screen-reader status) | ✅ |
| | Data validation (rules via the worksheet model; `list`-type dropdown arrow on the selected cell whose click opens a panel showing the allowed values — read-only) | ✅ |
| | Markdown export (`XlsxWorkbook.toMarkdown()` — each sheet as a `## SheetName` pipe table) | ✅ |
| **Interaction** | Cell selection (single / range / row / column / all / multiple areas; `setSelection('B2:D5')` or canonical structured state) | ✅ |
| | Excel-style row / column header highlight on selection | ✅ |
| | Shift+click to extend, Ctrl/⌘+drag to add another area, Ctrl+C to copy as TSV | ✅ |
| | Text selection inside cells (transparent overlay) | ✅ |
| | `onSelectionStateChange`, bounded range/element `getSelectionContext()` / `copySelection()`, chart/picture/shape selection, `getCellAt(x, y)` | ✅ |
| | Zoom slider (Excel-style, right of the tab bar, 10–400% with 100% centered; `showZoomSlider` option) | ✅ |
| | Ctrl/⌘ + mouse-wheel and trackpad-pinch zoom (in addition to the slider) | ✅ |
| | Runtime fit / zoom API (`fitWidth` / `fitPage` / `getScale` / `setScale`, in addition to the slider) | ✅ |
| | In-document find (`findText` / `findNext` / `findPrev` / `clearFind` — matches tagged with sheet + cell) | ✅ |
| | Clickable hyperlinks (`onHyperlinkClick`; internal defined-name / sheet-and-cell navigation, ranges use the first cell) | ✅ |
| | Drag-to-resize columns / rows by dragging header borders (`resizable` option, default on) — **view-only: changes the on-screen view only and never modifies the loaded file** | ✅ |
| | Customizable cell-selection color (`selectionColor` option, `setSelectionColor()`) | ✅ |
| **Loading** | Password-protected files ([MS-OFFCRYPTO] Agile Encryption — `load(bytes, { password })`, decrypted client-side via WebCrypto; legacy Standard / Extensible encryption → typed `unsupported-encryption`) | ✅ |

---

### PowerPoint (.pptx)

| Category | Feature | Status |
|----------|---------|--------|
| **Slides** | Slide rendering | ✅ |
| | Slide layout / master inheritance | ✅ |
| | Slide size (custom dimensions) | ✅ |
| | Slide background (solid, gradient, image) | ✅ |
| | Slide numbers | ✅ |
| | Hidden slides (`hiddenSlideMode`: `show` / `skip` / `dim`) | ✅ |
| | Speaker notes (plain text via `getNotes()`) | ✅ |
| | Markdown export (`PptxPresentation.toMarkdown()` — title slides → headings, body → nested bullets, notes / comments collated) | ✅ |
| | Animations / transitions | ❌ Not planned |
| **Element types** | Shapes (`sp`) | ✅ |
| | Pictures (`pic`, with adaptive display-sized decoding for oversized rasters) | ✅ |
| | TIFF images (opt-in `@silurus/ooxml/tiff`; bounded bilevel, grayscale, RGB(A) and process-CMYK, uncompressed, PackBits or LZW, plus CCITT Group 4) | ✅ |
| | SVG images (`asvg:svgBlip` MS-2016 extension — vector drawn from the embedded `.svg`, PNG fallback) | ✅ |
| | Groups (`grpSp`) with nested transforms | ✅ |
| | Connectors (`cxnSp`) | ✅ |
| | Tables (`tbl` in `graphicFrame`) | ✅ |
| | Charts (bar, line, area, radar) | ✅ |
| | Charts (pie, doughnut, pie-of-pie, bar-of-pie, surface) | ✅ |
| | Charts (scatter — `scatterStyle` marker / line / smooth variants) | ✅ |
| | Charts (bubble — `bubbleSize` per-point area scaling) | ✅ |
| | Charts (combinations — column, line and area groups in any order on one or two value axes, columns on two visible category axes, horizontal bars on two pairs of axes or with lines or areas over them, bars with a scatter group on secondary axes, scatter with bubble, stock with lines; other mixes show "Unsupported chart") | ✅ |
| | Chart data labels (radar charts included) and trendlines (linear, exponential, logarithmic, power and polynomial with equation and R²; moving average) | ✅ |
| | ChartEx (waterfall / histogram / Pareto / funnel / box &amp; whisker / treemap / sunburst), 3-D charts and country-level Region Maps ([optional modules](#optional-rendering-modules)) | ✅ opt-in |
| | Charts (stock — high-low-close and open-high-low-close, with high-low lines and up/down bars) | ✅ |
| | SmartArt (renders the PowerPoint-saved drawing layout `dsp:drawing`, or a staged fallback to a text list when the drawing part is missing or empty; no native diagram layout engine) | ✅ |
| | OLE embedded objects (`p:oleObj` — the baked preview `p:pic` is drawn; the embedded app is not run) | ✅ |
| | Video / audio (poster + interactive playback) | ✅ |
| | Ink / handwriting (`p:contentPart`, raster fallback) | ✅ |
| **Shape geometry** | 186 preset shapes (`prstGeom` — incl. 3D presets cube / can / bevel / frame) | ✅ |
| | Custom geometry (`custGeom`) on shapes and pictures (clipping) | ✅ |
| | Rotation and flip (flipH / flipV) | ✅ |
| **Fills** | Solid fill (`solidFill`) | ✅ |
| | Linear / radial gradient (`gradFill`) | ✅ |
| | No fill (`noFill`) | ✅ |
| | Pattern fill (`pattFill`) — all 54 presets | ✅ |
| | Image fill on shapes (`blipFill` in `sp`) | ✅ |
| **Strokes** | Solid line color and width | ✅ |
| | Dash / dot styles | ✅ |
| | Arrow heads (`headEnd` / `tailEnd`) | ✅ |
| | Compound / double lines (`<a:ln cmpd="dbl|thinThick|thickThin|tri">` — straight connectors) | ✅ |
| | Picture border (`a:ln` on `p:pic`) — drawn outside the clip silhouette, or centred on it for a picture with a bevel | ✅ |
| **Shape effects** | Drop shadow (`outerShdw`) | ✅ |
| | Glow (`glow` — radius + colour) | ✅ |
| | Inner shadow (`innerShdw`) | ✅ |
| | Soft edge (`softEdge`) | ✅ |
| | Reflection (`reflection`) | ✅ |
| | 3D camera / perspective projection (`scene3d` camera + `rot`) on pictures and shapes — projected shape text is drawn but not selectable | ✅ |
| | 3D contour edge (`sp3d` `contourW` / `contourClr`) — flat approximation | ⚠️ |
| | Bevel shading (`sp3d` `bevelT` / `bevelB`) — distance-field lip lit by `lightRig`, with the preset materials (`prstMaterial`) | ✅ |
| | 3D extrusion (`sp3d` `extrusionH` / `extrusionClr`) — swept side-wall approximation (visible only under a tilted camera) | ⚠️ |
| **Text — characters** | Bold, italic, strikethrough (incl. `dblStrike`) | ✅ |
| | Underline styles (`sng` / `dbl` / `dotted` / `dash` / `dashLong` / `dotDash` / `dotDotDash` / `wavy` / `wavyDbl` and `*Heavy` variants) | ✅ |
| | Per-run underline colour (`uFill` / `uFillTx`) | ✅ |
| | Font family, size, color | ✅ |
| | East Asian font (`rPr > a:ea` — separate typeface for CJK glyphs) | ✅ |
| | Symbol font runs (`a:sym` — e.g. Wingdings / Webdings glyphs) | ✅ |
| | Caps transform (`all` / `small`) | ✅ |
| | Letter spacing (`spc`) | ✅ |
| | Superscript / subscript | ✅ |
| | Hyperlinks (`hlinkClick` — theme `hlink` colour + auto underline) | ✅ |
| | Text shadow (`rPr > effectLst > outerShdw`) | ✅ |
| | Text outline (`rPr > a:ln`), gradient fill (`rPr > a:gradFill`) and reflection (`rPr > effectLst > reflection`) | ✅ |
| | WordArt text warps (`a:prstTxWarp`, §20.1.9.19 — all 40 presets, per-glyph envelope fit incl. Follow Path) | ✅ |
| | Text highlight / marker (`a:highlight` — §21.1.2.3.4) | ✅ |
| | Math equations (OMML `m:oMath` / `m:oMathPara`, incl. `a14:m` / `mc:AlternateContent`; STIX Two Math via MathJax — opt-in `@silurus/ooxml/math`) | ✅ |
| **Text — paragraphs** | Horizontal alignment (left / center / right / justify / distributed) | ✅ |
| | Vertical anchor (top / center / bottom) | ✅ |
| | Line spacing (`spcPct`, `spcPts`) | ✅ |
| | Space before / after paragraph | ✅ |
| | Bullet points (character, auto-numbered, and picture `a:buBlip` §21.1.2.4.2) | ✅ |
| | Tab stops | ✅ |
| | Indent / margin | ✅ |
| | Vertical text (`bodyPr@vert` — vert / vert270 / eaVert / mongolianVert / wordArtVert / wordArtVertRtl) | ✅ |
| | Right-to-left text — UAX#9 bidi engine, `pPr@rtl`, RTL bullets, `bodyPr@rtlCol` column order, `tblPr@rtl` tables | ✅ |
| **Text — body** | Text padding (insets) | ✅ |
| | normAutoFit (shrink to fit) | ✅ |
| | spAutoFit (expand box; suppresses wrap when text fits in one line) | ✅ |
| | Word wrap / no wrap | ✅ |
| | Japanese kinsoku line breaking (`a:pPr@eaLnBrk`, §21.1.2.2.7 — 行頭/行末禁則, shared core engine) | ✅ |
| | Multi-column text body (`numCol` / `spcCol` — each column is filled to the foot of the box before the next one starts) | ✅ |
| | Theme object defaults (`<a:objectDefaults>`) treated as new-object templates only, as PowerPoint does | ✅ |
| **Tables** | Cells, rows, columns | ✅ |
| | Table background (`a:tblBg`, beneath cell fills; optional `TableElement.background: Fill` in parsed models) | ✅ |
| | Cell merges (horizontal / vertical) | ✅ |
| | Cell borders | ✅ |
| | Cell fills (solid / gradient / pattern / image) | ✅ |
| | Cell diagonal lines (`lnTlToBr` / `lnBlToTr`) | ✅ |
| | Table theme styles (74 built-in PowerPoint presets) | ✅ |
| **Theme** | Scheme colors (dk1/lt1/accent1–6) | ✅ |
| | Font scheme (`+mj-lt`, `+mn-lt`) | ✅ |
| | lumMod / lumOff / alpha transforms | ✅ |
| **Interaction** | Text selection, including table-cell text (transparent overlay, native copy) | ✅ |
| | Bounded text/element selection context (`getSelectionContext()`, element selection, master/layout/slide provenance, main + worker) | ✅ |
| | Comments — opt-in slide-side cards (`PptxScrollViewer` with `comments: true`), authored target markers and highlights, replies and resolved state; also available per slide through the presentation model | ✅ |
| | In-document find (`findText` / `findNext` / `findPrev` / `clearFind` — matches tagged with slide) | ✅ |
| | Runtime zoom (`getScale` / `setScale` / `fitWidth` / `fitPage`) | ✅ |
| | Clickable hyperlinks (`onHyperlinkClick`; internal slide-jump navigation) | ✅ |
| | Continuous scroll viewer (`PptxScrollViewer` — virtualized slide list, desk background / shadow, Ctrl/⌘+wheel zoom, borrowed-engine factory) | ✅ |
| **Loading** | Password-protected files ([MS-OFFCRYPTO] Agile Encryption — `load(bytes, { password })`, decrypted client-side via WebCrypto; legacy Standard / Extensible encryption → typed `unsupported-encryption`) | ✅ |

---

> **A note on text selection.** Across DOCX / PPTX / XLSX, text selection is currently implemented by rendering glyphs to the canvas while overlaying a transparent DOM layer that mirrors the canvas text positions for native browser selection. This dual-layer approach is temporary: once the Canvas [`drawElement` API](https://chromestatus.com/feature/6051647656558592) (proposed in [WICG/html-in-canvas](https://github.com/WICG/html-in-canvas), currently in Chromium Origin Trial) ships across browsers, the project plans to migrate to a single DOM-as-source-of-truth pipeline where the canvas mirrors the DOM directly — eliminating the duplication while keeping z-order correctness and native selection / a11y.

---

## Companion packages

- **[`packages/markdown/`](packages/markdown/)** — internal workspace adapter and `ooxml-md` development CLI for the same GitHub-flavoured Markdown projection exposed by each format model's `toMarkdown()` method.
- **[`packages/node/`](packages/node/)** — the implementation behind the public Node-only `@silurus/ooxml/node` subpath. Its canonical APIs are the explicitly owned, bounded `openPptxPresentation`, `openDocxDocument`, and `openXlsxWorkbook` sessions. Async `materializePptxPresentation`, `materializeDocxDocument`, `materializeXlsxWorkbookIndex`, `materializeXlsxWorksheet`, and `materializeXlsxWorkbook` are provided when a complete caller-owned graph is actually needed. Each `open*` call returns an explicit, idempotent `close()`-able session; PPTX streams `slides()`, DOCX completes format-required sequential pagination before streaming `pages()`, and XLSX parses its workbook index once before sequential `worksheetRows(sheetIndex)` streams reuse the retained archive. All three sessions read the bytes of a picture named by the model through `getImage(path, mimeType)`, including the reader-owned paths of the opt-in DOC, XLS, PPT and OpenDocument sources; this charges the session's resource limits and rejects after `close()`. A DOCX session also lists the headings with their pages through `getOutline()`. All three write PDF files through `toPdf()`. Opened without a canvas `factory`, every session still serves `getImage`; a DOCX session is then a `DocxPictureSession`, which has no pages and no outline and serves only `getImage`, for pipelines that only extract content. Useful for CI checks and headless rendering pipelines; canvas rendering accepts a user-supplied backend such as `skia-canvas` without making it a runtime dependency.
  See the [0.75 to 0.76 migration guide](https://ooxml.silurus.dev/announcements/v076-migration-guide/) for every removed synchronous helper and its replacement.
- **[`packages/legacy-office/`](packages/legacy-office/)** — the experimental add-on `@silurus/ooxml-legacy-office` for `.doc`, `.xls` and `.ppt` ([above](#experimental-legacy-doc-xls-and-ppt-sources)).
- **[`packages/opendocument/`](packages/opendocument/)** — the experimental add-on `@silurus/ooxml-opendocument` for `.odt`, `.odp` and `.ods` ([above](#experimental-opendocument-sources)).
- **[`packages/vscode-extension/`](packages/vscode-extension/)** — VS Code extension (`ooxml-viewer`) that registers `CustomEditorProvider`s for `.docx`, `.xlsx`, and `.pptx`, and (opt-in) auto-installs and registers the `ooxml-mcp-server` for GitHub Copilot Chat in Agent mode, including active Viewer selection. Claude Code and Codex can configure the same binary separately for path-based file tools, but do not receive the active selection bridge. The preview is offline by default; an opt-in `ooxmlViewer.useGoogleFonts` setting (off, and force-disabled in untrusted workspaces) loads optional webfont substitutes and script fallbacks, widening the webview CSP to the Google Fonts CDN only while enabled.
- **[`packages/mcp-server/`](packages/mcp-server/)** — Rust MCP server (`ooxml-mcp-server`) exposing the parsers as tools for AI agents (Claude, Copilot, Codex, etc.). Provides structured queries (`docx_get_structure`, `xlsx_get_cell_range`, `pptx_get_slide_structure`, …) so agents can inspect OOXML files without shelling out to `unzip`. Prebuilt binaries are attached to each [GitHub Release](https://github.com/yukiyokotani/office-open-xml-viewer/releases) for macOS / Linux / Windows; the VS Code extension downloads them on demand.

---

## Development

```bash
# Install dependencies
pnpm install

# Build all WASM parsers (requires Rust + wasm-pack)
pnpm build:wasm

# Start Storybook dev server (port 6006)
pnpm storybook

# Type-check all packages
pnpm typecheck

# Visual regression tests (local only — not run in CI). `pnpm vrt` compares
# against a baseline checkout captured with `pnpm vrt:snapshot`; see
# docs/workflow/vrt.md for the required VRT_BASELINE_REVISION /
# VRT_BASELINE_CHECKOUT variables.
pnpm vrt
# Fidelity ratchet against the committed demo references
pnpm vrt:fidelity

# Build the library
pnpm build
```

### WASM build (individual packages)

```bash
pnpm --filter @silurus/ooxml-docx wasm
pnpm --filter @silurus/ooxml-xlsx wasm
pnpm --filter @silurus/ooxml-pptx wasm
```

## Error handling

Headless APIs (`DocxDocument`, `XlsxWorkbook`, and `PptxPresentation`) and
Viewer APIs report failures from awaitable operations by rejecting the returned
Promise. This includes `viewer.load()` parsing and its initial render, whether
or not the Viewer has an `onError(error)` callback. A failure is never delivered
through both channels.

All three formats use a module Web Worker for parsing, including the default
`mode: 'main'`; the mode selects where rendering runs, not whether parsing uses
a Worker. The supported browser setup requires a page with a normal,
non-opaque origin where Worker loading is permitted. An iframe with
`sandbox="allow-scripts"` but no `allow-same-origin` has an opaque origin. Worker
loading may fail there depending on the browser and Worker script, so this
embedding setup is not supported even if it happens to work in one browser.
There is no classic-Worker or no-Worker fallback for this configuration.

For a regular iframe, omit `sandbox`. To retain sandbox restrictions, serve
the viewer page from a dedicated origin distinct from the parent and use, for
example,
`<iframe sandbox="allow-scripts allow-same-origin" src="https://viewer.example.net/viewer.html"></iframe>`.
Here `allow-same-origin` retains the **iframe page's** origin; it does not give
the iframe the parent's origin. This separate-origin setup requires a `src`
URL; `srcdoc` inherits the parent's origin when origin sandboxing is disabled.
If module scripts or other resources are fetched across origins, configure
CORS as required; the page's CSP must also allow its module Worker and required
assets. The Worker error message includes an opaque-origin hint when the
browser gives no detail, but it cannot identify every Worker failure.

Use `onError` for later Viewer-managed work that has no directly awaitable
result, such as virtualized scroll-view rendering or embedded-media playback.
Those failures are logged with `console.error` when the callback is omitted.
`PptxPresentation.presentSlide()` follows the same boundary: initialization
rejects its Promise, while `PresentSlideOptions.onError` observes only media
decode or playback failures after the presentation handle has been returned.

Stable failures can be narrowed without parsing message strings:

- `OoxmlError` — typed input and source failures. Its `code` is `encrypted`,
  `invalid-password`, `unsupported-encryption`, `legacy-binary-format`,
  `not-ooxml`, `unsupported-image-effect` (a picture-effect chain that is
  malformed or cannot be drawn), `invalid-numbering` (DOCX numbering that Word
  cannot open), `font-source-limit` (a font source factory received a value beyond a
  fixed limit; `violation` names it), or `unsupported-content`. For `unsupported-content`, offer conversion: the configured
  source cannot represent this input. Frozen `details` contain only its
  `format` identifier and `reason: 'source-subset'`.
- `OoxmlResourceLimitError` (`code === 'ooxml-resource-limit'`) — a measured
  package or format resource crossed a configurable limit or hard ceiling.
  `details.violation` contains the resource, metric, limit, observed value, and
  usage snapshot.
- `OoxmlDecodedImageLimitError`
  (`code === 'ooxml-decoded-image-limit'`) — the pictures of a page, slide or
  sheet crossed the active decoded-byte ceiling, an effect or TIFF picture
  crossed a work limit, or an EMF or WMF picture crossed a limit on what one
  record holds or on the path and clip work of its drawing. A stand-alone TIFF,
  EMF or WMF picture also reports its pixel and per-axis limits with it. Its
  `metric`, `limit`, and `observed` properties are stable.
- `TiffDecodeError` (`code === 'ooxml-tiff-decode'`) — a recognized TIFF part
  is malformed, uses a class the configured codec does not support, or fails
  during bitmap handoff. Its message is diagnostic rather than a stable subtype.
  Omitting the optional TIFF codec is not an error; the affected image is shown
  as an unavailable-image placeholder while the rest of the document renders.
- An otherwise ordinary `Error` may carry `code === 'parser-crashed'` for a
  recognized WASM trap. This does not mean “OOM”: panic, allocation failure,
  stack overflow, and other traps can be indistinguishable at the current WASM
  boundary.

All other configuration, fetch, parser, renderer, worker, and media failures
remain `Error`, `TypeError`, or `RangeError` values without a stable code. Their
messages are diagnostic text, not a programmatic API.

```ts
import {
  DocxViewer,
  OoxmlDecodedImageLimitError,
  OoxmlError,
  OoxmlResourceLimitError,
  TiffDecodeError,
} from '@silurus/ooxml/docx';

const viewer = new DocxViewer(canvas, {
  // Background failures after an awaited operation has completed.
  onError(error) {
    if (error instanceof OoxmlResourceLimitError) {
      const { limit, observed } = error.details.violation;
      showTooLargeMessage({ limit, observed });
    } else if (error instanceof OoxmlDecodedImageLimitError) {
      showImageTooLargeMessage(error);
    } else if (error instanceof TiffDecodeError) {
      showUnsupportedImageMessage();
    } else if (error instanceof OoxmlError) {
      handleContainerError(error.code);
    } else {
      reportUnexpectedError(error);
    }
  },
});

try {
  await viewer.load(await file.arrayBuffer());
} catch (error) {
  reportUnexpectedError(error);
}
```

### Partially unreadable files

When one package part fails to parse, the rest of the file still loads.
`load()` resolves, and the broken part is replaced by a placeholder card:

- **DOCX:** a "This document could not be displayed" page replaces a broken
  `word/document.xml`.
- **PPTX:** a "Slide N could not be displayed" card replaces each broken slide.
  The other slides render normally.
- **XLSX:** a `Sheet "…" could not be displayed` card replaces each broken
  worksheet, chartsheet or dialogsheet part. A broken shared part such as
  `xl/sharedStrings.xml` still opens the workbook but paints no placeholder.

These partial failures never reach `onError` and never reject a Promise. To
find them, read `partFailures` on the engine or the viewer, or pass
`onPartFailure`, which is called once per failed part:

```ts
const viewer = new XlsxViewer(container, {
  onPartFailure(failure) {
    // failure.kind is 'sheet' (with sheetIndex and sheetName) or 'workbook'.
    statusLine.textContent = `Part could not be read: ${failure.message}`;
  },
});
await viewer.load(await file.arrayBuffer());
console.log(viewer.partFailures);
```

When each failure becomes known:

- **DOCX:** before `load()` resolves.
- **PPTX:** before `load()` resolves. With `progressiveLayout`, a slide's
  failure is known before it becomes available, and the list is complete after
  `waitUntilLayoutComplete()`.
- **XLSX:** a broken shared part is known before `load()` resolves. Worksheets
  are parsed lazily, so a broken sheet is reported when its model is first
  loaded: when a viewer shows it, or when you call `getWorksheet(i)`. In the
  `'skip'` hidden-sheet mode, a hidden sheet is reported only if it is opened
  explicitly with `goToSheet(i)`.

A single picture that cannot be decoded is not a part failure: it is left out
and the rest of the page, slide or sheet is drawn. A decode error of the opt-in
TIFF codec (in DOCX and PPTX), a resource limit, invalid effect data or a lost
parser worker still rejects the render.

`errorPlaceholder` replaces the placeholder's title and detail text. It is
accepted by the viewers and by the engines' render options. It never changes
the warning glyph, the colours, the card or the page, slide or sheet size.

- Pass an object `{ title?, detail? }`. Omitting a field keeps the built-in
  text, and `detail: null` hides the detail line.
- Or pass a function of the failure that returns that object, or `undefined`
  for the built-in text. The function always runs on the main thread, also in
  `mode: 'worker'`; only its text is sent to the worker. It runs only for
  failed parts, and it may run on every repaint, so keep it cheap and side
  effect free. If it throws or returns an invalid value, that render rejects.

```ts
const viewer = new PptxViewer(canvas, {
  errorPlaceholder: (failure) => ({
    title: `スライド ${failure.slideNumber} を表示できません`,
    detail: null,
  }),
});
```

`message` is the parser's part-tagged diagnostic, such as
`ppt/slides/slide3.xml: …`, clamped to 1 KiB in the failure record. Each
engine keeps at most 1 MiB of these messages; past that, a record keeps its
index and name with an empty `message`. `message` and XLSX `sheetName` come
from the file, so treat them as untrusted text: put them in the DOM with
`textContent`, never `innerHTML`. The library draws them only as canvas text.

## Security & Privacy

- **Canvas-only rendering.** Documents are decoded and drawn to an `HTMLCanvasElement`. No script, link, form, or other active content from the source file is executed or injected into the DOM.
- **Bounded OOXML package expansion.** DOCX, XLSX, and PPTX use the same resource policy. By default, one archive entry may inflate to at most 128 MiB, the distinct entries visited during one package session may inflate to at most 256 MiB, and an archive may contain at most 4,096 entries. Override these budgets with a plain `resourceLimits` object on a viewer or `load(...)` call:
  ```ts
  new XlsxViewer(container, {
    resourceLimits: {
      maxArchiveEntryBytes: 64 * 1024 * 1024,
      maxTotalInflatedBytes: 192 * 1024 * 1024,
      maxArchiveEntries: 2048,
    },
  });
  ```
  `maxArchiveEntryBytes` applies to every XML, text, image, media, and other package part that the parser reads. `maxTotalInflatedBytes` counts the largest amount actually read from each distinct part during the lifetime of the loaded package; reading the same part again does not consume that budget twice. `maxArchiveEntries` bounds central-directory entries before the ZIP library allocates its owned index. Set an individual field to `null` to disable that configurable budget. Internal hard safety ceilings still apply, so disabling a budget does not make arbitrary archives acceptable. Values other than `null` must be positive safe integers. The byte fields are expressed in bytes and the entry field is a count.

  `internalLimitScale` defaults to 1 and accepts safe integers up to 1024. Higher values raise internal byte, count and work ceilings and accept additional CPU, memory and out-of-memory risk. Use higher values in isolated backends with timeouts and process recycling. Recursion and nesting depth ceilings stay fixed.

  A violation rejects with `OoxmlResourceLimitError` (`code === 'ooxml-resource-limit'`). Its structured `details.violation` reports the resource, metric, limit, observed value, usage snapshot, and part name when a particular part caused the failure. The deprecated `maxZipEntryBytes` option remains as a compatibility alias for `resourceLimits.maxArchiveEntryBytes`, but is scheduled for removal in a future breaking release; new code should use `resourceLimits`.
  Applications can collect the same data as a machine-readable `OoxmlResourceMetrics` report without enabling console output. This is useful for choosing limits from representative files in the application's own domain:
  ```ts
  new DocxViewer(canvas, {
    onResourceMetrics(metrics) {
      // Send only under your application's own consent/privacy policy.
      analytics.record('ooxml-resource-usage', metrics);
    },
  });
  ```
  After resource options validate, the callback also runs for failed document loads, for which no document/viewer engine is returned. It is not awaited; callback exceptions and rejected promises are ignored and never change the load result. On a successful load, every DOCX/XLSX/PPTX engine and Viewer also exposes `await getResourceMetrics()`; unlike the one-shot callback, this probes the archive owner and returns a fresh snapshot after lazy sheet, slide, image, font, or media access. A failed or unresponsive probe rejects within a bounded timeout rather than presenting stale counters as current. Collection for that getter is always active—`debug` controls only console presentation. The library itself does not transmit or persist the report.

  For interactive inspection, pass `debug: true`. The same report is formatted as one compact console card with the compressed source size, largest observed inflated entry, distinct inflated total, entry count, configured limits, and timing checkpoints:
  ```ts
  new DocxViewer(canvas, {
    debug: true,
    resourceLimits: {
      maxArchiveEntryBytes: 128 * 1024 * 1024,
      maxTotalInflatedBytes: 256 * 1024 * 1024,
      maxArchiveEntries: 4096,
    },
  });
  ```
  Browser DevTools receive typography-only `%c` styling (a fixed-width font stack, fixed size and line height, disabled ligatures, zero letter spacing, and preserved whitespace) so Unicode borders and gauges stay aligned. The library does not set foreground or background colors. Node and Worker consoles receive the same card as one plain argument without CSS or ANSI escapes.

  The report is content-free by construction: it does not include source URLs, filenames, package paths, document text, passwords, or raw error messages. It still contains document-derived sizes, counts, and timings, so applications remain responsible for consent, retention, and telemetry policy. The initial browser callback covers the underlying document/workbook/presentation factory and does not wait for a Viewer's first canvas paint; use `getResourceMetrics()` for the latest observed package counters. Bounded Node sessions accept both `onResourceMetrics` and `debug`. DOCX/PPTX report successful terminal metrics when their one-pass stream completes or the session is explicitly closed; XLSX reports success when the reusable workbook session is explicitly closed. Open-time and session-operation failures report immediately.

  Image decoding uses a separate adaptive resource policy shared by all three formats. Ordinary browser-decodable rasters are assigned a geometry-weighted share of the default 128 MiB decoded budget before source extraction. Each source can then flow directly from extraction to decode: it keeps native resolution when it fits its share and otherwise uses up to a 2x canvas/DPR grid when that share has headroom, avoiding visibly soft 1x intermediates for small placed artwork. If the complete set of display grids itself exceeds the budget, adaptive mode reduces them by one uniform quality ratio. This avoids an all-paint inspection barrier without making display-sized downsampling the default. Natural-size consumers, pixel effects that require the authored grid, and formats that cannot be decoder-resized remain on their guarded format-specific paths under the hard surface ceilings. Image-bearing paints for the same loaded document are serialized so overlapping paints cannot each consume the full budget, while the admitted paint still runs up to two decodes concurrently. Applications with a known environment can override the aggregate budget on Viewer or per-render options:
  ```ts
  new PptxViewer(canvas, {
    imageResources: {
      decodedByteBudget: 256 * 1024 * 1024,
      strategy: 'adaptive', // or 'strict' to reject instead of reducing quality
      resolution: 'native-if-fit', // or 'display' to minimize retained pixels
    },
  });
  ```
  `resolution` defaults to `'native-if-fit'`. Use `'display'` when minimizing retained raster pixels is more important than preserving source-resolution sampling. `decodedByteBudget` accepts a positive safe integer from 4 bytes through 512 MiB. This configures planned and retained decoded RGBA ownership; it does not measure browser decoder intermediates or disable the encoded-source, per-axis, or per-surface hard safety ceilings. A crossing of the aggregate budget rejects with `OoxmlDecodedImageLimitError` (`code === 'ooxml-decoded-image-limit'`). A picture that by itself is over the pixel or per-axis ceiling (more than 2^27 = 134,217,728 source pixels, for example) is not decoded: its box stays empty and the rest of the page, slide or sheet is drawn.

  The package counters and raster-image guards are deterministic admission limits, not exact JavaScript/WASM process-memory accounting. XML trees, document models, canvas backing stores, browser decoder overhead, renderer state, and browser-managed SVG/vector parse or decoded storage can still require several times the measured input. SVG has no portable decoded-byte measure or explicit browser release primitive; the library count-bounds its cache and revokes owned object URLs, but cannot charge it as RGBA bytes. The defaults therefore reduce risk but cannot promise that an OOM is impossible on every device. Running parse and render work in `mode: 'worker'` can contain many failures away from the main UI thread, but a Worker is not a separate operating-system process or a strict memory sandbox.

  A measured limit crossing is reported as `OoxmlResourceLimitError`. A residual WASM failure that reaches a recognized trap-shaped boundary is reported conservatively as `parser-crashed`, not `parser-oom`: with the current aborting Rust/WASM boundary, panic, allocation failure, explicit `unreachable`, and stack overflow can lose their distinct causes and converge on the same generic runtime error. Inferring OOM from an exception class or message would misclassify some parser defects as large-file failures. Reliable OOM classification would require preserving a structured cause before the trap across every relevant allocation path; it cannot be recovered from the generic trap afterward. The WebAssembly JavaScript embedding also permits implementation-defined stack/OOM failures, including an indistinguishable plain `Error` or process termination, so converting and poisoning every engine-level failure cannot be guaranteed.
- **Bounded XLSX worksheets.** Each XLSX worksheet model is checked against logical budgets. The defaults are 100,000 rows, 250,000 cell records, 32 MiB of owned UTF-8 string content, and 64 MiB of structural JSON. Override them with `xlsxWorksheetLimits` on `XlsxViewer`, `XlsxSheetViewer`, or `XlsxWorkbook.load(...)`:
  ```ts
  new XlsxViewer(container, {
    xlsxWorksheetLimits: { maxRows: 110000, maxCells: 300000 },
  });
  ```
  An omitted or `undefined` option, an empty object, and any omitted field use the defaults. Supplied fields (`maxRows`, `maxCells`, `maxOwnedUtf8Bytes`, `maxJsonBytes`) must be positive safe integers no greater than `Number.MAX_SAFE_INTEGER - 1`. `null` is invalid. The option is validated before any load effects and is snapshotted for each load. DOCX and PPTX ignore it.

  Row and cell budgets count retained records. They do not count grid coordinates or unique indexes. `maxOwnedUtf8Bytes` counts every string owned by `Cell.value`, including typed-value discriminators and rich-text and phonetic strings, plus formula text. Shared strings are charged per cell after resolution.

  The cells of other sheets that conditional-formatting formulas name are read when those formulas are evaluated, in Node with the worksheet, and kept once for each sheet, whatever number of worksheets names it. All of them together are at most `maxCells` cells with texts of `maxOwnedUtf8Bytes`, in addition to the cache below, and those not used for longest make room; in Node they stay as long as a worksheet that you hold needs them. `materializeXlsxWorkbook` takes them from the worksheets that it returns. Where they do not fit, the formulas that need them are not evaluated; no worksheet is refused.

  `maxJsonBytes` covers the worksheet model and its covered ancillary data. Browser and Node builds measure the UTF-8 length of `JSON.stringify` over the assembled structure. The native Rust path measures its complete `serde_json` UTF-8 output, which is a separately documented boundary.

  For each dimension, the aggregate derived worksheet cache uses the larger of its default and the worksheet limit. The cache defaults are 200,000 rows, 500,000 cells, 64 MiB owned, and 128 MiB JSON. Each renderer coordinate index independently allows `max(250000, maxCells)` entries, charged per unique key. Delimited-text parsing counts every parsed field, including blanks, against `maxCells`; its 64 MiB input limit, scaled by `internalLimitScale`, is separate. The non-retaining Node `worksheetRows` path keeps streaming semantics, so cumulative budgets apply only to models it materializes.

  ZIP, input, wire, representation, and copy limits remain independent. Raising these budgets does not promise that a whole 251,000-cell selection can be copied to the clipboard. The budgets are logical counters, not physical memory measurements. Increasing them accepts additional out-of-memory risk; the library does not guarantee that an allocation failure can be caught. With unchanged defaults no migration is needed. The one exception: errors from these adjustable guards now report `configurable: true`, whether the default or an override applied. Hard-ceiling errors remain `configurable: false`.

- **No network by default.** The library does not send telemetry or analytics, and does not contact third-party services unless you ask it to. In particular, theme webfonts, Office font metric substitutes (Carlito/Caladea), and the script fallback fonts are **not** loaded from anywhere unless you pass [`fonts`](#font-sources) to the relevant `Viewer` / `load(...)` options, for example `fonts: [googleFonts()]`. This is supported uniformly by `DocxViewer`, `PptxViewer`, `XlsxViewer`, and `XlsxSheetViewer`. With `googleFonts()`, fonts for non-Latin scripts are supplied on demand from Noto families so text does not fall back to tofu: Arabic (Noto Naskh/Sans Arabic), CJK (Noto Sans/Serif KR · SC · TC · JP, plus Noto Sans HK, picked per document language so shared Han glyphs take the right shapes), Cyrillic (Noto Sans/Serif), Hebrew (Noto Sans/Serif Hebrew, RTL), Thai (Noto Sans Thai) and Devanagari (Noto Sans Devanagari). No font binaries ship in the bundle; your application is responsible for the licences of the fonts it serves (Google Fonts' Carlito, Caladea and Noto families are OFL). A hosted source receives the end user's IP address and User-Agent (`fonts.googleapis.com` and `fonts.gstatic.com` for `googleFonts()`), which may have GDPR implications; `googleFonts({ baseUrl })`, `fontCss` and `fontFiles` let you serve fonts from your own origin instead (with `baseUrl`, only the stylesheet requests start there: redirects and the font URLs in the returned CSS are the mirror's to control, and your CSP enforces the allowed hosts).
- **XML parsing.** Uses `roxmltree` and `quick-xml`; neither resolves external entities (XXE-safe by default).
- **Encrypted OOXML ([MS-OFFCRYPTO] Agile Encryption).** Password-protected `.docx` / `.xlsx` / `.pptx` files are OLE2/CFB containers, not ZIPs. Pass `password` to `load(...)` and the file is decrypted **client-side** via WebCrypto — no bytes and no password leave the browser:
  ```ts
  const doc = await DocxDocument.load(bytes, { password: 'secret' });
  ```
  Key derivation (an iterated hash, commonly SHA-512 with 100,000 iterations) and AES-CBC segment decryption run on the main thread and add roughly a second before parsing. Failures are typed [`OoxmlError`](packages/core/src/errors/ooxml-error.ts)s: no `password` on an encrypted file → `encrypted`, wrong `password` → `invalid-password`, a non-Agile scheme (legacy **Standard** / **Extensible** encryption, or an encrypted legacy binary `.doc`/`.xls`/`.ppt`) → `unsupported-encryption`. Browsers provide WebCrypto only on HTTPS pages and on localhost, so on another `http:` page every encrypted file opened with a `password` fails with `unsupported-encryption`. **Note:** decryption recovers the plaintext but does **not** verify the file's HMAC data-integrity tag ([MS-OFFCRYPTO] §2.3.4.14), so tampering with the ciphertext is not detected — treat decrypted output from untrusted sources with the same care as any other input.

## Contributing and security

See [CONTRIBUTING.md](./CONTRIBUTING.md) for how the project is maintained, API
stability and how to contribute, and [SECURITY.md](./SECURITY.md) for reporting
vulnerabilities.

## License

MIT

## Third-Party Notices

The library's own code is MIT-licensed. It also bundles a small set of
permissively-licensed third-party components — see
[THIRD_PARTY_NOTICES.md](./THIRD_PARTY_NOTICES.md) (included in the npm
tarball) for the full list and license texts. Highlights:

- **[MathJax](https://www.mathjax.org/) + STIX Two Math**
  (Apache License 2.0) — the equation-rendering engine behind the
  opt-in `@silurus/ooxml/math` entry described in
  [Rendering equations](#rendering-equations). It ships in the tarball as
  a standalone ~4 MB asset but is never loaded by a consuming app unless
  that app imports `@silurus/ooxml/math` and the viewer is handed a
  document that actually contains an equation.
- **Rust crate dependencies** of the WASM parsers (docx/pptx/xlsx) — all
  MIT / Apache-2.0 (or compatible permissive licenses), no copyleft.
