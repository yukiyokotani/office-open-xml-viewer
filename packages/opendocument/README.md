# @silurus/ooxml-opendocument

Experimental OpenDocument model sources for `@silurus/ooxml`. Both packages
must have the same version.

```sh
npm i @silurus/ooxml @silurus/ooxml-opendocument
```

```ts
import { DocxViewer } from '@silurus/ooxml/docx';
import { odt } from '@silurus/ooxml-opendocument/odt';

const canvas = document.getElementById('viewer') as HTMLCanvasElement;
const viewer = new DocxViewer(canvas, { odt });
```

The reader maps OpenDocument text (`.odt`, `.ott`) directly into the DOCX
document model; the ordinary DOCX layout and Canvas renderer draw it. Importing
the reader loads nothing: its source module and WASM load only when an ODT file
is opened. When an asset pipeline relocates the bundled files, create the
reader with `createOdt({ wasmUrl, moduleUrl })` and pass it as the same option.

For presentations (`.odp`, `.otp`) pass the `odp` reader to the PPTX viewers
and loaders:

```ts
import { PptxViewer } from '@silurus/ooxml/pptx';
import { odp } from '@silurus/ooxml-opendocument/odp';

const viewer = new PptxViewer(canvas, { odp });
```

It maps the presentation directly into the PPTX slide model.

For spreadsheets (`.ods`, `.ots`) pass the `ods` reader to the XLSX viewers
and loaders:

```ts
import { XlsxViewer } from '@silurus/ooxml/xlsx';
import { ods } from '@silurus/ooxml-opendocument/ods';

const container = document.getElementById('viewer') as HTMLElement;
const sheets = new XlsxViewer(container, { ods });
```

It maps the spreadsheet directly into the XLSX workbook model.

The readers follow the ODF 1.3 specification and, where it leaves a choice,
LibreOffice. They reject only corrupt, encrypted or unsafe input and input
beyond the resource limits; a feature the target model cannot express exactly
is drawn with its nearest equivalent. See the
[usage and support guide](https://github.com/yukiyokotani/office-open-xml-viewer/blob/main/docs/opendocument.md)
for what is rendered and the known differences.
