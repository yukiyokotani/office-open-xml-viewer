import { readFile } from 'node:fs/promises';
import { beforeAll, expect, it } from 'vitest';
import { storeZip } from './conformance/generate.js';
import { normalizeInternalDocumentModel } from './parser-model.js';
import init, { DocxArchive } from './wasm/docx_parser.js';

// §17.9.6: a numbering level's pPr framePr joins the paragraph's frame
// cascade at the level's layer (§17.7.2), like its indents and tabs. Windows
// Word 16.0 frames every paragraph of a level whose pPr has
// <w:framePr w:hAnchor="page" w:x="720"/> 36 pt from the page edge, whether
// numPr is direct or from the style and with or without the paragraph's own
// framePr (#2626 control C8).

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const P = 'http://schemas.openxmlformats.org/package/2006/relationships';
const NUM_PR = '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>';

beforeAll(async () => {
  await init({ module_or_path: await readFile(new URL('./wasm/docx_parser_bg.wasm', import.meta.url)) });
});

function loadBody(body: string, styles: string, levelFrame: string) {
  const numbering = `<w:numbering xmlns:w="${W}"><w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/>`
    + `<w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/><w:pPr>${levelFrame}</w:pPr></w:lvl></w:abstractNum>`
    + '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>';
  const parts = [
    ['[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/><Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/></Types>'],
    ['_rels/.rels', `<Relationships xmlns="${P}"><Relationship Id="doc" Type="${R}/officeDocument" Target="word/document.xml"/></Relationships>`],
    ['word/_rels/document.xml.rels', `<Relationships xmlns="${P}"><Relationship Id="styles" Type="${R}/styles" Target="styles.xml"/><Relationship Id="numbering" Type="${R}/numbering" Target="numbering.xml"/></Relationships>`],
    ['word/styles.xml', `<w:styles xmlns:w="${W}"><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>${styles}</w:styles>`],
    ['word/numbering.xml', numbering],
    ['word/document.xml', `<w:document xmlns:w="${W}"><w:body>${body}<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1134" w:right="1134" w:bottom="1134" w:left="1418" w:header="567" w:footer="567" w:gutter="0"/></w:sectPr></w:body></w:document>`],
  ] as const;
  const encoder = new TextEncoder();
  const archive = new DocxArchive(storeZip(new Map(parts.map(([name, value]) => [name, encoder.encode(value)]))));
  try {
    return normalizeInternalDocumentModel(JSON.parse(new TextDecoder().decode(archive.parse()))).document.body;
  } finally {
    archive.free();
  }
}

it('layers a numbering level framePr into the paragraph frame cascade', () => {
  const styles = `<w:style w:type="paragraph" w:styleId="Listed"><w:name w:val="Listed"/><w:pPr>${NUM_PR}<w:framePr w:wrap="auto"/></w:pPr></w:style>`;
  const [direct, style, levelOnly, plain] = loadBody(
    `<w:p><w:pPr>${NUM_PR}<w:framePr w:wrap="auto"/></w:pPr><w:r><w:t>Direct</w:t></w:r></w:p>`
      + '<w:p><w:pPr><w:pStyle w:val="Listed"/></w:pPr><w:r><w:t>Style</w:t></w:r></w:p>'
      + `<w:p><w:pPr>${NUM_PR}</w:pPr><w:r><w:t>Level only</w:t></w:r></w:p>`
      + '<w:p><w:r><w:t>Not numbered</w:t></w:r></w:p>',
    styles,
    '<w:framePr w:hAnchor="page" w:x="720"/>',
  );
  expect(direct).toMatchObject({ framePr: { wrap: 'auto', hAnchor: 'page', x: 36 } });
  expect(style).toMatchObject({ framePr: { wrap: 'auto', hAnchor: 'page', x: 36 } });
  expect(levelOnly).toMatchObject({ framePr: { wrap: 'around', hAnchor: 'page', x: 36 } });
  expect(plain).not.toHaveProperty('framePr.hAnchor');
});

it('orders the level between the paragraph style and direct formatting by numPr origin', () => {
  // Style-origin numbering lies below the paragraph style; direct numbering
  // lies above it. Direct pPr is always last.
  const styles = '<w:style w:type="paragraph" w:styleId="Right"><w:name w:val="Right"/><w:pPr><w:framePr w:xAlign="right" w:x="1440"/></w:pPr></w:style>'
    + `<w:style w:type="paragraph" w:styleId="ListedRight"><w:name w:val="ListedRight"/><w:basedOn w:val="Right"/><w:pPr>${NUM_PR}</w:pPr></w:style>`;
  const [styleOrigin, directOrigin, directLast] = loadBody(
    '<w:p><w:pPr><w:pStyle w:val="ListedRight"/></w:pPr><w:r><w:t>Style numPr</w:t></w:r></w:p>'
      + `<w:p><w:pPr><w:pStyle w:val="Right"/>${NUM_PR}</w:pPr><w:r><w:t>Direct numPr</w:t></w:r></w:p>`
      + `<w:p><w:pPr><w:pStyle w:val="Right"/>${NUM_PR}<w:framePr w:x="2880"/></w:pPr><w:r><w:t>Direct framePr</w:t></w:r></w:p>`,
    styles,
    '<w:framePr w:hAnchor="page" w:x="720"/>',
  );
  expect(styleOrigin).toMatchObject({ framePr: { hAnchor: 'page', x: 72, xAlign: 'right' } });
  expect(directOrigin).toMatchObject({ framePr: { hAnchor: 'page', x: 36, xAlign: 'right' } });
  expect(directLast).toMatchObject({ framePr: { hAnchor: 'page', x: 144 } });
});
