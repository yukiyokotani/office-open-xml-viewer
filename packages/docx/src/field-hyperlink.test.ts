import { readFile } from 'node:fs/promises';
import { expect, it } from 'vitest';
import { storeZip } from './conformance/generate.js';
import { layoutDocument } from './document-layout.js';
import { createLayoutServices } from './layout-runtime.js';
import { normalizeInternalDocumentModel } from './parser-model.js';
import init, { DocxArchive } from './wasm/docx_parser.js';

it('retains hyperlink targets on simple and recomputed complex field text', async () => {
  await init({ module_or_path: await readFile(new URL('./wasm/docx_parser_bg.wasm', import.meta.url)) });
  const w = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
  const r = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const rels = 'http://schemas.openxmlformats.org/package/2006/relationships';
  const url = 'https://example.com/';
  const parts = new Map([
    ['[Content_Types].xml', `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
      <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
      <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
    </Types>`],
    ['_rels/.rels', `<Relationships xmlns="${rels}">
      <Relationship Id="doc" Type="${r}/officeDocument" Target="word/document.xml"/>
    </Relationships>`],
    ['word/_rels/document.xml.rels', `<Relationships xmlns="${rels}">
      <Relationship Id="link" Type="${r}/hyperlink" Target="${url}" TargetMode="External"/>
    </Relationships>`],
    ['word/document.xml', `<w:document xmlns:w="${w}" xmlns:r="${r}"><w:body>
      <w:p><w:hyperlink w:anchor="target">
        <w:fldSimple w:instr="PAGE"><w:r><w:t>9</w:t></w:r></w:fldSimple>
      </w:hyperlink></w:p>
      <w:p>
        <w:r><w:fldChar w:fldCharType="begin"/><w:instrText>NUMPAGES</w:instrText>
          <w:fldChar w:fldCharType="separate"/></w:r>
        <w:hyperlink r:id="link" w:anchor="target"><w:r><w:t>9</w:t></w:r></w:hyperlink>
        <w:r><w:fldChar w:fldCharType="end"/></w:r>
      </w:p>
    </w:body></w:document>`],
  ]);
  const encode = new TextEncoder();
  const archive = new DocxArchive(storeZip(new Map([...parts].map(([name, xml]) => [name, encode.encode(xml)]))));
  try {
    const { document } = normalizeInternalDocumentModel(JSON.parse(new TextDecoder().decode(archive.parse())));
    const context = {
      font: '10px Arial', letterSpacing: '0px', fontKerning: 'none',
      measureText: (text: string) => ({
        width: text.length * 6,
        fontBoundingBoxAscent: 8, fontBoundingBoxDescent: 2,
        actualBoundingBoxAscent: 8, actualBoundingBoxDescent: 2,
      }),
    } as unknown as CanvasRenderingContext2D;
    const layout = layoutDocument(document, createLayoutServices(document, { measureContext: context }), { currentDateMs: 0 });
    const results = layout.pages[0]!.layers.body.flatMap((node) => node.kind === 'paragraph'
      ? node.lines.flatMap((line) => line.placements.flatMap((placement) => placement.kind === 'text'
        ? [{ text: placement.text, hyperlink: placement.hyperlink }]
        : []))
      : []);
    expect(results).toEqual([
      { text: '1', hyperlink: { kind: 'internal', ref: 'target' } },
      { text: '1', hyperlink: { kind: 'external', url } },
    ]);
  } finally {
    archive.free();
  }
});
