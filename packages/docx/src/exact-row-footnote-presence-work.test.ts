import { readFileSync } from 'node:fs';
import { storedZip } from '@silurus/ooxml-core/testing';
import { beforeAll, expect, it, vi } from 'vitest';
import { layoutDocument } from './document-layout.js';
import { createLayoutServices } from './layout-runtime.js';
import { normalizeInternalDocumentModel } from './parser-model.js';
import { initSync, parse_docx } from './wasm/docx_parser.js';

// WORD_OVER_BAND_EXACT_ROW: a row of exact height the band does not hold
// is asked first whether it refers to a footnote (such a row keeps the
// earlier path). Count the lines that presence check reads: linear in the
// size of the table, whatever the nesting depth and the number of
// references.
const work = vi.hoisted(() => ({ presenceLines: 0 }));
vi.mock(import('./layout/note-reference-ownership.js'), async (importOriginal) => {
  const original = await importOriginal();
  // The presence check reads the retained layout through a stand-in (one
  // per object, so its own cache still holds) that counts each line it reads.
  const standIns = new WeakMap<object, object>();
  const counted = <T,>(value: T, lines = false): T => {
    if (typeof value !== 'object' || value === null) return value;
    const known = standIns.get(value);
    if (known) return known as T;
    const standIn = new Proxy(Array.isArray(value) ? [] : {}, {
      get(_target, key) {
        const read = Reflect.get(value, key) as unknown;
        if (lines && typeof key === 'string' && /^\d+$/.test(key)) work.presenceLines += 1;
        if (typeof read === 'function') return read;
        return counted(read, key === 'lines' && (value as { kind?: string }).kind === 'paragraph');
      },
      has: (_target, key) => Reflect.has(value, key),
    });
    standIns.set(value, standIn);
    return standIn as T;
  };
  return {
    ...original,
    refersToFootnote: (slice: Parameters<typeof original.refersToFootnote>[0]) =>
      original.refersToFootnote(counted(slice)),
  };
});

const w = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const rel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

beforeAll(() => {
  initSync({ module: readFileSync(new URL('./wasm/docx_parser_bg.wasm', import.meta.url)) });
});

const noteRef = (id: number) =>
  `<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteReference w:id="${id}"/></w:r>`;
const para = (text: string, reference?: number) =>
  `<w:p><w:r><w:t xml:space="preserve">${text}</w:t></w:r>${reference ? noteRef(reference) : ''}</w:p>`;
const table = (rows: string) => `<w:tbl><w:tblPr><w:tblW w:w="3200" w:type="dxa"/><w:tblLayout w:type="fixed"/>
  <w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="0" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/><w:right w:w="0" w:type="dxa"/></w:tblCellMar>
  </w:tblPr><w:tblGrid><w:gridCol w:w="3200"/></w:tblGrid>${rows}</w:tbl>`;
const row = (content: string, trPr = '') =>
  `<w:tr>${trPr ? `<w:trPr>${trPr}</w:trPr>` : ''}<w:tc><w:tcPr><w:tcW w:w="3200" w:type="dxa"/></w:tcPr>${content}</w:tc></w:tr>`;

/** An exact 120pt row of `leaves` lines, nested `depth` tables deep in auto
 * rows, on a 100pt band without compatibilityMode. `first` or `last`: that
 * line refers to a footnote; `every`: each of its lines refers to its own. */
function layout(depth: number, leaves: number, footnotes: 'none' | 'first' | 'last' | 'every') {
  const lines = Array.from({ length: leaves }, (_, i) => para(
    `L${i + 1}`,
    footnotes === 'every' || (footnotes === 'first' && i === 0) || (footnotes === 'last' && i === leaves - 1)
      ? i + 1 : undefined,
  )).join('');
  let body = table(row(lines, '<w:trHeight w:val="2400" w:hRule="exact"/>') + row(para('N2')));
  for (let level = 0; level < depth; level += 1) body = table(row(`${body}<w:p/>`));
  const separator = (role: string, id: number) =>
    `<w:footnote w:type="${role}" w:id="${id}"><w:p><w:r><w:${role}/></w:r></w:p></w:footnote>`;
  const bytes = storedZip([
    ['[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/></Types>'],
    ['word/_rels/document.xml.rels', `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
      <Relationship Id="styles" Type="${rel}/styles" Target="styles.xml"/>
      <Relationship Id="notes" Type="${rel}/footnotes" Target="footnotes.xml"/></Relationships>`],
    ['word/document.xml', `<w:document xmlns:w="${w}" xmlns:r="${rel}"><w:body>${body}${para('AFTER')}<w:sectPr>
      <w:pgSz w:w="4000" w:h="2800"/>
      <w:pgMar w:top="400" w:right="400" w:bottom="400" w:left="400" w:header="0" w:footer="0" w:gutter="0"/>
    </w:sectPr></w:body></w:document>`],
    ['word/styles.xml', `<w:styles xmlns:w="${w}"><w:docDefaults>
      <w:rPrDefault><w:rPr><w:sz w:val="16"/></w:rPr></w:rPrDefault>
      <w:pPrDefault><w:pPr><w:spacing w:before="0" w:after="0" w:line="200" w:lineRule="exact"/></w:pPr></w:pPrDefault>
    </w:docDefaults></w:styles>`],
    ['word/footnotes.xml', `<w:footnotes xmlns:w="${w}">${separator('separator', -1)}${separator('continuationSeparator', 0)}${
      Array.from({ length: leaves }, (_, i) => `<w:footnote w:id="${i + 1}">${para(`NOTE${i + 1}`)}</w:footnote>`).join('')
    }</w:footnotes>`],
  ]);
  const document = normalizeInternalDocumentModel(JSON.parse(new TextDecoder().decode(parse_docx(bytes)))).document;
  const measureContext = {
    font: '10px serif', letterSpacing: '0px', fontKerning: 'none',
    measureText(this: { font: string }, text: string) {
      const em = Number(/([\d.]+)px/.exec(this.font)?.[1] ?? 10);
      return {
        width: [...text].length * em / 2,
        fontBoundingBoxAscent: em * 0.8, fontBoundingBoxDescent: em * 0.2,
        actualBoundingBoxAscent: em * 0.8, actualBoundingBoxDescent: em * 0.2,
      };
    },
  } as unknown as CanvasRenderingContext2D;
  const services = createLayoutServices(document, { measureContext, allowFootnoteContinuation: true });
  work.presenceLines = 0;
  const pages = layoutDocument(document, services, { currentDateMs: 0 }).pages;
  return { pages, ...work };
}

it.each(['first', 'last', 'every', 'none'] as const)('asks whether a row refers to a footnote in linear work (%s)', (footnotes) => {
  const small = layout(8, 128, footnotes);
  const large = layout(16, 256, footnotes);
  expect(small.presenceLines).toBeGreaterThan(0);
  // Twice the lines, depth and references: at most twice the lines read.
  expect(large.presenceLines).toBeLessThanOrEqual(2 * small.presenceLines);
});
