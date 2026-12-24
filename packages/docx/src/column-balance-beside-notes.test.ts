import { readFileSync } from 'node:fs';
import { storedZip } from '@silurus/ooxml-core/testing';
import { beforeAll, describe, expect, it } from 'vitest';
import { layoutDocument } from './document-layout.js';
import { createLayoutServices } from './layout-runtime.js';
import { normalizeInternalDocumentModel } from './parser-model.js';
import { canvas } from './test-support/one-paragraph-layout.test-support.js';
import { initSync, parse_docx } from './wasm/docx_parser.js';

// Compatibility rule WORD_BALANCE_BESIDE_NOTES: a continuous section start
// balances the columns above it (§17.18.77) on their own content, whatever
// footnotes the page holds.

const w = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const rel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

beforeAll(() => {
  initSync({ module: readFileSync(new URL('./wasm/docx_parser_bg.wasm', import.meta.url)) });
});

/** `columns` columns of `lines` one-line paragraphs; `note` marks a footnote
 * reference on the second one. */
type Section = Readonly<{ columns: number; lines: number; note?: boolean }>;

/** The lines each section has in its columns, for each page: 20 lines of 10pt. */
function columnLines(mode: number, sections: readonly Section[]): Record<string, string>[] {
  const notes: string[] = [];
  const body = sections.flatMap(({ columns, lines, note }, section) => {
    const properties = `<w:sectPr><w:type w:val="continuous"/><w:pgSz w:w="7200" w:h="4800"/><w:pgMar w:top="400" w:right="400" w:bottom="400" w:left="400" w:header="0" w:footer="0" w:gutter="0"/><w:cols w:num="${columns}" w:space="0"/></w:sectPr>`;
    const last = section === sections.length - 1;
    return [...Array.from({ length: lines }, (_, line) => {
      const marked = note === true && line === 1;
      if (marked) notes.push(`<w:footnote w:id="${notes.length + 1}"><w:p><w:r><w:t>note</w:t></w:r></w:p></w:footnote>`);
      return `<w:p><w:pPr>${!last && line === lines - 1 ? properties : ''}</w:pPr><w:r><w:t>s${section}</w:t></w:r>${
        marked ? `<w:r><w:footnoteReference w:id="${notes.length}"/></w:r>` : ''}</w:p>`;
    }), last ? properties : ''];
  }).join('');
  const document = normalizeInternalDocumentModel(JSON.parse(new TextDecoder().decode(parse_docx(storedZip([
    ['[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/></Types>'],
    ['word/_rels/document.xml.rels', `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${
      ['styles', 'settings', 'footnotes'].map((part) => `<Relationship Id="${part}" Type="${rel}/${part}" Target="${part}.xml"/>`).join('')}</Relationships>`],
    ['word/document.xml', `<w:document xmlns:w="${w}" xmlns:r="${rel}"><w:body>${body}</w:body></w:document>`],
    ['word/styles.xml', `<w:styles xmlns:w="${w}"><w:docDefaults><w:rPrDefault><w:rPr><w:sz w:val="16"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:before="0" w:after="0" w:line="200" w:lineRule="exact"/></w:pPr></w:pPrDefault></w:docDefaults></w:styles>`],
    ['word/settings.xml', `<w:settings xmlns:w="${w}"><w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="${mode}"/></w:compat></w:settings>`],
    ['word/footnotes.xml', `<w:footnotes xmlns:w="${w}">${notes.join('')}</w:footnotes>`],
  ]))))).document;
  const { pages } = layoutDocument(document, createLayoutServices(document, { measureContext: canvas() }), { currentDateMs: 0 });
  return pages.map((page) => {
    const counts = new Map<string, Map<number, number>>();
    for (const node of page.layers.body) {
      if (node.kind !== 'paragraph') continue;
      const placement = node.lines[0]?.placements.find((item) => item.kind === 'text');
      if (placement?.kind !== 'text') continue;
      const columns = counts.get(placement.text) ?? new Map<number, number>();
      columns.set(node.flowBounds.xPt, (columns.get(node.flowBounds.xPt) ?? 0) + 1);
      counts.set(placement.text, columns);
    }
    return Object.fromEntries([...counts].map(([section, columns]) => (
      [section, [...columns].sort(([a], [b]) => a - b).map(([, count]) => count).join('/')])));
  });
}

describe('columns balanced on a page with footnotes', () => {
  it.each([14, 15])('do not count a note that a later section refers to (mode %i)', (mode) => {
    expect(columnLines(mode, [
      { columns: 1, lines: 1 }, { columns: 2, lines: 6 }, { columns: 3, lines: 6 }, { columns: 1, lines: 3, note: true },
    ])).toEqual([{ s0: '1', s1: '3/3', s2: '2/2/2', s3: '3' }]);
  });

  it('do not count the notes of the sections around them', () => {
    // Mode 15: earlier modes start a new page after a section with a note.
    const noted = { columns: 2, lines: 6, note: true };
    expect(columnLines(15, [{ columns: 1, lines: 1 }, noted, noted, noted, noted, noted, noted, { columns: 1, lines: 1 }]))
      .toEqual([{ s0: '1', s1: '3/3', s2: '3/3', s3: '3/3', s4: '3/3', s5: '3/3' }, { s6: '3/3', s7: '1' }]);
  });
});
