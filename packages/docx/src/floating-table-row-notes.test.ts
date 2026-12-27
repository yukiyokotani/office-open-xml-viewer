import { readFile } from 'node:fs/promises';
import { beforeAll, describe, expect, it } from 'vitest';
import init, { DocxArchive } from './wasm/docx_parser.js';
import { storeZip } from './conformance/generate.js';
import { layoutDocument } from './document-layout.js';
import { createLayoutServices } from './layout-runtime.js';
import type { DocumentLayout } from './layout/types.js';
import { normalizeInternalDocumentModel } from './parser-model.js';

beforeAll(async () => {
  await init({ module_or_path: await readFile(new URL('./wasm/docx_parser_bg.wasm', import.meta.url)) });
});

/** Floating tables with a row that is taller than the page and has footnotes
 * (library policy: the document opens and every word is on a page once).
 * Letter page, 1 inch margins, 11 pt text with 6 pt after, 10 pt notes.
 *
 * A paragraph is its number of words; `40:20` ends with a reference to a note
 * of 20 words. `T1440@285,246` is a table with columns of that width at that
 * offset from its text (`TP…`: from the page; `Tm…`, `TPp…`: across from the
 * margin or the page). `/` separates rows, `|` cells
 * and `;` paragraphs. */
const CASES: ReadonlyArray<readonly [string, mode: number | null, columns: number, blocks: readonly string[]]> = [
  ['a row whose rest has notes', 15, 2, [
    'T1440@285,246 0 | 40 ; 18 ; 40:20 ; 0:321 | 2 ; 12 ; 37 ; 20:29 ; 8 ; 25:9 ; 15:17', '5']],
  ['a row whose rest a page cannot hold with its notes (1)', 15, 2, [
    'T1440@233,182 0 | 37 ; 22 ; 37:26 ; 0:325 | 2 ; 8 ; 33 ; 16:34 ; 2 ; 27:2 ; 22:20', '9']],
  ['a row whose rest a page cannot hold with its notes (2)', 15, 2, [
    'T1440@71,244 0 | 35 ; 13 ; 48:26 ; 0:315 | 2 ; 14 ; 32 ; 15:28 ; 2 ; 23:7 ; 14:17', '21']],
  ['a rest of the row that the second column holds without its notes', 15, 2, [
    'T1440@105,236 0 | 47 ; 22 ; 36:28 ; 0:326 | 2 ; 6 ; 32 ; 16:24 ; 5 ; 25:6 ; 15:14', '59']],
  ['two tables before long notes', 12, 1, [
    '30', 'T3000@0,100 60 ; 30:408 | 40', '10', 'T3000@0,100 60:482 | 200', '40']],
  ['a second row with four notes in three columns', null, 3, [
    '20', 'T1300@0,100 20 | 10 / 120:42 ; 60:1 | 200:171 ; 30:50', '40']],
  // A page-anchored table that gains one line in each pass over the document.
  ['a table that grows beside text with a long note', null, 3, [
    '22', '19:165', 'TP1081@221,662 26 ; 30 | 1']],
];

function build(mode: number | null, columns: number, blocks: readonly string[]) {
  const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
  const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const written: string[] = [];
  let notes = '';
  let noteId = 0;
  const text = (count: number, size: number) => {
    const words = Array.from({ length: count }, () => {
      written.push(`w${String(written.length).padStart(5, '0')}`);
      return written.at(-1)!;
    });
    return `<w:r><w:rPr><w:sz w:val="${size}"/></w:rPr><w:t xml:space="preserve">${words.join(' ')}</w:t></w:r>`;
  };
  const paragraph = (value: string) => {
    const [count, note] = value.trim().split(':').map(Number);
    const run = count ? text(count, 22) : '';
    if (note === undefined) return `<w:p><w:pPr><w:spacing w:after="120"/></w:pPr>${run}</w:p>`;
    noteId += 1;
    notes += `<w:footnote w:id="${noteId}"><w:p><w:r><w:rPr><w:sz w:val="20"/></w:rPr><w:footnoteRef/><w:t xml:space="preserve"> </w:t></w:r>${text(note, 20)}</w:p></w:footnote>`;
    return `<w:p><w:pPr><w:spacing w:after="120"/></w:pPr>${run}<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteReference w:id="${noteId}"/></w:r></w:p>`;
  };
  const body = blocks.map((block) => {
    const table = /^T(P?)([mp]?)(\d+)@(\d+),(\d+) (.*)$/.exec(block);
    if (!table) return paragraph(block);
    const [, page, across, width, x, y, content] = table;
    const rows = content!.split(' / ').map((row) => row.split(' | '));
    return `<w:tbl><w:tblPr><w:tblpPr w:leftFromText="142" w:rightFromText="142" w:vertAnchor="${page ? 'page' : 'text'}" w:horzAnchor="${across ? { m: 'margin', p: 'page' }[across] : 'text'}" w:tblpX="${x}" w:tblpY="${y}"/><w:tblW w:w="${Number(width) * rows[0]!.length}" w:type="dxa"/><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid>${`<w:gridCol w:w="${width}"/>`.repeat(rows[0]!.length)}</w:tblGrid>${rows.map((row) =>
      `<w:tr>${row.map((cell) => `<w:tc><w:tcPr><w:tcW w:w="${width}" w:type="dxa"/></w:tcPr>${cell.split(' ; ').map(paragraph).join('')}</w:tc>`).join('')}</w:tr>`).join('')}</w:tbl>`;
  }).join('');
  const separator = (type: string, id: number) =>
    `<w:footnote w:type="${type}" w:id="${id}"><w:p><w:r><w:${type}/></w:r></w:p></w:footnote>`;
  const relation = (id: string, type: string) => `<Relationship Id="${id}" Type="${R}/${type}" Target="${type}.xml"/>`;
  const part = (type: string) => `<Override PartName="/word/${type}.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.${type}+xml"/>`;
  const files: Readonly<Record<string, string>> = {
    'word/document.xml': `<w:document xmlns:w="${W}"><w:body>${body}<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720"/>${columns > 1 ? `<w:cols w:num="${columns}" w:space="720"/>` : ''}</w:sectPr></w:body></w:document>`,
    'word/footnotes.xml': `<w:footnotes xmlns:w="${W}">${separator('separator', -1)}${separator('continuationSeparator', 0)}${notes}</w:footnotes>`,
    'word/settings.xml': `<w:settings xmlns:w="${W}"><w:footnotePr><w:footnote w:id="-1"/><w:footnote w:id="0"/></w:footnotePr>${mode === null ? '' : `<w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="${mode}"/></w:compat>`}</w:settings>`,
    'word/_rels/document.xml.rels': `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${relation('f', 'footnotes')}${relation('s', 'settings')}</Relationships>`,
    '_rels/.rels': `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="d" Type="${R}/officeDocument" Target="word/document.xml"/></Relationships>`,
    '[Content_Types].xml': `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>${part('footnotes')}${part('settings')}</Types>`,
  };
  const encoder = new TextEncoder();
  const archive = new DocxArchive(storeZip(new Map(Object.entries(files).map(([name, xml]) => [name, encoder.encode(xml)]))));
  try {
    return { written, document: normalizeInternalDocumentModel(JSON.parse(new TextDecoder().decode(archive.parse()))).document };
  } finally {
    archive.free();
  }
}

/** Latin advances and line metrics close to those of a serif text face. */
function measureContext(): CanvasRenderingContext2D {
  let font = '10px serif';
  return {
    get font() { return font; },
    set font(value: string) { font = value; },
    measureText(value: string) {
      const size = Number(/(\d+(?:\.\d+)?)px/.exec(font)?.[1] ?? 10);
      return {
        width: [...value].reduce((sum, character) => sum + size * (character === ' ' ? 0.25 : 0.47), 0),
        fontBoundingBoxAscent: size * 0.891,
        fontBoundingBoxDescent: size * 0.216,
        actualBoundingBoxAscent: size * 0.7,
        actualBoundingBoxDescent: size * 0.2,
      } as TextMetrics;
    },
  } as unknown as CanvasRenderingContext2D;
}

/** Every word on the pages. Words that a narrow line cuts are joined again. */
function printedWords(layout: DocumentLayout): string[] {
  const words: string[] = [];
  for (const page of layout.pages) {
    let text = '';
    const seen = new Set<object>();
    const visit = (value: unknown): void => {
      if (!value || typeof value !== 'object' || seen.has(value)) return;
      seen.add(value);
      const node = value as { kind?: string; lines?: ReadonlyArray<{ placements: ReadonlyArray<{ text?: string }> }> };
      if (node.kind === 'paragraph' && node.lines) {
        text += node.lines.map((line) => line.placements.map((placement) => placement.text ?? '').join('')).join('');
      }
      Object.values(value).forEach(visit);
    };
    visit(page.layers);
    words.push(...text.replace(/\s/g, '').match(/w\d{5}/g) ?? []);
  }
  return words;
}

describe('a floating table row with footnotes that is taller than its page', () => {
  // LoadOptions.allowFootnoteContinuation: on unless it is turned off.
  it.each(CASES.flatMap((item) => [true, false].map((continues) => [item[0], continues, item] as const)))(
    'keeps every word of %s (notes continue: %s)', (_name, continues, [, mode, columns, blocks]) => {
      const { written, document } = build(mode, columns, blocks);
      const layout = layoutDocument(document, createLayoutServices(document, {
        measureContext: measureContext(), allowFootnoteContinuation: continues,
      }), { currentDateMs: 0 }) as DocumentLayout;
      expect(printedWords(layout).sort()).toEqual(written);
    });
});

// The place across does not follow the column. Library policy: Word does not cut a positioned table in several columns.
describe('a table positioned from the margin or the page that is cut in two columns', () => {
  it.each([12, 14, 15].flatMap((mode) => ['', ':12'].map((note) => [mode, note] as const)))(
    'goes on on the next page, not over its last part (mode %d, note "%s")', (mode, note) => {
      for (const table of ['Tm1440@100,100', 'TPp1440@1540,8000']) {
        const row = `80${note} | 3`;
        const { written, document } = build(mode, 2, ['60', `${table} ${Array.from({ length: 5 }, () => row).join(' / ')}`, '40']);
        const layout = layoutDocument(document, createLayoutServices(document, {
          measureContext: measureContext(), allowFootnoteContinuation: true,
        }), { currentDateMs: 0 }) as DocumentLayout;
        expect(printedWords(layout).sort()).toEqual(written);
        const parts = layout.pages.map((page) => page.layers.body.filter((node) => node.kind === 'table').map((node) => node.flowBounds));
        expect(parts.filter((page) => page.length > 0).length).toBeGreaterThan(1);
        for (const page of parts) for (const [index, a] of page.entries()) for (const b of page.slice(index + 1)) {
          expect(a.xPt + a.widthPt <= b.xPt || b.xPt + b.widthPt <= a.xPt || a.yPt + a.heightPt <= b.yPt || b.yPt + b.heightPt <= a.yPt).toBe(true);
        }
      }
    });
});
