import { readFile } from 'node:fs/promises';
import { beforeAll, describe, expect, it } from 'vitest';
import init, { DocxArchive } from './wasm/docx_parser.js';
import { storeZip } from './conformance/generate.js';
import { layoutDocument } from './document-layout.js';
import { createLayoutServices } from './layout-runtime.js';
import { tableCellBlockPlacement } from './layout/table-cell-placement.js';
import type { TableLayout } from './layout/types.js';
import { normalizeInternalDocumentModel } from './parser-model.js';

beforeAll(async () => {
  await init({ module_or_path: await readFile(new URL('./wasm/docx_parser_bg.wasm', import.meta.url)) });
});

/** The compatibility mode; 0 leaves the setting out. */
type Mode = 0 | 14 | 15;

/** Notes that no page holds beside their references (library policy: a page
 * gives up room or a page is added before text is lost). Reduced from random
 * documents; every word is on a page once, in the order of the note.
 *
 * A paragraph is its number of words; `@3:20+5` is a note after word 3 with
 * paragraphs of 20 and 5 words, `@3:20t` one that ends in a table, `@3:20n+5n`
 * one whose paragraphs end with `#` and a PAGE field, `20w` one with widow
 * control; `b`/`a` is
 * its space before/after in twips. `T1450` is a table with columns of that
 * width: `/` separates rows (`H` repeats, `C` cannot split), `|` cells and
 * `;` paragraphs; `T1450@text,margin,0,600` positions it (w:vertAnchor,
 * w:horzAnchor, w:tblpX, w:tblpY). `=` ends a section with its type and number of columns. */
const CASES: ReadonlyArray<readonly [string, Mode, 'small' | 'a4', readonly string[]]> = [
  ['a row with a long note', 14, 'small', [
    'T3100 8 | 8@8:242 a200 ; 4',
    '= continuous 2',
  ]],
  ['a second row that starts beside the note of the first', 14, 'small', [
    'T2066 11 | 7 | 3@2:218 b480 a200 / 9 ; 10 | 7@1:1 ; 1 | 45 ; 12',
    '= nextColumn 1',
  ]],
  ['the notes of a header row and of the row below', 14, 'small', [
    'T2066 H 3 | 38@38:22 ; 10 | 6@3:1+0@6:1 ; 10 / 4@1:24@4:16 | 1 a300 | 5@2:1',
    '= continuous 1',
  ]],
  ['a header note carried over the start of the next row', 14, 'small', [
    'T1450 H 11@1:123 b360 | 8 / C 39@24:1 ; 1 | 8 / 6@6:1 | 18',
    '= continuous 2',
  ]],
  ['whole rows with notes in three columns', 15, 'a4', [
    '30@9:15+15',
    'T3008 8 a300 | 1 | 2 / 3 | 53 | 57 b480 a200',
    '14',
    '2 = continuous 1',
    'T1371 C 1@1:1 | 8@7:616 a300 ; 11 a100 / 10 | 1 / C 7@3:1 | 11 ; 3',
    '= continuous 3',
  ]],
  ['a table wider than its column beside the note of the other column', 14, 'small', [
    'T2066 1 | 31@4:119+119 | 34',
    '= continuous 2',
  ]],
  ['a note held for a row that moves to the next page', 15, 'small', [
    'T1450 6 | 1 ; 7 / 11@3:10@4:247 | 9 / 4@1:7 | 8',
    '2 = continuous 2',
    '= continuous 1',
  ]],
  ['a carried note that leaves no room for the next table', 14, 'small', [
    '20@6:1@10:8',
    'T1450 H 1 | 1@1:17 / 6 | 7 ; 7@7:28 / 4 ; 4@4:19 | 45@2:13@45:19 b360 / 10 b360 | 5@3:1 ; 3 / 5 | 10 ; 1 / C 11 ; 36@36:17 | 7',
    '= continuous 2',
  ]],
  ['a whole row that is taller than the page with its notes', 14, 'small', [
    'T1450 H 11 | 8 / C 39@24:20@32:1 ; 1 | 8',
    '= continuous 2',
  ]],
  ['a table after a row that is taller than its page', 14, 'a4', [
    'T1437 H 5 | 9 | 28 / C 5 ; 12 | 9 ; 9 | 47 ; 2',
    'T1437 4@2:391 | 8 ; 3 | 12',
    '2 = continuous 3',
    '= continuous 1',
  ]],
  ['a whole row with three notes in three columns', 15, 'a4', [
    'T1437 C 6@6:604 b360 ; 2@2:206 | 8 | 2@1:1',
    '= nextColumn 3',
  ]],
  ['two notes with a table each', 15, 'small', [
    '2 = nextPage 2',
    '4@1:93t@3:9t',
    '= continuous 2',
  ]],
  ['a long table in a note of the first row', 15, 'a4', [
    '2 = continuous 2',
    'T2156 5@4:217t | 3@3:1 ; 3',
    '2 = continuous 2',
    '= nextPage 1',
  ]],
  ['a note whose row the page gives up after its area is settled', 15, 'a4', [
    'T1437 11@4:60+60 | 9@9:144 | 9 / 3@2:59+59@3:78+78 b240 ; 42@22:65 | 2 | 6@3:110',
    '= continuous 2',
  ]],
  ['a note that waits for a row in the second column', 15, 'a4', [
    'T1437 H 8 b360 a200 | 11@2:31+31 b480 a300 | 7 ; 3@1:71@3:89 / C 15 | 33@8:97+97 a200 | 1 / 10@10:92 | 11@4:45+45 | 11@8:124@10:105 a300 ; 11 a300 / 4 b360 ; 8 | 8 | 9 / 10 ; 9@5:68+68 b360 | 6@1:98@3:86+86@6:76 b120 | 12 keepLines ; 3',
    '10 = continuous 2',
    '= continuous 1',
  ]],
  ['a row with notes and space before its line below other rows with notes', 14, 'a4', [
    '2 b240',
    'T4513 11 | 5@1:1@2:171 / 6 | 9 ; 37@6:12@17:171 / 9 b360 ; 1@1:67 b360 | 4 / 10 | 5@4:106 b360 ; 10 / 7@1:139 | 3',
    '= nextPage 1',
  ]],
  ['the note of a header row that repeats on later pages', 14, 'small', [
    `T3100 H 4@4:30 | 5${' / 8 | 40'.repeat(16)}`,
    '= continuous 1',
  ]],
  ['a row that has no room beside the notes of an earlier column', 0, 'a4', [
    'T1400 C 40@40:150 | 15@15:80 / 40@40:150 | 1 / 40 | 1',
    '= nextPage 3',
  ]],
  // Positioned tables in columns (w:tblpPr), whose rows add no flow advance.
  ['a positioned table with a note below its rows', 14, 'small', [
    'T1100@text,text,100,60 20 / 20@13:2',
    '= continuous 2',
  ]],
  ['a page-placed table that is cut in the room its notes leave', 0, 'small', [
    'T2200@page,text,1,600 20 / 20 / 10 / 20 / 5@5:12 / 5 / 2 / 2 / 5',
    '= continuous 2',
  ]],
  ['a first row that fits beside fewer notes than the table has', 15, 'small', [
    'T2200@text,margin,1,600 20@10:120@20:40 / 5@2:80@5:120',
    '= continuous 2',
  ]],
  ['a page-placed table whose notes the page turns down', 15, 'small', [
    '90',
    '90',
    'T2200@page,margin,1,3000 2@1:120@1:200',
    '= continuous 2',
  ]],
  ['a margin-placed table whose notes would take the whole page', 15, 'small', [
    'T2200@margin,margin,1,600 5@3:120@5:200@5:120',
    '= continuous 2',
  ]],
  ['notes that grow up to a positioned table of the other column', 0, 'small', [
    'T2200@text,text,1,1 20 / 5@2:120@5:120',
    '= continuous 2',
  ]],
  ['a first row of a positioned table above the notes of its next rows', 15, 'small', [
    'T2200@text,text,1,3000 20 / 5@5:200 / 5@5:80 / 5@5:6',
    '= continuous 2',
  ]],
  ['a page-placed table with more notes than a page holds', 15, 'small', [
    'T2700@page,text,1,1 2@1:2@1:2 / 20@20:200 / 5@5:200 / 10@3:120@10:12 / 20 / 20@20:80 / 20@10:25@20:25 / 20@10:6@20:40',
    '= continuous 2',
  ]],
  ['a positioned row with a note that no page holds whole', 15, 'small', [
    '5',
    'T1100@margin,margin,1,1 40 | 10@10:12',
    '= continuous 2',
  ]],
  ['a positioned table that comes back to the page that gave up its note', 15, 'small', [
    'T1450@text,margin,1850,51 8@7:242 ; 1 | 3 ; 2@2:1',
    '= nextPage 2',
  ]],
  ['a positioned table whose notes take its own room', 15, 'small', [
    'T1450@text,margin,500,1551 15@12:9@14:138 ; 11 | 11 / 1 | 11@11:1 ; 12',
    '= nextPage 2',
  ]],
  ['a positioned table whose later row takes the room of the notes before', 15, 'small', [
    'T1450@text,margin,500,1551 15@12:22+22@14:138 keepLines ; 11 b360 a200 keepLines | 11@6:129 b240 a100 / 1@1:87+87 pageBreakBefore | 11@7:128 ; 12@1:146 b120 a300',
    '= nextPage 2',
  ]],
];

/** Their table is wider than its column and lies over the neighbouring one,
 * which has its own notes at the end of the page. */
const WIDE_TABLES = ['a row with a long note', 'a table wider than its column beside the note of the other column',
  'a table after a row that is taller than its page'];
/** Their table is placed on the page, also over the notes of the page
 * (w:vertAnchor page or margin). */
const PAGE_PLACED_TABLES = ['a page-placed table with more notes than a page holds',
  'a page-placed table whose notes the page turns down',
  'a margin-placed table whose notes would take the whole page'];

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PACKAGE = 'http://schemas.openxmlformats.org/package/2006';
const SPACING = '<w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/>';
const fieldChar = (type: string) => `<w:r><w:fldChar w:fldCharType="${type}"/></w:r>`;
const PAGE_FIELD = `<w:r><w:t xml:space="preserve"> #</w:t></w:r>${fieldChar('begin')}<w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r>${fieldChar('separate')}<w:r><w:t>0</w:t></w:r>${fieldChar('end')}`;
const words = (name: string, from: number, to: number): string =>
  Array.from({ length: to - from }, (_, i) => `${name}x${from + i}`).join(' ');

function documentXml(page: 'small' | 'a4', blocks: readonly string[]): { body: string; notes: string } {
  const [width, height, margin] = page === 'a4' ? [11906, 16838, 1440] : [8000, 9000, 900];
  let paragraphs = 0;
  let notes = '';
  let noteCount = 0;
  const noteRun = (value: string) => `<w:r><w:rPr><w:sz w:val="20"/></w:rPr><w:t xml:space="preserve"> ${value}</w:t></w:r>`;
  const note = (lengths: string): string => {
    const id = ++noteCount;
    const name = `f${id}`;
    const mark = '<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteRef/></w:r>';
    let inner = '';
    if (lengths.endsWith('t')) {
      inner = `<w:p>${mark}${noteRun(words(name, 0, 1))}</w:p><w:tbl><w:tblPr><w:tblW w:w="2400" w:type="dxa"/><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid><w:gridCol w:w="2400"/></w:tblGrid>`;
      const count = parseInt(lengths, 10);
      for (let from = 1; from < count; from += 6) {
        inner += `<w:tr><w:tc><w:tcPr><w:tcW w:w="2400" w:type="dxa"/></w:tcPr><w:p>${noteRun(words(name, from, Math.min(count, from + 6)))}</w:p></w:tc></w:tr>`;
      }
      inner += '</w:tbl><w:p/>';
    } else {
      let from = 0;
      lengths.split('+').forEach((length, index) => {
        inner += `<w:p><w:pPr>${length.endsWith('w') ? '<w:widowControl/>' : ''}${SPACING}</w:pPr>${index === 0 ? mark : ''}${noteRun(words(name, from, from += parseInt(length, 10)))}${length.endsWith('n') ? PAGE_FIELD : ''}</w:p>`;
      });
    }
    notes += `<w:footnote w:id="${id}">${inner}</w:footnote>`;
    return `<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteReference w:id="${id}"/></w:r>`;
  };
  const paragraph = (value: string, section = ''): string => {
    const [text, ...options] = value.trim().split(' ');
    const [length, ...references] = text!.split('@');
    const name = `b${paragraphs++}`;
    let runs = '';
    for (let word = 0; word < Number(length); word += 1) {
      runs += `<w:r><w:t xml:space="preserve">${word ? ' ' : ''}${name}x${word}</w:t></w:r>`;
      for (const reference of references) {
        const [at, lengths] = reference.split(':');
        if (Number(at) === word + 1) runs += note(lengths!);
      }
    }
    const space = (key: string) => options.find((option) => new RegExp(`^${key}\\d`).test(option))?.slice(1) ?? '0';
    const flags = ['keepNext', 'keepLines', 'pageBreakBefore'].filter((flag) => options.includes(flag)).map((flag) => `<w:${flag}/>`).join('');
    return `<w:p><w:pPr>${flags}${options.includes('widowControl') ? '<w:widowControl w:val="0"/>' : ''}`
      + `<w:spacing w:before="${space('b')}" w:after="${space('a')}" w:line="240" w:lineRule="auto"/>${section}</w:pPr>${runs}</w:p>`;
  };
  const table = (width: string, position: string | undefined, rows: string): string => {
    const cells = rows.split(' / ').map((row) => row.replace(/^(?:[HC] )*/, '').split(' | '));
    const [vertical, horizontal, x, y] = position?.split(',') ?? [];
    const positioned = position ? `<w:tblpPr w:leftFromText="142" w:rightFromText="142" w:vertAnchor="${vertical}" w:horzAnchor="${horizontal}" w:tblpX="${x}" w:tblpY="${y}"/>` : '';
    return `<w:tbl><w:tblPr>${positioned}<w:tblW w:w="${Number(width) * cells[0]!.length}" w:type="dxa"/><w:tblLayout w:type="fixed"/><w:tblCellMar><w:left w:w="60" w:type="dxa"/><w:right w:w="60" w:type="dxa"/></w:tblCellMar></w:tblPr>`
      + `<w:tblGrid>${`<w:gridCol w:w="${width}"/>`.repeat(cells[0]!.length)}</w:tblGrid>`
      + rows.split(' / ').map((row, index) => `<w:tr><w:trPr>${/^(?:H )?C /.test(row) ? '<w:cantSplit/>' : ''}${row.startsWith('H ') ? '<w:tblHeader/>' : ''}</w:trPr>`
        + cells[index]!.map((cell) => `<w:tc><w:tcPr><w:tcW w:w="${width}" w:type="dxa"/></w:tcPr>${cell.split(' ; ').map((value) => paragraph(value)).join('')}</w:tc>`).join('')
        + '</w:tr>').join('') + '</w:tbl>';
  };
  const section = (value: string): string => {
    const [type, columns] = value.trim().split(' ');
    return `<w:sectPr><w:type w:val="${type}"/><w:pgSz w:w="${width}" w:h="${height}"/><w:pgMar w:top="${margin}" w:right="${margin}" w:bottom="${margin}" w:left="${margin}" w:header="400" w:footer="400" w:gutter="0"/><w:cols w:num="${columns}" w:space="400"/></w:sectPr>`;
  };
  const body = blocks.map((block) => {
    if (block.startsWith('=')) return section(block.slice(1));
    const at = /^T(\d+)(?:@(\S+))? (.*)$/.exec(block);
    if (at) return table(at[1]!, at[2], at[3]!);
    const [value, end] = block.split('=');
    return paragraph(value!, end ? section(end) : '');
  }).join('');
  return { body, notes };
}

function render(mode: Mode, page: 'small' | 'a4', blocks: readonly string[], kind: 'footnote' | 'endnote' = 'footnote') {
  const { body, notes } = documentXml(page, blocks);
  const separator = (id: number, type: string) => `<w:footnote w:type="${type}" w:id="${id}"><w:p><w:pPr>${SPACING}</w:pPr><w:r><w:${type}/></w:r></w:p></w:footnote>`;
  const override = (part: string, type = part) =>
    `<Override PartName="/word/${part}.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.${type}+xml"/>`;
  const relationship = (id: string, type: string, target: string) => `<Relationship Id="${id}" Type="${R}/${type}" Target="${target}"/>`;
  const files: Record<string, string> = {
    '[Content_Types].xml': `<Types xmlns="${PACKAGE}/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>`
      + `${override('document', 'document.main')}${override('settings')}${override('styles')}${override('footnotes')}</Types>`,
    '_rels/.rels': `<Relationships xmlns="${PACKAGE}/relationships">${relationship('d', 'officeDocument', 'word/document.xml')}</Relationships>`,
    'word/_rels/document.xml.rels': `<Relationships xmlns="${PACKAGE}/relationships">${['settings', 'styles', 'footnotes'].map((part) => relationship(part, part, `${part}.xml`)).join('')}</Relationships>`,
    'word/document.xml': `<w:document xmlns:w="${W}"><w:body>${body}</w:body></w:document>`,
    'word/settings.xml': `<w:settings xmlns:w="${W}"><w:footnotePr><w:footnote w:id="-1"/><w:footnote w:id="0"/></w:footnotePr>${mode ? `<w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="${mode}"/></w:compat>` : ''}</w:settings>`,
    'word/styles.xml': `<w:styles xmlns:w="${W}"><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Face" w:hAnsi="Face" w:eastAsia="Face" w:cs="Face"/><w:sz w:val="22"/></w:rPr></w:rPrDefault></w:docDefaults></w:styles>`,
    'word/footnotes.xml': `<w:footnotes xmlns:w="${W}">${separator(-1, 'separator')}${separator(0, 'continuationSeparator')}${notes}</w:footnotes>`,
  };
  const archive = new DocxArchive(storeZip(new Map(Object.entries(files).map(([name, xml]) =>
    [name.replace('footnote', kind), new TextEncoder().encode(xml.replaceAll('footnote', kind))]))));
  let model;
  try {
    model = normalizeInternalDocumentModel(JSON.parse(new TextDecoder().decode(archive.parse()))).document;
  } finally { archive.free(); }
  let font = '10px serif';
  const context = {
    get font() { return font; }, set font(value: string) { font = value; }, letterSpacing: '0px', fontKerning: 'normal',
    measureText: (text: string) => {
      const px = parseFloat(/(\d+(?:\.\d+)?)px/.exec(font)?.[1] ?? '10');
      const width = [...text].reduce((sum, character) => sum + (character === ' ' ? 0.25 : 0.5) * px, 0);
      return { width, actualBoundingBoxLeft: 0, actualBoundingBoxRight: width, fontBoundingBoxAscent: px * 0.9,
        fontBoundingBoxDescent: px * 0.25, actualBoundingBoxAscent: px * 0.7, actualBoundingBoxDescent: px * 0.2 };
    },
  } as unknown as CanvasRenderingContext2D;
  const pages = layoutDocument(model, createLayoutServices(model, { measureContext: context, allowFootnoteContinuation: true }), { currentDateMs: 0 }).pages;
  return { pages, body, notes };
}

interface Word { readonly word: string; readonly page: number; readonly topPt: number; readonly bottomPt: number;
  readonly leftPt: number; readonly rightPt: number }

/** The words that the text of a layer paints, where the page paints them. */
function wordsOf(pages: ReturnType<typeof render>['pages'], layer: 'body' | 'notes'): Word[] {
  const found: Word[] = [];
  pages.forEach((page, pageIndex) => {
    const walk = (value: unknown, dxPt: number, dyPt: number, endPt: number): void => {
      if (value === null || typeof value !== 'object') return;
      if (Array.isArray(value)) { value.forEach((entry) => walk(entry, dxPt, dyPt, endPt)); return; }
      const node = value as Record<string, unknown>;
      if (node.kind === 'text' && typeof node.text === 'string' && node.bounds) {
        const bounds = node.bounds as Readonly<{ xPt: number; yPt: number; widthPt: number; heightPt: number }>;
        const topPt = bounds.yPt + dyPt;
        if (topPt >= endPt - 1) return;
        for (const [word] of node.text.matchAll(/[bf]\d+x\d+/g)) {
          found.push({ word, page: pageIndex, topPt, bottomPt: topPt + bounds.heightPt,
            leftPt: bounds.xPt + dxPt, rightPt: bounds.xPt + dxPt + bounds.widthPt });
        }
        return;
      }
      if (node.kind === 'table') {
        const table = value as TableLayout;
        const clipPt = table.clipBounds ? Math.min(endPt, table.clipBounds.yPt + table.clipBounds.heightPt + dyPt) : endPt;
        for (const row of table.rows) for (const cell of row.cells) for (const block of cell.blocks) {
          const at = tableCellBlockPlacement(cell, block);
          walk(block.layout, dxPt + at.xPt - block.layout.flowBounds.xPt, dyPt + at.yPt - block.layout.flowBounds.yPt, cell.contentClipBounds
            ? Math.min(clipPt, cell.contentClipBounds.yPt + cell.contentClipBounds.heightPt + dyPt) : clipPt);
        }
        return;
      }
      for (const [key, entry] of Object.entries(node)) if (key !== 'source') walk(entry, dxPt, dyPt, endPt);
    };
    walk(page.layers[layer], 0, 0, Number.POSITIVE_INFINITY);
  });
  return found;
}

describe('notes that no page holds beside their references', () => {
  it.each(CASES)('%s', (name, mode, page, blocks) => {
    const { pages, body, notes } = render(mode, page, blocks);
    const placedNotes = wordsOf(pages, 'notes');
    const placedBody = wordsOf(pages, 'body');
    const header = new Set((body.match(/<w:tr><w:trPr>(?:<w:cantSplit\/>)?<w:tblHeader\/>.*?<\/w:tr>/g) ?? [])
      .flatMap((row) => [...row.matchAll(/b\d+x\d+/g)].map((match) => match[0])));
    const expected = (xml: string) => [...xml.matchAll(/[bf]\d+x\d+/g)].map((match) => match[0]);
    expect(new Set(placedNotes.map(({ word }) => word))).toEqual(new Set(expected(notes)));
    expect(new Set(placedBody.map(({ word }) => word))).toEqual(new Set(expected(body)));
    const once = placedNotes.map(({ word }) => word);
    for (const id of new Set(once.map((word) => word.split('x')[0]!))) {
      expect(once.filter((word) => word.startsWith(`${id}x`))).toEqual(expected(notes).filter((word) => word.startsWith(`${id}x`)));
    }
    const bodyOnce = placedBody.filter(({ word }) => !header.has(word)).map(({ word }) => word);
    expect(bodyOnce.length).toBe(new Set(bodyOnce).size);
    const [heightPt, marginPt] = page === 'a4' ? [16838 / 20, 72] : [450, 45];
    for (const { word, topPt, bottomPt } of placedNotes) {
      expect(bottomPt, word).toBeLessThanOrEqual(heightPt - marginPt + 1);
      expect(topPt, word).toBeGreaterThanOrEqual(marginPt - 1);
    }
    if (WIDE_TABLES.includes(name) || PAGE_PLACED_TABLES.includes(name)) return;
    const covered = placedNotes.filter((note) => placedBody.some((text) => text.page === note.page
      && Math.min(text.bottomPt, note.bottomPt) - Math.max(text.topPt, note.topPt) > 2
      && Math.min(text.rightPt, note.rightPt) - Math.max(text.leftPt, note.leftPt) > 1));
    expect(covered.map(({ word }) => word)).toEqual([]);
  });
});

describe('a note longer than a page', () => {
  /** The pages that hold words of a layer; the second of two columns is a half more. */
  const regions = (words: readonly Word[], columns: number) =>
    words.map(({ word, page, leftPt }) => ({ word, at: page + (columns === 2 && leftPt > 200 ? 0.5 : 0) }));

  // Windows Word: 48 cases per mode, notes of 18 to 45 lines on pages of 19.
  it.each([[14, 1], [15, 1], [14, 2]] as const)('has the pages alone that hold only its middle (mode %i, %i columns)', (mode, columns) => {
    let middles = 0;
    // The last lines of the note move from page to page.
    const [from, step] = columns === 1 ? [620, 7] : [250, 3];
    for (let length = from; length < from + 20 * step; length += step) {
      const { pages } = render(mode, 'small', [...Array(20).fill('2'), `3@3:${length}w`, ...Array(12).fill('2'), `= continuous ${columns}`]);
      const notes = regions(wordsOf(pages, 'notes'), columns).map(({ at }) => at);
      const body = new Set(regions(wordsOf(pages, 'body'), columns).map(({ at }) => at));
      for (const at of new Set(notes)) if (at > notes[0]! && at < notes.at(-1)!) { middles += 1; expect(body.has(at), `${length} ${at}`).toBe(false); }
    }
    expect(middles).toBeGreaterThan(5);
    // Twenty layouts: more than the default 5 s on a loaded CI runner.
  }, 30_000);

  // Windows Word, mode 14: rows at the end of the first of two columns.
  it('starts beside the line of its reference in the next column', () => {
    const { pages } = render(14, 'small', [...Array(27).fill('1'), 'T1450 1@1:700 | 1 / 1 | 1 / 1 | 1', '1', '= continuous 2']);
    const body = regions(wordsOf(pages, 'body'), 2).filter(({ word }) => Number(/^b(\d+)/.exec(word)![1]) >= 27);
    const notes = regions(wordsOf(pages, 'notes'), 2);
    expect(notes[0]!.at).toBe(0.5);
    expect(body.map(({ at }) => at)).toEqual([0.5, 0.5, ...Array(5).fill(notes.at(-1)!.at)]);
  });
});

describe('a PAGE field in a note', () => {
  // Windows Word prints the page of the reference on every page of the note.
  const LONG = '3@3:120n+200n+260n+2n';
  it.each([
    ['footnote', 14, 1], ['footnote', 15, 1], ['footnote', 15, 2], ['endnote', 14, 1], ['endnote', 15, 1], ['endnote', 15, 2],
  ] as const)('shows the page of its reference (%s, mode %i, %i columns)', (kind, mode, columns) => {
    const { pages } = render(mode, 'small', ['4', `${LONG} pageBreakBefore`, '2 pageBreakBefore', `= continuous ${columns}`], kind);
    const numbers: string[] = [];
    const notePages = new Set<number>();
    pages.forEach((page, pageIndex) => {
      let text = '';
      const walk = (value: unknown): void => {
        if (value === null || typeof value !== 'object') return;
        const node = value as Record<string, unknown>;
        if (node.kind === 'text' && typeof node.text === 'string') { text += node.text; return; }
        for (const [key, entry] of Object.entries(node)) if (key !== 'source') walk(entry);
      };
      walk(page.layers.notes);
      if (text.includes('#')) notePages.add(pageIndex);
      numbers.push(...[...text.matchAll(/#(\d)/g)].map((match) => match[1]!));
    });
    expect(notePages.size).toBeGreaterThan(1);
    expect(numbers).toEqual(['2', '2', '2', '2']);
  });
});
