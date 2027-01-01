import { readFile } from 'node:fs/promises';
import { beforeAll, expect, it, vi } from 'vitest';
import { PendingNoteQueue } from './layout/pending-note-queue.js';
import init, { DocxArchive } from './wasm/docx_parser.js';
import { storeZip } from './conformance/generate.js';
import { normalizeInternalDocumentModel, type InternalDocxDocumentModel } from './parser-model.js';
import { createLayoutServices } from './layout-runtime.js';
import { footnoteIdsInRetainedSlice } from './layout/note-reference-ownership.js';
import { layoutDocument } from './document-layout.js';
import { layoutDocumentInput } from './layout/document.js';
import { layoutSourceStoreOf } from './layout/runtime-state.js';
import { layoutSourceStore } from './layout-source-model-adapter.js';
import * as paginationWorkBudget from './layout/pagination-work-budget.js';
import * as resourceBudgets from './layout/resource-budgets.js';
import type { LayoutOptions } from './layout/options.js';
import type { DocxDocumentModel } from './types.js';
import type { DocumentLayout, NoteLayout, PaintNode } from './layout/types.js';

beforeAll(async () => {
  await init({ module_or_path: await readFile(new URL('./wasm/docx_parser_bg.wasm', import.meta.url)) });
});

// Exact authored line heights isolate admission and source ownership. These
// synthetic glyph metrics are not an Office pagination or font-fidelity oracle.
// No separator story is authored, so the band is the library's 6pt
// missing-story policy.
const context = {
  font: '10px Arial', letterSpacing: '0px', fontKerning: 'none',
  measureText: (text: string) => ({
    width: [...text].length * 6,
    fontBoundingBoxAscent: 8, fontBoundingBoxDescent: 2,
    actualBoundingBoxAscent: 8, actualBoundingBoxDescent: 2,
  }),
} as unknown as CanvasRenderingContext2D;

/** `referenceLines[i]` is the body line (0-based) that references note i+1;
 * every reference opens the first line unless stated. */
const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

function parse(body: string, footnotes: string, settings?: string, header?: string): DocxDocumentModel {
  const settingsPart = settings === undefined ? [] : [
    ['word/settings.xml', `<w:settings xmlns:w="${W}">${settings}</w:settings>`] as const,
  ];
  const headerPart = header === undefined ? [] : [
    ['word/header1.xml', `<w:hdr xmlns:w="${W}">${header}</w:hdr>`] as const,
  ];
  const files = new Map([
    ['[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>'
      + ['document.main', 'footnotes', ...(settingsPart.length ? ['settings'] : []), ...(header === undefined ? [] : ['header1'])].map(type =>
        `<Override PartName="/word/${type.split('.')[0]}.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.${type.replace('header1', 'header')}+xml"/>`).join('') + '</Types>'],
    ['_rels/.rels', `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="doc" Type="${R}/officeDocument" Target="word/document.xml"/></Relationships>`],
    ['word/_rels/document.xml.rels', `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="notes" Type="${R}/footnotes" Target="footnotes.xml"/>`
      + (settingsPart.length ? `<Relationship Id="settings" Type="${R}/settings" Target="settings.xml"/>` : '')
      + (header === undefined ? '' : `<Relationship Id="header" Type="${R}/header" Target="header1.xml"/>`) + '</Relationships>'],
    ['word/document.xml', `<w:document xmlns:w="${W}" xmlns:r="${R}"><w:body>${body}</w:body></w:document>`],
    ['word/footnotes.xml', `<w:footnotes xmlns:w="${W}">${footnotes}</w:footnotes>`],
    ...settingsPart, ...headerPart,
  ]);
  const archive = new DocxArchive(storeZip(new Map([...files].map(([name, xml]) => [name, new TextEncoder().encode(xml)]))));
  try {
    return normalizeInternalDocumentModel(JSON.parse(new TextDecoder().decode(archive.parse()))).document;
  } finally {
    archive.free();
  }
}

function text(block: PaintNode): string {
  return block.kind === 'paragraph'
    ? block.lines.flatMap(line => line.placements.filter(run => run.kind === 'text').map(run => run.text)).join('')
    : '';
}

function notesByPage(layout: DocumentLayout): string[][] {
  return layout.pages.map(page => notesOnPage(page).map(note => note.story.blocks.map(text).join('')));
}

function bodyByPage(layout: DocumentLayout): string[][] {
  return layout.pages.map(page => page.layers.body.map(text));
}

function notesOnPage(page: DocumentLayout['pages'][number]): NoteLayout[] {
  return page.layers.notes.filter((node): node is NoteLayout => node.kind === 'note');
}

function render(model: DocxDocumentModel, continuation = true): DocumentLayout {
  return layoutDocument(model, createLayoutServices(model, {
    measureContext: context, allowFootnoteContinuation: continuation,
  }), { currentDateMs: 0 });
}

const sequence = (prefix: string, count: number) => Array.from({ length: count }, (_, index) =>
  prefix + String(index + 1).padStart(2, '0')).join('');

const run = (text: string) => `<w:r><w:t>${text}</w:t></w:r>`;
const ref = (id: number) => `<w:r><w:footnoteReference w:id="${id}"/></w:r>`;
const exactLine = (runs: string, heightPt = 18) => '<w:p><w:pPr>'
  + `<w:spacing w:before="0" w:after="0" w:line="${heightPt * 20}" w:lineRule="exact"/>`
  + '<w:widowControl w:val="0"/></w:pPr>' + runs + '</w:p>';
const a4Geometry = '<w:pgSz w:w="11906" w:h="16838"/>'
  + '<w:pgMar w:top="1200" w:bottom="1600" w:left="800" w:right="1800"/>';

const mode15 = '<w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat>';
const mode14 = mode15.replace('"15"', '"14"');
const noteXml = (id: number, content: string) => `<w:footnote w:id="${id}">${content}</w:footnote>`;
const tableXml = (rows: string[][], cellWidthPt: number) => {
  const cellTwips = cellWidthPt * 20;
  return `<w:tbl><w:tblPr><w:tblW w:w="${rows[0]!.length * cellTwips}" w:type="dxa"/><w:tblLayout w:type="fixed"/></w:tblPr>`
    + '<w:tblGrid>' + rows[0]!.map(() => `<w:gridCol w:w="${cellTwips}"/>`).join('') + '</w:tblGrid>'
    + rows.map(row => '<w:tr><w:trPr><w:trHeight w:val="800" w:hRule="exact"/></w:trPr>'
      + row.map(p => `<w:tc><w:tcPr><w:tcW w:w="${cellTwips}" w:type="dxa"/></w:tcPr>${p}</w:tc>`).join('')
      + '</w:tr>').join('') + '</w:tbl>';
};


// Note 2 starts beside note 1, whose tail fills the following pages; note 2's
// tail waits behind it when a later line refers to note 2 again.
it.each([['', undefined], ['', mode14], ['', mode15], ['<w:cols w:num="2"/>', mode14], ['<w:cols w:num="2"/>', mode15]])(
  'prints a waiting footnote tail once when its note is referenced again (#2384) (%s %s)', (columns, mode) => {
    const body = exactLine(run('A') + ref(1)) + exactLine(run('B') + ref(2))
      + Array.from({ length: 40 }, (_, i) => exactLine(run(`C${i + 1}`) + (i === 30 ? ref(2) : ''))).join('')
      + `<w:sectPr>${a4Geometry}${columns}</w:sectPr>`;
    const one = Array.from({ length: 6 }, (_, i) => exactLine(run(`L${i + 1}`), 390)).join('');
    const layout = render(parse(body, noteXml(1, one) + noteXml(2, exactLine(run('H'), 200) + exactLine(run('T'), 390)), mode));
    const placements = layout.pages.flatMap(page => notesOnPage(page)
      .filter(note => note.source.storyInstance === '2').map(note => note.story.blocks.map(text).join('')));
    expect(placements.join('')).toBe('HT');
  });

// Each page refers to several notes whose short heads fit on it and whose
// tall tails wait for later pages, one tail a page, so the queue grows by a
// few notes a page. With `twoColumns`, the section has two mode 15 columns
// and its page-wide note area takes the waiting queue.
// With `nextSection`, a nextPage section of the same layout follows and waits
// until the queue ends (WORD_PAGE_SECTION_AFTER_FOOTNOTE_TAILS).
function growingQueue(count: number, twoColumns: boolean, nextSection = false) {
  const cols = twoColumns ? '<w:cols w:num="2"/>' : '';
  const body = Array.from({ length: count }, (_, i) => exactLine(run(`B${i + 2}`) + ref(i + 2))
    + Array.from({ length: 3 }, () => exactLine(run('x'))).join('')).join('')
    + (nextSection
      ? `<w:p><w:pPr><w:sectPr>${a4Geometry}${cols}</w:sectPr></w:pPr></w:p>` + exactLine(run('Next'))
        + `<w:sectPr><w:type w:val="nextPage"/>${a4Geometry}${cols}</w:sectPr>`
      : `<w:sectPr>${a4Geometry}${cols}</w:sectPr>`);
  const notes = Array.from({ length: count }, (_, i) => noteXml(i + 2,
    exactLine(run(`H${i + 2}`), 10) + exactLine(run(`T${i + 2}`), 390) + exactLine(run(`U${i + 2}`), 390))).join('');
  return parse(body, notes, twoColumns ? mode15 : undefined);
}

it.each([
  { name: 'a one-column band', twoColumns: false, nextSection: false },
  { name: 'a page-wide mode 15 note area', twoColumns: true, nextSection: false },
  { name: 'a same-layout mode 15 nextPage section', twoColumns: true, nextSection: true },
])('works the waiting note queue from its front in $name (#2377)', ({ twoColumns, nextSection }) => {
  const reads: number[] = [];
  for (const count of [20, 40, 80]) {
    const at = vi.spyOn(PendingNoteQueue.prototype, 'at');
    const layout = render(growingQueue(count, twoColumns, nextSection));
    reads.push(at.mock.calls.length);
    at.mockRestore();
    // Every note prints whole, once.
    for (let id = 2; id < count + 2; id += 1) {
      expect(layout.pages.flatMap(page => notesOnPage(page).filter(note => note.source.storyInstance === String(id))
        .map(note => note.story.blocks.map(text).join(''))).join('')).toBe(`H${id}T${id}U${id}`);
    }
    if (twoColumns) expect(layout.pages.filter(page => page.section.columns.length === 2).length).toBeGreaterThan(count / 4);
    if (nextSection) {
      const next = layout.pages.findIndex(page => page.layers.body.map(text).includes('Next'));
      expect(next).toBe(layout.pages.length - 1);
      expect(notesOnPage(layout.pages[next]!)).toEqual([]);
    }
  }
  // Queue reads grow with the notes (twice), not with notes × pages (four
  // times).
  expect(reads[2]! / reads[1]!).toBeLessThan(2.6);
}, 60_000);

// A tail the page's own trial queued is not a note waiting from a closed
// page: the table that refers to it is laid out again with its note.
it('keeps a table whose own long footnote fits on its page with that note (#2384)', () => {
  const body = exactLine(run('Intro'))
    + tableXml([[exactLine(run('Cell') + ref(1))], [exactLine(run('Second'))]], 200)
    + exactLine(run('After'))
    + `<w:sectPr>${a4Geometry}<w:cols w:num="2"/><w:docGrid w:type="lines" w:linePitch="360"/></w:sectPr>`;
  const note = Array.from({ length: 60 }, (_, i) => `<w:p>${run(`N${i + 1}`)}</w:p>`).join('');
  const layout = render(parse(body, noteXml(1, note), mode15));
  const first = layout.pages[0]!;
  expect(notesOnPage(first).map(n => n.story.blocks.map(text).join('')).join(''))
    .toBe(Array.from({ length: 60 }, (_, i) => `N${i + 1}`).join(''));
  expect(first.layers.body.some(block => block.kind === 'table')).toBe(true);
});

// docx-077 (Windows and Mac Word PDFs, mode 15) and Windows Word controls of
// modes 14 and 15 with every start type and column change: a one-column nextPage
// section follows a two-column page whose note continues. The tail takes the
// following page in the outgoing section, in both of its note columns, with
// no body text; the new section starts after it.
const longNote = (count: number) => Array.from({ length: count }, (_, i) => exactLine(run(`N${i + 1}`), 18)).join('');
const longNoteText = (count: number) => Array.from({ length: count }, (_, i) => `N${i + 1}`).join('');
const W15 = 'http://schemas.microsoft.com/office/word/2012/wordml';
function sectionAfterTail(
  incoming: string, incomingStart: string | null = 'nextPage', outgoing = '',
  settings: string | undefined = mode15, nextRuns = run('Next'),
  { after = '', noteLines = 120, ownMark = true }: { after?: string; noteLines?: number; ownMark?: boolean } = {},
) {
  const mark = `<w:sectPr xmlns:w15="${W15}">${outgoing}${a4Geometry}<w:cols w:num="${ownMark ? 2 : 1}"/></w:sectPr></w:pPr>`;
  // Without `ownMark` the one-column section ends with the reference.
  const body = (ownMark ? exactLine(run('A') + ref(1)) + `<w:p><w:pPr>${mark}</w:p>`
    : exactLine(run('A') + ref(1)).replace('</w:pPr>', mark))
    + exactLine(nextRuns)
    + after
    + `<w:sectPr xmlns:w15="${W15}">${incomingStart === null ? '' : `<w:type w:val="${incomingStart}"/>`}`
    + `${a4Geometry}${incoming}</w:sectPr>`;
  return parse(body, noteXml(1, longNote(noteLines)) + noteXml(2, exactLine(run('M'))), settings);
}

/** The earlier behaviour: the incoming section's first page takes the tail. */
function expectIncomingPageTakesTail(layout: DocumentLayout) {
  const bodies = bodyByPage(layout);
  const next = bodies.findIndex(lines => lines.includes('Next'));
  expect(next).toBeGreaterThan(0);
  expect(bodies.slice(1, next).every(lines => lines.every(line => line === ''))).toBe(true);
  expect(next).toBe(bodies.findIndex((_, i) => i > 0 && layout.pages[i]!.layers.body.length > 0));
  expect(notesOnPage(layout.pages[next]!).length).toBeGreaterThan(0);
  expect(notesByPage(layout).flat().join('')).toBe(longNoteText(120));
}

// §17.6.22: an omitted w:type is a nextPage break, as Word itself writes
// one, so the rule does not ask whether the type was authored.
it.each([
  { name: 'an authored nextPage type', start: 'nextPage' },
  { name: 'an omitted type', start: null },
])('starts a nextPage section after the outgoing note tail ends ($name)', ({ start }) => {
  const layout = render(sectionAfterTail('', start));
  const bodies = bodyByPage(layout);
  const next = bodies.findIndex(lines => lines.includes('Next'));
  expect(next).toBeGreaterThan(1);
  for (let page = 1; page < next; page += 1) {
    expect(bodies[page]!.filter(line => line !== '')).toEqual([]);
    const page2 = layout.pages[page]!;
    expect(page2.section.columns.length).toBe(2);
    // The tail fills both note columns of the outgoing section.
    const xs = new Set(notesOnPage(page2).map(note => Math.round(note.flowBounds.xPt)));
    expect([...xs].sort((a, b) => a - b)).toEqual(page2.section.columns.map(column => Math.round(column.xPt)));
  }
  expect(notesByPage(layout).slice(0, next).flat().join('')).toBe(longNoteText(120));
  expect(notesByPage(layout)[next]).toEqual([]);
});

it.each([
  { name: 'the same column count', incoming: '<w:cols w:num="2"/>', start: 'nextPage' },
  { name: 'the same column count, mode 14', incoming: '', start: 'nextPage', settings: mode14 },
  { name: 'another column count, mode 14', incoming: '<w:cols w:num="2"/>', start: 'nextPage', settings: mode14 },
  { name: 'an authored w15:footnoteColumns', incoming: '<w15:footnoteColumns w:val="2"/>', start: 'nextPage' },
  { name: 'an oddPage start', incoming: '', start: 'oddPage' },
  { name: 'an evenPage start', incoming: '', start: 'evenPage' },
])('ends the outgoing note tail before a section with $name', ({ incoming, start, settings }) => {
  // The tail leaves room below it on its last page.
  const [ownMark, noteLines] = settings === mode14 ? [false, 60] : [true, 100];
  const layout = render(sectionAfterTail(incoming, start, '', settings, run('Next'), { noteLines, ownMark }));
  const next = bodyByPage(layout).findIndex(lines => lines.includes('Next'));
  expect(next).toBeGreaterThan(1);
  expect(notesByPage(layout).slice(0, next).flat().join('')).toBe(longNoteText(noteLines));
  expect(notesByPage(layout)[next]).toEqual([]);
  // The empty page of a parity start comes after the last tail page.
  const lastTail = notesByPage(layout).reduce((last, notes, page) => (notes.length > 0 ? page : last), 0);
  const parity = start === 'oddPage' ? 0 : 1;
  expect(next - lastTail).toBe(start === 'nextPage' || (lastTail + 1) % 2 === parity ? 1 : 2);
});

// docx-074: Word's PDFs show no tail page between vertical sections.
it('keeps the waiting tail on the incoming page for vertical (tbRl) sections', () => {
  const direction = '<w:textDirection w:val="tbRl"/>';
  expectIncomingPageTakesTail(render(sectionAfterTail(direction, 'nextPage', direction)));
});

// A continuous section between the two-column section and the nextPage
// section shares the two-column section's page and refers to the long note.
// It is the outgoing section: its note ends before the next section starts.
it('ends a note before the page after an intervening continuous section of three columns', () => {
  const body = exactLine(run('A'))
    + `<w:p><w:pPr><w:sectPr>${a4Geometry}<w:cols w:num="2"/></w:sectPr></w:pPr></w:p>`
    + exactLine(run('Mid') + ref(1))
    + `<w:p><w:pPr><w:sectPr><w:type w:val="continuous"/>${a4Geometry}<w:cols w:num="3"/></w:sectPr></w:pPr></w:p>`
    + exactLine(run('Next'))
    + `<w:sectPr><w:type w:val="nextPage"/>${a4Geometry}<w:cols w:num="2"/></w:sectPr>`;
  const layout = render(parse(body, noteXml(1, longNote(120)), mode15));
  const bodies = bodyByPage(layout);
  const next = bodies.findIndex(lines => lines.includes('Next'));
  expect(bodies.findIndex(lines => lines.some(line => line.startsWith('Mid')))).toBe(0);
  expect(next).toBeGreaterThan(1);
  expect(notesOnPage(layout.pages[next]!)).toEqual([]);
  expect(notesByPage(layout).slice(0, next).flat().join('')).toBe(longNoteText(120));
}, 30_000);

// The second case admits a new note beside the repeated reference, so the
// incoming page is laid out again from its checkpoint.
it.each([
  { name: 'alone', refs: ref(1), own: [] },
  { name: 'beside a new note', refs: ref(1) + ref(2), own: ['M'] },
])('prints a drained note once when the incoming section refers to it again $name', ({ refs, own }) => {
  const layout = render(sectionAfterTail('', 'nextPage', '', mode15, run('Next') + refs));
  const next = bodyByPage(layout).findIndex(lines => lines.some(line => line.startsWith('Next')));
  expect(next).toBeGreaterThan(1);
  expect(notesByPage(layout).slice(0, next).flat().join('')).toBe(longNoteText(120));
  expect(notesByPage(layout).slice(next)).toEqual([own]);
});

// A later page of the incoming section refers to the drained note again: the
// note was printed whole before the section, so it is not started again.
it('prints a drained note once when a later page of the incoming section refers to it again', () => {
  const after = Array.from({ length: 60 }, (_, i) => exactLine(run(`F${i}`))).join('') + exactLine(run('Again') + ref(1));
  const layout = render(sectionAfterTail('', 'nextPage', '', mode15, run('Next'), { after }));
  const bodies = bodyByPage(layout);
  const next = bodies.findIndex(lines => lines.includes('Next'));
  const again = bodies.findIndex(lines => lines.some(line => line.startsWith('Again')));
  expect(again).toBeGreaterThan(next);
  expect(notesByPage(layout).slice(0, next).flat().join('')).toBe(longNoteText(120));
  expect(notesByPage(layout).slice(next).flat()).toEqual([]);
});

// The drained tail pages do not scan the incoming body for page anchors, so
// the scan count does not grow with the number of tail pages.
function incomingAnchorScans(tailLines: number): { reads: number; tailPages: number } {
  const incoming = Array.from({ length: 300 }, (_, i) => exactLine(run(`P${i}`))).join('');
  const model = parse(exactLine(run('A') + ref(1))
    + `<w:p><w:pPr><w:sectPr>${a4Geometry}<w:cols w:num="2"/></w:sectPr></w:pPr></w:p>`
    + incoming
    + `<w:sectPr><w:type w:val="nextPage"/>${a4Geometry}</w:sectPr>`,
  noteXml(1, longNote(tailLines)), mode15);
  let reads = 0;
  const services = createLayoutServices(model, { measureContext: context, allowFootnoteContinuation: true });
  const input = (layoutSourceStoreOf(services) ?? layoutSourceStore(model)).bodyLayoutInput;
  const counted = {
    ...input,
    sequence: input.sequence.map(entry => entry.kind === 'body-block' && entry.block.kind === 'paragraph'
      ? { ...entry, block: Object.defineProperty({ ...entry.block }, 'pageOwnedAnchorOccurrenceIds', {
        get: () => { reads += 1; return undefined; }, enumerable: true,
      }) }
      : entry),
  } as typeof input;
  const layout = layoutDocumentInput(counted, services, { currentDateMs: 0 } as LayoutOptions);
  const tailPages = bodyByPage(layout).findIndex(lines => lines.includes('P0')) - 1;
  expect(notesByPage(layout).flat().join('')).toBe(longNoteText(tailLines));
  return { reads, tailPages };
}

it('does not scan the incoming body for anchors on each drained tail page', () => {
  const short = incomingAnchorScans(300);
  const long = incomingAnchorScans(900);
  expect(long.tailPages).toBeGreaterThan(short.tailPages + 3);
  expect(long.reads).toBe(short.reads);
}, 60_000);

// A note reserve moves the usable end of the pages it lands on. Only a
// clearing break (§17.3.3.1 w:clear) reads that end, so a chain of plain
// paragraphs must reacquire exactly as often as before the clear stop existed
// (#2562): the count below is the merge-base count of this document.
it('does not reacquire a keep-with-next chain when a note reserve moves the usable end', () => {
  const misses: { misses: number }[] = [];
  const createBudget = paginationWorkBudget.createPaginationWorkBudget;
  const factory = vi.spyOn(paginationWorkBudget, 'createPaginationWorkBudget').mockImplementation(source => {
    const budget = createBudget(source);
    misses.push(budget);
    return budget;
  });
  try {
    const body = Array.from({ length: 40 }, (_, i) => exactLine(run(`body ${i}`) + (i === 5 ? ref(1) : ''), 19))
      .join('').replaceAll('<w:pPr>', '<w:pPr><w:keepNext/>');
    const model = parse(body + `<w:sectPr>${a4Geometry}</w:sectPr>`, noteXml(1, exactLine(run('note 0'))), mode15);
    render(model);
  } finally {
    factory.mockRestore();
  }
  expect(misses.reduce((sum, budget) => sum + budget.misses, 0)).toBe(47);
});

// docx-147 (Word for Windows): each piece of the note of a covered page stands
// at the bottom of the body, over the header.
it('keeps a footnote at the page bottom where the header covers the body band', () => {
  const bodyEndPt = 841.9 - 80;
  const geometry = a4Geometry.replace('w:right', 'w:header="0" w:right');
  const section = (refs: string) => `<w:sectPr>${refs}${geometry}</w:sectPr>`;
  const layout = render(parse(
    exactLine(run('A') + ref(1)) + `<w:p><w:pPr>${section('<w:headerReference w:type="default" r:id="header"/>')}</w:pPr>${run('B')}</w:p>`
      + exactLine(run('C')) + section('<w:titlePg/>'),
    noteXml(1, exactLine(run('N1')) + exactLine(run('N2'))), undefined, exactLine(run('h'), bodyEndPt),
  ));
  expect(layout.pages[0]!.sectionRegions[0]!.blockStartPt).toBeCloseTo(bodyEndPt, 3);
  const notes = layout.pages.flatMap(notesOnPage);
  expect(notes.map(note => note.story.blocks.map(text).join('')).join('')).toBe('N1N2');
  for (const note of notes) {
    expect(note.flowBounds.yPt + note.flowBounds.heightPt).toBeCloseTo(bodyEndPt, 3);
  }
});

// WORD_SPLIT_FOOTNOTE_ENDS_TEXT: a page of 40 lines, the reference on line
// 36. Below it is room for the separator and three lines: a note of four
// keeps two of them there (§17.3.1.44), a note of two leaves one to the text.
const smallLine = (runs: string, properties = '', after = 0) => `<w:p><w:pPr>${properties}<w:spacing w:before="0" w:after="${after * 20}" w:line="200" w:lineRule="exact"/></w:pPr>${runs}</w:p>`;
const smallPage = '<w:sectPr><w:pgSz w:w="6000" w:h="8800"/><w:pgMar w:top="400" w:right="400" w:bottom="400" w:left="400" w:header="0" w:footer="0" w:gutter="0"/></w:sectPr>';
it.each([
  ['mode 14', mode14, 4, ['REF1 text'], ['After1', 'After2']],
  ['mode 15', mode15, 4, ['REF1 text'], ['After1', 'After2']],
  ['a note that ends on the page', mode15, 2, ['REF1 text', 'After1'], ['After2']],
])('leaves the line above a note that goes on empty (%s)', (_, settings, count, first, second) => {
  const lines = Array.from({ length: count }, (_, i) => `${i ? '<w:br/>' : ''}<w:t>n${i + 1}</w:t>`).join('');
  const layout = render(parse(
    Array.from({ length: 35 }, () => smallLine(run('x'))).join('') + smallLine(run('REF') + ref(1) + run(' text'))
      + smallLine(run('After1')).replace('w:before="0"', `w:before="${first.length === 1 ? 240 : 0}"`) + smallLine(run('After2')) + smallPage,
    noteXml(1, smallLine(`<w:r>${lines}</w:r>`, '<w:widowControl/>')), settings,
  ));
  const bodies = bodyByPage(layout).map(page => page.filter(entry => entry !== 'x'));
  expect(bodies).toEqual([first, second]);
  // Space before is dropped where the page starts by overflow.
  if (first.length === 1) expect(layout.pages[1]!.layers.body[0]!.flowBounds).toMatchObject({ yPt: 20, heightPt: 10 });
});

// A page break below a note that goes on: what the page after the reference
// holds above the rest of the note.
const pageBreak = '<w:r><w:br w:type="page"/></w:r>';
it.each([
  ['a paragraph of only the break, mode 14', mode14, '', smallLine(pageBreak), '', []],
  ['a paragraph of only the break, mode 15', mode15, '', smallLine(pageBreak), '', []],
  ['the break after the reference, mode 15', mode15, pageBreak, '', '', ['After1', 'After2']],
  ['pageBreakBefore, mode 14', mode14, '', '', '<w:pageBreakBefore/>', ['After1', 'After2']],
])('places the text of a page break after a note that goes on (%s)', (_, settings, inline, between, properties, second) => {
  const layout = render(parse(
    Array.from({ length: 35 }, () => smallLine(run('x'))).join('') + smallLine(run('REF') + ref(1) + inline)
      + between + smallLine(run('After1'), properties) + smallLine(run('After2')) + smallPage,
    noteXml(1, Array.from({ length: 9 }, (_line, i) => smallLine(run(`n${i + 1}`))).join('')), settings,
  ));
  const bodies = bodyByPage(layout).map(page => page.filter(entry => entry !== 'x' && entry !== ''));
  expect(bodies).toEqual([['REF1'], second, ...(second.length ? [] : [['After1', 'After2']])]);
  expect(notesOnPage(layout.pages[1]!)).toHaveLength(1);
});

// A note that is not plain text is acquired for its page. In two columns each
// line below the reference asks for it at both note columns.
it('acquires a note with line breaks as often for a full page as for a short one', () => {
  const acquisitions = (lines: number) => {
    const original = resourceBudgets.createFootnoteAcquisitionWorkBudget;
    let charges = 0;
    const spy = vi.spyOn(resourceBudgets, 'createFootnoteAcquisitionWorkBudget').mockImplementation(() => {
      const budget = original();
      return { sourceUnits: budget.sourceUnits, charge(source) { charges += 1; budget.charge(source); } };
    });
    try {
      render(parse(smallLine(run('REF') + ref(1)) + Array.from({ length: lines }, () => smallLine(run('x'))).join('')
        + smallPage.replace('</w:sectPr>', '<w:cols w:num="2" w:space="200"/></w:sectPr>'),
      noteXml(1, smallLine(`<w:r><w:t>n1</w:t><w:br/><w:t>n2</w:t></w:r>`)), mode15));
    } finally {
      spy.mockRestore();
    }
    return charges;
  };
  expect(acquisitions(60)).toBe(acquisitions(10));
});

// WORD_SPACE_AFTER_ABOVE_FOOTNOTES. `Last` has 12pt after and stands on the
// last line above the note area, which leaves less than a line below it.
const keptRow = '<w:tbl><w:tblPr><w:tblW w:w="3000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid>'
  + `<w:tr><w:tc>${smallLine(run('Row'), '<w:keepNext/>')}</w:tc></w:tr></w:tbl>`;
const keptLine = smallLine(run('Kept'), '<w:keepNext/>');
/** A block of these pages by its text (that of a table is empty). */
const smallBlock = (entry: string) => entry === '' ? 'Row' : ['Kept', 'Last'].find(what => entry.startsWith(what));
const lastPage = (settings: string, note: 'above' | 'own' | 'none', before = '', contextual = '') => {
  const layoutWith = (fill: number, after: number) => bodyByPage(render(parse(
    smallLine(run('Top') + (note === 'above' ? ref(1) : '')) + Array.from({ length: fill }, () => smallLine(run('x'))).join('')
      + before + smallLine(run('Last') + (note === 'own' ? ref(1) : ''), contextual, after) + smallLine(run('Next'), contextual, after) + smallPage,
    noteXml(1, smallLine(run('n'))), settings,
  )));
  const has = (page: string[], what: string) => page.some(entry => smallBlock(entry) === what);
  let fill = 39;
  while (!has(layoutWith(fill, 0)[0]!, 'Last')) fill -= 1;
  const page = layoutWith(fill, 12)[0]!;
  return ['Row', 'Kept', 'Last'].filter(what => has(page, what));
};
it.each([
  ['mode 14, a note above', mode14, 'above', '', ['Last']],
  ['mode 14, its own note', mode14, 'own', '', []],
  ['mode 15, a note above', mode15, 'above', '', []],
  ['mode 15, its own note', mode15, 'own', '', []],
  ['mode 15, no note', mode15, 'none', '', ['Last']],
  ['mode 15, below a kept paragraph', mode15, 'above', keptLine, []],
  ['mode 14, its own note, below a kept paragraph', mode14, 'own', keptLine, []],
  ['mode 14, below a kept table', mode14, 'own', keptRow, []],
  ['mode 15, below a kept table and paragraph', mode15, 'above', keptRow + keptLine, []],
  ['mode 14, below a kept table and paragraph', mode14, 'above', keptRow + keptLine, ['Row', 'Kept', 'Last']],
] as const)('asks room for the space after the last paragraph above a footnote (%s)', (_, settings, note, before, kept) => {
  expect(lastPage(settings, note, before)).toEqual(kept);
});

it('asks no room for a space after that contextual spacing removes', () => {
  expect(lastPage(mode15, 'above', '', '<w:pStyle w:val="Same"/><w:contextualSpacing/>')).toEqual(['Last']);
});

// Not measured in Word: the paragraph stays, so no page opens for it alone.
it('asks no room for the space after the last paragraph of a section', () => {
  expect(lastPage(mode15, 'above', '', smallPage)).toEqual(['Last']);
});

it('moves a table with the paragraph it is kept with and the one after', () => {
  const layout = render(parse(Array.from({ length: 38 }, () => smallLine(run('x'))).join('') + keptRow + keptLine
    + smallLine(run('Last')) + smallPage, '', mode15));
  const second = bodyByPage(layout)[1]!;
  expect(second.map(smallBlock)).toEqual(['Row', 'Kept', 'Last']);
});

/** Exact lines of 10pt `L1`, `L2`, …, with the references `refs` gives by line. */
const linesOf = (count: number, refs: Readonly<Record<number, readonly number[]>>, properties = '', after = 0) => smallLine(
  Array.from({ length: count }, (_line, i) => `<w:r>${i > 0 ? '<w:br/>' : ''}<w:t>L${i + 1}</w:t></w:r>`
    + (refs[i + 1] ?? []).map(ref).join('')).join(''), properties, after);
const textNote = (id: number, count: number, widow = 0) => noteXml(id, smallLine(
  Array.from({ length: count }, (_line, i) => `<w:r>${i > 0 ? '<w:br/>' : ''}<w:t>n${id}-${i + 1};</w:t></w:r>`).join(''),
  `<w:widowControl w:val="${widow}"/>`));
const fillLines = (count: number) => Array.from({ length: count }, () => smallLine(run('x'))).join('');
/** Of each page: the lines `L…` and the lines of every note as [note, first, last]. */
const summary = (layout: DocumentLayout) => layout.pages.map(page => ({
  body: page.layers.body.map(text).join('').match(/L\d(?=\D|\d*L|\d*$)/g)?.join(' ') ?? '',
  notes: notesOnPage(page).map(note => {
    const found = [...note.story.blocks.map(text).join('').matchAll(/n(\d+)-(\d+);/g)];
    return `${found[0]![1]}:${found[0]![2]}-${found.at(-1)![2]}`;
  }).join(' '),
}));
const KEEP = '<w:keepLines/><w:widowControl w:val="0"/>', WIDOW = '<w:widowControl/>', LOOSE = '<w:widowControl w:val="0"/>';

// WORD_SPACE_AFTER_ABOVE_FOOTNOTES: 6pt after, 4pt left below the last line.
it.each([
  // lines, line of the reference, widow control, a note above; lines on page 1 in modes 14 and 15
  [1, [1], 1, 0, 0, 0], [3, [1], 1, 0, 0, 0], [3, [3], 1, 0, 0, 0],
  [5, [1], 1, 0, 5, 3], [5, [3], 1, 0, 5, 3], [5, [4], 1, 0, 3, 3], [5, [5], 1, 0, 3, 3],
  [2, [1], 0, 0, 2, 1], [3, [3], 0, 0, 2, 2], [5, [4], 0, 0, 5, 4],
  [1, [1], 1, 1, 1, 0], [3, [3], 1, 1, 3, 0], [5, [1], 1, 1, 5, 3], [5, [5], 1, 1, 3, 3],
  [3, [1, 2], 1, 0, 3, 0], [5, [4, 5], 1, 0, 3, 3],
])('asks room for the space after %i lines with a reference on %j (widow control %i, note above %i)', (count, at, widow, above, in14, in15) => {
  const notes = at.length + above;
  const body = (above ? smallLine(run('x') + ref(9)) : '') + fillLines(39 - count - notes - above)
    + linesOf(count, Object.fromEntries(at.map((line, i) => [line, [i + 1]])), widow ? WIDOW : LOOSE, 6) + smallLine(run('Next')) + smallPage;
  for (const [settings, expected] of [[mode14, in14], [mode15, in15]] as const) {
    const page = summary(render(parse(body, textNote(1, 1) + textNote(2, 1) + textNote(9, 1), settings)))[0]!;
    expect(page.body.split(' ').filter(Boolean)).toHaveLength(expected);
  }
});

// WORD_FOOTNOTES_OF_LINE_WAIT. `room` is what the page has for notes, in lines.
it.each([
  ['two lines kept by widow control', 2, WIDOW, { 1: [1], 2: [2] }, [30, 1], 6,
    [['L1 L2', '1:1-6'], ['', '1:7-30 2:1-1']], [['', ''], ['L1 L2', '1:1-30 2:1-1']]],
  ['a first note that just fits', 2, WIDOW, { 1: [1], 2: [2] }, [5, 3], 5,
    [['L1 L2', '1:1-5'], ['', '2:1-3']], [['', ''], ['L1 L2', '1:1-5 2:1-3']]],
  ['separate lines', 2, LOOSE, { 1: [1], 2: [2] }, [30, 1], 5,
    [['L1', '1:1-6'], ['L2', '1:7-30 2:1-1']], [['L1', '1:1-6'], ['L2', '1:7-30 2:1-1']]],
  ['lines of keepLines behind a cut note', 3, KEEP, { 1: [1], 3: [2] }, [30, 1], 6,
    [['L1 L2 L3', '1:1-6'], ['', '1:7-30 2:1-1']], [['', ''], ['L1 L2 L3', '1:1-30 2:1-1']]],
  ['lines of keepLines behind a note that fits', 3, KEEP, { 1: [1], 3: [2] }, [5, 3], 5,
    [['', ''], ['L1 L2 L3', '1:1-5 2:1-3']], [['', ''], ['L1 L2 L3', '1:1-5 2:1-3']]],
  ['two references on line 1 and one on line 2', 2, LOOSE, { 1: [1, 2], 2: [3] }, [7, 3, 1], 5,
    [['L1', '1:1-6'], ['L2', '1:7-7 2:1-3 3:1-1']], [['', ''], ['L1 L2', '1:1-7 2:1-3 3:1-1']]],
] as const)('prints the notes of %s in the order of their references', (_, count, properties, refs, notes, room, in14, in15) => {
  const body = fillLines(39 - count - room) + linesOf(count, refs, properties) + smallPage;
  for (const [settings, expected] of [[mode14, in14], [mode15, in15]] as const) {
    const pages = summary(render(parse(body, notes.map((lines, i) => textNote(i + 1, lines)).join(''), settings)));
    expect(pages.map(page => [page.body, page.notes])).toEqual(expected);
  }
});

it.each([['14', mode14], ['15', mode15]])('starts no later note on a page where notes wait, across a continuous section (mode %s)', (_, settings) => {
  const section = smallPage.replace('<w:sectPr>', '<w:sectPr><w:type w:val="continuous"/>');
  // Note 1 keeps two of its lines together and leaves a line of page 1 free.
  const pages = summary(render(parse(linesOf(1, { 1: [1, 2] }) + linesOf(1, {}, section) + linesOf(1, { 1: [3] }) + section,
    textNote(1, 39, 1) + textNote(2, 2) + textNote(3, 1), settings)));
  expect(pages.map(page => page.notes)).toEqual(settings === mode15
    ? ['1:1-37', '1:38-39 2:1-2 3:1-1'] : ['1:1-37', '1:38-39 2:1-2', '3:1-1']);
});

it('keeps a waiting note from the free line below a carried one', () => {
  const pages = summary(render(parse(linesOf(1, { 1: [1, 2] }) + smallPage, textNote(1, 78, 1) + textNote(2, 1), mode14)));
  expect(pages.map(page => page.notes)).toEqual(['1:1-38', '1:39-76', '1:77-78 2:1-1']);
});

// A note with its own mark, an inline shape and a PAGE field, longer than a page.
const pageField = '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r>'
  + '<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>1</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>';
const inlineShape = '<w:r><w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" distT="0" distB="0" distL="0" distR="0"><wp:extent cx="127000" cy="127000"/><wp:docPr id="1" name="s"/>'
  + '<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:cNvSpPr/>'
  + '<wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="127000" cy="127000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></wps:spPr><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>';
it.each([
  ['its mark', 2, 300, '<w:r><w:footnoteRef/></w:r>'],
  ['an inline shape', 2, 300, inlineShape],
  ['plain text', 2, 300, ''],
  ['its mark in a single note', 1, 600, '<w:r><w:footnoteRef/></w:r>'],
])('opens a table row whose notes exceed a page and hold a PAGE field and %s', (_, count, words, head) => {
  const wordsOf = (prefix: string) => Array.from({ length: words }, (_word, i) => `${prefix}${String(i).padStart(4, '0')}`).join(' ');
  const spaced = (value: string) => `<w:r><w:t xml:space="preserve">${value} </w:t></w:r>`;
  const ids = [1, 2].slice(0, count);
  const layout = render(parse(
    `<w:tbl><w:tblPr><w:tblW w:w="3000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid><w:tr><w:tc>${
      smallLine(run('REF') + ids.map(ref).join(''))}</w:tc></w:tr></w:tbl>` + smallLine(run('after')) + smallPage,
    ids.map(id => noteXml(id, smallLine(head + spaced(wordsOf(`a${id}`)) + pageField + spaced(` ${wordsOf(`b${id}`)}`)))).join(''), mode15));
  expect(notesByPage(layout).flat().join('').match(/[ab]\d{5}/g))
    .toEqual(ids.flatMap(id => [...wordsOf(`a${id}`).split(' '), ...wordsOf(`b${id}`).split(' ')]));
});
