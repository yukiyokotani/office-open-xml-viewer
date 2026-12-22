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
it('prints a waiting footnote tail once when its note is referenced again (#2384)', () => {
  const body = exactLine(run('A') + ref(1)) + exactLine(run('B') + ref(2))
    + Array.from({ length: 40 }, (_, i) => exactLine(run(`C${i + 1}`) + (i === 30 ? ref(2) : ''))).join('')
    + `<w:sectPr>${a4Geometry}</w:sectPr>`;
  const one = Array.from({ length: 6 }, (_, i) => exactLine(run(`L${i + 1}`), 390)).join('');
  const layout = render(parse(body, noteXml(1, one) + noteXml(2, exactLine(run('H'), 200) + exactLine(run('T'), 390))));
  const placements = layout.pages.flatMap(page => notesOnPage(page)
    .filter(note => note.source.storyInstance === '2').map(note => note.story.blocks.map(text).join('')));
  expect(placements.join('')).toBe('HT');
});

// Each page refers to several notes whose short heads fit on it and whose
// tall tails wait for later pages, one tail a page, so the queue grows by a
// few notes a page. With `twoColumns`, the section has two mode 15 columns
// and its page-wide note area takes the waiting queue.
// With `nextSection`, a nextPage section of the same layout follows and its
// first page takes the waiting queue (WORD_PAGE_SECTION_AFTER_FOOTNOTE_TAILS
// leaves a same-layout section on the earlier behaviour).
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
      // The incoming section's page takes waiting tails beside its body.
      expect(notesOnPage(layout.pages[next]!).length).toBeGreaterThan(0);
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

// docx-077 (Windows and Mac Word PDFs, mode 15): a one-column nextPage
// section follows a two-column page whose note continues. The tail takes the
// following page in the outgoing section, in both of its note columns, with
// no body text; the new section starts after it.
const longNote = (count: number) => Array.from({ length: count }, (_, i) => exactLine(run(`N${i + 1}`), 18)).join('');
const longNoteText = (count: number) => Array.from({ length: count }, (_, i) => `N${i + 1}`).join('');
const W15 = 'http://schemas.microsoft.com/office/word/2012/wordml';
function sectionAfterTail(
  incoming: string, incomingStart: string | null = 'nextPage', outgoing = '',
  settings: string | undefined = mode15, nextRuns = run('Next'),
  { after = '' }: { after?: string } = {},
) {
  const body = exactLine(run('A') + ref(1))
    + `<w:p><w:pPr><w:sectPr xmlns:w15="${W15}">${outgoing}${a4Geometry}<w:cols w:num="2"/></w:sectPr></w:pPr></w:p>`
    + exactLine(nextRuns)
    + after
    + `<w:sectPr xmlns:w15="${W15}">${incomingStart === null ? '' : `<w:type w:val="${incomingStart}"/>`}`
    + `${a4Geometry}${incoming}</w:sectPr>`;
  return parse(body, noteXml(1, longNote(120)) + noteXml(2, exactLine(run('M'))), settings);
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
])('starts a nextPage section with another note layout after the outgoing note tail ends ($name)', ({ start }) => {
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
  { name: 'a nextPage section with the same column count', outgoing: '', incoming: '<w:cols w:num="2"/>', start: 'nextPage' },
  { name: 'an outgoing section that authors w15:footnoteColumns', outgoing: '<w15:footnoteColumns w:val="1"/>', incoming: '', start: 'nextPage' },
  { name: 'an incoming section that authors w15:footnoteColumns', outgoing: '', incoming: '<w15:footnoteColumns w:val="2"/>', start: 'nextPage' },
  { name: 'a footnotePr position change alone', outgoing: '', incoming: '<w:footnotePr><w:pos w:val="beneathText"/></w:footnotePr><w:cols w:num="2"/>', start: 'nextPage' },
  { name: 'an evenPage section', outgoing: '', incoming: '', start: 'evenPage' },
  // docx-074: Word's PDFs show no tail page between vertical sections.
  { name: 'vertical (tbRl) sections', outgoing: '<w:textDirection w:val="tbRl"/>', incoming: '<w:textDirection w:val="tbRl"/>', start: 'nextPage' },
])('keeps the waiting tail on the incoming page for $name', ({ outgoing, incoming, start }) => {
  expectIncomingPageTakesTail(render(sectionAfterTail(incoming, start, outgoing)));
});

// [MS-DOCX] §2.5.1.8: a w15:footnoteColumns value of 0 asks for automatic
// note columns, as when the element is absent, so it is no override.
it.each([
  { name: 'the outgoing', outgoing: '<w15:footnoteColumns w:val="0"/>', incoming: '' },
  { name: 'the incoming', outgoing: '', incoming: '<w15:footnoteColumns w:val="0"/>' },
])('drains the outgoing note tail when $name section authors w15:footnoteColumns 0', ({ outgoing, incoming }) => {
  const layout = render(sectionAfterTail(incoming, 'nextPage', outgoing));
  const bodies = bodyByPage(layout);
  const next = bodies.findIndex(lines => lines.includes('Next'));
  expect(next).toBeGreaterThan(1);
  expect(notesByPage(layout).slice(0, next).flat().join('')).toBe(longNoteText(120));
  expect(notesByPage(layout)[next]).toEqual([]);
});

// A continuous section between the two-column section and the nextPage
// section shares the two-column section's page and refers to the long note;
// it is the outgoing section and did not begin on a page of its own, so the
// earlier behaviour stays: the incoming page takes the waiting tail.
it('keeps the waiting tail on the incoming page after an intervening continuous section of three columns', () => {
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
  expect(next).toBe(1);
  expect(notesOnPage(layout.pages[next]!).length).toBeGreaterThan(0);
  expect(notesByPage(layout).flat().join('')).toBe(longNoteText(120));
}, 30_000);

// Without a compatibility mode the notes of both sections use one page-wide
// band, so the column change does not change the note layout.
it('keeps the waiting tail on the incoming page when no compatibility mode is authored', () => {
  expectIncomingPageTakesTail(render(sectionAfterTail('', 'nextPage', '', '')));
});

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
