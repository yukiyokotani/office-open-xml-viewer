import { readFile } from 'node:fs/promises';
import { beforeAll, describe, expect, it } from 'vitest';
import init, { DocxArchive } from './wasm/docx_parser.js';
import { storeZip } from './conformance/generate.js';
import { normalizeInternalDocumentModel } from './parser-model.js';
import { createLayoutServices } from './layout-runtime.js';
import { layoutDocument } from './document-layout.js';
import { formatCustomNoteNumber } from './line-breaker/text-runs.js';
import type { DocxDocumentModel } from './types.js';
import type { DocumentLayout, PaintNode } from './layout/types.js';
import { createFootnoteNumberingPagination } from './layout/note-reference-ownership.js';

// ECMA-376 §17.11.4/.5/.11/.12 note numbering through a parsed package:
// section-wide overrides (§17.11.5/.11), numRestart (§17.11.19), custom
// numFmt/@format patterns and Word's unsignedShort numStart
// (WORD_NOTE_NUMBER_FORMAT_DEFAULTS).
beforeAll(async () => {
  await init({ module_or_path: await readFile(new URL('./wasm/docx_parser_bg.wasm', import.meta.url)) });
});

const context = {
  font: '10px Arial', letterSpacing: '0px', fontKerning: 'none',
  measureText: (text: string) => ({
    width: [...text].length * 6,
    fontBoundingBoxAscent: 8, fontBoundingBoxDescent: 2,
    actualBoundingBoxAscent: 8, actualBoundingBoxDescent: 2,
  }),
} as unknown as CanvasRenderingContext2D;

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
const W14 = 'http://schemas.microsoft.com/office/word/2010/wordml';
const encode = (xml: string) => new TextEncoder().encode(xml);

interface Control {
  readonly kind: 'footnote' | 'endnote';
  /** Document-wide footnotePr/endnotePr children. */
  readonly documentPr?: string;
  /** Section-wide overrides of the first and second section. */
  readonly sectionPr?: readonly [string, string];
  /** Omit the optional body-level sectPr of the final section. */
  readonly omitFinalSectPr?: boolean;
  /** The second section holds no note references. */
  readonly secondWithoutReferences?: boolean;
  /** Settings compatibility mode 15. */
  readonly mode15?: boolean;
  readonly bodyPrefix?: string;
  readonly firstNotePrefix?: string;
}

/** Two sections, each with two references; notes 1-4. */
function control({
  kind, documentPr = '', sectionPr = ['', ''], omitFinalSectPr = false,
  secondWithoutReferences = false, mode15 = false, bodyPrefix = '', firstNotePrefix = '',
}: Control): DocxDocumentModel {
  const ref = (id: number) => `<w:r><w:${kind}Reference w:id="${id}"/></w:r>`;
  const pr = (children: string) => children ? `<w:${kind}Pr>${children}</w:${kind}Pr>` : '';
  const sect = (children: string, type = '') => `<w:sectPr>${pr(children)}${type}<w:pgSz w:w="12240" w:h="15840"/>`
    + '<w:pgMar w:top="720" w:right="1440" w:bottom="720" w:left="1440" w:header="360" w:footer="360" w:gutter="0"/></w:sectPr>';
  const body = bodyPrefix + `<w:p><w:r><w:t>A</w:t></w:r>${ref(1)}${ref(2)}</w:p>`
    + `<w:p><w:pPr>${sect(sectionPr[0], '<w:type w:val="continuous"/>')}</w:pPr></w:p>`
    + `<w:p><w:r><w:t>B</w:t></w:r>${secondWithoutReferences ? '' : ref(3) + ref(4)}</w:p>`
    + (omitFinalSectPr ? '' : sect(sectionPr[1], '<w:type w:val="continuous"/>'));
  const notes = [1, 2, 3, 4].map((id) => `<w:${kind} w:id="${id}">${id === 1 ? firstNotePrefix : ''}`
    + `<w:p><w:r><w:t>N${id}</w:t></w:r></w:p></w:${kind}>`).join('');
  const parts = new Map<string, string>([
    ['[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
      + '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
      + '<Default Extension="xml" ContentType="application/xml"/>'
      + '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
      + `<Override PartName="/word/${kind}s.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.${kind}s+xml"/>`
      + '<Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/></Types>'],
    ['_rels/.rels', `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="d" Type="${R}/officeDocument" Target="word/document.xml"/></Relationships>`],
    ['word/_rels/document.xml.rels', '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
      + `<Relationship Id="n" Type="${R}/${kind}s" Target="${kind}s.xml"/><Relationship Id="s" Type="${R}/settings" Target="settings.xml"/></Relationships>`],
    ['word/settings.xml', `<w:settings xmlns:w="${W}" xmlns:mc="${MC}" xmlns:w14="${W14}">${pr(documentPr)}`
      + (mode15 ? '<w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat>' : '')
      + '</w:settings>'],
    ['word/document.xml', `<w:document xmlns:w="${W}" xmlns:mc="${MC}" xmlns:w14="${W14}"><w:body>${body}</w:body></w:document>`],
    [`word/${kind}s.xml`, `<w:${kind}s xmlns:w="${W}">${notes}</w:${kind}s>`],
  ]);
  const archive = new DocxArchive(storeZip(new Map([...parts].map(([name, xml]) => [name, encode(xml)]))));
  try {
    return normalizeInternalDocumentModel(JSON.parse(new TextDecoder().decode(archive.parse()))).document;
  } finally {
    archive.free();
  }
}

/** Body reference labels in page order. */
function referenceLabels(layout: DocumentLayout): string[] {
  const labels: string[] = [];
  const visit = (node: PaintNode) => {
    if (node.kind !== 'paragraph') return;
    for (const line of node.lines) {
      for (const placement of line.placements) {
        if (placement.kind === 'text' && placement.noteReference && placement.text.length > 0) labels.push(placement.text);
      }
    }
  };
  for (const page of layout.pages) page.layers.body.forEach(visit);
  return labels;
}

function render(spec: Control): string[] {
  const model = control(spec);
  return referenceLabels(layoutDocument(model, createLayoutServices(model, { measureContext: context }), { currentDateMs: 0 }));
}

describe('section-aware note numbering', () => {
  it('applies a section-wide format and start, continuing into the next section', () => {
    expect(render({ kind: 'endnote', sectionPr: ['<w:numFmt w:val="upperLetter"/><w:numStart w:val="3"/>', ''] }))
      .toEqual(['C', 'D', 'v', 'vi']);
  });

  it('restarts each section with that section numbering', () => {
    expect(render({ kind: 'footnote',
      sectionPr: ['<w:numRestart w:val="eachSect"/>', '<w:numFmt w:val="lowerLetter"/><w:numRestart w:val="eachSect"/>'] }))
      .toEqual(['1', '2', 'a', 'b']);
  });

  it('keeps section formats and restarts aligned past a table-cell sectPr', () => {
    expect(render({
      kind: 'footnote',
      bodyPrefix: '<w:tbl><w:tr><w:tc><w:p><w:pPr><w:sectPr/></w:pPr></w:p></w:tc></w:tr></w:tbl>',
      sectionPr: [
        '<w:numFmt w:val="upperLetter"/><w:numStart w:val="3"/>',
        '<w:numFmt w:val="lowerLetter"/><w:numRestart w:val="eachSect"/>',
      ],
    })).toEqual(['C', 'D', 'a', 'b']);
  });

  it('exposes fixed-story content only through ignorable ProcessContent wrappers', () => {
    const paragraph = (text: string) => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;
    const model = control({
      kind: 'footnote',
      firstNotePrefix: `<x:wrap xmlns:x="urn:future" xmlns:mc="${MC}" mc:ProcessContent="x:wrap">${paragraph('hidden')}</x:wrap>`
        + `<x:wrap xmlns:x="urn:future" xmlns:mc="${MC}" mc:Ignorable="x" mc:ProcessContent="x:wrap">${paragraph('visible')}</x:wrap>`,
    });
    const blocks = model.footnotes?.find((note) => note.id === '1')?.content ?? [];
    expect(blocks.flatMap((block) => block.type === 'paragraph'
      ? block.runs.flatMap((run) => run.type === 'text' ? [run.text] : [])
      : [])).toEqual(['visible', 'N1']);
  });

  it('ignores document-wide numbering in settings.xml (word-section-note-numbering)', () => {
    expect(render({ kind: 'footnote', documentPr: '<w:numFmt w:val="upperLetter"/><w:numStart w:val="3"/>' }))
      .toEqual(['1', '2', '3', '4']);
    expect(render({ kind: 'endnote', documentPr: '<w:numFmt w:val="decimal"/>' })).toEqual(['i', 'ii', 'iii', 'iv']);
  });

  it('formats a custom numFmt pattern, also inside mc:AlternateContent', () => {
    const custom = '<w:numFmt w:val="custom" w:format="001, 002, 003, ..."/>';
    expect(render({ kind: 'footnote', sectionPr: [custom, custom] })).toEqual(['001', '002', '003', '004']);
    const alternate = '<mc:AlternateContent><mc:Choice Requires="w14">'
      + '<w:numFmt w:val="custom" w:format="001, 002, 003, ..."/></mc:Choice>'
      + '<mc:Fallback><w:numFmt w:val="decimal"/></mc:Fallback></mc:AlternateContent>';
    expect(render({ kind: 'footnote', sectionPr: [alternate, alternate] })).toEqual(['001', '002', '003', '004']);
    expect(formatCustomNoteNumber(7, '０１, ０２, ...')).toBe('０７');
    expect(formatCustomNoteNumber(4, 'A, B, C, ...')).toBe('D');
    expect(formatCustomNoteNumber(12, 'x')).toBe('12');
  });

  it('starts the Katakana sequence of a custom format token (§17.11.18 example)', () => {
    const katakana = (start: number) => `<w:numFmt w:val="custom" w:format="&#x30A2;"/><w:numStart w:val="${start}"/>`
      + '<w:numRestart w:val="eachSect"/>';
    expect(render({ kind: 'footnote', sectionPr: [katakana(3), katakana(1)] })).toEqual(['ウ', 'エ', 'ア', 'イ']);
    expect(formatCustomNoteNumber(2, '①')).toBe('②');
    expect(formatCustomNoteNumber(3, 'Ω')).toBe('3');
  });

  it('applies XSLT format tokens: digit families, prefix and suffix, bijective letters', () => {
    expect(formatCustomNoteNumber(3, '٠٠١')).toBe('٠٠٣');
    expect(formatCustomNoteNumber(3, '(01)')).toBe('(03)');
    expect([26, 27, 28, 29].map((value) => formatCustomNoteNumber(value, 'A'))).toEqual(['Z', 'AA', 'AB', 'AC']);
    expect(formatCustomNoteNumber(28, 'a')).toBe('ab');
    expect(formatCustomNoteNumber(3, '(1), (2), ...')).toBe('(3)');
    expect(formatCustomNoteNumber(9, '2')).toBe('9');
    expect(formatCustomNoteNumber(3, '(1-1)')).toBe('(3)');
    expect(formatCustomNoteNumber(3, '𝟏')).toBe('𝟑');
    const arabic = '<w:numFmt w:val="custom" w:format="&#x660;&#x660;&#x661;"/><w:numStart w:val="3"/>';
    expect(render({ kind: 'footnote', sectionPr: [arabic, arabic] })).toEqual(['٠٠٣', '٠٠٤', '٠٠٥', '٠٠٦']);
  });

  it('numbers an automatic note 0 from numStart 0, never as a custom mark', () => {
    const zero = '<w:numStart w:val="0"/>';
    expect(render({ kind: 'footnote', sectionPr: [zero, zero] })).toEqual(['0', '1', '2', '3']);
  });

  it('places footnotes beneath the text from the section position only (word-footnote-beneath-text)', () => {
    const noteTop = (documentPr: string, sectionPr: string) => {
      const model = control({ kind: 'footnote', documentPr, sectionPr: [sectionPr, sectionPr] });
      const layout = layoutDocument(model, createLayoutServices(model, { measureContext: context }), { currentDateMs: 0 });
      const page = layout.pages[0]!;
      const bodyBottom = Math.max(...page.layers.body.map((node) => node.flowBounds.yPt + node.flowBounds.heightPt));
      const top = Math.min(...page.layers.notes.map((note) => note.flowBounds.yPt));
      return { beneath: Math.abs(top - bodyBottom) < 0.01,
        unsupported: layout.diagnostics.some((diagnostic) => diagnostic.message.includes('footnote position')) };
    };
    const beneath = '<w:pos w:val="beneathText"/>';
    expect(noteTop('', beneath)).toEqual({ beneath: true, unsupported: false });
    expect(noteTop(beneath, '')).toEqual({ beneath: false, unsupported: false });
    expect(noteTop('<w:pos w:val="pageBottom"/>', beneath)).toEqual({ beneath: true, unsupported: false });
    expect(noteTop(beneath, '<w:pos w:val="pageBottom"/>')).toEqual({ beneath: false, unsupported: false });
  });

  it('diagnoses the footnote position of the section that places each page of footnotes', () => {
    const unsupported = (sectionPr: readonly [string, string]) => {
      const model = control({ kind: 'footnote', sectionPr });
      return layoutDocument(model, createLayoutServices(model, { measureContext: context }), { currentDateMs: 0 })
        .diagnostics.filter((diagnostic) => diagnostic.message.includes('footnote position')).map((diagnostic) => diagnostic.message);
    };
    // Each section's references put its footnotes on its own page.
    const message = (position: string) => `Unsupported footnote position "${position}"; retained layout uses the pageBottom fallback`;
    expect(unsupported(['<w:pos w:val="beneathText"/>', '<w:pos w:val="sectEnd"/>'])).toEqual([message('sectEnd')]);
    expect(unsupported(['<w:pos w:val="sectEnd"/>', '<w:pos w:val="docEnd"/>'])).toEqual([message('sectEnd'), message('docEnd')]);
    expect(unsupported(['<w:pos w:val="beneathText"/>', ''])).toEqual([]);
    // A continuous section on the same page that holds no references does
    // not hide the position of the section whose notes the page carries.
    const model = control({ kind: 'footnote', sectionPr: ['<w:pos w:val="sectEnd"/>', ''], secondWithoutReferences: true, mode15: true });
    const layout = layoutDocument(model, createLayoutServices(model, { measureContext: context }), { currentDateMs: 0 });
    expect(layout.pages).toHaveLength(1);
    expect(layout.diagnostics.filter((diagnostic) => diagnostic.message.includes('footnote position'))
      .map((diagnostic) => diagnostic.message)).toEqual([message('sectEnd')]);
  });

  it.each(['footnote', 'endnote'] as const)('keeps %s notes whose number format is none', (kind) => {
    const none = '<w:numFmt w:val="none"/>';
    const model = control({ kind, sectionPr: [none, none] });
    const layout = layoutDocument(model, createLayoutServices(model, { measureContext: context }), { currentDateMs: 0 });
    const notes = layout.pages.flatMap((page) => page.layers.notes).filter((node) => node.kind === 'note');
    expect(notes.map((note) => note.kind === 'note' ? note.source.storyInstance : '')).toEqual(['1', '2', '3', '4']);
    expect(referenceLabels(layout)).toEqual([]);
  });

  it('numbers notes with Chicago symbols and cycles Korean jamo', () => {
    const chicago = '<w:numFmt w:val="chicago"/>';
    expect(render({ kind: 'footnote', sectionPr: [chicago, chicago] })).toEqual(['*', '\u2020', '\u2021', '\u00A7']);
    // Past 116 chicago writes no label; the notes stay attached.
    const late = '<w:numFmt w:val="chicago"/><w:numStart w:val="115"/>';
    expect(render({ kind: 'footnote', sectionPr: [late, late] })).toEqual(['\u2021'.repeat(29), '\u00A7'.repeat(29)]);
    const model = control({ kind: 'footnote', sectionPr: [late, late] });
    expect(layoutDocument(model, createLayoutServices(model, { measureContext: context }), { currentDateMs: 0 })
      .pages.flatMap((page) => page.layers.notes).filter((node) => node.kind === 'note')).toHaveLength(4);
    const chosung = '<w:numFmt w:val="chosung"/><w:numStart w:val="14"/>';
    expect(render({ kind: 'footnote', sectionPr: [chosung, chosung] })).toEqual(['\u314E', '\u3131', '\u3134', '\u3137']);
  });

  it('gives a final section without its own sectPr the default numbering', () => {
    expect(render({ kind: 'footnote', sectionPr: ['<w:numFmt w:val="upperLetter"/>', ''], omitFinalSectPr: true }))
      .toEqual(['A', 'B', '3', '4']);
  });

  it('ignores a numStart beyond the Word unsignedShort range instead of failing', () => {
    const huge = '<w:numStart w:val="5000000"/>';
    expect(render({ kind: 'endnote', sectionPr: [huge, huge] })).toEqual(['i', 'ii', 'iii', 'iv']);
    // The largest Word start still formats within the number-format budget.
    const largest = '<w:numStart w:val="65535"/>';
    expect(render({ kind: 'endnote', sectionPr: [largest, largest] }).join('').startsWith('m'.repeat(65)))
      .toBe(true);
  });
});

const PAGE_GEOMETRY = '<w:pgSz w:w="12240" w:h="15840"/>'
  + '<w:pgMar w:top="720" w:right="1440" w:bottom="720" w:left="1440" w:header="360" w:footer="360" w:gutter="0"/>';
const footnoteRef = (id: number) => `<w:r><w:footnoteReference w:id="${id}"/></w:r>`;
const pageBreak = '<w:r><w:br w:type="page"/></w:r>';
const referenceParagraph = (id: number, breakAfter = false) =>
  `<w:p><w:r><w:t>P${id}</w:t></w:r>${footnoteRef(id)}${breakAfter ? pageBreak : ''}</w:p>`;
const sectPr = (footnotePr: string, type = 'nextPage') =>
  `<w:sectPr>${footnotePr ? `<w:footnotePr>${footnotePr}</w:footnotePr>` : ''}<w:type w:val="${type}"/>${PAGE_GEOMETRY}</w:sectPr>`;

/** Six footnote references, two per page (hard page breaks), optional
 * document-wide (settings.xml) and section footnotePr children. */
function pagedControl(documentPr: string, sectionPr = ''): DocxDocumentModel {
  const paragraphs = [1, 2, 3, 4, 5, 6].map((id) => referenceParagraph(id, id % 2 === 0 && id < 6)).join('');
  return footnotePackage(paragraphs + sectPr(sectionPr), documentPr);
}

function footnotePackage(body: string, documentPr = '', noteCount = 6): DocxDocumentModel {
  const notes = Array.from({ length: noteCount }, (_, index) => index + 1).map((id) => `<w:footnote w:id="${id}"><w:p><w:r><w:footnoteRef/></w:r>`
    + `<w:r><w:t>N${id}</w:t></w:r></w:p></w:footnote>`).join('');
  const parts = new Map<string, string>([
    ['[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
      + '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
      + '<Default Extension="xml" ContentType="application/xml"/>'
      + '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
      + '<Override PartName="/word/footnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"/>'
      + '<Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/></Types>'],
    ['_rels/.rels', `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="d" Type="${R}/officeDocument" Target="word/document.xml"/></Relationships>`],
    ['word/_rels/document.xml.rels', '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
      + `<Relationship Id="n" Type="${R}/footnotes" Target="footnotes.xml"/><Relationship Id="s" Type="${R}/settings" Target="settings.xml"/></Relationships>`],
    ['word/settings.xml', `<w:settings xmlns:w="${W}"><w:footnotePr>${documentPr}</w:footnotePr>`
      + '<w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat></w:settings>'],
    ['word/document.xml', `<w:document xmlns:w="${W}"><w:body>${body}</w:body></w:document>`],
    ['word/footnotes.xml', `<w:footnotes xmlns:w="${W}">${notes}</w:footnotes>`],
  ]);
  const archive = new DocxArchive(storeZip(new Map([...parts].map(([name, xml]) => [name, encode(xml)]))));
  try {
    return normalizeInternalDocumentModel(JSON.parse(new TextDecoder().decode(archive.parse()))).document;
  } finally {
    archive.free();
  }
}

/** Body reference labels and in-note number labels, per page. */
function pagedReferences(model: DocxDocumentModel) {
  const layout = layoutDocument(model, createLayoutServices(model, { measureContext: context }), { currentDateMs: 0 });
  const collect = (nodes: readonly PaintNode[], labels = new Map<string, string>(), noteId?: string) => {
    for (const node of nodes) {
      if (node.kind === 'paragraph') {
        for (const line of node.lines) for (const placement of line.placements) {
          if (placement.kind === 'text' && placement.noteReference && placement.text.length > 0) {
            const id = noteId ?? placement.noteReference.id;
            labels.set(id, (labels.get(id) ?? '') + placement.text);
          }
        }
      } else if (node.kind === 'note') {
        collect(node.story.blocks, labels, node.source.storyInstance);
      }
    }
    return labels;
  };
  return layout.pages.map((page) => ({ body: collect(page.layers.body), notes: collect(page.layers.notes) }));
}

function pagedLabels(model: DocxDocumentModel): Array<{ body: string[]; notes: string[] }> {
  return pagedReferences(model).map(({ body, notes }) => ({ body: [...body.values()], notes: [...notes.values()] }));
}

describe('numRestart eachPage (pagination fixed point)', () => {
  const eachPage = '<w:numRestart w:val="eachPage"/>';

  it.each([1, 0])('settles a lowerRoman page cycle from numStart %i', (start) => {
    // The second reference fits on page 1 as "i". As "ii" it wraps and
    // moves to page 2, where restarting the count would make it fit again.
    const body = referenceParagraph(1) + `<w:p><w:r><w:t>aaaa aaaaaaa</w:t></w:r>${footnoteRef(2)}</w:p>`
      + `<w:sectPr><w:footnotePr><w:numFmt w:val="lowerRoman"/><w:numStart w:val="${start}"/>${eachPage}</w:footnotePr>`
      + '<w:pgSz w:w="1260" w:h="1620"/>'
      + '<w:pgMar w:top="200" w:right="200" w:bottom="200" w:left="200" w:header="0" w:footer="0" w:gutter="0"/></w:sectPr>';
    const model = footnotePackage(body, '', 2);
    for (let run = 0; run < 2; run++) {
      expect(pagedLabels(model)).toEqual([
        { body: ['i'], notes: ['i'] },
        { body: ['ii'], notes: ['ii'] },
      ]);
    }
  });

  it('keeps page-local ordinals outside a dense lowerRoman pagination cycle', () => {
    let noteId = 0;
    let state = 1;
    const next = (range: number) => {
      state = (Math.imul(state, 1664525) + 1013904223) >>> 0;
      return Math.floor(state / 0x100000000 * range);
    };
    const paragraphs = Array.from({ length: 48 }, (_, paragraph) => {
      const runs = Array.from({ length: paragraph % 3 === 0 ? 2 : 3 }, () => {
        const words = Array.from({ length: 2 + next(5) }, () => 'a'.repeat(1 + next(7))).join(' ');
        return `<w:r><w:t xml:space="preserve">${words} </w:t></w:r>${footnoteRef(++noteId)}`;
      });
      return `<w:p>${runs.join('')}</w:p>`;
    }).join('');
    const body = paragraphs
      + `<w:sectPr><w:footnotePr><w:numFmt w:val="lowerRoman"/>${eachPage}</w:footnotePr>`
      + '<w:pgSz w:w="2600" w:h="3200"/>'
      + '<w:pgMar w:top="150" w:right="150" w:bottom="150" w:left="150" w:header="0" w:footer="0" w:gutter="0"/></w:sectPr>';
    // These are the only references that cross page boundaries in the cycle.
    const oscillatingIds = ['63', '68', '92'];
    const romanOrdinals = ['i', 'ii', 'iii', 'iv', 'v', 'vi'];
    const pages = pagedReferences(footnotePackage(body, '', noteId));
    expect(pages.length).toBeGreaterThan(20);
    expect(pages.flatMap((page) => [...page.body.keys()])).toEqual(
      Array.from({ length: noteId }, (_, index) => String(index + 1)),
    );
    for (const page of pages) {
      expect(page.notes).toEqual(page.body);
      if (oscillatingIds.some((id) => page.body.has(id))) continue;
      expect([...page.body.values()]).toEqual(romanOrdinals.slice(0, page.body.size));
    }
  });

  it('holds applied labels with two repagination passes left and keeps tracking actual pages', () => {
    const numbering = createFootnoteNumberingPagination();
    const numbers = new Map([['1', 1], ['2', 1]]);
    const observe = (secondPage: number, passesRemaining: number) => numbering.observe({
      pages: [0, secondPage].map((pageIndex, index) => ({
        pageIndex,
        layers: { body: [{ kind: 'text', noteReference: { kind: 'footnote', id: String(index + 1) } }] },
      })),
    }, numbers, secondPage, passesRemaining);

    observe(1, 4);
    observe(2, 3);
    expect(numbering.feedback?.pinnedNumbers.size).toBe(0);
    observe(0, 2);
    expect(numbering.feedback?.pages.get('2')).toBe(0);
    expect(numbering.feedback?.pinnedNumbers).toEqual(new Map([['2', 1]]));
    observe(1, 1);
    expect(numbering.feedback?.pages.get('2')).toBe(1);
    expect(numbering.feedback?.pinnedNumbers.size).toBe(0);
  });

  it('restarts footnote numbering on every page, in references and notes', () => {
    expect(pagedLabels(pagedControl('', eachPage))).toEqual([
      { body: ['1', '2'], notes: ['1', '2'] },
      { body: ['1', '2'], notes: ['1', '2'] },
      { body: ['1', '2'], notes: ['1', '2'] },
    ]);
  });

  it('numbers each page from 1 in the section format, whatever numStart (word-each-page-note-numbering)', () => {
    expect(pagedLabels(pagedControl('', `<w:numFmt w:val="lowerRoman"/><w:numStart w:val="3"/>${eachPage}`))
      .map((page) => page.body)).toEqual([['i', 'ii'], ['i', 'ii'], ['i', 'ii']]);
    expect(pagedLabels(pagedControl('', `<w:numFmt w:val="upperLetter"/><w:numStart w:val="0"/>${eachPage}`))
      .map((page) => page.body)).toEqual([['A', 'B'], ['A', 'B'], ['A', 'B']]);
  });

  it.each([
    // Two eachPage sections share page 2: their page count goes on.
    ['eachPage then eachPage', eachPage, eachPage, [['1', '2'], ['1', '2', '3'], ['1']]],
    // numStart does not number eachPage notes.
    ['eachPage (numStart 5) then eachPage', `<w:numStart w:val="5"/>${eachPage}`, eachPage, [['1', '2'], ['1', '2', '3'], ['1']]],
    // A continuous section goes on with the count of all earlier notes.
    ['eachPage then continuous', eachPage, '', [['1', '2'], ['1', '4', '5'], ['6']]],
  ] as const)('numbers %s sections sharing a page', (_name, first, second, expected) => {
    const body = referenceParagraph(1) + referenceParagraph(2, true) + referenceParagraph(3)
      + `<w:p><w:pPr>${sectPr(first)}</w:pPr></w:p>`
      + referenceParagraph(4) + referenceParagraph(5, true) + referenceParagraph(6)
      + sectPr(second, 'continuous');
    expect(pagedLabels(footnotePackage(body)).map((page) => page.body)).toEqual(expected);
  });

  it('ignores a document-wide eachPage in settings.xml (word-section-note-numbering)', () => {
    expect(pagedLabels(pagedControl(eachPage)).map((page) => page.body)).toEqual([['1', '2'], ['3', '4'], ['5', '6']]);
  });

  it('restarts an eachPage section where it begins on a page it shares', () => {
    // Section 1 numbers continuously over pages 1-2; section 2 (eachPage)
    // begins on page 2 after a continuous break (kept on the page in
    // compatibility mode 15, WORD_CONTINUOUS_SECTION_FOOTNOTE_PAGE).
    const body = referenceParagraph(1) + referenceParagraph(2, true) + referenceParagraph(3)
      + `<w:p><w:pPr>${sectPr('')}</w:pPr></w:p>`
      + referenceParagraph(4) + referenceParagraph(5, true) + referenceParagraph(6)
      + sectPr(eachPage, 'continuous');
    expect(pagedLabels(footnotePackage(body))).toEqual([
      { body: ['1', '2'], notes: ['1', '2'] },
      { body: ['3', '1', '2'], notes: ['3', '1', '2'] },
      { body: ['1'], notes: ['1'] },
    ]);
  });

  it('keeps continuous numbering without eachPage', () => {
    expect(pagedLabels(pagedControl('')).map((page) => page.body)).toEqual([['1', '2'], ['3', '4'], ['5', '6']]);
  });
});
