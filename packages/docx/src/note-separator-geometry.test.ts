import { readFile } from 'node:fs/promises';
import { beforeAll, describe, expect, it } from 'vitest';
import init, { DocxArchive } from './wasm/docx_parser.js';
import { storeZip } from './conformance/generate.js';
import { normalizeInternalDocumentModel } from './parser-model.js';
import { createLayoutServices } from './layout-runtime.js';
import { layoutDocument } from './document-layout.js';
import type { DocxDocumentModel } from './types.js';
import type { DocumentLayout, NoteLayout } from './layout/types.js';
import { textRunGeometryForPage } from './layout/text-index.js';
import { layoutSourceStore } from './layout-source-model-adapter.js';
import {
  noteSeparatorRuleSpan, wordNoteSeparatorRuleDropPt, wordNoteSeparatorRuleWidthPt, wordShortNoteSeparatorLengthPt,
} from './layout/body-pagination-compatibility.js';

// WORD_NOTE_SEPARATOR_GEOMETRY: synthetic reductions of the Windows Word
// separator controls. Synthetic glyph metrics are no font oracle; only the
// relations Word showed are asserted.
beforeAll(async () => {
  await init({ module_or_path: await readFile(new URL('./wasm/docx_parser_bg.wasm', import.meta.url)) });
});

const context = {
  font: '10px Arial', letterSpacing: '0px', fontKerning: 'none',
  measureText: (text: string) => {
    const px = parseFloat(/(\d+(?:\.\d+)?)px/.exec(context.font)?.[1] ?? '10');
    return {
      width: [...text].length * px * 0.6,
      fontBoundingBoxAscent: px * 0.8, fontBoundingBoxDescent: px * 0.2,
      actualBoundingBoxAscent: px * 0.8, actualBoundingBoxDescent: px * 0.2,
    };
  },
} as unknown as CanvasRenderingContext2D;

type Kind = 'footnote' | 'endnote';
interface Control {
  readonly kind: Kind;
  readonly listed?: boolean;
  readonly markHalfPoints?: number;
  readonly noSeparatorStories?: boolean;
  readonly textWidthPt?: number;
  readonly noteLines?: number;
  /** Size on the marker run alone (its paragraph mark stays 10pt). */
  readonly markerRunHalfPoints?: number;
  /** The listed separator story's paragraph, replacing the mark-only one. */
  readonly separatorParagraph?: string;
  /** The listed continuation separator story's paragraph. */
  readonly continuationParagraph?: string;
  /** Extra sectPr children (columns, bidi). */
  readonly sectExtra?: string;
  /** Paragraph properties of the Normal style. */
  readonly normalPPr?: string;
  /** A numbering part (its w:abstractNum and w:num children). */
  readonly numbering?: string;
  /** The numbered note's paragraphs, replacing its plain lines. */
  readonly noteParagraphs?: string;
  /** Ship a 1x1 PNG as relationship `img` of the notes part. */
  readonly noteImage?: boolean;
  /** Body of a continuationNotice story (id 3, listed unless noticeUnlisted). */
  readonly notice?: string;
  readonly noticeUnlisted?: boolean;
}

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const encode = (xml: string) => new TextEncoder().encode(xml);
const PNG_1X1 = Uint8Array.from(atob('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg=='), (c) => c.charCodeAt(0));

function control({ kind, listed = false, markHalfPoints, noSeparatorStories = false, textWidthPt = 468, noteLines = 2, markerRunHalfPoints, separatorParagraph, continuationParagraph, sectExtra = '', normalPPr, numbering, noteParagraphs, noteImage = false, notice, noticeUnlisted = false }: Control): DocxDocumentModel {
  const rPr = markHalfPoints ? `<w:rPr><w:sz w:val="${markHalfPoints}"/></w:rPr>` : '';
  const runRPr = markerRunHalfPoints ? `<w:rPr><w:sz w:val="${markerRunHalfPoints}"/></w:rPr>` : rPr;
  const special = (role: string, id: number, mark: string) => `<w:${kind} w:type="${role}" w:id="${id}">`
    + (role === 'separator' && separatorParagraph ? separatorParagraph
      : role === 'continuationSeparator' && continuationParagraph ? continuationParagraph
      : `<w:p><w:pPr>${rPr}</w:pPr><w:r>${runRPr}<w:${mark}/></w:r></w:p>`) + `</w:${kind}>`;
  const stories = noSeparatorStories ? ''
    : special('separator', -1, 'separator') + special('continuationSeparator', 0, 'continuationSeparator');
  const noticeStory = notice === undefined ? '' : `<w:${kind} w:type="continuationNotice" w:id="3">${notice}</w:${kind}>`;
  const lines = noteParagraphs ?? Array.from({ length: noteLines }, (_, index) => `<w:p><w:r><w:t>N${index}</w:t></w:r></w:p>`).join('');
  const right = Math.round((612 - 72 - textWidthPt) * 20);
  const parts = new Map<string, string>([
    ['[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
      + '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
      + '<Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/>'
      + '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
      + `<Override PartName="/word/${kind}s.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.${kind}s+xml"/>`
      + '<Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>'
      + '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>'
      + (numbering ? '<Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/>' : '')
      + '</Types>'],
    ['_rels/.rels', `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="d" Type="${R}/officeDocument" Target="word/document.xml"/></Relationships>`],
    ['word/_rels/document.xml.rels', '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
      + `<Relationship Id="n" Type="${R}/${kind}s" Target="${kind}s.xml"/><Relationship Id="s" Type="${R}/settings" Target="settings.xml"/>`
      + `<Relationship Id="t" Type="${R}/styles" Target="styles.xml"/>`
      + (numbering ? `<Relationship Id="u" Type="${R}/numbering" Target="numbering.xml"/>` : '') + '</Relationships>'],
    ...(numbering ? [['word/numbering.xml', `<w:numbering xmlns:w="${W}">${numbering}</w:numbering>`] as [string, string]] : []),
    ['word/styles.xml', `<w:styles xmlns:w="${W}"><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/>`
      + '<w:sz w:val="20"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr>'
      + '</w:pPrDefault></w:docDefaults>'
      + (normalPPr ? `<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:pPr>${normalPPr}</w:pPr></w:style>` : '')
      + '</w:styles>'],
    ['word/settings.xml', `<w:settings xmlns:w="${W}">`
      + (listed ? `<w:${kind}Pr><w:${kind} w:id="-1"/><w:${kind} w:id="0"/>`
        + (notice !== undefined && !noticeUnlisted ? `<w:${kind} w:id="3"/>` : '') + `</w:${kind}Pr>` : '')
      + '<w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat></w:settings>'],
    ['word/document.xml', `<w:document xmlns:w="${W}"><w:body><w:p><w:r><w:t>BODY</w:t></w:r>`
      + `<w:r><w:${kind}Reference w:id="1"/></w:r></w:p><w:sectPr>${sectExtra}<w:pgSz w:w="12240" w:h="15840"/>`
      + `<w:pgMar w:top="720" w:right="${right}" w:bottom="720" w:left="1440" w:header="360" w:footer="360" w:gutter="0"/></w:sectPr></w:body></w:document>`],
    [`word/${kind}s.xml`, `<w:${kind}s xmlns:w="${W}">${stories}${noticeStory}<w:${kind} w:id="1">${lines}</w:${kind}></w:${kind}s>`],
  ]);
  if (noteImage) {
    parts.set(`word/_rels/${kind}s.xml.rels`, '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
      + `<Relationship Id="img" Type="${R}/image" Target="media/p.png"/></Relationships>`);
  }
  const entries = new Map([...parts].map(([name, xml]) => [name, encode(xml)]));
  if (noteImage) entries.set('word/media/p.png', PNG_1X1);
  const archive = new DocxArchive(storeZip(entries));
  try {
    return normalizeInternalDocumentModel(JSON.parse(new TextDecoder().decode(archive.parse()))).document;
  } finally {
    archive.free();
  }
}

const render = (model: DocxDocumentModel): DocumentLayout => layoutDocument(model,
  createLayoutServices(model, { measureContext: context, allowFootnoteContinuation: true }), { currentDateMs: 0 });

function bands(layout: DocumentLayout) {
  return layout.pages.flatMap((page) => page.layers.notes)
    .filter((node): node is NoteLayout => node.kind === 'note' && node.separator.length > 0)
    .map((note) => {
      const rule = note.separator[0]!;
      return {
        heightPt: note.flowBounds.heightPt - note.story.advancePt,
        ruleOffsetPt: rule.from.yPt - note.flowBounds.yPt,
        ruleLengthPt: rule.to.xPt - rule.from.xPt,
        ruleWidthPt: rule.widthPt,
      };
    });
}

describe('word-note-separator-geometry', () => {
  it('keeps the helper geometry of the Windows controls', () => {
    expect([100, 144, 200, 467.7].map(wordShortNoteSeparatorLengthPt)).toEqual([100, 144, 144, 144]);
    expect(wordNoteSeparatorRuleWidthPt(10)).toBe(0.5);
    expect(wordNoteSeparatorRuleWidthPt(20)).toBe(1);
    expect(wordNoteSeparatorRuleDropPt(10)).toBe(1.25);
  });

  it.each(['footnote', 'endnote'] as const)('lays out the default %s separator for unlisted or missing stories', (kind) => {
    const bare = bands(render(control({ kind })))[0]!;
    // One Normal-style mark line with the rule 10pt/8 below its middle.
    expect(bare.ruleOffsetPt).toBeCloseTo(bare.heightPt / 2 + 1.25, 5);
    expect(bare.ruleLengthPt).toBe(144);
    expect(bare.ruleWidthPt).toBe(0.5);
    // An unlisted 20pt story and a missing story change nothing, nor does
    // the line rule of Normal.
    expect(bands(render(control({ kind, markHalfPoints: 40 })))[0]).toEqual(bare);
    const exact = '<w:spacing w:line="400" w:lineRule="exact"/>';
    const separatorParagraph = `<w:p><w:pPr>${exact}</w:pPr><w:r><w:separator/></w:r></w:p>`;
    expect(bands(render(control({ kind, separatorParagraph })))[0]).toEqual(bare);
    expect(bands(render(control({ kind, normalPPr: exact })))[0]).toEqual(bare);
    expect(bands(render(control({ kind, separatorParagraph, listed: true })))[0]!.heightPt).toBeCloseTo(20, 5);
    expect(bands(render(control({ kind, normalPPr: exact, listed: true })))[0]!.heightPt).toBeCloseTo(20, 5);
    expect(bands(render(control({ kind, noSeparatorStories: true })))[0]).toEqual(bare);
    // A listed 20pt story sizes the band, the rule drop and thickness.
    const listed = bands(render(control({ kind, listed: true, markHalfPoints: 40 })))[0]!;
    expect(listed.heightPt).toBeGreaterThan(bare.heightPt);
    expect(listed.ruleOffsetPt).toBeCloseTo(listed.heightPt / 2 + 2.5, 5);
    expect(listed.ruleWidthPt).toBe(1);
    // The short rule never exceeds the note area.
    expect(bands(render(control({ kind, textWidthPt: 100 })))[0]!.ruleLengthPt).toBe(100);
  });

  it('draws the default footnote continuation rule short and the endnote rule full', () => {
    for (const [kind, width, expected] of [
      ['footnote', 468, 144], ['footnote', 200, 144], ['endnote', 468, 468], ['endnote', 200, 200],
    ] as const) {
      const continued = bands(render(control({ kind, textWidthPt: width, noteLines: 120 })));
      expect(continued.length).toBeGreaterThan(1);
      expect(continued[1]!.ruleLengthPt).toBe(expected);
    }
  });

  it('prints the footnote continuation notice below the note text of each page it continues from', () => {
    // ECMA-376 §17.18.33 continuationNotice; Word prints it as the last line
    // of the note area of a page whose footnote continues (docx-077, Word PDF).
    const notes = (layout: DocumentLayout) => layout.pages.flatMap((page) => page.layers.notes)
      .filter((node): node is NoteLayout => node.kind === 'note');
    const plain = notes(render(control({ kind: 'footnote', listed: true, noteLines: 120 })));
    const one = notes(render(control({
      kind: 'footnote', listed: true, noteLines: 120, notice: '<w:p><w:r><w:t>CONT</w:t></w:r></w:p>',
    })));
    expect(plain.some((note) => note.trailing)).toBe(false);
    expect(one.length).toBeGreaterThan(1);
    // Every page but the last carries the notice after its note text; the
    // notice line comes out of that page's note lines.
    for (const note of one.slice(0, -1)) {
      expect(note.trailing?.role).toBe('continuationNotice');
      expect(note.trailing?.source.storyInstance).toBe('selected:continuation-notice');
      expect(note.trailing!.flowBounds.yPt).toBeCloseTo(note.story.flowBounds.yPt + note.story.advancePt, 5);
    }
    expect(one.at(-1)!.trailing).toBeUndefined();
    const lines = (note: NoteLayout) => note.story.blocks.length;
    expect(lines(one[0]!)).toBe(lines(plain[0]!) - 1);
    // A notice of two paragraphs paints both and reserves both lines.
    const two = notes(render(control({
      kind: 'footnote', listed: true, noteLines: 120,
      notice: '<w:p><w:r><w:t>CONT</w:t></w:r></w:p><w:p><w:r><w:t>MORE</w:t></w:r></w:p>',
    })));
    expect(two[0]!.trailing?.followingParagraphs).toHaveLength(1);
    expect(two[0]!.trailing!.advancePt).toBeCloseTo(2 * one[0]!.trailing!.advancePt, 5);
    expect(lines(two[0]!)).toBe(lines(plain[0]!) - 2);
    // An empty notice paragraph reserves its mark line (it is a paragraph).
    const empty = notes(render(control({ kind: 'footnote', listed: true, noteLines: 120, notice: '<w:p/>' })));
    expect(empty[0]!.trailing?.role).toBe('continuationNotice');
    // Not printed, as before: an unlisted story with another id, a story of
    // only a vanished empty mark, and shapes the shared story does not lay
    // out (a numbered paragraph, a table, a text box).
    for (const variant of [
      { notice: '<w:p><w:r><w:t>CONT</w:t></w:r></w:p>', noticeUnlisted: true },
      { notice: '<w:p><w:pPr><w:rPr><w:vanish/></w:rPr></w:pPr></w:p>' },
      { notice: '<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr><w:r><w:t>CONT</w:t></w:r></w:p>',
        numbering: '<w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>' },
      { notice: '<w:tbl><w:tr><w:tc><w:p><w:r><w:t>CONT</w:t></w:r></w:p></w:tc></w:tr></w:tbl><w:p/>' },
    ]) {
      const result = notes(render(control({ kind: 'footnote', listed: true, noteLines: 120, ...variant })));
      expect(result.some((note) => note.trailing)).toBe(false);
      expect(lines(result[0]!)).toBe(lines(plain[0]!));
    }
  });

  it('keeps the rule inside the note area for page-wide, right-to-left and other producers', () => {
    const columns = [{ xPt: 72, wPt: 120 }, { xPt: 212, wPt: 120 }];
    const span = (overrides: Partial<Parameters<typeof noteSeparatorRuleSpan>[0]>) => noteSeparatorRuleSpan({
      word: true, kind: 'footnote', mode: 'short', continuing: false, pageWide: true, rtl: false,
      container: { xPt: 72, widthPt: 120 }, columns, ...overrides,
    });
    // Mode 15: the page-wide area spans both columns (72-332).
    expect(span({})).toEqual({ fromXPt: 72, toXPt: 216 });
    // Right to left: the rule starts at the area's right edge, never past it.
    expect(span({ rtl: true, container: { xPt: 212, widthPt: 120 } })).toEqual({ fromXPt: 188, toXPt: 332 });
    // A page-wide endnote continuation spans the whole area, not one column.
    expect(span({ kind: 'endnote', mode: 'default', continuing: true })).toEqual({ fromXPt: 72, toXPt: 332 });
    // Per-column bands keep their column.
    expect(span({ pageWide: false })).toEqual({ fromXPt: 72, toXPt: 192 });
    // Another producer keeps the library policy: a third of the column, and
    // a story-less continuation spans it.
    expect(span({ word: false, container: { xPt: 72, widthPt: 300 } })).toEqual({ fromXPt: 72, toXPt: 172 });
    expect(span({ word: false, mode: 'default', continuing: true, container: { xPt: 72, widthPt: 300 } }))
      .toEqual({ fromXPt: 72, toXPt: 372 });
  });

  it.each(['footnote', 'endnote'] as const)('sizes a %s band and rule from a marker run formatted unlike its mark', (kind) => {
    const bare = bands(render(control({ kind, listed: true })))[0]!;
    const marker = bands(render(control({ kind, listed: true, markerRunHalfPoints: 40 })))[0]!;
    // The 20pt marker run shares the 10pt mark's line and sizes the rule.
    expect(marker.heightPt).toBeGreaterThan(bare.heightPt);
    expect(marker.ruleWidthPt).toBe(1);
    expect(marker.ruleOffsetPt).toBeCloseTo(marker.heightPt / 2 + 2.5, 5);
    expect(marker.ruleLengthPt).toBe(144);
  });

  it('lays a listed separator out in a right-to-left mode-15 page-wide area, rule inside it', () => {
    // Two 120pt columns and a 20pt gap (a 260pt area at 72-332pt).
    const layout = render(control({
      kind: 'footnote', listed: true, textWidthPt: 260,
      sectExtra: '<w:cols w:num="2" w:space="400"/><w:bidi/>',
      separatorParagraph: '<w:p><w:r><w:t>A</w:t></w:r><w:r><w:separator/></w:r></w:p>',
    }));
    const note = layout.pages[0]!.layers.notes.find((node): node is NoteLayout => node.kind === 'note')!;
    const rule = note.leading!.rule!.segment;
    expect(rule.from.xPt).toBeGreaterThanOrEqual(72);
    expect(rule.to.xPt).toBeLessThanOrEqual(332);
    expect(rule.to.xPt - rule.from.xPt).toBe(144);
    // The paragraph starts at the area's left edge: its text precedes the rule.
    expect(rule.from.xPt).toBeCloseTo(72 + 6, 5);
  });

  it('keeps separator text in the marker run and around line breaks', () => {
    const text = (separatorParagraph: string) => {
      const layout = render(control({ kind: 'footnote', listed: true, separatorParagraph }));
      const note = layout.pages[0]!.layers.notes.find((node): node is NoteLayout => node.kind === 'note')!;
      const paragraph = note.leading?.paragraph;
      return {
        text: paragraph?.kind === 'paragraph' ? paragraph.lines.map((line) => line.placements
          .flatMap((placement) => placement.kind === 'text' ? [placement.text.replace(/\u200b/gu, '')] : []).join('')) : [],
        rule: note.leading?.rule !== undefined,
      };
    };
    expect(text('<w:p><w:r><w:t>BEFORE</w:t><w:separator/><w:t>AFTER</w:t></w:r></w:p>'))
      .toEqual({ text: ['BEFOREAFTER'], rule: true });
    expect(text('<w:p><w:r><w:t>A</w:t><w:br/><w:t>B</w:t></w:r><w:r><w:separator/></w:r></w:p>'))
      .toEqual({ text: ['A', 'B'], rule: true });
  });

  it('keeps the default band when the Normal style has a paragraph border', () => {
    const plain = bands(render(control({ kind: 'endnote' })))[0]!;
    const bordered = bands(render(control({
      kind: 'endnote', normalPPr: '<w:pBdr><w:top w:val="single" w:sz="4" w:space="1" w:color="000000"/></w:pBdr>',
    })))[0]!;
    expect(bordered).toEqual(plain);
  });

  const leadingOf = (layout: DocumentLayout) => layout.pages[0]!.layers.notes
    .find((node): node is NoteLayout => node.kind === 'note')!;
  const paragraphTexts = (note: NoteLayout) => [note.leading?.paragraph, ...(note.leading?.followingParagraphs ?? [])]
    .flatMap((paragraph) => paragraph?.kind === 'paragraph' ? [paragraph.lines.map((line) => line.placements
      .flatMap((placement) => placement.kind === 'text' ? [placement.text] : []).join('')).join('|')] : []);

  it('renders a listed story without a marker, and text in other paragraphs', () => {
    const plain = leadingOf(render(control({ kind: 'footnote', listed: true,
      separatorParagraph: '<w:p><w:r><w:t>NOTES</w:t></w:r></w:p>' })));
    expect(paragraphTexts(plain)).toEqual(['NOTES']);
    expect(plain.leading?.rule).toBeUndefined();
    expect(plain.separator).toEqual([]);
    const two = leadingOf(render(control({ kind: 'footnote', listed: true,
      separatorParagraph: '<w:p><w:r><w:t>NOTES</w:t></w:r></w:p><w:p><w:r><w:t>A</w:t></w:r><w:r><w:separator/></w:r></w:p>' })));
    expect(paragraphTexts(two).map((text) => text.replace(/\u200b/gu, ''))).toEqual(['NOTES', 'A']);
    expect(two.leading?.rule?.segment.from.yPt).toBeGreaterThan(two.leading!.paragraph!.flowBounds.yPt
      + two.leading!.paragraph!.flowBounds.heightPt);
  });

  it('reads runs of a second WordprocessingML prefix and authored U+FFFC/U+200B as text', () => {
    const aliased = leadingOf(render(control({ kind: 'footnote', listed: true,
      separatorParagraph: `<w:p xmlns:a="${W}"><w:r><w:t>W1</w:t><w:separator/><w:t>W2</w:t></w:r><a:r><a:t>A1</a:t></a:r></w:p>` })));
    expect(paragraphTexts(aliased).map((text) => text.replace(/\u200b/gu, ''))).toEqual(['W1W2A1']);
    const authored = leadingOf(render(control({ kind: 'footnote', listed: true,
      separatorParagraph: '<w:p><w:r><w:t>&#xFFFC;</w:t></w:r><w:r><w:separator/></w:r><w:r><w:t>AFTER</w:t></w:r></w:p>' })));
    expect(paragraphTexts(authored)[0]).toContain('\ufffc');
    expect(paragraphTexts(authored)[0]).toContain('AFTER');
    expect(authored.leading?.rule).toBeDefined();
    // A 10pt authored U+200B beside a 20pt marker run: the marker sizes the rule.
    const zwsp = leadingOf(render(control({ kind: 'footnote', listed: true,
      separatorParagraph: '<w:p><w:r><w:t>&#x200B;</w:t></w:r><w:r><w:rPr><w:sz w:val="40"/></w:rPr><w:separator/></w:r></w:p>' })));
    expect(zwsp.leading?.rule?.segment.widthPt ?? zwsp.separator[0]?.widthPt).toBe(1);
  });

  it('keeps a short rule inside the note area under a large indent', () => {
    const note = leadingOf(render(control({ kind: 'footnote', listed: true, textWidthPt: 100,
      separatorParagraph: '<w:p><w:pPr><w:ind w:left="3000"/></w:pPr><w:r><w:rPr><w:sz w:val="40"/></w:rPr><w:separator/></w:r></w:p>' })));
    const rule = note.leading?.rule?.segment ?? note.separator[0]!;
    expect(rule.from.xPt).toBeGreaterThanOrEqual(72);
    expect(rule.from.xPt).toBeLessThanOrEqual(rule.to.xPt);
    expect(rule.to.xPt).toBeLessThanOrEqual(172);
  });

  it('keeps the default band when Normal has automatic spacing after', () => {
    const plain = bands(render(control({ kind: 'endnote' })))[0]!;
    const automatic = bands(render(control({ kind: 'endnote', normalPPr: '<w:spacing w:afterAutospacing="1"/>' })))[0]!;
    expect(automatic).toEqual(plain);
  });

  it('accepts range markup around the marker and keeps the marker metrics out of the text index', () => {
    const layout = render(control({ kind: 'footnote', listed: true,
      separatorParagraph: '<w:p><w:proofErr w:type="spellStart"/><w:bookmarkStart w:id="1" w:name="s"/>'
        + '<w:r><w:t>Sources</w:t><w:separator/></w:r><w:bookmarkEnd w:id="1"/><w:r><w:t>Below</w:t></w:r></w:p>' }));
    const note = leadingOf(layout);
    expect(note.leading?.rule).toBeDefined();
    expect(paragraphTexts(note)).toEqual(['SourcesBelow']);
    const texts = textRunGeometryForPage(layout, 0).map((run) => run.placement.text).join('');
    expect(texts).toContain('Sources');
    expect(texts).not.toContain('\u200b');
  });

  const separatorOf = (separatorParagraph: string) => leadingOf(render(control({ kind: 'footnote', listed: true, separatorParagraph })));
  const ruleOf = (note: NoteLayout) => note.leading?.rule?.segment ?? note.separator[0];
  const clean = (texts: readonly string[]) => texts.map((text) => text.replace(/​/gu, ''));

  it('keeps a story whose marker is replaced with tracked changes', () => {
    // §17.13.5: the deleted marker leaves the story; the inserted one is its marker.
    const replaced = separatorOf('<w:p><w:del w:id="9" w:author="A"><w:r><w:separator/></w:r></w:del>'
      + '<w:ins w:id="10" w:author="A"><w:r><w:separator/></w:r></w:ins><w:r><w:t>LABEL</w:t></w:r></w:p>');
    expect(clean(paragraphTexts(replaced))).toEqual(['LABEL']);
    expect(replaced.leading?.rule).toBeDefined();
    // A deleted marker alone: the story keeps its text and draws no rule.
    const deleted = separatorOf('<w:p><w:del w:id="9" w:author="A"><w:r><w:separator/></w:r></w:del><w:r><w:t>LABEL</w:t></w:r></w:p>');
    expect(paragraphTexts(deleted)).toEqual(['LABEL']);
    expect(ruleOf(deleted)).toBeUndefined();
  });

  it('keeps tracked insertions inside a separator hyperlink', () => {
    const note = separatorOf('<w:p><w:hyperlink w:anchor="x"><w:ins w:id="11" w:author="A"><w:r><w:t>INSERTED</w:t></w:r></w:ins>'
      + '<w:r><w:t>KEPT</w:t></w:r></w:hyperlink><w:r><w:separator/></w:r></w:p>');
    expect(clean(paragraphTexts(note))).toEqual(['INSERTEDKEPT']);
    expect(note.leading?.rule).toBeDefined();
  });

  it('paints a field beside the marker', () => {
    const note = separatorOf('<w:p><w:fldSimple w:instr=" PAGE "><w:r><w:t>9</w:t></w:r></w:fldSimple><w:r><w:separator/></w:r></w:p>');
    expect(note.leading?.paragraph).toBeDefined();
    expect(clean(paragraphTexts(note))).toEqual(['1']);
    const marker = ruleOf(note)!;
    expect(marker.from.xPt).toBeGreaterThan(72);
    // PAGE reads each destination page: a continued endnote's continuation
    // separator shows 2, 3, ...
    const continued = render(control({ kind: 'endnote', listed: true, noteLines: 240,
      continuationParagraph: '<w:p><w:fldSimple w:instr=" PAGE "><w:r><w:t>9</w:t></w:r></w:fldSimple><w:r><w:continuationSeparator/></w:r></w:p>' }));
    const pageTexts = continued.pages.slice(1).map((page) => {
      const leading = page.layers.notes.find((node): node is NoteLayout => node.kind === 'note')?.leading;
      return leading ? clean(paragraphTexts({ leading } as NoteLayout)).join('') : '';
    });
    expect(pageTexts.length).toBeGreaterThan(1);
    // The full marker owns the line after the number.
    expect(pageTexts).toEqual(pageTexts.map((_, index) => `${index + 2}|`));
  });

  it('resolves pagination fields in a separator story', () => {
    const fieldText = (instr: string, extra: Partial<Control> = {}) => {
      const layout = render(control({ kind: 'footnote', listed: true, noteLines: 120, ...extra,
        separatorParagraph: `<w:p><w:fldSimple w:instr=" ${instr} "><w:r><w:t>9</w:t></w:r></w:fldSimple><w:r><w:separator/></w:r></w:p>` }));
      return { pages: layout.pages.length, text: clean(paragraphTexts(leadingOf(layout))).join('') };
    };
    // NUMPAGES as the document's only pagination field.
    const total = fieldText('NUMPAGES');
    expect(total.pages).toBeGreaterThan(1);
    expect(total.text).toBe(String(total.pages));
    // PAGE alone, numbered from the section's start.
    expect(fieldText('PAGE', { sectExtra: '<w:pgNumType w:start="12"/>' }).text).toBe('12');
  });

  it('keeps separator text beside a symbol and under a paragraph border', () => {
    const symbol = separatorOf('<w:p><w:r><w:t>Sources</w:t></w:r><w:r><w:separator/></w:r>'
      + '<w:r><w:sym w:font="Wingdings" w:char="F0A7"/></w:r></w:p>');
    expect(clean(paragraphTexts(symbol))[0]).toMatch(/^Sources./u);
    expect(symbol.leading?.rule).toBeDefined();
    const bordered = separatorOf('<w:p><w:pPr><w:pBdr><w:bottom w:val="single" w:sz="4" w:space="1" w:color="000000"/></w:pBdr></w:pPr>'
      + '<w:r><w:t>Sources</w:t></w:r><w:r><w:separator/></w:r></w:p>');
    expect(clean(paragraphTexts(bordered))).toEqual(['Sources']);
    expect(bordered.leading?.paragraph?.kind === 'paragraph' && bordered.leading.paragraph.borders.length).toBeGreaterThan(0);
    // A marker-only bordered paragraph paints its border too.
    const bare = separatorOf('<w:p><w:pPr><w:pBdr><w:bottom w:val="single" w:sz="4" w:space="1" w:color="000000"/></w:pBdr></w:pPr>'
      + '<w:r><w:separator/></w:r></w:p>');
    expect(bare.leading?.paragraph?.kind === 'paragraph' && bare.leading.paragraph.borders.length).toBeGreaterThan(0);
    expect(bare.leading?.rule).toBeDefined();
  });

  it('keeps separator parsing out of the notes\' list counters', () => {
    const numbering = '<w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/>'
      + '<w:lvlText w:val="%1."/></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>';
    const numbered = (text: string) => `<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr><w:r><w:t>${text}</w:t></w:r></w:p>`;
    const layout = render(control({ kind: 'footnote', listed: true, numbering,
      separatorParagraph: '<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr><w:r><w:separator/></w:r></w:p>',
      noteParagraphs: numbered('A') + numbered('B') }));
    const note = leadingOf(layout);
    const labels = note.story.blocks.map((block) => block.kind === 'paragraph'
      ? block.lines[0]!.placements.flatMap((placement) => placement.kind === 'text' ? [placement.text] : []).join('') : '');
    expect(labels.map((label) => label.replace(/\s+/gu, ''))).toEqual(['1.A', '2.B']);
  });

  it('keeps a story with block-level range markup between its paragraphs', () => {
    const note = separatorOf('<w:bookmarkStart w:id="7" w:name="sep"/><w:p><w:r><w:t>Sources</w:t></w:r><w:r><w:separator/></w:r></w:p>'
      + '<w:commentRangeStart w:id="3"/><w:p><w:r><w:t>Continued caption</w:t></w:r></w:p><w:commentRangeEnd w:id="3"/><w:bookmarkEnd w:id="7"/>');
    expect(clean(paragraphTexts(note))).toEqual(['Sources', 'Continued caption']);
    expect(note.leading?.rule).toBeDefined();
  });

  it('parses a separator story like a note body', () => {
    // A block content control around the separator paragraph.
    const wrapped = separatorOf('<w:sdt><w:sdtPr/><w:sdtContent><w:p><w:r><w:t>FOOTNOTES</w:t></w:r><w:r><w:separator/></w:r></w:p></w:sdtContent></w:sdt>');
    expect(clean(paragraphTexts(wrapped))).toEqual(['FOOTNOTES']);
    expect(wrapped.leading?.rule).toBeDefined();
    // A hidden paragraph mark leaves the visible caption and marker.
    const hiddenMark = separatorOf('<w:p><w:pPr><w:rPr><w:vanish/></w:rPr></w:pPr><w:r><w:t>Sources</w:t></w:r><w:r><w:separator/></w:r></w:p>');
    expect(clean(paragraphTexts(hiddenMark))).toEqual(['Sources']);
    expect(hiddenMark.leading?.rule).toBeDefined();
  });

  it('keeps text after the marker in the same run', () => {
    const note = separatorOf('<w:p><w:r><w:separator/><w:noBreakHyphen/><w:t>Sources</w:t></w:r></w:p>');
    expect(clean(paragraphTexts(note))).toEqual(['-Sources']);
    expect(note.leading?.rule).toBeDefined();
  });

  it('drops a hidden marker and keeps the visible separator text', () => {
    const note = separatorOf('<w:p><w:r><w:rPr><w:vanish/></w:rPr><w:separator/></w:r><w:r><w:t>Sources</w:t></w:r></w:p>');
    expect(paragraphTexts(note)).toEqual(['Sources']);
    expect(ruleOf(note)).toBeUndefined();
  });

  it('evaluates a complex field that spans separator paragraphs', () => {
    const note = separatorOf('<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r>'
      + '<w:r><w:fldChar w:fldCharType="separate"/></w:r></w:p><w:p><w:r><w:t>9</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>'
      + '<w:r><w:separator/></w:r></w:p>');
    expect(clean(paragraphTexts(note)).join('')).not.toContain('9');
    expect(clean(paragraphTexts(note)).join('')).toContain('1');
  });

  it('keeps an inline picture and the text of a separator story', () => {
    const EMU = 12700;
    const picture = '<w:r><w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing">'
      + `<wp:extent cx="${12 * EMU}" cy="${8 * EMU}"/><wp:docPr id="5" name="p"/>`
      + '<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">'
      + '<pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:nvPicPr><pic:cNvPr id="5" name="p.png"/><pic:cNvPicPr/></pic:nvPicPr>'
      + `<pic:blipFill><a:blip xmlns:r="${R}" r:embed="img"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>`
      + `<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${12 * EMU}" cy="${8 * EMU}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>`
      + '</pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>';
    const vml = '<w:r><w:pict xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office">'
      + '<v:shape id="p1" type="#_x0000_t75" style="width:12pt;height:8pt">'
      + `<v:imagedata xmlns:r="${R}" r:id="img" o:title=""/></v:shape></w:pict></w:r>`;
    const alternate = picture.replace('<w:drawing>', '<w:drawing><mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">'
      + '<mc:Choice Requires="wp14" xmlns:wp14="http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing">')
      .replace('</w:drawing>', '</mc:Choice></mc:AlternateContent></w:drawing>');
    // Every inline picture form keeps the story and its text.
    for (const form of [vml, alternate]) {
      const other = leadingOf(render(control({ kind: 'footnote', listed: true, noteImage: true,
        separatorParagraph: `<w:p>${form}<w:r><w:t>Sources</w:t></w:r><w:r><w:separator/></w:r></w:p>` })));
      expect(clean(paragraphTexts(other))).toEqual(['Sources']);
      expect(other.leading?.rule).toBeDefined();
    }
    const split = leadingOf(render(control({ kind: 'footnote', listed: true, noteImage: true,
      separatorParagraph: `<w:p>${vml}<w:r><w:t>Sources</w:t></w:r></w:p><w:p><w:r><w:separator/></w:r></w:p>` })));
    expect(clean(paragraphTexts(split))).toEqual(['Sources', '']);
    expect(split.leading?.rule).toBeDefined();

    const model = control({ kind: 'footnote', listed: true, noteImage: true,
      separatorParagraph: `<w:p>${picture}<w:r><w:t>Sources</w:t></w:r><w:r><w:separator/></w:r></w:p>` });
    const note = leadingOf(render(model));
    expect(clean(paragraphTexts(note))).toEqual(['Sources']);
    const placements = note.leading?.paragraph?.kind === 'paragraph'
      ? note.leading.paragraph.lines.flatMap((line) => line.placements) : [];
    const picturePlacement = placements.find((placement) => placement.kind === 'resource');
    expect(picturePlacement).toBeDefined();
    // Paint resolves it from the same source-keyed registry.
    expect(layoutSourceStore(model).paintResources.keys)
      .toContain(picturePlacement?.kind === 'resource' ? picturePlacement.resourceKey : '');
    expect(note.leading?.rule).toBeDefined();
  });

  it('draws the rule in the marker run colour', () => {
    expect(ruleOf(separatorOf('<w:p><w:r><w:rPr><w:color w:val="FF0000"/></w:rPr><w:separator/></w:r></w:p>'))!.color).toBe('#FF0000');
    expect(ruleOf(separatorOf('<w:p><w:r><w:rPr><w:color w:val="auto"/></w:rPr><w:separator/></w:r></w:p>'))!.color).toBe('#000000');
  });

  it('sizes an rtl marker rule from its complex-script size', () => {
    const note = separatorOf('<w:p><w:r><w:rPr><w:rtl/><w:sz w:val="20"/><w:szCs w:val="40"/></w:rPr><w:separator/></w:r></w:p>');
    const rule = ruleOf(note)!;
    expect(rule.widthPt).toBe(1);
  });

  it('positions a marker-only separator by its paragraph indent', () => {
    // w:ind/@w:left 600 twips: the rule starts 30pt into the 72pt note area,
    // as it does when the marker run has its own (empty) properties.
    const bare = ruleOf(separatorOf('<w:p><w:pPr><w:ind w:left="600"/></w:pPr><w:r><w:separator/></w:r></w:p>'))!;
    const formatted = ruleOf(separatorOf('<w:p><w:pPr><w:ind w:left="600"/></w:pPr><w:r><w:rPr/><w:separator/></w:r></w:p>'))!;
    expect(bare.from.xPt).toBeCloseTo(102, 6);
    expect(bare).toEqual(formatted);
    // Without an indent the bare marker keeps the default band and rule.
    const plain = render(control({ kind: 'footnote', listed: true }));
    expect(bands(plain)[0]).toEqual(bands(render(control({ kind: 'footnote' })))[0]);
    expect(ruleOf(leadingOf(plain))!.from.xPt).toBeCloseTo(72, 6);
  });

  it('gives a separator story line of one tab the line of its paragraph mark', () => {
    // WORD_TAB_ONLY_LINE_MARK_HEIGHT: the 20pt tab does not enter the band.
    const heightPt = (second: string) => {
      const note = separatorOf(`<w:p><w:r><w:separator/></w:r></w:p>${second}`);
      return note.flowBounds.heightPt - note.story.advancePt;
    };
    const empty = heightPt('<w:p/>');
    expect(empty).toBeGreaterThan(heightPt(''));
    expect(heightPt('<w:p><w:r><w:rPr><w:sz w:val="40"/></w:rPr><w:tab/></w:r></w:p>')).toBeCloseTo(empty, 6);
  });
});
