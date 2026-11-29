import { readFileSync } from 'node:fs';
import { storedZip } from '@silurus/ooxml-core/testing';
import { beforeAll, expect, it } from 'vitest';
import { layoutDocument } from './document-layout.js';
import { createLayoutServices } from './layout-runtime.js';
import type { NoteLayout } from './layout/types.js';
import { normalizeInternalDocumentModel } from './parser-model.js';
import { initSync, parse_docx } from './wasm/docx_parser.js';

const w = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const rel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
type Grid = 'none' | 'lines' | 'linesAndChars';
type Direction = 'lrTb' | 'tbRl';
type NoteKind = 'footnote' | 'endnote';
type ContinuationStory = 'default' | 'caption';

beforeAll(() => {
  initSync({ module: readFileSync(new URL('./wasm/docx_parser_bg.wasm', import.meta.url)) });
});

function render(
  direction: Direction,
  grid: Grid,
  listed: boolean,
  kind: NoteKind = 'footnote',
  noteLines = 2,
  continuation: ContinuationStory = 'default',
) {
  const text = (value: string) => `<w:p><w:r><w:t>${value}</w:t></w:r></w:p>`;
  const separator = (role: string, id: string, mark = role, after = '') =>
    `<w:${kind} w:type="${role}" w:id="${id}"><w:p><w:r><w:${mark}/></w:r>${after}</w:p></w:${kind}>`;
  const bytes = storedZip([
    ['[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/></Types>'],
    ['word/_rels/document.xml.rels', `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
      <Relationship Id="notes" Type="${rel}/${kind}s" Target="${kind}s.xml"/>
      <Relationship Id="settings" Type="${rel}/settings" Target="settings.xml"/>
      <Relationship Id="styles" Type="${rel}/styles" Target="styles.xml"/>
    </Relationships>`],
    ['word/document.xml', `<w:document xmlns:w="${w}"><w:body>
      <w:p><w:r><w:t>参照</w:t><w:${kind}Reference w:id="1"/></w:r></w:p>
      <w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/>
        <w:textDirection w:val="${direction}"/>
        ${grid === 'none' ? '' : `<w:docGrid w:type="${grid}" w:linePitch="360" w:charSpace="0"/>`}
      </w:sectPr>
    </w:body></w:document>`],
    ['word/settings.xml', `<w:settings xmlns:w="${w}">
      ${listed ? `<w:${kind}Pr><w:${kind} w:id="-1"/><w:${kind} w:id="0"/></w:${kind}Pr>` : ''}
      <w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat>
    </w:settings>`],
    ['word/styles.xml', `<w:styles xmlns:w="${w}"><w:docDefaults>
      <w:rPrDefault><w:rPr><w:rFonts w:ascii="MS Mincho" w:hAnsi="MS Mincho" w:eastAsia="MS Mincho"/>
        <w:sz w:val="21"/><w:lang w:val="en-US" w:eastAsia="ja-JP"/>
      </w:rPr></w:rPrDefault>
      <w:pPrDefault><w:pPr><w:spacing w:after="0"/></w:pPr></w:pPrDefault>
    </w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>
    </w:styles>`],
    [`word/${kind}s.xml`, `<w:${kind}s xmlns:w="${w}">
      ${separator('separator', '-1')}
      ${separator('continuationSeparator', '0', 'continuationSeparator',
        continuation === 'caption' ? '<w:r><w:t>Continuation caption</w:t></w:r>' : '')}
      <w:${kind} w:id="1">${Array.from({ length: noteLines }, (_, i) => text(`NOTE-${i + 1} 注記`)).join('')}</w:${kind}>
    </w:${kind}s>`],
  ]);
  const { document } = normalizeInternalDocumentModel(JSON.parse(new TextDecoder().decode(parse_docx(bytes))));
  const measureContext = {
    font: '14px MS Mincho', letterSpacing: '0px', fontKerning: 'none',
    measureText(text: string) {
      // MS Mincho's 220/-36 design box at 256 UPM, independent of the host's fonts.
      const em = 14;
      return {
        width: [...text].length * em / 2,
        fontBoundingBoxAscent: em * 220 / 256, fontBoundingBoxDescent: em * 36 / 256,
        actualBoundingBoxAscent: em * 220 / 256, actualBoundingBoxDescent: em * 36 / 256,
      };
    },
  } as unknown as CanvasRenderingContext2D;
  const services = createLayoutServices(document, { measureContext, allowFootnoteContinuation: true });
  const { pages } = layoutDocument(document, services, { currentDateMs: 0 });
  expect(pages[0]!.section.textDirection).toBe(direction);
  return pages.flatMap(
    page => page.layers.notes.filter((node): node is NoteLayout => node.kind === 'note'),
  );
}

const bandAdvance = (note: NoteLayout) => note.story.flowBounds.yPt - note.flowBounds.yPt;

function offsets(note: NoteLayout) {
  const [first, second] = note.story.blocks.flatMap(
    block => block.kind === 'paragraph' ? block.lines.map(line => line.baselinePt) : [],
  );
  const rule = note.separator[0]!;
  return {
    advance: bandAdvance(note),
    firstBaseline: first! - note.story.flowBounds.yPt,
    ruleToFirst: first! - (rule.from.yPt - rule.widthPt / 2),
    pitch: second! - first!,
  };
}

it.each([
  { direction: 'lrTb', naturalPitch: 13.56, offGridGap: 13.68, onGridGap: 15.96 },
  { direction: 'tbRl', naturalPitch: 14.16, offGridGap: 14.04, onGridGap: 16.08 },
] as const)('keeps listed and implicit $direction separator stories off the grid', ({
  direction, naturalPitch, offGridGap, onGridGap,
}) => {
  const offGrid = offsets(render(direction, 'none', true)[0]!);
  // The shared mark-only box and the note use the same nominal face and size.
  // Half a point allows for PDF quantization and the direction-specific
  // difference in Word's natural line metrics.
  expect(Math.abs(offGrid.advance - offGridGap)).toBeLessThan(0.5);
  expect(Math.abs(offGrid.pitch - naturalPitch)).toBeLessThan(0.5);
  expect(offsets(render(direction, 'none', false)[0]!)).toEqual(offGrid);

  for (const grid of ['lines', 'linesAndChars'] as const) {
    const onGrid = offsets(render(direction, grid, true)[0]!);
    expect(offsets(render(direction, grid, false)[0]!)).toEqual(onGrid);
    expect(onGrid.advance).toBeCloseTo(offGrid.advance, 6);
    expect(onGrid.pitch).toBeCloseTo(18, 6);
    // Compare the measured baseline shift with the same rule geometry as the
    // grid-free control. This isolates the separator and note line allocation.
    expect(Math.abs((onGrid.ruleToFirst - offGrid.ruleToFirst) - (onGridGap - offGridGap))).toBeLessThan(0.3);
    const separatorToNote = onGrid.advance + onGrid.firstBaseline - offGrid.firstBaseline;
    expect(Math.abs(separatorToNote - onGridGap)).toBeLessThan(0.5);
  }
});

it.each([
  { kind: 'footnote', listed: false, continuation: 'default', short: true },
  { kind: 'footnote', listed: true, continuation: 'default', short: true },
  { kind: 'footnote', listed: true, continuation: 'caption', short: true },
  { kind: 'endnote', listed: false, continuation: 'default', short: false },
  { kind: 'endnote', listed: true, continuation: 'default', short: false },
] as const)('keeps the $kind $continuation rule off the grid (listed: $listed)', ({ kind, listed, continuation, short }) => {
  // The Word grid controls measure ordinary separators. This checks that
  // both selected roles use the same off-grid acquisition on later pages.
  const [first, continued] = render('lrTb', 'lines', listed, kind, 48, continuation);
  const advance = bandAdvance(first!);
  expect(advance).toBeGreaterThan(13);
  expect(advance).toBeLessThan(15);
  expect(bandAdvance(continued!)).toBeCloseTo(advance, 6);
  const span = (note: NoteLayout) => note.separator[0]!.to.xPt - note.separator[0]!.from.xPt;
  expect(span(first!)).toBeCloseTo(144, 6);
  expect(span(continued!)).toBeCloseTo(short ? 144 : (11906 - 2 * 1440) / 20, 6);
  if (continuation === 'caption') expect(continued!.leading).toBeUndefined();
});

it('keeps the caption and full rule of a listed endnote continuation', () => {
  const [, continued] = render('lrTb', 'lines', true, 'endnote', 48, 'caption');
  const leading = continued!.leading!;
  const { from, to } = leading.rule!.segment;
  expect(to.xPt - from.xPt).toBeCloseTo((11906 - 2 * 1440) / 20, 6);
  expect(leading.paragraph?.kind).toBe('paragraph');
  if (leading.paragraph?.kind === 'paragraph') expect(leading.paragraph.lines).toHaveLength(2);
});
