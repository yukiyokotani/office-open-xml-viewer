/// <reference types="node" />

import { readFile } from 'node:fs/promises';
import { beforeAll, describe, expect, it } from 'vitest';
import init, { DocxArchive } from '../wasm/docx_parser.js';
import type { DocxDocumentModel } from '../types.js';
import { normalizeInternalDocumentModel } from '../parser-model.js';
import { createLayoutServices } from '../layout-runtime.js';
import { layoutDocument } from '../document-layout.js';
import type {
  DeepReadonly, DocumentLayout, LayoutPage, LineLayout, PaintNode, TextDecorationLayout, TextPlacement,
} from '../layout/types.js';
import { paintLayoutPageContent } from '../paint/canvas-page.js';
import { generateFixtureDocx } from './generate.js';

// The §17.13.5 markup view (`word-track-change-decoration`,
// `word-track-change-author-palette`), end to end over the real parser.

/** Ink of the glyphs that place the rules, at any size. `_` lies 1-2 below
 * the baseline and `-` 3-4 above it. */
const INK: Readonly<Record<string, readonly [ascent: number, descent: number]>> = {
  _: [-1, 2], '-': [4, -3],
};

function measureContext(): CanvasRenderingContext2D {
  return {
    font: '', letterSpacing: '0px', fontKerning: 'auto',
    measureText: (text: string) => {
      const [ascent, descent] = INK[text] ?? [8, 0];
      return {
        // U+0628 is half as wide after another, as joined forms are: text
        // shaped in pieces is wider than whole.
        width: [...text].length * 6 - (text.match(/\u0628(?=\u0628)/gu)?.length ?? 0) * 3,
        actualBoundingBoxAscent: ascent, actualBoundingBoxDescent: descent,
        fontBoundingBoxAscent: 8, fontBoundingBoxDescent: 2,
      };
    },
  } as unknown as CanvasRenderingContext2D;
}

(globalThis as unknown as { OffscreenCanvas: unknown }).OffscreenCanvas = class {
  getContext() { return measureContext(); }
};

beforeAll(async () => {
  const wasm = await readFile(new URL('../wasm/docx_parser_bg.wasm', import.meta.url));
  await init({ module_or_path: wasm });
});

function layoutOf(bytes: Uint8Array, showTrackedChanges = true): DeepReadonly<DocumentLayout> {
  const archive = new DocxArchive(bytes);
  try {
    const parsed = JSON.parse(new TextDecoder().decode(archive.parse())) as DocxDocumentModel;
    const model = normalizeInternalDocumentModel(parsed).document;
    return layoutDocument(model, createLayoutServices(model, { measureContext: measureContext() }),
      { currentDateMs: 0, showTrackedChanges }) as DeepReadonly<DocumentLayout>;
  } finally {
    archive.free();
  }
}

type Line = DeepReadonly<LineLayout>;
function linesOf(nodes: readonly DeepReadonly<PaintNode>[]): Line[] {
  return nodes.flatMap((node): Line[] => node.kind === 'paragraph' ? [...node.lines]
    : node.kind === 'table' ? node.rows.flatMap((row) => row.cells.flatMap((cell) =>
        cell.blocks.flatMap((block) => linesOf([block.layout])))) : []);
}

/** The colour of the text of each painted piece of `line`. */
function textColors(line: Line): Record<string, string | undefined> {
  const colors: Record<string, string | undefined> = {};
  for (const placement of line.placements) {
    if (placement.kind !== 'text') continue;
    const of = (color: DeepReadonly<TextPlacement>['color']) => color.kind === 'explicit' ? color.color : color.kind;
    if (!placement.paintSpans) colors[placement.text] = of(placement.color);
    for (const span of placement.paintSpans ?? []) {
      const first = placement.clusters[span.clusters.start]!;
      const last = placement.clusters[span.clusters.end - 1]!;
      const base = placement.range.start;
      colors[placement.text.slice(first.range.start - base, last.range.end - base)] = of(span.color);
    }
  }
  return colors;
}

/** `u` / `s` for an underline / strike stroke, its style where not solid, its
 * colour and its distance below the baseline. */
function strokes(line: Line, text?: string): string[] {
  return line.placements.flatMap((placement) => {
    if (placement.kind !== 'text' && placement.kind !== 'tab') return [];
    if (text !== undefined && (placement.kind !== 'text' || placement.text !== text)) return [];
    return placement.decorations?.map((stroke: DeepReadonly<TextDecorationLayout>) =>
      `${stroke.kind === 'underline' ? 'u' : 's'}${stroke.style === 'solid' ? '' : `-${stroke.style}`} ${stroke.color} ${stroke.from.yPt - line.baselinePt}`) ?? [];
  });
}

let id = 100;
const attributes = (author: string | null) =>
  `w:id="${id += 1}"${author === null ? '' : ` w:author="${author}"`} w:date="2024-01-01T00:00:00Z"`;
const run = (text: string, properties = '') =>
  `<w:r><w:rPr>${properties}</w:rPr><w:t xml:space="preserve">${text}</w:t></w:r>`;
const change = (kind: 'ins' | 'del' | 'moveFrom' | 'moveTo', content: string, author: string | null = 'One') =>
  `<w:${kind} ${attributes(author)}>${content}</w:${kind}>`;
const range = (kind: 'moveFrom' | 'moveTo', name: string, content: string, author = 'One') => {
  const start = attributes(author);
  return `<w:${kind}RangeStart ${start} w:name="${name}"/>${content}<w:${kind}RangeEnd ${start.split(' ')[0]}/>`;
};
const paragraph = (content: string, properties = '') =>
  `<w:p><w:pPr>${properties}</w:pPr>${content}</w:p>`;
const bodyLines = (body: string, view = true) =>
  layoutOf(generateFixtureDocx(body), view).pages.flatMap((page) => linesOf(page.layers.body));

const ONE = '#D13438';
const TWO = '#0078D4';
const MOVE = '#2C6234';
const U = (color: string) => [`u ${color} 1.5`];
const UU = (color: string) => [`u ${color} 1.5`, `u ${color} 3.5`];
const S = (color: string) => [`s ${color} -3.5`];
const SS = (color: string) => [`s ${color} -4.5`, `s ${color} -2.5`];

describe('revision colours (word-track-change-author-palette)', () => {
  it('colours text and rule by first appearance of the author, and no author apart', () => {
    const authors = Array.from({ length: 13 }, (_, index) => `W${index + 1}`);
    const lines = bodyLines([
      ...authors.map((author) => paragraph(change('ins', run('added'), author))),
      paragraph(change('del', run('again'), 'W2')),
      paragraph(change('ins', run('empty'), '')),
      paragraph(change('ins', run('absent'), null)),
      paragraph(change('ins', run('later'), 'W14')),
    ].join(''));
    const colors = lines.map((line) => Object.values(textColors(line))[0]);
    expect(colors).toEqual([
      '#D13438', '#0078D4', '#5C2E91', '#498205', '#CC3595', '#7160E8',
      '#038387', '#6D5700', '#CF0F1F', '#4E6AED', '#B146C2', '#394146',
      '#D13438', '#0078D4', '#605E5C', '#605E5C', '#0078D4',
    ]);
    lines.forEach((line, index) => {
      expect(strokes(line)).toEqual(index === 13 ? S(colors[index]!) : U(colors[index]!));
    });
  });
});

const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
const relationship = (rid: string, type: string, target: string) =>
  `<Relationship Id="${rid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/${type}" Target="${target}"/>`;
const HEADER_SECTION = '<w:sectPr><w:headerReference w:type="default" r:id="h1"/><w:pgSz w:w="12240" w:h="15840"/></w:sectPr>';
const vmlTextBox = (content: string) =>
  `<w:r><w:pict><v:shape xmlns:v="urn:schemas-microsoft-com:vml" style="width:200pt;height:60pt"><v:textbox><w:txbxContent>${content}</w:txbxContent></v:textbox></v:shape></w:pict></w:r>`;
/** Every line of `value`, those of text boxes included, by its text. */
function linesByText(value: unknown): Map<string, Line> {
  const found = new Map<string, Line>();
  const seen = new Set<object>();
  const visit = (node: unknown): void => {
    if (!node || typeof node !== 'object' || seen.has(node)) return;
    seen.add(node);
    if ('placements' in node && Array.isArray(node.placements)) {
      const line = node as Line;
      found.set(line.placements.map((item) => item.kind === 'text' ? item.text : '').join(''), line);
    }
    Object.values(node).forEach(visit);
  };
  visit(value);
  return found;
}

describe('authors outside the main text (word-track-change-author-palette)', () => {
  it('counts the author of a move that is shown in green', () => {
    const layout = layoutOf(generateFixtureDocx(paragraph(run('body')), {
      'word/header1.xml': `<w:hdr ${W}>${paragraph(range('moveFrom', 'h', change('moveFrom', run('away'), 'Alice'))
        + range('moveTo', 'h', change('moveTo', run('back'), 'Alice'))
        + change('ins', run('bob'), 'Bob') + change('ins', run('alice'), 'Alice'))}</w:hdr>`,
    }, relationship('h1', 'header', 'header1.xml'), HEADER_SECTION));
    const [line] = linesOf(layout.pages[0]!.layers.header);
    expect(textColors(line!)).toEqual({ away: MOVE, back: MOVE, bob: TWO, alice: ONE });
  });

  it('takes colours by the order of the stories, not of their layout', () => {
    const inserted = (text: string) => paragraph(change('ins', run(text), text));
    const layout = layoutOf(generateFixtureDocx([
      paragraph(vmlTextBox(inserted('box')) + run('anchor')),
      paragraph('<w:r><w:footnoteReference w:id="2"/></w:r>' + change('ins', run('body'), 'body')),
    ].join(''), {
      'word/header1.xml': `<w:hdr ${W}>${inserted('header')}</w:hdr>`,
      'word/footnotes.xml': `<w:footnotes ${W}><w:footnote w:id="2">${inserted('note')}</w:footnote></w:footnotes>`,
    }, relationship('h1', 'header', 'header1.xml') + relationship('f1', 'footnotes', 'footnotes.xml'), HEADER_SECTION));
    const colors = Object.assign({}, ...[...linesByText(layout.pages).values()].map(textColors));
    expect(colors).toMatchObject({ body: ONE, box: TWO, note: '#5C2E91', header: '#498205' });
  });
});

describe('revisions and layout', () => {
  const B = '\u0628';
  const lastLine = (content: string, view = true) => linesOf(layoutOf(generateFixtureDocx([
    ...Array.from({ length: 13 }, (_, index) => paragraph(change('ins', run('added'), `W${index + 1}`))),
    paragraph(content),
  ].join('')), view).pages.at(-1)!.layers.body).at(-1)!;
  const width = (content: string) => lastLine(content).placements
    .reduce((sum, item) => sum + (item.kind === 'text' ? item.advancePt : 0), 0);
  const letter = run(B, '<w:rtl/>');
  /** Each rule as `strokes` names it, with its extent along the line. */
  const rules = (line: Line) => line.placements.flatMap((item) => item.kind === 'text' ? item.decorations ?? [] : [])
    .map((rule) => `${rule.kind} ${rule.color} ${rule.from.xPt - line.bounds.xPt}-${rule.to.xPt - line.bounds.xPt}`);

  it('shapes the text of two authors apart, whatever colours they are shown in', () => {
    // (One author's text is one text, whatever the ids of its revisions.)
    expect(width(change('ins', letter, 'W1') + change('ins', letter, 'W1'))).toBe(9);
    // Two colours, one colour (the palette has twelve), and the fixed one.
    expect(width(change('ins', letter, 'W1') + change('ins', letter, 'W2'))).toBe(12);
    expect(width(change('ins', letter, 'W1') + change('ins', letter, 'W13'))).toBe(12);
    const moved = (half: 'moveFrom' | 'moveTo') => range(half, 'a', change(half, letter, 'W1'), 'W1')
      + range(half, 'b', change(half, letter, 'W2'), 'W2');
    expect(width(moved('moveFrom') + run(' / ') + moved('moveTo'))).toBe(12 + 18 + 12);
  });

  it('shapes deletions of one author as one text, inside and outside an insertion', () => {
    const nested = (text: string) => change('ins', change('del', text, 'W2'), 'W1') + change('del', text, 'W2');
    expect(width(nested(letter))).toBe(9);
    const line = lastLine(nested(run('ab')));
    expect(line.placements).toHaveLength(1);
    expect(textColors(line)).toEqual({ ab: TWO });
    expect(rules(line)).toEqual([
      `underline ${ONE} 0-12`, `strikethrough ${TWO} 0-12`, `strikethrough ${TWO} 12-24`,
    ]);
    // A mark of the other run is of its base's cluster and takes its rules.
    const mark = lastLine(change('ins', change('del', run(B, '<w:rtl/><w:u w:val="single"/>'), 'W2'), 'W1')
      + change('del', run('\u064e', '<w:rtl/><w:u w:val="single"/>'), 'W2'));
    expect(mark.placements).toHaveLength(1);
    expect(rules(mark).map((rule) => rule.replace(/ [^ ]*$/u, ''))).toEqual([`underline ${ONE}`, `strikethrough ${TWO}`]);
  });

  it('shapes moves of one author as one text, paired or not', () => {
    for (const half of ['moveFrom', 'moveTo'] as const) {
      const other = half === 'moveFrom' ? 'moveTo' : 'moveFrom';
      const beside = (paired: string, unpaired: string) =>
        `</w:p>${paragraph(range(other, 'm', change(other, run('far'), 'W1'), 'W1'))}<w:p>${
          range(half, 'm', change(half, paired, 'W1'), 'W1')}${change(half, unpaired, 'W1')}`;
      expect(width(beside(letter, letter))).toBe(9);
      const line = lastLine(beside(run('ab'), run('cd')));
      expect(line.placements).toHaveLength(1);
      expect(textColors(line)).toEqual({ ab: MOVE, cd: ONE });
      const rule = half === 'moveFrom' ? 'strikethrough' : 'underline';
      expect(rules(line)).toEqual([`${rule} ${MOVE} 0-12`, `${rule} ${MOVE} 0-12`, `${rule} ${ONE} 12-24`]);
    }
    const final = lastLine(change('moveTo', run('ab'), 'W1') + range('moveTo', 'm', change('moveTo', run('cd'), 'W1'), 'W1')
      + run(' ') + range('moveFrom', 'm', change('moveFrom', run('far'), 'W1'), 'W1'), false);
    expect(final.placements.some((item) => item.kind === 'text' && item.paintSpans)).toBe(false);
  });
});

describe('moves (word-track-change-decoration)', () => {
  const pair = (from: string | null, to: string | null, author = 'One') => {
    const source = change('moveFrom', run('away'), author);
    const target = change('moveTo', run('back'), author);
    return paragraph(run('k ') + (from === null ? source : range('moveFrom', from, source, author))
      + run(' / ') + (to === null ? target : range('moveTo', to, target, author)));
  };

  it('draws a move in one fixed colour with two separated strokes, whatever its author', () => {
    for (const author of ['One', 'Two']) {
      const [line] = bodyLines(pair('m', 'm', author));
      expect(textColors(line!)).toMatchObject({ away: MOVE, back: MOVE });
      expect(strokes(line!, 'away')).toEqual(SS(MOVE));
      expect(strokes(line!, 'back')).toEqual(UU(MOVE));
      for (const placement of line!.placements) {
        if (placement.kind !== 'text' || placement.decorations.length !== 2) continue;
        const [first, second] = placement.decorations;
        const gap = Math.abs(second!.from.yPt - first!.from.yPt) - (first!.widthPt + second!.widthPt) / 2;
        expect(gap).toBeGreaterThan(0);
      }
    }
  });

  it.each([
    ['without range markers', null, null],
    ['with different names', 'a', 'b'],
    ['with a source range only', 'a', null],
    ['with a target range only', null, 'b'],
  ])('draws move containers %s as a plain deletion and insertion', (_name, from, to) => {
    const [line] = bodyLines(pair(from, to));
    expect(textColors(line!)).toMatchObject({ away: ONE, back: ONE });
    expect(strokes(line!, 'away')).toEqual(S(ONE));
    expect(strokes(line!, 'back')).toEqual(U(ONE));
  });

  it('keeps an insertion inside a move target an insertion', () => {
    const [line] = bodyLines(paragraph(range('moveFrom', 'v', change('moveFrom', run('away')))
      + range('moveTo', 'v', change('moveTo', run('back')) + change('ins', run('new')))));
    expect(textColors(line!)).toMatchObject({ back: MOVE, new: ONE });
    expect(strokes(line!, 'new')).toEqual(U(ONE));
  });

  it('pairs ranges whose markers stand between body blocks', () => {
    const lines = bodyLines([
      range('moveFrom', 'w', paragraph(change('moveFrom', run('away')))),
      paragraph(run('between')),
      range('moveTo', 'w', paragraph(change('moveTo', run('back')))),
    ].join(''));
    expect(strokes(lines[0]!)).toEqual(SS(MOVE));
    expect(strokes(lines[2]!)).toEqual(UU(MOVE));
  });

  it('pairs the ranges of a text box among themselves only', () => {
    const lines = linesByText(layoutOf(generateFixtureDocx([
      paragraph(range('moveFrom', 'm', change('moveFrom', run('away')))),
      paragraph(range('moveTo', 'm', change('moveTo', run('back')
        + vmlTextBox(paragraph(change('moveTo', run('boxed'), 'Two')) + paragraph(change('del', run('gone'), 'Two')))))),
    ].join(''))).pages);
    expect(strokes(lines.get('back')!, 'back')).toEqual(UU(MOVE));
    expect(textColors(lines.get('boxed')!)).toEqual({ boxed: TWO });
    expect(strokes(lines.get('boxed')!)).toEqual(U(TWO));
    expect(strokes(lines.get('gone')!)).toEqual(S(TWO));
  });
});

describe('authored run formatting under a revision (word-track-change-decoration)', () => {
  const lineOf = (properties: string) => bodyLines(paragraph([
    change('ins', run('ins', properties)), run(' '),
    change('del', run('del', properties)), run(' '),
    range('moveFrom', 'm', change('moveFrom', run('from', properties))), run(' '),
    range('moveTo', 'm', change('moveTo', run('to', properties))),
  ].join('')))[0]!;
  const wave = (color: string) => [`u-wavy ${color} 1.5`];

  it.each([
    ['nothing', '', { ins: U(ONE), del: S(ONE), from: SS(MOVE), to: UU(MOVE) }],
    ['a single underline', '<w:u w:val="single"/>',
      { ins: U(ONE), del: [...U(ONE), ...S(ONE)], from: [...U(MOVE), ...SS(MOVE)], to: UU(MOVE) }],
    ['a double underline', '<w:u w:val="double"/>',
      { ins: U(ONE), del: [...UU(ONE), ...S(ONE)], from: [...UU(MOVE), ...SS(MOVE)], to: UU(MOVE) }],
    ['a wavy underline of its own colour', '<w:u w:val="wave" w:color="FF0000"/>',
      { ins: U(ONE), del: [...wave('#ff0000'), ...S(ONE)], from: [...wave('#ff0000'), ...SS(MOVE)], to: UU(MOVE) }],
    ['a strike', '<w:strike/>',
      { ins: [...U(ONE), ...S(ONE)], del: S(ONE), from: SS(MOVE), to: [...UU(MOVE), ...S(MOVE)] }],
    ['a double strike', '<w:dstrike/>',
      { ins: [...U(ONE), ...SS(ONE)], del: SS(ONE), from: SS(MOVE), to: [...UU(MOVE), ...SS(MOVE)] }],
  ])('%s', (_name, properties, expected) => {
    const line = lineOf(properties);
    for (const [text, rules] of Object.entries(expected)) {
      expect(strokes(line, text), text).toEqual(rules);
    }
  });

  it.each([
    ['a colour', '<w:color w:val="E97132"/>'],
    ['the automatic colour', '<w:color w:val="auto"/>'],
    ['white on black shading', '<w:color w:val="FFFFFF"/><w:shd w:val="clear" w:color="auto" w:fill="000000"/>'],
    ['automatic on black shading', '<w:shd w:val="clear" w:color="auto" w:fill="000000"/>'],
    ['a highlight', '<w:highlight w:val="yellow"/>'],
  ])('replaces %s of the text and leaves its background', (_name, properties) => {
    const line = lineOf(properties);
    expect(textColors(line)).toMatchObject({ ins: ONE, del: ONE, from: MOVE, to: MOVE });
    const background = (view: Line) => view.placements.find((placement) =>
      placement.kind === 'text' && placement.text.startsWith('ins'));
    const plain = bodyLines(paragraph(run('ins', properties)))[0]!;
    const paint = (placement: ReturnType<typeof background>) => placement?.kind === 'text'
      ? [placement.background, placement.highlight] : [];
    expect(paint(background(line))).toEqual(paint(background(plain)));
  });

  it('colours emphasis marks and keeps the run border', () => {
    const line = lineOf('<w:em w:val="dot"/><w:bdr w:val="single" w:sz="4" w:space="0" w:color="FF0000"/>');
    const placement = line.placements.find((item) => item.kind === 'text' && item.text === 'ins');
    if (placement?.kind !== 'text') throw new Error('missing insertion');
    expect(placement.emphasis?.glyphs?.map((glyph) => glyph.color))
      .toEqual(Array.from({ length: 3 }, () => ({ kind: 'explicit', color: ONE })));
    expect(JSON.stringify(line).toLowerCase()).toContain('#ff0000');
  });

  it('paints runs of one insertion that differ in paint alike, with one continuous rule', () => {
    const [line] = bodyLines(paragraph(change('ins',
      run('plain', '<w:color w:val="00FF00"/>') + run('ruled', '<w:u w:val="double"/>'))));
    expect(new Set(Object.values(textColors(line!)))).toEqual(new Set([ONE]));
    expect(new Set(strokes(line!))).toEqual(new Set(U(ONE)));
  });
});

describe('revisions of other content (word-track-change-decoration)', () => {
  it('underlines a tab inside an insertion', () => {
    const [line] = bodyLines(paragraph(run('k ')
      + change('ins', '<w:r><w:t>a</w:t><w:tab/><w:t>b</w:t></w:r>')));
    const rules = line!.placements.flatMap((placement) =>
      placement.kind === 'text' || placement.kind === 'tab' ? placement.decorations ?? [] : []);
    const end = line!.bounds.xPt + line!.bounds.widthPt;
    expect(rules).toHaveLength(1);
    expect(rules[0]).toMatchObject({ color: ONE, from: { xPt: line!.bounds.xPt + 12 } });
    expect(rules[0]!.to.xPt).toBeCloseTo(end, 6);
  });

  it('shows deleted text of an insertion in the deleter\'s colour over the inserter\'s underline', () => {
    const [line] = bodyLines(paragraph(change('ins',
      run('kept') + change('del', run('gone'), 'Two'), 'One')));
    expect(textColors(line!)).toMatchObject({ kept: ONE, gone: TWO });
    expect(strokes(line!, 'gone')).toEqual(S(TWO));
    // One underline runs under both, owned by the first.
    const rule = line!.placements.flatMap((placement) => placement.kind === 'text' ? placement.decorations : [])
      .filter((stroke) => stroke.kind === 'underline');
    expect(rule).toHaveLength(1);
    expect(rule[0]!.color).toBe(ONE);
    expect(rule[0]!.to.xPt - rule[0]!.from.xPt).toBeCloseTo(8 * 6, 6);
  });

  it('treats a header like the body', () => {
    const layout = layoutOf(generateFixtureDocx(paragraph(run('body')), {
      'word/header1.xml': `<w:hdr ${W}>${paragraph(
        change('ins', run('added'))
        + range('moveFrom', 'h', change('moveFrom', run('away')))
        + range('moveTo', 'h', change('moveTo', run('back'))))}</w:hdr>`,
    }, relationship('h1', 'header', 'header1.xml'), HEADER_SECTION));
    const [line] = linesOf(layout.pages[0]!.layers.header);
    expect(textColors(line!)).toMatchObject({ added: ONE, away: MOVE, back: MOVE });
    expect(strokes(line!, 'back')).toEqual(UU(MOVE));
  });

  describe('the number of an inserted paragraph', () => {
    const numbered = (mark: string, content: string, view = true) => layoutOf(generateFixtureDocx(
      paragraph(content, `<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr><w:rPr>${mark}</w:rPr>`), {
        'word/numbering.xml': `<w:numbering ${W}><w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>`,
      }, relationship('n1', 'numbering', 'numbering.xml')), view)
      .pages.flatMap((page) => linesOf(page.layers.body))[0]!;
    const mark = () => `<w:ins ${attributes('One')}/>`;

    it('takes the revision colour and one underline through its suffix and the text', () => {
      const line = numbered(mark(), change('ins', run('text')));
      expect(textColors(line)).toEqual({ '1.': ONE, text: ONE });
      const rules = line.placements.flatMap((placement) =>
        placement.kind === 'text' ? placement.decorations : []);
      const [marker] = line.placements;
      expect(rules).toHaveLength(1);
      expect(rules[0]!.from.xPt).toBeCloseTo(marker!.bounds!.xPt, 6);
      expect(rules[0]!.to.xPt).toBeCloseTo(line.bounds.xPt + line.bounds.widthPt, 6);
    });

    it('underlines the number up to text that is not inserted, or to none', () => {
      for (const content of [run('text'), '']) {
        const line = numbered(mark(), content);
        const [marker] = line.placements;
        if (marker?.kind !== 'text') throw new Error('missing marker');
        expect(marker.decorations).toHaveLength(1);
        expect(marker.decorations[0]!.from.xPt).toBeCloseTo(marker.bounds.xPt, 6);
        expect(marker.decorations[0]!.to.xPt - marker.bounds.xPt).toBeCloseTo(18, 6);
      }
    });

    it('stays plain where only the text is a revision, and in the final view', () => {
      const plain = numbered('', change('ins', run('text')));
      expect(textColors(plain)).toEqual({ '1.': 'default', text: ONE });
      expect(strokes(plain, '1.')).toEqual([]);
      const final = numbered(mark(), change('ins', run('text')), false);
      expect(textColors(final)).toEqual({ '1.': 'default', text: 'default' });
      expect(strokes(final)).toEqual([]);
    });
  });
});

describe('the final view', () => {
  it('is the same whatever the revisions around the kept text', () => {
    const texts = (body: string) => bodyLines(body, false).map((line) => [textColors(line), strokes(line)]);
    const kept = run('kept', '<w:u w:val="double"/><w:color w:val="E97132"/>');
    expect(texts(paragraph(range('moveTo', 'm', change('moveTo', kept)) + change('del', run('gone')))))
      .toEqual(texts(paragraph(kept)));
  });
});

describe('margin change bars (word-track-change-bar)', () => {
  const ins = (text: string) => paragraph(change('ins', run(text)));
  const row = (cells: readonly string[], properties = '') => `<w:tr>${cells.map((content) =>
    `<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/>${properties}</w:tcPr>${content}</w:tc>`).join('')}</w:tr>`;
  const table = (rows: string, properties = '') => `<w:tbl><w:tblPr>${properties}</w:tblPr>${rows}</w:tbl>`;
  const floating = (x: number, y: number) =>
    `<w:tblpPr w:horzAnchor="page" w:vertAnchor="page" w:tblpX="${x * 20}" w:tblpY="${y * 20}"/>`;
  const SECTION = '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr>';

  /** Where the page paints each text, from the translations it paints with. */
  function paintedBaselines(page: DeepReadonly<LayoutPage>): Map<string, number> {
    const baselines = new Map<string, number>();
    const stack: DOMMatrix2DInit[] = [];
    let matrix = { a: 1, b: 0, c: 0, d: 1, e: 0, f: 0 };
    const transform = (a: number, b: number, c: number, d: number, e: number, f: number) => {
      const m = matrix;
      matrix = {
        a: m.a * a + m.c * b, b: m.b * a + m.d * b, c: m.a * c + m.c * d, d: m.b * c + m.d * d,
        e: m.a * e + m.c * f + m.e, f: m.b * e + m.d * f + m.f,
      };
    };
    const ctx = new Proxy({
      save: () => { stack.push(matrix); },
      restore: () => { matrix = stack.pop() as typeof matrix; },
      transform, translate: (x: number, y: number) => transform(1, 0, 0, 1, x, y),
      fillText: (text: string, x: number, y: number) => {
        baselines.set(text, matrix.b * x + matrix.d * y + matrix.f);
      },
    } as Record<string, unknown>, { get: (target, key: string) => target[key] ?? (() => {}) });
    paintLayoutPageContent(page as LayoutPage, {
      ctx: ctx as unknown as CanvasRenderingContext2D, scale: 1, dpr: 1,
      resources: { paint: () => {} },
    });
    return baselines;
  }

  /** Every line with a revision, and no other, has a bar, where it is painted;
   * lines side by side share one. */
  function expectBarsAtTheirLines(layout: DeepReadonly<DocumentLayout>, texts: readonly string[]): void {
    const seen: string[] = [];
    for (const page of layout.pages) {
      const baselines = paintedBaselines(page);
      const lines = [...linesByText(page.layers)].filter(([text]) => texts.includes(text)).map(([text, line]) => {
        seen.push(text);
        return { top: baselines.get(text)! - (line.baselinePt - line.bounds.yPt), height: line.bounds.heightPt };
      });
      const expected = lines.filter(({ top }, index) =>
        lines.findIndex((other) => Math.abs(other.top - top) < 1e-6) === index);
      const byTop = (left: { top: number }, right: { top: number }) => left.top - right.top;
      const bars = (page.changeBars ?? []).map(({ bounds }) => ({ top: bounds.yPt, height: bounds.heightPt }));
      expect(bars).toHaveLength(expected.length);
      expected.sort(byTop);
      bars.sort(byTop).forEach((bar, index) => {
        expect(bar.top).toBeCloseTo(expected[index]!.top, 6);
        expect(bar.height).toBeCloseTo(expected[index]!.height, 6);
      });
    }
    expect(seen.sort()).toEqual([...texts].sort());
  }

  it.each([
    ['a table', table(row([paragraph(run('kept')), ins('cell')]) + row([ins('next'), paragraph(run('kept'))])), ['cell', 'next']],
    ['a cell aligned to its bottom', table(row([ins('one') + ins('two') + ins('three'), ins('low')], '<w:vAlign w:val="bottom"/>')),
      ['one', 'two', 'three', 'low']],
    ['cells side by side', table(row([ins('left'), ins('right')])), ['left', 'right']],
    ['a nested table', table(row([paragraph(run('kept')) + table(row([ins('inner')])) + ins('after')])), ['inner', 'after']],
    ['a floating table', table(row([ins('float')]), floating(200, 300)), ['float']],
    ['a floating table in a cell', table(row([table(row([ins('float')]), floating(200, 300)) + ins('host')])), ['float', 'host']],
  ])('lie beside the lines of %s', (_name, content, texts) => {
    const layout = layoutOf(generateFixtureDocx(paragraph(run('before')) + content + ins('last'), {}, '', SECTION));
    expectBarsAtTheirLines(layout, [...texts, 'last']);
    expect(layout.pages[0]!.changeBars!.every(({ bounds }) => bounds.yPt >= 72)).toBe(true);
  });

  it('lie beside the lines of a table on each of its pages', () => {
    const texts = Array.from({ length: 90 }, (_, index) => `r${index}`);
    const layout = layoutOf(generateFixtureDocx(table(texts.map((text) => row([ins(text)])).join('')) + paragraph(''), {}, '', SECTION));
    expect(layout.pages.length).toBeGreaterThan(1);
    expectBarsAtTheirLines(layout, texts);
  });

  it('lie beside the lines of tables in columns', () => {
    const texts = Array.from({ length: 90 }, (_, index) => `r${index}`);
    const layout = layoutOf(generateFixtureDocx(table(texts.map((text) => row([ins(text)])).join('')) + paragraph(''), {}, '',
      SECTION.replace('</w:sectPr>', '<w:cols w:num="2" w:space="720"/></w:sectPr>')));
    expect(layout.pages).toHaveLength(1);
    expectBarsAtTheirLines(layout, texts);
  });

  it('span the height of a line that runs down a rotated cell', () => {
    const height = '<w:trPr><w:trHeight w:val="2000" w:hRule="exact"/></w:trPr>';
    const layout = layoutOf(generateFixtureDocx(paragraph(run('before'))
      + table(row([ins('turned')], '<w:textDirection w:val="tbRl"/>').replace('<w:tr>', `<w:tr>${height}`)) + paragraph(''), {}, '', SECTION));
    const [before] = linesOf(layout.pages[0]!.layers.body);
    const [bar, ...none] = layout.pages[0]!.changeBars!;
    expect(none).toEqual([]);
    expect(bar!.bounds.yPt).toBeGreaterThanOrEqual(before!.bounds.yPt + before!.bounds.heightPt);
    expect(bar!.bounds.heightPt).toBeCloseTo(36, 6); // six letters of 6pt
  });

  it('lie beside the lines of headers and footers', () => {
    const layout = layoutOf(generateFixtureDocx(ins('body'), {
      'word/header1.xml': `<w:hdr ${W}>${ins('head')}${table(row([ins('cell')]))}${paragraph(run('kept'))}</w:hdr>`,
      'word/footer1.xml': `<w:ftr ${W}>${paragraph(run('kept'))}${ins('foot')}</w:ftr>`,
    }, relationship('h1', 'header', 'header1.xml') + relationship('f1', 'footer', 'footer1.xml'),
    SECTION.replace('<w:sectPr>', '<w:sectPr><w:headerReference w:type="default" r:id="h1"/><w:footerReference w:type="default" r:id="f1"/>')));
    expectBarsAtTheirLines(layout, ['body', 'head', 'cell', 'foot']);
  });

  const NOTES = {
    'word/footnotes.xml': `<w:footnotes ${W}><w:footnote w:id="2">${paragraph(run('kept'))}${ins('foot')}</w:footnote></w:footnotes>`,
    'word/endnotes.xml': `<w:endnotes ${W}><w:endnote w:id="2">${paragraph(run('kept'))}${ins('end')}</w:endnote></w:endnotes>`,
  };
  const NOTE_RELATIONSHIPS = relationship('n1', 'footnotes', 'footnotes.xml') + relationship('n2', 'endnotes', 'endnotes.xml');
  const REFERENCES = '<w:r><w:footnoteReference w:id="2"/></w:r><w:r><w:endnoteReference w:id="2"/></w:r>';

  it('lie beside the lines of footnotes and endnotes', () => {
    const layout = layoutOf(generateFixtureDocx(paragraph(run('body') + REFERENCES), NOTES, NOTE_RELATIONSHIPS, SECTION));
    expectBarsAtTheirLines(layout, ['foot', 'end']);
  });

  it.each([
    ['on the line', vmlTextBox],
    ['floating', (content: string) => vmlTextBox(content)
      .replace('style="', 'style="position:absolute;margin-left:200pt;margin-top:300pt;mso-position-vertical-relative:page;')],
  ])('lie in the page margin beside the lines of a text box %s', (_name, box) => {
    const content = ins('one') + paragraph(run('kept')) + ins('two');
    const layout = layoutOf(generateFixtureDocx(paragraph(run('host') + box(content)), {}, '', SECTION));
    expectBarsAtTheirLines(layout, ['one', 'two']);
    expect(layout.pages[0]!.changeBars!.map(({ bounds }) => bounds.xPt)).toEqual([36, 36]);
  });

  it('do not lie beside lines that are clipped away', () => {
    const height = '<w:trPr><w:trHeight w:val="300" w:hRule="exact"/></w:trPr>';
    const layout = layoutOf(generateFixtureDocx(
      table(row([ins('one') + ins('two') + ins('three') + ins('four')]).replace('<w:tr>', `<w:tr>${height}`)) + paragraph(''), {}, '', SECTION));
    expectBarsAtTheirLines(layout, ['one', 'two']);
  });

  it('do not lie beside lines that the content clip of a cell hides', () => {
    // The cell is 100pt wide and its row as high as its text, so only the
    // clip of the cell's content hides the paragraph that starts past it.
    const beyond = paragraph(change('ins', run('beyond')), '<w:ind w:left="2400" w:right="-3000"/>');
    const layout = layoutOf(generateFixtureDocx(table(row([ins('one') + beyond + ins('two')])) + paragraph(''), {}, '', SECTION));
    expect(linesByText(layout.pages[0]!.layers).has('beyond')).toBe(true);
    expectBarsAtTheirLines(layout, ['one', 'two']);
  });

  it.each([[1000, 25], [1440, 36], [2880, 108]])('start at most 36pt before the text (margin %i twips)', (margin, xPt) => {
    const layout = layoutOf(generateFixtureDocx(ins('body'), {}, '', SECTION.replace('w:left="1440"', `w:left="${margin}"`)));
    expect(layout.pages[0]!.changeBars!.map(({ bounds }) => bounds.xPt)).toEqual([xPt]);
  });

  it('lie beside the lines of an upright table of a vertical section', () => {
    const layout = layoutOf(generateFixtureDocx(
      paragraph(run('before')) + table(row([paragraph(run('kept'))]) + row([ins('cell')])) + paragraph(run('last')), {}, '',
      '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/>'
        + '<w:pgMar w:top="1800" w:right="1000" w:bottom="1440" w:left="1000"/><w:textDirection w:val="tbRl"/></w:sectPr>'));
    expect(layout.pages[0]!.layers.roots.map(({ layer, coordinateSpace }) => `${layer} ${coordinateSpace}`))
      .toContain('body upright-physical');
    expectBarsAtTheirLines(layout, ['cell']);
    // Half the left margin of the page (50pt), which is not where the lines
    // of the section start.
    expect(layout.pages[0]!.changeBars!.map(({ bounds }) => [bounds.xPt, bounds.widthPt])).toEqual([[25, 0.75]]);
  });

  it('lie above the lines of a vertical section and not beside its header', () => {
    const layout = layoutOf(generateFixtureDocx(
      paragraph(run('kept')) + ins('body') + paragraph(run('last') + REFERENCES), {
        ...NOTES, 'word/header1.xml': `<w:hdr ${W}>${ins('head')}</w:hdr>`,
      }, relationship('h1', 'header', 'header1.xml') + NOTE_RELATIONSHIPS,
      '<w:sectPr><w:headerReference w:type="default" r:id="h1"/><w:pgSz w:w="12240" w:h="15840"/>'
        + '<w:pgMar w:top="1800" w:right="1000" w:bottom="1440" w:left="1400"/><w:textDirection w:val="tbRl"/></w:sectPr>'));
    const page = layout.pages[0]!;
    const lines = linesByText(page.layers);
    // The first line is the rightmost one: a line lies as far from the right
    // edge of the page as from the start of its flow.
    const expected = ['body', 'end', 'foot'].map((text) => {
      const { yPt, heightPt } = lines.get(text)!.bounds;
      return { xPt: 612 - yPt - heightPt, yPt: 54, widthPt: heightPt, heightPt: 0.75 };
    });
    const bars = page.changeBars!.map(({ bounds }) => bounds);
    expect(bars).toHaveLength(3);
    expect(linesByText(page.layers.header).has('head')).toBe(true);
    for (const [index, bar] of [...bars].sort((left, right) => right.xPt - left.xPt).entries()) {
      for (const key of ['xPt', 'yPt', 'widthPt', 'heightPt'] as const) expect(bar[key]).toBeCloseTo(expected[index]![key], 6);
    }
  });
});
