/// <reference types="node" />
import { readFileSync } from 'node:fs';
import { beforeAll, describe, expect, it } from 'vitest';
import type { TextQuote } from '@silurus/ooxml-core';
import { PptxFindController } from './find.js';
import { sliceRects } from './find-highlight-layer.js';
import { findPptxPlacedElements, resolvePptxPlace } from './place-lookup.js';
import { pptxPlacesOf, textContainersOf } from './places.js';
import { renderSlide, type PptxTextRunInfo } from './renderer.js';
import { deck, para, run } from './test-support/synthetic-deck.js';
import { initSync, PptxArchive } from './wasm/pptx_parser.js';
import type { Presentation, Slide } from './types';

const shape = (id: string, paragraphs: string, { xfrm = '', bodyPr = '', nvPr = '', width = 6000000 } = {}) =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="S"/><p:cNvSpPr/><p:nvPr>${nvPr}</p:nvPr></p:nvSpPr>`
  + `<p:spPr><a:xfrm${xfrm}><a:off x="457200" y="457200"/><a:ext cx="${width}" cy="2743200"/></a:xfrm>`
  + `<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr${bodyPr}/><a:lstStyle/>${paragraphs}</p:txBody></p:sp>`;
const table = (id: string, rows: string[][]) => `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="${id}" name="T"/><p:cNvGraphicFramePr/><p:nvPr/>`
  + '</p:nvGraphicFramePr><p:xfrm><a:off x="0" y="0"/><a:ext cx="4000000" cy="1000000"/></p:xfrm><a:graphic>'
  + '<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr/><a:tblGrid>'
  + `${rows[0].map(() => '<a:gridCol w="2000000"/>').join('')}</a:tblGrid>${rows.map((cells) => `<a:tr h="500000">${cells.map((text) =>
    `<a:tc><a:txBody><a:bodyPr/><a:lstStyle/>${text}</a:txBody><a:tcPr/></a:tc>`).join('')}</a:tr>`).join('')}</a:tbl></a:graphicData></a:graphic></p:graphicFrame>`;

function canvas(): HTMLCanvasElement {
  const noop = () => {};
  const context = new Proxy({
    font: '10px serif', fillStyle: '', strokeStyle: '', globalAlpha: 1, lineWidth: 1, letterSpacing: '0px',
    measureText: (text: string) => ({ width: text.length * 10, actualBoundingBoxAscent: 8, actualBoundingBoxDescent: 2,
      fontBoundingBoxAscent: 8, fontBoundingBoxDescent: 2, actualBoundingBoxLeft: 0, actualBoundingBoxRight: text.length * 10 }),
    getTransform: () => ({ a: 1, b: 0, c: 0, d: 1, e: 0, f: 0, isIdentity: true }),
    getLineDash: () => [],
  } as Record<string | symbol, unknown>, {
    get: (target, key) => key in target ? target[key] : noop,
    set: (target, key, value) => { target[key] = value; return true; },
  });
  return { width: 0, height: 0, style: {}, offsetWidth: 960, getContext: () => context } as unknown as HTMLCanvasElement;
}

beforeAll(() => {
  initSync({ module: readFileSync(new URL('./wasm/pptx_parser_bg.wasm', import.meta.url)) });
});

/** The first slide of a deck with these `shapes`, rendered. */
async function open(shapes: string, change: (slide: Slide) => void = () => {}) {
  const archive = new PptxArchive(deck(shapes));
  let presentation: Presentation;
  try {
    presentation = JSON.parse(new TextDecoder().decode(archive.parse())) as Presentation;
  } finally {
    archive.free();
  }
  const slide = presentation.slides[0]!;
  change(slide);
  const runs: PptxTextRunInfo[] = [];
  await renderSlide(canvas(), slide, presentation.slideWidth, presentation.slideHeight, { width: 960, dpr: 1 },
    (info) => runs.push(info));
  const resolve = (shapeId: string, quote?: TextQuote | string, cell?: { row: number; column: number }) => resolvePptxPlace(
    { slideId: 256, shapeId, ...(cell ? { cell } : {}), ...(quote === undefined ? {} : { quote: typeof quote === 'string' ? { text: quote } : quote }) },
    findPptxPlacedElements(slide, [shapeId]), textContainersOf(runs));
  return {
    slide, runs, resolve,
    /** The status, or the marked text. */
    mark: (...place: Parameters<typeof resolve>) => {
      const { status, slices } = resolve(...place);
      return status === 'shown'
        ? slices.map(({ runIndex, start, end }) => runs[runIndex].text.slice(start, end)).join('') : status;
    },
    find: async (query: string) => {
      const find = new PptxFindController(() => 1, async () => runs, undefined, () => 256);
      return find.find(query);
    },
  };
}

// The quotes below are what python-pptx reads: `shape.text_frame.text` or `table.cell(row, column).text`.
describe('places in a slide', () => {
  it('marks a shape over its paragraphs, line breaks and tabs', async () => {
    const { mark } = await open(shape('7',
      para(`${run('First line')}<a:br/>${run('after')}${run('\tthe break')}`, '<a:pPr><a:buChar char="•"/></a:pPr>') + para(run('Second paragraph'))));
    expect(mark('7', 'First line\vafter\tthe break\nSecond paragraph')).toBe('First lineafterthe breakSecond paragraph');
    expect(mark('7', 'line\vafter')).toBe('lineafter');
    expect(mark('7', 'break\nSecond')).toBe('breakSecond');
    expect(mark('7')).toBe('First lineafterthe breakSecond paragraph');
    expect(mark('7', 'first')).toBe('not-found');
    expect(mark('7', '•')).toBe('not-found');
    expect(mark('8')).toBe('not-found');
    expect(mark('7', 'First', { row: 0, column: 0 })).toBe('not-found');
  });

  it('keeps the spaces at which lines wrap', async () => {
    const text = 'one two three four five six seven eight nine ten eleven twelve';
    const { mark, runs } = await open(shape('7', para(run(text)), { width: 1500000 }));
    expect(runs.length).toBeGreaterThan(3);
    expect(mark('7', text)).toBe(text);
    const justified = await open(shape('7', para(run(text), '<a:pPr algn="just"><a:buNone/></a:pPr>'), { width: 1500000 }));
    expect(justified.mark('7', text)).toBe(text);
  });

  it('marks a table cell', async () => {
    const { mark } = await open(table('9', [[para(run('a one')), para(run('b one'))], [para(run('a two')) + para(run('more')), para('')]]));
    expect(mark('9', 'one', { row: 0, column: 1 })).toBe('one');
    expect(mark('9', 'a two\nmore', { row: 1, column: 0 })).toBe('a twomore');
    expect(mark('9', 'b', { row: 0, column: 0 })).toBe('not-found');
    expect(mark('9', undefined, { row: 1, column: 1 })).toBe('not-drawn');
    for (const cell of [{ row: 2, column: 0 }, { row: 0, column: 2 }, { row: -1, column: 0 }, { row: 0.5, column: 0 }]) {
      expect(mark('9', undefined, cell)).toBe('not-found');
    }
    // The text of a table is in its cells.
    expect(mark('9')).toBe('not-found');
  });

  it('marks turned text and the text of a placeholder', async () => {
    const turned = await open(shape('7', para(run('Turned 12 text')), { xfrm: ' rot="2700000"' })
      + shape('8', para(run('Upright 12 text')), { bodyPr: ' vert="eaVert"' })
      + shape('9', para(run('Title text')), { nvPr: '<p:ph type="title"/>' }));
    expect(turned.mark('7', 'Turned 12 text')).toBe('Turned 12 text');
    expect(turned.mark('8', 'Upright 12 text')).toBe('Upright 12 text');
    expect(turned.mark('9', 'Title text')).toBe('Title text');
  });

  it('reads capitals that the formatting makes as capitals', async () => {
    const { mark } = await open(shape('7', para(run('Upper', ' cap="all"'))));
    expect(mark('7', 'UPPER')).toBe('UPPER');
    expect(mark('7', 'Upper')).toBe('not-found');
  });

  it('lets the quote choose among shapes with one id', async () => {
    const { mark } = await open(shape('7', para(run('one two'))) + shape('7', para(run('one three'))) + shape('8', ''));
    expect(mark('7')).toBe('ambiguous');
    expect(mark('7', 'one')).toBe('ambiguous');
    expect(mark('7', 'two')).toBe('two');
    expect(mark('7', 'four')).toBe('not-found');
    expect(mark('8')).toBe('not-drawn');
    expect(mark('8', 'one')).toBe('not-found');
  });

  it('leaves out what the layout or master puts on the slide', async () => {
    const { mark, find } = await open(shape('7', para(run('from the layout'))) + shape('7', para(run('from the slide'))),
      (slide) => { slide.elementSources = [{ origin: 'layout' }, { origin: 'slide' }]; });
    expect(mark('7')).toBe('from the slide');
    expect(mark('7', 'layout')).toBe('not-found');
    expect((await find('from the')).map(({ place }) => place?.quote?.after)).toEqual([undefined, ' slide']);
  });

  it('reads right-to-left text in its own order', async () => {
    const hebrew = '\u05d0\u05d1\u05d2';
    const more = '\u05d3\u05d4\u05d5';
    const { mark, runs, find } = await open(shape('7',
      para(`${run(hebrew)}${run(' ')}${run('abc')}${run(' ')}${run(more)}`, '<a:pPr rtl="1" algn="r"><a:buNone/></a:pPr>') + para(run('after'))));
    expect(runs.map(({ text }) => text).join('')).not.toContain(`${hebrew} abc`);
    expect(mark('7', `${hebrew} abc ${more}\nafter`)).toBe(`${hebrew} abc ${more}after`);
    expect(mark('7', `${more} abc`)).toBe('not-found');
    expect((await find('abc')).map(({ place }) => place?.quote)).toEqual([
      { text: 'abc', occurrence: 0, before: `${hebrew} `, after: ` ${more}after` }]);
    // On screen, but not in the text.
    const across = await find(`${more} abc`);
    expect(across).toHaveLength(1);
    expect(across[0].place).toBeUndefined();
  });

  it('names parts that other text lies between one by one', async () => {
    const [hebrew, more] = ['\u05d0\u05d1\u05d2', '\u05d3\u05d4\u05d5'];
    const { runs } = await open(shape('7', para(`${run('abc ')}${run(hebrew)}${run(' ')}${run(more)}${run(' def')}`)));
    const at = (text: string) => ({ runIndex: runs.findIndex((each) => each.text === text), start: 0, end: text.length });
    const places = (...texts: string[]) => pptxPlacesOf(0, 256, textContainersOf(runs).byRun[0]!, texts.map(at)).map(({ quote }) => quote!.text);
    expect(places('abc ', more)).toEqual(['abc ', more]);
    expect(places('abc ', more, ' ', hebrew)).toEqual([`abc ${hebrew} ${more}`]);
  });

  it('measures a clipped cell to its side', () => {
    const cell = { text: 'WWW', inShapeX: 5, inShapeY: 0, w: 30, h: 10, shapeW: 20, font: '', cellHorzOverflow: 'clip' } as PptxTextRunInfo;
    const measure = () => (text: string) => text.length * 10;
    expect(sliceRects(cell, { start: 0, end: 3 }, measure)).toEqual([{ x: 0, y: 0, w: 15, h: 10 }]);
    expect(sliceRects(cell, { start: 2, end: 3 }, measure)).toEqual([]);
  });

  it('gives every match of find a place that marks it', async () => {
    const { find, resolve, slide, runs } = await open(shape('7', para(run('aaa ') + run('b', ' b="1"') + run('aa')))
      + table('9', [[para(run('aa')), para(run('baa'))]]));
    const matches = await find('aa');
    expect(matches.map(({ place }) => place)).toEqual([
      { slideId: 256, shapeId: '7', quote: { text: 'aa', occurrence: 0, before: '', after: 'a baa' } },
      { slideId: 256, shapeId: '7', quote: { text: 'aa', occurrence: 2, before: 'aaa b', after: '' } },
      { slideId: 256, shapeId: '9', cell: { row: 0, column: 0 }, quote: { text: 'aa', occurrence: 0, before: '', after: '' } },
      { slideId: 256, shapeId: '9', cell: { row: 0, column: 1 }, quote: { text: 'aa', occurrence: 0, before: 'b', after: '' } },
    ]);
    expect(resolve('7', matches[1].place!.quote)).toEqual({ status: 'shown', slices: [{ runIndex: runs.findIndex(({ text }) => text === 'aa'), start: 0, end: 2 }] });
    for (const { place } of matches) {
      expect(resolvePptxPlace(place!, findPptxPlacedElements(slide, [place!.shapeId]), textContainersOf(runs)).status).toBe('shown');
    }
  });
});

