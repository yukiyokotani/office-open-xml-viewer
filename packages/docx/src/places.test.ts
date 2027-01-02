/// <reference types="node" />

import { readFile } from 'node:fs/promises';
import { beforeAll, describe, expect, it } from 'vitest';
import type { TextQuote } from '@silurus/ooxml-core';
import init, { DocxArchive } from './wasm/docx_parser.js';
import { storeZip } from './conformance/generate.js';
import { layoutDocument } from './document-layout.js';
import { attachDocumentLayoutVariants } from './layout/document-layout-variants.js';
import { createLayoutServices } from './layout-runtime.js';
import { layoutSourceStore } from './layout-source-model-adapter.js';
import { normalizeInternalDocumentModel } from './parser-model.js';
import { blocksBackOf } from './layout/paragraph-parts.js';
import { paragraphTextsOf } from './text-places.js';
import { containerText } from '@silurus/ooxml-core';
import { placeLayoutAccess } from './place-layout-access.js';
import { locateDocxPlaces } from './places.js';
import { textRunsForSelectedPage } from './text-run-projection.js';
import type { DocxPlace } from './types.js';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const W14 = 'http://schemas.microsoft.com/office/word/2010/wordml';
const M = 'http://schemas.openxmlformats.org/officeDocument/2006/math';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const V = 'urn:schemas-microsoft-com:vml';
const PACKAGE = 'http://schemas.openxmlformats.org/package/2006';
const TYPE = 'application/vnd.openxmlformats-officedocument.wordprocessingml';
const NS = `xmlns:w="${W}" xmlns:w14="${W14}" xmlns:m="${M}" xmlns:r="${R}" xmlns:v="${V}"`
  + ' xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"'
  + ' xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"';
const xml = (body: string) => new TextEncoder().encode(`<?xml version="1.0" encoding="UTF-8"?>${body}`);

const run = (text: string, rPr = '') =>
  `<w:r>${rPr ? `<w:rPr>${rPr}</w:rPr>` : ''}<w:t xml:space="preserve">${text}</w:t></w:r>`;
const para = (content: string, id?: string, pPr = '') => `<w:p${id ? ` w14:paraId="${id}"` : ''}>`
  + `<w:pPr>${pPr}<w:spacing w:before="0" w:after="0" w:line="400" w:lineRule="exact"/></w:pPr>${content}</w:p>`;
const row = (content: string, trPr = '') => `<w:tr>${trPr ? `<w:trPr>${trPr}</w:trPr>` : ''}<w:tc>`
  + `<w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${content}</w:tc></w:tr>`;
const table = (...rows: string[]) => '<w:tbl><w:tblPr><w:tblW w:w="4000" w:type="dxa"/><w:tblLayout w:type="fixed"/></w:tblPr>'
  + `<w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid>${rows.join('')}</w:tbl>`;
// Pages of 300 x 300 pt with ten lines of 20 pt and a header.
const sectPr = (header = '', columns = '') => `<w:sectPr>${header}<w:pgSz w:w="6000" w:h="6000"/>`
  + '<w:pgMar w:top="1000" w:right="1000" w:bottom="1000" w:left="1000" w:header="300" w:footer="300" w:gutter="0"/>' + `${columns}</w:sectPr>`;
const HEADER = '<w:headerReference w:type="default" r:id="rIdHeader"/>';

function measureContext(): CanvasRenderingContext2D {
  let font = '10px serif';
  const px = () => parseFloat(/(\d+(?:\.\d+)?)px/.exec(font)?.[1] ?? '10');
  return {
    get font() { return font; },
    set font(value: string) { font = value; },
    letterSpacing: '0px',
    fontKerning: 'auto',
    measureText: (text: string) => ({
      width: [...text].length * px() * 0.5,
      actualBoundingBoxAscent: px() * 0.8, actualBoundingBoxDescent: px() * 0.2,
      fontBoundingBoxAscent: px() * 0.8, fontBoundingBoxDescent: px() * 0.2,
    } as TextMetrics),
  } as unknown as CanvasRenderingContext2D;
}

/** The document `body`, laid out; the last section shows the header. */
function open(body: string, header = para(run('Head'), 'AAAA0001')) {
  const parts: [string, string, string, string][] = [
    ['rIdStyles', 'styles', 'styles', `<w:styles ${NS}><w:docDefaults><w:rPrDefault><w:rPr><w:sz w:val="20"/></w:rPr></w:rPrDefault></w:docDefaults></w:styles>`],
    ['rIdHeader', 'header', 'header', `<w:hdr ${NS}>${header}</w:hdr>`],
    ['rIdNotes', 'footnotes', 'footnotes', `<w:footnotes ${NS}><w:footnote w:id="1">${para(run('Note text'), 'AAAA0002')}</w:footnote></w:footnotes>`],
    ['rIdNumbers', 'numbering', 'numbering', `<w:numbering ${NS}><w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/>`
      + '<w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>'],
  ];
  const archive = new DocxArchive(storeZip(new Map([
    ['[Content_Types].xml', xml(`<Types xmlns="${PACKAGE}/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>`
      + `<Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="${TYPE}.document.main+xml"/>`
      + `${parts.map(([, name, type]) => `<Override PartName="/word/${name}.xml" ContentType="${TYPE}.${type}+xml"/>`).join('')}</Types>`)],
    ['_rels/.rels', xml(`<Relationships xmlns="${PACKAGE}/relationships"><Relationship Id="rId1" Type="${R}/officeDocument" Target="word/document.xml"/></Relationships>`)],
    ['word/_rels/document.xml.rels', xml(`<Relationships xmlns="${PACKAGE}/relationships">${parts.map(([id, name, type]) =>
      `<Relationship Id="${id}" Type="${R}/${type}" Target="${name}.xml"/>`).join('')}</Relationships>`)],
    ['word/document.xml', xml(`<w:document ${NS}><w:body>${body}${sectPr(body.includes(HEADER) ? '' : HEADER)}</w:body></w:document>`)],
    ...parts.map(([, name, , content]) => [`word/${name}.xml`, xml(content)] as const),
  ])));
  let model;
  try {
    model = normalizeInternalDocumentModel(JSON.parse(new TextDecoder().decode(archive.parse()))).document;
  } finally {
    archive.free();
  }
  const services = createLayoutServices(model, { measureContext: measureContext() });
  let pages = 0;
  attachDocumentLayoutVariants({
    source: layoutSourceStore(model), services, defaultCurrentDateMs: 0,
    buildLayout: (options) => {
      const layout = layoutDocument(model, services, options);
      pages = layout.pages.length;
      return layout;
    },
  });
  const locate = (place: DocxPlace, { complete = true, pageCount = Infinity, showTrackedChanges = false, boxes = false } = {}) => {
    const view = { defaultCurrentDateMs: 0, showTrackedChanges };
    const [located] = locateDocxPlaces(services, view, { places: [place], complete, pageCount },
      { ...placeLayoutAccess, containerText });
    return {
      status: located.status,
      settled: located.settled,
      ...(boxes ? { boxes: located.boxes } : {}),
      // The marked text of each page, as a selection of its runs would read.
      text: located.units.map(({ unit, slices }) => {
        const runs = textRunsForSelectedPage(services, unit, view);
        return [unit, slices.map((slice) => runs[slice.runIndex].text.slice(slice.start, slice.end)).join('')];
      }),
    };
  };
  /** The pages with their runs, as a viewer has them. */
  const shownPages = (showTrackedChanges = false) => {
    const view = { defaultCurrentDateMs: 0, showTrackedChanges, blocksBack: blocksBackOf(services) };
    const first = textRunsForSelectedPage(services, 0, view);
    return Array.from({ length: pages }, (_, page) => [page, page ? textRunsForSelectedPage(services, page, view) : first] as const);
  };
  return { locate, shownPages, pageCount: () => pages };
}

const ID = '00000001';
const shown = (...text: [number, string][]) => ({ status: 'shown', settled: true, text });
const none = (status: string, settled = true) => ({ status, settled, text: [] });
const quoted = (text: string, more: Omit<TextQuote, 'text'> = {}): DocxPlace => ({ paragraphId: ID, quote: { text, ...more } });
const field = (type: string) => `<w:r><w:fldChar w:fldCharType="${type}"/></w:r>`;

beforeAll(async () => {
  await init({ module_or_path: await readFile(new URL('./wasm/docx_parser_bg.wasm', import.meta.url)) });
});

describe('places in a paragraph', () => {
  // The string is what python-docx returns as `paragraph.text`.
  it.each<[name: string, content: string, text: string]>([
    ['a tab', `${run('ab')}<w:r><w:tab/></w:r>${run('cd')}`, 'ab\tcd'],
    ['a line break', `${run('ab')}<w:r><w:br/></w:r>${run('cd')}`, 'ab\ncd'],
    ['a simple field', `${run('p ')}<w:fldSimple w:instr=" TITLE ">${run('12')}</w:fldSimple>${run(' q')}`, 'p 12 q'],
    ['a complex field', `${run('p ')}${field('begin')}<w:r><w:instrText> TITLE </w:instrText></w:r>${field('separate')}${run('12')}${field('end')}${run(' q')}`, 'p 12 q'],
    ['a footnote reference', `${run('ab')}<w:r><w:footnoteReference w:id="1"/></w:r>${run('cd')}`, 'abcd'],
    ['an insertion', `${run('a')}<w:ins w:id="1" w:author="A">${run('b')}</w:ins>${run('c')}`, 'abc'],
    ['an equation', `${run('ab')}<m:oMath><m:r><m:t>x</m:t></m:r></m:oMath>${run('cd')}`, 'abcd'],
    ['a wrapped line', run('alpha beta gamma delta epsilon zeta eta theta iota kappa lambda mu nu xi'), 'alpha beta gamma delta epsilon zeta eta theta iota kappa lambda mu nu xi'],
    ['several spaces at a wrapped line', run('alpha beta gamma delta epsilon zeta eta theta iota   kappa lambda   mu nu xi'), 'alpha beta gamma delta epsilon zeta eta theta iota   kappa lambda   mu nu xi'],
    ['a hyphenation mark', run('extra').replace('</w:r>', '<w:softHyphen/><w:t>ordinary</w:t></w:r>'), 'extraordinary'],
    ['right-to-left text', `<w:r><w:rPr><w:rtl/></w:rPr><w:t xml:space="preserve">שלום עולם </w:t></w:r><w:r><w:rPr><w:rtl/></w:rPr><w:t>טוב</w:t></w:r>`, 'שלום עולם טוב'],
    ['mixed directions', `${run('one ')}<w:r><w:rPr><w:rtl/></w:rPr><w:t>שלום</w:t></w:r>${run(' two')}`, 'one שלום two'],
  ])('reads %s as its plain text', (_name, content, text) => {
    const { locate } = open(para(content, ID));
    const flat = text.replace(/[\t\n]/g, '');
    const whole = locate({ paragraphId: ID });
    expect(whole).toEqual(shown([0, flat]));
    expect(locate(quoted(text))).toEqual(shown([0, flat]));
    expect(locate(quoted(flat.slice(1, -1), { before: flat[0], after: flat.at(-1) }))).toEqual(shown([0, flat.slice(1, -1)]));
  });

  it('leaves out list labels', () => {
    const { locate } = open(para(run('Item'), ID, '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>'));
    expect(locate({ paragraphId: ID })).toEqual(shown([0, 'Item']));
    expect(locate(quoted('1.'))).toEqual(none('not-found'));
  });

  it('does not take another place where the shown text is not the written one', () => {
    const caps = open(para(run('Upper', '<w:caps/>'), ID));
    expect(caps.locate(quoted('UPPER'))).toEqual(shown([0, 'UPPER']));
    expect(caps.locate(quoted('Upper'))).toEqual(none('not-found'));
    const ruby = open(para(`${run('a')}<w:r><w:ruby><w:rubyPr/><w:rt>${run('ruby')}</w:rt><w:rubyBase>${run('base')}</w:rubyBase></w:ruby></w:r>${run('c')}`, ID));
    expect(ruby.locate(quoted('abasec'))).toEqual(shown([0, 'abasec']));
    expect(ruby.locate(quoted('ruby'))).toEqual(none('not-found'));
  });

  it('follows the view of tracked changes', () => {
    const { locate } = open(para(`${run('a')}<w:del w:id="1" w:author="A"><w:r><w:delText>old</w:delText></w:r></w:del>${run('b')}`, ID));
    expect(locate(quoted('ab'))).toEqual(shown([0, 'ab']));
    expect(locate(quoted('ab'), { showTrackedChanges: true })).toEqual(none('not-found'));
    expect(locate(quoted('aoldb'), { showTrackedChanges: true })).toEqual(shown([0, 'aoldb']));
  });

  it('finds one occurrence, or says that there are several', () => {
    const { locate } = open(para(run('one two one'), ID));
    expect(locate(quoted('one'))).toEqual(none('ambiguous'));
    expect(locate(quoted('one', { occurrence: 1 }))).toEqual(shown([0, 'one']));
    expect(locate(quoted('one', { before: 'two ' }))).toEqual(shown([0, 'one']));
    expect(locate(quoted('one', { occurrence: 2 }))).toEqual(none('not-found'));
  });

  it('finds nothing for a malformed place', () => {
    const { locate } = open(para(run('text'), ID));
    const body = { story: 'body', storyInstance: 'body' };
    for (const place of [null, 5, {}, { source: {} }, { source: body }, { source: { ...body, path: 0 } },
      { source: { ...body, storyInstance: '\ud800', path: [0] } }, { paragraphId: ID, story: {} },
      { paragraphId: ID, story: { ...body, storyInstance: '\ud800' } }, { paragraphId: ID, quote: 5 }, { paragraphId: ID, quote: '' }, { paragraphId: ID, quote: { text: null } }]) {
      expect(locate(place as unknown as DocxPlace)).toEqual(none('not-found'));
    }
  });

  it('reports a paragraph that shows nothing as not drawn', () => {
    const { locate } = open(para('', ID) + para(run('hidden', '<w:vanish/>'), '00000002'));
    expect(locate({ paragraphId: ID })).toEqual(none('not-drawn'));
    expect(locate({ paragraphId: '00000002' })).toEqual(none('not-drawn'));
    expect(locate(quoted('x'))).toEqual(none('not-found'));
  });
});

describe('places in a document', () => {
  const lines = (count: number) => Array.from({ length: count }, () => '<w:r><w:br/></w:r>').join('');

  it('takes a paragraph over two pages as one text', () => {
    const flow = open(para(`${run('first')}${lines(12)}${run('second')}`, ID));
    expect(flow.locate({ paragraphId: ID })).toEqual(shown([0, 'first'], [1, 'second']));
    expect(flow.locate(quoted('tsec'))).toEqual(shown([0, 't'], [1, 'sec']));
    // The parser splits this one into two blocks.
    const split = open(para(`${run('first')}<w:r><w:br w:type="page"/></w:r>${run('second')}`, ID));
    expect(split.locate(quoted('firstsecond'))).toEqual(shown([0, 'first'], [1, 'second']));
    expect(split.locate({ source: { story: 'body', storyInstance: 'body', path: [2] }, quote: { text: 'tsec' } }))
      .toEqual(shown([0, 't'], [1, 'sec']));
  });

  it('lets the quote choose among paragraphs with one id, never a guess', () => {
    const { locate } = open(para(run('alpha x'), ID) + para(run('beta x'), ID));
    expect(locate({ paragraphId: ID })).toEqual(none('ambiguous'));
    expect(locate(quoted('beta'))).toEqual(shown([0, 'beta']));
    expect(locate(quoted('x'))).toEqual(none('ambiguous'));
    expect(locate(quoted('gamma'))).toEqual(none('not-found'));
    expect(locate({ source: { story: 'body', storyInstance: 'body', path: [1] } })).toEqual(shown([0, 'beta x']));
    expect(locate({ paragraphId: 'FFFFFFFF' })).toEqual(none('not-found'));
    expect(locate({ source: { story: 'body', storyInstance: 'body', path: [9] } })).toEqual(none('not-found'));
  });

  it('marks a header on every page, in every section that shows it', () => {
    const two = `${para(run('a'))}<w:p><w:pPr>${sectPr(HEADER)}</w:pPr></w:p>${para(run('b'))}<w:p><w:r><w:br w:type="page"/></w:r></w:p>${para(run('c'))}`;
    const { locate, pageCount } = open(two);
    const everywhere = locate({ paragraphId: 'AAAA0001' });
    expect(pageCount()).toBe(3);
    expect(everywhere).toEqual(shown([0, 'Head'], [1, 'Head'], [2, 'Head']));
    expect(locate({ paragraphId: 'AAAA0001', quote: { text: 'ead' } }).text).toEqual([[0, 'ead'], [1, 'ead'], [2, 'ead']]);
    expect(locate({ paragraphId: 'AAAA0001', story: { story: 'body', storyInstance: 'body' } })).toEqual(none('not-found'));
  });

  it('marks a repeated table row on every page and a cell once', () => {
    const rows = Array.from({ length: 14 }, (_, index) => row(para(run(`cell ${index}`), index === 12 ? '0000000C' : undefined)));
    const { locate } = open(table(row(para(run('Title'), ID), '<w:tblHeader/>'), ...rows));
    expect(locate({ paragraphId: ID })).toEqual(shown([0, 'Title'], [1, 'Title']));
    expect(locate(quoted('Title'))).toEqual(shown([0, 'Title'], [1, 'Title']));
    expect(locate({ paragraphId: '0000000C' })).toEqual(shown([1, 'cell 12']));
  });

  it('keeps a row apart that is shown again in the next column', () => {
    const narrow = (content: string) => row(content).replace('4000', '1500');
    const head = para(run('Ti') + run('tle', '<w:b/>'), ID);
    const rows = Array.from({ length: 14 }, (_, index) => narrow(para(run(`c${index}`))));
    const columns = '<w:cols w:num="2" w:space="400"/>';
    const { locate, pageCount } = open(`${table(narrow(head).replace('<w:tc>', '<w:trPr><w:tblHeader/></w:trPr><w:tc>'), ...rows)}<w:p><w:pPr>${sectPr(HEADER, columns)}</w:pPr></w:p>${para(run('end'))}`);
    expect(locate(quoted('Ti'))).toEqual(shown([0, 'TiTi']));
    expect(locate(quoted('Title'))).toEqual(shown([0, 'TitleTitle']));
    expect(pageCount()).toBe(2);
  });

  const vmlBox ='<w:r><w:pict><v:shape id="s" type="#_x0000_t202" style="position:absolute;width:60pt;height:20pt">'
      + `<v:textbox><w:txbxContent>${para(run('Box'), '0000000B')}</w:txbxContent></v:textbox></v:shape></w:pict></w:r>`;
  const drawnBox = '<w:r><w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="1" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">'
    + '<wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="page"><wp:posOffset>1270000</wp:posOffset></wp:positionH>'
    + '<wp:positionV relativeFrom="page"><wp:posOffset>127000</wp:posOffset></wp:positionV><wp:extent cx="762000" cy="254000"/><wp:wrapNone/><wp:docPr id="1" name="s"/>'
    + '<a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp><wps:cNvSpPr txBox="1"/>'
    + '<wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="762000" cy="254000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></wps:spPr>'
    + `<wps:txbx><w:txbxContent>${para(run('Box'), '0000000B')}</w:txbxContent></wps:txbx><wps:bodyPr lIns="0" tIns="0" rIns="0" bIns="0"/></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>`;
  it.each([['VML', vmlBox], ['DrawingML', drawnBox]])('takes an inherited header with a %s drawing as one paragraph', (_name, shape) => {
    const two = `${para(run('a'))}<w:p><w:pPr>${sectPr(HEADER)}</w:pPr></w:p>${para(run('b'))}`;
    const { locate } = open(two, para(`${run('Head')}${shape}`, 'AAAA0001'));
    expect(locate({ paragraphId: 'AAAA0001' })).toEqual(shown([0, 'Head'], [1, 'Head']));
    expect(locate({ paragraphId: '0000000B' })).toEqual(shown([0, 'Box'], [1, 'Box']));
  });

  it('finds notes and text boxes in their own stories', () => {
    const box = '<w:r><w:pict><v:shape id="s" type="#_x0000_t202" style="position:absolute;width:120pt;height:40pt">'
      + `<v:textbox><w:txbxContent>${para(run('Boxed'), '0000000B')}</w:txbxContent></v:textbox></v:shape></w:pict></w:r>`;
    const { locate } = open(para(`${run('a')}<w:r><w:footnoteReference w:id="1"/></w:r>${box}`, ID));
    expect(locate({ paragraphId: 'AAAA0002', story: { story: 'footnote', storyInstance: '1' } })).toEqual(shown([0, 'Note text']));
    expect(locate({ paragraphId: '0000000B' })).toEqual(shown([0, 'Boxed']));
    expect(locate({ paragraphId: ID })).toEqual(shown([0, 'a']));
  });

  it('settles a paragraph before the whole document is laid out', () => {
    const { locate } = open(`${para(run('a'), ID)}${para(lines(25))}${para(run('z'), '0000000F')}`);
    const early = { complete: false, pageCount: 2 };
    expect(locate({ paragraphId: ID }, early)).toEqual(shown([0, 'a']));
    expect(locate({ paragraphId: '0000000F' }, early)).toEqual(none('not-drawn', false));
    expect(locate({ paragraphId: 'AAAA0001' }, early)).toMatchObject({ status: 'shown', settled: false });
    expect(locate({ paragraphId: 'FFFFFFFF' }, early)).toEqual(none('not-found'));
    // A page without text inside a paragraph is not its end.
    const gap = open(para(`${run('first')}<w:r><w:br w:type="page"/></w:r><w:r><w:br w:type="page"/></w:r>${run('second')}`, ID) + para(run('z')));
    expect(gap.locate(quoted('second'), early)).toEqual(none('not-found', false));
    expect(gap.locate(quoted('second'), { complete: false, pageCount: 3 })).toEqual(shown([2, 'second']));
  });

  it('names no text that what follows can still make ambiguous', () => {
    const early = { complete: false, pageCount: 1 };
    const held = none('shown', false);
    const twice = open(para(run('Payment due in 30 days'), ID) + para(lines(25)) + para(run('Payment due in 60 days'), ID));
    for (const more of [{}, { occurrence: 0 }]) {
      expect(twice.locate(quoted('Payment due', more), early)).toEqual(held);
      expect(twice.locate(quoted('Payment due', more))).toEqual(none('ambiguous'));
    }
    expect(twice.locate(quoted('30 days'), early)).toEqual(held);
    expect(twice.locate(quoted('30 days'))).toEqual(shown([0, '30 days']));
    const split = open(para(`${run('due one')}<w:r><w:br w:type="page"/></w:r>${run('due two')}`, ID));
    expect(split.locate(quoted('due'), early)).toEqual(held);
    expect(split.locate(quoted('due'))).toEqual(none('ambiguous'));
    // These cannot change: the text is named to the letter, or complete.
    expect(split.locate(quoted('due', { occurrence: 0 }), early)).toEqual({ ...held, text: [[0, 'due']] });
    expect(split.locate({ paragraphId: ID }, early)).toEqual({ ...held, text: [[0, 'due one']] });
    expect(split.locate({ paragraphId: 'AAAA0001', quote: { text: 'Head' } }, early)).toEqual({ ...held, text: [[0, 'Head']] });
  });

  it('names text at once whose paragraph is complete, wherever it is', () => {
    const early = { complete: false, pageCount: 1 };
    const named = (place: DocxPlace, of: ReturnType<typeof open>) => of.locate(place, early);
    const rows = Array.from({ length: 14 }, (_, index) => row(para(run(`cell ${index}`), index === 1 ? ID : undefined)));
    expect(named(quoted('cell'), open(table(...rows)))).toMatchObject({ settled: false, text: [[0, 'cell']] });
    const note = { paragraphId: 'AAAA0002', quote: { text: 'Note' } };
    const noted = open(para(`${run('a')}<w:r><w:footnoteReference w:id="1"/></w:r>`) + para(lines(25)));
    expect(named(note, noted)).toMatchObject({ settled: false, text: [[0, 'Note']] });
    const boxed = { paragraphId: '0000000B', quote: { text: 'Box' } };
    expect(named(boxed, open(para(run('a') + drawnBox) + para(lines(25))))).toMatchObject({ settled: false, text: [[0, 'Box']] });
    expect(named(boxed, open(para(lines(25)), para(`${run('Head')}${drawnBox}`, 'AAAA0001')))).toMatchObject({ settled: false, text: [[0, 'Box']] });
    // A cell that goes on is not.
    const due = `${run('due')}${lines(15)}${run('due')}`;
    expect(named(quoted('due'), open(table(row(para(due, ID)), row(para(run('z'))))))).toEqual(none('shown', false));
  });

  it('tells what a place covers on every page, in shares of the page', () => {
    const box = (place: DocxPlace, of: ReturnType<typeof open>) => of.locate(place, { boxes: true }).boxes?.map(
      ({ index, x, y, width, height }) => [index, x, y, width, height].map((value, at) => at ? Math.round(value * 300 * 10) / 10 : value));
    const [[, x, y, width, height]] = box(quoted('bc'), open(para(run('abcd'), ID)))!;
    // Five points for each character, after the margin of 50; the line has 20 points.
    expect([x, width]).toEqual([55, 10]);
    expect(y).toBeGreaterThanOrEqual(50);
    expect(y + height).toBeLessThanOrEqual(70);
    const split = open(para(`${run('one')}<w:r><w:br w:type="page"/></w:r>${run('three')}`, ID));
    expect(box({ paragraphId: ID }, split)).toEqual([[0, 50, y, 15, height], [1, 50, y, 25, height]]);
    expect(split.locate({ paragraphId: ID }, { boxes: true, complete: false, pageCount: 1 }).boxes).toBeUndefined();
    // Text of a vertical section runs down the page, from its right edge.
    const vertical = open(`<w:p w14:paraId="${ID}"><w:pPr>${sectPr(HEADER, '<w:textDirection w:val="tbRl"/>')}`
      + `<w:spacing w:before="0" w:after="0" w:line="400" w:lineRule="exact"/></w:pPr>${run('abcd')}</w:p>${para(run('z'))}`);
    const [[, left, top, across, along]] = box(quoted('bc'), vertical)!;
    expect([top, along]).toEqual([55, 10]);
    expect(across).toBe(height);
    expect(left).toBeGreaterThanOrEqual(230);
    expect(left + across).toBeLessThanOrEqual(250);
  });
});

describe('places of shown text', () => {
  const lines = (count: number) => Array.from({ length: count }, () => '<w:r><w:br/></w:r>').join('');
  const rtl = (text: string) => `<w:r><w:rPr><w:rtl/></w:rPr><w:t xml:space="preserve">${text}</w:t></w:r>`;
  const breakTo = (type: string) => `<w:r><w:br w:type="${type}"/></w:r>`;

  /** Every pair of characters of the document, and every character, as the
   * places of a selection: together they mark what was selected. */
  const roundTrip = (content: string, showTrackedChanges = false) => {
    const of = open(content);
    const pages = of.shownPages(showTrackedChanges);
    const texts = paragraphTextsOf(pages);
    const all = pages.flatMap(([page, runs]) => runs.flatMap((run) => texts.has(run) && run.source?.story !== 'header'
      ? [...run.text].map((_, start) => ({ page, run, start })) : []));
    expect(all.length).toBeGreaterThan(0);
    for (const [from, first] of all.entries()) for (const length of [1, 2, 7]) {
      const chars = all.slice(from, from + length).filter(({ run }) => texts.get(run) === texts.get(first.run));
      const places = texts.get(first.run)!.places(chars.map(({ run, start }) => ({ run, start, end: start + 1 })));
      const marked = places.flatMap((place) => {
        const found = of.locate(place, { showTrackedChanges });
        expect([place, found.status]).toEqual([place, 'shown']);
        return found.text;
      });
      const byPage = (parts: (number | string)[][]) => pages.map(([page]) =>
        [...parts.filter(([at]) => at === page).map(([, text]) => text).join('')].sort().join(''));
      expect(byPage(marked as [number, string][])).toEqual(byPage(chars.map(({ page, run, start }) => [page, run.text[start]])));
    }
    return { of, pages, texts };
  };

  it.each<[name: string, content: string, showTrackedChanges?: boolean]>([
    ['repeated words with a tab and a break', para(`${run('one two ')}<w:r><w:tab/></w:r>${run('one')}<w:r><w:br/></w:r>${run('two one')}`, ID)],
    ['a wrapped line', para(run('alpha beta gamma alpha beta gamma alpha beta gamma alpha beta gamma'), ID)],
    ['mixed directions', para(`${run('ab ')}${rtl('\u05e9\u05dc \u05e2\u05d5')}${run(' cd ab')}`, ID)],
    ['a paragraph without an id', para(run('x')) + para(run('two two'))],
    ['a page break in a paragraph', para(`${run('one two')}${breakTo('page')}${run('two one')}`, ID)],
    ['two page breaks in a paragraph', para(`${run('ab')}${breakTo('page')}${run('cd')}${breakTo('page')}${run('ef')}`, ID)],
    ['a paragraph over two pages', para(`${run('one')}${lines(12)}${run('one')}`, ID)],
    ['a list label and a note number', para(`${run('a1')}<w:r><w:footnoteReference w:id="1"/></w:r>${run('1b')}`, ID, '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>')],
    ['a deletion and an insertion', para(`${run('ab')}<w:del w:id="1" w:author="A"><w:r><w:delText>cd</w:delText></w:r></w:del><w:ins w:id="2" w:author="A">${run('ab')}</w:ins>`, ID)],
    ['a shown deletion', para(`${run('ab')}<w:del w:id="1" w:author="A"><w:r><w:delText>ab</w:delText></w:r></w:del>${run('ab')}`, ID), true],
    ['a table cell', table(row(para(run('one one'), ID)))],
  ])('name %s so that it is found again', (_name, content, showTrackedChanges) => {
    roundTrip(content, showTrackedChanges);
  });

  it('name the paragraph and its story, or its place in the file', () => {
    const { texts, pages } = roundTrip(para(run('one two'), ID) + para(run('three')));
    const [, runs] = pages[0];
    const placeOf = (text: string) => {
      const found = runs.find((each) => each.text.includes(text))!;
      const start = found.text.indexOf(text);
      return texts.get(found)!.places([{ run: found, start, end: start + text.length }]);
    };
    expect(placeOf('two')).toEqual([{
      paragraphId: ID, story: { story: 'body', storyInstance: 'body' }, quote: { text: 'two', occurrence: 0, before: 'one ', after: '' },
    }]);
    expect(placeOf('three')).toEqual([{
      source: { story: 'body', storyInstance: 'body', path: [1] }, quote: { text: 'three', occurrence: 0, before: '', after: '' },
    }]);
    expect(placeOf('Head')).toMatchObject([{ paragraphId: 'AAAA0001', story: { story: 'header' } }]);
  });

  it('leave the occurrence out where the start of the paragraph is not there', () => {
    for (const content of [`${run('one')}${lines(12)}${run('one')}`, `${run('one')}${breakTo('page')}${run('one')}`]) {
      const { shownPages } = open(para(content, ID));
      const [first, second] = shownPages();
      const quote = (pages: (typeof first)[]) => {
        const last = second[1].find(({ text }) => text === 'one')!;
        return paragraphTextsOf(pages).get(last)!.places([{ run: last, start: 0, end: 3 }])[0].quote;
      };
      expect(quote([first, second])).toEqual({ text: 'one', occurrence: 1, before: 'one', after: '' });
      expect(quote([second])).toEqual({ text: 'one', before: '', after: '' });
    }
  });

  it('take a header on two pages as two texts', () => {
    const { shownPages } = open(para(run('a')) + para(run('b'), undefined, '<w:pageBreakBefore/>'));
    const pages = shownPages();
    const heads = pages.map(([, runs]) => runs.find(({ text }) => text === 'Head')!);
    const texts = paragraphTextsOf(pages);
    expect(texts.get(heads[0])).not.toBe(texts.get(heads[1]));
  });
});
