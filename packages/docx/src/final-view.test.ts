import { readFile } from 'node:fs/promises';
import { storedZip } from '@silurus/ooxml-core/testing';
import { beforeAll, describe, expect, it, vi } from 'vitest';
import {
  materializeDocumentPullAdapterSession,
  materializeDocumentPullLayoutSession,
  materializeDocumentPullOwnedModelsSession,
} from './document-pull-client.js';
import {
  createLocalDocumentPullTransport,
  DocumentPullWorker,
  MaterializedDocumentCursorArchive,
  type DocxDocumentCursorArchive,
} from './document-pull-worker.js';
import { createLayoutServices, nativeRouteLineRequests } from './layout-runtime.js';
import { docxRenderedTextUsages } from './document-content.js';
import { layoutSourceModelAdapterFromOwnedModel } from './layout-source-model-adapter.js';
import { authoredLocationsOf } from './layout/authored-locations.js';
import { finalViewPlacesOf, finalViewSourceOf, markFinalViewLayout } from './layout/final-view-source.js';
import type { LayoutSourceStore } from './layout/layout-source-store.js';
import { reviewProjectionIndexForDocument, textRunGeometryForPage } from './layout/text-index.js';
import { normalizeLayoutOptions } from './layout/options.js';
import { layoutVariantStoreOf } from './layout/runtime-state.js';
import { collectSelectedDocxElementContexts } from './element-context.js';
import { resolveCommentAnchorRuns } from './comments.js';
import { documentOutlineForView } from './outline.js';
import { prepareMathRuns } from './renderer.js';
import { renderWorkerLayoutMeta } from './render-worker-metadata.js';
import { paginateRenderWorkerDocumentProgressively } from './render-worker-progressive.js';
import { retainRenderWorkerDocumentLayout } from './render-worker-layout.js';
import { containerText } from '@silurus/ooxml-core';
import { placeLayoutAccess } from './place-layout-access.js';
import { locateDocxPlaces } from './places.js';
import { paragraphTextsOf } from './text-places.js';
import { textRunsForSelectedPage } from './text-run-projection.js';
import init, { DocxArchive } from './wasm/docx_parser.js';

// Node has no canvas for the picture of an equation; without it the layout
// falls back to text.
vi.mock('@silurus/ooxml-core', async (load) => ({
  ...await load<typeof import('@silurus/ooxml-core')>(),
  rasterizeMathSvg: async () => ({ source: {} }),
}));

// ECMA-376 §17.13.5.15 / §17.13.5.12: a deleted paragraph mark joins its
// paragraph to the next one and a deleted row is gone in the view without
// markup. The parser resolves the blocks (final_view.rs); these tests hold
// every consumer of a view to the same blocks.

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const M = 'http://schemas.openxmlformats.org/officeDocument/2006/math';

const run = (text: string) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const deleted = (text: string) =>
  `<w:del w:id="${text.length}" w:author="A"><w:r><w:delText xml:space="preserve">${text}</w:delText></w:r></w:del>`;
const MARK = '<w:rPr><w:del w:id="1" w:author="A"/></w:rPr>';
const p = (content: string, properties = '') => `<w:p><w:pPr>${properties}</w:pPr>${content}</w:p>`;
const LIST = '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>';
const math = (text: string, more = '') => `<m:oMath xmlns:m="${M}"><m:r><m:t>${text}</m:t></m:r>${more}</m:oMath>`;
const note = (id: number) => `<w:r><w:footnoteReference w:id="${id}"/></w:r>`;

/** `section`: the properties of the last section before its page size. */
function docx(body: string, section = '', footnotes?: readonly string[], headerContent = ''): Uint8Array {
  const parts = {
    styles: `<w:styles xmlns:w="${W}"><w:style w:type="paragraph" w:default="1" w:styleId="Normal"/><w:style w:type="paragraph" w:styleId="H1"><w:name w:val="heading 1"/><w:pPr><w:outlineLvl w:val="0"/></w:pPr></w:style>${['Body', 'Head'].map((id) => `<w:style w:type="paragraph" w:styleId="${id}"><w:rPr><w:rFonts w:ascii="${id}Font" w:hAnsi="${id}Font"/></w:rPr></w:style>`).join('')}</w:styles>`,
    numbering: `<w:numbering xmlns:w="${W}"><w:abstractNum w:abstractNumId="1"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="1"/></w:num></w:numbering>`,
    footnotes: `<w:footnotes xmlns:w="${W}">${(footnotes ?? [1, 2, 3, 4, 5, 6].map((id) => p(run(`note ${id}`)))).map((content, at) => `<w:footnote w:id="${at + 1}">${content}</w:footnote>`).join('')}</w:footnotes>`,
    endnotes: `<w:endnotes xmlns:w="${W}">${[1, 2, 3].map((id) => `<w:endnote w:id="${id}">${p(run(`endnote ${id}`))}</w:endnote>`).join('')}</w:endnotes>`,
    comments: `<w:comments xmlns:w="${W}"><w:comment w:id="7" w:author="A">${p(run('remark'))}</w:comment></w:comments>`,
    header: `<w:hdr xmlns:w="${W}">${p(run('Head'), MARK)}${p(run('line'))}${headerContent}</w:hdr>`,
  };
  return new Uint8Array(storedZip([
    ['[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/></Types>'],
    ['word/_rels/document.xml.rels', `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${Object.keys(parts).map((name) => `<Relationship Id="${name}" Type="${REL}/${name}" Target="${name}.xml"/>`).join('')}</Relationships>`],
    ['word/document.xml', `<w:document xmlns:w="${W}"><w:body>${body}<w:sectPr>${section}<w:pgSz w:w="8000" w:h="8000"/><w:pgMar w:top="400" w:right="400" w:bottom="400" w:left="400"/></w:sectPr></w:body></w:document>`],
    ...Object.entries(parts).map(([name, xml]): [string, string] => [`word/${name}.xml`, xml]),
  ]));
}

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

const IDENTITY = { sessionId: 1, operationId: 1, generation: 1 };
function session(archive: DocxDocumentCursorArchive) {
  const worker = new DocumentPullWorker(() => archive);
  worker.open(IDENTITY);
  return createLocalDocumentPullTransport(worker);
}
const load = (body: string, section?: string, footnotes?: readonly string[], headerContent?: string) =>
  materializeDocumentPullAdapterSession(session(new DocxArchive(docx(body, section, footnotes, headerContent))), IDENTITY);

type Extra = Parameters<typeof createLayoutServices>[1];
/** What each consumer reads of the two views, from one set of services. */
function read(source: LayoutSourceStore, review = {}, extra: Partial<Extra> = {}) {
  const services = createLayoutServices(source, { measureContext: measureContext(), ...extra });
  const retained = retainRenderWorkerDocumentLayout(source, services, 0);
  return (showTrackedChanges: boolean) => {
    const meta = renderWorkerLayoutMeta(retained, { comments: [], revisions: [], ...review }, 0, showTrackedChanges);
    const view = { currentDate: 0, defaultCurrentDateMs: 0, showTrackedChanges };
    return {
      meta,
      text: Array.from({ length: meta.pageCount }, (_, page) =>
        textRunsForSelectedPage(services, page, view).map((item) => item.text).join('')).join('\f'),
      outline: documentOutlineForView(services, view).map((entry) => entry.text),
    };
  };
}

beforeAll(async () => {
  await init({ module_or_path: await readFile(new URL('./wasm/docx_parser_bg.wasm', import.meta.url)) });
});

describe('final view of deleted paragraph marks and rows', () => {
  it('lays out, searches and outlines the joined blocks in the final view only', async () => {
    const item = '<w:pStyle w:val="H1"/>' + LIST;
    const { source, document } = await load(
      Array.from({ length: 60 }, () => p(deleted('gone'), item + MARK)).join('')
      + p(run('Kept '), item + MARK) + p(run('heading'), item)
      + '<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:trPr><w:del w:id="9" w:author="A"/></w:trPr><w:tc>'
      + p(deleted('cell'), MARK) + '</w:tc></w:tr></w:tbl>' + p(run(' end')),
    );
    const view = read(source);
    const [final, markup] = [view(false), view(true)];
    expect(final.meta.pageCount).toBe(1);
    expect(final.text.replace(/\s+/g, ' ')).toMatch(/^1\. ?Kept heading end$/);
    expect(final.outline).toEqual(['Kept heading']);
    expect(markup.meta.pageCount).toBeGreaterThan(1);
    expect(markup.text).toContain('cell');
    expect(markup.text).toMatch(/62\. ?heading/);
    // The public model is the document as written.
    expect(document.body).toHaveLength(64);
    expect(document.revisions!.filter((revision) => revision.text === 'gone')).toHaveLength(60);
  });

  it('counts the note references of removed blocks, as Word does', async () => {
    const gone = (id: number) => p(`<w:del w:id="1" w:author="A">${note(id)}</w:del>`, MARK);
    const { source } = await load(gone(1)
      + '<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:trPr><w:del w:id="9" w:author="A"/></w:trPr><w:tc>'
      + gone(3) + '</w:tc></w:tr></w:tbl>' + p(run('Kept') + note(2)));
    expect(read(source)(false).text).toMatch(/^Kept3/);
  });

  // Windows Word PDF exports of these documents (word-section-note-numbering).
  const EACH_PAGE = '<w:footnotePr><w:numFmt w:val="upperRoman"/><w:numRestart w:val="eachPage"/></w:footnotePr>';
  const CONTINUOUS = '<w:footnotePr><w:numFmt w:val="decimal"/><w:numRestart w:val="continuous"/></w:footnotePr>';
  it.each([
    ['a deleted break after a section numbered by page', EACH_PAGE, CONTINUOUS, MARK,
      ['1', '2,3,4', '5,6'], ['I', 'I,II', '4', '5,6']],
    ['a deleted break before a section numbered by page', CONTINUOUS, EACH_PAGE, MARK,
      ['I', 'I,II,III', 'I,II'], ['1', '2,3', 'I', 'I,II']],
    ['no deleted break', EACH_PAGE, CONTINUOUS, '',
      ['I', 'I,II', '4', '5,6'], ['I', 'I,II', '4', '5,6']],
  ])('numbers footnotes by the sections of its view: %s', async (_name, first, second, mark, final, markup) => {
    const ref = (id: number) => run(':') + note(id) + run(';');
    const { source } = await load(p(ref(1)) + p(ref(2) + ref(3), '<w:pageBreakBefore/>')
      + p(run('last'), `${mark}<w:sectPr>${first}<w:pgSz w:w="8000" w:h="8000"/></w:sectPr>`)
      + p(ref(4)) + p(ref(5) + ref(6), '<w:pageBreakBefore/>'), second);
    const labels = (showTrackedChanges: boolean) => read(source)(showTrackedChanges).text.split('\f')
      .map((page) => [...page.matchAll(/:(\w+);/g)].map(([, label]) => label).join(','));
    expect(labels(false)).toEqual(final);
    expect(labels(true)).toEqual(markup);
  });

  it('lays out a section whose break is deleted as if the break had not been written', async () => {
    const properties = (width: number, fmt: string, position: string, header = '') => header
      + `<w:footnotePr><w:pos w:val="${position}"/><w:numFmt w:val="${fmt}"/><w:numStart w:val="${width / 1000}"/><w:numRestart w:val="eachSect"/></w:footnotePr>`
      + `<w:endnotePr><w:numFmt w:val="${fmt}"/><w:numRestart w:val="eachSect"/></w:endnotePr>`
      + `<w:pgSz w:w="${width}" w:h="6000"/><w:pgMar w:top="${width / 10}" w:right="400" w:bottom="400" w:left="400" w:header="200" w:footer="200"/>`
      + `<w:lnNumType w:countBy="${width / 1000}"/><w:pgNumType w:fmt="${fmt}" w:start="${width / 1000}"/><w:cols w:num="${width / 2000}"/>`;
    const head = `<w:headerReference xmlns:r="${REL}" w:type="default" r:id="header"/>`;
    const endnote = (id: number) => `<w:r><w:endnoteReference w:id="${id}"/></w:r>`;
    const page = '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText>PAGE</w:instrText></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>';
    const lines = (from: number) => Array.from({ length: 30 }, (_, index) => p(run(`line ${from + index}`))).join('');
    const body = (join: string) => p(run('zero') + note(1) + endnote(1), `<w:sectPr>${properties(6000, 'upperRoman', 'pageBottom')}</w:sectPr>`)
      + lines(0) + p(run('one') + note(2) + endnote(2)) + join + run('two') + page + note(3) + endnote(3) + '</w:p>' + lines(30)
      + p(run('three') + note(4));
    const layoutOf = async (join: string) => {
      const { source } = await load(body(join), properties(8000, 'lowerLetter', 'beneathText', head));
      const services = createLayoutServices(source, { measureContext: measureContext() });
      retainRenderWorkerDocumentLayout(source, services, 0);
      return JSON.stringify(layoutVariantStoreOf(services)!.layoutFor(normalizeLayoutOptions(0, 0, false)).pages);
    };
    const deletedBreak = `<w:p><w:pPr>${MARK}<w:sectPr>${properties(4000, 'decimal', 'sectEnd')}</w:sectPr></w:pPr></w:p><w:p>`;
    const [final, written] = [await layoutOf(deletedBreak), await layoutOf('<w:p>')];
    expect(final).toBe(written);
  });

  it('places equations under the source keys of the final view', async () => {
    const { source, document } = await load(p(math('a'), MARK) + p(math('b') + run(' t'))
      + '<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:trPr><w:del w:id="9" w:author="A"/></w:trPr><w:tc>'
      + p(math('c')) + '</w:tc></w:tr></w:tbl>'
      // A display equation with a manual break has two drawings.
      + p(`<m:oMathPara xmlns:m="${M}">${math('d', '<m:r><m:rPr><m:brk/></m:rPr><m:t>+1</m:t></m:r>')}</m:oMathPara>`));
    const prepared = await prepareMathRuns(document, {
      loadMathJax: async () => {},
      mathMLToSvg: async (mathml: string) => ({
        svg: '<svg xmlns="http://www.w3.org/2000/svg"/>',
        widthEm: 1 + 'abcd'.indexOf(/[a-d](?=<)/.exec(mathml)![0]), ascentEm: 1, descentEm: 0,
      }),
    });
    const final = finalViewSourceOf(source)!;
    expect(final.mathOccurrences).toHaveLength(3);
    const view = read(source, {}, { mathResources: prepared.records, mathDrawables: prepared.drawables });
    expect(view(false).meta.pageCount).toBe(1);
    expect(view(true).meta.pageCount).toBe(1);
  });

  it.each([
    ['a deleted paragraph', p(deleted('gone'), MARK), '', [6, 6]],
    ['a paragraph with a deleted mark', p(run('kept '), MARK), '', [60, 6]],
    ['deleted text after its deleted mark', '', deleted('gone'), [6, 6]],
    ['kept text after its deleted mark', '', run(' kept'), [60, 6]],
  ])('opens a wide equation with a manual break joined with %s', async (_name, before, after, widths) => {
    const wide = math('a', '<m:r><m:rPr><m:brk/></m:rPr><m:t>+b</m:t></m:r>');
    const { source, document } = await load(before + (after ? p(wide, MARK) + p(after) : p(wide)));
    const prepared = await prepareMathRuns(document, {
      loadMathJax: async () => {},
      mathMLToSvg: async (mathml: string) => ({
        svg: '<svg xmlns="http://www.w3.org/2000/svg"/>', widthEm: mathml.includes('<mtable') ? 6 : 60, ascentEm: 1, descentEm: 0,
      }),
    });
    const services = createLayoutServices(source, {
      measureContext: measureContext(), mathResources: prepared.records, mathDrawables: prepared.drawables,
    });
    retainRenderWorkerDocumentLayout(source, services, 0);
    expect([false, true].map((showTrackedChanges) => {
      const found = new Set<number>();
      JSON.stringify(layoutVariantStoreOf(services)!.layoutFor(normalizeLayoutOptions(0, 0, showTrackedChanges)).pages, (_key, value) => {
        if (value?.kind === 'resource' && value.resourceKind === 'math') found.add(value.bounds.widthPt / 10);
        return value;
      });
      return [...found];
    })).toEqual(widths.map((width) => [width]));
  });

  it.each([
    ['more indented', '<w:ind w:left="4000"/>'],
    ['numbered', LIST.replace('</w:numPr>', '</w:numPr><w:ind w:left="4000" w:hanging="400"/>')],
  ])('breaks an equation that fits only before it is joined with a %s paragraph', async (_name, properties) => {
    const { source, document } = await load(
      p(math('a', '<m:r><m:rPr><m:brk/></m:rPr><m:t>+b</m:t></m:r>'), MARK) + p(deleted('gone'), properties));
    const prepared = await prepareMathRuns(document, {
      loadMathJax: async () => {},
      mathMLToSvg: async (mathml: string) => ({
        svg: '<svg xmlns="http://www.w3.org/2000/svg"/>', widthEm: mathml.includes('<mtable') ? 6 : 25, ascentEm: 1, descentEm: 0,
      }),
    });
    const services = createLayoutServices(source, {
      measureContext: measureContext(), mathResources: prepared.records, mathDrawables: prepared.drawables,
    });
    retainRenderWorkerDocumentLayout(source, services, 0);
    expect([false, true].map((showTrackedChanges) => /"resourceKind":"math".*?"widthPt":(\d+)/.exec(
      JSON.stringify(layoutVariantStoreOf(services)!.layoutFor(normalizeLayoutOptions(0, 0, showTrackedChanges)).pages))?.[1])).toEqual(['60', '250']);
  });

  it('sizes the equation behind an aligned tab, in the body, a cell and the header', async () => {
    const numbered = (alignment: string, mark = '') => p(
      `<w:r><w:tab/></w:r>${math('a')}<w:r><w:tab/></w:r>${run('(1)')}`,
      `<w:tabs><w:tab w:val="${alignment}" w:pos="3000"/><w:tab w:val="right" w:pos="6000"/></w:tabs>${mark}`);
    const { source, document } = await load(
      numbered('center') + numbered('right') + numbered('decimal', MARK) + numbered('left')
        + `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="7000"/></w:tblGrid><w:tr><w:tc>${numbered('center')}</w:tc></w:tr></w:tbl>${p('')}`,
      `<w:headerReference xmlns:r="${REL}" w:type="default" r:id="header"/>`, undefined, numbered('center'));
    const prepared = await prepareMathRuns(document, {
      loadMathJax: async () => {},
      mathMLToSvg: async () => ({
        svg: '<svg xmlns="http://www.w3.org/2000/svg"/>', widthEm: 3, ascentEm: 1, descentEm: 0,
      }),
    });
    const services = createLayoutServices(source, {
      measureContext: measureContext(), mathResources: prepared.records, mathDrawables: prepared.drawables,
    });
    retainRenderWorkerDocumentLayout(source, services, 0);
    const placed = (finalView: boolean) => {
      const { pages } = layoutVariantStoreOf(services)!.layoutFor(normalizeLayoutOptions(0, 0, !finalView));
      const found: { widthPt: number; xPt: number }[] = [];
      JSON.stringify(pages[0], (_key, value) => {
        if (value?.kind === 'resource' && value.resourceKind === 'math') found.push(value.bounds);
        return value;
      });
      return found;
    };
    for (const finalView of [false, true]) {
      const bounds = placed(finalView);
      expect(bounds.length).toBeGreaterThanOrEqual(6);
      const { widthPt } = bounds[0]!;
      expect(widthPt).toBeGreaterThan(0);
      expect(bounds.map((box) => box.widthPt)).toEqual(bounds.map(() => widthPt));
    }
  });

  it('resolves comment and revision anchors against the laid-out view', async () => {
    const { source, document } = await load(p(deleted('first'), MARK)
      + p(run('a ') + '<w:commentRangeStart w:id="7"/>' + run('commented')
        + '<w:commentRangeEnd w:id="7"/><w:r><w:commentReference w:id="7"/></w:r>')
      + p(deleted('last one'), MARK));
    const view = read(source, { comments: document.comments, revisions: document.revisions });
    const paths = (tracked: boolean) => {
      const { commentAnchorRanges, revisionAnchorRanges } = view(tracked).meta;
      return [
        commentAnchorRanges!.map((range) => JSON.stringify(range).match(/"path":\[(\d+)/)![1]),
        new Set(revisionAnchorRanges!.map((range) => JSON.stringify(range).match(/"path":\[(\d+)/)![1])),
      ];
    };
    for (const tracked of [false, true]) expect(paths(tracked)).toEqual([['1'], new Set(['0', '2'])]);
  });

  it('keeps a comment on its text around a break, deleted or not', async () => {
    const page = '<w:r><w:br w:type="page"/></w:r>';
    const [start, end] = ['<w:commentRangeStart w:id="7"/>', '<w:commentRangeEnd w:id="7"/><w:r><w:commentReference w:id="7"/></w:r>'];
    for (const stop of [page, `<w:del w:id="1" w:author="A">${page}</w:del>`, '<w:r><w:br w:type="column"/></w:r>', '<w:r><w:lastRenderedPageBreak/></w:r>']) {
      for (const [content, expected] of [
        [run('a') + start + run('x') + end + stop + run('z'), 'x'],
        [run('a') + stop + run('b') + start + run('x') + end + run('z'), 'x'],
        [run('a') + start + run('x') + stop + run('y') + end + run('z'), 'xy'],
      ] as const) {
        const { source, document } = await load(p(content));
        const services = createLayoutServices(source, { measureContext: measureContext() });
        const retained = retainRenderWorkerDocumentLayout(source, services, 0);
        for (const showTrackedChanges of [false, true]) {
          const { pageCount, commentAnchorRanges } = renderWorkerLayoutMeta(
            retained, { comments: document.comments!, revisions: document.revisions ?? [] }, 0, showTrackedChanges);
          const runs = Array.from({ length: pageCount }, (_, at) => textRunsForSelectedPage(
            services, at, { currentDate: 0, defaultCurrentDateMs: 0, showTrackedChanges })).flat();
          expect(commentAnchorRanges!.flatMap((range) => resolveCommentAnchorRuns(range, runs)).map(({ text }) => text).join('')).toBe(expected);
        }
      }
    }
  });

  it('names every location by the document as written', async () => {
    const cell = (content: string) => `<w:tc>${content}</w:tc>`;
    const row = (content: string, properties = '') => `<w:tr><w:trPr>${properties}</w:trPr>${content}</w:tr>`;
    const DELETED_ROW = '<w:del w:id="9" w:author="A"/>';
    const box = (content: string) => `<w:r><w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"><wp:extent cx="900000" cy="400000"/><wp:docPr id="1" name="b"/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:cNvSpPr txBox="1"/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="900000" cy="400000"/></a:xfrm><a:prstGeom prst="rect"/></wps:spPr><wps:txbx><w:txbxContent>${content}</w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`;
    const { source, document } = await load(
      p(deleted('gone') + run('Alpha '), MARK)
      + p(deleted('out') + run('Beta ') + deleted('cut') + '<w:commentRangeStart w:id="7"/>' + run('Gamma')
        + '<w:commentRangeEnd w:id="7"/><w:r><w:commentReference w:id="7"/></w:r>')
      + `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>${
        row(cell(p(run('same')) + p(run('one'))) + cell(p(run('two'))))
        + row(cell(p(run('dropped'))) + cell(p(deleted('same'), MARK)), DELETED_ROW)
        + row(cell(p(run('in '), MARK) + p(run('cell'))) + cell(p(run('last'))))}</w:tbl>`
      + p(run('Sec'), MARK) + p(run('tion'), `<w:sectPr><w:headerReference xmlns:r="${REL}" w:type="default" r:id="header"/><w:type w:val="continuous"/></w:sectPr>`)
      + p(run('Chapter '), MARK) + p(run('One'), '<w:pStyle w:val="H1"/>')
      + p(run('Host '), MARK) + p(box(p(run('In '), MARK) + p(run('box'))))
      + p('<w:r><w:rPr><w:effect w:val="shimmer"/></w:rPr><w:t>end</w:t></w:r>'),
    );
    const services = createLayoutServices(source, { measureContext: measureContext() });
    const retained = retainRenderWorkerDocumentLayout(source, services, 0);
    const [final, markup] = [false, true].map((showTrackedChanges) => {
      const view = { showTrackedChanges, defaultCurrentDateMs: 0, currentDate: 0 };
      const { pageCount, commentAnchorRanges, revisionAnchorRanges, diagnostics } = renderWorkerLayoutMeta(
        retained, { comments: document.comments!, revisions: document.revisions! }, 0, showTrackedChanges);
      const pages = Array.from({ length: pageCount }, (_, page) => page);
      const runs = pages.flatMap((page) => textRunsForSelectedPage(services, page, view));
      return {
        runs,
        locations: {
          commented: commentAnchorRanges!.map((range) => resolveCommentAnchorRuns(range, runs).map((item) => item.text)),
          // The run that stands in for a deletion is the view's own.
          revisions: revisionAnchorRanges!.map(({ geometryFallback: _, ...range }) => range),
          outline: documentOutlineForView(services, view).map(({ text: _, ...entry }) => entry),
          elements: pages.flatMap((page) => collectSelectedDocxElementContexts(services, page, view).map((element) => element.source)),
          diagnostics,
        },
      };
    });
    type Block = { runs: { text?: string }[]; rows: { cells: { content: Block[] }[] }[] };
    const texts = final!.runs.map(({ source: at, sourceRunIndex, text }) => {
      let paragraph = source.blocks.resolve(at!) as unknown as Block;
      if (at!.story === 'body') {
        // The body's paths address the public model.
        const [first, ...cells] = at!.path;
        paragraph = document.body[first!] as unknown as Block;
        for (let step = 0; step < cells.length; step += 3) {
          paragraph = paragraph.rows[cells[step]!]!.cells[cells[step + 1]!]!.content[cells[step + 2]!]!;
        }
      }
      expect(paragraph.runs[sourceRunIndex!]!.text ?? '').toContain(text);
      return text;
    });
    expect(texts.join('|')).toBe(
      'Head|line|Alpha |Beta |Gamma|same|one|two|in |cell|last|Sec|tion|Head|line|Chapter |One|Host |In |box||end');
    expect(final!.locations).toEqual(markup!.locations);
    expect(final!.locations).toMatchObject({
      commented: [['Gamma']],
      outline: [{ source: { path: [7] } }],
      elements: [{ path: [9, 0] }],
      diagnostics: [{ source: { path: [10] } }],
    });
  });

  it('keeps every other place beside a run that only one view has', async () => {
    const { source, document } = await load(p('', MARK) + Array.from({ length: 12 }, (_, index) => p(`<w:r><w:tab/><w:t>H${index}</w:t></w:r>`, '<w:pStyle w:val="H1"/>')
        + p(index === 7 ? `<w:commentRangeStart w:id="7"/>${run('target')}<w:commentRangeEnd w:id="7"/><w:r><w:commentReference w:id="7"/></w:r>` : run(`body ${index}`))).join('')
      // Before the deleted break the markup view drops the tab, the final view does not.
      + p('<w:r><w:tab/></w:r><w:del w:id="1" w:author="A"><w:r><w:br w:type="page"/></w:r></w:del>', '<w:pStyle w:val="H1"/>'));
    const services = createLayoutServices(source, { measureContext: measureContext() });
    const retained = retainRenderWorkerDocumentLayout(source, services, 0);
    const view = { currentDate: 0, defaultCurrentDateMs: 0, showTrackedChanges: false };
    const { pageCount, commentAnchorRanges } = renderWorkerLayoutMeta(
      retained, { comments: document.comments!, revisions: document.revisions! }, 0, false);
    const runs = Array.from({ length: pageCount }, (_, page) => page)
      .flatMap((page) => textRunsForSelectedPage(services, page, view));
    const textAt = (path: readonly number[]) => {
      const block = document.body[path[0]!]!;
      return block.type === 'paragraph' ? block.runs.map((item) => (item.type === 'text' ? item.text : '')).join('').trim() : '';
    };
    expect(commentAnchorRanges!.map((range) => resolveCommentAnchorRuns(range, runs).map(({ text }) => text))).toEqual([['target']]);
    expect(documentOutlineForView(services, view).map(({ text, source: { path } }) => [text.trim(), textAt(path)]))
      .toEqual(Array.from({ length: 12 }, (_, index) => [`H${index}`, `H${index}`]));
  });

  /** Of every text run of the final view, `text@path/run` in the document. */
  async function placesOf(body: string) {
    const { source, document } = await load(body);
    const services = createLayoutServices(source, { measureContext: measureContext() });
    const retained = retainRenderWorkerDocumentLayout(source, services, 0);
    const { pageCount, commentAnchorRanges } = renderWorkerLayoutMeta(
      retained, { comments: document.comments ?? [], revisions: document.revisions ?? [] }, 0, false);
    const pages = Array.from({ length: pageCount }, (_, at) => textRunsForSelectedPage(
      services, at, { currentDate: 0, defaultCurrentDateMs: 0, showTrackedChanges: false }));
    const runs = pages.flat();
    return {
      document,
      runs,
      commentPages: commentAnchorRanges!.flatMap((range) => pages.flatMap((page, at) => (resolveCommentAnchorRuns(range, page).length > 0 ? [at] : []))),
      places: runs.map(({ text, source: at, sourceRunIndex }) => `${text}@${at?.storyInstance}:${at?.path.join('.')}/${sourceRunIndex}`),
      commented: commentAnchorRanges!.map((range) => resolveCommentAnchorRuns(range, runs).map(({ text }) => text).join('')),
    };
  }
  const commented = (content: string) =>
    `<w:commentRangeStart w:id="7"/>${content}<w:commentRangeEnd w:id="7"/><w:r><w:commentReference w:id="7"/></w:r>`;

  const SEPARATOR = '<w:rPr><w:specVanish/></w:rPr>';
  const PAGE_BREAK = '<w:r><w:br w:type="page"/></w:r>';
  const anchored = (text: string) => `<w:r><w:drawing><wp:anchor xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" simplePos="0" relativeHeight="1" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1" distT="0" distB="0" distL="0" distR="0"><wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="margin"><wp:posOffset>0</wp:posOffset></wp:positionH><wp:positionV relativeFrom="margin"><wp:posOffset>900000</wp:posOffset></wp:positionV><wp:extent cx="900000" cy="400000"/><wp:wrapNone/><wp:docPr id="1" name="b"/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:cNvSpPr txBox="1"/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="900000" cy="400000"/></a:xfrm><a:prstGeom prst="rect"/></wps:spPr><wps:txbx><w:txbxContent>${p(run(text))}</w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>`;

  it('locates the text behind a style separator, a break after it and a box in it', async () => {
    const line = (rest: string) => placesOf(p(run('Pre '), MARK) + p(run('Head'), SEPARATOR) + p(run('text') + rest));
    for (const [stop, page] of [[PAGE_BREAK, 1], [`<w:del w:id="1" w:author="A">${PAGE_BREAK}</w:del>`, 0]] as const) {
      const { places, commented: text, commentPages } = await line(stop + commented(run('Name')));
      expect([text, commentPages]).toEqual([['Name'], [page]]);
      expect(places).toEqual(['Pre @body:0/0', 'Head@body:1/0', 'text@body:1/1', 'Name@body:3/0']);
    }
    expect((await line(anchored('box'))).places).toEqual(['Pre @body:0/0', 'Head@body:1/0', 'text@body:1/1', 'box@body:body:1.3:0/0']);
    // A heading without runs of its own after a deleted mark.
    const { places } = await placesOf(p(run('Head'), MARK) + p('', SEPARATOR) + p(run('text')));
    expect(places).toEqual(['Head@body:0/0', 'text@body:1/0']);
  });

  it('locates a box that stays on the page of the last break of its paragraph', async () => {
    const { places } = await placesOf(p(deleted('gone'), MARK) + p(run('first')) + p(run('text') + PAGE_BREAK + anchored('box')));
    expect(places).toEqual(['first@body:1/0', 'text@body:2/0', 'box@body:body:2.2:0/0']);
  });

  it('locates the text that a deleted mark joins into one run by the part that is shown', async () => {
    const { places } = await placesOf(p(run('ABC'), MARK)
      + p(`<w:r><w:noBreakHyphen/><w:t>123</w:t></w:r><w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve"> next</w:t></w:r>`));
    expect(places[0]).toMatch(/^ABC.*@body:0\/0$/);
    expect(places.at(-1)).toBe('next@body:1/1');
  });

  it('locates each part of a joined run on every page that it goes on to', async () => {
    const words = (letter: string) => `${letter.repeat(5)} `.repeat(500);
    const { runs } = await placesOf(p(run(words('a')), MARK) + p(`<w:r><w:noBreakHyphen/><w:t>${words('b')}</w:t></w:r>`));
    const paragraphsOf = (letter: string, other: string) => [...new Set(runs
      .filter(({ text }) => text.includes(letter) && !text.includes(other)).map(({ source: at }) => at!.path[0]))];
    expect([paragraphsOf('a', 'b'), paragraphsOf('b', 'a')]).toEqual([[0], [1]]);
  });

  it('names the row that stays, not an equal one that is deleted', async () => {
    const row = (properties = '') => `<w:tr><w:trPr>${properties}</w:trPr><w:tc>${p(run('Yes'))}</w:tc></w:tr>`;
    const gone = row('<w:del w:id="9" w:author="A"/>');
    const table = (rows: string) => `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid>${rows}</w:tbl>${p('')}`;
    expect((await placesOf(table(row() + gone))).places).toEqual(['Yes@body:0.0.0.0/0']);
    expect((await placesOf(table(gone + row() + gone))).places).toEqual(['Yes@body:0.1.0.0/0']);
  });

  it('keeps a comment on its word beside an object, and off the tab before a deleted break', async () => {
    const chart = '<w:r><w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"><wp:extent cx="900000" cy="400000"/><wp:docPr id="1" name="c"/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="none"/></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>';
    const beside = await placesOf(p(run('Before '), MARK) + p(chart + commented(run('Name')) + run('Next')));
    expect(beside.commented).toEqual(['Name']);
    const [name, next] = ['Name', 'Next'].map((text) => {
      const { source, sourceRunIndex } = beside.runs.find((item) => item.text === text)!;
      const block = beside.document.body[source!.path[0]!]!;
      return block.type === 'paragraph' ? (block.runs[sourceRunIndex!] as { text?: string }).text : undefined;
    });
    expect([name, next]).toEqual(['Name', 'Next']);
    const tab = await placesOf(p('<w:r><w:tab/></w:r><w:del w:id="1" w:author="A"><w:r><w:br w:type="page"/></w:r></w:del>'
      + commented(run('Name'))));
    expect(tab.commented).toEqual(['Name']);
    // The markup view drops the tab: it has a paragraph and no run.
    expect(tab.runs.filter((item) => item.inlineContent).map((item) => item.sourceRunIndex)).toEqual([undefined]);
  });

  it('locates the text after a tab of a joined run', async () => {
    const words = (text: string) => `<w:t>${text}</w:t>`;
    const tab = '<w:tab/>';
    const hyphen = '<w:noBreakHyphen/>';
    for (const [first, next] of [
      [words('Item') + tab, hyphen + words('Next')],
      [tab, hyphen + words('Next')],
      [tab + words('Item') + tab + tab, hyphen + tab + words('Next')],
      [hyphen + words('Item') + tab, hyphen + words('Next') + tab + words('Next')],
    ] as const) {
      const { runs } = await placesOf(p(`<w:r>${first}</w:r>`, MARK) + p(`<w:r>${next}</w:r>`));
      const placesOfText = (text: string) => runs.filter((item) => item.text.includes(text)).map(({ source: at }) => at!.path[0]);
      expect(new Set([...placesOfText('Item'), 0])).toEqual(new Set([0]));
      expect(new Set(placesOfText('Next'))).toEqual(new Set([1]));
      const tabs = (xml: string) => xml.split(tab).length - 1;
      expect(runs.filter(({ inlineContent }) => inlineContent === 'tab').map(({ source: at }) => at!.path[0]))
        .toEqual([...Array(tabs(first)).fill(0), ...Array(tabs(next)).fill(1)]);
    }
  });

  it('opens with a marker between the blocks of a text box', async () => {
    const box = (content: string) => `<w:r><w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"><wp:extent cx="1900000" cy="900000"/><wp:docPr id="1" name="b"/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:cNvSpPr/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1900000" cy="900000"/></a:xfrm><a:prstGeom prst="rect"/></wps:spPr><wps:txbx><w:txbxContent>${content}</w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`;
    const cell = (content: string) => `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc>${content}</w:tc></w:tr></w:tbl>`;
    const joined = p(run('a'), MARK) + p(run('b'));
    const markers = ['bookmarkStart w:id="9" w:name="n"', 'bookmarkEnd w:id="9"', 'commentRangeStart w:id="8"',
      'proofErr w:type="spellStart"', 'moveFromRangeEnd w:id="4"', 'moveToRangeEnd w:id="4"', 'permEnd w:id="3"'];
    for (const name of markers) {
      const marker = `<w:${name}/>`;
      const between = p(run('g')) + marker + p(run('kept'));
      for (const [body, notes, story] of [
        [joined + p(box(between)), undefined, 'body:body:2.0'],
        [joined + p(box(marker)), undefined, 'body:body:2.0'],
        [joined + p(box(p(box(between)))), undefined, 'textbox:body:body:2.0:0.0'],
        [joined + cell(p(box(between))), undefined, 'body:body:2.0.0.0.0'],
        [joined + p(note(1)), [p(box(between))], 'footnote:1:0.0'],
      ] as const) {
        const { source } = await load(body, '', notes);
        const view = read(source);
        const located = (markup: boolean) => view(markup).meta.diagnostics!.filter(({ message }) => message.includes('text-box block'));
        expect(located(false).map(({ source: at }) => at?.storyInstance)).toEqual([story]);
        expect(located(false)).toEqual(located(true));
      }
      // A box with blocks of its own counts its content anew: no place.
      const own = read((await load(p(box(p(run('g'), MARK) + marker + p(run('kept')))))).source)(false);
      expect(own.text).toContain('gkept');
      expect(own.meta.diagnostics!.filter(({ message }) => message.includes('text-box block')).map(({ source: at }) => at)).toEqual([undefined]);
      // Markers of the other stories are no content of theirs.
      for (const story of [cell(between), between]) {
        const { source } = await load(joined + p(note(1)) + story, '', [between]);
        expect(read(source)(false).text).toContain('kept');
      }
    }
  }, 20_000);

  it.each([['', (index: number) => run(`w${index} `)], [' that start with a hyphen', (index: number) =>
    `<w:r><w:noBreakHyphen/><w:t xml:space="preserve">w${index} </w:t></w:r>`],
  ] as const)('looks each paragraph up once, however many%s are joined', async (_name, word) => {
    const work = async (count: number) => {
      const { source } = await load(Array.from({ length: count }, (_, index) => p(word(index), MARK)).join('') + p(run('end')));
      const final = finalViewSourceOf(source)!;
      const { paragraphs } = finalViewPlacesOf(final)!.stories[0] as unknown as { paragraphs: { 2: unknown[] }[] };
      let reads = 0;
      // Every span that a lookup looks at.
      paragraphs[0]![2] = new Proxy(paragraphs[0]![2], {
        get: (target, name, receiver) => {
          if (typeof name === 'string' && /^\d+$/.test(name)) reads += 1;
          return Reflect.get(target, name, receiver);
        },
      });
      const services = createLayoutServices(source, { measureContext: measureContext() });
      retainRenderWorkerDocumentLayout(source, services, 0);
      const layout = layoutVariantStoreOf(services)!.layoutFor(normalizeLayoutOptions(0, 0, false));
      const index = reviewProjectionIndexForDocument(layout);
      return { reads, pages: [...index.sourcePages.values()].reduce((sum, own) => sum + own.length, 0) };
    };
    const [small, large] = [await work(100), await work(800)];
    expect(large.reads).toBeLessThan(small.reads * 8 * 2);
    // Each joined paragraph is on the page of its own text, not on all.
    expect(large.pages).toBeLessThan(801 * 1.1);
  });

  it('reads each page once for the start of the runs that go on to later pages', async () => {
    const reads = async (words: number) => {
      const { source } = await load(p(run('A'), MARK) + p(`<w:r><w:noBreakHyphen/><w:t xml:space="preserve">${'word '.repeat(words)}</w:t></w:r>`));
      const services = createLayoutServices(source, { measureContext: measureContext() });
      retainRenderWorkerDocumentLayout(source, services, 0);
      const layout = layoutVariantStoreOf(services)!.layoutFor(normalizeLayoutOptions(0, 0, false));
      let count = 0;
      const counted = { ...layout, pages: new Proxy(layout.pages, {
        get: (target, name) => {
          if (typeof name === 'string' && /^\d+$/.test(name)) count += 1;
          return Reflect.get(target, name);
        },
      }) };
      markFinalViewLayout(counted, finalViewSourceOf(source)!);
      for (let page = layout.pages.length - 1; page >= 0; page -= 1) textRunGeometryForPage(counted, page);
      return { count, pages: layout.pages.length };
    };
    const [small, large] = [await reads(1500), await reads(4000)];
    expect(small.pages).toBeGreaterThan(2);
    expect(large.count / large.pages).toBeLessThanOrEqual((small.count / small.pages) * 1.5);
  }, 20_000);

  it('names the shapes that notes give up to the body', async () => {
    const box = (...texts: string[]) => `<w:r><w:pict><v:shape xmlns:v="urn:schemas-microsoft-com:vml" style="position:absolute;margin-left:20pt;margin-top:0;width:90pt;height:60pt;mso-position-horizontal-relative:text;mso-position-vertical-relative:text"><v:textbox><w:txbxContent>${texts.map((text) => p(run(text))).join('')}</w:txbxContent></v:textbox></v:shape></w:pict></w:r>`;
    const row = (content: string, properties = '') => `<w:tr><w:trPr>${properties}</w:trPr><w:tc>${content}</w:tc></w:tr>`;
    const table = (...rows: string[]) => `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid>${rows.join('')}</w:tbl>`;
    const removed = '<w:del w:id="9" w:author="A"/>';
    const two = box('two', 'more');
    for (const [body, footnotes] of [
      // A note whose reference goes with its row.
      [table(row(p(note(1)), removed), row(p(note(2)))) + p(run('end')), [p(box('one')), p(two)]],
      // A shape that goes with a row of its note.
      [p(note(1)) + p(run('end')), [table(row(p(box('one')), removed), row(p(two))) + p(run('note'))]],
      // Neither: only a mark is deleted, before the shape and elsewhere.
      [p(run('a'), MARK) + p(note(1) + note(2)), [p(run('b'), MARK) + p(box('one')), p(two)]],
    ] as const) {
      const { source, document } = await load(body, '', footnotes);
      const final = finalViewSourceOf(source)!;
      const locations = authoredLocationsOf(final)!;
      // The runs of the paragraph that the public model has after its body.
      const host = (document as unknown as { body: { runs: { textBoxContent?: { runs: { text: string }[] }[] }[] }[] }).body.at(-1)!;
      const texts = final.blocks.sources.filter(({ story }) => story === 'textbox').map((at) => {
        const block = final.blocks.resolve(at) as unknown as { runs: { text: string }[] };
        const place = locations.locate(at, 0)!;
        const own = /^body:body:(\d+)\.(\d+)$/.exec(place.source.storyInstance)!;
        expect(Number(own[1])).toBe(document.body.length - 1);
        expect(host.runs[Number(own[2])]!.textBoxContent![place.source.path[0]!]!.runs[place.runIndex!]!.text).toBe(block.runs[0]!.text);
        return block.runs[0]!.text;
      });
      expect(texts.slice(-2)).toEqual(['two', 'more']);
      expect(read(source)(false).text).toContain('two');
    }
  });

  it.each([['a text of its own', true], ['the same text', false]])(
    'locates every run of generated documents, each with %s, by its colour', async (_name, unique) => {
      // Every run has a colour of its own, which no location reads: the run
      // that a location names in the public model must have it. Colours keep
      // runs apart, so the runs that the parser joins have none and are told by
      // their letters where texts are unique.
      let seed = 7;
      const below = (limit: number) => {
        seed = (Math.imul(seed, 1103515245) + 12345) >>> 0;
        return Math.floor((seed / 2 ** 32) * limit);
      };
      const pick = <T,>(items: readonly T[]) => items[below(items.length)]!;
      const several = (limit: number, make: () => string) => Array.from({ length: below(limit) }, make).join('');
      let name = 0;
      const next = () => (name += 1);
      const colored = (content: string) => `<w:r><w:rPr><w:color w:val="${next().toString(16).padStart(6, '0').toUpperCase()}"/></w:rPr>${content}</w:r>`;
      const removed = (content: string) => `<w:del w:id="5" w:author="A">${colored(content)}</w:del>`;
      const word = () => (unique ? `t${name}t` : 'x');
      const text = () => `<w:t>${word()}</w:t>`;
      const box = (content: string) => `<w:r><w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"><wp:extent cx="900000" cy="400000"/><wp:docPr id="1" name="b"/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:cNvSpPr txBox="1"/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="900000" cy="400000"/></a:xfrm><a:prstGeom prst="rect"/></wps:spPr><wps:txbx><w:txbxContent>${content}</w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`;
      const plain = () => (unique ? `p${next()}p` : 'y');
      // The parser joins such a run to a plain one before it.
      const joining = () => `<w:r><w:noBreakHyphen/><w:t>${plain()}</w:t></w:r>`;
      const kinds: (() => string)[] = [
        () => colored(text()), () => colored(text()), () => colored(`<w:tab/>${text()}`),
        () => `<w:ins w:id="6" w:author="B">${colored(text())}</w:ins>`,
        () => run(plain()), () => run(plain()), joining, joining,
        () => colored('<w:tab/>'), () => colored('<w:br/>'), () => math('m'), () => note(1 + below(6)),
        () => colored('<w:br w:type="page"/>'), () => colored('<w:br w:type="column"/>'),
        () => removed('<w:br w:type="page"/>'), () => removed('<w:br w:type="column"/>'),
        () => removed('<w:delText>gone</w:delText>'), () => removed('<w:tab/>'),
        () => box(paragraph(false, 0) + paragraph(false, 0)),
      ];
      const head = () => `<w:headerReference xmlns:r="${REL}" w:type="default" r:id="header"/>`;
      const section = () => `<w:sectPr>${pick(['', head()])}<w:pgSz w:w="8000" w:h="8000"/></w:sectPr>`;
      let commentOpen = false;
      const paragraph = (top: boolean, depth: number): string => {
        const comment = top && !commentOpen && below(4) === 0;
        commentOpen ||= comment;
        const content = several(6, () => pick(depth > 0 ? kinds : kinds.slice(0, -1))());
        return p(comment ? content + commented(colored(text())) + colored(text()) : content,
          pick(['', '', LIST, '<w:pageBreakBefore/>']) + pick(['', '', MARK]) + (top && below(8) === 0 ? section() : ''));
      };
      const row = (depth: number): string => (below(3) === 0
        ? `<w:tr><w:trPr><w:del w:id="9" w:author="A"/></w:trPr><w:tc>${p(removed(pick(['<w:delText>gone</w:delText>', '<w:delText>x</w:delText>'])), MARK)}</w:tc></w:tr>`
        : `<w:tr>${`<w:tc>${paragraph(false, 1)}${depth > 0 && below(4) === 0 ? table(depth - 1) : ''}${paragraph(false, 1)}</w:tc>`}<w:tc>${paragraph(false, 1)}</w:tc></w:tr>`);
      const table = (depth: number): string =>
        `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>${row(depth)}${row(depth)}${row(depth)}</w:tbl>`;
      const block = () => (below(7) === 0 ? table(1)
        // A section deleted as a whole.
        : below(12) === 0 ? p(removed('<w:delText>gone</w:delText>'), MARK + section()) : paragraph(true, 1));

      type Run = { type: string; text?: string; color?: string; textBoxContent?: Block[]; noteRef?: unknown; revision?: { kind: string } };
      type Block = { type: string; runs: Run[]; rows: { cells: { content: Block[] }[] }[]; body: Block[]; headers?: { default?: { body: Block[] } } };
      const counts = { runs: 0, joined: 0, boxes: 0, headers: 0, comments: 0 };
      for (let number = 0; number < 60; number += 1) {
        commentOpen = false;
        const body = Array.from({ length: 2 + below(12) }, block).join('') + p(colored(text()));
        const { source, document } = await load(body);
        const final = finalViewSourceOf(source);
        if (!final) continue;
        // The public model by a location, read on its own.
        const model = document as unknown as Block & Record<'footnotes' | 'endnotes', { id: string; content: Block[] }[]>;
        const storyBlocks = (story: string, instance: string): Block[] => {
          if (story === 'body') return model.body;
          if (story === 'footnote') return model.footnotes.find(({ id }) => id === instance)!.content;
          if (story === 'endnote') return model.endnotes.find(({ id }) => id === instance)!.content;
          if (story === 'header') {
            const section = /^section:(\d+):default$/.exec(instance);
            return (section ? model.body[Number(section[1])]! : model).headers!.default!.body;
          }
          const [, host, at, path] = /^(\w+):(.*):([\d.]+)$/.exec(instance)!;
          const steps = path!.split('.').map(Number);
          return runsAt(host!, at!, steps.slice(0, -1))[steps.at(-1)!]!.textBoxContent!;
        };
        const runsAt = (story: string, instance: string, path: readonly number[]): Run[] => {
          let blocks = storyBlocks(story, instance);
          for (let step = 0; step < path.length - 1; step += 3) {
            blocks = blocks[path[step]!]!.rows[path[step + 1]!]!.cells[path[step + 2]!]!.content;
          }
          return blocks[path.at(-1)!]!.runs;
        };
        const locations = authoredLocationsOf(final)!;
        for (const at of final.blocks.sources) {
          const shownBlock = final.blocks.resolve(at);
          if (shownBlock.type !== 'paragraph') continue;
          // The separators above the notes are no part of the public model.
          if (/note$/.test(at.story) && !/^\d+$/.test(at.storyInstance)) continue;
          (shownBlock.runs as unknown as Run[]).forEach((shown, index) => {
            if (shown.type !== 'text' || shown.revision?.kind === 'deletion') return;
            const place = locations.locate(at, index);
            const authored = () => runsAt(place!.source.story, place!.source.storyInstance, place!.source.path)[place!.runIndex!]!;
            if (shown.color) {
              // A blank run beside a break may be in this view alone.
              if (!shown.text!.trim() && place?.runIndex === undefined) return;
              expect(authored()).toMatchObject({ text: shown.text, color: shown.color });
              counts.runs += 1;
              if (at.story === 'textbox') counts.boxes += 1;
              if (at.storyInstance.startsWith('section:')) counts.headers += 1;
            } else if (unique) {
              // Joined runs: the token at each offset is in the run named.
              for (const token of shown.text!.matchAll(/p\d+p/g)) {
                const part = locations.locate(at, index, token.index)!;
                expect(runsAt(part.source.story, part.source.storyInstance, part.source.path)[part.runIndex!]!.text).toContain(token[0]);
                if (token.index > 0) counts.joined += 1;
              }
            }
          });
        }
        if (!commentOpen) continue;
        const services = createLayoutServices(source, { measureContext: measureContext() });
        const retained = retainRenderWorkerDocumentLayout(source, services, 0);
        const { pageCount, commentAnchorRanges } = renderWorkerLayoutMeta(retained, { comments: document.comments!, revisions: [] }, 0, false);
        const runs = Array.from({ length: pageCount }, (_, page) => textRunsForSelectedPage(
          services, page, { currentDate: 0, defaultCurrentDateMs: 0, showTrackedChanges: false })).flat();
        const color = /<w:commentRangeStart w:id="7"\/><w:r><w:rPr><w:color w:val="(\w+)"/.exec(body)![1]!;
        const highlighted = commentAnchorRanges!.flatMap((range) => resolveCommentAnchorRuns(range, runs));
        expect(highlighted.length).toBeGreaterThan(0);
        for (const { source: at, sourceRunIndex } of highlighted) {
          expect(runsAt(at!.story, at!.storyInstance, at!.path)[sourceRunIndex!]!.color?.toUpperCase()).toBe(color);
        }
        counts.comments += 1;
      }
      expect(counts.runs).toBeGreaterThan(1000);
      expect(counts.boxes).toBeGreaterThan(50);
      expect(counts.comments).toBeGreaterThan(20);
      if (unique) expect(counts.joined).toBeGreaterThan(20);
    }, 20_000);

  it('names the header of the section before a deleted one', async () => {
    const section = `<w:sectPr><w:headerReference xmlns:r="${REL}" w:type="default" r:id="header"/></w:sectPr>`;
    const { source } = await load(p(run('one'), section) + p(deleted('gone'), MARK + section) + p(run('end')));
    const services = createLayoutServices(source, { measureContext: measureContext() });
    retainRenderWorkerDocumentLayout(source, services, 0);
    for (const showTrackedChanges of [false, true]) {
      const [head] = textRunsForSelectedPage(services, 0, { currentDate: 0, defaultCurrentDateMs: 0, showTrackedChanges });
      expect(head).toMatchObject({ text: 'Head', source: { storyInstance: 'section:1:default', path: [0] } });
    }
  });

  it('resolves the anchors of a page published before the end against its view', async () => {
    const { source, document } = await load(p(deleted('first'), MARK)
      + p('<w:commentRangeStart w:id="7"/>' + run('commented')
        + '<w:commentRangeEnd w:id="7"/><w:r><w:commentReference w:id="7"/></w:r>')
      + Array.from({ length: 200 }, (_, index) => p(run(`line ${index}`))).join(''));
    const services = createLayoutServices(source, { measureContext: measureContext() });
    const retained = retainRenderWorkerDocumentLayout(source, services, 0);
    const published: string[] = [];
    await paginateRenderWorkerDocumentProgressively(retained, source, {
      progress: () => {},
      publish: ({ commentAnchorRanges }) => { published.push(JSON.stringify(commentAnchorRanges)); },
    }, normalizeLayoutOptions(0, 0, false), undefined, { comments: document.comments!, revisions: [] });
    expect(published.length).toBeGreaterThan(0);
    for (const ranges of published) expect(ranges).toContain('"path":[1');
  });

  it('prepares the face that a joined run takes from the next paragraph', async () => {
    const style = (name: string) => `<w:pStyle w:val="${name}"/>`;
    const bold = '<w:r><w:rPr><w:b/></w:rPr><w:t>bold</w:t></w:r>';
    const { source, document } = await load(p(run('same'), style('Body')) + p(bold, style('Body') + MARK) + p(run('head'), style('Head')));
    const usages = [...docxRenderedTextUsages(document, 'font-demand')];
    expect(usages.some((usage) => usage.bold && usage.text === 'bold' && usage.fontFamilies.includes('HeadFont'))).toBe(true);
    expect(usages.filter((usage) => usage.text === 'same')).toHaveLength(1);
    expect(nativeRouteLineRequests(source, document)
      .some((request) => request.weight === 700 && request.familyList.includes('HeadFont'))).toBe(true);
  });

  it('survives the worker fallback and the layout-only session', async () => {
    const body = p(run('a'), MARK) + p(run('b'));
    const models = await materializeDocumentPullOwnedModelsSession(
      session(new DocxArchive(docx(body))), IDENTITY,
    );
    const fallback = await materializeDocumentPullAdapterSession(
      session(new MaterializedDocumentCursorArchive(models.document, models.finalView)), IDENTITY,
    );
    const layoutOnly = await materializeDocumentPullLayoutSession(
      session(new DocxArchive(docx(body))), IDENTITY,
    );
    for (const source of [fallback.source, layoutOnly]) {
      const view = read(source);
      expect(view(false).text).toBe('ab');
      expect(view(false).meta.pageCount).toBe(1);
      expect(finalViewSourceOf(source)!.blocks.body).toHaveLength(1);
      expect(source.blocks.body).toHaveLength(2);
    }
  });

  it('shares the content of the blocks that no deletion changes', async () => {
    const cells = `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc>${p(run('cell'))}</w:tc></w:tr></w:tbl>`;
    const spaced = '<w:spacing w:before="0" w:beforeAutospacing="1" w:after="0" w:afterAutospacing="1"/>';
    const body = p(run('text')) + cells + p(math('x')) + p(run('one'), LIST) + p(run('auto'), LIST + spaced)
      + p(run('a'), MARK) + p(run('b')) + cells + p(run('auto'), spaced) + p(run('end'));
    const models = () => materializeDocumentPullOwnedModelsSession(session(new DocxArchive(docx(body))), IDENTITY);
    const [sent, whole] = [await models(), await models()];
    expect(sent.finalView!.blocks.map((blocks) => 'body' in blocks ? blocks.body.length : [blocks.start, blocks.count]))
      .toEqual([[0, 5], 1, [7, 3]]);
    const blocks = whole.finalView!.blocks.map((item) => 'body' in item ? item
      : { body: structuredClone(whole.document.body.slice(item.start, item.start + item.count)) });
    const { source } = layoutSourceModelAdapterFromOwnedModel(
      sent.document, sent.ownedLayoutDocument, undefined, sent.finalView);
    const apart = layoutSourceModelAdapterFromOwnedModel(
      whole.document, whole.ownedLayoutDocument, undefined, { document: whole.finalView!.document, blocks });
    const final = finalViewSourceOf(source)!;
    expect(final.blocks.body).toEqual(finalViewSourceOf(apart.source)!.blocks.body);
    const paragraph = (store: LayoutSourceStore, path: number[]) =>
      store.blocks.resolve({ story: 'body', storyInstance: 'body', path }) as { runs?: unknown };
    for (const [here, there] of [[[0], [0]], [[6, 0, 0, 0], [7, 0, 0, 0]], [[8], [9]]] as const) {
      expect(paragraph(final, [...here]).runs).toBe(paragraph(source, [...there]).runs);
      // Layout keeps facts about a paragraph's neighbours by its identity.
      expect(paragraph(final, [...here])).not.toBe(paragraph(source, [...there]));
    }
  });

  it('refuses a reference to blocks that the markup view does not have', async () => {
    const models = await materializeDocumentPullOwnedModelsSession(
      session(new DocxArchive(docx(p(run('a'), MARK) + p(run('b'))))), IDENTITY);
    const finalView = { ...models.finalView!, blocks: [{ start: 1, count: 2 }] };
    await expect(materializeDocumentPullOwnedModelsSession(
      session(new MaterializedDocumentCursorArchive(models.document, finalView)), IDENTITY,
    )).rejects.toThrow('final view');
  });

  it('keeps one source for a document without such a deletion', async () => {
    const { source } = await load(p(run('a') + deleted('b')) + p(run('c')));
    expect(finalViewSourceOf(source)).toBeUndefined();
  });

  it('names shown text by the paragraphs of the document', async () => {
    const lines = '<w:r><w:br/></w:r>'.repeat(60);
    for (const [body, pageCount, starts] of [
      [p(run('one'), MARK) + p(run('one one')), 1, []],
      // The joined paragraph goes on, the second paragraph only begins here.
      [p(run('one') + lines, MARK) + p(run('one one')), 2, [1]],
      [p(run('x'), MARK) + p(run('one') + lines + run('one'), MARK) + p(run('one')), 2, [2]],
    ] as const) {
      const { source } = await load(body);
      const services = createLayoutServices(source, { measureContext: measureContext() });
      retainRenderWorkerDocumentLayout(source, services, 0);
      const view = { currentDate: 0, defaultCurrentDateMs: 0, showTrackedChanges: false };
      const pages = Array.from({ length: pageCount }, (_, page) => [page, textRunsForSelectedPage(services, page, view)] as const);
      const last = pages.slice(-1);
      for (const shown of [pages, last]) {
        const texts = paragraphTextsOf(shown);
        for (const [page, runs] of shown) for (const [runIndex, each] of runs.entries()) {
          const text = texts.get(each);
          if (!text || each.source?.story !== 'body') continue;
          for (const start of each.text.trimEnd().length > 2 ? [0, each.text.trimEnd().length - 2] : [0]) {
            const [place, ...more] = text.places([{ run: each, start, end: start + 1 }]);
            expect(more).toEqual([]);
            const block = (each.source.path as readonly number[])[0];
            const counted = shown === pages || pageCount === 1 || (starts as readonly number[]).includes(block);
            expect(place.quote!.occurrence !== undefined).toBe(counted);
            const [found] = locateDocxPlaces(services, view, { places: [place], pageCount, complete: true }, { ...placeLayoutAccess, containerText });
            if (counted) expect(found.status).toBe('shown');
            if (found.status === 'shown') {
              expect(found.units).toMatchObject([{ unit: page, slices: [{ runIndex, start, end: start + 1 }] }]);
            }
          }
        }
      }
    }
  });
});
