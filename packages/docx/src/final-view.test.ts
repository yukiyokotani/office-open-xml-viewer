import { readFile } from 'node:fs/promises';
import { storedZip } from '@silurus/ooxml-core/testing';
import { beforeAll, describe, expect, it } from 'vitest';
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
import { finalViewSourceOf } from './layout/final-view-source.js';
import type { LayoutSourceStore } from './layout/layout-source-store.js';
import { normalizeLayoutOptions } from './layout/options.js';
import { layoutVariantStoreOf } from './layout/runtime-state.js';
import { collectSelectedDocxElementContexts } from './element-context.js';
import { resolveCommentAnchorRuns } from './comments.js';
import { documentOutlineForView } from './outline.js';
import { prepareMathRuns } from './renderer.js';
import { renderWorkerLayoutMeta } from './render-worker-metadata.js';
import { paginateRenderWorkerDocumentProgressively } from './render-worker-progressive.js';
import { retainRenderWorkerDocumentLayout } from './render-worker-layout.js';
import { textRunsForSelectedPage } from './text-run-projection.js';
import init, { DocxArchive } from './wasm/docx_parser.js';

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
function docx(body: string, section = ''): Uint8Array {
  const parts = {
    styles: `<w:styles xmlns:w="${W}"><w:style w:type="paragraph" w:default="1" w:styleId="Normal"/><w:style w:type="paragraph" w:styleId="H1"><w:name w:val="heading 1"/><w:pPr><w:outlineLvl w:val="0"/></w:pPr></w:style>${['Body', 'Head'].map((id) => `<w:style w:type="paragraph" w:styleId="${id}"><w:rPr><w:rFonts w:ascii="${id}Font" w:hAnsi="${id}Font"/></w:rPr></w:style>`).join('')}</w:styles>`,
    numbering: `<w:numbering xmlns:w="${W}"><w:abstractNum w:abstractNumId="1"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="1"/></w:num></w:numbering>`,
    footnotes: `<w:footnotes xmlns:w="${W}">${[1, 2, 3, 4, 5, 6].map((id) => `<w:footnote w:id="${id}">${p(run(`note ${id}`))}</w:footnote>`).join('')}</w:footnotes>`,
    endnotes: `<w:endnotes xmlns:w="${W}">${[1, 2, 3].map((id) => `<w:endnote w:id="${id}">${p(run(`endnote ${id}`))}</w:endnote>`).join('')}</w:endnotes>`,
    comments: `<w:comments xmlns:w="${W}"><w:comment w:id="7" w:author="A">${p(run('remark'))}</w:comment></w:comments>`,
    header: `<w:hdr xmlns:w="${W}">${p(run('Head'), MARK)}${p(run('line'))}</w:hdr>`,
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
const load = (body: string, section?: string) =>
  materializeDocumentPullAdapterSession(session(new DocxArchive(docx(body, section))), IDENTITY);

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

  it.each([['different', (name: string) => name], ['equal', () => 'x']])(
    'locates what every run of %s texts shows, whatever stands beside it', async (_name, textOf) => {
      // Generated documents: every run has a colour of its own, which the
      // locations do not read, and the two views differ in blank runs, breaks,
      // paragraphs and rows.
      let seed = 1;
      const below = (limit: number) => {
        seed = (Math.imul(seed, 1103515245) + 12345) >>> 0;
        return Math.floor((seed / 2 ** 32) * limit);
      };
      let name = 0;
      const colored = (content: string) => `<w:r><w:rPr><w:color w:val="${(name += 1).toString(16).padStart(6, '0').toUpperCase()}"/></w:rPr>${content}</w:r>`;
      const removed = (content: string) => `<w:del w:id="5" w:author="A">${colored(content)}</w:del>`;
      const text = () => `<w:t>${textOf(`t${name}`)}</w:t>`;
      const kinds = [
        () => colored(text()), () => colored(`<w:tab/>${text()}`), () => `<w:ins w:id="6" w:author="B">${colored(text())}</w:ins>`,
        () => colored('<w:tab/>'), () => colored('<w:br/>'), () => math('m'),
        () => colored('<w:ptab w:alignment="center" w:relativeTo="margin" w:leader="none"/>'),
        () => colored('<w:br w:type="page"/>'), () => colored('<w:br w:type="column"/>'),
        () => removed('<w:br w:type="page"/>'), () => removed('<w:br w:type="column"/>'),
        () => removed('<w:delText>gone</w:delText>'), () => removed('<w:tab/>'),
      ];
      const paragraph = (inCell = false) => p(
        Array.from({ length: below(5) }, () => kinds[below(kinds.length)]!()).join(''),
        ['', '', LIST, '<w:pageBreakBefore/>'][below(4)]! + ['', '', MARK][below(3)]!
          + (!inCell && below(12) === 0 ? '<w:sectPr><w:pgSz w:w="8000" w:h="8000"/></w:sectPr>' : ''));
      const row = () => (below(3) === 0
        ? `<w:tr><w:trPr><w:del w:id="9" w:author="A"/></w:trPr><w:tc>${p(removed('<w:delText>gone</w:delText>'), MARK)}</w:tc></w:tr>`
        : `<w:tr><w:tc>${paragraph(true)}${paragraph(true)}</w:tc><w:tc>${paragraph(true)}</w:tc></w:tr>`);
      const block = () => (below(8) === 0
        ? `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>${row()}${row()}${row()}</w:tbl>` : paragraph());
      let located = 0;
      for (let document = 0; document < 16; document += 1) {
        const { source } = await load(Array.from({ length: 1 + below(12) }, block).join('') + p(colored(text())));
        const final = finalViewSourceOf(source);
        if (!final) continue;
        const runsOf = (store: LayoutSourceStore, at: LayoutSourceStore['blocks']['sources'][number]) => {
          const found = store.blocks.resolve(at);
          return found.type === 'paragraph' ? found.runs : [];
        };
        for (const at of final.blocks.sources) {
          runsOf(final, at).forEach((shown, index) => {
            const kind = 'revision' in shown ? shown.revision?.kind : undefined;
            if (shown.type !== 'text' || shown.color === undefined || kind === 'deletion' || !shown.text.trim()) return;
            const place = authoredLocationsOf(final)!.locate(at, index);
            expect(runsOf(source, place.source)[place.runIndex!]).toMatchObject({ text: shown.text, color: shown.color });
            located += 1;
          });
        }
      }
      expect(located).toBeGreaterThan(250);
    });

  it('names the header of the section before a deleted one', async () => {
    const section = `<w:sectPr><w:headerReference xmlns:r="${REL}" w:type="default" r:id="header"/></w:sectPr>`;
    const id = (number: number, paragraph: string) =>
      paragraph.replace('<w:p>', `<w:p xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" w14:paraId="0000000${number}">`);
    const { source } = await load(id(1, p(run('one'), section)) + id(2, p(deleted('gone'), MARK + section)) + id(3, p(run('end'))));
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
});
