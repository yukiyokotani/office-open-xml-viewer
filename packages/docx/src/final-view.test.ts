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
import { finalViewSourceOf } from './layout/final-view-source.js';
import type { LayoutSourceStore } from './layout/layout-source-store.js';
import { normalizeLayoutOptions } from './layout/options.js';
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
const math = (text: string) => `<m:oMath xmlns:m="${M}"><m:r><m:t>${text}</m:t></m:r></m:oMath>`;
const note = (id: number) => `<w:r><w:footnoteReference w:id="${id}"/></w:r>`;

function docx(body: string): Uint8Array {
  const parts = {
    styles: `<w:styles xmlns:w="${W}"><w:style w:type="paragraph" w:default="1" w:styleId="Normal"/><w:style w:type="paragraph" w:styleId="H1"><w:name w:val="heading 1"/><w:pPr><w:outlineLvl w:val="0"/></w:pPr></w:style>${['Body', 'Head'].map((id) => `<w:style w:type="paragraph" w:styleId="${id}"><w:rPr><w:rFonts w:ascii="${id}Font" w:hAnsi="${id}Font"/></w:rPr></w:style>`).join('')}</w:styles>`,
    numbering: `<w:numbering xmlns:w="${W}"><w:abstractNum w:abstractNumId="1"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="1"/></w:num></w:numbering>`,
    footnotes: `<w:footnotes xmlns:w="${W}">${[1, 2, 3].map((id) => `<w:footnote w:id="${id}">${p(run(`note ${id}`))}</w:footnote>`).join('')}</w:footnotes>`,
    comments: `<w:comments xmlns:w="${W}"><w:comment w:id="7" w:author="A">${p(run('remark'))}</w:comment></w:comments>`,
  };
  return new Uint8Array(storedZip([
    ['[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/></Types>'],
    ['word/_rels/document.xml.rels', `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${Object.keys(parts).map((name) => `<Relationship Id="${name}" Type="${REL}/${name}" Target="${name}.xml"/>`).join('')}</Relationships>`],
    ['word/document.xml', `<w:document xmlns:w="${W}"><w:body>${body}<w:sectPr><w:pgSz w:w="8000" w:h="8000"/><w:pgMar w:top="400" w:right="400" w:bottom="400" w:left="400"/></w:sectPr></w:body></w:document>`],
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
const load = (body: string) =>
  materializeDocumentPullAdapterSession(session(new DocxArchive(docx(body))), IDENTITY);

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
    const { source } = await load(p(`<w:del w:id="1" w:author="A">${note(1)}</w:del>`, MARK)
      + p(run('Kept') + note(2)));
    expect(read(source)(false).text).toMatch(/^Kept2/);
  });

  it('places equations under the source keys of the final view', async () => {
    const { source, document } = await load(p(math('a'), MARK) + p(math('b') + run(' t'))
      + '<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:trPr><w:del w:id="9" w:author="A"/></w:trPr><w:tc>'
      + p(math('c')) + '</w:tc></w:tr></w:tbl>' + p(math('d')));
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
    expect(paths(false)).toEqual([['0'], new Set(['0'])]);
    expect(paths(true)).toEqual([['1'], new Set(['0', '2'])]);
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
    for (const ranges of published) expect(ranges).toContain('"path":[0');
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
      session(new MaterializedDocumentCursorArchive(models.document, models.finalViewDocument)), IDENTITY,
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

  it('keeps one source for a document without such a deletion', async () => {
    const { source } = await load(p(run('a') + deleted('b')) + p(run('c')));
    expect(finalViewSourceOf(source)).toBeUndefined();
  });
});
