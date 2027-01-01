import { Canvas, loadImage } from 'skia-canvas';
import { describe, expect, it, vi } from 'vitest';
import type { ModelSource } from '@silurus/ooxml-core';
import {
  createLayoutServices,
  DocumentPullWorker,
  materializeDocumentPullAdapterSession,
  retainRenderWorkerDocumentLayout,
} from '@silurus/ooxml-docx/internal/session';
// @ts-ignore: wasm-pack generated JavaScript is local build output.
import { DocxArchive } from '../../docx/src/wasm/docx_parser.js';
import { createLocalDocumentPullTransport } from '../../docx/src/document-pull-worker.ts';
import { DocxDocument } from '../../docx/src/document.ts';
import { attachDocumentLayoutRuntime, documentLayoutRuntimeOf } from '../../docx/src/layout/runtime-state.ts';
import { openDocxDocument } from './docx.ts';
import type { NodeCanvasFactory } from './render.ts';
import { storedZip } from './test-ooxml-package.ts';

// `DocxDocumentSession.getOutline()` is the browser method over the session's
// own layout: the same document gives the same entries.

const factory: NodeCanvasFactory = {
  createCanvas: (width, height) =>
    new Canvas(width, height) as unknown as ReturnType<NodeCanvasFactory['createCanvas']>,
  loadImage: (async (buffer: ArrayBuffer | Uint8Array | Buffer) =>
    loadImage(Buffer.from(buffer as Uint8Array))) as unknown as NodeCanvasFactory['loadImage'],
};

const NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"';
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PACKAGE = 'http://schemas.openxmlformats.org/package/2006';
const WORD = 'application/vnd.openxmlformats-officedocument.wordprocessingml';
const rels = (type: string, target: string) =>
  `<Relationships xmlns="${PACKAGE}/relationships"><Relationship Id="rId1" Type="${REL}/${type}" Target="${target}"/></Relationships>`;
const heading = (id: string, name: string, level: number) =>
  `<w:style w:type="paragraph" w:styleId="${id}"><w:name w:val="${name}"/><w:pPr><w:outlineLvl w:val="${level}"/></w:pPr></w:style>`;
const outlined = (body: string) => storedZip({
  '[Content_Types].xml': `<Types xmlns="${PACKAGE}/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/word/document.xml" ContentType="${WORD}.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="${WORD}.styles+xml"/></Types>`,
  '_rels/.rels': rels('officeDocument', 'word/document.xml'),
  'word/_rels/document.xml.rels': rels('styles', 'styles.xml'),
  'word/styles.xml': `<w:styles ${NS}>${heading('H1', 'heading 1', 0)}${heading('H2', 'heading 2', 1)}<w:style w:type="paragraph" w:styleId="Sub"><w:name w:val="Sub"/><w:basedOn w:val="H2"/></w:style></w:styles>`,
  'word/document.xml': `<w:document ${NS}><w:body>${body}<w:sectPr><w:pgSz w:w="6000" w:h="6000"/><w:pgMar w:top="400" w:right="400" w:bottom="400" w:left="400"/></w:sectPr></w:body></w:document>`,
});
const p = (content: string, pPr = '', id = '') => `<w:p${id && ` w14:paraId="${id}"`}><w:pPr>${pPr}</w:pPr>${content}</w:p>`;
const t = (text: string) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const style = (id: string) => `<w:pStyle w:val="${id}"/>`;
const del = (text: string) => `<w:del w:id="1" w:author="A"><w:r><w:delText>${text}</w:delText></w:r></w:del>`;
const deletedMark = '<w:rPr><w:del w:id="2" w:author="A"/></w:rPr>';

const bytes = outlined([
  p(`${del('Old ')}${t('Intro')}`, style('H1'), '0000000A'),
  p(t('Body')),
  p(t('Direct'), '<w:outlineLvl w:val="8"/>'),
  // One heading on two pages.
  p(`${t('Part')}<w:r><w:br w:type="page"/></w:r>${t('One')}`, style('H1')),
  p(t('Inherited'), style('Sub')),
  p('', style('H1')),
  `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid><w:tr><w:tc><w:tcPr/>${p(t('In a cell'), style('H2'))}</w:tc></w:tr></w:tbl>`,
  // A deleted mark joins this heading to the next paragraph in the final view.
  p(t('Joined '), `${style('H1')}${deletedMark}`),
  p(t('heading'), style('H2')),
  p(del('Gone'), `${style('H1')}${deletedMark}`),
  p(t('Last'), `${style('H2')}<w:pageBreakBefore/>`),
].join(''));

/** `DocxDocument.getOutline()` in main mode, over the browser's own pull of
 * the package and the session's canvas measurement. Call it after a session
 * was opened, which initializes the parser. */
async function mainModeOutline(input: Uint8Array, showTrackedChanges = false) {
  const archive = new DocxArchive(input);
  try {
    const worker = new DocumentPullWorker(() => archive);
    const identity = { sessionId: 1, operationId: 1, generation: 1 };
    worker.open(identity);
    const { document: model, source } = await materializeDocumentPullAdapterSession(
      createLocalDocumentPullTransport(worker), identity,
    );
    const services = createLayoutServices(source, {
      measureContext: factory.createCanvas(1, 1).getContext('2d') as unknown as CanvasRenderingContext2D,
      allowFootnoteContinuation: true,
    });
    retainRenderWorkerDocumentLayout(source, services, 0);
    const document = Object.create(DocxDocument.prototype) as DocxDocument;
    attachDocumentLayoutRuntime(document, 0);
    Object.assign(documentLayoutRuntimeOf(document), {
      services, activeLayoutOptions: { currentDateMs: 0, showTrackedChanges },
    });
    Object.assign(document, { _mode: 'main', _document: model, _source: source });
    return await document.getOutline();
  } finally {
    archive.free();
  }
}

/** A source that opens the package with the real parser in the markup view. */
const markupSource = (): ModelSource<'docx'> => ({
  target: 'docx',
  claim: () => true,
  beginLoad: () => ({
    module: {
      protocol: 'ooxml-model-source-module/v2', target: 'docx',
      moduleUrl: new URL('./test-fixtures/docx-model-source.mjs', import.meta.url).href,
      config: { showTrackedChanges: true },
    },
    transfer: [new ArrayBuffer(24)],
    release: () => {},
  }),
});

const brief = (outline: readonly { level: number; text: string; pageIndex?: number }[]) =>
  outline.map(({ level, text, pageIndex }) => [level, text, pageIndex]);

describe('DocxDocumentSession.getOutline()', () => {
  it('lists the headings of the final view with the pages of the session, as main mode does', async () => {
    const session = await openDocxDocument(bytes, { factory, currentDate: 0 });
    const outline = await session.getOutline();
    expect(outline).toEqual(await mainModeOutline(bytes));
    expect(outline[0]).toMatchObject({ level: 1, text: 'Intro', paragraphId: '0000000A', pageIndex: 0 });
    expect(brief(outline)).toMatchInlineSnapshot(`
      [
        [
          1,
          "Intro",
          0,
        ],
        [
          9,
          "Direct",
          0,
        ],
        [
          1,
          "Part One",
          0,
        ],
        [
          2,
          "Inherited",
          1,
        ],
        [
          2,
          "In a cell",
          1,
        ],
        [
          2,
          "Joined heading",
          1,
        ],
        [
          2,
          "Last",
          2,
        ],
      ]
    `);
    expect(Math.max(...outline.map(({ pageIndex }) => pageIndex!))).toBe(session.pageCount - 1);
    await session.close();
  }, 60_000);

  it('follows a model source to the markup view its pages show', async () => {
    const session = await openDocxDocument(bytes, { factory, currentDate: 0, legacyDoc: markupSource() });
    const outline = await session.getOutline();
    expect(outline).toEqual(await mainModeOutline(bytes, true));
    expect(Math.max(...outline.map(({ pageIndex }) => pageIndex!))).toBe(session.pageCount - 1);
    expect(brief(outline)).toMatchInlineSnapshot(`
      [
        [
          1,
          "Intro",
          0,
        ],
        [
          9,
          "Direct",
          0,
        ],
        [
          1,
          "Part One",
          0,
        ],
        [
          2,
          "Inherited",
          1,
        ],
        [
          2,
          "In a cell",
          1,
        ],
        [
          1,
          "Joined",
          1,
        ],
        [
          2,
          "heading",
          1,
        ],
        [
          2,
          "Last",
          2,
        ],
      ]
    `);
    await session.close();
  }, 60_000);

  it('is empty for a document without headings', async () => {
    const session = await openDocxDocument(outlined(p(t('Text'))), { factory });
    expect(await session.getOutline()).toEqual([]);
    await session.close();
  }, 60_000);

  it('rejects after close() and once the signal aborted, as renderPage() does', async () => {
    const closed = await openDocxDocument(bytes, { factory });
    await closed.close();
    await expect(closed.getOutline()).rejects.toThrow('DOCX document session is closed');

    const abort = new AbortController();
    const onResourceMetrics = vi.fn();
    const aborted = await openDocxDocument(bytes, { factory, signal: abort.signal, onResourceMetrics });
    abort.abort();
    await expect(aborted.getOutline()).rejects.toMatchObject({ name: 'AbortError' });
    await expect(aborted.renderPage(0)).rejects.toMatchObject({ name: 'AbortError' });
    await aborted.close();
    expect(onResourceMetrics).toHaveBeenCalledOnce();
    expect(onResourceMetrics).toHaveBeenCalledWith(expect.objectContaining({ status: 'error' }));
  }, 60_000);
});
