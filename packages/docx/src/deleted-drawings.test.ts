import { readFile } from 'node:fs/promises';
import { storedZip } from '@silurus/ooxml-core/testing';
import { afterAll, beforeAll, describe, expect, it, vi } from 'vitest';
import { materializeDocumentPullAdapterSession } from './document-pull-client.js';
import { createLocalDocumentPullTransport, DocumentPullWorker } from './document-pull-worker.js';
import { collectSelectedDocxElementContexts } from './element-context.js';
import { createLayoutServices } from './layout-runtime.js';
import { normalizeLayoutOptions } from './layout/options.js';
import { renderLayoutSourceToCanvas } from './renderer.js';
import { retainRenderWorkerDocumentLayout } from './render-worker-layout.js';
import { renderWorkerLayoutMeta } from './render-worker-metadata.js';
import { paginateRenderWorkerDocumentProgressively } from './render-worker-progressive.js';
import { textRunsForSelectedPage } from './text-run-projection.js';
import init, { DocxArchive } from './wasm/docx_parser.js';

// ECMA-376 §17.13.5.14 / §17.13.5.22: the view without markup has no content
// of a w:del or w:moveFrom. A document with a drawing there opens, and that
// view paints it as it paints the document without the drawing.

const NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:v="urn:schemas-microsoft-com:vml"';
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const WPS = 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape';
const PIC = 'http://schemas.openxmlformats.org/drawingml/2006/picture';
const CHART = 'http://schemas.openxmlformats.org/drawingml/2006/chart';
const PNG = Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8Dwn4EIAAAxXwMB7mYV4wAAAABJRU5ErkJggg==', 'base64');

const run = (text: string) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const p = (content: string, properties = '') => `<w:p><w:pPr>${properties}</w:pPr>${content}</w:p>`;
const CHANGE = 'w:id="5" w:author="A" w:date="2024-01-01T00:00:00Z"';
const DELETED_MARK = `<w:rPr><w:del ${CHANGE}/></w:rPr>`;
const del = (content: string) => (content ? `<w:del ${CHANGE}>${content}</w:del>` : '');
const table = (...rows: string[]) => `<w:tbl><w:tblPr><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid><w:gridCol w:w="5000"/></w:tblGrid>${rows.join('')}</w:tbl>`;
const row = (content: string, properties = '') => `<w:tr><w:trPr>${properties}</w:trPr><w:tc>${content}</w:tc></w:tr>`;

const EXTENT = '<wp:extent cx="900000" cy="400000"/>';
const TRANSFORM = '<a:xfrm><a:off x="0" y="0"/><a:ext cx="900000" cy="400000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>';
const graphic = (uri: string, content: string) => `<a:graphic><a:graphicData uri="${uri}">${content}</a:graphicData></a:graphic>`;
const shape = (story = '', body = '<wps:bodyPr/>') => graphic(WPS,
  `<wps:wsp xmlns:wps="${WPS}"><wps:cNvSpPr/><wps:spPr>${TRANSFORM}<a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></wps:spPr>${story ? `<wps:txbx><w:txbxContent>${story}</w:txbxContent></wps:txbx>` : ''}${body}</wps:wsp>`);
const picture = graphic(PIC, `<pic:pic xmlns:pic="${PIC}"><pic:nvPicPr><pic:cNvPr id="0" name="i"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="image"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr>${TRANSFORM}</pic:spPr></pic:pic>`);
const chart = graphic(CHART, `<c:chart xmlns:c="${CHART}" r:id="chart"/>`);
const inline = (content: string) => `<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0">${EXTENT}<wp:docPr id="1" name="d"/>${content}</wp:inline></w:drawing></w:r>`;
const anchored = (content: string) => `<w:r><w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="1" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="column"><wp:posOffset>0</wp:posOffset></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>${EXTENT}<wp:effectExtent l="0" t="0" r="0" b="0"/><wp:wrapSquare wrapText="bothSides"/><wp:docPr id="1" name="d"/><wp:cNvGraphicFramePr/>${content}</wp:anchor></w:drawing></w:r>`;
const vml = (style: string) => `<w:r><w:pict><v:shape style="${style}width:60pt;height:30pt" fillcolor="red"><v:textbox><w:txbxContent>${p(run('V'))}</w:txbxContent></v:textbox></v:shape></w:pict></w:r>`;

const DRAWINGS: Readonly<Record<string, string>> = {
  'an inline shape': inline(shape()),
  'an inline text box': inline(shape(p(run('box')))),
  'an inline text box that fits its text': inline(shape(p(run('box')), '<wps:bodyPr wrap="none"><a:spAutoFit/></wps:bodyPr>')),
  'an inline VML text box': vml(''),
  'an inline picture': inline(picture),
  'an inline chart': inline(chart),
  'an anchored text box': anchored(shape(p(run('box')))),
  'an anchored picture': anchored(picture),
  'an anchored chart': anchored(chart),
};

/** A deletion of `content`: the content alone, a paragraph with its mark, with
 * a page break, or a row. Without content, the same document without it. */
const DELETIONS: Readonly<Record<string, (content: string) => string>> = {
  run: (content) => p(run('a ') + del(content) + run('b')),
  move: (content) => p(run('a ') + (content && `<w:moveFrom ${CHANGE}>${content}</w:moveFrom>`) + run('b')),
  paragraph: (content) => p(del(content)),
  mark: (content) => p(run('a ') + del(content), DELETED_MARK) + p(run('b')),
  break: (content) => p(run('a ') + del(`${content}<w:r><w:br w:type="page"/></w:r>`) + run('b')),
  row: (content) => table(row(p(del(content), DELETED_MARK), `<w:del ${CHANGE}/>`), row(p(run('kept')))) + p(run('b')),
};

const STORIES = ['body', 'cell', 'footnote', 'endnote', 'header', 'text box'] as const;

function docx(story: typeof STORIES[number], content: string): Uint8Array {
  let body = p(run('one'));
  const parts: Record<string, string> = { footnote: p(run('note')), endnote: p(run('note')), header: p(run('head')) };
  if (story === 'body') body += content;
  else if (story === 'cell') body += table(row(content + p(''))) + p('');
  else if (story === 'text box') body += p(anchored(shape(content)));
  else parts[story] = content;
  if (story === 'footnote' || story === 'endnote') body += p(`${run('see')}<w:r><w:${story}Reference w:id="1"/></w:r>`);
  const relationship = (id: string, type: string, target: string) => `<Relationship Id="${id}" Type="${REL}/${type}" Target="${target}"/>`;
  const relationships = (own = '') => `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${relationship('image', 'image', 'media/i.png')}${relationship('chart', 'chart', 'chart.xml')}${own}</Relationships>`;
  const names = ['footnotes', 'endnotes', 'header'];
  return new Uint8Array(storedZip([
    ['[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/></Types>'],
    ['word/_rels/document.xml.rels', relationships(names.map((name) => relationship(name, name, `${name}.xml`)).join(''))],
    ...names.map((name): [string, string] => [`word/_rels/${name}.xml.rels`, relationships()]),
    ['word/document.xml', `<w:document ${NS}><w:body>${body}<w:sectPr><w:headerReference w:type="default" r:id="header"/><w:pgSz w:w="8000" w:h="8000"/><w:pgMar w:top="1400" w:right="400" w:bottom="400" w:left="400" w:header="300"/></w:sectPr></w:body></w:document>`],
    ['word/footnotes.xml', `<w:footnotes ${NS}><w:footnote w:id="1">${parts.footnote}</w:footnote></w:footnotes>`],
    ['word/endnotes.xml', `<w:endnotes ${NS}><w:endnote w:id="1">${parts.endnote}</w:endnote></w:endnotes>`],
    ['word/header.xml', `<w:hdr ${NS}>${parts.header}</w:hdr>`],
    ['word/media/i.png', PNG],
    ['word/chart.xml', `<c:chartSpace xmlns:c="${CHART}"><c:chart><c:plotArea><c:pieChart><c:ser><c:idx val="0"/><c:order val="0"/><c:val><c:numLit><c:ptCount val="2"/><c:pt idx="0"><c:v>1</c:v></c:pt><c:pt idx="1"><c:v>2</c:v></c:pt></c:numLit></c:val></c:ser></c:pieChart></c:plotArea></c:chart></c:chartSpace>`],
  ]));
}

/** A canvas that writes down every call that paints or places paint. Saves and
 * restores are left out: some hold nothing. */
function recordingCanvas(calls: string[]): HTMLCanvasElement {
  const state: Record<string, unknown> = { font: '10px serif', letterSpacing: '0px', fontKerning: 'auto' };
  const canvas = { width: 0, height: 0, style: {} };
  const size = () => parseFloat(/(\d+(?:\.\d+)?)px/.exec(String(state.font))?.[1] ?? '10');
  const context = new Proxy(state, {
    get: (_, name) => {
      if (name === 'canvas') return canvas;
      if (name === 'measureText') return (text: string) => ({
        width: [...text].length * size() * 0.5,
        actualBoundingBoxLeft: 0, actualBoundingBoxRight: [...text].length * size() * 0.5,
        actualBoundingBoxAscent: size() * 0.8, actualBoundingBoxDescent: size() * 0.2,
        fontBoundingBoxAscent: size() * 0.8, fontBoundingBoxDescent: size() * 0.2,
      });
      if (name in state) return state[name as string];
      if (name === 'save' || name === 'restore') return () => {};
      return (...args: unknown[]) => {
        calls.push(`${String(name)}(${args.map((arg) => (typeof arg === 'object' ? 'object' : String(arg))).join()})${/^(fill|stroke)/.test(String(name)) ? ` ${String(state.fillStyle)} ${String(state.strokeStyle)} ${String(state.font)}` : ''}`);
        return /^create|^get/.test(String(name)) ? { addColorStop: () => {}, setTransform: () => {} } : undefined;
      };
    },
    set: (_, name, value) => { state[name as string] = value; return true; },
  });
  return Object.assign(canvas, { getContext: () => context }) as unknown as HTMLCanvasElement;
}

/** Opens a package, reads every consumer of a view and paints its pages. */
async function open(bytes: Uint8Array, showTrackedChanges: boolean) {
  const identity = { sessionId: 1, operationId: 1, generation: 1 };
  const archive = new DocxArchive(bytes);
  const worker = new DocumentPullWorker(() => archive);
  worker.open(identity);
  const { source } = await materializeDocumentPullAdapterSession(createLocalDocumentPullTransport(worker), identity);
  const measureContext = () => recordingCanvas([]).getContext('2d')!;
  const services = createLayoutServices(source, { measureContext: measureContext() });
  const { pageCount } = renderWorkerLayoutMeta(
    retainRenderWorkerDocumentLayout(source, services, 0), { comments: [], revisions: [] }, 0, showTrackedChanges);
  await paginateRenderWorkerDocumentProgressively(
    retainRenderWorkerDocumentLayout(source, createLayoutServices(source, { measureContext: measureContext() }), 0),
    source, { progress: () => {}, publish: () => {} }, normalizeLayoutOptions(0, 0, showTrackedChanges));
  const view = { currentDate: 0, defaultCurrentDateMs: 0, showTrackedChanges };
  const pages: string[][] = [];
  const text: string[] = [];
  for (let page = 0; page < pageCount; page += 1) {
    text.push(...textRunsForSelectedPage(services, page, view).map((item) => item.text));
    collectSelectedDocxElementContexts(services, page, view);
    const calls: string[] = [];
    await renderLayoutSourceToCanvas(source, recordingCanvas(calls), page, {
      ...view, width: 400, dpr: 1, layoutServices: services, fetchImage: async () => new Blob([PNG], { type: 'image/png' }),
    });
    pages.push(calls);
  }
  return { pages, text: text.join('') };
}

describe('drawings in deleted content', () => {
  beforeAll(async () => {
    vi.stubGlobal('createImageBitmap', async () => ({ width: 1, height: 1, close: () => {} }));
    await init({ module_or_path: await readFile(new URL('./wasm/docx_parser_bg.wasm', import.meta.url)) });
  });
  afterAll(() => { vi.unstubAllGlobals(); });

  const without = new Map<string, ReturnType<typeof open>>();
  /** The pages of a document whose deletion holds nothing. */
  const pagesWithout = async (story: typeof STORIES[number], kind: string, markup: boolean) => {
    const key = `${story} ${kind} ${markup}`;
    if (!without.has(key)) without.set(key, open(docx(story, DELETIONS[kind]!('')), markup));
    return (await without.get(key)!).pages;
  };

  it.each(Object.keys(DRAWINGS))('opens a document with %s there, and paints it without', async (name) => {
    for (const story of STORIES) for (const [kind, deletion] of Object.entries(DELETIONS)) {
      const where = `${kind} in ${story}`;
      const bytes = docx(story, deletion(DRAWINGS[name]!));
      expect((await open(bytes, false)).pages, where).toEqual(await pagesWithout(story, kind, false));
      // The markup view holds the drawing.
      expect((await open(bytes, true)).pages, where).not.toEqual(await pagesWithout(story, kind, true));
    }
  }, 60_000);

  it.each(['footnote', 'endnote'] as const)('opens a document whose floating VML text box is deleted in a %s', async (story) => {
    // word-note-vml-host-paragraph: the last paragraph of the body carries it.
    const box = vml('position:absolute;margin-left:10pt;margin-top:0;');
    for (const [kind, deletion] of Object.entries(DELETIONS)) {
      const bytes = docx(story, deletion(box));
      expect((await open(bytes, false)).pages, kind).toEqual(await pagesWithout(story, kind, false));
      expect((await open(bytes, true)).text, kind).toContain('V');
    }
  }, 30_000);

  it('paints generated documents as those without their deleted content', async () => {
    let seed = 11;
    const below = (limit: number) => {
      seed = (Math.imul(seed, 1103515245) + 12345) >>> 0;
      return Math.floor((seed / 2 ** 32) * limit);
    };
    const pick = <T,>(items: readonly T[]) => items[below(items.length)]!;
    let height = 0;
    /** A story as written, and as it is once its deletions are accepted. */
    type Pair = readonly [written: string, accepted: string];
    const content = (): Pair => {
      const pieces = Array.from({ length: 1 + below(5) }, (_, index): Pair => {
        // Word gives each anchored drawing a height of its own.
        const piece = below(2) === 0 ? run(`w${index} `)
          : pick(Object.values(DRAWINGS)).replace('relativeHeight="1"', `relativeHeight="${height += 1}"`);
        return below(2) === 0 ? [piece, piece] : [del(piece), ''];
      });
      return [pieces.map(([written]) => written).join(''), pieces.map(([, accepted]) => accepted).join('')];
    };
    const paragraphs = (): Pair => {
      let [written, accepted, open] = ['', '', ''];
      const count = 1 + below(4);
      for (let index = 0; index < count; index += 1) {
        const [own, kept] = content();
        const joined = index < count - 1 && below(3) === 0;
        written += p(own, joined ? DELETED_MARK : '');
        open += kept;
        if (!joined) [accepted, open] = [accepted + p(open), ''];
      }
      return [written, accepted];
    };
    for (let number = 0; number < 40; number += 1) {
      const [first, gone, last] = [paragraphs(), paragraphs(), paragraphs()];
      const story = pick(STORIES);
      const written = first[0] + table(row(gone[0], `<w:del ${CHANGE}/>`), row(p(run('kept')))) + last[0];
      const accepted = first[1] + table(row(p(run('kept')))) + last[1];
      const shown = await open(docx(story, written), false);
      expect(shown.pages, `document ${number} (${story})`).toEqual((await open(docx(story, accepted), false)).pages);
      await open(docx(story, written), true);
    }
  }, 60_000);
});
