import { afterEach, describe, expect, it, vi } from 'vitest';
import type { NodeCanvasFactory, NodeCanvasLike } from './render.ts';
import { loadSkiaForTests } from './test-imports.ts';
import { storedZip } from './test-ooxml-package.ts';
import { readPdf } from './test-pdf-reader.ts';
import { openXlsxWorkbook, type OpenXlsxWorkbookOptions, type XlsxWorkbookSession } from './xlsx.ts';

const skia = await loadSkiaForTests();
const factory: NodeCanvasFactory = {
  createCanvas: (width, height) => new skia!.Canvas(width, height) as unknown as NodeCanvasLike,
  loadImage: (async (bytes: Uint8Array) => skia!.loadImage(Buffer.from(bytes))) as unknown as NodeCanvasFactory['loadImage'],
};

const MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PKG = 'http://schemas.openxmlformats.org/package/2006/relationships';
const CT = 'application/vnd.openxmlformats-officedocument.spreadsheetml';
const relationships = (list: readonly (readonly [string, string, string])[]) =>
  `<Relationships xmlns="${PKG}">${list.map(([id, type, target]) => `<Relationship Id="${id}" Type="${REL}/${type}" Target="${target}"/>`).join('')}</Relationships>`;
const overrides = (names: readonly (readonly [string, string])[]) =>
  names.map(([part, type]) => `<Override PartName="/xl/${part}" ContentType="${CT}.${type}+xml"/>`).join('');

interface Sheet {
  readonly name: string;
  readonly hidden?: boolean;
  /** One text per page, in A1, A2 and so on, with a break after each. */
  readonly pages: readonly string[];
  /** Elements after the cells, in the order of the schema. */
  readonly setup?: string;
  /** In place of the whole part. */
  readonly xml?: string;
}
const HEADER = '<headerFooter><oddHeader>&amp;L&amp;A &amp;P of &amp;N</oddHeader></headerFooter>';

function xlsx(sheets: readonly Sheet[], more: Record<string, string | Uint8Array> = {}): Uint8Array {
  const parts = sheets.map(({ pages, setup = HEADER, xml }, index) => [`xl/worksheets/sheet${index + 1}.xml`, xml
    ?? `<worksheet xmlns="${MAIN}" xmlns:r="${REL}"><sheetData>${pages.map((text, row) => `<row r="${row + 1}"><c r="A${row + 1}" t="inlineStr"><is><t>${text}</t></is></c></row>`).join('')}</sheetData>${setup}<rowBreaks>${pages.slice(1).map((_, row) => `<brk id="${row + 1}" max="16383" man="1"/>`).join('')}</rowBreaks>${'xl/drawings/vmlDrawing1.vml' in more ? '<legacyDrawingHF r:id="rId1"/>' : ''}</worksheet>`]);
  return storedZip({
    '[Content_Types].xml': `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/><Default Extension="vml" ContentType="application/vnd.openxmlformats-officedocument.vmlDrawing"/>${overrides([['workbook.xml', 'sheet.main'], ...sheets.map((_, i) => [`worksheets/sheet${i + 1}.xml`, 'worksheet'] as const)])}</Types>`,
    '_rels/.rels': relationships([['r1', 'officeDocument', 'xl/workbook.xml']]),
    'xl/workbook.xml': `<workbook xmlns="${MAIN}" xmlns:r="${REL}"><sheets>${sheets.map(({ name, hidden }, i) => `<sheet name="${name}" sheetId="${i + 1}"${hidden ? ' state="hidden"' : ''} r:id="r${i + 1}"/>`).join('')}</sheets></workbook>`,
    'xl/_rels/workbook.xml.rels': relationships(sheets.map((_, i) => [`r${i + 1}`, 'worksheet', `worksheets/sheet${i + 1}.xml`])),
    ...Object.fromEntries(parts),
    ...more,
  });
}

const BOOK = xlsx([
  { name: 'One', pages: ['a', 'b'] },
  { name: 'Veiled', pages: ['h'], hidden: true },
  { name: 'Two', pages: ['c', 'd', 'e'], setup: `<pageSetup paperSize="9" orientation="landscape"/>${HEADER}` },
]);
const open = (bytes: Uint8Array = BOOK, options: OpenXlsxWorkbookOptions = {}) => openXlsxWorkbook(bytes, { factory, ...options });
/** Without blanks: the canvas leaves those at the end of a piece of text out of the file. */
const texts = (pdf: Uint8Array) => readPdf(pdf).map((page) => page.text.replaceAll(' ', ''));
type Options = NonNullable<Parameters<XlsxWorkbookSession['toPdf']>[0]>;

/** Counts the pages that are begun, and may act after one. */
function countingFactory(after: (pages: number) => void = () => {}) {
  const state = { pages: 0 };
  const counting: NodeCanvasFactory = {
    ...factory,
    createCanvas: (width, height) => {
      const canvas = factory.createCanvas(width, height) as NodeCanvasLike & { newPage?(...size: number[]): unknown };
      const newPage = canvas.newPage!.bind(canvas);
      canvas.newPage = (...size) => {
        // The canvas itself makes its first page so; the one that measures is 1 by 1.
        if (size[0]! > 1) { state.pages += 1; after(state.pages); }
        return newPage(...size);
      };
      return canvas;
    },
  };
  return { state, factory: counting };
}

afterEach(() => { vi.restoreAllMocks(); });

describe.skipIf(!skia)('XLSX toPdf()', () => {
  it('writes the visible sheets in order, with one numbering and the size of each paper', async () => {
    const session = await open();
    const pdf = await session.toPdf();
    expect(texts(pdf)).toEqual(['One1of5a', 'One2of5b', 'Two3of5c', 'Two4of5d', 'Two5of5e']);
    const sizes = readPdf(pdf).map(({ box }) => [box[2]! - box[0]!, box[3]! - box[1]!].map((size) => Number(size.toFixed(2))));
    expect(sizes).toEqual([[595.32, 841.92], [595.32, 841.92], [841.92, 595.32], [841.92, 595.32], [841.92, 595.32]]);
    expect(Object.getPrototypeOf(pdf)).toBe(Uint8Array.prototype);
    // The session stays open.
    expect(await session.toPdf(null as unknown as undefined)).toHaveLength(pdf.length);
    await session.close();
    await expect(session.toPdf()).rejects.toThrow(/closed/);
  });

  it('writes the listed sheets, a hidden one too, and keeps the numbers of the whole print', async () => {
    const session = await open();
    expect(texts(await session.toPdf({ sheets: [0, 1] }))).toEqual(['One1of3a', 'One2of3b', 'Veiled3of3h']);
    expect(texts(await session.toPdf({ pages: [1, 4] }))).toEqual(['One2of5b', 'Two5of5e']);
    expect(texts(await session.toPdf({ sheets: [2], pages: [0, 2] }))).toEqual(['Two1of3c', 'Two3of3e']);
    await session.close();
  });

  it('tells odd from even by the sheet of paper, not by the number', async () => {
    const setup = '<pageSetup firstPageNumber="8" useFirstPageNumber="1"/><headerFooter differentOddEven="1"><oddHeader>odd&amp;P</oddHeader><evenHeader>even&amp;P</evenHeader></headerFooter>';
    const session = await open(xlsx([{ name: 'A', pages: ['a'] }, { name: 'B', pages: ['b', 'c'], setup }]));
    expect(texts(await session.toPdf())).toEqual(['A1of3a', 'even8b', 'odd9c']);
    await session.close();
  });
  it('runs calls that overlap one after the other, also after one that failed', async () => {
    const session = await open();
    const results = await Promise.allSettled([
      session.toPdf({ sheets: [0] }), session.toPdf({ pages: [9] }), session.toPdf({ sheets: [1] }),
    ]);
    expect(results.map((result) => (result.status === 'fulfilled' ? texts(result.value) : result.reason.name)))
      .toEqual([['One1of2a', 'One2of2b'], 'RangeError', ['Veiled1of1h']]);
    await session.close();
  });

  it('copies its lists at the call', async () => {
    const session = await open();
    const sheets = [2];
    const pages = [1];
    const pending = session.toPdf({ sheets, pages });
    sheets[0] = 0;
    pages.push(9);
    expect(texts(await pending)).toEqual(['Two2of3d']);
    await session.close();
  });

  it('names what is wrong before it draws a page, and stays usable', async () => {
    const { state, factory: counting } = countingFactory();
    const session = await open(BOOK, { factory: counting });
    const wrong: readonly Options[] = [
      { sheets: [] }, { sheets: [2, 0] }, { sheets: [0, 0] }, { sheets: [3] }, { sheets: [-1] }, { sheets: [0.5] },
      { pages: [] }, { pages: [1, 0] }, { pages: [1, 1] }, { pages: [5] }, { sheets: [0], pages: [2] },
      { pages: null as unknown as undefined }, { sheets: null as unknown as undefined },
      { maxPages: 0 }, { maxPages: 1.5 }, { maxPages: Infinity }, { maxPages: '9' as unknown as number },
      { maxPages: 4 }, { maxPages: 1, pages: [0, 1] },
    ];
    for (const options of wrong) await expect(session.toPdf(options), JSON.stringify(options)).rejects.toThrow(RangeError);
    expect(state.pages).toBe(0);
    // The limit counts the pages to write.
    expect(texts(await session.toPdf({ maxPages: 1, pages: [4] }))).toEqual(['Two5of5e']);
    await session.close();
  });

  it('rejects when nothing is there to print', async () => {
    const hidden = await open(xlsx([{ name: 'A', pages: ['a'], hidden: true }]));
    await expect(hidden.toPdf()).rejects.toThrow(RangeError);
    expect(texts(await hidden.toPdf({ sheets: [0] }))).toEqual(['A1of1a']);
    await hidden.close();
    const empty = await open(xlsx([{ name: 'A', pages: [] }, { name: 'B', pages: ['b'] }]));
    await expect(empty.toPdf({ sheets: [0] })).rejects.toThrow(RangeError);
    // An empty sheet among others takes no page.
    expect(texts(await empty.toPdf())).toEqual(['B1of1b']);
    await empty.close();
  });

  it('needs a canvas that writes PDF', async () => {
    const without = await openXlsxWorkbook(BOOK);
    await expect(without.toPdf()).rejects.toThrow(TypeError);
    await without.close();
    const plain = await open(BOOK, { factory: { createCanvas: () => ({ getContext: () => ({}) }) as unknown as NodeCanvasLike } as unknown as NodeCanvasFactory });
    await expect(plain.toPdf()).rejects.toThrow(TypeError);
    await plain.close();
  });

  it('stops between two pages, and the session stays usable', async () => {
    const controller = new AbortController();
    const { state, factory: counting } = countingFactory((pages) => { if (pages === 2) controller.abort(); });
    const session = await open(BOOK, { factory: counting });
    await expect(session.toPdf({ signal: AbortSignal.abort() })).rejects.toMatchObject({ name: 'AbortError' });
    expect(state.pages).toBe(0);
    await expect(session.toPdf({ signal: controller.signal })).rejects.toMatchObject({ name: 'AbortError' });
    expect(state.pages).toBe(2);
    expect(await session.toPdf()).toBeInstanceOf(Uint8Array);
    await session.close();
  });

  it('stops while it reads a sheet, and the session stays usable', async () => {
    const pages = Array.from({ length: 2000 }, (_, index) => `t${index}`);
    const controller = new AbortController();
    const { state, factory: counting } = countingFactory();
    const session = await open(xlsx([{ name: 'A', pages }, { name: 'B', pages: ['b'] }]), { factory: counting });
    const read = session.worksheetRows.bind(session);
    let chunks = 0;
    const rows = vi.spyOn(session, 'worksheetRows').mockImplementation(async function* (sheet) {
      for await (const chunk of read(sheet)) {
        chunks += 1;
        controller.abort();
        yield chunk;
      }
    });
    await expect(session.toPdf({ signal: controller.signal })).rejects.toMatchObject({ name: 'AbortError' });
    expect([state.pages, rows.mock.calls.length, chunks]).toEqual([0, 1, 1]);
    rows.mockRestore();
    expect(texts(await session.toPdf({ sheets: [1] }))).toEqual(['B1of1b']);
    await session.close();
  });

  it('lets a timer abort it while it reads the sheets', async () => {
    const pages = Array.from({ length: 20 }, (_, index) => `t${index}`);
    const { state, factory: counting } = countingFactory();
    const session = await open(xlsx(Array.from({ length: 200 }, (_, index) => ({ name: `S${index}`, pages }))), { factory: counting });
    const controller = new AbortController();
    setImmediate(() => setImmediate(() => controller.abort()));
    await expect(session.toPdf({ maxPages: 5000, signal: controller.signal })).rejects.toMatchObject({ name: 'AbortError' });
    expect(state.pages).toBe(0);
    // The archive is free again.
    for await (const _ of session.worksheetRows(1)) { /* only read */ }
    await session.close();
  });

  it('stops waiting for another call once it is aborted', async () => {
    const session = await open();
    const controller = new AbortController();
    const ended: string[] = [];
    const first = session.toPdf().then(() => ended.push('first'));
    const second = session.toPdf({ signal: controller.signal }).catch((error: Error) => ended.push(error.name));
    setImmediate(() => controller.abort());
    await Promise.all([first, second]);
    expect(ended).toEqual(['AbortError', 'first']);
    expect(await session.toPdf()).toBeInstanceOf(Uint8Array);
    await session.close();
  });

  it('stops while it reads a sheet again to draw it', async () => {
    const controller = new AbortController();
    const { state, factory: counting } = countingFactory();
    const session = await open(BOOK, { factory: counting });
    const read = session.worksheetRows.bind(session);
    const rows = vi.spyOn(session, 'worksheetRows').mockImplementation(async function* (sheet) {
      for await (const chunk of read(sheet)) {
        // The two visible sheets are read before the first page is drawn.
        if (rows.mock.calls.length === 4) controller.abort();
        yield chunk;
      }
    });
    await expect(session.toPdf({ signal: controller.signal })).rejects.toMatchObject({ name: 'AbortError' });
    expect([state.pages, rows.mock.calls.map(([sheet]) => sheet)]).toEqual([2, [0, 2, 0, 2]]);
    rows.mockRestore();
    expect(await session.toPdf()).toBeInstanceOf(Uint8Array);
    await session.close();
  });

  it('rejects when the session closes during the export', async () => {
    let session!: XlsxWorkbookSession;
    const { factory: counting } = countingFactory((pages) => { if (pages === 1) void session.close(); });
    session = await open(BOOK, { factory: counting });
    await expect(session.toPdf()).rejects.toThrow(/closed/);
  });

  it('reads a sheet again only to draw it, and a single sheet once', async () => {
    const session = await open();
    const rows = vi.spyOn(session, 'worksheetRows');
    await session.toPdf({ pages: [3] });
    expect(rows.mock.calls.map(([sheet]) => sheet)).toEqual([0, 2, 2]);
    rows.mockClear();
    await session.toPdf({ sheets: [0] });
    expect(rows).toHaveBeenCalledTimes(1);
    await session.close();
  });

  it('rejects for a sheet that could not be parsed, unless it is not chosen', async () => {
    const session = await open(xlsx([{ name: 'A', pages: ['a'] }, { name: 'B', pages: [], xml: '<worksheet' }]));
    await expect(session.toPdf()).rejects.toThrow(Error);
    await session.close();
    const again = await open(xlsx([{ name: 'A', pages: ['a'] }, { name: 'B', pages: [], xml: '<worksheet' }]));
    expect(texts(await again.toPdf({ sheets: [0] }))).toEqual(['A1of1a']);
    await again.close();
  });

  it('goes on to the next page with a text that runs out of its cell', async () => {
    const count = async (text: string, more = '') => {
      const session = await open(xlsx([{ name: 'A', pages: [], xml: `<worksheet xmlns="${MAIN}"><sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>${text}</t></is></c>${more}</row></sheetData></worksheet>` }]));
      const pages = readPdf(await session.toPdf()).length;
      await session.close();
      return pages;
    };
    const long = 'wide text '.repeat(15);
    expect(await count('wide text')).toBe(1);
    expect(await count(long)).toBe(2);
    expect(await count(long.repeat(3))).toBeGreaterThan(3);
    // A value beside it holds it back.
    expect(await count(long, '<c r="B1"><v>1</v></c>')).toBe(1);
  });

  it('prints one UTC moment, and no name of the file', async () => {
    vi.useFakeTimers({ now: Date.UTC(2027, 0, 31, 23, 5), toFake: ['Date'] });
    try {
      const session = await open(xlsx([{
        name: 'A', pages: ['x'], setup: '<headerFooter><oddHeader>&amp;L&amp;D &amp;T[&amp;Z&amp;F]</oddHeader></headerFooter>',
      }]));
      expect(texts(await session.toPdf())).toEqual(['2027-01-3123:05[]x']);
      await session.close();
    } finally {
      vi.useRealTimers();
    }
  });

  it('draws the part of a picture on every page that it reaches', async () => {
    const canvas = new skia!.Canvas(4, 4);
    canvas.getContext('2d').fillRect(0, 0, 4, 4);
    const png = new Uint8Array(await canvas.toBuffer('png'));
    const XDR = 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing';
    const A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
    /** How often each page draws a picture at B1 that is so many pixels high. */
    const draws = async (height: number, format = '') => {
      const rows = Array.from({ length: 120 }, (_, row) => `<row r="${row + 1}"><c r="A${row + 1}"><v>1</v></c></row>`).join('');
      const session = await open(xlsx([{ name: 'A', pages: [], xml: `<worksheet xmlns="${MAIN}" xmlns:r="${REL}">${format}<sheetData>${rows}</sheetData><drawing r:id="rId1"/></worksheet>` }], {
        'xl/worksheets/_rels/sheet1.xml.rels': relationships([['rId1', 'drawing', '../drawings/drawing1.xml']]),
        'xl/drawings/drawing1.xml': `<xdr:wsDr xmlns:xdr="${XDR}" xmlns:a="${A}" xmlns:r="${REL}"><xdr:oneCellAnchor><xdr:from><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:ext cx="952500" cy="${height * 9525}"/><xdr:pic><xdr:nvPicPr><xdr:cNvPr id="2" name="p"/><xdr:cNvPicPr/></xdr:nvPicPr><xdr:blipFill><a:blip r:embed="rId1"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill><xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="952500" cy="${height * 9525}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic><xdr:clientData/></xdr:oneCellAnchor></xdr:wsDr>`,
        'xl/drawings/_rels/drawing1.xml.rels': relationships([['rId1', 'image', '../media/image1.png']]),
        'xl/media/image1.png': png,
      }));
      const pages = readPdf(await session.toPdf());
      await session.close();
      return pages.map(({ content }) => content.match(/\/X\d+ Do/g)?.length ?? 0);
    };
    // The first page ends at about 970 px.
    expect((await draws(300)).slice(0, 2)).toEqual([1, 0]);
    for (const height of [985, 1200]) expect((await draws(height)).slice(0, 2)).toEqual([1, 1]);
    // Rows that print lower than the default height of the sheet.
    expect((await draws(1800, '<sheetFormatPr defaultRowHeight="45" customHeight="1"/>')).slice(0, 2)).toEqual([1, 1]);
  });

  it('reads the pictures of headers once from a part that sheets share', async () => {
    const setup = '<headerFooter><oddHeader>&amp;L&amp;G</oddHeader></headerFooter>';
    const sheets = ['A', 'B', 'C'].map((name) => ({ name, pages: ['x', 'y'], setup }));
    const canvas = new skia!.Canvas(3, 2);
    canvas.getContext('2d').fillRect(0, 0, 3, 2);
    const session = await open(xlsx(sheets, {
      ...Object.fromEntries(sheets.map((_, index) => [`xl/worksheets/_rels/sheet${index + 1}.xml.rels`,
        relationships([['rId1', 'vmlDrawing', '../drawings/vmlDrawing1.vml']])])),
      'xl/drawings/vmlDrawing1.vml': '<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office"><v:shape id="LH" style="width:30pt;height:20pt"><v:imagedata o:relid="rId1"/></v:shape></xml>',
      'xl/drawings/_rels/vmlDrawing1.vml.rels': relationships([['rId1', 'image', '../media/image1.png']]),
      'xl/media/image1.png': new Uint8Array(await canvas.toBuffer('png')),
    }));
    const { archive } = session as unknown as { archive: { header_footer_pictures(part: string): Uint8Array } };
    const reads = vi.spyOn(archive, 'header_footer_pictures');
    // Opening a sheet reads none.
    for await (const _ of session.worksheetRows(0)) { /* only read */ }
    expect(reads).not.toHaveBeenCalled();
    const pdf = Buffer.from(await session.toPdf()).toString('latin1');
    expect(reads.mock.calls).toEqual([['xl/drawings/vmlDrawing1.vml']]);
    expect(pdf).toMatch(/\/Subtype \/Image/);
    await session.close();
  });

  it('draws the picture of a header', async () => {
    const canvas = new skia!.Canvas(4, 4);
    const paint = canvas.getContext('2d');
    paint.fillStyle = '#c00';
    paint.fillRect(0, 0, 4, 4);
    const png = new Uint8Array(await canvas.toBuffer('png'));
    const book = (more: string) => xlsx([{ name: 'A', pages: ['x'], setup: '<headerFooter><oddHeader>&amp;L&amp;G</oddHeader></headerFooter>' }], {
      'xl/worksheets/_rels/sheet1.xml.rels': relationships([['rId1', 'vmlDrawing', '../drawings/vmlDrawing1.vml']]),
      'xl/drawings/vmlDrawing1.vml': '<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office"><v:shape id="LH" style="width:30pt;height:20pt"><v:imagedata o:relid="rId1"/></v:shape>' + more + '</xml>',
      'xl/drawings/_rels/vmlDrawing1.vml.rels': relationships([['rId1', 'image', '../media/image1.png']]),
      'xl/media/image1.png': png,
    });
    // Too many levels for the parser: no picture, and nothing else fails.
    for (const [more, drawn] of [['', true], ['<a>'.repeat(300) + '</a>'.repeat(300), false]] as const) {
      const session = await open(book(more));
      expect(/\/Subtype \/Image/.test(Buffer.from(await session.toPdf()).toString('latin1'))).toBe(drawn);
      await session.toPdf();
      await session.close();
    }
  });
});
