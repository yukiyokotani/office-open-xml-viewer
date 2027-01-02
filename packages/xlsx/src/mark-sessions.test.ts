import { afterEach, describe, expect, it, vi } from 'vitest';
import { XlsxSheetViewer, XlsxViewer } from './viewer.js';
import { GridGeometry } from './internal/grid-geometry.js';
import { selectionAreaReference, selectionStateFromReference, type XlsxPlace, type XlsxRangeSelectionContext } from './selection.js';
import type { Worksheet } from './types.js';
import { installDom, makeContainer, makeEl, type FakeEl } from './viewer-destroy-test-dom.js';
import { XlsxWorkbook, loadXlsxSheetSource, xlsxCellDisplayTexts } from './workbook.js';

afterEach(() => {
  vi.unstubAllGlobals();
  vi.restoreAllMocks();
});

const findHighlightColors = { match: 'plain', active: 'active' };

interface Specimen { hidden?: readonly string[]; names?: readonly string[]; change?(sheets: Worksheet[]): void }

/** Sheets with 'alpha beta' in A1, a merged cell C3:D5 and a hidden row 8. */
function workbook({ hidden = [], names = ['One', 'Two', 'Three'], change }: Specimen = {}) {
  const sheets = names.map((name) => ({
    name, colWidths: {}, rowHeights: { 8: 0 }, defaultColWidth: 8, defaultRowHeight: 15,
    mergeCells: [{ top: 3, left: 3, bottom: 5, right: 4 }],
    freezeRows: 0, freezeCols: 0, conditionalFormats: [], charts: [], images: [], shapeGroups: [],
    rows: [{ index: 1, cells: [{ row: 1, col: 1, value: { type: 'text', text: 'alpha beta' } }] }],
  }) as unknown as Worksheet);
  change?.(sheets);
  const read = vi.fn(async (sheet: number) => ({ worksheet: sheets[sheet], release: vi.fn() }));
  return {
    read,
    workbook: {
      mode: 'main', sheetNames: names, sheetCount: names.length, tabColors: [],
      isHidden: (sheet: number) => hidden.includes(names[sheet]),
      acquireWorksheetLease: read,
      acquireWorksheetPreviewLease: async (sheet: number) => ({
        worksheet: sheets[sheet], release: vi.fn(), partial: false, completion: Promise.resolve(sheets[sheet]),
      }),
      retainWorksheetReference: async () => vi.fn(),
      [xlsxCellDisplayTexts]: () => (cell: { value: { text: string } }) => ({ text: cell.value.text }),
      destroy: vi.fn(),
    } as unknown as XlsxWorkbook,
  };
}

const at = (ref: string, sheet = 'One'): XlsxPlace => ({ sheet, ref });

describe.each(['XlsxViewer', 'XlsxSheetViewer'] as const)('mark sessions in %s', (name) => {
  async function open(specimen?: Specimen) {
    installDom();
    vi.stubGlobal('DOMRect', class { constructor(readonly x: number, readonly y: number, readonly width: number, readonly height: number) {} });
    const canvas = makeEl('canvas');
    makeContainer().appendChild(canvas);
    const viewer = name === 'XlsxViewer'
      ? new XlsxViewer(makeContainer() as unknown as HTMLElement, { findHighlightColors })
      : new XlsxSheetViewer(canvas as unknown as HTMLCanvasElement, { findHighlightColors });
    const engine = ((viewer as unknown as { engine?: unknown }).engine ?? viewer) as Record<string, unknown> & {
      setBandHidden(axis: 'row' | 'col', index: number, hidden: boolean): void;
      finder: { host: { overlayHost: { find: FakeEl } } };
    };
    for (const method of [
      'updateSelectionOverlay', 'buildCommentMap', 'buildHyperlinkMap', 'buildOutline', 'layoutGutters',
    ]) engine[method] = vi.fn();
    engine.renderCurrentSheet = vi.fn(async () => {
      engine.firstPreviewRender = false;
      engine.committedFrameCount = Number(engine.committedFrameCount) + 1;
    });
    engine.scheduleRender = vi.fn();
    for (const element of [engine.canvasArea, engine.scrollHost] as FakeEl[]) {
      element.clientWidth = 800;
      element.clientHeight = 600;
      element.getBoundingClientRect = () => ({ x: 0, y: 0, left: 0, top: 0, right: 800, bottom: 600, width: 800, height: 600 });
    }
    let read!: ReturnType<typeof workbook>['read'];
    const load = async () => {
      const made = workbook(specimen);
      read = made.read;
      vi.spyOn(XlsxWorkbook, loadXlsxSheetSource).mockResolvedValue(made.workbook);
      await viewer.load(new ArrayBuffer(0));
    };
    await load();
    return {
      viewer: viewer as XlsxViewer, engine, load, read: () => read,
      boxes: () => engine.finder.host.overlayHost.find.children.map((box) => box.style.background),
    };
  }

  it('paints the marks beside find and reports every one in the order given', async () => {
    const { viewer, boxes, read } = await open();
    const session = viewer.createMarkSession();
    expect(read()).not.toHaveBeenCalled();
    const marks = [
      { place: at('B2:D2'), color: 'red' }, at('$a$1'), { place: at('A1'), color: null }, at('D4'), at('C2:C3'), at('A8'), at('7:9'),
      at('B:D', 'Three'), at('A1', 'one'), at('A0'), at('Z99999'), at('A1:B2:C3'), at('XFE1'), at('B9000'),
    ];
    const found = await session.show(marks);
    expect(found.map(({ markIndex }) => markIndex)).toEqual(marks.map((_, index) => index));
    expect(found.map(({ status, location }) => [status, location && `${location.sheet}!${location.ref}`])).toEqual([
      ['shown', '0!B2'], ['shown', '0!A1'], ['shown', '0!A1'],
      // A merged cell is marked as a whole.
      ['shown', '0!C3'], ['shown', '0!C2'],
      // Hidden, and partly hidden.
      ['not-drawn', undefined], ['shown', '0!A7'], ['shown', '2!B1'],
      ['not-found', undefined], ['not-found', undefined], ['not-drawn', undefined], ['not-found', undefined], ['not-found', undefined],
      // Beyond what the grid scrolls over.
      ['not-drawn', undefined],
    ]);
    expect(found[3]).toEqual({
      markIndex: 3, place: at('D4'), status: 'shown', location: { sheet: 0, sheetName: 'One', ref: 'C3', row: 3, col: 3 },
    });
    expect(boxes()).toEqual(['red', 'plain', 'plain', 'plain', 'plain']);
    // Only the sheets that the marks name are read, each once.
    expect(read().mock.calls.map(([sheet]) => sheet)).toEqual([0, 2]);
    await viewer.findText('alpha');
    expect(boxes()).toHaveLength(6);
    expect(await session.show([])).toEqual([]);
    expect(boxes()).toEqual(['plain']);
  });

  it('boxes the cells of a mark, merged ones as a whole', async () => {
    const { viewer, engine } = await open();
    const session = viewer.createMarkSession();
    await session.show([at('D4'), at('C3:D5'), at('C2'), at('B3:C3')]);
    const [merged, same, above, partly] = [0, 1, 2, 3].map((index) => session.getClientRects(index));
    expect(merged).toEqual(same);
    expect(merged).toHaveLength(1);
    expect(merged[0].y).toBe(above[0].y + above[0].height);
    expect(merged[0]).toMatchObject({ x: above[0].x, width: above[0].width * 2, height: above[0].height * 3 });
    expect(partly[0].width).toBe(above[0].width * 3);
    const box = engine.finder.host.overlayHost.find.children[0].style;
    expect(box.cssText).toContain(`left:${merged[0].x}px;top:${merged[0].y}px;width:${merged[0].width}px;height:${merged[0].height}px;`);
    expect([box.borderTop, box.borderRight, box.borderBottom, box.borderLeft]).toEqual(Array(4).fill('2px solid plain'));
  });

  it('shares one active match with find', async () => {
    const { viewer, boxes } = await open();
    const session = viewer.createMarkSession();
    await session.show([{ place: at('A1'), color: null }, { place: at('B2'), color: 'red' }, at('A8')]);
    await viewer.findText('alpha');
    expect(await session.reveal(1)).toMatchObject({ status: 'shown', markIndex: 1 });
    expect(boxes()).toEqual(['plain', 'active']);
    expect(await session.reveal(2)).toMatchObject({ status: 'not-drawn' });
    expect(boxes()).toEqual(['plain', 'active']);
    await viewer.findNext();
    expect(boxes()).toEqual(['red', 'active']);
    // Never painted, also when it is the active one.
    await session.reveal(0);
    expect(boxes()).toEqual(['red', 'plain']);
    expect(await session.reveal(3)).toBeNull();
  });

  it('brings a mark on another sheet into view', async () => {
    const { viewer, boxes } = await open();
    const session = viewer.createMarkSession();
    await session.show([at('T60:U61', 'Two')]);
    expect(boxes()).toEqual([]);
    expect(session.getClientRects(0)).toEqual([]);
    expect(await session.reveal(0)).toMatchObject({ status: 'shown', location: { sheet: 1, ref: 'T60' } });
    expect(viewer.sheetIndex).toBe(1);
    expect(boxes()).toEqual(['active']);
    const [{ x, y, width, height }] = session.getClientRects(0);
    expect([x > 50, y > 20, x + width <= 800, y + height <= 600]).toEqual([true, true, true, true]);
  });

  it('marks what find and a selection name', async () => {
    const { viewer, boxes } = await open();
    const [match] = await viewer.findText('beta');
    expect(match.place).toEqual(at('A1'));
    viewer.clearFind();
    viewer.setSelection('B2:C3');
    const context = viewer.getSelectionContext();
    expect(context).toMatchObject({ kind: 'range', places: [at('B2:C3')] });
    const session = viewer.createMarkSession();
    await session.show([match.place!, ...(context as XlsxRangeSelectionContext).places]);
    expect(boxes()).toEqual(['plain', 'plain']);
  });

  it('follows rows that the viewer hides', async () => {
    const { viewer, engine, boxes } = await open();
    const session = viewer.createMarkSession();
    await session.show([at('A2'), at('A1:A2')]);
    const hide = (hidden: boolean) => {
      engine.setBandHidden('row', 2, hidden);
      GridGeometry.invalidate(engine.currentWorksheet as Worksheet);
    };
    hide(true);
    expect(await session.reveal(0)).toMatchObject({ status: 'not-drawn' });
    expect(boxes()).toEqual(['plain']);
    expect(session.getClientRects(0)).toEqual([]);
    hide(false);
    expect(await session.reveal(0)).toMatchObject({ status: 'shown' });
  });

  it('keeps the marks while hidden sheets are left out', async () => {
    const { viewer, boxes } = await open({ hidden: ['One', 'Two'] });
    const session = viewer.createMarkSession();
    expect((await session.show([at('A1', 'Two'), at('A1', 'Three'), at('A1')])).map(({ status }) => status)).toEqual(Array(3).fill('shown'));
    expect(boxes()).toEqual(['plain']);
    await viewer.setHiddenSheetMode('skip');
    expect(viewer.sheetIndex).toBe(2);
    expect(boxes()).toEqual(['plain']);
    expect(await session.reveal(0)).toMatchObject({ status: 'not-drawn' });
    expect(viewer.sheetIndex).toBe(2);
    expect((await session.show([at('A1')]))[0]).toEqual({ markIndex: 0, place: at('A1'), status: 'not-drawn' });
    await viewer.setHiddenSheetMode('show');
    expect(await session.reveal(0)).toMatchObject({ status: 'shown' });
    expect(viewer.sheetIndex).toBe(0);
  });

  it('finds the other places beside malformed ones', async () => {
    const { viewer } = await open({ names: ['One', 'Same', 'Same', 'Chart'], change: (sheets) => { sheets[3].isChartSheet = true; } });
    const malformed = [null, 5, {}, { sheet: 'One' }, { ref: 'A1' }, { sheet: 'One', ref: 5 }, { sheet: null, ref: 'A1' }, at('A1', 'Chart')];
    const found = await viewer.createMarkSession().show([...malformed as XlsxPlace[], at('A1', 'Same'), at('A1')]);
    expect(found.map(({ status }) => status)).toEqual([...malformed.map(() => 'not-found'), 'ambiguous', 'shown']);
  });

  it('answers only the last call', async () => {
    const { viewer, boxes, load } = await open();
    const session = viewer.createMarkSession();
    const replaced = session.show([at('A1')]);
    const last = session.show([at('B1'), at('C1', 'Two')]);
    expect(await replaced).toEqual([]);
    expect(await last).toHaveLength(2);
    const earlier = session.reveal(1);
    expect(await session.reveal(0)).toMatchObject({ location: { ref: 'B1' } });
    expect(await earlier).toBeNull();
    expect(viewer.sheetIndex).toBe(0);
    const moved = session.reveal(1);
    await viewer.findText('alpha');
    await viewer.findNext();
    expect(await moved).toBeNull();
    viewer.clearFind();

    const dropped = session.show([at('A1')]);
    await load();
    expect(await dropped).toEqual([]);
    expect(boxes()).toEqual([]);
    expect(await session.reveal(0)).toBeNull();
    await session.show([at('A1')]);
    session.clear();
    expect(boxes()).toEqual([]);
    await session.show([at('A1')]);
    session.dispose();
    expect([boxes(), await session.show([at('A1')]), await session.reveal(0), session.getClientRects(0)]).toEqual([[], [], null, []]);
    const other = viewer.createMarkSession();
    await other.show([at('A1')]);
    viewer.destroy();
    expect([await other.show([at('A1')]), await other.reveal(0), other.getClientRects(0)]).toEqual([[], null, []]);
  });

  it('leaves the viewer where a later call put it, at whatever step of a reveal', async () => {
    const { viewer } = await open();
    const place = at('T60', 'Two');
    for (const [replace, sheet] of [
      ['goToSheet', 2], ['clear', 0], ['dispose', 0], ['show', 0], ['reveal', 0],
    ] as const) for (let steps = 0; steps < 30; steps++) {
      await viewer.goToSheet(0);
      const session = viewer.createMarkSession();
      await session.show([place]);
      const revealed = session.reveal(0);
      for (let step = 0; step < steps; step++) await Promise.resolve();
      const arrived = viewer.sheetIndex === 1;
      if (replace === 'goToSheet') await viewer.goToSheet(2);
      else if (replace === 'show') expect(await session.show([place])).toHaveLength(1);
      else if (replace === 'reveal') expect(await session.reveal(5)).toBeNull();
      else session[replace]();
      const match = await revealed;
      expect([replace, steps, viewer.sheetIndex]).toEqual([replace, steps, arrived && replace !== 'goToSheet' ? 1 : sheet]);
      if (!arrived) expect(match).toBeNull();
      session.dispose();
    }
    const session = viewer.createMarkSession();
    for (let steps = 0; steps < 30; steps++) {
      const first = session.show([place]);
      for (let step = 0; step < steps; step++) await Promise.resolve();
      const second = session.show([place]);
      expect([0, 1]).toContain((await first).length);
      expect(await second).toHaveLength(1);
    }
  });

  it('reads the extent of a sheet once for all its marks', async () => {
    let reads = 0;
    const { viewer } = await open({ change: ([sheet]) => {
      const { rows } = sheet;
      Object.defineProperty(sheet, 'rows', { enumerable: true, get: () => { reads++; return rows; } });
    } });
    const session = viewer.createMarkSession();
    const readsFor = async (count: number) => {
      reads = 0;
      await session.show(Array.from({ length: count }, () => at('A1')));
      return reads;
    };
    expect(await readsFor(50)).toBe(await readsFor(1));
  });

  it('does not take cells for shown that the frozen ones leave no room for', async () => {
    const { viewer } = await open({ change: ([sheet]) => { sheet.freezeRows = 1; sheet.freezeCols = 20; } });
    const session = viewer.createMarkSession();
    const statuses = async () => (await session.show([at('A1'), at('S1'), at('W1'), at('A30')])).map(({ status }) => status);
    expect(await statuses()).toEqual(['shown', 'not-drawn', 'not-drawn', 'shown']);
    expect(session.getClientRects(0)).toHaveLength(1);
    expect(session.getClientRects(2)).toEqual([]);
  });

  it('goes to the first cells of a range that scroll, past frozen ones', async () => {
    const cells = (sheet: Worksheet) => {
      sheet.rows.push({ index: 200, cells: [{ row: 200, col: 40, value: { type: 'text', text: 'end' } }] } as never);
    };
    for (const [freezeRows, freezeCols] of [[1, 0], [0, 1], [2, 2]]) {
      const { viewer } = await open({ change: ([sheet]) => { cells(sheet); Object.assign(sheet, { freezeRows, freezeCols }); } });
      const session = viewer.createMarkSession();
      const refs = ['B:B', '5:5', 'A1:D200', 'A1:AN4', 'A1:AN200'];
      await session.show([...refs.map((ref) => at(ref)), at('A1:B2')]);
      for (const [index, ref] of refs.entries()) {
        await viewer.setViewportOffset({ x: 0, y: 0 });
        expect(await session.reveal(index)).toMatchObject({ status: 'shown' });
        expect([ref, viewer.getViewportOffset()]).toEqual([ref, { x: 0, y: 0 }]);
        // Back to the start of what scrolls, in the directions that the range fills.
        const far = { x: 900, y: 1500 };
        await viewer.setViewportOffset(far);
        await session.reveal(index);
        const { x, y } = viewer.getViewportOffset();
        expect([ref, x < far.x, y < far.y]).toEqual([ref, !(ref === 'B:B' && freezeCols === 2), true]);
      }
      if (freezeRows === 2) {
        await viewer.setViewportOffset({ x: 900, y: 1500 });
        await session.reveal(refs.length);
        expect(viewer.getViewportOffset()).toEqual({ x: 900, y: 1500 });
      }
    }
  });

  it('measures the viewport once for all marks, and draws only those in view', async () => {
    const { viewer, engine, boxes } = await open({ change: ([sheet]) => {
      sheet.freezeRows = 2;
      sheet.rows.push({ index: 3000, cells: [] } as never);
    } });
    const session = viewer.createMarkSession();
    await session.show(Array.from({ length: 2000 }, (_, index) => at(`A${index + 1}`)));
    await viewer.setViewportOffset({ x: 0, y: 2000 });
    const { host } = engine.finder as unknown as { host: { cellRect(row: number, col: number): unknown; scrollOffset(): unknown } };
    const cellRect = vi.spyOn(host, 'cellRect');
    const scrollOffset = vi.spyOn(host, 'scrollOffset');
    (engine.finder as unknown as { updateOverlay(): void }).updateOverlay();
    // Two frozen rows, and 27 of 20 px in the rest of the 580, the last cut off.
    const drawn = boxes().length;
    expect(drawn).toBeGreaterThanOrEqual(29);
    expect(drawn).toBeLessThan(32);
    expect(cellRect.mock.calls.length).toBeLessThan(80);
    expect(scrollOffset).toHaveBeenCalledTimes(1);
  });

  it('grows a range by the merged cells that it touches, but not whole rows and columns', async () => {
    const { viewer } = await open({ change: ([sheet]) => {
      // The range touches the first one only when it has grown by the second.
      sheet.mergeCells = [{ top: 4, left: 3, bottom: 4, right: 4 }, { top: 3, left: 2, bottom: 4, right: 2 }];
    } });
    const session = viewer.createMarkSession();
    await session.show([at('B2:C3'), at('B2:D4'), at('3:3'), at('D:D'), at('A3'), at('D1')]);
    const [[grown], [same], [row], [column], [rowHeight], [columnWidth]] = [0, 1, 2, 3, 4, 5].map((index) => session.getClientRects(index));
    expect(grown).toEqual(same);
    expect(row).toMatchObject({ y: rowHeight.y, height: rowHeight.height });
    expect(column).toMatchObject({ x: columnWidth.x, width: columnWidth.width });
  });

  it('opens a box at the side where the cells go on, also from right to left', async () => {
    for (const rtl of [false, true]) {
      const { viewer, engine } = await open({ change: ([sheet]) => { sheet.rightToLeft = rtl; } });
      const session = viewer.createMarkSession();
      await session.show([at('B2:Z2')]);
      const { borderTop, borderBottom, borderLeft, borderRight } = engine.finder.host.overlayHost.find.children[0].style;
      const line = '2px solid plain';
      expect([borderTop, borderBottom, rtl ? borderRight : borderLeft]).toEqual([line, line, line]);
      expect((rtl ? borderLeft : borderRight) ?? '').toBe('');
    }
  });

  it('draws nothing on a sheet that could not be read or is left out', async () => {
    const { viewer, boxes } = await open({ hidden: ['One'], change: (sheets) => { sheets[1].parseError = 'broken'; } });
    const session = viewer.createMarkSession();
    expect((await session.show([at('A1'), at('A1', 'Two')])).map(({ status }) => status)).toEqual(['shown', 'not-drawn']);
    expect(session.getClientRects(0)).toHaveLength(1);
    // Before the next sheet is there.
    const left = viewer.setHiddenSheetMode('skip');
    expect([viewer.sheetIndex, boxes(), session.getClientRects(0)]).toEqual([0, [], []]);
    await left;
  });

  it('shows the start of cells that do not all fit', async () => {
    const { viewer } = await open({ change: ([sheet]) => {
      // Row 8, the last of the frozen ones, is hidden.
      sheet.freezeRows = 8;
      sheet.rows.push({ index: 300, cells: [{ row: 300, col: 40, value: { type: 'text', text: 'end' } }] } as never);
    } });
    const session = viewer.createMarkSession();
    await session.show([at('A100:A290'), at('A8:A290'), at('A100'), at('A9')]);
    for (const [range, start] of [[0, 2], [1, 3]]) {
      for (const y of [0, 3000]) {
        await viewer.setViewportOffset({ x: 0, y });
        await session.reveal(range);
        const [first] = session.getClientRects(start);
        expect([range, y, first?.height]).toEqual([range, y, 20]);
        expect(session.getClientRects(range)[0].y).toBe(first.y);
      }
    }
  });

  it('rejects when a sheet cannot be read, and looks it up again', async () => {
    const { viewer, read } = await open();
    const session = viewer.createMarkSession();
    read().mockRejectedValueOnce(new Error('broken'));
    await expect(session.show([at('A1')])).rejects.toThrow('broken');
    expect(await session.reveal(0)).toMatchObject({ status: 'shown' });
  });
});

it('keeps marks that are made before a lent workbook shows a sheet', async () => {
  installDom();
  const canvas = makeEl('canvas');
  makeContainer().appendChild(canvas);
  const viewer = XlsxSheetViewer.fromWorkbook(canvas as unknown as HTMLCanvasElement, workbook().workbook);
  const { engine } = viewer as unknown as { engine: { canvasArea: FakeEl; renderCurrentSheet(): Promise<void>; committedFrameCount: number } };
  Object.assign(engine.canvasArea, { clientWidth: 800, clientHeight: 600 });
  engine.renderCurrentSheet = async () => { engine.committedFrameCount++; };
  const session = viewer.createMarkSession();
  expect(await session.show([at('A1', 'Two')])).toMatchObject([{ status: 'shown' }]);
  await viewer.goToSheet(0);
  expect(await session.reveal(0)).toMatchObject({ status: 'shown' });
});

it.each(['B7', 'B2:D9', '2:4', '3:3', 'B:D', 'AA:AA', '1:1048576'])('names the area %s as it reads it', (ref) => {
  expect(selectionAreaReference(selectionStateFromReference(ref)!.areas[0])).toBe(ref);
});
it('names a whole sheet', () => expect(selectionAreaReference({ kind: 'sheet' })).toBe('1:1048576'));
