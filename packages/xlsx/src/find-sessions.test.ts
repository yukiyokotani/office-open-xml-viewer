import { afterEach, describe, expect, it, vi } from 'vitest';
import { findSessionContract, type FindSessionFixture } from '@silurus/ooxml-core/testing/find-session-contract';
import type { Worksheet } from './types.js';
import { XlsxSheetViewer, XlsxViewer } from './viewer.js';
import { installDom, makeContainer, makeEl, type FakeEl } from './viewer-destroy-test-dom.js';
import { XlsxWorkbook, loadXlsxSheetSource, xlsxCellDisplayTexts } from './workbook.js';

afterEach(() => {
  vi.unstubAllGlobals();
  vi.restoreAllMocks();
});

const findHighlightColors = { match: 'plain', active: 'active' };

/** Sheets with 'alpha beta' in A1 and A2, hidden where `hidden` says so. */
function workbook(hidden: readonly boolean[] = [false]): XlsxWorkbook {
  const sheetNames = hidden.map((_, sheet) => String.fromCharCode(65 + sheet));
  const sheets = sheetNames.map((name) => ({
    name, colWidths: {}, rowHeights: {}, defaultColWidth: 64, defaultRowHeight: 20, mergeCells: [],
    freezeRows: 0, freezeCols: 0, conditionalFormats: [], charts: [], images: [], shapeGroups: [],
    rows: [1, 2].map((index) => ({
      index, cells: [{ row: index, col: 1, value: { type: 'text', text: 'alpha beta' } }],
    })),
  }) as unknown as Worksheet);
  return {
    mode: 'main',
    sheetNames,
    sheetCount: sheetNames.length,
    tabColors: [],
    isHidden: (sheet: number) => hidden[sheet],
    acquireWorksheetLease: async (sheet: number) => ({ worksheet: sheets[sheet], release: vi.fn() }),
    acquireWorksheetPreviewLease: async (sheet: number) => ({
      worksheet: sheets[sheet], release: vi.fn(), partial: false, completion: Promise.resolve(sheets[sheet]),
    }),
    retainWorksheetReference: async () => vi.fn(),
    [xlsxCellDisplayTexts]: () => (cell: { value: { text: string } }) => ({ text: cell.value.text }),
    destroy: vi.fn(),
  } as unknown as XlsxWorkbook;
}

/** Load a workbook into a viewer whose painting is replaced by doubles. */
async function fixture(
  viewer: XlsxViewer | XlsxSheetViewer, hidden?: readonly boolean[],
): Promise<FindSessionFixture> {
  const engine = ((viewer as unknown as { engine?: unknown }).engine ?? viewer) as Record<string, unknown> & {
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
  }
  const load = async () => {
    vi.spyOn(XlsxWorkbook, loadXlsxSheetSource).mockResolvedValue(workbook(hidden));
    await viewer.load(new ArrayBuffer(0));
  };
  await load();
  return {
    viewer,
    boxes: () => engine.finder.host.overlayHost.find.children.map((box) => box.style.background),
    drops: { 'a new load': load },
  };
}

const open = {
  XlsxViewer: (hidden?: readonly boolean[]) => {
    installDom();
    return fixture(new XlsxViewer(makeContainer() as unknown as HTMLElement, { findHighlightColors }), hidden);
  },
  XlsxSheetViewer: (hidden?: readonly boolean[]) => {
    installDom();
    const parent = makeContainer();
    const canvas = makeEl('canvas');
    parent.appendChild(canvas);
    return fixture(new XlsxSheetViewer(canvas as unknown as HTMLCanvasElement, { findHighlightColors }), hidden);
  },
};

it('lets go of a borrowed workbook with the viewer, whoever keeps a session', async () => {
  installDom();
  const source = workbook();
  const viewer = XlsxViewer.fromWorkbook(makeContainer() as unknown as HTMLElement, source);
  const session = viewer.createFindSession();
  await session.find('alpha');
  const { finder } = viewer as unknown as { finder: { searchedWorkbook: unknown; host: { workbook(): unknown } } };
  expect(finder.searchedWorkbook).toBe(source);
  viewer.destroy();
  expect([finder.searchedWorkbook, finder.host.workbook()]).toEqual([null, null]);
  expect(await session.find('alpha')).toEqual([]);
});

describe.each(['XlsxViewer', 'XlsxSheetViewer'] as const)('find sessions in %s', (name) => {
  findSessionContract(async () => ({ ...await open[name](), closedAfterDestroy: name === 'XlsxSheetViewer' }));

  it('boxes a cell once per session, in the colour of its first match there', async () => {
    const { viewer, boxes } = await open[name]();
    const session = viewer.createFindSession();
    await session.find([{ text: 'beta', color: 'blue' }, { text: 'alpha', color: 'red' }]);
    await viewer.findText('a');
    expect(boxes()).toEqual(['red', 'red', 'plain', 'plain']);
    await session.next();
    // The second match of A1 is the active one: the cell is, whatever its colour.
    expect(await session.next()).toMatchObject({ matchIndex: 1, term: 0, color: 'blue' });
    expect(boxes()).toEqual(['red', 'plain', 'plain', 'active']);
    viewer.destroy();
  });

  it('leaves hidden sheets out of every session while they are skipped', async () => {
    const { viewer, boxes } = await open[name]([false, true, false]);
    const xlsx = viewer as unknown as XlsxViewer;
    const session = xlsx.createFindSession();
    const sheets = async () => Promise.all([xlsx.findText('alpha'), session.find('beta')])
      .then((found) => found.map((matches) => [...new Set(matches.map((match) => match.location.sheet))]));
    expect(await sheets()).toEqual([[0, 1, 2], [0, 1, 2]]);
    await xlsx.setHiddenSheetMode('dim');
    expect(boxes()).toHaveLength(4);
    await xlsx.setHiddenSheetMode('skip');
    expect(boxes()).toEqual([]);
    expect(await xlsx.findNext()).toBeNull();
    expect(await sheets()).toEqual([[0, 2], [0, 2]]);
    expect(boxes()).toHaveLength(4);
    await xlsx.setHiddenSheetMode('show');
    expect(boxes()).toEqual([]);
    expect(await sheets()).toEqual([[0, 1, 2], [0, 1, 2]]);
    viewer.destroy();
  });

  it('searches a workbook whose sheets are all hidden', async () => {
    const { viewer } = await open[name]([true, true]);
    await (viewer as unknown as XlsxViewer).setHiddenSheetMode('skip');
    expect(await viewer.findText('alpha')).toHaveLength(4);
    viewer.destroy();
  });
});
