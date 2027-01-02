import { afterEach, describe, expect, it, vi } from 'vitest';
import type { XlsxRangeSelectionContext, XlsxSelectionState } from './selection.js';
import type { Worksheet, XlsxComment } from './types.js';
import { installDom, makeContainer, makeEl, type FakeEl } from './viewer-destroy-test-dom.js';
import { GridGeometry } from './internal/grid-geometry.js';
import { XlsxSheetViewer, type XlsxSheetViewerOptions } from './viewer.js';

afterEach(() => {
  vi.unstubAllGlobals();
  vi.restoreAllMocks();
});

const cells = (top: number, left: number, bottom = top, right = left) => ({ kind: 'cells' as const, top, left, bottom, right });

/** A viewer of a sheet on which C3:E6 is merged, and F6:F8, which touches it
 *  only from the side, with text in C3. */
function open(change: Partial<Worksheet> = {}, options: XlsxSheetViewerOptions = {}) {
  installDom();
  const canvas = makeEl('canvas');
  makeContainer().appendChild(canvas);
  const states: (XlsxSelectionState | null)[] = [];
  const viewer = new XlsxSheetViewer(canvas as unknown as HTMLCanvasElement, {
    onSelectionStateChange: (state) => { states.push(state); },
    ...options,
  });
  const engine = (viewer as unknown as { engine: {
    currentWorksheet: Worksheet; canvasArea: FakeEl; scrollHost: FakeEl; overlayHost: { selection: FakeEl };
    _cellRect(row: number, col: number): { x: number; y: number; w: number; h: number };
    screenX(x: number, w: number): number;
    displayedViewportOffset(): { x: number; y: number };
  } }).engine;
  engine.currentWorksheet = {
    name: 'Merged', colWidths: {}, rowHeights: {}, defaultColWidth: 8, defaultRowHeight: 15,
    mergeCells: [{ top: 3, left: 3, bottom: 6, right: 5 }, { top: 6, left: 6, bottom: 8, right: 6 }],
    freezeRows: 0, freezeCols: 0, conditionalFormats: [], charts: [], images: [], shapeGroups: [],
    rows: [{ index: 3, cells: [{ row: 3, col: 3, value: { type: 'text', text: 'title' } }] }],
    ...change,
  } as unknown as Worksheet;
  for (const element of [engine.canvasArea, engine.scrollHost]) Object.assign(element, { clientWidth: 1_000, clientHeight: 600 });
  const point = (row: number, col: number) => {
    const { x, y, w, h } = engine._cellRect(row, col);
    return { clientX: engine.screenX(x, w) + w / 2, clientY: y + h / 2 };
  };
  const send = (type: string, row: number, col: number, more: object = {}) => engine.scrollHost.dispatch(type, {
    ...point(row, col), button: 0, buttons: 1, pointerId: 1, pointerType: 'mouse', shiftKey: false, ctrlKey: false, metaKey: false,
    preventDefault: vi.fn(), ...more,
  });
  return {
    viewer, engine, states, send,
    click(row: number, col: number, more?: object) { send('pointerdown', row, col, more); send('pointerup', row, col, more); },
    key: (key: string) => engine.scrollHost.dispatch('keydown', {
      key, ctrlKey: false, metaKey: false, altKey: false, shiftKey: false, defaultPrevented: false, isComposing: false,
      preventDefault: vi.fn(), target: engine.scrollHost,
    }),
    svg(attribute: string): FakeEl[] {
      const found: FakeEl[] = [];
      const visit = (element: FakeEl) => {
        if (element.getAttribute?.(attribute) != null) found.push(element);
        element.children?.forEach(visit);
      };
      visit(engine.overlayHost.selection);
      return found;
    },
  };
}

type Internals = { engine: {
  hyperlinks: { build(ws: Worksheet): void };
  comments: { popup: FakeEl; show(cell: object, comment: XlsxComment): Promise<void>; setComments(comments: readonly XlsxComment[]): void };
} };

const merged = { areas: [cells(3, 3, 6, 5)], activeAreaIndex: 0, activeCell: { row: 3, col: 3 }, extensionAnchor: { row: 3, col: 3 } };

describe('selecting merged cells', () => {
  it('selects all of it at a click or tap anywhere in it, with the first cell active', () => {
    const { viewer, click, states } = open();
    for (const pointerType of ['mouse', 'touch', 'pen']) for (const [row, col] of [[3, 3], [4, 4], [6, 5]]) {
      click(1, 1);
      click(row, col, { pointerType });
      expect(viewer.selectionState).toEqual(merged);
      expect(states.at(-1)).toEqual(merged);
    }
    expect(viewer.getSelectionContext()).toMatchObject({
      selection: merged, places: [{ sheet: 'Merged', ref: 'C3:E6' }], coordinateCountUpperBound: 12,
      cells: [{ address: { row: 3, col: 3 } }],
    });
  });

  it('widens a drag until it cuts none, and narrows it again', () => {
    const { viewer, send } = open();
    send('pointerdown', 2, 2);
    const dragged = (row: number, col: number) => { send('pointermove', row, col); return viewer.selectionState?.areas; };
    expect(dragged(2, 3)).toEqual([cells(2, 2, 2, 3)]);
    expect(dragged(3, 3)).toEqual([cells(2, 2, 6, 5)]);
    // Row 6 is in the area now, but not F6.
    expect(dragged(2, 6)).toEqual([cells(2, 2, 2, 6)]);
    // All of C3:E6, and with its last row all of F6:F8.
    expect(dragged(3, 6)).toEqual([cells(2, 2, 8, 6)]);
    expect(dragged(2, 3)).toEqual([cells(2, 2, 2, 3)]);
    expect(dragged(2, 2)).toEqual([cells(2, 2)]);
    expect(viewer.selectionState).toMatchObject({ activeCell: { row: 2, col: 2 }, extensionAnchor: { row: 2, col: 2 } });
    send('pointerup', 2, 2);
  });

  it('notifies of a drag within one merged cell once', () => {
    const { send, states } = open();
    send('pointerdown', 4, 4);
    for (const [row, col] of [[4, 5], [5, 5], [3, 3]]) send('pointermove', row, col);
    expect(states).toEqual([merged]);
  });

  it('extends with Shift from the merged cell to either side', () => {
    const { viewer, click } = open();
    click(5, 4);
    click(1, 1, { shiftKey: true });
    expect(viewer.selectionState).toEqual({ ...merged, areas: [cells(1, 1, 6, 5)] });
    click(9, 4, { shiftKey: true });
    expect(viewer.selectionState).toEqual({ ...merged, areas: [cells(3, 3, 9, 5)] });
  });

  it('adds it as one area, and only once', () => {
    const { viewer, click } = open();
    click(1, 1);
    click(5, 5, { ctrlKey: true });
    click(4, 3, { ctrlKey: true });
    expect(viewer.selectionState).toEqual({ ...merged, areas: [cells(1, 1), cells(3, 3, 6, 5)], activeAreaIndex: 1 });
    viewer.setSelection({
      areas: [cells(4, 4), cells(1, 1), cells(5, 5)], activeAreaIndex: 2, activeCell: { row: 5, col: 5 }, extensionAnchor: { row: 5, col: 5 },
    });
    expect(viewer.selectionState).toEqual({ ...merged, areas: [cells(3, 3, 6, 5), cells(1, 1)] });
  });

  it('enters and leaves it in one step with the arrow keys', () => {
    for (const rightToLeft of [false, true]) {
      const { viewer, key } = open({ rightToLeft });
      const [before, after] = rightToLeft ? ['ArrowRight', 'ArrowLeft'] : ['ArrowLeft', 'ArrowRight'];
      for (const [from, press, to] of [
        ['B4', after, 'F3'], ['F5', before, 'B3'], ['D2', 'ArrowDown', 'C7'], ['E7', 'ArrowUp', 'C2'],
      ]) {
        viewer.setSelection(from);
        key(press);
        expect(viewer.selectionState).toEqual(merged);
        key(press);
        const [{ ref }] = (viewer.getSelectionContext() as XlsxRangeSelectionContext).places;
        expect([from, ref]).toEqual([from, to]);
      }
    }
  });

  it('keeps whole rows and columns, which extend from themselves', () => {
    const { viewer, engine, send } = open();
    viewer.setSelection('D:D');
    expect(viewer.selectionState).toMatchObject({ areas: [{ kind: 'columns', firstColumn: 4, lastColumn: 4 }], activeCell: { row: 1, col: 4 } });
    const header = (type: string, row: number) => send(type, row, 1, { clientX: 3 });
    engine.currentWorksheet.mergeCells = [{ top: 3, left: 1, bottom: 6, right: 2 }];
    header('pointerdown', 4);
    header('pointermove', 2);
    header('pointermove', 7);
    expect(viewer.selectionState).toMatchObject({
      areas: [{ kind: 'rows', firstRow: 4, lastRow: 7 }], activeCell: { row: 4, col: 1 }, extensionAnchor: { row: 4, col: 1 },
    });
    header('pointermove', 4);
    expect(viewer.selectionState).toMatchObject({ areas: [{ kind: 'rows', firstRow: 4, lastRow: 4 }] });
    send('pointerup', 4, 1);
    const columns = (type: string, col: number) => send(type, 1, col, { clientY: 3 });
    for (const [type, col] of [['pointerdown', 4], ['pointermove', 6], ['pointermove', 4]] as const) columns(type, col);
    expect(viewer.selectionState).toMatchObject({ areas: [{ kind: 'columns', firstColumn: 4, lastColumn: 4 }] });
    // A whole row as cells is one too.
    engine.currentWorksheet.mergeCells = [{ top: 3, left: 3, bottom: 6, right: 5 }];
    const row = { areas: [cells(4, 1, 4, 16_384)], activeAreaIndex: 0, activeCell: { row: 4, col: 4 }, extensionAnchor: { row: 4, col: 4 } };
    viewer.setSelection(row);
    expect(viewer.selectionState).toEqual(row);
  });

  it('copies all of it, and sets what the application names', async () => {
    const { viewer } = open();
    const writeText = vi.fn(async () => {});
    Object.assign(document.defaultView!, { navigator: { clipboard: { writeText } } });
    viewer.setSelection('D5');
    expect(viewer.selectionState).toEqual(merged);
    expect(await viewer.copySelection()).toMatchObject({ status: 'copied', cellCount: 12 });
    expect(writeText).toHaveBeenCalledWith('title\t\t\n\t\t\n\t\t\n\t\t');
    viewer.setSelection('F7');
    expect(viewer.selectionState?.areas).toEqual([cells(6, 6, 8, 6)]);
    viewer.setSelection('E6:F6');
    expect(viewer.selectionState?.areas).toEqual([cells(3, 3, 8, 6)]);
    expect(() => viewer.setSelection({ ...merged, areas: [cells(4, 4)] })).toThrow(RangeError);
  });

  it('puts the button of a list beside all of it', () => {
    const { viewer, engine, svg } = open({
      dataValidations: [{ sqref: 'C3:E6', validationType: 'list', formula1: '"a,b"' }],
    });
    viewer.setSelection('D5');
    const beside = () => {
      const last = engine._cellRect(3, 5);
      expect(svg('data-xlsx-validation-dropdown')[0].style.cssText).toContain(`left:${last.x + last.w}px;top:${last.y}px;`);
    };
    beside();
    // Column C stays in view while D and E scroll away behind it.
    Object.assign(engine.currentWorksheet, { freezeCols: 3, freezeRows: 3 });
    GridGeometry.invalidate(engine.currentWorksheet);
    const scrolled = (x: number) => {
      engine.displayedViewportOffset = () => ({ x, y: 0 });
      viewer.setSelection(null);
      viewer.setSelection('D5');
    };
    scrolled(30);
    beside();
    scrolled(2_000);
    const first = engine._cellRect(3, 3);
    expect(svg('data-xlsx-validation-dropdown')[0].style.cssText).toContain(`left:${first.x + first.w}px;top:${first.y}px;`);
  });

  it('outlines and leaves unshaded all of it, across frozen panes and from right to left', () => {
    for (const rightToLeft of [false, true]) {
      const { viewer, engine, svg } = open({ rightToLeft, freezeRows: 4, freezeCols: 3 });
      viewer.setSelection('D5');
      const first = engine._cellRect(3, 3);
      const last = engine._cellRect(6, 5);
      const width = last.x + last.w - first.x;
      const box = { x: engine.screenX(first.x, width), y: first.y, x2: engine.screenX(first.x, width) + width, y2: last.y + last.h };
      const parts = svg('data-xlsx-active-cell-cutout').map((part) => {
        const [x, y, w, h] = ['x', 'y', 'width', 'height'].map((name) => Number(part.getAttribute(name)));
        return { x, y, x2: x + w, y2: y + h };
      });
      expect(parts).toHaveLength(4);
      const numbers = [...svg('data-xlsx-selection-border')[0].getAttribute('d')!.matchAll(/(-?[\d.]+) (-?[\d.]+)/g)];
      for (const points of [parts.flatMap(({ x, y, x2, y2 }) => [[x, y], [x2, y2]]), numbers.map(([, x, y]) => [Number(x), Number(y)])]) {
        expect({
          x: Math.min(...points.map(([x]) => x)), y: Math.min(...points.map(([, y]) => y)),
          x2: Math.max(...points.map(([x]) => x)), y2: Math.max(...points.map(([, y]) => y)),
        }).toEqual(box);
      }
      // Among several areas the line around it does not run along the seams.
      viewer.setSelection({ ...merged, areas: [cells(3, 3), cells(1, 1)] });
      const [line, ...more] = svg('data-xlsx-active-cell-border');
      expect(more).toEqual([]);
      expect(line.getAttribute('d')!.match(/[HV]/g)!.sort().join('')).toBe('HHVV');
    }
  });

  it('opens its link from anywhere in it, by mouse and by tap', () => {
    const onHyperlinkClick = vi.fn();
    const { viewer, engine, click, send } = open({
      hyperlinks: [{ row: 3, col: 3, url: 'https://a.test/' }, { row: 7, col: 6, url: 'https://b.test/' }],
    }, { onHyperlinkClick });
    const { hyperlinks } = (viewer as unknown as Internals).engine;
    hyperlinks.build(engine.currentWorksheet);
    const opened = () => onHyperlinkClick.mock.calls.splice(0).map(([{ url }]) => url);
    for (const pointerType of ['mouse', 'touch']) {
      for (const [row, col] of [[3, 3], [4, 4], [6, 5]]) {
        click(row, col, { pointerType });
        expect(opened()).toEqual(['https://a.test/']);
      }
      // A link that the file has on a covered cell still works there.
      click(7, 6, { pointerType });
      expect(opened()).toEqual(['https://b.test/']);
      click(7, 5, { pointerType });
      expect(opened()).toEqual([]);
    }
    // Press and release on two cells of it, which are less than a slop apart.
    const { y, h } = engine._cellRect(4, 3);
    const across = (up: number) => {
      send('pointerdown', 4, 3, { clientY: y + h - 2 });
      send('pointerup', 4, 3, { clientY: y + h + up });
      return opened();
    };
    expect(across(2)).toEqual(['https://a.test/']);
    hyperlinks.build({ ...engine.currentWorksheet, hyperlinks: [{ row: 4, col: 3, url: 'https://c.test/' }] });
    expect(across(2)).toEqual([]);
    expect(across(-1)).toEqual(['https://c.test/']);
    hyperlinks.build(engine.currentWorksheet);
    const cursor = (row: number, col: number) => { send('pointermove', row, col); return engine.scrollHost.style.cursor; };
    expect([cursor(4, 4), cursor(7, 5), cursor(6, 5)]).toEqual(['pointer', '', 'pointer']);
  });

  it('shows its comment from anywhere in it, beside all of it', async () => {
    vi.useFakeTimers();
    try {
      const { viewer, engine, click, send } = open();
      const { comments } = (viewer as unknown as Internals).engine;
      comments.setComments([{ cellRef: 'C3', text: 'note' }]);
      const shown = async () => {
        await vi.waitFor(() => expect(comments.popup.style.display).not.toBe('none'));
        return comments.popup.style.left;
      };
      const last = engine._cellRect(3, 5);
      send('pointermove', 5, 4);
      await vi.advanceTimersByTimeAsync(100);
      // Another cell of it does not start the wait again.
      send('pointermove', 4, 5);
      const { show } = comments;
      const shows = vi.spyOn(comments, 'show');
      await vi.advanceTimersByTimeAsync(60);
      expect(shows).toHaveBeenCalledOnce();
      comments.show = show;
      expect(Number.parseFloat(await shown())).toBeGreaterThanOrEqual(last.x + last.w);
      send('pointermove', 7, 5);
      expect(comments.popup.style.display).toBe('none');
      click(6, 5, { pointerType: 'touch' });
      expect(Number.parseFloat(await shown())).toBeGreaterThanOrEqual(last.x + last.w);
      // A tap on a header closes it.
      click(1, 8, { pointerType: 'touch', clientY: 3 });
      expect(viewer.selectionState?.areas).toEqual([{ kind: 'columns', firstColumn: 8, lastColumn: 8 }]);
      expect(comments.popup.style.display).toBe('none');
    } finally {
      vi.useRealTimers();
    }
  });
});
