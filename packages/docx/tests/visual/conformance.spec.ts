import { expect, test } from '@playwright/test';
import { CONFORMANCE_CASES } from '../../src/conformance/cases.js';
import { readFileSync } from 'node:fs';
const mainSpacingStreams = JSON.parse(readFileSync(
  new URL('../../src/spacing-arithmetic-main.json', import.meta.url), 'utf8',
));

interface BrowserConformanceReport {
  readonly caseId: string;
  readonly expected: (typeof CONFORMANCE_CASES)[number]['expected'];
  readonly pageCount: number;
  readonly mainSizes: readonly { widthPt: number; heightPt: number }[];
  readonly workerSizes: readonly { widthPt: number; heightPt: number }[];
  readonly runsFinite: boolean;
  readonly targetTextPresent: boolean;
  readonly cloneSafe: boolean;
  readonly layoutFingerprint: string;
  readonly mainWorkerParity: {
    readonly pageCount: boolean;
    readonly sizes: boolean;
    readonly runs: boolean;
  };
  readonly authoredGeometry: {
    readonly pageBoxes: readonly {
      readonly widthPt: number;
      readonly heightPt: number;
      readonly contentTopPt: number;
      readonly contentBottomPt: number;
    }[];
    readonly tables: readonly {
      readonly id: string;
      readonly columnWidthsPt: readonly number[];
      readonly borderEndpoints: readonly (readonly number[])[];
    }[];
    readonly drawings: readonly {
      readonly id: string;
      readonly widthPt: number;
      readonly heightPt: number;
    }[];
  };
}

test('fractional unchanged-text paint and advances equal main bit for bit', async ({ page }) => {
  await page.goto('/tests/visual/conformance-fixture.html');
  const streams = await page.evaluate(async () => {
    const { spacingFixtures, recordSpacingFixture } = await import('/src/test-support/spacing-arithmetic.test-support.ts');
    return Object.fromEntries(await Promise.all(spacingFixtures.map(async (fixture: { id: string }) =>
      [fixture.id, await recordSpacingFixture(fixture)])));
  });
  expect(streams).toEqual(mainSpacingStreams);
});

// #1981: what trackedCursivePieces plans must draw the joined forms, marks and
// ligatures the engine draws in the shaped run. At zero tracking the pieces
// reassemble that run, so the run itself is the expectation, whatever face the
// host has. An engine that spaces joined letters plans only letters past the
// floor; `letters` withholds that ability from the plan so that they are drawn
// here too. Marks and brackets go through the engine as it is.
test('tracked cursive pieces reassemble the shaped run', async ({ page }) => {
  await page.goto('/tests/visual/conformance-fixture.html');
  const results = await page.evaluate(async () => {
    const { trackedCursivePieces } = await import('/src/layout/cursive-tracking.ts');
    const size = 48;
    const width = 700;
    const surfaces: Record<string, () => HTMLCanvasElement | OffscreenCanvas> = {
      dom: () => Object.assign(document.createElement('canvas'), { width, height: 200 }),
      offscreen: () => new OffscreenCanvas(width, 200),
    };
    const texts = [
      ...['محمد', 'سلام', 'كتابة', 'الله', 'الإلآ'].map((text) => ({ text, letters: true })),
      ...['بِسْمِ', 'اللَّهِ', 'مُحَمَّدٌ', '(محمد)'].map((text) => ({ text, letters: false })),
    ];
    return Object.entries(surfaces).flatMap(([surface, create]) => texts.map(({ text, letters }) => {
      const open = () => {
        const ctx = create().getContext('2d') as CanvasRenderingContext2D;
        // Named faces first: a face reached by fallback may decline (WebKit).
        ctx.font = `${size}px "DejaVu Sans", FreeSerif, "Geeza Pro", sans-serif`;
        ctx.direction = 'rtl';
        ctx.textAlign = 'left';
        return ctx;
      };
      const measuring = open();
      const measure = (part: string, letterSpacingPt = 0) => {
        measuring.letterSpacing = `${letters ? 0 : letterSpacingPt}px`;
        const metrics = measuring.measureText(part);
        return {
          advancePt: metrics.width,
          xMinPt: -metrics.actualBoundingBoxLeft,
          xMaxPt: metrics.actualBoundingBoxRight,
          ascentPt: metrics.actualBoundingBoxAscent,
          descentPt: metrics.actualBoundingBoxDescent,
        };
      };
      const pieces = trackedCursivePieces({
        text, direction: 'rtl', scaleX: 1, fontSizePt: size, elongated: false,
        boxAdvancePt: measure(text).advancePt, spacingPt: () => 0, measure,
      });
      const alpha = (draw: (ctx: CanvasRenderingContext2D) => void) => {
        const ctx = open();
        draw(ctx);
        return ctx.getImageData(0, 0, width, 200).data.filter((_, index) => index % 4 === 3);
      };
      const run = alpha((ctx) => ctx.fillText(text, 100, 110));
      const joined = alpha((ctx) => pieces?.forEach((piece) => ctx.fillText(piece.text, 100 + piece.offsetPt, 110)));
      let ink = 0;
      let difference = 0;
      run.forEach((value, index) => {
        ink += value;
        difference += Math.abs(value - joined[index]!);
      });
      return { surface, text, pieces: pieces?.length ?? 0, ink, share: difference / ink };
    }));
  });
  for (const result of results) {
    expect(result.ink).toBeGreaterThan(0);
    if (result.pieces > 0) expect(result.share, JSON.stringify(result)).toBeLessThan(0.02);
  }
  expect(results.find((result) => result.text === 'محمد')!.pieces).toBe(4);
  const planned = (surface: string) =>
    results.filter((result) => result.surface === surface).map((result) => result.pieces);
  expect(planned('offscreen')).toEqual(planned('dom'));
});

for (let index = 0; index < CONFORMANCE_CASES.length; index += 1) {
  const testCase = CONFORMANCE_CASES[index]!;
  test(testCase.id, async ({ page }) => {
    test.setTimeout(60_000);
    await page.goto('/tests/visual/conformance-fixture.html');
    await page.waitForFunction(() => document.body.dataset.status === 'ready');
    await expect.poll(() => page.evaluate(() =>
      Number(document.body.dataset.caseCount))).toBe(CONFORMANCE_CASES.length);

    const report = await page.evaluate(async (caseIndex) =>
      (window as unknown as {
        runConformanceCase: (index: number) => Promise<BrowserConformanceReport>;
      }).runConformanceCase(caseIndex), index);

    expect(report.caseId).toBe(testCase.id);
    expect(report.expected).toEqual(testCase.expected);
    expect(report.pageCount).toBe(testCase.expected.pageCount);
    expect(report.mainSizes).toEqual([{
      widthPt: testCase.expected.pageWidthPt,
      heightPt: testCase.expected.pageHeightPt,
    }]);
    expect(report.workerSizes).toEqual(report.mainSizes);
    expect(report.runsFinite).toBe(true);
    expect(report.targetTextPresent).toBe(true);
    expect(report.cloneSafe).toBe(true);
    expect(report.layoutFingerprint.length).toBeGreaterThan(0);
    expect(report.mainWorkerParity).toEqual({
      pageCount: true,
      sizes: true,
      runs: true,
    });

    // These values come entirely from authored twips/EMU and page margins.
    // Native Canvas shaping is deliberately absent from this exact
    // cross-browser comparison.
    expect(report.authoredGeometry.pageBoxes).toMatchObject([{
      widthPt: 612,
      heightPt: 792,
    }]);
    const pageBox = report.authoredGeometry.pageBoxes[0]!;
    expect(pageBox.contentTopPt).toBeGreaterThanOrEqual(0);
    expect(pageBox.contentBottomPt).toBeLessThanOrEqual(pageBox.heightPt);
    expect(pageBox.contentBottomPt).toBeGreaterThan(pageBox.contentTopPt);
    expect(report.authoredGeometry.tables).toHaveLength(testCase.expected.tableDepth);
    const tableWidths = report.authoredGeometry.tables
      .flatMap(({ columnWidthsPt }) => columnWidthsPt)
      .sort((left, right) => right - left);
    expect(tableWidths).toEqual(
      testCase.expected.tableDepth === 2
        ? [360, 180]
        : testCase.expected.tableDepth === 1
          ? [360]
          : [],
    );
    for (const table of report.authoredGeometry.tables) {
      expect(table.borderEndpoints.flat().every(Number.isFinite)).toBe(true);
      const horizontalSpans = table.borderEndpoints
        .filter(([, fromY, , toY]) => fromY === toY)
        .map(([fromX, , toX]) => Math.abs(toX! - fromX!));
      expect(Math.max(...horizontalSpans)).toBe(
        table.columnWidthsPt.reduce((sum, width) => sum + width, 0),
      );
    }
    expect(report.authoredGeometry.drawings).toHaveLength(
      testCase.expected.drawingCount,
    );
    for (const drawing of report.authoredGeometry.drawings) {
      expect(drawing).toMatchObject({ widthPt: 36, heightPt: 21.6 });
    }
  });
}


test('unselected literal soft hyphens preserve contextual cs paint in every browser', async ({ page }) => {
  await page.goto('/tests/visual/conformance-fixture.html');
  await page.waitForFunction(() => document.body.dataset.status === 'ready');
  const results = await page.evaluate(async () => {
    const { renderDocumentToCanvas } = await import('/src/renderer.ts');
    const render = async (text: string) => {
      const model = {
        section: { pageWidth: 300, pageHeight: 100, marginTop: 10, marginRight: 10,
          marginBottom: 10, marginLeft: 10, headerDistance: 0, footerDistance: 0 },
        body: [{ type: 'paragraph', alignment: 'left', indentLeft: 0, indentRight: 0,
          indentFirst: 0, spaceBefore: 0, spaceAfter: 0, lineSpacing: null,
          numbering: null, tabStops: [], runs: [{ type: 'text', text, cs: true,
            fontFamily: 'Arial', fontFamilyCs: 'Arial', fontSize: 20, charSpacing: 2,
            bold: false, italic: false, underline: false, strikethrough: false,
            color: null, isLink: false, background: null, vertAlign: null, hyperlink: null }],
        }], headers: { default: null, first: null, even: null },
        footers: { default: null, first: null, even: null },
      };
      const canvas = document.createElement('canvas');
      const ctx = canvas.getContext('2d') as CanvasRenderingContext2D;
      const fills: string[] = [];
      const fillText = ctx.fillText.bind(ctx);
      ctx.fillText = (value, x, y) => { fills.push(value); fillText(value, x, y); };
      await renderDocumentToCanvas(model, canvas, 0, { width: 300, dpr: 1 });
      return { bitmap: canvas.toDataURL(), fills };
    };
    return { optional: await render('a\u00ADb'), plain: await render('ab') };
  });
  expect(results.optional.fills).toEqual(['ab']);
  expect(results.optional).toEqual(results.plain);
});

// The recording-canvas test pins the exact main font/coordinates. Here a native
// whole-run Canvas draw is the bitmap expectation, so real kerning and Arabic
// joining are exercised without OS-specific stored screenshots. This contract
// also passes on origin/main 4bcb91c487e38393aadb3f3b70a732adf2c7b708. Where the
// engine does not space joined letters, tracked Arabic is drawn as joined
// pieces (#1981, trackedCursivePieces): their letters, order and extent are
// checked instead.
test('kerning and Arabic joining preserve whole-run paint with character spacing', async ({ page }) => {
  test.setTimeout(60_000);
  await page.goto('/tests/visual/conformance-fixture.html');
  await page.waitForFunction(() => document.body.dataset.status === 'ready');
  const results = await page.evaluate(async () => {
    const { renderDocumentToCanvas } = await import('/src/renderer.ts');
    const cases = [
      ...['AV', 'To'].flatMap(text => [undefined, 21, 20].flatMap(kerning =>
        [0, 2].map(charSpacing => ({ text, kerning, charSpacing, cs: false, pitches: 2 })))),
      // One pitch for a letter or a lam-alef ligature, none for a mark.
      ...[0, 2].map(charSpacing => ({ text: 'سلام', kerning: undefined, charSpacing, cs: true, pitches: 3 })),
      ...[0, 2, -0.5].map(charSpacing => ({ text: 'مُحَمَّدٌ', kerning: undefined, charSpacing, cs: true, pitches: 4 })),
    ];
    const letter = document.createElement('canvas').getContext('2d') as CanvasRenderingContext2D;
    const unspaced = letter.measureText('م').width;
    letter.letterSpacing = '1px';
    const spacesJoins = letter.measureText('م').width > unspaced + 0.5;
    const results = [];
    for (const { text, kerning, charSpacing, cs, pitches } of cases) {
      const run = { type: 'text', text, kerning, charSpacing, cs,
        fontFamily: 'Arial', fontFamilyCs: 'Arial', fontSize: 20,
        bold: false, italic: false, underline: false, strikethrough: false,
        color: null, isLink: false, background: null, vertAlign: null, hyperlink: null };
      const model = {
        section: { pageWidth: 300, pageHeight: 100, marginTop: 0, marginRight: 0,
          marginBottom: 0, marginLeft: 0, headerDistance: 0, footerDistance: 0 },
        body: [{ type: 'paragraph', alignment: 'left', indentLeft: 0, indentRight: 0,
          indentFirst: 0, spaceBefore: 0, spaceAfter: 0, lineSpacing: null,
          numbering: null, tabStops: [], runs: [run, { ...run, text: '|',
            cs: false, charSpacing: 0, kerning: undefined, bold: true }],
        }], headers: { default: null, first: null, even: null },
        footers: { default: null, first: null, even: null },
      };
      const canvas = document.createElement('canvas');
      const ctx = canvas.getContext('2d') as CanvasRenderingContext2D;
      const fills: { text: string; x: number; y: number; font: string;
        letterSpacing: string; fontKerning: CanvasFontKerning }[] = [];
      const fillText = ctx.fillText.bind(ctx);
      ctx.fillText = (value, x, y) => {
        fills.push({ text: value, x, y, font: ctx.font,
          letterSpacing: ctx.letterSpacing, fontKerning: ctx.fontKerning });
        fillText(value, x, y);
      };
      await renderDocumentToCanvas(model, canvas, 0, { width: 300, dpr: 1 });
      const pieces = cs && charSpacing !== 0 && !spacesJoins;
      if (!pieces && fills.length !== 2) throw new Error(`Expected two contextual draws for ${text}`);

      const reference = document.createElement('canvas');
      reference.width = canvas.width;
      reference.height = canvas.height;
      const expected = reference.getContext('2d') as CanvasRenderingContext2D;
      expected.fillStyle = '#ffffff';
      expected.fillRect(0, 0, reference.width, reference.height);
      expected.fillStyle = '#000000';
      expected.textAlign = 'left';
      expected.textBaseline = 'alphabetic';
      expected.direction = 'ltr';
      expected.font = fills[0].font;
      // WORD_ARABIC_PAIR_KERNING: Arabic text is pair-kerned whatever w:kern says.
      expected.fontKerning = kerning === 20 || cs ? 'normal' : 'none';
      // Measure the whole string with zero tracking, then add authored pitch.
      // Measuring individual glyphs would lose the pair/joining advance.
      const advance = expected.measureText(text).width + pitches * charSpacing;
      expected.letterSpacing = `${charSpacing}px`;
      expected.fillText(text, 0, fills[0].y);
      expected.font = fills.at(-1)!.font;
      expected.fontKerning = 'none';
      expected.letterSpacing = '0px';
      expected.fillText('|', advance, fills[0].y);
      results.push({ text, kerning, charSpacing, cs, pieces, fills, advance,
        bitmapMatches: canvas.toDataURL() === reference.toDataURL() });
    }
    return results;
  });
  expect(results).toHaveLength(17);
  for (const result of results) {
    if (result.pieces) {
      const letters = result.fills.slice(0, -1);
      expect(letters.map((fill) => fill.text.replace(/\u200D/gu, '')).join('')).toBe(result.text);
      expect(letters.every((fill) => fill.letterSpacing === '0px')).toBe(true);
      // Right to left, inside the advance the layout gave the run (the last
      // letter reaches past it by a negative pitch).
      expect(letters.every((fill, index) => fill.x >= Math.min(0, result.charSpacing) - 0.001
        && fill.x < (letters[index - 1]?.x ?? result.advance))).toBe(true);
      expect(result.fills.at(-1)).toMatchObject({ text: '|', x: expect.closeTo(result.advance, 3) });
      expect(result.fills.every((fill) => fill.y === result.fills[0].y && fill.fontKerning === (
        fill.text === '|' ? 'none' : 'normal'))).toBe(true);
      continue;
    }
    expect(result.fills.map(({ text, x, y, letterSpacing, fontKerning }) =>
      // Chrome can serialize zero tracking as "" after context save/restore.
      // Unit tests pin the exact assigned strings; compare native zero by value.
      ({ text, x, y, letterSpacing: letterSpacing || '0px', fontKerning }))).toEqual([
      { text: result.text, x: 0, y: result.fills[0].y,
        letterSpacing: `${result.charSpacing}px`,
        fontKerning: result.kerning === 20 || result.cs ? 'normal' : 'none' },
      { text: '|', x: result.advance, y: result.fills[0].y,
        letterSpacing: '0px', fontKerning: 'none' },
    ]);
    expect(result.bitmapMatches, JSON.stringify({ text: result.text,
      kerning: result.kerning, tracking: result.charSpacing })).toBe(true);
  }
});
