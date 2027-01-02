import { describe, expect, it } from 'vitest';
import type { PrintSettings, Styles, Worksheet } from '../../xlsx/src/types.js';
import { planPrint } from '../../xlsx/src/internal/print/print-plan.js';
import { paintHeaderFooter } from '../../xlsx/src/internal/print/paint-header-footer.js';
import { headerFooterPictureKey, type HeaderFooterPicture } from '../../xlsx/src/internal/print/header-footer-pictures.js';
import { bindXlsxCanvasFonts } from '../../xlsx/src/renderer.js';
import { loadSkiaForTests } from './test-imports';

const skia = await loadSkiaForTests();
const FACTS = { page: 1, pages: 1, sheet: 'S', file: 'f', path: '', date: '', time: '' };
const MARGINS = { left: 1, right: 2, top: 1, bottom: 1, header: 0.5, footer: 0.25 };

/** The box of the ink in pixels of 1/100 inch on A4 (827 by 1169). */
function inkBox(
  headerFooter: PrintSettings['headerFooter'], more: PrintSettings = {}, images?: Map<string, CanvasImageSource>,
  counts = (_red: number, _blue: number) => true, opacity = 100, pictures?: Map<string, HeaderFooterPicture>,
) {
  const printSettings: PrintSettings = { pageSetup: { paperSize: 9 }, pageMargins: MARGINS, headerFooter, ...more };
  const worksheet = {
    name: 'S', rows: [{ index: 1, height: null, cells: [{ row: 1, col: 1, value: { type: 'text', text: 'x' } }] }],
    colWidths: {}, rowHeights: {}, defaultColWidth: 9, defaultRowHeight: 15, mergeCells: [], freezeRows: 0, freezeCols: 0,
    conditionalFormats: [], images: [], charts: [], printSettings,
  } as unknown as Worksheet;
  const plan = planPrint(worksheet, { fonts: [], fills: [], borders: [], cellXfs: [], numFmts: [], dxfs: [] } as unknown as Styles,
    { screenDigit: 7, printDigit: 47, screenDefaultRow: 15, printDefaultRow: 15 });
  const canvas = new skia!.Canvas(827, 1169);
  (canvas as unknown as { gpu: boolean }).gpu = false;
  const ctx = canvas.getContext('2d') as unknown as CanvasRenderingContext2D;
  ctx.scale(100 / 96, 100 / 96);
  bindXlsxCanvasFonts(ctx, worksheet);
  paintHeaderFooter(ctx, printSettings, plan, 0, { facts: FACTS, sheetOfPaper: 1, font: { name: 'Arial', size: 12 }, pictures, images });
  const { data } = ctx.getImageData(0, 0, 827, 1169);
  let [left, top, right, bottom] = [827, 1169, 0, 0];
  for (let y = 0; y < 1169; y++) {
    for (let x = 0; x < 827; x++) {
      const at = (y * 827 + x) * 4;
      if (data[at + 3] < opacity || !counts(data[at], data[at + 2])) continue;
      [left, top, right, bottom] = [Math.min(left, x), Math.min(top, y), Math.max(right, x + 1), Math.max(bottom, y + 1)];
    }
  }
  return { left, top, right, bottom, width: right - left, height: bottom - top };
}
const near = (value: number, wanted: number, by = 4) => expect(Math.abs(value - wanted), `${value} for ${wanted}`).toBeLessThanOrEqual(by);

describe.skipIf(!skia)('headers and footers on paper', () => {
  it('stand between the side margins, or 0.75 inches from the paper', () => {
    near(inkBox({ oddHeader: '&LHHH' }).left, 100);
    near(inkBox({ oddHeader: '&RHHH' }).right, 627);
    // A point further in, for one line in one format only.
    const gap = inkBox({ oddHeader: '&LHHH' }).left - inkBox({ oddHeader: '&LH&BHH' }).left;
    expect(gap).toBeGreaterThanOrEqual(1);
    expect(gap).toBeLessThanOrEqual(2);
    expect(inkBox({ oddHeader: '&LHHH\nH' }).left).toBe(inkBox({ oddHeader: '&LH&BHH' }).left);
    const center = inkBox({ oddHeader: '&CHHH' });
    near((center.left + center.right) / 2, (100 + 627) / 2);
    near(inkBox({ oddHeader: '&LHHH', alignWithMargins: false }).left, 75);
    near(inkBox({ oddHeader: '&RHHH', alignWithMargins: false }).right, 827 - 75);
  });
  it('begin at the distance of the header and end at that of the footer', () => {
    const header = inkBox({ oddHeader: '&LH' });
    expect(header.top).toBeGreaterThanOrEqual(50);
    near(header.top, 50, 8);
    const footer = inkBox({ oddFooter: '&LH' });
    expect(footer.bottom).toBeLessThanOrEqual(1169 - 25);
    near(footer.bottom, 1169 - 25, 8);
    // More lines go down from a header and up from a footer.
    near(inkBox({ oddHeader: '&LH\nH' }).top, header.top, 3);
    expect(inkBox({ oddHeader: '&LH\nH' }).bottom).toBeGreaterThan(header.bottom + 10);
    near(inkBox({ oddFooter: '&LH\nH' }).bottom, footer.bottom, 4);
    expect(inkBox({ oddFooter: '&LH\nH' }).top).toBeLessThan(footer.top - 10);
  });
  it('scale with the sheet unless told not to', () => {
    const full = inkBox({ oddHeader: '&L&24HHHH' }).width;
    const half = { pageSetup: { paperSize: 9, scale: 50 } };
    near(inkBox({ oddHeader: '&L&24HHHH' }, half).width, full / 2, 2);
    expect(inkBox({ oddHeader: '&L&24HHHH', scaleWithDoc: false }, half).width).toBe(full);
  });
  it('share a base line', () => {
    const big = inkBox({ oddFooter: '&L&24H' });
    const mixed = inkBox({ oddFooter: '&L&24H&8 H&"Times New Roman"&12H' });
    near(mixed.bottom, big.bottom, 1);
    const small = inkBox({ oddFooter: '&L&24H&8&KFF0000 H' }, {}, undefined, (red) => red > 150);
    near(small.bottom, big.bottom, 1);
    // The last line does not move with the number of lines.
    near(inkBox({ oddFooter: '&L&24H\nH' }).bottom, big.bottom, 1);
  });
  it('give an empty line the height of its font', () => {
    const line = (text: string) => inkBox({ oddHeader: text }).top;
    expect(line('&L&24\nH') - line('&L&24H')).toBeGreaterThan(30);
  });
  it('give a line the height of its own text only', () => {
    const red = (text: string) => inkBox({ oddHeader: text }, {}, undefined, (value) => value > 150).top;
    const before = red('&L&24T\n&8&KFF0000H');
    expect(before).toBe(red('&L&24T&8\n&KFF0000H'));
    expect(before).toBeLessThan(red('&L&24T\n&KFF0000H'));
  });
  it('draw lines under and through a text, raise and lower it, and colour it', () => {
    // The lines are thinner than a pixel.
    const line = (code: string) => inkBox({ oddHeader: `&L&24${code}H` }, {}, undefined, undefined, 30);
    const plain = line('');
    expect(line('&U').bottom).toBeGreaterThan(plain.bottom);
    expect(line('&E').bottom).toBeGreaterThan(line('&U').bottom);
    // The line through the middle of the letter is wider than the letter only.
    expect(line('&S')).toMatchObject({ top: plain.top, bottom: plain.bottom });
    expect(line('&S').width).toBeGreaterThan(plain.width);
    // Beside a full letter, so that the line is the same.
    const red = (code: string) => inkBox({ oddHeader: `&L&24H&KFF0000${code}H` }, {}, undefined, (value) => value > 150);
    expect(red('&X').bottom).toBeLessThan(red('').bottom);
    expect(red('&Y').bottom).toBeGreaterThan(red('').bottom);
    expect(red('&X').height).toBeLessThan(red('').height);
    const themed = { oddHeader: '&L&24H&K04+000H', __themeColors: { '04+000': '#FF0000' } } as PrintSettings['headerFooter'];
    expect(inkBox(themed, {}, undefined, (value) => value > 150)).toEqual(red(''));
  });
  it('break a long text between the sides', () => {
    const line = inkBox({ oddHeader: '&LH' }).height;
    for (const side of 'LCR') {
      for (const text of ['HH '.repeat(40), 'HHHH-'.repeat(20), 'HH &BHH&B '.repeat(20)]) {
        const long = inkBox({ oddHeader: `&${side}${text}` });
        expect(long.left).toBeGreaterThanOrEqual(99);
        expect(long.right).toBeLessThanOrEqual(628);
        expect(long.width).toBeGreaterThan(450);
        expect(long.height).toBeGreaterThan(line * 2);
      }
    }
    // The blanks at a break do not count: each line reaches the right side.
    const right = (text: string) => inkBox({ oddHeader: text }, {}, undefined, (red) => red > 150).right;
    near(right(`&R&KFF0000${'H'.repeat(40)}   &K000000  ${'H'.repeat(10)}`), 627, 2);
    // A word that codes divide goes down as a whole.
    const red = (text: string) => inkBox({ oddHeader: text }, {}, undefined, (value) => value > 150).top;
    for (let more = 0; more < 12; more++) {
      const first = `&L${'H '.repeat(24)}${'i'.repeat(more)} `;
      near(red(`${first}&KFF0000HH&K000000HHHH`), red(`${first}HHHH&KFF0000HH`), 2);
    }
    // A word that cannot break runs on.
    const word = inkBox({ oddHeader: `&L${'H'.repeat(60)}` });
    expect([word.right > 700, word.height]).toEqual([true, line]);
    // A footer goes up.
    near(inkBox({ oddFooter: `&L${'HH '.repeat(40)}` }).bottom, inkBox({ oddFooter: '&LH' }).bottom, 1);
  });
  it('hold pictures of their own size and crop', () => {
    // Left half red, right half blue.
    const source = new skia!.Canvas(40, 20);
    const paint = source.getContext('2d');
    paint.fillStyle = '#f00'; paint.fillRect(0, 0, 20, 20);
    paint.fillStyle = '#00f'; paint.fillRect(20, 0, 20, 20);
    const picture = { imagePath: 'a.png', mimeType: 'image/png', widthPt: 72, heightPt: 36 };
    const images = new Map([[headerFooterPictureKey(picture as HeaderFooterPicture), source as unknown as CanvasImageSource]]);
    const box = (text: string, of: object = picture, more?: PrintSettings, counts?: (red: number, blue: number) => boolean) => inkBox(
      { oddHeader: text, oddFooter: '&G' }, more, images, counts, 100,
      new Map([['LH', of as HeaderFooterPicture], ['RH', of as HeaderFooterPicture]]));
    // A section without a picture ignores the code: nothing in the footer.
    expect(box('&L&G')).toMatchObject({ left: 100, top: 50, width: 100, height: 50 });
    expect(box('&R&G')).toMatchObject({ right: 627, width: 100 });
    expect(box('&L&G', picture, { pageSetup: { paperSize: 9, scale: 50 } })).toMatchObject({ width: 50, height: 25 });
    const cropped = { ...picture, srcRect: { l: 0.5, t: 0, r: 0, b: 0 } };
    expect(box('&L&G', cropped, {}, (red, blue) => blue > 200 && red < 50)).toMatchObject({ left: 100, width: 100 });
    // Text goes on behind it, on the base line, and below it on the next line.
    const beside = box('&L&GH', picture, {}, (red, blue) => red < 50 && blue < 50);
    expect(beside.left).toBeGreaterThanOrEqual(200);
    near(beside.bottom, 100, 1);
    expect(box('&L&G\nH', picture, {}, (red, blue) => red < 50 && blue < 50).top).toBeGreaterThanOrEqual(100);
    // One that could not be decoded leaves its room.
    near(inkBox({ oddHeader: '&L&GH' }, {}, undefined, undefined, 100, new Map([['LH', picture]])).left, 201);
  });
});
