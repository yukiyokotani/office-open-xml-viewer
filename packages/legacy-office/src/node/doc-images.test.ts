// An inline binary Word PNG picture (MS-DOC PICFAndOfficeArtData, MS-ODRAW
// cropFromLeft) through the ordinary DOCX renderer.
import { expect, it } from 'vitest';
import { buildDocFixture, concat, little16, little32 } from '../test-fixtures.js';
import { testDocSource } from '../test-sources.js';
import { picturePng } from '../xls-pictures-fixture.js';
import { materializeDocxDocument, openDocxDocument, skia, skiaFactory } from './node-facade.js';

type Pixels = { width: number; height: number; getContext(kind: '2d'): { getImageData(x: number, y: number, w: number, h: number): { data: Uint8ClampedArray } } };
function record(kind: number, options: number, bytes: Uint8Array): Uint8Array {
  return concat(little16(options), little16(kind), little32(bytes.length), bytes);
}
function inlinePicture(png: Uint8Array, cropLeft: number): Uint8Array {
  const properties = concat(little16(0x102), little32(cropLeft), little16(0xc104), little32(0xffffffff));
  const shape = record(0xf004, 15, concat(
    record(0xf00a, (75 << 4) | 2, concat(little32(1), little32(0x800))),
    record(0xf00b, (2 << 4) | 3, properties),
  ));
  const blip = record(0xf01e, 0x6e0 << 4, concat(new Uint8Array(17), png));
  const header = new Uint8Array(68);
  const view = new DataView(header.buffer);
  view.setUint32(0, header.length + shape.length + blip.length, true);
  for (const [offset, value] of [[4, 68], [6, 100], [28, 1440], [30, 720], [32, 1000], [34, 1000]]) view.setUint16(offset, value, true);
  return concat(header, shape, blip);
}

it.skipIf(!skia).each([0, 16384])('renders an inline PNG with fixed-point left crop %i', async crop => {
  const { Canvas } = skia as NonNullable<typeof skia>;
  const source = new Canvas(40, 20);
  const ctx = source.getContext('2d');
  ctx.fillStyle = '#ff0000'; ctx.fillRect(0, 0, 20, 20);
  ctx.fillStyle = '#0000ff'; ctx.fillRect(20, 0, 20, 20);
  const bytes = buildDocFixture({ text: '\u0001', data: inlinePicture(await source.toBuffer('png'), crop), characterProperties: concat(little16(0x0855), new Uint8Array([1]), little16(0x6a03), little32(0)) });
  const session = await openDocxDocument(bytes, { factory: skiaFactory(), currentDate: 0, legacyDoc: testDocSource() });
  try {
    expect(session.pageCount).toBe(1);
    const canvas = await session.renderPage(0, { dpr: 1 }) as unknown as Pixels;
    const pixels = canvas.getContext('2d').getImageData(0, 0, canvas.width, canvas.height).data;
    let red = 0, blue = 0;
    for (let i = 0; i < pixels.length; i += 4) {
      if (pixels[i] > 240 && pixels[i + 1] < 15 && pixels[i + 2] < 15) red++;
      if (pixels[i] < 15 && pixels[i + 1] < 15 && pixels[i + 2] > 240) blue++;
    }
    // Display extent is one inch by half an inch at 96 dpi. Allow only
    // antialiased edge pixels, not omission or rescaling of the whole picture.
    expect(red + blue).toBeGreaterThan(4300);
    expect(red + blue).toBeLessThanOrEqual(96 * 48);
    // A 16384/65536 left crop removes half of the red half.
    expect(red / blue).toBeCloseTo(crop === 0 ? 1 : 0.5, 1);
  } finally { await session.close(); }
});

it.skipIf(!skia)('keeps the page around an inline picture that cannot be decoded', async () => {
  const { Canvas } = skia as NonNullable<typeof skia>;
  const png = async (visible: boolean) => {
    const source = new Canvas(8, 8);
    const context = source.getContext('2d');
    if (visible) context.fillRect(0, 0, 8, 8);
    return new Uint8Array(await source.toBuffer('png'));
  };
  const render = async (picture: Uint8Array) => {
    const bytes = buildDocFixture({ text: '\u0001', data: inlinePicture(picture, 0), characterProperties: concat(little16(0x0855), new Uint8Array([1]), little16(0x6a03), little32(0)) });
    const session = await openDocxDocument(bytes, { factory: skiaFactory(), currentDate: 0, legacyDoc: testDocSource() });
    try {
      const canvas = await session.renderPage(0, { dpr: 1 }) as unknown as Pixels;
      return Buffer.from(canvas.getContext('2d').getImageData(0, 0, canvas.width, canvas.height).data);
    } finally { await session.close(); }
  };
  const visible = await png(true);
  const empty = await render(await png(false));
  expect((await render(visible)).equals(empty)).toBe(false);
  expect((await render(visible.slice(0, 40))).equals(empty)).toBe(true);
});

it.skipIf(!skia)('returns the picture bytes for a synthetic legacy-doc image path through the session', async () => {
  const { Canvas } = skia as NonNullable<typeof skia>;
  const source = new Canvas(4, 2);
  source.getContext('2d').fillRect(0, 0, 4, 2);
  const png = new Uint8Array(await source.toBuffer('png'));
  const bytes = buildDocFixture({ text: '\u0001', data: inlinePicture(png, 0), characterProperties: concat(little16(0x0855), new Uint8Array([1]), little16(0x6a03), little32(0)) });
  type Run = { type: string; imagePath?: string; mimeType?: string };
  const model = await materializeDocxDocument(bytes, { legacyDoc: testDocSource() }) as unknown as { body: { runs?: Run[] }[] };
  const images = model.body.flatMap(block => block.runs ?? []).filter(run => run.type === 'image');
  expect(images).toHaveLength(1);
  const { imagePath, mimeType } = images[0] as Required<Run>;
  expect(imagePath).toMatch(/^legacy-doc\/image\//);
  expect(mimeType).toBe('image/png');

  const session = await openDocxDocument(bytes, { factory: skiaFactory(), currentDate: 0, legacyDoc: testDocSource() });
  try {
    const image = await session.getImage(imagePath, mimeType);
    expect(image.type).toBe('image/png');
    expect(new Uint8Array(await image.arrayBuffer())).toEqual(png);
  } finally { await session.close(); }
  await expect(session.getImage(imagePath, mimeType)).rejects.toThrow(/closed/);
});

it('reads a legacy-doc picture without a canvas factory', async () => {
  const bytes = buildDocFixture({ text: '\u0001', data: inlinePicture(picturePng, 0), characterProperties: concat(little16(0x0855), new Uint8Array([1]), little16(0x6a03), little32(0)) });
  type Run = { type: string; imagePath?: string; mimeType?: string };
  const model = await materializeDocxDocument(bytes, { legacyDoc: testDocSource() }) as unknown as { body: { runs?: Run[] }[] };
  const [run] = model.body.flatMap(block => block.runs ?? []).filter(item => item.type === 'image');
  const { imagePath, mimeType } = run as Required<Run>;

  const session = await openDocxDocument(bytes, { legacyDoc: testDocSource() });
  expect('renderPage' in session).toBe(false);
  try {
    const image = await session.getImage(imagePath, mimeType);
    expect(image.type).toBe('image/png');
    expect(new Uint8Array(await image.arrayBuffer())).toEqual(picturePng);
    await expect(session.getImage('legacy-doc/image/999')).rejects.toBeDefined();
  } finally { await session.close(); }
  await expect(session.getImage(imagePath, mimeType)).rejects.toThrow(/closed/);
});
