// An OpenDocument text picture that cannot be decoded leaves its box empty in
// the shared DOCX renderer; the rest of the page is painted.
import { expect, it } from 'vitest';
import { buildOdtFixture } from '../odt-fixture.js';
import { testOdtSource } from '../test-sources.js';
import { openDocxDocument } from './node-facade.js';
import type { NodeCanvasFactory } from '../../../node/src/render.ts';
import { loadSkiaForTests } from '../../../node/src/test-imports.ts';

const skia = await loadSkiaForTests();
const DRAW = 'xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" xmlns:xlink="http://www.w3.org/1999/xlink"';

it.skipIf(!skia)('keeps the page around an inline picture that cannot be decoded', async () => {
  const { Canvas, loadImage } = skia!;
  const factory: NodeCanvasFactory = {
    createCanvas: (w, h) => new Canvas(w, h) as unknown as ReturnType<NodeCanvasFactory['createCanvas']>,
    loadImage: bytes => loadImage(Buffer.from(bytes as Uint8Array)) as never,
  };
  const png = async (visible: boolean) => {
    const canvas = new Canvas(8, 8);
    const context = canvas.getContext('2d');
    if (visible) context.fillRect(0, 0, 8, 8);
    return new Uint8Array(await canvas.toBuffer('png'));
  };
  const render = async (picture: Uint8Array) => {
    const session = await openDocxDocument(buildOdtFixture({
      body: `<text:p><draw:frame ${DRAW} text:anchor-type="as-char" svg:width="3in" svg:height="1in"><draw:image xlink:href="Pictures/a.png"/></draw:frame>after the picture</text:p>`,
      extraFiles: [['Pictures/a.png', picture]],
    }), { factory, currentDate: 0, odt: testOdtSource() });
    try {
      const canvas = await session.renderPage(0, { dpr: 1 }) as unknown as HTMLCanvasElement;
      return Buffer.from(canvas.getContext('2d')!.getImageData(0, 0, canvas.width, canvas.height).data);
    } finally { await session.close(); }
  };
  const visible = await png(true);
  const empty = await render(await png(false));
  expect((await render(visible)).equals(empty)).toBe(false);
  expect((await render(visible.slice(0, 40))).equals(empty)).toBe(true);
});
