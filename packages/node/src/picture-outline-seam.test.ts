import { afterEach, expect, it, vi } from 'vitest';
import type { Slide } from '@silurus/ooxml-pptx';
import { renderSlide } from '../../pptx/src/renderer';
import { loadSkiaForTests } from './test-imports';

// A picture and its outline of one dark colour on a light slide: the edge
// between them must not let the slide through, turned, curved or shaded.

const skia = await loadSkiaForTests();
const PX = 9525;
const innerShadow = { color: '000000', alpha: 0.5, blur: 6 * PX, dist: 4 * PX, dir: 45 };

afterEach(() => vi.unstubAllGlobals());

it.skipIf(!skia).each([
  ['rect', undefined], ['rect', innerShadow], ['ellipse', undefined], ['ellipse', innerShadow],
])('leaves no gap between a %s picture and its outline', async (prstGeom, shade) => {
  const { Canvas } = skia as NonNullable<typeof skia>;
  vi.stubGlobal('OffscreenCanvas', Canvas);
  vi.stubGlobal('createImageBitmap', async () => {
    const image = new Canvas(8, 8);
    const ctx = image.getContext('2d');
    ctx.fillStyle = '#000080';
    ctx.fillRect(0, 0, 8, 8);
    return Object.assign(image, { close() {} });
  });
  const canvas = new Canvas(400, 300);
  await renderSlide(canvas as unknown as HTMLCanvasElement, {
    index: 0, slideNumber: 1, background: { fillType: 'solid', color: 'FFFFFF' }, elements: [{
      type: 'picture', imagePath: 'a.png', mimeType: 'image/png', prstGeom, innerShadow: shade,
      x: 100 * PX, y: 100 * PX, width: 200 * PX, height: 100 * PX, rotation: 10, flipH: false, flipV: false,
      stroke: { color: '000080', width: 20 * PX },
    }],
  } as unknown as Slide, 400 * PX, 300 * PX, {
    width: 400, dpr: 1, fetchImage: async () => new Blob([new Uint8Array([1])], { type: 'image/png' }),
  });
  const { data } = canvas.getContext('2d').getImageData(0, 0, 400, 300);
  const [cos, sin] = [Math.cos(Math.PI / 18), Math.sin(Math.PI / 18)];
  let lightest = 0;
  for (let y = 0; y < 300; y++) for (let x = 0; x < 400; x++) {
    const [dx, dy] = [x + 0.5 - 200, y + 0.5 - 150];
    const [u, v] = [Math.abs(dx * cos + dy * sin) / 100, Math.abs(dy * cos - dx * sin) / 50];
    if ((prstGeom === 'rect' ? Math.max(u, v) : Math.hypot(u, v)) < 1.04) {
      lightest = Math.max(lightest, data[(y * 400 + x) * 4]);
    }
  }
  expect(lightest).toBeLessThan(20);
});
