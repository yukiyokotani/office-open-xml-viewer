/**
 * The outline of VML text on a path (ECMA-376 Part 4 §19.1.2.23) follows glyph
 * contours that layout reads back from a scratch canvas. Under Node that canvas
 * comes from the session's factory; without it, white WordArt with a black
 * outline disappears on a white page.
 */
import { expect, it } from 'vitest';
import type { NodeCanvasFactory } from './render.ts';
import { minimalDocx } from './test-ooxml-package.ts';
import { importForTests, loadSkiaForTests } from './test-imports';

const skia = await loadSkiaForTests();
const docx = await importForTests(() => import('./docx.ts'), './docx.ts (docx WASM)');

const document = (text: string, widthPt: number): string =>
  '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:v="urn:schemas-microsoft-com:vml">'
  + `<w:body><w:p><w:r><w:pict><v:shape style="width:${widthPt}pt;height:60pt" coordsize="100,100" path="m0,0l100,0m0,100l100,100e">`
  + `<v:path textpathok="t"/><v:textpath on="t" fitshape="t" string="${text}"/></v:shape></w:pict></w:r></w:p>`
  + '<w:sectPr><w:pgSz w:w="6000" w:h="3000"/><w:pgMar w:top="600" w:right="600" w:bottom="600" w:left="600"/></w:sectPr></w:body></w:document>';

// The scratch canvas of "A" has a fractional size before rounding.
it.skipIf(!skia || !docx).each([['HHH', 200], ['A', 60]])('outlines white VML WordArt %s under Node', async (text, widthPt) => {
  const factory = {
    createCanvas: (width: number, height: number) => new skia!.Canvas(width, height),
  } as unknown as NodeCanvasFactory;
  const session = await docx!.openDocxDocument(minimalDocx(document(text, widthPt)), { factory, currentDate: 0 });
  const canvas = await session.renderPage(0, { width: 600, dpr: 1 }) as unknown as HTMLCanvasElement;
  const { data } = canvas.getContext('2d')!.getImageData(0, 0, canvas.width, canvas.height);
  let dark = 0;
  for (let i = 0; i < data.length; i += 4) if (data[i]! < 96) dark++;
  await session.close();
  expect(dark).toBeGreaterThan(500);
});
