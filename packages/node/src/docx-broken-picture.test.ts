// A picture whose bytes cannot be decoded leaves its box empty and the page
// intact, also when it carries an ordered effect chain (§20.1.8.13): `a:lum`,
// `a:clrChange`, and the washout Word writes for a VML picture watermark.
import { expect, it } from 'vitest';
import { importForTests, loadSkiaForTests } from './test-imports.js';
import { storedZip } from './test-ooxml-package.js';
import type { NodeCanvasFactory } from './render.js';

const skia = await loadSkiaForTests();
const node = skia ? await importForTests(() => import('./docx.js'), './docx.ts (docx WASM)') : null;

const NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
  + 'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
  + 'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" '
  + 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
  + 'xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" xmlns:v="urn:schemas-microsoft-com:vml"';
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const relationships = (items: readonly (readonly [string, string, string])[]) =>
  '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
  + items.map(([id, type, target]) => `<Relationship Id="${id}" Type="${REL}/${type}" Target="${target}"/>`).join('')
  + '</Relationships>';
const inline = (effect: string) => '<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0">'
  + '<wp:extent cx="1270000" cy="1270000"/><wp:docPr id="1" name="p"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">'
  + `<pic:pic><pic:nvPicPr><pic:cNvPr id="1" name="p"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="img">${effect}</a:blip><a:stretch><a:fillRect/></a:stretch></pic:blipFill>`
  + '<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1270000" cy="1270000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic>'
  + '</a:graphicData></a:graphic></wp:inline></w:drawing></w:r>';
const WATERMARK = '<w:r><w:pict><v:shape id="WordPictureWatermark1" style="position:absolute;margin-left:0;margin-top:0;width:200pt;height:200pt;'
  + 'z-index:-1;mso-position-horizontal-relative:margin;mso-position-vertical-relative:margin">'
  + '<v:imagedata r:id="img" gain="19661f" blacklevel="22938f"/></v:shape></w:pict></w:r>';

function docx(picture: Uint8Array, body: string, header: string): Uint8Array {
  const image = ['img', 'image', 'media/a.png'] as const;
  const main = 'application/vnd.openxmlformats-officedocument.wordprocessingml';
  return storedZip({
    '[Content_Types].xml': '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
      + '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="png" ContentType="image/png"/>'
      + `<Override PartName="/word/document.xml" ContentType="${main}.document.main+xml"/><Override PartName="/word/header1.xml" ContentType="${main}.header+xml"/></Types>`,
    '_rels/.rels': relationships([['r', 'officeDocument', 'word/document.xml']]),
    'word/_rels/document.xml.rels': relationships([image, ['h', 'header', 'header1.xml']]),
    'word/_rels/header1.xml.rels': relationships([image]),
    'word/header1.xml': `<w:hdr ${NS}><w:p>${header}</w:p></w:hdr>`,
    'word/document.xml': `<w:document ${NS}><w:body><w:p>${body}<w:r><w:t>after the picture</w:t></w:r></w:p>`
      + '<w:sectPr><w:headerReference w:type="default" r:id="h"/><w:pgSz w:w="8000" w:h="8000"/>'
      + '<w:pgMar w:top="1000" w:right="1000" w:bottom="1000" w:left="1000" w:header="400" w:footer="400" w:gutter="0"/></w:sectPr></w:body></w:document>',
    'word/media/a.png': picture,
  });
}

it.skipIf(!skia || !node).each([
  ['a:lum', inline('<a:lum bright="20000"/>'), ''],
  ['a:clrChange', inline('<a:clrChange><a:clrFrom><a:srgbClr val="FFFFFF"/></a:clrFrom><a:clrTo><a:srgbClr val="FFFFFF"><a:alpha val="0"/></a:srgbClr></a:clrTo></a:clrChange>'), ''],
  ['a VML washout watermark', '', WATERMARK],
])('keeps the page around a broken picture with %s', async (_name, body, header) => {
  const factory: NodeCanvasFactory = {
    createCanvas: (w, h) => new skia!.Canvas(w, h) as unknown as ReturnType<NodeCanvasFactory['createCanvas']>,
    loadImage: bytes => skia!.loadImage(Buffer.from(bytes as Uint8Array)) as never,
  };
  const png = async (color?: string) => {
    const canvas = new skia!.Canvas(8, 8);
    const context = canvas.getContext('2d');
    if (color) { context.fillStyle = color; context.fillRect(0, 0, 8, 8); }
    return new Uint8Array(await canvas.toBuffer('png'));
  };
  const render = async (picture: Uint8Array) => {
    const session = await node!.openDocxDocument(docx(picture, body, header), { factory, currentDate: 0 });
    try {
      const canvas = await session.renderPage(0, { dpr: 1 }) as unknown as HTMLCanvasElement;
      return Buffer.from(canvas.getContext('2d')!.getImageData(0, 0, canvas.width, canvas.height).data);
    } finally { await session.close(); }
  };
  const visible = await png('#ff0000');
  const empty = await render(await png());
  // The same page with a fully transparent picture: its box is there, empty.
  expect((await render(visible)).equals(empty)).toBe(false);
  expect((await render(visible.slice(0, 40))).equals(empty)).toBe(true);
});
