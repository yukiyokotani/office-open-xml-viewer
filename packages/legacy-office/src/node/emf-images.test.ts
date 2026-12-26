// Passive EMF/WMF pictures (MS-ODRAW OfficeArtBlipEMF/WMF, MS-EMF, MS-WMF)
// through the direct DOC and PPT readers. The blip decoding matrix (raw and
// zlib, one or two UIDs, declared sizes, post-EOF payloads, malformed
// framing) is Rust-covered in officeart/metafile.rs; these cases check each
// family's wiring from the binary file to the model, the retained bytes and
// the core metafile players.
import { deflateSync } from 'node:zlib';
import { expect, it, vi } from 'vitest';
import { playEmf } from '../../../core/src/image/emf.js';
import { playWmf } from '../../../core/src/image/wmf.js';
import { openModelSource as openDocSource } from '../legacy-doc-source-module.js';
import { buildDocFixture, buildPptFixture, concat, little16, little32 } from '../test-fixtures.js';
import { TEST_SOURCE_URLS, testDocSource, testPptSource } from '../test-sources.js';
import { materializeDocxDocument, openPptxPresentation } from './node-facade.js';

const record = (kind: number, options: number, bytes: Uint8Array) => concat(little16(options), little16(kind), little32(bytes.length), bytes);

// MS-EMF: header, explicit stock black pen, rectangle, EOF. No external resources.
const emf = new Uint8Array(144);
const emfView = new DataView(emf.buffer);
for (const [offset, value] of [[0, 1], [4, 88], [16, 100], [20, 100], [32, 2540], [36, 2540],
  [40, 0x464d4520], [44, 0x10000], [48, 144], [52, 4], [56, 1], [72, 96], [76, 96], [80, 25], [84, 25],
  [88, 37], [92, 12], [96, 0x80000007],
  [100, 43], [104, 24], [108, 10], [112, 20], [116, 70], [120, 80], [124, 14], [128, 20], [140, 20]]) {
  emfView.setUint32(offset, value, true);
}
const wmfRecord = (fn: number, words: number[] = []) => concat(little32(3 + words.length), little16(fn), ...words.map(little16));
const wmfBody = concat(
  wmfRecord(0x020c, [100, 100]),
  wmfRecord(0x02fa, [0, 1, 0, 0, 0]),
  wmfRecord(0x012d, [0]),
  wmfRecord(0x0325, [2, 10, 10, 90, 90]),
  wmfRecord(0),
);
const wmf = concat(little16(1), little16(9), little16(0x300), little32((18 + wmfBody.length) / 2), little16(1), little32(8), little16(0), wmfBody);

type Kind = 'emf' | 'wmf';
function blip(kind: Kind, source: Uint8Array, compressed: boolean, two: boolean, declared = source.length): Uint8Array {
  const image = compressed ? new Uint8Array(deflateSync(source)) : source;
  const header = new Uint8Array(34);
  const view = new DataView(header.buffer);
  view.setUint32(0, declared, true);
  view.setUint32(28, image.length, true);
  header[32] = compressed ? 0 : 0xfe;
  header[33] = 0xfe;
  const [type, instance] = kind === 'emf' ? [0xf01a, 0x3d4] : [0xf01b, 0x216];
  return record(type, (instance + (two ? 1 : 0)) << 4, concat(new Uint8Array(two ? 32 : 16), header, image));
}
function doc(bytes: Uint8Array): Uint8Array {
  const picf = new Uint8Array(68);
  const view = new DataView(picf.buffer);
  for (const [offset, value] of [[4, 68], [6, 100], [28, 1440], [30, 1440], [32, 1000], [34, 1000]]) view.setUint16(offset, value, true);
  const shape = record(0xf004, 15, concat(
    record(0xf00a, (75 << 4) | 2, concat(little32(1), little32(0x800))),
    record(0xf00b, 0x13, concat(little16(0x0104), little32(1))),
  ));
  const data = concat(picf, shape, bytes);
  new DataView(data.buffer).setUint32(0, data.length, true);
  return buildDocFixture({ text: '\u0001\u0001\r', data,
    characterProperties: concat(little16(0x0855), new Uint8Array([1]), little16(0x6a03), little32(0)) });
}
function ppt(bytes: Uint8Array, delayed: boolean, kind: Kind): Uint8Array {
  const shape = record(0xf004, 15, concat(
    record(0xf00a, (75 << 4) | 2, concat(little32(42), little32(0xa00))),
    record(0xf00b, 0x13, concat(little16(0x4104), little32(1))),
    record(0xf010, 0, concat(...[0, 0, 576, 576].map(little32))),
  ));
  const bse = new Uint8Array(36);
  const view = new DataView(bse.buffer);
  bse[0] = bse[1] = kind === 'emf' ? 2 : 3;
  view.setUint32(20, bytes.length, true);
  view.setUint32(24, 1, true);
  const entry = record(0xf007, (kind === 'emf' ? 2 : 3) << 4 | 2, concat(bse, delayed ? new Uint8Array() : bytes));
  return buildPptFixture(record(1036, 15, record(0xf002, 15, shape)), new Uint8Array(), undefined,
    { entries: [entry], ...(delayed ? { pictures: bytes } : {}) });
}

interface Picture { imagePath: string; mimeType: string }
async function docPictures(bytes: Uint8Array): Promise<{ pictures: Picture[]; extract(path: string): Uint8Array }> {
  const model = await materializeDocxDocument(bytes, { legacyDoc: testDocSource() }) as unknown as { body: { runs?: ({ type: string } & Picture)[] }[] };
  const source = await openDocSource(bytes, { wasmUrl: TEST_SOURCE_URLS.doc.wasmUrl, maxInputBytes: bytes.length });
  try {
    const pictures = model.body.flatMap(block => block.runs ?? []).filter(run => run.type === 'image');
    const images = new Map(pictures.map(p => [p.imagePath, source.archive.extract_image(p.imagePath)]));
    return { pictures, extract: path => images.get(path) as Uint8Array };
  } finally { source.close(); }
}
async function pptPictures(bytes: Uint8Array): Promise<{ pictures: Picture[]; extract(path: string): Uint8Array }> {
  // Slide images are admitted as their slide is pulled; read them meanwhile.
  const session = await openPptxPresentation(bytes, { legacyPpt: testPptSource() });
  const pictures: Picture[] = [];
  const images = new Map<string, Uint8Array>();
  try {
    for await (const slide of session.slides()) {
      for (const element of slide.elements as unknown as ({ type: string } & Picture)[]) {
        if (element.type !== 'picture') continue;
        pictures.push(element);
        images.set(element.imagePath, new Uint8Array(await (await session.getImage(element.imagePath, element.mimeType)).arrayBuffer()));
      }
    }
  } finally { await session.close(); }
  return { pictures, extract: path => images.get(path) as Uint8Array };
}

it.each([
  { family: 'doc', kind: 'emf', compressed: true, two: true, delayed: false },
  { family: 'doc', kind: 'wmf', compressed: false, two: false, delayed: false },
  { family: 'ppt', kind: 'emf', compressed: false, two: false, delayed: false },
  { family: 'ppt', kind: 'wmf', compressed: true, two: true, delayed: true },
] as const)('retains a passive $kind through $family (compressed=$compressed twoUIDs=$two delayed=$delayed)', async ({ family, kind, compressed, two, delayed }) => {
  const source = kind === 'emf' ? emf : wmf;
  const bytes = blip(kind, source, compressed, two);
  const { pictures, extract } = family === 'doc' ? await docPictures(doc(bytes)) : await pptPictures(ppt(bytes, delayed, kind));
  // The DOC fixture places the same picture twice; both share one resource.
  expect(pictures).toHaveLength(family === 'doc' ? 2 : 1);
  expect(new Set(pictures.map(p => p.imagePath)).size).toBe(1);
  expect(pictures[0].mimeType).toBe(kind === 'emf' ? 'image/emf' : 'image/wmf');
  const extracted = extract(pictures[0].imagePath);
  expect(extracted).toEqual(source);
  const stroke = vi.fn();
  const context = new Proxy({ stroke }, { get(target, name) { return Reflect.get(target, name) ?? vi.fn(); } });
  expect((kind === 'emf' ? playEmf : playWmf)(extracted, context as unknown as CanvasRenderingContext2D, 100, 100)).toBe(true);
  expect(stroke).toHaveBeenCalled(); // The core metafile player receives visible geometry.
});

it.each(['doc', 'ppt'] as const)('retains a %s WMF whose declared size includes post-EOF bytes', async family => {
  const tailed = concat(wmf, new Uint8Array(8).fill(0xa5));
  new DataView(tailed.buffer).setUint32(6, tailed.length / 2, true);
  const bytes = blip('wmf', tailed, true, false);
  const { pictures, extract } = await (family === 'doc' ? docPictures(doc(bytes)) : pptPictures(ppt(bytes, false, 'wmf')));
  expect(pictures).toHaveLength(family === 'doc' ? 2 : 1);
  expect(new Set(pictures.map(picture => picture.imagePath)).size).toBe(1);
  expect(extract(pictures[0].imagePath)).toEqual(tailed);
});

// The PowerPoint reader leaves out a picture it cannot read; the Word reader rejects the file.
it.each(['doc', 'ppt'] as const)('does not show malformed WMF data before EOF through %s', async family => {
  const malformed = new Uint8Array(wmf); malformed[malformed.length - 2] = 1;
  const bytes = blip('wmf', malformed, false, false);
  if (family === 'ppt') expect((await pptPictures(ppt(bytes, false, 'wmf'))).pictures).toEqual([]);
  else await expect(docPictures(doc(bytes))).rejects.toMatchObject({ code: 'unsupported-content', details: { format: family, reason: 'source-subset' } });
});

// The cap is charged by produced bytes: a declaration alone never admits or
// rejects a picture. A tiny stream declaring 0xffffffff bytes is a structural
// size mismatch, while a stream that actually inflates past the 32 MiB policy
// is a resource limit.
it.each(['doc', 'ppt'] as const)('does not show a tiny EMF stream declaring an oversized expansion through %s: a size mismatch, not a limit', async family => {
  const bytes = blip('emf', emf, true, false, 0xffffffff);
  if (family === 'ppt') expect((await pptPictures(ppt(bytes, true, 'emf'))).pictures).toEqual([]);
  else await expect(docPictures(doc(bytes))).rejects.toMatchObject({ code: 'unsupported-content', details: { format: family, reason: 'source-subset' } });
});

it.each(['doc', 'ppt'] as const)('rejects an EMF stream whose actual inflation exceeds the cap through %s', async family => {
  const inflated = new Uint8Array(32 * 1024 * 1024 + 1);
  const bytes = blip('emf', inflated, true, false);
  await expect(family === 'doc' ? docPictures(doc(bytes)) : pptPictures(ppt(bytes, true, 'emf'))).rejects.toMatchObject({ message: 'LEGACY_RESOURCE_LIMIT:OfficeArt metafile byte budget exceeded' });
});
