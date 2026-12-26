#!/usr/bin/env node
// Exercise only installed tarballs in an isolated consumer: no workspace aliases.
// Authored synthetic inputs keep this PR/release gate redistributable.
import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { readFileSync } from 'node:fs';
import { mkdtemp, mkdir, readdir, realpath, writeFile, rm } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { pathToFileURL, fileURLToPath } from 'node:url';
import { build, preview } from 'vite';
import { rolldown } from 'rolldown';
import { chromium } from '@playwright/test';
import { checkBundlerConsumers } from './packed-bundler-consumers.mjs';

const root = fileURLToPath(new URL('../', import.meta.url));
const scratch = await realpath(await mkdtemp(join(tmpdir(), 'ooxml-packed-companions-')));
let server, browser;
const run = (command, args, cwd = scratch) => execFileSync(command, args, { cwd, stdio: 'pipe', encoding: 'utf8' });
try {
  run(process.execPath, ['scripts/sync-companion-version.mjs'], root);
  const tarballs = [];
  for (const directory of [root, join(root, 'packages/legacy-office'), join(root, 'packages/opendocument')]) {
    const packed = JSON.parse(run('npm', ['pack', '--json', '--pack-destination', scratch], directory));
    const files = packed[0].files.map(file => file.path).sort();
    const wasm = files.filter(path => path.endsWith('.wasm'));
    if (directory.endsWith('opendocument')) {
      // Exactly the reader assets of every exported format (one cargo feature
      // each): never the local private corpus, never a format without its WASM.
      const manifest = JSON.parse(readFileSync(join(directory, 'package.json'), 'utf8'));
      const formats = Object.keys(manifest.exports).map(entry => entry.replace(/^\.\//, ''));
      // The formats' entries share one chunk (the source factory), named by
      // its content hash, as the legacy readers share `legacy-source-*`.
      const shared = files.filter(path => /^dist\/odf-source-[\w-]+\.js$/.test(path));
      assert.ok(shared.length <= 1, 'more than one shared OpenDocument chunk');
      assert.deepEqual(files.filter(path => !shared.includes(path)), [
        'LICENSE', 'README.md', 'THIRD_PARTY_NOTICES.md', 'package.json',
        ...formats.flatMap(f => [`dist/${f}-source-module.mjs`, `dist/${f}.mjs`, `dist/opendocument_${f}_bg.wasm`, `dist/types/${f}.d.ts`]),
      ].sort());
      for (const [entry, target] of Object.entries(manifest.exports)) {
        assert.deepEqual(target, { types: `./dist/types/${entry.slice(2)}.d.ts`, import: `./dist/${entry.slice(2)}.mjs`, default: `./dist/${entry.slice(2)}.mjs` });
      }
      assert.equal(manifest.sideEffects, false);
      assert.equal(manifest.license, 'MIT');
      assert.deepEqual(manifest.publishConfig, { access: 'public', provenance: true });
    } else if (directory !== root) {
      assert.deepEqual(wasm, ['doc', 'ppt', 'xls'].map(f => `dist/legacy_${f}_direct_bg.wasm`));
    } else {
      assert.ok(files.every(path => !/^dist\/(?:legacy[-_]|opendocument|odt[-.])/.test(path)), 'root tarball contains a companion reader asset');
    }
    tarballs.push(join(scratch, packed[0].filename));
  }
  await writeFile(join(scratch, 'package.json'), JSON.stringify({ private: true, type: 'module' }));
  run('npm', ['install', '--ignore-scripts', '--no-audit', '--no-fund', ...tarballs]);
  // Fixture bundling is test setup only; the consumer itself resolves exclusively
  // from its installed packages. Extension aliases support the TS fixture imports.
  const fixtureEntry = join(scratch, 'fixtures.ts');
  await writeFile(fixtureEntry, `export { buildDocFixture, buildXlsFixture, buildPptFixture } from ${JSON.stringify(join(root, 'packages/legacy-office/src/test-fixtures.ts'))};\nexport { buildPptShapeImageFillFixture } from ${JSON.stringify(join(root, 'packages/legacy-office/src/ppt-shape-image-fill-fixture.ts'))};\nexport { buildCfbFixture } from ${JSON.stringify(join(root, 'packages/core/src/testing/cfb-fixture.ts'))};\nexport { buildOdtFixture } from ${JSON.stringify(join(root, 'packages/opendocument/src/odt-fixture.ts'))};`);
  const fixturesBuild = await rolldown({ input: fixtureEntry, platform: 'node', resolve: { extensionAlias: { '.js': ['.ts', '.js'] } } });
  try { await fixturesBuild.write({ file: join(scratch, 'fixtures.mjs'), format: 'es', codeSplitting: false }); }
  finally { await fixturesBuild.close(); }
  const fixtures = await import(pathToFileURL(join(scratch, 'fixtures.mjs')).href);
  await mkdir(join(scratch, 'public'));
  for (const [family, bytes] of Object.entries({ doc: fixtures.buildDocFixture(), xls: fixtures.buildXlsFixture(), ppt: fixtures.buildPptShapeImageFillFixture() })) {
    await writeFile(join(scratch, 'public', `sample.${family}`), bytes);
  }
  for (const [family, stream] of [['doc', 'WordDocument'], ['xls', 'Workbook'], ['ppt', 'PowerPoint Document']]) {
    await writeFile(join(scratch, 'public', `unsupported.${family}`), new Uint8Array(fixtures.buildCfbFixture(['Root Entry', stream])));
  }
  await writeFile(join(scratch, 'public', 'deferred.ppt'), fixtures.buildPptFixture());
  // A public demo workbook with classic charts: their renderer is a lazily
  // loaded chunk the consumer's bundler must emit (core classic-chart-runtime).
  await writeFile(join(scratch, 'public', 'charts.xlsx'), readFileSync(join(root, 'packages/xlsx/public/demo/sample-1.xlsx')));
  // A text deck for the font-source path: the main-mode parse worker imports
  // the font-demand collector sidecar by URL from the consumer's build.
  await writeFile(join(scratch, 'public', 'sample.pptx'), readFileSync(join(root, 'packages/pptx/public/demo/sample-1.pptx')));
  await writeFile(join(scratch, 'public', 'sample.odt'), fixtures.buildOdtFixture({ body: '<text:p>Hello ODT</text:p>' }));
  // The ODT reader renders every text feature; it refuses encrypted input.
  await writeFile(join(scratch, 'public', 'unsupported.odt'), fixtures.buildOdtFixture({
    body: '<text:p>x</text:p>',
    manifestExtra: '<manifest:file-entry manifest:full-path="content.xml" manifest:media-type="text/xml"><manifest:encryption-data/></manifest:file-entry>',
  }));
  // A public specimen that is mostly equations, for the math entry.
  await writeFile(join(scratch, 'public', 'equations.docx'), readFileSync(join(root, 'packages/docx/public/corpus/docx-024-equations.docx')));
  await writeFile(join(scratch, 'node-smoke.mjs'), `
import assert from 'node:assert/strict';
import { readFile } from 'node:fs/promises';
import { DocxViewer } from '@silurus/ooxml/docx';
import { XlsxViewer } from '@silurus/ooxml/xlsx';
import { PptxViewer } from '@silurus/ooxml/pptx';
import { legacyDoc, createLegacyDoc } from '@silurus/ooxml-legacy-office/doc';
import { legacyXls, createLegacyXls } from '@silurus/ooxml-legacy-office/xls';
import { legacyPpt, createLegacyPpt } from '@silurus/ooxml-legacy-office/ppt';
import { odt, createOdt } from '@silurus/ooxml-opendocument/odt';
import { materializeDocxDocument, materializeXlsxWorkbook, materializePptxPresentation, OoxmlError } from '@silurus/ooxml/node';
import { assertCompanionRuntime, CompanionRuntimeMismatchError } from '@silurus/ooxml/internal/companion';
for (const value of [DocxViewer, XlsxViewer, PptxViewer, createLegacyDoc, createLegacyXls, createLegacyPpt, createOdt]) assert.equal(typeof value, 'function');
for (const [value, target] of [[legacyDoc, 'docx'], [legacyXls, 'xlsx'], [legacyPpt, 'pptx'], [odt, 'docx']]) assert.equal(value.target, target);
for (const [entry, key] of [['chart-ex','chartEx'], ['tiff','tiff']]) assert.equal(typeof (await import('@silurus/ooxml/' + entry))[key].render, 'function');
{
  // The stand-alone metafile entry: null for other bytes, and an error (not
  // null) for a metafile where Node has no canvas.
  const { metafile } = await import('@silurus/ooxml/metafile');
  const wmf = new Uint8Array([1, 0, 9, 0, 0, 3, 12, 0, 0, 0, 0, 0, 3, 0, 0, 0, 0, 0, 3, 0, 0, 0, 0, 0]);
  assert.equal(await metafile.render(new Uint8Array([0x89, 0x50, 0x4e, 0x47])), null);
  await assert.rejects(metafile.render(wmf), /installOffscreenCanvasShim/);
}
{
  // The equation engine loads its asset next to the entry; a Node session
  // takes it through the math option.
  const { math } = await import('@silurus/ooxml/math');
  await math.loadMathJax();
  const equation = await math.mathMLToSvg('<math xmlns="http://www.w3.org/1998/Math/MathML"><mi>x</mi></math>');
  assert.ok(equation.widthEm > 0 && equation.svg.includes('<path'));
}
{
  // Node resolves the classic chart renderer's lazy chunk next to the entry.
  const dist = new URL('.', import.meta.resolve('@silurus/ooxml/node'));
  const { readdir } = await import('node:fs/promises');
  const chunks = (await readdir(dist)).filter(name => /^classic-chart-module-[\\w-]+\\.js$/.test(name));
  assert.equal(chunks.length, 1);
  assert.equal(typeof (await import(new URL(chunks[0], dist).href)).renderChart, 'function');
}
assert.equal(typeof globalThis.document, 'undefined');
assert.throws(() => assertCompanionRuntime('0.0.0', 'stale'), error => error instanceof CompanionRuntimeMismatchError && error.code === 'companion-runtime-mismatch');
for (const entry of ['legacy-doc','legacy-xls','legacy-ppt']) await assert.rejects(import('@silurus/ooxml/' + entry), { code: 'ERR_PACKAGE_PATH_NOT_EXPORTED' });
const doc = await materializeDocxDocument(await readFile('public/sample.doc'), { legacyDoc });
assert.match(JSON.stringify(doc.body), /Hello/);
const xls = await materializeXlsxWorkbook(await readFile('public/sample.xls'), { legacyXls });
assert.equal(xls.worksheets.length, 1);
const ppt = await materializePptxPresentation(await readFile('public/sample.ppt'), { legacyPpt });
assert.match(JSON.stringify(ppt), /Picture fill text/);
const odtDoc = await materializeDocxDocument(await readFile('public/sample.odt'), { odt });
assert.match(JSON.stringify(odtDoc.body), /Hello ODT/);
for (const [family, open, options] of [
  ['doc', materializeDocxDocument, { legacyDoc: createLegacyDoc() }],
  ['xls', materializeXlsxWorkbook, { legacyXls: createLegacyXls() }],
  ['ppt', materializePptxPresentation, { legacyPpt: createLegacyPpt() }],
  ['odt', materializeDocxDocument, { odt: createOdt() }],
]) {
  await assert.rejects(async () => open(await readFile('public/unsupported.' + family), options),
    error => error instanceof OoxmlError && (family === 'odt'
      ? error.code === 'unsupported-encryption'
      : error.code === 'unsupported-content' && error.details.format === family && error.details.reason === 'source-subset'));
}
await assert.rejects(async () => materializePptxPresentation(await readFile('public/deferred.ppt'), { legacyPpt }),
  error => error instanceof OoxmlError && error.code === 'unsupported-content' && error.details.format === 'ppt');
console.log('Packed Node imports, all three legacy readers and the ODT reader passed');
`);
  process.stdout.write(run(process.execPath, ['node-smoke.mjs']));
  await writeFile(join(scratch, 'index.html'), '<div id="result">loading</div><script type="module" src="/main.js"></script>');
  await writeFile(join(scratch, 'main.js'), `
import { DocxDocument, DocxViewer, OoxmlError } from '@silurus/ooxml/docx';
import { XlsxWorkbook, XlsxViewer } from '@silurus/ooxml/xlsx';
import { PptxPresentation, PptxViewer, fontResolver } from '@silurus/ooxml/pptx';
import { legacyDoc, createLegacyDoc } from '@silurus/ooxml-legacy-office/doc';
import { legacyXls, createLegacyXls } from '@silurus/ooxml-legacy-office/xls';
import { legacyPpt, createLegacyPpt } from '@silurus/ooxml-legacy-office/ppt';
import { odt } from '@silurus/ooxml-opendocument/odt';
try {
  for (const [family, Loader, Viewer, sourceOptions] of [
    ['doc', DocxDocument, DocxViewer, { legacyDoc }],
    ['xls', XlsxWorkbook, XlsxViewer, { legacyXls }],
    ['ppt', PptxPresentation, PptxViewer, { legacyPpt }],
    ['odt', DocxDocument, DocxViewer, { odt }],
  ]) {
    for (const mode of ['main', 'worker']) {
      const bytes = await (await fetch('/sample.' + family)).arrayBuffer();
      const options = { mode, ...sourceOptions };
      const loaded = await Loader.load(bytes.slice(0), options);
      try { if (loaded.mode !== mode) throw new Error(family + ': expected ' + mode + ', got ' + loaded.mode); }
      finally { loaded.destroy(); }
      const unsupported = await (await fetch('/unsupported.' + family)).arrayBuffer();
      try { await Loader.load(unsupported, options); throw new Error('unsupported input was accepted'); }
      catch (error) {
        if (!(error instanceof OoxmlError)) throw error;
        if (family === 'odt' ? error.code !== 'unsupported-encryption'
          : error.code !== 'unsupported-content'
            || error.details?.format !== family || error.details?.reason !== 'source-subset') throw error;
      }
      if (family === 'ppt') {
        const deferred = await (await fetch('/deferred.ppt')).arrayBuffer();
        let deck;
        try {
          deck = await Loader.load(deferred, options);
          await deck.collectSlideRuns(0);
          throw new Error('unsupported slide was accepted');
        } catch (error) {
          if (!(error instanceof OoxmlError) || error.code !== 'unsupported-content' || error.details?.format !== family) throw error;
        } finally { deck?.destroy(); }
      }
      const element = document.createElement(family === 'xls' ? 'div' : 'canvas');
      element.style.cssText = 'width:600px;height:400px';
      document.body.append(element);
      const viewer = new Viewer(element, options);
      try { await viewer.load(bytes); }
      finally { viewer.destroy(); element.remove(); }
    }
  }
  // Nothing above has a chart, so nothing above may have loaded the chart
  // renderer chunk; the decks and workbooks below do.
  console.log('ooxml-packed:chart-phase');
  // Every sheet of a workbook with classic charts paints in both modes: main
  // mode loads the renderer chunk the consumer build emitted, the worker
  // carries it inlined.
  for (const mode of ['main', 'worker']) {
    const workbook = await XlsxWorkbook.load(await (await fetch('/charts.xlsx')).arrayBuffer(), { mode });
    try {
      const viewport = { row: 0, col: 0, rows: 60, cols: 30 };
      for (let sheet = 0; sheet < workbook.sheetCount; sheet += 1) {
        if (mode === 'worker') {
          (await workbook.renderViewportToBitmap(sheet, viewport, { width: 800, height: 600 })).close();
        } else {
          const canvas = document.createElement('canvas');
          canvas.width = 800; canvas.height = 600;
          await workbook.renderViewport(canvas, sheet, viewport, { width: 800, height: 600 });
        }
      }
    } finally { workbook.destroy(); }
  }
  // Font sources make the parse worker import the font-demand collector
  // sidecar; a sidecar the consumer build did not emit fails the load.
  for (const [file, sourceOptions] of [['/sample.pptx', {}], ['/sample.ppt', { legacyPpt }]]) {
    const deck = await PptxPresentation.load(await (await fetch(file)).arrayBuffer(),
      { mode: 'main', fonts: [fontResolver(() => [])], ...sourceOptions });
    deck.destroy();
  }
  window.packedResult = 'passed';
} catch (error) { window.packedResult = String(error?.stack || error); }
`);
  await build({ configFile: false, root: scratch, base: './', logLevel: 'warn', build: { target: 'esnext' } });
  // The consumer build must emit the font-demand collector sidecar: a load
  // without it still succeeds (every subset is demanded), so its absence is
  // checked here directly.
  const sidecars = (await readdir(join(scratch, 'dist', 'assets'))).filter(name => /^pptx-font-demand.*\.mjs$/.test(name));
  assert.equal(sidecars.length, 1, `consumer build emitted ${sidecars.length} font-demand sidecars`);
  // The consumer build emitted the classic chart renderer as its own chunk.
  const chartChunks = (await readdir(join(scratch, 'dist', 'assets'))).filter(name => /^classic-chart-module.*\.js$/.test(name));
  assert.equal(chartChunks.length, 1, `consumer build emitted ${chartChunks.length} classic chart chunks`);
  server = await preview({ configFile: false, root: scratch, preview: { host: '127.0.0.1', port: 0, open: false } });
  browser = await chromium.launch({ channel: 'chrome', headless: true });
  const page = await browser.newPage();
  const sidecarResponses = [];
  const isSidecar = (request) => /\/pptx-font-demand[^/]*\.mjs$/.test(new URL(request.url()).pathname);
  page.context().on('requestfinished', async (request) => {
    if (isSidecar(request)) sidecarResponses.push((await request.response())?.status());
  });
  page.context().on('requestfailed', (request) => { if (isSidecar(request)) sidecarResponses.push('failed'); });
  const chartChunkResponses = [];
  const chartChunkRequestsBeforeCharts = [];
  let chartPhase = false;
  page.on('console', (message) => { if (message.text() === 'ooxml-packed:chart-phase') chartPhase = true; });
  page.on('request', (request) => {
    if (!chartPhase && new URL(request.url()).pathname.endsWith(`/${chartChunks[0]}`)) chartChunkRequestsBeforeCharts.push(request.url());
  });
  page.on('requestfinished', async (request) => {
    if (new URL(request.url()).pathname.endsWith(`/${chartChunks[0]}`)) chartChunkResponses.push((await request.response())?.status());
  });
  const errors = [];
  page.on('pageerror', error => errors.push(error.message));
  await page.goto(server.resolvedUrls.local[0]);
  await page.waitForFunction(() => window.packedResult !== undefined, undefined, { timeout: 90_000 });
  assert.equal(await page.evaluate(() => window.packedResult), 'passed');
  assert.deepEqual(errors, []);
  // Chart-free documents never fetched the renderer chunk; charts did.
  assert.deepEqual(chartChunkRequestsBeforeCharts, []);
  // Main-mode chart sheets fetched the renderer chunk.
  assert.ok(chartChunkResponses.length >= 1 && chartChunkResponses.every(status => status === 200), `chart chunk responses ${JSON.stringify(chartChunkResponses)}`);
  // Both font-source loads' parse workers (PPTX and the legacy PPT source)
  // fetched the sidecar successfully, before any page-side import.
  const workerResponses = [...sidecarResponses];
  assert.ok(workerResponses.length >= 2 && workerResponses.every(status => status === 200), `sidecar responses ${JSON.stringify(workerResponses)}`);
  // The emitted sidecar is served and exports the collector.
  assert.equal(await page.evaluate(async (file) => typeof (await import(new URL('assets/' + file, location.href).href)).collectSlideFontDemand,
    sidecars[0]), 'function');

  console.log('Packed Vite viewers/loaders: DOC/XLS/PPT/ODT and classic charts main + worker passed');
  await page.close();
  await checkBundlerConsumers(scratch, browser);
} finally {
  await browser?.close();
  await server?.close();
  await rm(scratch, { recursive: true, force: true });
}
