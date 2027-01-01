// The math entry and the other URL-loaded assets of the packed packages in
// consumers that resolve asset URLs differently from a Vite production build:
// webpack 5, a page below a sub-path, assets on another origin, a policy
// without eval, and the Vite dev server. Called by check-packed-packages.mjs.
//
// Next.js is not built here: it would add its download and two builds to every
// run. Check it by hand when an asset URL or its resolver changes. In a new
// folder, install next, react, react-dom and the packed tarball, render a
// document with equations from a 'use client' page with and without `math` in
// both modes, then run `next build --turbopack` and `next build --webpack`,
// each followed by `next start`. The equations must add ink in all four cases.
import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { createRequire } from 'node:module';
import { createServer } from 'node:http';
import { cp, mkdir, readFile, writeFile } from 'node:fs/promises';
import { extname, join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { build, createServer as createDevServer } from 'vite';

const TYPES = { '.html': 'text/html', '.js': 'text/javascript', '.mjs': 'text/javascript', '.wasm': 'application/wasm' };
// Nothing here may need 'unsafe-eval'. The parse workers are inlined.
const POLICY = "default-src 'self'; script-src 'self' 'wasm-unsafe-eval'; worker-src 'self' blob: data:; "
  + "connect-src 'self' data: blob:; img-src 'self' data: blob:; style-src 'self' 'unsafe-inline'; font-src 'self' data: blob:";

const PAGE = `
import { DocxDocument } from '@silurus/ooxml/docx';
import { PptxPresentation, fontResolver } from '@silurus/ooxml/pptx';
import { XlsxWorkbook } from '@silurus/ooxml/xlsx';
import { math } from '@silurus/ooxml/math';
import { threeD } from '@silurus/ooxml/three-d';
import { regionMap } from '@silurus/ooxml/region-map';
import { chartEx } from '@silurus/ooxml/chart-ex';
import { tiff } from '@silurus/ooxml/tiff';
import { legacyDoc } from '@silurus/ooxml-legacy-office/doc';
import { odt } from '@silurus/ooxml-opendocument/odt';
const modules = { threeD, regionMap, chartEx, tiff };
const ink = (bitmap) => {
  const context = new OffscreenCanvas(bitmap.width, bitmap.height).getContext('2d');
  context.drawImage(bitmap, 0, 0);
  const { data } = context.getImageData(0, 0, bitmap.width, bitmap.height);
  bitmap.close();
  let count = 0;
  for (let i = 0; i < data.length; i += 4) if (data[i + 3] > 0 && data[i] + data[i + 1] + data[i + 2] < 600) count += 1;
  return count;
};
const using = async (loading, read) => {
  const engine = await loading;
  try { return await read(engine); } finally { engine.destroy(); }
};
(async () => {
  const result = {};
  for (const mode of window.packedModes ?? ['main', 'worker']) {
    const page = (options) => using(DocxDocument.load('./equations.docx', { mode, ...options }),
      async (engine) => ink(await engine.renderPageToBitmap(0)));
    result[mode] = {
      plain: await page({}),
      math: await page({ math, ...modules }),
      deck: await using(PptxPresentation.load('./sample.pptx', { mode, math, fonts: [fontResolver(() => [])] }),
        async (engine) => ink(await engine.renderSlideToBitmap(0))),
      charts: await using(XlsxWorkbook.load('./charts.xlsx', { mode, math }), async (engine) => ink(
        await engine.renderViewportToBitmap(0, { row: 0, col: 0, rows: 60, cols: 30 }, { width: 800, height: 600 }))),
      doc: await using(DocxDocument.load('./sample.doc', { mode, legacyDoc }), (engine) => engine.pageCount),
      odt: await using(DocxDocument.load('./sample.odt', { mode, odt }), (engine) => engine.pageCount),
    };
  }
  window.packedResult = result;
})().catch((error) => { window.packedResult = String(error?.stack || error); });
`;

/** Serve `directory` below `prefix`; every response carries `headers`. */
async function serve(directory, prefix, headers) {
  const requests = [];
  const server = createServer(async (request, response) => {
    const { pathname } = new URL(request.url, 'http://localhost');
    try {
      assert.ok(pathname.startsWith(prefix) && !pathname.includes('..'));
      const file = pathname.slice(prefix.length) || 'index.html';
      const bytes = await readFile(join(directory, file));
      requests.push(file);
      response.writeHead(200, { 'content-type': TYPES[extname(file)] ?? 'application/octet-stream', ...headers }).end(bytes);
    } catch { response.writeHead(404, headers).end(); }
  });
  await new Promise((resolve) => server.listen(0, '127.0.0.1', resolve));
  return { url: `http://127.0.0.1:${server.address().port}${prefix}`, requests, close: () => new Promise((resolve) => { server.close(resolve); server.closeAllConnections(); }) };
}

async function runPage(browser, name, url, modes) {
  const page = await browser.newPage();
  try {
    const errors = [];
    page.on('pageerror', (error) => errors.push(error.message));
    await page.addInitScript((value) => { window.packedModes = value; }, modes);
    await page.goto(url);
    await page.waitForFunction(() => window.packedResult !== undefined, undefined, { timeout: 60_000 })
      .catch((error) => { throw new Error(`${name}: ${errors.join('; ') || error.message}`); });
    const result = await page.evaluate(() => window.packedResult);
    assert.equal(typeof result, 'object', `${name}: ${result}`);
    assert.deepEqual(errors, [], name);
    assert.deepEqual(Object.keys(result), modes, name);
    for (const [mode, { plain, math, deck, charts, doc, odt }] of Object.entries(result)) {
      const label = `${name}, ${mode} mode`;
      assert.ok(plain > 0 && math > plain * 1.05, `${label}: equations added no ink (${plain} -> ${math})`);
      assert.ok(deck > 0 && charts > 0 && doc === 1 && odt === 1, `${label}: ${JSON.stringify({ deck, charts, doc, odt })}`);
    }
  } finally { await page.close(); }
}

/** webpack, installed from the lock file of `tests/bundlers`. */
async function installWebpack(scratch) {
  const directory = join(scratch, 'bundlers');
  await mkdir(directory);
  await cp(fileURLToPath(new URL('../tests/bundlers', import.meta.url)), directory, { recursive: true });
  execFileSync('npm', ['ci', '--ignore-scripts', '--no-audit', '--no-fund'], { cwd: directory, stdio: 'pipe' });
  return createRequire(join(directory, 'package.json'))('webpack');
}

function webpackBuild(webpack, scratch, output, publicPath) {
  return new Promise((resolve, reject) => {
    webpack({
      context: scratch, mode: 'production', entry: './bundlers.js', performance: { hints: false },
      output: { path: output, filename: 'main.js', publicPath },
    }, (error, stats) => {
      if (error) return reject(error);
      const { errors, warnings } = stats.toJson({ all: false, errors: true, warnings: true });
      // A computed import that webpack may follow is a warning here and an
      // empty module at run time.
      const problems = [...errors, ...warnings].map(({ message }) => message);
      return problems.length > 0 ? reject(new Error(`webpack: ${problems.join('\n')}`)) : resolve();
    });
  });
}

/** `scratch` is the consumer check-packed-packages.mjs installed, with its
 * fixtures in `public/`. */
export async function checkBundlerConsumers(scratch, browser) {
  const webpack = await installWebpack(scratch);
  await writeFile(join(scratch, 'bundlers.js'), PAGE);
  const html = (src, type = '') => `<!doctype html><meta charset="utf-8"><link rel="icon" href="data:,"><script ${type} src="${src}"></script>`;
  await writeFile(join(scratch, 'bundlers.html'), html('./bundlers.js', 'type="module"'));
  const output = (name) => join(scratch, `dist-${name}`);
  const cdn = await serve(output('cdn'), '/pkg/', { 'access-control-allow-origin': '*' });
  const servers = [cdn];
  let dev;
  try {
    // Settle all before a failure: the caller removes the folder they write to.
    const builds = await Promise.allSettled([
      webpackBuild(webpack, scratch, output('webpack'), 'auto'),
      webpackBuild(webpack, scratch, output('cdn'), cdn.url),
      build({
        configFile: false, root: scratch, base: './', logLevel: 'error',
        build: { target: 'esnext', outDir: output('vite'), rolldownOptions: { input: join(scratch, 'bundlers.html') } },
      }),
    ]);
    for (const { reason } of builds) if (reason) throw reason;
    for (const name of ['webpack', 'cdn-page']) {
      await cp(join(scratch, 'public'), output(name), { recursive: true });
      await writeFile(join(output(name), 'index.html'), html(name === 'webpack' ? './main.js' : `${cdn.url}main.js`));
    }
    const subpath = await serve(output('webpack'), '/app/viewer/', { 'content-security-policy': POLICY });
    servers.push(subpath);
    await runPage(browser, 'webpack below a sub-path', subpath.url, ['main', 'worker']);
    // webpack names assets by hash; the sidecar modules keep their extension.
    // A missing font-demand sidecar fails no load, so its request is checked.
    assert.ok(subpath.requests.some((file) => file.endsWith('.mjs')), 'webpack served no sidecar module');

    const page = await serve(output('cdn-page'), '/app/', {});
    servers.push(page);
    // Browsers refuse to construct a worker from another origin's script, so
    // worker mode is not possible with these assets.
    await runPage(browser, 'webpack with assets on another origin', page.url, ['main']);

    const vite = await serve(output('vite'), '/app/viewer/', { 'content-security-policy': POLICY });
    servers.push(vite);
    await runPage(browser, 'Vite below a sub-path', `${vite.url}bundlers.html`, ['main', 'worker']);

    dev = await createDevServer({ configFile: false, root: scratch, logLevel: 'error', server: { host: '127.0.0.1', port: 0 } });
    await dev.listen();
    await runPage(browser, 'Vite dev server', `${dev.resolvedUrls.local[0]}bundlers.html`, ['main', 'worker']);
  } finally {
    await dev?.close();
    await Promise.all(servers.map((server) => server.close()));
  }
  console.log('Packed bundler consumers: webpack (sub-path, other origin), Vite sub-path and dev server passed');
}
