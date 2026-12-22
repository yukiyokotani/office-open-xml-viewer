// Interleaved speed comparison of production bundles (dist/) in Chromium.
//   node bench.mjs --modules CHECKOUT --v old=CHECKOUT,new=CHECKOUT[,more=...] --runs 12 --warm 4 [--cold] FILE...
// --cold opens a new page for every run (module, worker and WASM start-up included).
// Per file: load (parse), layout (DOCX: first pageCount read), paint (first page/slide/viewport, incl. a pixel read), total.
import { createServer } from 'node:http';
import { createRequire } from 'node:module';
import { readFileSync, existsSync, writeFileSync } from 'node:fs';
import { join, extname, basename, resolve } from 'node:path';
const a = process.argv.slice(2), o = (n, d) => { const i = a.indexOf(n); if (i < 0) return d; const v = a[i + 1]; a.splice(i, 2); return v; };
const mod = resolve(o('--modules')), roots = Object.fromEntries(o('--v').split(',').map((x) => { const [n, d] = x.split('='); return [n, resolve(d)]; })), V = Object.keys(roots), runs = +o('--runs', 12), warm = +o('--warm', 4), json = o('--json');
const cold = a.includes('--cold'); if (cold) a.splice(a.indexOf('--cold'), 1);
const files = a.map((f) => resolve(f));
const { chromium } = createRequire(join(mod, 'package.json'))('@playwright/test');
const MIME = { '.mjs': 'text/javascript', '.js': 'text/javascript', '.wasm': 'application/wasm', '.css': 'text/css', '.html': 'text/html' };
const server = createServer((q, r) => {
  const p = decodeURIComponent(new URL(q.url, 'http://x').pathname);
  let f;
  const seg = p.split('/')[1];
  if (roots[seg] && p === `/${seg}/`) { r.setHeader('content-type', 'text/html'); return r.end('<!doctype html><canvas id=c></canvas>'); }
  if (p.startsWith('/doc/')) f = files[+p.slice(5)];
  else if (p.startsWith('/fonts/')) f = join(mod, 'packages/docx/node_modules/@fontsource', p.slice(7));
  else if (roots[seg]) f = join(roots[seg], 'dist', p.slice(seg.length + 2));
  if (!f || !existsSync(f)) { r.statusCode = 404; return r.end(); }
  r.setHeader('content-type', MIME[extname(f)] ?? 'application/octet-stream'); r.end(readFileSync(f));
}).listen(0);
await new Promise((r) => server.once('listening', r));
const base = `http://127.0.0.1:${server.address().port}`;
const browser = await chromium.launch({ executablePath: process.env.CHROMIUM ?? '/opt/pw-browsers/chromium', args: ['--disable-gpu'] });
const page = {};
const open = async (v) => {
  await page[v]?.context().close();
  page[v] = await (await browser.newContext({ locale: 'en-US' })).newPage();
  page[v].on('pageerror', (e) => console.error(v, e.message));
  await page[v].goto(`${base}/${v}/`);
  await page[v].evaluate(async () => {
    for (const s of ['noto-sans/400', 'noto-sans/700', 'noto-sans-jp/400', 'noto-sans-jp/700']) await new Promise((r) => { const l = document.createElement('link'); l.rel = 'stylesheet'; l.href = `/fonts/${s}.css`; l.onload = l.onerror = r; document.head.append(l); });
    await Promise.all([...document.fonts].map((f) => f.load()));
  });
};
for (const v of V) await open(v);
const measure = (v, i, fmt) => page[v].evaluate(async ({ v, i, fmt }) => {
  const m = await import(`/${v}/${fmt}.mjs`);
  const buf = await (await fetch(`/doc/${i}`)).arrayBuffer();
  const c = document.getElementById('c'), px = () => c.getContext('2d').getImageData(0, 0, 1, 1);
  const t0 = performance.now(), out = {};
  const D = { docx: m.DocxDocument, xlsx: m.XlsxWorkbook, pptx: m.PptxPresentation }[fmt];
  const d = await D.load(buf, { useGoogleFonts: false });
  const t1 = performance.now(); out.parse = t1 - t0;
  let t2 = t1;
  if (fmt === 'docx') { out.units = d.pageCount; t2 = performance.now(); out.layout = t2 - t1; await d.renderPage(c, 0, { width: 800, dpr: 1 }); }
  else if (fmt === 'pptx') { out.units = d.slideCount; await d.renderSlide(c, 0, { width: 960, dpr: 1 }); }
  else { out.units = d.sheetCount; await d.renderViewport(c, 0, { row: 1, col: 1, rows: 45, cols: 14 }, { width: 1280, height: 960, dpr: 1 }); }
  px(); const t3 = performance.now(); out.paint = t3 - t2; out.total = t3 - t0;
  if (fmt === 'pptx') { const n = Math.min(d.slideCount, 10); for (let k = 0; k < n; k++) await d.renderSlide(c, k, { width: 960, dpr: 1 }); px(); out.slides10 = performance.now() - t3; }
  if (fmt === 'docx') { const n = Math.min(d.pageCount, 10); for (let k = 0; k < n; k++) await d.renderPage(c, k, { width: 800, dpr: 1 }); px(); out.pages10 = performance.now() - t3; }
  if (fmt === 'xlsx') { for (let k = 0; k < 10; k++) await d.renderViewport(c, 0, { row: 1 + 20 * k, col: 1, rows: 45, cols: 14 }, { width: 1280, height: 960, dpr: 1 }); px(); out.scroll10 = performance.now() - t3; }
  d.destroy(); return out;
}, { v, i, fmt });
const med = (x) => { x = [...x].sort((p, q) => p - q); const h = x.length >> 1; return x.length % 2 ? x[h] : (x[h - 1] + x[h]) / 2; };
const result = {};
for (const [i, f] of files.entries()) {
  const fmt = extname(f).slice(1), s = Object.fromEntries(V.map((v) => [v, []]));
  for (let k = 0; k < warm + runs; k++) for (let j = 0; j < V.length; j++) {
    const v = V[(j + k) % V.length];
    if (cold) await open(v);
    const r = await measure(v, i, fmt); if (k >= warm) s[v].push(r);
  }
  for (const m of Object.keys(s[V[0]][0]).filter((k) => k !== 'units')) {
    const x = Object.fromEntries(V.map((v) => [v, s[v].map((r) => r[m])]));
    result[`${basename(f)}|${m}`] = x;
    const [lo, md] = [Math.min(...x[V[0]]), med(x[V[0]])], pc = (q, r) => `${q.toFixed(1)}${r ? ` (${((q / r - 1) * 100).toFixed(1)}%)` : ''}`;
    console.log(`${basename(f).slice(0, 26).padEnd(27)}${m.padEnd(9)}` + V.map((v, j) => `${v}: min ${pc(Math.min(...x[v]), j && lo)} med ${pc(med(x[v]), j && md)}`).join(' | '));
  }
}
if (json) writeFileSync(json, JSON.stringify(result));
await browser.close(); server.close();
