// CPU self time by function while a document loads: profile.mjs MODULES FILE OUT DIST_PARENT...
import { createServer } from 'node:http'; import { createRequire } from 'node:module'; import { readFileSync, existsSync, writeFileSync } from 'node:fs'; import { join, extname, resolve } from 'node:path';
const [mod, file, out, ...roots] = process.argv.slice(2); const { chromium } = createRequire(join(resolve(mod), 'package.json'))('@playwright/test');
const MIME = { '.mjs': 'text/javascript', '.js': 'text/javascript', '.wasm': 'application/wasm', '.css': 'text/css' };
const server = createServer((q, r) => { const p = decodeURIComponent(new URL(q.url, 'http://x').pathname), s = p.split('/')[1]; let f;
  if (/^\/\d+\/$/.test(p)) { r.setHeader('content-type', 'text/html'); return r.end('<!doctype html><canvas id=c></canvas>'); }
  if (p === '/doc') f = file; else if (p.startsWith('/fonts/')) f = join(resolve(mod), 'packages/docx/node_modules/@fontsource', p.slice(7)); else if (roots[s]) f = join(roots[s], 'dist', p.slice(s.length + 2));
  if (!f || !existsSync(f)) { r.statusCode = 404; return r.end(); } r.setHeader('content-type', MIME[extname(f)] ?? 'application/octet-stream'); r.end(readFileSync(f)); }).listen(0);
await new Promise((r) => server.once('listening', r));
const b = await chromium.launch({ executablePath: '/opt/pw-browsers/chromium', args: ['--disable-gpu'] }), fmt = extname(file).slice(1), res = [];
for (let i = 0; i < roots.length; i++) {
  const p = await (await b.newContext({ locale: 'en-US' })).newPage(); await p.goto(`http://127.0.0.1:${server.address().port}/${i}/`);
  const c = await p.context().newCDPSession(p); await c.send('Profiler.enable'); await c.send('Profiler.setSamplingInterval', { interval: 500 });
  await p.evaluate(async () => { for (const s of ['noto-sans/400', 'noto-sans/700', 'noto-sans-jp/400', 'noto-sans-jp/700']) await new Promise((r) => { const l = document.createElement('link'); l.rel = 'stylesheet'; l.href = `/fonts/${s}.css`; l.onload = l.onerror = r; document.head.append(l); }); await Promise.all([...document.fonts].map((f) => f.load())); });
  const run = (n) => p.evaluate(async ([i, fmt, n]) => { const m = await import(`/${i}/${fmt}.mjs`); const D = m.DocxDocument ?? m.PptxPresentation; const buf = await (await fetch('/doc')).arrayBuffer(); const t = performance.now(); const d = await D.load(buf, { useGoogleFonts: false }); if (fmt === 'docx') void d.pageCount; else for (let q = 0; q < n; q++) for (let k = 0; k < Math.min(10, d.slideCount); k++) await d.renderSlide(document.getElementById('c'), k, { width: 960, dpr: 1 }); const e = performance.now() - t; d.destroy?.(); return e; }, [i, fmt, n]);
  await run(1); await c.send('Profiler.start'); const ms = await run(5); const { profile } = await c.send('Profiler.stop');
  const self = {}, by = new Map(profile.nodes.map((n) => [n.id, n])); profile.samples.forEach((s, k) => { const f = by.get(s).callFrame, key = f.functionName || `(anon ${f.url.split('/').pop()}:${f.lineNumber})`; self[key] = (self[key] ?? 0) + profile.timeDeltas[k] / 1000; });
  const total = {}; const par = new Map(); for (const n of profile.nodes) for (const ch of n.children ?? []) par.set(ch, n.id);
  profile.samples.forEach((s, k) => { const seen = new Set(); for (let q = s; q; q = par.get(q)) { const f = by.get(q).callFrame.functionName; if (f && !seen.has(f)) { seen.add(f); total[f] = (total[f] ?? 0) + profile.timeDeltas[k] / 1000; } } });
  res.push({ root: roots[i], ms, self, total }); console.log(roots[i], ms.toFixed(0));
}
writeFileSync(out, JSON.stringify(res));
for (const kind of ['self', 'total']) { const [x, y] = [res[0][kind], res.at(-1)[kind]]; console.log(`== ${kind} ms, first -> last`); for (const k of [...new Set([...Object.keys(x), ...Object.keys(y)])].sort((p, q) => ((y[q] ?? 0) - (x[q] ?? 0)) - ((y[p] ?? 0) - (x[p] ?? 0))).slice(0, 25)) console.log(k.padEnd(48), (x[k] ?? 0).toFixed(0), '->', (y[k] ?? 0).toFixed(0)); }
await b.close(); server.close();
