// Render the public corpus of one checkout with the specimen list taken from another
// (copy added specimens into the older checkout first, so both draw the same bytes). Pages are written as <out>/<fmt>/<stem>/<n>.png.
//   node render.mjs --root CHECKOUT --inputs CHECKOUT --out DIR [--formats docx,xlsx,pptx]
//        [--stems a,b] [--width N] [--workers N] [--port N] [--demo]
import { spawn } from 'node:child_process';
import { createRequire } from 'node:module';
import { mkdirSync, readdirSync, readFileSync, writeFileSync } from 'node:fs';
import { createHash } from 'node:crypto';
import { join, resolve } from 'node:path';
const a = process.argv.slice(2);
const o = (n, d) => { const i = a.indexOf(n); return i < 0 ? d : a[i + 1]; };
const root = resolve(o('--root')), inputs = resolve(o('--inputs', o('--root'))), out = resolve(o('--out'));
const { chromium } = createRequire(join(inputs, 'package.json'))('@playwright/test');
const formats = o('--formats', 'docx,xlsx,pptx').split(',');
const stems = o('--stems')?.split(',');
const width = o('--width'), workers = Number(o('--workers', 3)), port0 = Number(o('--port', 5300));
const A = {
  docx: { q: (f, corpus) => `file=${f}.docx&width=${width ?? (corpus ? 595 : 612)}`, count: 'pageCount', fn: 'renderDocxVrtPage' },
  pptx: { q: (f) => `pptx=${f}${width ? `&width=${width}` : ''}`, count: 'slideCount', fn: 'renderPptxVrtSlide' },
  xlsx: { q: (f, corpus) => `file=${f}.xlsx&${corpus ? 'rows=40&cols=10&width=1280&height=960' : 'rows=40&cols=20&width=1280&height=960'}`, count: 'sheetCount', fn: 'renderXlsxVrtSheet' },
};
const jobs = [], servers = [];
for (const [k, fmt] of formats.entries()) {
  const port = port0 + k;
  const child = spawn('pnpm', ['exec', 'vite', '--host', '127.0.0.1', '--port', String(port), '--strictPort'], { cwd: join(root, 'packages', fmt), stdio: 'ignore', detached: true });
  servers.push(child);
  for (const sub of ['corpus', 'demo']) {
    if (sub === 'demo' && !a.includes('--demo')) continue;
    for (const f of readdirSync(join(inputs, 'packages', fmt, 'public', sub)).filter((f) => f.endsWith('.' + fmt)).sort()) {
      const stem = f.slice(0, -5);
      if (stems && !stems.some((s) => stem === s || stem.startsWith(s + '-'))) continue;
      jobs.push({ fmt, sub, stem, port });
    }
  }
}
const stop = () => servers.forEach((c) => { try { process.kill(-c.pid); } catch {} });
process.on('exit', stop);
for (const k of formats.keys()) for (let i = 0; ; i++) {
  try { if ((await fetch(`http://127.0.0.1:${port0 + k}/tests/visual/fixture.html`)).ok) break; } catch {}
  if (i > 200) throw new Error('vite did not start');
  await new Promise((r) => setTimeout(r, 250));
}
const browser = await chromium.launch({ executablePath: process.env.CHROMIUM ?? '/opt/pw-browsers/chromium', args: ['--disable-gpu'] });
const index = {};
await Promise.all(Array.from({ length: workers }, async () => {
  const ctx = await browser.newContext({ locale: 'en-US', viewport: { width: 1280, height: 960 }, deviceScaleFactor: 1 });
  let page = await ctx.newPage();
  for (let job; (job = jobs.shift());) {
    const { fmt, sub, stem, port } = job, ad = A[fmt], id = `${fmt}/${stem}`;
    try {
      await page.goto(`http://127.0.0.1:${port}/tests/visual/fixture.html?${ad.q(`${sub}/${stem}`, sub === 'corpus')}${sub === 'corpus' ? '&fonts=corpus' : ''}`, { timeout: 60000 });
      const wait = () => page.waitForFunction(() => ['ready', 'error'].includes(document.body.dataset.status), null, { timeout: 120000 });
      await wait();
      const [st, msg] = await page.evaluate(() => [document.body.dataset.status, document.body.dataset.errorMessage]);
      if (st === 'error') throw new Error(msg);
      if (a.includes('--timing')) console.log(id, 'ready', Math.round(await page.evaluate(() => performance.now())), 'res', await page.evaluate(() => { const r = performance.getEntriesByType('resource'); return [r.length, ...['.woff2','.css','.ts','.wasm'].map((x) => { const y = r.filter((e) => e.name.includes(x)); return x + ':' + y.length + ' end ' + Math.round(Math.max(0, ...y.map((e) => e.responseEnd))); })].join(' '); }));
      const n = Number(await page.evaluate((k) => document.body.dataset[k], ad.count));
      mkdirSync(join(out, id), { recursive: true });
      const hashes = [];
      for (let i = 0; i < n; i++) {
        if (i) await page.evaluate(([fn, i]) => window[fn](i), [ad.fn, i]);
        const buf = Buffer.from((await page.evaluate(() => document.querySelector('canvas').toDataURL('image/png'))).split(',')[1], 'base64');
        writeFileSync(join(out, id, `${i + 1}.png`), buf);
        hashes.push(createHash('sha256').update(buf).digest('hex').slice(0, 16));
      }
      index[id] = hashes;
    } catch (e) { index[id] = `ERROR ${String(e.message).split('\n')[0]}`; }
    if (typeof index[id] === 'string') { await page.close().catch(() => {}); page = await ctx.newPage(); }
  }
}));
await browser.close();
mkdirSync(out, { recursive: true });
writeFileSync(join(out, 'index.json'), JSON.stringify(Object.fromEntries(Object.entries(index).sort()), null, 1));
const errs = Object.entries(index).filter(([, v]) => typeof v === 'string');
console.log(`${out}: ${Object.keys(index).length} files, ${Object.values(index).flat().length} pages, errors ${errs.length}`);
errs.forEach((e) => console.log(...e));
process.exit(0);
