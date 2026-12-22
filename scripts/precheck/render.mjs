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
  let page, at;
  for (let job; (job = jobs.shift());) {
    const { fmt, sub, stem, port } = job, id = `${fmt}/${stem}`;
    try {
      if (at !== port) {
        await page?.close(); page = await ctx.newPage();
        await page.goto(`http://127.0.0.1:${port}/tests/visual/precheck-batch.html`, { timeout: 60000 });
        await page.waitForFunction(() => document.body.dataset.status === 'ready', null, { timeout: 90000 }); at = port;
      }
      const n = await page.evaluate(([f, w]) => window.loadDoc(f, w), [`${sub}/${stem}.${fmt}`, Number(width) || 0]);
      mkdirSync(join(out, id), { recursive: true });
      const hashes = [];
      for (let i = 0; i < n; i++) {
        const buf = Buffer.from((await page.evaluate(async (i) => { await window.unit(i); return document.getElementById('canvas').toDataURL('image/png'); }, i)).split(',')[1], 'base64');
        writeFileSync(join(out, id, `${i + 1}.png`), buf);
        hashes.push(createHash('sha256').update(buf).digest('hex').slice(0, 16));
      }
      index[id] = hashes;
    } catch (e) { index[id] = `ERROR ${String(e.message).split('\n')[0]}`; at = undefined; }
  }
}));
await browser.close();
mkdirSync(out, { recursive: true });
writeFileSync(join(out, 'index.json'), JSON.stringify(Object.fromEntries(Object.entries(index).sort()), null, 1));
const errs = Object.entries(index).filter(([, v]) => typeof v === 'string');
console.log(`${out}: ${Object.keys(index).length} files, ${Object.values(index).flat().length} pages, errors ${errs.length}`);
errs.forEach((e) => console.log(...e));
process.exit(0);
