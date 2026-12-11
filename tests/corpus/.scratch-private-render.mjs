import { spawn } from 'node:child_process';
import { mkdirSync, readdirSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { chromium } from '@playwright/test';
const [dir, prefix, out] = process.argv.slice(2);
const pkgDir = resolve('packages/docx'); const port = 5197;
const stems = readdirSync(join(pkgDir, 'public', dir)).filter((f) => f.endsWith('.docx') && f.startsWith(prefix)).map((f) => f.slice(0, -5)).sort();
mkdirSync(out, { recursive: true });
const child = spawn('pnpm', ['exec', 'vite', '--host', '127.0.0.1', '--port', String(port), '--strictPort'], { cwd: pkgDir, stdio: 'ignore', detached: true });
const stop = () => { try { process.kill(-child.pid); } catch {} };
const base = `http://127.0.0.1:${port}`;
for (let i = 0; i < 120; i++) { try { if ((await fetch(base + '/tests/visual/fixture.html')).ok) break; } catch { await new Promise((r) => setTimeout(r, 500)); } }
const browser = await chromium.launch();
try {
  const page = await browser.newPage();
  for (const stem of stems) {
    await page.goto(`${base}/tests/visual/fixture.html?file=${encodeURIComponent(`${dir}/${stem}.docx`)}&width=612`, { timeout: 60000 });
    await page.waitForFunction(() => ['ready', 'error'].includes(document.body.dataset.status), null, { timeout: 120000 });
    const dataUrl = await page.evaluate(() => document.querySelector('canvas')?.toDataURL('image/png'));
    writeFileSync(join(out, `${stem}.png`), Buffer.from(dataUrl.split(',')[1], 'base64'));
    console.log(stem, await page.evaluate(() => document.body.dataset.status));
  }
} finally { await browser.close(); stop(); }
