// Raw and gzip -9 size of every public JS entry (its static import graph) and every WASM file: size.mjs OLD NEW
import { readFileSync, existsSync, readdirSync, statSync } from 'node:fs';
import { join, resolve, dirname, basename } from 'node:path';
import { gzipSync } from 'node:zlib';
const [o, n] = process.argv.slice(2);
const EDGE = /(?:\bfrom\s*|\bimport\s*)(["'])(\.{1,2}\/[^"']+)\1/g;
const graph = (e) => { const s = new Set(), q = [resolve(e)]; while (q.length) { const f = q.pop(); if (s.has(f)) continue; s.add(f); for (const m of readFileSync(f, 'utf8').matchAll(EDGE)) { const t = resolve(dirname(f), m[2]); if (/\.m?js$/.test(t) && existsSync(t)) q.push(t); } } return s; };
const sz = (fs) => { let r = 0, g = 0; for (const f of fs) { const b = readFileSync(f); r += b.length; g += gzipSync(b, { level: 9 }).length; } return [r, g]; };
const walk = (d) => readdirSync(d, { withFileTypes: true }).flatMap((e) => e.isDirectory() ? walk(join(d, e.name)) : [join(d, e.name)]);
const measure = (root) => {
  const m = {};
  for (const [pkg, dir] of [['ooxml', '.'], ['legacy-office', 'packages/legacy-office'], ['opendocument', 'packages/opendocument']]) {
    const j = JSON.parse(readFileSync(join(root, dir, 'package.json')));
    for (const [k, v] of Object.entries(j.exports)) { const f = join(root, dir, v.import ?? v.default ?? v); if (/\.m?js$/.test(f) && existsSync(f)) { m[`js ${pkg} ${k} (static graph)`] = sz(graph(f)); m[`js ${pkg} ${k} (entry file)`] = sz([f]); } }
    const dist = join(root, dir, 'dist'), all = walk(dist);
    const put = (kind, fs, re, measure) => { const by = {}; for (const f of fs) (by[basename(f).replace(re, '')] ??= []).push(measure(f)); for (const [n, l] of Object.entries(by)) l.sort((p, q) => p[0] - q[0]).forEach((x, i) => { m[`${kind} ${pkg} ${n}${l.length > 1 ? ` [${i + 1}/${l.length} by size]` : ''}`] = x; }); };
    put('wasm', all.filter((f) => f.endsWith('.wasm')), /-[\w-]{8}(?=\.wasm$)/, (f) => sz([f]));
    put('worker', all.filter((f) => /worker.*\.m?js$/i.test(basename(f))), /-[\w-]{8}(?=\.m?js$)/, (f) => sz(graph(f)));
    m[`all js ${pkg} dist`] = sz(all.filter((f) => /\.m?js$/.test(f)));
  }
  return m;
};
const a = measure(o), b = measure(n);
for (const k of [...new Set([...Object.keys(a), ...Object.keys(b)])]) { const x = a[k], y = b[k]; if (!x || !y) { console.log(k, 'only', x ? 'old' : 'new', x ?? y); continue; } const p = (i) => `${(x[i] / 1024).toFixed(1)} -> ${(y[i] / 1024).toFixed(1)} KiB (${((y[i] / x[i] - 1) * 100).toFixed(1)}%)`; console.log(`${k.padEnd(62)} raw ${p(0)}  gz ${p(1)}`); }
