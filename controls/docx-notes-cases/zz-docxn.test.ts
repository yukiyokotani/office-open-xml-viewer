// Random documents with footnotes, and the reduced case beside this file. Temporary tooling: copy both
// .ts files to packages/docx/src (they need the built parser), do not commit them there, and run there
//   FLOAT=1 FZ=dense:200014:200015 FO=<out> npx vitest run --maxWorkers 1 src/zz-docxn.test.ts
// FLOAT=1 positions most tables (w:tblpPr); NOMODE=1 leaves compatibilityMode out. FZ: kind:first:last seed (last
// excluded), comma separated. SH=kind:seed:CLASS reduces a failing document (MS = time in ms), MP=<file.json> maps one.
// Classes: FAIL does not open, LOSTBODY/LOSTNOTE words missing, DUP words twice, ORDER; these count. A few lost body
// words beside a positioned table are words broken over two lines, not a loss. OVERLAP, LOW, BLOW, BOFF, PAGES and SLOW
// also come from tables whose position covers the notes and from whole rows taller than a page.
/// <reference types="node" />
import { appendFileSync, writeFileSync } from 'node:fs';
import { readFile, writeFile } from 'node:fs/promises';
import { it } from 'vitest';
import init from './wasm/docx_parser.js';
import { check, gen, shrink, show, map, type Kind } from './zz-docxn-lib.js';
it('fuzz', async () => {
  await init({ module_or_path: await readFile(new URL('./wasm/docx_parser_bg.wasm', import.meta.url)) });
  writeFileSync(process.env.FO!, ''); const out = { push: (...x: string[]) => appendFileSync(process.env.FO!, `${x.join('\n')}\n`) }; const sum: Record<string, number> = {};
  for (const spec of (process.env.FZ ? process.env.FZ.split(',') : [])) { const [kind, a, b] = spec.split(':') as [Kind, string, string]; const t = performance.now();
    for (let s = Number(a); s < Number(b); s++) { const t0 = performance.now(); const es = check(s, kind); const took = performance.now() - t0; if (took > 5000) es.push(`SLOW ${Math.round(took)}`); for (const e of es) { out.push(`${kind}:${s} ${e}`); const k = `${kind} ${e.split(' ')[0]}`; sum[k] = (sum[k] ?? 0) + 1; } }
    out.push(`# ${kind} ${a}-${b} ${Math.round(performance.now() - t)}ms`); }
  out.push(`# ${JSON.stringify(sum)}`);
  for (const spec of process.env.SH ? process.env.SH.split(',') : []) { const [kind, seed, cls] = spec.split(':') as [Kind, string, string]; const t = shrink(gen(Number(seed), kind).spec, cls, Number(process.env.MS ?? 30000)); out.push(`== ${spec} -> ${check(0, kind, t).join(' ; ')}`, show(t)); await writeFile(`${process.env.FO}.${kind}${seed}${cls}.json`, JSON.stringify(t)); }
 
  for (const f of process.env.MP ? process.env.MP.split(',') : []) { const t = JSON.parse(await readFile(f, 'utf8')); out.push(`== ${f} -> ${check(0, 'dense', t).join(' ; ')}`, show(t)); try { out.push(map(t)); } catch (e) { out.push(String((e as Error).stack).slice(0, 900)); } }
  
}, 900_000);
