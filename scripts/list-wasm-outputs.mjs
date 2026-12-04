#!/usr/bin/env node
// Print the generated WASM reader directories `pnpm build:wasm` writes, one
// per line as `<dir> <out-name>`, derived from the same manifests the build
// reads, so CI archives and verifies exactly what the build produces (a new
// reader or OpenDocument export needs no CI edit):
//   - the root `build:wasm` script names the per-package `wasm*` scripts
//     (following `pnpm build:wasm:*` aliases),
//   - `node scripts/build-opendocument-wasm.mjs` builds one `wasm:<format>`
//     script per `package.json#exports` key of packages/opendocument (the
//     same rule, and the same failure, as that script),
//   - each `wasm-pack build` script gives `--out-dir` (relative to the
//     package's parser/ directory) and `--out-name` (default: the parser
//     crate name with `-` replaced by `_`).
import { readFileSync, readdirSync } from 'node:fs';
import { join, normalize } from 'node:path';

const root = new URL('..', import.meta.url).pathname;
const readJson = path => JSON.parse(readFileSync(join(root, path), 'utf8'));
const rootScripts = readJson('package.json').scripts;

const packages = new Map();
for (const dir of readdirSync(join(root, 'packages'))) {
  try {
    const manifest = readJson(`packages/${dir}/package.json`);
    packages.set(manifest.name, { dir: `packages/${dir}`, manifest });
  } catch {
    // not a package directory
  }
}

const jobs = []; // { pkg, script }
function expand(command) {
  for (const part of command.split('&&').map(s => s.trim())) {
    let match;
    if ((match = /^pnpm --filter (\S+) (\S+)$/.exec(part))) {
      jobs.push({ pkg: match[1], script: match[2] });
    } else if ((match = /^pnpm (build:wasm:\S+)$/.exec(part))) {
      if (!rootScripts[match[1]]) throw new Error(`root script ${match[1]} is missing`);
      expand(rootScripts[match[1]]);
    } else if (part === 'node scripts/build-opendocument-wasm.mjs') {
      const { manifest } = packages.get('@silurus/ooxml-opendocument');
      for (const entry of Object.keys(manifest.exports)) {
        const format = entry.replace(/^\.\//, '');
        if (!manifest.scripts[`wasm:${format}`]) {
          throw new Error(`opendocument exports ./${format} but has no wasm:${format} script`);
        }
        jobs.push({ pkg: manifest.name, script: `wasm:${format}` });
      }
    } else {
      throw new Error(`unrecognized build:wasm step: ${part}`);
    }
  }
}
expand(rootScripts['build:wasm']);

const lines = [];
for (const { pkg, script } of jobs) {
  const info = packages.get(pkg);
  if (!info) throw new Error(`unknown package ${pkg}`);
  const command = info.manifest.scripts[script];
  const outDir = /--out-dir (\S+)/.exec(command ?? '')?.[1];
  if (!outDir) throw new Error(`${pkg} ${script} has no wasm-pack --out-dir`);
  let name = /--out-name (\S+)/.exec(command)?.[1];
  if (!name) {
    const cargo = readFileSync(join(root, info.dir, 'parser/Cargo.toml'), 'utf8');
    name = /^name\s*=\s*"([^"]+)"/m.exec(cargo)[1].replace(/-/g, '_');
  }
  lines.push(`${normalize(join(info.dir, 'parser', outDir))} ${name}`);
}
console.log([...new Set(lines)].sort().join('\n'));
