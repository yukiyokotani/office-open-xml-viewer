import { afterEach, describe, expect, it } from 'vitest';
import { build } from 'vite';
import { execFileSync } from 'node:child_process';
import { mkdtempSync, mkdirSync, readFileSync, realpathSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { resolve } from 'node:path';
import { wasmAssetUrl } from '../vite.config';

const fixtures: string[] = [];
afterEach(() => {
  for (const fixture of fixtures.splice(0)) rmSync(fixture, { recursive: true, force: true });
});

describe('library URL sidecar build', () => {
  it('keeps a font outside ESM and CJS bundles with usable file URLs', async () => {
    const fixture = mkdtempSync(resolve(tmpdir(), 'ooxml-asset-build-'));
    fixtures.push(fixture);
    mkdirSync(resolve(fixture, 'src'));
    writeFileSync(resolve(fixture, 'src/font.ttf'), 'font bytes');
    writeFileSync(resolve(fixture, 'src/index.ts'), `import url from './font.ttf?url'; export { url };`);
    await build({
      configFile: false, root: fixture, logLevel: 'silent',
      plugins: [wasmAssetUrl()],
      build: {
        lib: { entry: resolve(fixture, 'src/index.ts'), formats: ['es', 'cjs'], fileName: (format) => `index.${format === 'es' ? 'mjs' : 'cjs'}` },
        rollupOptions: { output: { assetFileNames: '[name][extname]' } },
      },
    });

    expect(readFileSync(resolve(fixture, 'dist/font.ttf'), 'utf8')).toBe('font bytes');
    const esm = readFileSync(resolve(fixture, 'dist/index.mjs'), 'utf8');
    const cjs = readFileSync(resolve(fixture, 'dist/index.cjs'), 'utf8');
    expect(esm).not.toContain('data:font');
    expect(cjs).not.toContain('data:font');
    const cjsUrl = execFileSync(process.execPath, ['-e', `console.log(require(${JSON.stringify(resolve(fixture, 'dist/index.cjs'))}).url)`], { encoding: 'utf8' }).trim();
    expect(realpathSync(new URL(cjsUrl))).toBe(realpathSync(resolve(fixture, 'dist/font.ttf')));
  });
});
