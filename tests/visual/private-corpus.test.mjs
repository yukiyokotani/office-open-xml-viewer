import assert from 'node:assert/strict';
import { execFileSync, spawnSync } from 'node:child_process';
import {
  cpSync,
  existsSync,
  linkSync,
  mkdirSync,
  mkdtempSync,
  readFileSync,
  readdirSync,
  realpathSync,
  renameSync,
  rmSync,
  symlinkSync,
  unlinkSync,
  writeFileSync,
} from 'node:fs';
import { tmpdir } from 'node:os';
import { createHash } from 'node:crypto';
import { dirname, join, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';
import test from 'node:test';
import { PNG } from 'pngjs';
import { createBaselineWorktree } from './baseline-worktree.mjs';
import {
  captureOrCompareSelfVrtItem,
  clearSelfVrtCandidateOutput,
  prepareSelfVrtCorpus,
  harnessBootstrapDiffViolations,
  lockfileBootstrapDiffViolations,
  pngPixelsEqual,
  routeSelfVrtInput,
  selfVrtBaselineRoot,
  selfVrtCorpusFiles,
  selfVrtInputPath,
  verifyBaselineCheckout,
  verifySelfVrtItemManifest,
} from './private-corpus.mjs';

test('private corpus self-VRT compares decoded pixels, not encoder bytes', () => {
  const image = new PNG({ width: 2, height: 1 });
  image.data.set([255, 0, 0, 255, 0, 0, 255, 255]);
  const fast = PNG.sync.write(image, { deflateLevel: 0 });
  const compact = PNG.sync.write(image, { deflateLevel: 9 });

  assert.equal(fast.equals(compact), false);
  assert.equal(pngPixelsEqual(fast, compact), true);
});

test('private corpus self-VRT rejects a one-channel pixel change', () => {
  const left = new PNG({ width: 1, height: 1 });
  left.data.set([1, 2, 3, 255]);
  const right = new PNG({ width: 1, height: 1 });
  right.data.set([1, 2, 4, 255]);

  assert.equal(pngPixelsEqual(PNG.sync.write(left), PNG.sync.write(right)), false);
});

test('candidate capture discards stale pages without following local evidence symlinks', () => {
  const root = mkdtempSync(join(realpathSync(tmpdir()), 'ooxml-private-vrt-output-'));
  try {
    const directory = join(root, 'docx', 'case');
    mkdirSync(directory, { recursive: true });
    writeFileSync(join(directory, 'page-29.png'), 'stale');
    writeFileSync(join(directory, 'notes.json'), 'retain');
    clearSelfVrtCandidateOutput({
      corpus: 'private', stem: 'docx/case', itemKind: 'page', outputRoot: root,
    });
    assert.equal(existsSync(join(directory, 'page-29.png')), false);
    assert.equal(readFileSync(join(directory, 'notes.json'), 'utf8'), 'retain');

    symlinkSync(directory, join(root, 'docx', 'linked'), 'dir');
    assert.throws(() => clearSelfVrtCandidateOutput({
      corpus: 'private', stem: 'docx/linked', itemKind: 'page', outputRoot: root,
    }), /symlinked self-VRT output/);
    assert.equal(readFileSync(join(directory, 'notes.json'), 'utf8'), 'retain');
  } finally {
    rmSync(root, { recursive: true, force: true });
  }
});

test('harness bootstrap allows only test-renderer alias lines in Vite configs', () => {
  const header = [
    'diff --git a/packages/pptx/vite.config.ts b/packages/pptx/vite.config.ts',
    '--- a/packages/pptx/vite.config.ts',
    '+++ b/packages/pptx/vite.config.ts',
    '@@ -20,0 +21 @@',
  ];
  const alias = "+      '@ooxml-test-chart-ex-renderer': resolve(dirname, '../../src/chart-ex.ts'),";
  assert.deepEqual(harnessBootstrapDiffViolations([...header, alias].join('\n')), []);
  assert.deepEqual(
    harnessBootstrapDiffViolations([
      ...header,
      alias,
      "+  define: { __OOXML_MODEL_SOURCES__: 'false' },",
    ].join('\n')),
    ["+  define: { __OOXML_MODEL_SOURCES__: 'false' },"],
  );
});

test('bootstrap compares complete lockfile entries even when a font follows a renderer bump', () => {
  const before = `importers:
  packages/docx:
    devDependencies:
      renderer:
        specifier: ^0.18.5
        version: 0.18.5
packages:
snapshots:`;
  const after = before.replace('packages:\nsnapshots:', `      '@fontsource/roboto':
        specifier: ^5.3.0
        version: 5.3.0
packages:
  '@fontsource/roboto@5.3.0':
    resolution: {integrity: sha512-AAAA==}

snapshots:
  '@fontsource/roboto@5.3.0': {}`);
  assert.deepEqual(lockfileBootstrapDiffViolations(before, after), []);
  assert.deepEqual(lockfileBootstrapDiffViolations(after, before), []);
  const bump = after.replace('version: 0.18.5', 'version: 0.18.6');
  assert.ok(lockfileBootstrapDiffViolations(before, bump).length);
  assert.ok(lockfileBootstrapDiffViolations(before, after.replace('{}', '\n    dependencies:')).length);
  const renderer = `packages:
  renderer@1.0.0:
    resolution: {integrity: sha512-BBBB==}
    engines: {node: '>=18'}`;
  const split = renderer.replace('    engines:', `  '@fontsource/roboto@5.3.0':
    resolution: {integrity: sha512-AAAA==}
    engines:`);
  assert.ok(lockfileBootstrapDiffViolations(renderer, split).length);
});

test('self-VRT requires a fresh server in every format, including local snapshots', async () => {
  for (const format of ['docx', 'xlsx', 'pptx']) {
    for (const snapshot of [true, false]) {
      await withEnvAsync({
        CI: undefined, VRT_PRIVATE_CORPUS: undefined, VRT_SNAPSHOT: snapshot ? '1' : undefined,
        VRT_MODE: snapshot ? undefined : 'regression',
      }, async () => {
        const { default: config } = await import(`../../packages/${format}/playwright.config.ts?${snapshot}`);
        assert.equal(config.webServer.reuseExistingServer, false);
        assert.equal(config.webServer.url, undefined);
        assert.match(`  ➜  Local:   ${config.use.baseURL}/`, config.webServer.wait.stdout);
      });
    }
  }
});

test('self-VRT rebuilds before every server start and refuses output outside the worktree', async () => {
  const { root } = baselineRepository();
  const outside = mkdtempSync(`${root}-other-`);
  try {
    const pkg = join(root, 'packages/pptx');
    const output = join(pkg, 'src/wasm');
    mkdirSync(join(pkg, 'src'), { recursive: true });
    const pnpm = join(root, 'pnpm');
    writeFileSync(pnpm, `#!/bin/sh
set -e
case "$1" in
  wasm)
    echo built >> builds
    mkdir -p src/wasm
    echo parser > src/wasm/pptx_parser_bg.wasm
    echo glue > src/wasm/pptx_parser.js ;;
  exec)
    echo served >> builds ;;
  *) exit 1 ;;
esac
`, { mode: 0o755 });
    const { default: config } = await withEnvAsync({ VRT_SNAPSHOT: '1' },
      () => import('../../packages/pptx/playwright.config.ts?build'));
    const run = () => execFileSync('sh', ['-ec', config.webServer.command], {
      cwd: pkg, env: { ...process.env, PATH: `${root}:${process.env.PATH}` }, stdio: 'pipe',
    });
    mkdirSync(join(root, 'tests/visual'), { recursive: true });
    for (const name of ['private-corpus.mjs', 'checked-read.mjs']) {
      symlinkSync(fileURLToPath(new URL(name, import.meta.url)), join(root, 'tests/visual', name));
    }
    run();
    run();
    renameSync(output, join(pkg, 'original'));
    symlinkSync(outside, output);
    assert.throws(run, /src\/wasm resolves outside this worktree/);
    assert.equal(readFileSync(join(pkg, 'builds'), 'utf8'), 'built\nserved\nbuilt\nserved\n');
  } finally {
    rmSync(outside, { recursive: true, force: true });
    rmSync(root, { recursive: true, force: true });
  }
});

test('an empty public corpus fails only when its suite is selected', () => {
  const root = mkdtempSync(join(realpathSync(tmpdir()), 'ooxml-empty-public-'));
  try {
    mkdirSync(join(root, 'public/corpus'), { recursive: true });
    writeFileSync(join(root, 'public/corpus/~$temp.pptx'), '');
    mkdirSync(join(root, 'public/demo'));
    writeFileSync(join(root, 'public/demo/sample-1.pptx'), '');
    const list = (...args) => execFileSync(process.execPath, [
      resolve('node_modules/@playwright/test/cli.js'), 'test', '--list', '--reporter=list',
      '--config', resolve('packages/pptx/playwright.config.ts'), 'visual.spec.ts', ...args,
    ], { cwd: root, encoding: 'utf8', env: { ...process.env, VRT_SNAPSHOT: '1', VRT_PRIVATE_CORPUS: '0' } });
    assert.match(list(), /public corpus self regression.*public corpus is empty/);
    const demo = list('--grep', 'demo corpus self regression');
    assert.match(demo, /demo\/sample-1\.pptx/);
    assert.doesNotMatch(demo, /public corpus is empty/);
  } finally {
    rmSync(root, { recursive: true, force: true });
  }
});

test('self-VRT corpora keep public specimen and fast-tier stems in their own trees', () => {
  assert.equal(selfVrtInputPath({ corpus: 'corpus', file: 'corpus/docx-001.docx' }), 'corpus/docx-001.docx');
  assert.equal(selfVrtInputPath({ corpus: 'private-fast', file: 'pptx/deck.pptx' }), 'private/pptx/deck.pptx');
  assert.throws(() => clearSelfVrtCandidateOutput({
    corpus: 'corpus', stem: 'demo/sample-1', itemKind: 'page',
  }), /invalid self-VRT output identity/);
  assert.throws(() => clearSelfVrtCandidateOutput({
    corpus: 'private-fast', stem: 'corpus/docx-001', itemKind: 'page',
  }), /invalid self-VRT output identity/);
});

test('self-VRT corpora keep demo and private stems in their own namespaces', () => {
  assert.equal(selfVrtInputPath({ corpus: 'demo', file: 'demo/sample-1.docx' }), 'demo/sample-1.docx');
  assert.equal(selfVrtInputPath({ corpus: 'private', file: 'docx/case.docx' }), 'private/docx/case.docx');
  assert.throws(() => clearSelfVrtCandidateOutput({
    corpus: 'demo', stem: 'docx/case', itemKind: 'page',
  }), /invalid self-VRT output identity/);
  assert.throws(() => clearSelfVrtCandidateOutput({
    corpus: 'private', stem: 'demo/sample-1', itemKind: 'page',
  }), /invalid self-VRT output identity/);
  assert.throws(() => selfVrtInputPath({ corpus: 'public', file: 'x' }), /unknown self-VRT corpus/);
});

function git(cwd, ...args) {
  return execFileSync('git', args, { cwd, encoding: 'utf8', stdio: ['ignore', 'pipe', 'pipe'] }).trim();
}

/** A throwaway repository with two commits; HEAD is left at the first. */
function baselineRepository() {
  const root = mkdtempSync(join(realpathSync(tmpdir()), 'ooxml-vrt-baseline-checkout-'));
  git(root, 'init', '-q');
  git(root, 'config', 'user.email', 'vrt@example.invalid');
  git(root, 'config', 'user.name', 'vrt');
  writeFileSync(join(root, '.gitignore'), 'tests/visual/baseline/\n');
  writeFileSync(join(root, 'renderer.js'), 'export const version = 1;\n');
  git(root, 'add', '.');
  git(root, 'commit', '-q', '-m', 'first');
  const first = git(root, 'rev-parse', 'HEAD');
  writeFileSync(join(root, 'renderer.js'), 'export const version = 2;\n');
  git(root, 'commit', '-q', '-am', 'second');
  const second = git(root, 'rev-parse', 'HEAD');
  git(root, 'checkout', '-q', '--detach', first);
  return { root, first, second };
}

async function withEnvAsync(values, run) {
  const previous = Object.fromEntries(Object.keys(values).map((key) => [key, process.env[key]]));
  try {
    for (const [key, value] of Object.entries(values)) {
      if (value === undefined) delete process.env[key];
      else process.env[key] = value;
    }
    return await run();
  } finally {
    for (const [key, value] of Object.entries(previous)) {
      if (value === undefined) delete process.env[key];
      else process.env[key] = value;
    }
  }
}

function withEnv(values, run) {
  const previous = Object.fromEntries(Object.keys(values).map((key) => [key, process.env[key]]));
  try {
    for (const [key, value] of Object.entries(values)) {
      if (value === undefined) delete process.env[key];
      else process.env[key] = value;
    }
    return run();
  } finally {
    for (const [key, value] of Object.entries(previous)) {
      if (value === undefined) delete process.env[key];
      else process.env[key] = value;
    }
  }
}

test('a baseline checkout must be a clean Git checkout at the baseline revision', () => {
  const { root, first, second } = baselineRepository();
  const plain = mkdtempSync(join(realpathSync(tmpdir()), 'ooxml-vrt-baseline-plain-'));
  try {
    withEnv({ VRT_ALLOW_HARNESS_CHANGES: undefined }, () => {
      // The previous renderer's own checkout, with ignored baseline images.
      mkdirSync(join(root, 'tests/visual/baseline'), { recursive: true });
      writeFileSync(join(root, 'tests/visual/baseline/manifest.json'), '{}');
      verifyBaselineCheckout({ checkout: root, revision: first });

      // A plain directory holding copied images is not a renderer checkout.
      mkdirSync(join(plain, 'tests/visual/baseline'), { recursive: true });
      assert.throws(
        () => verifyBaselineCheckout({ checkout: plain, revision: first }),
        /not a Git checkout/,
      );
      // Nor is a directory inside a checkout.
      assert.throws(
        () => verifyBaselineCheckout({ checkout: join(root, 'tests'), revision: first }),
        /must be the root of a Git checkout/,
      );
      // The checkout must be at the baseline revision.
      assert.throws(
        () => verifyBaselineCheckout({ checkout: root, revision: second }),
        /checkout mismatch/,
      );
      assert.throws(
        () => verifyBaselineCheckout({ checkout: root, revision: 'HEAD' }),
        /full commit SHA/,
      );

      // A tracked modification means the images need not come from that revision.
      writeFileSync(join(root, 'renderer.js'), 'export const version = 3;\n');
      assert.throws(
        () => verifyBaselineCheckout({ checkout: root, revision: first }),
        /clean renderer checkout; changed paths at .*: renderer\.js/,
      );
      git(root, 'checkout', '-q', '--', 'renderer.js');
      // So does an untracked source file.
      writeFileSync(join(root, 'patch.js'), 'export {};\n');
      assert.throws(
        () => verifyBaselineCheckout({ checkout: root, revision: first }),
        /clean renderer checkout; changed paths at .*: patch\.js/,
      );
      rmSync(join(root, 'patch.js'));
      verifyBaselineCheckout({ checkout: root, revision: first });
    });

    // The harness bootstrap never excuses a renderer change.
    withEnv({ VRT_ALLOW_HARNESS_CHANGES: '1' }, () => {
      writeFileSync(join(root, 'renderer.js'), 'export const version = 3;\n');
      assert.throws(
        () => verifyBaselineCheckout({ checkout: root, revision: first }),
        /clean renderer checkout/,
      );
    });
  } finally {
    rmSync(root, { recursive: true, force: true });
    rmSync(plain, { recursive: true, force: true });
  }
});

test('comparison runs read only a verified previous-renderer checkout', () => {
  const { root, first } = baselineRepository();
  const plain = mkdtempSync(join(realpathSync(tmpdir()), 'ooxml-vrt-baseline-plain-'));
  // This test runs from the repository root, whose HEAD is a real commit.
  const head = git(process.cwd(), 'rev-parse', 'HEAD');
  try {
    withEnv({ VRT_BASELINE_CHECKOUT: undefined, VRT_BASELINE_REVISION: head }, () => {
      assert.equal(selfVrtBaselineRoot({ snapshot: true }), resolve('tests/visual/baseline'));
      assert.throws(() => selfVrtBaselineRoot(), /VRT_BASELINE_CHECKOUT is required/);
    });
    withEnv({ VRT_BASELINE_CHECKOUT: plain, VRT_BASELINE_REVISION: head }, () => {
      assert.throws(() => selfVrtBaselineRoot({ snapshot: true }), /capture snapshots in the baseline checkout/);
      assert.throws(() => selfVrtBaselineRoot(), /not a Git checkout/);
    });
    withEnv({ VRT_BASELINE_CHECKOUT: root, VRT_BASELINE_REVISION: head }, () => {
      // A real checkout, but not at the revision the manifests are bound to.
      assert.notEqual(first, head);
      assert.throws(() => selfVrtBaselineRoot(), /checkout mismatch/);
    });
    withEnv({ VRT_BASELINE_CHECKOUT: process.cwd(), VRT_BASELINE_REVISION: head }, () => {
      assert.throws(() => selfVrtBaselineRoot(), /not this one/);
    });
  } finally {
    rmSync(root, { recursive: true, force: true });
    rmSync(plain, { recursive: true, force: true });
  }
});

// ── End-to-end baseline binding ──────────────────────────────────────────────
// A previous-renderer checkout `base` snapshots one demo slide; a candidate
// clone at the same commit compares against it. Each bypass below must fail.

function png(value) {
  const image = new PNG({ width: 1, height: 1 });
  image.data.set([value, 0, 0, 255]);
  return PNG.sync.write(image);
}

function selfVrtFixture() {
  const scratch = mkdtempSync(join(realpathSync(tmpdir()), 'ooxml-vrt-e2e-'));
  const base = join(scratch, 'base');
  mkdirSync(join(base, 'packages/pptx/public/demo'), { recursive: true });
  git(base, 'init', '-q');
  git(base, 'config', 'user.email', 'vrt@example.invalid');
  git(base, 'config', 'user.name', 'vrt');
  writeFileSync(
    join(base, '.gitignore'),
    'packages/*/tests/visual/baseline/\npackages/*/tests/visual/screenshots/\n',
  );
  writeFileSync(join(base, 'packages/pptx/public/demo/deck.pptx'), 'deck');
  mkdirSync(join(base, 'packages/pptx/public/corpus'));
  writeFileSync(join(base, 'packages/pptx/public/corpus/old.pptx'), 'v1');
  writeFileSync(join(base, 'renderer.js'), 'export const version = 1;\n');
  git(base, 'add', '.');
  git(base, 'commit', '-q', '-m', 'renderer');
  const revision = git(base, 'rev-parse', 'HEAD');
  const candidate = join(scratch, 'candidate');
  git(scratch, 'clone', '-q', base, candidate);
  return { scratch, base, candidate, revision };
}

const DEMO = { corpus: 'demo', format: 'pptx', stem: 'demo/deck', itemKind: 'slide' };

async function inPackage(checkout, env, run) {
  const previous = process.cwd();
  const names = ['VRT_ALLOW_HARNESS_CHANGES', 'VRT_ALLOW_CORPUS_INPUT_CHANGES', ...Object.keys(env)];
  const saved = Object.fromEntries(names.map((key) => [key, process.env[key]]));
  const assign = (values) => {
    for (const [key, value] of Object.entries(values)) {
      if (value === undefined) delete process.env[key];
      else process.env[key] = value;
    }
  };
  process.chdir(join(checkout, 'packages/pptx'));
  assign({ VRT_ALLOW_HARNESS_CHANGES: undefined, VRT_ALLOW_CORPUS_INPUT_CHANGES: undefined, ...env });
  try {
    return await run();
  } finally {
    assign(saved);
    process.chdir(previous);
  }
}

/** Load a prepared input the way a fixture does: route it on a stand-in for a
 * Playwright page, request the returned path, and follow the route to the
 * harness endpoint. Rejects when the endpoint refuses the input. */
async function loadInput(corpus, file) {
  let matches;
  let handle;
  const path = await routeSelfVrtInput({
    route: async (matcher, handler) => {
      matches = matcher;
      handle = handler;
    },
  }, { corpus, file });
  assert.equal(matches(new URL(`http://fixture.invalid/${path}`)), true);
  let body;
  await handle({
    continue: async ({ url }) => {
      const response = await fetch(url);
      assert.equal(response.status, 200);
      body = Buffer.from(await response.arrayBuffer());
    },
  });
  return { path, body, matches };
}

function snapshot(checkout, revision, value = 7) {
  return inPackage(checkout, { VRT_BASELINE_CHECKOUT: undefined, VRT_BASELINE_REVISION: revision }, async () => {
    prepareSelfVrtCorpus({ ...DEMO, files: ['demo/deck.pptx'], snapshot: true });
    await loadInput('demo', 'demo/deck.pptx');
    assert.equal(captureOrCompareSelfVrtItem({ ...DEMO, itemIndex: 0, actual: png(value), snapshot: true }), null);
    verifySelfVrtItemManifest({ ...DEMO, itemCount: 1, snapshot: true });
  });
}

function compare({ candidate, base, revision }, value = 7) {
  return inPackage(candidate, { VRT_BASELINE_CHECKOUT: base, VRT_BASELINE_REVISION: revision }, async () => {
    prepareSelfVrtCorpus({ ...DEMO, files: ['demo/deck.pptx'], snapshot: false });
    await loadInput('demo', 'demo/deck.pptx');
    const difference = captureOrCompareSelfVrtItem({
      ...DEMO, itemIndex: 0, actual: png(value), snapshot: false,
    });
    verifySelfVrtItemManifest({ ...DEMO, itemCount: 1, snapshot: false });
    return difference;
  });
}

test('a verified baseline checkout detects a changed slide and accepts an unchanged one', async () => {
  const fixture = selfVrtFixture();
  try {
    await snapshot(fixture.base, fixture.revision);
    assert.equal(await compare(fixture), null);
    assert.match(await compare(fixture, 8), /differs from the previous renderer/);
  } finally {
    rmSync(fixture.scratch, { recursive: true, force: true });
  }
});

test('a baseline rendered under another browser locale is rejected', async () => {
  const fixture = selfVrtFixture();
  try {
    await withEnvAsync({ VRT_LOCALE: 'fr-FR' }, () => snapshot(fixture.base, fixture.revision));
    await withEnvAsync({ VRT_LOCALE: undefined }, () => assert.rejects(
      () => compare(fixture),
      /previous-renderer manifest mismatch/,
    ));
    await withEnvAsync({ VRT_LOCALE: 'fr-FR' }, async () => assert.equal(await compare(fixture), null));
  } finally {
    rmSync(fixture.scratch, { recursive: true, force: true });
  }
});

/** Remove `locale` from the demo corpus manifest, as a harness that predates
 * the field would have written it. */
function dropManifestLocale(base) {
  const path = join(base, 'packages/pptx/tests/visual/baseline/demo/manifest.json');
  const { locale, ...manifest } = JSON.parse(readFileSync(path, 'utf8'));
  assert.equal(locale, 'en-US');
  writeFileSync(path, `${JSON.stringify(manifest, null, 2)}\n`);
}

test('a baseline whose manifest records no locale must be regenerated', async () => {
  const fixture = selfVrtFixture();
  try {
    await snapshot(fixture.base, fixture.revision);
    assert.equal(await compare(fixture), null);
    dropManifestLocale(fixture.base);
    await assert.rejects(
      () => compare(fixture),
      /records no capture locale[\s\S]*VRT_ALLOW_HARNESS_CHANGES=1/,
    );
  } finally {
    rmSync(fixture.scratch, { recursive: true, force: true });
  }
});

test('bypass: a symlink in the baseline cannot redirect reads to other images', async () => {
  const fixture = selfVrtFixture();
  try {
    await snapshot(fixture.base, fixture.revision);
    const baselineDemo = join(fixture.base, 'packages/pptx/tests/visual/baseline/demo');
    const screenshots = join(fixture.candidate, 'packages/pptx/tests/visual/screenshots/demo');
    mkdirSync(screenshots, { recursive: true });
    cpSync(join(baselineDemo, 'deck'), join(screenshots, 'deck'), { recursive: true });
    cpSync(join(baselineDemo, 'manifest.json'), join(screenshots, 'manifest.json'));

    // The whole corpus directory linked to the candidate's own output.
    rmSync(baselineDemo, { recursive: true });
    symlinkSync(screenshots, baselineDemo, 'dir');
    await assert.rejects(compare(fixture, 8), /must not contain symlinks/);

    // A single image linked to the candidate's output.
    unlinkSync(baselineDemo);
    cpSync(screenshots, baselineDemo, { recursive: true });
    rmSync(join(baselineDemo, 'deck/slide-1.png'));
    symlinkSync(join(screenshots, 'deck/slide-1.png'), join(baselineDemo, 'deck/slide-1.png'));
    await assert.rejects(compare(fixture, 8), /must not contain symlinks/);
  } finally {
    rmSync(fixture.scratch, { recursive: true, force: true });
  }
});

test('bypass: images copied from another checkout or replaced after the snapshot are rejected', async () => {
  const fixture = selfVrtFixture();
  const other = join(fixture.scratch, 'other');
  try {
    git(fixture.scratch, 'clone', '-q', fixture.base, other);
    await snapshot(other, fixture.revision, 8);
    // Real files, but written by another checkout's snapshot run.
    cpSync(
      join(other, 'packages/pptx/tests/visual/baseline'),
      join(fixture.base, 'packages/pptx/tests/visual/baseline'),
      { recursive: true },
    );
    await assert.rejects(compare(fixture, 8), /manifest mismatch[\s\S]*"checkout"/);

    // The genuine snapshot, with its image replaced afterwards.
    await snapshot(fixture.base, fixture.revision);
    writeFileSync(join(fixture.base, 'packages/pptx/tests/visual/baseline/demo/deck/slide-1.png'), png(8));
    await assert.rejects(compare(fixture, 8), /changed since its snapshot/);
  } finally {
    rmSync(fixture.scratch, { recursive: true, force: true });
  }
});

test('bypass: GIT_* variables cannot make a plain copy answer as a checkout', () => {
  const fixture = selfVrtFixture();
  const plain = join(fixture.scratch, 'plain');
  try {
    cpSync(fixture.base, plain, { recursive: true, filter: (path) => !path.includes(`${join(fixture.base, '.git')}`) });
    assert.equal(existsSync(join(plain, '.git')), false);
    withEnv({
      GIT_DIR: join(fixture.base, '.git'),
      GIT_WORK_TREE: plain,
      GIT_INDEX_FILE: join(fixture.base, '.git/index'),
      GIT_CEILING_DIRECTORIES: fixture.scratch,
      VRT_ALLOW_HARNESS_CHANGES: undefined,
    }, () => {
      assert.throws(
        () => verifyBaselineCheckout({ checkout: plain, revision: fixture.revision }),
        /not a Git checkout/,
      );
    });
  } finally {
    rmSync(fixture.scratch, { recursive: true, force: true });
  }
});

test('bypass: a baseline checkout changed mid-run is caught at the next item', async () => {
  const fixture = selfVrtFixture();
  try {
    await snapshot(fixture.base, fixture.revision);
    await inPackage(
      fixture.candidate,
      { VRT_BASELINE_CHECKOUT: fixture.base, VRT_BASELINE_REVISION: fixture.revision },
      () => {
        prepareSelfVrtCorpus({ ...DEMO, files: ['demo/deck.pptx'], snapshot: false });
        writeFileSync(join(fixture.base, 'renderer.js'), 'export const version = 2;\n');
        assert.throws(
          () => captureOrCompareSelfVrtItem({ ...DEMO, itemIndex: 0, actual: png(7), snapshot: false }),
          /clean renderer checkout; changed paths at .*: renderer\.js/,
        );
        git(fixture.base, 'checkout', '-q', '--', 'renderer.js');
        git(fixture.base, 'commit', '-q', '--allow-empty', '-m', 'moved');
        assert.throws(
          () => captureOrCompareSelfVrtItem({ ...DEMO, itemIndex: 0, actual: png(7), snapshot: false }),
          /checkout mismatch/,
        );
      },
    );
  } finally {
    rmSync(fixture.scratch, { recursive: true, force: true });
  }
});

// ── Fast tier ────────────────────────────────────────────────────────────────
// `private-fast` renders a selected subset; its baseline is bound to the
// selection digest and holds exactly the selected items.

const FAST = { corpus: 'private-fast', format: 'pptx', stem: 'pptx/deck', itemKind: 'slide' };

function fastFixture() {
  const fixture = selfVrtFixture();
  for (const checkout of [fixture.base, fixture.candidate]) {
    mkdirSync(join(checkout, 'packages/pptx/public/private/pptx'), { recursive: true });
    writeFileSync(join(checkout, 'packages/pptx/public/private/pptx/deck.pptx'), 'private deck');
  }
  return fixture;
}

function fastRun(checkout, env, { snapshot, digest = 'selection-a', indices = [1, 3], value = 7 }) {
  return inPackage(checkout, env, async () => {
    prepareSelfVrtCorpus({
      ...FAST, files: ['pptx/deck.pptx'], snapshot, selectionDigest: digest, selectedFiles: ['pptx/deck.pptx'],
    });
    await loadInput('private-fast', 'pptx/deck.pptx');
    const differences = indices.map((itemIndex) => captureOrCompareSelfVrtItem({
      ...FAST, itemIndex, actual: png(value), snapshot,
    })).filter(Boolean);
    verifySelfVrtItemManifest({ ...FAST, itemCount: 4, snapshot, itemIndices: indices });
    return differences;
  });
}

test('fast tier compares exactly the selected items under the same selection', async () => {
  const fixture = fastFixture();
  const { base, candidate, revision } = fixture;
  const snapshotEnv = { VRT_BASELINE_CHECKOUT: undefined, VRT_BASELINE_REVISION: revision };
  const compareEnv = { VRT_BASELINE_CHECKOUT: base, VRT_BASELINE_REVISION: revision };
  try {
    assert.deepEqual(await fastRun(base, snapshotEnv, { snapshot: true }), []);
    assert.ok(existsSync(join(base, 'packages/pptx/tests/visual/baseline/private-corpus-fast/pptx/deck/slide-4.png')));
    assert.ok(!existsSync(join(base, 'packages/pptx/tests/visual/baseline/private-corpus-fast/pptx/deck/slide-1.png')));
    assert.deepEqual(await fastRun(candidate, compareEnv, { snapshot: false }), []);
    assert.equal((await fastRun(candidate, compareEnv, { snapshot: false, value: 8 })).length, 2);
    // A different selection is a different oracle.
    await assert.rejects(fastRun(candidate, compareEnv, { snapshot: false, digest: 'selection-b' }), /manifest mismatch/);
    await assert.rejects(fastRun(candidate, compareEnv, { snapshot: false, indices: [1] }), /item set mismatch/);
  } finally {
    rmSync(fixture.scratch, { recursive: true, force: true });
  }
});

test('a fast-tier input without a selected item may not keep images of an earlier selection', async () => {
  const fixture = fastFixture();
  const { base, candidate, revision } = fixture;
  const snapshotEnv = { VRT_BASELINE_CHECKOUT: undefined, VRT_BASELINE_REVISION: revision };
  const compareEnv = { VRT_BASELINE_CHECKOUT: base, VRT_BASELINE_REVISION: revision };
  // The selection now keeps no slide of the deck: it stays in the manifest
  // and is not rendered.
  const reselected = (checkout, env, snapshot) => inPackage(checkout, env, () => prepareSelfVrtCorpus({
    ...FAST, files: ['pptx/deck.pptx'], snapshot, selectionDigest: 'selection-b', selectedFiles: [],
  }));
  try {
    await fastRun(base, snapshotEnv, { snapshot: true });
    await fastRun(candidate, compareEnv, { snapshot: false });
    await assert.rejects(
      reselected(base, snapshotEnv, true),
      /does not render: .*baseline\/private-corpus-fast\/pptx\/deck\. Delete/,
    );
    rmSync(join(base, 'packages/pptx/tests/visual/baseline/private-corpus-fast/pptx/deck'), { recursive: true });
    await reselected(base, snapshotEnv, true);
    await assert.rejects(
      reselected(candidate, compareEnv, false),
      /does not render: .*screenshots\/private-corpus-fast\/pptx\/deck\. Delete/,
    );
  } finally {
    rmSync(fixture.scratch, { recursive: true, force: true });
  }
});

test('fast tier and full corpora refuse each other\'s selection arguments', async () => {
  const fixture = fastFixture();
  const env = { VRT_BASELINE_CHECKOUT: undefined, VRT_BASELINE_REVISION: fixture.revision };
  try {
    await inPackage(fixture.base, env, () => {
      assert.throws(() => prepareSelfVrtCorpus({ ...FAST, files: ['pptx/deck.pptx'], snapshot: true }),
        /requires a selection digest/);
      assert.throws(() => prepareSelfVrtCorpus({
        ...FAST, corpus: 'private', files: ['pptx/deck.pptx'], snapshot: true, selectionDigest: 'x',
      }), /does not take a selection digest/);
      assert.throws(() => prepareSelfVrtCorpus({
        ...FAST, files: ['pptx/deck.pptx'], snapshot: true, selectionDigest: 'x',
      }), /requires the corpus files that have selected items/);
      assert.throws(() => prepareSelfVrtCorpus({
        ...FAST, files: ['pptx/deck.pptx'], snapshot: true, selectionDigest: 'x', selectedFiles: ['pptx/other.pptx'],
      }), /requires the corpus files that have selected items/);
      assert.throws(() => prepareSelfVrtCorpus({
        ...FAST, corpus: 'private', files: ['pptx/deck.pptx'], snapshot: true, selectedFiles: ['pptx/deck.pptx'],
      }), /does not take selected files/);
      assert.throws(() => verifySelfVrtItemManifest({ ...FAST, itemCount: 4, snapshot: true }),
        /requires the selected item indices/);
      assert.throws(() => verifySelfVrtItemManifest({
        ...FAST, itemCount: 4, snapshot: true, itemIndices: [3, 1],
      }), /invalid slide selection/);
      assert.throws(() => verifySelfVrtItemManifest({
        ...FAST, corpus: 'private', itemCount: 4, snapshot: true, itemIndices: [1],
      }), /does not take item indices/);
    });
  } finally {
    rmSync(fixture.scratch, { recursive: true, force: true });
  }
});

// ── Input binding ────────────────────────────────────────────────────────────
// A fixture gets its document from the harness endpoint, never by file name.

const PRIVATE = { corpus: 'private', format: 'pptx', stem: 'pptx/deck', itemKind: 'slide' };

test('inputs are addressed by manifest position, so file names cannot alias one another', async () => {
  const fixture = selfVrtFixture();
  const directory = join(fixture.base, 'packages/pptx/public/private/pptx');
  try {
    mkdirSync(directory, { recursive: true });
    // A dev server that decodes the request path would serve one for the other.
    writeFileSync(join(directory, 'A&B.pptx'), 'ampersand');
    writeFileSync(join(directory, 'A%26B.pptx'), 'percent');
    await inPackage(
      fixture.base,
      { VRT_BASELINE_CHECKOUT: undefined, VRT_BASELINE_REVISION: fixture.revision },
      async () => {
        const files = selfVrtCorpusFiles({ corpus: 'private', format: 'pptx' });
        assert.deepEqual([...files].sort(), ['pptx/A%26B.pptx', 'pptx/A&B.pptx']);
        prepareSelfVrtCorpus({ corpus: 'private', format: 'pptx', files, snapshot: true });
        const ampersand = await loadInput('private', 'pptx/A&B.pptx');
        const percent = await loadInput('private', 'pptx/A%26B.pptx');
        assert.match(ampersand.path, /^__selfvrt\/private\/\d+\.pptx$/);
        assert.match(percent.path, /^__selfvrt\/private\/\d+\.pptx$/);
        assert.notEqual(ampersand.path, percent.path);
        assert.equal(ampersand.body.toString(), 'ampersand');
        assert.equal(percent.body.toString(), 'percent');
        // Only the harness URL is routed; a request by name is left alone.
        assert.equal(ampersand.matches(new URL('http://fixture.invalid/private/pptx/A%26B.pptx')), false);
        assert.equal(ampersand.matches(new URL(`http://fixture.invalid/${percent.path}`)), false);
        await assert.rejects(
          routeSelfVrtInput({ route: async () => {} }, { corpus: 'private', file: 'pptx/other.pptx' }),
          /was not prepared for the private corpus/,
        );
      },
    );
  } finally {
    rmSync(fixture.scratch, { recursive: true, force: true });
  }
});

test('a document is finished only if the endpoint served its input with the manifest digest', async () => {
  const fixture = fastFixture();
  const input = join(fixture.base, 'packages/pptx/public/private/pptx/deck.pptx');
  try {
    await inPackage(
      fixture.base,
      { VRT_BASELINE_CHECKOUT: undefined, VRT_BASELINE_REVISION: fixture.revision },
      async () => {
        const finish = () => verifySelfVrtItemManifest({ ...PRIVATE, itemCount: 1, snapshot: true });
        prepareSelfVrtCorpus({ ...PRIVATE, files: ['pptx/deck.pptx'], snapshot: true });
        captureOrCompareSelfVrtItem({ ...PRIVATE, itemIndex: 0, actual: png(7), snapshot: true });
        // The fixture loaded something, but not through the harness.
        assert.throws(finish, /was not loaded through the harness endpoint/);
        // The file no longer is what the corpus manifest recorded.
        writeFileSync(input, 'replaced');
        await assert.rejects(loadInput('private', 'pptx/deck.pptx'), /fetch failed/);
        assert.throws(finish, /deck\.pptx changed after its manifest recorded it/);
        writeFileSync(input, 'private deck');
        assert.equal((await loadInput('private', 'pptx/deck.pptx')).body.toString(), 'private deck');
        finish();
      },
    );
  } finally {
    rmSync(fixture.scratch, { recursive: true, force: true });
  }
});

test('images kept from a snapshot of other input bytes are refused', async () => {
  const fixture = fastFixture();
  const { base, candidate, revision } = fixture;
  const run = (checkout, env, snapshot, render = true) => inPackage(checkout, env, async () => {
    prepareSelfVrtCorpus({ ...PRIVATE, files: ['pptx/deck.pptx'], snapshot });
    if (!render) return null;
    await loadInput('private', 'pptx/deck.pptx');
    const difference = captureOrCompareSelfVrtItem({ ...PRIVATE, itemIndex: 0, actual: png(7), snapshot });
    verifySelfVrtItemManifest({ ...PRIVATE, itemCount: 1, snapshot });
    return difference;
  });
  const snapshotEnv = { VRT_BASELINE_CHECKOUT: undefined, VRT_BASELINE_REVISION: revision };
  const compareEnv = { VRT_BASELINE_CHECKOUT: base, VRT_BASELINE_REVISION: revision };
  try {
    await run(base, snapshotEnv, true);
    assert.equal(await run(candidate, compareEnv, false), null);
    // The input is replaced in both checkouts and the snapshot is started
    // again but does not render this document (a filtered or aborted run):
    // the corpus manifest is current, the document's images are not.
    for (const checkout of [base, candidate]) {
      writeFileSync(join(checkout, 'packages/pptx/public/private/pptx/deck.pptx'), 'private deck, edited');
    }
    await run(base, snapshotEnv, true, false);
    await assert.rejects(run(candidate, compareEnv, false), /manifest mismatch[\s\S]*"input"/);
  } finally {
    rmSync(fixture.scratch, { recursive: true, force: true });
  }
});

// ── Added or rewritten public specimens ──────────────────────────────────────

const SPECIMEN = { corpus: 'corpus', format: 'pptx', itemKind: 'slide' };

/** Snapshot or compare every specimen (one slide each); returns the differences. */
function specimenRun(checkout, env, snapshot, value = 7) {
  return inPackage(checkout, env, async () => {
    const files = selfVrtCorpusFiles({ corpus: 'corpus', format: 'pptx' });
    prepareSelfVrtCorpus({ ...SPECIMEN, files, snapshot });
    const differences = [];
    for (const file of files) {
      const stem = file.slice(0, -'.pptx'.length);
      await loadInput('corpus', file);
      const difference = captureOrCompareSelfVrtItem({
        ...SPECIMEN, stem, itemIndex: 0, actual: png(value), snapshot,
      });
      if (difference) differences.push(difference);
      verifySelfVrtItemManifest({ ...SPECIMEN, stem, itemCount: 1, snapshot });
    }
    return differences;
  });
}

test('specimen copies are admitted only under the flag, and only as present specimen files', () => {
  const fixture = selfVrtFixture();
  const { base, revision } = fixture;
  const corpus = join(base, 'packages/pptx/public/corpus');
  const verify = () => verifyBaselineCheckout({ checkout: base, revision });
  const cases = (flag, run) => withEnv(
    { VRT_ALLOW_CORPUS_INPUT_CHANGES: flag, VRT_ALLOW_HARNESS_CHANGES: undefined }, run,
  );
  try {
    writeFileSync(join(corpus, 'new.pptx'), 'new');
    writeFileSync(join(corpus, 'old.pptx'), 'v2');
    cases(undefined, () => assert.throws(verify, /clean renderer checkout; changed paths at .*old\.pptx.*new\.pptx/));
    cases('1', () => {
      verify();
      // Nothing but a specimen of the folder's own format, directly in it.
      for (const other of ['new.win.pdf', '~$new.pptx', 'new.docx', 'nested/new.pptx', '../demo/new.pptx']) {
        const path = join(corpus, other);
        mkdirSync(join(path, '..'), { recursive: true });
        writeFileSync(path, 'x');
        assert.throws(verify, /clean renderer checkout/, other);
        rmSync(path);
      }
      rmSync(join(corpus, 'nested'), { recursive: true });
      // The allowance never covers the renderer, or a specimen removed from the baseline.
      writeFileSync(join(base, 'renderer.js'), 'export const version = 3;\n');
      assert.throws(verify, /clean renderer checkout; changed paths at .*: renderer\.js$/);
      git(base, 'checkout', '-q', '--', 'renderer.js');
      rmSync(join(corpus, 'old.pptx'));
      assert.throws(verify, /clean renderer checkout; changed paths at .*: packages\/pptx\/public\/corpus\/old\.pptx$/);
      // Nor one replaced by a symlink (a Git type change), even to the same bytes.
      writeFileSync(join(fixture.scratch, 'elsewhere.pptx'), 'v1');
      symlinkSync(join(fixture.scratch, 'elsewhere.pptx'), join(corpus, 'old.pptx'));
      assert.throws(verify, /clean renderer checkout; changed paths at .*: packages\/pptx\/public\/corpus\/old\.pptx$/);
      // Nor one reached through a symlinked corpus folder.
      rmSync(corpus, { recursive: true });
      mkdirSync(join(fixture.scratch, 'elsewhere'));
      writeFileSync(join(fixture.scratch, 'elsewhere/old.pptx'), 'v1');
      symlinkSync(join(fixture.scratch, 'elsewhere'), corpus);
      assert.throws(verify, /clean renderer checkout; changed paths at /);
    });
  } finally {
    rmSync(fixture.scratch, { recursive: true, force: true });
  }
});

test('a specimen the candidate adds or rewrites is compared only against a copy of the same bytes', async () => {
  const fixture = selfVrtFixture();
  const { scratch, base, candidate, revision } = fixture;
  const corpus = 'packages/pptx/public/corpus';
  const snapshotEnv = { VRT_BASELINE_CHECKOUT: undefined, VRT_BASELINE_REVISION: revision };
  const allow = { VRT_ALLOW_CORPUS_INPUT_CHANGES: '1' };
  try {
    writeFileSync(join(candidate, corpus, 'old.pptx'), 'v2');
    writeFileSync(join(candidate, corpus, 'new.pptx'), 'new');
    git(candidate, 'add', '.');
    git(candidate, '-c', 'user.email=vrt@example.invalid', '-c', 'user.name=vrt', 'commit', '-q', '-m', 'specimens');

    // A baseline without the copies rendered another input set.
    await specimenRun(base, snapshotEnv, true);
    await assert.rejects(
      specimenRun(candidate, { VRT_BASELINE_CHECKOUT: base, VRT_BASELINE_REVISION: revision }, false),
      /manifest mismatch/,
    );

    // The name ends in a space: creation, snapshot and comparison must all
    // keep it.
    const { worktree, copied } = createBaselineWorktree({
      source: candidate, destination: join(scratch, 'baseline '), base: revision,
    });
    assert.equal(worktree, join(scratch, 'baseline '));
    assert.deepEqual(copied, [`${corpus}/new.pptx`, `${corpus}/old.pptx`]);
    const compareEnv = { VRT_BASELINE_CHECKOUT: worktree, VRT_BASELINE_REVISION: revision };
    await assert.rejects(specimenRun(worktree, snapshotEnv, true), /clean renderer checkout; changed paths/);
    await specimenRun(worktree, { ...snapshotEnv, ...allow }, true);
    await assert.rejects(specimenRun(candidate, compareEnv, false), /clean renderer checkout; changed paths/);
    assert.deepEqual(await specimenRun(candidate, { ...compareEnv, ...allow }, false), []);
    assert.equal((await specimenRun(candidate, { ...compareEnv, ...allow }, false, 8)).length, 2);

    // A stale copy: the snapshot drew other bytes than the candidate will.
    writeFileSync(join(worktree, corpus, 'old.pptx'), 'v1.5');
    await specimenRun(worktree, { ...snapshotEnv, ...allow }, true);
    await assert.rejects(
      specimenRun(candidate, { ...compareEnv, ...allow }, false),
      /manifest mismatch[\s\S]*corpus\/old\.pptx/,
    );
  } finally {
    rmSync(fixture.scratch, { recursive: true, force: true });
  }
});

test('the baseline worktree command creates a new worktree at the base and overwrites nothing', () => {
  const fixture = selfVrtFixture();
  const { scratch, candidate, revision } = fixture;
  const corpus = 'packages/pptx/public/corpus';
  const create = (name, base = revision) => createBaselineWorktree({
    source: candidate, destination: join(scratch, name), base,
  });
  const put = (path, bytes) => {
    mkdirSync(join(candidate, path, '..'), { recursive: true });
    writeFileSync(join(candidate, path), bytes);
  };
  const worktrees = () => git(candidate, 'worktree', 'list', '--porcelain').match(/^worktree /gm).length;
  try {
    put(`${corpus}/old.pptx`, 'v2');
    put('packages/xlsx/public/corpus/new.xlsx', 'new');
    put('packages/xlsx/public/corpus/new.win.pdf', 'reference');
    put('packages/xlsx/public/corpus/wrong.pptx', 'wrong format');
    put('renderer.js', 'export const version = 2;\n');
    git(candidate, 'add', '-A');
    git(candidate, '-c', 'user.email=vrt@example.invalid', '-c', 'user.name=vrt', 'commit', '-q', '-m', 'candidate');
    put('packages/xlsx/public/corpus/new.xlsx', 'new, uncommitted');

    // The working tree's specimens, into a worktree at the base revision; the
    // base has no xlsx corpus folder yet.
    const { worktree, copied } = create('baseline');
    assert.deepEqual(copied, ['packages/pptx/public/corpus/old.pptx', 'packages/xlsx/public/corpus/new.xlsx']);
    assert.equal(git(worktree, 'rev-parse', 'HEAD'), revision);
    assert.equal(readFileSync(join(worktree, corpus, 'old.pptx'), 'utf8'), 'v2');
    assert.deepEqual(readdirSync(join(worktree, 'packages/xlsx/public/corpus')), ['new.xlsx']);
    assert.equal(readFileSync(join(worktree, 'packages/xlsx/public/corpus/new.xlsx'), 'utf8'), 'new, uncommitted');
    assert.equal(readFileSync(join(worktree, 'renderer.js'), 'utf8'), 'export const version = 1;\n');
    assert.equal(git(worktree, 'status', '--porcelain'),
      'M packages/pptx/public/corpus/old.pptx\n?? packages/xlsx/');

    // An existing path is never reused, whatever it is.
    writeFileSync(join(worktree, corpus, 'old.pptx'), 'edited');
    assert.throws(() => create('baseline'), /already exists/);
    assert.equal(readFileSync(join(worktree, corpus, 'old.pptx'), 'utf8'), 'edited');
    mkdirSync(join(scratch, 'empty'));
    assert.throws(() => create('empty'), /already exists/);
    symlinkSync(join(scratch, 'nowhere'), join(scratch, 'dangling'));
    assert.throws(() => create('dangling'), /already exists/);
    assert.equal(existsSync(join(scratch, 'nowhere')), false);
    assert.throws(
      () => createBaselineWorktree({ source: join(candidate, 'packages'), destination: join(scratch, 'sub'), base: revision }),
      /root of the candidate checkout/,
    );
    assert.equal(worktrees(), 2);

    // A specimen the candidate cannot read leaves no worktree behind.
    rmSync(join(candidate, 'packages/xlsx/public/corpus/new.xlsx'));
    symlinkSync(join(candidate, corpus, 'old.pptx'), join(candidate, 'packages/xlsx/public/corpus/new.xlsx'));
    assert.throws(() => create('unreadable'), /not a regular file/);
    assert.equal(existsSync(join(scratch, 'unreadable')), false);
    rmSync(join(candidate, 'packages/xlsx/public/corpus/new.xlsx'));
    put('packages/xlsx/public/corpus/new.xlsx', 'new');

    // A worktree whose directory was moved away leaves a stale registration
    // that no path comparison can rule out as an alias: any stale
    // registration stops the command (fail closed) and is left in place.
    git(candidate, 'worktree', 'add', '--quiet', '--detach', join(scratch, 'unrelated'), revision);
    renameSync(join(scratch, 'unrelated'), join(scratch, 'unrelated-moved'));
    assert.equal(worktrees(), 3);
    assert.throws(() => create('unrelated'), /stale worktree registration/);
    assert.throws(() => create('elsewhere'), /stale worktree registration/);
    assert.equal(existsSync(join(scratch, 'elsewhere')), false);
    assert.equal(worktrees(), 3);
    assert.match(git(candidate, 'worktree', 'list', '--porcelain'), /unrelated\n/);
    // An empty directory recreated at the old path does not make the
    // registration valid again (Git still reports it prunable).
    mkdirSync(join(scratch, 'unrelated'));
    assert.throws(() => create('elsewhere'), /stale worktree registration/);
    rmSync(join(scratch, 'unrelated'), { recursive: true });
    // Back in place, the unrelated registration is valid and survives the
    // failed run below: rollback touches only its own path.
    renameSync(join(scratch, 'unrelated-moved'), join(scratch, 'unrelated'));

    // A failing checkout (here a post-checkout hook) leaves nothing registered
    // or on disk, so the command can be run again for the same path.
    const hook = join(candidate, '.git/hooks/post-checkout');
    mkdirSync(join(hook, '..'), { recursive: true });
    writeFileSync(hook, '#!/bin/sh\nexit 1\n', { mode: 0o755 });
    assert.throws(() => create('hooked'));
    assert.equal(existsSync(join(scratch, 'hooked')), false);
    assert.equal(worktrees(), 3);
    rmSync(hook);
    assert.equal(create('hooked').copied.length, 2);
    assert.equal(worktrees(), 4);

    // A rename is a deletion and an addition: no worktree is created.
    git(candidate, 'mv', `${corpus}/old.pptx`, `${corpus}/renamed.pptx`);
    assert.throws(() => create('renamed'), /deletes or renames: D packages\/pptx\/public\/corpus\/old\.pptx$/);
    assert.equal(existsSync(join(scratch, 'renamed')), false);
    assert.equal(worktrees(), 4);
    git(candidate, 'mv', `${corpus}/renamed.pptx`, `${corpus}/old.pptx`);

    // The command line, invoked through a symlink to the script.
    const link = join(scratch, 'command.mjs');
    symlinkSync(fileURLToPath(new URL('./baseline-worktree.mjs', import.meta.url)), link);
    const child = spawnSync(process.execPath, [link, join(scratch, 'by-link'), revision], {
      cwd: candidate, encoding: 'utf8', timeout: 60000,
    });
    if (child.status === 0 && child.stdout === '' && child.stderr === '') {
      assert.fail('the command exited without running');
    }
    assert.equal(child.status, 0, child.stderr);
    assert.match(child.stdout, /with 2 copied specimen\(s\)/);
    assert.equal(readFileSync(join(scratch, 'by-link', corpus, 'old.pptx'), 'utf8'), 'v2');
  } finally {
    rmSync(scratch, { recursive: true, force: true });
  }
});

// ── Generated output ─────────────────────────────────────────────────────────

test('images of documents the corpus no longer lists fail the run and are left for the operator', async () => {
  const fixture = selfVrtFixture();
  const baselineDemo = join(fixture.base, 'packages/pptx/tests/visual/baseline/demo');
  const screenshots = join(fixture.candidate, 'packages/pptx/tests/visual/screenshots/demo');
  const put = (root, path) => {
    mkdirSync(join(root, path, '..'), { recursive: true });
    writeFileSync(join(root, path), 'mine');
  };
  try {
    // Directories that are not a document's output do not concern the harness.
    put(baselineDemo, 'operator-notes/manifest.json');
    put(baselineDemo, 'operator-notes/notes.txt');
    put(screenshots, 'operator-notes/manifest.json');
    await snapshot(fixture.base, fixture.revision);
    assert.equal(await compare(fixture), null);

    put(baselineDemo, 'gone/slide-1.png');
    await assert.rejects(
      snapshot(fixture.base, fixture.revision),
      /images of documents this run does not render: .*baseline\/demo\/gone\. Delete/,
    );
    rmSync(join(baselineDemo, 'gone'), { recursive: true });
    put(screenshots, 'gone/slide-1.png');
    await assert.rejects(
      compare(fixture),
      /images of documents this run does not render: .*screenshots\/demo\/gone\. Delete/,
    );
    assert.equal(readFileSync(join(screenshots, 'gone/slide-1.png'), 'utf8'), 'mine');
    assert.deepEqual(readdirSync(join(baselineDemo, 'operator-notes')).sort(), ['manifest.json', 'notes.txt']);
    assert.deepEqual(readdirSync(join(screenshots, 'operator-notes')), ['manifest.json']);
    rmSync(join(screenshots, 'gone'), { recursive: true });
    assert.equal(await compare(fixture), null);

    // A symlinked entry is not followed, so it fails whatever it points to.
    const elsewhere = join(fixture.scratch, 'elsewhere');
    put(elsewhere, 'slide-1.png');
    symlinkSync(elsewhere, join(baselineDemo, 'linked'));
    await assert.rejects(snapshot(fixture.base, fixture.revision), /symlinked self-VRT output path: .*demo\/linked/);
    unlinkSync(join(baselineDemo, 'linked'));
    symlinkSync(elsewhere, join(screenshots, 'linked'));
    await assert.rejects(compare(fixture), /symlinked self-VRT output path: .*demo\/linked/);
    assert.equal(readFileSync(join(elsewhere, 'slide-1.png'), 'utf8'), 'mine');
  } finally {
    rmSync(fixture.scratch, { recursive: true, force: true });
  }
});

test('nothing is written, listed or removed through a symlinked output path', async () => {
  const fixture = selfVrtFixture();
  const outside = join(fixture.scratch, 'outside');
  const baseline = join(fixture.base, 'packages/pptx/tests/visual/baseline');
  const screenshots = join(fixture.candidate, 'packages/pptx/tests/visual/screenshots');
  const untouched = () => {
    assert.deepEqual(readdirSync(outside).sort(), ['gone', 'manifest.json']);
    assert.deepEqual(readdirSync(join(outside, 'gone')), ['slide-1.png']);
    assert.equal(readFileSync(join(outside, 'manifest.json'), 'utf8'), 'keep');
  };
  try {
    mkdirSync(join(outside, 'gone'), { recursive: true });
    writeFileSync(join(outside, 'gone/slide-1.png'), 'old');
    writeFileSync(join(outside, 'manifest.json'), 'keep');
    // Ignore the output folders themselves (the tracked pattern has a trailing
    // slash), so that a symlink there reaches the guard under test and not
    // the clean-checkout check.
    writeFileSync(join(fixture.base, '.git/info/exclude'), 'packages/*/tests/visual/baseline\n');
    await snapshot(fixture.base, fixture.revision);

    // Snapshot: the baseline folder, a document folder and a manifest leaf.
    const links = [
      [baseline, outside],
      [join(baseline, 'demo'), outside],
      [join(baseline, 'demo/deck'), join(outside, 'gone')],
      [join(baseline, 'demo/manifest.json'), join(outside, 'manifest.json')],
    ];
    for (const [link, target] of links) {
      const saved = join(fixture.scratch, 'saved');
      if (existsSync(link)) cpSync(link, saved, { recursive: true });
      rmSync(link, { recursive: true, force: true });
      symlinkSync(target, link);
      await assert.rejects(snapshot(fixture.base, fixture.revision), /symlinked self-VRT output path/, link);
      untouched();
      unlinkSync(link);
      if (existsSync(saved)) {
        cpSync(saved, link, { recursive: true });
        rmSync(saved, { recursive: true });
      }
    }
    await snapshot(fixture.base, fixture.revision);

    // Comparison: the candidate's screenshot tree, and a document folder in it.
    mkdirSync(screenshots, { recursive: true });
    symlinkSync(outside, join(screenshots, 'demo'));
    await assert.rejects(compare(fixture), /symlinked self-VRT output path/);
    untouched();
    unlinkSync(join(screenshots, 'demo'));
    mkdirSync(join(screenshots, 'demo'));
    symlinkSync(join(outside, 'gone'), join(screenshots, 'demo/deck'));
    await assert.rejects(compare(fixture), /symlinked self-VRT output/);
    untouched();
    unlinkSync(join(screenshots, 'demo/deck'));
    assert.equal(await compare(fixture), null);
  } finally {
    rmSync(fixture.scratch, { recursive: true, force: true });
  }
});

test('a named pipe or symlink in place of an input or an output is refused without blocking', (t) => {
  const fixture = fastFixture();
  const module = new URL('./private-corpus.mjs', import.meta.url).href;
  const input = join(fixture.base, 'packages/pptx/public/private/pptx/deck.pptx');
  try {
    try {
      execFileSync('mkfifo', [join(fixture.scratch, 'probe')]);
    } catch {
      t.skip('mkfifo unavailable');
      return;
    }
    // A separate process with a timeout: a blocking open of a pipe never returns.
    const child = spawnSync(process.execPath, ['--input-type=module', '-e', `
      import { execFileSync } from 'node:child_process';
      import { mkdirSync, renameSync, symlinkSync, unlinkSync } from 'node:fs';
      import { captureOrCompareSelfVrtItem, prepareSelfVrtCorpus } from ${JSON.stringify(module)};
      process.chdir(${JSON.stringify(join(fixture.base, 'packages/pptx'))});
      const PRIVATE = { corpus: 'private', format: 'pptx', stem: 'pptx/deck', itemKind: 'slide' };
      const prepare = () => prepareSelfVrtCorpus({ ...PRIVATE, files: ['pptx/deck.pptx'], snapshot: true });
      const attempt = (label, run) => {
        try { run(); console.log(label + ': accepted'); } catch (error) { console.log(label + ': ' + error.message); }
      };
      const input = ${JSON.stringify(input)};
      renameSync(input, input + '.saved');
      execFileSync('mkfifo', [input]);
      attempt('input pipe', prepare);
      unlinkSync(input);
      symlinkSync(input + '.saved', input);
      attempt('input symlink', prepare);
      unlinkSync(input);
      renameSync(input + '.saved', input);
      const output = 'tests/visual/baseline/private-corpus';
      mkdirSync(output + '/pptx/deck', { recursive: true });
      execFileSync('mkfifo', [output + '/manifest.json']);
      attempt('manifest pipe', prepare);
      unlinkSync(output + '/manifest.json');
      prepare();
      execFileSync('mkfifo', [output + '/pptx/deck/slide-1.png']);
      attempt('image pipe', () => captureOrCompareSelfVrtItem({
        ...PRIVATE, itemIndex: 0, actual: Buffer.from('x'), snapshot: true,
      }));
    `], {
      encoding: 'utf8',
      timeout: 15000,
      env: {
        ...process.env, VRT_BASELINE_CHECKOUT: '', VRT_BASELINE_REVISION: fixture.revision,
        VRT_ALLOW_HARNESS_CHANGES: '', VRT_ALLOW_CORPUS_INPUT_CHANGES: '',
      },
    });
    assert.equal(child.error, undefined, `must not block on a pipe: ${child.stderr}`);
    assert.match(child.stdout, /input pipe: .*not a regular file/, child.stderr);
    assert.match(child.stdout, /input symlink: self-VRT input is not a regular file/, child.stderr);
    assert.match(child.stdout, /manifest pipe: .*non-regular file/, child.stderr);
    assert.match(child.stdout, /image pipe: .*non-regular file/, child.stderr);
  } finally {
    rmSync(fixture.scratch, { recursive: true, force: true });
  }
});

test('listing the tests of a spec prepares nothing', (t) => {
  // Preparation writes the snapshot manifest and removes stale documents; a
  // list-only run collects the specs and must do neither. The real pptx spec
  // is collected by the package's Playwright with a disposable checkout as
  // the working directory, which is where the harness reads and writes.
  const packageDirectory = fileURLToPath(new URL('../../packages/pptx/', import.meta.url));
  const cli = join(packageDirectory, 'node_modules/@playwright/test/cli.js');
  if (!existsSync(cli)) {
    t.skip('Playwright is not installed for packages/pptx');
    return;
  }
  const fixture = fastFixture();
  const output = join(fixture.base, 'packages/pptx/tests/visual/baseline/private-corpus');
  try {
    mkdirSync(join(output, 'pptx/gone'), { recursive: true });
    writeFileSync(join(output, 'pptx/gone/slide-1.png'), 'old');
    const child = spawnSync(process.execPath, [
      cli, 'test', '--config', join(packageDirectory, 'playwright.config.ts'),
      '--list', '--grep', 'private corpus self regression',
    ], {
      cwd: join(fixture.base, 'packages/pptx'),
      encoding: 'utf8',
      timeout: 120000,
      env: {
        ...process.env, VRT_PRIVATE_CORPUS: '1', VRT_PRIVATE_TIER: '', VRT_SNAPSHOT: '1', VRT_MODE: '',
        VRT_BASELINE_REVISION: fixture.revision, VRT_BASELINE_CHECKOUT: '',
        VRT_ALLOW_HARNESS_CHANGES: '', VRT_ALLOW_CORPUS_INPUT_CHANGES: '',
      },
    });
    assert.equal(child.status, 0, `${child.stdout}\n${child.stderr}`);
    assert.match(child.stdout, /private corpus self regression › pptx\/deck\.pptx/);
    assert.deepEqual(readdirSync(output), ['pptx']);
    assert.deepEqual(readdirSync(join(output, 'pptx')), ['gone']);
    assert.equal(readFileSync(join(output, 'pptx/gone/slide-1.png'), 'utf8'), 'old');
  } finally {
    rmSync(fixture.scratch, { recursive: true, force: true });
  }
});

// ── Nothing is removed or written before everything is checked ──────────────

/** A named pipe at `path`, or a directory where pipes are unavailable: either
 * way an entry that is not a regular file. */
function nonRegular(path) {
  try {
    execFileSync('mkfifo', [path]);
  } catch {
    mkdirSync(path);
  }
}

test('a listed document is recognized when its output directory is spelled in another case', async (t) => {
  const fixture = selfVrtFixture();
  const baselineDemo = join(fixture.base, 'packages/pptx/tests/visual/baseline/demo');
  try {
    if (!existsSync(join(fixture.base, 'packages/pptx/public/demo/DECK.pptx'))) {
      t.skip('the file system is case-sensitive');
      return;
    }
    await snapshot(fixture.base, fixture.revision);
    await inPackage(
      fixture.base,
      { VRT_BASELINE_CHECKOUT: undefined, VRT_BASELINE_REVISION: fixture.revision },
      () => prepareSelfVrtCorpus({ ...DEMO, files: ['demo/Deck.pptx'], snapshot: true }),
    );
    assert.deepEqual(readdirSync(join(baselineDemo, 'deck')).sort(), ['manifest.json', 'slide-1.png']);
  } finally {
    rmSync(fixture.scratch, { recursive: true, force: true });
  }
});

test('finishing a snapshot document removes no earlier image unless the document can be completed', async () => {
  const fixture = selfVrtFixture();
  const baselineDemo = join(fixture.base, 'packages/pptx/tests/visual/baseline/demo');
  try {
    // Document manifest, a foreign item image, or an item this run did not
    // capture: the extra image of an earlier snapshot survives each of them.
    await snapshot(fixture.base, fixture.revision);
    const deck = join(baselineDemo, 'deck');
    writeFileSync(join(deck, 'slide-5.png'), 'old');
    const refused = async (pattern) => {
      await assert.rejects(snapshot(fixture.base, fixture.revision), pattern);
      assert.equal(readFileSync(join(deck, 'slide-5.png'), 'utf8'), 'old');
    };
    rmSync(join(deck, 'manifest.json'));
    nonRegular(join(deck, 'manifest.json'));
    await refused(/non-regular file: .*deck\/manifest\.json/);
    rmSync(join(deck, 'manifest.json'), { recursive: true });
    nonRegular(join(deck, 'slide-9.png'));
    await refused(/not a regular file: .*deck\/slide-9\.png/);
    rmSync(join(deck, 'slide-9.png'), { recursive: true });
    await inPackage(
      fixture.base,
      { VRT_BASELINE_CHECKOUT: undefined, VRT_BASELINE_REVISION: fixture.revision },
      async () => {
        prepareSelfVrtCorpus({ ...DEMO, files: ['demo/deck.pptx'], snapshot: true });
        await loadInput('demo', 'demo/deck.pptx');
        rmSync(join(deck, 'slide-1.png'));
        assert.throws(
          () => verifySelfVrtItemManifest({ ...DEMO, itemCount: 1, snapshot: true }),
          /snapshot item set mismatch/,
        );
      },
    );
    assert.equal(readFileSync(join(deck, 'slide-5.png'), 'utf8'), 'old');
    await snapshot(fixture.base, fixture.revision);
    assert.deepEqual(readdirSync(deck).sort(), ['manifest.json', 'slide-1.png']);
  } finally {
    rmSync(fixture.scratch, { recursive: true, force: true });
  }
});

test('candidate capture leaves stale pages alone when one of them is not a regular file', () => {
  const root = mkdtempSync(join(realpathSync(tmpdir()), 'ooxml-private-vrt-output-'));
  try {
    const directory = join(root, 'docx', 'case');
    mkdirSync(directory, { recursive: true });
    writeFileSync(join(directory, 'page-1.png'), 'stale');
    nonRegular(join(directory, 'page-2.png'));
    assert.throws(() => clearSelfVrtCandidateOutput({
      corpus: 'private', stem: 'docx/case', itemKind: 'page', outputRoot: root,
    }), /not a regular file: .*page-2\.png/);
    assert.equal(readFileSync(join(directory, 'page-1.png'), 'utf8'), 'stale');
  } finally {
    rmSync(root, { recursive: true, force: true });
  }
});

test('a baseline captured without input binding is refused with the bootstrap step', async () => {
  const fixture = selfVrtFixture();
  const manifest = join(fixture.base, 'packages/pptx/tests/visual/baseline/demo/deck/manifest.json');
  try {
    await snapshot(fixture.base, fixture.revision);
    // What a harness from before the input endpoint writes.
    const { input, ...older } = JSON.parse(readFileSync(manifest, 'utf8'));
    assert.equal(input.name, 'demo/deck.pptx');
    writeFileSync(manifest, JSON.stringify(older));
    await assert.rejects(
      compare(fixture),
      /no "input" record[\s\S]*Harness bootstrap[\s\S]*VRT_ALLOW_HARNESS_CHANGES=1/,
    );
  } finally {
    rmSync(fixture.scratch, { recursive: true, force: true });
  }
});

/** Render the demo deck as a fixture would: capture `images` (one value per
 * slide, from slide 1), then finish the document with `itemCount` and, when
 * rendering failed, the `error` it ended with. Returns every difference. */
function outcomeRun({ checkout, base, revision }, snapshotRun, { images, itemCount, error }) {
  const env = snapshotRun
    ? { VRT_BASELINE_CHECKOUT: undefined, VRT_BASELINE_REVISION: revision }
    : { VRT_BASELINE_CHECKOUT: base, VRT_BASELINE_REVISION: revision };
  return inPackage(checkout, env, async () => {
    prepareSelfVrtCorpus({ ...DEMO, files: ['demo/deck.pptx'], snapshot: snapshotRun });
    if (!snapshotRun) clearSelfVrtCandidateOutput({ corpus: DEMO.corpus, stem: DEMO.stem, itemKind: DEMO.itemKind });
    await loadInput('demo', 'demo/deck.pptx');
    const differences = [];
    images.forEach((value, itemIndex) => {
      const difference = captureOrCompareSelfVrtItem({
        ...DEMO, itemIndex, actual: png(value), snapshot: snapshotRun,
      });
      if (difference) differences.push(difference);
    });
    const outcome = verifySelfVrtItemManifest({
      ...DEMO, itemCount, snapshot: snapshotRun, ...(error ? { error } : {}),
    });
    if (outcome) differences.push(outcome);
    return differences;
  });
}

const FAILED_AT_2 = { images: [7], itemCount: 3, error: { itemIndex: 1, message: '  slide 2 failed\n' } };
const RENDERED_3 = { images: [7, 7, 7], itemCount: 3 };

function outcomeSnapshot(fixture, run) {
  return outcomeRun({ ...fixture, checkout: fixture.base }, true, run);
}

function outcomeCompare(fixture, run) {
  return outcomeRun({ ...fixture, checkout: fixture.candidate }, false, run);
}

test('a renderer error is recorded as the previous renderer\'s output and the same error passes', async () => {
  const fixture = selfVrtFixture();
  const errorPath = join(fixture.base, 'packages/pptx/tests/visual/baseline/demo/deck/error.json');
  try {
    assert.deepEqual(await outcomeSnapshot(fixture, FAILED_AT_2), []);
    // Only surrounding whitespace is normalised.
    assert.deepEqual(JSON.parse(readFileSync(errorPath, 'utf8')), {
      itemKind: 'slide', itemIndex: 1, message: 'slide 2 failed',
    });
    const manifest = JSON.parse(readFileSync(join(dirname(errorPath), 'manifest.json'), 'utf8'));
    assert.deepEqual(manifest.items.map((item) => item.name), ['slide-1.png']);
    assert.equal(manifest.error.name, 'error.json');
    assert.deepEqual(await outcomeCompare(fixture, {
      ...FAILED_AT_2, error: { itemIndex: 1, message: 'slide 2 failed' },
    }), []);
    // Slides drawn before the error keep their pixel comparison.
    assert.match(
      (await outcomeCompare(fixture, { ...FAILED_AT_2, images: [8] })).join('\n'),
      /slide-1\.png differs from the previous renderer/,
    );

    // A failure before the renderer reports an item count.
    const atLoad = { images: [], itemCount: null, error: { itemIndex: 0, message: 'cannot open' } };
    assert.deepEqual(await outcomeSnapshot(fixture, atLoad), []);
    assert.deepEqual(await outcomeCompare(fixture, atLoad), []);
  } finally {
    rmSync(fixture.scratch, { recursive: true, force: true });
  }
});

test('a changed renderer error is a reported difference that names both messages', async () => {
  const fixture = selfVrtFixture();
  try {
    await outcomeSnapshot(fixture, FAILED_AT_2);
    const [message] = await outcomeCompare(fixture, {
      ...FAILED_AT_2, error: { itemIndex: 1, message: 'slide 2 failed differently' },
    });
    assert.match(
      message,
      /outcome differs[\s\S]*previous renderer: error at slide 2[^\n]*"slide 2 failed"\n[\s\S]*candidate: error at slide 2[^\n]*"slide 2 failed differently"/,
    );
    // The same message at another slide is a difference too.
    assert.match(
      (await outcomeCompare(fixture, {
        images: [7, 7], itemCount: 3, error: { itemIndex: 2, message: 'slide 2 failed' },
      })).join('\n'),
      /missing previous-renderer baseline[\s\S]*candidate: error at slide 3/,
    );
  } finally {
    rmSync(fixture.scratch, { recursive: true, force: true });
  }
});

test('an error where the baseline rendered, or a render where it failed, is a reported difference', async () => {
  const fixture = selfVrtFixture();
  try {
    await outcomeSnapshot(fixture, FAILED_AT_2);
    assert.match(
      (await outcomeCompare(fixture, RENDERED_3)).join('\n'),
      /previous renderer: error at slide 2 after 1 slide image\(s\)[\s\S]*candidate: rendered 3 slide image\(s\)/,
    );

    // A clean snapshot over the failed one leaves no error record behind.
    assert.deepEqual(await outcomeSnapshot(fixture, RENDERED_3), []);
    assert.equal(existsSync(join(fixture.base, 'packages/pptx/tests/visual/baseline/demo/deck/error.json')), false);
    assert.deepEqual(await outcomeCompare(fixture, RENDERED_3), []);
    assert.match(
      (await outcomeCompare(fixture, FAILED_AT_2)).join('\n'),
      /previous renderer: rendered 3 slide image\(s\)[\s\S]*candidate: error at slide 2[^\n]*"slide 2 failed"/,
    );
    // The candidate's error record is kept for review and cleared by the next run.
    const candidateError = join(fixture.candidate, 'packages/pptx/tests/visual/screenshots/demo/deck/error.json');
    assert.equal(existsSync(candidateError), true);
    assert.deepEqual(await outcomeCompare(fixture, RENDERED_3), []);
    assert.equal(existsSync(candidateError), false);
  } finally {
    rmSync(fixture.scratch, { recursive: true, force: true });
  }
});

test('a tampered, missing or unlisted error record fails closed', async () => {
  const fixture = selfVrtFixture();
  const directory = join(fixture.base, 'packages/pptx/tests/visual/baseline/demo/deck');
  const errorPath = join(directory, 'error.json');
  const manifestPath = join(directory, 'manifest.json');
  try {
    await outcomeSnapshot(fixture, FAILED_AT_2);
    const genuine = readFileSync(errorPath, 'utf8');
    const manifest = JSON.parse(readFileSync(manifestPath, 'utf8'));

    writeFileSync(errorPath, genuine.replace('slide 2 failed', 'slide 2 changed'));
    await assert.rejects(outcomeCompare(fixture, FAILED_AT_2), /error record changed since its snapshot/);

    rmSync(errorPath);
    await assert.rejects(outcomeCompare(fixture, FAILED_AT_2), /missing previous-renderer error record/);

    // A record the manifest does not list, beside a clean baseline.
    writeFileSync(errorPath, genuine);
    const { error, ...withoutError } = manifest;
    assert.equal(error.name, 'error.json');
    writeFileSync(manifestPath, JSON.stringify(withoutError));
    await assert.rejects(outcomeCompare(fixture, FAILED_AT_2), /error record is not listed in its manifest/);

    // A rewritten record whose digest is updated as well must still be well formed.
    const rewritten = `${JSON.stringify({ itemKind: 'slide', itemIndex: 1, message: ' padded ' }, null, 2)}\n`;
    writeFileSync(errorPath, rewritten);
    writeFileSync(manifestPath, JSON.stringify({
      ...manifest,
      error: { name: 'error.json', sha256: createHash('sha256').update(rewritten).digest('hex') },
    }));
    await assert.rejects(outcomeCompare(fixture, FAILED_AT_2), /invalid previous-renderer error record/);

    // A symlinked record is refused.
    rmSync(errorPath);
    const elsewhere = join(fixture.scratch, 'error.json');
    writeFileSync(elsewhere, genuine);
    writeFileSync(manifestPath, JSON.stringify(manifest));
    symlinkSync(elsewhere, errorPath);
    await assert.rejects(outcomeCompare(fixture, FAILED_AT_2), /must not contain symlinks/);
  } finally {
    rmSync(fixture.scratch, { recursive: true, force: true });
  }
});

test('the baseline command resolves a relative destination once, against the caller', () => {
  const scratch = realpathSync(mkdtempSync(join(tmpdir(), 'selfvrt-relative-')));
  const candidate = join(scratch, 'candidate');
  const caller = join(scratch, 'caller');
  const previous = process.cwd();
  try {
    mkdirSync(join(candidate, 'baseline'), { recursive: true });
    mkdirSync(caller);
    git(candidate, 'init', '--quiet');
    writeFileSync(join(candidate, 'README'), 'x');
    git(candidate, 'add', 'README');
    git(candidate, '-c', 'user.name=t', '-c', 'user.email=t@t', 'commit', '--quiet', '-m', 'x');
    const revision = git(candidate, 'rev-parse', 'HEAD');
    process.chdir(caller);
    const { worktree } = createBaselineWorktree({ source: candidate, destination: 'baseline', base: revision });
    assert.equal(worktree, join(caller, 'baseline'));
    // The candidate's own empty `baseline/` folder was never touched.
    assert.deepEqual(readdirSync(join(candidate, 'baseline')), []);
  } finally {
    process.chdir(previous);
    rmSync(scratch, { recursive: true, force: true });
  }
});

test('importing the command modules from stdin does not run or throw', () => {
  for (const module of ['./baseline-worktree.mjs', './corpus-features.mjs']) {
    const url = new URL(module, import.meta.url).href;
    const child = spawnSync(process.execPath, ['--input-type=module', '-'], {
      input: `await import(${JSON.stringify(url)});`, encoding: 'utf8', timeout: 60000,
    });
    assert.equal(child.status, 0, `${module}: ${child.stderr}`);
  }
});

test('the baseline command refuses paths inside the candidate and registered paths reached through an alias', () => {
  const scratch = realpathSync(mkdtempSync(join(tmpdir(), 'selfvrt-alias-')));
  const candidate = join(scratch, 'candidate');
  try {
    mkdirSync(candidate);
    git(candidate, 'init', '--quiet');
    writeFileSync(join(candidate, 'README'), 'x');
    git(candidate, 'add', 'README');
    git(candidate, '-c', 'user.name=t', '-c', 'user.email=t@t', 'commit', '--quiet', '-m', 'x');
    const revision = git(candidate, 'rev-parse', 'HEAD');
    const registrations = () => git(candidate, 'worktree', 'list', '--porcelain').match(/^worktree /gm).length;

    // Inside the candidate: comparison could never use it, so nothing is created.
    assert.throws(
      () => createBaselineWorktree({ source: candidate, destination: join(candidate, '.nested/baseline'), base: revision }),
      /outside the candidate checkout/,
    );
    assert.equal(existsSync(join(candidate, '.nested')), false);
    assert.equal(registrations(), 1);
    // A name that merely starts with `..` is still inside.
    assert.throws(
      () => createBaselineWorktree({ source: candidate, destination: join(candidate, '..baseline'), base: revision }),
      /outside the candidate checkout/,
    );
    assert.equal(existsSync(join(candidate, '..baseline')), false);
    // A case alias of the candidate on a case-insensitive file system.
    if (existsSync(join(scratch, 'CANDIDATE'))) {
      assert.throws(
        () => createBaselineWorktree({ source: candidate, destination: join(scratch, 'CANDIDATE/case-alias'), base: revision }),
        /outside the candidate checkout/,
      );
      assert.equal(existsSync(join(candidate, 'case-alias')), false);
    }
    // `..` after a symlink means different places to path.resolve and to Git.
    mkdirSync(join(candidate, 'sub'));
    symlinkSync(join(candidate, 'sub'), join(scratch, 'into'));
    assert.throws(
      () => createBaselineWorktree({ source: candidate, destination: join(scratch, 'into') + '/../baseline', base: revision }),
      /must not contain '\.\.'/,
    );
    assert.equal(existsSync(join(scratch, 'baseline')), false);
    assert.equal(existsSync(join(candidate, 'baseline')), false);
    assert.equal(registrations(), 1);

    // A registration left at real/nested/baseline by a moved worktree is found
    // through alias -> real even though real/nested no longer exists.
    git(candidate, 'worktree', 'add', '--quiet', '--detach', join(scratch, 'real/nested/baseline'), revision);
    renameSync(join(scratch, 'real/nested'), join(scratch, 'moved'));
    symlinkSync(join(scratch, 'real'), join(scratch, 'alias'));
    assert.throws(
      () => createBaselineWorktree({ source: candidate, destination: join(scratch, 'alias/nested/baseline'), base: revision }),
      /stale worktree registration/,
    );
    assert.equal(registrations(), 2);
    assert.match(git(candidate, 'worktree', 'list', '--porcelain'), /real\/nested\/baseline\n/);
  } finally {
    rmSync(scratch, { recursive: true, force: true });
  }
});

test('the checked reader refuses a symlink to a regular file without relying on O_NOFOLLOW', async () => {
  const { readRegularFile } = await import('./checked-read.mjs');
  const scratch = realpathSync(mkdtempSync(join(tmpdir(), 'selfvrt-link-')));
  try {
    writeFileSync(join(scratch, 'target.pptx'), 'bytes');
    symlinkSync(join(scratch, 'target.pptx'), join(scratch, 'link.pptx'));
    assert.throws(() => readRegularFile(join(scratch, 'link.pptx')), /not a regular file/);
    assert.equal(readRegularFile(join(scratch, 'target.pptx')).toString(), 'bytes');
  } finally {
    rmSync(scratch, { recursive: true, force: true });
  }
});

test('a backslash is an ordinary POSIX file-name character for baseline registrations', () => {
  const scratch = realpathSync(mkdtempSync(join(tmpdir(), 'selfvrt-backslash-')));
  const candidate = join(scratch, 'candidate');
  try {
    mkdirSync(candidate);
    git(candidate, 'init', '--quiet');
    writeFileSync(join(candidate, 'README'), 'x');
    git(candidate, 'add', 'README');
    git(candidate, '-c', 'user.name=t', '-c', 'user.email=t@t', 'commit', '--quiet', '-m', 'x');
    const revision = git(candidate, 'rev-parse', 'HEAD');
    mkdirSync(join(scratch, 'slash'));
    git(candidate, 'worktree', 'add', '--quiet', '--detach', join(scratch, 'slash\\literal'), revision);
    const { worktree } = createBaselineWorktree({ source: candidate, destination: join(scratch, 'slash/literal'), base: revision });
    assert.equal(worktree, join(scratch, 'slash/literal'));
    // On POSIX `\..\` inside a name is not a parent component; `/../` still is.
    const odd = join(scratch, 'base\\..\\name');
    assert.equal(createBaselineWorktree({ source: candidate, destination: odd, base: revision }).worktree, odd);
    assert.throws(
      () => createBaselineWorktree({ source: candidate, destination: `${scratch}/x/../other`, base: revision }),
      /must not contain '\.\.'/,
    );
  } finally {
    rmSync(scratch, { recursive: true, force: true });
  }
});

test('the baseline command keeps path whitespace and refuses a stale registration under a case alias', () => {
  const scratch = realpathSync(mkdtempSync(join(tmpdir(), 'selfvrt-fold-')));
  const candidate = join(scratch, 'candidate ');
  try {
    mkdirSync(candidate);
    git(candidate, 'init', '--quiet');
    writeFileSync(join(candidate, 'README'), 'x');
    git(candidate, 'add', 'README');
    git(candidate, '-c', 'user.name=t', '-c', 'user.email=t@t', 'commit', '--quiet', '-m', 'x');
    const revision = git(candidate, 'rev-parse', 'HEAD');
    // A checkout whose directory name ends in a space is still a checkout.
    const { worktree } = createBaselineWorktree({ source: candidate, destination: join(scratch, 'base '), base: revision });
    assert.equal(worktree, join(scratch, 'base '));
    // A stale registration spelled ÉXAMPLE refuses éxample.
    git(candidate, 'worktree', 'add', '--quiet', '--detach', join(scratch, 'ÉXAMPLE'), revision);
    renameSync(join(scratch, 'ÉXAMPLE'), join(scratch, 'moved'));
    assert.throws(
      () => createBaselineWorktree({ source: candidate, destination: join(scratch, 'éxample'), base: revision }),
      /stale worktree registration/,
    );
    assert.equal(existsSync(join(scratch, 'éxample')), false);
  } finally {
    rmSync(scratch, { recursive: true, force: true });
  }
});

test('a locked stale registration blocks only destinations in the directory of its missing path', () => {
  const scratch = realpathSync(mkdtempSync(join(tmpdir(), 'selfvrt-locked-')));
  const candidate = join(scratch, 'candidate');
  try {
    mkdirSync(candidate);
    git(candidate, 'init', '--quiet');
    writeFileSync(join(candidate, 'README'), 'x');
    git(candidate, 'add', 'README');
    git(candidate, '-c', 'user.name=t', '-c', 'user.email=t@t', 'commit', '--quiet', '-m', 'x');
    const revision = git(candidate, 'rev-parse', 'HEAD');
    git(candidate, 'worktree', 'add', '--quiet', '--detach', join(scratch, 'Kept'), revision);
    git(candidate, 'worktree', 'lock', '--reason', 'another session', join(scratch, 'Kept'));
    renameSync(join(scratch, 'Kept'), join(scratch, 'kept-moved'));
    // Another session's locked registration does not stop an unrelated path …
    mkdirSync(join(scratch, 'elsewhere'));
    assert.equal(
      createBaselineWorktree({ source: candidate, destination: join(scratch, 'elsewhere/base'), base: revision }).worktree,
      join(scratch, 'elsewhere/base'),
    );
    // … but stops any destination created in the same directory as its
    // missing path: another spelling, or a nested path Git would create it for.
    symlinkSync(scratch, join(scratch, 'elsewhere/alias'));
    for (const destination of [
      join(scratch, 'kept'), join(scratch, 'Kept/child'), join(scratch, 'other'),
      join(scratch, 'elsewhere/alias/Kept/child'),
    ]) {
      assert.throws(
        () => createBaselineWorktree({ source: candidate, destination, base: revision }),
        /stale worktree registration/,
      );
    }
    assert.equal(existsSync(join(scratch, 'Kept')), false);
    // A dangling symlink where the locked path's parent used to be does not
    // break the check for unrelated destinations.
    git(candidate, 'worktree', 'add', '--quiet', '--detach', join(scratch, 'old-parent/kept'), revision);
    git(candidate, 'worktree', 'lock', join(scratch, 'old-parent/kept'));
    renameSync(join(scratch, 'old-parent'), join(scratch, 'old-parent-moved'));
    symlinkSync(join(scratch, 'elsewhere/target'), join(scratch, 'old-parent'));
    // The link could be made to resolve into a new baseline (here
    // elsewhere/target/kept), so a locked path through a symlink blocks every
    // destination, unrelated ones included.
    for (const destination of [join(scratch, 'elsewhere/target/kept'), join(scratch, 'elsewhere/base2')]) {
      assert.throws(
        () => createBaselineWorktree({ source: candidate, destination, base: revision }),
        /stale worktree registration/,
      );
    }
    assert.equal(existsSync(join(scratch, 'elsewhere/target')), false);
    assert.throws(
      () => createBaselineWorktree({ source: candidate, destination: join(scratch, 'old-parent/kept/x'), base: revision }),
      /dangling symlink/,
    );
    assert.match(git(candidate, 'worktree', 'list', '--porcelain'), /Kept\n/);
  } finally {
    rmSync(scratch, { recursive: true, force: true });
  }
});

test('a locked registration replaced by a dangling link or a file stays stale and anchored', () => {
  for (const replacement of ['dangling-link', 'file', 'file-ancestor']) {
    const scratch = realpathSync(mkdtempSync(join(tmpdir(), 'selfvrt-leaf-')));
    const candidate = join(scratch, 'candidate');
    try {
      mkdirSync(candidate);
      git(candidate, 'init', '--quiet');
      writeFileSync(join(candidate, 'README'), 'x');
      git(candidate, 'add', 'README');
      git(candidate, '-c', 'user.name=t', '-c', 'user.email=t@t', 'commit', '--quiet', '-m', 'x');
      const revision = git(candidate, 'rev-parse', 'HEAD');
      const locked = replacement === 'file-ancestor' ? join(scratch, 'parent/leaf') : join(scratch, 'leaf');
      git(candidate, 'worktree', 'add', '--quiet', '--detach', locked, revision);
      git(candidate, 'worktree', 'lock', locked);
      if (replacement === 'file-ancestor') {
        renameSync(join(scratch, 'parent'), join(scratch, 'parent-moved'));
        writeFileSync(join(scratch, 'parent'), 'not a directory');
      } else {
        renameSync(locked, join(scratch, 'leaf-moved'));
        if (replacement === 'file') writeFileSync(locked, 'not a directory');
        else symlinkSync(join(scratch, 'elsewhere/new-parent/target'), locked);
      }
      // A sibling of the locked path (same existing directory) is refused; for
      // a symlinked leaf every destination is, the link's future target too.
      const refused = replacement === 'dangling-link'
        ? [join(scratch, 'sibling'), join(scratch, 'elsewhere/new-parent/target')]
        : [join(scratch, 'sibling')];
      for (const destination of refused) {
        assert.throws(
          () => createBaselineWorktree({ source: candidate, destination, base: revision }),
          /stale worktree registration/,
          `${replacement}: ${destination}`,
        );
      }
      assert.equal(existsSync(join(scratch, 'sibling')), false);
      assert.equal(existsSync(join(scratch, 'elsewhere')), false);
    } finally {
      rmSync(scratch, { recursive: true, force: true });
    }
  }
});
