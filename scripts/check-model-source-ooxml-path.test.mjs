import assert from 'node:assert/strict';
import test from 'node:test';
import { auditAwaitCase, hasCombinedXlsxHostRun } from './check-model-source-ooxml-path.mjs';

test('an OOXML await added outside a selected-source branch fails the AST audit', () => {
  const previous = 'async function load() { await open(); await parse(); }';
  const changed = 'async function load() { await open(); await helper(); await parse(); }';
  assert.throws(() => auditAwaitCase('sample.ts', 'load', previous, changed), /OOXML awaits changed/);
  const sourceOnly = 'async function load() { if (opts.legacyDoc !== undefined) await helper(); await open(); await parse(); }';
  assert.equal(auditAwaitCase('sample.ts', 'load', previous, sourceOnly), 2);
  const gatedSourceOnly = 'async function load() { if (__OOXML_MODEL_SOURCES__ && opts.legacyDoc !== undefined) await helper(); await open(); await parse(); }';
  assert.equal(auditAwaitCase('sample.ts', 'load', previous, gatedSourceOnly), 2);
  const inverted = 'async function load() { if (__OOXML_MODEL_SOURCES__ && opts.legacyDoc === undefined) await helper(); await open(); await parse(); }';
  assert.throws(() => auditAwaitCase('sample.ts', 'load', previous, inverted), /OOXML awaits changed/);
  const listGate = 'async function load() { if (__OOXML_MODEL_SOURCES__ && (opts.legacyDoc !== undefined || opts.odt !== undefined)) await helper(); await open(); await parse(); }';
  assert.equal(auditAwaitCase('sample.ts', 'load', previous, listGate), 2);
  // Only alternatives of source presence form a source-only gate.
  const widened = 'async function load() { if (__OOXML_MODEL_SOURCES__ && (opts.legacyDoc !== undefined || opts.other)) await helper(); await open(); await parse(); }';
  assert.throws(() => auditAwaitCase('sample.ts', 'load', previous, widened), /OOXML awaits changed/);
});

test('XLSX construction and parse must share one host.run', () => {
  assert.equal(hasCombinedXlsxHostRun('host.run(() => { const archive = new XlsxArchive(bytes); return archive.parse(); });'), true);
  assert.equal(hasCombinedXlsxHostRun('host.run(() => new XlsxArchive(bytes)); host.run(() => archive.parse());'), false);
});

test('PPTX retains the same opt-in font barrier when its owner becomes a lease', () => {
  const file = 'packages/pptx/src/presentation.ts';
  const previous = 'async function load() { await parse(); if (mode === "main" && opts.useGoogleFonts && ready) await preloadGoogleFonts(names); }';
  const changed = 'async function load() { await parse(); if (mode === "main" && opts.useGoogleFonts && ready) await pres._ensureGoogleFonts(names); }';
  assert.equal(auditAwaitCase(file, 'load', previous, changed), 2);
  const unguarded = 'async function load() { await parse(); await pres._ensureGoogleFonts(names); }';
  assert.throws(() => auditAwaitCase(file, 'load', previous, unguarded), /OOXML awaits changed/);
  const extra = 'async function load() { await parse(); if (opts.useGoogleFonts) { await pres._ensureGoogleFonts(names); await helper(); } }';
  assert.throws(() => auditAwaitCase(file, 'load', previous, extra), /OOXML awaits changed/);
  const optional = 'async function load() { await parse(); if (mode === "main" || opts.useGoogleFonts) await pres._ensureGoogleFonts(names); }';
  assert.throws(() => auditAwaitCase(file, 'load', previous, optional), /OOXML awaits changed/);
});

test('PPTX admits only the font-source barrier in place of the Google lease barrier', () => {
  const file = 'packages/pptx/src/presentation.ts';
  const previous = 'async function load() { await parse(); if (mode === "main" && opts.useGoogleFonts && ready) await pres._ensureGoogleFonts(names); }';
  const changed = 'async function load() { await parse(); if (mode === "main" && opts.fonts && ready) await pres._ensureFontSources(names); }';
  assert.equal(auditAwaitCase(file, 'load', previous, changed), 2);
  const moved = 'async function load() { if (opts.fonts) await pres._ensureFontSources(names); await parse(); }';
  assert.throws(() => auditAwaitCase(file, 'load', previous, moved), /OOXML awaits changed/);
  const twice = 'async function load() { await parse(); await pres._ensureFontSources(names); await pres._ensureFontSources(names); }';
  assert.throws(() => auditAwaitCase(file, 'load', previous, twice), /OOXML awaits changed/);
  assert.throws(() => auditAwaitCase('sample.ts', 'load', previous, changed), /OOXML awaits changed/);
});

test('the Node DOCX session admits only the opt-in math barrier after the acquisition', () => {
  const file = 'packages/node/src/docx.ts';
  const audit = (body) => auditAwaitCase(file, 'openDocxDocument',
    'async function openDocxDocument() { await acquireDocxNodeDocument(); await publish(); }',
    `async function openDocxDocument() { ${body} }`);
  const math = 'options.math && await prepareNodeMath();';
  assert.equal(audit(`await acquireDocxNodeDocument(); ${math} await publish();`), 2);
  for (const body of [
    'await acquireDocxNodeDocument(); await prepareNodeMath(); await publish();',
    `${math} await acquireDocxNodeDocument(); await publish();`,
    `await acquireDocxNodeDocument(); ${math} ${math} await publish();`,
  ]) assert.throws(() => audit(body), /OOXML awaits changed/);
});

test('DOCX admits only the native route barrier after math preparation', () => {
  const file = 'packages/docx/src/document.ts';
  const previous = 'async function load() { await parse(); await prepareMathRuns(); await publish(); }';
  const changed = 'async function load() { await parse(); await prepareMathRuns(); await nativeRoutesPending(); await publish(); }';
  assert.equal(auditAwaitCase(file, 'load', previous, changed), 3);
  const moved = 'async function load() { await nativeRoutesPending(); await parse(); await prepareMathRuns(); await publish(); }';
  assert.throws(() => auditAwaitCase(file, 'load', previous, moved), /OOXML awaits changed/);
  const twice = 'async function load() { await parse(); await prepareMathRuns(); await nativeRoutesPending(); await nativeRoutesPending(); await publish(); }';
  assert.throws(() => auditAwaitCase(file, 'load', previous, twice), /OOXML awaits changed/);
  assert.throws(() => auditAwaitCase('sample.ts', 'load', previous, changed), /OOXML awaits changed/);
});

test('DOCX admits only the served-face barrier after the native route barrier', () => {
  const file = 'packages/docx/src/document.ts';
  const previous = 'async function load() { await parse(); await prepareMathRuns(); await nativeRoutesPending(); await publish(); }';
  const changed = 'async function load() { await parse(); await prepareMathRuns(); await nativeRoutesPending(); await prepareServedFaceLines(); await publish(); }';
  assert.equal(auditAwaitCase(file, 'load', previous, changed), 4);
  const moved = 'async function load() { await prepareServedFaceLines(); await parse(); await prepareMathRuns(); await nativeRoutesPending(); await publish(); }';
  assert.throws(() => auditAwaitCase(file, 'load', previous, moved), /OOXML awaits changed/);
  const twice = 'async function load() { await parse(); await prepareMathRuns(); await nativeRoutesPending(); await prepareServedFaceLines(); await prepareServedFaceLines(); await publish(); }';
  assert.throws(() => auditAwaitCase(file, 'load', previous, twice), /OOXML awaits changed/);
  assert.throws(() => auditAwaitCase('sample.ts', 'load', previous, changed), /OOXML awaits changed/);
});

test('DOCX admits only the presence probe in place of the office-face barrier', () => {
  const file = 'packages/docx/src/document.ts';
  const previous = 'async function load() { await parse(); await loadOfficeFontFallbacks(requests); await publish(); }';
  const changed = 'async function load() { await parse(); await probeFontFamilyPresence(families); await publish(); }';
  assert.equal(auditAwaitCase(file, 'load', previous, changed), 3);
  const moved = 'async function load() { await probeFontFamilyPresence(families); await parse(); await publish(); }';
  assert.throws(() => auditAwaitCase(file, 'load', previous, moved), /OOXML awaits changed/);
  const twice = 'async function load() { await parse(); await probeFontFamilyPresence(a); await probeFontFamilyPresence(b); await publish(); }';
  assert.throws(() => auditAwaitCase(file, 'load', previous, twice), /OOXML awaits changed/);
  assert.throws(() => auditAwaitCase('sample.ts', 'load', previous, changed), /OOXML awaits changed/);
});

test('browser loads admit one worker-pool barrier after the worker host import', () => {
  const file = 'packages/xlsx/src/workbook.ts';
  const previous = 'async function load() { await resolve(); const w = mode ? (await import("./h")).create() : make(); await parse(); }';
  const changed = 'async function load() { await resolve(); const p = mode ? pool((await import("./h")).create) : pool(make); const w = await workerPool.acquire(); await parse(); }';
  assert.equal(auditAwaitCase(file, 'load', previous, changed), 3);
  const moved = 'async function load() { const w = await workerPool.acquire(); await resolve(); const p = mode ? pool((await import("./h")).create) : pool(make); await parse(); }';
  assert.throws(() => auditAwaitCase(file, 'load', previous, moved), /OOXML awaits changed/);
  const twice = 'async function load() { await resolve(); const p = mode ? pool((await import("./h")).create) : pool(make); const w = await workerPool.acquire(); await workerPool.acquire(); await parse(); }';
  assert.throws(() => auditAwaitCase(file, 'load', previous, twice), /OOXML awaits changed/);
  assert.throws(() => auditAwaitCase('packages/node/src/xlsx.ts', 'load', previous, changed), /OOXML awaits changed/);
});

test('a browser load audits its _acquire body and a signal-conditional fetch as one callee', () => {
  const file = 'packages/xlsx/src/workbook.ts';
  const previous = 'class W { static async load() { await fetch(u); await parse(); } }';
  const wrapped = 'class W { static load() { return engineLoad(o, m, () => W._acquire()); } static async _acquire() { await (signal ? fetch(u, { signal }) : fetch(u)); await parse(); } }';
  assert.equal(auditAwaitCase(file, 'load', previous, wrapped), 2);
  const mixed = 'class W { static load() { return engineLoad(o, m, () => W._acquire()); } static async _acquire() { await (signal ? fetch(u) : other(u)); await parse(); } }';
  assert.throws(() => auditAwaitCase(file, 'load', previous, mixed), /OOXML awaits changed/);
  const added = 'class W { static load() { return engineLoad(o, m, () => W._acquire()); } static async _acquire() { await fetch(u); await helper(); await parse(); } }';
  assert.throws(() => auditAwaitCase(file, 'load', previous, added), /OOXML awaits changed/);
});

test('the DOCX load is audited through the steps it shares with a model source load', () => {
  const file = 'packages/docx/src/document.ts';
  const previous = 'class D { async load() { await parse(); await loadEmbeddedFonts(); await publish(); } }';
  const audit = (load, step, name = '_registerEmbeddedFonts') => auditAwaitCase(file, 'load', previous,
    `class D { async load() { ${load} } async ${name}() { ${step} } }`);
  const load = 'await parse(); await doc._registerEmbeddedFonts(); await publish();';
  assert.equal(audit(load, 'await loadEmbeddedFonts();'), 3);
  assert.throws(() => audit(load, 'await loadEmbeddedFonts(); await helper();'), /OOXML awaits changed/);
  assert.throws(() => audit(load, ''), /OOXML awaits changed/);
  assert.throws(() => audit('await doc._registerEmbeddedFonts(); await parse(); await publish();',
    'await loadEmbeddedFonts();'), /OOXML awaits changed/);
  // Any other method stays an await of its own.
  assert.throws(() => audit('await parse(); await doc._other(); await publish();',
    'await loadEmbeddedFonts();', '_other'), /OOXML awaits changed/);
});
