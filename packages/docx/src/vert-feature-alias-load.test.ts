import { afterEach, expect, it, vi } from 'vitest';
import type { VertAliasSession } from '@silurus/ooxml-core';
import { loadEmbeddedFonts } from './embedded-fonts.js';
import type { LayoutSourceStore } from './layout/layout-source-store.js';
import type { DocxDocumentModel } from './types.js';
import { documentVertAliasOpener } from './vert-feature-alias-load.js';

const core = vi.hoisted(() => ({
  route: undefined as undefined | (() => Promise<boolean>),
  session: undefined as undefined | (() => unknown),
}));
vi.mock('@silurus/ooxml-core', async (original) => ({
  ...(await original<typeof import('@silurus/ooxml-core')>()),
  vertAliasRouteApplies: () => core.route!(),
  createVertAliasSession: () => core.session!(),
}));

afterEach(() => { vi.unstubAllGlobals(); core.route = undefined; core.session = undefined; });

/** A vertical document with one embedded face and a `vert` candidate (U+3001). */
const model = {
  body: [{ type: 'paragraph', runs: [{ type: 'text', text: '、' }] }],
  embeddedFonts: [{ fontName: 'Any', style: 'regular', partPath: 'word/fonts/any.ttf', fontKey: '' }],
} as unknown as DocxDocumentModel;
const source = { requiresDomVerticalGlyphLayout: true } as LayoutSourceStore;

function fakeSession() {
  let released = false;
  const added: unknown[] = [];
  const session = {
    add: (face: unknown) => { if (!released) added.push(face); },
    ready: async () => {},
    probeFonts: () => null,
    paintFont: (font: string) => font,
    refresh: () => {},
    release: vi.fn(() => { released = true; }),
  } satisfies VertAliasSession;
  return { session, added };
}

function installFontFaceSet(load: (face: object) => Promise<unknown> = async (face) => face) {
  const added: object[] = [];
  vi.stubGlobal('document', { fonts: { add: (face: object) => { added.push(face); }, delete: () => true } });
  vi.stubGlobal('FontFace', class {
    weight: string; style: string;
    constructor(readonly family: string, readonly source: ArrayBuffer, descriptors?: { weight?: string; style?: string }) {
      this.weight = descriptors?.weight ?? 'normal';
      this.style = descriptors?.style ?? 'normal';
    }
    load() { return load(this); }
  });
  return added;
}

/** The smallest sfnt header the embedded-font admission accepts. */
function fontBytes(): Uint8Array {
  const bytes = new Uint8Array(64);
  bytes.set([0x00, 0x01, 0x00, 0x00]);
  return bytes;
}

it('opens no session and registers no face for a load cancelled before the opening', async () => {
  const added = installFontFaceSet();
  core.route = vi.fn(async () => true);
  const hold = vi.fn();
  const opener = documentVertAliasOpener(source, model, { cancelled: () => true, hold });
  await expect(loadEmbeddedFonts(model, async () => fontBytes(), 1, opener))
    .rejects.toMatchObject({ name: 'PaginationAbortError' });
  expect(core.route).not.toHaveBeenCalled();
  expect(hold).not.toHaveBeenCalled();
  expect(added).toEqual([]);
});

it('registers no face and no alias for a load cancelled during the route probe', async () => {
  const added = installFontFaceSet();
  let cancelled = false;
  let settle!: (applies: boolean) => void;
  core.route = () => new Promise<boolean>((resolve) => { settle = resolve; });
  const { session, added: aliased } = fakeSession();
  core.session = () => session;
  const hold = vi.fn();
  const opener = documentVertAliasOpener(source, model, { cancelled: () => cancelled, hold });
  const loading = loadEmbeddedFonts(model, async () => fontBytes(), 1, opener);
  await vi.waitFor(() => expect(settle).toBeDefined());
  cancelled = true;
  settle(true);
  await expect(loading).rejects.toMatchObject({ name: 'PaginationAbortError' });
  expect(session.release).toHaveBeenCalledTimes(1);
  expect(hold).not.toHaveBeenCalled();
  expect(added).toEqual([]);
  expect(aliased).toEqual([]);
});

it('hands the session to its owner before the first face registers', async () => {
  let registering!: () => void;
  const started = new Promise<void>((resolve) => { registering = resolve; });
  let finish!: () => void;
  installFontFaceSet((face) => new Promise((resolve) => { registering(); finish = () => resolve(face); }));
  core.route = async () => true;
  const { session } = fakeSession();
  core.session = () => session;
  let held: VertAliasSession | null = null;
  const opener = documentVertAliasOpener(source, model, { cancelled: () => false, hold: (opened) => { held = opened; } });
  const loading = loadEmbeddedFonts(model, async () => fontBytes(), 1, opener);
  await started;
  // Teardown reaches the session while FontFace.load() is still pending.
  expect(held).toBe(session);
  finish();
  await loading;
});
