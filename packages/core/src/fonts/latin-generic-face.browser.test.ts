import { afterAll, beforeAll, describe, expect, it } from 'vitest';
import { chromium, type Browser } from '@playwright/test';
import { existsSync, readFileSync } from 'node:fs';
import { fallbackFamilyList, LATIN_GENERIC_FACES } from './scripts';

// The language of the canvas decides which face a generic keyword is, so Latin
// text of an absent font must not reach it (scripts.ts LATIN_GENERIC_FACES).
// Fixture faces declared under the Latin names stand for the installed ones: the
// test does not depend on the fonts of the host.
const FONT = readFileSync(new URL('../../../../tests/fixtures/fonts/ooxml-fixture.ttf', import.meta.url));
const ABSENT = 'Ooxml Absent Latin Face';

describe.skipIf(!existsSync(chromium.executablePath()))('Latin text of an absent font', () => {
  let browser: Browser;
  beforeAll(async () => { browser = await chromium.launch(); }, 60_000);
  afterAll(async () => { await browser?.close(); });

  it('takes the same face in every canvas, whatever the language of the page', async () => {
    const stacks = Object.entries(LATIN_GENERIC_FACES).map(([latin, face]) => {
      const generic = latin === 'serif' ? 'serif' : latin === 'mono' ? 'monospace' : 'sans-serif';
      return { face, stack: fallbackFamilyList({ lead: [ABSENT], latin: latin as keyof typeof LATIN_GENERIC_FACES, generic, after: [] }) };
    });
    for (const lang of ['en', 'ja', 'zh-Hans', 'ko']) {
      const page = await browser.newPage();
      await page.setContent(`<!doctype html><html lang="${lang}"><body><canvas></canvas></body></html>`);
      const widths = await page.evaluate(async ({ bytes, stacks }) => {
        for (const { face } of stacks) {
          const loaded = new FontFace(face, new Uint8Array(bytes).buffer);
          document.fonts.add(loaded);
          await loaded.load();
        }
        const width = (canvas: HTMLCanvasElement | OffscreenCanvas, list: string) => {
          const ctx = canvas.getContext('2d') as CanvasRenderingContext2D;
          ctx.font = `40px ${list}`;
          return ctx.measureText('Total 702.6').width;
        };
        return stacks.map(({ face, stack }) => ({
          expected: width(document.createElement('canvas'), `"${face}"`),
          inPage: width(document.querySelector('canvas')!, stack),
          detached: width(document.createElement('canvas'), stack),
          offscreen: width(new OffscreenCanvas(1, 1), stack),
        }));
      }, { bytes: Array.from(FONT), stacks });
      for (const { expected, ...measured } of widths) {
        expect(measured, lang).toEqual({ inPage: expected, detached: expected, offscreen: expected });
      }
      await page.close();
    }
  }, 60_000);
});
