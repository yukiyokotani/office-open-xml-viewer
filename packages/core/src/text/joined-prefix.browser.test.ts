import { chromium } from '@playwright/test';
import { existsSync } from 'node:fs';
import { expect, it } from 'vitest';
import { joinedPrefixAdvance } from './joined-prefix.js';

const WORDS = ['\u0645\u0631\u062d\u0628\u0627', '\u0627\u0644\u0639\u0627\u0644\u0645', '\u0628\u064a\u062a', '\u0645\u062d\u0645\u062f', '\u0643\u062a\u0627\u0628\u064f\u0647\u0645'];

/** Chromium, or the host's Chrome; null where there is neither. */
const launch = () => (existsSync(chromium.executablePath()) ? chromium.launch() : chromium.launch({ channel: 'chrome' })).catch(() => null);

it('measures the letters of a word where a browser sets them', async (context) => {
  const browser = await launch();
  if (!browser) return context.skip();
  try {
    const page = await browser.newPage();
    const texts = new Set<string>(['\u0640']);
    const widthsOf = (measure: (text: string) => number) => WORDS.map((word) =>
      Array.from(word, (_, at) => joinedPrefixAdvance(word, at, measure) ?? measure(word.slice(0, at))));
    // Ask for the texts first, then answer with what the page measured.
    widthsOf((text) => { texts.add(text); return 0; });
    const { measured, set } = await page.evaluate(({ texts, words }) => {
      const font = '24px serif';
      const context = document.createElement('canvas').getContext('2d')!;
      context.font = font;
      const set = words.map((word) => {
        const element = document.createElement('div');
        element.dir = 'rtl';
        element.textContent = word;
        element.style.cssText = `position:absolute;right:0;white-space:pre;font:${font}`;
        document.body.append(element);
        const { right } = element.getBoundingClientRect();
        const range = document.createRange();
        return Array.from(word, (_, at) => {
          if (at === 0) return 0;
          range.setStart(element.firstChild!, 0);
          range.setEnd(element.firstChild!, at);
          return right - range.getBoundingClientRect().left;
        });
      });
      return { measured: texts.map((text) => [text, context.measureText(text).width] as const), set };
    }, { texts: [...texts], words: WORDS });
    const widths = new Map(measured);
    for (const [index, word] of widthsOf((text) => widths.get(text)!).entries()) {
      for (const [at, width] of word.entries()) expect(Math.abs(width - set[index][at]), `${WORDS[index]} ${at}`).toBeLessThan(2);
    }
  } finally {
    await browser.close();
  }
}, 30_000);
