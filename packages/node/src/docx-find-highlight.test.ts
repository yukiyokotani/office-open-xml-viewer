import { beforeAll, describe, it, expect } from 'vitest';
import { readFileSync, existsSync } from 'node:fs';
import { resolve, dirname } from 'node:path';
import { fileURLToPath } from 'node:url';
import {
  installImageBitmapShim,
  installOffscreenCanvasShim,
  type NodeCanvasFactory,
} from './render.ts';
import {
  importForTests,
  loadDocxRendererForTests,
  loadSkiaForTests,
} from './test-imports';
import { storedZip } from './test-ooxml-package.ts';

/**
 * IX2 findText END-TO-END on the real (committed) demo docx: parse → retain →
 * render each page capturing the real `onTextRun` runs → DocxFindController →
 * find a known word → assert its `{ page }` location + reconstructed text, then
 * feed the real match slices to buildDocxHighlightLayer with a REAL skia
 * text-measurer and assert the highlight box lands on the drawn glyph run
 * (numeric geometry, not eyeballing). This proves the whole find + highlight
 * pipeline against a real document, not stubs.
 */
const skia = await loadSkiaForTests();
type Skia = typeof import('skia-canvas');
const { Canvas } = (skia ?? {}) as Skia;

const factory: NodeCanvasFactory = {
  createCanvas: (w, h) =>
    new Canvas(w, h) as unknown as ReturnType<NodeCanvasFactory['createCanvas']>,
  loadImage: (async () => {
    throw new Error('unused');
  }) as unknown as NodeCanvasFactory['loadImage'],
};

const HERE = dirname(fileURLToPath(import.meta.url));
const ROOT = resolve(HERE, '../../..');
const FIND_PATH = resolve(ROOT, 'packages/docx/src/find.ts');
const HIGHLIGHT_PATH = resolve(ROOT, 'packages/docx/src/find-highlight-layer.ts');

const docxMod = skia ? await importForTests(() => import('./docx.ts'), './docx.ts (docx WASM)') : null;
const rendererMod = skia ? await loadDocxRendererForTests() : null;
const findMod = skia ? await importForTests(() => import(FIND_PATH), 'packages/docx/src/find.ts') : null;
const highlightMod = skia
  ? await importForTests(() => import(HIGHLIGHT_PATH), 'packages/docx/src/find-highlight-layer.ts')
  : null;

const DEMO = resolve(ROOT, 'packages/docx/public/demo/sample-1.docx');
const haveDemo = existsSync(DEMO);

// Minimal recording DOM used by buildDocxHighlightLayer in node (no jsdom).
interface FakeEl {
  innerHTML: string;
  style: Record<string, string> & { cssText: string };
  children: FakeEl[];
  appendChild(c: FakeEl): void;
}
function makeEl(): FakeEl {
  const style: Record<string, string> = {};
  return {
    innerHTML: '',
    children: [],
    style: new Proxy(style as Record<string, string> & { cssText: string }, {
      set(t, p: string, v: string) {
        if (p === 'cssText') {
          for (const d of v.split(';')) {
            const i = d.indexOf(':');
            if (i > 0) t[d.slice(0, i).trim()] = d.slice(i + 1).trim();
          }
          t.cssText = v;
        } else t[p] = v;
        return true;
      },
    }),
    appendChild(c: FakeEl) {
      this.children.push(c);
    },
  };
}

describe.skipIf(!skia || !docxMod || !rendererMod || !findMod || !highlightMod || !haveDemo)(
  'IX2 docx findText + highlight on the demo fixture',
  () => {
    type Run = {
      text: string;
      x: number;
      y: number;
      w: number;
      h: number;
      font: string;
      fontSize: number;
      highlightBounds?: { x: number; y: number; width: number; height: number };
    };

    // Render every page and collect its runs, exactly as DocxViewer does. Keep
    // the immutable recording for both assertions: rebuilding the complete
    // retained document twice made these behavior-identical tests contend with
    // the rest of the full-suite workers. Preparing the real DOCX in beforeAll
    // also keeps suite setup out of Vitest's shorter per-test timeout.
    async function collectAllPages(): Promise<Run[][]> {
      const restore = [installOffscreenCanvasShim(factory), installImageBitmapShim(factory)];
      try {
        const { materializeDocxDocument } = docxMod!;
        const { createLayoutServices, layoutDocument, renderDocumentToCanvas } = rendererMod!;
        const doc = await materializeDocxDocument(readFileSync(DEMO));
        const layoutServices = createLayoutServices(doc);
        // layoutDocument consumes the normalized internal epoch value, while
        // renderDocumentToCanvas accepts the public Date|number override plus
        // the load-time default used to key its retained-layout variant store.
        // Pin all three views of the same instant so this probe is deterministic.
        const layout = layoutDocument(doc, layoutServices, { currentDateMs: 0 });
        const perPage: Run[][] = [];
        for (let p = 0; p < layout.pages.length; p++) {
          const canvas = new Canvas(800, 1000);
          const runs: Run[] = [];
          await renderDocumentToCanvas(doc, canvas as unknown as OffscreenCanvas, p, {
            width: 800,
            dpr: 1,
            layoutServices,
            currentDate: 0,
            defaultCurrentDateMs: 0,
            onTextRun: (r: Run) => runs.push(r),
          });
          perPage.push(runs);
        }
        return perPage;
      } finally {
        restore.forEach((r) => r());
      }
    }

    let collectedPages: Run[][] | null = null;
    beforeAll(async () => {
      collectedPages = await collectAllPages();
    }, 30_000);

    function pages(): Run[][] {
      if (!collectedPages) throw new Error('DOCX run fixture was not prepared');
      return collectedPages;
    }

    it('finds a known word and reports its page + original-case text', async () => {
      const recordedPages = pages();
      const { DocxFindController } = findMod as {
        DocxFindController: new (
          count: () => number,
          collect: (p: number) => Promise<Run[]>,
        ) => {
          find: (q: string, o?: unknown) => Promise<{ matchIndex: number; text: string; location: { page: number } }[]>;
          next: () => { location: { page: number } } | null;
          pageHighlights: (p: number) => { slices: { runIndex: number; start: number; end: number }[]; active: boolean }[];
        };
      };
      const controller = new DocxFindController(
        () => recordedPages.length,
        (p) => Promise.resolve(recordedPages[p] ?? []),
      );

      // "Cathedral" appears in the demo's feature headline.
      const matches = await controller.find('cathedral');
      expect(matches.length).toBeGreaterThanOrEqual(1);
      // Case-insensitive match, but the reported text is the document's case.
      expect(matches[0].text.toLowerCase()).toBe('cathedral');
      expect(matches[0].location.page).toBeGreaterThanOrEqual(0);
      expect(matches[0].location.page).toBeLessThan(recordedPages.length);

      // Activate the first match; its page must carry a highlight marked active.
      controller.next();
      const hp = controller.pageHighlights(matches[0].location.page);
      expect(hp.some((h) => h.active)).toBe(true);
    });

    it('places the highlight box on the drawn glyph run (real skia measure)', async () => {
      const recordedPages = pages();
      const { DocxFindController } = findMod as {
        DocxFindController: new (
          count: () => number,
          collect: (p: number) => Promise<Run[]>,
        ) => {
          find: (q: string) => Promise<{ location: { page: number } }[]>;
          next: () => unknown;
          pageHighlights: (p: number) => { slices: { runIndex: number; start: number; end: number }[]; active: boolean }[];
        };
      };
      const { buildDocxHighlightLayer } = highlightMod as {
        buildDocxHighlightLayer: (
          layer: unknown,
          runs: Run[],
          matches: { slices: { runIndex: number; start: number; end: number }[]; active: boolean }[],
          w: number,
          h: number,
          measureForFont: (font: string) => (s: string) => number,
        ) => void;
      };
      const controller = new DocxFindController(
        () => recordedPages.length,
        (p) => Promise.resolve(recordedPages[p] ?? []),
      );
      const matches = await controller.find('cathedral');
      const page = matches[0].location.page;
      const runs = recordedPages[page];
      const highlights = controller.pageHighlights(page);

      // Real skia measurer, primed per font (same as the viewer's _measureForFont).
      const measureCanvas = new Canvas(1, 1);
      const mctx = measureCanvas.getContext('2d') as unknown as {
        font: string;
        measureText: (s: string) => { width: number };
      };
      const measureForFont = (font: string) => {
        mctx.font = font;
        return (s: string) => mctx.measureText(s).width;
      };

      const layer = makeEl();
      // buildDocxHighlightLayer creates each box via document.createElement; no
      // jsdom in node, so provide a minimal recording stub for the call.
      const prevDoc = (globalThis as { document?: unknown }).document;
      (globalThis as { document?: unknown }).document = { createElement: () => makeEl() };
      try {
        buildDocxHighlightLayer(
          layer as unknown as HTMLDivElement,
          runs,
          highlights,
          800,
          1000,
          measureForFont,
        );
      } finally {
        (globalThis as { document?: unknown }).document = prevDoc;
      }

      expect(layer.children.length).toBeGreaterThanOrEqual(1);
      // Every box must sit within its matched run's drawn extent: left ≥ run.x,
      // right ≤ run.x + run.w (+1px slack for sub-pixel rounding), top and
      // height those of the run's font box, and a positive width. This is the pixel-level "highlight lands on the
      // glyphs" assertion.
      //
      // buildDocxHighlightLayer positions each box as a PERCENTAGE of the
      // cssWidth/cssHeight passed above (800/1000) — the % denominators — so
      // convert the parsed percentage back to px against that same basis before
      // comparing to the run's real (px) render geometry.
      const CSS_W = 800;
      const CSS_H = 1000;
      const firstSlice = highlights.find((h) => h.slices.length)?.slices[0];
      expect(firstSlice).toBeDefined();
      const run = runs[firstSlice!.runIndex];
      const box = layer.children[0];
      const left = (parseFloat(box.style.left) / 100) * CSS_W;
      const width = (parseFloat(box.style.width) / 100) * CSS_W;
      const top = (parseFloat(box.style.top) / 100) * CSS_H;
      expect(width).toBeGreaterThan(0);
      expect(left).toBeGreaterThanOrEqual(run.x - 0.5);
      expect(left + width).toBeLessThanOrEqual(run.x + run.w + 1);
      // Across the run the box is the run's font box (`highlightBounds`),
      // where its glyphs are painted, not the line box (`y`/`h`): a line
      // taller than its text (line spacing above the font box) is not
      // marked over the leading. The font box lies inside the line box.
      const fontBox = run.highlightBounds ?? { y: run.y, height: run.h };
      const height = (parseFloat(box.style.height) / 100) * CSS_H;
      expect(top).toBeCloseTo(fontBox.y, 1);
      expect(height).toBeCloseTo(fontBox.height, 1);
      expect(top).toBeGreaterThanOrEqual(run.y - 0.5);
      expect(top + height).toBeLessThanOrEqual(run.y + run.h + 0.5);
      // The box background is the (translucent) highlight fill, not empty.
      expect(box.style.background).toMatch(/rgba/);
    });

    it('finds several terms at once and keeps whole words at run seams', async () => {
      const pages = collectedPages!;
      const { DocxFindController } = findMod as {
        DocxFindController: new (count: () => number, collect: (u: number) => Promise<Run[]>) => {
          find: (q: unknown, o?: unknown) => Promise<
            { text: string; term: number; color?: string; location: { page: number } }[]
          >;
        };
      };
      const controller = () =>
        new DocxFindController(
          () => pages.length,
          (u) => Promise.resolve(pages[u] ?? []),
        );
      // Words that fill a run to its last letter; the next run of the page is
      // usually another paragraph, cell or line.
      const words = new Set(
        pages.flat().flatMap((r) => /(?:^|[^\p{L}\p{N}_])(\p{L}{4,})$/u.exec(r.text)?.[1] ?? []),
      );
      expect(words.size).toBeGreaterThan(0);
      const [first, second] = [...words];
      const alone = await controller().find(first, { caseSensitive: true, wholeWord: true });
      expect(alone.length).toBeGreaterThanOrEqual(1);

      const both = await controller().find(
        [{ text: 'zzzz-not-there' }, { text: first, color: 'teal' }, ...(second ? [second] : [])],
        { caseSensitive: true, wholeWord: true },
      );
      const own = both.filter((m) => m.term === 1);
      expect(own.map((m) => m.location)).toEqual(alone.map((m) => m.location));
      expect(own.every((m) => m.color === 'teal' && m.text === first)).toBe(true);
      expect(both.some((m) => m.term === 0)).toBe(false);
    });

    const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
    /** The runs of the first page of a document with this body, as a viewer gets them. */
    async function runsOf(body: string): Promise<Run[]> {
      const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
      const PKG = 'http://schemas.openxmlformats.org/package/2006';
      const TYPE = 'application/vnd.openxmlformats-officedocument.wordprocessingml';
      const level = (id: number, text: string, suff: string) =>
        `<w:abstractNum w:abstractNumId="${id}"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/>${suff}<w:lvlText w:val="${text}"/><w:lvlJc w:val="left"/></w:lvl></w:abstractNum>`;
      const doc = await docxMod!.openDocxDocument(storedZip({
        '[Content_Types].xml': `<Types xmlns="${PKG}/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/word/document.xml" ContentType="${TYPE}.document.main+xml"/><Override PartName="/word/footnotes.xml" ContentType="${TYPE}.footnotes+xml"/><Override PartName="/word/numbering.xml" ContentType="${TYPE}.numbering+xml"/></Types>`,
        '_rels/.rels': `<Relationships xmlns="${PKG}/relationships"><Relationship Id="rId1" Type="${R}/officeDocument" Target="word/document.xml"/></Relationships>`,
        'word/_rels/document.xml.rels': `<Relationships xmlns="${PKG}/relationships"><Relationship Id="rId1" Type="${R}/footnotes" Target="footnotes.xml"/><Relationship Id="rId2" Type="${R}/numbering" Target="numbering.xml"/></Relationships>`,
        'word/document.xml': `<w:document xmlns:w="${W}"><w:body>${body}</w:body></w:document>`,
        'word/footnotes.xml': `<w:footnotes xmlns:w="${W}"><w:footnote w:id="1"><w:p><w:r><w:t>note</w:t></w:r></w:p></w:footnote></w:footnotes>`,
        'word/numbering.xml': `<w:numbering xmlns:w="${W}">${level(0, '1.%1', '')}${level(1, 'Article %1', '<w:suff w:val="space"/>')}${level(2, '%1', '<w:suff w:val="nothing"/>')}${[0, 1, 2].map((id) => `<w:num w:numId="${id + 1}"><w:abstractNumId w:val="${id}"/></w:num>`).join('')}</w:numbering>`,
      }), { factory, currentDate: 0 });
      try {
        const runs: Run[] = [];
        await doc.renderPage(0, { onTextRun: (run) => runs.push(run as Run) });
        return runs;
      } finally {
        await doc.close();
      }
    }
    const r = (text: string, properties = '') =>
      `<w:r><w:rPr>${properties}</w:rPr><w:t xml:space="preserve">${text}</w:t></w:r>`;
    const p = (content: string, properties = '') => `<w:p><w:pPr>${properties}</w:pPr>${content}</w:p>`;
    const num = (id: number) => `<w:numPr><w:ilvl w:val="0"/><w:numId w:val="${id}"/></w:numPr>`;
    const RTL = '<w:rtl/>';
    const BIDI = '<w:bidi/>';

    it.each([
      ['a note number and a tab, not at a formatting change',
        p(`${r('Policy')}<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteReference w:id="1"/></w:r><w:r><w:tab/><w:t>Co</w:t></w:r>${r('st', '<w:b/>')}`),
        ['Policy', 'Cost'], ['Co', 'st']],
      ['automatic numbers', p(r('Scope'), num(1)) + p(r('Intro'), num(2)) + p(r('Third'), num(3)) + p(r('שלום', RTL), BIDI + num(1)),
        ['Scope', 'Intro', 'Third', 'שלום'], []],
      ['the words of a right-to-left line', p(r('שלום עולם טוב', RTL), BIDI), ['שלום', 'עולם', 'טוב'], []],
      ['Latin words in a right-to-left line', p(r('שלום ', RTL) + r('alpha beta') + r(' עולם', RTL), BIDI) + p(r('טוב abc יפה', RTL), BIDI),
        ['שלום', 'alpha', 'beta', 'עולם', 'טוב', 'abc', 'יפה'], []],
      ['a right-to-left run that starts with a space', p(r('שלום ', RTL) + r('עו', RTL) + r('לם', `<w:b/>${RTL}`) + r(' טוב', RTL), BIDI),
        ['שלום', 'טוב'], []],
      ['a manual break, a cell and a paragraph, none of which a term joins',
        p('<w:r><w:t>Total</w:t><w:br/><w:t>cost</w:t></w:r>')
          + `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid><w:tr>${['Red', 'green'].map((text) => `<w:tc>${p(r(text))}</w:tc>`).join('')}</w:tr></w:tbl>`
          + p(r('Blue')) + p(r('sky')),
        ['Total', 'cost', 'Red', 'green', 'Blue', 'sky'], ['Totalcost', 'Redgreen', 'Bluesky']],
      ['no deleted paragraph mark',
        `<w:p><w:pPr><w:rPr><w:del w:id="1" w:author="a"/></w:rPr></w:pPr>${r('Total')}</w:p>${p(r('cost'))}`,
        ['Totalcost'], ['Total', 'cost']],
    ])('ends a whole word at %s', async (_where, body, words, parts) => {
      const runs = await runsOf(body);
      const { DocxFindController } = findMod as {
        DocxFindController: new (count: () => number, collect: () => Promise<Run[]>) => {
          find: (q: unknown, o?: unknown) => Promise<{ text: string }[]>;
        };
      };
      const matches = await new DocxFindController(() => 1, async () => runs)
        .find([...words, ...parts], { wholeWord: true });
      expect(matches.map((m) => m.text).sort()).toEqual([...words].sort());
    });

    it('does not end a whole word at an automatic wrap where the formatting changes', async () => {
      // Narrow the paragraph until the wrap falls on the change.
      let runs: Run[] = [];
      for (let right = 7800; right < 8600 && !(runs.length === 2 && runs[1].y > runs[0].y); right += 25) {
        runs = await runsOf(p(r('international') + r('ization', '<w:b/>'),
          `<w:wordWrap w:val="0"/><w:ind w:right="${right}"/>`));
      }
      expect(runs.map((run) => run.text)).toEqual(['international', 'ization']);
      expect(runs[1].y).toBeGreaterThan(runs[0].y);
      const { DocxFindController } = findMod as {
        DocxFindController: new (count: () => number, collect: () => Promise<Run[]>) => {
          find: (q: unknown, o?: unknown) => Promise<{ text: string }[]>;
        };
      };
      const find = new DocxFindController(() => 1, async () => runs);
      expect(await find.find(['international', 'ization'], { wholeWord: true })).toEqual([]);
      expect(await find.find('internationalization', { wholeWord: true })).toHaveLength(1);
    });
  },
);
