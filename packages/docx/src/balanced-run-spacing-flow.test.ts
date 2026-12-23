import { readFile } from 'node:fs/promises';
import { beforeAll, describe, expect, it } from 'vitest';
import init, { DocxArchive } from './wasm/docx_parser.js';
import { storeZip } from './conformance/generate.js';
import { layoutDocument } from './document-layout.js';
import { createLayoutServices } from './layout-runtime.js';
import { createFontResolver } from './layout/font-service.js';
import { createTextLayoutService } from './layout/text.js';
import { makeRecordingCanvas } from './test-support/recording-canvas.test-support.js';
import { buildSegments, type LayoutTextSeg } from './line-layout.js';
import { segmentLanguageParts } from './line-breaker/language-parts.js';
import { graphemeClusterOffsets } from '@silurus/ooxml-core';
import { compatProfile } from './test-support/compat-environment.test-support.js';
import type { DocRun, DocxDocumentModel } from './types.js';
import type { NamedFamilyOracle } from '@silurus/ooxml-core';

// Host font coverage (core NamedFamilyOracle.drawsCluster): every Noto face
// draws every cluster; no other family of these routes is installed.
const notoDrawsAll: NamedFamilyOracle = {
  sentinelsApply: true,
  available: false,
  draws: () => false,
  drawsCluster: (familyList) => familyList.includes('Noto Sans'),
};

// WORD_BALANCED_RUN_SPACING_DOUBLE_WIDTH applies to horizontal lines only:
// a table cell whose text is turned keeps single spacing, in the intrinsic
// measurement that sizes its AutoFit column as in its own layout.

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const O = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

beforeAll(async () => {
  await init({ module_or_path: await readFile(new URL('./wasm/docx_parser_bg.wasm', import.meta.url)) });
});

function parsed(body: string, balanced: boolean): DocxDocumentModel {
  const files = new Map<string, string>([
    ['word/document.xml', `<w:document xmlns:w="${W}" xmlns:r="${O}"><w:body>${body}<w:sectPr><w:pgSz w:w="12000" w:h="8000"/><w:pgMar w:top="0" w:right="0" w:bottom="0" w:left="0" w:header="0" w:footer="0" w:gutter="0"/></w:sectPr></w:body></w:document>`],
    ['word/styles.xml', `<w:styles xmlns:w="${W}"><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="NotInMetrics" w:hAnsi="NotInMetrics" w:eastAsia="NotInMetrics"/><w:kern w:val="0"/><w:sz w:val="40"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:before="0" w:after="0"/></w:pPr></w:pPrDefault></w:docDefaults></w:styles>`],
    ['word/settings.xml', `<w:settings xmlns:w="${W}"><w:compat>${balanced ? '<w:balanceSingleByteDoubleByteWidth/>' : ''}<w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat></w:settings>`],
    ['word/_rels/document.xml.rels', `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="styles" Type="${O}/styles" Target="styles.xml"/><Relationship Id="settings" Type="${O}/settings" Target="settings.xml"/></Relationships>`],
    ['_rels/.rels', `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="doc" Type="${O}/officeDocument" Target="word/document.xml"/></Relationships>`],
    ['[Content_Types].xml', `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/><Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/></Types>`],
  ]);
  const archive = new DocxArchive(storeZip(new Map([...files].map(([name, xml]) => [name, new TextEncoder().encode(xml)]))));
  try { return JSON.parse(new TextDecoder().decode(archive.parse())) as DocxDocumentModel; }
  finally { archive.free(); }
}

const table = (direction: string) => `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/><w:tblLayout w:type="autofit"/><w:tblCellMar><w:left w:w="0" w:type="dxa"/><w:right w:w="0" w:type="dxa"/></w:tblCellMar></w:tblPr><w:tblGrid><w:gridCol w:w="200"/><w:gridCol w:w="200"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="0" w:type="auto"/><w:textDirection w:val="${direction}"/></w:tcPr><w:p><w:r><w:rPr><w:spacing w:val="40"/></w:rPr><w:t>永永永永</w:t></w:r></w:p></w:tc><w:tc><w:tcPr><w:tcW w:w="0" w:type="auto"/></w:tcPr><w:p><w:r><w:t>X</w:t></w:r></w:p></w:tc></w:tr></w:tbl><w:p/>`;

async function firstColumnPt(direction: string, balanced: boolean): Promise<number> {
  const doc = parsed(table(direction), balanced);
  const { canvas } = makeRecordingCanvas();
  const layout = layoutDocument(doc, createLayoutServices(doc, {
    measureContext: canvas.getContext('2d') as CanvasRenderingContext2D,
  }), { currentDateMs: 0 });
  const node = layout.pages[0]!.layers.body.find((entry) => entry.kind === 'table');
  if (!node || node.kind !== 'table') throw new Error('Expected table');
  return node.columnWidthsPt[0]!;
}

describe('WORD_BALANCED_RUN_SPACING_DOUBLE_WIDTH in turned table cells', () => {
  it.each(['tbRl', 'btLr', 'tbRlV'])('doubles the spacing of a %s cell', (direction) => {
    // Four 20pt ideographs with 2pt of spacing, twice after each: 96pt
    // fit only the higher row.
    const lineTexts = (heightPt: number) => {
      const row = table(direction).replace('<w:tr>', `<w:tr><w:trPr><w:trHeight w:val="${heightPt * 20}" w:hRule="exact"/></w:trPr>`);
      const doc = parsed(row, true);
      const layout = layoutDocument(doc, createLayoutServices(doc, {
        measureContext: makeRecordingCanvas().canvas.getContext('2d') as CanvasRenderingContext2D,
      }), { currentDateMs: 0 });
      const node = layout.pages[0]!.layers.body.find((entry) => entry.kind === 'table');
      if (!node || node.kind !== 'table') throw new Error('Expected table');
      const block = node.rows[0]!.cells[0]!.blocks[0]!.layout;
      if (block.kind !== 'paragraph') throw new Error('Expected a paragraph');
      return block.lines.map((line) => line.placements.map((item) => item.kind === 'text' ? item.text : '').join(''));
    };
    expect(lineTexts(95)).toEqual(['永永永', '永']);
    expect(lineTexts(97)).toEqual(['永永永永']);
  });

  it.each(['tbRl', 'btLr', 'tbRlV'])('sizes an AutoFit column of a %s cell without its spacing', async (direction) => {
    expect(await firstColumnPt(direction, true)).toBeCloseTo(await firstColumnPt(direction, false), 6);
  });

  it('doubles the spacing of a horizontal cell', async () => {
    // Four 20 pt ideographs: 2 pt more after each.
    expect(await firstColumnPt('lrTb', true) - await firstColumnPt('lrTb', false)).toBeCloseTo(8, 6);
  });
});

describe('WORD_BALANCED_RUN_SPACING_DOUBLE_WIDTH and the face that draws a part', () => {
  // The authored face is unavailable, so the route is the regional fallback
  // list the run's zh-CN selects for text holding Han: SC first. Text
  // without Han takes the JP-first list. Here the SC face draws every kana
  // and Ω one em wide; the JP face draws kana narrower than the em.
  type Region = 'SC' | 'TC' | 'JP';
  // The first regional Noto face of the Canvas font list draws the text.
  const regionOf = (font: string): Region | undefined => (['SC', 'TC', 'JP'] as const)
    .map((region) => [region, font.indexOf(`Noto Sans ${region}`)] as const)
    .filter(([, at]) => at >= 0)
    .sort((a, b) => a[1] - b[1])[0]?.[0];
  function measureContext(
    kanaEm: Readonly<Record<Region, boolean>> = { SC: true, TC: false, JP: false },
    alphaEm: Readonly<Record<Region, number>> = { SC: 0.5, TC: 0.5, JP: 0.5 },
  ): CanvasRenderingContext2D {
    const context = {
      font: '',
      letterSpacing: '0px',
      fontKerning: 'auto',
      measureText(text: string) {
        const em = Number(/([\d.]+)px/u.exec(context.font)?.[1] ?? 10);
        const region = regionOf(context.font) ?? 'JP';
        const omegaEm = 1;
        const width = [...text].reduce((sum, character) => {
          const codePoint = character.codePointAt(0)!;
          if (codePoint >= 0x3041 && codePoint <= 0x30ff) return sum + (kanaEm[region] ? em : 0.7 * em);
          if (character === 'Ω') return sum + omegaEm * em;
          if (codePoint >= 0x4e00 && codePoint <= 0x9fff) return sum + em;
          if (character === 'α') return sum + alphaEm[region] * em;
          return sum + 0.5 * em;
        }, 0);
        return {
          width,
          actualBoundingBoxAscent: 0.8 * em,
          actualBoundingBoxDescent: 0.2 * em,
          fontBoundingBoxAscent: 0.8 * em,
          fontBoundingBoxDescent: 0.2 * em,
        } as TextMetrics;
      },
    };
    return context as unknown as CanvasRenderingContext2D;
  }

  /** Each grapheme cluster with the spacing after it (the segment's
   * charSpacing plus its per-cluster adjustment) and the region and Canvas
   * language of the route that paints it (the segment's route in the
   * language of the cluster's stretch, as paint draws it). */
  const drawnParts = (body: string, context: CanvasRenderingContext2D) => {
    const doc = parsed(body, true);
    const services = createLayoutServices(doc, { measureContext: context, namedFamilyOracle: notoDrawsAll });
    const runs = (doc.body[0] as unknown as { runs: DocRun[] }).runs;
    return buildSegments(runs, {
      pageIndex: 0,
      totalPages: 1,
      compat: compatProfile({ balanceSingleByteDoubleByteWidth: true }),
      layoutServices: services,
      autoSpaceDE: false,
      autoSpaceDN: false,
      horizontalLineFlow: true,
    }).filter((segment): segment is LayoutTextSeg => 'text' in segment).flatMap((segment) => {
      const bounds = [0, ...graphemeClusterOffsets(segment.text), segment.text.length];
      const stretches = segmentLanguageParts(segment);
      return bounds.slice(0, -1).map((start, index) => {
        const end = bounds[index + 1]!;
        const extra = (segment.punctuationCompressions ?? [])
          .filter((entry) => entry.end === end).reduce((sum, entry) => sum + entry.adjustmentPt, 0);
        const lang = stretches?.find((stretch) => stretch.start <= start && start < stretch.end)?.lang
          ?? segment.fontRoute?.lang;
        return [segment.text.slice(start, end), (segment.charSpacing ?? 0) + extra,
          regionOf(segment.fontRoute!.familyList), lang ?? null];
      });
    });
  };
  const run = (text: string, eastAsia: string, extra = '') => `<w:r><w:rPr><w:rFonts w:ascii="NotInMetrics" w:hAnsi="NotInMetrics" w:eastAsia="NotInMetrics" w:hint="eastAsia"/>${extra}<w:lang w:eastAsia="${eastAsia}"/><w:spacing w:val="20"/></w:rPr><w:t>${text}</w:t></w:r>`;

  it('draws a part through the regional face resolved for the whole text', () => {
    // 永 makes the zh-CN text's face SC-first, whose kana and Ω are one em:
    // every part, α and Ω included, is drawn SC-first, so Ω doubles.
    expect(drawnParts(`<w:p>${run('永αΩ', 'zh-CN')}</w:p>`, measureContext()))
      .toEqual([['永', 2, 'SC', null], ['α', 1, 'SC', null], ['Ω', 2, 'SC', null]]);
  });

  it('keeps the face of each East Asian language range', () => {
    // 永 (zh-CN) and αΩ (zh-TW): the service resolves αΩ apart from 永, for
    // its own text without Han (JP-first, em kana), not for 永's Han.
    expect(drawnParts(`<w:p>${run('永', 'zh-CN')}${run('αΩ', 'zh-TW')}</w:p>`,
      measureContext({ SC: false, TC: false, JP: true })))
      .toEqual([['永', 2, 'SC', null], ['α', 1, 'JP', null], ['Ω', 2, 'JP', null]]);
  });

  it('sizes an AutoFit column through the faces its parts are drawn with', () => {
    // 永α and α永 in differently coloured runs (en-US, zh-CN): each α is drawn
    // SC-first at 5 pt, so the 36 pt line needs a 36 pt column.
    const body = `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/><w:tblLayout w:type="autofit"/><w:tblCellMar><w:left w:w="0" w:type="dxa"/><w:right w:w="0" w:type="dxa"/></w:tblCellMar></w:tblPr><w:tblGrid><w:gridCol w:w="200"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="0" w:type="auto"/></w:tcPr><w:p>${run('永α', 'zh-CN', '<w:color w:val="FF0000"/><w:sz w:val="20"/>').replace('<w:lang w:eastAsia', '<w:lang w:val="en-US" w:eastAsia')}${run('α永', 'zh-CN', '<w:color w:val="0000FF"/><w:sz w:val="20"/>').replace('<w:lang w:eastAsia', '<w:lang w:val="en-US" w:eastAsia')}</w:p></w:tc></w:tr></w:tbl><w:p/>`;
    const doc = parsed(body, true);
    const layout = layoutDocument(doc, createLayoutServices(doc, {
      measureContext: measureContext({ SC: true, TC: false, JP: false }, { SC: 0.5, TC: 0.5, JP: 0.8 }),
    }), { currentDateMs: 0 });
    const table = layout.pages[0]!.layers.body.find((entry) => entry.kind === 'table');
    if (!table || table.kind !== 'table') throw new Error('Expected table');
    expect(table.columnWidthsPt[0]).toBeCloseTo(36, 6);
  });
});

describe('WORD_BALANCED_RUN_SPACING_DOUBLE_WIDTH and the Canvas language of each cluster', () => {
  // Every face draws here (namedFamiliesDraw), so each East Asian language
  // range keeps its Canvas language and one segment can hold several
  // (language-parts.ts). The glyph widths depend on that language alone:
  // a cluster is judged in the language it is painted in.
  const ems: Record<string, { kana: number; omega: number; alpha: number }> = {
    'ja-jp': { kana: 1, omega: 1, alpha: 1 },
    'zh-cn': { kana: 0.7, omega: 1, alpha: 1 },
    'zh-tw': { kana: 1, omega: 0.8, alpha: 0.5 },
  };
  const service = () => createTextLayoutService({
    fonts: createFontResolver([]),
    measurer: {
      fingerprint: 'balanced-run-spacing-language',
      namedFamiliesDraw: () => true,
      namedFamilyDrawsCluster: () => true,
      measure: ({ text, fontRoute, fontSizePt }) => {
        const em = ems[fontRoute.lang ?? ''] ?? { kana: 0.5, omega: 0.5, alpha: 0.5 };
        return {
          advancePt: [...text].reduce((sum, character) => {
            const codePoint = character.codePointAt(0)!;
            if (codePoint >= 0x3041 && codePoint <= 0x30ff) return sum + em.kana * fontSizePt;
            if (character === 'Ω') return sum + em.omega * fontSizePt;
            if (character === 'α') return sum + em.alpha * fontSizePt;
            if (codePoint >= 0x4e00 && codePoint <= 0x9fff) return sum + fontSizePt;
            return sum + 0.5 * fontSizePt;
          }, 0),
          ascentPt: 0.8 * fontSizePt,
          descentPt: 0.2 * fontSizePt,
        };
      },
    },
  });
  const run = (text: string, eastAsia: string) => `<w:r><w:rPr><w:rFonts w:hint="eastAsia"/><w:lang w:eastAsia="${eastAsia}"/><w:spacing w:val="20"/></w:rPr><w:t>${text}</w:t></w:r>`;
  const clusters = (body: string) => {
    const doc = parsed(body, true);
    const base = createLayoutServices(doc, { measureContext: makeRecordingCanvas().canvas.getContext('2d') as CanvasRenderingContext2D });
    const runs = (doc.body[0] as unknown as { runs: DocRun[] }).runs;
    return buildSegments(runs, {
      pageIndex: 0,
      totalPages: 1,
      compat: compatProfile({ balanceSingleByteDoubleByteWidth: true }),
      layoutServices: { ...base, text: service() },
      autoSpaceDE: false,
      autoSpaceDN: false,
      horizontalLineFlow: true,
    }).filter((segment): segment is LayoutTextSeg => 'text' in segment).flatMap((segment) => {
      const bounds = [0, ...graphemeClusterOffsets(segment.text), segment.text.length];
      const stretches = segmentLanguageParts(segment);
      return bounds.slice(0, -1).map((start, index) => {
        const end = bounds[index + 1]!;
        const extra = (segment.punctuationCompressions ?? [])
          .filter((entry) => entry.end === end).reduce((sum, entry) => sum + entry.adjustmentPt, 0);
        const lang = stretches?.find((stretch) => stretch.start <= start && start < stretch.end)?.lang
          ?? segment.fontRoute?.lang;
        return [segment.text.slice(start, end), (segment.charSpacing ?? 0) + extra, lang ?? null];
      });
    });
  };

  it('judges a cluster in the language of its own range, not the first range of its segment', () => {
    // One segment, ja-JP then zh-CN: Ω is painted in zh-CN, whose kana are
    // narrower than the em, so it takes the spacing once; α (ja-JP) twice.
    expect(clusters(`<w:p>${run('永α', 'ja-JP')}${run('Ω', 'zh-CN')}</w:p>`))
      .toEqual([['永', 2, 'ja-jp'], ['α', 2, 'ja-jp'], ['Ω', 1, 'zh-cn']]);
    // zh-CN then zh-TW: Ω and α are painted in zh-TW, where neither is one em.
    expect(clusters(`<w:p>${run('永', 'zh-CN')}${run('永Ωα', 'zh-TW')}</w:p>`))
      .toEqual([['永', 2, 'zh-cn'], ['永', 2, 'zh-tw'], ['Ω', 1, 'zh-tw'], ['α', 1, 'zh-tw']]);
  });
});

describe('WORD_BALANCED_RUN_SPACING_DOUBLE_WIDTH in laid-out paragraphs', () => {
  type Placed = [string, number, number][];
  /** Each paragraph's text placements: text, advance and the paint ops'
   * letter spacing. */
  const paragraphs = (body: string, balanced: boolean, context?: CanvasRenderingContext2D): Placed[] => {
    const doc = parsed(body, balanced);
    const layout = layoutDocument(doc, createLayoutServices(doc, {
      measureContext: context ?? makeRecordingCanvas().canvas.getContext('2d') as CanvasRenderingContext2D,
    }), { currentDateMs: Date.UTC(2026, 0, 2) });
    return layout.pages[0]!.layers.body.filter((node) => node.kind === 'paragraph').map((node) => {
      if (node.kind !== 'paragraph') throw new Error('Expected a paragraph');
      return node.lines.flatMap((line) => line.placements.flatMap((placement) => placement.kind === 'text'
        ? placement.paintOps.map((op): [string, number, number] => [op.text, placement.advancePt, op.letterSpacingPt])
        : []));
    });
  };
  const spaced = (text: string, extra = '') => `<w:p><w:r><w:rPr>${extra}<w:spacing w:val="20"/></w:rPr><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;

  it('paints the second spacing of each double-width cluster', () => {
    // 20 pt glyphs, 1 pt spacing: 永 is painted with 2 pt after it, A with 1 pt.
    const [ops] = paragraphs(spaced('永永A'), true);
    expect(ops!.map(([text, , letterSpacing]) => [text, letterSpacing])).toEqual([['永永', 2], ['A', 1]]);
    expect(ops![0]![1]).toBeCloseTo(2 * 20 + 2 + 2, 6);
  });

  it('lays out consecutive spaces beside an ideograph whatever was laid out before', () => {
    // WORD_BALANCED_SPACE_CELL probes the ideographic cell: the
    // paragraph is laid out alike first or after other Han text.
    const target = spaced('永  A  B');
    const alone = paragraphs(target, true)[0];
    const after = paragraphs(`${spaced('一二三')}${target}`, true)[1];
    expect(after).toEqual(alone);
    // Their letter spacing is the run's, as without the rule; the second one
    // of the half cells is part of their advance.
    const unbalanced = paragraphs(target, false)[0]!;
    expect(alone!.filter(([text]) => /^ +$/u.test(text)).map(([, , letterSpacing]) => letterSpacing))
      .toEqual(unbalanced.filter(([text]) => /^ +$/u.test(text)).map(([, , letterSpacing]) => letterSpacing));
  });

  it('probes the ideographic cell of consecutive spaces through the face of the run', () => {
    // The authored face is unavailable: a zh-CN run holding Han takes the
    // SC-first regional list, text without Han the JP-first one. Their
    // ideographs differ here, so a cell probed through the wrong list shows.
    const regionOf = (font: string) => ['SC', 'JP'].map((region) => [region, font.indexOf(`Noto Sans ${region}`)] as const)
      .filter(([, at]) => at >= 0).sort((a, b) => a[1] - b[1])[0]?.[0];
    const context = () => {
      const state = {
        font: '', letterSpacing: '0px', fontKerning: 'auto',
        measureText(text: string) {
          const em = Number(/([\d.]+)px/u.exec(state.font)?.[1] ?? 10);
          const han = regionOf(state.font) === 'JP' ? 0.8 * em : em;
          const width = [...text].reduce((sum, character) => sum
            + (/\p{Script=Han}/u.test(character) ? han : 0.5 * em), 0);
          return { width, actualBoundingBoxAscent: 0.8 * em, actualBoundingBoxDescent: 0.2 * em,
            fontBoundingBoxAscent: 0.8 * em, fontBoundingBoxDescent: 0.2 * em } as TextMetrics;
        },
      };
      return state as unknown as CanvasRenderingContext2D;
    };
    const lang = '<w:rFonts w:hint="eastAsia"/><w:lang w:eastAsia="zh-CN"/>';
    const target = spaced('永  A  B', lang);
    const alone = paragraphs(target, true, context())[0]!;
    expect(paragraphs(`${spaced('一二三', lang)}${target}`, true, context())[1]).toEqual(alone);
    // The two spaces painted on their own (before B) advance half the cell
    // of the face that draws the run's ideographs (20 pt) plus the run
    // spacing twice each: 2 × (10 + 2).
    expect(alone.filter(([text]) => /^ +$/u.test(text)).map(([, advancePt]) => advancePt)).toEqual([24]);
  });

  it('keeps single spacing in a field result fitted by w:fitText', () => {
    // A DATE result with authored fitText has no fit region index; it still
    // keeps its fitted width.
    const field = `<w:p><w:fldSimple w:instr=" DATE \\@ &quot;yyyy年M月d日&quot; "><w:r><w:rPr><w:fitText w:val="1200"/><w:spacing w:val="20"/></w:rPr><w:t>2026年1月2日</w:t></w:r></w:fldSimple></w:p>`;
    const width = (balanced: boolean) => paragraphs(field, balanced)[0]!
      .reduce((sum, [, advancePt], index, all) => index > 0 && all[index - 1]![1] === advancePt ? sum : sum + advancePt, 0);
    expect(width(true)).toBeCloseTo(width(false), 6);
  });
});
