import { readFile } from 'node:fs/promises';
import { beforeAll, describe, expect, it } from 'vitest';
import init, { DocxArchive } from './wasm/docx_parser.js';
import { storeZip } from './conformance/generate.js';
import { layoutDocument } from './document-layout.js';
import { createLayoutServices } from './layout-runtime.js';
import { makeRecordingCanvas } from './test-support/recording-canvas.test-support.js';
import { buildSegments, type LayoutTextSeg } from './line-layout.js';
import { compatProfile } from './test-support/compat-environment.test-support.js';
import type { DocRun, DocxDocumentModel } from './types.js';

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
  it.each(['tbRl', 'btLr', 'tbRlV'])('sizes an AutoFit column of a %s cell with single spacing', async (direction) => {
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
        const width = [...text].reduce((sum, character) => {
          const codePoint = character.codePointAt(0)!;
          if (codePoint >= 0x3041 && codePoint <= 0x30ff) return sum + (kanaEm[region] ? em : 0.7 * em);
          if (character === 'Ω' || (codePoint >= 0x4e00 && codePoint <= 0x9fff)) return sum + em;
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

  const drawnParts = (body: string, context: CanvasRenderingContext2D) => {
    const doc = parsed(body, true);
    const services = createLayoutServices(doc, { measureContext: context });
    const runs = (doc.body[0] as unknown as { runs: DocRun[] }).runs;
    return buildSegments(runs, {
      pageIndex: 0,
      totalPages: 1,
      compat: compatProfile({ balanceSingleByteDoubleByteWidth: true }),
      layoutServices: services,
      autoSpaceDE: false,
      autoSpaceDN: false,
      horizontalLineFlow: true,
    }).filter((segment): segment is LayoutTextSeg => 'text' in segment).map((segment) => [
      segment.text,
      segment.charSpacing,
      regionOf(services.text.shape(segment.textShapeRequest!).spans[0]!.fontRoute.familyList),
    ]);
  };
  const run = (text: string, eastAsia: string, extra = '') => `<w:r><w:rPr><w:rFonts w:ascii="NotInMetrics" w:hAnsi="NotInMetrics" w:eastAsia="NotInMetrics" w:hint="eastAsia"/>${extra}<w:lang w:eastAsia="${eastAsia}"/><w:spacing w:val="20"/></w:rPr><w:t>${text}</w:t></w:r>`;

  it('draws a part through the regional face resolved for the whole text', () => {
    // 永 makes the zh-CN text's face SC-first, whose kana and Ω are one em:
    // every part, α and Ω included, is drawn SC-first, so Ω doubles.
    expect(drawnParts(`<w:p>${run('永αΩ', 'zh-CN')}</w:p>`, measureContext()))
      .toEqual([['永', 2, 'SC'], ['α', 1, 'SC'], ['Ω', 2, 'SC']]);
  });

  it('keeps the face of each East Asian language range', () => {
    // 永 (zh-CN) and αΩ (zh-TW): the service resolves αΩ apart from 永, for
    // its own text without Han (JP-first, em kana), not for 永's Han.
    expect(drawnParts(`<w:p>${run('永', 'zh-CN')}${run('αΩ', 'zh-TW')}</w:p>`,
      measureContext({ SC: false, TC: false, JP: true })))
      .toEqual([['永', 2, 'SC'], ['α', 1, 'JP'], ['Ω', 2, 'JP']]);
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
