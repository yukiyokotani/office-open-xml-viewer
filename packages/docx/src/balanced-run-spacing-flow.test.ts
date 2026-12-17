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
  function measureContext(): CanvasRenderingContext2D {
    const context = {
      font: '',
      letterSpacing: '0px',
      fontKerning: 'auto',
      measureText(text: string) {
        const em = Number(/([\d.]+)px/u.exec(context.font)?.[1] ?? 10);
        const sc = context.font.indexOf('Noto Sans SC');
        const jp = context.font.indexOf('Noto Sans JP');
        const scFirst = sc >= 0 && (jp < 0 || sc < jp);
        const width = [...text].reduce((sum, character) => {
          const codePoint = character.codePointAt(0)!;
          if (codePoint >= 0x3041 && codePoint <= 0x30ff) return sum + (scFirst ? em : 0.7 * em);
          if (character === 'Ω' || (codePoint >= 0x4e00 && codePoint <= 0x9fff)) return sum + em;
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

  it('judges and draws each part through the face of the whole run text', () => {
    const doc = parsed('<w:p><w:r><w:rPr><w:rFonts w:ascii="NotInMetrics" w:hAnsi="NotInMetrics" w:eastAsia="NotInMetrics" w:hint="eastAsia"/><w:lang w:eastAsia="zh-CN"/><w:spacing w:val="20"/></w:rPr><w:t>永αΩ</w:t></w:r></w:p>', true);
    const services = createLayoutServices(doc, { measureContext: measureContext() });
    const runs = (doc.body[0] as unknown as { runs: DocRun[] }).runs;
    const segments = buildSegments(runs, {
      pageIndex: 0,
      totalPages: 1,
      compat: compatProfile({ balanceSingleByteDoubleByteWidth: true }),
      layoutServices: services,
      autoSpaceDE: false,
      autoSpaceDN: false,
      horizontalLineFlow: true,
    }).filter((segment): segment is LayoutTextSeg => 'text' in segment);
    const drawn = segments.map((segment) => {
      const route = services.text.shape(segment.textShapeRequest!).spans[0]!.fontRoute.familyList;
      return [segment.text, segment.charSpacing, route.indexOf('Noto Sans SC') < route.indexOf('Noto Sans JP')];
    });
    // Every part is drawn by the SC-first face 永 selects, so Ω, one em wide
    // in a face whose kana are one em wide, takes the spacing twice.
    expect(drawn).toEqual([['永', 2, true], ['α', 1, true], ['Ω', 2, true]]);
  });
});
