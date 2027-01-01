import { readFile } from 'node:fs/promises';
import { beforeAll, describe, expect, it } from 'vitest';
import init, { DocxArchive } from './wasm/docx_parser.js';
import { storeZip } from './conformance/generate.js';
import { normalizeInternalDocumentModel } from './parser-model.js';
import { createLayoutServices } from './layout-runtime.js';
import { layoutDocument } from './document-layout.js';
import type { ParagraphLayout } from './layout/types.js';

// WORD_TAB_ONLY_LINE_MARK_HEIGHT gives a line of tabs the paragraph mark's
// line where the mark ends it. These paragraphs pass through the parser: a
// line can be the last of the piece the layout measures and still end at a
// break, or be the last of the paragraph in a later slice of it.

beforeAll(async () => {
  await init({ module_or_path: await readFile(new URL('./wasm/docx_parser_bg.wasm', import.meta.url)) });
});

/** A font box of one em, so an 11 pt tab is 11 pt high and a 36 pt mark 36 pt. */
const context = {
  font: '10px Arial', letterSpacing: '0px', fontKerning: 'none',
  measureText: (text: string) => {
    const px = parseFloat(/(\d+(?:\.\d+)?)px/.exec(context.font)?.[1] ?? '10');
    return {
      width: [...text].length * px * 0.6,
      fontBoundingBoxAscent: px * 0.8, fontBoundingBoxDescent: px * 0.2,
      actualBoundingBoxAscent: px * 0.8, actualBoundingBoxDescent: px * 0.2,
    };
  },
} as unknown as CanvasRenderingContext2D;

const NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
  + ' xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"'
  + ' xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"'
  + ' xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"';
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const TYPE = 'application/vnd.openxmlformats-officedocument.wordprocessingml.';
const PAGE = '<w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"'
  + ' w:header="720" w:footer="720" w:gutter="0"/>';

function layout(body: string, footnote = '') {
  const encode = (xml: string) => new TextEncoder().encode(xml);
  const parts: [string, string][] = [
    ['[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
      + '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
      + '<Default Extension="xml" ContentType="application/xml"/>'
      + [['document', 'document.main'], ['styles', 'styles'], ['footnotes', 'footnotes']].map(([name, type]) =>
        `<Override PartName="/word/${name}.xml" ContentType="${TYPE}${type}+xml"/>`).join('') + '</Types>'],
    ['_rels/.rels', '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
      + `<Relationship Id="d" Type="${REL}/officeDocument" Target="word/document.xml"/></Relationships>`],
    ['word/_rels/document.xml.rels', '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
      + ['styles', 'footnotes'].map((name) => `<Relationship Id="${name}" Type="${REL}/${name}" Target="${name}.xml"/>`).join('')
      + '</Relationships>'],
    ['word/styles.xml', `<w:styles ${NS}><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/>`
      + '<w:sz w:val="22"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/>'
      + '</w:pPr></w:pPrDefault></w:docDefaults></w:styles>'],
    ['word/footnotes.xml', `<w:footnotes ${NS}><w:footnote w:id="1">${footnote}</w:footnote></w:footnotes>`],
    ['word/document.xml', `<w:document ${NS}><w:body>${body}<w:sectPr>${PAGE}</w:sectPr></w:body></w:document>`],
  ];
  const archive = new DocxArchive(storeZip(new Map(parts.map(([name, xml]) => [name, encode(xml)]))));
  try {
    const model = normalizeInternalDocumentModel(JSON.parse(new TextDecoder().decode(archive.parse()))).document;
    return layoutDocument(model, createLayoutServices(model, { measureContext: context }), { currentDateMs: 0 });
  } finally {
    archive.free();
  }
}

/** The heights of the lines that hold only tabs, in every story, per page. */
function tabLines(result: ReturnType<typeof layout>): number[][] {
  return result.pages.map((page) => {
    const found = new Map<unknown, number>();
    const seen = new Set<unknown>();
    const visit = (node: unknown): void => {
      if (typeof node !== 'object' || node === null || seen.has(node)) return;
      seen.add(node);
      const { kind, lines } = node as Partial<ParagraphLayout>;
      if (kind === 'paragraph') {
        for (const line of lines ?? []) {
          if (line.placements.length > 0 && line.placements.every((placement) => placement.kind === 'tab')) {
            found.set(line, line.advancePt);
          }
        }
      }
      Object.values(node).forEach(visit);
    };
    visit(page.layers);
    return [...found.values()];
  });
}

const TAB = '<w:tab/>', BR = '<w:br/>';
const mark = (extra = '') => `<w:rPr>${extra}<w:sz w:val="72"/></w:rPr>`;
const para = (content: string, markExtra = '', pPr = '') => `<w:p><w:pPr>${pPr}${mark(markExtra)}</w:pPr><w:r>${content}</w:r></w:p>`;
const text = (value: string) => `<w:t>${value}</w:t>`;
const flat = (body: string, footnote?: string) => tabLines(layout(body, footnote)).flat();

describe('a line of 11pt tabs in a paragraph with a 36pt mark', () => {
  it('has the mark\'s line where the mark ends it', () => {
    expect(flat(para(TAB))).toEqual([36]);
    expect(flat(para(text('ab') + BR + TAB))).toEqual([36]);
  });

  it.each(['page', 'column'])('keeps its tabs\' box where a %s break ends it', (type) => {
    const hard = `<w:br w:type="${type}"/>`;
    expect(flat(para(text('ab') + BR + TAB + hard + text('cd')))).toEqual([11]);
    // The piece after the break ends at the mark.
    expect(flat(para(text('ab') + hard + text('cd') + BR + TAB))).toEqual([36]);
    expect(flat(para(text('ab') + BR + TAB + hard + text('cd') + BR + TAB))).toEqual([11, 36]);
  });

  it('adds no page before a page break', () => {
    const line = '<w:p><w:pPr><w:spacing w:line="300" w:lineRule="exact"/></w:pPr><w:r><w:t>x</w:t></w:r></w:p>';
    const result = layout(line.repeat(41) + para(text('ab') + BR + TAB + '<w:br w:type="page"/>' + text('cd')));
    expect(result.pages).toHaveLength(2);
    expect(tabLines(result)).toEqual([[11], []]);
  });

  it('keeps its tabs\' box in a cell, a text box and a note where the break stays among the runs', () => {
    const cell = (content: string) => '<w:tbl><w:tblPr><w:tblW w:w="4000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/>'
      + `</w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${content}</w:tc></w:tr></w:tbl><w:p/>`;
    const box = (content: string) => '<w:p><w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0">'
      + '<wp:extent cx="2540000" cy="1270000"/><wp:docPr id="1" name="b"/><a:graphic><a:graphicData'
      + ' uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp><wps:cNvSpPr txBox="1"/><wps:spPr>'
      + '<a:xfrm><a:off x="0" y="0"/><a:ext cx="2540000" cy="1270000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'
      + `</wps:spPr><wps:txbx><w:txbxContent>${content}</w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp></a:graphicData>`
      + '</a:graphic></wp:inline></w:drawing></w:r></w:p>';
    const reference = '<w:p><w:r><w:t>x</w:t><w:footnoteReference w:id="1"/></w:r></w:p>';
    const note = (content: string) => flat(reference, content);
    for (const place of [(content: string) => flat(cell(content)), (content: string) => flat(box(content)), note]) {
      expect(place(para(TAB))).toEqual([36]);
      expect(place(para(TAB + '<w:br w:type="page"/>'))).toEqual([11]);
    }
  });

  it('keeps its tabs\' box where the paragraph mark is hidden', () => {
    expect(flat(para(TAB, '<w:vanish/>') + para(text('ab')))).toEqual([11]);
  });

  it('has the mark\'s line where the paragraph ends a section', () => {
    expect(flat(para(TAB, '', `<w:sectPr><w:type w:val="continuous"/>${PAGE}</w:sectPr>`) + para(text('ab')))).toEqual([36]);
  });

  it('has the mark\'s line in the last slice of a paragraph that crosses pages', () => {
    const line = '<w:p><w:pPr><w:spacing w:line="300" w:lineRule="exact"/></w:pPr><w:r><w:t>x</w:t></w:r></w:p>';
    // 13 default stops fit the column, so the tabs wrap once.
    const result = layout(line.repeat(42) + para(TAB.repeat(18), '', '<w:widowControl w:val="0"/>'));
    expect(tabLines(result).map((lines) => lines.length)).toEqual([1, 1]);
    expect(tabLines(result)[1]).toEqual([36]);
    expect(tabLines(result)[0]![0]).toBeLessThan(20);
  });

  it('has the mark\'s line beside a floating table and a frame', () => {
    const table = '<w:tbl><w:tblPr><w:tblpPr w:leftFromText="0" w:rightFromText="0" w:vertAnchor="text" w:horzAnchor="margin"'
      + ' w:tblpX="0" w:tblpY="0"/><w:tblW w:w="2000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid>'
      + '<w:tr><w:trPr><w:trHeight w:val="1600"/></w:trPr><w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr><w:p/></w:tc></w:tr></w:tbl>';
    const frame = '<w:p><w:pPr><w:framePr w:w="2000" w:h="1600" w:hRule="exact" w:wrap="around" w:vAnchor="text" w:hAnchor="margin"'
      + ' w:x="0" w:y="0"/></w:pPr><w:r><w:t>f</w:t></w:r></w:p>';
    for (const before of [table, frame]) expect(flat(before + para(TAB))).toEqual([36]);
  });
});
