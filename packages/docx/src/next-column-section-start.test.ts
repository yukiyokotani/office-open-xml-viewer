import { readFileSync } from 'node:fs';
import { storedZip } from '@silurus/ooxml-core/testing';
import { beforeAll, describe, expect, it } from 'vitest';
import { layoutDocument } from './document-layout.js';
import { createLayoutServices } from './layout-runtime.js';
import { normalizeInternalDocumentModel } from './parser-model.js';
import { initSync, parse_docx } from './wasm/docx_parser.js';

// #2620: a nextColumn section start (ECMA-376 §17.18.77) whose incoming
// section has no column on this page that continues the outgoing one (two
// columns into one full-width column) starts on the next page, as a
// nextColumn start from the last column does. A 360 x 140 pt page with a
// 100 pt band of exact 10 pt lines.

const w = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const rel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

beforeAll(() => {
  initSync({ module: readFileSync(new URL('./wasm/docx_parser_bg.wasm', import.meta.url)) });
});

const para = (text: string) => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;
const PAGE = '<w:pgSz w:w="7200" w:h="2800"/><w:pgMar w:top="400" w:right="400" w:bottom="400" w:left="400" w:header="0" w:footer="0" w:gutter="0"/>';
const cols = (num: number) => `<w:cols w:num="${num}" w:space="0"/>`;
const measureContext = {
  font: '10px serif', letterSpacing: '0px', fontKerning: 'none',
  measureText(this: { font: string }, text: string) {
    const em = Number(/([\d.]+)px/.exec(this.font)?.[1] ?? 10);
    return {
      width: [...text].length * em / 2,
      fontBoundingBoxAscent: em * 0.8, fontBoundingBoxDescent: em * 0.2,
      actualBoundingBoxAscent: em * 0.8, actualBoundingBoxDescent: em * 0.2,
    };
  },
} as unknown as CanvasRenderingContext2D;

function layout(body: string, mode?: 15) {
  const bytes = storedZip([
    ['[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/></Types>'],
    ['word/_rels/document.xml.rels', `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
      <Relationship Id="styles" Type="${rel}/styles" Target="styles.xml"/>
      ${mode ? `<Relationship Id="settings" Type="${rel}/settings" Target="settings.xml"/>` : ''}
    </Relationships>`],
    ['word/document.xml', `<w:document xmlns:w="${w}" xmlns:r="${rel}"><w:body>${body}</w:body></w:document>`],
    ['word/styles.xml', `<w:styles xmlns:w="${w}"><w:docDefaults>
      <w:rPrDefault><w:rPr><w:sz w:val="16"/></w:rPr></w:rPrDefault>
      <w:pPrDefault><w:pPr><w:spacing w:before="0" w:after="0" w:line="200" w:lineRule="exact"/></w:pPr></w:pPrDefault>
    </w:docDefaults></w:styles>`],
    ...(mode ? [['word/settings.xml', `<w:settings xmlns:w="${w}"><w:compat>
      <w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="${mode}"/>
    </w:compat></w:settings>`] as [string, string]] : []),
  ]);
  const document = normalizeInternalDocumentModel(JSON.parse(new TextDecoder().decode(parse_docx(bytes)))).document;
  return layoutDocument(document, createLayoutServices(document, { measureContext }), { currentDateMs: 0 });
}

const textsOf = (pages: ReturnType<typeof layout>['pages']) => pages.map((page) => {
  const texts: string[] = [];
  JSON.stringify(page.layers.body, (_key, value) => {
    if (value && typeof value === 'object' && value.kind === 'text' && typeof value.text === 'string') texts.push(value.text);
    return value;
  });
  return texts.join(',');
});

describe.each([['no compatibility mode', undefined], ['mode 15', 15 as const]])('nextColumn into a single column (%s)', (_name, mode) => {
  const twoColumns = (texts: string) => `${texts}<w:p><w:pPr><w:sectPr>${PAGE}${cols(2)}</w:sectPr></w:pPr></w:p>`;
  const nextColumn = `<w:sectPr><w:type w:val="nextColumn"/>${PAGE}${cols(1)}</w:sectPr>`;

  it('starts the section on the next page from column 1 of page 1', () => {
    const { pages, diagnostics } = layout(`${twoColumns(para('A1') + para('A2'))}${para('B1')}${nextColumn}`, mode);
    expect(textsOf(pages)).toEqual(['A1,A2', 'B1']);
    expect(diagnostics).not.toContainEqual(expect.objectContaining({ code: 'UNSUPPORTED_FEATURE' }));
  });

  it('starts it on the next page from a later page, and lays out what follows', () => {
    const page = '<w:p><w:r><w:br w:type="page"/></w:r></w:p>';
    const { pages, diagnostics } = layout(`${twoColumns(para('A1') + page + para('A2'))}${para('B1')}${nextColumn}`, mode);
    expect(textsOf(pages).slice(-2)).toEqual(['A2', 'B1']);
    expect(diagnostics).not.toContainEqual(expect.objectContaining({ code: 'UNSUPPORTED_FEATURE' }));
  });
});
