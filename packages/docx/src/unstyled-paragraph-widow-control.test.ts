/// <reference types="node" />

import { readFile } from 'node:fs/promises';
import { beforeAll, describe, expect, it } from 'vitest';
import init, { DocxArchive } from './wasm/docx_parser.js';
import { normalizeInternalDocumentModel } from './parser-model.js';
import { createLayoutServices } from './layout-runtime.js';
import { layoutDocument } from './document-layout.js';
import { storeZip } from './conformance/generate.js';

// WORD_UNSTYLED_PARAGRAPH_WIDOW_CONTROL through the parser and the production
// layout: a page of ten 12pt lines, a paragraph of nine lines, then one of
// four. Without widow control its first line stays on the first page.

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const PKG = 'http://schemas.openxmlformats.org/package/2006';
const OFFICE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const encoder = new TextEncoder();
const xml = (body: string) => encoder.encode(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>${body}`);

function measureContext(): CanvasRenderingContext2D {
  let font = '10px serif';
  const px = () => Number.parseFloat(/([\d.]+)px/.exec(font)?.[1] ?? '10');
  return {
    get font() { return font; },
    set font(value: string) { font = value; },
    letterSpacing: '0px',
    measureText: (text: string) => ({
      width: [...text].length * px() * 0.5,
      fontBoundingBoxAscent: px() * 0.8, fontBoundingBoxDescent: px() * 0.2,
      actualBoundingBoxAscent: px() * 0.8, actualBoundingBoxDescent: px() * 0.2,
    } as TextMetrics),
  } as unknown as CanvasRenderingContext2D;
}

function paragraph(lines: number, pPr: string): string {
  const text = Array.from({ length: lines }, () => '<w:t>x</w:t>').join('<w:br/>');
  return `<w:p><w:pPr>${pPr}<w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="exact"/></w:pPr><w:r>${text}</w:r></w:p>`;
}

/** Lines on each page; `styles` undefined writes no styles part. */
function linesPerPage(styles: string | undefined, pPr = ''): number[] {
  const type = 'application/vnd.openxmlformats-officedocument.wordprocessingml';
  const parts = new Map([
    ['[Content_Types].xml', xml(`<Types xmlns="${PKG}/content-types">`
      + '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
      + '<Default Extension="xml" ContentType="application/xml"/>'
      + `<Override PartName="/word/document.xml" ContentType="${type}.document.main+xml"/>`
      + (styles === undefined ? '' : `<Override PartName="/word/styles.xml" ContentType="${type}.styles+xml"/>`)
      + '</Types>')],
    ['_rels/.rels', xml(`<Relationships xmlns="${PKG}/relationships"><Relationship Id="rId1" Type="${OFFICE}/officeDocument" Target="word/document.xml"/></Relationships>`)],
    ['word/document.xml', xml(`<w:document xmlns:w="${W}"><w:body>${paragraph(9, pPr)}${paragraph(4, pPr)}`
      + '<w:sectPr><w:pgSz w:w="4000" w:h="3900"/><w:pgMar w:top="720" w:right="720" w:bottom="720" w:left="720" w:header="200" w:footer="200" w:gutter="0"/></w:sectPr>'
      + '</w:body></w:document>')],
  ]);
  if (styles !== undefined) {
    parts.set('word/_rels/document.xml.rels', xml(`<Relationships xmlns="${PKG}/relationships"><Relationship Id="rId1" Type="${OFFICE}/styles" Target="styles.xml"/></Relationships>`));
    parts.set('word/styles.xml', xml(`<w:styles xmlns:w="${W}">${styles}</w:styles>`));
  }
  const archive = new DocxArchive(storeZip(parts));
  try {
    const model = normalizeInternalDocumentModel(
      JSON.parse(new TextDecoder().decode(archive.parse())),
    ).document;
    return layoutDocument(model, createLayoutServices(model, { measureContext: measureContext() }), { currentDateMs: 0 }).pages.map((page) =>
      page.layers.body.reduce((sum, node) => sum + (node.kind === 'paragraph' ? node.lines.length : 0), 0));
  } finally {
    archive.free();
  }
}

const NORMAL = '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>';
const OWN = '<w:style w:type="paragraph" w:styleId="Own"><w:name w:val="Own"/></w:style>';
const DEFAULT_ON = '<w:docDefaults><w:pPrDefault><w:pPr><w:widowControl/></w:pPr></w:pPrDefault></w:docDefaults>';

describe('WORD_UNSTYLED_PARAGRAPH_WIDOW_CONTROL', () => {
  beforeAll(async () => {
    await init({ module_or_path: await readFile(new URL('./wasm/docx_parser_bg.wasm', import.meta.url)) });
  });

  it.each([
    ['no styles part', undefined, ''],
    ['an empty styles part', '', ''],
    ['widow control in the document defaults', DEFAULT_ON, ''],
    ['a style the paragraph does not use', OWN, ''],
    ['widow control off in the paragraph', NORMAL, '<w:widowControl w:val="0"/>'],
  ])('leaves a single line on the page with %s', (_, styles, pPr) => {
    expect(linesPerPage(styles, pPr)).toEqual([10, 3]);
  });

  it.each([
    ['a default paragraph style', NORMAL, ''],
    ['a style named by the paragraph', OWN, '<w:pStyle w:val="Own"/>'],
    ['widow control in the paragraph', undefined, '<w:widowControl/>'],
  ])('moves the single line with %s', (_, styles, pPr) => {
    expect(linesPerPage(styles, pPr)).toEqual([9, 4]);
  });
});
