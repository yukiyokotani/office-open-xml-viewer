// OpenDocument text through the Node DOCX session: the claimed package is
// read into the DOCX model; only encrypted, corrupt or oversized input is
// rejected, with a typed reason.
import { describe, expect, it } from 'vitest';
import { OoxmlError } from '@silurus/ooxml-core';
import { buildOdtFixture } from '../odt-fixture.js';
import { testOdtSource } from '../test-sources.js';
import { materializeDocxDocument, openDocxDocument } from './node-facade.js';
import type { NodeCanvasFactory } from '../../../node/src/render.ts';
import { loadSkiaForTests } from '../../../node/src/test-imports.ts';
import { readPdf } from '../../../node/src/test-pdf-reader.ts';

const skia = await loadSkiaForTests();

type Run = { type: string; text?: string; fontSize?: number; bold?: boolean; fontFamily?: string };
type Paragraph = { type: string; runs: Run[]; spaceBefore: number; spaceAfter: number; lineSpacing?: { value: number; rule: string } };
type Model = { section: { pageWidth: number; marginLeft: number }; body: Paragraph[] };

const open = async (bytes: Uint8Array) =>
  (await materializeDocxDocument(bytes, { odt: testOdtSource() })) as unknown as Model;

describe('ODT through the DOCX Node session', () => {
  it.skipIf(!skia)('lists the headings with the pages of the session and writes them as a PDF file', async () => {
    const { Canvas, loadImage } = skia!;
    const factory: NodeCanvasFactory = {
      createCanvas: (w, h) => new Canvas(w, h) as unknown as ReturnType<NodeCanvasFactory['createCanvas']>,
      loadImage: (async (data: Uint8Array) => loadImage(Buffer.from(data))) as unknown as NodeCanvasFactory['loadImage'],
    };
    const session = await openDocxDocument(buildOdtFixture({
      automaticStyles: '<style:style style:name="P" style:family="paragraph"><style:paragraph-properties fo:break-before="page"/></style:style>',
      body: '<text:h text:outline-level="1">First</text:h><text:p>text</text:p>'
        + '<text:h text:style-name="P" text:outline-level="3">Second</text:h>',
    }), { odt: testOdtSource(), factory });
    expect((await session.getOutline()).map(({ level, text, pageIndex }) => [level, text, pageIndex]))
      .toEqual([[1, 'First', 0], [3, 'Second', 1]]);
    const pdf = readPdf(await session.toPdf());
    expect(pdf.map((page) => page.text)).toEqual(['Firsttext', 'Second']);
    const { widthPt, heightPt } = session.pageSize(0);
    expect(pdf[0]!.box[2]).toBeCloseTo(widthPt, 3);
    expect(pdf[0]!.box[3]! - pdf[0]!.box[1]!).toBeCloseTo(heightPt, 3);
    await session.close();
    await expect(session.getOutline()).rejects.toThrow('closed');
  });

  it('maps paragraphs, spans, collapsed white space and page geometry', async () => {
    const model = await open(buildOdtFixture({
      styles: '<style:style style:name="Body" style:family="paragraph"><style:paragraph-properties fo:margin-top="6pt" fo:margin-bottom="10pt"/></style:style>'
        + '<style:style style:name="Tall" style:family="paragraph"><style:paragraph-properties fo:margin-top="6pt" fo:margin-bottom="10pt"/></style:style>',
      automaticStyles: '<style:style style:name="T1" style:family="text"><style:text-properties fo:font-weight="bold" fo:font-size="14pt"/></style:style>',
      body: '<text:p text:style-name="Body">  Hello\n   <text:span text:style-name="T1">bold</text:span><text:s text:c="2"/>end  </text:p>'
        + '<text:p text:style-name="Tall">second</text:p>',
    }));
    expect(model.section.pageWidth).toBeCloseTo(595.28, 1);
    expect(model.section.marginLeft).toBeCloseTo(56.69, 1);
    const [first, second] = model.body;
    expect(first?.runs.map(r => r.text)).toEqual(['Hello ', 'bold', '  end']);
    expect(first?.runs[1]).toMatchObject({ bold: true, fontSize: 14, fontFamily: 'Liberation Serif' });
    // Adjacent margins add (10 + 6) and are carried by the next paragraph.
    expect(first).toMatchObject({ spaceBefore: 6, spaceAfter: 0 });
    expect(second).toMatchObject({ spaceBefore: 16, spaceAfter: 0 });
  });

  it('renders lists and headers and rejects only encrypted input', async () => {
    const list = await open(buildOdtFixture({
      styles: '<text:list-style style:name="L"><text:list-level-style-bullet text:level="1" text:bullet-char="•"/></text:list-style>',
      body: '<text:list text:style-name="L"><text:list-item><text:p>item</text:p></text:list-item></text:list>',
    }));
    expect(list.body[0]?.runs.map(r => r.text)).toEqual(['•', 'item']);
    const header = await open(buildOdtFixture({ body: '<text:p>x</text:p>', masterContent: '<style:header><text:p>h</text:p></style:header>' }));
    expect(header.body[0]?.runs[0]?.text).toBe('x');
    const encrypted = buildOdtFixture({
      body: '<text:p>x</text:p>',
      manifestExtra: '<manifest:file-entry manifest:full-path="content.xml" manifest:media-type="text/xml"><manifest:encryption-data/></manifest:file-entry>',
    });
    await expect(open(encrypted)).rejects.toBeInstanceOf(OoxmlError);
    await expect(open(encrypted)).rejects.toMatchObject({ code: 'unsupported-encryption' });
  });

  it('passes caller-removed ZIP limits through as removed, not as the standard limit', async () => {
    // One entry above the standard 4,096-entry limit.
    const extraFiles = Array.from({ length: 4093 }, (_, i) => [`extra/${i}.txt`, ''] as const);
    const bytes = buildOdtFixture({ body: '<text:p>x</text:p>', extraFiles });
    await expect(open(bytes)).rejects.toMatchObject({ code: 'ooxml-resource-limit' });
    const model = (await materializeDocxDocument(bytes, {
      odt: testOdtSource(),
      resourceLimits: { maxArchiveEntries: null },
    })) as unknown as Model;
    expect(model.body[0]?.runs[0]?.text).toBe('x');
  });
});
