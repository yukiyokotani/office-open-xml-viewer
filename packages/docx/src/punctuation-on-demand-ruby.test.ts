import { readFile } from 'node:fs/promises';
import { beforeAll, describe, expect, it } from 'vitest';
import init, { DocxArchive } from './wasm/docx_parser.js';
import { storeZip } from './conformance/generate.js';
import { renderDocumentToCanvas } from './renderer.js';
import { makeRecordingCanvas } from './test-support/recording-canvas.test-support.js';
import type { DocxDocumentModel } from './types.js';

// WORD_MODE15_JUSTIFIED_PUNCTUATION_ON_DEMAND: a ruby cell keeps the width
// of its guide, so its base lends nothing to an overflowing line.

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const O = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

beforeAll(async () => {
  await init({ module_or_path: await readFile(new URL('./wasm/docx_parser_bg.wasm', import.meta.url)) });
});

function parsed(body: string, widthTw: number): DocxDocumentModel {
  const files = new Map<string, string>([
    ['word/document.xml', `<w:document xmlns:w="${W}" xmlns:r="${O}"><w:body>${body}<w:sectPr><w:pgSz w:w="${widthTw}" w:h="4000"/><w:pgMar w:top="0" w:right="0" w:bottom="0" w:left="0" w:header="0" w:footer="0" w:gutter="0"/></w:sectPr></w:body></w:document>`],
    ['word/styles.xml', `<w:styles xmlns:w="${W}"><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="NotInMetrics" w:hAnsi="NotInMetrics" w:eastAsia="NotInMetrics"/><w:kern w:val="0"/><w:sz w:val="40"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:before="0" w:after="0"/></w:pPr></w:pPrDefault></w:docDefaults></w:styles>`],
    ['word/settings.xml', `<w:settings xmlns:w="${W}"><w:characterSpacingControl w:val="compressPunctuation"/><w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat></w:settings>`],
    ['word/_rels/document.xml.rels', `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="styles" Type="${O}/styles" Target="styles.xml"/><Relationship Id="settings" Type="${O}/settings" Target="settings.xml"/></Relationships>`],
    ['_rels/.rels', `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="doc" Type="${O}/officeDocument" Target="word/document.xml"/></Relationships>`],
    ['[Content_Types].xml', `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/><Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/></Types>`],
  ]);
  const archive = new DocxArchive(storeZip(new Map([...files].map(([name, xml]) => [name, new TextEncoder().encode(xml)]))));
  try { return JSON.parse(new TextDecoder().decode(archive.parse())) as DocxDocumentModel; }
  finally { archive.free(); }
}

const ruby = (base: string, guide: string) => `<w:r><w:ruby><w:rubyPr><w:rubyAlign w:val="center"/><w:hps w:val="20"/><w:hpsRaise w:val="40"/><w:hpsBaseText w:val="40"/><w:lid w:val="ja-JP"/></w:rubyPr><w:rt><w:r><w:rPr><w:sz w:val="20"/></w:rPr><w:t>${guide}</w:t></w:r></w:rt><w:rubyBase><w:r><w:t>${base}</w:t></w:r></w:rubyBase></w:ruby></w:r>`;

describe('ruby cells and on-demand punctuation compression', () => {
  it('lends no capacity from a ruby base whose cell its guide widens', async () => {
    // 甲、 under a 50 pt guide, 乙 under a 20 pt guide, then 丁, in 85 pt:
    // shortening the first cell would overlap the guides, so 丁 wraps.
    const doc = parsed(`<w:p><w:pPr><w:jc w:val="both"/></w:pPr>${ruby('甲、', 'あいうえお')}${ruby('乙', 'かき')}<w:r><w:t>丁</w:t></w:r></w:p>`, 1700);
    const { canvas, fills } = makeRecordingCanvas();
    await renderDocumentToCanvas(doc, canvas, 0, { dpr: 1, width: 85 });

    const at = (text: string) => fills.find((fill) => fill.text.includes(text))!;
    const first = at('あ');
    const second = at('か');
    expect(second.x + second.translateX).toBeGreaterThanOrEqual(first.x + first.translateX + 50 - 1e-6);
    expect(at('丁').y + at('丁').translateY).toBeGreaterThan(at('甲').y + at('甲').translateY);
  });
});
