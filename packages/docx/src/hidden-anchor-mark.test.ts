import { readFile } from 'node:fs/promises';
import { beforeAll, describe, expect, it } from 'vitest';
import init, { DocxArchive } from './wasm/docx_parser.js';
import { storeZip } from './conformance/generate.js';
import { measureContext } from './test-support/tab-fitting.test-support.js';
import { normalizeInternalDocumentModel } from './parser-model.js';
import { layoutDocument } from './document-layout.js';
import { createLayoutServices } from './layout-runtime.js';
import { textRunsForPage } from './text-run-projection.js';

beforeAll(async () => {
  await init({ module_or_path: await readFile(new URL('./wasm/docx_parser_bg.wasm', import.meta.url)) });
});

const NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
  + 'xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office"';
const PKG = 'http://schemas.openxmlformats.org/package/2006/relationships';
const encode = (text: string) => new TextEncoder().encode(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>${text}`);

const NUMBERING = `<w:numbering ${NS}><w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/>`
  + '<w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr></w:lvl>'
  + '</w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>';
const WP = 'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" '
  + 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
  + 'xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" '
  + 'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';

/** What a page shows after a vanished mark (with paragraph properties
 * `properties`) holding `content`: the top of the following text, every
 * text piece painted, the paragraph decoration painted and the drawings. */
function observe(content: string, properties = '', inCell = false, vanish = true) {
  return observeParagraphs(`<w:p><w:pPr>${properties}${vanish ? '<w:rPr><w:vanish/></w:rPr>' : ''}</w:pPr>${content}</w:p><w:p><w:r><w:t>After</w:t></w:r></w:p>`, inCell);
}

/** The layout of the given body paragraphs, in one table cell when `inCell`,
 * on a page `pageHeightTwips` tall with 72 pt top and bottom margins. */
function layoutParagraphs(paragraphs: string, inCell = false, pageHeightTwips = 15840, columns = 1) {
  const body = inCell
    ? '<w:tbl><w:tblPr><w:tblW w:w="4000" w:type="dxa"/><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid>'
      + `<w:tr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${paragraphs}</w:tc></w:tr></w:tbl><w:p/>`
    : paragraphs;
  const bytes = storeZip(new Map([
    ['[Content_Types].xml', encode('<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
      + '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
      + '<Default Extension="xml" ContentType="application/xml"/>'
      + '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
      + '<Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/></Types>')],
    ['_rels/.rels', encode(`<Relationships xmlns="${PKG}"><Relationship Id="rId1" `
      + 'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>')],
    ['word/_rels/document.xml.rels', encode(`<Relationships xmlns="${PKG}"><Relationship Id="rIdN" `
      + 'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/>'
      + '<Relationship Id="rIdL" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" '
      + 'Target="https://example.invalid/picture.png" TargetMode="External"/></Relationships>')],
    ['word/numbering.xml', encode(NUMBERING)],
    ['word/document.xml', encode(`<w:document ${NS} ${WP}><w:body>${body}<w:sectPr><w:pgSz w:w="12240" w:h="${pageHeightTwips}"/>`
      + '<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="0" w:footer="0" w:gutter="0"/>'
      + `<w:cols w:num="${columns}"/></w:sectPr></w:body></w:document>`)],
  ]));
  const archive = new DocxArchive(bytes);
  let parsed;
  try {
    parsed = normalizeInternalDocumentModel(JSON.parse(new TextDecoder().decode(archive.parse())));
  } finally { archive.free(); }
  const model = parsed.document;
  return layoutDocument(model, createLayoutServices(model, { measureContext: measureContext(5) }), { currentDateMs: 0 });
}

/** {@link observe} over the given body paragraphs, the last of them `After`. */
function observeParagraphs(paragraphs: string, inCell = false) {
  const layout = layoutParagraphs(paragraphs, inCell);
  // Every paragraph node of the page with what it paints of its own.
  const painted: string[] = [];
  const seen = new Set<unknown>();
  const visit = (node: unknown): void => {
    if (!node || typeof node !== 'object' || seen.has(node)) return;
    seen.add(node);
    if (Array.isArray(node)) { node.forEach(visit); return; }
    const record = node as Record<string, unknown>;
    if (record.kind === 'paragraph' && Array.isArray(record.lines)) {
      for (const line of record.lines as { placements: { kind: string; text?: string; leader?: string }[] }[]) {
        for (const placement of line.placements) {
          if (placement.kind === 'text') painted.push(`text:${placement.text}`);
          else if (placement.kind === 'resource') painted.push('resource');
          else if (placement.kind === 'tab' && placement.leader && placement.leader !== 'none') painted.push('leader');
        }
        if ((line as { barTabRules?: unknown[] }).barTabRules?.length) painted.push('bar-tab');
      }
      if ((record.borders as unknown[] | undefined)?.length) painted.push('border');
      if (record.shading) painted.push('shading');
      if (record.lineNumbers) painted.push('line-number');
    }
    for (const [key, entry] of Object.entries(record)) if (key !== 'paintOrder') visit(entry);
  };
  visit(layout.pages[0]);
  const after = textRunsForPage(layout, 0, { scale: 1 }).find((run) => run.text === 'After')!;
  return {
    top: after.y,
    left: after.x,
    painted,
    drawings: layout.pages.flatMap((page) => page.layers.paintOrder.filter((entry) => entry.kind === 'drawing')).length,
  };
}

const VML_RECT = '<w:r><w:pict><v:rect style="position:absolute;margin-left:100pt;margin-top:300pt;width:20pt;height:20pt;'
  + 'mso-position-horizontal-relative:page;mso-position-vertical-relative:page" fillcolor="red" stroked="f"/></w:pict></w:r>';

describe('a vanished paragraph mark that anchors only a floating VML shape', () => {
  it('joins the next paragraph as the empty vanished mark does, and still paints the shape', () => {
    const empty = observe('');
    const anchored = observe(VML_RECT);
    expect(anchored.top).toBe(empty.top);
    expect(anchored.drawings).toBe(empty.drawings + 1);
  });

  it.each([['the body', false], ['a table cell', true]])('paints no list marker, border, shading or line number of its own in %s', (_where, inCell) => {
    const decoration = '<w:pBdr><w:top w:val="single" w:sz="8" w:space="1" w:color="FF0000"/></w:pBdr>'
      + '<w:shd w:val="clear" w:fill="FFFF00"/><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>';
    const empty = observe('', decoration, inCell);
    const anchored = observe(VML_RECT, decoration, inCell);
    expect(empty.painted).toEqual(['text:After']);
    expect(anchored.painted).toEqual(empty.painted);
    expect(anchored.top).toBe(empty.top);
    expect(anchored.drawings).toBe(empty.drawings + 1);
  });
});

describe('a vanished framed paragraph mark that anchors only a floating VML shape', () => {
  it('paints no list marker, border or shading of its own, and still paints the shape', () => {
    const decoration = '<w:framePr w:w="2000" w:h="400" w:hAnchor="page" w:vAnchor="page" w:x="1440" w:y="7200"/>'
      + '<w:pBdr><w:top w:val="single" w:sz="8" w:space="1" w:color="FF0000"/></w:pBdr>'
      + '<w:shd w:val="clear" w:fill="FFFF00"/><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>';
    const empty = observe('', decoration);
    const anchored = observe(VML_RECT, decoration);
    expect(empty.painted).toEqual(['text:After']);
    expect(anchored.painted).toEqual(empty.painted);
    expect(anchored.drawings).toBe(empty.drawings + 1);
  });
});

describe('a vanished float-only mark in a text frame other paragraphs share', () => {
  it('keeps the shared frame and its wrap', () => {
    const frame = '<w:framePr w:w="2000" w:hAnchor="margin" w:vAnchor="margin" w:x="0" w:y="-200" w:wrap="around"/>';
    const after = '<w:p><w:r><w:t>After</w:t></w:r></w:p>';
    const member = `<w:p><w:pPr>${frame}</w:pPr><w:r><w:t>Framed text</w:t></w:r></w:p>`;
    const visible = observeParagraphs(`<w:p><w:pPr>${frame}</w:pPr></w:p>${member}${after}`);
    const anchored = observeParagraphs(`<w:p><w:pPr>${frame}<w:rPr><w:vanish/></w:rPr></w:pPr>${VML_RECT}</w:p>${member}${after}`);
    // The following text wraps beside the frame, as with a visible mark.
    expect(anchored.left).toBe(visible.left);
    expect(anchored.left).toBeGreaterThan(100);
    expect(anchored.drawings).toBe(visible.drawings + 1);
  });
});

describe('a paragraph that holds only a floating shape and has a bar tab stop', () => {
  const barTab = '<w:tabs><w:tab w:val="bar" w:pos="2880"/></w:tabs>';
  it.each([['a vanished', true], ['an ordinary', false]])('paints no bar-tab rule with %s mark, as its empty paragraph', (_kind, vanish) => {
    const empty = observe('', barTab, false, vanish);
    const anchored = observe(VML_RECT, barTab, false, vanish);
    expect(empty.painted).toEqual(['text:After']);
    expect(anchored.painted).toEqual(empty.painted);
    expect(anchored.top).toBe(empty.top);
  });
});

describe('a vanished paragraph mark that anchors only a floating picture whose image is unavailable', () => {
  it.each([['the body', false], ['a table cell', true]])('joins the next paragraph as the empty vanished mark does in %s', (_where, inCell) => {
    const linked = '<w:r><w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="1" '
      + 'behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/>'
      + '<wp:positionH relativeFrom="page"><wp:posOffset>1270000</wp:posOffset></wp:positionH>'
      + '<wp:positionV relativeFrom="page"><wp:posOffset>3810000</wp:posOffset></wp:positionV>'
      + '<wp:extent cx="254000" cy="254000"/><wp:wrapNone/><wp:docPr id="1" name="Linked"/>'
      + '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic>'
      + '<pic:nvPicPr><pic:cNvPr id="1" name="Linked"/><pic:cNvPicPr/></pic:nvPicPr>'
      + '<pic:blipFill><a:blip r:link="rIdL"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>'
      + '<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="254000" cy="254000"/></a:xfrm>'
      + '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic>'
      + '</wp:anchor></w:drawing></w:r>';
    const empty = observe('', '', inCell);
    const anchored = observe(linked, '', inCell);
    expect(anchored.top).toBe(empty.top);
    expect(anchored.painted).toEqual(empty.painted);
  });
});

describe('a vanished float-only mark at a page boundary', () => {
  it.each([
    { host: 'cell', relative: 'page' },
    { host: 'body', relative: 'page' },
    { host: 'body', relative: 'text' },
  ])('moves its $relative-relative drawing with the following $host paragraph', ({ host, relative }) => {
    const rect = VML_RECT.replace('margin-top:300pt', 'margin-top:80pt')
      .replace('vertical-relative:page', `vertical-relative:${relative}`);
    const layout = layoutParagraphs(
      '<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="840" w:lineRule="exact"/></w:pPr><w:r><w:t>First</w:t></w:r></w:p>'
      + `<w:p><w:pPr><w:spacing w:before="0" w:after="0"/><w:rPr><w:vanish/></w:rPr></w:pPr>${rect}</w:p>`
      + '<w:p><w:pPr><w:spacing w:before="0" w:after="0"/></w:pPr><w:r><w:t>After</w:t></w:r></w:p>',
      host === 'cell',
      3800,
    );
    const pageOf = (text: string) => layout.pages.findIndex((_page, index) => (
      textRunsForPage(layout, index, { scale: 1 }).some((run) => run.text === text)
    ));
    const drawingsOn = layout.pages.map((page) => page.layers.paintOrder.filter((entry) => entry.kind === 'drawing').length);
    expect(pageOf('First')).toBe(0);
    expect(pageOf('After')).toBe(1);
    expect(drawingsOn.slice(0, 2)).toEqual([0, 1]);
    if (host === 'body') {
      const drawing = layout.pages[1]!.layers.paintOrder.find((entry) => entry.kind === 'drawing');
      expect(drawing?.node.inkBounds.yPt).toBe(relative === 'page' ? 80 : 72 + 80);
    }
  });
});

describe('a vanished body mark with a drawing before an authored break', () => {
  it.each([
    { type: 'column', columns: 2, afterPage: 0, afterX: 324 },
    { type: 'column', columns: 1, afterPage: 1, afterX: 72 },
    { type: 'page', columns: 1, afterPage: 1, afterX: 72 },
  ])('keeps the drawing before the $type break with $columns column(s)', ({ type, columns, afterPage, afterX }) => {
    const rect = '<w:r><w:pict><v:rect style="position:absolute;margin-left:300pt;margin-top:0pt;width:20pt;height:20pt;'
      + 'mso-position-horizontal-relative:text;mso-position-vertical-relative:text" fillcolor="red" stroked="f"/></w:pict></w:r>';
    const hiddenMark = '<w:pPr><w:rPr><w:vanish/></w:rPr></w:pPr>';
    const breakRun = `<w:r><w:br w:type="${type}"/></w:r>`;
    // A consumed empty mark keeps the drawing pending until the page break,
    // bypassing the existing placement for a shape directly before a hard page break.
    const anchorAndBreak = type === 'page'
      ? `<w:p>${hiddenMark}${rect}</w:p><w:p>${hiddenMark}</w:p><w:p>${breakRun}</w:p>`
      : `<w:p>${hiddenMark}${rect}${breakRun}</w:p>`;
    const layout = layoutParagraphs(
      '<w:p><w:r><w:t>First</w:t></w:r></w:p>'
      + anchorAndBreak
      + '<w:p><w:r><w:t>After</w:t></w:r></w:p>', false, 15840, columns,
    );
    expect(layout.pages).toHaveLength(afterPage + 1);
    expect(textRunsForPage(layout, afterPage, { scale: 1 }).find((run) => run.text === 'After')?.x).toBe(afterX);
    expect(layout.pages.flatMap((page, pageIndex) => page.layers.paintOrder
      .filter((entry) => entry.kind === 'drawing')
      .map(({ node }) => ({ pageIndex, x: node.inkBounds.xPt })))).toEqual([{ pageIndex: 0, x: 372 }]);
  });
});

describe('a vanished body mark before a keep-with-next paragraph', () => {
  it.each([1, 2])('moves both marks to the admitted region with %i column(s)', (columns) => {
    const paragraph = (text: string, lineTwips: number, keep = '') =>
      `<w:p><w:pPr>${keep}<w:spacing w:before="0" w:after="0" w:line="${lineTwips}" w:lineRule="exact"/></w:pPr><w:r><w:t>${text}</w:t></w:r></w:p>`;
    const rect = VML_RECT.replace('margin-top:300pt', 'margin-top:80pt')
      .replace('vertical-relative:page', 'vertical-relative:text');
    const mark = `<w:p><w:pPr><w:rPr><w:vanish/></w:rPr></w:pPr>${rect}</w:p>`;
    // 26 pt remain after First. After fits alone, but the 30 pt keep set moves.
    const layout = layoutParagraphs(paragraph('First', 400) + mark + mark
      + paragraph('After', 300, '<w:keepNext/>') + paragraph('Last', 300), false, 3800, columns);
    const entries = layout.pages.flatMap((page) => page.layers.paintOrder);
    const regionOf = (text: string) => entries.find((entry) => entry.kind === 'node'
      && entry.node.kind === 'paragraph' && entry.node.lines.some((line) =>
        line.placements.some((placement) => placement.kind === 'text' && placement.text === text)))?.flowDomainId;
    const destination = regionOf('After');
    expect(destination).toBeDefined();
    expect(destination).not.toBe(regionOf('First'));
    expect(regionOf('Last')).toBe(destination);
    expect(layout.pages).toHaveLength(columns === 1 ? 2 : 1);
    expect(entries.filter((entry) => entry.kind === 'drawing').map((drawing) => drawing.flowDomainId))
      .toEqual([destination, destination]);
  });
});
