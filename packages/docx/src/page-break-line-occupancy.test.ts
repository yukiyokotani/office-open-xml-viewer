import { readFileSync } from 'node:fs';
import { storedZip } from '@silurus/ooxml-core/testing';
import { beforeAll, describe, expect, it } from 'vitest';
import { layoutDocument } from './document-layout.js';
import { createLayoutServices, nativeRouteLineRequests } from './layout-runtime.js';
import { normalizeInternalDocumentModel, normalizeOwnedInternalDocumentModel } from './parser-model.js';
import { docxRenderedFontFamilies, docxRenderedTextUsages } from './document-content.js';
import { docxFontDemandCandidates, docxFontFamilyPlan } from './font-demand-plan.js';
import { docxFontDemandScalars } from './font-source-load.js';
import { initSync, parse_docx } from './wasm/docx_parser.js';

// WORD_PAGE_BREAK_LINE_OCCUPANCY: a paragraph holding only a page break
// (w:br w:type="page", §17.3.3.1) shares a line with its own paragraph mark,
// and that line needs room like any line. Each case is one class of the
// #2505 Windows Word controls (rounds 8-12: a 200 x 140 pt page with a 100 pt
// band of exact 10 pt lines); the expected pages are Word's. The measure
// context gives an 8 pt font a natural line of 8 pt.

const w = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const rel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

beforeAll(() => {
  initSync({ module: readFileSync(new URL('./wasm/docx_parser_bg.wasm', import.meta.url)) });
});

const para = (text: string, pPr = '') => `<w:p>${pPr ? `<w:pPr>${pPr}</w:pPr>` : ''}<w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
const lines = (prefix: string, count: number) => Array.from({ length: count }, (_, i) => para(`${prefix}${String(i + 1).padStart(2, '0')}`)).join('');
const breakPara = (pPr = '', rPr = '') => `<w:p>${pPr ? `<w:pPr>${pPr}</w:pPr>` : ''}<w:r>${rPr ? `<w:rPr>${rPr}</w:rPr>` : ''}<w:br w:type="page"/></w:r></w:p>`;
const BREAK = breakPara();
const wp = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing';
const a = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const pic = 'http://schemas.openxmlformats.org/drawingml/2006/picture';
const v = 'urn:schemas-microsoft-com:vml';
const w10 = 'urn:schemas-microsoft-com:office:word';
const REVISION = 'w:id="9" w:author="a" w:date="2026-01-01T00:00:00Z"';
/** A footnote holding a deleted page-positioned VML rect: the markup view
 * shows it, carried by the body's last laid-out paragraph. */
const DELETED_RECT_NOTE = `<w:footnote w:id="1"><w:p><w:del ${REVISION}><w:r><w:pict><v:rect style="position:absolute;`
  + 'margin-left:20pt;margin-top:20pt;width:40pt;height:20pt;mso-position-horizontal-relative:page;mso-position-vertical-relative:page" '
  + 'fillcolor="black" stroked="f"><w10:wrap type="none"/></v:rect></w:pict></w:r></w:del><w:r><w:t>N</w:t></w:r></w:p></w:footnote>';
const NOTE_REF = '<w:r><w:footnoteReference w:id="1"/></w:r>';
/** An in-flow table whose one row has no cells. */
const CELLLESS_TABLE = '<w:tbl><w:tblPr><w:tblW w:w="3200" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="3200"/></w:tblGrid><w:tr/></w:tbl>';
const PNG = Uint8Array.from(atob('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAIAAACQd1PeAAAADElEQVR4nGP4z8AAAAMBAQDJ/pLvAAAAAElFTkSuQmCC'), (c) => c.charCodeAt(0));
const graphic = (cx: number, cy: number) => `<wp:docPr id="1" name="p"/><a:graphic><a:graphicData uri="${pic}"><pic:pic>`
  + '<pic:nvPicPr><pic:cNvPr id="1" name="a.png"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="img"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>'
  + `<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic>`;
/** A paragraph holding only an inline 8 x 8 pt picture. */
const IMAGE_ONLY = `<w:p><w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="101600" cy="101600"/>${graphic(101600, 101600)}</wp:inline></w:drawing></w:r></w:p>`;
/** A text paragraph with a page-relative wrapNone picture. */
const TEXT_WITH_FLOAT = (text: string) => '<w:p><w:r><w:t>' + text + '</w:t></w:r><w:r><w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="1" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">'
  + '<wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="page"><wp:posOffset>1270000</wp:posOffset></wp:positionH><wp:positionV relativeFrom="page"><wp:posOffset>254000</wp:posOffset></wp:positionV>'
  + `<wp:extent cx="254000" cy="254000"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:wrapNone/>${graphic(254000, 254000)}</wp:anchor></w:drawing></w:r></w:p>`;
/** A table positioned relative to the text with offsets (§17.4.57). */
const FLOATING_TABLE = (text: string) => '<w:tbl><w:tblPr><w:tblpPr w:vertAnchor="text" w:horzAnchor="text" w:tblpX="200" w:tblpY="200"/><w:tblW w:w="1600" w:type="dxa"/></w:tblPr>'
  + `<w:tblGrid><w:gridCol w:w="1600"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="1600" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:tc></w:tr></w:tbl>`;
/** A page-anchored framed paragraph (§17.3.1.11). */
const FRAME = (text: string) => '<w:p><w:pPr><w:framePr w:w="1000" w:h="200" w:hRule="exact" w:hAnchor="page" w:vAnchor="page" w:x="2400" w:y="400"/></w:pPr>'
  + `<w:r><w:t>${text}</w:t></w:r></w:p>`;
/** Eight lines and an exact 8 pt paragraph: 12 pt of the band left. */
const room12 = `${lines('L', 8)}${para('P8', '<w:spacing w:line="160" w:lineRule="exact"/>')}`;
const AUTO = (line: number) => `<w:spacing w:line="${line}" w:lineRule="auto"/>`;
const sz = (halfPoints: number) => `<w:sz w:val="${halfPoints}"/><w:szCs w:val="${halfPoints}"/>`;
const sectPr = (extra = '') => `<w:sectPr><w:pgSz w:w="4000" w:h="2800"/>
  <w:pgMar w:top="400" w:right="400" w:bottom="400" w:left="400" w:header="0" w:footer="0" w:gutter="0"/>${extra}</w:sectPr>`;

type Options = Readonly<{
  mode?: 12 | 14 | 15;
  splitMark?: boolean;
  fixedSpacing?: boolean;
  /** Extra children of the final sectPr (columns, document grid). */
  section?: string;
  styles?: string;
  /** A header part `header1.xml` (relationship id `hdr`) with this body. */
  header?: string;
  /** Normalize through the destructive builder-owned path. */
  owned?: boolean;
  /** `body` already ends with its final sectPr. */
  ownSection?: boolean;
  /** Remove the parser's break-line facts, which leaves the earlier model. */
  withoutBreakLines?: boolean;
  /** Children of w:footnotes (separators are added). */
  footnotes?: string;
  /** Children of w:endnotes (separators are added). */
  endnotes?: string;
  /** Children of w:numbering; relationship `pic` names the test image. */
  numbering?: string;
  /** Lay out the markup view (tracked changes shown). */
  markup?: boolean;
  /** Extra attributes (namespaces, mc:Ignorable) of w:document. */
  rootAttributes?: string;
}>;

/** The wire without the parser-private break-line facts. */
const withoutBreakLineFacts = (value: unknown): unknown => {
  if (Array.isArray(value)) return value.map(withoutBreakLineFacts);
  if (value && typeof value === 'object') {
    return Object.fromEntries(Object.entries(value)
      .filter(([key]) => key !== '__breakLine' && key !== '__breakLineSplitMark' && key !== '__measuredText')
      .map(([key, entry]) => [key, withoutBreakLineFacts(entry)]));
  }
  return value;
};

function layout(body: string, options: Options = {}) {
  return textsOf(layoutPages(body, options));
}

/** Each page's body blocks as `texts@top` (pt), for geometry comparisons. */
function geometry(body: string, options: Options = {}) {
  return geometryOf(layoutPages(body, options));
}

/** Each page's geometry followed by the bookmarks that resolve to it and
 * the number of drawings its body paints. */
function geometryAndBookmarks(body: string, options: Options = {}) {
  const pages = layoutPages(body, options);
  const blocks = geometryOf(pages);
  return pages.map((page, index) => {
    let drawings = 0;
    JSON.stringify(page.layers.body, (key, value) => {
      if (key === 'drawings' && Array.isArray(value)) drawings += value.length;
      return value;
    });
    return `${blocks[index]} #${page.bookmarkStarts.map((start) => start.name).join(',')} ~${drawings}`;
  });
}

function geometryOf(pages: ReturnType<typeof layoutPages>) {
  return pages.map((page) => page.layers.body.map((block) => {
    const texts: string[] = [];
    JSON.stringify(block, (_key, value) => {
      if (value && typeof value === 'object' && value.kind === 'text' && typeof value.text === 'string') texts.push(value.text);
      return value;
    });
    return `${texts.join('')}@${Math.round(block.flowBounds.yPt * 100) / 100}`;
  }).join(' | '));
}

function layoutPages(body: string, options: Options = {}) {
  const document = documentFor(body, options);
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
  const services = createLayoutServices(document, { measureContext, allowFootnoteContinuation: true });
  return layoutDocument(document, services, {
    currentDateMs: 0, ...(options.markup ? { showTrackedChanges: true } : {}),
  }).pages;
}

function documentFor(body: string, {
  mode, splitMark = false, fixedSpacing = false, section = '', styles = '', header, owned = false, ownSection = false, withoutBreakLines = false,
  footnotes, endnotes, numbering, rootAttributes = '',
}: Options = {}) {
  const settings = mode !== undefined || splitMark || fixedSpacing;
  const bytes = storedZip([
    ['[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/></Types>'],
    ['word/media/a.png', PNG],
    ['word/_rels/document.xml.rels', `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
      <Relationship Id="styles" Type="${rel}/styles" Target="styles.xml"/>
      <Relationship Id="img" Type="${rel}/image" Target="media/a.png"/>
      ${settings ? `<Relationship Id="settings" Type="${rel}/settings" Target="settings.xml"/>` : ''}
      ${header !== undefined ? `<Relationship Id="hdr" Type="${rel}/header" Target="header1.xml"/>` : ''}
      ${footnotes !== undefined ? `<Relationship Id="fn" Type="${rel}/footnotes" Target="footnotes.xml"/>` : ''}
      ${endnotes !== undefined ? `<Relationship Id="en" Type="${rel}/endnotes" Target="endnotes.xml"/>` : ''}
      ${numbering !== undefined ? `<Relationship Id="num" Type="${rel}/numbering" Target="numbering.xml"/>` : ''}
    </Relationships>`],
    ...(endnotes !== undefined ? [['word/endnotes.xml', `<w:endnotes xmlns:w="${w}">
      <w:endnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:endnote>
      <w:endnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:endnote>
      ${endnotes}</w:endnotes>`] as [string, string]] : []),
    ...(numbering !== undefined ? [
      ['word/_rels/numbering.xml.rels', `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="pic" Type="${rel}/image" Target="media/a.png"/></Relationships>`],
      ['word/numbering.xml', `<w:numbering xmlns:w="${w}" xmlns:r="${rel}" xmlns:v="${v}" xmlns:o="urn:schemas-microsoft-com:office:office">${numbering}</w:numbering>`],
    ] as [string, string][] : []),
    ...(footnotes !== undefined ? [['word/footnotes.xml', `<w:footnotes xmlns:w="${w}" xmlns:v="${v}" xmlns:w10="${w10}">
      <w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote>
      <w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>
      ${footnotes}</w:footnotes>`] as [string, string]] : []),
    ...(header !== undefined ? [['word/header1.xml', `<w:hdr xmlns:w="${w}">${header}</w:hdr>`] as [string, string]] : []),
    ['word/document.xml', `<w:document xmlns:w="${w}" xmlns:r="${rel}" xmlns:wp="${wp}" xmlns:a="${a}" xmlns:pic="${pic}" ${rootAttributes}><w:body>${body}${ownSection ? '' : sectPr(section)}</w:body></w:document>`],
    ['word/styles.xml', `<w:styles xmlns:w="${w}"><w:docDefaults>
      <w:rPrDefault><w:rPr>${sz(16)}</w:rPr></w:rPrDefault>
      <w:pPrDefault><w:pPr><w:widowControl w:val="0"/><w:spacing w:before="0" w:after="0" w:line="200" w:lineRule="exact"/></w:pPr></w:pPrDefault>
    </w:docDefaults>${styles}</w:styles>`],
    ...(settings ? [['word/settings.xml', `<w:settings xmlns:w="${w}"><w:compat>
      ${splitMark ? '<w:splitPgBreakAndParaMark/>' : ''}
      ${fixedSpacing ? '<w:doNotUseHTMLParagraphAutoSpacing/>' : ''}
      ${mode !== undefined ? `<w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="${mode}"/>` : ''}
    </w:compat></w:settings>`] as [string, string]] : []),
  ]);
  const parsed = JSON.parse(new TextDecoder().decode(parse_docx(bytes)));
  const wire = withoutBreakLines ? withoutBreakLineFacts(parsed) as typeof parsed : parsed;
  return (owned ? normalizeOwnedInternalDocumentModel : normalizeInternalDocumentModel)(wire).document;
}

/** The texts laid out on each page, in order. */
function textsOf(pages: ReturnType<typeof layoutPages>) {
  return pages.map((page) => {
    const texts: string[] = [];
    JSON.stringify(page.layers.body, (_key, value) => {
      if (value && typeof value === 'object' && value.kind === 'text' && typeof value.text === 'string') texts.push(value.text);
      return value;
    });
    return texts.join(',');
  });
}
const range = (prefix: string, count: number) => Array.from({ length: count }, (_, i) => `${prefix}${String(i + 1).padStart(2, '0')}`).join(',');
const R12 = `${range('L', 8)},P8`;

describe.each([[15], [14], [12], [undefined]] as const)('compatibility mode %s', (mode) => {
  it('moves a break paragraph whose line a full page does not hold, leaving that page empty', () => {
    expect(layout(`${lines('L', 10)}${BREAK}${para('TEXT')}`, { mode })).toEqual([range('L', 10), '', 'TEXT']);
  });

  it('breaks where the flow is when its line fits', () => {
    expect(layout(`${lines('L', 9)}${BREAK}${para('TEXT')}`, { mode })).toEqual([range('L', 9), 'TEXT']);
  });

  it('keeps the break at the start of a page without content', () => {
    expect(layout(`${BREAK}${para('TEXT')}`, { mode })).toEqual(['', 'TEXT']);
  });
});

describe('the height of the break line (r10, r11, r12)', () => {
  it('takes an exact or atLeast height that does not fit', () => {
    for (const spacing of ['<w:spacing w:line="300" w:lineRule="exact"/>', '<w:spacing w:line="300" w:lineRule="atLeast"/>']) {
      expect(layout(`${room12}${breakPara(spacing)}${para('TEXT')}`, { mode: 15 })).toEqual([R12, '', 'TEXT']);
    }
  });

  it('takes the natural line where atLeast asks less', () => {
    expect(layout(`${room12}${breakPara('<w:spacing w:line="100" w:lineRule="atLeast"/>')}${para('TEXT')}`, { mode: 15 }))
      .toEqual([R12, 'TEXT']);
  });

  it('takes the single line of an auto multiple', () => {
    expect(layout(`${room12}${breakPara(AUTO(480))}${para('TEXT')}`, { mode: 15 })).toEqual([R12, 'TEXT']);
    expect(layout(`${lines('L', 10)}${breakPara(AUTO(480))}${para('TEXT')}`, { mode: 15 })).toEqual([range('L', 10), '', 'TEXT']);
  });

  it('sizes the line by the mark, from direct formatting or a style, not by the break run', () => {
    expect(layout(`${room12}${breakPara(`${AUTO(240)}<w:rPr>${sz(40)}</w:rPr>`)}${para('TEXT')}`, { mode: 15 }))
      .toEqual([R12, '', 'TEXT']);
    expect(layout(`${room12}${breakPara(AUTO(240), sz(40))}${para('TEXT')}`, { mode: 15 })).toEqual([R12, 'TEXT']);
    const style = `<w:style w:type="paragraph" w:styleId="BreakMark"><w:name w:val="Break Mark"/><w:pPr>${AUTO(240)}</w:pPr><w:rPr>${sz(40)}</w:rPr></w:style>`;
    expect(layout(`${room12}${breakPara('<w:pStyle w:val="BreakMark"/>')}${para('TEXT')}`, { mode: 15, styles: style }))
      .toEqual([R12, '', 'TEXT']);
  });

  it('needs no room for space before or after, or a border', () => {
    for (const pPr of [
      '<w:spacing w:before="120"/>',
      '<w:spacing w:after="160"/>',
      '<w:pBdr><w:bottom w:val="single" w:sz="24" w:space="4" w:color="000000"/></w:pBdr>',
    ]) {
      expect(layout(`${room12}${breakPara(pPr)}${para('TEXT')}`, { mode: 15 })).toEqual([R12, 'TEXT']);
    }
  });

  it('snaps an auto line to a document grid', () => {
    for (const type of ['lines', 'linesAndChars']) {
      expect(layout(`${room12}${breakPara(AUTO(240))}${para('TEXT')}`, {
        mode: 15, section: `<w:docGrid w:type="${type}" w:linePitch="360" w:charSpace="0"/>`,
      })).toEqual([R12, '', 'TEXT']);
    }
  });
});

const table = (text: string, heightTwips: number) => `<w:tbl><w:tblPr><w:tblW w:w="3200" w:type="dxa"/><w:tblLayout w:type="fixed"/>
  <w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="0" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/><w:right w:w="0" w:type="dxa"/></w:tblCellMar>
  </w:tblPr><w:tblGrid><w:gridCol w:w="3200"/></w:tblGrid><w:tr><w:trPr><w:trHeight w:val="${heightTwips}" w:hRule="exact"/></w:trPr>
  <w:tc><w:tcPr><w:tcW w:w="3200" w:type="dxa"/></w:tcPr>${para(text)}</w:tc></w:tr></w:tbl>`;

describe('the context of the break paragraph (r9, r10, r12)', () => {
  it('needs room after a table row as after text', () => {
    expect(layout(`${table('R1', 1900)}${BREAK}${para('TEXT')}`, { mode: 15 })).toEqual(['R1', '', 'TEXT']);
  });

  it('is unaffected by keepNext, widowControl or shading on the break paragraph', () => {
    for (const pPr of ['<w:keepNext/>', '<w:widowControl/>', '<w:shd w:val="clear" w:color="auto" w:fill="D9D9D9"/>']) {
      expect(layout(`${lines('L', 10)}${breakPara(pPr)}${para('TEXT')}`, { mode: 15 })).toEqual([range('L', 10), '', 'TEXT']);
    }
  });

  it('starts a page for pageBreakBefore, holds the line there, then breaks', () => {
    expect(layout(`${room12}${breakPara('<w:pageBreakBefore/>')}${para('TEXT')}`, { mode: 15 })).toEqual([R12, '', 'TEXT']);
  });

  it('moves the line before the section start that stands for its break', () => {
    const ending = `<w:p><w:pPr>${sectPr()}</w:pPr><w:r><w:br w:type="page"/></w:r></w:p>`;
    for (const mode of [15, undefined] as const) {
      expect(layout(`${lines('L', 10)}${ending}${para('TEXT')}`, { mode })).toEqual([range('L', 10), '', 'TEXT']);
      expect(layout(`${lines('L', 9)}${ending}${para('TEXT')}`, { mode })).toEqual([range('L', 9), 'TEXT']);
    }
  });

  it('keeps the earlier path in two columns', () => {
    // Word moves the line to the next column, and from the last column to
    // the next page (r12); multi-column regions are not applied (see the
    // paginator), so both breaks open the next page as before.
    const columns = '<w:cols w:num="2" w:space="0"/>';
    expect(layout(`${lines('L', 10)}${BREAK}${para('TEXT')}`, { mode: 15, section: columns })).toEqual([range('L', 10), 'TEXT']);
    expect(layout(`${lines('L', 20)}${BREAK}${para('TEXT')}`, { mode: 15, section: columns })).toEqual([range('L', 20), 'TEXT']);
  });
});

describe('a break without its mark on the line (r9, r10)', () => {
  it('takes no line where the mark is hidden or deleted', () => {
    for (const markRPr of ['<w:vanish/>', '<w:del w:id="1" w:author="a" w:date="2026-01-01T00:00:00Z"/>']) {
      expect(layout(`${lines('L', 10)}${breakPara(`<w:rPr>${markRPr}</w:rPr>`)}${para('TEXT')}`, { mode: 15 }))
        .toEqual([range('L', 10), 'TEXT']);
    }
  });

  it('takes no line where text follows the break in its paragraph', () => {
    expect(layout(`${lines('L', 10)}<w:p><w:r><w:br w:type="page"/><w:t>TEXT</w:t></w:r></w:p>`, { mode: 15 }))
      .toEqual([range('L', 10), 'TEXT']);
  });

  it('gives the mark a line of its own under splitPgBreakAndParaMark before mode 15 only', () => {
    // Before mode 15 the break needs no room and the mark opens the next
    // page; mode 15 ignores the setting for a paragraph holding only a break.
    const row = table('R1', 1900);
    expect(layout(`${row}${BREAK}${para('TEXT')}`, { splitMark: true })).toEqual(['R1', 'TEXT']);
    expect(layout(`${row}${BREAK}${para('TEXT')}`, { mode: 15, splitMark: true })).toEqual(['R1', '', 'TEXT']);
  });
});

describe('contexts that keep the earlier path', () => {
  it('ignores lastRenderedPageBreak in the break paragraph', () => {
    expect(layout(`${lines('L', 10)}<w:p><w:r><w:lastRenderedPageBreak/><w:br w:type="page"/></w:r></w:p>${para('TEXT')}`, { mode: 15 }))
      .toEqual([range('L', 10), '', 'TEXT']);
  });

  it('advances once for a break whose section-ending paragraph closes a continuous section', () => {
    // The next (final) section starts on a new page, which stands for the
    // break; a line that does not fit moves on first.
    const ending = `<w:p><w:pPr>${sectPr('<w:type w:val="continuous"/>')}</w:pPr><w:r><w:br w:type="page"/></w:r></w:p>`;
    expect(layout(`${lines('L', 10)}${ending}${para('TEXT')}`, { mode: 15 })).toEqual([range('L', 10), '', 'TEXT']);
    expect(layout(`${lines('L', 9)}${ending}${para('TEXT')}`, { mode: 15 })).toEqual([range('L', 9), 'TEXT']);
  });

  it('folds pageBreakBefore into the break in a vertical section, as before', () => {
    const vertical = '<w:textDirection w:val="tbRl"/>';
    const body = `${para('A')}${breakPara('<w:pageBreakBefore/>')}${para('B')}`;
    expect(layout(body, { mode: 15, section: vertical })).toEqual(['A', 'B']);
    expect(layout(body, { mode: 15 })).toEqual(['A', '', 'B']);
  });
});

describe('normalization ownership', () => {
  it('keeps the line of a section start whose header normalization copies the marker', () => {
    const ending = `<w:p><w:pPr>${sectPr('<w:headerReference w:type="default" r:id="hdr"/>')}</w:pPr><w:r><w:br w:type="page"/></w:r></w:p>`;
    const body = `${lines('L', 10)}${ending}${para('TEXT')}`;
    // A tracked insertion gives the header paragraph run revisions, which
    // normalization moves out, so the non-owned path copies the marker.
    const header = '<w:p><w:ins w:id="9" w:author="a" w:date="2026-01-01T00:00:00Z"><w:r><w:t>H</w:t></w:r></w:ins></w:p>';
    const expected = [range('L', 10), '', 'TEXT'];
    expect(layout(body, { mode: 15, header })).toEqual(expected);
    expect(layout(body, { mode: 15, header, owned: true })).toEqual(expected);
  });
});

describe('parser facts that layout may decline', () => {
  it('keeps a lone break before a continuous section when only a lastRenderedPageBreak joins it', () => {
    // The paragraph ends a section of omitted type (nextPage); the next
    // section is continuous, so the page break itself must still apply.
    const ending = `<w:p><w:pPr>${sectPr()}</w:pPr><w:r><w:lastRenderedPageBreak/><w:br w:type="page"/></w:r></w:p>`;
    expect(layout(`${para('A')}${ending}${para('B')}`, { mode: 15, section: '<w:type w:val="continuous"/>' }))
      .toEqual(['A', 'B']);
  });

  it('keeps the split mark in mode 15 where the break line does not apply', () => {
    // A 150pt mark line: in a vertical section (160pt band) the mark is laid
    // out after the break as before; horizontally mode 15 ignores the split
    // mark and the line moves on from page 1.
    const body = `${para('A')}${breakPara('<w:spacing w:line="3000" w:lineRule="exact"/>')}${para('B')}${para('C')}`;
    expect(layout(body, { mode: 15, splitMark: true, section: '<w:textDirection w:val="tbRl"/>' })).toEqual(['A', 'B', 'C']);
    expect(layout(body, { mode: 15, splitMark: true })).toEqual(['A', '', 'B,C']);
  });

  it.each(['vertical', 'field', 'section', 'pageBreakBeforeNext', 'columns', 'frameNext', 'collapsedMarkNext',
    'objectNext', 'floatingTableNext', 'sectionCarried', 'fieldNext', 'bookmarkedSplitMark', 'revisedBreak',
    'carriedAnchors', 'tabNext', 'foreignMarker', 'specialRunNext', 'compatibilityMarkup',
    'compatibilityTableNext', 'provenance'] as const)(
    'lays out random documents in excluded contexts (%s) as without the break-line facts',
    (context) => {
      // The rule does not apply there, so the facts the parser adds must
      // leave the pages and their geometry unchanged.
      for (let seed = 1; seed <= 60; seed += 1) {
        const { body, mode, split, footnotes, markup, rootAttributes } = randomBreakDocument(seed, context);
        const options = { mode, splitMark: split, ownSection: true, footnotes, markup, rootAttributes } as const;
        // A generated document the paginator rejects must be rejected alike.
        const outcome = (variant: Options) => {
          try { return geometryAndBookmarks(body, variant); } catch (error) { return `throws ${(error as Error).message}`; }
        };
        expect(outcome(options), `seed ${seed}`).toEqual(outcome({ ...options, withoutBreakLines: true }));
      }
    },
    120_000,
  );
});

/** Seeded random documents around lone page breaks (word-page-break-line-occupancy). */
/** Contexts the rule excludes: vertical sections (with footnotes), a break
 * inside a field result, a break whose next transition is a section start
 * other than nextPage, a break whose successor has pageBreakBefore, and
 * two-column sections, a page-anchored frame, a collapsed section mark, a
 * paragraph with objects or a floating table right after the break, and
 * a break whose nextPage section start carries the line before an
 * unmeasured successor, a successor holding a field (also after a section
 * start carrying the line), and a split mark (always on, mode 15) that
 * carries a bookmark, a break or mark under revision (both views), and
 * note shapes carried by the last paragraph after a break (markup view),
 * a successor holding a tab, and a break paragraph holding a revision
 * range or an element outside the measured content (also in the break
 * run properties), a successor holding a note reference or another
 * special run, and a break paragraph whose authored markup Markup
 * Compatibility processing removed (an Ignorable element, AlternateContent),
 * in a break paragraph or a successor table, and (provenance) every kind
 * of PROVENANCE anywhere in a break paragraph, the block after it, or both.
 * Sections may have two columns in every context. */
type ExcludedContext = 'vertical' | 'field' | 'section' | 'pageBreakBeforeNext' | 'columns' | 'frameNext' | 'collapsedMarkNext'
  | 'objectNext' | 'floatingTableNext' | 'sectionCarried' | 'fieldNext' | 'bookmarkedSplitMark' | 'revisedBreak'
  | 'carriedAnchors' | 'tabNext' | 'foreignMarker' | 'specialRunNext' | 'compatibilityMarkup'
  | 'compatibilityTableNext' | 'provenance';

const MC_ROOT = 'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:x="urn:x" '
  + 'xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" mc:Ignorable="x"';

/** Kinds of provenance that Markup Compatibility processing, content-control
 * flattening or the semantic parser discard or fold before the projected
 * model: each must keep the earlier path wherever it sits in a break
 * paragraph or the block after it (parser break_line_source decides from the
 * raw source). `run` wraps a run; `paragraph` adds paragraph-level content;
 * `tag` changes a start tag; `block` wraps the block. */
const PROVENANCE = {
  ignorableElement: { paragraph: '<x:extra/>' },
  alternateContent: { run: (run: string) => `<mc:AlternateContent><mc:Choice Requires="wps">${run}</mc:Choice><mc:Fallback>${run}</mc:Fallback></mc:AlternateContent>` },
  alternateContentBlock: { block: (block: string) => `<mc:AlternateContent><mc:Choice Requires="wps">${block}</mc:Choice><mc:Fallback>${block}</mc:Fallback></mc:AlternateContent>` },
  contentControl: { run: (run: string) => `<w:sdt><w:sdtContent>${run}</w:sdtContent></w:sdt>` },
  contentControlBlock: { block: (block: string) => `<w:sdt><w:sdtPr><w:alias w:val="a"/></w:sdtPr><w:sdtContent>${block}</w:sdtContent></w:sdt>` },
  customXml: { run: (run: string) => `<w:customXml w:element="e">${run}</w:customXml>` },
  smartTag: { run: (run: string) => `<w:smartTag w:element="e">${run}</w:smartTag>` },
  simpleField: { run: (run: string) => `<w:fldSimple w:instr=" QUOTE q ">${run}</w:fldSimple>` },
  hyperlink: { run: (run: string) => `<w:hyperlink w:anchor="a">${run}</w:hyperlink>` },
  ins: { run: (run: string) => `<w:ins ${REVISION}>${run}</w:ins>` },
  del: { run: (run: string) => `<w:del ${REVISION}>${run}</w:del>` },
  moveFrom: { run: (run: string) => `<w:moveFrom ${REVISION}>${run}</w:moveFrom>` },
  moveTo: { run: (run: string) => `<w:moveTo ${REVISION}>${run}</w:moveTo>` },
  bookmark: { paragraph: '<w:bookmarkStart w:id="77" w:name="pv"/><w:bookmarkEnd w:id="77"/>' },
  permission: { paragraph: '<w:permStart w:id="78" w:edGrp="everyone"/><w:permEnd w:id="78"/>' },
  proofing: { paragraph: '<w:proofErr w:type="gramStart"/>' },
} as const;
type ProvenanceKind = keyof typeof PROVENANCE;
const PROVENANCE_KINDS = Object.keys(PROVENANCE) as ProvenanceKind[];

/** Put provenance `kind` into a paragraph or table; `at` (0..1) chooses
 * which run or paragraph it lands on. */
function withProvenance(block: string, kind: ProvenanceKind, at: number): string {
  const entry: { paragraph?: string; run?: (run: string) => string; block?: (block: string) => string } = PROVENANCE[kind];
  const choose = <T,>(items: readonly T[]) => items[Math.min(items.length - 1, Math.floor(at * items.length))]!;
  if (entry.block) return entry.block(block);
  const runs = [...block.matchAll(/<w:r(?: [^>]*)?>.*?<\/w:r>/g)];
  if (entry.run && runs.length > 0) {
    const run = choose(runs);
    return block.slice(0, run.index!) + entry.run(run[0]) + block.slice(run.index! + run[0].length);
  }
  // Paragraph-level content: after a paragraph's properties or its start.
  const paragraphs = [...block.matchAll(/<w:p(?: [^>]*)?>(<w:pPr>.*?<\/w:pPr>)?|<w:p\/>/g)];
  const paragraph = choose(paragraphs);
  const insert = entry.paragraph ?? '<x:extra/>';
  if (paragraph[0] === '<w:p/>') {
    return block.slice(0, paragraph.index!) + `<w:p>${insert}</w:p>` + block.slice(paragraph.index! + paragraph[0].length);
  }
  const end = paragraph.index! + paragraph[0].length;
  return block.slice(0, end) + insert + block.slice(end);
}

/** Paragraphs that hold a field in each form the parser reads (§17.16). */
const FIELD_PARAGRAPHS = [
  (text: string) => `<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> QUOTE "${text}" </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>${text}</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>`,
  (text: string) => `<w:p><w:r><w:t>${text}</w:t></w:r><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> QUOTE "q" </w:instrText></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>`,
  (text: string) => `<w:p><w:fldSimple w:instr=" QUOTE &quot;${text}&quot; "><w:r><w:t>${text}</w:t></w:r></w:fldSimple></w:p>`,
  (text: string) => `<w:p><w:r><w:t>${text}</w:t></w:r><w:fldSimple w:instr=" PAGE "><w:r><w:t>1</w:t></w:r></w:fldSimple></w:p>`,
] as const;

function randomBreakDocument(seed: number, context: ExcludedContext) {
  const vertical = context === 'vertical';
  let s = seed * 2654435761 % 4294967296 || 1;
  const rnd = () => { s ^= s << 13; s >>>= 0; s ^= s >>> 17; s ^= s << 5; s >>>= 0; return s / 4294967296; };
  const pick = <T,>(items: readonly T[]): T => items[Math.floor(rnd() * items.length)]!;
  const textDirection = vertical ? '<w:textDirection w:val="tbRl"/>' : '';
  const sect = (type: string) => `<w:sectPr>${type ? `<w:type w:val="${type}"/>` : ''}${context === 'columns' || rnd() < 0.3 ? '<w:cols w:num="2" w:space="0"/>' : ''}<w:pgSz w:w="4000" w:h="2800"/>
    <w:pgMar w:top="400" w:right="400" w:bottom="400" w:left="400" w:header="0" w:footer="0" w:gutter="0"/>${textDirection}</w:sectPr>`;
  const types = context === 'collapsedMarkNext' ? ['continuous'] as const
    : context === 'section'
    ? ['continuous', 'nextColumn', 'evenPage', 'oddPage'] as const
    : ['', 'nextPage', 'continuous', 'nextColumn', 'evenPage', 'oddPage'] as const;
  const field = (runs: string) => context === 'field'
    ? '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> QUOTE "x" </w:instrText></w:r>'
      + `<w:r><w:fldChar w:fldCharType="separate"/></w:r>${runs}<w:r><w:fldChar w:fldCharType="end"/></w:r>`
    : runs;
  const blocks: string[] = [];
  const count = 4 + Math.floor(rnd() * 10);
  for (let i = 0; i < count; i += 1) {
    const kind = rnd();
    if (kind < 0.35) {
      const lines = 1 + Math.floor(rnd() * 6);
      for (let l = 0; l < lines; l += 1) {
        const note = vertical && rnd() < 0.15 ? `<w:r><w:footnoteReference w:id="${1 + Math.floor(rnd() * 2)}"/></w:r>`
          : context === 'carriedAnchors' && rnd() < 0.3 ? NOTE_REF : '';
        blocks.push(`<w:p><w:r><w:t>T${i}.${l}</w:t></w:r>${note}</w:p>`);
      }
    } else if (kind < 0.8 && context !== 'carriedAnchors') {
      // revisedBreak: the break runs sit in a revision, or else the mark has one.
      const wrapRevision = context === 'revisedBreak' && rnd() < 0.7
        ? pick(['w:del', 'w:ins', 'w:moveFrom', 'w:moveTo', 'w:rPrChange']) : null;
      const pPr = [
        rnd() < 0.2 ? '<w:keepNext/>' : '',
        context === 'bookmarkedSplitMark' && rnd() < 0.3 ? '<w:shd w:val="clear" w:color="auto" w:fill="FFEE00"/>' : '',
        rnd() < 0.25 ? '<w:pageBreakBefore/>' : '',
        rnd() < 0.15 ? '<w:framePr w:w="1000" w:wrap="around" w:vAnchor="text" w:hAnchor="text"/>' : '',
        pick(['', '<w:spacing w:line="1800" w:lineRule="exact"/>', '<w:spacing w:line="3000" w:lineRule="exact"/>',
          '<w:spacing w:line="480" w:lineRule="auto"/>', '<w:spacing w:before="200" w:line="300" w:lineRule="atLeast"/>']),
        context === 'revisedBreak' && wrapRevision === null
          ? pick([`<w:rPr><w:ins ${REVISION}/></w:rPr>`, `<w:rPr><w:moveTo ${REVISION}/></w:rPr>`,
            `<w:rPr><w:rPrChange ${REVISION}><w:rPr/></w:rPrChange></w:rPr>`])
          : pick(['', '<w:rPr><w:sz w:val="40"/></w:rPr>', '<w:rPr><w:vanish/></w:rPr>',
            '<w:rPr><w:del w:id="1" w:author="a" w:date="2026-01-01T00:00:00Z"/></w:rPr>']),
        context === 'sectionCarried' ? sect('nextPage')
          : context === 'section' || rnd() < 0.3 ? sect(pick(types)) : '',
      ].join('');
      const hint = rnd() < 0.3 ? '<w:lastRenderedPageBreak/>' : '';
      const runs = pick([
        `<w:r>${hint}<w:br w:type="page"/></w:r>`,
        `<w:r><w:br w:type="page"/>${hint}</w:r>`,
        `<w:r><w:br w:type="page"/><w:t>X${i}</w:t></w:r>`,
        `<w:r><w:t>Y${i}</w:t><w:br w:type="page"/></w:r>`,
        `<w:r><w:br w:type="column"/></w:r>`,
      ]);
      const compatible = (runs: string) => context !== 'compatibilityMarkup' ? runs
        : rnd() < 0.5 ? runs.replace(/<w:r>/g, '<w:r><w:rPr><x:extra/></w:rPr>')
        : `<mc:AlternateContent><mc:Choice Requires="wps">${runs}</mc:Choice><mc:Fallback>${runs}</mc:Fallback></mc:AlternateContent>`;
      const revised = (runs: string) => wrapRevision === null ? compatible(runs)
        : wrapRevision === 'w:rPrChange' ? runs.replace(/<w:r>/g, `<w:r><w:rPr><w:rPrChange ${REVISION}><w:rPr/></w:rPrChange></w:rPr>`)
        : `<${wrapRevision} ${REVISION}>${runs}</${wrapRevision}>`;
      const marker = context === 'foreignMarker' ? pick([
        `<w:customXmlInsRangeStart ${REVISION}/>`, '<w:customXmlDelRangeEnd w:id="9"/>',
        `<w:customXmlMoveFromRangeStart ${REVISION}/>`, '<w:customXmlMoveToRangeEnd w:id="9"/>',
        `<w:moveFromRangeStart ${REVISION} w:name="m"/>`, '<w:moveFromRangeEnd w:id="9"/>', '<w:moveToRangeEnd w:id="9"/>',
        '<w:unknownMark/>', '<w:permStart w:id="1"/>',
        '<w:r><w:rPr><x:unknown xmlns:x="urn:x"/></w:rPr></w:r>',
      ]) : '';
      const anchor = context === 'bookmarkedSplitMark' ? `<w:bookmarkStart w:id="${i}" w:name="B${i}"/>` : '';
      blocks.push(`<w:p>${pPr ? `<w:pPr>${pPr}</w:pPr>` : ''}${anchor}${revised(field(runs))}${marker}${anchor ? `<w:bookmarkEnd w:id="${i}"/>` : ''}</w:p>`);
      if (context === 'pageBreakBeforeNext') blocks.push(`<w:p><w:pPr><w:pageBreakBefore/></w:pPr><w:r><w:t>H${i}</w:t></w:r></w:p>`);
      if (context === 'frameNext') blocks.push(FRAME(`F${i}`));
      if (context === 'collapsedMarkNext') blocks.push(`<w:p><w:pPr>${sect('continuous')}</w:pPr></w:p>`);
      if (context === 'objectNext') blocks.push(rnd() < 0.5 ? IMAGE_ONLY : TEXT_WITH_FLOAT(`O${i}`));
      if (context === 'floatingTableNext') blocks.push(FLOATING_TABLE(`F${i}`));
      if (context === 'sectionCarried') {
        blocks.push(pick([FRAME(`F${i}`), `<w:p><w:pPr><w:pageBreakBefore/></w:pPr><w:r><w:t>H${i}</w:t></w:r></w:p>`,
          IMAGE_ONLY, FLOATING_TABLE(`T${i}`), pick(FIELD_PARAGRAPHS)(`Q${i}`)]));
      }
      if (context === 'fieldNext') blocks.push(pick(FIELD_PARAGRAPHS)(`Q${i}`));
      if (context === 'compatibilityTableNext') {
        const table = `<w:tbl><w:tblPr><w:tblW w:w="3200" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="3200"/></w:tblGrid><w:tr><w:tc><w:p><w:r><w:t>C${i}</w:t></w:r></w:p></w:tc></w:tr></w:tbl>`;
        blocks.push(pick([
          `<mc:AlternateContent><mc:Choice Requires="wps">${table}</mc:Choice><mc:Fallback>${table}</mc:Fallback></mc:AlternateContent>`,
          table.replace('<w:tblPr>', '<w:tblPr><x:extra/>'),
          table.replace('<w:r><w:t>', '<w:r><w:rPr><x:extra/></w:rPr><w:t>'),
        ]));
      }
      if (context === 'specialRunNext') {
        blocks.push(pick([`<w:p><w:r><w:t>S${i}</w:t></w:r>${NOTE_REF}</w:p>`,
          `<w:p><w:r><w:t>S${i}</w:t><w:sym w:font="Symbol" w:char="F041"/></w:r></w:p>`,
          `<w:p><w:r><w:t>S${i}</w:t><w:ptab w:relativeTo="margin" w:alignment="right" w:leader="none"/></w:r></w:p>`,
          `<w:p><w:hyperlink w:anchor="a"><w:r><w:t>S${i}</w:t></w:r></w:hyperlink></w:p>`]));
      }
      if (context === 'tabNext') blocks.push(`<w:p><w:r><w:t>A${i}</w:t>${pick(['<w:tab/>', '<w:tab/><w:t>B</w:t>'])}</w:r></w:p>`);
    } else if (kind < 0.9) {
      blocks.push('<w:p/>');
    } else {
      blocks.push(`<w:tbl><w:tblPr><w:tblW w:w="3200" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="3200"/></w:tblGrid><w:tr><w:trPr><w:trHeight w:val="${pick([400, 1500, 1900])}" w:hRule="exact"/></w:trPr><w:tc><w:p><w:r><w:t>R${i}</w:t></w:r></w:p></w:tc></w:tr></w:tbl>`);
    }
  }
  if (context === 'provenance') {
    // Each break paragraph, the block after it, or both carry provenance.
    for (let i = blocks.length - 1; i >= 0; i -= 1) {
      if (!blocks[i]!.includes('w:type="page"')) continue;
      const where = rnd();
      if (where < 0.67) blocks[i] = withProvenance(blocks[i]!, pick(PROVENANCE_KINDS), rnd());
      if (where >= 0.33 && i + 1 < blocks.length) blocks[i + 1] = withProvenance(blocks[i + 1]!, pick(PROVENANCE_KINDS), rnd());
    }
  }
  const mode = context === 'bookmarkedSplitMark' ? 15 : pick([undefined, 12, 14, 15] as const);
  const split = context === 'bookmarkedSplitMark' || rnd() < 0.4;
  if (context === 'carriedAnchors') {
    // The shape rides the text after the break, or the retained split mark
    // when the body ends with a cell-less row.
    blocks.push(`<w:p><w:r><w:t>REF</w:t></w:r>${NOTE_REF}</w:p>`, BREAK,
      split && mode === 15 && rnd() < 0.5 ? CELLLESS_TABLE : para('Z'));
  }
  const finalSection = sect(pick(types));
  const footnotes = context === 'carriedAnchors' ? DELETED_RECT_NOTE
    : context === 'specialRunNext' ? '<w:footnote w:id="1"><w:p><w:r><w:t>N</w:t></w:r></w:p></w:footnote>'
    : vertical
    ? `<w:footnote w:id="1"><w:p><w:r><w:t>${'N '.repeat(30)}</w:t></w:r></w:p></w:footnote>`
      + `<w:footnote w:id="2"><w:p><w:r><w:t>${'M '.repeat(300)}</w:t></w:r></w:p></w:footnote>`
    : undefined;
  const markup = context === 'carriedAnchors' || (context === 'revisedBreak' && rnd() < 0.5);
  const rootAttributes = context === 'compatibilityMarkup' || context === 'compatibilityTableNext'
    || context === 'provenance' ? MC_ROOT : '';
  return { body: `${blocks.join('')}${finalSection}`, mode, split, footnotes, markup, rootAttributes };
}

describe('the earlier path where the rule does not apply (Sol round 3)', () => {
  const same = (body: string, options: Options) => {
    expect(geometryAndBookmarks(body, options)).toEqual(geometryAndBookmarks(body, { ...options, withoutBreakLines: true }));
  };

  it('keeps the earlier path where the break paragraph or the block after it resolves to right-to-left', () => {
    // A 20 pt mark whose complex-script size is 6 pt, with 12 pt left: the
    // left-to-right line does not fit; no control measured a bidi paragraph.
    const mark = `<w:rPr><w:sz w:val="40"/><w:szCs w:val="12"/></w:rPr>`;
    expect(layout(`${room12}${breakPara(`${AUTO(240)}${mark}`)}${para('TEXT')}`, { mode: 15 })).toEqual([R12, '', 'TEXT']);
    const style = `<w:style w:type="paragraph" w:styleId="Rtl"><w:name w:val="Rtl"/><w:pPr><w:bidi/></w:pPr></w:style>`;
    for (const mode of [{ mode: 15 }, {}] as const) {
      same(`${room12}${breakPara(`<w:bidi/>${AUTO(240)}${mark}`)}${para('TEXT')}`, mode);
      same(`${room12}${breakPara(`<w:pStyle w:val="Rtl"/>${AUTO(240)}${mark}`)}${para('TEXT')}`, { ...mode, styles: style });
      same(`${lines('L', 10)}${BREAK}${para('TEXT', '<w:bidi/>')}`, mode);
    }
  });

  it('keeps the earlier path for every kind of provenance in the break paragraph or the block after it', () => {
    // Measured source covering the elements the raw source scan admits.
    const richBreak = '<w:p w:rsidR="00A1B2C3"><w:pPr><w:pStyle w:val="Normal"/><w:keepLines/><w:spacing w:after="0" w:line="200" w:lineRule="exact"/>'
      + '<w:ind w:left="0"/><w:jc w:val="left"/><w:pBdr><w:bottom w:val="single" w:sz="4" w:space="1" w:color="000000"/></w:pBdr>'
      + '<w:shd w:val="clear" w:color="auto" w:fill="EEEEEE"/><w:tabs><w:tab w:val="left" w:pos="720"/></w:tabs>'
      + '<w:rPr><w:rFonts w:ascii="A" w:hAnsi="A"/><w:b/><w:sz w:val="16"/><w:lang w:val="en-US"/></w:rPr></w:pPr>'
      + '<w:r w:rsidR="00A1B2C3"><w:rPr><w:i/><w:color w:val="000000"/></w:rPr><w:lastRenderedPageBreak/><w:br w:type="page"/></w:r></w:p>';
    const richText = '<w:p><w:pPr><w:spacing w:before="0"/><w:rPr><w:sz w:val="16"/></w:rPr></w:pPr>'
      + '<w:r><w:rPr><w:rFonts w:ascii="A" w:hAnsi="A"/><w:u w:val="single"/></w:rPr><w:t xml:space="preserve">TEXT</w:t><w:t>MORE</w:t></w:r></w:p>';
    const richTable = '<w:tbl><w:tblPr><w:tblW w:w="3200" w:type="dxa"/><w:tblBorders><w:top w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tblBorders>'
      + '<w:tblLayout w:type="fixed"/><w:tblCellMar><w:left w:w="0" w:type="dxa"/></w:tblCellMar><w:tblLook w:val="04A0"/></w:tblPr>'
      + '<w:tblGrid><w:gridCol w:w="3200"/></w:tblGrid><w:tr><w:trPr><w:trHeight w:val="200"/></w:trPr><w:tc><w:tcPr><w:tcW w:w="3200" w:type="dxa"/>'
      + '<w:tcBorders><w:top w:val="nil"/></w:tcBorders><w:shd w:val="clear" w:fill="FFFFFF"/><w:vAlign w:val="top"/></w:tcPr>'
      + '<w:p><w:r><w:t>CELL</w:t></w:r></w:p></w:tc></w:tr></w:tbl>';
    const options = { mode: 15, rootAttributes: MC_ROOT } as const;
    // The rule applies to the measured source itself: page 2 stays empty.
    expect(layout(`${lines('L', 10)}${richBreak}${richText}`, options)[1]).toBe('');
    // A table successor is not admitted (one #2505 control measured it).
    same(`${lines('L', 10)}${richBreak}${richTable}`, options);
    const cases: [string, string][] = [];
    for (const kind of PROVENANCE_KINDS) {
      // Spread over the runs or paragraphs of each block.
      for (let site = 0; site < 3; site += 1) {
        cases.push([withProvenance(richBreak, kind, (site + 0.5) / 3), richText]);
        for (const next of [richText, richTable]) {
          cases.push([richBreak, withProvenance(next, kind, (site + 0.5) / 3)]);
        }
      }
    }
    for (const [breakParagraph, next] of cases) {
      const body = `${lines('L', 10)}${breakParagraph}${next}`;
      expect(geometryAndBookmarks(body, options), `${breakParagraph}${next}`)
        .toEqual(geometryAndBookmarks(body, { ...options, withoutBreakLines: true }));
    }
  }, 120_000);

  it('gives no line to a break inside a field result', () => {
    const fielded = '<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> QUOTE "x" </w:instrText></w:r>'
      + '<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:br w:type="page"/></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>';
    expect(layout(`${lines('L', 10)}${fielded}${para('TEXT')}`, { mode: 15 })).toEqual([range('L', 10), 'TEXT']);
  });

  it('keeps the earlier transition before a nextColumn section start', () => {
    const columns = '<w:cols w:num="2" w:space="0"/>';
    const ending = `<w:p><w:pPr>${sectPr(columns)}</w:pPr><w:r><w:br w:type="page"/></w:r></w:p>`;
    const body = `${lines('L', 10)}${ending}${para('TEXT')}`;
    same(body, { mode: 15, section: `<w:type w:val="nextColumn"/>${columns}` });
  });

  it('keeps the earlier transition before a continuous section that changes the sheet', () => {
    const ending = `<w:p><w:pPr>${sectPr('<w:type w:val="continuous"/>')}</w:pPr><w:r><w:br w:type="page"/></w:r></w:p>`;
    const body = `${lines('L', 10)}${ending}${para('TEXT')}`;
    const wider = '<w:type w:val="continuous"/>';
    same(body.replace('<w:pgSz w:w="4000"', '<w:pgSz w:w="5000"'), { mode: 15, section: wider });
    same(body, { mode: 15, section: wider });
  });

  it('keeps the destination top-spacing decision through the page replays of a footnote', () => {
    // The page the break opens is laid out again for the note of the
    // paragraph with 30pt space before. Where the line applies (one column)
    // the break is standalone on every pass, so the space is dropped at the
    // top. In two columns the line is declined, and so it is for a hidden
    // mark or a field result, while the page-wide note area replays the page
    // twice: the replays keep the decision, so the space is dropped there
    // too, as it is without the note.
    const note = '<w:footnote w:id="1"><w:p><w:r><w:t>N</w:t></w:r></w:p></w:footnote>';
    const text = '<w:p><w:pPr><w:spacing w:before="600"/></w:pPr><w:r><w:t>TEXT</w:t></w:r><w:r><w:footnoteReference w:id="1"/></w:r></w:p>';
    expect(geometry(`${lines('L', 9)}${BREAK}${text}`, { mode: 15, footnotes: note })[1]).toMatch(/^TEXT1@20( |$)/);
    const options = { mode: 15, section: '<w:cols w:num="2" w:space="0"/>', footnotes: note } as const;
    const fielded = '<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> QUOTE "x" </w:instrText></w:r>'
      + '<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:br w:type="page"/></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>';
    for (const declined of [BREAK, breakPara('<w:rPr><w:vanish/></w:rPr>'), fielded]) {
      const body = `${lines('L', 9)}${declined}${text}`;
      same(body, options);
      expect(geometry(body, options)[1]).toMatch(/^TEXT1@20( |$)/);
      const plain = body.replace('<w:r><w:footnoteReference w:id="1"/></w:r>', '');
      expect(geometry(plain, { ...options, footnotes: '' })[1]).toMatch(/^TEXT@20( |$)/);
    }
  });

  it('keeps the applied rule through the page replays of a later footnote', () => {
    // The successor is measured text, so the line applies; a later
    // paragraph on the destination page holds a note reference, whose note
    // lays that page out again. The replay keeps the standalone start (space
    // before dropped at the top) and the line's move.
    const note = '<w:footnote w:id="1"><w:p><w:r><w:t>N</w:t></w:r></w:p></w:footnote>';
    const text = '<w:p><w:pPr><w:spacing w:before="600"/></w:pPr><w:r><w:t>TEXT</w:t></w:r></w:p>';
    const noted = `<w:p><w:r><w:t>NOTED</w:t></w:r>${NOTE_REF}</w:p>`;
    const fits = geometry(`${lines('L', 9)}${BREAK}${text}${noted}`, { mode: 15, footnotes: note });
    expect(fits[1]).toMatch(/^TEXT@20 \| NOTED1@30( |$)/);
    const moves = layout(`${lines('L', 10)}${BREAK}${text}${noted}`, { mode: 15, footnotes: note });
    expect(moves.slice(0, 2)).toEqual([range('L', 10), '']);
    expect(geometry(`${lines('L', 10)}${BREAK}${text}${noted}`, { mode: 15, footnotes: note })[2])
      .toMatch(/^TEXT@20 \| NOTED1@30( |$)/);
  });

  it('keeps the earlier path where markup compatibility processing removed authored markup', () => {
    // mc:Ignorable content and AlternateContent are resolved before parsing,
    // so the parsed paragraph no longer shows what was authored.
    const root = 'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:x="urn:x" mc:Ignorable="x"';
    const wps = 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape';
    const extraBreak = '<w:p><w:r><w:rPr><x:extra/></w:rPr><w:br w:type="page"/></w:r></w:p>';
    const extraNext = '<w:p><w:r><w:rPr><x:extra/></w:rPr><w:t>NEXT</w:t></w:r></w:p>';
    const alternate = (run: string) => `<mc:AlternateContent xmlns:wps="${wps}"><mc:Choice Requires="wps">${run}</mc:Choice><mc:Fallback>${run}</mc:Fallback></mc:AlternateContent>`;
    const cases = [
      `${extraBreak}${para('NEXT')}`,
      `${BREAK}${extraNext}`,
      `<w:p>${alternate('<w:r><w:br w:type="page"/></w:r>')}</w:p>${para('NEXT')}`,
      `${BREAK}<w:p>${alternate('<w:r><w:t>NEXT</w:t></w:r>')}</w:p>`,
    ];
    for (const view of [false, true]) {
      for (const k of [9, 10]) {
        for (const tail of cases) same(`${lines('L', k)}${tail}`, { mode: 15, markup: view, rootAttributes: root });
      }
    }
    // Main: NEXT on page 2.
    expect(layout(`${lines('L', 10)}${extraBreak}${para('NEXT')}`, { mode: 15, rootAttributes: root })).toEqual([range('L', 10), 'NEXT']);
    // A successor table, or a hidden paragraph the break passes over, that
    // lost markup: an AlternateContent table, an Ignorable element in the
    // table properties or in a nested cell paragraph, a hidden paragraph
    // with an Ignorable element.
    const grid = '<w:tblGrid><w:gridCol w:w="3200"/></w:tblGrid>';
    const tableWith = (tblPr: string, cell: string) => `<w:tbl><w:tblPr><w:tblW w:w="3200" w:type="dxa"/>${tblPr}</w:tblPr>${grid}<w:tr><w:tc>${cell}</w:tc></w:tr></w:tbl>`;
    const plainTable = tableWith('', para('T'));
    const hidden = '<w:p><w:pPr><w:rPr><w:vanish/></w:rPr></w:pPr><w:r><w:rPr><w:vanish/><x:extra/></w:rPr><w:t>H</w:t></w:r></w:p>';
    const successors = [
      `<mc:AlternateContent xmlns:wps="${wps}"><mc:Choice Requires="wps">${plainTable}</mc:Choice><mc:Fallback>${plainTable}</mc:Fallback></mc:AlternateContent>${para('NEXT')}`,
      `${tableWith('<x:extra/>', para('T'))}${para('NEXT')}`,
      `${tableWith('', extraNext)}`,
      `${hidden}${para('NEXT')}`,
    ];
    for (const view of [false, true]) {
      for (const k of [9, 10]) {
        for (const tail of successors) same(`${lines('L', k)}${BREAK}${tail}`, { mode: 15, markup: view, rootAttributes: root });
      }
    }
    // Main: the table on page 2.
    expect(layout(`${lines('L', 10)}${BREAK}${successors[0]}`, { mode: 15, rootAttributes: root })[1]).toMatch(/^T/);
    // A table without lost markup, a §17.4.37 logical table (adjacent tables
    // under one default table style) and a hidden paragraph of measured text
    // are not admitted either: each was measured by a single #2505 control.
    const styles = '<w:style w:type="table" w:default="1" w:styleId="Grid"/>';
    const plainHidden = '<w:p><w:pPr><w:rPr><w:vanish/></w:rPr></w:pPr><w:r><w:rPr><w:vanish/></w:rPr><w:t>H</w:t></w:r></w:p>';
    for (const k of [9, 10]) {
      same(`${lines('L', k)}${BREAK}${plainTable}${para('NEXT')}`, { mode: 15, rootAttributes: root });
      same(`${lines('L', k)}${BREAK}${plainTable}${tableWith('', para('U'))}${para('NEXT')}`, { mode: 15, rootAttributes: root, styles });
      same(`${lines('L', k)}${BREAK}${plainHidden}${para('NEXT')}`, { mode: 15, rootAttributes: root });
    }
  }, 30_000);

  it('keeps the earlier path before a collapsed section mark', () => {
    // The empty mark of a section followed by a wider continuous section is
    // discarded by pagination, so the section boundary follows the break.
    const body = `${lines('L', 10)}${BREAK}<w:p><w:pPr>${sectPr()}</w:pPr></w:p>${para('TEXT')}`;
    const options = { mode: 15, section: '<w:type w:val="continuous"/>' } as const;
    // The ending section is narrower than the continuous one after it.
    same(body.replace('<w:pgSz w:w="4000"', '<w:pgSz w:w="3600"'), options);
    same(body, options);
  });

  it('keeps the earlier path before a paragraph with objects', () => {
    same(`${lines('L', 10)}${BREAK}${IMAGE_ONLY}${para('TEXT')}`, { mode: 15 });
    same(`${lines('L', 10)}${BREAK}${TEXT_WITH_FLOAT('TEXT')}`, { mode: 15 });
    expect(layout(`${lines('L', 10)}${BREAK}${TEXT_WITH_FLOAT('TEXT')}`, { mode: 15 })).toEqual([range('L', 10), 'TEXT']);
  });

  it('keeps the earlier path before a floating table of any anchor', () => {
    same(`${lines('L', 10)}${BREAK}${FLOATING_TABLE('T')}${para('TEXT')}`, { mode: 15 });
  });

  it('checks the successor of a line carried by a nextPage section start', () => {
    // The break paragraph ends a section; its line moves on only before a
    // measured successor in one horizontal column.
    const ending = `<w:p><w:pPr>${sectPr()}</w:pPr><w:r><w:br w:type="page"/></w:r></w:p>`;
    for (const next of [FRAME('F'), para('H', '<w:pageBreakBefore/>'), IMAGE_ONLY, FLOATING_TABLE('T')]) {
      same(`${lines('L', 10)}${ending}${next}${para('TEXT')}`, { mode: 15 });
    }
    for (const section of ['<w:textDirection w:val="tbRl"/>', '<w:cols w:num="2" w:space="0"/>']) {
      same(`${lines('L', 10)}${ending}${para('TEXT')}`, { mode: 15, section });
    }
    // A measured successor: the line moves on (r12 sectLast).
    expect(layout(`${lines('L', 10)}${ending}${para('TEXT')}`, { mode: 15 })).toEqual([range('L', 10), '', 'TEXT']);
  });

  it('keeps the earlier path before a paragraph holding a field', () => {
    // A cached QUOTE result, a field without a result, simple fields.
    for (const next of FIELD_PARAGRAPHS) {
      for (const k of [9, 10]) {
        same(`${lines('L', k)}${BREAK}${next('TEXT')}`, { mode: 15 });
        const ending = `<w:p><w:pPr>${sectPr()}</w:pPr><w:r><w:br w:type="page"/></w:r></w:p>`;
        same(`${lines('L', k)}${ending}${next('TEXT')}`, { mode: 15 });
      }
    }
    expect(layout(`${lines('L', 10)}${BREAK}${FIELD_PARAGRAPHS[0]('TEXT')}`, { mode: 15 })).toEqual([range('L', 10), 'TEXT']);
  });

  it('keeps a split mark that carries a bookmark, which resolves where the mark is laid out', () => {
    for (const k of [9, 10]) {
      const body = `${lines('L', k)}<w:p><w:bookmarkStart w:id="0" w:name="bm"/><w:r><w:br w:type="page"/></w:r><w:bookmarkEnd w:id="0"/></w:p>${para('TEXT')}`;
      const options = { mode: 15, splitMark: true } as const;
      expect(geometryAndBookmarks(body, options)).toEqual(geometryAndBookmarks(body, { ...options, withoutBreakLines: true }));
      expect(layoutPages(body, options)[1]!.bookmarkStarts.map((start) => start.name)).toEqual(['bm']);
    }
    // A bare split mark is still replaced by the line (r9).
    expect(layout(`${lines('L', 10)}${BREAK}${para('TEXT')}`, { mode: 15, splitMark: true })).toEqual([range('L', 10), '', 'TEXT']);
  });

  it('keeps the earlier path where the break or its mark is under revision', () => {
    for (const view of [false, true]) {
      for (const k of [0, 9, 10]) {
        for (const tag of ['w:del', 'w:ins', 'w:moveFrom', 'w:moveTo']) {
          const body = `${lines('L', k)}<w:p><${tag} ${REVISION}><w:r><w:br w:type="page"/></w:r></${tag}></w:p>${para('TEXT')}`;
          same(body, { mode: 15, markup: view });
          same(body, { mode: 15, markup: view, splitMark: true });
        }
        for (const mark of [`<w:ins ${REVISION}/>`, `<w:moveTo ${REVISION}/>`, `<w:rPrChange ${REVISION}><w:rPr/></w:rPrChange>`]) {
          same(`${lines('L', k)}${breakPara(`<w:rPr>${mark}</w:rPr>`)}${para('TEXT')}`, { mode: 15, markup: view });
        }
      }
    }
  });

  it('keeps the earlier path for a formatting revision on the break run or paragraph', () => {
    for (const view of [false, true]) {
      for (const k of [9, 10]) {
        const runChange = `<w:p><w:r><w:rPr><w:rPrChange ${REVISION}><w:rPr/></w:rPrChange></w:rPr><w:br w:type="page"/></w:r></w:p>`;
        same(`${lines('L', k)}${runChange}${para('TEXT')}`, { mode: 15, markup: view });
        same(`${lines('L', k)}${breakPara(`<w:pPrChange ${REVISION}><w:pPr/></w:pPrChange>`)}${para('TEXT')}`, { mode: 15, markup: view });
      }
    }
  });

  it('keeps the parser measured-text fact out of the public paragraphs', () => {
    for (const owned of [false, true]) {
      const document = documentFor(`${BREAK}${para('TEXT')}`, { mode: 15, owned });
      expect(JSON.stringify(document.body)).not.toContain('__measuredText');
    }
  });

  it('keeps the earlier path for revision ranges and content outside the measured list', () => {
    const paragraphs = [
      `<w:p><w:customXmlInsRangeStart ${REVISION}/><w:r><w:br w:type="page"/></w:r><w:customXmlInsRangeEnd w:id="9"/></w:p>`,
      '<w:p><w:r><w:br w:type="page"/></w:r><w:customXmlInsRangeEnd w:id="9"/></w:p>',
      '<w:p><w:r><w:br w:type="page"/></w:r><w:moveToRangeEnd w:id="9"/></w:p>',
      '<w:p><w:r><w:br w:type="page"/></w:r><w:unknownMark/></w:p>',
    ];
    for (const view of [false, true]) {
      for (const k of [9, 10]) {
        for (const paragraph of paragraphs) same(`${lines('L', k)}${paragraph}${para('NEXT')}`, { mode: 15, markup: view });
      }
    }
  });

  it('keeps the earlier path before a successor holding a note reference or other special run', () => {
    const footnotes = '<w:footnote w:id="1"><w:p><w:r><w:t>N</w:t></w:r></w:p></w:footnote>';
    const successors = [
      `<w:p><w:r><w:t>NEXT</w:t></w:r>${NOTE_REF}</w:p>`,
      '<w:p><w:r><w:t>NEXT</w:t></w:r><w:r><w:sym w:font="Symbol" w:char="F041"/></w:r></w:p>',
      '<w:p><w:r><w:ruby><w:rubyPr/><w:rt><w:r><w:t>r</w:t></w:r></w:rt><w:rubyBase><w:r><w:t>NEXT</w:t></w:r></w:rubyBase></w:ruby></w:r></w:p>',
      '<w:p><w:r><w:t>NEXT</w:t><w:ptab w:relativeTo="margin" w:alignment="right" w:leader="none"/></w:r></w:p>',
      '<w:p><w:hyperlink w:anchor="a"><w:r><w:t>NEXT</w:t></w:r></w:hyperlink></w:p>',
    ];
    for (const k of [9, 10]) {
      for (const next of successors) same(`${lines('L', k)}${BREAK}${next}`, { mode: 15, footnotes });
    }
  });

  it('keeps the earlier path for an unknown element in the break run properties', () => {
    const body = (k: number) => `${lines('L', k)}<w:p><w:r><w:rPr><x:unknown xmlns:x="urn:x"/></w:rPr><w:br w:type="page"/></w:r></w:p>${para('NEXT')}`;
    for (const k of [9, 10]) same(body(k), { mode: 15 });
  });

  it('keeps the earlier path before a successor holding a tab', () => {
    for (const k of [9, 10]) {
      same(`${lines('L', k)}${BREAK}<w:p><w:r><w:t>A</w:t><w:tab/><w:t>B</w:t></w:r></w:p>`, { mode: 15 });
      same(`${lines('L', k)}${BREAK}<w:p><w:r><w:tab/></w:r></w:p>${para('TEXT')}`, { mode: 15 });
    }
  });

  it('keeps the earlier path before a successor that ends a section', () => {
    // #2505 r10 succ-section measured a successor closing a nextPage section
    // (Word: p2 empty, END p3, TEXT p4), a single control: the shape is not
    // admitted, for any section start type.
    const end = `<w:p><w:pPr>${sectPr()}</w:pPr><w:r><w:t>END</w:t></w:r></w:p>`;
    for (const type of ['', '<w:type w:val="oddPage"/>', '<w:type w:val="evenPage"/>']) {
      same(`${lines('L', 10)}${BREAK}${end}${para('TEXT')}`, { mode: 15, section: type });
    }
    expect(layout(`${lines('L', 10)}${BREAK}${end}${para('TEXT')}`, { mode: 15 }))
      .toEqual([range('L', 10), 'END', 'TEXT']);
  });

  it('keeps the earlier path where note shapes ride the split mark or the successor', () => {
    // Markup view: a deleted note shape rides the last laid-out paragraph,
    // here the retained split mark (the body ends with a cell-less row) or
    // the text after the break.
    const options = { mode: 15, splitMark: true, markup: true, footnotes: DELETED_RECT_NOTE } as const;
    for (const k of [9, 10]) {
      for (const tail of [CELLLESS_TABLE, para('TEXT')]) {
        const body = `${lines('L', k - 1)}<w:p><w:r><w:t>REF</w:t></w:r>${NOTE_REF}</w:p>${BREAK}${tail}`;
        const pages = geometryAndBookmarks(body, options);
        expect(pages).toEqual(geometryAndBookmarks(body, { ...options, withoutBreakLines: true }));
        expect(pages.some((page) => page.endsWith('~1'))).toBe(true);
        same(body, { ...options, splitMark: false });
      }
    }
  });

  it('keeps the page of a section-ending mark that carries note shapes', () => {
    // Markup view: the deleted note shape rides the mark, the last paragraph.
    const pages = geometryAndBookmarks(
      `<w:p><w:r><w:t>A</w:t></w:r>${NOTE_REF}<w:r><w:br w:type="page"/></w:r></w:p><w:p><w:pPr>${sectPr()}</w:pPr></w:p>`,
      { mode: 15, markup: true, footnotes: DELETED_RECT_NOTE },
    );
    expect(pages.filter((page) => page.endsWith('~1'))).toHaveLength(1);
  });

  it('keeps the earlier path before a page-anchored frame', () => {
    same(`${lines('L', 10)}${BREAK}${FRAME('F')}${para('TEXT')}`, { mode: 15 });
  });

  it('opens the destination page at the successor the paginator lays out', () => {
    // The text is the standalone start and its space before is dropped.
    const text = '<w:p><w:pPr><w:spacing w:before="1400"/></w:pPr><w:r><w:t>TEXT</w:t></w:r></w:p>';
    expect(geometry(`${lines('L', 10)}${BREAK}${text}`, { mode: 15 }).at(-1)).toMatch(/^TEXT@20$/);
    // A hidden paragraph between the break and the text keeps the earlier path.
    const hidden = '<w:p><w:pPr><w:rPr><w:vanish/></w:rPr></w:pPr><w:r><w:rPr><w:vanish/></w:rPr><w:t>H</w:t></w:r></w:p>';
    for (const k of [9, 10]) {
      same(`${lines('L', k)}${BREAK}${hidden}${text}`, { mode: 15 });
    }
  });

  it('keeps the earlier path where the break paragraph mark or the successor mark is hidden', () => {
    // Sol round 16: a specVanish mark (§17.3.2.36) on the break paragraph,
    // direct or from its style, and a successor of visible text whose own
    // mark is hidden (vanish or specVanish, direct or from its style).
    const styles = '<w:style w:type="paragraph" w:styleId="SV"><w:rPr><w:specVanish/></w:rPr></w:style>'
      + '<w:style w:type="paragraph" w:styleId="HV"><w:rPr><w:vanish/></w:rPr></w:style>';
    const breaks = [
      '<w:p><w:pPr><w:rPr><w:specVanish/></w:rPr></w:pPr><w:r><w:br w:type="page"/></w:r></w:p>',
      '<w:p><w:pPr><w:pStyle w:val="SV"/></w:pPr><w:r><w:br w:type="page"/></w:r></w:p>',
    ];
    const hiddenMarkText = [
      '<w:p><w:pPr><w:rPr><w:vanish/></w:rPr></w:pPr><w:r><w:t>TEXT</w:t></w:r></w:p>',
      '<w:p><w:pPr><w:rPr><w:specVanish/></w:rPr></w:pPr><w:r><w:t>TEXT</w:t></w:r></w:p>',
      '<w:p><w:pPr><w:pStyle w:val="HV"/></w:pPr><w:r><w:rPr><w:vanish w:val="0"/></w:rPr><w:t>TEXT</w:t></w:r></w:p>',
      '<w:p><w:pPr><w:pStyle w:val="SV"/></w:pPr><w:r><w:t>TEXT</w:t></w:r></w:p>',
    ];
    for (const k of [9, 10]) {
      for (const broken of breaks) same(`${lines('L', k)}${broken}${para('TEXT')}`, { mode: 15, styles });
      for (const text of hiddenMarkText) same(`${lines('L', k)}${BREAK}${text}${para('AFTER')}`, { mode: 15, styles });
    }
    // Sol round 17: either mark naming a character style based on one with
    // vanish and specVanish (the mark's character-style chain).
    const charStyles = `${styles}<w:style w:type="character" w:styleId="HiddenBase"><w:rPr><w:vanish/><w:specVanish/></w:rPr></w:style>`
      + '<w:style w:type="character" w:styleId="HiddenChar"><w:basedOn w:val="HiddenBase"/></w:style>';
    const markStyle = '<w:pPr><w:rPr><w:rStyle w:val="HiddenChar"/></w:rPr></w:pPr>';
    for (const k of [9, 10]) {
      same(`${lines('L', k)}<w:p>${markStyle}<w:r><w:br w:type="page"/></w:r></w:p>${para('TEXT')}`, { mode: 15, styles: charStyles });
      same(`${lines('L', k)}${BREAK}<w:p>${markStyle}<w:r><w:t>TEXT</w:t></w:r></w:p>${para('AFTER')}`, { mode: 15, styles: charStyles });
    }
    expect(layout(`${lines('L', 10)}<w:p>${markStyle}<w:r><w:br w:type="page"/></w:r></w:p>${para('TEXT')}`, { mode: 15, styles: charStyles }))
      .toEqual([range('L', 10), 'TEXT']);
    // Main: TEXT on page 2; with the hidden-mark successor, TEXT and AFTER on page 2.
    expect(layout(`${lines('L', 10)}${breaks[0]}${para('TEXT')}`, { mode: 15, styles })).toEqual([range('L', 10), 'TEXT']);
    expect(layout(`${lines('L', 10)}${BREAK}${hiddenMarkText[0]}${para('AFTER')}`, { mode: 15, styles })[1]).toMatch(/^TEXT/);
  }, 60_000);

  it('keeps the earlier path for a break at the start of a mid-page continuous section', () => {
    // Sol round 18: a region a continuous section opened below earlier
    // content, with the break at its start (no Word control). Mode 15 with
    // splitPgBreakAndParaMark keeps its split mark; pageBreakBefore with
    // split marks off adds no page.
    const opened = `${lines('L', 3)}<w:p><w:pPr>${sectPr()}</w:pPr><w:r><w:t>A</w:t></w:r></w:p>`;
    const section = '<w:type w:val="continuous"/>';
    same(`${opened}${BREAK}${para('B')}`, { mode: 15, splitMark: true, section });
    same(`${opened}${breakPara('<w:pageBreakBefore/>')}${para('B')}`, { mode: 15, splitMark: false, section });
    same(`${opened}${breakPara('<w:pageBreakBefore/>')}${para('B')}`, { splitMark: false, section });
  });

  it('keeps the earlier path for a break paragraph with a second break or a successor with a break', () => {
    const second = [
      '<w:p><w:r><w:br w:type="page"/></w:r><w:r><w:rPr><w:vanish/></w:rPr><w:br w:type="column"/></w:r></w:p>',
      '<w:p><w:r><w:br w:type="page"/></w:r><w:r><w:br w:type="page"/></w:r></w:p>',
    ];
    for (const k of [9, 10]) {
      for (const broken of second) same(`${lines('L', k)}${broken}${para('TEXT')}`, { mode: 15 });
      same(`${lines('L', k)}${BREAK}<w:p><w:r><w:br/></w:r></w:p>${para('TEXT')}`, { mode: 15 });
      same(`${lines('L', k)}${BREAK}<w:p><w:r><w:t>A</w:t><w:br/><w:t>B</w:t></w:r></w:p>`, { mode: 15 });
    }
  });

  it('keeps the earlier path before a successor with pageBreakBefore', () => {
    const body = `${lines('L', 10)}${BREAK}${para('H', '<w:pageBreakBefore/>')}`;
    same(body, { mode: 15 });
    expect(layout(body, { mode: 15 })).toEqual([range('L', 10), 'H']);
  });

  it('keeps the earlier path in a multi-column region', () => {
    // Column 2, entered at a column break, holds that paragraph's mark;
    // whether that occupies it for the 120pt line is unmeasured.
    const columns = '<w:cols w:num="2" w:space="0"/>';
    const body = '<w:p><w:r><w:t>A</w:t><w:br w:type="column"/></w:r></w:p>'
      + `${breakPara('<w:spacing w:line="2400" w:lineRule="exact"/>')}${para('TEXT')}`;
    expect(layout(body, { mode: 15, section: columns })).toEqual(['A', 'TEXT']);
    same(body, { mode: 15, section: columns });
  });

  it('keeps the earlier path in a page a column break opened in one column', () => {
    // A terminal column break in a one-column section opens page 2, which
    // holds its paragraph's mark; a 95pt line is not charged on top of it.
    const body = '<w:p><w:r><w:t>A</w:t><w:br w:type="column"/></w:r></w:p>'
      + `${breakPara('<w:spacing w:line="1900" w:lineRule="exact"/>')}${para('TEXT')}`;
    for (const options of [{ mode: 15 }, {}] as const) {
      same(body, options);
      expect(layout(body, options)).toHaveLength(3);
    }
  });

  it('keeps the earlier path on a page that holds any float wrap exclusion', () => {
    const float = (wrap: string, x = 254000, cx = 1270000) => '<w:p><w:r><w:t>F</w:t></w:r><w:r><w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="1" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">'
      + `<wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="page"><wp:posOffset>${x}</wp:posOffset></wp:positionH><wp:positionV relativeFrom="page"><wp:posOffset>1282700</wp:posOffset></wp:positionV>`
      + `<wp:extent cx="${cx}" cy="190500"/><wp:effectExtent l="0" t="0" r="0" b="0"/>${wrap}${graphic(cx, 190500)}</wp:anchor></w:drawing></w:r></w:p>`;
    const options = [{ mode: 15 }, { mode: 15, splitMark: true }, {}] as const;
    // A float at 101-116pt (page) below eight lines: the 10pt break line
    // fits the 20pt left, but the probe would wrap below it.
    for (const wrap of ['<wp:wrapTopAndBottom/>', '<wp:wrapSquare wrapText="bothSides"/>']) {
      const body = `${float(wrap)}${lines('L', 7)}${BREAK}${para('TEXT')}`;
      for (const option of options) same(body, option);
      expect(layout(body, { mode: 15 })).toHaveLength(2);
      // The same with pageBreakBefore on the break paragraph.
      const before = `${float(wrap)}${lines('L', 7)}${breakPara('<w:pageBreakBefore/>')}${para('TEXT')}`;
      for (const option of options) same(before, option);
    }
    // A square float at x 4-19pt (page), in the margin beside a break mark
    // outdented by 20pt.
    const outdented = `${float('<wp:wrapSquare wrapText="bothSides"/>', 50800, 190500)}${lines('L', 7)}`
      + `${breakPara('<w:ind w:left="-400"/>')}${para('TEXT')}`;
    for (const option of options) same(outdented, option);
  });

  it('keeps the earlier path for a break paragraph or successor with a picture bullet', () => {
    const numbering = '<w:numPicBullet w:numPicBulletId="0"><w:pict><v:shape id="b" style="width:9pt;height:9pt" o:bullet="t">'
      + '<v:imagedata r:id="pic"/></v:shape></w:pict></w:numPicBullet>'
      + '<w:abstractNum w:abstractNumId="1"><w:lvl w:ilvl="0"><w:numFmt w:val="bullet"/><w:lvlText w:val="\uF0B7"/>'
      + '<w:lvlPicBulletId w:val="0"/><w:pPr><w:ind w:left="400" w:hanging="400"/></w:pPr></w:lvl></w:abstractNum>'
      + '<w:num w:numId="1"><w:abstractNumId w:val="1"/></w:num>';
    const bulleted = para('TEXT', '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>');
    // The break paragraph itself with the picture bullet.
    const bulletedBreak = breakPara('<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>');
    for (const k of [9, 10]) {
      for (const body of [`${lines('L', k)}${BREAK}${bulleted}`, `${lines('L', k)}${bulletedBreak}${para('TEXT')}`]) {
        for (const options of [{ mode: 15, numbering }, { numbering }] as const) same(body, options);
      }
    }
  });

  it('keeps the earlier path on a page holding a note reserve', () => {
    const note = '<w:footnote w:id="1"><w:p><w:r><w:t>N</w:t></w:r></w:p></w:footnote>';
    const noted = `<w:p><w:r><w:t>NOTED</w:t></w:r>${NOTE_REF}</w:p>`;
    for (const k of [6, 7, 8]) {
      const body = `${lines('L', k)}${noted}${BREAK}${para('TEXT')}`;
      for (const options of [{ mode: 15, footnotes: note }, { footnotes: note }] as const) same(body, options);
    }
  });

  it('starts the successor of a hinted break at the top, as without break lines', () => {
    // The layout-cache hint may decide nothing about the successor: as after
    // the same break without the hint, its 30pt (or 70pt) space before is
    // suppressed (WORD_INLINE_BREAK_CONTINUATION).
    const hinted = '<w:p><w:r><w:lastRenderedPageBreak/><w:br w:type="page"/></w:r></w:p>';
    for (const before of [600, 1400]) {
      const text = `<w:p><w:pPr><w:spacing w:before="${before}"/></w:pPr><w:r><w:t>TEXT</w:t></w:r></w:p>`;
      for (const options of [{ mode: 15 }, { splitMark: true }, {}] as const) {
        // The line fits: the same pages as without break lines.
        same(`${lines('L', 9)}${hinted}${text}`, options);
        // The line moves on: the successor's page is laid out as before.
        expect(geometry(`${lines('L', 10)}${hinted}${text}`, options).at(-1))
          .toBe(geometry(`${lines('L', 10)}${hinted}${text}`, { ...options, withoutBreakLines: true }).at(-1));
      }
      expect(geometry(`${lines('L', 9)}${hinted}${text}`, { mode: 15 })[1]).toMatch(/^TEXT@20( |$)/);
    }
  });

  it('keeps the earlier path in a document with any column break or multi-column section', () => {
    const hundred = '<w:spacing w:line="1900" w:lineRule="exact"/>';
    // A column break on an earlier page of a one-column document.
    const early = `<w:p><w:r><w:t>A</w:t><w:br w:type="column"/></w:r></w:p>${lines('L', 19)}${BREAK}${para('TEXT')}`;
    // Two columns (left to right or right to left) holding a column break,
    // then one column continuing on the same page (the column index changes
    // with the section).
    const switched = (bidi: string) => `<w:p><w:pPr><w:sectPr><w:pgSz w:w="4000" w:h="2800"/><w:pgMar w:top="400" w:right="400" w:bottom="400" w:left="400" w:header="0" w:footer="0" w:gutter="0"/>`
      + `<w:cols w:num="2" w:space="0"/>${bidi}</w:sectPr></w:pPr><w:r><w:t>A</w:t><w:br w:type="column"/></w:r></w:p>`
      + `${para('C')}${breakPara(hundred)}${para('TEXT')}`;
    const continuous = '<w:type w:val="continuous"/>';
    for (const options of [{ mode: 15 }, {}] as const) {
      same(early, options);
      for (const bidi of ['', '<w:bidi/>']) same(switched(bidi), { ...options, section: continuous });
    }
  });

  it('keeps the earlier path on a page holding an endnote reference', () => {
    const endnoted = '<w:p><w:r><w:t>E</w:t></w:r><w:r><w:endnoteReference w:id="1"/></w:r></w:p>';
    const endnotes = '<w:endnote w:id="1"><w:p><w:r><w:t>EN</w:t></w:r></w:p></w:endnote>';
    for (const breaker of [BREAK, breakPara('<w:pageBreakBefore/>')]) {
      for (const k of [8, 9]) {
        const body = `${lines('L', k)}${endnoted}${breaker}${para('TEXT')}`;
        for (const options of [{ mode: 15, endnotes }, { endnotes }] as const) same(body, options);
      }
    }
  });
});

describe('font demand of the break line', () => {
  // Sol round 21: break lines take no part in font demand. Every demand
  // input is the earlier model's, and a line is placed only where its mark
  // families are ones visible content demands.
  const symbolMark = '<w:rPr><w:rFonts w:ascii="Symbol" w:hAnsi="Symbol"/></w:rPr>';
  const columns = '<w:cols w:num="2" w:space="0"/>';
  const same = (body: string, options: Options) => {
    expect(geometryAndBookmarks(body, options)).toEqual(geometryAndBookmarks(body, { ...options, withoutBreakLines: true }));
  };

  it('leaves every font demand input as without break lines', () => {
    const body = `${para('Hello')}${breakPara(symbolMark)}${para('Hello')}`
      + `${breakPara('<w:rPr><w:rFonts w:ascii="MarkOnlyFace" w:hAnsi="MarkOnlyFace" w:eastAsia="MarkOnlyFace" w:cs="MarkOnlyFace"/></w:rPr>')}${para('B')}`;
    for (const options of [{ mode: 15 }, { mode: 15, section: columns }] as const) {
      const doc = documentFor(body, options);
      const earlier = documentFor(body, { ...options, withoutBreakLines: true });
      expect(docxFontDemandCandidates(doc, [])).toEqual(docxFontDemandCandidates(earlier, []));
      expect(docxFontFamilyPlan(doc, [], undefined, {})).toEqual(docxFontFamilyPlan(earlier, [], undefined, {}));
      expect(docxFontDemandScalars(doc)).toEqual(docxFontDemandScalars(earlier));
      // The native preflight walks the same usages.
      expect([...docxRenderedTextUsages(doc, 'font-demand')]).toEqual([...docxRenderedTextUsages(earlier, 'font-demand')]);
      expect([...docxRenderedTextUsages(doc)]).toEqual([...docxRenderedTextUsages(earlier)]);
      expect(nativeRouteLineRequests(doc, doc)).toEqual(nativeRouteLineRequests(earlier, earlier));
      expect(docxRenderedFontFamilies(doc)).not.toContain('MarkOnlyFace');
    }
  });

  it('declines a break line whose mark names a family no visible content demands', () => {
    const markOnly = '<w:rPr><w:rFonts w:ascii="MarkOnlyFace" w:hAnsi="MarkOnlyFace"/></w:rPr>';
    for (const mark of [markOnly, symbolMark]) {
      for (const k of [9, 10]) same(`${lines('L', k)}${breakPara(mark)}${para('TEXT')}`, { mode: 15 });
    }
    expect(layout(`${lines('L', 10)}${breakPara(markOnly)}${para('TEXT')}`, { mode: 15 })).toEqual([range('L', 10), 'TEXT']);
    // The same family painted by visible text: the line applies.
    const visible = '<w:p><w:r><w:rPr><w:rFonts w:ascii="MarkOnlyFace" w:hAnsi="MarkOnlyFace"/></w:rPr><w:t>V</w:t></w:r></w:p>';
    expect(layout(`${lines('L', 9)}${visible}${breakPara(markOnly)}${para('TEXT')}`, { mode: 15 })[1]).toBe('');
  });
});

describe('preserved spaces before a terminal page break', () => {
  const spaces = '<w:t xml:space="preserve">    </w:t>';
  const run = `<w:r>${spaces}</w:r>`;
  const next = para('NEXT');
  const ending = (prefix: string, props = '') =>
    `<w:p><w:pPr>${props}</w:pPr>${prefix}<w:r><w:br w:type="page"/></w:r></w:p>`;
  const letter = '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:bottom="1440" w:left="1440" w:right="1440"/></w:sectPr>';
  const options = { mode: 15, ownSection: true } as const;
  const mark = (size: number) => `<w:rPr>${sz(size)}</w:rPr>`;
  const before = '<w:spacing w:before="240" w:line="240" w:lineRule="auto"/>';

  it('charges space before and the mark size, ignoring the auto multiple and space font', () => {
    const large = `<w:r><w:rPr><w:rFonts w:ascii="OnlySpaces"/>${sz(48)}</w:rPr>${spaces}</w:r>`;
    for (const [prefix, spacing, size, overflow] of [
      [run, AUTO(430), 22, false], ['', AUTO(430), 22, false],
      [run, before, 22, true], ['', before, 22, false],
      [run, AUTO(240), 48, true], [large, AUTO(240), 22, false],
      [large, before, 22, true],
    ] as const) {
      const body = lines('L', 63) + ending(prefix, spacing + mark(size)) + next + letter;
      expect(layout(body, options), prefix + spacing + size).toEqual([range('L', 63), ...(overflow ? [''] : []), 'NEXT']);
    }
  });

  const style = '<w:pStyle w:val="Body"/>';
  const after = '<w:spacing w:after="240"/>';
  const autoBefore = '<w:spacing w:before="720" w:beforeAutospacing="1"/>';
  it.each([
    ['same-style contextual before', 18, style, style + before + '<w:contextualSpacing/>', false],
    ['overlapping 12pt margins', 28, after, before, false],
    ['contextual previous after', 18, style + after + '<w:contextualSpacing/>', style, false],
    ['automatic before overrides 36pt', 38, '', autoBefore, false],
    ['automatic before still charges 14pt', 18, '', autoBefore, true],
    ['automatic before overrides beforeLines', 38, '', '<w:spacing w:beforeLines="500" w:beforeAutospacing="1"/>', false],
  ] as const)('folds the ordinary paragraph gap for %s', (_, room, previous, props, overflow) => {
    const count = (648 - room) / 10;
    const filler = lines('L', count - 1) + para('LAST', previous);
    const body = filler + ending(run, props + mark(22)) + next + letter;
    const styles = '<w:style w:type="paragraph" w:styleId="Body"/>';
    expect(layout(body, { ...options, styles })).toEqual([
      range('L', count - 1) + ',LAST', ...(overflow ? [''] : []), 'NEXT',
    ]);
  });

  it('charges no automatic before on a numbered break paragraph', () => {
    // Same-list neighbours suppress automatic spacing, which the unnumbered
    // line cannot see: a numbered paragraph keeps the mark-only charge.
    const numbering = '<w:abstractNum w:abstractNumId="1"><w:lvl w:ilvl="0"><w:numFmt w:val="decimal"/>'
      + '<w:lvlText w:val="%1."/></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="1"/></w:num>';
    const numPr = '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>';
    // 18pt left: the mark fits, the mark and a 14pt automatic before do not.
    const filler = lines('L', 62) + para('LAST', numPr);
    const props = numPr + '<w:spacing w:beforeAutospacing="1"/>';
    expect(layout(filler + ending(run, props + mark(22)) + next + letter, { ...options, numbering }))
      .toEqual([range('L', 62) + ',1.,LAST', 'NEXT']);
  });

  it('leaves beforeLines interpretation to the ordinary paragraph parser', () => {
    // The ordinary parser currently falls back to the absolute before.
    // Compare fit with an ordinary exact 10pt line, including when that
    // fallback is absent, without imposing a break-specific conversion.
    const filler = lines('L', 63);
    for (const absolute of ['', ' w:before="240"']) {
      const props = `<w:spacing w:beforeLines="200"${absolute}/>`;
      const ordinary = layout(filler + para('MARK', props) + letter, options);
      expect(layout(filler + ending(run, props) + next + letter, options)).toHaveLength(ordinary.length + 1);
    }
  });

  it('adds the stored automatic margin under fixed spacing compatibility', () => {
    // 28pt left before both 12pt margins and the exact 10pt mark.
    const filler = lines('L', 61) + para('LAST', after);
    const props = '<w:spacing w:before="240" w:beforeAutospacing="1"/>';
    expect(layout(filler + ending(run, props) + next + letter, { ...options, fixedSpacing: true }))
      .toEqual([range('L', 61) + ',LAST', '', 'NEXT']);
  });

  it('holds the mark at a fresh page top even with more space before than the page can fit', () => {
    const props = '<w:pageBreakBefore/><w:spacing w:before="14400"/>';
    expect(layout(para('FIRST') + ending(run, props) + next + letter, options)).toEqual(['FIRST', '', 'NEXT']);
  });

  it('advances once at a nextPage section and after a Cover Pages building block', () => {
    const cover = `<w:sdt><w:sdtPr><w:docPartObj><w:docPartGallery w:val="Cover Pages"/></w:docPartObj></w:sdtPr><w:sdtContent>${para('COVER')}</w:sdtContent></w:sdt>`;
    for (const prefix of ['', run]) {
      const section = letter.replace('<w:sectPr>', '<w:sectPr><w:type w:val="nextPage"/>');
      const tail = ending(prefix, AUTO(240) + mark(22) + section) + next + letter;
      expect(layout(lines('L', 30) + tail, options)).toEqual([range('L', 30), 'NEXT']);
      expect(layout(lines('L', 64) + tail, options)).toEqual([range('L', 64), '', 'NEXT']);
      expect(layout(cover + ending(prefix) + next + letter, options)).toEqual(['COVER', 'NEXT']);
    }
  });

  it('uses one mark line at both 2.8pt and full width', () => {
    const a4 = '<w:sectPr><w:pgSz w:w="11906" w:h="16841"/><w:pgMar w:top="1806" w:right="845" w:bottom="1127" w:left="578"/></w:sectPr>';
    // Fixed filler gives the synthetic 11pt mark 22.9pt or 9.45pt of room.
    const filler = para('L', '<w:spacing w:line="269" w:lineRule="exact"/>');
    for (const indent of ['', '<w:ind w:left="271" w:right="10156"/>']) {
      for (const count of [20, 50, 51]) {
        const body = filler.repeat(count) + ending(run, AUTO(430) + indent + mark(22)) + next + a4;
        expect(layout(body, options)).toEqual([Array(count).fill('L').join(','), ...(count === 51 ? [''] : []), 'NEXT']);
      }
    }
  });

  it('keeps the previous flow for excluded sources and inherited frames', () => {
    const styles = '<w:style w:type="paragraph" w:styleId="F"><w:pPr><w:framePr w:w="1000" w:h="200" w:hRule="exact" w:hAnchor="page" w:vAnchor="page"/></w:pPr></w:style>';
    for (const prefix of [
      `<w:del ${REVISION}><w:r><w:delText xml:space="preserve">    </w:delText></w:r></w:del>`,
      `<w:r><w:rPr><w:vanish/></w:rPr>${spaces}</w:r>`,
      '<w:r><w:t>    </w:t></w:r>', '<w:r><w:tab/></w:r>', run.replace('    ', ''),
      ...['\u00a0', '\u3000', '\t', '&#32;', '<![CDATA[ ]]>'].map(text => run.replace('    ', text)),
      run,
    ]) {
      const body = lines('L', 10) + ending(prefix, prefix === run ? '<w:pStyle w:val="F"/>' : '') + next;
      expect(layout(body, { mode: 15, styles }), prefix).toEqual([range('L', 10), 'NEXT']);
    }
  });

  it('declines nonterminal breaks, multiple breaks and non-nextPage section ends', () => {
    const br = '<w:r><w:br w:type="page"/></w:r>';
    const full = lines('L', 10);
    for (const paragraph of [
      `<w:p>${br}${run}</w:p>`, ending(run + br),
      ending(run, sectPr('<w:type w:val="continuous"/>')),
    ]) {
      const body = full + paragraph + next;
      expect(geometry(body)).toEqual(geometry(body, { withoutBreakLines: true }));
    }
    expect(layout(full + ending(run + run) + next)).toEqual([range('L', 10), '', 'NEXT']);
  });

  it('keeps the standalone successor spacing and split mark policy', () => {
    const tail = para('NEXT', '<w:spacing w:before="240"/>');
    for (const mode of [14, 15] as const) {
      const opts = { mode, splitMark: true };
      expect(geometry(room12 + ending(run) + tail, opts)).toEqual(geometry(room12 + BREAK + tail, opts));
    }
    expect(layout(room12 + ending(run.replace('    ', ''), before) + next)).toEqual([R12, 'NEXT']);
  });
});
