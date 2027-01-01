/// <reference types="node" />
import { readFile } from 'node:fs/promises';
import { beforeAll, describe, expect, it } from 'vitest';
import init, { DocxArchive } from './wasm/docx_parser.js';
import { storeZip } from './conformance/generate.js';
import { measureContext } from './test-support/tab-fitting.test-support.js';
import { normalizeInternalDocumentModel } from './parser-model.js';
import { layoutDocument } from './document-layout.js';
import { createLayoutServices } from './layout-runtime.js';

beforeAll(async () => {
  await init({ module_or_path: await readFile(new URL('./wasm/docx_parser_bg.wasm', import.meta.url)) });
});

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PKG = 'http://schemas.openxmlformats.org/package/2006/relationships';
const encode = (text: string) => new TextEncoder().encode(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>${text}`);

function docxBytes(bodyXml: string, sectionXml: string, footerXml?: string, mode?: number): Uint8Array {
  const document = `<w:document xmlns:w="${W}" xmlns:r="${R}"><w:body>${bodyXml}<w:sectPr>`
    + (footerXml ? '<w:footerReference w:type="default" r:id="rIdFooter"/>' : '')
    + `${sectionXml}</w:sectPr></w:body></w:document>`;
  const parts = new Map([
    ['[Content_Types].xml', encode('<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
      + '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
      + '<Default Extension="xml" ContentType="application/xml"/>'
      + '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
      + (footerXml ? '<Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/>' : '')
      + (mode ? '<Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>' : '')
      + '</Types>')],
    ['_rels/.rels', encode(`<Relationships xmlns="${PKG}"><Relationship Id="rId1" `
      + 'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>')],
    ['word/_rels/document.xml.rels', encode(`<Relationships xmlns="${PKG}">`
      + (footerXml ? '<Relationship Id="rIdFooter" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer1.xml"/>' : '')
      + (mode ? '<Relationship Id="rIdSettings" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/>' : '')
      + '</Relationships>')],
    ['word/document.xml', encode(document)],
  ]);
  if (footerXml) parts.set('word/footer1.xml', encode(footerXml));
  if (mode) {
    parts.set('word/settings.xml', encode(`<w:settings xmlns:w="${W}"><w:compat><w:compatSetting w:name="compatibilityMode" `
      + `w:uri="http://schemas.microsoft.com/office/word" w:val="${mode}"/></w:compat></w:settings>`));
  }
  return storeZip(parts);
}

function layout(bytes: Uint8Array, advancePt: number, settings?: object) {
  const archive = new DocxArchive(bytes);
  let model;
  try {
    model = normalizeInternalDocumentModel(JSON.parse(new TextDecoder().decode(archive.parse()))).document;
  } finally { archive.free(); }
  if (settings) model = { ...model, settings: { ...model.settings, ...settings } };
  return layoutDocument(model, createLayoutServices(model, { measureContext: measureContext(advancePt) }), { currentDateMs: 0 });
}

describe('footer right tab past the paragraph right indent', () => {
  // Synthetic equivalent of a private journal footer (mode 15): an A4 page with 936
  // twip margins (501.7 pt text width), a right indent of 8108 twips (405.4
  // pt, leaving a 96.3 pt indent band) and an ordinary right stop at 9923
  // twips (496.15 pt), past the indent but inside the text margin.
  // ECMA-376 §17.3.1.37 positions custom stops relative to the page margins;
  // the right indent does not bound them. Word keeps such a footer's aligned
  // cell on the first line; containing it in the indent band instead grew
  // the footer from two lines to five and pushed body text to later pages.
  it('aligns the cell at its margin-relative stop and keeps two lines', () => {
    const footer = `<w:ftr xmlns:w="${W}"><w:p><w:pPr>`
      + '<w:tabs><w:tab w:val="right" w:pos="9923"/></w:tabs><w:ind w:right="8108"/>'
      + '<w:rPr><w:sz w:val="16"/></w:rPr></w:pPr>'
      + '<w:r><w:rPr><w:sz w:val="16"/></w:rPr><w:t>DOI: 10.2478/x</w:t></w:r>'
      + '<w:r><w:rPr><w:sz w:val="16"/></w:rPr><w:tab/></w:r>'
      + '<w:r><w:rPr><w:i/><w:sz w:val="16"/></w:rPr><w:t xml:space="preserve"> *Corresponding author: a@b.edu (F. Surname) </w:t></w:r>'
      + '<w:r><w:rPr><w:sz w:val="16"/></w:rPr><w:tab/></w:r>'
      + '</w:p></w:ftr>';
    const result = layout(docxBytes('<w:p><w:r><w:t>Body</w:t></w:r></w:p>',
      '<w:pgSz w:w="11906" w:h="16838"/>'
      + '<w:pgMar w:top="1418" w:right="936" w:bottom="1418" w:left="936" w:header="431" w:footer="431" w:gutter="0"/>',
      footer, 15), 4);
    const paragraph = result.pages[0]?.layers.footer.find((node) => node.kind === 'paragraph');
    if (paragraph?.kind !== 'paragraph') throw new Error('Missing footer paragraph');
    // Line 1: DOI, the right tab and its cell; line 2: the trailing tab.
    expect(paragraph.lines).toHaveLength(2);
    const texts = paragraph.lines[0].placements.filter((node) => node.kind === 'text');
    expect(texts.map((text) => text.text).join('').replace(/\s+/g, ' ').trim())
      .toBe('DOI: 10.2478/x *Corresponding author: a@b.edu (F. Surname)');
    const cell = texts.filter((text) => text.text.trim().length > 0).at(-1)!;
    // The stop is at 46.8 + 496.15 pt; the right-aligned cell ends there,
    // outside the 46.8 + 96.3 pt indent band, with its 4 pt trailing space
    // behind the stop (WORD_ALIGNED_TAB_CELL_TRAILING_SPACES).
    expect(cell.text.endsWith(') ')).toBe(true);
    expect(cell.bounds.xPt + cell.bounds.widthPt).toBeCloseTo(46.8 + 496.15 + 4, 6);
  });
});

describe('Word body control: tabs beside a 360 pt right indent', () => {
  // Synthetic equivalent of a Word 16 export: Letter page, 72 pt margins,
  // right indent 7200 twips (indent band 72–180 pt), Courier New 10 pt "12.3"
  // (6 pt advances), with and without paragraph borders and shading.
  const run = (tab: string) => '<w:r><w:rPr><w:rFonts w:ascii="Courier New" w:hAnsi="Courier New"/><w:sz w:val="20"/></w:rPr>'
    + `${tab}<w:t>12.3</w:t></w:r>`;
  const decorations = '<w:pBdr><w:top w:val="single" w:sz="8" w:space="0"/><w:left w:val="single" w:sz="8" w:space="0"/>'
    + '<w:bottom w:val="single" w:sz="8" w:space="0"/><w:right w:val="single" w:sz="8" w:space="0"/></w:pBdr>'
    + '<w:shd w:val="clear" w:fill="FFFF00"/>';
  const cellBounds = (decorated: boolean, tabs: string, tab: string) => {
    const result = layout(docxBytes(
      `<w:p><w:pPr>${decorated ? decorations : ''}${tabs}<w:ind w:right="7200"/></w:pPr>${run(tab)}</w:p>`,
      '<w:pgSz w:w="12240" w:h="15840"/>'
      + '<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>',
    ), 6);
    const paragraph = result.pages[0]?.layers.body.find((node) => node.kind === 'paragraph');
    if (paragraph?.kind !== 'paragraph') throw new Error('Missing paragraph');
    expect(paragraph.lines).toHaveLength(1);
    const texts = paragraph.lines[0].placements.filter((node) => node.kind === 'text');
    expect(texts.map((text) => text.text).join('')).toBe('12.3');
    return [texts[0].bounds.xPt, texts.at(-1)!.bounds.xPt + texts.at(-1)!.bounds.widthPt];
  };

  // ECMA-376 §17.3.3.23 selects the margin target independently of indents,
  // but Word ends the cell at the right indent (x 156–180 pt in its PDF).
  // Expected failure: positional tabs keep the #1675 containment policy, which
  // collapses the unreachable gap (x 72–96 pt). This difference predates the
  // ordinary-stop fix; one control does not establish a general rule, so a
  // follow-up needs a varied Word control set (indent and cell sizes, targets
  // inside versus past the band, center/right, tables, headers/footers, RTL).
  it.fails.each(['right', 'center'].flatMap((alignment) => [false, true].map((decorated) => ({ alignment, decorated }))))(
    'ends a margin $alignment ptab at the right indent, decorated=$decorated', ({ alignment, decorated }) => {
      expect(cellBounds(decorated, '', `<w:ptab w:alignment="${alignment}" w:relativeTo="margin" w:leader="none"/>`))
        .toEqual([156, 180]);
    });

  it.each([false, true])('ends an indent right ptab at the right indent, decorated=%s', (decorated) => {
    expect(cellBounds(decorated, '', '<w:ptab w:alignment="right" w:relativeTo="indent" w:leader="none"/>'))
      .toEqual([156, 180]);
  });

  // Ordinary stops at 7200 twips (432 pt) extend past the indent band in the
  // same export: right x 408–432, center and decimal x 420–444.
  it.each([
    { alignment: 'right', expected: [408, 432] },
    { alignment: 'center', expected: [420, 444] },
    { alignment: 'decimal', expected: [420, 444] },
  ].flatMap((entry) => [false, true].map((decorated) => ({ ...entry, decorated }))))(
    'aligns an ordinary $alignment stop past the right indent, decorated=$decorated', ({ alignment, expected, decorated }) => {
      expect(cellBounds(decorated, `<w:tabs><w:tab w:val="${alignment}" w:pos="7200"/></w:tabs>`, '<w:tab/>'))
        .toEqual(expected);
    });
});

// A line of 100 pt that ends at the text margin, a right indent or a cell
// edge; every character advances 5 pt.
const lines = (place: 'margin' | 'indent' | 'cell', mode: number | undefined, tabs: string, text: string, jc = 'left', settings?: object) => {
  const run = text.split('\t').map((part) => part ? `<w:r><w:t xml:space="preserve">${part}</w:t></w:r>` : '')
    .join('<w:r><w:tab/></w:r>');
  const start = place === 'margin' ? 368 : 0;
  const stops = tabs && `<w:tabs>${tabs.split(',').map((tab) => tab.split(':')).map(([kind, position]) =>
    `<w:tab w:val="${kind}" w:pos="${(start + Number(position)) * 20}"/>`).join('')}</w:tabs>`;
  const paragraph = `<w:p><w:pPr>${stops}`
    + (place === 'margin' ? '<w:ind w:left="7360"/>' : place === 'indent' ? '<w:ind w:right="7360"/>' : '')
    + `<w:jc w:val="${jc}"/></w:pPr>${run}</w:p>`;
  const body = place !== 'cell' ? paragraph
    : '<w:tbl><w:tblPr><w:tblW w:w="2000" w:type="dxa"/><w:tblLayout w:type="fixed"/><w:tblCellMar><w:left w:w="0" w:type="dxa"/>'
      + '<w:right w:w="0" w:type="dxa"/></w:tblCellMar></w:tblPr><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc><w:tcPr>'
      + `<w:tcW w:w="2000" w:type="dxa"/></w:tcPr>${paragraph}</w:tc></w:tr></w:tbl><w:p/>`;
  const result = layout(docxBytes(body, '<w:pgSz w:w="12240" w:h="15840"/>'
    + '<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>',
    undefined, mode), 5, settings);
  const found: string[] = [];
  const origin = place === 'cell' ? 0 : 72 + start;
  const visit = (node: unknown): void => {
    if (Array.isArray(node)) { node.forEach(visit); return; }
    if (typeof node !== 'object' || node === null) return;
    const { kind: nodeKind, lines: nodeLines } = node as { kind?: string; lines?: { placements: { kind: string; text: string; bounds: { xPt: number; widthPt: number } }[] }[] };
    if (nodeKind === 'paragraph' && nodeLines) {
      for (const line of nodeLines) {
        let end = Number.NaN;
        found.push(line.placements.filter((item) => item.kind === 'text').map((item) => {
          const { xPt, widthPt } = item.bounds;
          const piece = Math.abs(xPt - end) < 0.01 ? item.text : ` ${Math.round(xPt - origin)}:${item.text}`;
          end = xPt + widthPt;
          return piece;
        }).join('').replace(/ +/g, ' ').trim());
      }
      return;
    }
    Object.values(node).forEach(visit);
  };
  visit(result.pages[0]!.layers.body);
  return found;
};

describe('WORD_TAB_STOP_PAST_LINE_END', () => {
  const places = ['margin', 'indent', 'cell'] as const;

  it.each(places.flatMap((place) => [12, 14].map((mode) => ({ place, mode }))))(
    'keeps a stop past the $place before mode 15 and does not end that line, mode $mode', ({ place, mode }) => {
      const text = `CD ${'EFGH '.repeat(12)}`.trim();
      expect(lines(place, mode, 'left:120', `AB\t${text}`)).toEqual([`0:AB 120:${text}`]);
      expect(lines(place, mode, 'left:100', 'AB\tCD')).toEqual(['0:AB 100:CD']);
      expect(lines(place, mode, 'right:120', 'AB\tCD')).toEqual(['0:AB 110:CD']);
      expect(lines(place, mode, 'left:120', 'AB\tCD', 'center')).toEqual(['0:AB 120:CD']);
    });

  it('keeps it in mode 15 past a right indent, up to the text margin', () => {
    const [first, second] = lines('indent', 15, 'left:120', `AB\tCD ${'EFGH '.repeat(20)}`.trim());
    // 120 pt + 'CD' + 13 words of 25 pt with their spaces end at 455 pt.
    expect(first).toBe(`0:AB 120:CD ${'EFGH '.repeat(13)}`.trim());
    expect(second).toBe('0:EFGH EFGH EFGH EFGH');
  });

  it.each(['margin', 'cell'] as const)('gives the tab a line of its own in mode 15 at the %s', (place) => {
    for (const stop of ['left:100', 'left:120', 'left:200']) {
      expect(lines(place, 15, stop, 'AB\tCD EF')).toEqual(['0:AB', '', '0:CD EF']);
      expect(lines(place, 15, stop, '\tCD EF')).toEqual(['', '0:CD EF']);
    }
    // A stop before the end of the line keeps its gap there.
    expect(lines(place, 15, 'left:95', 'AB\tCD EF')).toEqual(['0:AB', '95:C', '0:D EF']);
  });

  it('moves a tab after a full line to the next line first', () => {
    expect(lines('cell', 14, 'left:120', 'ABCDEFGHIJKLMNOPQRST\tCD')).toEqual(['0:ABCDEFGHIJKLMNOPQRST', '120:CD']);
    expect(lines('cell', 15, 'left:120', 'ABCDEFGHIJKLMNOPQRST\t\tCD')).toEqual(['0:ABCDEFGHIJKLMNOPQRST', '', '', '0:CD']);
  });

  it('moves a tab from a line of tabs alone in mode 15', () => {
    for (const stop of ['left:100', 'left:120']) {
      expect(lines('cell', 15, `left:50,${stop}`, '\t\tCD EF')).toEqual(['', '50:CD EF']);
    }
  });

  it('keeps a tab at the end of the line that no text follows directly', () => {
    expect(lines('cell', 15, 'left:100', 'AB\t CD')).toEqual(['0:AB 100:', '0:CD']);
    expect(lines('cell', 15, 'left:50,left:100', 'AB\t\t')).toEqual(['0:AB']);
    expect(lines('cell', 15, 'left:50,left:120', 'AB\t\t')).toEqual(['0:AB', '']);
  });

  it.each([14, 15])('gives an automatic stop at the end of the line the same rule, mode %i', (mode) => {
    // Automatic stops every 36 pt; the third is past the 100 pt line.
    expect(lines('cell', mode, '', '\t\t\tCD EF')).toEqual(['', '36:CD EF']);
  });

  it('gives a right stop a line of its own if a further tab ends its cell', () => {
    expect(lines('cell', 15, 'right:120', 'AB\tCD\tEF')).toEqual(['0:AB', '', '0:CD 90:EF']);
    expect(lines('cell', 15, 'right:120', 'AB\tCD')).toEqual(['0:AB 90:CD']);
  });

  it('keeps text at a right stop at the end of the line; only a further tab leaves the line', () => {
    expect(lines('margin', 15, 'right:100', 'AB\tCD\t')).toEqual(['0:AB 90:CD', '']);
    expect(lines('cell', 15, 'center:50,right:100', 'AB\tCD\tEF\t')).toEqual(['0:AB 45:CD 90:EF', '']);
    expect(lines('margin', 15, 'right:100', 'AB\tCD\tEF')).toEqual(['0:AB 90:CD', '90:EF']);
  });

  it('starts a cell too long for the line next to the text before it, though a further tab ends it', () => {
    const text = 'CDEFGH '.repeat(7);
    expect(lines('cell', 15, 'center:110', `AB\t${text}\tWX`)[0]).toBe('0:ABCDEFGH CDEFGH');
  });

  it('leaves the tabs of a source laid out as LibreOffice alone', () => {
    const libre = { __libreOfficeLineBoxes: true };
    expect(lines('cell', undefined, 'left:120', 'AB\tCD EF', 'left', libre)).toEqual(['0:AB', '0:CD EF']);
    expect(lines('cell', undefined, 'left:120', 'AB\tCD EF')).toEqual(['0:AB 120:CD EF']);
  });
});

describe('WORD_ALIGNED_TAB_CELL_TRAILING_SPACES', () => {
  it.each([14, 15])('leaves the spaces at the end of a tab cell behind the stop, mode %i', (mode) => {
    expect(lines('cell', mode, 'right:60', 'AB\tCD ')).toEqual(['0:AB 50:CD']);
    expect(lines('cell', mode, 'right:60', 'AB\tCD  \tEF')).toEqual(['0:AB 50:CD 72:EF']);
    expect(lines('cell', mode, 'center:60', 'AB\tCD \tEF')).toEqual(['0:AB 55:CD 72:EF']);
  });
});
