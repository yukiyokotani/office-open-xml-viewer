import { readFile } from 'node:fs/promises';
import init, { DocxArchive } from '../wasm/docx_parser.js';
import { storeZip } from '../conformance/generate.js';
import { layoutDocument } from '../document-layout.js';
import { createLayoutServices } from '../layout-runtime.js';
import type { DocxDocumentModel } from '../types.js';
import type { LineLayout, ParagraphLayout, TextPlacement } from '../layout/types.js';

// A one-paragraph document through the parser and the production layout,
// every scalar 0.5 em wide (10 pt at the 20 pt default size).

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';

export async function initParser(): Promise<void> {
  await init({ module_or_path: await readFile(new URL('../wasm/docx_parser_bg.wasm', import.meta.url)) });
}

/** The probe canvas. With `kerned`, each `AV` and `VA` pair is 0.1 em
 * narrower while the context's kerning is on, as a font's pair kerning is,
 * and each U+0628 that follows another is 0.2 em narrower, as a cursive
 * script's joined forms are: text measured in pieces is wider than whole. */
export function canvas(kerned = false): CanvasRenderingContext2D {
  let font = '10px serif';
  const size = () => Number(/([\d.]+)px/u.exec(font)?.[1] ?? 10);
  return {
    get font() { return font; }, set font(value: string) { font = value; },
    letterSpacing: '0px', fontKerning: 'auto',
    measureText(this: CanvasRenderingContext2D, text: string) {
      const p = size();
      const pairs = kerned && this.fontKerning !== 'none' ? text.match(/A(?=V)|V(?=A)/gu)?.length ?? 0 : 0;
      const joined = kerned ? text.match(/\u0628(?=\u0628)/gu)?.length ?? 0 : 0;
      const width = [...text].length * p * 0.5 - pairs * p * 0.1 - joined * p * 0.2;
      return { width, actualBoundingBoxLeft: 0, actualBoundingBoxRight: width,
        fontBoundingBoxAscent: p * 0.8, fontBoundingBoxDescent: p * 0.2,
        actualBoundingBoxAscent: p * 0.8, actualBoundingBoxDescent: p * 0.2 } as TextMetrics;
    },
  } as unknown as CanvasRenderingContext2D;
}

const escape = (text: string) => text.replace(/&/gu, '&amp;').replace(/</gu, '&lt;');
/** A run; U+2011 marks an authored <w:noBreakHyphen/>, U+0009 a <w:tab/>
 * and U+000A a <w:br/>. */
export const r = (text: string, properties = '') => `<w:r>${properties ? `<w:rPr>${properties}</w:rPr>` : ''}${
  text.split(/([\u2011\t\n])/u).map(part => part === '\u2011' ? '<w:noBreakHyphen/>' : part === '\t' ? '<w:tab/>'
    : part === '\n' ? '<w:br/>' : `<w:t xml:space="preserve">${escape(part)}</w:t>`).join('')}</w:r>`;

export interface Options {
  readonly widthPt?: number;
  readonly eastAsia?: string;
  readonly settings?: string;
  /** 15 when absent; `null` authors none. */
  readonly compatibilityMode?: number | null;
  readonly paragraphProperties?: string;
  readonly table?: boolean;
  /** With `table`: an AutoFit table of preferred width `widthPt`. */
  readonly autoFit?: boolean;
  /** More of the section's properties (a document grid). */
  readonly sectionProperties?: string;
}

export function parse(content: string, options: Options = {}): DocxDocumentModel {
  const width = Math.round((options.widthPt ?? 100) * 20);
  const paragraph = `<w:p><w:pPr><w:spacing w:before="0" w:after="0"/>${options.paragraphProperties ?? ''}</w:pPr>${content}</w:p>`;
  const body = options.table
    ? `<w:tbl><w:tblPr>${options.autoFit ? '' : '<w:tblLayout w:type="fixed"/>'}<w:tblW w:w="${width}" w:type="dxa"/><w:tblCellMar><w:left w:w="0"/><w:right w:w="0"/></w:tblCellMar></w:tblPr><w:tblGrid><w:gridCol w:w="${width}"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="${width}" w:type="dxa"/></w:tcPr>${paragraph}</w:tc></w:tr></w:tbl><w:p/>`
    : paragraph;
  return parseBody(body, `<w:pgSz w:w="${options.table ? width + 2000 : width}" w:h="40000"/><w:pgMar w:top="400" w:right="0" w:bottom="400" w:left="0" w:header="0" w:footer="0"/>${options.sectionProperties ?? ''}`, options);
}

/** A document of the given block-level XML and section properties. */
export function parseBody(
  body: string,
  section: string,
  options: Pick<Options, 'eastAsia' | 'settings' | 'compatibilityMode'> = {},
): DocxDocumentModel {
  const files = new Map<string, string>([
    ['word/document.xml', `<w:document xmlns:w="${W}"><w:body>${body}<w:sectPr>${section}</w:sectPr></w:body></w:document>`],
    ['word/styles.xml', `<w:styles xmlns:w="${W}"><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Probe" w:hAnsi="Probe" w:eastAsia="Probe" w:cs="Probe"/><w:sz w:val="40"/>${options.eastAsia ? `<w:lang w:val="en-US" w:eastAsia="${options.eastAsia}"/>` : ''}</w:rPr></w:rPrDefault></w:docDefaults></w:styles>`],
    ['word/settings.xml', `<w:settings xmlns:w="${W}">${options.settings ?? ''}${options.compatibilityMode === null ? '' : `<w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="${options.compatibilityMode ?? 15}"/></w:compat>`}</w:settings>`],
    ['word/_rels/document.xml.rels', `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="s" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/><Relationship Id="t" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/></Relationships>`],
    ['_rels/.rels', `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="d" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`],
    ['[Content_Types].xml', `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/><Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/></Types>`],
  ]);
  const archive = new DocxArchive(storeZip(new Map([...files].map(([name, xml]) => [name, new TextEncoder().encode(xml)]))));
  try { return JSON.parse(new TextDecoder().decode(archive.parse())) as DocxDocumentModel; }
  finally { archive.free(); }
}

export function paragraphLayouts(doc: DocxDocumentModel, measureContext = canvas()): ParagraphLayout[] {
  const layout = layoutDocument(doc, createLayoutServices(doc, { measureContext }));
  const result: ParagraphLayout[] = [];
  const seen = new WeakSet<object>();
  const visit = (value: unknown): void => {
    if (!value || typeof value !== 'object' || seen.has(value)) return;
    seen.add(value);
    if ('kind' in value && value.kind === 'paragraph' && 'lines' in value && 'textBoxes' in value) {
      result.push(value as ParagraphLayout);
      return;
    }
    for (const [key, child] of Object.entries(value)) if (key !== 'source') {
      if (Array.isArray(child)) child.forEach(visit); else visit(child);
    }
  };
  layout.pages.forEach(visit);
  return result.filter(p => p.lines.length > 0 && lineText(p.lines[0]!) !== '');
}

export const lineText = (line: LineLayout) => line.placements
  .filter((p): p is TextPlacement => p.kind === 'text').map(p => p.text).join('');

export const runs = (parts: readonly string[], properties = '', alternate = '<w:b/>') =>
  parts.map((part, index) => r(part, index % 2 ? `${alternate}${properties}` : properties)).join('');

/** The right edge of a line's ink: of each text placement without the
 * spaces that end it (a right-to-left placement draws those at its left,
 * before its origin). */
export function inkRightPt(line: LineLayout): number {
  return Math.max(0, ...line.placements.map((placement) => {
    if (placement.kind !== 'text' || placement.text.trim() === '') return 0;
    const advance = placement.clusters.reduce((sum, cluster) => sum + cluster.advancePt, 0);
    const spaces = / +$/u.exec(placement.text)?.[0].length ?? 0;
    return placement.origin.xPt + advance - spaces * (advance / Math.max(1, placement.clusters.length));
  }));
}

/** The left edge of a line's ink (a right-to-left placement's origin
 * follows the spaces it draws at its left). */
export function inkLeftPt(line: LineLayout): number {
  return Math.min(Infinity, ...line.placements.map(placement =>
    placement.kind !== 'text' || placement.text.trim() === '' ? Infinity : placement.origin.xPt));
}
