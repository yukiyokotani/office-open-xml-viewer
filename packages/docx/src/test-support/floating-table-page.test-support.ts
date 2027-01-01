import { layoutDocument } from '../document-layout.js';
import { createLayoutServices } from '../layout-runtime.js';
import { canvas, lineText, parseBody } from './one-paragraph-layout.test-support.js';

// Floating tables and frames on a page whose text area is x 20..280,
// y 20..320: 30 lines of 10pt, every character 5pt wide.

const section = (topTwips: string) => `<w:pgSz w:w="6000" w:h="6800"/><w:pgMar w:top="${topTwips}" w:right="400" w:bottom="400" w:left="400" w:header="0" w:footer="0"/>`;
export const SECTION = section('400');
const tw = (pt: number) => Math.round(pt * 20);

export const p = (text: string, properties = '') =>
  `<w:p><w:pPr>${properties}</w:pPr><w:r><w:rPr><w:sz w:val="20"/></w:rPr><w:t>${text}</w:t></w:r></w:p>`;
export const lines = (count: number) => Array.from({ length: count }, (_, i) => p(`t${i + 1}`)).join('');
/** The anchor paragraph of the frame, then a caption with 10pt before. */
export const ANCHOR = p('A');
export const CAPTION = p('C', '<w:spacing w:before="200"/>');
export const NEXT = p('N');

interface FrameOptions {
  y?: number; h?: number; x?: number; w?: number; wrap?: string; vAnchor?: string; vSpace?: number;
}
/** A frame, y from the page top (from the text top with vAnchor text). */
export const frame = ({ y = 260, h = 20, x = 100, w = 80, wrap = 'around', vAnchor = 'page', vSpace = 0 }: FrameOptions = {}) =>
  p('F', `<w:framePr w:w="${tw(w)}" w:h="${tw(h)}" w:hRule="exact" w:vSpace="${tw(vSpace)}" w:wrap="${wrap}" w:vAnchor="${vAnchor}" w:hAnchor="page" w:x="${tw(x)}" w:y="${tw(y)}"/>`);

interface TableOptions {
  rows?: number; overlap?: 'never' | 'overlap'; w?: number; x?: number; y?: number; vAnchor?: string; hAnchor?: string; bottomFromText?: number; label?: string;
}
/** A table of exact 20pt rows, x and y from its anchors. */
export const table = ({
  rows = 6, overlap = 'never', w = 260, x = 0, y = 0, vAnchor = 'text', hAnchor = 'margin', bottomFromText = 0, label = 'R',
}: TableOptions = {}) => `<w:tbl><w:tblPr><w:tblpPr w:leftFromText="0" w:rightFromText="0" w:bottomFromText="${
  tw(bottomFromText)}" w:vertAnchor="${vAnchor}" w:horzAnchor="${hAnchor}" w:tblpX="${tw(x)}" w:tblpY="${tw(y)}"/><w:tblOverlap w:val="${
  overlap}"/><w:tblW w:w="${tw(w)}" w:type="dxa"/><w:tblLayout w:type="fixed"/><w:tblCellMar><w:left w:w="0" w:type="dxa"/><w:right w:w="0" w:type="dxa"/></w:tblCellMar></w:tblPr><w:tblGrid><w:gridCol w:w="${
  tw(w)}"/></w:tblGrid>${Array.from({ length: rows }, (_, i) =>
  `<w:tr><w:trPr><w:trHeight w:val="400" w:hRule="exact"/></w:trPr><w:tc><w:tcPr><w:tcW w:w="${tw(w)}" w:type="dxa"/></w:tcPr>${
    p(i === 0 ? label : '')}</w:tc></w:tr>`).join('')}</w:tbl>`;

/** `[page, top]`, and x for tables, of the first occurrence of each text. */
export function places(body: string, compatibilityMode = 15, columns = '', topTwips = '400'): Record<string, readonly number[]> {
  const doc = parseBody(body, section(topTwips) + columns, { compatibilityMode });
  const layout = layoutDocument(doc, createLayoutServices(doc, { measureContext: canvas() }));
  const out: Record<string, readonly number[]> = {};
  for (const page of layout.pages) {
    for (const node of page.layers.body) {
      if (node.kind === 'paragraph') {
        for (const line of node.lines) out[lineText(line)] ??= [page.pageIndex + 1, line.bounds.yPt];
      } else if (node.kind === 'table') {
        const first = node.rows[0]?.cells[0]?.blocks[0]?.layout;
        const label = first?.kind === 'paragraph' && first.lines[0] ? lineText(first.lines[0]) : '';
        // An unlabelled fragment continues the table before it.
        out[label || `R/${page.pageIndex + 1}`] ??= [page.pageIndex + 1, node.flowBounds.yPt, node.flowBounds.xPt];
      }
    }
  }
  return out;
}
