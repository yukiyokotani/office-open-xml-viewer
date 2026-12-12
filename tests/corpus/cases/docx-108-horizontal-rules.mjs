import { COLOR, DOCX } from '../lib/grid.mjs';
import { docxPackage, header } from '../lib/docx.mjs';
import { VML_NS, p, r, spacing } from '../lib/wml.mjs';

// VML horizontal rules (ECMA-376 Part 4 §19.1.2 o:hr), the inline object
// Word inserts with Borders > Horizontal Line and writes for an HTML <hr>.
// o:hrpct is the length in tenths of a percent of the page width without
// margins ([MS-OI29500] §2.1.1790; default 1000; 0 means the shape's own
// width), also in a table cell, which a long rule overflows; o:hralign
// places it (ST_HrAlign, default left), the style height and fillcolor size
// and colour it, and o:hrnoshade turns off its 3-D shading.
//   A. Word's default rule: 1.5 pt, hrstd, centred, full width, shaded.
//   B. A 3 pt solid (hrnoshade) rule at full width.
//   C. Half-width rules aligned left, centre and right.
//   D. hrpct 0: the rule is the shape's own one-column width, right aligned.
//   E. A full-width rule in a two-column table cell.
//   F. Text before and after a rule in one paragraph.
const { LINE, span } = DOCX;
const PT = 20; // twips per point
const EXACT = spacing(LINE, 'exact');
const caption = (text, extra = {}) => ({ kind: 'p', style: 'caption', bold: true, lines: [text], before: 1, ...extra });
const raw = (xml) => ({ kind: 'raw', height: NaN, xml });

let nextId = 1;
const rule = ({ pct, align, noShade = true, heightPt = 3, widthPt = 0, color = COLOR.ink, std = true }) =>
  `<w:r><w:pict><v:rect id="_x0000_i${1024 + nextId++}" style="width:${widthPt}pt;height:${heightPt}pt"`
  + `${pct === undefined ? '' : ` o:hrpct="${pct}"`}${align ? ` o:hralign="${align}"` : ''}`
  + `${std ? ' o:hrstd="t"' : ''}${noShade ? ' o:hrnoshade="t"' : ''} o:hr="t" fillcolor="#${color}" stroked="f"/></w:pict></w:r>`;
const ruleLine = (spec) => raw(p(EXACT, rule(spec)));

const cellTable = (content) => '<w:tbl><w:tblPr>'
  + `<w:tblW w:w="${span(1, 2)}" w:type="dxa"/><w:tblBorders><w:top w:val="single" w:sz="4" w:space="0" w:color="000000"/><w:left w:val="single" w:sz="4" w:space="0" w:color="000000"/><w:bottom w:val="single" w:sz="4" w:space="0" w:color="000000"/><w:right w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tblBorders>`
  + '<w:tblLayout w:type="fixed"/><w:tblCellMar><w:left w:w="0" w:type="dxa"/><w:right w:w="0" w:type="dxa"/></w:tblCellMar></w:tblPr>'
  + `<w:tblGrid><w:gridCol w:w="${span(1, 2)}"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="${span(1, 2)}" w:type="dxa"/></w:tcPr>${content}</w:tc></w:tr></w:tbl>`;

const parts = () => {
  nextId = 1;
  return docxPackage([
    ...header({
      id: 'docx-108',
      title: 'Horizontal rules',
      verify: [
        'Verify: each rule has the length, alignment and',
        'colour its caption names; text in F sits on its',
        'own lines above and below the rule.',
      ],
    }),
    caption('A. Default rule: 1.5 pt, shaded, centred, 100%', { at: DOCX.rowLine(2), before: 0 }),
    ruleLine({ align: 'center', noShade: false, heightPt: 1.5, color: 'A0A0A0' }),
    caption('B. Solid 3 pt rule in the accent colour, 100%'),
    ruleLine({ pct: 1000, color: COLOR.accent }),
    caption('C. Solid rules of 50%: left, centre, right'),
    ruleLine({ pct: 500, align: 'left' }),
    ruleLine({ pct: 500, align: 'center' }),
    ruleLine({ pct: 500, align: 'right' }),
    caption('D. hrpct 0: one column (37.5 mm) wide, right'),
    ruleLine({ pct: 0, align: 'right', widthPt: span(1, 1) / PT }),
    caption('E. 100% rule in a two-column table cell'),
    raw(cellTable(p(EXACT, rule({ pct: 1000 })))),
    caption('F. Text before and after a 50% centred rule'),
    raw(p(EXACT, `${r('Text before the rule.')}${rule({ pct: 500, align: 'center' })}${r('Text after the rule.')}`)),
  ], { ns: [...VML_NS] });
};

export default {
  id: 'docx-108',
  slug: 'horizontal-rules',
  format: 'docx',
  title: 'Horizontal rules',
  covers: [
    'word/document.xml|w:pict>v:rect',
    'word/document.xml|v:rect@o:hr=t',
    'word/document.xml|v:rect@o:hrpct',
    'word/document.xml|v:rect@o:hralign=left',
    'word/document.xml|v:rect@o:hralign=center',
    'word/document.xml|v:rect@o:hralign=right',
    'word/document.xml|v:rect@o:hrstd=t',
    'word/document.xml|v:rect@o:hrnoshade=t',
  ],
  parts,
};
