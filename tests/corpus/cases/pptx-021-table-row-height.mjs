import { COLOR, LANG, PPTX } from '../lib/grid.mjs';
import { field, header, line, pptxPackage, shape, textBox } from '../lib/pptx.mjs';
import { attrs, esc } from '../lib/xml.mjs';

// ECMA-376 §21.1.3.18 a:tr@h is a minimum ([MS-OE376] §2.1.1347): PowerPoint
// sets each row to max(a:tr@h, the height its text needs) and takes nothing
// from the graphic-frame extent. Every table here has 24 pt rows, zero cell
// margins and 24 pt exact leading unless the slide's subject is the leading.
//
// Evidence: synthetic PowerPoint for Mac PDF exports ("Best for printing"),
// row heights measured from the drawn rules (2026-11-29). Numbers stated on
// the slides are those measurements; a slide that says "not recorded" has no
// PowerPoint measurement yet and waits for the reference PDFs.
//
// Fonts. The merge, frame-extent and bullet-marker slides need no font: exact
// 24 pt leading fixes every line box. The line-box, spAutoFit, baseline and
// bullet slides name Arial and Cambria Math, Office fonts that are not
// embedded and not among the corpus fonts: the numbers they state are
// PowerPoint's with those faces. Viewed without them the layout uses
// substitutes and the heights may differ slightly; expected, see "Office font
// specimens" in docs/workflow/corpus-specimen.md.
const PT = 12700;
const HAIR = 6350; // 0.5 pt
const ROW = 2 * PPTX.LINE; // 24 pt
const SLIDES = 10;
const ARIAL = 'Arial';
const CAMBRIA_MATH = 'Cambria Math';
const TABLE_Y = PPTX.y(2);

// ── text ─────────────────────────────────────────────────────────────────────

const face = (name) => (name
  ? `<a:latin typeface="${name}"/><a:ea typeface="${name}"/><a:cs typeface="${name}"/>`
  : '<a:latin typeface="+mn-lt"/><a:ea typeface="+mn-ea"/>');
const rPr = (o = {}) => `<a:rPr${attrs({ lang: LANG.latin, sz: o.sz ?? PPTX.TYPE.text.sz, baseline: o.baseline })}>${face(o.face)}</a:rPr>`;
const run = (text, o) => `<a:r>${rPr(o)}<a:t>${esc(text)}</a:t></a:r>`;
// pPr children in schema order: lnSpc, then the bullet group.
const pPr = (o = {}) => {
  const kids = (o.lead === null ? '' : `<a:lnSpc><a:spcPts val="${o.lead ?? PPTX.TYPE.text.leading}"/></a:lnSpc>`) + (o.bullet ?? '');
  const a = attrs({ marL: o.marL, indent: o.indent });
  return kids ? `<a:pPr${a}>${kids}</a:pPr>` : a ? `<a:pPr${a}/>` : '';
};
/** One paragraph. Plain texts are separated by a:br, so the line count never
 * depends on the font; [text, run options] pairs are runs of one line. */
const para = (texts, o = {}) => {
  const body = texts.some(Array.isArray)
    ? texts.map(([t, ro]) => run(t, { ...o, ...ro })).join('')
    : texts.map((t) => run(t, o)).join(`<a:br>${rPr(o)}</a:br>`);
  return `<a:p>${pPr(o)}${body}</a:p>`;
};
const lines = (prefix, n) => Array.from({ length: n }, (_, i) => `${prefix}${i + 1}`);

// ── cells and tables ─────────────────────────────────────────────────────────

const edge = (e) => `<a:ln${e} w="${HAIR}"><a:solidFill><a:srgbClr val="${COLOR.ink}"/></a:solidFill></a:ln${e}>`;
const EDGES = ['L', 'R', 'T', 'B'].map(edge).join('');
/** o: rowSpan, body (a:bodyPr XML), vert (a:tcPr@vert). */
const cell = (paragraphs, o = {}) => `<a:tc${attrs({ rowSpan: o.rowSpan })}><a:txBody>${o.body ?? '<a:bodyPr/>'}<a:lstStyle/>${paragraphs}</a:txBody>`
  + `<a:tcPr${attrs({ marL: 0, marR: 0, marT: 0, marB: 0, vert: o.vert })}>${EDGES}</a:tcPr></a:tc>`;
// An empty cell and the continuation of a merged cell: small text, so they
// never decide a row height.
const EMPTY_PARAGRAPH = `<a:p><a:endParaRPr lang="${LANG.latin}" sz="${PPTX.TYPE.caption.sz}"/></a:p>`;
const blank = () => cell(EMPTY_PARAGRAPH);
const continued = () => `<a:tc vMerge="1"><a:txBody><a:bodyPr/><a:lstStyle/>${EMPTY_PARAGRAPH}</a:txBody><a:tcPr/></a:tc>`;
const label = (text, o) => cell(para([text], o));
const row = (...cells) => `<a:tr h="${ROW}">${cells.join('')}</a:tr>`;

/** Table frame at grid column c1, width of columns c1..c2. cols: column widths
 * (the last takes what the first ones leave); cy: the frame extent, written
 * as the generators that never lay out the text write it. */
const frame = (id, name, c1, c2, nCols, cy, rows, y = TABLE_Y) => {
  const width = PPTX.w(c1, c2);
  const cols = [...Array(nCols - 1).fill(PPTX.STEP), width - (nCols - 1) * PPTX.STEP];
  const box = { x: PPTX.x(c1), y, cx: width, cy };
  return `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="${id}" name="${esc(name)}"/>`
    + '<p:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr><p:nvPr/></p:nvGraphicFramePr>'
    + `<p:xfrm><a:off x="${box.x}" y="${box.y}"/><a:ext cx="${box.cx}" cy="${box.cy}"/></p:xfrm>`
    + '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table">'
    + `<a:tbl><a:tblPr/><a:tblGrid>${cols.map((w) => `<a:gridCol w="${w}"/>`).join('')}</a:tblGrid>${rows.join('')}</a:tbl>`
    + '</a:graphicData></a:graphic></p:graphicFrame>';
};
const SUM3 = 3 * ROW; // three rows of the minimum, 72 pt

// A three-row table of one column of columns c1..c1+span-1 whose middle row
// holds `middle`; row 1 names the table, row 3 is empty.
const middleTable = (id, name, c1, span, middle, o = {}) => frame(id, `Table ${name}`, c1, c1 + span - 1, 1, o.cy ?? SUM3, [
  row(label(name)),
  row(middle),
  row(blank()),
]);

const caption = (id, ...texts) => textBox(id, 'Caption', field(1, 12, 4, 4), texts.map((text) => ({ style: 'caption', text })));
const head = (n, title, verify) => header({ id: `pptx-021 (slide ${n} of ${SLIDES})`, title, verify });

// ── slide 1: merged cells ────────────────────────────────────────────────────

const OUTER = () => para(lines('o', 8)); // 8 lines, 192 pt
const INNER = () => para(lines('i', 5)); // 5 lines, 120 pt
const mergeTable = (id, name, c1, spec) => frame(id, `Table ${name}`, c1, c1 + 3, 3, 4 * ROW, spec.map((cells) => row(...cells)));
const R = (n) => label(`r${n}`);
const H = (pt) => label(String(pt)); // the row height in pt, beside its row
const slideMerges = () => [
  head(1, 'Row height: merged cells', [
    'Verify: a merged cell that ends on a lower row adds its deficit to its last row, after the merges nested',
    'inside it have grown their rows; column order does not matter. The right column states each row height in pt.',
  ]),
  // J: the 8-line cell over rows 1-3, the 5-line cell over rows 3-4.
  mergeTable(10, 'J', 1, [
    [cell(OUTER(), { rowSpan: 3 }), R(1), H(24)],
    [continued(), R(2), H(24)],
    [continued(), cell(INNER(), { rowSpan: 2 }), H(144)],
    [R(4), continued(), H(24)],
  ]),
  // K: J with its two merged columns swapped.
  mergeTable(11, 'K', 5, [
    [R(1), cell(OUTER(), { rowSpan: 3 }), H(24)],
    [R(2), continued(), H(24)],
    [cell(INNER(), { rowSpan: 2 }), continued(), H(144)],
    [continued(), R(4), H(24)],
  ]),
  // L: the 5-line cell over rows 1-2, the 8-line cell over rows 2-4.
  mergeTable(12, 'L', 9, [
    [cell(INNER(), { rowSpan: 2 }), R(1), H(24)],
    [continued(), cell(OUTER(), { rowSpan: 3 }), H(96)],
    [R(3), continued(), H(24)],
    [R(4), continued(), H(72)],
  ]),
  caption(3,
    'o: 8 lines (192 pt), i: 5 lines (120 pt), every a:tr@h 24 pt, every frame extent the row sum (96 pt).',
    'PowerPoint: J and K rows 24, 24, 144, 24 pt; L rows 24, 96, 24, 72 pt (J, K and L each paint 216 pt).',
    'The merged cells in L nest: the 5-line cell grows row 2 to 96 pt, then the 8-line cell grows its last row, row 4, to 72 pt.'),
];

// ── slide 2: the frame extent takes no part ──────────────────────────────────

const FRAMES = [72, 120, 48]; // equal to, larger than and smaller than the minima sum
const extentTable = (id, c1, grows, framePt) => frame(id, `Table ${grows ? 'growing' : 'fitting'} frame ${framePt} pt`, c1, c1 + 1, 2, framePt * PT, [
  row(label('r1'), H(24)),
  row(cell(para(grows ? lines('g', 3) : ['g1'])), H(grows ? 72 : 24)),
  row(label('r3'), H(24)),
]);
const slideExtent = () => [
  head(2, 'Row height: frame extent', [
    'Verify: row height is max(a:tr@h, text) whatever the frame extent: no slack is spread over the rows and a',
    'short frame shrinks none. Left three tables hold a 3-line cell; right three hold a 1-line cell.',
  ]),
  ...FRAMES.map((pt, i) => extentTable(10 + i, 1 + 2 * i, true, pt)),
  ...FRAMES.map((pt, i) => extentTable(13 + i, 7 + 2 * i, false, pt)),
  caption(3,
    'Frame extents left to right in each set: 72 pt (the minima sum), 120 pt (larger) and 48 pt (smaller).',
    'PowerPoint: left set rows 24, 72, 24 pt (120 pt painted); right set rows 24, 24, 24 pt (72 pt painted); the frame never matters.',
    'The right column of each table states the row height in pt.'),
];

// ── slide 3: line boxes ──────────────────────────────────────────────────────

const AVAG = { face: ARIAL, lead: 1600 };
const tallTable = (id, name, c1, middle, pt) => frame(id, `Table ${name}`, c1, c1 + 2, 2, SUM3, [
  row(label(name), H(24)),
  row(middle, H(pt)),
  row(blank(), H(24)),
]);
const slideLineBoxes = () => [
  head(3, 'Row height: line boxes', [
    'Verify: a row is as tall as the line boxes of its text; glyph ink that leaves the line box overflows the',
    'row and does not grow it. Arial 20 pt in every middle cell (an Office font, not embedded).',
  ]),
  tallTable(10, 'R', 1, cell(para(['AVAg', 'AVAg'], AVAG)), 32.6),
  tallTable(11, 'S', 4, cell(para([['H', { face: ARIAL }], ['g', { face: ARIAL, baseline: -30000 }]], { face: ARIAL, lead: null })), 24),
  tallTable(12, 'T', 7, cell(para(['ÂÊ'], { face: ARIAL, lead: 1400 })), 24),
  tallTable(13, 'U', 10, cell(para(['AVAg'], AVAG)), 24),
  caption(3,
    'R: two lines AVAg at exact 16 pt: PowerPoint rows 24, 32.6, 24 pt (the last line takes its painted line box, not 16 pt).',
    'S: H and a subscript g (baseline -30%), single spacing; T: accented capitals at exact 14 pt; U: one exact 16 pt line.',
    'PowerPoint: S, T and U rows 24, 24, 24 pt; the ink of the accents and the subscript may overflow the row.'),
];

// ── slide 4: spAutoFit has no effect in a table cell ─────────────────────────

const autoBody = (auto) => (auto ? '<a:bodyPr><a:spAutoFit/></a:bodyPr>' : '<a:bodyPr/>');
const autoTable = (id, name, c1, auto, paragraphs, pt) => frame(id, `Table ${name}`, c1, c1 + 1, 2, SUM3, [
  row(label(name), H(24)),
  row(cell(paragraphs, { body: autoBody(auto) }), H(pt)),
  row(blank(), H(24)),
]);
const slideAutoFit = () => {
  const contents = [
    ['A', para(['AVAg', 'AVAg'], AVAG), 32.6],
    ['B', para(['Hg'], { face: CAMBRIA_MATH, lead: null }), 24],
    ['C', para(['Hg'], { face: ARIAL, lead: null }), 24],
  ];
  return [
    head(4, 'Row height: spAutoFit', [
      'Verify: a cell with spAutoFit has the row height of the same cell without it; a Cambria Math line, whose',
      'design box is tall, is no taller than an Arial line. Arial and Cambria Math are Office fonts, not embedded.',
    ]),
    ...contents.flatMap(([name, paragraphs, pt], i) => [
      autoTable(10 + 2 * i, name, 1 + 4 * i, false, paragraphs, pt),
      autoTable(11 + 2 * i, `${name}2`, 3 + 4 * i, true, paragraphs, pt),
    ]),
    caption(3,
      'A: two exact 16 pt lines AVAg, B: Hg in Cambria Math, C: Hg in Arial, all 20 pt at single spacing except A.',
      'A2, B2 and C2 repeat A, B and C with a:spAutoFit in the cell a:bodyPr.',
      'PowerPoint: A and A2 rows 24, 32.6, 24 pt; B, B2, C and C2 rows 24, 24, 24 pt.'),
  ];
};

// ── slide 5: default tab stop ────────────────────────────────────────────────

// "AA" then a tab: the next default tab stop (1 in, no defTabSz) lies beyond
// the cell, so "BBB" wraps. Corpus font, so the wrap point is the viewer's.
const tabParagraph = () => `<a:p>${pPr({})}${run('AA\tBBB')}</a:p>`;
const tabTable = (id, name, c1, auto) => frame(id, `Table ${name}`, c1, c1 + 1, 2, SUM3, [
  row(label(name), blank()),
  row(cell(tabParagraph(), { body: autoBody(auto) }), blank()),
  row(blank(), blank()),
]);
const slideTab = () => [
  head(5, 'Row height: tab stops', [
    'Verify: D and D2 are identical, every line of the wrapped text has its own 24 pt line box and the middle',
    'row is as tall as the wrapped lines; the spAutoFit cell in D2 wraps at the same place as D.',
  ]),
  tabTable(10, 'D', 1, false),
  tabTable(11, 'D2', 3, true),
  caption(3,
    'The cell is 75 pt wide and holds AA, a tab and BBB at 20 pt. The next default tab stop (72 pt, no a:tabLst) leaves',
    'no room for BBB. D2 adds a:spAutoFit to the cell a:bodyPr: spAutoFit in a table cell lays out like a plain cell.',
    'PowerPoint: D and D2 rows equal; the wrapped height with this font is not recorded yet.'),
];

// ── slide 6: bullets ─────────────────────────────────────────────────────────

// pPr children order: lnSpc, spcBef, spcAft, buClr, buSzPct, buFont, buChar|buAutoNum.
const bullet = ({ pct, auto, face: bulletFace = ARIAL }) => (pct ? `<a:buSzPct val="${pct}"/>` : '')
  + `<a:buFont typeface="${bulletFace}"/>`
  + (auto ? '<a:buAutoNum type="arabicPeriod"/>' : '<a:buChar char="&#x2022;"/>');
const BULLETS = [
  ['P0', '<a:buNone/>'],
  ['P1', bullet({})],
  ['P2', bullet({ pct: 200000 })],
  ['P3', bullet({ pct: 300000 })],
  ['P4', bullet({ pct: 200000, auto: true })],
  ['P5', bullet({ pct: 200000, face: CAMBRIA_MATH })],
];
const slideBullets = () => [
  head(6, 'Row height: bullets', [
    'Verify: a bullet or number, however large, changes neither the row height nor the baseline of the text;',
    'its ink may overflow the row. All six middle lines sit on the same baseline. Arial and Cambria Math: Office fonts.',
  ]),
  ...BULLETS.map(([name, kind], i) => middleTable(10 + i, name, 1 + 2 * i, 2,
    cell(para(['Hg'], { face: ARIAL, lead: null, marL: PPTX.STEP, indent: -PPTX.STEP, bullet: kind })))),
  caption(3,
    'Hg, Arial 20 pt, single spacing, hanging indent of one grid module. P0 no bullet; P1 character bullet at the default size;',
    'P2 and P3 the same at 200 % and 300 %; P4 autonumber 1. at 200 %; P5 character bullet in Cambria Math at 200 %.',
    'PowerPoint: every table rows 24, 24, 24 pt.'),
];

// ── slides 7 and 8: cells that keep the earlier rule ─────────────────────────

const VERTICAL = ['vert', 'vert270', 'eaVert', 'wordArtVert', 'wordArtVertRtl', 'mongolianVert'];
const slideVertical = () => [
  head(7, 'Row height: vertical text', [
    'Verify: the viewer measures rotated and stacked cells by their box, not their laid-out extent, so it keeps the',
    'authored 24 pt rows here; PowerPoint heights for these cells are not recorded yet. No text overlaps another cell.',
  ]),
  ...VERTICAL.map((token, i) => middleTable(10 + i, `V${i + 1}`, 1 + 2 * i, 2,
    cell(para(['v1', 'v2']), { vert: token }))),
  caption(3,
    'Middle cell text v1 and v2 in a:tcPr@vert, in order: V1 vert, V2 vert270, V3 eaVert, V4 wordArtVert,',
    'V5 wordArtVertRtl, V6 mongolianVert. Every frame extent is the row sum (72 pt).',
    'PowerPoint: not recorded; to be taken from the reference PDFs.'),
];

const MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
const A14 = 'http://schemas.microsoft.com/office/drawing/2010/main';
const OMML = 'http://schemas.openxmlformats.org/officeDocument/2006/math';
// PowerPoint stores an equation as a14:m inside mc:AlternateContent; Cambria
// Math is the equation font (an Office font, named without embedding).
const EQUATION = `<a:p><mc:AlternateContent xmlns:mc="${MC}"><mc:Choice xmlns:a14="${A14}" Requires="a14"><a14:m>`
  + `<m:oMathPara xmlns:m="${OMML}"><m:oMath><m:r><a:rPr lang="${LANG.latin}" sz="${PPTX.TYPE.text.sz}" i="1"><a:latin typeface="${CAMBRIA_MATH}"/></a:rPr><m:t>1 in = 72 pt</m:t></m:r></m:oMath></m:oMathPara>`
  + `</a14:m></mc:Choice><mc:Fallback>${run('1 in = 72 pt')}</mc:Fallback></mc:AlternateContent>`
  + `<a:endParaRPr lang="${LANG.latin}" sz="${PPTX.TYPE.text.sz}"/></a:p>`;
const WARP = '<a:bodyPr><a:prstTxWarp prst="textInflate"><a:avLst/></a:prstTxWarp></a:bodyPr>';
const COLUMNS = `<a:bodyPr${attrs({ lIns: 0, tIns: 0, rIns: 0, bIns: 0, numCol: 2, spcCol: PPTX.GUTTER })}/>`;
const SHRINK = '<a:bodyPr><a:normAutofit fontScale="50000"/></a:bodyPr>';
// The reference PDFs (Windows and Mac) record W1 24, 24, 24 pt, flat text, and W3
// 24, 72, 24 pt, text at 20 pt: PowerPoint ignores the warp and the autofit of a
// cell, and so does the viewer. The slide still says otherwise; its text changes
// with the next export of the PDFs, which are bound to the bytes of the file.
const slideOther = () => [
  head(8, 'Row height: other earlier-rule cells', [
    'Verify: warped, shrink-to-fit and equation cells keep the authored 24 pt rows in the viewer. W2: a table cell',
    'ignores numCol; c1 and c2 stack in one full-width column and the row grows. Text stays inside its cell.',
  ]),
  middleTable(10, 'W1', 1, 3, cell(para(['Hg']), { body: WARP })),
  middleTable(11, 'W2', 4, 3, cell(para(['c1', 'c2']), { body: COLUMNS })),
  middleTable(12, 'W3', 7, 3, cell(para(lines('s', 3)), { body: SHRINK })),
  middleTable(13, 'W4', 10, 3, cell(EQUATION)),
  caption(3,
    'W1 WordArt: a:prstTxWarp textInflate. W2 two text columns, one gutter apart. W3 a:normAutofit, fontScale 50 %, three lines.',
    'W4 an equation, a14:m inside mc:AlternateContent, with a plain-text fallback. Every frame extent is the row sum (72 pt).',
    'PowerPoint: W2 rows 24, 48, 24 pt (numCol ignored); W1, W3 and W4 not recorded; to be taken from the reference PDFs.'),
];

// ── slide 9: a table painted below its frame ─────────────────────────────────

const slideBelowFrame = () => [
  head(9, 'Table below its frame', [
    'Verify: the painted table ends 72 pt below the outlined frame extent; selecting or following a link in any',
    'row, also those below the outline, must reach the table (hit testing uses the painted rows).',
  ]),
  // The outline marks the authored extent, three minima (72 pt).
  shape(3, 'Frame extent', { x: PPTX.x(1), y: TABLE_Y, cx: PPTX.w(1, 4), cy: SUM3 }, 'rect', '<a:noFill/>', line(PT, COLOR.accent)),
  frame(10, 'Table', 1, 4, 2, SUM3, [
    row(label('r1'), H(24)),
    row(cell(para(lines('o', 4))), H(96)),
    row(label('r3'), H(24)),
  ]),
  caption(4,
    'The accent outline is the graphic-frame extent: three rows of 24 pt, 72 pt. The middle cell holds four lines.',
    'PowerPoint paints rows 24, 96, 24 pt (144 pt): the bottom edge of the table is 72 pt below the frame.',
    'The frame extent is a stored size only; the painted rows are what the user sees and clicks.'),
];

// ── slide 10: first baseline in a 24 pt row ──────────────────────────────────

const slideBaseline = () => [
  head(10, 'Row height: first baseline', [
    'Verify: Hg in a 24 pt row; PowerPoint puts the first baseline 18.96 pt below the row top in Arial and in',
    'Cambria Math alike (a tall design box moves nothing). Arial and Cambria Math: Office fonts, not embedded.',
  ]),
  frame(10, 'Table Arial', 1, 3, 1, SUM3, [row(label(ARIAL)), row(cell(para(['Hg'], { face: ARIAL, lead: null }))), row(blank())]),
  frame(11, 'Table Cambria Math', 5, 7, 1, SUM3, [row(label(CAMBRIA_MATH)), row(cell(para(['Hg'], { face: CAMBRIA_MATH, lead: null }))), row(blank())]),
  caption(3,
    'Hg, 20 pt, single spacing, zero margins, middle row, a:tr@h 24 pt. PowerPoint: rows 24, 24, 24 pt in both tables;',
    'the baseline of the middle text is 18.96 pt below the top of that row (row top = frame top + 24 pt) in both.',
    'A viewer that places the baseline from the font ascent alone (about 19.5 pt for Arial, 13.4 pt for Cambria Math) is off.'),
];

export default {
  id: 'pptx-021',
  slug: 'table-row-height',
  format: 'pptx',
  title: 'Table row height',
  covers: [
    'ppt/slides/slide1.xml|a:tc@rowSpan',
    'ppt/slides/slide1.xml|a:tc@vMerge',
    'ppt/slides/slide1.xml|a:tcPr@marT',
    'ppt/slides/slide1.xml|a:tcPr@marB',
    'ppt/slides/slide1.xml|a:pPr>a:lnSpc',
    'ppt/slides/slide1.xml|a:p>a:br',
    'ppt/slides/slide1.xml|a:tcPr>a:lnL',
    'ppt/slides/slide1.xml|a:tcPr>a:lnR',
    'ppt/slides/slide1.xml|a:tcPr>a:lnT',
    'ppt/slides/slide1.xml|a:tcPr>a:lnB',
    'ppt/slides/slide1.xml|a:tr@h',
    'ppt/slides/slide1.xml|a:tblGrid>a:gridCol',
    'ppt/slides/slide1.xml|a:rPr@baseline',
    'ppt/slides/slide1.xml|a:bodyPr>a:spAutoFit',
    'ppt/slides/slide1.xml|a:pPr@marL',
    'ppt/slides/slide1.xml|a:pPr@indent',
    'ppt/slides/slide1.xml|a:pPr>a:buSzPct',
    'ppt/slides/slide1.xml|a:pPr>a:buFont',
    'ppt/slides/slide1.xml|a:pPr>a:buChar',
    'ppt/slides/slide1.xml|a:pPr>a:buAutoNum',
    'ppt/slides/slide1.xml|a:pPr>a:buNone',
    'ppt/slides/slide1.xml|a:tcPr@vert=vert',
    'ppt/slides/slide1.xml|a:tcPr@vert=eaVert',
    'ppt/slides/slide1.xml|a:tcPr@vert=wordArtVert',
    'ppt/slides/slide1.xml|a:tcPr@vert=wordArtVertRtl',
    'ppt/slides/slide1.xml|a:tcPr@vert=mongolianVert',
    'ppt/slides/slide1.xml|a:bodyPr>a:prstTxWarp',
    'ppt/slides/slide1.xml|a:prstTxWarp@prst=textInflate',
    'ppt/slides/slide1.xml|a:bodyPr@numCol',
    'ppt/slides/slide1.xml|a:bodyPr@spcCol',
    'ppt/slides/slide1.xml|a:bodyPr>a:normAutofit',
    'ppt/slides/slide1.xml|a:normAutofit@fontScale',
    'ppt/slides/slide1.xml|a:p>mc:AlternateContent',
    'ppt/slides/slide1.xml|mc:Choice>a14:m',
    'ppt/slides/slide1.xml|a14:m>m:oMathPara',
    'ppt/slides/slide1.xml|mc:AlternateContent>mc:Fallback',
    'ppt/slides/slide1.xml|p:spPr>a:ln',
    'ppt/presentation.xml|p:sldIdLst>p:sldId',
  ],
  parts: () => {
    const [first, ...rest] = [
      slideMerges(), slideExtent(), slideLineBoxes(), slideAutoFit(), slideTab(),
      slideBullets(), slideVertical(), slideOther(), slideBelowFrame(), slideBaseline(),
    ];
    if (rest.length + 1 !== SLIDES) throw new Error('slide count');
    return pptxPackage(first, { slides: rest });
  },
};
