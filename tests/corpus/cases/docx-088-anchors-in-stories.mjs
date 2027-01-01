import { COLOR, DOCX } from '../lib/grid.mjs';
import { A_NS, MC_NS, WPS_NS, WP_NS } from '../lib/drawing.mjs';
import { R_NS, W, WML, docxPackage, header, run } from '../lib/docx.mjs';
import { textBoxRun, vmlPicture, vmlSquare, vmlTextBox } from '../lib/draw-anchors.mjs';
import { png } from '../lib/png.mjs';
import { VML_NS, p, r, spacing } from '../lib/wml.mjs';
import { XML_DECL } from '../lib/xml.mjs';

// Drawings inside stories that cannot float: a text box story and a footnote
// story. Word rejects DrawingML anchors (wp:anchor) in those stories: it
// reports that drawing objects cannot be inserted into text boxes, callouts,
// comments, footnotes or endnotes, and does not open the file. Only VML
// shapes are valid there, so every case is VML. Word lays such a shape out at
// its run, so the line grows to the object and the lines after it move down.
//   A. wps text box; its story holds a VML v:shape with absolute margins,
//      relative to the text (mso-position-*-relative:text).
//   B. The same shape relative to the margin (mso-position-*-relative:margin).
//   C. VML text box (v:textbox); its story holds a v:shape with v:imagedata.
//   D. Footnotes 1 and 2: a VML shape relative to the margin, and one
//      relative to the text, in the footnote story.
const at = DOCX.rowLine;
const { emu, colStart, span, lineTop, LINE } = DOCX;
const SQUARE = 2 * LINE; // 24 pt: two baselines, so the grown line is visible
const BOX = { x: colStart(3), w: span(3, 4), h: 9 * LINE };
const RULE = '<w:pBdr><w:top w:val="single" w:sz="8" w:space="11" w:color="000000"/></w:pBdr>';
const SINGLE = spacing(LINE, 'auto'); // single spacing: a line may grow to its content
const ABS = { x: colStart(2), y: 3 * LINE }; // the offsets a floating layout would honour (42.5 mm, 36 pt)
const frame = png(32, 32, [COLOR.paper, COLOR.ink, COLOR.accent], [[0, 0, 32, 2, 1], [0, 30, 32, 2, 1], [0, 0, 2, 32, 1], [30, 0, 2, 32, 1], [8, 8, 16, 16, 2]]);

const storyLines = (first, mid, after) => `<w:txbxContent>${[
  p(RULE + SINGLE, r(first) + mid + r(after)),
  p(SINGLE, r('Second line: it starts below the grown first line.')),
  p(SINGLE, r('Third line: the story text keeps flowing.')),
].join('')}</w:txbxContent>`;
const STORY_A = storyLines('Before ', vmlSquare({ id: 1021, x: ABS.x, y: ABS.y, size: SQUARE }), ' after the VML shape.');
const STORY_B = storyLines('Before ', vmlSquare({ id: 1031, x: ABS.x, y: ABS.y, size: SQUARE, rel: 'margin' }), ' after the VML shape.');
const STORY_C = `<w:txbxContent>${[
  p(RULE + SINGLE, r('VML text box: first line.')),
  p(SINGLE, r('Picture in the story: ') + vmlPicture({ id: 1071, rId: 'rId6', size: SQUARE }) + r(' then text.')),
  p(SINGLE, r('Last line: this text still shows.')),
].join('')}</w:txbxContent>`;

const cap = (head, lines) => [run(head, '<w:b/>'), '<w:r><w:br/></w:r>', ...lines.flatMap((l) => [run(l), '<w:r><w:br/></w:r>'])].slice(0, -1);
const row = (n, box, head, lines) => ({
  kind: 'p', style: 'caption', at: at(n), cols: [1, 2], height: lines.length + 1, runs: [box, ...cap(head, lines)],
});

const NOTE_REF = '<w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr>';
const STYLES = '<w:style w:type="character" w:styleId="FootnoteReference"><w:name w:val="footnote reference"/><w:rPr><w:vertAlign w:val="superscript"/></w:rPr></w:style>'
  + `<w:style w:type="paragraph" w:styleId="FootnoteText"><w:name w:val="footnote text"/><w:basedOn w:val="Normal"/><w:rPr><w:sz w:val="${DOCX.TYPE.caption.sz}"/></w:rPr></w:style>`;
const noteP = (n, content, after) => `<w:p><w:pPr><w:pStyle w:val="FootnoteText"/>${SINGLE}</w:pPr><w:r>${NOTE_REF}<w:footnoteRef/></w:r>${content}</w:p>`
  + `<w:p><w:pPr><w:pStyle w:val="FootnoteText"/>${SINGLE}</w:pPr>${r(after)}</w:p>`;
const FOOTNOTES = XML_DECL + `<w:footnotes ${[W, R_NS, WP_NS, A_NS, WPS_NS, MC_NS, ...VML_NS].join(' ')}>`
  + '<w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote>'
  + '<w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>'
  + `<w:footnote w:id="1">${noteP(1, r(' Note 1: before ') + vmlSquare({ id: 1041, x: ABS.x, y: ABS.y, size: SQUARE, rel: 'margin' }) + r(' after the VML shape.'), 'Note 1, second paragraph: below the grown line.')}</w:footnote>`
  + `<w:footnote w:id="2">${noteP(2, r(' Note 2: before ') + vmlSquare({ id: 1051, x: ABS.x, y: ABS.y, size: SQUARE }) + r(' after the VML shape.'), 'Note 2, second paragraph: below the grown line.')}</w:footnote>`
  + '</w:footnotes>';

export default {
  id: 'docx-088',
  slug: 'anchors-in-stories',
  format: 'docx',
  title: 'Anchors in text boxes and notes',
  covers: [
    'word/document.xml|wps:txbx>w:txbxContent',
    'word/document.xml|wp:anchor>wp:wrapNone',
    'word/document.xml|w:txbxContent>w:p',
    'word/document.xml|w:pict>v:shapetype',
    'word/document.xml|w:pict>v:shape',
    'word/document.xml|v:shape>v:textbox',
    'word/document.xml|v:textbox>w:txbxContent',
    'word/document.xml|v:shape>v:imagedata',
    'word/footnotes.xml|w:footnote>w:p',
    'word/footnotes.xml|w:pict>v:shape',
  ],
  parts: () => docxPackage([
    ...header({
      id: 'docx-088',
      title: 'Anchors in text boxes and notes',
      verify: [
        'Verify: in A-C and in both notes every VML square or frame',
        'sits inline at its run, its line grows and the next',
        'lines move down; no object floats off to a side.',
      ],
    }),
    row(2, textBoxRun({ id: 1, name: 'Text box A', ...BOX, y: lineTop(at(2)), story: STORY_A }),
      'A. VML shape in a wps text box', [
        'The story holds a v:shape with position:absolute,',
        'margin-left 42.5 mm, margin-top 36 pt, relative to',
        'the text. Verify: the cyan square stands inline',
        'between "Before" and "after", 24 pt tall; line 2',
        'starts below it. Nothing is drawn at 42.5 mm / 36 pt.',
      ]),
    row(3, textBoxRun({ id: 4, name: 'Text box B', ...BOX, y: lineTop(at(3)), story: STORY_B }),
      'B. The same shape, relative to the margin', [
        'As A, with mso-position-horizontal-relative and',
        'mso-position-vertical-relative set to margin.',
        'Verify: as A, the square stands inline.',
      ]),
    row(4, vmlTextBox({ id: 1061, ...BOX, y: lineTop(at(4)), story: STORY_C }),
      'C. VML text box with a picture', [
        'The v:textbox story holds a v:shape with v:imagedata.',
        'Verify: all three story lines show; the framed',
        'picture sits inline on line 2 between the texts.',
      ]),
    {
      kind: 'p', style: 'caption', at: at(5), cols: [1, 2], height: 5,
      runs: [run('D. Anchors in notes', '<w:b/>'), '<w:r><w:br/></w:r>',
        run('Notes 1 and 2 (page foot) hold the margin shape of B and'), `<w:r>${NOTE_REF}<w:footnoteReference w:id="1"/></w:r>`,
        '<w:r><w:br/></w:r>', run('the text shape of A'), `<w:r>${NOTE_REF}<w:footnoteReference w:id="2"/></w:r>`,
        run('. Verify: each note shows'), '<w:r><w:br/></w:r>', run('its square inline, the line grown, and the second'), '<w:r><w:br/></w:r>',
        run('paragraph below it.')],
    },
  ], {
    ns: [R_NS, WP_NS, A_NS, WPS_NS, MC_NS, ...VML_NS],
    styles: STYLES,
    settings: '<w:footnotePr><w:footnote w:id="-1"/><w:footnote w:id="0"/></w:footnotePr>',
    parts: { 'word/footnotes.xml': FOOTNOTES, 'word/media/image1.png': frame },
    rels: [['rId3', 'footnotes', 'footnotes.xml'], ['rId6', 'image', 'media/image1.png']],
    overrides: { 'word/footnotes.xml': `${WML}.footnotes+xml` },
    defaults: { png: 'image/png' },
  }),
};
