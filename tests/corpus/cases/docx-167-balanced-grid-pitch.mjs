import { DOCX, FONT } from '../lib/grid.mjs';
import { docxPackage, header } from '../lib/docx.mjs';
import { esc } from '../lib/xml.mjs';

// The character pitch of a linesAndChars grid (w:docGrid, §17.6.5) under
// w:balanceSingleByteDoubleByteWidth (§17.15.3.3), charSpace 4096 (1pt) and
// -2048 (-0.5pt). Word adds the whole charSpace to a double-width character
// and half of it to a single-width one.
//   A. One run each of ideographs, kana, ideographic spaces and circled
//      digits (double width: the kana of Noto Sans JP are one em wide) and
//      of half-width kana with voicing marks, Latin-1 signs and accented
//      Latin letters (single width).
//   B. Japanese with half-width kana, wrapping naturally in two columns.
//   C. The text of B on the narrower grid.
const JA = `<w:rFonts w:ascii="${FONT.eastAsia}" w:eastAsia="${FONT.eastAsia}" w:hAnsi="${FONT.eastAsia}" w:hint="eastAsia"/><w:lang w:eastAsia="ja-JP"/>`;
const LA = `<w:rFonts w:ascii="${FONT.latin}" w:hAnsi="${FONT.latin}"/>`;
const r = (text, rPr) => `<w:r><w:rPr>${rPr}</w:rPr><w:t xml:space="preserve">${esc(text)}</w:t></w:r>`;
const IND_2 = `<w:ind w:right="${DOCX.LIVE_W - DOCX.colEnd(2)}"/>`;
const para = (runs, ind = '') => ({ kind: 'raw', height: NaN, xml: `<w:p><w:pPr>${ind}</w:pPr>${runs}</w:p>` });
const caption = (value) => ({ kind: 'p', style: 'caption', bold: true, lines: [value], before: 1, after: 1 });
const section = (charSpace) => ({ kind: 'section', type: 'continuous', docGrid: `<w:docGrid w:type="linesAndChars" w:linePitch="360" w:charSpace="${charSpace}"/>` });
const TEXT = '窓口の案内はｶﾞｲﾄﾞに、料金はﾘｽﾄに示す。①申込書を書き、②受付で番号をもらい、③呼ばれるまで待つ。書類はｺﾋﾟｰでもよい。';

export default {
  id: 'docx-167',
  slug: 'balanced-grid-pitch',
  format: 'docx',
  title: 'Character grid with balanced character widths',
  covers: [
    'word/settings.xml|w:compat>w:balanceSingleByteDoubleByteWidth',
    'word/document.xml|w:docGrid@w:type=linesAndChars',
    'word/document.xml|w:docGrid@w:charSpace',
  ],
  parts: () => docxPackage([
    ...header({
      id: 'docx-167',
      title: 'Character grid with balanced character widths',
      verify: [
        'Verify: in A the grid adds 1pt after ideographs, kana, wide',
        'spaces and circled digits, half of it after half-width kana,',
        'signs and Latin letters; the lines of C hold more than those of B.',
      ],
    }),
    section(4096),
    caption('A. Character pitch, charSpace 4096'),
    para(r('漢字漢字漢字漢字', JA)),
    para(r('かなカナかなカナ', JA)),
    para(r('漢\u3000字\u3000漢\u3000字字', JA)),
    para(r('①②③④⑤⑥⑦⑧', JA)),
    para(r('ｶﾞｷﾞｸﾞｹﾞｱｲｳｴ', JA)),
    para(r('±×÷°§±×÷', JA)),
    para(r('éàüöñéàü', LA)),
    caption('B. Natural wrap, charSpace 4096'),
    para(r(TEXT, JA), IND_2),
    { kind: 'p', lines: [' '] },
    section(-2048),
    caption('C. Natural wrap, charSpace -2048'),
    para(r(TEXT, JA), IND_2),
  ], {
    compat: '<w:balanceSingleByteDoubleByteWidth/>',
  }),
};
