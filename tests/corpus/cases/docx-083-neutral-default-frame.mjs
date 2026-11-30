import { DOCX } from '../lib/grid.mjs';
import { docxPackage, header } from '../lib/docx.mjs';
import { p, r } from '../lib/wml.mjs';

// A neutral default frame (issue #2344): styles.xml carries
// w:docDefaults/w:pPrDefault/w:pPr/w:framePr w:w="0" w:h="0" with no position.
// Every ordinary paragraph inherits it and must flow and wrap normally (not
// one character per line, not a frame). The composer writes the default
// styles part, so the case patches that one element into it.
//   A. Ordinary paragraphs: a long wrapping one at full width, one in columns 1-2.
//   B. Controls, each with its own w:framePr in the body, which does become a
//      real frame: B1 positive w:w (two columns), B2 positive w:h (three
//      baselines, exact), B3 w:xAlign right. The paragraph after each frame
//      wraps around it.
const { LINE, colStart, span } = DOCX;
const caption = (text, extra = {}) => ({ kind: 'p', style: 'caption', bold: true, lines: [text], ...extra });
const raw = (xml) => ({ kind: 'raw', height: NaN, xml });
const PROSE = 'Ordinary text under the neutral default frame wraps at the live width. '
  + 'A4 is 210 mm by 297 mm, one inch is 25.4 mm and one point is 1/72 inch. '
  + 'The paragraph keeps its lines whole; no frame is created.';
const FRAME_BASE = 'w:wrap="around" w:vAnchor="text" w:hAnchor="margin"';
const frame = (id, attrs, text) => raw(p(`<w:framePr ${attrs}/>`, r(text)));
const after = (id) => raw(p('', r(`${id}: text after the frame, wrapped around it when the frame is real. ${PROSE}`)));

export default {
  id: 'docx-083',
  slug: 'neutral-default-frame',
  format: 'docx',
  title: 'Neutral default frame',
  covers: [
    'word/styles.xml|w:pPr>w:framePr',
    'word/styles.xml|w:framePr@w:w',
    'word/styles.xml|w:framePr@w:h',
    'word/document.xml|w:pPr>w:framePr',
    'word/document.xml|w:framePr@w:xAlign=right',
    'word/document.xml|w:framePr@w:hRule=exact',
  ],
  parts: () => {
    const pkg = docxPackage([
      ...header({
        id: 'docx-083',
        title: 'Neutral default frame',
        verify: [
          'Verify: A wraps as plain text; B1-B3 are frames',
          'with text wrapped around them.',
        ],
      }),
      caption('A. Ordinary paragraphs, default frame w:w 0, w:h 0', { at: DOCX.rowLine(2) }),
      { kind: 'p', text: PROSE },
      { kind: 'p', text: PROSE, cols: [1, 2] },
      caption('B. Controls: own w:framePr makes a real frame', { before: 1 }),
      frame('B1', `w:w="${span(3, 4)}" ${FRAME_BASE} w:x="${colStart(3)}"`, 'B1 frame: w:w two columns'),
      after('B1'),
      frame('B2', `w:h="${3 * LINE}" w:hRule="exact" ${FRAME_BASE} w:x="${colStart(3)}"`, 'B2 frame: w:h three baselines'),
      after('B2'),
      frame('B3', `${FRAME_BASE} w:xAlign="right"`, 'B3 frame: xAlign right'),
      after('B3'),
    ]);
    const open = '<w:pPrDefault><w:pPr>';
    const styles = pkg['word/styles.xml'];
    if (!styles.includes(open)) throw new Error('docDefaults pPrDefault not found');
    pkg['word/styles.xml'] = styles.replace(open, `${open}<w:framePr w:w="0" w:h="0"/>`);
    return pkg;
  },
};
