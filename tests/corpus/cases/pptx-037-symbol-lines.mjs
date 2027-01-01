import { PPTX } from '../lib/grid.mjs';
import { field, header, pptxPackage, textBox } from '../lib/pptx.mjs';

// Lines with a character of a symbol font (a:rPr/a:sym), as PowerPoint writes
// for the arrow it makes of "-->". The symbol font counts for the line beside
// the Latin one, and the other lines of the box keep their places. Line
// spacing is 100%, for an exact one hides most of the difference.
const ARROW = '\uf0df';
const box = (id, name, at, texts, { font = () => 'Wingdings', size, autofit = false } = {}) => {
  let n = 0;
  return textBox(id, name, at, texts.map((text) => ({ style: 'text', text })))
    .replaceAll(/<a:lnSpc>.*?<\/a:lnSpc>/g, '<a:lnSpc><a:spcPct val="100000"/></a:lnSpc>')
    .replaceAll(/<a:r><a:rPr([^>]*)\/><a:t>([^<]*)~([^<]*)<\/a:t><\/a:r>/g, (_, attributes, before, after) => {
      const run = (text) => text && `<a:r><a:rPr${attributes}/><a:t>${text}</a:t></a:r>`;
      const symbol = size ? attributes.replace(/ sz="\d+"/, ` sz="${size}"`) : attributes;
      return `${run(before)}<a:r><a:rPr${symbol}><a:sym typeface="${font(n++)}" pitchFamily="2" charset="2"/></a:rPr><a:t>${ARROW}</a:t></a:r>${run(after)}`;
    })
    .replace('<a:noAutofit/>', autofit ? '<a:spAutoFit/>' : '<a:noAutofit/>');
};
const FONTS = ['Wingdings', 'Wingdings 2', 'Wingdings 3', 'Webdings', 'Symbol'];
const cell = (i, row) => ({ ...field(1 + 3 * i, 3 + 3 * i, row, row), cy: 6 * PPTX.LINE });

export default {
  id: 'pptx-037',
  slug: 'symbol-lines',
  format: 'pptx',
  title: 'Symbols in lines of text',
  covers: [
    'ppt/slides/slide1.xml|a:rPr>a:sym',
    'ppt/slides/slide1.xml|a:bodyPr>a:spAutoFit',
  ],
  parts: () => pptxPackage([
    header({
      id: 'pptx-037',
      title: 'Symbols in lines',
      verify: [
        'Verify: the first lines of the upper row stand at one height, and so do the third lines of its first',
        'three boxes; a symbol moves its own line by less than a point, only the larger one opens its line.',
      ],
    }),
    box(3, 'No symbol', cell(0, 2), ['First line', 'Second line', 'Third line']),
    box(4, 'Autofit', cell(1, 2), ['First line', 'Second ~', 'Third line'], { autofit: true }),
    box(5, 'Alone', cell(2, 2), ['First line', '~', 'Third line']),
    box(6, 'Larger', cell(3, 2), ['First line', 'Second ~', 'Third line'], { size: 1.5 * PPTX.TYPE.text.sz }),
    box(7, 'Fonts', { ...field(1, 6, 3, 3), cy: 10 * PPTX.LINE }, FONTS.map((name) => `${name} ~`), { font: (n) => FONTS[n] }),
    textBox(8, 'Caption', field(7, 12, 3, 3), [
      { style: 'caption', text: 'Upper row: no symbol; Wingdings in the second line, a:spAutoFit; the symbol alone; the symbol 1.5 times as large.' },
      { style: 'caption', text: 'Lower row: code F0DF of the five symbol fonts, one in each line.' },
    ]),
  ]),
};
