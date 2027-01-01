import { COLOR } from '../lib/grid.mjs';
import { docxPackage, header } from '../lib/docx.mjs';
import { M_NS, SP, oMathPara } from '../lib/omml.mjs';
import { esc } from '../lib/xml.mjs';

// Run properties inside equations and the defaults of properties Word leaves
// out. The math runs and control properties here carry their own w:rPr, so the
// case writes them itself instead of through the module-wide size of omml.mjs.
// As Word writes them, all name the math font, and math text is italic.
const FONT = '<w:rFonts w:ascii="Cambria Math" w:hAnsi="Cambria Math"/>';
const look = (rPr, italic = '<w:i/>') => (rPr ? `<w:rPr>${FONT}${italic}${rPr}</w:rPr>` : '');
const r = (text, rPr = '', mRPr = '') => `<m:r>${mRPr ? `<m:rPr>${mRPr}</m:rPr>` : ''}${look(rPr, mRPr ? '' : undefined)}<m:t xml:space="preserve">${esc(text)}</m:t></m:r>`;
const v = (name, val) => `<m:${name} m:val="${val}"/>`;
const ctrl = (rPr) => `<m:ctrlPr>${look(rPr)}</m:ctrlPr>`;
const obj = (name, props, args) => `<m:${name}>${props ? `<m:${name}Pr>${props}</m:${name}Pr>` : ''}${args}</m:${name}>`;
const e = (x) => `<m:e>${x}</m:e>`;
const frac = (num, den, props = '') => obj('f', props, `<m:num>${num}</m:num><m:den>${den}</m:den>`);
const sz = (halfPoints) => `<w:sz w:val="${halfPoints}"/>`;
const ACCENT = `<w:color w:val="${COLOR.accent}"/>`;
const plain = v('sty', 'p');
const sum = (rPr, ctrlRPr) => obj('nary', v('chr', '∑') + v('limLoc', 'undOvr') + ctrl(ctrlRPr),
  `<m:sub>${r('k=1', rPr)}</m:sub><m:sup>${r('n', rPr)}</m:sup>${e(r('k', rPr))}`);

const line = (...xs) => ({ kind: 'p', lineAuto: true, runs: [oMathPara([xs])] });
const caption = (text) => ({ kind: 'p', style: 'caption', bold: true, lines: [text], before: 1 });
const roots = (size, control = size) => obj('d', ctrl(sz(control)), e(frac(r('a-b', sz(size)), r('2', sz(size)), ctrl(sz(control)))));
const arrow = (props) => obj('groupChr', v('chr', '→') + props, e(r('yields', sz(24))));

const BLOCKS = [
  ['Run size: w:sz 9, 12 and 24 pt; all brackets and bars have the first control size, 9 pt', [
    line(roots(18), r(SP), roots(24), r(SP), roots(48)),
  ]],
  // Word draws every object of an equation at the size of its first control.
  ['First control size: runs 12 pt, m:ctrlPr 9 then 12 then 24 pt; 24 then 12 then 9 pt', [
    ...[[18, 24, 48], [48, 24, 18]].map((controls) =>
      line(...controls.flatMap((control) => [roots(24, control), r(SP), sum(sz(24), sz(control)), r(SP)]))),
  ]],
  ['Run colour: one term; a whole fraction; the bar alone; a character style', [
    line(r('x+', sz(24)), r('y', ACCENT + sz(24)), r('=1', sz(24)), r(SP),
      r('1+', sz(24)), frac(r('a', ACCENT + sz(24)), r('b', ACCENT + sz(24)), ctrl(ACCENT + sz(24))), r(SP),
      frac(r('a', sz(24)), r('b', sz(24)), ctrl(ACCENT + sz(24)))),
    line(`<m:r><m:rPr>${plain}</m:rPr><w:rPr><w:rStyle w:val="Hint"/>${FONT}</w:rPr><m:t>Type equation here.</m:t></m:r>`),
  ]],
  ['Spaces and hyphens: math run, then m:nor', [
    line(r('x if x - 1 > 0', sz(24)), r(SP), r(' for non-zero x - 1 only', sz(24), '<m:nor/>')),
  ]],
  ['Arrow of m:groupChr: pos and vertJc top-top, top-bot, bot-top, bot-bot, both absent', [
    line(...[['top', 'top'], ['top', 'bot'], ['bot', 'top'], ['bot', 'bot'], []].flatMap(([pos, jc]) => [
      r('a', sz(24)), arrow(pos ? v('pos', pos) + v('vertJc', jc) : ''), r('b', sz(24)), r(SP)])),
  ]],
  ['Absent properties: m:bar pos (under), m:d sepChr (vertical line); then sepChr empty, ; and grow off', [
    line(obj('bar', '', e(r('x+y', sz(24)))), r(SP),
      ...['', '<m:sepChr m:val=""/>', v('sepChr', ';'), v('grow', 0)].flatMap((props) => [
        obj('d', props + ctrl(sz(24)), e(r('a', sz(24))) + e(frac(r('b', sz(24)), r('c', sz(24))))), r(SP)])),
  ]],
  ['Operators with spacing, then symbols without', [
    line(r('A∪B∩C, p∧q∨r⇔s≡t, f:X→Y, a⊕b⊗c', sz(24)), r(SP), r('∀x∂y∞∅∇z', sz(24))),
  ]],
];

export default {
  id: 'docx-171',
  slug: 'equation-run-properties',
  format: 'docx',
  title: 'Equation run properties',
  covers: [
    'word/document.xml|m:ctrlPr>w:rPr',
    'word/document.xml|m:r>w:rPr',
    'word/document.xml|m:groupChrPr>m:vertJc',
    'word/document.xml|m:dPr>m:grow',
    'word/document.xml|m:dPr>m:sepChr',
    'word/document.xml|m:rPr>m:nor',
  ],
  parts: () => docxPackage([
    ...header({
      id: 'docx-171',
      title: 'Equation run properties',
      verify: [
        'Verify: each run has its own size and colour; bars, brackets',
        'and sums have the size of the first control and their own',
        'colour; spaces are kept; a label on an arrow is in script size.',
      ],
    }),
    ...BLOCKS.flatMap(([title, lines]) => [caption(title), ...lines]),
  ], {
    ns: [M_NS],
    styles: '<w:style w:type="character" w:styleId="Hint"><w:name w:val="Hint"/>'
      + `<w:rPr>${ACCENT}${sz(24)}</w:rPr></w:style>`,
  }),
};
