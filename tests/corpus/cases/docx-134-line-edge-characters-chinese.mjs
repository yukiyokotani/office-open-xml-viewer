import { lineEdgeCharacters } from './docx-133-line-edge-characters-japanese.mjs';

// docx-133 with Simplified Chinese as the document default East Asian
// language: see that case for the rows and the rule. Word was not measured for
// the last row of A (w:kinsoku off between characters) in this language.
export default lineEdgeCharacters({
  id: 'docx-134',
  slug: 'line-edge-characters-chinese',
  title: 'Line edges, zh-CN',
  language: 'zh-CN',
  verify: [
    'Verify (zh-CN): in A 。 … ℃ take the character before',
    'them down; ・ ー っ start a line. In B 「 starts line 2.',
    'In C rows 1-4 start line 2 with a word or (, rows 5',
    'and 6 with the mark. Last row of A: compare the PDF.',
  ],
});
