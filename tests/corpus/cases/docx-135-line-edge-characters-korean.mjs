import { lineEdgeCharacters } from './docx-133-line-edge-characters-japanese.mjs';

// docx-133 with Korean as the document default East Asian language: see that
// case for the rows and the rule.
export default lineEdgeCharacters({
  id: 'docx-135',
  slug: 'line-edge-characters-korean',
  title: 'Line edges, ko-KR',
  language: 'ko-KR',
  verify: [
    'Verify (ko-KR): in A every mark starts line 2; in B 「',
    'ends line 1. In C rows 1-4 start line 2 with a word',
    'or (, rows 5 and 6 with the mark.',
  ],
});
