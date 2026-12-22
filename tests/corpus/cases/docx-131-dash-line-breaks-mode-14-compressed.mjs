import { dashLineBreaks } from './docx-130-dash-line-breaks.mjs';

// docx-130 in compatibility mode 14 with compressed punctuation: see that case
// for the rows and the rule.
export default dashLineBreaks({
  id: 'docx-131',
  slug: 'dash-line-breaks-mode-14-compressed',
  title: 'Dash breaks, mode 14',
  mode: 14,
  spacingControl: 'compressPunctuation',
  verify: [
    'Verify (mode 14, compressPunctuation): only the en',
    'dash (row 2 of A, B and C) ends a line. A token with',
    'another dash starts line 2; in C it is cut there at',
    'a letter.',
  ],
});
