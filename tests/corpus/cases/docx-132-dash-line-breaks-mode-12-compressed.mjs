import { dashLineBreaks } from './docx-130-dash-line-breaks.mjs';

// docx-130 in compatibility mode 12 with compressed punctuation: see that case
// for the rows and the rule.
export default dashLineBreaks({
  id: 'docx-132',
  slug: 'dash-line-breaks-mode-12-compressed',
  title: 'Dash breaks, mode 12',
  mode: 12,
  spacingControl: 'compressPunctuation',
  verify: [
    'Verify (mode 12, compressPunctuation): no line of A',
    'or B ends with a dash; every token starts line 2.',
    'In C the token is cut at the end of line 2, whatever',
    'character stands there.',
  ],
});
