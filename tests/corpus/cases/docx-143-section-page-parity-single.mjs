import { sectionPageParity } from './docx-142-section-page-parity-facing.mjs';

// docx-142 without facing pages: see that case for the sections and the rule.
export default sectionPageParity({
  id: 'docx-143',
  slug: 'section-page-parity-single',
  title: 'Section starts, single',
  facing: false,
  verify: [
    'Verify (no facing pages): the foot of each page shows',
    'the number its text names. Only section 5, which skips',
    'the number 3, has an empty page before it: 8 pages.',
  ],
});
