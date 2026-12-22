import { headerOverFootnotedLine } from './docx-129-header-over-footnoted-line.mjs';

// docx-129 without a compatibility mode. Word (#2505, #2651) then keeps the
// repeated header above the line, which runs past the page edge, and does not
// repeat it on the next page. Where the note goes: compare the PDF.
export default headerOverFootnotedLine({
  id: 'docx-145',
  slug: 'header-over-footnoted-line-no-compat',
  title: 'Repeated header above a footnoted line, no compatibility mode',
  heading: 'Header, no compat mode',
  compat: false,
  verify: [
    'Verify: page 2 shows the table header; page 3 repeats',
    'it above the line, which runs past the page edge. No',
    'later page shows it.',
  ],
});
