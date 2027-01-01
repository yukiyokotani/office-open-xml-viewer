import { DOCX } from '../lib/grid.mjs';
import { R_NS, W, WML, docxPackage, header, run } from '../lib/docx.mjs';
import { XML_DECL } from '../lib/xml.mjs';

// The page a section starts on, and the empty page before it. ECMA-376
// §17.18.77 (oddPage, evenPage) and §17.6.12 (w:pgNumType w:start) do not say
// whether parity is that of the displayed number or of the sheet. Word decides
// from displayed numbers (#2658). With `prev` the number of the last page and
// `N` the first number of the section (w:start, else prev + 1):
//   - oddPage and evenPage raise an N of the wrong parity by one;
//   - with facing pages (w:evenAndOddHeaders) an empty page precedes a
//     nextPage, oddPage or evenPage section whose N has the parity of prev;
//   - without facing pages a restart only renumbers, and only a section that
//     continues the numbering gets an empty page for the skipped number.
// The empty page has no header or footer and takes no restarted number.
// docx-142 has facing pages, docx-143 has not; the sections are the same. The
// foot of every page shows its number with a PAGE field.
const SECTIONS = [
  { type: 'nextPage', start: 1, shows: 1 },
  { type: 'oddPage', start: 2, shows: 3 },
  { type: 'evenPage', start: 1, shows: 2 },
  { type: 'evenPage', shows: 4 },
  { type: 'nextPage', start: 6, shows: 6 },
  { type: 'nextPage', shows: 7 },
];
const FIELD_PAGE = '<w:fldSimple w:instr=" PAGE "><w:r><w:t>1</w:t></w:r></w:fldSimple>';
const footer = (kind) => XML_DECL + `<w:ftr ${W}><w:p><w:pPr><w:pStyle w:val="Caption"/></w:pPr>${run(`${kind} footer, page `)}${FIELD_PAGE}</w:p></w:ftr>`;
const REFS = '<w:footerReference w:type="default" r:id="rId3"/>';
const REFS_FACING = `${REFS}<w:footerReference w:type="even" r:id="rId4"/>`;

export function sectionPageParity({ id, slug, title, facing, verify }) {
  const page = { refs: facing ? REFS_FACING : REFS, footerDist: DOCX.FOOTER_DIST };
  const file = (part) => (facing || part === 'footer1' ? { [`word/${part}.xml`]: part } : {});
  const files = { ...file('footer1'), ...file('footer2') };
  return {
    id,
    slug,
    format: 'docx',
    title,
    covers: [
      ...(facing ? ['word/settings.xml|w:settings>w:evenAndOddHeaders', 'word/document.xml|w:footerReference@w:type=even'] : []),
      'word/document.xml|w:sectPr>w:pgNumType',
      'word/document.xml|w:pgNumType@w:start',
      'word/document.xml|w:type@w:val=oddPage',
      'word/document.xml|w:type@w:val=evenPage',
      'word/document.xml|w:type@w:val=nextPage',
      'word/footer1.xml|w:p>w:fldSimple',
    ],
    parts: () => docxPackage([
      ...header({ id, title, verify }),
      { kind: 'p', at: DOCX.rowLine(2), lines: ['Section 1. Page number 1.'] },
      ...SECTIONS.flatMap(({ type, start, shows }, i) => [
        { kind: 'section', type, ...page, pgNumType: start === undefined ? undefined : `<w:pgNumType w:start="${start}"/>` },
        { kind: 'p', bold: true, lines: [`Section ${i + 2}: ${type}, ${start === undefined ? 'numbering continues' : `w:start ${start}`}`] },
        { kind: 'p', lines: [`Page number ${shows}.`] },
      ]),
    ], {
      ns: [R_NS],
      firstSection: page,
      ...(facing ? { settings: '<w:evenAndOddHeaders/>' } : {}),
      parts: Object.fromEntries(Object.keys(files).map((path) => [path, footer(!facing ? 'Default' : path.includes('footer1') ? 'Odd' : 'Even')])),
      rels: Object.values(files).map((part, i) => [`rId${3 + i}`, 'footer', `${part}.xml`]),
      overrides: Object.fromEntries(Object.keys(files).map((path) => [path, `${WML}.footer+xml`])),
    }),
  };
}

export default sectionPageParity({
  id: 'docx-142',
  slug: 'section-page-parity-facing',
  title: 'Section starts, facing',
  facing: true,
  verify: [
    'Verify (facing pages): the foot of each page shows the',
    'number its text names. An empty page precedes sections',
    '2, 3, 5 and 6 and no other: 11 pages.',
  ],
});
