import { DOCX } from '../lib/grid.mjs';
import { R_NS, WML, W, docxPackage, header, run } from '../lib/docx.mjs';
import { XML_DECL } from '../lib/xml.mjs';
import { p } from '../lib/wml.mjs';

// PAGEREF (ECMA-376 §17.16.5.45) in a contents list and STYLEREF
// (§17.16.5.59) in a header. Every stored result is "stored", so a field that
// was not computed shows itself. The pages after the first are a section of
// their own with roman numbers from v (§17.6.12).
// STYLEREF names built-in headings by their number: the name of a heading
// style in the field is that of the language of the program.
const EXACT = `<w:spacing w:before="0" w:after="0" w:line="${DOCX.LINE}" w:lineRule="exact"/>`;
const mark = (type) => `<w:r><w:fldChar w:fldCharType="${type}"/></w:r>`;
const field = (code, result = run('stored')) => `${mark('begin')}<w:r><w:instrText xml:space="preserve"> ${code} </w:instrText></w:r>`
  + `${mark('separate')}${result}${mark('end')}`;
const TAB = `<w:tabs><w:tab w:val="right" w:leader="dot" w:pos="${DOCX.span(1, 2)}"/></w:tabs>`;
const entry = (label, code) => p(TAB + EXACT, `${run(`${label}\t`)}${field(code)}`);
const heading = (text, bookmark) => p(
  '<w:pStyle w:val="Heading1"/><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>',
  `<w:bookmarkStart w:id="${bookmark}" w:name="Part${bookmark}"/>${run(text)}<w:bookmarkEnd w:id="${bookmark}"/>`,
);
const line = (text) => p(EXACT, run(text));
const raw = (...xml) => ({ kind: 'raw', height: xml.length, xml: xml.join('') });

const HEADER = XML_DECL + `<w:hdr ${W}>` + p(
  '<w:pStyle w:val="Caption"/>',
  [run('Page '), field('PAGE'), run(', first: '), field('STYLEREF 1 \\n'), run(' '), field('STYLEREF 1'),
    run(', last: '), field('STYLEREF 1 \\l'), run(', term: '), field('STYLEREF Term')].join(''),
) + '</w:hdr>';

export default {
  id: 'docx-184',
  slug: 'page-and-style-references',
  format: 'docx',
  title: 'Page and style references',
  covers: [
    'word/document.xml|w:p>w:bookmarkStart',
    'word/document.xml|w:r>w:instrText',
    'word/document.xml|w:pgNumType@w:fmt=lowerRoman',
    'word/document.xml|w:rPr>w:rStyle',
    'word/header1.xml|w:r>w:instrText',
    'word/numbering.xml|w:lvl>w:lvlText',
  ],
  parts: () => docxPackage([
    ...header({
      id: 'docx-184',
      title: 'Page and style references',
      verify: [
        'Verify: no field reads "stored". The list gives 2, 2, v,',
        '5 and "on page 2". The headers give the first and the',
        'last part and the first term of their page. Page 1:',
        'Part 1 One, One, alpha. Page 2: Part 1 One, Two, alpha.',
        'Pages v and vi: Part 3 Three, Three, beta.',
      ],
    }),
    { ...raw(
      entry('One', 'PAGEREF Part1 \\h'), entry('Two', 'PAGEREF Part2 \\h'), entry('Three', 'PAGEREF Part3 \\h'),
      entry('Three, arabic', 'PAGEREF Part3 \\* Arabic'),
      p(TAB + EXACT, `${run('One, position\t')}${field('PAGEREF Part1 \\p', run('above'))}`),
    ), at: DOCX.rowLine(2) },
    { kind: 'p', lines: ['The parts begin on the next page.'] },
    { kind: 'section', type: 'nextPage', headerDist: DOCX.HEADER_DIST },
    raw(heading('One', 1), line('Part 1 and part 2 are on this page.'), heading('Two', 2)),
    { kind: 'p', runs: [run('Here is the term '), run('alpha', '<w:rStyle w:val="Term"/>'), run('.')], height: 1 },
    { kind: 'section', type: 'nextPage', headerDist: DOCX.HEADER_DIST, pgNumType: '<w:pgNumType w:fmt="lowerRoman" w:start="5"/>' },
    raw(heading('Three', 3)),
    { kind: 'p', runs: [run('Here is the term '), run('beta', '<w:rStyle w:val="Term"/>'), run('.')], height: 1 },
    { kind: 'p', pageBreakBefore: true, lines: ['No part begins on this page.'] },
  ], {
    ns: [R_NS],
    firstSection: { refs: '<w:headerReference w:type="default" r:id="rId3"/>', headerDist: DOCX.HEADER_DIST },
    styles: `<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:pPr>${EXACT}<w:outlineLvl w:val="0"/></w:pPr><w:rPr><w:b/></w:rPr></w:style>`
      + '<w:style w:type="character" w:customStyle="1" w:styleId="Term"><w:name w:val="Term"/><w:rPr><w:i/></w:rPr></w:style>',
    parts: {
      'word/header1.xml': HEADER,
      'word/numbering.xml': `${XML_DECL}<w:numbering ${W}><w:abstractNum w:abstractNumId="0"><w:multiLevelType w:val="singleLevel"/>`
        + '<w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:suff w:val="space"/><w:lvlText w:val="Part %1."/><w:lvlJc w:val="left"/></w:lvl>'
        + '</w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>',
    },
    rels: [['rId3', 'header', 'header1.xml'], ['rId4', 'numbering', 'numbering.xml']],
    overrides: { 'word/header1.xml': `${WML}.header+xml`, 'word/numbering.xml': `${WML}.numbering+xml` },
  }),
};
