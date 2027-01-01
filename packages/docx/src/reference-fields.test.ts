import { beforeAll, describe, expect, it, vi } from 'vitest';
import { textRunsForPage } from './text-run-projection.js';
import { initParser, paintedDocument, withAdvances } from './test-support/painted-glyphs.test-support.js';

beforeAll(() => initParser());

const run = (text: string) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const mark = (type: string) => `<w:r><w:fldChar w:fldCharType="${type}"/></w:r>`;
const field = (instruction: string, stored = run('0')) => `${mark('begin')}<w:r><w:instrText xml:space="preserve"> ${instruction} </w:instrText></w:r>`
  + `${mark('separate')}${stored}${mark('end')}`;
const BREAK = '<w:p><w:r><w:br w:type="page"/></w:r></w:p>';
const target = (name: string, text = 'T') => `<w:p><w:bookmarkStart w:id="1" w:name="${name}"/>${run(text)}<w:bookmarkEnd w:id="1"/></w:p>`;

const laidOut = (body: string) => withAdvances(() => 0.5, () => paintedDocument(body, {}));
const pageTexts = ({ layout }: Awaited<ReturnType<typeof laidOut>>) => layout.pages.map((_page, index) =>
  textRunsForPage(layout, index, { scale: 1 }).map((item) => item.text).join(''));
const texts = async (body: string) => pageTexts(await laidOut(body));

describe('PAGEREF', () => {
  it.each([
    ['a complex field', field('PAGEREF a \\h')],
    ['a simple field', `<w:fldSimple w:instr=" PAGEREF a \\h ">${run('9')}</w:fldSimple>`],
    ['a stored result of several runs', field('PAGEREF a', run('1') + run('2'))],
    ['a quoted name', field('PAGEREF &quot;a&quot;')],
  ])('shows the page of its bookmark in our layout: %s', async (_name, content) => {
    expect(await texts(`<w:p>${content}</w:p>${BREAK}${BREAK}${target('a')}`)).toEqual(['3', '', 'T']);
  });

  it('finds a bookmark without regard to case', async () => {
    expect((await texts(`<w:p>${field('PAGEREF A')}</w:p>${BREAK}${target('a')}`))[0]).toBe('2');
  });

  describe('a bookmark outside the paragraphs of the pages', () => {
    const start = '<w:bookmarkStart w:id="1" w:name="a"/>';
    const end = '<w:bookmarkEnd w:id="1"/>';
    const paragraph = (text: string) => `<w:p>${run(text)}</w:p>`;
    const cell = (content: string, properties = '') => `<w:tc><w:tcPr>${properties}</w:tcPr>${content}</w:tc>`;
    const table = (rows: string) => `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>${rows}</w:tbl><w:p/>`;
    const row = (content: string) => `<w:tr>${content}</w:tr>`;
    const plain = row(cell(paragraph('x')) + cell(paragraph('x')));
    const hidden = `<w:p><w:pPr><w:rPr><w:vanish/></w:rPr></w:pPr>${start}<w:r><w:rPr><w:vanish/></w:rPr><w:t>h</w:t></w:r>${end}</w:p>`;
    const merged = (value: string) => cell(paragraph('m'), `<w:vMerge${value}/>`);
    // A page holds fewer than 90 of these rows.
    const rows = (last: string) => table(plain.repeat(90) + last + plain);
    it.each([
      ['between two paragraphs', `${BREAK}${start}${paragraph('T')}${end}`, 1],
      ['before a paragraph that goes on in the next page', `${BREAK}${start}${paragraph('T '.repeat(4000))}`, 1],
      ['in a block content control', `${BREAK}<w:sdt><w:sdtContent>${start}${paragraph('T')}</w:sdtContent></w:sdt>`, 1],
      ['before a table', `${BREAK}${start}${table(plain)}`, 1],
      ['between two rows', rows(start + row(cell(paragraph('T')) + cell(paragraph('x')))), undefined],
      ['before the first cell of a row', rows(row(start + cell(paragraph('T')) + cell(paragraph('x')))), undefined],
      ['before the second cell of a row', rows(row(cell(paragraph('x')) + start + cell(paragraph('T')))), undefined],
      ['in a cell, before a nested table', rows(row(cell(start + table(row(cell(paragraph('T'))))) + cell(paragraph('x')))), undefined],
      ['in a cell that goes on from the row before',
        rows(row(merged(' w:val="restart"') + cell(paragraph('x'))) + row(start + merged('') + cell(paragraph('T')))), undefined],
      ['in a hidden paragraph', `${BREAK}${hidden}${paragraph('T')}`, 1],
    ])('%s', async (_name, content, page) => {
      const shown = await texts(`<w:p>${field('PAGEREF a', run('77'))}${run('|')}</w:p>${content}`);
      expect(shown[0]!.split('|')[0]).toBe(String((page ?? shown.findIndex((text) => text.includes('T'))) + 1));
      expect(shown.length).toBeGreaterThan(1);
    });

    it.each([
      ['no content', `${start}${end}`],
      ['a page break', `${start}${BREAK}${paragraph('T')}`],
      ['a page break after a hidden paragraph', `${hidden}${BREAK}${paragraph('T')}`],
    ])('keeps the stored result where %s follows', async (_name, content) => {
      expect((await texts(`<w:p>${field('PAGEREF a', run('77'))}</w:p>${content}`))[0]).toBe('77');
    });
  });

  it('keeps the stored result where the bookmark is in a paragraph of two pages', async () => {
    const broken = `<w:p>${run('U')}<w:r><w:br w:type="page"/></w:r><w:bookmarkStart w:id="1" w:name="a"/>${run('T')}<w:bookmarkEnd w:id="1"/></w:p>`;
    expect(await texts(`<w:p>${field('PAGEREF a', run('7'))}</w:p>${broken}`)).toEqual(['7U', 'T']);
  });

  it('keeps the stored result of an unknown bookmark', async () => {
    expect(await texts(`<w:p>${field('PAGEREF nowhere \\h', run('17'))}</w:p>${target('a')}`)).toEqual(['17T']);
  });

  const deleted = (text: string) => `<w:del w:id="8" w:author="x"><w:r><w:delText>${text}</w:delText></w:r></w:del>`;
  const inserted = (text: string) => `<w:ins w:id="9" w:author="x">${run(text)}</w:ins>`;
  it('replaces the inserted text of a tracked result, not the deleted one', async () => {
    const shown = await texts(`<w:p>${field('PAGEREF a', deleted('7') + inserted('8'))}</w:p>${BREAK}${target('a')}`);
    expect(shown[0]!.replace('7', '')).toBe('2');
  });

  it.each([
    ['\\# 00', '09'], ['\\* Ordinal', '9th'], ['\\* ROMAN', 'IX'], ['', '2-1'],
  ])('keeps the stored result of a number that is not computed: %s', async (switches, stored) => {
    expect((await texts(`<w:p>${field(`PAGEREF a ${switches}`, run(stored))}</w:p>${BREAK}${target('a')}`))[0]).toBe(stored);
  });

  it('finds a bookmark in a repeated header row on its first page', async () => {
    const row = (content: string, header = '') => `<w:tr>${header}<w:tc><w:tcPr/>${content}</w:tc></w:tr>`;
    const table = `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid>${row(target('a'), '<w:trPr><w:tblHeader/></w:trPr>')}`
      + `${row(`<w:p>${run('x')}</w:p>`).repeat(90)}</w:tbl><w:p/>`;
    expect((await texts(`<w:p>${field('PAGEREF a', run('9'))}</w:p>${BREAK}${table}`))[0]).toBe('2');
  });

  it('takes the number format and the restarted number of the section of its target', async () => {
    const section = (numbering: string) => `<w:sectPr><w:pgSz w:w="6000" w:h="6000"/><w:pgNumType ${numbering}/></w:sectPr>`;
    const body = `<w:p>${field('PAGEREF a')}${run(' ')}${field('PAGEREF a \\* Arabic')}${run(' ')}${field('PAGEREF b')}</w:p>`
      + `<w:p><w:pPr>${section('w:fmt="decimal"')}</w:pPr></w:p>`
      + `${target('a')}<w:p><w:pPr>${section('w:fmt="lowerRoman" w:start="4"')}</w:pPr></w:p>`
      + `${target('b')}<w:p><w:pPr>${section('w:fmt="upperLetter" w:start="2"')}</w:pPr></w:p><w:p/>`;
    expect((await texts(body))[0]).toBe('iv 4 B');
  });

  it('writes the relative position of `\\p` where the stored result has those words', async () => {
    const body = `<w:p>${field('PAGEREF a \\p', run('above'))}</w:p>${target('a')}<w:p>${field('PAGEREF a \\p', run('below'))}</w:p>`
      + `${BREAK}<w:p>${field('PAGEREF a \\p', run('above'))}|${field('PAGEREF a \\p', run('oben'))}</w:p>`;
    expect(await texts(body)).toEqual(['belowTabove', 'on page 1oben']);
  });

  it('breaks lines with the computed text', async () => {
    const wide = field('PAGEREF a', run('1'.repeat(400)));
    const { layout } = await laidOut(`<w:p>${wide}</w:p>${BREAK}${target('a')}`);
    const block = layout.pages[0]!.layers.body[0]!;
    expect(block.kind === 'paragraph' && block.lines.length).toBe(1);
    expect(pageTexts({ layout } as Awaited<ReturnType<typeof laidOut>>)).toEqual(['2', 'T']);
  });

  it('ends, the same way each time, where the text moves its own target', async () => {
    // Page viii is wide enough to wrap the first line and to move the target
    // to page ix, which is short and brings it back: no text fits its page.
    const size = '<w:sectPr><w:pgSz w:w="2000" w:h="4600"/><w:pgMar w:top="200" w:bottom="200" w:left="100" w:right="100"/>'
      + '<w:pgNumType w:fmt="lowerRoman" w:start="8"/></w:sectPr>';
    const shown: string[] = [];
    for (let filler = 10; filler < 22; filler += 1) {
      const body = `<w:p>${field('PAGEREF a', run('ix'))}${run(` ${'a'.repeat(14)}`)}</w:p>`
        + `${`<w:p>${run('x')}</w:p>`.repeat(filler)}${target('a')}${size}`;
      const first = await texts(body);
      expect(await texts(body)).toEqual(first);
      const page = first.findIndex((text) => text.includes('T'));
      shown.push(`${first[0]!.split(' ')[0]}@${['viii', 'ix'][page]}`);
    }
    expect([...new Set(shown)]).toEqual(['viii@viii', 'ix@viii', 'ix@ix']);
  });

  it.each([
    ['a footnote', 'footnote', 0], ['a footnote that goes on in the next page', 'footnote', 60], ['an endnote', 'endnote', 0],
  ])('shows the computed text in %s', async (_name, kind, lines) => {
    const ns = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
    const note = `<w:p>${run('N')}${field('PAGEREF a', run('777'))}</w:p>${`<w:p>${run('n')}</w:p>`.repeat(lines)}<w:p>${field('PAGEREF a', run('777'))}${run('E')}</w:p>`;
    const { layout } = await withAdvances(() => 0.5, () => paintedDocument(
      `<w:p>${field('PAGEREF a', run('777'))}${run('R')}<w:r><w:${kind}Reference w:id="2"/></w:r></w:p>${BREAK}<w:p/>${BREAK}${target('a')}`, {
        relationships: `<Relationship Id="f" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/${kind}s" Target="${kind}s.xml"/>`,
        contentTypes: `<Override PartName="/word/${kind}s.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.${kind}s+xml"/>`,
        // As a document that a viewer loads.
        allowFootnoteContinuation: true,
        parts: { [`word/${kind}s.xml`]: `<w:${kind}s ${ns}><w:${kind} w:id="2">${note}</w:${kind}></w:${kind}s>` },
      }));
    const shown = pageTexts({ layout } as Awaited<ReturnType<typeof laidOut>>);
    const page = shown.findIndex((text) => text.includes('T')) + 1;
    expect(shown[0]).toMatch(new RegExp(`^${page}R`));
    expect(shown.join('')).toContain(`N${page}`);
    expect(shown.join('')).toContain(`${page}E`);
    expect(shown.join('')).not.toContain('777');
  });

  // Every kind of text that can stand beside a result without a space.
  describe.each([
    ['a no-break hyphen', '<w:r><w:noBreakHyphen/></w:r>', '-'],
    ['a no-break hyphen with text', '<w:r><w:noBreakHyphen/><w:t>x</w:t></w:r>', '-x'],
    ['text with a no-break hyphen', '<w:r><w:t>x</w:t><w:noBreakHyphen/></w:r>', 'x-'],
    ['text', run('x'), 'x'],
    ['an optional hyphen', `<w:r><w:softHyphen/></w:r>${run('x')}`, 'x'],
    // The text of a run has no tab.
    ['a tab', '<w:r><w:tab/></w:r>', ''],
    ['a symbol', '<w:r><w:sym w:font="Arial" w:char="002B"/></w:r>', '+'],
    ['a line break', '<w:r><w:cr/></w:r>', ''],
  ])('beside %s', (_name, mark_, shown) => {
    const page = field('PAGEREF a', run('7'));
    it.each([
      ['two fields', page + mark_ + page, `2${shown}2`],
      ['text before', run('p') + mark_ + page, `p${shown}2`],
      ['fields in a hyperlink', `<w:hyperlink w:anchor="a">${page}${mark_}${page}</w:hyperlink>`, `2${shown}2`],
      ['fields in another field', field('HYPERLINK \\l &quot;a&quot;', page) + mark_ + field('TOC \\h', page), `2${shown}2`],
      ['a simple field', `<w:fldSimple w:instr="PAGEREF a">${run('7')}</w:fldSimple>${mark_}${page}`, `2${shown}2`],
    ])('replaces only the result: %s', async (_place, content, expected) => {
      const text = (await texts(`<w:p>${content}</w:p>${BREAK}${target('a')}`))[0]!;
      expect(text.replaceAll('\u00ad', '')).toBe(expected);
    });
  });

  it('replaces only the result where a no-break hyphen opens it or its fields share one run', async () => {
    const opened = field('PAGEREF a', '<w:r><w:noBreakHyphen/><w:t>7</w:t></w:r>');
    expect((await texts(`<w:p>${run('p')}${opened}</w:p>${BREAK}${target('a')}`))[0]).toBe('p2');
    const char = (type: string) => `<w:fldChar w:fldCharType="${type}"/>`;
    const one = `${char('begin')}<w:instrText>PAGEREF a</w:instrText>${char('separate')}<w:t>7</w:t>${char('end')}`;
    expect((await texts(`<w:p><w:r>${one}<w:noBreakHyphen/>${one}</w:r></w:p>${BREAK}${target('a')}`))[0]).toBe('2-2');
  });

  it('keeps a no-break hyphen beside a result on the line of the result', async () => {
    const page = field('PAGEREF a', run('7'));
    const { layout } = await laidOut(`<w:p>${run('m '.repeat(200))}${page}<w:r><w:noBreakHyphen/></w:r>${page}</w:p>${BREAK}${target('a')}`);
    for (const [index] of layout.pages.entries()) {
      for (const block of layout.pages[index]!.layers.body) {
        if (block.kind !== 'paragraph') continue;
        for (const line of block.lines) {
          const text = (line.placements as readonly { text?: string }[]).map((item) => item.text ?? '').join('');
          expect(text).not.toMatch(/^-|-$/);
        }
      }
    }
  });

  it('leaves the runs of a document without a reference field as they are', async () => {
    const hyphen = '<w:r><w:noBreakHyphen/></w:r>';
    const { model } = await laidOut(`<w:p>${field('REF a', run('7'))}${hyphen}${run('p')}${hyphen}</w:p>`
      + `<w:p>${field('PAGEREF a', run('7'))}</w:p><w:p>${run('q')}${hyphen}</w:p>`);
    const runs = (model as unknown as { body: { runs: { text: string }[] }[] }).body.map((block) => block.runs?.map(({ text }) => text));
    expect(runs.slice(0, 3)).toEqual([['7-', 'p-'], ['7'], ['q-']]);
    expect(JSON.stringify(model)).not.toMatch(/ocked/);
  });

  describe('a locked field (w:fldLock)', () => {
    const lock = (content: string) => content.replace('w:fldCharType="begin"', 'w:fldCharType="begin" w:fldLock="true"')
      .replace('<w:fldSimple', '<w:fldSimple w:fldLock="1"');
    const complex = field('PAGEREF a', run('7'));
    const simple = `<w:fldSimple w:instr="PAGEREF a">${run('7')}</w:fldSimple>`;
    it.each([
      ['a complex field', lock(complex), '7'],
      ['a simple field', lock(simple), '7'],
      ['beside equal ones that are not locked', `${lock(complex)}|${complex}|${lock(simple)}|${simple}`.replaceAll('|', run('|')), '7|2|7|2'],
      ['w:fldLock="false"', complex.replace('"begin"', '"begin" w:fldLock="false"'), '2'],
      ['a field in the result of a locked one', lock(field('TOC \\h', complex + simple)), '77'],
      ['a field after a locked one', lock(field('REF a', run('r'))) + complex, 'r2'],
    ])('keeps its stored result: %s', async (_name, content, expected) => {
      expect((await texts(`<w:p>${content}</w:p>${BREAK}${target('a')}`))[0]).toBe(expected);
    });

    it('computes PAGE and NUMPAGES', async () => {
      const numbers = ['PAGE', 'NUMPAGES'].map((name) => lock(field(name, run('7')))
        + lock(`<w:fldSimple w:instr="${name}">${run('7')}</w:fldSimple>`)).join('');
      expect((await texts(`<w:p>${numbers}</w:p>${BREAK}${target('a')}`))[0]).toBe('1122');
    });
  });

  it('shows the computed text in a table cell', async () => {
    const cell = (content: string) => '<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid>'
      + `<w:tr><w:tc><w:tcPr><w:tcW w:w="0" w:type="auto"/></w:tcPr>${content}</w:tc></w:tr></w:tbl><w:p/>`;
    expect((await texts(`${cell(`<w:p>${field('PAGEREF a')}</w:p>`)}${BREAK}${target('a')}`))[0]).toBe('2');
  });
});

const head = (text: string, more = '') => `<w:p><w:pPr><w:pStyle w:val="H1"/>${more}</w:pPr>${text && run(text)}</w:p>`;
const STYLES = [
  '<w:style w:type="paragraph" w:styleId="H1"><w:name w:val="heading 1"/></w:style>',
  '<w:style w:type="paragraph" w:styleId="X9"><w:name w:val="Kapitel Titel"/><w:aliases w:val="Two,Three"/></w:style>',
  '<w:style w:type="paragraph" w:styleId="berschrift2"><w:name w:val="heading 2"/></w:style>',
  '<w:style w:type="character" w:styleId="Tm"><w:name w:val="Term"/></w:style>',
].join('');
const term = (text: string) => `<w:r><w:rPr><w:rStyle w:val="Tm"/></w:rPr><w:t xml:space="preserve">${text}</w:t></w:r>`;
const level = (n: number, format: string, text: string) => `<w:lvl w:ilvl="${n}"><w:start w:val="1"/><w:numFmt w:val="${format}"/><w:lvlText w:val="${text}"/></w:lvl>`;
const NUMBERING = '<w:abstractNum w:abstractNumId="0">' + level(0, 'decimal', 'Chapter %1:') + level(1, 'decimal', '%1.%2.')
  + level(2, 'lowerLetter', '(%3)') + level(3, 'bullet', '*') + '</w:abstractNum><w:abstractNum w:abstractNumId="1">'
  + level(0, 'upperRoman', 'Article %1.') + level(1, 'decimalZero', 'Section %1.%2') + level(2, 'lowerLetter', '%3)')
  + '</w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num><w:num w:numId="2"><w:abstractNumId w:val="1"/></w:num>';
const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
const numbered = (list: number, ilvl: number) => `<w:numPr><w:ilvl w:val="${ilvl}"/><w:numId w:val="${list}"/></w:numPr>`;

const KINDS = ['header', 'styles', 'numbering', 'endnotes'];

/** Header of each page, for a header paragraph with the given content. */
async function headers(content: string, body: string, own = (text: string) => text.split('§')[1]!): Promise<string[]> {
  const part = (kind: string) => `application/vnd.openxmlformats-officedocument.wordprocessingml.${kind}+xml`;
  const { layout } = await withAdvances(() => 0.5, () => paintedDocument(body, {
    section: `<w:headerReference w:type="default" r:id="h"/>`,
    relationships: KINDS.map((kind, index) =>
      `<Relationship Id="${'hsne'[index]}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/${kind}" Target="${kind}.xml"/>`).join(''),
    contentTypes: KINDS.map((kind) =>
      `<Override PartName="/word/${kind}.xml" ContentType="${part(kind)}"/>`).join(''),
    parts: {
      'word/header.xml': `<w:hdr ${W}><w:p>${run('§')}${content}${run('§')}</w:p></w:hdr>`,
      'word/styles.xml': `<w:styles ${W}>${STYLES}</w:styles>`,
      'word/endnotes.xml': `<w:endnotes ${W}><w:endnote w:id="1">${`<w:p>${run('note')}</w:p>`.repeat(90)}</w:endnote></w:endnotes>`,
      'word/numbering.xml': `<w:numbering ${W}>${NUMBERING}</w:numbering>`,
    },
  }));
  return layout.pages.map((_page, index) => textRunsForPage(layout, index, { scale: 1 })
    .map((item) => item.text).join('')).map(own);
}
const styleref = (argument: string) => field(`STYLEREF ${argument}`, run('stored'));

describe('STYLEREF in a header', () => {
  const PAGES = `<w:p/>${BREAK}${head('A')}${head('B')}${BREAK}<w:p/>${BREAK}${head('')}${head('C')}`;
  it.each([
    ['first', '"heading 1"', ['A', 'A', 'B', '']],
    ['last', '1 \\l', ['A', 'B', 'B', 'C']],
    ['position', '1 \\p', ['A', 'A', 'B', '']],
    ['unused style', '"heading 2"', ['stored', 'stored', 'stored', 'stored']],
  ])('names the %s paragraph of the style on each page', async (_name, argument, expected) => {
    expect(await headers(styleref(argument), PAGES)).toEqual(expected);
  });

  it('shows a field without stored result, a simple field and one in a table cell', async () => {
    const bare = `${mark('begin')}<w:r><w:instrText> STYLEREF 1 </w:instrText></w:r>`;
    const cell = `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc><w:tcPr/>${head('A')}</w:tc></w:tr></w:tbl><w:p/>`;
    expect(await headers(`${bare}${mark('end')}${run('|')}${bare}${mark('separate')}${mark('end')}${run('|')}`
      + `<w:fldSimple w:instr="STYLEREF 1">${run('stored')}</w:fldSimple>`, cell)).toEqual(['A|A|A']);
  });

  it('keeps the separator between two fields', async () => {
    expect(await headers(`${styleref('1')}<w:r><w:noBreakHyphen/></w:r>${styleref('1 \\l')}`, `${head('A')}${head('B')}`)).toEqual(['A-B']);
  });

  it('keeps the stored result of a locked field beside an equal one', async () => {
    const lock = 'w:fldLock="true"';
    const locked = styleref('1').replace('"begin"', `"begin" ${lock}`);
    const simple = (attribute: string) => `<w:fldSimple w:instr="STYLEREF 1" ${attribute}>${run('stored')}</w:fldSimple>`;
    const empty = `<w:r><w:fldChar w:fldCharType="begin" ${lock}/></w:r><w:r><w:instrText>STYLEREF 1</w:instrText></w:r>${mark('end')}`;
    expect(await headers([locked, styleref('1'), simple(lock), simple(''), empty].join(run('|')), head('A')))
      .toEqual(['stored|A|stored|A|']);
  });

  it('leaves out w:sym characters, which the font of the field does not have, and no other text', async () => {
    const symbol = '<w:r><w:sym w:font="Symbol" w:char="F061"/></w:r>';
    const heading = head('A').replace('</w:p>', `${symbol}${run('b\uf012')}</w:p>`);
    expect(await headers(styleref('1'), heading)).toEqual(['Ab\uf012']);
  });

  it('reads the field name without regard to case, also in an instruction of several runs', async () => {
    const divided = (...parts: string[]) => mark('begin') + parts.map((part) => `<w:r><w:instrText xml:space="preserve">${part}</w:instrText></w:r>`).join('');
    const body = `${head('A')}${BREAK}${head('B')}`;
    expect(await headers(field('styleref 1', run('stored')), body)).toEqual(['A', 'B']);
    expect(await headers(`<w:fldSimple w:instr="StyleRef 1">${run('stored')}</w:fldSimple>`, body)).toEqual(['A', 'B']);
    expect(await headers(`${divided(' STY', 'LEREF ', '1 ')}${mark('separate')}${run('stored')}${mark('end')}`, body)).toEqual(['A', 'B']);
    expect(await headers(`${divided(' Style', 'ref 1')}${mark('end')}`, body)).toEqual(['A', 'B']);
  });

  it.each([
    ['"HEADING 1"', 'A'], ['"1"', 'A'], ['\u201cheading 1\u201d', 'A'], ['Heading 1', 'stored'], ['H1', 'stored'],
    ['"kapitel titel"', 'K'], ['Three', 'K'], ['X9', 'stored'], ['"Überschrift 2"', 'U'], ['1 \\* Upper', 'A'], ['1 \\* Caps', 'stored'],
  ])('reads the style name %s', async (argument, expected) => {
    const body = `${head('A')}<w:p><w:pPr><w:pStyle w:val="X9"/></w:pPr>${run('K')}</w:p><w:p><w:pPr><w:pStyle w:val="berschrift2"/></w:pPr>${run('U')}</w:p>`;
    expect(await headers(styleref(argument.replaceAll('"', '&quot;')), body)).toEqual([expected]);
  });

  it('replaces a stored result with a line break', async () => {
    expect(await headers(field('STYLEREF 1', `${run('Old')}<w:r><w:br/></w:r>${run('T')}`), `${head('A')}${BREAK}${head('B')}`)).toEqual(['A', 'B']);
  });

  it('shows nothing in the instruction of another field', async () => {
    const nested = `${mark('begin')}<w:r><w:instrText> IF </w:instrText></w:r>${mark('begin')}<w:r><w:instrText>STYLEREF 1</w:instrText></w:r>${mark('end')}`
      + `<w:r><w:instrText> = "x" "y" "z" </w:instrText></w:r>${mark('separate')}${run('RES')}${mark('end')}`;
    expect(await headers(nested, head('A'))).toEqual(['RES']);
  });

  it('is computed in a text box of the header', async () => {
    const box = '<w:r><w:pict xmlns:v="urn:schemas-microsoft-com:vml"><v:shape style="width:200pt;height:40pt" type="#_x0000_t202"><v:textbox><w:txbxContent>'
      + `<w:p>${styleref('1')}</w:p></w:txbxContent></v:textbox></v:shape></w:pict></w:r>`;
    const shown = await headers(box, `${head('A')}${BREAK}${head('B')}`, (text) => text);
    expect(shown.map((text) => text.replace(/[^AB]/g, ''))).toEqual(['AA', 'BB']);
    expect(shown.join('')).not.toContain('stored');
  });

  it('names the last paragraph on the pages that endnotes add', async () => {
    const shown = await headers(styleref('1'), `${head('A')}${head('B')}<w:p>${run('x')}<w:r><w:endnoteReference w:id="1"/></w:r></w:p>`);
    expect(new Set(shown.slice(1))).toEqual(new Set(['B']));
    expect(shown.length).toBeGreaterThan(1);
  });

  it('keeps the texts of each page in the text boxes of the body', async () => {
    const box = '<w:r><w:pict xmlns:v="urn:schemas-microsoft-com:vml"><v:shape style="width:200pt;height:40pt" type="#_x0000_t202"><v:textbox><w:txbxContent>'
      + `<w:p>${field('PAGEREF a', run('7'))}</w:p></w:txbxContent></v:textbox></v:shape></w:pict></w:r>`;
    const shown = await texts(`<w:p>${box}</w:p>${BREAK}<w:p>${box}</w:p>${target('a')}`);
    expect(shown.map((text) => text.replace(/[^\d]/g, ''))).toEqual(['2', '2']);
  });

  it('adds nothing to the model of a document without such a header field', async () => {
    const { model } = await laidOut(`${head('A', numbered(1, 0))}<w:p>${styleref('1')}${term('t')}</w:p>`);
    expect(JSON.stringify(model)).not.toMatch(/__(?:styleReferences|referenceNumbers|characterStyleId)/);
  });

  it('joins the texts of the document and of the page, also in a text box', async () => {
    const both = `${field('PAGEREF a')}${styleref('1')}`;
    const box = '<w:r><w:pict xmlns:v="urn:schemas-microsoft-com:vml"><v:shape style="width:200pt;height:40pt" type="#_x0000_t202"><v:textbox><w:txbxContent>'
      + `<w:p>${both}</w:p></w:txbxContent></v:textbox></v:shape></w:pict></w:r>`;
    const body = `${head('A')}${BREAK}${head('B')}${target('a')}`;
    expect(await headers(both, body)).toEqual(['2A', '2B']);
    const boxes = await headers(box, body, (text) => text.replace(/[^2AB]/g, ''));
    expect(boxes.map((text) => [...text].sort().join(''))).toEqual(['2AA', '2BB']);
  });

  it('names the texts of the document in the cache keys of its stories, and does not repeat them', async () => {
    const box = '<w:r><w:pict xmlns:v="urn:schemas-microsoft-com:vml"><v:shape style="width:200pt;height:40pt" type="#_x0000_t202"><v:textbox><w:txbxContent>'
      + `<w:p>${run('box')}</w:p></w:txbxContent></v:textbox></v:shape></w:pict></w:r>`;
    const stringify = JSON.stringify;
    const keys: string[] = [];
    const spy = vi.spyOn(JSON, 'stringify').mockImplementation(((...args: Parameters<typeof JSON.stringify>) => {
      const text = stringify(...args);
      if (typeof text === 'string' && /"(?:header|endnote|textbox)"|^\["note"/.test(text)) keys.push(text);
      return text;
    }) as typeof JSON.stringify);
    try {
      const pages = await headers(run('H'), `<w:p>${field('PAGEREF a')}<w:r><w:endnoteReference w:id="1"/></w:r>${box}</w:p>${BREAK}${target('a')}`);
      expect(pages.length).toBeGreaterThan(2);
    } finally { spy.mockRestore(); }
    // Keys of stories; the model itself is written with its fields.
    const own = keys.filter((key) => key.includes('"PAGEREF a":'));
    expect(keys.length).toBeGreaterThan(5);
    expect(own).toEqual([]);
  });

  it('shows the page of a bookmark in a header', async () => {
    expect(await headers(field('PAGEREF a'), `<w:p/>${BREAK}${target('a')}`)).toEqual(['2', '2']);
  });

  it('shows a paragraph with a page break in it whole', async () => {
    const body = `<w:p><w:pPr><w:pStyle w:val="H1"/></w:pPr>${run('a')}<w:r><w:br w:type="page"/></w:r>${run('b')}</w:p>`;
    expect(await headers(styleref('1'), body)).toEqual(['ab', 'ab']);
  });

  it('joins the runs of one character style', async () => {
    const body = `<w:p>${run('x ')}${term('ter')}${term('m A')}${run(' y ')}${term('term B')}</w:p>${BREAK}<w:p/>`;
    expect(await headers(`${styleref('Term')}|${styleref('Term \\l')}`.replace('|', run('|')), body)).toEqual(['term A|term B', 'term B|term B']);
  });

  it('takes the text without deletions and hidden text, cut at 255 characters', async () => {
    const body = `<w:p><w:pPr><w:pStyle w:val="H1"/></w:pPr>${run('a')}<w:r><w:rPr><w:vanish/></w:rPr><w:t>hidden</w:t></w:r>`
      + `<w:del w:id="1" w:author="x"><w:r><w:delText>gone</w:delText></w:r></w:del><w:r><w:br/></w:r>${run('b'.repeat(300))}</w:p>`;
    expect((await headers(styleref('1'), body))[0]).toBe(`a ${'b'.repeat(253)}`);
  });

  it.each([
    [1, 0, ['Chapter 1:', 'Chapter 1:', 'Chapter 1:', '1', '1:', '1:']],
    [1, 1, ['1.1', '1.1', '1.1', '1.1', '1.1', '1.1']],
    [1, 2, ['(a)', '1.1(a)', '1.1(a)', 'a', '(a)', '1.1(a)']],
    [2, 0, ['Article I', 'Article I', 'Article I', 'I', 'I', 'I']],
    [2, 1, ['Section I.01', 'Section I.01', 'Section I.01', 'I.01', 'I.01', 'I.01']],
    [2, 2, ['a)', 'Section I.01a)', 'Section I.01a)', 'a', 'a)', 'I.01a)']],
    [1, 3, ['stored', 'stored', 'stored', '0', 'stored', 'stored']],
    [0, 0, ['0', '0', '0', '0', '0', '0']],
  ])('shows the number of list %i, level %i', async (list, ilvl, expected) => {
    const body = Array.from({ length: ilvl + 1 }, (_, at) => at === ilvl ? head('T', list ? numbered(list, at) : '')
      : `<w:p><w:pPr>${numbered(list, at)}</w:pPr>${run('o')}</w:p>`).join('');
    const switches = ['\\n', '\\r', '\\w', '\\s', '\\n \\t', '\\w \\t'];
    expect((await headers(switches.map((name) => styleref(`1 ${name}`)).join(run('|')), body))[0]!.split('|')).toEqual(expected);
  });

  it('reserves the height of the shown text, and ends where that moves the text away', async () => {
    const large = field('STYLEREF 1 \\l', '<w:r><w:rPr><w:sz w:val="72"/></w:rPr><w:t>stored</w:t></w:r>');
    const seen = new Set<string>();
    for (let filler = 44; filler < 70; filler += 2) {
      const body = `${head('A')}${`<w:p>${run('x')}</w:p>`.repeat(filler)}${head('long '.repeat(20))}<w:p/>`;
      const first = await headers(large, body);
      expect(await headers(large, body)).toEqual(first);
      seen.add(first.map((text) => text[0]).join(''));
    }
    expect(seen).toEqual(new Set(['l', 'll', 'A', 'Al']));
  });

  it('names a paragraph of the page itself where the texts exchange but its own needs no more room', async () => {
    const large = field('STYLEREF 1 \\l', '<w:r><w:rPr><w:sz w:val="72"/></w:rPr><w:t>stored</w:t></w:r>');
    const lines = (count: number) => `<w:p>${run('x')}</w:p>`.repeat(count);
    const body = `${lines(18)}${head('A')}${lines(38)}${head('B '.repeat(61))}${lines(59)}${head('C')}${lines(2)}`;
    const shown = await headers(large, body, (text) => text);
    expect(shown.length).toBeGreaterThan(2);
    let last = '';
    for (const text of shown) {
      const [, header, page] = text.split('§');
      last = page!.match(/[ABC]/g)?.at(-1) ?? last;
      expect(header![0]).toBe(last);
    }
  });
});
