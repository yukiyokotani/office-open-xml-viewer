import { beforeAll, describe, expect, it } from 'vitest';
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

  it('shows the computed text in a table cell', async () => {
    const cell = (content: string) => '<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid>'
      + `<w:tr><w:tc><w:tcPr><w:tcW w:w="0" w:type="auto"/></w:tcPr>${content}</w:tc></w:tr></w:tbl><w:p/>`;
    expect((await texts(`${cell(`<w:p>${field('PAGEREF a')}</w:p>`)}${BREAK}${target('a')}`))[0]).toBe('2');
  });
});
