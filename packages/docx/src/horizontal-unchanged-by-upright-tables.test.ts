import { beforeAll, describe, expect, it } from 'vitest';
import {
  anchoredRectangle,
  footnoteReference,
  layOutPages,
  loadParser,
  P,
  paragraph,
  table,
} from './test-support/vertical-section-upright.test-support.js';

// The upright block table rule of vertical sections
// (`word-vertical-section-upright-block-table`) brought solver and note
// policies with it that only vertical body sections take: the hold pass of
// the paragraph anchor reflow, one reference to the note of a repeated
// header row, and a note part kept without a continuation notice that does
// not fit after it. A horizontal section keeps what it did before the rule;
// each case below is one where the two differ.

beforeAll(loadParser);

describe('a horizontal section is laid out as before the upright table rule', () => {
  it('fails closed when a drawing keeps moving its own text', () => {
    // A 140-character paragraph anchoring a 200 x 50 pt square-wrapped
    // rectangle 39 pt down its paragraph and 44 pt before its character: the
    // reflow does not settle, and only a vertical body takes the hold pass.
    const unsettled = paragraph('あ'.repeat(140)).replace(
      '</w:p>', `${anchoredRectangle(-44, 39, 200, 50, 'paragraph', 'character')}</w:p>`,
    ) + paragraph('あ'.repeat(40));
    expect(() => layOutPages('lrTb', [unsettled])).toThrow(/NON_CONVERGENCE/);
    // A header or footer, in mode 15: an earlier one leaves its text over the drawing.
    // That of a vertical section is not a vertical body either.
    for (const direction of ['lrTb', 'tbRl', 'tbLrV'] as const) {
      for (const story of ['header', 'footer'] as const) {
        const lay = (compatibilityMode: number) => () => layOutPages(
          direction, [P], 1, 360, undefined, undefined, { [story]: unsettled, compatibilityMode });
        expect(lay(15)).toThrow(/NON_CONVERGENCE/);
        expect(lay(14)).not.toThrow();
      }
    }
  });

  it('prints the note of a repeated header row on the page of the source row alone', () => {
    // 39 rows of at least 30 pt over two pages; row 1 is a header row
    // (w:tblHeader) holding a footnote reference.
    const noted = table(39, 30)
      .replace('<w:trPr>', '<w:trPr><w:tblHeader/>')
      .replace('A1</w:t></w:r></w:p>', `A1</w:t></w:r>${footnoteReference(1)}</w:p>`);
    expect(noted).toContain('<w:tblHeader/>');
    const pages = layOutPages('lrTb', [noted, P], 1, 360, undefined, undefined, { footnote: paragraph('note') });
    expect(pages).toHaveLength(2);
    expect(pages.map((page) => page.noteIds)).toEqual([['1'], []]);
  });

  it('cuts a continued note with its continuation notice', () => {
    // A footnote of 75 exact 20 pt paragraphs and a 730 pt continuation
    // notice: page 2 holds the one paragraph that fits before the notice,
    // not the paragraphs that would fit without it.
    const exact = paragraph('note').replace(
      '<w:spacing w:before="0" w:after="0"/>', '<w:spacing w:before="0" w:after="0" w:line="400" w:lineRule="exact"/>',
    );
    expect(exact).toContain('w:lineRule="exact"');
    const body = [P.replace('</w:p>', `${footnoteReference(1)}</w:p>`), P];
    const pages = layOutPages('lrTb', body, 1, 0, undefined, undefined, {
      footnote: exact.repeat(75), continueFootnotes: true, continuationNotice: true, continuationNoticeLinePt: 730,
    });
    expect(pages.length).toBeGreaterThan(2);
    expect(pages[1]!.noteParagraphs).toBe(1);
  });
});
