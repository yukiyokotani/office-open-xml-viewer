import { beforeAll, describe, expect, it } from 'vitest';
import { createLayoutServices } from '../layout-runtime.js';
import { layoutSourceStore } from '../layout-source-model-adapter.js';
import { retainRenderWorkerDocumentLayout } from '../render-worker-layout.js';
import { initParser, oracleMeasureContext, paintedDocument } from '../test-support/painted-glyphs.test-support.js';
import { textRunsForPage } from '../text-run-projection.js';
import { pageStoryWork } from './shared-page-story.js';
import type { DocumentLayout } from './types.js';

beforeAll(() => initParser());

const NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
  + 'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
const OFFICE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const WORD = 'application/vnd.openxmlformats-officedocument.wordprocessingml';
const run = (text: string) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const mark = (type: string) => `<w:r><w:fldChar w:fldCharType="${type}"/></w:r>`;
const field = (instruction: string) => `${mark('begin')}<w:r><w:instrText xml:space="preserve"> ${instruction} </w:instrText></w:r>`
  + `${mark('separate')}${run('stored')}${mark('end')}`;
const p = (content: string, properties = '') => `<w:p><w:pPr>${properties}</w:pPr>${content}</w:p>`;
const head = (text: string) => p(run(text), '<w:pStyle w:val="H1"/>');
const BREAK = p('<w:r><w:br w:type="page"/></w:r>');
const cell = (content: string) => '<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="6000"/></w:tblGrid>'
  + `<w:tr><w:tc><w:tcPr><w:tcW w:w="6000" w:type="dxa"/></w:tcPr>${content}</w:tc></w:tr></w:tbl>`;
const reference = (kind: string, type: string, id: string) => `<w:${kind}Reference w:type="${type}" r:id="${id}"/>`;
const section = (properties: string, width = 12240) => p('', `<w:sectPr>${properties}<w:pgSz w:w="${width}" w:h="15840"/>`
  + '<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="0" w:footer="0" w:gutter="0"/></w:sectPr>');

/** The layout of main mode and that of the render worker's own store. */
async function layouts(
  body: string, last: string, stories: Readonly<Record<string, string>>, settings = '', compatibilityMode = 15,
): Promise<readonly DocumentLayout[]> {
  const names = Object.keys(stories);
  const { layout, model } = await paintedDocument(body, {
    section: last,
    relationships: `${names.map((name) => `<Relationship Id="${name}" Type="${OFFICE}/${name.slice(0, 6)}" Target="${name}.xml"/>`).join('')}`
      + `<Relationship Id="styles" Type="${OFFICE}/styles" Target="styles.xml"/>`,
    contentTypes: [...names.map((name) => [name, name.slice(0, 6)]), ['styles', 'styles']].map(([name, type]) => (
      `<Override PartName="/word/${name}.xml" ContentType="${WORD}.${type}+xml"/>`)).join(''),
    parts: {
      ...Object.fromEntries(names.map((name) => {
        const root = name.startsWith('header') ? 'hdr' : 'ftr';
        return [`word/${name}.xml`, `<w:${root} ${NS}>${stories[name]}</w:${root}>`];
      })),
      'word/styles.xml': `<w:styles ${NS}><w:style w:type="paragraph" w:styleId="H1"><w:name w:val="heading 1"/></w:style></w:styles>`,
      'word/settings.xml': `<w:settings ${NS}>${settings}<w:compat><w:compatSetting w:name="compatibilityMode" `
        + `w:uri="http://schemas.microsoft.com/office/word" w:val="${compatibilityMode}"/></w:compat></w:settings>`,
    },
  });
  const source = layoutSourceStore(model);
  const services = createLayoutServices(source, { measureContext: oracleMeasureContext() });
  return [layout, retainRenderWorkerDocumentLayout(source, services, 0).layoutVariants.defaultLayout];
}

const shown = (layout: DocumentLayout, story: 'header' | 'footer') => layout.pages.map((_page, index) => (
  textRunsForPage(layout, index, { scale: 1 }).filter(({ source }) => source?.story === story).map(({ text }) => text).join('')));

describe('a header or footer that many pages show', () => {
  const FIELDS = p(run('p') + field('PAGE')) + cell(p(run('n') + field('NUMPAGES'))) + p(run('s') + field('STYLEREF 1')) + p(run('.'));

  it('shows the fields of each page and the first and even stories of each section', async () => {
    const refs = reference('header', 'default', 'header1') + reference('header', 'first', 'header2')
      + reference('header', 'even', 'header3') + reference('footer', 'default', 'footer1') + '<w:titlePg/>';
    const x = p(run('x'));
    const body = `${head('A')}${BREAK}${x}${BREAK}${x}${section(refs)}`
      + `${head('B')}${BREAK}${head('C')}${BREAK}${x}${section('<w:titlePg/>')}`
      // A section with a number of its own, on a narrower page.
      + `${head('D')}${BREAK}${x}${section('<w:pgNumType w:fmt="lowerRoman" w:start="1"/>', 9000)}${x}`;
    const results = await layouts(body, '', {
      header1: FIELDS, header2: `${p(run('first'))}${FIELDS}`, header3: `${p(run('even'))}${FIELDS}`, footer1: FIELDS,
    }, '<w:evenAndOddHeaders/>');
    for (const layout of results) {
      expect(shown(layout, 'header')).toEqual([
        'firstp1n9sA.', 'evenp2n9sA.', 'p3n9sA.', 'firstp4n9sB.', 'p5n9sC.', 'evenp6n9sC.', 'pin9sD.', 'evenpiin9sD.', 'p3n9sD.',
      ]);
      expect(shown(layout, 'footer')).toEqual(['', '', 'p3n9sA.', '', 'p5n9sC.', '', 'pin9sD.', '', 'p3n9sD.']);
    }
    expect(results[1]).toEqual(results[0]);
  });

  it('names its text for the section and the page that show it', async () => {
    const [layout] = await layouts(`${p('')}${section(reference('header', 'default', 'header1'))}${BREAK}`, '', { header1: FIELDS });
    const stories = layout!.pages.map((_page, index) => new Set(textRunsForPage(layout!, index, { scale: 1 })
      .flatMap(({ source }) => (source?.story === 'header' ? [source.storyInstance] : []))));
    expect(stories.map((names) => names.size)).toEqual([1, 1, 1]);
    // Section 2 has two pages, with one story.
    expect(stories[1]).toEqual(stories[2]);
    expect(stories[0]).not.toEqual(stories[1]);
    const ids = layout!.pages.flatMap((page) => page.layers.header.map(({ id, flowDomainId }) => `${flowDomainId}|${id}`));
    expect(new Set(ids).size).toBe(ids.length);
    expect(ids.every((id) => !id.includes('shared'))).toBe(true);
  });

  it.each([14, 15])('cuts a long one at the displayed extent of mode %i on every page', async (mode) => {
    const long = Array.from({ length: 80 }, (_, index) => p(run(`${index},`))).join('');
    const [layout] = await layouts(`${p('')}${section(reference('header', 'default', 'header1'))}${BREAK}`, '', { header1: long }, '', mode);
    const texts = shown(layout!, 'header');
    expect(texts[0]!.startsWith('0,1,2,')).toBe(true);
    expect(texts[0]).not.toContain('79,');
    expect(new Set(texts).size).toBe(1);
  });

  it('is laid out once for each width and field text, whatever the number of its sections and pages', async () => {
    const work = async (content: string) => {
      const before = pageStoryWork.layouts;
      const body = Array.from({ length: 6 }, (_, index) => (
        `${BREAK}${section(index === 0 ? reference('header', 'default', 'header1') : '', index === 3 ? 9000 : undefined)}`)).join('');
      const results = await layouts(body, '', { header1: content });
      expect(results[0]!.pages.length).toBeGreaterThan(6);
      // Two paginations: main mode and the worker.
      return [(pageStoryWork.layouts - before) / 2, results[0]!.pages.length];
    };
    const plain = Array.from({ length: 70 }, (_, index) => p(run(`${index}`))).join('');
    expect((await work(plain))[0]).toBe(2);
    const [layoutsOfPages, pages] = await work(plain + FIELDS.replace('STYLEREF 1', 'PAGE'));
    // The page count is one pass more.
    expect(layoutsOfPages).toBeLessThanOrEqual(2 * pages!);
  });
});
