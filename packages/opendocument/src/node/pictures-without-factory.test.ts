// #2356: every Node session reads the pictures its model names without a
// canvas factory. OpenDocument text, spreadsheet and presentation input go
// through the same three sessions as their OOXML counterparts, with the same
// shape: open without `factory`, read the model's `imagePath`, `getImage`.
import { describe, expect, it } from 'vitest';
import { buildOdtFixture } from '../odt-fixture.js';
import { buildOdsFixture } from '../ods-fixture.js';
import { buildOdpFixture } from '../odp-fixture.js';
import { testOdpSource, testOdsSource, testOdtSource } from '../test-sources.js';
import { materializeDocxDocument, openDocxDocument, openPptxPresentation } from './node-facade.js';
import { openXlsxWorkbook } from './ods-facade.js';

const PICTURE = 'Pictures/p.svg';
const SVG = '<svg xmlns="http://www.w3.org/2000/svg" width="10" height="10"><rect width="10" height="10" fill="#f00"/></svg>';
const DRAW = 'xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" xmlns:xlink="http://www.w3.org/1999/xlink"';
const FRAME = `<draw:frame ${DRAW} svg:x="0cm" svg:y="0cm" svg:width="2cm" svg:height="2cm"><draw:image xlink:href="${PICTURE}"/></draw:frame>`;

type Picture = { imagePath?: string; mimeType?: string };

function picturePaths(value: unknown, found: string[] = []): string[] {
  if (value && typeof value === 'object') {
    const { imagePath } = value as Picture;
    if (typeof imagePath === 'string') found.push(imagePath);
    for (const child of Object.values(value)) picturePaths(child, found);
  }
  return found;
}

async function expectPicture(session: { getImage(path: string, mimeType?: string): Promise<Blob> }, paths: string[]) {
  expect(paths).toHaveLength(1);
  const blob = await session.getImage(paths[0]!, 'image/svg+xml');
  expect(blob.type).toBe('image/svg+xml');
  expect(await blob.text()).toBe(SVG);
}

describe('OpenDocument pictures without a canvas factory', () => {
  it('ODT: openDocxDocument without a factory serves getImage', async () => {
    const bytes = buildOdtFixture({
      body: `<text:p>${FRAME.replace('svg:x="0cm" svg:y="0cm"', 'text:anchor-type="as-char"')}x</text:p>`,
      extraFiles: [[PICTURE, SVG]],
    });
    const paths = picturePaths(await materializeDocxDocument(bytes, { odt: testOdtSource() }));
    const session = await openDocxDocument(bytes, { odt: testOdtSource() });
    try {
      expect('renderPage' in session).toBe(false);
      await expectPicture(session, paths);
    } finally {
      await session.close();
    }
    await expect(session.getImage(paths[0]!, 'image/svg+xml')).rejects.toThrow(/closed/);
  });

  it('ODS: openXlsxWorkbook without a factory keeps the cell picture readable', async () => {
    const bytes = buildOdsFixture({
      body: `<table:table table:name="S"><table:table-row><table:table-cell>${FRAME}</table:table-cell></table:table-row></table:table>`,
      extraFiles: [[PICTURE, SVG]],
    });
    const session = await openXlsxWorkbook(bytes, { ods: testOdsSource() });
    try {
      let paths: string[] = [];
      for await (const unit of session.worksheetRows(0)) {
        if (unit.kind === 'finished') paths = picturePaths(unit.worksheet);
      }
      await expectPicture(session, paths);
    } finally {
      await session.close();
    }
  });

  it('ODP: openPptxPresentation without a factory serves getImage', async () => {
    const bytes = buildOdpFixture({
      pages: `<draw:page draw:master-page-name="M">${FRAME}</draw:page>`,
      extraFiles: [[PICTURE, SVG]],
    });
    const session = await openPptxPresentation(bytes, { odp: testOdpSource() });
    try {
      // Exhausting slides() closes the session, so read within the pull.
      const slide = (await session.slides().next()).value;
      await expectPicture(session, picturePaths(slide));
    } finally {
      await session.close();
    }
  });
});
