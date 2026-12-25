import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { announcements } from './lib/announcements';

const articlePage = readFileSync(new URL('./pages/announcements/[slug].astro', import.meta.url), 'utf8');
const releaseVersion = JSON.parse(readFileSync(new URL('../../package.json', import.meta.url), 'utf8')).version as string;
const bundleSizePage = readFileSync(new URL('./pages/bundle-size.astro', import.meta.url), 'utf8');
const productionPage = readFileSync(new URL('./pages/production.astro', import.meta.url), 'utf8');
const apiReference = readFileSync(new URL('./components/ApiReference.astro', import.meta.url), 'utf8');
const apiReferenceData = readFileSync(new URL('./lib/api-reference.ts', import.meta.url), 'utf8');
const siteFooter = readFileSync(new URL('./components/SiteFooter.astro', import.meta.url), 'utf8');
const capabilities = readFileSync(new URL('./components/Capabilities.astro', import.meta.url), 'utf8');
const readme = readFileSync(new URL('../../README.md', import.meta.url), 'utf8');

describe('v0.88 chart fidelity and safer Word layout announcement', () => {
  const announcement = announcements.find((item) => item.slug === 'v088-chart-fidelity-and-safer-word-layout');

  it('leads with the release outcomes and gives explicit upgrade guidance', () => {
    expect(announcement).toMatchObject({
      label: 'Release note',
      version: 'v0.88.0',
      date: '2026-09-21',
      title: 'More faithful charts and safer Word layout in v0.88.0',
    });
    expect(announcement?.sections[0]).toMatchObject({ title: 'In short', kind: 'summary' });
    expect(announcement?.sections.at(-2)?.title).toBe('Upgrading');
    expect(announcement?.sections.at(-1)?.title).toBe('Technical note');

    const text = announcement?.sections.flatMap((section) => [
      section.title,
      ...(section.modules ?? []),
      ...section.paragraphs,
      ...(section.bullets ?? []),
    ]).join('\n') ?? '';

    for (const outcome of ['DOCX', 'XLSX', 'PPTX', 'classic', 'browser memory', 'SVG', 'regional CJK fallback', '100%']) {
      expect(text).toContain(outcome);
    }
    expect(text).toContain('most Viewer integrations require no code changes');
    expect(text).toContain('intentionally changes rendering');
    expect(text).toContain('low-level chart model');
    expect(text).toContain('NON_CONVERGENCE');
    const technicalNote = announcement?.sections.at(-1)?.paragraphs.join('\n') ?? '';
    expect(technicalNote).toContain('25,000 misses');
    expect(technicalNote).toContain('miss 25,001');
    expect(technicalNote).toContain('two most recent placements');
    expect(text).toContain('When Google Fonts loading is enabled');
    expect(text).not.toContain('fontResources');
    expect(text).not.toContain('one synchronous pagination run');
    expect(text).not.toMatch(/private\/|sample-\d+/i);
    const userFacingText = announcement?.sections.slice(0, -1).flatMap((section) => [
      ...section.paragraphs,
      ...(section.bullets ?? []),
    ]).join('\n') ?? '';
    expect(userFacingText).not.toMatch(/field-convergence|cache-miss|25,000|most recently used placement/i);
  });
});

describe('v0.87 regional CJK fallback announcement', () => {
  const announcement = announcements.find((item) => item.slug === 'v087-regional-cjk-fallbacks');

  it('leads with the user-visible outcome and upgrade guidance', () => {
    expect(announcement).toMatchObject({
      label: 'Release note',
      version: 'v0.87.0',
      date: '2026-09-13',
    });
    expect(announcement?.sections[0]).toMatchObject({ title: 'In short', kind: 'summary' });
    expect(announcement?.sections.at(-1)?.title).toBe('Upgrading');
    expect(announcement?.title).toContain('Regional CJK fallbacks');
  });

  it('documents the new controls and the intentional auto-mode behavior', () => {
    const text = announcement?.sections.flatMap((section) => [
      ...section.paragraphs,
      ...(section.bullets ?? []),
      ...(section.examples?.map(({ code }) => code) ?? []),
    ]).join(' ') ?? '';

    expect(text).toContain('cjkFallback');
    expect(text).toContain('Set cjkFallback explicitly');
    expect(text).toContain('does not install or download fonts');
    expect(text).toContain('pixel-identical output');
    expect(text).toContain('Kana or Hangul');
    expect(text).toContain('onLayoutComplete');
    expect(text).not.toMatch(/private\/|sample-\d+/i);
  });
});

describe('v0.86 presentation-text and CSV announcement', () => {
  const announcement = announcements.find((item) => item.slug === 'v086-presentation-text-and-csv-previews');

  it('leads with presentation fidelity, keeps CSV and Markdown in their intended roles and states the migration boundary', () => {
    expect(announcement).toMatchObject({
      label: 'Release note',
      version: 'v0.86.0',
      title: 'More faithful presentation text, plus CSV previews, in v0.86.0',
    });
    expect(announcement?.sections[0]).toMatchObject({ title: 'In short', kind: 'summary' });
    expect(announcement?.sections[1]?.title).toBe('Presentation text, Markdown, and steadier viewing');
    expect(announcement?.sections[2]?.title).toBe('A small extra: preview delimited text');
    expect(announcement?.sections.at(-1)?.title).toBe('Upgrading');

    expect(announcement?.title).toContain('presentation text');
    expect(announcement?.title).toContain('plus CSV previews');
    expect(announcement?.title).not.toMatch(/Markdown|cleaner/i);

    const summaryAndLead = [
      announcement?.summary,
      ...(announcement?.sections[0]?.paragraphs ?? []),
      ...(announcement?.sections[0]?.bullets ?? []),
    ].join('\n');
    for (const outcome of ['Markdown', 'review comments', 'document body', 'PowerPoint', 'CJK', 'Excel']) {
      expect(summaryAndLead).toContain(outcome);
    }
    expect(announcement?.summary).toContain('changes Markdown exports to collect review comments separately');
    expect(announcement?.summary).not.toMatch(/(?:cleaner|improv\w*) Markdown|Markdown[^.]*improv/i);

    const text = announcement?.sections.flatMap((section) => [
      section.title,
      ...section.paragraphs,
      ...(section.bullets ?? []),
      ...(section.examples?.map(({ code }) => code) ?? []),
    ]).join('\n') ?? '';

    for (const outcome of ['CSV', 'TSV', 'Try Yours', 'XlsxSheetViewer']) {
      expect(text).toContain(outcome);
    }
    expect(text).toContain('As a small extra');
    expect(text).toContain('No viewer API migration is required');
    expect(text).toContain('Applications that parse generated Markdown should account for review comments moving');
    expect(text).toContain("format: 'delimited-text'");
    expect(text).toContain('Existing XLSX calls without a format continue to open workbooks as before');
    expect(text).not.toMatch(/WorkerBridge|TextDecoder|worksheet-model|cache eviction|parser diagnostic|signed data descriptor/i);
    expect(text).not.toMatch(/\b(?:KB|KiB|MiB|gzip)\b/i);
  });
});

describe('v0.85 large-image and rendering announcement', () => {
  const announcement = announcements.find((item) => item.slug === 'v085-large-images-and-rendering');

  it('leads with user outcomes, gives bounded migration guidance and leaves technical detail last', () => {
    expect(announcement).toMatchObject({
      label: 'Release note',
      version: 'v0.85.0',
      title: 'Larger images and steadier rendering in v0.85.0',
    });
    expect(announcement?.sections[0]).toMatchObject({ title: 'In short', kind: 'summary' });
    expect(announcement?.sections.at(-1)?.title).toBe('Technical note');

    const userFacingText = announcement?.sections.slice(0, -1).flatMap((section) => [
      section.title,
      ...section.paragraphs,
      ...(section.bullets ?? []),
    ]).join('\n') ?? '';

    for (const outcome of ['large, high-resolution images', 'Word', 'Excel', 'PowerPoint', 'worker mode', 'zoom']) {
      expect(userFacingText).toContain(outcome);
    }
    expect(userFacingText).toContain('Most applications can upgrade without code changes');
    expect(userFacingText).toContain('the rest of the document remains viewable');
    expect(userFacingText).not.toContain('TiffDecodeError');
    expect(userFacingText).not.toMatch(/RGBA|cache eviction|header inspection|module initialization|ESM|\b(?:KB|KiB|MiB|MP|gzip)\b/i);
  });
});

describe('v0.84.1 Word layout announcement', () => {
  const announcement = announcements.find((item) => item.slug === 'v0841-word-layout-refinements');

  it('states the user-visible patch boundary without implementation detail', () => {
    expect(announcement).toMatchObject({
      label: 'Release note',
      version: 'v0.84.1',
      title: 'Word layout refinements in v0.84.1',
    });
    expect(announcement?.sections[0]).toMatchObject({
      title: 'More faithful, more focused',
      kind: 'summary',
    });
    const text = announcement?.sections.flatMap((section) => [
      section.title,
      ...section.paragraphs,
      ...(section.bullets ?? []),
    ]).join('\n') ?? '';
    expect(text).toContain('No migration is required');
    expect(text).toContain('other table layouts keep their previous behavior');
    expect(text).not.toMatch(/standards-mode|nested-table|insetmode|pagination|compatibility module|synthetic fixture/i);
  });
});

describe('v0.84 TIFF image announcement', () => {
  const announcement = announcements.find((item) => item.slug === 'v084-tiff-images');

  it('explains the user-visible capability and opt-in decision without volatile detail', () => {
    expect(announcement).toMatchObject({
      label: 'Release note',
      version: 'v0.84.0',
      title: 'TIFF images in v0.84.0',
    });
    expect(announcement?.sections[0]).toMatchObject({
      title: 'TIFF images across Office files',
      kind: 'summary',
    });

    const text = announcement?.sections.flatMap((section) => [
      section.title,
      ...section.paragraphs,
      ...(section.bullets ?? []),
      ...(section.examples?.map(({ code }) => code) ?? []),
    ]).join('\n') ?? '';

    for (const product of ['Word', 'Excel', 'PowerPoint', 'Try Yours', 'VS Code']) {
      expect(text).toContain(product);
    }
    expect(text).toContain('@silurus/ooxml/tiff');
    expect(text).toContain('not as a general-purpose TIFF library');
    expect(text).toContain('small by-product');
    expect(text).toContain('No migration is required');
    expect(text).not.toMatch(/\b(?:KB|KiB|gzip)\b/);
    expect(text).not.toMatch(/IFD|strip offsets?|CMYK conversion|endianness/i);
  });
});

describe('v0.83 progressive viewing announcement', () => {
  const announcement = announcements.find((item) => item.slug === 'v083-progressive-viewing');

  it('leads with user outcomes and keeps implementation detail last', () => {
    expect(announcement).toMatchObject({
      label: 'Release note',
      version: 'v0.83.0',
      title: 'Open large Word and PowerPoint files sooner in v0.83.0',
    });
    expect(announcement?.sections[0]).toMatchObject({ title: 'In short', kind: 'summary' });
    expect(announcement?.sections.at(-1)?.title).toBe('Technical note');

    const userFacingText = announcement?.sections.slice(0, -1).flatMap((section) => [
      section.title,
      ...section.paragraphs,
      ...(section.bullets ?? []),
      ...(section.examples?.map(({ code }) => code) ?? []),
    ]).join('\n') ?? '';

    for (const outcome of ['opening pages', 'opening slide', 'large Word tables', 'Long web addresses', 'embedded fonts']) {
      expect(userFacingText).toContain(outcome);
    }
    expect(userFacingText).toContain('No migration is required');
    expect(userFacingText).toContain('progressiveLayout: true');
    expect(userFacingText).toContain('waitUntilLayoutComplete()');
    expect(userFacingText).toContain('showTrackedChanges: true');
    expect(userFacingText).not.toMatch(/paginator|preflight|worker protocol|layout slice/i);
    expect(userFacingText).not.toMatch(/\b(?:KB|KiB|gzip|ms)\b/);
  });
});

describe('v0.82 review announcement', () => {
  const announcement = announcements.find((item) => item.slug === 'v082-review-comments');

  it('states the read-only cross-format boundary and compatibility', () => {
    expect(announcement).toMatchObject({
      label: 'Release note',
      version: 'v0.82.0',
      title: 'Comments and tracked changes in v0.82.0',
    });
    expect(announcement?.sections[0]).toMatchObject({ title: 'Comments in context', kind: 'summary' });

    const text = announcement?.sections.flatMap((section) => [
      section.title,
      ...section.paragraphs,
      ...(section.examples?.map(({ code }) => code) ?? []),
    ]).join('\n') ?? '';

    for (const format of ['DOCX', 'XLSX', 'PPTX']) expect(text).toContain(format);
    expect(text).toContain('read-only');
    expect(text).toContain('comments: true');
    expect(text).toContain('stable CSS classes and custom properties');
    expect(text).toContain('list virtualization');
    expect(text).toContain('insertions, deletions and moves');
    expect(text).toContain('there is no built-in tracked-change markup view');
    expect(text).not.toContain('select the tracked-change presentation');
    expect(text).toContain('No existing option is removed or renamed');
    expect(text).not.toMatch(/\b(?:KB|KiB|gzip)\b/);
  });
});

describe('v0.81 ChartEx migration guide', () => {
  const announcement = announcements.find((item) => item.slug === 'v081-chartex-opt-in');

  it('makes the required migration decision explicit', () => {
    expect(announcement).toMatchObject({
      label: 'Release note',
      version: 'v0.81.0',
      title: 'Migrating to v0.81.0',
    });
    expect(announcement?.sections.map(({ title }) => title)).toEqual(['ChartEx support', 'Migration']);
    expect(announcement?.sections[0]).toMatchObject({ kind: 'summary' });

    const text = announcement?.sections.flatMap((section) => [
      section.title,
      ...(section.modules ?? []),
      ...section.paragraphs,
      ...(section.bullets ?? []),
      ...(section.examples?.map(({ code }) => code) ?? []),
    ]).join('\n') ?? '';

    expect(text).toContain('Classic charts remain built in and require no application changes');
    expect(text).toContain("@silurus/ooxml/chart-ex");
    expect(text).toContain('chartEx');
    expect(text).toContain('waterfall');
    expect(announcement?.summary).toContain('expands Microsoft ChartEx rendering');
    expect(announcement?.summary).not.toContain('adds Microsoft ChartEx rendering');
  });

  it('keeps volatile measurements and implementation detail out of the announcement', () => {
    const text = announcement?.sections.flatMap((section) => [
      ...section.paragraphs,
      ...(section.bullets ?? []),
    ]).join('\n') ?? '';

    expect(text).not.toMatch(/\b(?:KB|KiB|gzip)\b/);
    expect(text).not.toContain('structured-clone');
    expect(text).not.toContain('self-contained render-worker');
    expect(text).not.toContain('shared chart model');
  });
});

describe('stable documentation boundaries', () => {
  it('keeps the current bundle measurements on one stable page', () => {
    expect(bundleSizePage).toContain(`Current production assets for v${releaseVersion}`);
    for (const format of ['DOCX', 'XLSX', 'PPTX']) {
      expect(bundleSizePage).toContain(`${format} static JavaScript`);
      expect(bundleSizePage).toContain(`<th>${format} parser WASM</th>`);
    }
    expect(bundleSizePage).toContain('ChartEx');
    expect(bundleSizePage.match(/<th>TIFF image codec<\/th>/g)).toHaveLength(1);
    expect(productionPage).toContain('Standalone TIFF preview');
    expect(productionPage).toContain('it is not a');
    expect(productionPage).toContain('general-purpose TIFF library');
    expect(productionPage).toContain('await tiff.render(bytes)');
    expect(bundleSizePage).toContain('Parser WASM');
    expect(bundleSizePage).toContain('complete synchronous import graph');
    expect(bundleSizePage).not.toContain('change from v0.81.0');
    expect(siteFooter).toContain('href="/bundle-size"');
    expect(siteFooter).toContain('href="/production#optional-renderers"');
    expect(readme).toContain('https://ooxml.silurus.dev/bundle-size/');
    expect(readme).not.toContain('For v0.79.0, the complete npm package');
  });

  it('describes ChartEx as opt-in for every document host', () => {
    expect(capabilities.match(/optional ChartEx/g)).toHaveLength(3);
  });

  it('does not link API details directly to release notes', () => {
    expect(apiReference).not.toContain('href="/announcements/');
    expect(apiReferenceData).not.toContain("detailsHref: '/announcements/");
  });
});

describe('v0.80 worker rendering announcement', () => {
  const announcement = announcements.find((item) => item.slug === 'v080-worker-rendering');

  it('presents worker rendering as a released compatible minor version', () => {
    expect(announcement).toBeDefined();
    expect(announcement).toMatchObject({ label: 'Release note', version: 'v0.80.0' });
    expect(announcement?.summary).toContain('extends the existing');
    expect(announcement?.summary).not.toContain('adds one worker rendering mode');
    expect(announcement?.sections[0]).toMatchObject({ title: 'In short', kind: 'summary' });
    expect(announcement?.sections[0]?.paragraphs.join(' ')).toContain('introduced in v0.59.0');
    expect(announcement?.sections[0]?.paragraphs.join(' ')).toContain('Main-thread mode remains the default');
  });

  it('states the main-thread boundary and production trade-offs', () => {
    const text = announcement?.sections.flatMap((section) => [
      section.title,
      ...section.paragraphs,
      ...(section.bullets ?? []),
      ...(section.examples?.map(({ code }) => code) ?? []),
    ]).join('\n') ?? '';

    expect(text).toContain('Choose the mode that fits your app');
    expect(text).toContain('Use main mode for smaller documents');
    expect(text).toContain('Use worker mode when larger or more complex documents');
    expect(text).toContain("mode: 'worker'");
    expect(text).toContain('published render worker is therefore self-contained');
    expect(text).toContain('larger self-contained worker asset');
    expect(text).toContain('transfers a rendered bitmap for each frame');
    expect(text).toContain('equations, 3-D charts and Region Maps');
    expect(text).toContain('structured-clone boundary');
    expect(text).toContain('opaque asset');
    expect(text).toContain('size-bounded surface');
    expect(text).toContain('cached at 64 px/em');
    expect(text).toContain('pixel-identical');
    expect(text).toContain('automatically uses main mode');
  });
});

describe('v0.79 chart rendering announcement', () => {
  const announcement = announcements.find((item) => item.slug === 'v079-chart-rendering-addons');

  it('publishes the release and states the opt-in decision before implementation detail', () => {
    expect(announcement).toBeDefined();
    expect(announcement?.label).toBe('Release note');
    expect(announcement?.sections[0]).toMatchObject({ title: 'In short', kind: 'summary' });
    const summary = announcement?.sections[0]?.paragraphs.join(' ') ?? '';
    expect(summary).toContain('optional renderer modules');
    expect(summary).toContain('No migration');
  });

  it('documents module boundaries, Region Map provenance and fidelity scope', () => {
    const text = announcement?.sections.flatMap((section) => [
      ...(section.modules ?? []),
      ...section.paragraphs,
      ...(section.bullets ?? []),
      ...(section.examples?.map(({ code }) => code) ?? []),
    ]).join('\n') ?? '';
    expect(text).toContain('@silurus/ooxml/three-d');
    expect(text).toContain('@silurus/ooxml/region-map');
    expect(text).toContain('Natural Earth');
    expect(text).toContain('country-level world maps');
    expect(text).toContain('main thread');
    expect(text).not.toContain('interactive orbit');
    expect(text).not.toContain('copied from Excel or Bing');
  });

  it('uses one local renderer-produced image with explicit provenance', () => {
    expect(announcement?.image).toMatchObject({
      src: '/announcements/chart-rendering-v079.webp',
    });
    expect(announcement?.image?.alt).toContain('synthetic');
    expect(announcement?.image?.caption).toContain('Natural Earth');
    expect(articlePage).toContain('announcement.image');
    expect(articlePage).toContain('<figcaption>');
  });
});

describe('resource-governance announcement', () => {
  const announcement = announcements.find((item) => item.slug === 'v075-resource-governance');

  it('starts with a direct migration decision', () => {
    expect(announcement).toBeDefined();
    expect(announcement?.sections[0]).toMatchObject({ title: 'In short', kind: 'summary' });
    expect(announcement?.sections[0]?.paragraphs.join(' ')).toContain('do not need to change');
    expect(announcement?.sections[0]?.bullets?.join(' ')).toContain('maxZipEntryBytes');
  });

  it('documents defaults, typed failures, metrics and the WASM boundary', () => {
    const text = announcement?.sections.flatMap((section) => [
      ...section.paragraphs,
      ...(section.bullets ?? []),
    ]).join('\n') ?? '';

    expect(text).toContain('128 MiB');
    expect(text).toContain('256 MiB');
    expect(text).toContain('OoxmlResourceLimitError');
    expect(text).toContain('getResourceMetrics()');
    expect(text).toContain('cannot be recovered reliably after the trap');
  });

  it('provides executable-shaped examples and renders them as highlighted code', () => {
    const examples = announcement?.sections.flatMap((section) => section.examples ?? []) ?? [];
    expect(examples.map((example) => example.title)).toEqual(expect.arrayContaining([
      'Show a specific preview error',
      'Collect metrics without console output',
      'Before',
      'After',
    ]));
    expect(articlePage).toContain('<Code code={example.code} lang="ts" themes={codeThemes}');
  });

  it('keeps code examples inside the article column on mobile', () => {
    expect(articlePage).toContain('aside, .article-body { min-width: 0; overflow-wrap: anywhere; }');
    expect(articlePage).toContain('grid-template-columns: minmax(0, 1fr);');
    expect(articlePage).toContain('overflow-x: auto;');
  });
});

describe('v0.92.0 release note', () => {
  const announcement = announcements.find((item) => item.slug === 'v092-word-line-and-page-layout-and-charts');

  it('leads the announcements with the summary and ends with upgrade guidance', () => {
    expect(announcements[0]).toBe(announcement);
    expect(announcement).toMatchObject({ label: 'Release note', version: 'v0.92.0' });
    expect(announcement?.sections[0]).toMatchObject({ title: 'In short', kind: 'summary' });
    expect(announcement?.sections.at(-1)?.title).toBe('Upgrading');
  });

  it('states the pagination change and keeps measurements on the bundle-size page', () => {
    const text = JSON.stringify(announcement);
    expect(text).toContain('Update stored page numbers and image baselines');
    expect(text).toContain('a shape with a tiled picture fill is now a `ShapeElement`');
    expect(text).not.toMatch(/\b(?:KB|KiB|MiB)\b|\bgzip\b/);
    expect(text).not.toMatch(/private\/|sample-\d+/i);
    expect(announcement?.sections.flatMap((section) => section.links ?? []).map(({ href }) => href)).toContain('/bundle-size');
  });
});

describe('v0.91.0 release note', () => {
  const announcement = announcements.find((item) => item.slug === 'v091-regional-formats-and-word-layout');

  it('has the summary, upgrade guidance and a final technical note', () => {
    expect(announcement).toMatchObject({ label: 'Release note', version: 'v0.91.0' });
    expect(announcement?.sections[0]).toMatchObject({ title: 'In short', kind: 'summary' });
    expect(announcement?.sections.at(-2)?.title).toBe('Upgrading');
    expect(announcement?.sections.at(-1)?.title).toBe('Technical note');
  });

  it('states the default regional-format change and keeps measurements on the bundle-size page', () => {
    const text = JSON.stringify(announcement);
    expect(text).toContain('regionalFormat');
    expect(text).toContain("regionalFormat: 'en-US'");
    expect(text).toContain('Apart from the deprecated `useGoogleFonts` option, no public option or method is removed or renamed');
    expect(text).not.toMatch(/\b(?:KB|KiB|MiB)\b|\bgzip\b/);
    expect(text).not.toMatch(/private\/|sample-\d+/i);
    expect(announcement?.sections.flatMap((section) => section.links ?? []).map(({ href }) => href)).toContain('/bundle-size');
  });
});
