import { readFile } from 'node:fs/promises';
import { beforeAll, describe, expect, it } from 'vitest';
import { storeZip } from './conformance/generate.js';
import { layoutDocument } from './document-layout.js';
import { createLayoutServices } from './layout-runtime.js';
import { effectiveFrameIdentity } from './layout/frame.js';
import { normalizeInternalDocumentModel } from './parser-model.js';
import { measureContext } from './test-support/tab-fitting.test-support.js';
import { textRunsForPage } from './text-run-projection.js';
import type { DocxTextRunInfo } from './types.js';
import init, { DocxArchive } from './wasm/docx_parser.js';

// Issue #2618: a style based on a framed style writes
// `<w:framePr w:w="0" w:hRule="auto" w:wrap="auto" w:yAlign="inline"/>`.
// Word for Mac lays that paragraph out as an ordinary one; leaving out any one
// of the four attributes keeps a frame, whose w="0" sizes it to its content.

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const P = 'http://schemas.openxmlformats.org/package/2006/relationships';
const TITLE_FRAME = '<w:framePr w:w="9356" w:h="2926" w:wrap="notBeside" w:hAnchor="text" w:y="1" w:anchorLock="1"/>';
const CANCEL = '<w:framePr w:w="0" w:hRule="auto" w:wrap="auto" w:yAlign="inline"/>';

beforeAll(async () => {
  await init({ module_or_path: await readFile(new URL('./wasm/docx_parser_bg.wasm', import.meta.url)) });
});

function loadModel(subtitleFrame: string, direct = false) {
  const styles = '<w:style w:type="paragraph" w:styleId="Title"><w:name w:val="Title"/><w:basedOn w:val="Normal"/>'
    + `<w:pPr>${TITLE_FRAME}<w:spacing w:before="1920"/></w:pPr></w:style>`
    + `<w:style w:type="paragraph" w:styleId="Subtitle"><w:name w:val="Subtitle"/><w:basedOn w:val="Title"/><w:pPr>${direct ? '' : subtitleFrame}<w:spacing w:before="240" w:after="0"/></w:pPr></w:style>`;
  const body = '<w:p><w:pPr><w:pStyle w:val="Title"/></w:pPr><w:r><w:t>Framed title</w:t></w:r></w:p>'
    + `<w:p><w:pPr><w:pStyle w:val="Subtitle"/>${direct ? subtitleFrame : ''}</w:pPr><w:r><w:t>Subtitle text that stays on one line</w:t></w:r></w:p>`
    + '<w:p><w:r><w:t>Body text in the normal flow.</w:t></w:r></w:p>';
  return loadDocument(body, styles);
}

function loadDocument(body: string, styles = '', numbering?: string) {
  const parts = [
    ['[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/><Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/></Types>'],
    ['_rels/.rels', `<Relationships xmlns="${P}"><Relationship Id="doc" Type="${R}/officeDocument" Target="word/document.xml"/></Relationships>`],
    ['word/_rels/document.xml.rels', `<Relationships xmlns="${P}"><Relationship Id="styles" Type="${R}/styles" Target="styles.xml"/>${numbering ? `<Relationship Id="numbering" Type="${R}/numbering" Target="numbering.xml"/>` : ''}</Relationships>`],
    ['word/styles.xml', `<w:styles xmlns:w="${W}"><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>${styles}</w:styles>`],
    ...(numbering ? [['word/numbering.xml', `<w:numbering xmlns:w="${W}">${numbering}</w:numbering>`] as const] : []),
    ['word/document.xml', `<w:document xmlns:w="${W}"><w:body>${body}<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1134" w:right="1134" w:bottom="1134" w:left="1418" w:header="567" w:footer="567" w:gutter="0"/></w:sectPr></w:body></w:document>`],
  ] as const;
  const encoder = new TextEncoder();
  const archive = new DocxArchive(storeZip(new Map(parts.map(([name, value]) => [name, encoder.encode(value)]))));
  try {
    return normalizeInternalDocumentModel(JSON.parse(new TextDecoder().decode(archive.parse()))).document;
  } finally {
    archive.free();
  }
}

/** Every rendered run of the body paragraph at `index`. */
function paragraphRuns(runs: readonly DocxTextRunInfo[], index: number) {
  return runs.filter((run) => run.source?.story === 'body' && run.source.path[0] === index);
}

function subtitleFrame(frame: string, direct = false) {
  const subtitle = loadModel(frame, direct).body[1];
  if (subtitle?.type !== 'paragraph') throw new Error('Expected a paragraph');
  return subtitle.framePr;
}

it('drops the inherited frame when a style or the paragraph restores every Word default', () => {
  expect(subtitleFrame(CANCEL)).toBeUndefined();
  expect(subtitleFrame(CANCEL, true)).toBeUndefined();
});

it('drops a frame whose only position is a zero offset or a margin anchor', () => {
  // Word for Windows 16.0: docx-119 variant E (inherited y="0", no yAlign).
  // Control C5 (the element alone) is in default-paragraph-frame.test.ts.
  expect(subtitleFrame('<w:framePr w:w="0" w:hRule="auto" w:wrap="auto" w:y="0"/>')).toBeUndefined();
  // Over the framed Title the C5 element keeps the inherited notBeside wrap.
  expect(subtitleFrame('<w:framePr w:w="0" w:h="0" w:hRule="exact" w:hSpace="0" w:vSpace="0" w:vAnchor="margin" w:xAlign="left" w:y="0"/>', true))
    .toMatchObject({ wrap: 'notBeside' });
  // A page anchor or an x offset has no control and keeps the frame.
  expect(subtitleFrame('<w:framePr w:w="0" w:hRule="auto" w:wrap="auto" w:y="0" w:vAnchor="page"/>')).toBeDefined();
  expect(subtitleFrame('<w:framePr w:w="0" w:hRule="auto" w:wrap="auto" w:y="0" w:x="720"/>')).toBeDefined();
  // Raw attribute presence decides: a padded lines=" 2 " (which the typed
  // parse drops) and a padded nonzero distance keep the frame.
  for (const extra of ['w:lines=" 2 "', 'w:hSpace=" 180 "']) {
    expect(subtitleFrame(`<w:framePr w:w="0" w:hRule="auto" w:wrap="auto" w:yAlign="inline" ${extra}/>`, true), extra)
      .toBeDefined();
  }
  // Only the measured forms cancel, compared literally: a text-anchored
  // own frame without wrap, padded enum values and an unparseable w keep
  // the frame (#2626 round 10).
  expect(subtitleFrame('<w:framePr w:vAnchor="text" w:w="0" w:h="0" w:y="0"/>', true)).toBeDefined();
  expect(subtitleFrame('<w:framePr w:w="0" w:hRule="auto" w:wrap="auto " w:yAlign="inline"/>')).toBeDefined();
  expect(subtitleFrame('<w:framePr w:w="0" w:hRule="auto" w:wrap="auto" w:yAlign=" inline"/>', true)).toBeDefined();
  const bogus = subtitleFrame('<w:framePr w:w="bogus" w:hRule="auto" w:wrap="auto" w:yAlign="inline"/>');
  expect(bogus).toMatchObject({ w: 0 });
  // An unparseable w is no literal "0": it keeps main's exact zero width.
  expect(bogus).not.toHaveProperty('__wAutomatic');
  expect(subtitleFrame('<w:framePr w:w="0" w:hRule="auto" w:wrap="auto"/>', true)).toHaveProperty('__wAutomatic', true);
  // Any framePr anywhere under docDefaults turns cancellation off, also in
  // a second pPrDefault or below another element.
  const ownC9a = '<w:p><w:pPr><w:framePr w:vAnchor="margin" w:wrap="auto"/></w:pPr><w:r><w:t>Own</w:t></w:r></w:p>';
  for (const defaults of [
    '<w:docDefaults><w:pPrDefault><w:pPr/></w:pPrDefault><w:pPrDefault><w:pPr><w:framePr w:w="0" w:h="0"/></w:pPr></w:pPrDefault></w:docDefaults>',
    '<w:docDefaults><w:pPrDefault><w:pPr/><w:extra><w:framePr w:w="0" w:h="0"/></w:extra></w:pPrDefault></w:docDefaults>',
  ]) {
    expect(loadDocument(ownC9a, defaults).body[0], defaults).toHaveProperty('framePr.wrap', 'auto');
  }
  expect(loadDocument(ownC9a).body[0]).not.toHaveProperty('framePr.wrap');
  // xAlign="left" does not supersede an authored x, x="0" included.
  for (const x of ['0', '720']) {
    expect(subtitleFrame(`<w:framePr w:w="0" w:hRule="auto" w:wrap="auto" w:yAlign="inline" w:x="${x}" w:xAlign="left"/>`, true), x)
      .toBeDefined();
  }
});

it('keeps a frame for each variant Word keeps, and sizes a zero width to its content', () => {
  // Word for Mac 16.115.3 PDFs of the seven variants in #2618.
  expect(subtitleFrame('<w:framePr w:hRule="auto" w:wrap="auto" w:yAlign="inline"/>')?.w).toBeCloseTo(467.8);
  for (const variant of [
    '<w:framePr w:w="0" w:wrap="auto" w:yAlign="inline"/>',
    '<w:framePr w:w="0" w:hRule="auto" w:yAlign="inline"/>',
    '<w:framePr w:w="0" w:hRule="auto" w:wrap="auto"/>',
    '<w:framePr w:w="0"/>',
  ]) {
    // The authored zero stays on the frame for its identity; layout sizes
    // it to its content (wordFrameAuthoredWidthPt).
    expect(subtitleFrame(variant)?.w, variant).toBe(0);
  }
  expect(subtitleFrame('<w:framePr w:yAlign="inline"/>')?.w).toBeCloseTo(467.8);
});

it('lays the cancelled subtitle out at full width below the framed title', () => {
  const model = loadModel(CANCEL);
  const services = createLayoutServices(model, { measureContext: measureContext() });
  const result = layoutDocument(model, services, { currentDateMs: 0 });
  const runs = textRunsForPage(result, 0, { scale: 1 });
  const [title, subtitle, body] = [0, 1, 2].map((index) => paragraphRuns(runs, index));
  // One line, not one character per line: every run of the subtitle
  // paragraph shares one Y.
  expect(subtitle.map((run) => run.text).join('')).toBe('Subtitle text that stays on one line');
  expect(new Set(subtitle.map((run) => run.y)).size).toBe(1);
  expect(subtitle[0]!.y).toBeGreaterThan(title[0]!.y);
  expect(body[0]!.y).toBeGreaterThan(subtitle[0]!.y);
});

it('keeps the text of a w="0" frame on one line', () => {
  const model = loadModel('<w:framePr w:w="0"/>');
  const services = createLayoutServices(model, { measureContext: measureContext() });
  const result = layoutDocument(model, services, { currentDateMs: 0 });
  const subtitle = paragraphRuns(textRunsForPage(result, 0, { scale: 1 }), 1);
  expect(subtitle.map((run) => run.text).join('')).toBe('Subtitle text that stays on one line');
  expect(new Set(subtitle.map((run) => run.y)).size).toBe(1);
});

it('reads y, not yAlign, under an explicit vAnchor="text"', () => {
  // §17.3.1.11 ignores yAlign when vAnchor is "text"; the offset keeps a frame.
  expect(subtitleFrame('<w:framePr w:w="0" w:hRule="auto" w:wrap="auto" w:yAlign="inline" w:vAnchor="text"/>'))
    .toMatchObject({ vAnchor: 'text', y: 0.05 });
  const own = '<w:framePr w:vAnchor="text" w:y="720" w:yAlign="inline"/>';
  const model = loadDocument(`<w:p><w:pPr>${own}</w:pPr><w:r><w:t>Offset frame</w:t></w:r></w:p>`);
  expect(model.body[0]).toMatchObject({ framePr: { vAnchor: 'text', y: 36, yAlign: 'inline' } });
});

it('keeps a zero-width frame apart from an adjacent automatic-width frame', () => {
  const frame = (width: string) => `<w:framePr ${width} w:vAnchor="page" w:y="1440" w:wrap="notBeside"/>`;
  const model = loadDocument(
    `<w:p><w:pPr>${frame('w:w="0"')}</w:pPr><w:r><w:t>Zero</w:t></w:r></w:p>`
      + `<w:p><w:pPr>${frame('')}</w:pPr><w:r><w:t>Automatic</w:t></w:r></w:p>`,
  );
  const [zero, automatic] = model.body;
  if (zero?.type !== 'paragraph' || automatic?.type !== 'paragraph') throw new Error('Expected paragraphs');
  expect(zero.framePr?.w).toBe(0);
  expect(automatic.framePr?.w).toBeUndefined();
  expect(effectiveFrameIdentity(zero.framePr!)).not.toBe(effectiveFrameIdentity(automatic.framePr!));
});

it('drops a margin-anchored frame without an offset', () => {
  // Windows Word 16.0 (#2626 control C9) lays each of these out as an
  // ordinary paragraph in the flow.
  const own = (frame: string) => {
    const paragraph = loadDocument(`<w:p><w:pPr>${frame}</w:pPr><w:r><w:t>Margin frame</w:t></w:r></w:p>`).body[0];
    if (paragraph?.type !== 'paragraph') throw new Error('Expected a paragraph');
    return paragraph.framePr;
  };
  for (const frame of [
    '<w:framePr w:vAnchor="margin" w:wrap="auto"/>',
    '<w:framePr w:vAnchor="margin" w:w="0" w:h="0" w:y="0"/>',
    '<w:framePr w:w="0" w:h="0" w:hRule="exact" w:hSpace="0" w:vSpace="0" w:vAnchor="margin" w:xAlign="left" w:y="0"/>',
  ]) expect(own(frame), frame).toBeUndefined();
  // An offset keeps it a frame.
  expect(own('<w:framePr w:vAnchor="margin" w:y="720"/>')).toMatchObject({ vAnchor: 'margin', y: 36 });
});

it('keeps the authored frame of a table cell paragraph', () => {
  // A leading cell paragraph's framePr carries its row's frame (no tblpPr);
  // no Word control measured cancellation inside a table, so the frame is
  // kept as on main.
  const model = loadDocument(
    '<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid>'
      + '<w:tr><w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr>'
      + '<w:p><w:pPr><w:framePr w:vAnchor="margin" w:wrap="auto"/></w:pPr><w:r><w:t>Cell</w:t></w:r></w:p>'
      + '</w:tc></w:tr></w:tbl><w:p/>',
  );
  const table = model.body[0];
  if (table?.type !== 'table') throw new Error('Expected a table');
  expect(table.rows[0]!.cells[0]!.content[0]).toMatchObject({ framePr: { vAnchor: 'margin', wrap: 'auto' } });
  // The same frame on a body paragraph positions nothing (#2626 C9).
  const body = loadDocument('<w:p><w:pPr><w:framePr w:vAnchor="margin" w:wrap="auto"/></w:pPr><w:r><w:t>Body</w:t></w:r></w:p>').body[0];
  expect(body).not.toHaveProperty('framePr.vAnchor');
});

it('keeps a margin-anchored frame with an offset whatever yAlign says', () => {
  const frame = loadDocument('<w:p><w:pPr><w:framePr w:vAnchor="margin" w:y="720" w:yAlign="inline"/></w:pPr><w:r><w:t>Offset</w:t></w:r></w:p>').body[0];
  expect(frame).toMatchObject({ framePr: { vAnchor: 'margin', y: 36, yAlign: 'inline' } });
});

describe('numbered paragraphs keep their authored frame', () => {
  // Cancellation applies only to paragraphs with no numbering from any
  // source. A numbering level's framePr does not reach the paragraph
  // cascade, and resolving levels for the check proved fragile, so every
  // numbered or backlinked paragraph keeps its frame exactly as on main.
  const lvl = (ilvl: string, extra = '') => `<w:lvl w:ilvl="${ilvl}"><w:start w:val="1"/><w:numFmt w:val="decimal"/>`
    + `<w:lvlText w:val="%1."/>${extra}</w:lvl>`;
  const levelFrame = '<w:pPr><w:framePr w:hAnchor="page" w:x="720"/></w:pPr>';
  const own = '<w:framePr w:vAnchor="margin" w:wrap="auto"/>';
  const numPr = (numId: number, ilvl = 0) => `<w:numPr><w:ilvl w:val="${ilvl}"/><w:numId w:val="${numId}"/></w:numPr>`;
  const first = (body: string, styles: string, numbering: string) => loadDocument(body, styles, numbering).body[0];
  const kept = { framePr: { vAnchor: 'margin', wrap: 'auto' } };

  it('keeps a style backlinked from an out-of-order level', () => {
    const numbering = `<w:abstractNum w:abstractNumId="0">${lvl('1', `<w:pStyle w:val="Listed"/>${levelFrame}`)}${lvl('0')}</w:abstractNum>`
      + '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>';
    const styles = `<w:style w:type="paragraph" w:styleId="Listed"><w:name w:val="Listed"/><w:pPr>${numPr(1)}</w:pPr></w:style>`;
    expect(first(`<w:p><w:pPr><w:pStyle w:val="Listed"/>${own}</w:pPr><w:r><w:t>Item</w:t></w:r></w:p>`, styles, numbering))
      .toMatchObject(kept);
  });

  it('keeps a paragraph whose level override is frame-free', () => {
    const numbering = `<w:abstractNum w:abstractNumId="0">${lvl('0', levelFrame)}</w:abstractNum>`
      + `<w:num w:numId="1"><w:abstractNumId w:val="0"/><w:lvlOverride w:ilvl=" 1 ">${lvl('1')}</w:lvlOverride></w:num>`;
    expect(first(`<w:p><w:pPr>${numPr(1)}${own}</w:pPr><w:r><w:t>Item</w:t></w:r></w:p>`, '', numbering)).toMatchObject(kept);
  });

  it('keeps a numbered paragraph even when its level is frame-free', () => {
    // Deliberately narrower than earlier revisions of this change, which
    // cancelled here: no level lookup is trusted for the decision.
    const numbering = `<w:abstractNum w:abstractNumId="0">${lvl('0')}</w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>`;
    expect(first(`<w:p><w:pPr>${numPr(1)}${own}</w:pPr><w:r><w:t>Item</w:t></w:r></w:p>`, '', numbering)).toMatchObject(kept);
  });

  it('keeps a paragraph numbered through its style chain or a backlink', () => {
    const numbering = `<w:abstractNum w:abstractNumId="0">${lvl('0')}${lvl('1', '<w:pStyle w:val="Linked"/>')}</w:abstractNum>`
      + '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>';
    const styles = `<w:style w:type="paragraph" w:styleId="Base"><w:name w:val="Base"/><w:pPr>${numPr(1)}</w:pPr></w:style>`
      + '<w:style w:type="paragraph" w:styleId="Derived"><w:name w:val="Derived"/><w:basedOn w:val="Base"/></w:style>'
      + '<w:style w:type="paragraph" w:styleId="Linked"><w:name w:val="Linked"/></w:style>';
    const paragraph = (pPr: string) => `<w:p><w:pPr>${pPr}${own}</w:pPr><w:r><w:t>Item</w:t></w:r></w:p>`;
    const body = loadDocument(
      paragraph('<w:pStyle w:val="Derived"/>')
        + paragraph(`<w:pStyle w:val="Derived"/>${numPr(0)}`)
        + paragraph('<w:pStyle w:val="Linked"/>')
        + paragraph(''),
      styles,
      numbering,
    ).body;
    expect(body[0]).toMatchObject(kept);
    expect(body[1]).toMatchObject(kept);
    expect(body[2]).toMatchObject(kept);
    // A paragraph with no numbering from any source is cancelled.
    expect(body[3]).not.toHaveProperty('framePr.wrap');
  });

  it('counts a padded or unparseable numId as numbered, and only a literal "0" as none', () => {
    // Recorded from the raw attribute, not the parsed numId, so a value the
    // numbering resolver cannot read still keeps the frame.
    const rawNumPr = (numId: string) => `<w:numPr><w:ilvl w:val="0"/><w:numId w:val="${numId}"/></w:numPr>`;
    const numbering = `<w:abstractNum w:abstractNumId="0">${lvl('0', levelFrame)}</w:abstractNum>`
      + '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>';
    const styles = `<w:style w:type="paragraph" w:styleId="Padded"><w:name w:val="Padded"/><w:pPr>${rawNumPr(' 1 ')}</w:pPr></w:style>`;
    const paragraph = (pPr: string) => `<w:p><w:pPr>${pPr}${own}</w:pPr><w:r><w:t>Item</w:t></w:r></w:p>`;
    const body = loadDocument(
      paragraph(rawNumPr(' 1 '))
        + paragraph('<w:pStyle w:val="Padded"/>')
        + paragraph(rawNumPr('x'))
        + paragraph(rawNumPr(' 0 ')),
      styles,
      numbering,
    ).body;
    expect(body[0]).toMatchObject(kept);
    expect(body[1]).toMatchObject(kept);
    expect(body[2]).toMatchObject(kept);
    // Only the literal "0" is no numbering; a padded zero keeps the frame.
    expect(body[3]).toMatchObject(kept);
    expect(loadDocument(paragraph(rawNumPr('0')), styles, numbering).body[0]).not.toHaveProperty('framePr.wrap');
  });

  it('reads every numPr/numId, not only the first', () => {
    const numbering = `<w:abstractNum w:abstractNumId="0">${lvl('0')}</w:abstractNum>`
      + '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>';
    const paragraph = (pPr: string) => `<w:p><w:pPr>${pPr}${own}</w:pPr><w:r><w:t>Item</w:t></w:r></w:p>`;
    const body = loadDocument(
      paragraph('<w:numPr><w:numId w:val="0"/><w:numId w:val="1"/></w:numPr>')
        + paragraph('<w:numPr><w:numId w:val="0"/></w:numPr><w:numPr><w:numId w:val="1"/></w:numPr>')
        + paragraph('<w:numPr><w:numId w:val="0"/><w:numId w:val="0"/></w:numPr>'),
      '',
      numbering,
    ).body;
    expect(body[0]).toMatchObject(kept);
    expect(body[1]).toMatchObject(kept);
    expect(body[2]).not.toHaveProperty('framePr.wrap');
  });

  it('collects backlinks from definitions without an ID', () => {
    const numbering = `<w:abstractNum>${lvl('0', '<w:pStyle w:val="FromAbstract"/>')}</w:abstractNum>`
      + `<w:num><w:lvlOverride w:ilvl="0">${lvl('0', '<w:pStyle w:val="FromOverride"/>')}</w:lvlOverride></w:num>`;
    const styles = ['FromAbstract', 'FromOverride']
      .map((id) => `<w:style w:type="paragraph" w:styleId="${id}"><w:name w:val="${id}"/></w:style>`).join('');
    const paragraph = (style: string) => `<w:p><w:pPr><w:pStyle w:val="${style}"/>${own}</w:pPr><w:r><w:t>Item</w:t></w:r></w:p>`;
    const body = loadDocument(paragraph('FromAbstract') + paragraph('FromOverride'), styles, numbering).body;
    expect(body[0]).toMatchObject(kept);
    expect(body[1]).toMatchObject(kept);
  });

  it('keeps a backlink that a later override at the same parsed level replaces', () => {
    // ilvl=" 1 " does not parse and lands on level 0, where the next
    // override replaces it; the backlink set is collected before that.
    const numbering = `<w:abstractNum w:abstractNumId="0">${lvl('0')}</w:abstractNum>`
      + '<w:num w:numId="1"><w:abstractNumId w:val="0"/>'
      + `<w:lvlOverride w:ilvl=" 1 ">${lvl('1', '<w:pStyle w:val="Linked"/>')}</w:lvlOverride>`
      + `<w:lvlOverride w:ilvl="0">${lvl('0')}</w:lvlOverride></w:num>`;
    const styles = '<w:style w:type="paragraph" w:styleId="Linked"><w:name w:val="Linked"/></w:style>';
    expect(first(`<w:p><w:pPr><w:pStyle w:val="Linked"/>${own}</w:pPr><w:r><w:t>Item</w:t></w:r></w:p>`, styles, numbering))
      .toMatchObject(kept);
  });
});
