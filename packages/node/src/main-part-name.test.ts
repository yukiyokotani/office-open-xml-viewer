import { readFile } from 'node:fs/promises';
import { inflateRawSync } from 'node:zlib';
import { describe, expect, it } from 'vitest';
import { storedZip } from '@silurus/ooxml-core/testing';
import { materializeDocxDocument } from './docx';
import { materializePptxPresentation } from './pptx';
import { materializeXlsxWorkbook } from './xlsx';

// ECMA-376 Part 2 §6.5: a consumer finds the main part through the package's
// `officeDocument` relationship, so its part name is free. Real producers use
// names such as `word/document2.xml`; such a package must read exactly like the
// same package with the conventional name, including everything the main part
// reaches through its own relationships (styles, sheets, slides, media).

/** The items of an authored, non-ZIP64 sample, inflated. */
function zipItems(bytes: Buffer): [string, Uint8Array][] {
  const end = bytes.lastIndexOf(Buffer.from('PK\x05\x06', 'latin1'));
  let entry = bytes.readUInt32LE(end + 16);
  return Array.from({ length: bytes.readUInt16LE(end + 10) }, () => {
    const nameLength = bytes.readUInt16LE(entry + 28);
    const name = bytes.toString('utf8', entry + 46, entry + 46 + nameLength);
    const local = bytes.readUInt32LE(entry + 42);
    const start = local + 30 + bytes.readUInt16LE(local + 26) + bytes.readUInt16LE(local + 28);
    const stored = bytes.subarray(start, start + bytes.readUInt32LE(entry + 20));
    const content = bytes.readUInt16LE(entry + 10) === 0 ? stored : inflateRawSync(stored);
    entry += 46 + nameLength + bytes.readUInt16LE(entry + 30) + bytes.readUInt16LE(entry + 32);
    return [name, content];
  });
}

/** Moves `<folder>/<stem>.xml` to `<folder>/<stem>2.xml` and updates the items that name it. */
function renameMainPart(items: [string, Uint8Array][], folder: string, stem: string): [string, Uint8Array][] {
  const main = `${folder}/${stem}.xml`;
  const renamed = `${folder}/${stem}2.xml`;
  return items.map(([name, content]) => {
    if (name === main) return [renamed, content];
    if (name === `${folder}/_rels/${stem}.xml.rels`) return [`${folder}/_rels/${stem}2.xml.rels`, content];
    if (name === '_rels/.rels' || name === '[Content_Types].xml') {
      return [name, Buffer.from(Buffer.from(content).toString('utf8').replace(main, renamed))];
    }
    return [name, content];
  });
}

describe('main part whose name is not the conventional one', () => {
  it.each([
    ['docx', 'word', 'document', materializeDocxDocument],
    ['xlsx', 'xl', 'workbook', materializeXlsxWorkbook],
    ['pptx', 'ppt', 'presentation', materializePptxPresentation],
  ] as const)('reads a %s like the conventionally named package', async (format, folder, stem, materialize) => {
    const items = zipItems(
      await readFile(new URL(`../../${format}/public/demo/sample-1.${format}`, import.meta.url)),
    );
    const renamed = renameMainPart(items, folder, stem);
    expect(renamed.map(([name]) => name)).not.toContain(`${folder}/${stem}.xml`);
    expect(await materialize(storedZip(renamed))).toEqual(await materialize(storedZip(items)));
  });
});
