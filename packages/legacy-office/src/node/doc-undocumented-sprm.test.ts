// Admission of documented-harmless sprms that Word writes into PAPX but the
// direct model carries no property for.
import { expect, it } from 'vitest';
import { buildDocFixture, concat, little16 } from '../test-fixtures.js';
import { testDocSource } from '../test-sources.js';
import { materializeDocxDocument } from './node-facade.js';

const load = (bytes: Uint8Array) => materializeDocxDocument(bytes, { legacyDoc: testDocSource() });

// sprmPAnld (0xC63E): pre-Word 97 autonumber label descriptor. pap.anld is
// only relevant when pap.ilfo is 2047; modern numbering reaches the model
// through the list table and sprmPNumRM instead, so the operand is consumed
// and ignored. 0x6654: a 4-byte paragraph sprm absent from MS-DOC 2.6.3 and
// from the wv/LibreOffice sprm tables, skipped as unknown there; observed in
// Word 2007+ output (operand 0xFF000000 here).
const papx = concat(
  little16(0),
  little16(0xc63e), new Uint8Array([2, 0, 0]),
  little16(0x6654), new Uint8Array([0, 0, 0, 0xff]),
);

it('accepts sprmPAnld and the undocumented 0x6654 as display no-ops', async () => {
  const doc = await load(buildDocFixture({
    text: 'Hello\r',
    paragraphMarks: [{ end: 6, properties: papx }],
  }));
  expect(doc.body[0]).toMatchObject({ type: 'paragraph' });
});
