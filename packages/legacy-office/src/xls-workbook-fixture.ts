/** Authored single-stream XLS container helpers; no private or Office-generated data. */
import { buildCfbWithStreams } from '@silurus/ooxml-core/testing';

/** A CFB whose sole `Workbook` stream is the root storage's child. */
export function workbookCfb(stream: Uint8Array): Uint8Array {
  return new Uint8Array(buildCfbWithStreams([{ name: 'Workbook', data: stream }]));
}
