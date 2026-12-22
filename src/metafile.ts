// Opt-in EMF / WMF playback entry point: `@silurus/ooxml/metafile`.
// Plays a metafile the caller already holds, outside any document, onto a
// caller-supplied 2D context (browser, worker or a Node canvas package).

export { isEmf, isWmf } from '../packages/core/src/image/wmf.js';
export {
  metafileSize,
  playMetafile,
  type MetafileContext2D,
  type MetafilePlaybackOptions,
  type MetafileSize,
} from '../packages/core/src/image/metafile.js';
