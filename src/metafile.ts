// Opt-in EMF / WMF picture entry point: `@silurus/ooxml/metafile`.
// Renders a metafile the caller already holds, outside any document. Unlike
// `./tiff` it is not a viewer option: documents always play their own EMF and
// WMF pictures, so there is nothing to inject and no worker registration.

import {
  renderMetafileToBitmap,
  type MetafileRenderer,
} from '../packages/core/src/image/metafile.js';

/** Renderer for stand-alone EMF/EMF+ and WMF pictures. */
export const metafile: MetafileRenderer = {
  async render(bytes, options) {
    const bitmap = await renderMetafileToBitmap(bytes, options);
    // The Node shims hand out the canvas itself, which has no close(). It
    // stays usable: the canvas package frees it with its last reference.
    if (bitmap) bitmap.close ??= () => {};
    return bitmap;
  },
};

// The error of render() for a picture beyond the processing limits.
export {
  OoxmlDecodedImageLimitError,
  isOoxmlDecodedImageLimitError,
} from '../packages/core/src/image/pixel-budget.js';
export type {
  MetafileRenderer,
  MetafileRenderOptions,
} from '../packages/core/src/image/metafile.js';
