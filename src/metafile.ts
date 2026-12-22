// Opt-in EMF / WMF picture entry point: `@silurus/ooxml/metafile`.
// Renders a metafile the caller already holds, outside any document. Unlike
// `./tiff` it is not a viewer option: documents always play their own EMF and
// WMF pictures, so there is nothing to inject and no worker registration.

import {
  renderMetafileToBitmap,
  type MetafileRenderer,
} from '../packages/core/src/image/metafile.js';

/** Renderer for stand-alone EMF/EMF+ and WMF pictures. */
export const metafile: MetafileRenderer = { render: renderMetafileToBitmap };

export type {
  MetafileRenderer,
  MetafileRenderOptions,
} from '../packages/core/src/image/metafile.js';
