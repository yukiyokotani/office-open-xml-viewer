import { defineConfig } from 'astro/config';
import wasm from 'vite-plugin-wasm';
import { fileURLToPath } from 'node:url';
import { docxCompatibilityMetadata } from '../scripts/docx-compatibility-build.mjs';

const pkgSrc = (p) => fileURLToPath(new URL(`../packages/${p}/src/index.ts`, import.meta.url));

// GitHub Pages base path. Custom domain => '/', project pages => '/office-open-xml-viewer/'.
const SITE_BASE = process.env.SITE_BASE ?? '/';

// https://astro.build
export default defineConfig({
  base: SITE_BASE,
  trailingSlash: 'ignore',
  vite: {
    // Site demos compile the workspace package sources directly.
    define: { __OOXML_MODEL_SOURCES__: 'true' },
    // Keep native module evaluation ordering for the WASM-backed Viewer
    // graph. Transforming top-level await into exported `__tla` promises can
    // leave Astro's separately emitted page scripts using Viewer exports before
    // their chunks have initialized.
    build: { target: 'esnext' },
    plugins: [docxCompatibilityMetadata(), wasm()],
    worker: {
      format: 'es',
      plugins: () => [docxCompatibilityMetadata(), wasm()],
      // Inline parser workers run from Blob URLs and cannot resolve relative
      // sibling chunks. Keep dynamic analysis within the emitted worker module.
      rollupOptions: { output: { inlineDynamicImports: true } },
    },
    resolve: {
      // Pull the workspace packages from source so Vite processes their
      // `?worker&inline` / `?url` imports (same flow as Storybook).
      alias: {
        // The built optional companion uses the installed viewer ABI; site demos
        // compile that viewer from source. Keep both on this one runtime contract.
        '@silurus/ooxml/internal/companion': fileURLToPath(
          new URL('../src/internal-companion.ts', import.meta.url),
        ),
        // Public package entry used by executable documentation examples.
        // Resolve it to the same source entry as the site's internal package
        // import so the displayed code is also the code that runs.
        '@silurus/ooxml/docx': pkgSrc('docx'),
        '@silurus/ooxml-pptx': pkgSrc('pptx'),
        '@silurus/ooxml-xlsx': pkgSrc('xlsx'),
        '@silurus/ooxml-docx': pkgSrc('docx'),
        // Keep core subpaths ahead of the package-root prefix alias; otherwise
        // Vite appends them to the root entry file (for example,
        // `src/index.ts/internal/resource-measurement`).
        '@silurus/ooxml-core/internal/duotone-only-bitmap': fileURLToPath(
          new URL('../packages/core/src/image/duotone-only-bitmap-by-path.ts', import.meta.url),
        ),
        '@silurus/ooxml-core/internal/model-source': fileURLToPath(
          new URL('../packages/core/src/source/model-source.ts', import.meta.url),
        ),
        '@silurus/ooxml-core/internal/drawingml-text': fileURLToPath(
          new URL('../packages/core/src/drawingml-text/index.ts', import.meta.url),
        ),
        '@silurus/ooxml-core/internal/bidi-line': fileURLToPath(
          new URL('../packages/core/src/text/bidi/segment-line.ts', import.meta.url),
        ),
        '@silurus/ooxml-core/internal/resource-measurement': fileURLToPath(
          new URL('../packages/core/src/internal/resource-measurement.ts', import.meta.url),
        ),
        '@silurus/ooxml-core/internal/worker-recycling': fileURLToPath(
          new URL('../packages/core/src/worker/recycling-pool.ts', import.meta.url),
        ),
        '@silurus/ooxml-core/internal/custom-renderer-warning': fileURLToPath(
          new URL('../packages/core/src/worker/custom-renderer-warning.ts', import.meta.url),
        ),
        '@silurus/ooxml-core/internal/office-auto-line': fileURLToPath(
          new URL('../packages/core/src/fonts/office-auto-line.ts', import.meta.url),
        ),
        '@silurus/ooxml-core/internal/joining-type': fileURLToPath(
          new URL('../packages/core/src/text/joining-type.ts', import.meta.url),
        ),
        '@silurus/ooxml-core/internal/bounded-async-lru-cache': fileURLToPath(
          new URL('../packages/core/src/internal/bounded-async-lru-cache.ts', import.meta.url),
        ),
        '@silurus/ooxml-core/internal/bounded-raw-part-cache': fileURLToPath(
          new URL('../packages/core/src/internal/bounded-raw-part-cache.ts', import.meta.url),
        ),
        '@silurus/ooxml-core/internal/canvas-viewer-mechanics': fileURLToPath(
          new URL('../packages/core/src/internal/canvas-viewer-mechanics.ts', import.meta.url),
        ),
        '@silurus/ooxml-core/internal/progressive-layout-lifecycle': fileURLToPath(
          new URL('../packages/core/src/internal/progressive-layout-lifecycle.ts', import.meta.url),
        ),
        '@silurus/ooxml-core/internal/progressive-layout-observers': fileURLToPath(
          new URL('../packages/core/src/internal/progressive-layout-observers.ts', import.meta.url),
        ),
        '@silurus/ooxml-core/internal/chart-context': fileURLToPath(
          new URL('../packages/core/src/internal/chart-context.ts', import.meta.url),
        ),
        '@silurus/ooxml-core/internal/comment-context': fileURLToPath(
          new URL('../packages/core/src/internal/comment-context.ts', import.meta.url),
        ),
        '@silurus/ooxml-core/internal/read-only-comment-contract': fileURLToPath(
          new URL('../packages/core/src/internal/read-only-comment-contract.ts', import.meta.url),
        ),
        '@silurus/ooxml-core/internal/read-only-comment-margin': fileURLToPath(
          new URL('../packages/core/src/internal/read-only-comment-margin.ts', import.meta.url),
        ),
        '@silurus/ooxml-core/internal/read-only-comment-decoration': fileURLToPath(
          new URL('../packages/core/src/internal/read-only-comment-decoration.ts', import.meta.url),
        ),
        '@silurus/ooxml-core/internal/virtual-scroll': fileURLToPath(
          new URL('../packages/core/src/internal/virtual-scroll.ts', import.meta.url),
        ),
        '@silurus/ooxml-core/internal/dom-interaction-boundary': fileURLToPath(
          new URL('../packages/core/src/internal/dom-interaction-boundary.ts', import.meta.url),
        ),
        '@silurus/ooxml-core/internal/dom-geometry': fileURLToPath(
          new URL('../packages/core/src/internal/dom-geometry.ts', import.meta.url),
        ),
        '@silurus/ooxml-core/internal/script-preload-accumulator': fileURLToPath(
          new URL('../packages/core/src/internal/script-preload-accumulator.ts', import.meta.url),
        ),
        '@silurus/ooxml-core/internal/sha256': fileURLToPath(
          new URL('../packages/core/src/crypto/sha256.ts', import.meta.url),
        ),
        '@silurus/ooxml-core/internal/outset-outline': fileURLToPath(
          new URL('../packages/core/src/shape/outset-outline.ts', import.meta.url),
        ),
        '@silurus/ooxml-core/internal/font-stack': fileURLToPath(
          new URL('../packages/core/src/fonts/font-stack.ts', import.meta.url),
        ),
        '@silurus/ooxml-core/internal/worker-model-source': fileURLToPath(
          new URL('../packages/core/src/source/worker-model-source.ts', import.meta.url),
        ),
        // Viewer collaborators have matching source and declaration shims in
        // core/src/internal; resolve them before the bare core entry alias.
        '@silurus/ooxml-core/internal/': fileURLToPath(
          new URL('../packages/core/src/internal/', import.meta.url),
        ),
        '@silurus/ooxml-core/worker': fileURLToPath(
          new URL('../packages/core/src/worker/index.ts', import.meta.url),
        ),
        '@silurus/ooxml-core': pkgSrc('core'),
      },
    },
  },
});
