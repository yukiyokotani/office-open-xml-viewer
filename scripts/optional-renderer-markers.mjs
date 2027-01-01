// The built-bundle boundary checks need five ownership markers, not Rolldown's
// per-module debug comments. Derive them from retained modules so tree-shaken
// imports do not look like a leaked implementation. No source paths outside
// this fixed public allowlist are emitted.
const implementations = [
  'packages/core/src/chart/renderer.ts',
  'packages/core/src/chart/chart-ex-renderer.ts',
  'packages/core/src/chart/three-d-renderer.ts',
  'packages/core/src/chart/region-map-natural-earth.generated.ts',
  'packages/core/src/image/tiff.ts',
];

// Modules that hold a part of an implementation. A chunk that retains only
// such a part is still marked with its implementation, so the boundary checks
// also see a default entry that reaches the part alone.
export const implementationParts = {
  'packages/core/src/chart/three-d-renderer.ts': [
    'packages/core/src/chart/three-d-axes.ts',
    'packages/core/src/chart/three-d-data-label.ts',
    'packages/core/src/chart/three-d-datum-paint.ts',
    'packages/core/src/chart/three-d-faces.ts',
    'packages/core/src/chart/three-d-legend.ts',
    'packages/core/src/chart/three-d-marker.ts',
    'packages/core/src/chart/three-d-paint-budget.ts',
    'packages/core/src/chart/three-d-text-font.ts',
  ],
};

export function optionalRendererMarkers() {
  return {
    name: 'optional-renderer-markers',
    renderChunk(code, chunk) {
      const retained = Object.entries(chunk.modules)
        .filter(([, module]) => module.renderedLength > 0)
        .map(([id]) => id.replaceAll('\\', '/').split('?')[0]);
      const markers = implementations.filter(path =>
        [path, ...(implementationParts[path] ?? [])].some(part => retained.some(id => id.endsWith(`/${part}`))));
      if (markers.length === 0) return null;
      return { code: `${markers.map(path => `// optional-renderer: ${path}`).join('\n')}\n${code}`, map: null };
    },
  };
}
