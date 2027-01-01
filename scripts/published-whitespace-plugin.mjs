// Remove the whitespace Vite leaves in the published ES library chunks.
//
// For an ES library build Vite runs Rolldown's minifier with `codegen: false`
// (compress and mangle, but keep the printer's indentation and line breaks)
// because Oxc's whitespace-free printer drops `/* @__PURE__ */` annotations,
// and a consumer bundler needs those to tree-shake what it imports from us.
// Setting `codegen: { removeWhitespace: true }` together with
// `comments.annotation` still drops every annotation (Rolldown 1.0.3), so
// this pass prints the already minified chunk again with swc, without
// compressing or mangling, keeping every comment: the annotations, the
// `/* @vite-ignore */` hints, `/*!` legal notices and the
// `// optional-renderer:` ownership markers the boundary checks read.
// Jsdoc and other comments are already gone at this point.
//
// Apart from swc's hygiene renames of shadowing local bindings (an
// already mangled `e` becomes `e1`, a shorthand `{e}` becomes `{e:e1}`), the
// syntax tree is unchanged; only its printing is. A bundler that
// re-bundles the package minifies it again, so what an application ships is
// the same either way; the pass shrinks what is downloaded without a
// bundler (a `<script type="module">` from a CDN) and the package tarball.
//
// Chunk content hashes are computed before this hook, so a different swc
// version can change a chunk's bytes under an unchanged file name. The
// published paths carry the package version, so a release never reuses one.
//
// Only the library build is re-printed: Storybook loads this config with its
// plugins for an application build Vite already minifies fully.
import { minify } from '@swc/core';

export function publishedWhitespace() {
  return {
    name: 'ooxml-published-whitespace',
    apply: (config, env) => env.command === 'build' && Boolean(config.build?.lib),
    generateBundle: {
      // After Rolldown's own minification, which runs before this hook.
      order: 'post',
      async handler(options, bundle) {
        if (options.format !== 'es') return;
        if (options.sourcemap) throw new Error('published-whitespace: the pass does not remap source maps');
        await Promise.all(Object.values(bundle).map(async (output) => {
          if (output.type !== 'chunk' || !/\.m?js$/.test(output.fileName)) return;
          const { code } = await minify(output.code, {
            compress: false,
            mangle: false,
            module: true,
            format: { comments: 'all' },
          });
          output.code = code;
        }));
      },
    },
  };
}
