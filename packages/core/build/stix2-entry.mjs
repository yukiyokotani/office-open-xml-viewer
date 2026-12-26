// Entry for the pre-bundled MathJax v4 + STIX Two Math converter.
//
// esbuild bundles this (and only this) into `assets/mathjax-stix2.js`, an
// opaque, tree-shaken, minified IIFE (~4 MB). The renderer loads that asset
// lazily, so it never bloats non-math viewers and is never re-bundled by the
// consuming app's bundler. The STIX2 font is baked in statically: the
// math-relevant glyph ranges below are imported up-front so `dynamicSetup`
// marks them loaded → DOM-free, zero network, zero cross-origin (no on-demand
// range fetches). ECMA-376's shared-math schema permits m:sty p/b/i/bi on
// equation runs; Latin glyphs in those four styles need all four ranges.
// Cyrillic, phonetics and dingbats remain omitted to
// keep the opt-in asset smaller.
import { mathjax } from '@mathjax/src/mjs/mathjax.js';
import { MathML } from '@mathjax/src/mjs/input/mathml.js';
import { SVG } from '@mathjax/src/mjs/output/svg.js';
import { liteAdaptor } from '@mathjax/src/mjs/adaptors/liteAdaptor.js';
import { RegisterHTMLHandler } from '@mathjax/src/mjs/handlers/html.js';
import { MathJaxStix2Font } from '@mathjax/mathjax-stix2-font/mjs/svg.js';
import '@mathjax/mathjax-stix2-font/mjs/svg/dynamic/accents-other.js';
import '@mathjax/mathjax-stix2-font/mjs/svg/dynamic/accents.js';
import '@mathjax/mathjax-stix2-font/mjs/svg/dynamic/arrows.js';
import '@mathjax/mathjax-stix2-font/mjs/svg/dynamic/calligraphic.js';
import '@mathjax/mathjax-stix2-font/mjs/svg/dynamic/double-struck.js';
import '@mathjax/mathjax-stix2-font/mjs/svg/dynamic/enclosed.js';
import '@mathjax/mathjax-stix2-font/mjs/svg/dynamic/fraktur.js';
import '@mathjax/mathjax-stix2-font/mjs/svg/dynamic/greek.js';
import '@mathjax/mathjax-stix2-font/mjs/svg/dynamic/latin-b.js';
import '@mathjax/mathjax-stix2-font/mjs/svg/dynamic/latin-bi.js';
import '@mathjax/mathjax-stix2-font/mjs/svg/dynamic/latin-i.js';
import '@mathjax/mathjax-stix2-font/mjs/svg/dynamic/latin.js';
import '@mathjax/mathjax-stix2-font/mjs/svg/dynamic/math.js';
import '@mathjax/mathjax-stix2-font/mjs/svg/dynamic/monospace.js';
import '@mathjax/mathjax-stix2-font/mjs/svg/dynamic/sans-serif.js';
import '@mathjax/mathjax-stix2-font/mjs/svg/dynamic/script.js';
import '@mathjax/mathjax-stix2-font/mjs/svg/dynamic/shapes.js';
import '@mathjax/mathjax-stix2-font/mjs/svg/dynamic/stretchy.js';
import '@mathjax/mathjax-stix2-font/mjs/svg/dynamic/symbols-other.js';
import '@mathjax/mathjax-stix2-font/mjs/svg/dynamic/symbols.js';
import '@mathjax/mathjax-stix2-font/mjs/svg/dynamic/upright.js';
import '@mathjax/mathjax-stix2-font/mjs/svg/dynamic/variants.js';

const adaptor = liteAdaptor();
RegisterHTMLHandler(adaptor);
// MathJax v4 advertises every STIX2 dynamic range to a new font instance,
// including ranges we did not bundle. Their placeholder characters otherwise
// trigger an async load that this self-contained asset cannot satisfy. Remove
// those ranges before SVG constructs its font, so their characters use MathJax's
// synchronous unknown-glyph fallback instead of a retry and unhandled rejection.
for (const name of ['cyrillic', 'dingbats', 'phonetics']) {
  delete MathJaxStix2Font.dynamicFiles[name];
}
// `linebreaks.inline:false` + `displayOverflow:'overflow'`: never auto-break an
// equation into multiple sibling <svg>s (MathJax v4 separates them with
// <mjx-break>, which our single-<svg> extraction / <img> rasterization can't
// consume — a long equation would otherwise silently fail to load).
const svgJax = new SVG({
  fontData: MathJaxStix2Font,
  fontCache: 'none',
  displayOverflow: 'overflow',
  linebreaks: { inline: false },
});
// MathJax sets limits, accents and braces with the operator spacing of TeX's
// cmex10. These are the values of the font's own MATH table: UpperLimitGapMin,
// LowerLimitGapMin, UpperLimitBaselineRiseMin and LowerLimitBaselineDropMin. It
// has none for the last, TeX's padding outside the limits; Office leaves none.
Object.assign(svgJax.font.params, {
  big_op_spacing1: 0.135,
  big_op_spacing2: 0.135,
  big_op_spacing3: 0.3,
  big_op_spacing4: 0.67,
  big_op_spacing5: 0,
});
// A bar fraction in a line of text: FractionNumeratorShiftUp and
// FractionDenominatorShiftDown of the same table, where MathJax keeps .394 and
// .345 of cmsy10. Word and PowerPoint draw it with the values of Cambria Math,
// .586 and .497. The display shifts stay: .676 and .686 are nearer to theirs,
// .757 and .669, than the .64 of the font.
Object.assign(svgJax.font.params, { num2: 0.585, denom2: 0.585 });
// MathJax takes denom2 for a stack without a bar too. This is StackTopShiftUp
// and StackBottomShiftDown.
const mfrac = svgJax.factory.getNodeClass('mfrac').prototype;
const { getUVQ } = mfrac;
mfrac.getUVQ = function (display) {
  const params = { ...this.font.params, num3: 0.47, denom2: 0.385 };
  return getUVQ.call({ childNodes: this.childNodes, font: { params } }, display);
};
// MathJax lets the bar of a fraction stand out by .1em on both sides and adds TeX's
// \nulldelimiterspace outside. Word, PowerPoint and Excel draw the bar as wide as
// its widest part with nothing beside it, except .1em on both sides where the
// numerator or denominator is a fraction itself (Windows PDFs of all three).
svgJax.font.params.nulldelimiterspace = 0;
const { getFractionBBox, makeFraction } = mfrac;
const isFraction = (part) => part.node.isKind('mfrac')
  || (part.node.isKind('mrow') || part.node.isKind('mstyle') || part.node.isKind('inferredMrow'))
  && part.childNodes.length === 1 && isFraction(part.childNodes[0]);
mfrac.getFractionBBox = function (bbox, display, thickness) {
  getFractionBBox.call(this, bbox, display, thickness);
  if (!this.childNodes.some(isFraction)) bbox.w -= 0.2;
};
mfrac.makeFraction = function (display, thickness) {
  const { params } = this.font;
  const overhang = this.childNodes.some(isFraction);
  if (!overhang) params.nulldelimiterspace = -0.1;
  makeFraction.call(this, display, thickness);
  if (overhang) return;
  params.nulldelimiterspace = 0;
  const { adaptor } = this;
  const bar = adaptor.lastChild(this.dom[0]);
  adaptor.setAttribute(bar, 'x', 0);
  adaptor.setAttribute(bar, 'width', this.fixed(this.getBBox().w));
};
const doc = mathjax.document('', { InputJax: new MathML(), OutputJax: svgJax });

// Force-load every bundled dynamic glyph range into the font instance up-front.
//
// `dynamicSetup` (run by the range imports above) only stores a `setup(font)`
// closure on each `dynamicFiles` entry; the glyphs aren't defined until that
// closure runs (normally triggered by an on-demand, async, cross-origin fetch).
// Since the ranges are already bundled, we run the closures synchronously here
// against the output's font instance. This makes every bundled styled glyph (script,
// fraktur, double-struck, calligraphic, sans-serif, stretchy bars, …) render
// as a `<path>` immediately — no `<text>` fallback (wrong font/metrics), no
// "retry" exception, and no network request.
// This constructor is MathJax font-class metadata, not a code generator.
const dynamicFiles = svgJax.font.constructor.dynamicFiles;
for (const name of Object.keys(dynamicFiles)) {
  try {
    dynamicFiles[name].setup(svgJax.font);
  } catch {
    /* a range with no real setup (shouldn't happen — all are imported) */
  }
}

// Exposed on globalThis so the lazily-injected script hands the API back to the
// renderer. Returns a standalone `<svg>…</svg>` string (currentColor fill, a
// `0 -minY w h` viewBox in 1000-units/em).
globalThis.__ooxmlStix2 = {
  mathml2svg(mathml) {
    const node = doc.convert(mathml, { display: true });
    const html = adaptor.outerHTML(node);
    // Use the FIRST <svg and the LAST </svg>: stretchy glyphs (overlines, norm
    // bars, big operators) emit a NESTED <svg>, so matching the first </svg>
    // would truncate the markup into a broken (img-unloadable) fragment.
    const s = html.indexOf('<svg');
    const e = html.lastIndexOf('</svg>');
    return s >= 0 && e >= 0 ? html.slice(s, e + 6) : html;
  },
};
