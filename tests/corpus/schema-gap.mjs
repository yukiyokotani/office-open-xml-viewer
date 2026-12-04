#!/usr/bin/env node
// Gap between the ECMA-376 schema vocabulary and the public specimen corpus.
//
//   node tests/corpus/schema-gap.mjs [--ns w,a] [--top N] [--element w:pgBorders]
//        [--json FILE] [--all]
//
// The schema side is read from the Transitional RELAX NG schemas of ECMA-376
// Part 4 in the local, ignored spec/ directory (lib/rnc.mjs): every
// parent>child nesting, every attribute and every value of a literal-choice
// attribute type. The corpus side is the `covers` vocabulary of every built
// case (lib/features.mjs) with the part kind dropped, since the schema does not
// say which package part an element lives in. The report lists, per namespace,
// how much of the schema the corpus uses, then the uncovered vocabulary grouped
// by element (the child of a nesting, the owner of an attribute): elements the
// corpus never uses first, then by the number of uncovered selectors.
//
// Unlike gap.mjs this needs no private corpus, and it reports vocabulary no
// sample uses at all. It does not say which vocabulary changes what a viewer
// draws: read the element's section of Part 1 before writing a specimen.
// --json writes every schema selector with its coverage, for tooling that
// ranks the groups.
//
// Schema files for parts no renderer reads (document properties, bibliography,
// custom XML, calculation chain, shared-workbook revisions, connections, query
// tables, pivot cache records, mail merge, web and view settings) are excluded
// unless --all is given. Without spec/ the script says so and exits 0.

import { existsSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { REPO_ROOT, buildCase, loadCases } from './lib/cases.mjs';
import { packageFeatures } from './lib/features.mjs';
import { readRncDirectory, schemaVocabulary } from './lib/rnc.mjs';
import { NS } from './lib/xml.mjs';

const args = process.argv.slice(2);
const opt = (name) => { const i = args.indexOf(name); return i < 0 ? undefined : args[i + 1]; };
const top = Number(opt('--top') ?? 40);
const nsFilter = opt('--ns') ? new Set(opt('--ns').split(',')) : null;
const element = opt('--element');
const includeAll = args.includes('--all');

const RNC_DIR = join(REPO_ROOT, 'spec', 'ecma-376', 'part4', 'OfficeOpenXML-RELAXNG-Transitional');
if (!existsSync(RNC_DIR)) {
  console.log('No ECMA-376 Part 4 Transitional RELAX NG schemas at spec/ecma-376/part4/OfficeOpenXML-RELAXNG-Transitional/ — nothing to compare.');
  process.exit(0);
}

const SKIP_SCHEMAS = /bibliography|docPropsVTypes|documentProperties|Custom_File_Properties|Extended_File_Properties|Additional_?Characteristics|Calculation_Chain|Revision|Custom_XML|customXml|User_Data|Mail_Merge|Web_Settings|Connections|Query_Table|Pivot_Table_Cache_Records|Volatile|Metadata|Comment_Authors|View_Properties|Synchronization|Presentation_Properties/i;

const PREFIX = new Map(Object.entries({
  ...NS,
  o: 'urn:schemas-microsoft-com:office:office',
  w10: 'urn:schemas-microsoft-com:office:word',
  xvml: 'urn:schemas-microsoft-com:office:excel',
  pvml: 'urn:schemas-microsoft-com:office:powerpoint',
  dgm: 'http://schemas.openxmlformats.org/drawingml/2006/diagram',
  cdr: 'http://schemas.openxmlformats.org/drawingml/2006/chartDrawing',
  lc: 'http://schemas.openxmlformats.org/drawingml/2006/lockedCanvas',
  ac: 'http://schemas.openxmlformats.org/officeDocument/2006/characteristics',
}).map(([prefix, uri]) => [uri, prefix]));
// An element in no namespace (VML's <xml> wrapper) shows as `(none):xml`.
const short = (text) => text.replace(/\{([^}]*)\}/g, (_, uri) => `${uri === '' ? '(none)' : PREFIX.get(uri) ?? uri}:`);
const prefixOf = (selector) => short(/^\{[^}]*\}/.exec(selector)?.[0] ?? '').replace(/:$/, '');
const kindOf = (selector) => (selector.includes('@') ? (selector.includes('=') ? 'value' : 'attr') : 'child');
/** The element a selector is about: the child of a nesting, the owner of an attribute. */
const familyOf = (selector) => (selector.includes('@') ? selector.slice(0, selector.indexOf('@')) : selector.slice(selector.indexOf('>') + 1));

const vocabulary = schemaVocabulary(readRncDirectory(RNC_DIR));
const corpus = new Set();
for (const c of await loadCases()) {
  for (const f of packageFeatures(c.format, buildCase(c))) corpus.add(f.slice(f.indexOf('|') + 1));
}

const rows = [];
for (const [selector, schemas] of vocabulary) {
  if (!includeAll && [...schemas].every((s) => SKIP_SCHEMAS.test(s))) continue;
  rows.push({ selector: short(selector), family: short(familyOf(selector)), ns: prefixOf(selector), kind: kindOf(selector), covered: corpus.has(selector), schemas: [...schemas] });
}
if (opt('--json')) writeFileSync(opt('--json'), `${JSON.stringify(rows, null, 1)}\n`);

if (element) {
  const list = rows.filter((r) => r.family === element);
  console.log(`${element}: ${list.filter((r) => r.covered).length} / ${list.length} selectors covered`);
  for (const r of list.sort((a, b) => Number(a.covered) - Number(b.covered) || (a.selector < b.selector ? -1 : 1))) {
    console.log(`  ${r.covered ? '✓' : ' '} ${r.selector}`);
  }
  process.exit(0);
}

const shown = rows.filter((r) => !nsFilter || nsFilter.has(r.ns));
const table = new Map();
for (const r of shown) {
  const t = table.get(r.ns) ?? { child: [0, 0], attr: [0, 0], value: [0, 0] };
  t[r.kind][1] += 1;
  if (r.covered) t[r.kind][0] += 1;
  table.set(r.ns, t);
}
const pct = ([a, b]) => (b ? `${a}/${b} ${(100 * a / b).toFixed(1)}%`.padEnd(20) : '-'.padEnd(20));
console.log(`schema selectors ${shown.length}${includeAll ? '' : ' (non-rendering schema parts excluded; --all to include)'}, covered by the corpus ${shown.filter((r) => r.covered).length}`);
console.log(`${'ns'.padEnd(8)}${'nesting'.padEnd(20)}${'attributes'.padEnd(20)}values`);
for (const [ns, t] of [...table].sort((a, b) => b[1].child[1] - a[1].child[1])) {
  console.log(`${ns.padEnd(8)}${pct(t.child)}${pct(t.attr)}${pct(t.value)}`);
}

const usedElements = new Set(shown.filter((r) => r.covered && r.kind === 'child').map((r) => r.family));
const groups = new Map();
for (const r of shown) {
  if (r.covered) continue;
  if (!groups.has(r.family)) groups.set(r.family, []);
  groups.get(r.family).push(r.selector);
}
const ranked = [...groups].sort((a, b) => Number(usedElements.has(a[0])) - Number(usedElements.has(b[0]))
  || b[1].length - a[1].length || (a[0] < b[0] ? -1 : 1));
console.log(`\nuncovered groups ${ranked.length} (elements the corpus never uses: ${ranked.filter(([f]) => !usedElements.has(f)).length})`);
for (const [family, list] of ranked.slice(0, top)) {
  console.log(`  ${usedElements.has(family) ? ' ' : '*'} ${family}  (${list.length})  ${list.slice(0, 3).join('  ')}`);
}
if (ranked.length > top) console.log(`  … ${ranked.length - top} more (--top N, --ns PREFIXES, --element NAME)`);
