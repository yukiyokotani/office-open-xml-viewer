#!/usr/bin/env node
// Gap between the ECMA-376 schema vocabulary and the public specimen corpus.
//
//   node tests/corpus/schema-gap.mjs [--ns w,a] [--top N] [--element w:pgBorders]
//        [--json FILE] [--all]
//
// The schema side is read from the Transitional RELAX NG schemas of ECMA-376
// Part 4 in the local, ignored spec/ directory
// (spec/ecma-376/part4/OfficeOpenXML-RELAXNG-Transitional/, as Ecma publishes
// them) by lib/rnc.mjs: for every element reachable from a part schema's
// start, each parent>child nesting (and the part's root element), each
// attribute, and each value of an attribute whose type is a pure choice of
// literals. Types that mix literals with a datatype (`255 | 0..180`) and list
// types contribute the attribute name only. An element wildcard (the content
// of a:graphicData and of extension lists) makes reachable the global
// elements it admits from the part schema's own includes, other than part
// roots; that is how a:tbl, pic:pic or c:chart are reached. It adds no
// nesting selector of its own.
//
// The corpus side is what the built specimens actually contain, read from
// every XML part of every package (not only the features a case declares in
// `covers`): each nesting, root element, attribute and attribute value.
// Values are compared as XML parses them (line breaks and tabs normalized,
// character references decoded) and by the literal's datatype: a `string "…"`
// literal matches only the exact value; a token literal (a bare literal in
// the RELAX NG files) also a value whose XML whitespace collapses to it; an
// integer-typed literal (`xsd:byte "00"`) any value of the same integer. Namespace declarations are taken as written: the corpus builder
// writes none with a character reference.
//
// The report gives, per namespace, how much of the schema the corpus uses,
// then the uncovered selectors grouped by the element they are about (the
// child of a nesting, the owner of an attribute; `lc:lockedCanvas>a:sp` is
// under a:sp): elements no specimen contains first (marked *), then by the
// number of uncovered selectors.
//   --ns w,a        restrict the report to these element namespace prefixes
//   --top N         list N groups (default 40)
//   --element NAME  list one element's selectors with their coverage
//   --json FILE     write every selector with its coverage and part schemas
//   --all           include part schemas no renderer reads
//
// Unlike gap.mjs this needs no private corpus and finds vocabulary no sample
// uses. It does not say which vocabulary changes what a viewer draws: read the
// element's section of Part 1 before writing a specimen. By default it leaves
// out vocabulary reachable only from part schemas no renderer reads (document
// properties, bibliography, custom XML, calculation chain, shared-workbook
// revisions and user data, connections, query tables, pivot cache records,
// single-cell XML maps, volatile dependencies, metadata, mail merge, web,
// view and presentation properties, slide synchronization, user-defined
// tags). Without spec/ it says so and exits 0.

import { existsSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { readZip, scanXml } from '../visual/corpus-features.mjs';
import { REPO_ROOT, buildCase, loadCases } from './lib/cases.mjs';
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

// Part schemas (files with a `start`) whose parts no renderer reads.
const SKIP_PARTS = /^(Shared_(Additional_Characteristics|Bibliography|Custom_File_Properties|Custom_XML_Data_Storage_Properties|Extended_File_Properties)|SpreadsheetML_(Calculation_Chain|Connections|Custom_XML_Mappings|Metadata|Pivot_Table_Cache_Records|Query_Table|Shared_Workbook_Revision_Headers|Shared_Workbook_Revision_Log|Shared_Workbook_User_Data|Single_Cell_Table_Definitions|Volatile_Dependencies)|PresentationML_(Presentation_Properties|Slide_Synchronization_Data|User-Defined_Tags|View_Properties)|WordprocessingML_(Mail_Merge_Recipient_Data|Web_Settings))\.rnc$/;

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
  sl: 'http://schemas.openxmlformats.org/schemaLibrary/2006/main',
  xml: 'http://www.w3.org/XML/1998/namespace',
}).map(([prefix, uri]) => [uri, prefix]));
const short = (text) => text.replace(/\{([^}]*)\}/g, (_, uri) => `${PREFIX.get(uri) ?? uri}:`);
const kindOf = (selector) => (selector.includes('@') ? (selector.includes('=') ? 'value' : 'attr') : 'child');
/** The element a selector is about: the child of a nesting, the owner of an attribute. */
const familyOf = (selector) => (selector.includes('@') ? selector.slice(0, selector.indexOf('@')) : selector.slice(selector.indexOf('>') + 1));
/** Namespace prefix of a (qualified) element name; `(none)` for a name in no namespace. */
const prefixOf = (name) => (name.startsWith('{') ? short(name.slice(0, name.indexOf('}') + 1)).replace(/:$/, '') : '(none)');

/** Attribute value as an XML parser reports it (scanXml keeps it raw): literal
 * line breaks and tabs normalized to spaces (XML 1.0 §3.3.3), then character
 * and entity references decoded, so `&#x9;` stays a tab. */
const decodeXml = (raw) => raw.replace(/\r\n|[\t\r\n]/g, ' ').replace(/&(?:#x([0-9a-f]+)|#(\d+)|(amp|lt|gt|quot|apos));/gi, (_, hex, dec, name) => (
  hex ? String.fromCodePoint(parseInt(hex, 16)) : dec ? String.fromCodePoint(Number(dec))
    : { amp: '&', lt: '<', gt: '>', quot: '"', apos: "'" }[name.toLowerCase()]));

// Corpus vocabulary: every nesting, attribute and value in every XML part.
/** XML Schema whitespace `collapse`: runs of XML space to one, ends trimmed. */
const collapse = (value) => value.replace(/[ \t\r\n]+/g, ' ').replace(/^ | $/g, '');
/** Canonical integer, or null when the value is not one. */
const integer = (value) => (/^[+-]?\d+$/.test(value) ? BigInt(value).toString() : null);
const INTEGER_TYPES = new Set(['byte', 'short', 'int', 'long', 'integer', 'nonNegativeInteger', 'positiveInteger', 'unsignedByte', 'unsignedShort', 'unsignedInt', 'unsignedLong']);

const corpus = new Set();
const corpusTokens = new Set(); // value selectors with XML whitespace collapsed
const corpusElements = new Set();
for (const c of await loadCases()) {
  const zip = readZip(buildCase(c));
  for (const name of zip.names) {
    if (!/\.(xml|rels|vml)$/.test(name)) continue;
    scanXml(zip.read(name).toString('utf8'), {
      onStart(el, stack) {
        corpusElements.add(el.name);
        corpus.add(`${stack.length ? stack[stack.length - 1].name : ''}>${el.name}`);
        for (const [attr, value] of el.attrs) {
          corpus.add(`${el.name}@${attr}`);
          const decoded = decodeXml(value);
          corpus.add(`${el.name}@${attr}=${decoded}`);
          corpusTokens.add(`${el.name}@${attr}=${collapse(decoded)}`);
        }
      },
      onEnd() {},
    });
  }
}

const { selectors: vocabulary, valueTypes } = schemaVocabulary(readRncDirectory(RNC_DIR));
// Integer values of the corpus by attribute, canonical form.
const corpusIntegers = new Set();
for (const key of corpusTokens) {
  const eq = key.indexOf('=', key.indexOf('@'));
  const n = integer(key.slice(eq + 1));
  if (n !== null) corpusIntegers.add(`${key.slice(0, eq)}=${n}`);
}
/** Whether the corpus has a value the schema literal of `selector` accepts. */
function valueCovered(selector) {
  if (corpus.has(selector)) return true;
  const dt = valueTypes.get(selector);
  if (dt === undefined || dt === 'string') return false;
  if (corpusTokens.has(selector)) return true;
  if (!INTEGER_TYPES.has(dt)) return false;
  const eq = selector.indexOf('=', selector.indexOf('@'));
  const n = integer(selector.slice(eq + 1));
  return n !== null && corpusIntegers.has(`${selector.slice(0, eq)}=${n}`);
}
const rows = [];
for (const [selector, parts] of vocabulary) {
  if (!includeAll && [...parts].every((p) => SKIP_PARTS.test(p))) continue;
  const family = familyOf(selector);
  rows.push({
    selector: short(selector), family: short(family), ns: prefixOf(family), kind: kindOf(selector),
    covered: valueCovered(selector), elementInCorpus: corpusElements.has(family), parts: [...parts].sort(),
  });
}
if (opt('--json')) writeFileSync(opt('--json'), `${JSON.stringify(rows, null, 1)}\n`);

if (element) {
  const list = rows.filter((r) => r.family === element);
  console.log(`${element}: ${list.filter((r) => r.covered).length} / ${list.length} selectors covered${list.length && !list[0].elementInCorpus ? '; no specimen contains the element' : ''}`);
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
const pct = ([a, b]) => (b ? `${a}/${b} ${(100 * a / b).toFixed(1)}%` : '-').padEnd(20);
console.log(`schema selectors ${shown.length}${includeAll ? '' : ' (part schemas no renderer reads left out; --all to include)'}, covered by the corpus ${shown.filter((r) => r.covered).length}`);
const nsWidth = Math.max(8, ...[...table.keys()].map((ns) => ns.length + 2));
console.log(`${'ns'.padEnd(nsWidth)}${'nesting'.padEnd(20)}${'attributes'.padEnd(20)}values`);
for (const [ns, t] of [...table].sort((a, b) => b[1].child[1] - a[1].child[1])) {
  console.log(`${ns.padEnd(nsWidth)}${pct(t.child)}${pct(t.attr)}${pct(t.value)}`);
}

const groups = new Map();
for (const r of shown) {
  if (r.covered) continue;
  if (!groups.has(r.family)) groups.set(r.family, { inCorpus: r.elementInCorpus, list: [] });
  groups.get(r.family).list.push(r.selector);
}
const ranked = [...groups].sort((a, b) => Number(a[1].inCorpus) - Number(b[1].inCorpus)
  || b[1].list.length - a[1].list.length || (a[0] < b[0] ? -1 : 1));
console.log(`\nuncovered groups ${ranked.length} (elements no specimen contains: ${ranked.filter(([, g]) => !g.inCorpus).length})`);
for (const [family, { inCorpus, list }] of ranked.slice(0, top)) {
  console.log(`  ${inCorpus ? ' ' : '*'} ${family}  (${list.length})  ${list.slice(0, 3).join('  ')}`);
}
if (ranked.length > top) console.log(`  … ${ranked.length - top} more (--top N, --ns PREFIXES, --element NAME)`);
