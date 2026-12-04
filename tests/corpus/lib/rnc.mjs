// Schema vocabulary from the ECMA-376 RELAX NG compact schemas.
//
// Reads the generated .rnc files (the Transitional set in Part 4, which is what
// real documents use) and reduces them to the selector vocabulary of
// lib/features.mjs without the part kind:
//   {ns}parent>{ns}child            (`>{ns}root` for a part's root element)
//   {ns}element@{ns}attr
//   {ns}element@{ns}attr=value    (attributes whose type is a choice of literals)
// so `corpus:schema-gap` can compare the specification with the corpus.
//
// The parser covers the subset of RELAX NG compact syntax the ECMA generator
// emits: namespace/datatypes declarations (with the implicit `xml` prefix),
// include, named definitions with =, |= and &=, element/attribute patterns
// with name classes, groups, choices, interleaves, occurrence markers,
// datatypes with parameters and exceptions, literals, mixed and list.
// Annotations and comments are skipped. Name-class wildcards (anyName, ns:*)
// contribute nothing: they name no vocabulary.
//
// Names are written as tests/visual/corpus-features.mjs writes them, so the
// two sets compare directly: `{uri}local` in a namespace, bare `local` in
// none (VML's <xml> wrapper, unprefixed attributes).
//
// Definitions are global across the files, as the ECMA files include each
// other with unique, prefixed definition names. Each file with a `start` is a
// part schema; vocabulary is kept only for elements reachable from a part's
// start, and every selector records the parts that reach it.

import { readFileSync, readdirSync } from 'node:fs';
import { join } from 'node:path';

const XML_NS = 'http://www.w3.org/XML/1998/namespace';
const KEYWORDS = new Set(['element', 'attribute', 'mixed', 'list', 'empty', 'text', 'notAllowed', 'parent', 'external', 'string', 'token']);

function tokenize(src) {
  const toks = [];
  let i = 0;
  while (i < src.length) {
    const c = src[i];
    if (/\s/.test(c)) { i++; continue; }
    if (c === '#') { while (i < src.length && src[i] !== '\n') i++; continue; }
    if (c === '[') { // annotation: skip it balanced, honouring quoted strings
      let depth = 0;
      while (i < src.length) {
        const d = src[i];
        if (d === '"' || d === "'") { i = src.indexOf(d, i + 1); }
        else if (d === '[') depth++;
        else if (d === ']' && --depth === 0) { i++; break; }
        i++;
      }
      continue;
    }
    if (c === '"' || c === "'") {
      const q = src.startsWith(c.repeat(3), i) ? c.repeat(3) : c;
      const end = src.indexOf(q, i + q.length);
      if (end < 0) throw new Error('unterminated literal');
      toks.push({ k: 'str', v: src.slice(i + q.length, end) });
      i = end + q.length;
      continue;
    }
    const two = src.slice(i, i + 2);
    if (two === '|=' || two === '&=') { toks.push({ k: 'p', v: two }); i += 2; continue; }
    if ('={}(),|&?*+~-'.includes(c)) { toks.push({ k: 'p', v: c }); i++; continue; }
    const m = /^\\?[A-Za-z_][\w.-]*(?::(?:[A-Za-z_][\w.-]*|\*))?/.exec(src.slice(i));
    if (!m) throw new Error(`unexpected ${JSON.stringify(c)} at offset ${i}`);
    toks.push({ k: 'id', v: m[0].replace(/^\\/, ''), esc: m[0][0] === '\\' });
    i += m[0].length;
  }
  return toks;
}

/** Parse one .rnc source into { ns: Map prefix→uri, defaultNs, defs: [{name, body}], includes: [file] }.
 * `start = …` is returned as a definition named `start`. */
export function parseRnc(src, label = 'schema') {
  const toks = tokenize(src);
  let p = 0;
  const peek = () => toks[p];
  const next = () => toks[p++];
  const is = (v) => toks[p] !== undefined && toks[p].k !== 'str' && toks[p].v === v;
  const fail = (what) => { throw new Error(`${label}: expected ${what}, got ${JSON.stringify(toks[p]?.v)} (token ${p})`); };
  const expect = (v) => { if (!is(v)) fail(v); p++; };
  const skipBraces = () => { let d = 0; do { const t = next(); if (!t) fail('}'); if (t.v === '{') d++; else if (t.v === '}') d--; } while (d > 0); };
  const ns = new Map([['xml', XML_NS]]);
  let defaultNs = '';
  const defs = [];
  const includes = [];

  // Names, whether a wildcard admits more (`*` any namespace, `ns:*` only the
  // prefixes in `wildNs`), and the prefixes its `- (p:* | …)` exception removes.
  function nameClass(nc = { names: [], wild: false, wildNs: null, except: [] }, excepting = false) {
    const one = () => {
      if (is('(')) { next(); nameClass(nc, excepting); expect(')'); return; }
      const t = next();
      if (excepting) { if (t.v.endsWith(':*')) nc.except.push(t.v.slice(0, -2)); }
      else if (t.v === '*') { nc.wild = true; nc.anyNs = true; }
      else if (t.v.endsWith(':*')) { nc.wild = true; (nc.wildNs ??= []).push(t.v.slice(0, -2)); }
      else nc.names.push(t.v);
    };
    one();
    while (is('|') || is('-')) {
      const op = next().v;
      if (op === '-') { const saved = excepting; excepting = true; one(); excepting = saved; } else one();
    }
    return nc;
  }
  function primary() {
    const t = peek();
    if (!t) fail('pattern');
    // A bare literal has the token datatype, `string "…"` the string datatype,
    // `xsd:byte "00"` its named datatype.
    if (t.k === 'str') { next(); return { t: 'lit', v: t.v, dt: 'token' }; }
    if (t.v === '(') { next(); const r = pattern(); expect(')'); return r; }
    const kw = !t.esc && KEYWORDS.has(t.v) ? t.v : null;
    if (kw === 'element' || kw === 'attribute') {
      next();
      const { names, wild, anyNs, wildNs, except } = nameClass();
      expect('{'); const body = pattern(); expect('}');
      return { t: kw === 'element' ? 'el' : 'attr', names, wild, wildNs: anyNs ? null : wildNs, except, body };
    }
    if (kw === 'mixed') { next(); expect('{'); const body = pattern(); expect('}'); return body; }
    // A list type is a whitespace-separated token sequence, never one value
    // from a finite set: kept as its own node so no value is taken from it.
    if (kw === 'list') { next(); expect('{'); pattern(); expect('}'); return { t: 'list' }; }
    if (kw === 'empty' || kw === 'text' || kw === 'notAllowed') { next(); return { t: 'none' }; }
    if (kw === 'parent' || kw === 'external') { next(); next(); return { t: 'none' }; }
    if (t.v.includes(':') || kw === 'string' || kw === 'token') { // datatype
      next();
      if (peek()?.k === 'str') return { t: 'lit', v: next().v, dt: t.v.slice(t.v.indexOf(':') + 1) };
      if (is('{')) skipBraces();
      if (is('-')) { next(); primary(); }
      return { t: 'data' };
    }
    next();
    return { t: 'ref', name: t.v };
  }
  function particle() {
    const r = primary();
    while (is('?') || is('*') || is('+')) next();
    return r;
  }
  function pattern() {
    const items = [particle()];
    let op = null;
    while (is(',') || is('|') || is('&')) { op = next().v; items.push(particle()); }
    return items.length === 1 ? items[0] : { t: op === '|' ? 'choice' : 'group', items };
  }

  while (p < toks.length) {
    if (is('namespace') || is('default')) {
      const isDefault = is('default');
      if (isDefault) next();
      expect('namespace');
      const prefix = is('=') ? '' : next().v;
      expect('=');
      const uri = next().v;
      if (prefix) ns.set(prefix, uri);
      if (isDefault) defaultNs = uri;
    } else if (is('datatypes')) {
      next(); next(); expect('='); next();
    } else if (is('include')) {
      next();
      includes.push(next().v);
      if (is('{')) skipBraces();
    } else {
      const name = next().v;
      const op = next()?.v;
      if (op !== '=' && op !== '|=' && op !== '&=') fail(`= after ${name}`);
      defs.push({ name, body: pattern() });
    }
  }
  return { ns, defaultNs, defs, includes };
}

/**
 * Vocabulary of a set of .rnc sources. `selectors`: Map selector → Set of part
 * schemas (the labels of the sources with a `start`) whose start reaches it.
 * `valueTypes`: value selector → datatype of its literal (`token`, `string`,
 * or the XML Schema type such as `byte`), which says how a document value
 * compares with it. `sources` is [{ label, src }].
 */
export function schemaVocabulary(sources) {
  const defines = new Map();
  const definedIn = new Map(); // definition body → source label
  const includesOf = new Map(); // source label → included file names
  const starts = [];
  for (const { label, src } of sources) {
    const parsed = parseRnc(src, label);
    const qualify = (name, isAttribute) => {
      const colon = name.indexOf(':');
      if (colon < 0) {
        if (isAttribute || parsed.defaultNs === '') return name;
        return `{${parsed.defaultNs}}${name}`;
      }
      const uri = parsed.ns.get(name.slice(0, colon));
      if (uri === undefined) return null;
      return uri === '' ? name.slice(colon + 1) : `{${uri}}${name.slice(colon + 1)}`;
    };
    const visit = (n) => {
      if (n.t === 'el' || n.t === 'attr') {
        n.q = n.names.map((x) => qualify(x, n.t === 'attr')).filter(Boolean);
        n.exceptNs = n.except.map((prefix) => parsed.ns.get(prefix)).filter((uri) => uri !== undefined);
        n.onlyNs = n.wildNs?.map((prefix) => parsed.ns.get(prefix)).filter((uri) => uri !== undefined) ?? null;
        visit(n.body);
      } else if (n.items) n.items.forEach(visit);
    };
    includesOf.set(label, parsed.includes);
    for (const d of parsed.defs) {
      visit(d.body);
      if (d.name === 'start') { starts.push({ label, body: d.body }); continue; }
      if (!defines.has(d.name)) defines.set(d.name, []);
      defines.get(d.name).push(d.body);
      definedIn.set(d.body, label);
    }
  }
  // Global elements, other than a part's root. The Ecma generator names a
  // global element's definition `<schema prefix>_<element name>` (a_tbl,
  // dpct_pic) and every type `<schema prefix>_CT_…`, `_EG_…`, `_ST_…`, `_AG_…`;
  // a type whose content is one element has the same shape as a global
  // element (sml_CT_Connections), so the name tells them apart. An element
  // wildcard (graphicData's content, extension lists) admits any global
  // element outside its excepted namespaces, as the XML Schema `xsd:any` it
  // was generated from does. A wildcard reaches only global elements a part
  // schema includes: the part schema's own grammar, not the whole directory,
  // decides what its wildcards can hold. A part's root (w:document, p:sld,
  // the document-property roots) is the start of its own part, never content
  // embedded through a wildcard.
  const roots = new Set(starts.flatMap(({ body }) => contents(body, null).els));
  const globals = [];
  for (const [name, bodies] of defines) {
    const [body] = bodies;
    if (bodies.length !== 1 || body.t !== 'el' || body.names.length !== 1 || roots.has(body)) continue;
    const local = body.names[0].slice(body.names[0].indexOf(':') + 1);
    if (name.endsWith(`_${local}`) && !/_(CT|EG|ST|AG)_/.test(name)) globals.push(body);
  }
  const nsOf = (q) => (q.startsWith('{') ? q.slice(1, q.indexOf('}')) : '');
  const closures = new Map();
  const closureOf = (label) => {
    if (!closures.has(label)) {
      const seen = new Set([label]);
      const queue = [label];
      while (queue.length) for (const f of includesOf.get(queue.pop()) ?? []) if (!seen.has(f)) { seen.add(f); queue.push(f); }
      closures.set(label, seen);
    }
    return closures.get(label);
  };
  const admitted = (wild, part) => globals.filter((g) => closureOf(part).has(definedIn.get(g))
    && g.q.every((q) => !wild.exceptNs.includes(nsOf(q)) && (wild.onlyNs === null || wild.onlyNs.includes(nsOf(q)))));

  // Direct children and attributes of a pattern, through references. Given a
  // part schema, a wildcard yields the global elements it admits there: used
  // for reachability only, so a wildcard adds no nesting selectors.
  function contents(body, part) {
    const els = [];
    const attrs = [];
    const seen = new Set();
    const walk = (n) => {
      if (n.t === 'el') {
        if (n.wild && part) els.push(...admitted(n, part));
        else if (!n.wild) els.push(n);
      }
      else if (n.t === 'attr') attrs.push(n);
      else if (n.t === 'ref') {
        if (seen.has(n.name)) return;
        seen.add(n.name);
        (defines.get(n.name) ?? []).forEach(walk);
      } else if (n.items) n.items.forEach(walk);
    };
    walk(body);
    return { els, attrs };
  }
  // Literal values of an attribute whose type is nothing but a choice of
  // literals; a type that mixes literals with a datatype, or a list, gives none.
  const enumValues = (body) => {
    const values = new Map(); // literal → datatype
    let pure = true;
    const seen = new Set();
    const walk = (n) => {
      if (n.t === 'lit') values.set(n.v, n.dt);
      else if (n.t === 'ref') {
        if (seen.has(n.name)) return;
        seen.add(n.name);
        (defines.get(n.name) ?? []).forEach(walk);
      } else if (n.t === 'choice') n.items.forEach(walk);
      else pure = false;
    };
    walk(body);
    return pure ? [...values] : [];
  };
  // Element patterns reachable from each part schema's start.
  const partsOf = new Map(); // element node → Set of part labels
  const rootSelectors = [];
  for (const { label, body } of starts) {
    const queue = contents(body, null).els;
    for (const root of queue) rootSelectors.push([root, label]);
    while (queue.length) {
      const node = queue.pop();
      if (!partsOf.has(node)) partsOf.set(node, new Set());
      const parts = partsOf.get(node);
      if (parts.has(label)) continue;
      parts.add(label);
      queue.push(...contents(node.body, label).els);
    }
  }
  const vocabulary = new Map();
  const valueTypes = new Map();
  const add = (selector, parts) => {
    if (!vocabulary.has(selector)) vocabulary.set(selector, new Set());
    for (const p of parts) vocabulary.get(selector).add(p);
  };
  for (const [root, label] of rootSelectors) for (const q of root.q) add(`>${q}`, [label]);
  for (const [node, parts] of partsOf) {
    const { els, attrs } = contents(node.body, null);
    for (const parent of node.q) {
      for (const child of els) for (const q of child.q) add(`${parent}>${q}`, parts);
      for (const attr of attrs) {
        const values = enumValues(attr.body);
        for (const name of attr.q) {
          add(`${parent}@${name}`, parts);
          for (const [v, dt] of values) {
            add(`${parent}@${name}=${v}`, parts);
            valueTypes.set(`${parent}@${name}=${v}`, dt);
          }
        }
      }
    }
  }
  return { selectors: vocabulary, valueTypes };
}

/** Every .rnc file of a directory, as schemaVocabulary sources. */
export function readRncDirectory(dir) {
  return readdirSync(dir).filter((f) => f.endsWith('.rnc')).sort()
    .map((f) => ({ label: f, src: readFileSync(join(dir, f), 'utf8') }));
}
