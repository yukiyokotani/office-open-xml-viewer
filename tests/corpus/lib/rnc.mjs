// Schema vocabulary from the ECMA-376 RELAX NG compact schemas.
//
// Reads the generated .rnc files (the Transitional set in Part 4, which is what
// real documents use) and reduces them to the selector vocabulary of
// lib/features.mjs without the part kind:
//   {ns}parent>{ns}child
//   {ns}element@{ns}attr
//   {ns}element@{ns}attr=value    (attributes whose type is a choice of literals)
// so `corpus:schema-gap` can compare the specification with the corpus.
//
// The parser covers the subset of RELAX NG compact syntax the ECMA generator
// emits: namespace/datatypes declarations, include, named definitions with
// =, |= and &=, element/attribute patterns with name classes, groups, choices,
// interleaves, occurrence markers, datatypes with parameters and exceptions,
// literals, mixed and list. Annotations and comments are skipped. Name-class
// wildcards (anyName, ns:*) contribute nothing: they name no vocabulary.

import { readFileSync, readdirSync } from 'node:fs';
import { join } from 'node:path';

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

/** Parse one .rnc source into { ns: Map prefix→uri, defaultNs, defs: [{name, body}] }. */
export function parseRnc(src, label = 'schema') {
  const toks = tokenize(src);
  let p = 0;
  const peek = () => toks[p];
  const next = () => toks[p++];
  const is = (v) => toks[p] !== undefined && toks[p].k !== 'str' && toks[p].v === v;
  const fail = (what) => { throw new Error(`${label}: expected ${what}, got ${JSON.stringify(toks[p]?.v)} (token ${p})`); };
  const expect = (v) => { if (!is(v)) fail(v); p++; };
  const skipBraces = () => { let d = 0; do { const t = next(); if (!t) fail('}'); if (t.v === '{') d++; else if (t.v === '}') d--; } while (d > 0); };
  const ns = new Map();
  let defaultNs = '';
  const defs = [];

  function nameClass() {
    const names = [];
    const one = () => {
      if (is('(')) { next(); const inner = nameClass(); expect(')'); return inner; }
      const t = next();
      return t.v === '*' || t.v.endsWith(':*') ? [] : [t.v];
    };
    names.push(...one());
    while (is('|') || is('-')) { const op = next().v; const rest = one(); if (op === '|') names.push(...rest); }
    return names;
  }
  function primary() {
    const t = peek();
    if (!t) fail('pattern');
    if (t.k === 'str') { next(); return { t: 'lit', v: t.v }; }
    if (t.v === '(') { next(); const r = pattern(); expect(')'); return r; }
    const kw = !t.esc && KEYWORDS.has(t.v) ? t.v : null;
    if (kw === 'element' || kw === 'attribute') {
      next();
      const names = nameClass();
      expect('{'); const body = pattern(); expect('}');
      return { t: kw === 'element' ? 'el' : 'attr', names, body };
    }
    if (kw === 'mixed' || kw === 'list') { next(); expect('{'); const body = pattern(); expect('}'); return body; }
    if (kw === 'empty' || kw === 'text' || kw === 'notAllowed') { next(); return { t: 'none' }; }
    if (kw === 'parent' || kw === 'external') { next(); next(); return { t: 'none' }; }
    if (t.v.includes(':') || kw === 'string' || kw === 'token') { // datatype
      next();
      if (peek()?.k === 'str') return { t: 'lit', v: next().v };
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
      next(); next();
      if (is('{')) skipBraces();
    } else {
      const name = next().v;
      const op = next()?.v;
      if (op !== '=' && op !== '|=' && op !== '&=') fail(`= after ${name}`);
      defs.push({ name, body: pattern() });
    }
  }
  return { ns, defaultNs, defs };
}

/**
 * Vocabulary of a set of .rnc sources: Map selector → Set of source labels.
 * `sources` is [{ label, src }]. Definitions are global across the set, as the
 * ECMA files include each other and use unique, prefixed definition names.
 */
export function schemaVocabulary(sources) {
  const defines = new Map();
  const elements = [];
  for (const { label, src } of sources) {
    const parsed = parseRnc(src, label);
    const qualify = (name, isAttribute) => {
      const colon = name.indexOf(':');
      if (colon < 0) return isAttribute ? name : `{${parsed.defaultNs}}${name}`;
      const uri = parsed.ns.get(name.slice(0, colon));
      return uri === undefined ? null : `{${uri}}${name.slice(colon + 1)}`;
    };
    const visit = (n) => {
      if (n.t === 'el' || n.t === 'attr') {
        n.q = n.names.map((x) => qualify(x, n.t === 'attr')).filter(Boolean);
        if (n.t === 'el') elements.push({ node: n, label });
        visit(n.body);
      } else if (n.items) n.items.forEach(visit);
    };
    for (const d of parsed.defs) {
      if (!defines.has(d.name)) defines.set(d.name, []);
      defines.get(d.name).push(d.body);
      visit(d.body);
    }
  }
  // Direct children and attributes of an element body, through references.
  const contents = (body) => {
    const els = new Set();
    const attrs = [];
    const seen = new Set();
    const walk = (n) => {
      if (n.t === 'el') n.q.forEach((q) => els.add(q));
      else if (n.t === 'attr') attrs.push(n);
      else if (n.t === 'ref') {
        if (seen.has(n.name)) return;
        seen.add(n.name);
        (defines.get(n.name) ?? []).forEach(walk);
      } else if (n.items) n.items.forEach(walk);
    };
    walk(body);
    return { els, attrs };
  };
  // Literal values of an attribute whose type is nothing but a choice of literals.
  const enumValues = (body) => {
    const values = new Set();
    let pure = true;
    const seen = new Set();
    const walk = (n) => {
      if (n.t === 'lit') values.add(n.v);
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
  const vocabulary = new Map();
  const add = (selector, label) => {
    if (!vocabulary.has(selector)) vocabulary.set(selector, new Set());
    vocabulary.get(selector).add(label);
  };
  for (const { node, label } of elements) {
    const { els, attrs } = contents(node.body);
    for (const parent of node.q) {
      for (const child of els) add(`${parent}>${child}`, label);
      for (const attr of attrs) {
        const values = enumValues(attr.body);
        for (const name of attr.q) {
          add(`${parent}@${name}`, label);
          for (const v of values) add(`${parent}@${name}=${v}`, label);
        }
      }
    }
  }
  return vocabulary;
}

/** Every .rnc file of a directory, as schemaVocabulary sources. */
export function readRncDirectory(dir) {
  return readdirSync(dir).filter((f) => f.endsWith('.rnc')).sort()
    .map((f) => ({ label: f, src: readFileSync(join(dir, f), 'utf8') }));
}
