import { DocxArchive } from './wasm/docx_parser.js';
import { normalizeInternalDocumentModel } from './parser-model.js';
import { createLayoutServices } from './layout-runtime.js';
import { layoutDocument } from './document-layout.js';
import { tableCellBlockPlacement } from './layout/table-cell-placement.js';
import { storeZip } from './conformance/generate.js';
const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const enc = new TextEncoder();
const xml = (b: string) => enc.encode(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>${b}`);
export function ctx(): CanvasRenderingContext2D {
  let font = '10px serif';
  return { get font() { return font; }, set font(v: string) { font = v; }, letterSpacing: '0px', fontKerning: 'normal',
    measureText: (t: string) => { const px = parseFloat(/(\d+(?:\.\d+)?)px/.exec(font)?.[1] ?? '10');
      const width = [...t].reduce((s, c) => s + (c === ' ' ? 0.25 : 0.5) * px, 0);
      return { width, actualBoundingBoxLeft: 0, actualBoundingBoxRight: width, fontBoundingBoxAscent: px * 0.9, fontBoundingBoxDescent: px * 0.25,
        actualBoundingBoxAscent: px * 0.7, actualBoundingBoxDescent: px * 0.2 } as TextMetrics; } } as unknown as CanvasRenderingContext2D;
}
export interface Spec { body: string; notes: string[]; mode: number; }
export function lay(spec: Spec) {
  const rel = R;
  const note = (id: number, type: string, inner: string) => `<w:footnote ${type ? `w:type="${type}" ` : ''}w:id="${id}">${inner}</w:footnote>`;
  const p = (r: string) => `<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/></w:pPr><w:r>${r}</w:r></w:p>`;
  const archive = new DocxArchive(storeZip(new Map<string, Uint8Array>([
    ['[Content_Types].xml', xml('<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>'
      + ['document.main', 'settings', 'styles', 'footnotes'].map((k) => `<Override PartName="/word/${k.replace('.main', '')}.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.${k}+xml"/>`).join('') + '</Types>')],
    ['_rels/.rels', xml(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${rel}/officeDocument" Target="word/document.xml"/></Relationships>`)],
    ['word/_rels/document.xml.rels', xml('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
      + ['settings', 'styles', 'footnotes'].map((k, i) => `<Relationship Id="r${i}" Type="${rel}/${k}" Target="${k}.xml"/>`).join('') + '</Relationships>')],
    ['word/document.xml', xml(`<w:document xmlns:w="${W}" xmlns:r="${R}"><w:body>${spec.body}</w:body></w:document>`)],
    ['word/settings.xml', xml(`<w:settings xmlns:w="${W}"><w:footnotePr><w:footnote w:id="-1"/><w:footnote w:id="0"/></w:footnotePr>${spec.mode ? `<w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="${spec.mode}"/></w:compat>` : ""}</w:settings>`)],
    ['word/styles.xml', xml(`<w:styles xmlns:w="${W}"><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Face" w:hAnsi="Face" w:eastAsia="Face" w:cs="Face"/><w:sz w:val="22"/></w:rPr></w:rPrDefault></w:docDefaults></w:styles>`)],
    ['word/footnotes.xml', xml(`<w:footnotes xmlns:w="${W}">${note(-1, 'separator', p('<w:separator/>'))}${note(0, 'continuationSeparator', p('<w:continuationSeparator/>'))}`
      + spec.notes.map((n, i) => note(i + 1, '', n)).join('') + '</w:footnotes>')],
  ])));
  let model;
  try { model = normalizeInternalDocumentModel(JSON.parse(new TextDecoder().decode(archive.parse()))).document; } finally { archive.free(); }
  return layoutDocument(model, createLayoutServices(model, { measureContext: ctx(), allowFootnoteContinuation: true }), { currentDateMs: 0 }).pages;
}
type Rect = { xPt: number; yPt: number; widthPt: number; heightPt: number };
export interface Piece { text: string; r: Rect; layer: string; page: number }
export function pieces(pages: ReturnType<typeof lay>): Piece[] {
  const out: Piece[] = [];
  pages.forEach((page, pi) => {
    const seen = new WeakSet<object>();
    const walk = (v: unknown, layer: string, dx = 0, dy = 0, clip = Number.POSITIVE_INFINITY): void => {
      if (v === null || typeof v !== 'object' || seen.has(v)) return; seen.add(v);
      if (Array.isArray(v)) { for (const i of v) walk(i, layer, dx, dy, clip); return; }
      const r = v as Record<string, unknown>;
      if (r.kind === 'text' && typeof r.text === 'string' && r.bounds) { const b = r.bounds as Rect; const y = b.yPt + dy; if (y < clip - 1) out.push({ text: r.text, r: { ...b, xPt: b.xPt + dx, yPt: y }, layer, page: pi }); return; }
      if (r.kind === 'table') { const t = v as import('./layout/types.js').TableLayout; const tc = Math.min(clip, t.clipBounds ? t.clipBounds.yPt + t.clipBounds.heightPt + dy : clip);
        for (const row of t.rows) for (const cell of row.cells) for (const block of cell.blocks) { const at = tableCellBlockPlacement(cell, block); const cc = cell.contentClipBounds ? Math.min(tc, cell.contentClipBounds.yPt + cell.contentClipBounds.heightPt + dy) : tc;
          walk(block.layout, layer, dx + at.xPt - block.layout.flowBounds.xPt, dy + at.yPt - block.layout.flowBounds.yPt, cc); } return; }
      for (const [k, c] of Object.entries(r)) if (k !== 'source') walk(c, layer, dx, dy, clip);
    };
    for (const name of ['background', 'behindText', 'header', 'body', 'notes', 'front', 'footer'] as const) walk(page.layers[name], name);
  });
  return out;
}
export function rng(seed: number) { let a = seed >>> 0; return () => { a = (a + 0x6D2B79F5) | 0; let t = Math.imul(a ^ (a >>> 15), 1 | a); t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t; return ((t ^ (t >>> 14)) >>> 0) / 4294967296; }; }
export type Kind = 'dense' | 'a4';
export function gen(seed: number, kind: Kind) {
  const rand = rng(seed * 7919 + (kind === 'a4' ? 1 : 0)); const int = (a: number, b: number) => a + Math.floor(rand() * (b - a + 1)); const chance = (p: number) => rand() < p;
  const [pw, ph, mg] = kind === 'a4' ? [11906, 16838, 1440] : [8000, 9000, 900];
  const notes: string[] = []; const words = { body: [] as string[], header: new Set<string>(), notes: [] as string[][] }; let bp = 0;
  const longNotes = chance(0.6); const many = seed >= 200000 ? 3 : 1;
  const noteXml = (): string => { const id = notes.length + 1; const len = seed >= 200000 ? int(1, 200) : longNotes && chance(0.35) ? int(60, kind === 'a4' ? 700 : 260) : int(1, 30); const paras = chance(0.2) ? 2 : 1; const all: string[] = []; let k = 0; let x = '';
    for (let q = 0; q < paras; q++) { const n = Math.max(1, Math.round(len / paras)); const ws = Array.from({ length: n }, () => `f${id}x${k++}`); all.push(...ws);
      x += `<w:p><w:pPr><w:spacing w:before="0" w:after="${chance(0.2) ? 120 : 0}" w:line="240" w:lineRule="auto"/></w:pPr>${q === 0 ? '<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteRef/></w:r>' : ''}<w:r><w:rPr><w:sz w:val="20"/></w:rPr><w:t xml:space="preserve"> ${ws.join(' ')}</w:t></w:r></w:p>`; }
    notes.push(x); words.notes.push(all); return `<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteReference w:id="${id}"/></w:r>`; };
  const para = (max: number, noteP: number, header = false, sect = '') => { const b = bp++; const n = int(1, max); let runs = ''; const ws: string[] = [];
    for (let i = 0; i < n; i++) { const w = `b${b}x${i}`; ws.push(w); if (header) words.header.add(w); runs += `<w:r><w:t xml:space="preserve">${w}</w:t></w:r>`; if (chance(many * noteP / n) || (i === n - 1 && chance(noteP / 2))) runs += noteXml(); if (i < n - 1) runs += '<w:r><w:t xml:space="preserve"> </w:t></w:r>'; }
    words.body.push(...ws);
    const pPr = (chance(0.12) ? '<w:keepNext/>' : '') + (chance(0.08) ? '<w:keepLines/>' : '') + (chance(0.04) && !header ? '<w:pageBreakBefore/>' : '') + (chance(0.2) ? '<w:widowControl w:val="0"/>' : '')
      + `<w:spacing w:before="${chance(0.3) ? int(1, 4) * 120 : 0}" w:after="${chance(0.4) ? int(1, 3) * 100 : 0}" w:line="240" w:lineRule="auto"/>`;
    return `<w:p><w:pPr>${pPr}${sect}</w:pPr>${runs}</w:p>`; };
  const table = (colW: number) => { const cols = int(1, colW < 4000 ? 2 : 3); const rows = int(1, 6); const cw = Math.floor(colW / cols); const hdr = chance(0.3);
    let x = `<w:tbl><w:tblPr><w:tblW w:w="${cw * cols}" w:type="dxa"/><w:tblLayout w:type="fixed"/><w:tblCellMar><w:left w:w="60" w:type="dxa"/><w:right w:w="60" w:type="dxa"/></w:tblCellMar></w:tblPr><w:tblGrid>${`<w:gridCol w:w="${cw}"/>`.repeat(cols)}</w:tblGrid>`;
    for (let r = 0; r < rows; r++) { const h = hdr && r === 0; x += `<w:tr><w:trPr>${chance(0.2) ? '<w:cantSplit/>' : ''}${h ? '<w:tblHeader/>' : ''}</w:trPr>`;
      for (let c = 0; c < cols; c++) { x += `<w:tc><w:tcPr><w:tcW w:w="${cw}" w:type="dxa"/></w:tcPr>`; for (let q = chance(0.25) ? 2 : 1; q > 0; q--) x += para(chance(0.1) ? 60 : 12, 0.25, h); x += '</w:tc>'; } x += '</w:tr>'; }
    return `${x}</w:tbl>`; };
  const sections = int(1, 4); let body = '';
  for (let s = 0; s < sections; s++) { const cols = chance(0.5) ? 1 : int(2, kind === 'a4' ? 3 : 2); const space = 400; const colW = Math.floor((pw - 2 * mg - (cols - 1) * space) / cols);
    const type = chance(0.75) ? 'continuous' : chance(0.6) ? 'nextPage' : 'nextColumn';
    const sect = `<w:sectPr><w:type w:val="${type}"/><w:pgSz w:w="${pw}" w:h="${ph}"/><w:pgMar w:top="${mg}" w:right="${mg}" w:bottom="${mg}" w:left="${mg}" w:header="400" w:footer="400" w:gutter="0"/><w:cols w:num="${cols}" w:space="${space}"/></w:sectPr>`;
    const items = int(1, 7); for (let i = 0; i < items; i++) body += chance(0.22) ? table(colW) + (chance(0.5) ? '' : para(20, 0.2)) : para(chance(0.2) ? 160 : 45, 0.3);
    body += s === sections - 1 ? para(10, 0.1) + sect : para(20, 0.2, false, sect); }
  if (seed >= 100000 && seed < 200000) notes.forEach((x, i) => { if (!chance(0.35)) return; const ws = words.notes[i]!; let rows = ''; for (let k = 1; k < ws.length; k += 6) rows += `<w:tr><w:tc><w:tcPr><w:tcW w:w="2400" w:type="dxa"/></w:tcPr><w:p><w:r><w:rPr><w:sz w:val="20"/></w:rPr><w:t xml:space="preserve">${ws.slice(k, k + 6).join(' ')}</w:t></w:r></w:p></w:tc></w:tr>`; if (!rows) return;
    notes[i] = `<w:p><w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteRef/></w:r><w:r><w:rPr><w:sz w:val="20"/></w:rPr><w:t xml:space="preserve"> ${ws[0]}</w:t></w:r></w:p><w:tbl><w:tblPr><w:tblW w:w="2400" w:type="dxa"/><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid><w:gridCol w:w="2400"/></w:tblGrid>${rows}</w:tbl><w:p/>`; });
  if (seed >= 300000) notes.forEach((x, i) => { if (!chance(0.4)) return; const f = '</w:t></w:r><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>0</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r><w:r><w:rPr><w:sz w:val="20"/></w:rPr><w:t xml:space="preserve"> '; let y = x; for (const k of [3, 40, 90, 150]) y = y.replace(` f${i + 1}x${k} `, ` f${i + 1}x${k} ${f}`); notes[i] = y; });
  if (process.env.FLOAT) body = body.replace(/<w:tbl><w:tblPr>/g, (m) => chance(0.8) ? `${m}<w:tblpPr w:leftFromText="100" w:rightFromText="100" w:vertAnchor="${['text', 'text', 'margin', 'page'][int(0, 3)]}" w:horzAnchor="${['text', 'margin', 'page'][int(0, 2)]}" w:tblpX="${int(0, 40) * 50}" w:tblpY="${int(0, 60) * 50 + 1}"/>` : m);
  return { spec: { body, notes, mode: process.env.NOMODE ? (chance(0.5), 0) : chance(0.5) ? 14 : 15 } as Spec, words, page: { w: pw / 20, h: ph / 20, bottom: (ph - mg) / 20 } };
}
const RX = /[bf]\d+x\d+/g;
/** The words of `spec` and its page, read off its XML. */
export function facts(spec: Spec) {
  const header = new Set<string>(); const headerNotes = new Set<string>();
  for (const row of spec.body.match(/<w:tr>.*?<\/w:tr>/g) ?? []) if (row.includes('<w:tblHeader/>')) { for (const m of row.matchAll(RX)) header.add(m[0]); for (const m of row.matchAll(/footnoteReference w:id="(\d+)"/g)) headerNotes.add(`f${m[1]}`); }
  const refs = [...spec.body.matchAll(/footnoteReference w:id="(\d+)"/g)].map((m) => Number(m[1]));
  const size = /<w:pgSz w:w="(\d+)" w:h="(\d+)"\/><w:pgMar w:top="(\d+)"/.exec(spec.body)!;
  return { spec, headerNotes, words: { body: [...spec.body.matchAll(RX)].map((m) => m[0]), header, notes: refs.map((id) => [...spec.notes[id - 1]!.matchAll(RX)].map((m) => m[0])) },
    page: { w: Number(size[1]) / 20, h: Number(size[2]) / 20, bottom: (Number(size[2]) - Number(size[3])) / 20 } };
}
export function check(seed: number, kind: Kind, spec = gen(seed, kind).spec): string[] { const g = facts(spec);
  let ps: Piece[]; let n = 0; try { const pages = lay(g.spec); n = pages.length; ps = pieces(pages); } catch (e) { return [`FAIL ${String((e as Error).message ?? e).slice(0, 90)}`]; }
  const errs: string[] = [];
  const tok = (layer: (l: string) => boolean) => ps.filter((p) => layer(p.layer)).flatMap((p) => [...p.text.matchAll(/[bf]\d+x\d+/g)].map((m) => ({ w: m[0], p })));
  const all = tok(() => true); const count = new Map<string, number>(); for (const t of all) count.set(t.w, (count.get(t.w) ?? 0) + 1);
  const miss = (ws: string[]) => ws.filter((w) => !count.has(w));
  const mb = miss(g.words.body); const mn = miss(g.words.notes.flat()); if (mb.length) errs.push(`LOSTBODY ${mb.length} ${mb[0]}`); if (mn.length) errs.push(`LOSTNOTE ${mn.length} ${mn[0]}`);
  const dup = [...count].filter(([w, c]) => c > 1 && !g.words.header.has(w)); if (dup.length) errs.push(`DUP ${dup.length} ${dup[0]![0]}`);
  const last = new Map<string, number>(); let dis = ''; for (const t of all.filter((t) => t.w[0] === 'f')) { const [id, k] = t.w.split('x'); const prev = last.get(id!); if (prev !== undefined && Number(k) < prev) dis ||= t.w; last.set(id!, Number(k)); } if (dis) errs.push(`ORDER ${dis}`);
  const off = all.filter((t) => t.p.r.yPt + t.p.r.heightPt > g.page.h + 0.5 || t.p.r.yPt < -0.5 || t.p.r.xPt < -0.5 || t.p.r.xPt + t.p.r.widthPt > g.page.w + 0.5); const offN = off.filter((t) => t.w[0] === 'f'); if (offN.length) errs.push(`OFF ${offN[0]!.w} n=${offN.length}`); if (off.length > offN.length) errs.push(`BOFF ${off.find((t) => t.w[0] === 'b')!.w} n=${off.length - offN.length}`);
  const low = all.filter((t) => t.p.r.yPt + t.p.r.heightPt > g.page.bottom + 1.5 ); const lowN = low.filter((t) => t.w[0] === 'f'); if (lowN.length && !offN.length) errs.push(`LOW ${lowN[0]!.w} n=${lowN.length}`); if (low.length > lowN.length && !(off.length > offN.length)) errs.push(`BLOW ${low.find((t) => t.w[0] === 'b')!.w} n=${low.length - lowN.length}`);
  const N = all.filter((t) => t.w[0] === 'f'); const B = all.filter((t) => t.w[0] === 'b'); let ov = 0; let ex = '';
  for (let page = 0; page < n; page++) { const bs = B.filter((t) => t.p.page === page); for (const f of N) { if (f.p.page !== page) continue; const hit = bs.find((b) => Math.min(b.p.r.yPt + b.p.r.heightPt, f.p.r.yPt + f.p.r.heightPt) - Math.max(b.p.r.yPt, f.p.r.yPt) > 2 && Math.min(b.p.r.xPt + b.p.r.widthPt, f.p.r.xPt + f.p.r.widthPt) - Math.max(b.p.r.xPt, f.p.r.xPt) > 1); if (hit) { ov++; ex ||= `${f.w}/${hit.w}@p${page}`; } } }
  if (ov) errs.push(`OVERLAP ${ov} ${ex}`);
  if (n > 60) errs.push(`PAGES ${n}`);
  return errs;
}

/** Remove what the error of class `cls` does not need. */
export function shrink(spec: Spec, cls: string, ms = 60000): Spec {
  const end = performance.now() + ms;
  const bad = (t: Spec) => { try { return check(0, 'dense', t).some((e) => e.startsWith(cls)); } catch { return false; } };
  const split = (x: string) => x.match(/<w:tbl>.*?<\/w:tbl>|<w:p>.*?<\/w:p>|<w:sectPr>.*?<\/w:sectPr>$/g)!;
  let cur = spec; let moved = true;
  const tryBody = (body: string) => { if (performance.now() > end) return false; const t = { ...cur, body }; if (bad(t)) { cur = t; moved = true; return true; } return false; };
  while (moved && performance.now() < end) { moved = false;
    for (let size = 8; size >= 1; size >>= 1) { let blocks = split(cur.body); for (let i = blocks.length - 1; i >= 0; i -= size) { const from = Math.max(0, i - size + 1); const cut = blocks.slice(from, i + 1); if (cut.some((b, k) => from + k === blocks.length - 1)) { if (size > 1) continue; else continue; }
      if (tryBody(blocks.filter((_, k) => k < from || k > i).join(''))) blocks = split(cur.body); } }
    for (const rx of [/<w:tr>.*?<\/w:tr>/g, /<w:r>(?:(?!<\/w:r>).)*<w:footnoteReference[^>]*><\/w:r>/g, /<w:keepNext\/>|<w:keepLines\/>|<w:pageBreakBefore\/>|<w:widowControl w:val="0"\/>|<w:cantSplit\/>|<w:tblHeader\/>/g, / w:(?:before|after)="[1-9]\d*"/g]) {
      let ms2 = [...cur.body.matchAll(rx)]; for (let i = ms2.length - 1; i >= 0; i--) { const m = ms2[i]!; const at = m.index!; const next = cur.body.slice(0, at) + cur.body.slice(at + m[0].length); if (/<w:tblGrid>.*?<\/w:tblGrid><\/w:tbl>/.test(next)) continue; tryBody(next); } }
    // Halve the text of paragraphs and notes.
    for (let i = 0; i < split(cur.body).length; i++) for (;;) { const blocks = split(cur.body); const b = blocks[i]!; const rs = b.match(/<w:r><w:t [^>]*>b\d+x\d+<\/w:t><\/w:r><w:r><w:t xml:space="preserve"> <\/w:t><\/w:r>/g) ?? []; if (rs.length < 2 || b.startsWith('<w:tbl>')) break; let nb = b; for (const q of rs.slice(0, rs.length >> 1)) nb = nb.replace(q, ''); if (!tryBody([...blocks.slice(0, i), nb, ...blocks.slice(i + 1)].join(''))) break; }
    cur.notes.forEach((_, i) => { for (;;) { const n = cur.notes[i]!; const ws = [...n.matchAll(RX)].map((m) => m[0]); if (ws.length < 2 || performance.now() > end) break; let nn = n; for (const w of ws.slice(Math.ceil(ws.length / 2))) nn = nn.replace(` ${w}<`, '<').replace(`${w} `, ''); nn = nn.replace(new RegExp(` (?:${ws.slice(Math.ceil(ws.length / 2)).join('|')})(?=[ <])`, 'g'), ''); const notes = cur.notes.map((v, k) => k === i ? nn : v); const t = { ...cur, notes }; if (nn !== n && bad(t)) { cur = t; moved = true; } else break; } });
  }
  return cur;
}
export function show(spec: Spec): string {
  let out = `mode ${spec.mode} page ${/<w:pgSz[^>]*>/.exec(spec.body)![0]}\n`;
  const p = (x: string) => { const refs = [...x.matchAll(/footnoteReference w:id="(\d+)"/g)].map((m) => `n${m[1]}(${[...spec.notes[Number(m[1]) - 1]!.matchAll(RX)].length}w)`).join(','); const props = (x.match(/<w:(keepNext|keepLines|pageBreakBefore|widowControl)/g) ?? []).map((q) => q.slice(3)).join(','); const sp = /w:before="(\d+)" w:after="(\d+)"/.exec(x); return `${[...x.matchAll(RX)].length}w ${props} ${sp ? `${Number(sp[1]) / 20}/${Number(sp[2]) / 20}` : ''} ${refs}`; };
  const sect = (x: string) => { const m = /<w:sectPr><w:type w:val="(\w+)".*?w:num="(\d)"/.exec(x); return m ? `  == ${m[1]} cols ${m[2]}` : ''; };
  for (const b of spec.body.match(/<w:tbl>.*?<\/w:tbl>|<w:p>.*?<\/w:p>|<w:sectPr>.*?<\/w:sectPr>$/g)!) out += b.startsWith('<w:tbl>') ? `TBL ${(b.match(/<w:tr>.*?<\/w:tr>/g) ?? []).map((r) => `[${r.includes('tblHeader') ? 'H ' : ''}${r.includes('cantSplit') ? 'C ' : ''}${(r.match(/<w:tc>.*?<\/w:tc>/g) ?? []).map((c) => (c.match(/<w:p>.*?<\/w:p>/g) ?? []).map(p).join(' ; ')).join(' | ')}]`).join('\n    ')}\n` : b.startsWith('<w:p>') ? `P ${p(b)}${sect(b)}\n` : `${sect(b)}\n`;
  return out;
}
/** The blocks of words of one note or paragraph, by page and column. */
export function map(spec: Spec): string {
  const groups = new Map<string, { n: number; x0: number; x1: number; y0: number; y1: number; first: string; last: string }>();
  for (const p of pieces(lay(spec))) for (const m of p.text.matchAll(RX)) { const k = `p${p.page} ${p.layer} ${m[0].split('x')[0]} @${Math.round(p.r.xPt / 160)}`; const g = groups.get(k) ?? { n: 0, x0: 1e9, x1: -1e9, y0: 1e9, y1: -1e9, first: m[0], last: '' }; g.n += 1; g.last = m[0]; g.x0 = Math.min(g.x0, p.r.xPt); g.x1 = Math.max(g.x1, p.r.xPt + p.r.widthPt); g.y0 = Math.min(g.y0, p.r.yPt); g.y1 = Math.max(g.y1, p.r.yPt + p.r.heightPt); groups.set(k, g); }
  return [...groups].map(([k, g]) => `${k}: ${g.n}w ${g.first}..${g.last} x ${g.x0.toFixed(0)}-${g.x1.toFixed(0)} y ${g.y0.toFixed(0)}-${g.y1.toFixed(0)}`).join('\n');
}
