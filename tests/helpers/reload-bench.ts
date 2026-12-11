// #2529 step 1: where the time of a reload goes, per format and render mode.
//
// A reload is `viewer.load(revision2)` on a viewer that already shows
// revision 1 of the same document: the case of an agent that edits a file and
// shows each revision. Each run times three loads on one viewer: revision 1
// (cold), revision 2 (reload), then revision 1 again (reload-again, the first
// reload that can reuse a worker a destroyed revision released). The
// benchmark changes nothing in the library. It
// records a Chrome trace of each load and attributes the V8 CPU samples of the
// page thread and of the render worker to stages by the source file (or WASM
// function) of the innermost classifiable frame. Image decoding that Chrome
// runs off the JavaScript threads is summed from the trace's decode events.
//
// Opt-in (RELOAD_BENCH=1) because it measures time, which is not a pass/fail
// property of the renderer. The release WASM carries no function names, so
// unzip and XML parse share one `wasm` stage; `topFiles` names WASM samples by
// the exported binding that called them (`wasm<-pull_slide`). Stages come
// from source file boundaries, which only the dev server's unbundled modules
// keep, so a production run reports CPU per thread without stages. Time the
// production bundle with RELOAD_BENCH_DIST=1 and RELOAD_BENCH_STATIC_ORIGIN
// (see runReloadBench for every variable).
import { readFileSync, writeFileSync } from 'node:fs';
import { homedir } from 'node:os';
import { posix, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';
import { deflateRawSync, inflateRawSync } from 'node:zlib';
import type { Browser, Page } from '@playwright/test';
// @ts-ignore - shared plain-JS CRC-32.
import { crc32 } from '../corpus/lib/zip.mjs';

export type BenchFormat = 'docx' | 'xlsx' | 'pptx';

export interface BenchInput {
  readonly label: string;
  readonly v1: Uint8Array;
  readonly v2: Uint8Array;
  readonly edit: string;
  /** The slide or sheet (0-based) every timed load shows: the edited one. */
  readonly unit: number;
  /** XLSX: the edited cell, scrolled into view in every timed load. */
  readonly cell?: string;
  /** DOCX: revision 2 with the `skip`-th later candidate run edited instead,
   *  or undefined when there is none (a run may never render: a field
   *  result, a style-hidden run). */
  readonly retry?: (skip: number) => Uint8Array | undefined;
}

/** Files to measure: RELOAD_BENCH_FILES (comma-separated paths) or the demo
 *  sample. Labels are positional so local file names never reach the log. */
export function benchInputs(format: BenchFormat, packageRoot: string): BenchInput[] {
  const listed = (process.env.RELOAD_BENCH_FILES ?? '').split(',').map((s) => s.trim()).filter(Boolean);
  const paths = listed.length ? listed : [resolve(packageRoot, `public/demo/sample-1.${format}`)];
  return paths.map((path, index) => {
    const label = listed.length ? `file-${index + 1}` : 'demo/sample-1';
    let parts: Map<string, Buffer>;
    try {
      parts = readParts(readFileSync(path));
    } catch {
      // The underlying error names the local path; report the position only.
      throw new Error(`RELOAD_BENCH_FILES entry ${label} is not a readable OOXML package`);
    }
    let selected: ReturnType<typeof editPackage>;
    try {
      selected = editPackage(format, parts);
    } catch (error) {
      throw new Error(`${label}: ${(error as Error).message}`);
    }
    const { parts: edited, edit, unit, cell } = selected;
    return {
      label,
      // Both revisions are re-deflated the same way, so the comparison is not
      // between the original compressor and ours.
      v1: deflatedZip(parts),
      v2: deflatedZip(edited),
      edit,
      unit,
      cell,
      ...(format === 'docx' ? {
        retry: (skip: number) => {
          try { return deflatedZip(editPackage(format, parts, skip).parts); } catch { return undefined; }
        },
      } : {}),
    };
  });
}

/** The XML with comments, CDATA sections and processing instructions
 *  blanked to spaces of the same length, so matches on the result are
 *  real markup and their offsets still index the original text. */
function markupOnly(xml: string): string {
  return xml.replace(/<!--[\s\S]*?-->|<!\[CDATA\[[\s\S]*?\]\]>|<\?[\s\S]*?\?>/g, (m) => ' '.repeat(m.length));
}

/** One attribute of a start tag (either quote style), or undefined. */
function attribute(tag: string, name: string): string | undefined {
  const m = new RegExp(`\\s${name.replace(':', '\\:')}\\s*=\\s*(?:"([^"]*)"|'([^']*)')`).exec(tag);
  return m ? m[1] ?? m[2] : undefined;
}

/** Targets of a part's relationships, by id, as package part names. */
function relationshipTargets(parts: Map<string, Buffer>, partName: string): Map<string, string> {
  const slash = partName.lastIndexOf('/');
  const dir = partName.slice(0, slash);
  const rels = parts.get(`${dir}/_rels/${partName.slice(slash + 1)}.rels`)?.toString('utf8') ?? '';
  const targets = new Map<string, string>();
  for (const m of markupOnly(rels).matchAll(/<(?:[\w.-]+:)?Relationship\b[^>]*>/g)) {
    const id = attribute(m[0], 'Id');
    const target = attribute(m[0], 'Target');
    if (!id || !target || attribute(m[0], 'TargetMode') === 'External') continue;
    targets.set(id, target.startsWith('/') ? target.slice(1) : posix.normalize(`${dir}/${target}`));
  }
  return targets;
}

/** The parts of the elements named `element` in `partName`, in document
 *  order, at their ordinal (undefined where a relationship is missing). */
function orderedTargets(parts: Map<string, Buffer>, partName: string, element: RegExp): Array<string | undefined> {
  const xml = markupOnly(parts.get(partName)?.toString('utf8') ?? '');
  const targets = relationshipTargets(parts, partName);
  return [...xml.matchAll(element)].map((m) => {
    const id = attribute(m[0], 'r:id');
    return id ? targets.get(id) : undefined;
  });
}

/** One small edit of the kind an agent makes: one run of text in the DOCX
 *  body, one run of text on a slide, or one literal number on a worksheet.
 *  The first slide or sheet with such content is edited; `unit` is its
 *  0-based index, which every timed load then shows (a viewer opens unit 0).
 *  The description gives ordinals only, never part names, which may be
 *  private. */
export function editPackage(
  format: BenchFormat, parts: Map<string, Buffer>, skip = 0,
): { parts: Map<string, Buffer>; edit: string; unit: number; cell?: string } {
  const next = new Map(parts);
  /** Replace the first match whose replacement differs; false when none. */
  const replaceIn = (name: string | undefined, pattern: RegExp, replace: (...m: string[]) => string | undefined, skipped = 0): boolean => {
    const source = name ? parts.get(name) : undefined;
    if (!name || !source) return false;
    const xml = source.toString('utf8');
    for (const match of markupOnly(xml).matchAll(pattern)) {
      // A match that spans a blanked comment is not one element: skip it.
      if (xml.slice(match.index, match.index! + match[0].length) !== match[0]) continue;
      // The match offset goes last, for selectors that look at the context.
      const replacement = replace(...match, String(match.index));
      if (replacement === undefined || replacement === match[0]) continue;
      if (skipped-- > 0) continue;
      next.set(name, Buffer.from(xml.slice(0, match.index) + replacement + xml.slice(match.index! + match[0].length), 'utf8'));
      return true;
    }
    return false;
  };
  const appendText = (_m: string, open: string, text: string, close: string) => `${open}${text} edited${close}`;
  if (format === 'docx') {
    // DOCX has no unit index in the package, so the run gets a word the
    // benchmark finds with the viewer's own search to learn the edited page.
    // A run hidden by its own `w:vanish` is skipped; hiding through a style
    // shows up as no search hit, which the probe reports.
    const appendToken = (_m: string, open: string, text: string, close: string) =>
      /<w:vanish(?![^>]*w:val="(?:0|false|off)")/.test(open) ? undefined : `${open}${text} ${DOCX_EDIT_TOKEN}${close}`;
    if (replaceIn('word/document.xml', /(<w:r(?:\s[^>]*)?>(?:(?!<\/w:r>)[\s\S])*?<w:t(?:\s[^>]*)?>)([^<]+)(<\/w:t>)/g, appendToken, skip)) {
      return { parts: next, edit: 'body: one run of text', unit: 0 };
    }
  } else if (format === 'pptx') {
    const slides = orderedTargets(parts, 'ppt/presentation.xml', /<(?:[\w.-]+:)?sldId\b[^>]*>/g);
    const size = /<(?:[\w.-]+:)?sldSz\b[^>]*>/.exec(markupOnly(parts.get('ppt/presentation.xml')?.toString('utf8') ?? ''))?.[0] ?? '';
    const [slideCx, slideCy] = [Number(attribute(size, 'cx') ?? Infinity), Number(attribute(size, 'cy') ?? Infinity)];
    for (const [index, slide] of slides.entries()) {
      const xml = markupOnly(parts.get(slide ?? '')?.toString('utf8') ?? '');
      // A hidden shape, or a top-level shape parked wholly off the slide,
      // never paints; a shape inside a group is kept otherwise (neither its
      // group transform nor a hidden ancestor group is resolved here).
      const offSlide = (at: number) => {
        const before = xml.slice(0, at);
        const groupDepth = (before.match(/<p:grpSp\b/g) ?? []).length - (before.match(/<\/p:grpSp>/g) ?? []).length;
        const spAt = before.lastIndexOf('<p:sp>') >= 0 ? before.lastIndexOf('<p:sp>') : before.lastIndexOf('<p:sp ');
        if (spAt < 0) return false;
        const shape = xml.slice(spAt, at);
        // Hidden in the Selection Pane: the parser drops the shape.
        if (/<p:cNvPr\b[^>]*\shidden\s*=\s*["'](?:1|true)["']/.test(shape)) return true;
        if (groupDepth > 0) return false;
        const off = /<a:off\b[^>]*>/.exec(shape)?.[0];
        const ext = /<a:ext\b[^>]*>/.exec(shape)?.[0];
        if (!off || !ext) return false;
        const [x, y] = [Number(attribute(off, 'x')), Number(attribute(off, 'y'))];
        const [cx, cy] = [Number(attribute(ext, 'cx')), Number(attribute(ext, 'cy'))];
        return x >= slideCx || y >= slideCy || x + cx <= 0 || y + cy <= 0;
      };
      // A literal run (`a:r`), not a field (`a:fld`), whose text the renderer
      // substitutes.
      if (replaceIn(slide, /(<a:r(?:\s[^>]*)?>(?:(?!<\/a:r>)[\s\S])*?<a:t>)([^<]+)(<\/a:t>)/g,
        (m, open, text, close, at) => (offSlide(Number(at)) ? undefined : appendText(m, open, text, close)))) {
        return { parts: next, edit: `slide ${index + 1}: one run of text`, unit: index };
      }
    }
  } else {
    const sheets = orderedTargets(parts, 'xl/workbook.xml', /<(?:[\w.-]+:)?sheet\b[^>]*>/g);
    // Shared-string item contents (plain or rich), by index, still escaped.
    const sharedName = [...parts.keys()].find((n) => /^xl\/sharedStrings\.xml$/i.test(n));
    const shared: Array<string | undefined> = [];
    for (const m of markupOnly(parts.get(sharedName ?? '')?.toString('utf8') ?? '')
      .matchAll(/<(?:[\w.-]+:)?si\b[^>]*>([\s\S]*?)<\/(?:[\w.-]+:)?si>/g)) {
      shared.push(m[1]);
    }
    // A number first; a workbook without one gets one text cell edited.
    for (const kind of ['number', 'text'] as const) for (const [index, sheet] of sheets.entries()) {
      // Hidden or zero-height rows and hidden columns never paint their cells.
      const xml = sheet ? markupOnly(parts.get(sheet)?.toString('utf8') ?? '') : '';
      const hiddenRows = new Set<number>();
      for (const m of xml.matchAll(/<(?:[\w.-]+:)?row\b[^>]*>/g)) {
        if (/^(1|true)$/.test(attribute(m[0], 'hidden') ?? '') || Number(attribute(m[0], 'ht') ?? 1) === 0) {
          hiddenRows.add(Number(attribute(m[0], 'r')));
        }
      }
      const hiddenCols: Array<[number, number]> = [];
      for (const m of xml.matchAll(/<(?:[\w.-]+:)?col\b[^>]*>/g)) {
        if (/^(1|true)$/.test(attribute(m[0], 'hidden') ?? '') || Number(attribute(m[0], 'width') ?? 1) === 0) {
          hiddenCols.push([Number(attribute(m[0], 'min')), Number(attribute(m[0], 'max'))]);
        }
      }
      const hidden = (address: string) => {
        const m = /^([A-Z]+)(\d+)$/.exec(address);
        if (!m) return true;
        const col = [...m[1]].reduce((n, c) => n * 26 + c.charCodeAt(0) - 64, 0);
        return hiddenRows.has(Number(m[2])) || hiddenCols.some(([lo, hi]) => col >= lo && col <= hi);
      };
      // A literal number cell with a visible address: type absent or "n", a
      // cached value, no formula. The new value must be finite and parse
      // differently. Rows hidden by an outline or filter are caught in the page.
      // The fallback turns one shared-string cell (plain or rich) into an
      // inline string with its first text extended, so other cells sharing
      // the entry keep their text, or else toggles one Boolean literal.
      let cell: string | undefined;
      if (replaceIn(sheet, /(<(?:[\w.-]+:)?c\b[^>]*>)<((?:[\w.-]+:)?v)>([^<]*)<\/\2>/g, (_m, open, v, value) => {
        const type = attribute(open, 't');
        cell = attribute(open, 'r');
        if (!cell || hidden(cell)) return undefined;
        if (kind === 'text') {
          if (type === 'b' && /^\s*[01]\s*$/.test(value)) return `${open}<${v}>${value.trim() === '1' ? 0 : 1}</${v}>`;
          const item = type === 's' && /^\d+$/.test(value) ? shared[Number(value)] : undefined;
          const edited = item?.replace(/(<((?:[\w.-]+:)?t)\b[^>]*>)([^<]*)(<\/\2>)/, '$1$3 edited$4');
          if (!item || edited === item) return undefined;
          const prefix = /^([\w.-]+:)?/.exec(v)![0];
          const inline = open.replace(/(\st\s*=\s*)(["'])s\2/, '$1"inlineStr"');
          return `${inline}<${prefix}is>${edited}</${prefix}is>`;
        }
        if ((type !== undefined && type !== 'n') || !/^\s*[-+]?(?:\d+\.?\d*|\.\d+)(?:[eE][-+]?\d+)?\s*$/.test(value)) return undefined;
        const before = Number(value);
        const after = Number.isFinite(before + 1) && before + 1 !== before ? before + 1 : before / 2 || 1;
        return Number.isFinite(after) && after !== before ? `${open}<${v}>${after}</${v}>` : undefined;
      })) {
        return { parts: next, edit: `sheet ${index + 1}: one ${kind}`, unit: index, cell };
      }
    }
  }
  throw new Error(`no editable content found in the ${format} package`);
}

/** Every entry of a (non-ZIP64) package, names as written. */
function readParts(bytes: Buffer): Map<string, Buffer> {
  // The end record is the candidate whose comment ends exactly at the end of
  // the file and whose central directory ends right before it and starts
  // with a directory header, so a signature inside the comment is not
  // mistaken for it.
  const isEnd = (at: number): boolean => {
    if (bytes.readUInt32LE(at) !== 0x06054b50 || at + 22 + bytes.readUInt16LE(at + 20) !== bytes.length) return false;
    const directory = bytes.readUInt32LE(at + 16);
    const size = bytes.readUInt32LE(at + 12);
    const entries = bytes.readUInt16LE(at + 10);
    if (directory + size !== at) return false;
    // An OOXML package is never empty, and each directory header is at
    // least 46 bytes.
    return entries > 0 && size >= entries * 46 && bytes.readUInt32LE(directory) === 0x02014b50;
  };
  let eocd = bytes.length - 22;
  while (eocd >= 0 && !isEnd(eocd)) eocd--;
  if (eocd < 0) throw new Error('ZIP end-of-central-directory record is missing');
  const parts = new Map<string, Buffer>();
  let p = bytes.readUInt32LE(eocd + 16);
  for (let i = bytes.readUInt16LE(eocd + 10); i > 0; i--) {
    if (bytes.readUInt32LE(p) !== 0x02014b50) throw new Error('invalid ZIP central directory');
    const method = bytes.readUInt16LE(p + 10);
    const compressed = bytes.readUInt32LE(p + 20);
    const nameLength = bytes.readUInt16LE(p + 28);
    const name = bytes.toString('utf8', p + 46, p + 46 + nameLength);
    const local = bytes.readUInt32LE(p + 42);
    p += 46 + nameLength + bytes.readUInt16LE(p + 30) + bytes.readUInt16LE(p + 32);
    if (name.endsWith('/')) continue;
    if (method !== 0 && method !== 8) throw new Error(`unsupported ZIP compression method ${method}`);
    const start = local + 30 + bytes.readUInt16LE(local + 26) + bytes.readUInt16LE(local + 28);
    const data = bytes.subarray(start, start + compressed);
    parts.set(name, method === 8 ? inflateRawSync(data) : Buffer.from(data));
  }
  return parts;
}

const ZIP_UTF8_NAMES = 0x0800;

function deflatedZip(parts: Map<string, Buffer>): Uint8Array {
  const locals: Buffer[] = [];
  const centrals: Buffer[] = [];
  let offset = 0;
  for (const [nameText, data] of parts) {
    const name = Buffer.from(nameText, 'utf8');
    const packed = deflateRawSync(data, { level: 6 });
    const crc = crc32(data) >>> 0;
    const local = Buffer.alloc(30);
    local.writeUInt32LE(0x04034b50, 0);
    local.writeUInt16LE(20, 4);
    local.writeUInt16LE(ZIP_UTF8_NAMES, 6);
    local.writeUInt16LE(8, 8);
    local.writeUInt16LE(0x0021, 12);
    local.writeUInt32LE(crc, 14);
    local.writeUInt32LE(packed.length, 18);
    local.writeUInt32LE(data.length, 22);
    local.writeUInt16LE(name.length, 26);
    const central = Buffer.alloc(46);
    central.writeUInt32LE(0x02014b50, 0);
    central.writeUInt16LE(20, 4);
    central.writeUInt16LE(20, 6);
    central.writeUInt16LE(ZIP_UTF8_NAMES, 8);
    central.writeUInt16LE(8, 10);
    central.writeUInt16LE(0x0021, 14);
    central.writeUInt32LE(crc, 16);
    central.writeUInt32LE(packed.length, 20);
    central.writeUInt32LE(data.length, 24);
    central.writeUInt16LE(name.length, 28);
    central.writeUInt32LE(offset, 42);
    locals.push(local, name, packed);
    centrals.push(central, name);
    offset += local.length + name.length + packed.length;
  }
  const directory = Buffer.concat(centrals);
  const end = Buffer.alloc(22);
  end.writeUInt32LE(0x06054b50, 0);
  end.writeUInt16LE(parts.size, 8);
  end.writeUInt16LE(parts.size, 10);
  end.writeUInt32LE(directory.length, 12);
  end.writeUInt32LE(offset, 16);
  return new Uint8Array(Buffer.concat([...locals, directory, end]));
}

// ---------------------------------------------------------------- trace

const TRACE_CATEGORIES = [
  'devtools.timeline',
  'disabled-by-default-devtools.timeline',
  'disabled-by-default-v8.cpu_profiler',
  'v8.execute',
  'blink',
];

export const START_MARKER = 'reload-bench:start';
/** The word appended to the edited DOCX run (one word, so search finds it). */
export const DOCX_EDIT_TOKEN = 'reloadbenchedit';
const REPOSITORY_ROOT = fileURLToPath(new URL('../../', import.meta.url));
export const END_MARKER = 'reload-bench:end';

export type StageTimes = Record<string, number>;

export interface LoadTiming {
  readonly wallMs: number;
  /** CPU-sampled milliseconds per thread and stage. Threads: `page`, and
   *  each dedicated worker of the page's process as `worker-<n>`, numbered
   *  in the order their profiles opened. The trace cannot tell whether a
   *  worker belongs to the previous revision (V8 opens an idle worker's
   *  profile only when it next runs), so the label says nothing about its
   *  age. A minified bundle has no source boundaries, so its time is one
   *  `cpu` stage. */
  readonly threads: Record<string, StageTimes>;
  /** Image decode on any thread (overlapping decode events united),
   *  milliseconds. */
  readonly imageDecodeMs: number;
  /** Top source files by self-attributed time, for checking the buckets. */
  readonly topFiles: Array<[string, number]>;
}

interface TraceEvent {
  name: string; cat: string; ph: string; ts: number; dur?: number; pid: number; tid: number;
  id?: string; args?: { data?: any; name?: string };
}

/** A source location without origin, query or local directories. */
export function sourcePath(url: string): string {
  if (url.startsWith('blob:')) return 'blob';
  const path = url.replace(/^[a-z]+:\/\/[^/]+/, '').replace(/[?#].*$/, '');
  for (const root of ['/packages/', '/dist/']) {
    const at = path.lastIndexOf(root);
    if (at >= 0) return path.slice(at + 1);
  }
  if (path.startsWith('/src/') || path.startsWith('/@vite/')) return path.slice(1);
  return path.slice(path.lastIndexOf('/') + 1);
}

/** Stage of one frame of the dev build, or undefined when the frame says
 *  nothing (then the caller looks at the frame's parent). */
export function stageOf(functionName: string, url: string): string | undefined {
  if (url.startsWith('wasm://') || /\.wasm\b/.test(url) || /^\$?wasm-function/.test(functionName)) return 'wasm';
  if (!url) {
    if (functionName === '(garbage collector)') return 'gc';
    if (functionName === '(idle)') return 'idle';
    return undefined; // (program), (root) or a builtin: attribute to the caller
  }
  const path = sourcePath(url);
  // Some renderer modules also hold text layout (PPTX renderer.ts lays out
  // paragraphs); their layout functions are named for it.
  // Accepted limits: the measure-only pass of a function that also paints
  // (PPTX `renderTextBody` sizing table rows) and renderer helpers shared by
  // layout and paint (XLSX `cellCanGrowAutomaticRow` in the auto-fit sweep)
  // count as paint.
  if (!/^(paint|draw)/.test(functionName)
    && /^(layout|measure|paginat|lineBreak|lineMetric|lineOverflows|naturalWidth)|Layout$|InputRuns|Kinsoku|^applyAutoRowHeights$|^requiredAutoCellHeight|^wrapTextLines$/.test(functionName)) return 'layout';
  if (/_parser\.js$|\/wasm\/|wasm-guard|wasm-loader/.test(path)) return 'wasm';
  if (/\/(zip|container|crypto|encryption|offcrypto)/i.test(path)) return 'unzip';
  if (/\/fonts?\/|font/i.test(path)) return 'fonts';
  if (/\/image\/|image[-.]|bitmap|raster|tiff|emf|wmf/i.test(path)) return 'image';
  if (/\/text\/|\/layout\/|line-breaker|line-layout|paginat|measure|grid-geometry|sheet-viewer-runtime/i.test(path)) return 'layout';
  // Worker entry points orchestrate parse, layout and paint; only their own
  // frames land here, because deeper frames classify first.
  if (/worker|bridge|pull-session|pull-client|error-wire/i.test(path)) return 'worker-protocol';
  if (/\/paint\/|render|canvas|draw/i.test(path)) return 'paint';
  if (/node_modules|^@vite\//.test(path)) return 'library';
  return 'other-js';
}

function analyseTrace(
  events: TraceEvent[], startTs: number, endTs: number, pageThread: string, attributeStages: boolean,
): Omit<LoadTiming, 'wallMs'> {
  const threadNames = new Map<string, string>();
  for (const e of events) {
    if (e.ph === 'M' && e.name === 'thread_name') threadNames.set(`${e.pid}:${e.tid}`, e.args?.name ?? '');
  }

  // A 'Profile' event opens each thread's profile; its 'ProfileChunk' events
  // carry nodes, samples and time deltas. The deltas accumulate from the
  // Profile event's trace timestamp (the clock of the markers). A sample
  // lasts until the next one, which may be in the next chunk, so the open
  // sample is carried across chunks, and every interval is clipped to the
  // marker window.
  interface ProfileState {
    thread: string; time: number;
    nodes: Map<number, { parent?: number; functionName: string; url: string }>;
    open?: { time: number; node: number };
    opened: number;
  }
  const profiles = new Map<string, ProfileState>();
  const cpu = new Map<string, Map<string, number>>();
  const files = new Map<string, number>();
  const attribute = (profile: ProfileState, from: number, to: number, nodeId: number) => {
    const ms = (Math.min(to, endTs) - Math.max(from, startTs)) / 1000;
    if (ms <= 0) return;
    let id: number | undefined = nodeId;
    let stage: string | undefined;
    let file = '';
    while (id !== undefined) {
      const node = profile.nodes.get(id);
      if (!node) break;
      stage = stageOf(node.functionName, node.url);
      if (stage) {
        file = node.url ? sourcePath(node.url) : node.functionName;
        if (stage === 'wasm' && /\.wasm\b/.test(node.url)) {
          // Unnamed WASM: name it by the exported binding that called it.
          for (let caller = node.parent; caller !== undefined;) {
            const frame = profile.nodes.get(caller);
            if (!frame) break;
            if (frame.url && !/\.wasm\b/.test(frame.url) && frame.functionName) {
              file = `wasm<-${frame.functionName}`;
              break;
            }
            caller = frame.parent;
          }
        }
        break;
      }
      id = node.parent;
    }
    stage ??= 'native';
    if (stage === 'idle') return;
    const shownStage = attributeStages || stage === 'gc' ? stage : 'cpu';
    const stages = cpu.get(profile.thread) ?? new Map<string, number>();
    cpu.set(profile.thread, stages);
    stages.set(shownStage, (stages.get(shownStage) ?? 0) + ms);
    const shown = `${profile.thread}/${shownStage} ${file}`;
    files.set(shown, (files.get(shown) ?? 0) + ms);
  };
  const ordered = events.filter((e) => e.name === 'Profile' || e.name === 'ProfileChunk').sort((a, b) => a.ts - b.ts);
  for (const e of ordered) {
    const key = `${e.pid}:${e.id}`;
    if (e.name === 'Profile') {
      profiles.set(key, { thread: `${e.pid}:${e.tid}`, time: e.ts, opened: e.ts, nodes: new Map() });
      continue;
    }
    const profile = profiles.get(key);
    if (!profile) continue;
    const data = e.args?.data?.cpuProfile ?? {};
    for (const node of data.nodes ?? []) {
      profile.nodes.set(node.id, {
        parent: node.parent,
        functionName: node.callFrame?.functionName ?? '',
        url: node.callFrame?.url ?? '',
      });
    }
    const samples: number[] = data.samples ?? [];
    const deltas: number[] = e.args?.data?.timeDeltas ?? [];
    for (let i = 0; i < samples.length; i++) {
      profile.time += deltas[i] ?? 0;
      if (profile.open) attribute(profile, profile.open.time, profile.time, profile.open.node);
      profile.open = { time: profile.time, node: samples[i] };
    }
  }
  // Thread labels. The page is the thread that emitted the markers; other
  // renderers' threads are left out.
  let workers = 0;
  const label = new Map<string, string>([[pageThread, 'page']]);
  const pagePid = pageThread.split(':')[0];
  const workerKeys = [...new Set([...profiles.values()].map((p) => p.thread))]
    .filter((key) => key.split(':')[0] === pagePid && /DedicatedWorker/i.test(threadNames.get(key) ?? ''))
    .map((key) => ({ key, opened: Math.min(...[...profiles.values()].filter((p) => p.thread === key).map((p) => p.opened)) }))
    .sort((a, b) => a.opened - b.opened);
  for (const { key } of workerKeys) label.set(key, `worker-${++workers}`);
  const threadLabel = (key: string) => label.get(key);
  const threads: Record<string, StageTimes> = {};
  for (const [key, stages] of cpu) {
    const name = threadLabel(key);
    if (!name) continue;
    const thread = (threads[name] ??= {});
    for (const [stage, ms] of stages) thread[stage] = Math.round(((thread[stage] ?? 0) + ms) * 10) / 10;
  }
  // Decode events nest (ImageFrameGenerator::decode wraps Decode Image), so
  // the intervals are clipped to the window and united per thread.
  const decodes = new Map<string, Array<[number, number]>>();
  for (const e of events) {
    if (e.ph !== 'X' || !/^(Decode Image|ImageDecodeTask|Decode LazyPixelRef|ImageFrameGenerator::decode)/.test(e.name)) continue;
    const from = Math.max(e.ts, startTs);
    const to = Math.min(e.ts + (e.dur ?? 0), endTs);
    if (to <= from) continue;
    const key = `${e.pid}:${e.tid}`;
    const intervals = decodes.get(key) ?? [];
    intervals.push([from, to]);
    decodes.set(key, intervals);
  }
  let imageDecodeUs = 0;
  for (const intervals of decodes.values()) {
    intervals.sort((a, b) => a[0] - b[0]);
    let [from, to] = intervals[0];
    for (const [a, b] of intervals.slice(1)) {
      if (a > to) { imageDecodeUs += to - from; [from, to] = [a, b]; } else to = Math.max(to, b);
    }
    imageDecodeUs += to - from;
  }
  return {
    threads,
    imageDecodeMs: Math.round(imageDecodeUs / 100) / 10,
    topFiles: [...files]
      .filter(([f]) => threadLabel(f.split('/')[0]) !== undefined)
      .map(([f, ms]): [string, number] => [f.replace(/^(\d+:\d+)/, (key) => threadLabel(key) ?? key), Math.round(ms)])
      .sort((a, b) => b[1] - a[1]).slice(0, 25),
  };
}

function markerEvent(events: TraceEvent[], marker: string): TraceEvent {
  const event = events.find((e) => e.name === 'TimeStamp' && e.args?.data?.message === marker);
  if (!event) throw new Error(`trace marker ${marker} is missing`);
  return event;
}

/** Trace `action`, which must emit START_MARKER and END_MARKER through
 *  `console.timeStamp` in the page around the work it times. */
export async function tracedStep(
  browser: Browser,
  page: Page,
  action: () => Promise<number>,
  attributeStages: boolean,
): Promise<LoadTiming> {
  await browser.startTracing(page, { categories: TRACE_CATEGORIES });
  let wallMs: number;
  try {
    wallMs = await action();
  } catch (error) {
    await browser.stopTracing().catch(() => undefined);
    throw error;
  }
  const buffer = await browser.stopTracing();
  // RELOAD_BENCH_TRACE_DIR keeps each raw trace for inspection in DevTools.
  if (process.env.RELOAD_BENCH_TRACE_DIR) {
    // Dev-server URLs carry the checkout's absolute path (`/@fs/...`).
    let text = buffer.toString('utf8');
    // Each path as the file system and as Vite's forward-slash URLs give it.
    for (const [native, name] of [[REPOSITORY_ROOT, '<repo>/'], [homedir(), '~']]) {
      const slashed = native.replace(/\\/g, '/');
      for (const path of [native, slashed, encodeURI(slashed)]) text = text.split(path).join(name);
    }
    try {
      writeFileSync(resolve(process.env.RELOAD_BENCH_TRACE_DIR, `trace-${Date.now()}.json`), text);
    } catch (error) {
      // The underlying error names the destination; report the code only.
      throw new Error(`RELOAD_BENCH_TRACE_DIR: cannot write a trace (${(error as NodeJS.ErrnoException).code ?? 'error'})`);
    }
  }
  const parsed = JSON.parse(buffer.toString('utf8'));
  const events: TraceEvent[] = Array.isArray(parsed) ? parsed : parsed.traceEvents;
  const start = markerEvent(events, START_MARKER);
  const end = markerEvent(events, END_MARKER);
  return {
    wallMs: Math.round(wallMs * 10) / 10,
    ...analyseTrace(events, start.ts, end.ts, `${start.pid}:${start.tid}`, attributeStages),
  };
}

export function median(values: number[]): number {
  const sorted = [...values].sort((a, b) => a - b);
  const mid = sorted.length >> 1;
  if (!sorted.length) return 0;
  return sorted.length % 2 ? sorted[mid] : Math.round(((sorted[mid - 1] + sorted[mid]) / 2) * 10) / 10;
}

/** Median of each stage across runs. `topFiles` comes from one run: the
 *  run whose wall time is the median (the lower middle for an even count). */
export function summarise(runs: LoadTiming[]): LoadTiming {
  const threads: Record<string, StageTimes> = {};
  for (const run of runs) {
    for (const [thread, stages] of Object.entries(run.threads)) {
      for (const stage of Object.keys(stages)) (threads[thread] ??= {})[stage] = 0;
    }
  }
  for (const [thread, stages] of Object.entries(threads)) {
    for (const stage of Object.keys(stages)) {
      stages[stage] = median(runs.map((r) => r.threads[thread]?.[stage] ?? 0));
    }
  }
  const byWall = [...runs].sort((a, b) => a.wallMs - b.wallMs);
  return {
    wallMs: median(runs.map((r) => r.wallMs)),
    threads,
    imageDecodeMs: median(runs.map((r) => r.imageDecodeMs)),
    topFiles: byWall[(byWall.length - 1) >> 1]?.topFiles ?? [],
  };
}

// ---------------------------------------------------------------- runner

function runCount(): number {
  const runs = Number(process.env.RELOAD_BENCH_RUNS ?? 5);
  if (!Number.isInteger(runs) || runs < 1) throw new Error('RELOAD_BENCH_RUNS must be a positive integer');
  return runs;
}

/** The page of revision 2 that shows the DOCX edit, found untimed with the
 *  viewer's search after a full layout, so every timed load shows it. */
async function editedPage(
  page: Page, origin: string, entry: string, mode: 'main' | 'worker', fonts: boolean,
): Promise<number | undefined> {
  await page.goto(`${origin}/reload-bench-probe.html`);
  const pages = await page.evaluate(async ({ probeEntry, mode, fonts, token }) => {
    if (probeEntry.startsWith('/')) await import('/@vite/env');
    // A failed import names the URL, which can hold the checkout path.
    const lib = await import(probeEntry).catch(() => { throw new Error('cannot load the viewer entry (with RELOAD_BENCH_DIST=1, run `vite build` first)'); });
    const viewer = new lib.DocxViewer(document.getElementById('canvas'), {
      mode, ...(fonts ? { fonts: [lib.googleFonts()] } : {}),
    });
    try {
      await viewer.load('/generated/reload-v2.docx');
      const matches: Array<{ location: { page: number } }> = await viewer.findText(token);
      return matches.map((m) => m.location.page);
    } finally {
      viewer.destroy();
    }
  }, { probeEntry: entry, mode, fonts, token: DOCX_EDIT_TOKEN });
  // A run repeated on later pages (a repeated table header row) is first
  // shown on the lowest page.
  return pages.length ? Math.min(...pages) : undefined;
}

/**
 * Per input and mode: a cold load of revision 1 in a fresh page, then
 * `viewer.load(revision2)` on the same viewer (the reload). Each is timed
 * from the call to the first animation-frame callback after `load()`
 * resolves (the frame that presents the painted canvas). Prints one JSON line
 * per (input, mode, step) with the medians over RELOAD_BENCH_RUNS runs.
 */
export async function runReloadBench(
  browser: Browser,
  page: Page,
  format: BenchFormat,
  input: BenchInput,
  mode: 'main' | 'worker',
): Promise<void> {
  await page.route(`**/generated/reload-v1.${format}`, (route) => route.fulfill({
    status: 200, contentType: 'application/octet-stream', body: Buffer.from(input.v1),
  }));
  let v2 = input.v2;
  await page.route(`**/generated/reload-v2.${format}`, (route) => route.fulfill({
    status: 200, contentType: 'application/octet-stream', body: Buffer.from(v2),
  }));
  await page.route('**/reload-bench-probe.html', (route) => route.fulfill({
    contentType: 'text/html',
    body: '<html><body style="margin:0"><canvas id="canvas"></canvas><div id="host" style="width:1200px;height:800px"></div></body></html>',
  }));
  const runs = runCount();
  // RELOAD_BENCH_FONTS=google: load with the Google Fonts font source.
  const fonts = process.env.RELOAD_BENCH_FONTS === 'google';
  // RELOAD_BENCH_PROGRESSIVE=1: DOCX/PPTX viewers paint before layout ends
  // (the XLSX viewer has no progressive layout, so the flag is off there).
  const progressive = process.env.RELOAD_BENCH_PROGRESSIVE === '1' && format !== 'xlsx';
  // RELOAD_BENCH_SETTLE=1 (with progressive): wait for revision 1's
  // background layout to finish before the reload starts; otherwise the
  // reload starts at revision 1's first paint.
  const settle = progressive && process.env.RELOAD_BENCH_SETTLE === '1';
  // RELOAD_BENCH_DIST=1 measures the production bundle (`vite build` at the
  // repository root) instead of the dev server's per-module sources, whose
  // module-by-module worker start-up a consumer never pays.
  // It needs RELOAD_BENCH_STATIC_ORIGIN: a plain static server whose root is
  // the repository, so the bundle and worker chunks are served as files. The
  // dev server's transform of the bundle inflated worker start-up by about
  // 200 ms and printed warnings that name the checkout path.
  const origin = process.env.RELOAD_BENCH_STATIC_ORIGIN ?? '';
  if (process.env.RELOAD_BENCH_DIST === '1' && !origin) {
    throw new Error('RELOAD_BENCH_DIST=1 needs RELOAD_BENCH_STATIC_ORIGIN (a static server at the repository root)');
  }
  const entry = process.env.RELOAD_BENCH_DIST === '1' ? `${origin}/dist/${format}.mjs` : '/src/index.ts';
  let unit = input.unit;
  if (format === 'docx') {
    // The first candidate run whose edit renders; the probe loads `v2`.
    let found: number | undefined;
    for (let skip = 0; found === undefined; skip++) {
      const candidate = skip === 0 ? input.v2 : input.retry?.(skip);
      if (!candidate) break;
      v2 = candidate;
      found = await editedPage(page, origin, entry, mode, fonts);
    }
    if (found === undefined) throw new Error(`${input.label}: no edited run renders; use another file`);
    unit = found;
  }
  const cell = input.cell;
  // `reload-again` loads revision 1 over revision 2: the second reload is the
  // first that can take a worker a destroyed revision released (core
  // recycling-pool.ts), since a reload loads before it destroys.
  const stepNames = ['cold', 'reload', 'reload-again'] as const;
  type Step = typeof stepNames[number];
  const steps: Record<Step, LoadTiming[]> = { cold: [], reload: [], 'reload-again': [] };
  const checkpoints: Record<Step, Array<Record<string, number>>> = { cold: [], reload: [], 'reload-again': [] };
  for (let run = 0; run < runs; run++) {
    await page.goto(`${origin}/reload-bench-probe.html`);
    await page.evaluate(async ({ format, mode, fonts, entry, progressive, markers, unit, cell }) => {
      if (entry.startsWith('/')) await import('/@vite/env');
      // A failed import names the URL, which can hold the checkout path.
      const lib = await import(entry).catch(() => { throw new Error('cannot load the viewer entry (with RELOAD_BENCH_DIST=1, run `vite build` first)'); });
      let metrics: Record<string, number> = {};
      const options = {
        mode,
        ...(fonts ? { fonts: [lib.googleFonts()] } : {}),
        ...(progressive ? {
          progressiveLayout: true,
          onLayoutComplete: () => { (window as any).benchLayoutComplete?.(); },
        } : {}),
        // The load's own phase checkpoints (elapsed from the load's start).
        onResourceMetrics: (report: { checkpoints: Array<{ name: string; elapsedMs: number }>; elapsedMs?: number }) => {
          for (const c of report.checkpoints) metrics[c.name] = Math.round(c.elapsedMs * 10) / 10;
        },
      };
      const canvas = document.getElementById('canvas');
      const host = document.getElementById('host');
      const viewer = format === 'docx' ? new lib.DocxViewer(canvas, options)
        : format === 'pptx' ? new lib.PptxViewer(canvas, options)
          : new lib.XlsxViewer(host, options);
      (window as any).benchViewer = viewer;
      (window as any).benchCheckpoints = () => metrics;
      (window as any).benchSettled = new Promise<void>((done) => { (window as any).benchLayoutComplete = done; });
      (window as any).benchLoad = async (url: string) => {
        metrics = {};
        console.timeStamp(markers[0]);
        const start = performance.now();
        await viewer.load(url);
        metrics['viewer.load resolved'] = Math.round((performance.now() - start) * 10) / 10;
        if (unit > 0) {
          if (format === 'docx') await (viewer as any).goToPage(unit);
          else if (format === 'pptx') await (viewer as any).goToSlide(unit);
          else await (viewer as any).goToSheet(unit);
          metrics['edited unit shown'] = Math.round((performance.now() - start) * 10) / 10;
        }
        if (cell) {
          // Scroll only when the presented frame does not show the cell. The
          // grid canvas, not the host, bounds it: the sheet tabs take the
          // host's bottom band.
          const grid = host!.querySelector('canvas')!;
          const shown = () => {
            const r = (viewer as any).getCellViewportRect(cell);
            return !!r && r.width > 0 && r.height > 0 && r.x + r.width > 0 && r.y + r.height > 0
              && r.x < grid.clientWidth && r.y < grid.clientHeight;
          };
          if (!shown()) {
            await (viewer as any).scrollToCell(cell);
            // Worker mode reports the presented frame, which can lag the
            // scroll by a few frames.
            for (let frame = 0; frame < 30 && !shown(); frame++) await new Promise(requestAnimationFrame);
            if (!shown()) throw new Error('the edited cell is not shown; use another file');
            metrics['edited cell shown'] = Math.round((performance.now() - start) * 10) / 10;
          }
        }
        await new Promise(requestAnimationFrame);
        const elapsed = performance.now() - start;
        console.timeStamp(markers[1]);
        return elapsed;
      };
    }, { format, mode, fonts, entry, progressive, markers: [START_MARKER, END_MARKER], unit, cell });
    for (const step of stepNames) {
      if (step !== 'cold' && settle) {
        await page.evaluate(() => (window as any).benchSettled);
        await page.evaluate(() => {
          (window as any).benchSettled = new Promise<void>((done) => { (window as any).benchLayoutComplete = done; });
        });
      }
      const url = `/generated/reload-${step === 'reload' ? 'v2' : 'v1'}.${format}`;
      steps[step].push(await tracedStep(browser, page, () =>
        page.evaluate((u) => (window as any).benchLoad(u), url), entry === '/src/index.ts'));
      checkpoints[step].push(await page.evaluate(() => (window as any).benchCheckpoints()));
    }
    await page.evaluate(() => (window as any).benchViewer.destroy());
  }
  for (const step of stepNames) {
    const timings = steps[step];
    const names = [...new Set(checkpoints[step].flatMap((c) => Object.keys(c)))];
    const phases = Object.fromEntries(names.map((n) => [n, median(checkpoints[step].map((c) => c[n] ?? 0))]));
    console.log(`RELOAD_BENCH ${JSON.stringify({
      format, file: input.label, edit: input.edit, bytes: input.v1.byteLength,
      mode, fonts: fonts ? 'google' : 'none', progressive, settle, build: entry === '/src/index.ts' ? 'dev' : 'dist-static',
      step, runs: timings.length, wallMsRuns: timings.map((r) => r.wallMs), checkpoints: phases,
      ...summarise(timings),
    })}`);
  }
}
