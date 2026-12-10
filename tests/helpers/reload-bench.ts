// #2529 step 1: where the time of a reload goes, per format and render mode.
//
// A reload is `viewer.load(revision2)` on a viewer that already shows
// revision 1 of the same document: the case of an agent that edits a file and
// shows each revision. The benchmark changes nothing in the library. It
// records a Chrome trace of each load and attributes the V8 CPU samples of the
// page thread and of the render worker to stages by the source file (or WASM
// function) of the innermost classifiable frame. Image decoding that Chrome
// runs off the JavaScript threads is summed from the trace's decode events.
//
// Opt-in (RELOAD_BENCH=1) because it measures time, which is not a pass/fail
// property of the renderer. The release WASM carries no function names, so
// unzip and XML parse share one `wasm` stage; `topFiles` names WASM samples by
// the exported binding that called them (`wasm<-pull_slide`). The dev server
// enables layout validation that production skips, so attribute stages with
// the dev build and time the production bundle with RELOAD_BENCH_DIST=1 and
// RELOAD_BENCH_STATIC_ORIGIN (see runReloadBench for every variable).
import { readFileSync, writeFileSync } from 'node:fs';
import { resolve } from 'node:path';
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
}

/** Files to measure: RELOAD_BENCH_FILES (comma-separated paths) or the demo
 *  sample. Labels are positional so local file names never reach the log. */
export function benchInputs(format: BenchFormat, packageRoot: string): BenchInput[] {
  const listed = (process.env.RELOAD_BENCH_FILES ?? '').split(',').map((s) => s.trim()).filter(Boolean);
  const paths = listed.length ? listed : [resolve(packageRoot, `public/demo/sample-1.${format}`)];
  return paths.map((path, index) => {
    const parts = readParts(readFileSync(path));
    const { parts: edited, edit } = editPackage(format, parts);
    return {
      label: listed.length ? `file-${index + 1}` : 'demo/sample-1',
      // Both revisions are re-deflated the same way, so the comparison is not
      // between the original compressor and ours.
      v1: deflatedZip(parts),
      v2: deflatedZip(edited),
      edit,
    };
  });
}

/** One small edit of the kind an agent makes: one run of text in the body,
 *  the first slide, or one number in the first worksheet. */
export function editPackage(format: BenchFormat, parts: Map<string, Buffer>): { parts: Map<string, Buffer>; edit: string } {
  const next = new Map(parts);
  const replaceIn = (name: string, pattern: RegExp, replace: (...m: string[]) => string): boolean => {
    const source = parts.get(name);
    if (!source) return false;
    const xml = source.toString('utf8');
    const match = pattern.exec(xml);
    if (!match) return false;
    next.set(name, Buffer.from(xml.slice(0, match.index) + replace(...match) + xml.slice(match.index + match[0].length), 'utf8'));
    return true;
  };
  const appendText = (_m: string, open: string, text: string, close: string) => `${open}${text} edited${close}`;
  if (format === 'docx') {
    if (replaceIn('word/document.xml', /(<w:t(?:\s[^>]*)?>)([^<]+)(<\/w:t>)/, appendText)) {
      return { parts: next, edit: 'word/document.xml: one run of text' };
    }
  } else if (format === 'pptx') {
    const slides = [...parts.keys()].filter((n) => /^ppt\/slides\/slide\d+\.xml$/.test(n))
      .sort((a, b) => Number(a.match(/\d+/)![0]) - Number(b.match(/\d+/)![0]));
    for (const slide of slides) {
      if (replaceIn(slide, /(<a:t>)([^<]+)(<\/a:t>)/, appendText)) {
        return { parts: next, edit: `${slide}: one run of text` };
      }
    }
  } else {
    const sheets = [...parts.keys()].filter((n) => /^xl\/worksheets\/sheet\d+\.xml$/.test(n))
      .sort((a, b) => Number(a.match(/\d+/)![0]) - Number(b.match(/\d+/)![0]));
    for (const sheet of sheets) {
      // A literal number cell: no `t` attribute, no formula.
      if (replaceIn(sheet, /(<c\b(?![^>]*\bt=)[^>]*><v>)(-?\d+(?:\.\d+)?)(<\/v>)/,
        (_m, open, value, close) => `${open}${Number(value) + 1}${close}`)) {
        return { parts: next, edit: `${sheet}: one number` };
      }
    }
    if (replaceIn('xl/sharedStrings.xml', /(<t(?:\s[^>]*)?>)([^<]+)(<\/t>)/, appendText)) {
      return { parts: next, edit: 'xl/sharedStrings.xml: one string' };
    }
  }
  throw new Error(`no editable text found in the ${format} package`);
}

/** Every entry of a (non-ZIP64) package, names as written. */
function readParts(bytes: Buffer): Map<string, Buffer> {
  let eocd = bytes.length - 22;
  while (eocd >= 0 && bytes.readUInt32LE(eocd) !== 0x06054b50) eocd--;
  if (eocd < 0) throw new Error('ZIP end-of-central-directory record is missing');
  const parts = new Map<string, Buffer>();
  let p = bytes.readUInt32LE(eocd + 16);
  for (let i = bytes.readUInt16LE(eocd + 10); i > 0; i--) {
    const method = bytes.readUInt16LE(p + 10);
    const compressed = bytes.readUInt32LE(p + 20);
    const nameLength = bytes.readUInt16LE(p + 28);
    const name = bytes.toString('utf8', p + 46, p + 46 + nameLength);
    const local = bytes.readUInt32LE(p + 42);
    p += 46 + nameLength + bytes.readUInt16LE(p + 30) + bytes.readUInt16LE(p + 32);
    if (name.endsWith('/')) continue;
    const start = local + 30 + bytes.readUInt16LE(local + 26) + bytes.readUInt16LE(local + 28);
    const data = bytes.subarray(start, start + compressed);
    parts.set(name, method === 8 ? inflateRawSync(data) : Buffer.from(data));
  }
  return parts;
}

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

export type StageTimes = Record<string, number>;

export interface LoadTiming {
  readonly wallMs: number;
  /** CPU-sampled milliseconds per stage, per thread ('page' and 'worker'). */
  readonly threads: Record<string, StageTimes>;
  /** Image decode on any thread (trace decode events), milliseconds. */
  readonly imageDecodeMs: number;
  /** Top source files by self-attributed time, for checking the buckets. */
  readonly topFiles: Array<[string, number]>;
}

interface TraceEvent {
  name: string; cat: string; ph: string; ts: number; dur?: number; pid: number; tid: number;
  id?: string; args?: { data?: any; name?: string };
}

/** Stage of one frame, or undefined when the frame says nothing (then the
 *  caller looks at the frame's parent). */
export function stageOf(functionName: string, url: string): string | undefined {
  if (url.startsWith('wasm://') || /\.wasm\b/.test(url) || /^\$?wasm-function/.test(functionName)) {
    if (/inflate|miniz|zip|crc32|adler/i.test(functionName)) return 'unzip';
    if (/^\$?wasm-function\[/.test(functionName)) return 'wasm';
    return 'parse';
  }
  if (!url) {
    if (functionName === '(garbage collector)') return 'gc';
    if (functionName === '(idle)') return 'idle';
    if (functionName === '(program)' || functionName === '(root)') return undefined;
    return undefined; // builtin: attribute to the caller
  }
  const path = url.replace(/^[a-z]+:\/\/[^/]+/, '').replace(/\?.*$/, '');
  if (/_parser\.js$|\/wasm\/|wasm-guard|reinit/.test(path)) return 'parse';
  if (/\/(zip|container|crypto|encryption|offcrypto)/i.test(path)) return 'unzip';
  if (/\/(fonts?|font-[^/]*|[^/]*-font[^/]*|[^/]*fonts?[^/]*)(\/|\.ts$)/i.test(path)) return 'fonts';
  if (/\/image\/|image[-.]|bitmap|raster|tiff|emf|wmf/i.test(path)) return 'image';
  if (/\/text\/|reference-advances|sea-break/.test(path)) return 'layout';
  if (/\/text\/|reference-advances|sea-break/.test(path)) return 'layout';
  if (/\/(layout|line-breaker|pagination|measure)/.test(path) || /layout|paginat|measure|sheet-viewer-runtime|grid/i.test(path)) return 'layout';
  if (/\/(paint|render|renderer|draw)/.test(path) || /paint|render|canvas|draw/i.test(path)) return 'paint';
  if (/\/(worker|internal\/.*bridge)/.test(path) || /worker|bridge|transfer/i.test(path)) return 'worker-protocol';
  if (/node_modules|@vite|\/\.vite\//.test(path)) return 'library';
  return 'other-js';
}

function analyseTrace(events: TraceEvent[], startTs: number, endTs: number): Omit<LoadTiming, 'wallMs'> {
  const threadNames = new Map<string, string>();
  for (const e of events) {
    if (e.ph === 'M' && e.name === 'thread_name') threadNames.set(`${e.pid}:${e.tid}`, e.args?.name ?? '');
  }
  const threadLabel = (key: string): string => {
    const name = threadNames.get(key) ?? '';
    if (name === 'CrRendererMain') return 'page';
    if (/DedicatedWorker/i.test(name)) return 'worker';
    return name || 'other';
  };

  // Profiles: 'Profile' (start) then 'ProfileChunk' events with the same id.
  const profiles = new Map<string, {
    thread: string; time: number;
    nodes: Map<number, { parent?: number; functionName: string; url: string }>;
  }>();
  const threads: Record<string, StageTimes> = {};
  const files = new Map<string, number>();
  const sorted = events.filter((e) => e.name === 'Profile' || e.name === 'ProfileChunk').sort((a, b) => a.ts - b.ts);
  for (const e of sorted) {
    const key = `${e.pid}:${e.id}`;
    if (e.name === 'Profile') {
      profiles.set(key, { thread: threadLabel(`${e.pid}:${e.tid}`), time: e.args?.data?.startTime ?? e.ts, nodes: new Map() });
      continue;
    }
    const profile = profiles.get(key);
    if (!profile) continue;
    const cpu = e.args?.data?.cpuProfile ?? {};
    for (const node of cpu.nodes ?? []) {
      profile.nodes.set(node.id, {
        parent: node.parent,
        functionName: node.callFrame?.functionName ?? '',
        url: node.callFrame?.url ?? '',
      });
    }
    const samples: number[] = cpu.samples ?? [];
    const deltas: number[] = e.args?.data?.timeDeltas ?? [];
    for (let i = 0; i < samples.length; i++) {
      profile.time += deltas[i] ?? 0;
      const next = deltas[i + 1] ?? 0;
      if (profile.time < startTs || profile.time > endTs || next <= 0) continue;
      let id: number | undefined = samples[i];
      let stage: string | undefined;
      let file = '';
      while (id !== undefined) {
        const node = profile.nodes.get(id);
        if (!node) break;
        stage = stageOf(node.functionName, node.url);
        if (stage) {
          file = node.url ? node.url.replace(/^[a-z]+:\/\/[^/]+/, '').replace(/\?.*$/, '') : node.functionName;
          if (stage === 'wasm') {
            // Unnamed WASM: name it by the exported binding that called it.
            let caller = node.parent;
            while (caller !== undefined) {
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
      if (stage === 'idle') continue;
      const bucket = (threads[profile.thread] ??= {});
      bucket[stage] = (bucket[stage] ?? 0) + next / 1000;
      const shown = `${profile.thread}/${stage} ${file.replace(/^\/@fs\/.*?\/packages\//, 'packages/')}`;
      files.set(shown, (files.get(shown) ?? 0) + next / 1000);
    }
  }
  let imageDecodeMs = 0;
  for (const e of events) {
    if (e.ph !== 'X' || e.ts < startTs || e.ts > endTs) continue;
    if (/^(Decode Image|ImageDecodeTask|Decode LazyPixelRef|ImageFrameGenerator::decode)/.test(e.name)) {
      imageDecodeMs += (e.dur ?? 0) / 1000;
    }
  }
  for (const stages of Object.values(threads)) {
    for (const k of Object.keys(stages)) stages[k] = Math.round(stages[k] * 10) / 10;
  }
  return {
    threads,
    imageDecodeMs: Math.round(imageDecodeMs * 10) / 10,
    topFiles: [...files].sort((a, b) => b[1] - a[1]).slice(0, 25).map(([f, ms]) => [f, Math.round(ms)]),
  };
}

function markerTs(events: TraceEvent[], label: string): number {
  const marker = events.find((e) => e.name === 'TimeStamp' && e.args?.data?.message === label);
  if (!marker) throw new Error(`trace marker ${label} is missing`);
  return marker.ts;
}

/** Run `action` in the page between two trace markers and return its timing. */
export async function tracedStep(
  browser: Browser,
  page: Page,
  action: () => Promise<number>,
): Promise<LoadTiming> {
  await browser.startTracing(page, { categories: TRACE_CATEGORIES });
  await page.evaluate(() => console.timeStamp('reload-bench:start'));
  const wallMs = await action();
  await page.evaluate(() => console.timeStamp('reload-bench:end'));
  const buffer = await browser.stopTracing();
  // RELOAD_BENCH_TRACE_DIR keeps each raw trace for inspection in DevTools.
  if (process.env.RELOAD_BENCH_TRACE_DIR) {
    writeFileSync(resolve(process.env.RELOAD_BENCH_TRACE_DIR, `trace-${Date.now()}.json`), buffer);
  }
  const parsed = JSON.parse(buffer.toString('utf8'));
  const events: TraceEvent[] = Array.isArray(parsed) ? parsed : parsed.traceEvents;
  const start = markerTs(events, 'reload-bench:start');
  const end = markerTs(events, 'reload-bench:end');
  return { wallMs: Math.round(wallMs * 10) / 10, ...analyseTrace(events, start, end) };
}

export function median(values: number[]): number {
  const sorted = [...values].sort((a, b) => a - b);
  return sorted.length ? sorted[Math.floor(sorted.length / 2)] : 0;
}

/** Median of each stage across runs (the run with the median wall time
 *  supplies `topFiles`). */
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
    topFiles: byWall[Math.floor(byWall.length / 2)]?.topFiles ?? [],
  };
}

// ---------------------------------------------------------------- runner

const RUNS = Number(process.env.RELOAD_BENCH_RUNS ?? 5);

/**
 * Per input and mode: a cold load of revision 1 in a fresh page, then
 * `viewer.load(revision2)` on the same viewer (the reload), each until the
 * load promise resolves and the next frame is presented. Prints one JSON line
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
  await page.route(`**/generated/reload-v2.${format}`, (route) => route.fulfill({
    status: 200, contentType: 'application/octet-stream', body: Buffer.from(input.v2),
  }));
  await page.route('**/reload-bench-probe.html', (route) => route.fulfill({
    contentType: 'text/html',
    body: '<html><body style="margin:0"><canvas id="canvas"></canvas><div id="host" style="width:1200px;height:800px"></div></body></html>',
  }));
  const fonts = process.env.RELOAD_BENCH_FONTS === 'google';
  // RELOAD_BENCH_PROGRESSIVE=1: DOCX/PPTX viewers paint before layout ends.
  const progressive = process.env.RELOAD_BENCH_PROGRESSIVE === '1';
  // RELOAD_BENCH_SETTLE=1: wait for revision 1's background layout to finish
  // before the reload starts (otherwise the reload starts at first paint).
  const settle = process.env.RELOAD_BENCH_SETTLE === '1';
  // RELOAD_BENCH_DIST=1 measures the production bundle (`vite build` at the
  // repository root) instead of the dev server's per-module sources, whose
  // module-by-module worker start-up a consumer never pays.
  // RELOAD_BENCH_STATIC_ORIGIN (with RELOAD_BENCH_DIST=1): a plain static
  // server whose root is the repository, so the bundle and worker chunks are
  // served as files rather than through the dev server's transform.
  const origin = process.env.RELOAD_BENCH_STATIC_ORIGIN ?? '';
  const entry = process.env.RELOAD_BENCH_DIST === '1'
    ? (origin ? `${origin}/dist/${format}.mjs` : `/@fs${resolve(process.cwd(), '../../dist')}/${format}.mjs`)
    : '/src/index.ts';
  const steps: Record<'cold' | 'reload', LoadTiming[]> = { cold: [], reload: [] };
  const checkpoints: Record<'cold' | 'reload', Array<Record<string, number>>> = { cold: [], reload: [] };
  for (let run = 0; run < RUNS; run++) {
    await page.goto(`${origin}/reload-bench-probe.html`);
    await page.evaluate(async ({ format, mode, fonts, entry, progressive }) => {
      if (entry.startsWith('/')) await import('/@vite/env');
      const lib = await import(entry);
      let metrics: Record<string, number> = {};
      const options = {
        mode,
        ...(fonts ? { fonts: [lib.googleFonts()] } : {}),
        ...(progressive && format !== 'xlsx' ? {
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
        const start = performance.now();
        await viewer.load(url);
        metrics['viewer.load resolved'] = Math.round((performance.now() - start) * 10) / 10;
        await new Promise(requestAnimationFrame);
        return performance.now() - start;
      };
    }, { format, mode, fonts, entry, progressive });
    for (const step of ['cold', 'reload'] as const) {
      if (step === 'reload' && settle && progressive) await page.evaluate(() => (window as any).benchSettled);
      const url = `/generated/reload-${step === 'cold' ? 'v1' : 'v2'}.${format}`;
      steps[step].push(await tracedStep(browser, page, () =>
        page.evaluate((u) => (window as any).benchLoad(u), url)));
      checkpoints[step].push(await page.evaluate(() => (window as any).benchCheckpoints()));
    }
    await page.evaluate(() => (window as any).benchViewer.destroy());
  }
  for (const step of ['cold', 'reload'] as const) {
    const runs = steps[step];
    const names = [...new Set(checkpoints[step].flatMap((c) => Object.keys(c)))];
    const phases = Object.fromEntries(names.map((n) => [n, median(checkpoints[step].map((c) => c[n] ?? 0))]));
    console.log(`RELOAD_BENCH ${JSON.stringify({
      format, file: input.label, edit: input.edit, bytes: input.v1.byteLength,
      mode, fonts: fonts ? 'google' : 'none', progressive, settle, build: entry === '/src/index.ts' ? 'dev' : origin ? 'dist-static' : 'dist',
      step, runs: runs.length, wallMsRuns: runs.map((r) => r.wallMs), checkpoints: phases,
      ...summarise(runs),
    })}`);
  }
}
