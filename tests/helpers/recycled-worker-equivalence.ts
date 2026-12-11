// #2529: a document loaded in a recycled worker (core recycling-pool.ts) must
// render exactly as it does in a new worker. Each file is loaded twice in one
// page, in the same render mode:
//
// - recycled: with the default WASM URL, right after the previous file was
//   destroyed, so it takes the worker that file released;
// - new: with the same WASM URL plus a fragment unique to the load. The
//   fragment changes the pool key (the URL the worker is initialized with)
//   but not the module it fetches, so this load starts a new worker.
//
// The two must agree on the unit count and on every pixel of the first units
// rendered, or fail alike. The spec also asserts that the recycled loads did
// not start a worker, so the comparison is not vacuous.
//
// The new-worker loads run in a second page: its pools and idle workers are
// its own, so the workers it releases can never evict (MAX_IDLE_WORKERS) the
// worker the next recycled load expects to take.
import { readdirSync } from 'node:fs';
import { join } from 'node:path';
import { expect, type Page } from '@playwright/test';

export type RecycleFormat = 'docx' | 'pptx' | 'xlsx';

/** The committed demo and every public corpus specimen of `format`, as URLs
 *  the package's dev server serves (`public/` at the root). */
export function recycleEquivalenceFiles(format: RecycleFormat, packageRoot: string): string[] {
  const corpus = readdirSync(join(packageRoot, 'public/corpus'))
    .filter((file) => file.endsWith(`.${format}`))
    .sort()
    .map((file) => `/corpus/${file}`);
  return [`/demo/sample-1.${format}`, ...corpus];
}

interface LoadResult {
  readonly startedWorkers: number;
  readonly units?: number;
  readonly images?: string[];
  readonly error?: string;
}

/** Units rendered per load; the rest of a long file shares their state. */
const UNITS_PER_FILE = 3;

export async function runRecycledWorkerEquivalence(
  page: Page,
  format: RecycleFormat,
  mode: 'main' | 'worker',
  files: readonly string[],
): Promise<void> {
  const freshPage = await page.context().newPage();
  try {
    await installProbe(page, format, mode);
    await installProbe(freshPage, format, mode);
    await compare(page, freshPage, format, mode, files);
  } finally {
    await freshPage.close();
  }
}

async function installProbe(page: Page, format: RecycleFormat, mode: 'main' | 'worker'): Promise<void> {
  await page.route('**/recycled-worker-probe.html', (route) => route.fulfill({
    contentType: 'text/html',
    body: '<!doctype html><meta charset="utf-8"><body></body>',
  }));
  await page.goto('/recycled-worker-probe.html');
  await page.evaluate(async ({ format, mode, units }) => {
    await import('/@vite/env');
    const lib = await import('/src/index.ts');
    // Count every worker the library starts (parse and render workers alike).
    const NativeWorker = window.Worker;
    let started = 0;
    window.Worker = class extends NativeWorker {
      constructor(...args: ConstructorParameters<typeof Worker>) {
        super(...args);
        started += 1;
      }
    };
    const wasmPath = new URL(`/src/wasm/${format}_parser_bg.wasm`, location.href).href;
    const toDataUrl = (bitmap: ImageBitmap): string => {
      const canvas = document.createElement('canvas');
      canvas.width = bitmap.width;
      canvas.height = bitmap.height;
      canvas.getContext('2d')!.drawImage(bitmap, 0, 0);
      bitmap.close();
      return canvas.toDataURL('image/png');
    };
    (window as any).recycledWorkerLoad = async (url: string, freshKey: string | null) => {
      const bytes = await (await fetch(url)).arrayBuffer();
      const before = started;
      const options = { mode, ...(freshKey ? { wasmUrl: `${wasmPath}#${freshKey}` } : {}) };
      let loaded: any;
      try {
        loaded = format === 'docx' ? await lib.DocxDocument.load(bytes, options)
          : format === 'pptx' ? await lib.PptxPresentation.load(bytes, options)
            : await lib.XlsxWorkbook.load(bytes, options);
      } catch (error) {
        return { startedWorkers: started - before, error: String((error as Error)?.message ?? error) };
      }
      try {
        const count: number = format === 'docx' ? loaded.pageCount
          : format === 'pptx' ? loaded.slideCount : loaded.sheetCount;
        const images: string[] = [];
        for (let index = 0; index < Math.min(units, count); index++) {
          const bitmap: ImageBitmap = format === 'docx'
            ? await loaded.renderPageToBitmap(index, { width: 640, dpr: 1 })
            : format === 'pptx'
              ? await loaded.renderSlideToBitmap(index, { width: 640, dpr: 1 })
              : await loaded.renderViewportToBitmap(
                index, { row: 1, col: 1, rows: 30, cols: 10 }, { width: 960, height: 540, dpr: 1 },
              );
          images.push(toDataUrl(bitmap));
        }
        return { startedWorkers: started - before, units: count, images };
      } catch (error) {
        return { startedWorkers: started - before, error: String((error as Error)?.message ?? error) };
      } finally {
        loaded.destroy();
      }
    };
  }, { format, mode, units: UNITS_PER_FILE });
}

async function compare(
  page: Page,
  freshPage: Page,
  format: RecycleFormat,
  mode: 'main' | 'worker',
  files: readonly string[],
): Promise<void> {
  const load = (target: Page, url: string, freshKey: string | null): Promise<LoadResult> =>
    target.evaluate(([u, key]) => (window as any).recycledWorkerLoad(u, key), [url, freshKey] as const);

  const mismatches: string[] = [];
  let recycledLoads = 0;
  // A failed load terminates its worker instead of offering it for reuse.
  let previousLoaded = false;
  for (const [index, file] of files.entries()) {
    const recycled = await load(page, file, null);
    const fresh = await load(freshPage, file, `fresh-${index}`);
    expect(fresh.startedWorkers, `${file}: the comparison load must start a new worker`).toBeGreaterThan(0);
    if (previousLoaded) {
      // A file after a loaded one takes the worker its predecessor released.
      expect(recycled.startedWorkers, `${file}: the load must reuse the released worker`).toBe(0);
      recycledLoads += 1;
    }
    previousLoaded = recycled.units !== undefined;
    if (recycled.error !== undefined || fresh.error !== undefined) {
      if (recycled.error !== fresh.error) {
        mismatches.push(`${file}: recycled ${recycled.error ?? 'ok'} / new ${fresh.error ?? 'ok'}`);
      }
      continue;
    }
    if (recycled.units !== fresh.units) {
      mismatches.push(`${file}: ${recycled.units} units recycled, ${fresh.units} new`);
      continue;
    }
    recycled.images!.forEach((image, unit) => {
      if (image !== fresh.images![unit]) mismatches.push(`${file}: unit ${unit + 1} differs`);
    });
  }
  console.log(`  ${format} ${mode}: ${files.length} files, ${recycledLoads} recycled loads, ${mismatches.length} mismatches`);
  // The comparison is not vacuous: most loads ran in a recycled worker.
  expect(recycledLoads).toBeGreaterThan(0);
  expect(mismatches).toEqual([]);
}
