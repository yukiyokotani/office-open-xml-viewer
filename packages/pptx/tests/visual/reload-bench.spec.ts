import { fileURLToPath } from 'node:url';
import { dirname, resolve } from 'node:path';
import { test } from '@playwright/test';
import { benchInputs, runReloadBench } from '../../../../tests/helpers/reload-bench';

// #2529 step 1: stage timings of a reload. Opt-in (RELOAD_BENCH=1); see
// tests/helpers/reload-bench.ts for what is measured and how.
test.skip(process.env.RELOAD_BENCH !== '1', 'set RELOAD_BENCH=1 to run');

const packageRoot = resolve(dirname(fileURLToPath(import.meta.url)), '../..');

for (const input of process.env.RELOAD_BENCH === '1' ? benchInputs('pptx', packageRoot) : []) {
  for (const mode of ['main', 'worker'] as const) {
    test(`reload stage timings › ${input.label} (${mode})`, async ({ browser, page }) => {
      test.setTimeout(900_000);
      await runReloadBench(browser, page, 'pptx', input, mode);
    });
  }
}
