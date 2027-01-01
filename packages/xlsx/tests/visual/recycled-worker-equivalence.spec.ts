import { fileURLToPath } from 'node:url';
import { dirname, resolve } from 'node:path';
import { test } from '@playwright/test';
import { recycleEquivalenceFiles, runRecycledWorkerEquivalence } from '../../../../tests/helpers/recycled-worker-equivalence';

// #2529: a load in a recycled worker renders exactly as a load in a new
// worker, over the demo and the public corpus (tests/helpers/recycled-worker-equivalence.ts).
const packageRoot = resolve(dirname(fileURLToPath(import.meta.url)), '../..');

for (const mode of ['main', 'worker'] as const) {
  test(`recycled worker matches a new worker › xlsx corpus (${mode})`, async ({ page }) => {
    test.setTimeout(900_000);
    await runRecycledWorkerEquivalence(page, 'xlsx', mode, recycleEquivalenceFiles('xlsx', packageRoot));
  });
}
