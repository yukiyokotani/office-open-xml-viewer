# @silurus/ooxml-xlsx — for XLSX sessions

Start from the root [`AGENTS.md`](../../AGENTS.md) map; workflow, VRT and
reference-image rules live in [`docs/`](../../docs/README.md).
This file records only XLSX-specific facts.

## Edit Scope

- Mainly `packages/xlsx/**` (including the Rust code in `parser/` and `model/`).
- Change `packages/core` / `packages/ooxml-common` or other formats only as part
  of a coherent fix that follows Cross-Package Integration in the
  [core beliefs](../../docs/design-docs/core-beliefs.md).

## Formula Handling (policy)

- Cell formulas (`<f>`) are never calculated. The display always uses the cached
  value (`<v>`). `TODAY()` / `NOW()` are no exception (if only one cell showed
  the current time, cells derived from it would keep their cached values and the
  display would become inconsistent). A formula cell without a cached value is
  treated as a cell with no (empty) value regardless of the function, and its
  number format is applied to that value (some number formats still produce
  text).
- Conditional-formatting formulas (`expression`, etc.) are evaluated by
  `src/formula.ts` over cached values. Its function and coercion domain is
  closed: every Stage 1 function follows Excel completely, and anything else
  returns a typed `unsupported` result instead of a guessed value (the rule
  then neither formats nor stops lower rules). SEARCH, IFS, COUNTIF, SUMIF
  and AVERAGEIF keep the earlier evaluator's case, wildcard and coercion
  behavior until Stage 2. `TODAY()` / `NOW()` read the clock when the rule
  is evaluated. Wider coverage is tracked in
  #1547.

## Directory Layout (main entries)

```
packages/xlsx/
├── parser/src/          Rust parser (lib.rs, styles.rs, drawing.rs, chart.rs,
│                        pivot.rs, worksheet_*.rs, …)
├── model/src/           Rust model crate
├── src/
│   ├── index.ts         public API
│   ├── types.ts         1:1 with the Rust output
│   ├── workbook.ts      XlsxWorkbook
│   ├── renderer.ts      Canvas 2D renderer
│   ├── worker.ts / render-worker.ts  parse worker / render worker
│   └── wasm/            wasm-pack output (generated, git-ignored)
├── public/demo/         tracked demo sample (sample-1.xlsx)
├── public/private/xlsx/ local-only private corpus (git-ignored)
└── tests/visual/        Playwright specs (visual.spec.ts, worker-equivalence.spec.ts, …)
    └── references/demo/<name>/sheet-N.png + scores.json
                         adopted renderer output (not an Excel export). Never update automatically.
```

## WASM Build

```bash
pnpm --filter @silurus/ooxml-xlsx wasm
```

This runs `wasm-pack build --target web --out-dir ../src/wasm` in `parser/` and
then applies `scripts/append-wasm-reinit.mjs`.

## Tests

- Unit tests: `pnpm test` (vitest) at the repository root.
- VRT: `pnpm --filter @silurus/ooxml-xlsx vrt` / `vrt:private` / `vrt:fidelity`.
  [`docs/workflow/vrt.md`](../../docs/workflow/vrt.md) has the baseline
  environment variables.
- Storybook: `pnpm storybook` at the repository root.
- Do not commit samples: never commit the private corpus or generated output.
