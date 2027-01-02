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
- Conditional-formatting formulas (`expression`, the operands of `cellIs`,
  scale thresholds and activity conditions) are evaluated by a partial
  evaluator that takes the sheet's cached values as input: `src/formula.ts`
  (grammar, operators, most functions), `src/formula-values.ts` (coercion,
  areas), and `src/formula-lookup.ts`, `formula-statistics.ts`,
  `formula-dates.ts`, `formula-math.ts` and `formula-text.ts` (function
  families). `TODAY()` / `NOW()` inside this
  evaluator refer to the current time. A formula it cannot evaluate completely
  is unsupported and its rule does nothing. A rule applies to all its matching
  cells or to none, in paints, row heights and text search alike:
  `compileRuleFormula` decides once, by an estimate of the work, in the order
  of the rules' priorities and within a total for the sheet. One exception: a
  rule that only a search needs for all cells, too costly for that, still paints
  and the search leaves it out (`paintOnly`). Never let earlier
  paints, the scroll position or elapsed time decide. Evaluation itself has no
  limit, so the estimate (`measure`) has to be an upper bound: when an
  evaluation path gets a new cost, add it there. Scale thresholds are evaluated
  once, when the rules are compiled. What a single cell holds can still make the
  formula unsupported there: a text that depends on a locale, or that INDIRECT
  takes for an area or for a name that the library does not know, a computed
  position of 0, a blank where a date is needed, or a text with a wildcard that
  more than 524,288 cells are searched for; and so can a branch of IF that is not
  taken in all cells. Each sheet is parsed on its own, and lists the areas of
  other sheets that its rules name (`parser/src/formula_sources.rs`); a formula
  that reads anything else there is unsupported. Their cells are read only when
  the rules are evaluated (in Node with the worksheet), once for all worksheets
  that name the sheet (`src/formula-cells.ts`). In the browser neither opening a
  worksheet nor Markdown reads them, nor a text search unless a rule changes
  texts.

## Directory Layout (main entries)

```
packages/xlsx/
├── parser/src/          Rust parser (lib.rs, styles.rs, drawing.rs, shape.rs,
│                        chart.rs, pivot.rs, worksheet_*.rs, …)
├── model/src/           Rust model crate
├── src/
│   ├── index.ts         public API
│   ├── types.ts         1:1 with the Rust output
│   ├── workbook.ts      XlsxWorkbook
│   ├── renderer.ts      Canvas 2D renderer (viewport, cell regions, order of the drawings)
│   ├── render/          its cell, header, picture, shape, chart and slicer painters, the sheet indexes and
│   │                    automatic row heights; never imports renderer.ts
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
