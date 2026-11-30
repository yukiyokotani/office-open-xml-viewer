# Visual regression tests

## Rules

VRT runs locally. The release run needs the private samples, which are not
redistributable.

- The regression oracle is the previous renderer's output. Never use
  Word/Excel/PowerPoint or PDF images as the oracle; keep Office-reference
  fidelity evaluation as a separate run.
- The baseline is the previous renderer the change will land on; see
  [Choosing the baseline](#choosing-the-baseline) for unmerged work, backports,
  stacked PRs and releases.
- A missing or mismatched baseline fails the run; it is not a pass.
- Every exact difference is a regression candidate, even when every changed
  document carries the feature being implemented. Adjudicate each changed
  page, sheet, or slide against an Office-produced reference, or get the
  user's explicit decision; report anything else as unadjudicated. Never
  approve a group of differences because the files share a feature.
- Never update the reference images under
  `packages/*/tests/visual/references/` unless the user explicitly asks. The
  `scores.json` files beside them follow the recording rule below. Never loosen `RATCHET_DROP_PCT` or `FAIL_ABOVE_PCT` to
  make a run pass. Run `pnpm vrt:fidelity` with every renderer change, and
  record `scores.json` only from committed renderer code.

## Corpora

There are three self-VRT corpora per package. Each renders every file
completely and compares exact decoded pixels with the previous renderer's
images:

- **public**: the specimen corpus built from `tests/corpus/` into
  `packages/<fmt>/public/corpus/` (tracked; see
  [corpus specimens](corpus-specimen.md)). Part of `pnpm vrt:snapshot` and
  `pnpm vrt`.
- **demo**: every file under `packages/<fmt>/public/demo/` (tracked). Captured
  by `pnpm vrt:snapshot` and checked by `pnpm vrt`.
- **private**: every file directly in `packages/<fmt>/public/private/<fmt>/`
  (gitignored). Subdirectories are not read: a control that should take part
  in the self-VRT is placed at the top level of that directory. Captured by `pnpm vrt:private:snapshot` and checked by
  `pnpm vrt:private`.

`pnpm vrt` also runs the package's other visual specs (worker parity, overlays,
acceptance checks). Specs that need a private sample load it from
`public/private/<fmt>/` and skip when it is absent.

## Choosing the baseline

- Work that is not merged yet: the head of the PR's base branch. That is the
  latest `origin/main`, or the release branch (`origin/v0.x`) for a backport.
  Record its full SHA. Differences between the last release and `main` were
  adjudicated when `main` moved, so they are not this work's concern.
- Stacked PRs: compare adjacent heads (main → PR1, PR1 → PR2), so every diff
  maps to exactly one PR.
- A release: the previous release tag (see [release](release.md)).
- Use another baseline only when the user asks for it.

## Baseline and candidate runs

Baselines are produced from a clean, detached worktree at the baseline
revision. Snapshot mode rejects a dirty tracked checkout and writes a manifest
binding the baseline to `VRT_BASELINE_REVISION`, the SHA-256 of each input,
the exact page/sheet/slide set and the browser locale every package
Playwright config pins (`VRT_LOCALE`, default `en-US`; number separators and
built-in date formats follow it). The candidate run verifies that manifest and
reads the images from the baseline worktree named by `VRT_BASELINE_CHECKOUT`.
A manifest without the locale, written by a harness that predates the field,
is rejected: its capture locale is unknown. Regenerate that baseline through
the [harness bootstrap](#harness-bootstrap).
Use distinct ports so a candidate server can never satisfy the baseline run.

The default commands include the public specimen corpus, so the baseline
worktree is made by one command that also writes into it the specimens the
candidate adds or rewrites ([tests/visual/README.md](../../tests/visual/README.md),
"Added or changed public specimens"). The manifests bind every input by
SHA-256, so the comparison fails if a copy is missing or differs. Start in the
root of the candidate worktree; the exported flags apply to the snapshot and
to the comparison.

The harness deletes nothing but earlier images of the document it is
rendering. When an output tree (the baseline images in the baseline worktree,
the screenshots in the candidate) still holds images of a document that is no
longer in the corpus, the run fails and names the directories to delete.

```bash
set -e   # stop at the first failing step, e.g. a refused baseline worktree
candidate=$PWD
git fetch origin main
base=$(git rev-parse origin/main)   # the base branch's current head (origin/v0.x for a backport), not a merge-base
# A new detached worktree at $base with the added or rewritten specimens; the path must not exist.
node tests/visual/baseline-worktree.mjs /tmp/ooxml-vrt-baseline "$base"
# Only if that command reports at least one copied specimen:
export VRT_ALLOW_CORPUS_INPUT_CHANGES=1
# Only when the harness at $base differs from the candidate's (Harness
# bootstrap below), after copying the harness files into the baseline worktree:
# export VRT_ALLOW_HARNESS_CHANGES=1
cd /tmp/ooxml-vrt-baseline
pnpm install --frozen-lockfile && pnpm build:wasm
# The private corpus is git-ignored, so a new worktree has none: copy the same
# files into each packages/<fmt>/public/private/<fmt>/ here and in the candidate.
VRT_BASELINE_REVISION=$base VRT_PORT=5190 pnpm vrt:snapshot
VRT_BASELINE_REVISION=$base VRT_PORT=5190 pnpm vrt:private:snapshot

cd "$candidate"
pnpm build:wasm
VRT_BASELINE_REVISION=$base VRT_BASELINE_CHECKOUT=/tmp/ooxml-vrt-baseline VRT_PORT=5191 pnpm vrt
VRT_BASELINE_REVISION=$base VRT_BASELINE_CHECKOUT=/tmp/ooxml-vrt-baseline VRT_PORT=5191 pnpm vrt:private
```

The root scripts run every package without stopping at the first failing one,
and still exit non-zero if any package failed. Filter a single package with
`pnpm --filter @silurus/ooxml-<fmt> vrt` (and the matching snapshot script).

Remove the baseline worktree when done.

### What the harness enforces

A comparison run requires `VRT_BASELINE_CHECKOUT` and fails closed unless it
names the root of a Git checkout whose HEAD is exactly `VRT_BASELINE_REVISION`
and whose renderer is unmodified: no tracked change, and no untracked file
outside dependencies and the private corpus. The checkout is re-verified
before every item is read, so a baseline that changes mid-run fails. Snapshot
manifests record the checkout's real path, each input's SHA-256 and each image's SHA-256; the
comparison requires all three to match, and rejects a symlink on the path of any
baseline file it opens, so copied, replaced or redirected images are never accepted. The
fixtures receive every input from the harness itself, which serves only bytes
that have the recorded SHA-256 ([`tests/visual/README.md`](../../tests/visual/README.md), "Threat model"). The
harness runs Git with every `GIT_*` variable removed. A missing or mismatched
baseline fails the run; it is not a successful regression check.

## Scoping a PR's VRT

Run the VRT once per PR, after the adversarial review has passed: every review
fix would invalidate an earlier run.

- Scope it to the formats and files the change can affect: the files named in
  the diff or the findings, the files that exercise the changed code path
  (grep the corpus for the feature), and pages that differed before. For a
  change in `packages/core`, scope it to the samples that exercise that module.
- A PR's VRT runs on the public specimen corpus and the demo files
  (`pnpm vrt`); it needs no private files. The private corpus is not part of
  routine VRT.
- The private corpus runs once per release, in full (`vrt:private`), against
  the previous tag. A difference it shows that no public specimen showed is
  turned into a new specimen ("Patterns from issue work" in
  [corpus specimens](corpus-specimen.md)), so the next routine run sees it.
- The fast private tier for PPTX/XLSX
  ([`tests/visual/README.md`](../../tests/visual/README.md)) renders only a
  structural-feature cover of the private corpus and cannot see wrapping,
  autofit or pagination. It is optional, for a quick check while the private
  files are at hand; it replaces neither run above.
- If the PR's base branch moves after the VRT and touches the PR's files,
  merge the base branch and rerun only the VRT, not the review. The base is
  `main`, or the release branch for a backport; never merge `main` into a
  backport. Merges that touch none of the PR's
  rendering area keep a format-scoped VRT valid.

## Adjudicating differences

Enumerate every changed page, sheet or slide. For each one, compare the
candidate and the previous renderer with the Office-produced PDF, and classify
it as closer to Office, farther, or equal. A difference no Office reference or
user decision covers is reported as unadjudicated, never as a pass.

## Harness bootstrap

The baseline must be captured by the same harness that compares it. Its
manifests record the SHA-256 of each input as the harness served it to the
fixture; an older harness writes no such `input` record, and the comparison
then fails with a message that names this step. So bootstrap whenever the
baseline revision's harness differs from the candidate's, and in particular
when its `tests/visual/private-corpus.mjs` has no `routeSelfVrtInput`.

For the one-time bootstrap, copy only the allowlisted VRT harness files listed in
`tests/visual/private-corpus.mjs` (with `tests/visual/checked-read.mjs`) into the baseline worktree and set
`VRT_ALLOW_HARNESS_CHANGES=1` for both the snapshot and the comparison run.
Renderer and parser changes remain forbidden. A baseline revision older than
the manifest's `locale` field needs this bootstrap: the copied harness and
package Playwright configs pin and record the capture locale.

## Fidelity scores

`pnpm vrt:fidelity` compares each tracked demo file with its committed images
under `packages/<fmt>/tests/visual/references/demo/` and applies the fidelity
ratchet: a page, sheet or slide fails when its match-% drops more than
`RATCHET_DROP_PCT` below the score recorded in `scores.json` beside the images.
The demo references are adopted renderer outputs, not Office exports, so the
ratchet detects drift from the adopted generation. Office PDFs remain the
reference for judging fidelity, under the base policy in the [core beliefs](../design-docs/core-beliefs.md): exact
match is not the goal, and differences that leave the layout unbroken are
accepted.

Run `pnpm vrt:fidelity` alongside the self-VRT for every renderer change, so
`main` always passes its own ratchet. Record scores only from a clean checkout
of committed renderer code: the latest `origin/main` to resynchronize, or the
head of a renderer PR whose score drop has been adjudicated against the Office
PDF (recorded in that same PR). Never record from uncommitted work:

```bash
UPDATE_SCORES=1 pnpm vrt:fidelity
```

This rewrites only `scores.json`, never the reference images. Commit the
re-recorded scores as their own change that names the source revision.

Only when the user explicitly asks:

```bash
UPDATE_REFS=1 pnpm vrt:fidelity
```

## Running alongside other sessions

- Rebuild WASM in the worktree under test before the run; stale
  `packages/*/src/wasm/` output can both hide and fabricate differences.
- Do not run a production build in a worktree while a VRT script is
  rebuilding its WASM; they race on `src/wasm/*`.
- Other sessions run the same commands. Stop only your own VRT, Playwright or
  Vite processes, selected by working directory (`lsof -a -p <pid> -d cwd`),
  never by a generic `pkill -f` pattern.
- VRT screenshots and diffs stay local.
