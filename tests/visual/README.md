# Visual regression harness

`AGENTS.md` ("Visual Regression Tests") states the rules: the oracle is the
previous renderer, the baseline is bound to a checkout, and every difference
must be adjudicated. This file holds the procedures that go with them.

## Threat model

The harness and its baseline command run on macOS and Linux hosts, as CI
does; on Windows they refuse to start.

The self-VRT bindings protect against stale or mismatched files and operator
mistakes: the wrong checkout, a forgotten specimen copy, leftover images,
gitignored files, symlinked generated directories, and non-regular files such
as named pipes. They do not defend against a local process that deliberately
replaces files while a run is in progress; concurrent races are out of scope.

The comment at the top of `private-corpus.mjs` states what a passing
comparison establishes. In short:

- **Same input.** A fixture never loads a corpus input by file name. The specs
  hand it a harness URL (`/__selfvrt/<corpus>/<index>.<ext>`), and the harness
  answers that request itself: one checked read, required to have the SHA-256
  in the corpus manifest, whose bytes are the ones sent. Each document's
  manifest records that digest beside its image digests, and the comparison
  requires it to equal the candidate's.
- **Previous renderer.** Baseline images are read only from a Git checkout
  root at `VRT_BASELINE_REVISION` that is not the candidate and differs from
  the revision only by what the two `VRT_ALLOW_*` flags admit.
- **Same images.** A baseline document holds exactly the items its manifest
  lists, each with its recorded SHA-256, reached without a symlink.

When the renderer fails on a document, the failure is recorded as the
previous renderer's output for that document. The snapshot writes
`error.json` beside the document's images: the index of the page, sheet or
slide being rendered and the renderer's message, trimmed of surrounding
whitespace. The document manifest lists it with its SHA-256, under the same
rules as an image: a missing, changed, unlisted or symlinked record fails the
run. The items rendered before the failure are captured and compared as usual.
The comparison passes when the candidate fails at the same item with the same
message, after the same reported item count and the same captured items. A changed message, a failure at another item, a failure where the
baseline rendered and a render where the baseline failed are reported as
differences, with both outcomes, to be adjudicated like any other.

Inputs are bound by content, so it does not matter whether Git tracks, ignores
or reports a file: a missing, renamed or different input changes the input
list or a digest and fails the comparison.

The harness writes manifests and images only below its own checkout and never
through a symlink. It removes only earlier item images of the document it is
rendering. Images of documents the run does not render (a removed or renamed
input, a fast-tier input that no longer has a selected item) are not removed,
and a symlinked entry in an output tree is not followed: a
snapshot (baseline tree) or a comparison (candidate screenshots) that finds
them fails and names the directories for the operator to delete.

## Harness bootstrap exceptions

When a harness change is bootstrapped against an older baseline
(`VRT_ALLOW_HARNESS_CHANGES=1`, with the allowlist in `private-corpus.mjs`),
two more things are allowed:

- In `pnpm-lock.yaml`, the harness skips complete `@fontsource/*` entries
  for the three format importers, packages and snapshots. All other
  nonblank lines must match in order.
- The inputs under `packages/<fmt>/public/corpus/`. Git ignores them before
  the corpus is tracked, so the bootstrap may copy them in. The manifests
  bind them by SHA-256 like every other input.

## Added or changed public specimens

A specimen that the PR under test adds or rewrites has no image from the
previous renderer. The baseline worktree therefore gets the candidate's
specimen files, so both renderers draw identical bytes, and
`VRT_ALLOW_CORPUS_INPUT_CHANGES=1` is set for both the snapshot and the
comparison run. One command makes that worktree:

```bash
node tests/visual/baseline-worktree.mjs /tmp/ooxml-vrt-baseline "$base"
```

The command (built-ins only, run from the root of the candidate checkout)
runs `git worktree add --detach` for a path that must not exist yet, then
writes into the new tree the tracked specimens that the candidate's working
tree adds or modifies relative to `$base`. It overwrites nothing an operator
made: it never writes into an existing directory. When the candidate deletes
or renames a specimen it stops before creating the worktree, because the two
sides would render different input sets, which the self-VRT cannot compare.

The flag admits only a `.docx`/`.xlsx`/`.pptx` present directly in its own
package's corpus folder. Any other file, a specimen deleted from the baseline
and any renderer change still fail. The copies need no check of their own:
the manifests bind every input by SHA-256 (threat model above), so a
forgotten, renamed or stale copy fails the comparison. When the baseline
revision's harness differs from this one (always when its `private-corpus.mjs`
has no `routeSelfVrtInput`: it would write manifests without the `input`
record), also copy every VRT harness file that differs (the allowlist `VRT_HARNESS_PATHS`
in `tests/visual/private-corpus.mjs`: the package manifests, Playwright configs,
fixtures and specs, the harness modules and `pnpm-lock.yaml`), then run
`pnpm install` and set `VRT_ALLOW_HARNESS_CHANGES=1` for both runs (harness
bootstrap above).

## Fast private tier (PPTX/XLSX)

The fast tier renders the first slide or sheet of every file, so every file
is opened, plus the slides and sheets that a greedy cover of structural XML
features still needs. The features are element nesting, attributes,
enum-like values, relationship types and media types, including parts reached
through relationships (`corpus-features.mjs`).

Generate the gitignored selection manifests, then use the same baseline
binding as the full run:

```bash
pnpm vrt:private:fast:select
# baseline worktree
VRT_BASELINE_REVISION=$base VRT_PORT=5190 pnpm vrt:private:fast:snapshot
# candidate
VRT_BASELINE_REVISION=$base VRT_BASELINE_CHECKOUT=/tmp/ooxml-vrt-baseline VRT_PORT=5191 pnpm vrt:private:fast
```

Both worktrees need the same selection manifest. It lives in the gitignored
private corpus, so copy it across.

The run fails closed in these cases:
- the selection manifest is missing;
- a corpus file was added, removed or changed;
- the baseline was captured under a different selection.

Fast-tier baselines are stored separately from full-tier ones. Structural
features do not capture geometry-dependent behaviour such as text wrapping,
autofit, pagination or value formatting, so the full `vrt:private` runs after
each batch merge and at release ([VRT tiers](../../docs/workflow/vrt.md#vrt-tiers)).
DOCX has no fast tier yet.
