# Contributing

This document describes how the project is maintained and how to contribute.
Report security vulnerabilities privately as described in
[SECURITY.md](SECURITY.md), not in public issues, pull requests or discussions.

## Scope

The library is a **read-only viewer** for Office documents. Editing, saving and
round-tripping are out of scope
([Project scope](README.md#project-scope-read-only-viewing)). Forks that pursue
editing or other goals outside this project's scope are welcome.

## Maintenance

- **Maintainer.** The project has a single maintainer, who makes decisions about
  architecture, scope and which contributions are accepted. External
  contributions are welcome, but there are currently no plans to appoint
  additional maintainers.
- **Outlook.** As of December 2026, the maintainer intends to continue
  maintaining the project over the next one to two years unless something
  unforeseen happens. This is not a guarantee. The primary constraint on
  continued maintenance is the cost of AI coding agents.
- **Support.** Maintenance is carried out on a best-effort basis. No response,
  review, fix or release is guaranteed within a specific timeframe.
- **API stability.** The library is currently pre-1.0, and minor releases may
  introduce breaking changes. The maintainer intends to review the public API in
  early 2027, define its stable surface and consider releasing 1.0. API
  stability and format coverage are separate concerns; a 1.0 release would not
  imply complete format coverage.
- **License.** The library will remain publicly available under the
  [MIT license](LICENSE), even if active maintenance ends. Contributions are
  accepted under the same license.
- **Sponsorship.** Sponsorship, where accepted, is voluntary support for the
  project. It does not entitle sponsors to priority handling, paid support,
  contractual obligations or maintenance guarantees. If maintenance ends,
  sponsorship for its maintenance will also end.
- **Continuity.** There is no formal succession plan. Anyone remains free to
  fork, modify, redistribute and independently maintain the library under the
  terms of the MIT license.

Based on the maintainer's experience, modern AI coding agents are already
capable of making substantial changes to this codebase. The source code, its
comments, the [workflow documents](docs/README.md) and the
[public specimen corpus](tests/corpus/README.md) are intended to make
independent maintenance practical.

The corpus is being expanded to systematically capture as many relevant XML
patterns as possible, allowing third parties to independently verify their
changes and detect regressions. It does not yet cover every behavior.

## Reporting a rendering problem

Open an issue with:

- A sample document, preferably reduced to the smallest reproducible case.
  Issues are public: attach only files you are allowed to publish. If you cannot
  share the original, create a new document that reproduces the problem or
  describe the relevant XML.
- The expected result, preferably a screenshot or PDF from Word, Excel or
  PowerPoint, including the application version and platform.
- The actual result, preferably with a screenshot.
- The library version, browser, operating system and relevant rendering options
  (for example, `mode` and `fonts`).

The goal is reasonable rendering fidelity without broken layouts, not
pixel-perfect reproduction of Office. Some differences arising from unavailable
fonts or web platform limitations are accepted
([core beliefs](docs/design-docs/core-beliefs.md#base-policy)).

## Proposing changes

- For a new feature or a public API change, discuss the proposal in an issue and
  obtain the maintainer's agreement before implementing it.
- For a bug fix, a pull request is welcome directly. Opening an issue or
  expressing interest in working on it does not reserve the work.
- Keep each pull request focused on a single subject. Use draft pull requests
  for work in progress.
- The maintainer may request changes, adapt a contribution, choose a different
  implementation or decline it.

## What a change needs

- **Specification first.** Base implementations on the relevant format
  specifications, including ECMA-376 / ISO/IEC 29500 and the Microsoft Open
  Specifications. Use actual Office behavior as a reference when interpreting or
  validating those specifications. Where the specification and observed behavior
  differ, document the discrepancy and justify the chosen behavior. The
  specification files are not part of the repository.
- **Fix the cause.** Implement the underlying rule for the entire class of
  affected documents rather than special-casing an individual sample. Avoid
  document-specific workarounds, arbitrary constants and other exceptions that
  cannot be justified by specifications or reproducible application behavior.
  Do not fit behavior to a particular font (no font-name branches or per-font
  constants), even to match Office.
- **Regression test.** A bug fix should include a focused regression test that
  fails without the fix ([testing](docs/workflow/testing.md)).
- **Corpus specimen.** When a change addresses a missing or broken OOXML
  feature, add or extend a [specimen](docs/workflow/corpus-specimen.md) using
  self-authored XML, or describe the relevant pattern in the pull request. If
  you cannot verify the result against Office, state that explicitly.
- **No private material.** Do not commit documents or other content that you are
  not authorized to redistribute.
- **Visual changes.** Provide before-and-after comparisons. Do not update VRT
  reference images or loosen thresholds merely to make tests pass. Changes to
  visual baselines require explicit justification and maintainer approval
  ([VRT](docs/workflow/vrt.md)).
- **Documentation.** Update any documentation affected by your change
  ([documentation](docs/workflow/documentation.md)).

See [core beliefs](docs/design-docs/core-beliefs.md) for the project's full
design and implementation principles, and
[Git, PRs and issues](docs/workflow/git-and-prs.md) for branch, commit and merge
conventions.

## Setup and checks

See [Development](README.md#development) for setup instructions. Before
requesting review, run the checks relevant to your change:

```bash
pnpm build:wasm
pnpm typecheck
pnpm test
pnpm lint
```

For Rust changes, also run:

```bash
cargo fmt --all --check
cargo clippy --workspace --all-targets -- -D warnings
cargo test --workspace
```

If any relevant checks cannot be run, explain which checks were omitted and why
in the pull request.

## AI coding agents

This codebase is implemented by AI coding agents. Contributions made with AI
coding agents are welcome, but contributors remain responsible for the
correctness, quality and licensing of everything they submit.

Coding agents should start by reading [AGENTS.md](AGENTS.md) and follow the
repository's development and verification workflows.

Agent-authored commits should include the appropriate `Co-Authored-By:` trailer,
following the repository's commit conventions.
