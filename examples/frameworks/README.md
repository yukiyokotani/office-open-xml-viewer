# Framework examples

Portable TypeScript integrations for `@silurus/ooxml`. This directory is an
independent pnpm workspace, so installing the main repository does not install
React, Vue, Svelte, or Solid.

Each framework-specific lifecycle module is self-contained: copy that one file
into an application without changing private package or relative imports. It
creates the viewer for a `format` (`docx`, `xlsx` or `pptx`) from the public
`@silurus/ooxml/{docx,xlsx,pptx}` entry points and loads a `source`, which is a
URL or an `ArrayBuffer`. The demo component passes the format and bytes of a
file the user selects.

Each framework directory is also a standalone project, which lets StackBlitz and
users install only the framework they want. Run an example from this directory:

```sh
pnpm install
pnpm dev:react
```

Replace `react` with `vue`, `svelte`, or `solid`. To move an integration into an
application, copy its framework module and install `@silurus/ooxml`.
