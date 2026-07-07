# docx-builder

Monorepo (npm workspaces) for `mgcode-docx-editor`, a WYSIWYG `.docx` template editor for React, plus a demo app.

## Packages

- [`packages/docx-editor`](packages/docx-editor/README.md) — the published library (`mgcode-docx-editor` on npm). Full API/architecture docs live in its own README.
- `apps/demo` — a Create React App harness that consumes `packages/docx-editor` as a workspace dependency, for local development and manual testing.

## Getting started

```bash
npm install                # installs all workspaces
npm run dev                 # demo app dev server at http://localhost:3000
npm run build:lib           # build the library
npm run test:lib            # run the library's test suite
```

See [`CLAUDE.md`](CLAUDE.md) for the full command reference and architecture notes.
