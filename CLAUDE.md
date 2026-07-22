# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## Repo layout

This is an **npm workspaces monorepo** with two members:

- `packages/docx-editor/` — the publishable library (`mgcode-docx-editor` on npm). All editor source lives here. Built with `tsup` (CJS+ESM+`.d.ts`), tested with `vitest`.
- `apps/demo/` — a Create React App demo harness that consumes `packages/docx-editor` as a workspace dependency (`import { DocxEditor } from 'mgcode-docx-editor'`). `src/DocxEditorDemo.tsx` is the reference usage example; `src/App.tsx` just renders it.

Root `package.json` is workspace-root only (no app code, no direct dependencies) — see its `scripts` for cross-package commands (`build:lib`, `test:lib`, `typecheck:lib`, `dev`, `build:demo`).

## Commands

Run from the repo root unless noted. `.npmrc` sets `legacy-peer-deps=true` (needed because `apps/demo` uses react-scripts 5, which has peer conflicts with React 19) — plain `npm install` respects it.

```bash
npm install                # installs all workspaces
npm run dev                 # demo app dev server at http://localhost:3000 (react-scripts start)
npm run build:demo          # production build of the demo app
npm run build:lib           # builds the library (tsup) to packages/docx-editor/dist
npm run test:lib            # vitest run, packages/docx-editor
npm run typecheck:lib       # tsc --noEmit, packages/docx-editor
```

Inside `packages/docx-editor/`: `npm run build`, `npm run test`, `npm run test:watch`, `npm run typecheck`.

Tests live next to the code in `__tests__/` folders and run under jsdom (Vitest). **jsdom does not implement `document.execCommand`**, so toolbar formatting and ruler dragging cannot be unit-tested — they are validated in a real browser (Playwright, ad hoc — no committed Playwright suite yet). Don't try to mock `execCommand` to test formatting behavior.

## What this project is

A WYSIWYG **.docx template editor** for a proprietary (hospital) app, published as a standalone npm package (`mgcode-docx-editor`, MIT-licensed — the package itself is generic and contains no hospital-specific logic; that lives only in the demo app). Users author documents with fixed header/footer and a body containing `{{variable}}` placeholders; the exported `.docx` feeds a LibreOffice → PDF pipeline where docxtemplater substitutes the variables.

Everything lives in `packages/docx-editor/src/` (see `packages/docx-editor/README.md` for full API, props, and known limitations — keep that file updated when changing the component; it's also what npm renders on the package's registry page). `apps/demo/src/DocxEditorDemo.tsx` is the demo harness rendered by `App.tsx`.

## Hard constraints (deliberate decisions — do not "fix")

- The editor is built **from scratch**: three `contentEditable` regions (header/body/footer) driven by `document.execCommand`. Rich-text frameworks (Tiptap, Slate, Lexical, etc.) are **prohibited**. `execCommand` being deprecated is a known, accepted trade-off.
- Material UI is used **for styling/chrome only** (toolbar, ruler, zoom), not for editing logic. `react`, `react-dom`, `@mui/material`, `@mui/icons-material`, `@emotion/react`, `@emotion/styled` are `peerDependencies` of the library — consumers supply them, they are not bundled.
- Any dependency touching `.docx` read/write must have a **permissive license** (MIT/BSD/Apache) — downstream consumers may be closed-source commercial apps. Current: `@turbodocx/html-to-docx` (MIT) for export, `mammoth` (BSD-2) for import. No copyleft (the SuperDoc reference design is AGPL and was explicitly rejected). These are bundled `dependencies` of the library (implementation detail, not peer).
- `{{variable}}` tokens must be inserted as **contiguous literal text** via the Range API (never `execCommand`), so Word doesn't split the token across runs and docxtemplater/LibreOffice can substitute it. `packages/docx-editor/src/docx/__tests__/generate.test.ts` has a dedicated contiguity test — keep it passing.
- The ruler is **functional**, not decorative: dragging page margins maps to the section's `w:pgMar`, and paragraph indent markers map to paragraph indents.

## Architecture (`packages/docx-editor/src/`)

- `index.ts` — public barrel: exports `DocxEditor` and all types from `types.ts`. This is the package's entire public surface — anything not re-exported here is a private implementation detail.
- `DocxEditor.tsx` — orchestrator: regions, focus tracking, zoom, margin/indent state; exposes an imperative handle (`save(): Promise<ArrayBuffer>`, `getModel()`) via `ref`.
- `editorCommands.ts` — all `execCommand` wrappers and Range-API text insertion; DOM-level logic goes here, not in components.
- `docx/generate.ts` — HTML regions → `.docx` (header/footer as real Word parts, ruler margins as `w:pgMar`).
- `docx/importDocx.ts` — `.docx` → model via mammoth for the body; header/footer (including embedded images) are recovered separately by repackaging the header/footer OOXML part as a synthetic `document.xml` (via JSZip) and feeding that back through mammoth, so they round-trip through the same `<img src="data:...">` handling as the body. Best-effort for third-party files with a single default header/footer per section — no first-page/even-page or multi-section support.
- `docx/units.ts` — px ↔ twips conversions (page renders at 816 px = US Letter at 100% zoom).
- Component is **uncontrolled**: `document`/`documentBuffer` props are initial values; only a new `documentBuffer` triggers re-import.

## Publishing

`packages/docx-editor` publishes as `mgcode-docx-editor` (unscoped, public npm, MIT). `prepublishOnly` runs the `tsup` build. Before actually running `npm publish`, sanity-check the tarball with `npm pack --dry-run` from within `packages/docx-editor/` — it should contain only `dist/`, `package.json`, `README.md`, `LICENSE`.

## graphify

This project has a knowledge graph at graphify-out/ with god nodes, community structure, and cross-file relationships.

Rules:
- For codebase questions, first run `graphify query "<question>"` when graphify-out/graph.json exists. Use `graphify path "<A>" "<B>"` for relationships and `graphify explain "<concept>"` for focused concepts. These return a scoped subgraph, usually much smaller than GRAPH_REPORT.md or raw grep output.
- If graphify-out/wiki/index.md exists, use it for broad navigation instead of raw source browsing.
- Read graphify-out/GRAPH_REPORT.md only for broad architecture review or when query/path/explain do not surface enough context.
- After modifying code, run `graphify update .` to keep the graph current (AST-only, no API cost).
