# Graph Report - .  (2026-07-20)

## Corpus Check
- Corpus is ~20,056 words - fits in a single context window. You may not need a graph.

## Summary
- 367 nodes · 501 edges · 25 communities (22 shown, 3 thin omitted)
- Extraction: 98% EXTRACTED · 2% INFERRED · 0% AMBIGUOUS · INFERRED: 8 edges (avg confidence: 0.75)
- Token cost: 0 input · 203,456 output

## Community Hubs (Navigation)
- Pagination Engine
- Frontend Test/UI Deps
- Docx Editor Design Decisions
- Docx Export & Page Fields
- Docx Import Parsing
- Docx Dependency Package Config
- TypeScript Config (editor)
- Demo App Package Config
- TypeScript Config (demo)
- Test Tooling Dependencies
- Demo App UI Dependencies
- Workspace Root Config
- Demo App Entry Points
- PWA Manifest
- Toolbar Component
- Zoom Control
- CRA Favicon Assets (512)
- CRA Favicon Assets (192)
- CRA Default Logo SVG

## God Nodes (most connected - your core abstractions)
1. `compilerOptions` - 17 edges
2. `compilerOptions` - 16 edges
3. `modelToDocx()` - 13 edges
4. `bufferToModel()` - 13 edges
5. `partToHtml()` - 12 edges
6. `jszip` - 9 edges
7. `DocumentModel` - 9 edges
8. `injectPageFields()` - 8 edges
9. `DocxEditorHandle` - 8 edges
10. `scripts` - 6 edges

## Surprising Connections (you probably didn't know these)
- `DocxEditor is uncontrolled: document/documentBuffer are initial values only` --rationale_for--> `DocxEditor`  [EXTRACTED]
  CLAUDE.md → packages/docx-editor/src/DocxEditor.tsx
- `CRA/webpack5 does not polyfill Node globals; Buffer polyfill installed at call time` --rationale_for--> `ensureBufferGlobal()`  [EXTRACTED]
  packages/docx-editor/README.md → packages/docx-editor/src/docx/generate.ts
- `injectPageFields()` --references--> `RUN_PATTERN (matches one <r>...</r> at a time)`  [EXTRACTED]
  packages/docx-editor/src/docx/pageFields.ts → packages/docx-editor/README.md
- `Run-by-run token injection to avoid regex spanning neighboring runs (corrupted .docx regression)` --rationale_for--> `injectPageFields()`  [EXTRACTED]
  packages/docx-editor/README.md → packages/docx-editor/src/docx/pageFields.ts
- `Image resize (selection frame + drag handles)` --conceptually_related_to--> `emuToPx()`  [EXTRACTED]
  packages/docx-editor/README.md → packages/docx-editor/src/docx/units.ts

## Import Cycles
- None detected.

## Hyperedges (group relationships)
- **CLAUDE.md 'Hard constraints' deliberate design decisions** — rationale_execcommand_scratch_build, rationale_mui_styling_only, rationale_permissive_license_only, rationale_contiguous_token_insertion, rationale_functional_ruler [EXTRACTED 1.00]
- **Word page-field insertion/export/preview flow** — packages_docx_editor_src_docx_pagefields, packages_docx_editor_src_docx_pagefields_injectpagefields, packages_docx_editor_src_toolbar_oninsertpagefield, packages_docx_editor_src_docxeditor_handleinsertpagefield, packages_docx_editor_src_docxeditor_withpagepreview [INFERRED 0.85]
- **Image selection/resize/export round-trip flow** — packages_docx_editor_src_docxeditor_handlecolumnclick, packages_docx_editor_src_docxeditor_updateframe, packages_docx_editor_src_docxeditor_startresize, packages_docx_editor_src_docxeditor_handlecontentchanged, packages_docx_editor_src_docx_units_emutopx [INFERRED 0.85]

## Communities (25 total, 3 thin omitted)

### Community 0 - "Pagination Engine"
Cohesion: 0.08
Nodes (30): BlockBox, computePageLayout(), createSpacerElement(), PageLayout, PageSpacer, PaginationMetrics, METRICS, cmToTwips() (+22 more)

### Community 1 - "Frontend Test/UI Deps"
Cohesion: 0.06
Nodes (38): jsdom, devDependencies, @emotion/react, @emotion/styled, jsdom, @mui/icons-material, @mui/material, react (+30 more)

### Community 2 - "Docx Editor Design Decisions"
Cohesion: 0.07
Nodes (28): A4 page size (794x1123px / 11906x16838 twips), buffer (feross/buffer, MIT, Node Buffer polyfill), Create React App demo harness, docxtemplater {{variable}} substitution, Word-style focused-region indicator (dashed outline + Chip + dimming), Image resize (selection frame + drag handles), JSZip (MIT, docx repackaging), LibreOffice to PDF export pipeline (+20 more)

### Community 3 - "Docx Export & Page Fields"
Cohesion: 0.10
Nodes (29): Word native page fields ([[PAGINA]]/[[TOTAL_PAGINAS]] -> PAGE/NUMPAGES), DEFAULT_MARGINS, ensureBufferGlobal(), findMatchingCloseIndex(), GenerateOptions, modelToDocx(), toArrayBuffer(), wrapBody() (+21 more)

### Community 4 - "Docx Import Parsing"
Cohesion: 0.15
Nodes (25): jszip, jszip, ALIGNMENT_STYLE_MAP_LINES, ALIGNMENT_TO_CSS, applyImageSizeMarkers(), bufferToModel(), decodeTarget(), directFormattingStyleMap() (+17 more)

### Community 5 - "Docx Dependency Package Config"
Cohesion: 0.08
Nodes (24): buffer, mammoth, dependencies, buffer, mammoth, @turbodocx/html-to-docx, description, exports (+16 more)

### Community 6 - "TypeScript Config (editor)"
Cohesion: 0.08
Nodes (24): compilerOptions, allowSyntheticDefaultImports, declaration, esModuleInterop, forceConsistentCasingInFileNames, isolatedModules, jsx, lib (+16 more)

### Community 7 - "Demo App Package Config"
Cohesion: 0.09
Nodes (21): browserslist, development, production, eslintConfig, extends, name, private, scripts (+13 more)

### Community 8 - "TypeScript Config (demo)"
Cohesion: 0.09
Nodes (21): compilerOptions, allowJs, allowSyntheticDefaultImports, esModuleInterop, forceConsistentCasingInFileNames, isolatedModules, jsx, lib (+13 more)

### Community 9 - "Test Tooling Dependencies"
Cohesion: 0.10
Nodes (21): devDependencies, playwright, @testing-library/dom, @testing-library/jest-dom, @testing-library/react, @testing-library/user-event, @types/jest, @types/node (+13 more)

### Community 10 - "Demo App UI Dependencies"
Cohesion: 0.11
Nodes (19): dependencies, @emotion/react, @emotion/styled, mgcode-docx-editor, @mui/icons-material, @mui/material, react, react-dom (+11 more)

### Community 11 - "Workspace Root Config"
Cohesion: 0.15
Nodes (12): name, private, scripts, build:demo, build:lib, dev, test:lib, typecheck:lib (+4 more)

### Community 12 - "Demo App Entry Points"
Cohesion: 0.27
Nodes (6): App(), base64ToArrayBuffer(), DocxEditorDemo(), initialModel, root, reportWebVitals()

### Community 13 - "PWA Manifest"
Cohesion: 0.25
Nodes (7): background_color, display, icons, name, short_name, start_url, theme_color

### Community 14 - "Toolbar Component"
Cohesion: 0.33
Nodes (6): handleInsertPageField(), BLOCK_FORMATS, FONT_FAMILIES, onInsertPageField prop, Toolbar(), ToolbarProps

### Community 15 - "Zoom Control"
Cohesion: 0.67
Nodes (3): ZOOM_LEVELS, ZoomControl(), ZoomControlProps

## Ambiguous Edges - Review These
- `.serena/project.yml` → `WYSIWYG .docx template editor`  [AMBIGUOUS]
  .serena/project.yml · relation: conceptually_related_to

## Knowledge Gaps
- **150 isolated node(s):** `name`, `version`, `private`, `@emotion/react`, `@emotion/styled` (+145 more)
  These have ≤1 connection - possible missing edges or undocumented components.
- **3 thin communities (<3 nodes) omitted from report** — run `graphify query` to explore isolated nodes.

## Suggested Questions
_Questions this graph is uniquely positioned to answer:_

- **What is the exact relationship between `.serena/project.yml` and `WYSIWYG .docx template editor`?**
  _Edge tagged AMBIGUOUS (relation: conceptually_related_to) - confidence is low._
- **Why does `dependencies` connect `Docx Dependency Package Config` to `Docx Import Parsing`?**
  _High betweenness centrality (0.143) - this node is a cross-community bridge._
- **Why does `jszip` connect `Docx Import Parsing` to `Docx Export & Page Fields`, `Docx Dependency Package Config`?**
  _High betweenness centrality (0.135) - this node is a cross-community bridge._
- **Why does `devDependencies` connect `Frontend Test/UI Deps` to `Docx Dependency Package Config`?**
  _High betweenness centrality (0.080) - this node is a cross-community bridge._
- **What connects `name`, `version`, `private` to the rest of the system?**
  _150 weakly-connected nodes found - possible documentation gaps or missing edges._
- **Should `Pagination Engine` be split into smaller, more focused modules?**
  _Cohesion score 0.07665505226480836 - nodes in this community are weakly interconnected._
- **Should `Frontend Test/UI Deps` be split into smaller, more focused modules?**
  _Cohesion score 0.059743954480796585 - nodes in this community are weakly interconnected._