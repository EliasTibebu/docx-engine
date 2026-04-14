# eGP DOCX Engine — agent guide

This file orients developers and coding agents working on **egp-docx-engine**: a narrow, procurement-focused DOCX templating engine for Word `.docx` files.

For end-user documentation and template examples, see [README.md](README.md).

## Purpose

The engine fills Word templates from a JSON-like **render context**:

- **Scalar replacement** in text: `{{sys.submissionDeadline}}`, `{{pe.BDS_10_2}}`
- **Inline condition** (single text node): `{{#if sys.bidSecurityRequired}}…{{/if}}`
- **Inline loop** (single text node): `{{#each lots}}Lot {{number}} - {{title}}{{/each}}`
- **Content controls**: replace body by Word **Tag** (e.g. tag `pe.BDS_10_2` → `context.pe.BDS_10_2`)
- **Whole-document insertion**: `{{insertDoc.technicalSpec}}` via `w:altChunk` (see limitations below)

## Naming conventions (tender module)

| Pattern | Use |
|--------|-----|
| `sys.*` | System-controlled values |
| `pe.*` | Procuring-entity tender-specific values |
| Content controls | Large editable clause blocks (BDS/SCC-style paragraphs) |
| Plain `{{…}}` | Short scalar values |
| `insertDoc.*` | Annexes, technical specs, schedules, external clause documents |

## Critical limitations

1. **Run-splitting** — WordprocessingML stores text in runs (`w:r`) and text nodes (`w:t`). A visible placeholder may be split across multiple XML nodes. The MVP does **not** fully merge runs. **Author templates** so each placeholder sits in **one plain text run**, or use **content controls** for risky blocks.
2. **`insertDoc.*`** — Works best when the placeholder is the **only visible text in a paragraph**; the engine replaces that paragraph with `w:altChunk` pointing at the inserted `.docx`.

## Code map

| File | Role |
|------|------|
| [src/docx-template-engine.ts](src/docx-template-engine.ts) | `DocxTemplateEngine`: `render()`, `validate()`; processes main document + headers/footers |
| [src/template-helpers.ts](src/template-helpers.ts) | Token collection, path lookup, `renderTemplateString` |
| [src/types.ts](src/types.ts) | `RenderContext`, `RenderOptions`, `ValidationResult` |
| [src/xml-utils.ts](src/xml-utils.ts) | XML parse/build helpers |
| [src/example.ts](src/example.ts) | Example `render` + `validate` with sample context |

## Public API

### `DocxTemplateEngine`

- **`render(templateBuffer: Buffer, context: RenderContext, options?: RenderOptions): Promise<Buffer>`**  
  Returns a new `.docx` as a buffer.

- **`validate(templateBuffer: Buffer, context?: RenderContext, options?: RenderOptions): Promise<ValidationResult>`**  
  Returns:
  - `placeholders` — scalar tokens found in text
  - `unresolved` — tokens with no value in `context` (only when `context` is passed)
  - `contentControls` — content-control tags discovered
  - `insertDocs` — `insertDoc.*` keys found

### Types ([src/types.ts](src/types.ts))

- **`RenderContext`** — `sys`, `pe`, and arbitrary top-level keys (e.g. `lots` for `#each`).
- **`RenderOptions`**
  - `failOnMissing?: boolean`
  - `removeUnresolvedTokens?: boolean`
  - `insertDocs?: Record<string, Buffer | string>` — path or buffer for each `insertDoc` key

## Future work (from README)

Not implemented in the current MVP; treat as roadmap:

1. Paragraph-level block renderer for multi-paragraph `#if` / `#each`
2. Run-merging logic to handle split placeholders
3. Native XML merge mode as an alternative to `altChunk`
4. Table-row cloning for BOQ / lots
5. Placeholder report per clause code
6. Conflict checker between rendered document and system fields
7. Document protection / locked-section workflow

## How to run locally (before integrating into a real project)

1. **Install dependencies** (from repo root):

   ```bash
   pnpm install
   ```

2. **Build** (TypeScript → `dist/`):

   ```bash
   pnpm build
   ```

3. **Run the example** (after build):

   ```bash
   pnpm example
   ```

   Or manually: `node dist/example.js`  
   Requires a **current Node.js** version with ESM support (project uses `"type": "module"` and `NodeNext` resolution).

4. **Template files** — [src/example.ts](src/example.ts) reads:

   - `templates/tender-template.docx`
   - `templates/technical-specification.docx` (for `insertDocs.technicalSpec`)

   This repository does **not** ship sample `.docx` files. Create those paths (or change the paths in `example.ts`) or the example will fail at file read.

5. **Integration checklist** (production use):

   - Consume the built output (`dist/`) or add this package via path/git dependency; import `DocxTemplateEngine` and types from `./types.js` paths as compiled.
   - Pass a `Buffer` from your storage layer into `render`.
   - Use `validate` in CI or before render to catch missing context keys and unexpected placeholders.
   - Author templates respecting run-splitting and `insertDoc` paragraph rules above.
