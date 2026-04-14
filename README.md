# eGP DOCX Engine MVP

A narrow, procurement-focused DOCX templating engine for Word `.docx` files.

## What it supports

- Scalar replacement in text nodes:
  - `{{sys.submissionDeadline}}`
  - `{{sys.bidSecurityAmount}}`
  - `{{pe.BDS_10_2}}`
- Basic inline conditions inside a single text node:
  - `{{#if sys.bidSecurityRequired}}Bid Security is required.{{/if}}`
- Basic inline loops inside a single text node:
  - `{{#each lots}}Lot {{number}} - {{title}}{{/each}}`
- Content control replacement using the Word content-control **Tag** value.
  - Example tag value: `pe.BDS_10_2`
- Whole-document insertion with `altChunk` placeholders in the main document body.
  - Example placeholder: `{{insertDoc.technicalSpec}}`

## Important limitations

This MVP does **not** fully solve run-splitting across multiple `w:r` / `w:t` nodes. In WordprocessingML, text is stored in runs and text elements rather than one plain string, so a visible placeholder may be split internally across multiple XML nodes. Plan your template so each placeholder sits inside one plain text run, or use content controls for safer tender-specific blocks.

The `insertDoc.*` placeholder currently works best when the placeholder is the **only visible text in a paragraph**. The engine replaces that whole paragraph with a `w:altChunk` element that points to the inserted `.docx` file.

## Recommended usage for your tender module

Use this split:

- `sys.*` => system-controlled values
- `pe.*` => procuring-entity tender-specific values
- content controls => large editable clause blocks like BDS/SCC paragraphs
- plain placeholders => short scalar values
- `insertDoc.*` => full annexes, technical specs, appended schedules, or external clause documents

## Template examples

### Plain placeholders

```text
Submission deadline: {{sys.submissionDeadline}}
Opening date: {{sys.openingDate}}
Bid security amount: {{sys.bidSecurityAmount}}
```

### Inline condition

```text
{{#if sys.bidSecurityRequired}}Bid Security is required.{{/if}}
```

### Inline loop

```text
{{#each lots}}Lot {{number}} - {{title}} ({{budget}})
{{/each}}
```

### Content control tag

In Word, insert a Rich Text Content Control and set its **Tag** to:

```text
pe.BDS_10_2
```

At render time, the engine will replace that content control's body with the value of `context.pe.BDS_10_2`.

### Whole-document insertion

Put this in its own paragraph in the main document:

```text
{{insertDoc.technicalSpec}}
```

Then render with:

```ts
const result = await engine.render(templateBuffer, context, {
  insertDocs: {
    technicalSpec: '/absolute/or/relative/path/to/technical-specification.docx',
  },
});
```

## Install

```bash
pnpm install
```

## Build

```bash
pnpm build
```

## Main files

- `src/docx-template-engine.ts` => core engine
- `src/template-helpers.ts` => token rendering helpers
- `src/example.ts` => example usage

## Next improvements you should add

1. paragraph-level block renderer for multi-paragraph `#if` / `#each`
2. run-merging logic to handle split placeholders
3. native XML merge mode as an alternative to `altChunk`
4. table-row cloning for BOQ / lots
5. placeholder report per clause code
6. conflict checker between rendered document and system fields
7. document protection / locked-section workflow
