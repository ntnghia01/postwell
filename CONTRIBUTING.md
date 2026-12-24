# Contributing

Bug reports with steps, or with a small file or piece of HTML that shows the problem, are the most useful contribution. Remove private content first.

## Rules for the blog editor

1. **HTML stays clean.** No classes, inline styles or `data-` attributes in the output.
2. **`renderPost` and the browser give the same HTML**, and `renderPost` is safe with hostile JSON.
3. **What is saved can be loaded again** without changes.

## Rules that keep Word files safe

1. **Never lose content.** Anything the reader does not model becomes a `docxInline` or `docxBlock` node that points at the original XML. Do not skip elements silently.
2. **Change only what the user changed.** Property writers compare with the original and touch only the differences (`packages/docx/src/props.ts`).
3. **Treat files and pasted HTML as hostile.** Check every value before it reaches CSS, an attribute or a URL.
4. **Report what cannot be saved** through `warnings`.

Every fix needs a test. `pnpm lint`, `pnpm typecheck` and `pnpm test` must pass.

## Clean room

Use the public ECMA-376 standard, files you made yourself, and permissively licensed code. Do not copy or port code from Tiptap Pro packages, SuperDoc (AGPL) or other projects with incompatible licenses.

Contributions are licensed under Apache-2.0.
