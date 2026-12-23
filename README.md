# Docxwell

An open-source DOCX editor for the web, built on [Tiptap](https://tiptap.dev). It opens, edits and saves real `.docx` files in the browser. No server, no upload, no paid tier.

[Tiếng Việt](README.vi.md)

> **Status: 0.1, early.** Keep a copy of important files. Page breaks and tracked changes are on the [roadmap](#roadmap).

## Why

- **It keeps what it does not understand.** Footnotes, comments, tracked changes, fields, equations, headers and custom XML stay in the file. Paragraphs you do not touch are written back as they were.
- **It runs entirely in the client.** The engine also works in Node.
- **Apache-2.0**, for commercial and closed-source products too.

## Quick start (React)

```bash
npm install @docxwell/react @docxwell/core
```

```tsx
import { openDocx, type DocxDocument } from '@docxwell/core';
import { DocxEditor, type DocxEditorHandle } from '@docxwell/react';
import '@docxwell/react/style.css';
import { useRef, useState } from 'react';

export function App() {
  const [document, setDocument] = useState<DocxDocument>();
  const editor = useRef<DocxEditorHandle>(null);

  if (!document) {
    return (
      <input
        type="file"
        accept=".docx"
        onChange={async (e) => {
          const file = e.target.files?.[0];
          if (file) setDocument(openDocx(await file.arrayBuffer()));
        }}
      />
    );
  }
  return (
    <div style={{ height: '100vh' }}>
      <DocxEditor
        ref={editor}
        document={document}
        toolbarStart={
          <button
            onClick={() => {
              const { bytes, warnings } = editor.current!.save();
              // `bytes` is the .docx file. `warnings` lists anything that could not be written.
            }}
          >
            Save
          </button>
        }
      />
    </div>
  );
}
```

`labels={vi}` switches the interface to Vietnamese; pass your own object for other languages.

## With your own Tiptap editor

```bash
npm install @docxwell/tiptap @docxwell/core @tiptap/core @tiptap/pm
```

```ts
import { openDocx } from '@docxwell/core';
import { docxEditorOptions, saveDocx } from '@docxwell/tiptap';
import '@docxwell/tiptap/style.css';
import { Editor } from '@tiptap/core';

const editor = new Editor({ element, ...docxEditorOptions(openDocx(bytes)) });
const { bytes: saved } = saveDocx(editor);
```

`DocxKit` replaces StarterKit. Word has flat paragraphs with styles where StarterKit has headings and nested lists, so use `setDocxHeading`, `setDocxStyle`, `toggleDocxList`, `setDocxAlign` and `changeDocxIndent`. Marks such as `toggleBold` work as usual.

## Without an editor

```ts
import { createDocx, openDocx } from '@docxwell/core';

// Export the JSON of any standard Tiptap document.
const { bytes } = createDocx().save(tiptapEditor.getJSON());

// Change a file in Node.
const doc = openDocx(await readFile('in.docx'));
const content = structuredClone(doc.content);
await writeFile('out.docx', doc.save(content).bytes);
```

Keep the `DocxDocument` for as long as the content is being edited. The content refers to parts of the original file that only the document holds.

## What works

|                 | Edit                                                                           | Kept, not editable yet                                                                                             |
| --------------- | ------------------------------------------------------------------------------ | ------------------------------------------------------------------------------------------------------------------ |
| Text            | bold, italic, underline, strike, font, size, color, highlight, super/subscript | caps, spacing, theme colors, other effects                                                                         |
| Paragraphs      | styles, headings, alignment, indent, page breaks                               | borders, tab stops, frames                                                                                         |
| Lists           | bullets, numbers, nesting, the file's own numbering                            |                                                                                                                    |
| Tables          | rows, columns, merged cells, widths                                            | table styles (shown with plain borders), irregular tables                                                          |
| Images          | insert, delete                                                                 | position of floating images, drawings, charts                                                                      |
| Links           | web, email, phone, bookmarks                                                   | links to files                                                                                                     |
| Everything else |                                                                                | headers and footers, footnotes, comments, tracked changes, fields, tables of contents, content controls, equations |

Known limits: content is shown as one long page; a link loses its tooltip when its paragraph is edited; text whose style is bold cannot be made regular; fonts must be installed or loaded by your page.

## Security

DOCX files are untrusted input. The parser refuses DOCTYPE (so no entity attacks), limits the unpacked size, allows only web, email, phone and in-document links, and never loads remote images. Set `maxUncompressedSize` in `openDocx` to match your needs. Macros in a file are never run, but they are kept, as is any other content of the file.

## Roadmap

1. **0.2** Pages, headers and footers
2. **0.3** Comments and tracked changes
3. **0.4** Real-time collaboration (Yjs), Vue, and a Python widget for Jupyter and Streamlit

## Development

Needs Node 22+ and pnpm 9.

```bash
pnpm install
pnpm dev        # demo at http://localhost:5183
pnpm test
pnpm lint && pnpm typecheck
```

| Package                               | Purpose                                      |
| ------------------------------------- | -------------------------------------------- |
| [`@docxwell/core`](packages/core)     | Reads and writes DOCX. No editor dependency. |
| [`@docxwell/tiptap`](packages/tiptap) | Tiptap extensions                            |
| [`@docxwell/react`](packages/react)   | Editor component with a toolbar              |

See [CONTRIBUTING.md](CONTRIBUTING.md). Docxwell is not affiliated with Tiptap or Microsoft.

## License

[Apache-2.0](LICENSE)
