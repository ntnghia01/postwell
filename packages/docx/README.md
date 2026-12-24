# @postwell/docx

Read, edit and write DOCX files without losing what the editor does not understand. No editor dependency; runs in browsers and Node.

## Use

```ts
import { createDocx, openDocx } from '@postwell/docx';

// Export the JSON of any standard Tiptap document.
const { bytes } = createDocx().save(tiptapEditor.getJSON());

// Change a file in Node.
const doc = openDocx(await readFile('in.docx'));
const content = structuredClone(doc.content);
await writeFile('out.docx', doc.save(content).bytes);
```

Keep the `DocxDocument` for as long as the content is being edited. The content refers to parts of the original file that only the document holds.

What it supports is listed in the README of `@postwell/docx-tiptap`.

## Security

DOCX files are untrusted input. The parser refuses DOCTYPE (so no entity attacks), limits the unpacked size, allows only web, email, phone and in-document links, and never loads remote images. Set `maxUncompressedSize` in `openDocx` to match your needs. Macros in a file are never run, but they are kept, as is any other content of the file.

Apache-2.0
