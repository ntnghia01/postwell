# @postwell/docx-tiptap

Tiptap extensions for editing Word files without losing what the editor does not understand. For blog posts, use `@postwell/editor` instead.

## Use

```bash
npm install @postwell/docx-tiptap @postwell/docx @tiptap/core @tiptap/pm
```

```ts
import { openDocx } from '@postwell/docx';
import { docxEditorOptions, saveDocx } from '@postwell/docx-tiptap';
import '@postwell/docx-tiptap/style.css';
import { Editor } from '@tiptap/core';

const editor = new Editor({ element, ...docxEditorOptions(openDocx(bytes)) });
const { bytes: saved } = saveDocx(editor);
```

`DocxKit` replaces StarterKit. Word has flat paragraphs with styles where StarterKit has headings and nested lists, so use `setDocxHeading`, `setDocxStyle`, `toggleDocxList`, `setDocxAlign` and `changeDocxIndent`. Marks such as `toggleBold` work as usual.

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

Apache-2.0
