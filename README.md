# Postwell

An open-source blog post editor for web apps, built on [Tiptap](https://tiptap.dev). Add writing to your product with one React component, and keep the content and the images on your own servers.

[Tiếng Việt](README.vi.md)

> **Status: 0.2, early, not on npm yet.** Until the first release, clone the repository and run `pnpm install && pnpm dev`. The API may still change.

## Why

- **Clean HTML.** `<h2>`, `<ul>`, `<blockquote>`, `<pre>`: no inline styles, no classes to strip. Pasted fonts and colors are dropped, so posts follow your design.
- **Your storage.** You write one function that stores an image and returns its address. Posts never contain base64.
- **Safe on the server.** `renderPost` turns JSON into HTML without a DOM and writes only what the editor knows.
- **Nothing locked in.** It is a normal Tiptap editor under Apache-2.0, also for commercial and closed-source products.

## Quick start (React)

```bash
npm install @postwell/react @postwell/editor
```

```tsx
import { PostEditor } from '@postwell/react';
import '@postwell/react/style.css';
import { useState } from 'react';

export function WritePage() {
  const [html, setHtml] = useState('');

  return (
    <PostEditor
      value={html}
      onChange={setHtml}
      onImageUpload={async (file) => {
        const body = new FormData();
        body.append('file', file);
        const response = await fetch('/api/images', { method: 'POST', body });
        if (!response.ok) throw new Error('Upload failed');
        const { url } = await response.json();
        return url; // or { src, alt, title, width, height }
      }}
    />
  );
}
```

It works like a form field. An empty post is `''`. In Next.js, use it from a client component (`'use client'`).

| Prop                                                   |                                                                                   |
| ------------------------------------------------------ | --------------------------------------------------------------------------------- |
| `value`, `onChange`                                    | The post, as HTML or as JSON                                                      |
| `format`                                               | `'html'` (default) or `'json'`                                                    |
| `onImageUpload`                                        | Stores an image. Without it there is no image button and image files are ignored. |
| `onImageUploadError`                                   | Replaces the built-in error message                                               |
| `headingLevels`                                        | Default `[2, 3, 4]`, because the title of the post is the `<h1>`                  |
| `placeholder`, `labels`                                | Texts. `labels={vi}` is Vietnamese; pass your own object for other languages.     |
| `editable`, `hideToolbar`, `toolbarStart`, `className` |                                                                                   |
| `extensions`                                           | More Tiptap extensions                                                            |

The `ref` is the Tiptap `Editor`. Images appear in the post once they are stored, so check `isUploading(editor)` from `@postwell/editor` before publishing.

## Save and show a post

**Never show HTML from a client without checking it.** Anyone can send your API whatever they like, whichever editor you use. The simplest safe way is to store JSON and make the HTML on your server:

```tsx
<PostEditor format="json" value={json} onChange={setJson} />;
```

```ts
// On the server. Throws when the JSON is not a valid post.
import { renderPost } from '@postwell/editor';

const html = renderPost(json);
```

If you store HTML instead, run it through a sanitizer such as `sanitize-html` on the server.

To give the published post the look of the editor, load `@postwell/editor/style.css` and use its class. Or skip it and style the plain HTML yourself.

```tsx
<article className="postwell-content" dangerouslySetInnerHTML={{ __html: html }} />;
```

## Without React

```ts
import { postExtensions, toHTML } from '@postwell/editor';
import '@postwell/editor/style.css';
import { Editor } from '@tiptap/core';

const editor = new Editor({
  element,
  extensions: postExtensions({ onImageUpload, placeholder: 'Write…' }),
  editorProps: { attributes: { class: 'postwell-content' } },
  content: html,
  onUpdate: ({ editor }) => save(toHTML(editor.state.doc)),
});
```

There is no toolbar here; build one with Tiptap commands such as `toggleBold`, `setHeading` and `uploadImages(files)`.

## Word files

`@postwell/docx` is a separate, optional package that reads and writes `.docx`. Exporting a post works today, for text and base64 images; images that are links are not downloaded:

```ts
import { createDocx } from '@postwell/docx';

const { bytes, warnings } = createDocx().save(json);
```

Turning a Word file into a clean post is planned for 0.4. To edit Word files themselves, see [`@postwell/docx-tiptap`](packages/docx-tiptap).

## Roadmap

1. **0.3** Writing experience: `/` menu, floating toolbar, image captions and alt text, video embeds, code highlighting
2. **0.4** Import from Word: open a `.docx` or paste from Word and get a clean post
3. Later: Vue

## Development

Needs Node 22+ and pnpm 9.

```bash
pnpm install
pnpm dev        # demo at http://localhost:5183
pnpm test
pnpm lint && pnpm typecheck
```

| Package                                         | Purpose                                                    |
| ----------------------------------------------- | ---------------------------------------------------------- |
| [`@postwell/react`](packages/react)             | Editor component with a toolbar                            |
| [`@postwell/editor`](packages/editor)           | The editor without a user interface, and `renderPost`      |
| [`@postwell/docx`](packages/docx)               | Optional. Reads and writes DOCX. No editor dependency.     |
| [`@postwell/docx-tiptap`](packages/docx-tiptap) | Optional. Tiptap extensions for editing Word files as such |

See [CONTRIBUTING.md](CONTRIBUTING.md). Postwell is not affiliated with Tiptap or Microsoft.

## License

[Apache-2.0](LICENSE)
