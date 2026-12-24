import type { Extensions } from '@tiptap/core';
import { Heading, type Level } from '@tiptap/extension-heading';
import { Image } from '@tiptap/extension-image';
import { Link } from '@tiptap/extension-link';
import { Table, TableCell, TableHeader, TableRow } from '@tiptap/extension-table';
import { isSafeUrl } from './url.js';

/** Levels the post does not use move to the nearest one, so no pasted heading is lost. */
const PostHeading = Heading.extend({
  parseHTML() {
    const { levels } = this.options;
    return ([1, 2, 3, 4, 5, 6] as Level[]).map((n) => ({
      tag: `h${n}`,
      attrs: {
        level: levels.reduce((a, b) => (Math.abs(b - n) < Math.abs(a - n) ? b : a)),
      },
    }));
  },
});

const PostLink = Link.extend({
  addAttributes() {
    const { class: _, ...attributes }: Record<string, object> = this.parent?.() ?? {};
    return attributes;
  },
});

/** Tiptap writes column widths as inline styles, which the page's own CSS should decide. */
const PostTable = Table.extend({
  renderHTML: () => ['table', ['tbody', 0]],
});

export const contentNodes = (levels: Level[]): Extensions => [
  PostHeading.configure({ levels }),
  PostLink.configure({
    openOnClick: false,
    isAllowedUri: (url) => isSafeUrl(url),
    // Tiptap's defaults open every link in a new tab and tell search engines not to follow it.
    HTMLAttributes: { target: null, rel: null },
  }),
  // Whether to store base64 is up to the upload handler. Pasted base64 is refused in upload.ts.
  Image.configure({ allowBase64: true }),
  PostTable,
  TableRow,
  TableHeader,
  TableCell,
];
