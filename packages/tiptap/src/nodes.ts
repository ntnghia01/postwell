import { Mark, mergeAttributes, Node } from '@tiptap/core';
import { Image } from '@tiptap/extension-image';
import { Table, TableCell, TableHeader, TableRow } from '@tiptap/extension-table';

declare module '@tiptap/core' {
  interface Commands<ReturnType> {
    docxNodes: {
      insertDocxPageBreak: () => ReturnType;
      /** `src` must be a `data:` URL, because the image is stored inside the file. */
      insertDocxImage: (image: {
        src: string;
        alt?: string;
        width?: number;
        height?: number;
      }) => ReturnType;
    };
  }
}

/** An attribute stored as `data-<name>` in HTML, which is how copy and paste keeps it. */
const attr = (key: string, name: string) => ({
  [key]: {
    default: null,
    parseHTML: (el: HTMLElement) => el.getAttribute(`data-${name}`),
    renderHTML: (attrs: Record<string, any>) =>
      attrs[key] == null ? {} : { [`data-${name}`]: attrs[key] },
  },
});

const docxRef = attr('docxRef', 'docx-ref');
const opaqueAttrs = () => ({ ...docxRef, ...attr('kind', 'kind'), ...attr('text', 'text') });

const LABELS: Record<string, string> = { footnote: '※', endnote: '※', comment: '💬' };

/** Content the editor cannot edit. It is shown as text and saved unchanged. */
export const DocxInline = Node.create({
  name: 'docxInline',
  group: 'inline',
  inline: true,
  atom: true,
  marks: '_',
  addAttributes: opaqueAttrs,
  parseHTML: () => [{ tag: 'span[data-docx-inline]' }],
  renderHTML({ node, HTMLAttributes }) {
    const { kind, text } = node.attrs;
    return [
      'span',
      mergeAttributes(HTMLAttributes, {
        'data-docx-inline': '',
        title: kind === 'marker' ? null : kind,
      }),
      kind === 'marker' ? '' : text || LABELS[kind] || `[${kind}]`,
    ];
  },
  renderText: ({ node }) => node.attrs.text ?? '',
});

export const DocxBlock = Node.create({
  name: 'docxBlock',
  group: 'block',
  atom: true,
  addAttributes: opaqueAttrs,
  parseHTML: () => [{ tag: 'div[data-docx-block]' }],
  renderHTML({ node, HTMLAttributes }) {
    const { kind, text } = node.attrs;
    return [
      'div',
      mergeAttributes(HTMLAttributes, { 'data-docx-block': '', title: kind }),
      kind === 'marker' ? '' : text || `[${kind}]`,
    ];
  },
  renderText: ({ node }) => node.attrs.text ?? '',
});

/** Points at the original formatting of a run that marks cannot fully describe. */
export const DocxRun = Mark.create({
  name: 'docxRun',
  priority: 50,
  addAttributes: () => ({
    ...docxRef,
    ...attr('styleId', 'run-style'),
    ...attr('flags', 'flags'),
  }),
  parseHTML: () => [{ tag: 'span[data-docx-ref]:not([data-docx-inline])' }],
  renderHTML: ({ HTMLAttributes }) => ['span', HTMLAttributes, 0],
});

export const PageBreak = Node.create({
  name: 'pageBreak',
  group: 'inline',
  inline: true,
  atom: true,
  priority: 200,
  parseHTML: () => [{ tag: 'span[data-page-break]' }],
  renderHTML: () => ['span', { 'data-page-break': '' }],
  renderText: () => '\n',
  addCommands() {
    return {
      insertDocxPageBreak:
        () =>
        ({ commands }) =>
          commands.insertContent({ type: this.name }),
    };
  },
  addKeyboardShortcuts() {
    return { 'Mod-Enter': () => this.editor.commands.insertDocxPageBreak() };
  },
});

export const DocxImage = Image.extend({
  addAttributes() {
    return { ...this.parent?.(), ...docxRef };
  },
  // Remote images would reveal the reader to a third party and cannot be saved in the file.
  parseHTML: () => [{ tag: 'img[src^="data:image/"]' }],
  addCommands() {
    return {
      ...this.parent?.(),
      insertDocxImage:
        (attrs) =>
        ({ commands }) =>
          attrs.src.startsWith('data:image/') && commands.insertContent({ type: this.name, attrs }),
    };
  },
}).configure({ inline: true, allowBase64: true });

export const DocxTable = Table.extend({
  addAttributes() {
    return {
      ...this.parent?.(),
      ...docxRef,
      borderless: {
        default: false,
        parseHTML: (el) => el.hasAttribute('data-borderless'),
        renderHTML: (attrs) => (attrs.borderless ? { 'data-borderless': '' } : {}),
      },
    };
  },
});

export const DocxTableRow = TableRow.extend({
  addAttributes() {
    return { ...this.parent?.(), ...docxRef };
  },
});

const background = {
  background: {
    default: null,
    parseHTML: (el: HTMLElement) => el.style.backgroundColor || null,
    renderHTML: (attrs: Record<string, any>) =>
      /^(#[\da-f]{3,8}|rgba?\([\d\s,.%/]+\))$/i.test(attrs.background ?? '')
        ? { style: `background-color:${attrs.background}` }
        : {},
  },
};

export const DocxTableCell = TableCell.extend({
  addAttributes() {
    return { ...this.parent?.(), ...docxRef, ...background };
  },
});

export const DocxTableHeader = TableHeader.extend({
  addAttributes() {
    return { ...this.parent?.(), ...docxRef, ...background };
  },
});
