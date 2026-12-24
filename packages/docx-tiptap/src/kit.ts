import {
  createDocx,
  type DocNode,
  type DocxDocument,
  isSafeHref,
  type SaveResult,
  stylesToCss,
} from '@postwell/docx';
import { type Editor, Extension } from '@tiptap/core';
import { Highlight } from '@tiptap/extension-highlight';
import { Subscript } from '@tiptap/extension-subscript';
import { Superscript } from '@tiptap/extension-superscript';
import { Color, FontFamily, FontSize, TextStyle } from '@tiptap/extension-text-style';
import { Plugin } from '@tiptap/pm/state';
import { StarterKit } from '@tiptap/starter-kit';
import {
  DocxBlock,
  DocxImage,
  DocxInline,
  DocxRun,
  DocxTable,
  DocxTableCell,
  DocxTableHeader,
  DocxTableRow,
  PageBreak,
} from './nodes.js';
import { DocxParagraph } from './paragraph.js';

export interface DocxKitOptions {
  /** The open file. Its styles and numbering decide how the content looks. */
  document: DocxDocument;
}

let scopes = 0;

/**
 * Everything needed to edit a DOCX file. It replaces StarterKit: Word has flat paragraphs with
 * styles where StarterKit has headings and nested lists.
 */
export const DocxKit = Extension.create<DocxKitOptions>({
  name: 'docxKit',

  addOptions: () => ({ document: createDocx() }),

  addExtensions() {
    return [
      StarterKit.configure({
        paragraph: false,
        heading: false,
        bulletList: false,
        orderedList: false,
        listItem: false,
        listKeymap: false,
        blockquote: false,
        codeBlock: false,
        code: false,
        horizontalRule: false,
        // Word keeps the number of paragraphs, so none may be added behind the user's back.
        trailingNode: false,
        link: { openOnClick: false, isAllowedUri: (url) => isSafeHref(url) },
      }),
      DocxParagraph.configure({ document: this.options.document }),
      TextStyle,
      Color,
      FontFamily,
      FontSize,
      Highlight.configure({ multicolor: true }),
      Superscript,
      Subscript,
      DocxRun,
      DocxInline,
      DocxBlock,
      DocxImage,
      PageBreak,
      DocxTable.configure({ resizable: true }),
      DocxTableRow,
      DocxTableCell,
      DocxTableHeader,
    ];
  },

  addProseMirrorPlugins() {
    const scope = `postwell-docx-${++scopes}`;
    const css = stylesToCss(this.options.document.styles, `.${scope}`);
    const nonce = this.editor.options.injectNonce;
    return [
      new Plugin({
        props: { attributes: { class: `postwell-docx ${scope}` } },
        view(view) {
          const element = view.dom.ownerDocument.createElement('style');
          if (nonce) element.nonce = nonce;
          element.textContent = css;
          view.dom.ownerDocument.head.append(element);
          return { destroy: () => element.remove() };
        },
      }),
    ];
  },
});

/** Editor options that show `document`. Spread them into `new Editor()` or `useEditor()`. */
export const docxEditorOptions = (document: DocxDocument) => ({
  extensions: [DocxKit.configure({ document })],
  content: document.content,
});

/** The document an editor was created with. */
export function getDocxDocument(editor: Editor): DocxDocument {
  const kit = editor.extensionManager.extensions.find((e) => e.name === 'docxKit');
  if (!kit) throw new Error('This editor does not use DocxKit');
  return kit.options.document;
}

/** Writes the content of the editor to a DOCX file. */
export const saveDocx = (editor: Editor): SaveResult =>
  getDocxDocument(editor).save(editor.getJSON() as DocNode);
