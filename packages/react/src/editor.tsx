import type { DocxDocument, SaveResult } from '@docxwell/core';
import { docxEditorOptions, saveDocx } from '@docxwell/tiptap';
import type { Editor, Extensions } from '@tiptap/core';
import { EditorContent, useEditor } from '@tiptap/react';
import { forwardRef, type ReactNode, useImperativeHandle, useMemo } from 'react';
import { en, type Labels } from './labels.js';
import { DocxToolbar } from './toolbar.js';

export interface DocxEditorHandle {
  editor: Editor;
  /** Writes the current content to a DOCX file. */
  save: () => SaveResult;
}

export interface DocxEditorProps {
  /** From `openDocx` or `createDocx`. A different document replaces the content. */
  document: DocxDocument;
  editable?: boolean;
  /** Called after every change. Saving is not free, so call `save` only when needed. */
  onChange?: (editor: Editor) => void;
  /** More Tiptap extensions. Read once per document. */
  extensions?: Extensions;
  labels?: Labels;
  /** Extra controls at the start of the toolbar. */
  toolbarStart?: ReactNode;
  hideToolbar?: boolean;
  className?: string;
}

const keys = new WeakMap<DocxDocument, number>();
let lastKey = 0;
const keyOf = (document: DocxDocument) => {
  if (!keys.has(document)) keys.set(document, ++lastKey);
  return keys.get(document);
};

/** An editor for DOCX files, with a toolbar and a page. */
export const DocxEditor = forwardRef<DocxEditorHandle | null, DocxEditorProps>(
  // A document has its own styles, numbering and undo history, so it gets its own editor.
  (props, ref) => <DocumentEditor key={keyOf(props.document)} {...props} ref={ref} />,
);
DocxEditor.displayName = 'DocxEditor';

const DocumentEditor = forwardRef<DocxEditorHandle | null, DocxEditorProps>(function DocumentEditor(
  {
    document,
    editable = true,
    onChange,
    extensions,
    labels = en,
    toolbarStart,
    hideToolbar,
    className,
  },
  ref,
) {
  const options = useMemo(() => docxEditorOptions(document), [document]);
  const editor = useEditor(
    {
      ...options,
      extensions: [...options.extensions, ...(extensions ?? [])],
      editable,
      immediatelyRender: false,
      editorProps: { attributes: { role: 'textbox', 'aria-label': labels.content } },
      onUpdate: ({ editor }) => onChange?.(editor),
    },
    [document],
  );
  useImperativeHandle<DocxEditorHandle | null, DocxEditorHandle | null>(
    ref,
    () => editor && { editor, save: () => saveDocx(editor) },
    [editor],
  );

  const { width, height, margin } = document.page;
  return (
    <div className={['docxwell-editor', className].filter(Boolean).join(' ')}>
      {editor && !hideToolbar && (
        <DocxToolbar editor={editor} labels={labels}>
          {toolbarStart}
        </DocxToolbar>
      )}
      <div className="docxwell-canvas">
        <div
          className="docxwell-page"
          style={{
            width: `${width}pt`,
            minHeight: `${height}pt`,
            padding: [margin.top, margin.right, margin.bottom, margin.left]
              .map((v) => `${v}pt`)
              .join(' '),
          }}
        >
          <EditorContent editor={editor} />
        </div>
      </div>
    </div>
  );
});
