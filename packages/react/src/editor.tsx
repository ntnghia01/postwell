'use client';
import { type PostOptions, postExtensions, toHTML } from '@postwell/editor';
import type { Editor, Extensions, JSONContent } from '@tiptap/core';
import { EditorContent, useEditor } from '@tiptap/react';
import {
  forwardRef,
  type ReactNode,
  useEffect,
  useImperativeHandle,
  useMemo,
  useRef,
  useState,
} from 'react';
import { en, type Labels } from './labels.js';
import { PostToolbar } from './toolbar.js';

interface BaseProps extends PostOptions {
  editable?: boolean;
  /** More Tiptap extensions. Read once. */
  extensions?: Extensions;
  labels?: Labels;
  /** Extra controls at the start of the toolbar. */
  toolbarStart?: ReactNode;
  hideToolbar?: boolean;
  className?: string;
}

interface HtmlProps {
  /** What `value` and `onChange` use. Default `'html'`. */
  format?: 'html';
  /** The post. An empty post is `''`. */
  value?: string;
  onChange?: (html: string, editor: Editor) => void;
}

interface JsonProps {
  format: 'json';
  /** The post, or `null` for an empty one. */
  value?: JSONContent | null;
  onChange?: (json: JSONContent, editor: Editor) => void;
}

/** `headingLevels`, `placeholder` and `extensions` are read once, when the editor is created. */
export type PostEditorProps = BaseProps & (HtmlProps | JsonProps);

/** A blog post editor with a toolbar. The ref is the Tiptap editor. */
export const PostEditor = forwardRef<Editor | null, PostEditorProps>(
  function PostEditor(props, ref) {
    const { value, editable = true, labels = en, className } = props;
    const [failed, setFailed] = useState('');

    // The editor lives longer than a render, so it reads the current props from here.
    const latest = useRef(props);
    useEffect(() => {
      latest.current = props;
    });
    const [extensions] = useState(() => [
      ...postExtensions({
        headingLevels: props.headingLevels,
        placeholder: props.placeholder ?? labels.placeholder,
        onImageUpload: props.onImageUpload && ((file) => latest.current.onImageUpload!(file)),
        onImageUploadError: (error, file) => {
          const { onImageUploadError } = latest.current;
          if (onImageUploadError) onImageUploadError(error, file);
          else setFailed(file.name);
        },
      }),
      ...(props.extensions ?? []),
    ]);

    // The value the content stands for, to tell a new post from our own change coming back.
    const known = useRef<string | JSONContent | null | undefined>(value);
    const [initial] = useState(value);
    const editorProps = useMemo(
      () => ({
        attributes: {
          class: 'postwell-content',
          role: 'textbox',
          'aria-multiline': 'true',
          'aria-label': labels.content,
        },
      }),
      [labels.content],
    );
    const editor = useEditor({
      extensions,
      content: initial,
      editable,
      immediatelyRender: false,
      editorProps,
      onUpdate: ({ editor }) => {
        const { format, onChange } = latest.current;
        if (format === 'json') {
          const json = editor.getJSON();
          known.current = json;
          onChange?.(json, editor);
        } else {
          const html = toHTML(editor.state.doc);
          known.current = html;
          onChange?.(html, editor);
        }
      },
    });
    useImperativeHandle<Editor | null, Editor | null>(ref, () => editor, [editor]);

    // `useEditor` only looks at `editable` when it creates the editor.
    useEffect(() => {
      if (!editor || editor.isEditable === editable) return;
      editor.setEditable(editable, false);
      // Tells the toolbar, which follows transactions.
      editor.view.dispatch(editor.state.tr);
    }, [editor, editable]);

    useEffect(() => {
      if (!editor || value === undefined || value === known.current) return;
      known.current = value;
      // Undo must not bring back the previous post.
      editor.chain().setMeta('addToHistory', false).setContent(value, { emitUpdate: false }).run();
    }, [editor, value]);

    return (
      <div className={['postwell-editor', className].filter(Boolean).join(' ')}>
        {editor && !props.hideToolbar && (
          <PostToolbar editor={editor} labels={labels}>
            {props.toolbarStart}
          </PostToolbar>
        )}
        {failed && (
          <p className="postwell-error" role="alert">
            {labels.uploadFailed}: {failed}
            <button type="button" onClick={() => setFailed('')}>
              {labels.dismiss}
            </button>
          </p>
        )}
        <div className="postwell-body">
          <EditorContent editor={editor} />
        </div>
      </div>
    );
  },
);
