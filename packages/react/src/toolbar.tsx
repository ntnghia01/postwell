'use client';
import { isSafeUrl } from '@postwell/editor';
import type { Editor } from '@tiptap/core';
import { useEditorState } from '@tiptap/react';
import { type FormEvent, type ReactNode, useEffect, useRef, useState } from 'react';
import { Icon, type IconName } from './icons.js';
import { en, type Labels } from './labels.js';

const optionsOf = (editor: Editor, extension: string) =>
  editor.extensionManager.extensions.find((e) => e.name === extension)?.options;

const read = (editor: Editor) => ({
  editable: editor.isEditable,
  undo: editor.can().undo(),
  redo: editor.can().redo(),
  bold: editor.isActive('bold'),
  italic: editor.isActive('italic'),
  underline: editor.isActive('underline'),
  strike: editor.isActive('strike'),
  code: editor.isActive('code'),
  link: editor.isActive('link'),
  bullets: editor.isActive('bulletList'),
  numbers: editor.isActive('orderedList'),
  quote: editor.isActive('blockquote'),
  codeBlock: editor.isActive('codeBlock'),
  table: editor.isActive('table'),
  level: editor.isActive('heading') ? Number(editor.getAttributes('heading').level) : 0,
});

export interface PostToolbarProps {
  /** An editor that uses `postExtensions`. */
  editor: Editor;
  labels?: Labels;
  /** Extra controls at the start of the toolbar. */
  children?: ReactNode;
}

export function PostToolbar({ editor, labels = en, children }: PostToolbarProps) {
  const state = useEditorState({ editor, selector: ({ editor }) => read(editor) });
  const [linkOpen, setLinkOpen] = useState(false);
  const fileInput = useRef<HTMLInputElement>(null);
  const chain = () => editor.chain().focus();
  const levels: (1 | 2 | 3 | 4 | 5 | 6)[] = optionsOf(editor, 'heading')?.levels ?? [];

  const button = (name: IconName, run: () => void, on?: boolean, disabled = false) => (
    <button
      type="button"
      title={labels[name]}
      aria-label={labels[name]}
      aria-pressed={on}
      disabled={disabled || !state.editable}
      // Keeps the selection in the post.
      onMouseDown={(e) => e.preventDefault()}
      onClick={run}
    >
      <Icon name={name} />
    </button>
  );

  return (
    <div className="postwell-toolbar" role="toolbar" aria-label={labels.toolbar}>
      {children}
      {button('undo', () => chain().undo().run(), undefined, !state.undo)}
      {button('redo', () => chain().redo().run(), undefined, !state.redo)}
      <hr />
      <select
        title={labels.style}
        aria-label={labels.style}
        value={state.level}
        disabled={!state.editable}
        onChange={(e) => {
          const level = levels.find((l) => l === Number(e.target.value));
          if (level) chain().setHeading({ level }).run();
          else chain().setParagraph().run();
        }}
      >
        <option value={0}>{labels.paragraph}</option>
        {levels.map((level) => (
          <option key={level} value={level}>
            {labels.heading} {level}
          </option>
        ))}
      </select>
      <hr />
      {button('bold', () => chain().toggleBold().run(), state.bold)}
      {button('italic', () => chain().toggleItalic().run(), state.italic)}
      {button('underline', () => chain().toggleUnderline().run(), state.underline)}
      {button('strike', () => chain().toggleStrike().run(), state.strike)}
      {button('code', () => chain().toggleCode().run(), state.code)}
      {button('clear', () => chain().unsetAllMarks().run())}
      <hr />
      {button('bullets', () => chain().toggleBulletList().run(), state.bullets)}
      {button('numbers', () => chain().toggleOrderedList().run(), state.numbers)}
      {button('quote', () => chain().toggleBlockquote().run(), state.quote)}
      {button('codeBlock', () => chain().toggleCodeBlock().run(), state.codeBlock)}
      <hr />
      {button('link', () => setLinkOpen(!linkOpen), state.link)}
      {linkOpen && <LinkForm editor={editor} labels={labels} close={() => setLinkOpen(false)} />}
      {optionsOf(editor, 'imageUpload')?.upload && (
        <>
          {button('image', () => fileInput.current?.click())}
          <input
            ref={fileInput}
            type="file"
            hidden
            multiple
            accept="image/*"
            onChange={(e) => {
              chain()
                .uploadImages([...(e.target.files ?? [])])
                .run();
              e.target.value = '';
            }}
          />
        </>
      )}
      {button('table', () => chain().insertTable({ rows: 3, cols: 3, withHeaderRow: true }).run())}
      {button('rule', () => chain().setHorizontalRule().run())}
      {state.table && (
        <>
          <hr />
          {button('rowAfter', () => chain().addRowAfter().run())}
          {button('rowDelete', () => chain().deleteRow().run())}
          {button('columnAfter', () => chain().addColumnAfter().run())}
          {button('columnDelete', () => chain().deleteColumn().run())}
          {button('mergeCells', () => chain().mergeOrSplit().run())}
          {button('tableDelete', () => chain().deleteTable().run())}
        </>
      )}
    </div>
  );
}

function LinkForm(props: { editor: Editor; labels: Labels; close: () => void }) {
  const { editor, labels, close } = props;
  const current = (editor.getAttributes('link').href as string | undefined) ?? '';
  const [href, setHref] = useState(current);
  const [invalid, setInvalid] = useState(false);
  const input = useRef<HTMLInputElement>(null);
  useEffect(() => input.current?.focus(), []);

  const submit = (e: FormEvent) => {
    e.preventDefault();
    const value = href.trim();
    const url = /^[\w-]+(\.[\w-]+)+([/?#]|$)/.test(value) ? `https://${value}` : value;
    if (!isSafeUrl(url)) {
      setInvalid(true);
      return;
    }
    const chain = editor.chain().focus();
    if (editor.state.selection.empty && !current) {
      chain
        .insertContent({
          type: 'text',
          text: value,
          marks: [{ type: 'link', attrs: { href: url } }],
        })
        .run();
    } else chain.extendMarkRange('link').setLink({ href: url }).run();
    close();
  };

  return (
    <form
      className="postwell-popover"
      onSubmit={submit}
      onKeyDown={(e) => {
        if (e.key !== 'Escape') return;
        close();
        editor.commands.focus();
      }}
    >
      <input
        ref={input}
        value={href}
        aria-label={labels.linkAddress}
        aria-invalid={invalid}
        placeholder="https://"
        onChange={(e) => {
          setHref(e.target.value);
          setInvalid(false);
        }}
      />
      <button type="submit">{labels.apply}</button>
      {current && (
        <button
          type="button"
          onClick={() => {
            editor.chain().focus().extendMarkRange('link').unsetLink().run();
            close();
          }}
        >
          {labels.remove}
        </button>
      )}
      {invalid && <p role="alert">{labels.invalidLink}</p>}
    </form>
  );
}
