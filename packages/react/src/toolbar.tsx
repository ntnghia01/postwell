import { isSafeHref } from '@docxwell/core';
import { getDocxDocument, headingStyleId, listOf } from '@docxwell/tiptap';
import type { Editor } from '@tiptap/core';
import { useEditorState } from '@tiptap/react';
import { type FormEvent, type ReactNode, useEffect, useMemo, useRef, useState } from 'react';
import { Icon, type IconName } from './icons.js';
import { en, type Labels } from './labels.js';

const FONTS = [
  'Arial',
  'Calibri',
  'Cambria',
  'Courier New',
  'Georgia',
  'Times New Roman',
  'Verdana',
];
const SIZES = [8, 9, 10, 11, 12, 14, 16, 18, 20, 24, 28, 36, 48, 72];
const MAX_IMAGE_WIDTH = 600;

function read(editor: Editor) {
  const document = getDocxDocument(editor);
  const text = editor.getAttributes('textStyle');
  const paragraph = editor.getAttributes('paragraph');
  return {
    editable: editor.isEditable,
    undo: editor.can().undo(),
    redo: editor.can().redo(),
    bold: editor.isActive('bold'),
    italic: editor.isActive('italic'),
    underline: editor.isActive('underline'),
    strike: editor.isActive('strike'),
    link: editor.isActive('link'),
    table: editor.isActive('table'),
    styleId: (paragraph.styleId as string | null) ?? '',
    align: (paragraph.align as string | null) ?? 'left',
    list: listOf(document, paragraph)?.kind,
    font: (text.fontFamily as string | null) ?? '',
    size: String(text.fontSize ?? '').replace(/pt$/, ''),
    color: (text.color as string | null) ?? '#000000',
    highlight: (editor.getAttributes('highlight').color as string | null) ?? '#ffff00',
  };
}

const readImage = (file: File) =>
  new Promise<{ src: string; width: number; height: number }>((resolve, reject) => {
    const reader = new FileReader();
    reader.onerror = () => reject(reader.error);
    reader.onload = () => {
      const src = String(reader.result);
      const image = new Image();
      image.onerror = () => reject(new Error('Not an image'));
      image.onload = () => {
        const scale = Math.min(1, MAX_IMAGE_WIDTH / image.naturalWidth);
        resolve({
          src,
          width: Math.round(image.naturalWidth * scale),
          height: Math.round(image.naturalHeight * scale),
        });
      };
      image.src = src;
    };
    reader.readAsDataURL(file);
  });

export interface DocxToolbarProps {
  editor: Editor;
  labels?: Labels;
  /** Extra controls at the start of the toolbar, such as open and save buttons. */
  children?: ReactNode;
}

export function DocxToolbar({ editor, labels = en, children }: DocxToolbarProps) {
  const state = useEditorState({ editor, selector: ({ editor }) => read(editor) });
  const [linkOpen, setLinkOpen] = useState(false);
  const fileInput = useRef<HTMLInputElement>(null);
  const chain = () => editor.chain().focus();

  const styles = useMemo(() => {
    const document = getDocxDocument(editor);
    const own = Object.values(document.styles.styles).filter((s) => s.type === 'paragraph');
    const headings = [1, 2, 3].map((n) => ({
      id: headingStyleId(document, n),
      name: `heading ${n}`,
    }));
    const all = [...headings, ...own.filter((s) => !s.isDefault)];
    return all.filter((s, i) => all.findIndex((o) => o.id === s.id) === i);
  }, [editor]);

  const button = (name: IconName, run: () => void, on?: boolean, disabled = false) => (
    <button
      type="button"
      title={labels[name]}
      aria-label={labels[name]}
      aria-pressed={on}
      disabled={disabled || !state.editable}
      // Keeps the selection in the document.
      onMouseDown={(e) => e.preventDefault()}
      onClick={run}
    >
      <Icon name={name} />
    </button>
  );
  const select = (
    label: string,
    value: string,
    options: [string, string][],
    change: (value: string) => void,
  ) => (
    <select
      title={label}
      aria-label={label}
      value={value}
      disabled={!state.editable}
      onChange={(e) => change(e.target.value)}
    >
      {value && !options.some(([v]) => v === value) && <option value={value}>{value}</option>}
      {options.map(([v, text]) => (
        <option key={v} value={v}>
          {text}
        </option>
      ))}
    </select>
  );
  const color = (name: 'color' | 'highlight', change: (value: string) => void) => (
    <label className="docxwell-color" title={labels[name]}>
      <span aria-hidden="true" style={{ borderColor: state[name] }}>
        {name === 'color' ? 'A' : '▨'}
      </span>
      <input
        type="color"
        aria-label={labels[name]}
        value={/^#[\da-f]{6}$/i.test(state[name]) ? state[name] : '#000000'}
        disabled={!state.editable}
        onChange={(e) => change(e.target.value)}
      />
    </label>
  );

  return (
    <div className="docxwell-toolbar" role="toolbar" aria-label={labels.toolbar}>
      {children}
      {button('undo', () => chain().undo().run(), undefined, !state.undo)}
      {button('redo', () => chain().redo().run(), undefined, !state.redo)}
      <hr />
      {select(
        labels.style,
        state.styleId,
        [['', labels.normal], ...styles.map((s): [string, string] => [s.id, s.name])],
        (v) =>
          chain()
            .setDocxStyle(v || null)
            .run(),
      )}
      {select(
        labels.font,
        state.font,
        [['', labels.default], ...FONTS.map((f): [string, string] => [f, f])],
        (v) => (v ? chain().setFontFamily(v).run() : chain().unsetFontFamily().run()),
      )}
      {select(
        labels.size,
        state.size,
        [['', labels.default], ...SIZES.map((s): [string, string] => [String(s), String(s)])],
        (v) => (v ? chain().setFontSize(`${v}pt`).run() : chain().unsetFontSize().run()),
      )}
      <hr />
      {button('bold', () => chain().toggleBold().run(), state.bold)}
      {button('italic', () => chain().toggleItalic().run(), state.italic)}
      {button('underline', () => chain().toggleUnderline().run(), state.underline)}
      {button('strike', () => chain().toggleStrike().run(), state.strike)}
      {color('color', (v) => editor.commands.setColor(v))}
      {color('highlight', (v) => editor.commands.setHighlight({ color: v }))}
      {button('clear', () => chain().unsetAllMarks().run())}
      <hr />
      {(['left', 'center', 'right', 'justify'] as const).map((align) => (
        <span key={align}>
          {button(align, () => chain().setDocxAlign(align).run(), state.align === align)}
        </span>
      ))}
      <hr />
      {button('bullets', () => chain().toggleDocxList('bullet').run(), state.list === 'bullet')}
      {button('numbers', () => chain().toggleDocxList('decimal').run(), state.list === 'decimal')}
      {button('outdent', () => chain().changeDocxIndent(-1).run())}
      {button('indent', () => chain().changeDocxIndent(1).run())}
      <hr />
      <span className="docxwell-popover-anchor">
        {button('link', () => setLinkOpen(!linkOpen), state.link)}
        {linkOpen && <LinkForm editor={editor} labels={labels} close={() => setLinkOpen(false)} />}
      </span>
      {button('image', () => fileInput.current?.click())}
      <input
        ref={fileInput}
        type="file"
        hidden
        accept="image/png,image/jpeg,image/gif,image/bmp"
        onChange={async (e) => {
          const input = e.currentTarget;
          const file = input.files?.[0];
          input.value = '';
          if (!file) return;
          const image = await readImage(file).catch(() => null);
          if (image)
            chain()
              .insertDocxImage({ ...image, alt: file.name })
              .run();
        }}
      />
      {button('table', () => chain().insertTable({ rows: 3, cols: 3, withHeaderRow: false }).run())}
      {button('pageBreak', () => chain().insertDocxPageBreak().run())}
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
    if (!isSafeHref(url)) {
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
      className="docxwell-popover"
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
