import {
  type Align,
  createListCounter,
  type DocxDocument,
  type DocxStyle,
  getListDefinition,
  newListId,
  type ParagraphAttrs,
  paragraphCss,
} from '@postwell/docx';
import { type CommandProps, InputRule, mergeAttributes, Node } from '@tiptap/core';
import type { Node as PMNode } from '@tiptap/pm/model';
import { type EditorState, Plugin, PluginKey, type Transaction } from '@tiptap/pm/state';
import { Decoration, DecorationSet } from '@tiptap/pm/view';

declare module '@tiptap/core' {
  interface Commands<ReturnType> {
    docxParagraph: {
      /** Applies a paragraph style. `null` is the document's default style. */
      setDocxStyle: (styleId: string | null) => ReturnType;
      /** Applies the document's own heading style for this level. `null` removes the heading. */
      setDocxHeading: (level: number | null) => ReturnType;
      setDocxAlign: (align: Align | null) => ReturnType;
      toggleDocxList: (kind: 'bullet' | 'decimal') => ReturnType;
      /** Moves list items a level, and other paragraphs half an inch. */
      changeDocxIndent: (direction: 1 | -1) => ReturnType;
    };
  }
}

const ALIGNMENTS: unknown[] = ['left', 'center', 'right', 'justify'];
const isAlign = (v: unknown) => ALIGNMENTS.includes(v);
const isNumber = (v: unknown) => typeof v === 'number' && Number.isFinite(v);
const isString = (v: unknown) => typeof v === 'string';

/** Attributes with a check, because pasted HTML can hold anything. */
const ATTRS: Record<keyof ParagraphAttrs | 'docxRef', (v: unknown) => boolean> = {
  styleId: isString,
  align: isAlign,
  numId: isString,
  level: (v) => Number.isInteger(v) && (v as number) >= 0 && (v as number) < 9,
  indentLeft: isNumber,
  indentRight: isNumber,
  indentFirstLine: isNumber,
  spaceBefore: isNumber,
  spaceAfter: isNumber,
  lineHeight: isNumber,
  pageBreakBefore: (v) => typeof v === 'boolean',
  docxRef: isString,
};

function readAttr(el: HTMLElement, key: keyof typeof ATTRS, document: DocxDocument): unknown {
  const data = el.getAttribute('data-docx-p');
  if (data) {
    try {
      const value = JSON.parse(data)[key];
      return ATTRS[key](value) ? value : null;
    } catch {
      return null;
    }
  }
  if (key === 'align') return isAlign(el.style.textAlign) ? el.style.textAlign : null;
  if (key === 'styleId') {
    const level = /^H([1-6])$/.exec(el.tagName)?.[1];
    return level ? headingStyleId(document, Number(level)) : null;
  }
  return null;
}

export function headingStyleId(document: DocxDocument, level: number): string {
  const styles = Object.values(document.styles.styles).filter((s) => s.type === 'paragraph');
  const named = styles.find((s) => s.name.toLowerCase() === `heading ${level}`);
  return (named ?? styles.find((s) => s.headingLevel === level))?.id ?? `Heading${level}`;
}

const styleOf = (document: DocxDocument, id: string | null): DocxStyle | undefined => {
  const { styles } = document.styles;
  if (id != null) return Object.hasOwn(styles, id) ? styles[id] : undefined;
  return Object.values(styles).find((s) => s.type === 'paragraph' && s.isDefault);
};

export function headingLevel(document: DocxDocument, styleId: string | null): number | null {
  const style = styleOf(document, styleId);
  if (style) return style.headingLevel;
  return Number(/^Heading([1-6])$/.exec(styleId ?? '')?.[1]) || null;
}

/** The list a paragraph belongs to, directly or through its style. */
export function listOf(document: DocxDocument, attrs: Record<string, any>) {
  if (attrs.numId === '0') return null;
  const style = attrs.numId ? undefined : styleOf(document, attrs.styleId);
  const numId: string | null = attrs.numId ?? style?.numId ?? null;
  const level: number = attrs.numId ? (attrs.level ?? 0) : (style?.numLevel ?? 0);
  const format = getListDefinition(document.numbering, numId)?.levels[level]?.format;
  if (!numId || numId === '0' || !format) return null;
  return { numId, level, kind: format === 'bullet' ? ('bullet' as const) : ('decimal' as const) };
}

function selectedParagraphs(state: EditorState, tr: Transaction) {
  const found = new Map<number, PMNode>();
  for (const { $from, $to } of tr.selection.ranges) {
    tr.doc.nodesBetween($from.pos, $to.pos, (node, pos) => {
      if (node.type === state.schema.nodes.paragraph) found.set(pos, node);
    });
  }
  return [...found].map(([pos, node]) => ({ pos, node }));
}

function update({ state, tr, dispatch }: CommandProps, change: (node: PMNode) => object | null) {
  let changed = false;
  for (const { pos, node } of selectedParagraphs(state, tr)) {
    const attrs = change(node);
    if (!attrs) continue;
    changed = true;
    if (dispatch) tr.setNodeMarkup(pos, undefined, { ...node.attrs, ...attrs });
  }
  return changed;
}

/** Attributes that take a paragraph out of its list, even when its style has numbering. */
const withoutList = (document: DocxDocument, attrs: Record<string, any>) => ({
  numId: styleOf(document, attrs.styleId)?.numId ? '0' : null,
  level: styleOf(document, attrs.styleId)?.numId ? 0 : null,
  indentLeft: null,
  indentFirstLine: null,
});

function listDecorations(document: DocxDocument, doc: PMNode): DecorationSet {
  const next = createListCounter(document.numbering);
  const decorations: Decoration[] = [];
  doc.descendants((node, pos) => {
    if (node.type.name !== 'paragraph') return !node.isTextblock;
    const list = listOf(document, node.attrs);
    const label = list && next(list.numId, list.level);
    if (!list || !label) return false;
    // Indents of a list set by a style come from the style, as in Word.
    const own = node.attrs.numId ? undefined : styleOf(document, node.attrs.styleId)?.css;
    const left = node.attrs.indentLeft ?? (own?.['margin-left'] ? null : label.left);
    const first = node.attrs.indentFirstLine ?? (own?.['text-indent'] ? null : -label.hanging);
    const css = paragraphCss({ indentLeft: left, indentFirstLine: first });
    const hanging = css['text-indent'] ?? own?.['text-indent'] ?? '0pt';
    const style = Object.entries(css).map(([k, v]) => `${k}:${v}`);
    decorations.push(
      Decoration.node(pos, pos + node.nodeSize, {
        'data-marker': label.text,
        style: [...style, `--docx-hanging:calc(-1 * ${hanging})`].join(';'),
      }),
    );
    return false;
  });
  return DecorationSet.create(doc, decorations);
}

export const DocxParagraph = Node.create<{ document: DocxDocument }>({
  name: 'paragraph',
  priority: 1000,
  group: 'block',
  content: 'inline*',

  addAttributes() {
    const { document } = this.options;
    return Object.fromEntries(
      (Object.keys(ATTRS) as (keyof typeof ATTRS)[]).map((key) => [
        key,
        {
          default: null,
          rendered: false,
          keepOnSplit: key !== 'pageBreakBefore',
          parseHTML: (el: HTMLElement) => readAttr(el, key, document),
        },
      ]),
    );
  },

  parseHTML() {
    return ['p', 'h1', 'h2', 'h3', 'h4', 'h5', 'h6'].map((tag) => ({ tag }));
  },

  renderHTML({ node, HTMLAttributes }) {
    const set = Object.fromEntries(Object.entries(node.attrs).filter(([, v]) => v != null));
    const level = headingLevel(this.options.document, node.attrs.styleId);
    const css = Object.entries(paragraphCss(node.attrs)).map(([k, v]) => `${k}:${v}`);
    return [
      level ? `h${level}` : 'p',
      mergeAttributes(HTMLAttributes, {
        'data-docx-p': JSON.stringify(set),
        'data-style': node.attrs.styleId,
        'data-page-break-before': node.attrs.pageBreakBefore ? '' : null,
        style: css.length ? css.join(';') : null,
      }),
      0,
    ];
  },

  addCommands() {
    const { document } = this.options;
    return {
      setDocxStyle: (styleId) => (props) => update(props, () => ({ styleId })),
      setDocxHeading:
        (level) =>
        ({ commands }) =>
          commands.setDocxStyle(level ? headingStyleId(document, level) : null),
      setDocxAlign: (align) => (props) => update(props, () => ({ align })),
      toggleDocxList: (kind) => (props) => {
        const paragraphs = selectedParagraphs(props.state, props.tr);
        const first = paragraphs[0];
        if (!first) return false;
        if (paragraphs.every(({ node }) => listOf(document, node.attrs)?.kind === kind)) {
          return update(props, (node) => withoutList(document, node.attrs));
        }
        // Continue the list right above, so that numbers run on.
        const above = props.tr.doc.resolve(first.pos).nodeBefore;
        const previous = above?.type.name === 'paragraph' ? listOf(document, above.attrs) : null;
        const numId = previous?.kind === kind ? previous.numId : newListId(kind);
        return update(props, (node) => ({
          numId,
          level: listOf(document, node.attrs)?.level ?? 0,
          indentLeft: null,
          indentFirstLine: null,
        }));
      },
      changeDocxIndent: (direction) => (props) =>
        update(props, (node) => {
          const list = listOf(document, node.attrs);
          if (list) {
            const level = list.level + direction;
            if (level < 0 || level > 8) return null;
            return { numId: list.numId, level, indentLeft: null, indentFirstLine: null };
          }
          const inherited = Number.parseFloat(
            styleOf(document, node.attrs.styleId)?.css['margin-left'] ?? '0',
          );
          const now: number = node.attrs.indentLeft ?? inherited;
          const indentLeft = Math.max(0, now + direction * 36);
          return indentLeft === now ? null : { indentLeft };
        }),
    };
  },

  addKeyboardShortcuts() {
    const { document } = this.options;
    const caret = () => {
      const { empty, $from } = this.editor.state.selection;
      return empty && $from.parent.type.name === 'paragraph' ? $from : null;
    };
    const leaveList = (attrs: Record<string, any>) =>
      this.editor.commands.updateAttributes('paragraph', withoutList(document, attrs));
    return {
      'Mod-Alt-0': () => this.editor.commands.setDocxHeading(null),
      ...Object.fromEntries(
        [1, 2, 3, 4, 5, 6].map((n) => [
          `Mod-Alt-${n}`,
          () => this.editor.commands.setDocxHeading(n),
        ]),
      ),
      'Mod-Shift-7': () => this.editor.commands.toggleDocxList('decimal'),
      'Mod-Shift-8': () => this.editor.commands.toggleDocxList('bullet'),
      Enter: () => {
        const $from = caret();
        if (!$from) return false;
        const { attrs, content } = $from.parent;
        const list = listOf(document, attrs);
        if (list && content.size === 0) {
          return list.level > 0 ? this.editor.commands.changeDocxIndent(-1) : leaveList(attrs);
        }
        if ($from.parentOffset < content.size || content.size === 0) return false;
        const style = styleOf(document, attrs.styleId);
        const next = style ? style.next : headingLevel(document, attrs.styleId) ? '' : null;
        if (next == null || next === attrs.styleId) return false;
        const isDefault = !next || styleOf(document, next)?.isDefault;
        const blank = Object.fromEntries(Object.keys(ATTRS).map((k) => [k, null]));
        return this.editor
          .chain()
          .splitBlock({ keepMarks: false })
          .updateAttributes('paragraph', { ...blank, styleId: isDefault ? null : next })
          .run();
      },
      Backspace: () => {
        const $from = caret();
        if ($from?.parentOffset !== 0) return false;
        const { attrs } = $from.parent;
        return listOf(document, attrs) ? leaveList(attrs) : false;
      },
      Tab: () => {
        const $from = caret();
        const inList = selectedParagraphs(this.editor.state, this.editor.state.tr).some(
          ({ node }) => listOf(document, node.attrs),
        );
        // In a table, Tab moves to the next cell, except at the start of a list item.
        if (this.editor.isActive('table') && !(inList && $from?.parentOffset === 0)) return false;
        if (inList && (!$from || $from.parentOffset === 0)) {
          this.editor.commands.changeDocxIndent(1);
          return true;
        }
        return this.editor.commands.insertContent({ type: 'text', text: '\t' });
      },
      'Shift-Tab': () => {
        if (this.editor.isActive('table') && caret()?.parentOffset !== 0) return false;
        const { attrs } = this.editor.state.selection.$from.parent;
        if (this.editor.isActive('table') && !listOf(document, attrs)) return false;
        return this.editor.commands.changeDocxIndent(-1);
      },
    };
  },

  addInputRules() {
    const { document } = this.options;
    const rule = (find: RegExp, attrs: (match: RegExpMatchArray) => object) =>
      new InputRule({
        find,
        handler: ({ state, range, match }) => {
          const { parent } = state.doc.resolve(range.from);
          if (parent.type.name !== 'paragraph' || listOf(document, parent.attrs)) return null;
          const pos = state.doc.resolve(range.from).before();
          state.tr.delete(range.from, range.to);
          state.tr.setNodeMarkup(pos, undefined, { ...parent.attrs, ...attrs(match) });
        },
      });
    return [
      rule(/^(#{1,6})\s$/, (m) => ({ styleId: headingStyleId(document, m[1]!.length) })),
      rule(/^[-*]\s$/, () => ({ numId: newListId('bullet'), level: 0 })),
      rule(/^1[.)]\s$/, () => ({ numId: newListId('decimal'), level: 0 })),
    ];
  },

  addProseMirrorPlugins() {
    const { document } = this.options;
    const key = new PluginKey<DecorationSet>('docxLists');
    return [
      new Plugin<DecorationSet>({
        key,
        state: {
          init: (_, state) => listDecorations(document, state.doc),
          apply: (tr, old) => (tr.docChanged ? listDecorations(document, tr.doc) : old),
        },
        props: {
          decorations: (state) => key.getState(state),
          transformPastedHTML: flattenLists,
        },
      }),
    ];
  },
});

/** Turns `<ul>` and `<ol>` from other programs into the flat list paragraphs used here. */
export function flattenLists(html: string): string {
  if (!/<[uo]l[\s>]/i.test(html)) return html;
  const doc = new DOMParser().parseFromString(html, 'text/html');
  const isList = (n: ChildNode): n is HTMLElement => n.nodeName === 'UL' || n.nodeName === 'OL';
  const isBlock = (n: ChildNode) => /^(P|DIV|H[1-6]|TABLE|BLOCKQUOTE|PRE)$/.test(n.nodeName);

  const flatten = (list: HTMLElement, level: number): globalThis.Node[] => {
    const numId = newListId(list.nodeName === 'OL' ? 'decimal' : 'bullet');
    return [...list.childNodes].flatMap((item) => {
      if (isList(item)) return flatten(item, level + 1);
      if (item.nodeName !== 'LI') return [];
      const out: globalThis.Node[] = [];
      let open: HTMLElement | null = null;
      let labelled = false;
      const paragraph = () => {
        const p = doc.createElement('p');
        const attrs = labelled ? { indentLeft: 36 * (level + 1) } : { numId, level };
        p.setAttribute('data-docx-p', JSON.stringify(attrs));
        labelled = true;
        out.push(p);
        return p;
      };
      for (const node of [...item.childNodes]) {
        if (isList(node)) {
          open = null;
          out.push(...flatten(node, Math.min(8, level + 1)));
        } else if (node.nodeName === 'TABLE') {
          open = null;
          out.push(node);
        } else if (isBlock(node)) {
          open = null;
          paragraph().append(...node.childNodes);
        } else if (open || node.textContent?.trim() || node.nodeName === 'IMG') {
          open ??= paragraph();
          open.append(node);
        }
      }
      return out;
    });
  };

  for (;;) {
    const list = doc.body.querySelector<HTMLElement>('ul, ol');
    if (!list) break;
    list.replaceWith(...flatten(list, 0));
  }
  return doc.body.innerHTML;
}
