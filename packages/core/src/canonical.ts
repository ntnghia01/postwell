import { hexFromCss } from './props.js';
import type { DocMark, DocNode } from './types.js';

const PARAGRAPH =
  'styleId align numId level indentLeft indentRight indentFirstLine spaceBefore spaceAfter lineHeight pageBreakBefore docxRef';
const CELL = 'colspan rowspan colwidth background docxRef';

/** The attributes that end up in the file. Everything else is ignored when comparing. */
const ATTRS: Record<string, string[]> = Object.fromEntries(
  Object.entries({
    paragraph: PARAGRAPH,
    table: 'docxRef',
    tableRow: 'docxRef',
    tableCell: CELL,
    tableHeader: CELL,
    image: 'docxRef src width height alt',
    docxInline: 'docxRef',
    docxBlock: 'docxRef',
    link: 'href',
    highlight: 'color',
    textStyle: 'color fontFamily fontSize backgroundColor',
    docxRun: 'docxRef',
  }).map(([k, v]) => [k, v.split(' ')]),
);

function attrsOf(type: string, attrs: Record<string, any> = {}) {
  const out: [string, unknown][] = [];
  for (const key of ATTRS[type] ?? []) {
    const v = attrs[key];
    if (v == null || ((key === 'colspan' || key === 'rowspan') && v === 1)) continue;
    // The picture of an existing image never changes, and its data is large.
    if (key === 'src' && attrs.docxRef) continue;
    // Browsers turn hex colors into rgb() when content is pasted.
    out.push([key, /color|background/i.test(key) ? (hexFromCss(v) ?? v) : v]);
  }
  return out;
}

export function canonicalMarks(marks: DocMark[] = []): string {
  return JSON.stringify(
    marks
      .map((m) => [m.type, attrsOf(m.type, m.attrs)] as const)
      .filter(([type, attrs]) => attrs.length || !['textStyle', 'docxRun'].includes(type))
      .sort(([a], [b]) => (a < b ? -1 : 1)),
  );
}

/** A string that is equal for nodes that would be saved the same way. */
export function canonical(node: DocNode): string {
  const parts: unknown[] = [];
  let last = null as { marks: string; text: string } | null;
  for (const c of node.content ?? []) {
    if (c.type === 'text') {
      const marks = canonicalMarks(c.marks);
      if (last?.marks === marks) last.text += c.text ?? '';
      else {
        last = { marks, text: c.text ?? '' };
        parts.push(last);
      }
    } else {
      last = null;
      parts.push(canonical(c));
    }
  }
  return JSON.stringify([
    node.type,
    attrsOf(node.type, node.attrs),
    canonicalMarks(node.marks),
    parts,
  ]);
}
