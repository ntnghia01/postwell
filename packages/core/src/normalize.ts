import { newListId } from './numbering.js';
import type { DocNode } from './types.js';

/**
 * Turns the nodes of a standard Tiptap document (headings, nested lists, quotes, code blocks)
 * into the flat paragraphs that Word uses. Nodes that are already flat pass through.
 */
export function normalize(doc: DocNode, warnings: string[]): DocNode[] {
  let lists = 0;

  const flat = (nodes: DocNode[] | undefined, extra: Record<string, any>): DocNode[] =>
    (nodes ?? []).flatMap((n) => block(n, extra));

  const list = (node: DocNode, extra: Record<string, any>, kind: 'bullet' | 'decimal') => {
    const level = extra.level == null ? 0 : Math.min(8, extra.level + 1);
    const start = kind === 'decimal' ? node.attrs?.start : undefined;
    const numId = newListId(kind, `n${++lists}`, start > 1 ? Number(start) : undefined);
    return (node.content ?? []).flatMap((item) => {
      const box =
        item.type === 'taskItem' ? { type: 'text', text: item.attrs?.checked ? '☑ ' : '☐ ' } : null;
      return (item.content ?? []).flatMap((part, i) => {
        if (i > 0) {
          // Later paragraphs of an item line up with its text, without a label.
          const nested = /List$/.test(part.type);
          return block(part, nested ? { level } : { indentLeft: 36 * (level + 1) });
        }
        const first = box ? { ...part, content: [box, ...(part.content ?? [])] } : part;
        return block(first, box ? { indentLeft: 36 * (level + 1) } : { numId, level });
      });
    });
  };

  const block = (node: DocNode, extra: Record<string, any>): DocNode[] => {
    const { textAlign, level, ...attrs } = node.attrs ?? {};
    const paragraph = (more: Record<string, any>, content = node.content): DocNode => ({
      type: 'paragraph',
      attrs: {
        ...(textAlign ? { align: textAlign } : {}),
        ...extra,
        ...Object.fromEntries(Object.entries(more).filter(([, v]) => v != null)),
      },
      content,
    });
    switch (node.type) {
      case 'paragraph':
        return [paragraph(level == null ? attrs : { ...attrs, level })];
      case 'heading':
        return [paragraph({ styleId: `Heading${Math.min(6, level ?? 1)}` })];
      case 'bulletList':
      case 'taskList':
        return list(node, extra, 'bullet');
      case 'orderedList':
        return list(node, extra, 'decimal');
      case 'blockquote':
        return flat(node.content, { ...extra, styleId: 'Quote' });
      case 'codeBlock': {
        const text = (node.content ?? []).map((n) => n.text ?? '').join('');
        return text
          .split('\n')
          .map((line) =>
            paragraph({ styleId: 'Code' }, line ? [{ type: 'text', text: line }] : []),
          );
      }
      case 'image':
        return [{ type: 'paragraph', attrs: extra, content: [node] }];
      case 'table':
        return [
          {
            ...node,
            content: node.content?.map((row) => ({
              ...row,
              content: row.content?.map((cell) => ({ ...cell, content: flat(cell.content, {}) })),
            })),
          },
        ];
      case 'horizontalRule':
      case 'docxBlock':
        return [node];
      default:
        warnings.push(`Unknown block "${node.type}" was saved as plain paragraphs`);
        if (node.content?.some((n) => n.type === 'text')) return [paragraph({})];
        return flat(node.content, extra);
    }
  };

  return flat(doc.content, {});
}
