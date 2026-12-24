import { type Extensions, getSchema, type JSONContent } from '@tiptap/core';
import { type DOMOutputSpec, type Mark, Node } from '@tiptap/pm/model';
import { postExtensions } from './kit.js';

const VOID = /^(area|br|col|embed|hr|img|input|source|track|wbr)$/;
const ESCAPES: Record<string, string> = { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' };
const escapeHtml = (text: string) => text.replace(/[&<>"]/g, (c) => ESCAPES[c]!);

/** Writes what ProseMirror's DOMSerializer would build, without needing a DOM. */
function write(spec: DOMOutputSpec, inner: string): string {
  if (typeof spec === 'string') return escapeHtml(spec);
  if (!Array.isArray(spec)) throw new Error('renderPost needs renderHTML to return an array');
  const [tag, ...rest] = spec as [string, ...any[]];
  const hasAttributes = rest[0] && typeof rest[0] === 'object' && !Array.isArray(rest[0]);
  const attributes = Object.entries(hasAttributes ? rest.shift() : {})
    .filter(([, value]) => value != null)
    .map(([name, value]) => ` ${name}="${escapeHtml(String(value))}"`)
    .join('');
  const open = `<${tag}${attributes}>`;
  if (VOID.test(tag)) return open;
  return `${open}${rest.map((part) => (part === 0 ? inner : write(part, inner))).join('')}</${tag}>`;
}

function writeNodes(nodes: readonly Node[], skip = 0): string {
  let html = '';
  for (let i = 0; i < nodes.length; ) {
    const node = nodes[i]!;
    const mark: Mark | undefined = node.marks[skip];
    if (!mark) {
      html += node.isText
        ? escapeHtml(node.text!)
        : write(node.type.spec.toDOM!(node), writeNodes(node.content.content));
      i++;
      continue;
    }
    // Neighbors with the same mark share one element.
    let end = i + 1;
    while (end < nodes.length && nodes[end]!.marks[skip]?.eq(mark)) end++;
    html += write(
      mark.type.spec.toDOM!(mark, node.isInline),
      writeNodes(nodes.slice(i, end), skip + 1),
    );
    i = end;
  }
  return html;
}

/** The HTML of a document node. Empty paragraphs at the end are left out. */
export function toHTML(doc: Node): string {
  let end = doc.childCount;
  while (end > 0 && isEmptyParagraph(doc.child(end - 1))) end--;
  return writeNodes(doc.content.content.slice(0, end));
}

const isEmptyParagraph = (node: Node) => node.type.name === 'paragraph' && !node.childCount;

/**
 * Turns the JSON of a post into HTML. It needs no DOM, so it runs on a server too.
 *
 * Only known nodes, marks and attributes are written and all text is escaped, so the result is
 * safe to show even when the JSON comes from an untrusted client. Throws when the JSON is not a
 * valid post. Pass the same `extensions` as the editor.
 */
export function renderPost(json: JSONContent, extensions: Extensions = postExtensions()): string {
  const doc = Node.fromJSON(getSchema(extensions), json);
  doc.check();
  return toHTML(doc);
}
