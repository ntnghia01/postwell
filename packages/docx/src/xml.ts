import { DocxError } from './types.js';

export interface XmlElement {
  name: string;
  attrs: Record<string, string>;
  children: XmlNode[];
}
export type XmlNode = XmlElement | string;

const MAX_DEPTH = 512;

/** Files may bind any prefix to these namespaces; the rest of the code relies on these ones. */
const CANONICAL: Record<string, string> = {
  'http://schemas.openxmlformats.org/wordprocessingml/2006/main': 'w',
  'http://purl.oclc.org/ooxml/wordprocessingml/main': 'w',
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships': 'r',
  'http://purl.oclc.org/ooxml/officeDocument/relationships': 'r',
  'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing': 'wp',
  'http://purl.oclc.org/ooxml/drawingml/wordprocessingDrawing': 'wp',
  'http://schemas.openxmlformats.org/drawingml/2006/main': 'a',
  'http://purl.oclc.org/ooxml/drawingml/main': 'a',
  'http://schemas.openxmlformats.org/drawingml/2006/picture': 'pic',
  'http://purl.oclc.org/ooxml/drawingml/picture': 'pic',
};

const ENTITIES: Record<string, string> = { lt: '<', gt: '>', amp: '&', quot: '"', apos: "'" };

function decode(text: string): string {
  if (!text.includes('&')) return text;
  return text.replace(/&(#x[\da-f]+|#\d+|\w+);/gi, (whole, body: string) => {
    if (body[0] !== '#') return ENTITIES[body] ?? whole;
    const hex = body[1] === 'x' || body[1] === 'X';
    const code = Number.parseInt(body.slice(hex ? 2 : 1), hex ? 16 : 10);
    return code <= 0x10ffff ? String.fromCodePoint(code) : '';
  });
}

function localScope(attrs: Record<string, string>, parent: Map<string, string>) {
  let scope = parent;
  for (const [name, value] of Object.entries(attrs)) {
    if (name !== 'xmlns' && !name.startsWith('xmlns:')) continue;
    if (scope === parent) scope = new Map(parent);
    scope.set(name === 'xmlns' ? '' : name.slice(6), value);
  }
  return scope;
}

function canonicalName(name: string, scope: Map<string, string>, isAttr: boolean): string {
  const colon = name.indexOf(':');
  const prefix = colon < 0 ? '' : name.slice(0, colon);
  if (isAttr && prefix === 'xmlns') {
    const canon = CANONICAL[scope.get(name.slice(6)) ?? ''];
    return canon ? `xmlns:${canon}` : name;
  }
  if (isAttr && !prefix) {
    return name === 'xmlns' && CANONICAL[scope.get('') ?? '']
      ? `xmlns:${CANONICAL[scope.get('')!]}`
      : name;
  }
  const canon = CANONICAL[scope.get(prefix) ?? ''];
  return canon && canon !== prefix ? `${canon}:${name.slice(colon + 1)}` : name;
}

/**
 * A small non-validating XML parser. It refuses DOCTYPE, so entity expansion and external
 * entity attacks are not possible. Comments and processing instructions are dropped.
 */
export function parseXml(source: string): XmlElement {
  const text = source.replace(/\r\n?/g, '\n');
  const stack: { el: XmlElement; raw: string; scope: Map<string, string> }[] = [];
  let root: XmlElement | undefined;
  let pos = text.charCodeAt(0) === 0xfeff ? 1 : 0;

  const until = (token: string, from: number) => {
    const end = text.indexOf(token, from);
    if (end < 0) throw new DocxError('Malformed XML: unexpected end of file');
    return end;
  };

  while (pos < text.length) {
    const lt = text.indexOf('<', pos);
    const chunk = text.slice(pos, lt < 0 ? text.length : lt);
    if (chunk) {
      if (stack.length) stack.at(-1)!.el.children.push(decode(chunk));
      else if (chunk.trim()) throw new DocxError('Malformed XML: text outside the root element');
    }
    if (lt < 0) break;

    if (text.startsWith('<!--', lt)) {
      pos = until('-->', lt + 4) + 3;
    } else if (text.startsWith('<![CDATA[', lt)) {
      const end = until(']]>', lt + 9);
      stack.at(-1)?.el.children.push(text.slice(lt + 9, end));
      pos = end + 3;
    } else if (text[lt + 1] === '?') {
      pos = until('?>', lt + 2) + 2;
    } else if (text[lt + 1] === '!') {
      throw new DocxError('XML with a DOCTYPE is not allowed');
    } else if (text[lt + 1] === '/') {
      const end = until('>', lt + 2);
      const open = stack.pop();
      if (open?.raw !== text.slice(lt + 2, end).trim()) {
        throw new DocxError('Malformed XML: mismatched closing tag');
      }
      pos = end + 1;
    } else {
      const nameRe = /[^\s/>=<"']+/y;
      nameRe.lastIndex = lt + 1;
      const raw = nameRe.exec(text)?.[0];
      if (!raw) throw new DocxError('Malformed XML: bad tag');
      const attrRe = /\s*([^\s/>=<"']+)\s*=\s*(?:"([^"<]*)"|'([^'<]*)')/y;
      const rawAttrs: Record<string, string> = {};
      pos = lt + 1 + raw.length;
      for (;;) {
        attrRe.lastIndex = pos;
        const m = attrRe.exec(text);
        if (!m) break;
        rawAttrs[m[1]!] = decode((m[2] ?? m[3])!.replace(/[\n\t]/g, ' '));
        pos = attrRe.lastIndex;
      }
      const endRe = /\s*(\/?)>/y;
      endRe.lastIndex = pos;
      const close = endRe.exec(text);
      if (!close) throw new DocxError('Malformed XML: bad attribute');
      pos = endRe.lastIndex;

      const scope = localScope(rawAttrs, stack.at(-1)?.scope ?? new Map());
      const attrs: Record<string, string> = {};
      for (const [k, v] of Object.entries(rawAttrs)) attrs[canonicalName(k, scope, true)] = v;
      const el: XmlElement = { name: canonicalName(raw, scope, false), attrs, children: [] };
      const parent = stack.at(-1);
      if (parent) parent.el.children.push(el);
      else if (root) throw new DocxError('Malformed XML: more than one root element');
      else root = el;
      if (!close[1]) {
        if (stack.length >= MAX_DEPTH) throw new DocxError('XML is nested too deeply');
        stack.push({ el, raw, scope });
      }
    }
  }
  if (!root || stack.length) throw new DocxError('Malformed XML: unexpected end of file');
  return root;
}

// Characters that XML 1.0 cannot represent, including unpaired surrogates.
const INVALID =
  // biome-ignore lint/suspicious/noControlCharactersInRegex: these are the characters to remove
  /[\u0000-\u0008\u000b\u000c\u000e-\u001f\ufffe\uffff]|[\ud800-\udbff](?![\udc00-\udfff])|(?<![\ud800-\udbff])[\udc00-\udfff]/g;

const ESCAPES: Record<string, string> = {
  '&': '&amp;',
  '<': '&lt;',
  '>': '&gt;',
  '"': '&quot;',
  '\n': '&#10;',
  '\t': '&#9;',
  '\r': '&#13;',
};

export function serialize(node: XmlNode): string {
  const out: string[] = [];
  const write = (n: XmlNode) => {
    if (typeof n === 'string') {
      out.push(n.replace(INVALID, '').replace(/[&<>\r]/g, (c) => ESCAPES[c]!));
      return;
    }
    out.push('<', n.name);
    for (const [k, v] of Object.entries(n.attrs)) {
      out.push(
        ' ',
        k,
        '="',
        v.replace(INVALID, '').replace(/[&<>"\n\t\r]/g, (c) => ESCAPES[c]!),
        '"',
      );
    }
    if (n.children.length === 0) {
      out.push('/>');
      return;
    }
    out.push('>');
    n.children.forEach(write);
    out.push('</', n.name, '>');
  };
  write(node);
  return out.join('');
}

export const toXmlFile = (root: XmlElement) =>
  `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n${serialize(root)}`;

export const isEl = (n: XmlNode): n is XmlElement => typeof n !== 'string';

export function h(
  name: string,
  attrs: Record<string, string | number | null | undefined> = {},
  ...children: (XmlNode | null | undefined | false)[]
): XmlElement {
  const clean: Record<string, string> = {};
  for (const [k, v] of Object.entries(attrs)) if (v != null) clean[k] = String(v);
  return {
    name,
    attrs: clean,
    children: children.filter((c): c is XmlNode => c != null && c !== false),
  };
}

export const elements = (el?: XmlElement): XmlElement[] => el?.children.filter(isEl) ?? [];

export const child = (el: XmlElement | undefined, name: string): XmlElement | undefined =>
  el?.children.find((c): c is XmlElement => isEl(c) && c.name === name);

export const childrenNamed = (el: XmlElement | undefined, name: string): XmlElement[] =>
  elements(el).filter((c) => c.name === name);

/** The `w:val` of a child element. */
export const val = (el: XmlElement | undefined, name: string): string | undefined =>
  child(el, name)?.attrs['w:val'];

export function* descendants(el: XmlElement): Generator<XmlElement> {
  yield el;
  for (const c of el.children) if (isEl(c)) yield* descendants(c);
}

export const find = (el: XmlElement, name: string): XmlElement | undefined => {
  for (const d of descendants(el)) if (d.name === name) return d;
  return undefined;
};

export const clone = (el: XmlElement): XmlElement => structuredClone(el);

export const removeChild = (parent: XmlElement, name: string) => {
  parent.children = parent.children.filter((c) => !isEl(c) || c.name !== name);
};

/** Replaces or inserts a child at the position the OOXML schema `order` demands. */
export function setChild(parent: XmlElement, el: XmlElement, order: readonly string[]) {
  removeChild(parent, el.name);
  const rank = order.indexOf(el.name);
  const at = parent.children.findIndex((c) => isEl(c) && order.indexOf(c.name) > rank);
  if (at < 0) parent.children.push(el);
  else parent.children.splice(at, 0, el);
}

/** An on/off property: a present element is on unless its value says otherwise. */
export function toggle(parent: XmlElement | undefined, name: string): boolean | null {
  const el = child(parent, name);
  if (!el) return null;
  return !['0', 'false', 'off'].includes(el.attrs['w:val'] ?? '1');
}
