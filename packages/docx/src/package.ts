import { type UnzipFileInfo, unzipSync, type Zippable, zipSync } from 'fflate';
import { DocxError, type OpenOptions } from './types.js';
import { childrenNamed, h, parseXml, toXmlFile, type XmlElement } from './xml.js';

const REL_NS = 'http://schemas.openxmlformats.org/package/2006/relationships';
const TYPES = '[Content_Types].xml';

export interface Relationship {
  id: string;
  type: string;
  target: string;
  external: boolean;
}

function decodeText(bytes: Uint8Array): string {
  if (bytes[0] === 0xff && bytes[1] === 0xfe) return new TextDecoder('utf-16le').decode(bytes);
  if (bytes[0] === 0xfe && bytes[1] === 0xff) return new TextDecoder('utf-16be').decode(bytes);
  return new TextDecoder().decode(bytes);
}

function resolvePath(base: string, target: string): string {
  const parts = target.startsWith('/') ? [] : base.split('/').slice(0, -1);
  for (const part of target.split('/')) {
    if (part === '..') parts.pop();
    else if (part && part !== '.') parts.push(part);
  }
  return parts.join('/');
}

const relsPath = (part: string) => part.replace(/([^/]*)$/, '_rels/$1.rels');

/** The zip container of a DOCX file. Parts nobody writes to keep their original bytes. */
export class OpcPackage {
  private constructor(private readonly parts: Map<string, Uint8Array>) {}

  static open(bytes: Uint8Array, options: OpenOptions = {}): OpcPackage {
    const { maxUncompressedSize = 200 * 1024 * 1024, maxFiles = 10_000 } = options;
    if (bytes[0] === 0xd0 && bytes[1] === 0xcf) {
      throw new DocxError('This is a password-protected file or an old .doc file, not a .docx');
    }
    let total = 0;
    let count = 0;
    // The output buffer is sized from the zip header, so checking the header bounds memory use.
    const filter = (file: UnzipFileInfo) => {
      if (file.name.endsWith('/') || file.name === '__proto__') return false;
      total += file.originalSize;
      count += 1;
      if (total > maxUncompressedSize || count > maxFiles) {
        throw new DocxError('The file is too large to open safely');
      }
      return true;
    };
    try {
      return new OpcPackage(new Map(Object.entries(unzipSync(bytes, { filter }))));
    } catch (error) {
      if (error instanceof DocxError) throw error;
      throw new DocxError('Not a valid .docx file', { cause: error });
    }
  }

  static fromParts(parts: Record<string, string>): OpcPackage {
    const encoder = new TextEncoder();
    return new OpcPackage(
      new Map(Object.entries(parts).map(([name, text]) => [name, encoder.encode(text)])),
    );
  }

  copy(): OpcPackage {
    return new OpcPackage(new Map(this.parts));
  }

  get(path: string): Uint8Array | undefined {
    return this.parts.get(path);
  }

  has(path: string): boolean {
    return this.parts.has(path);
  }

  set(path: string, bytes: Uint8Array) {
    this.parts.set(path, bytes);
  }

  xml(path: string): XmlElement | undefined {
    const bytes = this.parts.get(path);
    return bytes && parseXml(decodeText(bytes));
  }

  setXml(path: string, root: XmlElement) {
    this.parts.set(path, new TextEncoder().encode(toXmlFile(root)));
  }

  rels(part: string): Relationship[] {
    return childrenNamed(this.xml(relsPath(part)), 'Relationship').map((r) => ({
      id: r.attrs.Id ?? '',
      type: r.attrs.Type ?? '',
      target: r.attrs.Target ?? '',
      external: r.attrs.TargetMode === 'External',
    }));
  }

  /** The path of the first part that `part` relates to with this kind, such as `styles`. */
  related(part: string, kind: string): string | undefined {
    const rel = this.rels(part).find((r) => !r.external && r.type.endsWith(`/${kind}`));
    return rel && resolvePath(part, rel.target);
  }

  resolve(part: string, rel: Relationship): string {
    return resolvePath(part, rel.target);
  }

  addRel(part: string, kind: string, target: string, external = false): string {
    const path = relsPath(part);
    const root = this.xml(path) ?? h('Relationships', { xmlns: REL_NS });
    const used = new Set(childrenNamed(root, 'Relationship').map((r) => r.attrs.Id));
    let n = used.size + 1;
    while (used.has(`rId${n}`)) n++;
    // Strict files use other relationship URIs, so follow the ones already in the package.
    const main = this.rels('').find((r) => r.type.endsWith('/officeDocument'))!.type;
    root.children.push(
      h('Relationship', {
        Id: `rId${n}`,
        Type: main.replace(/officeDocument$/, kind),
        Target: target,
        TargetMode: external ? 'External' : null,
      }),
    );
    this.setXml(path, root);
    return `rId${n}`;
  }

  /** Adds a part next to `owner`, with its relationship and content type. */
  addPart(owner: string, kind: string, path: string, body: Uint8Array | XmlElement, type: string) {
    if (body instanceof Uint8Array) this.set(path, body);
    else this.setXml(path, body);
    const types = this.xml(TYPES)!;
    const ext = path.split('.').pop()!.toLowerCase();
    const isDefault = childrenNamed(types, 'Default').find(
      (d) => d.attrs.Extension?.toLowerCase() === ext,
    );
    if (body instanceof Uint8Array && !isDefault) {
      types.children.unshift(h('Default', { Extension: ext, ContentType: type }));
    } else if (isDefault?.attrs.ContentType !== type) {
      types.children.push(h('Override', { PartName: `/${path}`, ContentType: type }));
    }
    this.setXml(TYPES, types);
    return this.addRel(owner, kind, `/${path}`);
  }

  zip(): Uint8Array {
    const files: Zippable = {};
    const names = [...this.parts.keys()].sort((a, b) => Number(b === TYPES) - Number(a === TYPES));
    for (const name of names) files[name] = this.parts.get(name)!;
    // A fixed date makes the output reproducible.
    return zipSync(files, { level: 6, mtime: new Date(1980, 0, 1) });
  }
}
