import { normalize } from './normalize.js';
import { type Numbering, parseNumbering } from './numbering.js';
import { OpcPackage } from './package.js';
import { Reader, type Stored } from './reader.js';
import { parseStyles, type StyleSheet } from './styles.js';
import { blankPackage } from './template.js';
import {
  type DocNode,
  DocxError,
  type OpenOptions,
  type PageSetup,
  type SaveResult,
} from './types.js';
import { Writer } from './writer.js';
import { child, elements, h, type XmlElement } from './xml.js';

/**
 * An open DOCX file. Keep it for as long as the content is being edited: it holds every part
 * of the file that the editor does not show, and `save` needs those to write a complete file.
 */
export class DocxDocument {
  /** The content as opened. Pass an edited copy to `save`. */
  readonly content: DocNode;
  readonly styles: StyleSheet;
  readonly numbering: Numbering;
  readonly page: PageSetup;
  private readonly store: ReadonlyMap<string, Stored>;
  private readonly root: XmlElement;
  private readonly body: XmlElement;

  /** @internal Use `openDocx` or `createDocx`. */
  constructor(
    private readonly pkg: OpcPackage,
    private readonly part: string,
  ) {
    const root = pkg.xml(part);
    const body = child(root, 'w:body');
    if (!root || !body) throw new DocxError('The file has no Word document inside');
    this.root = root;
    this.body = body;
    const read = (kind: string) => {
      const path = pkg.related(part, kind);
      return path ? pkg.xml(path) : undefined;
    };
    this.styles = parseStyles(read('styles'), read('theme'));
    this.numbering = parseNumbering(read('numbering'));
    this.page = pageSetup(child(body, 'w:sectPr'));
    const reader = new Reader(pkg, part, this.styles);
    this.content = reader.read(body);
    this.store = reader.store;
  }

  /**
   * Writes a DOCX file with `content` as its body. Accepts what the Docxwell editor produces
   * and the JSON of a standard Tiptap document. The open document is not changed, so it can be
   * saved any number of times.
   */
  save(content: DocNode = this.content): SaveResult {
    const warnings: string[] = [];
    const pkg = this.pkg.copy();
    const writer = new Writer(
      pkg,
      this.part,
      this.store,
      this.styles,
      this.numbering,
      this.root,
      warnings,
    );
    const blocks = writer.write(normalize(content, warnings));
    if (blocks.at(-1)?.name !== 'w:p') blocks.push(h('w:p'));
    const section = child(this.body, 'w:sectPr');
    const body: XmlElement = {
      ...this.body,
      children: section ? [...blocks, section] : blocks,
    };
    pkg.setXml(this.part, {
      ...this.root,
      attrs: { 'xmlns:r': R, ...this.root.attrs },
      children: elements(this.root).map((c) => (c === this.body ? body : c)),
    });
    return { bytes: pkg.zip(), warnings: [...new Set(warnings)] };
  }
}

const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

function pageSetup(sectPr: XmlElement | undefined): PageSetup {
  const size = child(sectPr, 'w:pgSz')?.attrs ?? {};
  const margin = child(sectPr, 'w:pgMar')?.attrs ?? {};
  const points = (v: string | undefined, fallback: number) => {
    const n = Number(v ?? Number.NaN);
    // Negative margins mean "exactly this, even if the header is taller".
    return Number.isFinite(n) ? Math.abs(n) / 20 : fallback;
  };
  return {
    width: points(size['w:w'], 595.3) || 595.3,
    height: points(size['w:h'], 841.9) || 841.9,
    margin: {
      top: points(margin['w:top'], 72),
      right: points(margin['w:right'], 72),
      bottom: points(margin['w:bottom'], 72),
      left: points(margin['w:left'], 72),
    },
  };
}

export type DocxInput = Uint8Array | ArrayBuffer;

/** Opens a DOCX file. Throws `DocxError` when the file is not one, or is unsafe to open. */
export function openDocx(input: DocxInput, options?: OpenOptions): DocxDocument {
  const bytes = input instanceof Uint8Array ? input : new Uint8Array(input);
  const pkg = OpcPackage.open(bytes, options);
  const part = pkg.related('', 'officeDocument');
  if (!part || !pkg.has(part)) throw new DocxError('The file has no Word document inside');
  return new DocxDocument(pkg, part);
}

/** Creates a blank A4 document. */
export function createDocx(): DocxDocument {
  return new DocxDocument(blankPackage(), 'word/document.xml');
}
