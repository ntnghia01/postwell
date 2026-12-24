import { canonical, canonicalMarks } from './canonical.js';
import { fromDataUrl } from './media.js';
import { addListDefinition, type Numbering } from './numbering.js';
import type { OpcPackage } from './package.js';
import { buildParagraphProps, buildRunProps, hexFromCss, TCPR_ORDER } from './props.js';
import { isSafeHref, type Stored } from './reader.js';
import { builtInStyle, type StyleSheet } from './styles.js';
import type { DocMark, DocNode, ParagraphAttrs } from './types.js';
import {
  child,
  childrenNamed,
  clone,
  descendants,
  elements,
  h,
  isEl,
  removeChild,
  setChild,
  type XmlElement,
} from './xml.js';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const WP = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing';
const A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const PIC = 'http://schemas.openxmlformats.org/drawingml/2006/picture';
const CT = 'application/vnd.openxmlformats-officedocument.wordprocessingml';
const EMU_PER_PX = 9525;
const TWIPS_PER_PX = 15;
const DEFAULT_TABLE_PX = 602;

/** Things that must be unique in a document and so cannot be copied along with content. */
function stripIdentity(el: XmlElement): XmlElement {
  const copy = clone(el);
  const unique =
    /^w:(bookmark(Start|End)|commentRange(Start|End)|commentReference|perm(Start|End)|move(From|To)Range(Start|End))$/;
  for (const d of descendants(copy)) {
    d.children = d.children.filter((c) => !isEl(c) || !unique.test(c.name));
    for (const a of Object.keys(d.attrs)) if (/:(paraId|textId)$/.test(a)) delete d.attrs[a];
    if (d.name === 'w:sdtPr') removeChild(d, 'w:id');
  }
  return copy;
}

const isSection = (els: XmlElement[]) => !!child(child(els[0], 'w:pPr'), 'w:sectPr');

export class Writer {
  private readonly used = new Set<string>();
  /** How many more times each reference will be written. */
  private readonly remaining = new Map<string, number>();
  private readonly lists = new Map<string, string | null>();
  private readonly links = new Map<string, string>();
  private readonly media = new Map<string, string>();
  private readonly newStyles = new Set<string>();
  private drawingId: number;

  constructor(
    private readonly pkg: OpcPackage,
    private readonly part: string,
    private readonly store: ReadonlyMap<string, Stored>,
    private readonly sheet: StyleSheet,
    private readonly numbering: Numbering,
    root: XmlElement,
    private readonly warnings: string[],
  ) {
    this.drawingId = 0;
    for (const d of descendants(root)) {
      if (d.name === 'wp:docPr') this.drawingId = Math.max(this.drawingId, Number(d.attrs.id) || 0);
    }
    for (const rel of pkg.rels(part)) {
      if (rel.external && rel.type.endsWith('/hyperlink')) this.links.set(rel.target, rel.id);
    }
  }

  write(nodes: DocNode[]): XmlElement[] {
    const count = (n: DocNode) => {
      const ref = n.attrs?.docxRef;
      if (ref) this.remaining.set(ref, (this.remaining.get(ref) ?? 0) + 1);
      n.content?.forEach(count);
    };
    nodes.forEach(count);
    const out = this.blocks(nodes);
    this.addStyles();
    return out;
  }

  private lookup(ref: unknown): Stored | undefined {
    return typeof ref === 'string' ? this.store.get(ref) : undefined;
  }

  /** Marks a reference as written. Returns whether this was the first time. */
  private take(ref: string): boolean {
    this.remaining.set(ref, (this.remaining.get(ref) ?? 1) - 1);
    if (this.used.has(ref)) return false;
    this.used.add(ref);
    return true;
  }

  private takeAll(node: DocNode) {
    if (node.attrs?.docxRef) this.take(node.attrs.docxRef);
    for (const c of node.content ?? []) this.takeAll(c);
  }

  /** The original XML of a node nobody changed. */
  private verbatim(node: DocNode): XmlElement[] | null {
    const ref = node.attrs?.docxRef;
    const stored = this.lookup(ref);
    if (!stored?.canon || this.used.has(ref) || stored.canon !== canonical(node)) return null;
    // Parts of a copied section break or list of bookmarks must be written only once.
    if (isSection(stored.els) && this.remaining.get(ref)! > 1) return null;
    if (this.hasUsedPart(node)) return null;
    this.takeAll(node);
    return stored.els;
  }

  private hasUsedPart(node: DocNode): boolean {
    return !!node.content?.some((c) => this.used.has(c.attrs?.docxRef) || this.hasUsedPart(c));
  }

  private opaque(node: DocNode): XmlElement[] | null {
    const ref = node.attrs?.docxRef;
    const stored = this.lookup(ref);
    if (!stored) return null;
    if (this.take(ref)) return stored.els;
    if (node.attrs?.kind === 'marker') return [];
    return stored.els.map(stripIdentity);
  }

  private blocks(nodes: DocNode[] | undefined): XmlElement[] {
    return (nodes ?? []).flatMap((node) => {
      const same = this.verbatim(node);
      if (same) return same;
      switch (node.type) {
        case 'paragraph':
          return [this.paragraph(node)];
        case 'table':
          return this.table(node);
        case 'horizontalRule': {
          const line = { 'w:val': 'single', 'w:sz': 6, 'w:space': 1, 'w:color': 'auto' };
          return [h('w:p', {}, h('w:pPr', {}, h('w:pBdr', {}, h('w:bottom', line))))];
        }
        case 'docxBlock': {
          const els = this.opaque(node);
          if (els) return els;
          const text = String(node.attrs?.text ?? '');
          this.warnings.push(
            `A ${node.attrs?.kind ?? 'block'} from another file became plain text`,
          );
          return text.split('\n').map((line) => h('w:p', {}, ...this.run(line, null)));
        }
        default:
          this.warnings.push(`Unknown block "${node.type}" was not saved`);
          return [];
      }
    });
  }

  private paragraph(node: DocNode): XmlElement {
    const attrs = (node.attrs ?? {}) as Partial<ParagraphAttrs> & { docxRef?: string };
    const original = this.lookup(attrs.docxRef)?.els[0];
    const base = original?.name === 'w:p' ? original : undefined;
    const first = attrs.docxRef ? this.take(attrs.docxRef) : true;
    if (attrs.styleId) this.useStyle(attrs.styleId);
    const pPr = buildParagraphProps(child(base, 'w:pPr'), attrs, (id) => this.numId(id));
    // When a paragraph that ends a section is split, the last piece ends the section.
    if (pPr && attrs.docxRef && this.remaining.get(attrs.docxRef)! > 0)
      removeChild(pPr, 'w:sectPr');
    const identity = first && base ? base.attrs : {};
    return h('w:p', identity, pPr?.children.length ? pPr : null, ...this.inline(node.content));
  }

  private inline(nodes: DocNode[] | undefined): XmlElement[] {
    const out: XmlElement[] = [];
    let link = null as { href: string; el: XmlElement } | null;
    for (const node of nodes ?? []) {
      const href = node.marks?.find((m) => m.type === 'link')?.attrs?.href;
      const els = this.inlineNode(node, typeof href === 'string');
      if (typeof href !== 'string') {
        link = null;
        out.push(...els);
      } else if (link?.href === href) link.el.children.push(...els);
      else {
        const el = this.hyperlink(href);
        link = el && { href, el };
        if (el) {
          el.children.push(...els);
          out.push(el);
        } else out.push(...els);
      }
    }
    return out;
  }

  private hyperlink(href: string): XmlElement | null {
    if (!isSafeHref(href)) {
      this.warnings.push('A link with an unsupported address was saved as plain text');
      return null;
    }
    if (href.startsWith('#')) return h('w:hyperlink', { 'w:anchor': href.slice(1) });
    let id = this.links.get(href);
    if (!id) {
      id = this.pkg.addRel(this.part, 'hyperlink', href, true);
      this.links.set(href, id);
    }
    return h('w:hyperlink', { 'r:id': id });
  }

  private inlineNode(node: DocNode, linked: boolean): XmlElement[] {
    const rPr = this.runProps(node.marks, linked);
    switch (node.type) {
      case 'text':
        return this.run(node.text ?? '', rPr);
      case 'hardBreak':
        return [h('w:r', {}, rPr, h('w:br'))];
      case 'pageBreak':
        return [h('w:r', {}, h('w:br', { 'w:type': 'page' }))];
      case 'image':
        return this.image(node);
      case 'docxInline': {
        const els = this.opaque(node);
        if (els) return els;
        if (node.attrs?.kind === 'marker') return [];
        this.warnings.push(`A ${node.attrs?.kind ?? 'part'} from another file became plain text`);
        return this.run(String(node.attrs?.text ?? ''), rPr);
      }
      default:
        this.warnings.push(`Unknown inline content "${node.type}" was saved as plain text`);
        return node.content ? this.inline(node.content) : [];
    }
  }

  private runProps(marks: DocMark[] = [], linked: boolean): XmlElement | null {
    const ref = marks.find((m) => m.type === 'docxRun')?.attrs?.docxRef;
    const base = this.lookup(ref)?.els[0];
    const plain = marks.filter((m) => m.type !== 'link' && m.type !== 'docxRun');
    const rPr = buildRunProps(base?.name === 'w:rPr' ? base : undefined, plain);
    // A new link has no formatting yet, so give it the look of a link.
    if (linked && !rPr && canonicalMarks(plain) === '[]') {
      return h('w:rPr', {}, h('w:color', { 'w:val': '0563C1' }), h('w:u', { 'w:val': 'single' }));
    }
    return rPr;
  }

  private run(text: string, rPr: XmlElement | null): XmlElement[] {
    if (!text) return [];
    const special: Record<string, string> = {
      '\t': 'w:tab',
      '\n': 'w:br',
      '\u2011': 'w:noBreakHyphen',
      '\u00ad': 'w:softHyphen',
    };
    const parts = text
      .split(/([\t\n\u2011\u00ad])/)
      .filter(Boolean)
      .map((part) =>
        special[part]
          ? h(special[part])
          : h('w:t', part.trim() === part ? {} : { 'xml:space': 'preserve' }, part),
      );
    return [h('w:r', {}, rPr, ...parts)];
  }

  private image(node: DocNode): XmlElement[] {
    const { docxRef, src, width, height, alt } = node.attrs ?? {};
    const original = this.lookup(docxRef)?.els[0];
    if (original?.name === 'w:drawing') {
      this.take(docxRef);
      return [h('w:r', {}, this.resize(original, node.attrs!))];
    }
    const image = fromDataUrl(String(src ?? ''));
    if (!image) {
      this.warnings.push(
        'An image was not saved: only embedded PNG, JPEG, GIF and BMP images are supported',
      );
      return [];
    }
    let rel = this.media.get(src);
    if (!rel) {
      let n = 1;
      while (this.pkg.has(`word/media/postwell${n}.${image.ext}`)) n++;
      const path = `word/media/postwell${n}.${image.ext}`;
      rel = this.pkg.addPart(this.part, 'image', path, image.bytes, image.mime);
      this.media.set(src, rel);
    }
    const ratio = image.height / image.width;
    const w = Number(width) || (height ? Number(height) / ratio : Math.min(image.width, 600));
    const hgt = Number(height) || w * ratio;
    const size = { cx: Math.round(w * EMU_PER_PX), cy: Math.round(hgt * EMU_PER_PX) };
    const id = ++this.drawingId;
    const name = `Picture ${id}`;
    const pic = h(
      'pic:pic',
      { 'xmlns:pic': PIC },
      h('pic:nvPicPr', {}, h('pic:cNvPr', { id, name }), h('pic:cNvPicPr')),
      h('pic:blipFill', {}, h('a:blip', { 'r:embed': rel }), h('a:stretch', {}, h('a:fillRect'))),
      h(
        'pic:spPr',
        {},
        h('a:xfrm', {}, h('a:off', { x: 0, y: 0 }), h('a:ext', size)),
        h('a:prstGeom', { prst: 'rect' }, h('a:avLst')),
      ),
    );
    const inline = h(
      'wp:inline',
      { 'xmlns:wp': WP, distT: 0, distB: 0, distL: 0, distR: 0 },
      h('wp:extent', size),
      h('wp:docPr', { id, name, descr: alt || null }),
      h('a:graphic', { 'xmlns:a': A }, h('a:graphicData', { uri: PIC }, pic)),
    );
    return [h('w:r', {}, h('w:drawing', {}, inline))];
  }

  private resize(original: XmlElement, attrs: Record<string, any>): XmlElement {
    const drawing = clone(original);
    const frame = elements(drawing)[0]!;
    const extent = child(frame, 'wp:extent')!;
    const props = child(frame, 'wp:docPr');
    const now = [attrs.width, attrs.height].map(Number);
    const was = [extent.attrs.cx, extent.attrs.cy].map((v) => Math.round(Number(v) / EMU_PER_PX));
    if (now.every((v) => v > 0) && now.some((v, i) => Math.round(v) !== was[i])) {
      const size = {
        cx: String(Math.round(now[0]! * EMU_PER_PX)),
        cy: String(Math.round(now[1]! * EMU_PER_PX)),
      };
      Object.assign(extent.attrs, size);
      for (const d of descendants(drawing)) {
        if (d.name === 'a:xfrm') Object.assign(child(d, 'a:ext')?.attrs ?? {}, size);
      }
    }
    if (props) {
      if (attrs.alt) props.attrs.descr = String(attrs.alt);
      else delete props.attrs.descr;
    }
    return drawing;
  }

  private table(node: DocNode): XmlElement[] {
    const rows = node.content ?? [];
    interface Slot {
      cell: DocNode;
      span: number;
      left: number;
    }
    // Place cells on the grid, so that merged cells can be written the way Word expects.
    const grid: (Slot | undefined)[][] = rows.map(() => []);
    const starts: { col: number; slot: Slot }[][] = rows.map(() => []);
    rows.forEach((row, r) => {
      let col = 0;
      for (const cell of row.content ?? []) {
        while (grid[r]![col]) col++;
        const span = Math.max(1, Number(cell.attrs?.colspan) || 1);
        const rowspan = Math.min(rows.length - r, Math.max(1, Number(cell.attrs?.rowspan) || 1));
        for (let dr = 0; dr < rowspan; dr++) {
          const slot: Slot = { cell, span, left: rowspan - dr };
          for (let dc = 0; dc < span; dc++) grid[r + dr]![col + dc] = slot;
          starts[r + dr]!.push({ col, slot });
        }
        col += span;
      }
    });
    const cols = Math.max(0, ...grid.map((g) => g.length));
    if (!cols) return [];

    const original = this.lookup(node.attrs?.docxRef)?.els[0];
    const base = original?.name === 'w:tbl' ? original : undefined;
    if (node.attrs?.docxRef) this.take(node.attrs.docxRef);
    const oldGrid = childrenNamed(child(base, 'w:tblGrid'), 'w:gridCol').map((g) =>
      Number(g.attrs['w:w'] ?? 0),
    );
    const widths = Array.from({ length: cols }, (_, c) => {
      for (const row of starts) {
        for (const { col, slot } of row) {
          const px = Number(slot.cell.attrs?.colwidth?.[c - col]);
          if (c < col || c >= col + slot.span || !(px > 0)) continue;
          const old = oldGrid.length === cols ? oldGrid[c]! : 0;
          return Math.round(old / TWIPS_PER_PX) === px ? old : Math.round(px * TWIPS_PER_PX);
        }
      }
      return Math.round((DEFAULT_TABLE_PX / cols) * TWIPS_PER_PX);
    });

    const border = { 'w:val': 'single', 'w:sz': 4, 'w:space': 0, 'w:color': 'auto' };
    const tblPr =
      child(base, 'w:tblPr') ??
      h(
        'w:tblPr',
        {},
        h('w:tblW', { 'w:w': 0, 'w:type': 'auto' }),
        h(
          'w:tblBorders',
          {},
          ...['top', 'left', 'bottom', 'right', 'insideH', 'insideV'].map((s) =>
            h(`w:${s}`, border),
          ),
        ),
      );

    const trs = rows.map((row, r) => {
      const cells = starts[r]!.sort((a, b) => a.col - b.col);
      const same = cells.every((c) => row.content!.includes(c.slot.cell)) && this.verbatim(row);
      if (same) return same[0]!;
      const oldRow = this.lookup(row.attrs?.docxRef)?.els[0];
      const first = row.attrs?.docxRef ? this.take(row.attrs.docxRef) : true;
      const trPr = child(oldRow, 'w:trPr') ? clone(child(oldRow, 'w:trPr')!) : h('w:trPr');
      const header = !!row.content?.length && row.content.every((c) => c.type === 'tableHeader');
      if (header !== !!child(trPr, 'w:tblHeader')) {
        if (header) trPr.children.push(h('w:tblHeader'));
        else removeChild(trPr, 'w:tblHeader');
      }
      return h(
        'w:tr',
        first && oldRow ? oldRow.attrs : {},
        child(oldRow, 'w:tblPrEx'),
        trPr.children.length ? trPr : null,
        ...cells.map(({ col, slot }) => {
          const width = widths.slice(col, col + slot.span).reduce((a, b) => a + b, 0);
          return this.cell(slot.cell, width, row.content!.includes(slot.cell), slot.left);
        }),
      );
    });
    const tbl = h(
      'w:tbl',
      base?.attrs ?? {},
      tblPr,
      h('w:tblGrid', {}, ...widths.map((v) => h('w:gridCol', { 'w:w': v }))),
      ...trs,
    );
    return [tbl];
  }

  private cell(cell: DocNode, width: number, isOrigin: boolean, rowsLeft: number): XmlElement {
    const same = isOrigin && this.verbatim(cell);
    if (same) {
      // The merge state also depends on neighbours, which may have changed.
      const merge = child(child(same[0], 'w:tcPr'), 'w:vMerge');
      if (!!merge === rowsLeft > 1) return same[0]!;
    }
    const attrs = cell.attrs ?? {};
    const oldCell = this.lookup(attrs.docxRef)?.els[0];
    if (isOrigin && !same && attrs.docxRef) this.take(attrs.docxRef);
    const oldPr = child(oldCell, 'w:tcPr');
    const tcPr = oldPr ? clone(oldPr) : h('w:tcPr');
    const put = (el: XmlElement) => setChild(tcPr, el, TCPR_ORDER);
    const oldWidth = child(tcPr, 'w:tcW')?.attrs;
    if (oldWidth?.['w:type'] !== 'dxa' || Number(oldWidth['w:w']) !== width) {
      put(h('w:tcW', { 'w:w': width, 'w:type': 'dxa' }));
    }
    const span = Number(attrs.colspan) || 1;
    if (span > 1) put(h('w:gridSpan', { 'w:val': span }));
    else removeChild(tcPr, 'w:gridSpan');
    if (!isOrigin) put(h('w:vMerge'));
    else if (rowsLeft > 1) put(h('w:vMerge', { 'w:val': 'restart' }));
    else removeChild(tcPr, 'w:vMerge');
    const fill = hexFromCss(attrs.background);
    if (fill !== (child(tcPr, 'w:shd')?.attrs['w:fill']?.toUpperCase() ?? null)) {
      if (fill) put(h('w:shd', { 'w:val': 'clear', 'w:color': 'auto', 'w:fill': fill }));
      // `auto` and theme fills are not shown in the editor, so they are not the user's to remove.
      else if (/^[\da-f]{6}$/i.test(child(tcPr, 'w:shd')?.attrs['w:fill'] ?? '')) {
        removeChild(tcPr, 'w:shd');
      }
    }
    if (!isOrigin) return h('w:tc', {}, tcPr, h('w:p'));
    const content = same
      ? elements(same[0]).filter((c) => c.name !== 'w:tcPr')
      : this.blocks(cell.content);
    // Word reports a corrupt file when a cell does not end with a paragraph.
    if (content.at(-1)?.name !== 'w:p') content.push(h('w:p'));
    return h('w:tc', oldCell?.attrs ?? {}, tcPr, ...content);
  }

  private numId(id: string): string | null {
    if (id === '0' || Object.hasOwn(this.numbering, id)) return id;
    if (!this.lists.has(id)) this.lists.set(id, this.addList(id));
    return this.lists.get(id)!;
  }

  private addList(id: string): string | null {
    const existing = this.pkg.related(this.part, 'numbering');
    const root = (existing && this.pkg.xml(existing)) || h('w:numbering', { 'xmlns:w': W });
    const numId = addListDefinition(root, id);
    if (!numId) {
      this.warnings.push('A list from another file lost its numbering');
      return null;
    }
    if (existing) this.pkg.setXml(existing, root);
    else {
      const type = `${CT}.numbering+xml`;
      this.pkg.addPart(this.part, 'numbering', 'word/numbering.xml', root, type);
    }
    return numId;
  }

  private useStyle(id: string) {
    if (!Object.hasOwn(this.sheet.styles, id)) this.newStyles.add(id);
  }

  private addStyles() {
    const added = [...this.newStyles].map(builtInStyle).filter((s) => s != null);
    if (!added.length) return;
    const existing = this.pkg.related(this.part, 'styles');
    const root = (existing && this.pkg.xml(existing)) || h('w:styles', { 'xmlns:w': W });
    const styles = Object.values(this.sheet.styles);
    let base = styles.find((s) => s.type === 'paragraph' && s.isDefault)?.id;
    if (!base) {
      base = 'Normal';
      const existingNormal = childrenNamed(root, 'w:style').find(
        (s) => s.attrs['w:styleId'] === base,
      );
      if (existingNormal) existingNormal.attrs['w:default'] = '1';
      else {
        const attrs = { 'w:type': 'paragraph', 'w:default': 1, 'w:styleId': base };
        root.children.push(h('w:style', attrs, h('w:name', { 'w:val': base })));
      }
    }
    for (const style of added) {
      child(style, 'w:basedOn')!.attrs['w:val'] = base;
      const next = child(style, 'w:next');
      if (next) next.attrs['w:val'] = base;
      root.children.push(style);
    }
    if (existing) this.pkg.setXml(existing, root);
    else this.pkg.addPart(this.part, 'styles', 'word/styles.xml', root, `${CT}.styles+xml`);
  }
}
