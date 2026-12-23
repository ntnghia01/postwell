import { canonical } from './canonical.js';
import { imageMime, toDataUrl } from './media.js';
import type { OpcPackage, Relationship } from './package.js';
import { cssHex, parseParagraphProps, parseRunProps } from './props.js';
import type { StyleSheet } from './styles.js';
import type { DocMark, DocNode } from './types.js';
import {
  child,
  childrenNamed,
  descendants,
  elements,
  find,
  h,
  isEl,
  serialize,
  val,
  type XmlElement,
} from './xml.js';

/** Original XML that a node in the editor stands for. */
export interface Stored {
  els: XmlElement[];
  /** How the node looked when it was read; unchanged nodes are written back as they were. */
  canon?: string;
}

const EMU_PER_PX = 9525;
const TWIPS_PER_PX = 15;

/** Elements that mark a position and show nothing. */
const MARKERS = new Set(
  'bookmarkStart bookmarkEnd commentRangeStart commentRangeEnd permStart permEnd moveFromRangeStart moveFromRangeEnd moveToRangeStart moveToRangeEnd'
    .split(' ')
    .map((n) => `w:${n}`),
);
const IGNORED = new Set(['w:proofErr', 'w:lastRenderedPageBreak']);

const KINDS: Record<string, string> = {
  'w:sdt': 'content control',
  'w:ins': 'insertion',
  'w:del': 'deletion',
  'w:moveFrom': 'deletion',
  'w:moveTo': 'insertion',
  'w:footnoteReference': 'footnote',
  'w:endnoteReference': 'endnote',
  'w:commentReference': 'comment',
  'w:drawing': 'drawing',
  'w:pict': 'drawing',
  'w:object': 'object',
  'mc:AlternateContent': 'drawing',
  'm:oMath': 'equation',
  'm:oMathPara': 'equation',
  'w:tbl': 'table',
  'w:p': 'field',
};

export function isSafeHref(href: string): boolean {
  return /^(https?:|mailto:|tel:|ftp:|#)/i.test(href);
}

function plainText(el: XmlElement): string {
  let out = '';
  for (const c of el.children) {
    if (!isEl(c)) continue;
    if (c.name === 'w:t' || c.name === 'w:delText' || c.name === 'm:t') {
      out += c.children.filter((t) => !isEl(t)).join('');
    } else if (c.name === 'w:tab' || c.name === 'w:br') out += ' ';
    // The fallback repeats the text of the choice.
    else if (c.name !== 'mc:Fallback') out += plainText(c);
    if (c.name === 'w:p') out += '\n';
  }
  return out;
}

/** Fields opened minus fields closed. A table of contents spans several paragraphs. */
function fieldBalance(el: XmlElement): number {
  let n = 0;
  for (const d of descendants(el)) {
    if (d.name !== 'w:fldChar') continue;
    if (d.attrs['w:fldCharType'] === 'begin') n++;
    else if (d.attrs['w:fldCharType'] === 'end') n--;
  }
  return n;
}

export class Reader {
  readonly store = new Map<string, Stored>();
  private readonly prefix = `${Math.random().toString(36).slice(2, 8)}-`;
  private readonly runRefs = new Map<string, string>();
  private readonly rels: Map<string, Relationship>;
  private readonly images = new Map<string, string>();

  constructor(
    private readonly pkg: OpcPackage,
    private readonly part: string,
    private readonly sheet: StyleSheet,
  ) {
    this.rels = new Map(pkg.rels(part).map((r) => [r.id, r]));
  }

  read(body: XmlElement): DocNode {
    const content = this.blocks(elements(body).filter((e) => e.name !== 'w:sectPr'));
    return { type: 'doc', content: content.length ? content : [{ type: 'paragraph' }] };
  }

  private keep(els: XmlElement[]): string {
    const id = `${this.prefix}${this.store.size}`;
    this.store.set(id, { els });
    return id;
  }

  /** Remembers what `node` looked like, so that an untouched node can be written verbatim. */
  private track(node: DocNode, el: XmlElement): DocNode {
    const docxRef = this.keep([el]);
    node.attrs = { ...node.attrs, docxRef };
    this.store.get(docxRef)!.canon = canonical(node);
    return node;
  }

  private opaque(type: 'docxBlock' | 'docxInline', els: XmlElement[], kind?: string): DocNode {
    const main = els[0]!;
    const text = els.map(plainText).join('').trim().slice(0, 2000);
    return {
      type,
      attrs: { docxRef: this.keep(els), kind: kind ?? KINDS[main.name] ?? 'content', text },
    };
  }

  private blocks(els: XmlElement[]): DocNode[] {
    const out: DocNode[] = [];
    for (let i = 0; i < els.length; i++) {
      const el = els[i]!;
      if (IGNORED.has(el.name)) continue;
      const balance = fieldBalance(el);
      if (balance !== 0) {
        let open = balance;
        let end = i;
        while (open > 0 && end + 1 < els.length) open += fieldBalance(els[++end]!);
        // A field that never closes must not swallow the rest of the document.
        if (open !== 0) end = i;
        out.push(this.opaque('docxBlock', els.slice(i, end + 1), 'field'));
        i = end;
      } else if (el.name === 'w:p') out.push(this.paragraph(el));
      else if (el.name === 'w:tbl') out.push(this.table(el) ?? this.opaque('docxBlock', [el]));
      else {
        out.push(this.opaque('docxBlock', [el], MARKERS.has(el.name) ? 'marker' : undefined));
      }
    }
    return out;
  }

  private paragraph(el: XmlElement): DocNode {
    const attrs: Record<string, any> = {};
    for (const [k, v] of Object.entries(parseParagraphProps(child(el, 'w:pPr')))) {
      if (v != null) attrs[k] = v;
    }
    const content = this.inline(
      elements(el).filter((c) => c.name !== 'w:pPr'),
      [],
    );
    return this.track({ type: 'paragraph', attrs, content }, el);
  }

  private inline(els: XmlElement[], marks: DocMark[]): DocNode[] {
    const out: DocNode[] = [];
    const push = (node: DocNode) => {
      const all = [...(node.marks ?? []), ...marks];
      if (all.length) node.marks = all;
      const prev = out.at(-1);
      if (
        node.type === 'text' &&
        prev?.type === 'text' &&
        JSON.stringify(prev.marks) === JSON.stringify(node.marks)
      ) {
        prev.text! += node.text;
      } else out.push(node);
    };
    for (let i = 0; i < els.length; i++) {
      const el = els[i]!;
      if (IGNORED.has(el.name)) continue;
      const balance = fieldBalance(el);
      if (balance > 0) {
        let open = balance;
        let end = i;
        while (open > 0 && end + 1 < els.length) open += fieldBalance(els[++end]!);
        push(this.opaque('docxInline', els.slice(i, end + 1), 'field'));
        i = end;
      } else if (el.name === 'w:r') this.run(el).forEach(push);
      else if (el.name === 'w:hyperlink') {
        const href = this.href(el);
        const simple = elements(el).every((c) => c.name === 'w:r' || IGNORED.has(c.name));
        if (href && simple && fieldBalance(el) === 0 && !find(el, 'w:fldChar')) {
          this.inline(elements(el), [{ type: 'link', attrs: { href } }]).forEach(push);
        } else push(this.opaque('docxInline', [el], 'link'));
      } else {
        push(this.opaque('docxInline', [el], MARKERS.has(el.name) ? 'marker' : undefined));
      }
    }
    return out;
  }

  private href(el: XmlElement): string | null {
    const id = el.attrs['r:id'];
    const anchor = el.attrs['w:anchor'];
    const rel = id == null ? undefined : this.rels.get(id);
    if (id != null && !rel?.external) return null;
    const href = (rel?.target ?? '') + (anchor ? `#${anchor}` : '');
    return isSafeHref(href) ? href : null;
  }

  private run(el: XmlElement): DocNode[] {
    const rPr = child(el, 'w:rPr');
    const marks = parseRunProps(rPr, (original) => {
      const key = serialize(original);
      let ref = this.runRefs.get(key);
      if (!ref) {
        ref = this.keep([original]);
        this.runRefs.set(key, ref);
      }
      return ref;
    });
    const parts = elements(el).filter((c) => c !== rPr && !IGNORED.has(c.name));
    // A complete field inside one run has no meaning in pieces.
    if (parts.some((c) => c.name === 'w:fldChar')) {
      return [this.opaque('docxInline', [el], 'field')];
    }
    const text = (value: string): DocNode => ({ type: 'text', text: value, marks });
    return parts.flatMap((c): DocNode[] => {
      switch (c.name) {
        case 'w:t': {
          const raw = c.children.filter((t) => !isEl(t)).join('');
          const value = c.attrs['xml:space'] === 'preserve' ? raw : raw.trim();
          return value ? [text(value)] : [];
        }
        case 'w:tab':
          if (!Object.keys(c.attrs).length) return [text('\t')];
          break;
        case 'w:noBreakHyphen':
          return [text('\u2011')];
        case 'w:softHyphen':
          return [text('\u00ad')];
        case 'w:cr':
          return [{ type: 'hardBreak', marks }];
        case 'w:br':
          if ((c.attrs['w:type'] ?? 'textWrapping') === 'textWrapping' && !c.attrs['w:clear']) {
            return [{ type: 'hardBreak', marks }];
          }
          if (c.attrs['w:type'] === 'page') return [{ type: 'pageBreak' }];
          break;
        case 'w:drawing': {
          const image = this.image(c);
          if (image) return [image];
          break;
        }
      }
      const only = h('w:r', {}, rPr, c);
      return [this.opaque('docxInline', [only], KINDS[c.name] ?? 'content')];
    });
  }

  private image(drawing: XmlElement): DocNode | null {
    const frame = elements(drawing)[0];
    const pictures = [...descendants(drawing)].filter((d) => d.name === 'pic:pic');
    if (!frame || pictures.length !== 1) return null;
    const rel = this.rels.get(find(pictures[0]!, 'a:blip')?.attrs['r:embed'] ?? '');
    if (!rel || rel.external) return null;
    const path = this.pkg.resolve(this.part, rel);
    const mime = imageMime(path);
    const bytes = this.pkg.get(path);
    const extent = child(frame, 'wp:extent')?.attrs;
    if (!mime || !bytes || !extent) return null;
    let src = this.images.get(path);
    if (!src) {
      src = toDataUrl(bytes, mime);
      this.images.set(path, src);
    }
    const attrs: Record<string, any> = {
      src,
      width: Math.round(Number(extent.cx) / EMU_PER_PX) || 1,
      height: Math.round(Number(extent.cy) / EMU_PER_PX) || 1,
      docxRef: this.keep([drawing]),
    };
    const alt = child(frame, 'wp:docPr')?.attrs.descr;
    if (alt) attrs.alt = alt;
    return { type: 'image', attrs };
  }

  /** `null` when the table has a shape the editor's grid cannot represent. */
  private table(el: XmlElement): DocNode | null {
    const parts = elements(el);
    const trs = childrenNamed(el, 'w:tr');
    if (!trs.length || parts.some((c) => !['w:tblPr', 'w:tblGrid', 'w:tr'].includes(c.name))) {
      return null;
    }
    const grid = childrenNamed(child(el, 'w:tblGrid'), 'w:gridCol').map((g) =>
      Math.round(Number(g.attrs['w:w'] ?? 0) / TWIPS_PER_PX),
    );
    interface Origin {
      node: DocNode;
      span: number;
      rows: number;
    }
    let above = new Map<number, Origin>();
    let width: number | null = null;
    const rows: { node: DocNode; tr: XmlElement; cells: { node: DocNode; tc: XmlElement }[] }[] =
      [];
    for (const tr of trs) {
      const trPr = child(tr, 'w:trPr');
      if (child(trPr, 'w:gridBefore') || child(trPr, 'w:gridAfter')) return null;
      const allowed = ['w:trPr', 'w:tblPrEx', 'w:tc'];
      if (elements(tr).some((c) => !allowed.includes(c.name))) return null;
      const header = !!child(trPr, 'w:tblHeader');
      const current = new Map<number, Origin>();
      const cells: { node: DocNode; tc: XmlElement }[] = [];
      let col = 0;
      for (const tc of childrenNamed(tr, 'w:tc')) {
        const tcPr = child(tc, 'w:tcPr');
        if (child(tcPr, 'w:hMerge')) return null;
        const span = Math.max(1, Number(val(tcPr, 'w:gridSpan') ?? 1) || 1);
        const merge = child(tcPr, 'w:vMerge');
        const origin = above.get(col);
        if (merge && merge.attrs['w:val'] !== 'restart') {
          // Hidden text in a continued cell would be lost, so such tables stay untouched.
          if (origin?.span !== span || plainText(tc).trim()) return null;
          origin.rows++;
          current.set(col, origin);
        } else {
          const widths = grid.slice(col, col + span);
          const known = widths.length === span && widths.every((v) => v > 0);
          const node: DocNode = {
            type: header ? 'tableHeader' : 'tableCell',
            attrs: {
              colspan: span,
              colwidth: known ? widths : null,
              background: cssHex(child(tcPr, 'w:shd')?.attrs['w:fill']),
            },
          };
          current.set(col, { node, span, rows: 1 });
          cells.push({ node, tc });
        }
        col += span;
      }
      if (width != null && width !== col) return null;
      width = col;
      for (const o of current.values()) o.node.attrs!.rowspan = o.rows;
      rows.push({ node: { type: 'tableRow' }, tr, cells });
      above = current;
    }
    for (const row of rows) {
      // A row made only of continued cells has no cells of its own in the editor.
      if (!row.cells.length) return null;
      row.node.content = row.cells.map(({ node, tc }) => {
        const content = this.blocks(elements(tc).filter((c) => c.name !== 'w:tcPr'));
        node.content = content.length ? content : [{ type: 'paragraph' }];
        return this.track(node, tc);
      });
      this.track(row.node, row.tr);
    }
    const tblPr = child(el, 'w:tblPr');
    const style = this.sheet.styles[val(tblPr, 'w:tblStyle') ?? ''];
    const borders = child(tblPr, 'w:tblBorders');
    const visible = borders
      ? elements(borders).some((b) => !['nil', 'none'].includes(b.attrs['w:val'] ?? 'nil'))
      : !!style?.hasBorders;
    return this.track(
      { type: 'table', attrs: { borderless: !visible }, content: rows.map((r) => r.node) },
      el,
    );
  }
}
