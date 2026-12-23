import { cssHex, parseParagraphProps, safeFont } from './props.js';
import type { ParagraphAttrs } from './types.js';
import { child, childrenNamed, find, h, toggle, val, type XmlElement } from './xml.js';

export interface DocxStyle {
  id: string;
  name: string;
  type: 'paragraph' | 'character' | 'table' | 'numbering';
  basedOn: string | null;
  /** Style of the paragraph that follows when the user presses Enter. */
  next: string | null;
  isDefault: boolean;
  /** 1–6 for heading styles. */
  headingLevel: number | null;
  numId: string | null;
  numLevel: number;
  hasBorders: boolean;
  /** Safe CSS declarations, inheritance included. */
  css: Record<string, string>;
}

export interface StyleSheet {
  styles: Record<string, DocxStyle>;
  /** Document-wide defaults. */
  defaultCss: Record<string, string>;
}

type ThemeFonts = { major: string | null; minor: string | null };

const pt = (n: number) => `${n}pt`;
/** Word's single spacing is about 1.2 times the font size. */
export const cssLineHeight = (multiple: number) => String(Math.round(multiple * 120) / 100);

/** CSS for paragraph attributes, for style sheets and inline styles alike. */
export function paragraphCss(p: Partial<ParagraphAttrs>): Record<string, string> {
  const css: Record<string, string> = {};
  if (p.align) css['text-align'] = p.align;
  if (p.indentLeft != null) css['margin-left'] = pt(p.indentLeft);
  if (p.indentRight != null) css['margin-right'] = pt(p.indentRight);
  if (p.indentFirstLine != null) css['text-indent'] = pt(p.indentFirstLine);
  if (p.spaceBefore != null) css['margin-top'] = pt(p.spaceBefore);
  if (p.spaceAfter != null) css['margin-bottom'] = pt(p.spaceAfter);
  if (p.lineHeight != null) css['line-height'] = cssLineHeight(p.lineHeight);
  return css;
}

function runCss(rPr: XmlElement | undefined, theme: ThemeFonts): Record<string, string> {
  const css: Record<string, string> = {};
  const set = (name: string, prop: string, on: string, off: string) => {
    const v = toggle(rPr, name);
    if (v != null) css[prop] = v ? on : off;
  };
  set('w:b', 'font-weight', 'bold', 'normal');
  set('w:i', 'font-style', 'italic', 'normal');
  set('w:caps', 'text-transform', 'uppercase', 'none');
  set('w:smallCaps', 'font-variant', 'small-caps', 'normal');
  const u = child(rPr, 'w:u');
  if (u) css['text-decoration'] = u.attrs['w:val'] === 'none' ? 'none' : 'underline';
  if (toggle(rPr, 'w:strike')) css['text-decoration'] = 'line-through';
  const color = cssHex(val(rPr, 'w:color'));
  if (color) css.color = color;
  const size = Number(val(rPr, 'w:sz'));
  if (size > 0) css['font-size'] = pt(size / 2);
  const fonts = child(rPr, 'w:rFonts')?.attrs;
  const themed = fonts?.['w:asciiTheme'];
  const font = themed
    ? theme[themed.startsWith('major') ? 'major' : 'minor']
    : safeFont(fonts?.['w:ascii']);
  if (font) css['font-family'] = `"${font}"`;
  return css;
}

export function parseStyles(root: XmlElement | undefined, themeRoot?: XmlElement): StyleSheet {
  const themeFont = (name: string) => {
    const el = themeRoot && find(themeRoot, name);
    return safeFont(child(el, 'a:latin')?.attrs.typeface);
  };
  const theme = { major: themeFont('a:majorFont'), minor: themeFont('a:minorFont') };
  const defaults = child(root, 'w:docDefaults');
  const defaultCss = {
    'font-family': '"Times New Roman"',
    'font-size': '10pt',
    'line-height': cssLineHeight(1),
    ...runCss(child(child(defaults, 'w:rPrDefault'), 'w:rPr'), theme),
  };
  const defaultParagraph = paragraphCss(
    parseParagraphProps(child(child(defaults, 'w:pPrDefault'), 'w:pPr')),
  );

  const raw = new Map(
    childrenNamed(root, 'w:style').map((s) => [s.attrs['w:styleId'] ?? '', s] as const),
  );
  const styles: Record<string, DocxStyle> = {};
  const resolve = (id: string, seen: Set<string>): DocxStyle | null => {
    if (Object.hasOwn(styles, id)) return styles[id]!;
    const el = raw.get(id);
    if (!el || seen.has(id)) return null;
    seen.add(id);
    const type = (el.attrs['w:type'] ?? 'paragraph') as DocxStyle['type'];
    const basedOn = val(el, 'w:basedOn') ?? null;
    const parent = basedOn ? resolve(basedOn, seen) : null;
    const pPr = child(el, 'w:pPr');
    const p = parseParagraphProps(pPr);
    const name = val(el, 'w:name') ?? id;
    const named = /^heading ([1-6])$/i.exec(name)?.[1];
    const outline = Number(val(pPr, 'w:outlineLvl') ?? Number.NaN);
    const headingLevel = named
      ? Number(named)
      : outline >= 0 && outline < 6
        ? outline + 1
        : outline === 9
          ? null
          : (parent?.headingLevel ?? null);
    const numPr = child(pPr, 'w:numPr');
    const style: DocxStyle = {
      id,
      name,
      type,
      basedOn,
      next: val(el, 'w:next') ?? null,
      isDefault: ['1', 'true'].includes(el.attrs['w:default'] ?? ''),
      headingLevel,
      numId: p.numId ?? parent?.numId ?? null,
      numLevel: Number(val(numPr, 'w:ilvl') ?? parent?.numLevel ?? 0),
      hasBorders: !!child(child(el, 'w:tblPr'), 'w:tblBorders') || !!parent?.hasBorders,
      css: {
        ...(type === 'paragraph' && !parent ? defaultParagraph : {}),
        ...parent?.css,
        ...paragraphCss(p),
        ...runCss(child(el, 'w:rPr'), theme),
      },
    };
    styles[id] = style;
    return style;
  };
  for (const id of raw.keys()) resolve(id, new Set());
  if (!Object.values(styles).some((s) => s.type === 'paragraph' && s.isDefault)) {
    Object.assign(defaultCss, defaultParagraph);
  }
  return { styles, defaultCss };
}

const cssString = (s: string) =>
  `"${s.replace(/[^\w-]/g, (c) => `\\${c.codePointAt(0)!.toString(16)} `)}"`;

/** A style sheet that shows the document's own styles inside `scope`, a CSS selector. */
export function stylesToCss({ styles, defaultCss }: StyleSheet, scope: string): string {
  const rule = (selector: string, css: Record<string, string>) => {
    const body = Object.entries(css).map(([k, v]) => `${k}:${v}`);
    return body.length ? `${selector}{${body.join(';')}}` : '';
  };
  const rules = [rule(scope, defaultCss)];
  // Styles that `save` adds on first use must look right before that.
  const missing = BUILT_IN.filter((id) => !Object.hasOwn(styles, id));
  const builtIn = parseStyles(h('w:styles', {}, ...missing.map(builtInStyle))).styles;
  for (const s of [...Object.values(builtIn), ...Object.values(styles)]) {
    if (s.type === 'paragraph') {
      if (s.isDefault) rules.push(rule(`${scope} [data-docx-p]:not([data-style])`, s.css));
      rules.push(rule(`${scope} [data-docx-p][data-style=${cssString(s.id)}]`, s.css));
    } else if (s.type === 'character') {
      rules.push(rule(`${scope} [data-run-style=${cssString(s.id)}]`, s.css));
    }
  }
  return rules.filter(Boolean).join('\n');
}

export const BUILT_IN = [1, 2, 3, 4, 5, 6]
  .map((n) => `Heading${n}`)
  .concat('Title', 'Quote', 'Code');
const HEADING_SIZES = [16, 14, 13, 12, 11, 11];

/** Built-in styles that can be added to a document that lacks them. */
export function builtInStyle(id: string): XmlElement | null {
  const style = (name: string, pPr: XmlElement[], rPr: XmlElement[], next?: string) =>
    h(
      'w:style',
      { 'w:type': 'paragraph', 'w:styleId': id },
      h('w:name', { 'w:val': name }),
      h('w:basedOn', { 'w:val': 'Normal' }),
      next && h('w:next', { 'w:val': next }),
      h('w:uiPriority', { 'w:val': 9 }),
      h('w:qFormat'),
      h('w:pPr', {}, ...pPr),
      h('w:rPr', {}, ...rPr),
    );
  const v = (name: string, value: string | number) => h(name, { 'w:val': value });
  const heading = /^Heading([1-6])$/.exec(id)?.[1];
  if (heading) {
    const level = Number(heading);
    return style(
      `heading ${level}`,
      [
        h('w:keepNext'),
        h('w:keepLines'),
        h('w:spacing', { 'w:before': level === 1 ? 360 : 240, 'w:after': 80 }),
        v('w:outlineLvl', level - 1),
      ],
      [h('w:b'), v('w:sz', HEADING_SIZES[level - 1]! * 2)],
      'Normal',
    );
  }
  switch (id) {
    case 'Title':
      return style('Title', [h('w:spacing', { 'w:after': 160 })], [v('w:sz', 56)], 'Normal');
    case 'Quote':
      return style(
        'Quote',
        [h('w:ind', { 'w:left': 720, 'w:right': 720 })],
        [h('w:i'), v('w:color', '595959')],
      );
    case 'Code':
      return style(
        'Code',
        [h('w:spacing', { 'w:after': 0 })],
        [h('w:rFonts', { 'w:ascii': 'Courier New', 'w:hAnsi': 'Courier New' }), v('w:sz', 20)],
      );
    default:
      return null;
  }
}
