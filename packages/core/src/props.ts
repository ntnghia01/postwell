import type { Align, DocMark, ParagraphAttrs } from './types.js';
import {
  child,
  clone,
  elements,
  h,
  removeChild,
  serialize,
  setChild,
  toggle,
  val,
  type XmlElement,
} from './xml.js';

const w = (names: string) => names.split(' ').map((n) => `w:${n}`);

export const PPR_ORDER = w(
  'pStyle keepNext keepLines pageBreakBefore framePr widowControl numPr suppressLineNumbers pBdr shd tabs suppressAutoHyphens kinsoku wordWrap overflowPunct topLinePunct autoSpaceDE autoSpaceDN bidi adjustRightInd snapToGrid spacing ind contextualSpacing mirrorIndents suppressOverlap jc textDirection textAlignment textboxTightWrap outlineLvl divId cnfStyle rPr sectPr pPrChange',
);
const RPR_ORDER = w(
  'ins del moveFrom moveTo rStyle rFonts b bCs i iCs caps smallCaps strike dstrike outline shadow emboss imprint noProof snapToGrid vanish webHidden color spacing w kern position sz szCs highlight u effect bdr shd fitText vertAlign rtl cs em lang eastAsianLayout specVanish oMath rPrChange',
);
export const TCPR_ORDER = w(
  'cnfStyle tcW gridSpan hMerge vMerge tcBorders shd noWrap tcMar textDirection tcFitText vAlign hideMark',
);

const num = (v: string | undefined, scale = 1): number | null => {
  const n = v == null || v === '' ? Number.NaN : Number(v);
  return Number.isFinite(n) ? Math.round((n / scale) * 1000) / 1000 : null;
};
const twips = (points: number) => String(Math.round(points * 20));

const HIGHLIGHTS: Record<string, string> = {
  yellow: '#ffff00',
  green: '#00ff00',
  cyan: '#00ffff',
  magenta: '#ff00ff',
  blue: '#0000ff',
  red: '#ff0000',
  darkBlue: '#000080',
  darkCyan: '#008080',
  darkGreen: '#008000',
  darkMagenta: '#800080',
  darkRed: '#800000',
  darkYellow: '#808000',
  darkGray: '#808080',
  lightGray: '#c0c0c0',
  black: '#000000',
  white: '#ffffff',
};

/** `#rrggbb` from an OOXML hex value; anything else, such as `auto`, is `null`. */
export const cssHex = (v: string | undefined): string | null =>
  v && /^[\da-f]{6}$/i.test(v) ? `#${v.toLowerCase()}` : null;

/** `RRGGBB` from the CSS colors an editor produces. */
export function hexFromCss(color: unknown): string | null {
  if (typeof color !== 'string') return null;
  const c = color.trim().toLowerCase();
  if (/^#[\da-f]{6}$/.test(c)) return c.slice(1).toUpperCase();
  if (/^#[\da-f]{3}$/.test(c)) return c.slice(1).replace(/./g, '$&$&').toUpperCase();
  const rgb = /^rgba?\(\s*(\d+)[\s,]+(\d+)[\s,]+(\d+)/.exec(c);
  if (!rgb) return null;
  return rgb
    .slice(1, 4)
    .map((n) => Math.min(255, Number(n)).toString(16).padStart(2, '0'))
    .join('')
    .toUpperCase();
}

export const safeFont = (name: string | undefined): string | null =>
  name?.replace(/[^\p{L}\p{N} _.-]/gu, '').trim() || null;

// Paragraphs

const ALIGN: Record<string, Align> = {
  left: 'left',
  start: 'left',
  center: 'center',
  right: 'right',
  end: 'right',
  both: 'justify',
};

export function parseParagraphProps(pPr: XmlElement | undefined): ParagraphAttrs {
  const ind = child(pPr, 'w:ind')?.attrs ?? {};
  const spacing = child(pPr, 'w:spacing')?.attrs ?? {};
  const numPr = child(pPr, 'w:numPr');
  const numId = val(numPr, 'w:numId') ?? null;
  const hanging = num(ind['w:hanging'], 20);
  return {
    styleId: val(pPr, 'w:pStyle') ?? null,
    align: ALIGN[val(pPr, 'w:jc') ?? ''] ?? null,
    numId,
    level: numId == null ? null : (num(val(numPr, 'w:ilvl')) ?? 0),
    indentLeft: num(ind['w:left'] ?? ind['w:start'], 20),
    indentRight: num(ind['w:right'] ?? ind['w:end'], 20),
    indentFirstLine: hanging != null ? -hanging : num(ind['w:firstLine'], 20),
    spaceBefore: num(spacing['w:before'], 20),
    spaceAfter: num(spacing['w:after'], 20),
    lineHeight: (spacing['w:lineRule'] ?? 'auto') === 'auto' ? num(spacing['w:line'], 240) : null,
    pageBreakBefore: toggle(pPr, 'w:pageBreakBefore'),
  };
}

/**
 * Writes `attrs` over the original properties. Only what differs from the original is
 * touched, so everything this library does not model stays as it was.
 */
export function buildParagraphProps(
  base: XmlElement | undefined,
  attrs: Partial<ParagraphAttrs>,
  mapNumId: (id: string) => string | null = (id) => id,
): XmlElement | null {
  const pPr = base ? clone(base) : h('w:pPr');
  const was = parseParagraphProps(base);
  const now: ParagraphAttrs = { ...was };
  for (const key of Object.keys(was) as (keyof ParagraphAttrs)[]) {
    (now as any)[key] = attrs[key] ?? null;
  }
  const changed = (...keys: (keyof ParagraphAttrs)[]) => keys.some((k) => was[k] !== now[k]);
  const put = (name: string, value: string | null) =>
    value == null ? removeChild(pPr, name) : setChild(pPr, h(name, { 'w:val': value }), PPR_ORDER);
  const patch = (name: string, change: (a: Record<string, string>) => void) => {
    const el = child(pPr, name) ?? h(name);
    change(el.attrs);
    if (Object.keys(el.attrs).length) setChild(pPr, el, PPR_ORDER);
    else removeChild(pPr, name);
  };
  const write = (a: Record<string, string>, names: string[], value: string | null) => {
    for (const n of names) delete a[n];
    if (value != null) a[names[0]!] = value;
  };

  if (changed('styleId')) put('w:pStyle', now.styleId);
  if (changed('align')) put('w:jc', now.align === 'justify' ? 'both' : now.align);
  if (changed('numId', 'level')) {
    const id = now.numId == null ? null : mapNumId(now.numId);
    if (id == null) removeChild(pPr, 'w:numPr');
    else {
      const level = Math.min(8, Math.max(0, now.level ?? 0));
      setChild(
        pPr,
        h('w:numPr', {}, h('w:ilvl', { 'w:val': level }), h('w:numId', { 'w:val': id })),
        PPR_ORDER,
      );
    }
  }
  if (changed('indentLeft', 'indentRight', 'indentFirstLine')) {
    patch('w:ind', (a) => {
      const side = (key: 'indentLeft' | 'indentRight', names: string[]) => {
        const v = now[key];
        if (changed(key)) write(a, names, v == null ? null : twips(v));
      };
      side('indentLeft', ['w:left', 'w:start', 'w:leftChars', 'w:startChars']);
      side('indentRight', ['w:right', 'w:end', 'w:rightChars', 'w:endChars']);
      if (changed('indentFirstLine')) {
        write(a, ['w:hanging', 'w:hangingChars', 'w:firstLine', 'w:firstLineChars'], null);
        const v = now.indentFirstLine;
        if (v != null) a[v < 0 ? 'w:hanging' : 'w:firstLine'] = twips(Math.abs(v));
      }
    });
  }
  if (changed('spaceBefore', 'spaceAfter', 'lineHeight')) {
    patch('w:spacing', (a) => {
      const space = (key: 'spaceBefore' | 'spaceAfter', name: string) => {
        const v = now[key];
        if (changed(key)) {
          write(a, [name, `${name}Lines`, `${name}Autospacing`], v == null ? null : twips(v));
        }
      };
      space('spaceBefore', 'w:before');
      space('spaceAfter', 'w:after');
      if (changed('lineHeight')) {
        write(a, ['w:line', 'w:lineRule'], null);
        if (now.lineHeight != null) {
          a['w:line'] = String(Math.round(now.lineHeight * 240));
          a['w:lineRule'] = 'auto';
        }
      }
    });
  }
  if (changed('pageBreakBefore')) {
    if (now.pageBreakBefore == null) removeChild(pPr, 'w:pageBreakBefore');
    else {
      const attr = now.pageBreakBefore ? {} : { 'w:val': '0' };
      setChild(pPr, h('w:pageBreakBefore', attr), PPR_ORDER);
    }
  }
  return pPr.children.length ? pPr : null;
}

// Runs

/** The run formatting that editor marks can express. */
interface RunProps {
  bold: boolean;
  italic: boolean;
  underline: boolean;
  strike: boolean;
  position: 'superscript' | 'subscript' | null;
  color: string | null;
  font: string | null;
  size: number | null;
  highlight: string | null;
}

function readRunProps(rPr: XmlElement | undefined): RunProps {
  const vert = val(rPr, 'w:vertAlign');
  const u = child(rPr, 'w:u');
  const shd = child(rPr, 'w:shd');
  return {
    bold: toggle(rPr, 'w:b') === true,
    italic: toggle(rPr, 'w:i') === true,
    underline: !!u && (u.attrs['w:val'] ?? 'single') !== 'none',
    strike: toggle(rPr, 'w:strike') === true,
    position: vert === 'superscript' || vert === 'subscript' ? vert : null,
    color: cssHex(val(rPr, 'w:color')),
    font: safeFont(child(rPr, 'w:rFonts')?.attrs['w:ascii']),
    size: num(val(rPr, 'w:sz'), 2),
    highlight: HIGHLIGHTS[val(rPr, 'w:highlight') ?? ''] ?? cssHex(shd?.attrs['w:fill']),
  };
}

function propsFromMarks(marks: DocMark[]): RunProps {
  const get = (type: string) => marks.find((m) => m.type === type);
  const style = get('textStyle')?.attrs ?? {};
  const px = /^([\d.]+)(pt|px)?$/.exec(String(style.fontSize ?? ''));
  const highlight = get('highlight');
  const hex = (c: unknown) => {
    const v = hexFromCss(c);
    return v && `#${v.toLowerCase()}`;
  };
  const code = !!get('code');
  return {
    bold: !!get('bold'),
    italic: !!get('italic'),
    underline: !!get('underline'),
    strike: !!get('strike'),
    position: get('superscript') ? 'superscript' : get('subscript') ? 'subscript' : null,
    color: hex(style.color),
    font: safeFont(String(style.fontFamily ?? '').split(',')[0]) ?? (code ? 'Courier New' : null),
    size: px ? Number(px[1]) * (px[2] === 'px' ? 0.75 : 1) : null,
    highlight: highlight ? (hex(highlight.attrs?.color) ?? '#ffff00') : hex(style.backgroundColor),
  };
}

function marksFromProps(p: RunProps): DocMark[] {
  const marks: DocMark[] = [];
  for (const type of ['bold', 'italic', 'underline', 'strike'] as const) {
    if (p[type]) marks.push({ type });
  }
  if (p.position) marks.push({ type: p.position });
  if (p.highlight) marks.push({ type: 'highlight', attrs: { color: p.highlight } });
  const attrs: Record<string, string> = {};
  if (p.color) attrs.color = p.color;
  if (p.font) attrs.fontFamily = p.font;
  if (p.size) attrs.fontSize = `${p.size}pt`;
  if (Object.keys(attrs).length) marks.push({ type: 'textStyle', attrs });
  return marks;
}

export function buildRunProps(base: XmlElement | undefined, marks: DocMark[]): XmlElement | null {
  const rPr = base ? clone(base) : h('w:rPr');
  const was = readRunProps(base);
  const now = propsFromMarks(marks);
  const put = (name: string, attrs: Record<string, string | null> = {}) =>
    setChild(rPr, h(name, attrs), RPR_ORDER);
  const flag = (key: 'bold' | 'italic' | 'strike', names: string[]) => {
    if (was[key] === now[key]) return;
    for (const n of names) removeChild(rPr, n);
    if (now[key]) put(names[0]!);
  };
  flag('bold', ['w:b', 'w:bCs']);
  flag('italic', ['w:i', 'w:iCs']);
  flag('strike', ['w:strike']);
  if (was.underline !== now.underline) {
    if (now.underline) put('w:u', { 'w:val': 'single' });
    else removeChild(rPr, 'w:u');
  }
  if (was.position !== now.position) {
    if (now.position) put('w:vertAlign', { 'w:val': now.position });
    else removeChild(rPr, 'w:vertAlign');
  }
  if (was.color !== now.color) {
    if (now.color) put('w:color', { 'w:val': hexFromCss(now.color) });
    else removeChild(rPr, 'w:color');
  }
  if (was.font !== now.font) {
    if (now.font) {
      put('w:rFonts', {
        'w:ascii': now.font,
        'w:hAnsi': now.font,
        'w:eastAsia': now.font,
        'w:cs': now.font,
      });
    } else removeChild(rPr, 'w:rFonts');
  }
  if (was.size !== now.size) {
    const half = now.size && String(Math.round(now.size * 2));
    for (const n of ['w:sz', 'w:szCs']) half ? put(n, { 'w:val': half }) : removeChild(rPr, n);
  }
  if (was.highlight !== now.highlight) {
    removeChild(rPr, 'w:highlight');
    removeChild(rPr, 'w:shd');
    const name = Object.keys(HIGHLIGHTS).find((k) => HIGHLIGHTS[k] === now.highlight);
    if (name) put('w:highlight', { 'w:val': name });
    else if (now.highlight) {
      put('w:shd', { 'w:val': 'clear', 'w:color': 'auto', 'w:fill': hexFromCss(now.highlight) });
    }
  }
  return rPr.children.length ? rPr : null;
}

/** Formatting that is shown but has no mark of its own. Rendered through CSS selectors. */
function runFlags(rPr: XmlElement): string | null {
  const flags: string[] = [];
  const flag = (name: string, element: string, on: boolean) => {
    if (toggle(rPr, element) === on) flags.push(name);
  };
  flag('no-bold', 'w:b', false);
  flag('no-italic', 'w:i', false);
  flag('caps', 'w:caps', true);
  flag('small-caps', 'w:smallCaps', true);
  flag('double-strike', 'w:dstrike', true);
  flag('hidden', 'w:vanish', true);
  if (val(rPr, 'w:u') === 'none') flags.push('no-underline');
  return flags.join(' ') || null;
}

/**
 * Marks for a run. When marks alone cannot rebuild the run properties, a `docxRun` mark
 * points at the original ones.
 */
export function parseRunProps(
  rPr: XmlElement | undefined,
  store: (rPr: XmlElement) => string,
): DocMark[] {
  if (!rPr || elements(rPr).length === 0) return [];
  const marks = marksFromProps(readRunProps(rPr));
  const rebuilt = buildRunProps(undefined, marks);
  if (rebuilt && serialize(rebuilt) === serialize(rPr)) return marks;
  marks.push({
    type: 'docxRun',
    attrs: { docxRef: store(rPr), styleId: val(rPr, 'w:rStyle') ?? null, flags: runFlags(rPr) },
  });
  return marks;
}
