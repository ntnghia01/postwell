import { parseParagraphProps } from './props.js';
import { child, childrenNamed, h, val, type XmlElement } from './xml.js';

export interface NumberingLevel {
  format: string;
  /** Label template, such as `%1.%2.` */
  text: string;
  start: number;
  /** Points. */
  left: number;
  hanging: number;
}

export interface NumberingDefinition {
  /** Lists that share this key continue each other's numbers. */
  key: string;
  levels: NumberingLevel[];
  /** Start values that restart the count, by level. */
  restarts: (number | undefined)[];
}

export type Numbering = Record<string, NumberingDefinition>;

const NEW_LIST = /^new:(bullet|decimal):([\w-]+)(?:@(\d{1,9}))?$/;

/** An id for a list that does not exist in the document yet. It is created on save. */
export function newListId(
  kind: 'bullet' | 'decimal',
  key: string = crypto.randomUUID().slice(0, 8),
  start?: number,
): string {
  return `new:${kind}:${key}${start != null ? `@${start}` : ''}`;
}

const BULLETS = ['•', '◦', '▪'];
const ORDERED = ['decimal', 'lowerLetter', 'lowerRoman'];

function newListDefinition(numId: string): NumberingDefinition | null {
  const m = NEW_LIST.exec(numId);
  if (!m) return null;
  const levels = Array.from({ length: 9 }, (_, i) => ({
    format: m[1] === 'bullet' ? 'bullet' : ORDERED[i % 3]!,
    text: m[1] === 'bullet' ? BULLETS[i % 3]! : `%${i + 1}.`,
    start: i === 0 && m[3] ? Number(m[3]) : 1,
    left: 36 * (i + 1),
    hanging: 18,
  }));
  return { key: numId, levels, restarts: [] };
}

export function getListDefinition(numbering: Numbering, numId: string | null) {
  if (numId == null || numId === '0') return null;
  return Object.hasOwn(numbering, numId) ? numbering[numId]! : newListDefinition(numId);
}

/** Bullets are often stored as code points of symbol fonts that browsers do not have. */
function bulletText(text: string): string {
  const known: Record<string, string> = {
    '\uf0b7': '•',
    '\uf0a7': '▪',
    '\uf0d8': '➢',
    '\uf0fc': '✓',
    '\uf076': '❖',
    '\uf02d': '-',
    o: '◦',
    '': '',
  };
  return known[text] ?? (/[\ue000-\uf8ff]/.test(text) ? '•' : text);
}

export function parseNumbering(root: XmlElement | undefined): Numbering {
  const abstracts = childrenNamed(root, 'w:abstractNum');
  const parseLevel = (lvl: XmlElement): NumberingLevel => {
    const p = parseParagraphProps(child(lvl, 'w:pPr'));
    const format = val(lvl, 'w:numFmt') ?? 'decimal';
    const text = val(lvl, 'w:lvlText') ?? '';
    return {
      format,
      text: format === 'bullet' ? bulletText(text) : text,
      start: Number(val(lvl, 'w:start') ?? 0) || 0,
      left: p.indentLeft ?? 0,
      hanging: Math.max(0, -(p.indentFirstLine ?? 0)),
    };
  };
  const levelsOf = (el: XmlElement | undefined): NumberingLevel[] => {
    const levels: NumberingLevel[] = [];
    for (const lvl of childrenNamed(el, 'w:lvl')) {
      const i = Number(lvl.attrs['w:ilvl']);
      if (i >= 0 && i < 9) levels[i] = parseLevel(lvl);
    }
    return levels;
  };

  const numbering: Numbering = {};
  for (const num of childrenNamed(root, 'w:num')) {
    const id = num.attrs['w:numId'];
    if (!id) continue;
    let abstract = abstracts.find(
      (a) => a.attrs['w:abstractNumId'] === val(num, 'w:abstractNumId'),
    );
    const link = val(abstract, 'w:numStyleLink');
    if (link) abstract = abstracts.find((a) => val(a, 'w:styleLink') === link) ?? abstract;
    const levels = levelsOf(abstract);
    const restarts: (number | undefined)[] = [];
    for (const override of childrenNamed(num, 'w:lvlOverride')) {
      const i = Number(override.attrs['w:ilvl']);
      if (!(i >= 0 && i < 9)) continue;
      const lvl = child(override, 'w:lvl');
      if (lvl) levels[i] = parseLevel(lvl);
      const start = val(override, 'w:startOverride');
      if (start != null) restarts[i] = Number(start) || 0;
    }
    numbering[id] = { key: `a${abstract?.attrs['w:abstractNumId'] ?? id}`, levels, restarts };
  }
  return numbering;
}

function letters(n: number): string {
  if (n < 1) return '';
  // Word repeats the letter after z: aa, bb, cc.
  return String.fromCharCode(97 + ((n - 1) % 26)).repeat(Math.min(20, Math.ceil(n / 26)));
}

function roman(n: number): string {
  if (n < 1 || n > 3999) return String(n);
  const table: [number, string][] = [
    [1000, 'm'],
    [900, 'cm'],
    [500, 'd'],
    [400, 'cd'],
    [100, 'c'],
    [90, 'xc'],
    [50, 'l'],
    [40, 'xl'],
    [10, 'x'],
    [9, 'ix'],
    [5, 'v'],
    [4, 'iv'],
    [1, 'i'],
  ];
  let out = '';
  let rest = n;
  for (const [value, symbol] of table) {
    while (rest >= value) {
      out += symbol;
      rest -= value;
    }
  }
  return out;
}

export function formatNumber(n: number, format: string): string {
  switch (format) {
    case 'lowerLetter':
      return letters(n);
    case 'upperLetter':
      return letters(n).toUpperCase();
    case 'lowerRoman':
      return roman(n);
    case 'upperRoman':
      return roman(n).toUpperCase();
    case 'decimalZero':
      return String(n).padStart(2, '0');
    case 'none':
      return '';
    default:
      return String(n);
  }
}

export interface ListLabel {
  text: string;
  left: number;
  hanging: number;
}

/** Computes list labels. Call the returned function once per list paragraph, in order. */
export function createListCounter(numbering: Numbering) {
  const counters = new Map<string, (number | undefined)[]>();
  const started = new Set<string>();
  return (numId: string, level: number): ListLabel | null => {
    const def = getListDefinition(numbering, numId);
    const lvl = def?.levels[level];
    if (!def || !lvl) return null;
    let counts = counters.get(def.key);
    if (!counts) {
      counts = [];
      counters.set(def.key, counts);
    }
    if (!started.has(numId)) {
      started.add(numId);
      def.restarts.forEach((start, i) => {
        if (start != null) counts[i] = start - 1;
      });
    }
    counts[level] = (counts[level] ?? lvl.start - 1) + 1;
    counts.length = level + 1;
    const text = lvl.text.replace(/%([1-9])/g, (_, d: string) => {
      const i = Number(d) - 1;
      const other = def.levels[i];
      return other ? formatNumber(counts[i] ?? other.start, other.format) : '';
    });
    return { text, left: lvl.left, hanging: lvl.hanging };
  };
}

/** Adds the definition of a new list to `numbering.xml` and returns its `w:numId`. */
export function addListDefinition(root: XmlElement, newId: string): string | null {
  const def = newListDefinition(newId);
  if (!def) return null;
  const next = (name: string, attr: string) =>
    Math.max(0, ...childrenNamed(root, name).map((e) => Number(e.attrs[attr]) || 0)) + 1;
  const abstractId = next('w:abstractNum', 'w:abstractNumId');
  const numId = next('w:num', 'w:numId');
  const abstract = h(
    'w:abstractNum',
    { 'w:abstractNumId': abstractId },
    h('w:multiLevelType', { 'w:val': 'hybridMultilevel' }),
    ...def.levels.map((l, i) =>
      h(
        'w:lvl',
        { 'w:ilvl': i },
        h('w:start', { 'w:val': l.start }),
        h('w:numFmt', { 'w:val': l.format }),
        h('w:lvlText', { 'w:val': l.text }),
        h('w:lvlJc', { 'w:val': 'left' }),
        h('w:pPr', {}, h('w:ind', { 'w:left': l.left * 20, 'w:hanging': l.hanging * 20 })),
      ),
    ),
  );
  const num = h('w:num', { 'w:numId': numId }, h('w:abstractNumId', { 'w:val': abstractId }));
  // The schema wants every abstractNum before the first num, and nums before numIdMacAtCleanup.
  const at = (names: string[]) => {
    const i = root.children.findIndex((c) => typeof c !== 'string' && names.includes(c.name));
    return i < 0 ? root.children.length : i;
  };
  root.children.splice(at(['w:num', 'w:numIdMacAtCleanup']), 0, abstract);
  root.children.splice(at(['w:numIdMacAtCleanup']), 0, num);
  return String(numId);
}
