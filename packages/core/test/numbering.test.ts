import { expect, it } from 'vitest';
import { createListCounter, newListId } from '../src/index.js';
import { formatNumber, parseNumbering } from '../src/numbering.js';
import { stylesToCss } from '../src/styles.js';
import { parseXml } from '../src/xml.js';

it('formats numbers like Word', () => {
  expect([1, 26, 27, 53].map((n) => formatNumber(n, 'lowerLetter'))).toEqual([
    'a',
    'z',
    'aa',
    'aaa',
  ]);
  expect([4, 1994].map((n) => formatNumber(n, 'upperRoman'))).toEqual(['IV', 'MCMXCIV']);
});

it('counts levels, continues shared lists and applies restarts', () => {
  const lvl = (i: number, t: string) =>
    `<w:lvl w:ilvl="${i}"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="${t}"/></w:lvl>`;
  const numbering = parseNumbering(
    parseXml(
      `<w:numbering xmlns:w="w"><w:abstractNum w:abstractNumId="0">${lvl(0, '%1.')}${lvl(1, '%1.%2')}</w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num><w:num w:numId="2"><w:abstractNumId w:val="0"/></w:num><w:num w:numId="3"><w:abstractNumId w:val="0"/><w:lvlOverride w:ilvl="0"><w:startOverride w:val="1"/></w:lvlOverride></w:num></w:numbering>`,
    ),
  );
  const next = createListCounter(numbering);
  const steps: [string, number][] = [
    ['1', 0],
    ['1', 1],
    ['1', 1],
    ['1', 0],
    ['1', 1],
    ['2', 0],
    ['3', 0],
    ['3', 0],
  ];
  expect(steps.map(([id, level]) => next(id, level)?.text)).toEqual([
    '1.',
    '1.1',
    '1.2',
    '2.',
    '2.1',
    '3.',
    '1.',
    '2.',
  ]);
  expect(next('0', 0)).toBeNull();
  expect(next(newListId('bullet'), 1)?.text).toBe('◦');
});

it('escapes style names in CSS', () => {
  const css = stylesToCss(
    {
      defaultCss: {},
      styles: {
        x: {
          id: '"]{}</style>',
          name: '',
          type: 'paragraph',
          basedOn: null,
          next: null,
          isDefault: false,
          headingLevel: null,
          numId: null,
          numLevel: 0,
          hasBorders: false,
          css: { color: '#000000' },
        },
      },
    },
    '.a',
  );
  expect(css).not.toContain('</style>');
  expect(css.split('\n').at(-1)!.match(/[{}]/g)).toHaveLength(2);
});
