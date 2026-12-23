import { describe, expect, it } from 'vitest';
import { parseXml, serialize } from '../src/xml.js';

describe('parseXml', () => {
  it('round-trips elements, attributes, entities and whitespace', () => {
    const xml = '<a x="1 &amp; &quot;2&quot;"> t &lt; <b/>\n<c>é😀</c></a>';
    expect(serialize(parseXml(xml))).toBe(xml);
  });

  it('refuses DOCTYPE, which entity attacks need', () => {
    const bomb = '<!DOCTYPE a [<!ENTITY x "boom">]><a>&x;</a>';
    expect(() => parseXml(bomb)).toThrow(/DOCTYPE/);
  });

  it.each(['<a>', '<a></b>', '<a x=1/>', 'x<a/>', '<a/><b/>', '', '<a'])('rejects %j', (xml) => {
    expect(() => parseXml(xml)).toThrow();
  });

  it('rejects extreme nesting instead of overflowing the stack', () => {
    expect(() => parseXml('<a>'.repeat(100_000))).toThrow(/too deeply/);
  });

  it('maps unusual prefixes to the usual ones', () => {
    const w = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
    expect(serialize(parseXml(`<ns0:p xmlns:ns0="${w}" ns0:x="1"/>`))).toBe(
      `<w:p xmlns:w="${w}" w:x="1"/>`,
    );
    expect(serialize(parseXml(`<p xmlns="${w}"/>`))).toBe(`<w:p xmlns:w="${w}"/>`);
  });

  it('drops characters that XML cannot hold', () => {
    expect(serialize('a\u0000b\ud800c😀')).toBe('abc😀');
  });
});
