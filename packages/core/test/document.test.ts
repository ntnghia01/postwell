import { strToU8, zipSync } from 'fflate';
import { describe, expect, it } from 'vitest';
import { createDocx, type DocNode, newListId, openDocx } from '../src/index.js';
import { bodyOf, docx, edit, open, part, saved } from './helpers.js';

const PNG =
  'iVBORw0KGgoAAAANSUhEUgAAAAIAAAADCAIAAAA2iEnWAAAAEElEQVR4nGP4z8AARAwQCgAf7gP9i18U1AAAAABJRU5ErkJggg==';
const text = (value: string, ...marks: DocNode['marks'] & {}): DocNode => ({
  type: 'text',
  text: value,
  marks,
});
const p = (content: DocNode[], attrs?: Record<string, unknown>): DocNode => ({
  type: 'paragraph',
  attrs,
  content,
});
const r = (t: string, rPr = '') => `<w:r>${rPr && `<w:rPr>${rPr}</w:rPr>`}<w:t>${t}</w:t></w:r>`;

describe('content the editor does not understand', () => {
  const rich = [
    `<w:p w14:paraId="1A" w:rsidR="00F"><w:pPr><w:keepNext/><w:jc w:val="center"/></w:pPr>${r('x', '<w:rStyle w:val="E"/><w:b/><w:kern w:val="2"/>')}</w:p>`,
    `<w:p><w:bookmarkStart w:id="0" w:name="b"/>${r('a')}<w:bookmarkEnd w:id="0"/><w:ins w:id="1" w:author="N">${r('new')}</w:ins><w:del w:id="2" w:author="N"><w:r><w:delText>old</w:delText></w:r></w:del></w:p>`,
    `<w:p><w:r><w:t>n</w:t><w:footnoteReference w:id="2"/></w:r><m:oMath><m:r><m:t>x=1</m:t></m:r></m:oMath></w:p>`,
    `<w:sdt><w:sdtPr><w:id w:val="5"/></w:sdtPr><w:sdtContent><w:p>${r('in control')}</w:p></w:sdtContent></w:sdt>`,
    `<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText>TOC</w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>${r('One')}</w:p><w:p>${r('Two')}<w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>`,
    `<w:p>${r('end')}</w:p>`,
  ];

  it('is written back exactly when nothing changed', () => {
    expect(saved(open(rich.join('')))).toBe(rich.join(''));
  });

  it('survives an edit elsewhere in the document', () => {
    const doc = open(rich.join(''));
    const content = edit(doc, (c) => c.push(p([text('added')])));
    expect(saved(doc, content)).toBe(`${rich.join('')}<w:p>${r('added')}</w:p>`);
  });

  it('survives an edit in the same paragraph', () => {
    const doc = open(rich.join(''));
    const content = edit(doc, (c) => {
      for (const block of c) block.content?.push(text('!'));
    });
    const out = saved(doc, content);
    for (const piece of [
      'w14:paraId="1A" w:rsidR="00F"',
      '<w:pPr><w:keepNext/><w:jc w:val="center"/></w:pPr>',
      '<w:rPr><w:rStyle w:val="E"/><w:b/><w:kern w:val="2"/></w:rPr>',
      '<w:bookmarkStart w:id="0" w:name="b"/>',
      '<w:ins w:id="1" w:author="N"><w:r><w:t>new</w:t></w:r></w:ins>',
      '<w:delText>old</w:delText>',
      '<w:footnoteReference w:id="2"/>',
      '<m:t>x=1</m:t>',
      rich[4]!,
    ]) {
      expect(out).toContain(piece);
    }
  });

  it('keeps every other part of the package byte for byte', () => {
    const doc = open(rich[5]!, { 'word/header1.xml': '<x  a = "1" />', 'custom/x.bin': 'raw' });
    const { bytes } = doc.save(edit(doc, (c) => c.push(p([text('y')]))));
    expect(part(bytes, 'word/header1.xml')).toBe('<x  a = "1" />');
    expect(part(bytes, 'custom/x.bin')).toBe('raw');
  });

  it('does not duplicate ids when content is copied', () => {
    const doc = open(rich.join(''));
    const out = saved(
      doc,
      edit(doc, (c) => c.push(...structuredClone(c))),
    );
    expect(out.match(/w14:paraId/g)).toHaveLength(1);
    expect(out.match(/<w:bookmarkStart/g)).toHaveLength(1);
    expect(out.match(/<w:id /g)).toHaveLength(1);
    expect(out.match(/in control/g)).toHaveLength(2);
  });

  it('does not swallow the document when a field never closes', () => {
    const doc = open(
      `<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r></w:p><w:p>${r('still here')}</w:p>`,
    );
    expect(doc.content.content![1]!.content![0]!.text).toBe('still here');
  });

  it('ends a section once when its last paragraph is split', () => {
    const doc = open(`<w:p><w:pPr><w:sectPr/></w:pPr>${r('ab')}</w:p>`);
    const content = edit(doc, (c) => {
      const { attrs } = c[0]!;
      c.splice(0, 1, p([text('a')], attrs), p([text('b')], attrs));
    });
    expect(saved(doc, content)).toBe(
      `<w:p>${r('a')}</w:p><w:p><w:pPr><w:sectPr/></w:pPr>${r('b')}</w:p>`,
    );
  });

  it('turns parts of another file into text and says so', () => {
    const other = open(rich[3]!);
    const { bytes, warnings } = open('<w:p/>').save(other.content);
    expect(bodyOf(bytes)).toContain('in control');
    expect(warnings).toHaveLength(1);
  });
});

describe('formatting', () => {
  it('reads and writes marks', () => {
    const rPr =
      '<w:rFonts w:ascii="Georgia" w:hAnsi="Georgia" w:eastAsia="Georgia" w:cs="Georgia"/><w:b/><w:i/><w:strike/><w:color w:val="FF0000"/><w:sz w:val="28"/><w:szCs w:val="28"/><w:highlight w:val="yellow"/><w:u w:val="single"/><w:vertAlign w:val="superscript"/>';
    const doc = open(`<w:p>${r('x', rPr)}</w:p>`);
    const marks = doc.content.content![0]!.content![0]!.marks!;
    expect(marks.map((m) => m.type)).toEqual([
      'bold',
      'italic',
      'underline',
      'strike',
      'superscript',
      'highlight',
      'textStyle',
    ]);
    expect(marks.at(-1)!.attrs).toEqual({
      color: '#ff0000',
      fontFamily: 'Georgia',
      fontSize: '14pt',
    });
    expect(saved(createDocx(), { type: 'doc', content: [p([text('x', ...marks)])] })).toBe(
      `<w:p>${r('x', rPr)}</w:p>`,
    );
  });

  it('changes only the property the user changed', () => {
    const doc = open(
      `<w:p>${r('x', '<w:b/><w:bCs/><w:color w:val="1F3864" w:themeColor="accent1"/><w:u w:val="wave"/>')}</w:p>`,
    );
    const content = edit(doc, (c) => {
      const node = c[0]!.content![0]!;
      node.marks = node.marks!.filter((m) => m.type !== 'bold');
    });
    expect(saved(doc, content)).toBe(
      `<w:p>${r('x', '<w:color w:val="1F3864" w:themeColor="accent1"/><w:u w:val="wave"/>')}</w:p>`,
    );
  });

  it('changes paragraph attributes and keeps the rest', () => {
    const doc = open(
      `<w:p><w:pPr><w:keepLines/><w:spacing w:before="100" w:line="300" w:lineRule="exact"/><w:jc w:val="both"/><w:outlineLvl w:val="2"/></w:pPr></w:p>`,
    );
    expect(doc.content.content![0]!.attrs).toMatchObject({ align: 'justify', spaceBefore: 5 });
    const content = edit(doc, (c) => {
      Object.assign(c[0]!.attrs!, { align: 'right', spaceBefore: 6, indentFirstLine: -18 });
    });
    expect(saved(doc, content)).toBe(
      '<w:p><w:pPr><w:keepLines/><w:spacing w:line="300" w:lineRule="exact" w:before="120"/><w:ind w:hanging="360"/><w:jc w:val="right"/><w:outlineLvl w:val="2"/></w:pPr></w:p>',
    );
  });

  it('keeps tabs, line breaks, page breaks and spaces', () => {
    const body =
      '<w:p><w:r><w:t xml:space="preserve"> a</w:t><w:tab/><w:t>b</w:t></w:r><w:r><w:br/></w:r><w:r><w:br w:type="page"/></w:r></w:p>';
    const doc = open(body);
    expect(doc.content.content![0]!.content!.map((n) => n.text ?? n.type)).toEqual([
      ' a\tb',
      'hardBreak',
      'pageBreak',
    ]);
    expect(saved(createDocx(), doc.content)).toBe(body);
  });

  it('adds a heading style only when the document lacks it', () => {
    const doc = open('<w:p/>', {
      'word/styles.xml': `<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:style w:type="paragraph" w:default="1" w:styleId="a"><w:name w:val="Normal"/></w:style></w:styles>`,
    });
    const { bytes } = doc.save({
      type: 'doc',
      content: [p([text('T')], { styleId: 'Heading2' })],
    });
    const styles = openDocx(bytes).styles.styles;
    expect(styles.Heading2).toMatchObject({ name: 'heading 2', basedOn: 'a', headingLevel: 2 });
  });
});

describe('links', () => {
  const rels = (target: string) => ({
    'word/_rels/document.xml.rels': `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId9" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="${target}" TargetMode="External"/></Relationships>`,
  });
  const body = `<w:p><w:hyperlink r:id="rId9">${r('site')}</w:hyperlink></w:p>`;

  it('reads links and reuses their relationship', () => {
    const doc = open(body, rels('https://example.com/?a=1&amp;b=2'));
    const link = { type: 'link', attrs: { href: 'https://example.com/?a=1&b=2' } };
    expect(doc.content.content![0]!.content![0]!.marks).toEqual([link]);
    const content = edit(doc, (c) => c[0]!.content!.push(text('!', link)));
    const { bytes } = doc.save(content);
    expect(part(bytes, 'word/_rels/document.xml.rels')!.match(/<Relationship /g)).toHaveLength(1);
    expect(bodyOf(bytes)).toContain('r:id="rId9"');
  });

  it('never exposes or writes script links', () => {
    const doc = open(body, rels('javascript:alert(1)'));
    expect(JSON.stringify(doc.content)).not.toContain('javascript');
    const link = { type: 'link', attrs: { href: 'javascript:alert(1)' } };
    const { bytes, warnings } = createDocx().save({
      type: 'doc',
      content: [p([text('x', link)])],
    });
    expect(part(bytes, 'word/_rels/document.xml.rels')).not.toContain('javascript');
    expect(warnings).toHaveLength(1);
  });
});

describe('lists', () => {
  it('creates one definition per new list', () => {
    const [a, b] = [newListId('bullet'), newListId('decimal', 'x', 5)];
    const { bytes, warnings } = createDocx().save({
      type: 'doc',
      content: [
        p([text('1')], { numId: a, level: 0 }),
        p([text('2')], { numId: a, level: 1 }),
        p([text('3')], { numId: b, level: 0 }),
      ],
    });
    expect(warnings).toEqual([]);
    const again = openDocx(bytes);
    const attrs = again.content.content!.map((n) => [n.attrs!.numId, n.attrs!.level]);
    expect(attrs).toEqual([
      ['1', 0],
      ['1', 1],
      ['2', 0],
    ]);
    expect(again.numbering['2']!.levels[0]).toMatchObject({ format: 'decimal', start: 5 });
    expect(part(bytes, 'word/numbering.xml')).toMatch(
      /<w:abstractNum .*<w:abstractNum .*<w:num .*<w:num /s,
    );
  });

  it('saves the nested lists, headings and quotes of a standard Tiptap document', () => {
    const item = (...content: DocNode[]): DocNode => ({ type: 'listItem', content });
    const { bytes, warnings } = createDocx().save({
      type: 'doc',
      content: [
        { type: 'heading', attrs: { level: 1, textAlign: 'center' }, content: [text('H')] },
        {
          type: 'bulletList',
          content: [
            item(p([text('a')]), {
              type: 'orderedList',
              attrs: { start: 1 },
              content: [item(p([text('b')]), p([text('b2')]))],
            }),
          ],
        },
        { type: 'blockquote', content: [p([text('q')])] },
        { type: 'codeBlock', content: [text('l1\nl2')] },
      ],
    });
    expect(warnings).toEqual([]);
    const out = openDocx(bytes).content.content!.map((n) => ({ ...n.attrs, docxRef: undefined }));
    expect(out).toEqual([
      { styleId: 'Heading1', align: 'center' },
      { numId: '1', level: 0 },
      { numId: '2', level: 1 },
      { indentLeft: 72 },
      { styleId: 'Quote' },
      { styleId: 'Code' },
      { styleId: 'Code' },
    ]);
  });
});

describe('tables', () => {
  const tc = (t: string, pr = '') =>
    `<w:tc>${pr && `<w:tcPr>${pr}</w:tcPr>`}${t ? `<w:p>${r(t)}</w:p>` : '<w:p/>'}</w:tc>`;
  const table = `<w:tbl><w:tblPr><w:tblStyle w:val="X"/></w:tblPr><w:tblGrid><w:gridCol w:w="1500"/><w:gridCol w:w="3000"/></w:tblGrid><w:tr>${tc('a', '<w:vMerge w:val="restart"/>')}${tc('b')}</w:tr><w:tr>${tc('', '<w:vMerge/>')}${tc('c')}</w:tr><w:tr>${tc('d', '<w:gridSpan w:val="2"/>')}</w:tr></w:tbl>`;

  it('reads merged cells', () => {
    const rows = open(table).content.content![0]!.content!;
    expect(
      rows.map((row) => row.content!.map((c) => [c.attrs!.rowspan, c.attrs!.colspan])),
    ).toEqual([
      [
        [2, 1],
        [1, 1],
      ],
      [[1, 1]],
      [[1, 2]],
    ]);
    expect(rows[0]!.content![1]!.attrs!.colwidth).toEqual([200]);
  });

  it('keeps table properties and merges when one cell changes', () => {
    const doc = open(`${table}<w:p/>`);
    const content = edit(doc, (c) => {
      c[0]!.content![0]!.content![0]!.content![0]!.content![0]!.text = 'A';
    });
    const out = saved(doc, content);
    expect(out).toContain('<w:tblStyle w:val="X"/>');
    expect(out).toContain('<w:gridCol w:w="1500"/><w:gridCol w:w="3000"/>');
    expect(out).toContain('<w:gridSpan w:val="2"/>');
    const again = open(out).content;
    const shape = (n: DocNode): unknown => [
      n.type,
      n.text,
      n.attrs?.rowspan,
      n.attrs?.colspan,
      n.content?.map(shape),
    ];
    expect(shape(again)).toEqual(shape(content));
  });

  it('ends a cell with a paragraph, as Word requires', () => {
    const inner: DocNode = {
      type: 'table',
      content: [{ type: 'tableRow', content: [{ type: 'tableCell', content: [p([])] }] }],
    };
    const outer = structuredClone(inner);
    outer.content![0]!.content![0]!.content = [inner];
    const out = saved(createDocx(), { type: 'doc', content: [outer] });
    expect(out).toContain('</w:tbl><w:p/></w:tc>');
    expect(out).toMatch(/<\/w:tbl><w:p\/>$/);
  });

  it('keeps tables it cannot edit as they are', () => {
    const odd = table.replace('<w:tr>', '<w:tr><w:trPr><w:gridAfter w:val="1"/></w:trPr>');
    const doc = open(`${odd}<w:p/>`);
    expect(doc.content.content![0]!.type).toBe('docxBlock');
    expect(saved(doc)).toBe(`${odd}<w:p/>`);
  });
});

describe('images', () => {
  const image = (attrs = {}): DocNode => ({
    type: 'image',
    attrs: { src: `data:image/png;base64,${PNG}`, ...attrs },
  });

  it('embeds an image, reads it back and resizes it', () => {
    const { bytes, warnings } = createDocx().save({
      type: 'doc',
      content: [p([image({ width: 20, height: 30, alt: 'dot' })])],
    });
    expect(warnings).toEqual([]);
    expect(part(bytes, '[Content_Types].xml')).toContain('Extension="png"');
    const doc = openDocx(bytes);
    const read = doc.content.content![0]!.content![0]!;
    expect(read.attrs).toMatchObject({ width: 20, height: 30, alt: 'dot' });
    expect(read.attrs!.src).toBe(image().attrs!.src);
    read.attrs!.width = 40;
    expect(saved(doc, doc.content).match(/cx="381000"/g)).toHaveLength(2);
  });

  it('does not load or save remote images', () => {
    const { warnings } = createDocx().save({
      type: 'doc',
      content: [p([image({ src: 'https://example.com/a.png' })])],
    });
    expect(warnings).toHaveLength(1);
  });
});

describe('opening unsafe or wrong files', () => {
  it.each([
    ['text', strToU8('hello')],
    ['another zip', zipSync({ 'a.txt': strToU8('x') })],
    ['an old .doc', new Uint8Array([0xd0, 0xcf, 0x11, 0xe0])],
    ['nothing', new Uint8Array()],
  ])('rejects %s with a clear error', (_, bytes) => {
    expect(() => openDocx(bytes)).toThrowError(expect.objectContaining({ name: 'DocxError' }));
  });

  it('stops before unpacking a zip bomb', () => {
    const bomb = docx('<w:p/>', { 'word/big.bin': new Uint8Array(5_000_000) });
    expect(() => openDocx(bomb, { maxUncompressedSize: 1_000_000 })).toThrow(/too large/);
  });

  it('rejects a zip whose header lies about the size', () => {
    const bomb = docx('<w:p/>', { 'word/big.bin': new Uint8Array(5_000_000) });
    const view = new DataView(bomb.buffer);
    for (let i = 0; i < bomb.length - 4; i++) {
      if (view.getUint32(i, true) === 0x02014b50 && view.getUint32(i + 24, true) === 5_000_000) {
        view.setUint32(i + 24, 10, true);
      }
    }
    let size = 0;
    try {
      size = openDocx(bomb, { maxUncompressedSize: 1_000_000 }).save().bytes.length;
    } catch {}
    expect(size).toBeLessThan(1_000_000);
  });
});
