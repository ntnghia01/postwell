// @vitest-environment jsdom
import { createDocx, type DocNode, type DocxDocument, openDocx } from '@postwell/docx';
import { Editor } from '@tiptap/core';
import { afterEach, describe, expect, it } from 'vitest';
import { bodyOf, open } from '../../docx/test/helpers.js';
import { docxEditorOptions, flattenLists, saveDocx } from '../src/index.js';

let editor: Editor;
const start = (document: DocxDocument) => {
  editor = new Editor({
    element: globalThis.document.createElement('div'),
    ...docxEditorOptions(document),
  });
  return editor;
};
afterEach(() => editor?.destroy());

const r = (t: string, rPr = '') => `<w:r>${rPr && `<w:rPr>${rPr}</w:rPr>`}<w:t>${t}</w:t></w:r>`;
const press = (key: string, init: KeyboardEventInit = {}) =>
  editor.view.someProp('handleKeyDown', (f) =>
    f(editor.view, new KeyboardEvent('keydown', { key, ...init })),
  );
const paragraphs = () =>
  (editor.getJSON() as DocNode).content!.map((n) => [
    n.content?.map((c) => c.text).join('') ?? '',
    n.attrs!.styleId,
    n.attrs!.level,
  ]);
const labels = () =>
  [...editor.view.dom.querySelectorAll('[data-marker]')].map((e) => e.getAttribute('data-marker'));

const cell = (t: string, pr = '') => `<w:tc><w:tcPr>${pr}</w:tcPr><w:p>${r(t)}</w:p></w:tc>`;
const COMPLEX = [
  `<w:p w14:paraId="1"><w:pPr><w:keepNext/></w:pPr>${r('a', '<w:b/><w:i/><w:color w:val="FF0000"/>')}${r('b', '<w:rStyle w:val="X"/><w:kern w:val="2"/>')}</w:p>`,
  `<w:p><w:bookmarkStart w:id="0" w:name="b"/>${r('c')}<w:bookmarkEnd w:id="0"/><w:ins w:id="1">${r('d')}</w:ins><w:r><w:br/></w:r></w:p>`,
  `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="1500"/><w:gridCol w:w="1511"/></w:tblGrid><w:tr>${cell('1', '<w:vMerge w:val="restart"/><w:shd w:val="clear" w:fill="AABBCC"/>')}${cell('2')}</w:tr><w:tr><w:tc><w:tcPr><w:vMerge/></w:tcPr><w:p/></w:tc>${cell('3')}</w:tr></w:tbl>`,
  `<w:sdt><w:sdtContent><w:p>${r('e')}</w:p></w:sdtContent></w:sdt>`,
  `<w:p>${r('end')}</w:p>`,
].join('');

describe('DocxKit', () => {
  it('saves an untouched document exactly as it was', () => {
    const doc = open(COMPLEX);
    start(doc);
    const { bytes, warnings } = saveDocx(editor);
    expect(warnings).toEqual([]);
    expect(bodyOf(bytes)).toBe(bodyOf(doc.save().bytes));
    expect(bodyOf(bytes)).toContain('w14:paraId="1"');
  });

  it('keeps everything through copy and paste of the whole document', () => {
    const doc = open(COMPLEX);
    start(doc);
    const html = editor.getHTML();
    editor.commands.setContent(html);
    expect(bodyOf(saveDocx(editor).bytes)).toBe(bodyOf(doc.save().bytes));
  });

  it('applies marks and styles that reach the file', () => {
    start(open(`<w:p>${r('hello')}</w:p>`));
    editor.chain().selectAll().toggleBold().setColor('#00ff00').setDocxHeading(2).run();
    editor.chain().setDocxAlign('center').setFontSize('20pt').run();
    const [p] = openDocx(saveDocx(editor).bytes).content.content!;
    expect(p!.attrs).toMatchObject({ styleId: 'Heading2', align: 'center' });
    expect(p!.content![0]!.marks).toEqual([
      { type: 'bold' },
      { type: 'textStyle', attrs: { color: '#00ff00', fontSize: '20pt' } },
    ]);
    expect(editor.view.dom.querySelector('h2')).toBeTruthy();
  });

  it('follows a heading with a normal paragraph', () => {
    start(createDocx());
    editor.chain().insertContent('Title').setDocxHeading(1).focus('end').run();
    press('Enter');
    expect(paragraphs()).toEqual([
      ['Title', 'Heading1', null],
      ['', null, null],
    ]);
  });

  it('builds, nests, numbers and leaves lists from the keyboard', () => {
    start(createDocx());
    editor.commands.insertContent('one');
    editor.commands.toggleDocxList('decimal');
    press('Enter');
    press('Tab');
    editor.commands.insertContent('sub');
    press('Enter');
    press('Tab', { shiftKey: true });
    editor.commands.insertContent('two');
    expect(labels()).toEqual(['1.', 'a.', '2.']);
    press('Enter');
    expect(labels()).toHaveLength(4);
    press('Enter');
    expect(labels()).toEqual(['1.', 'a.', '2.']);
    expect(paragraphs().at(-1)).toEqual(['', null, null]);
    expect(saveDocx(editor).warnings).toEqual([]);
  });

  it('turns typed shortcuts into lists and headings', () => {
    start(createDocx());
    const type = (text: string) => {
      for (const char of text) {
        const { from, to } = editor.state.selection;
        const handled = editor.view.someProp('handleTextInput', (f) =>
          f(editor.view, from, to, char, () => editor.state.tr.insertText(char, from, to)),
        );
        if (!handled) editor.view.dispatch(editor.state.tr.insertText(char, from, to));
      }
    };
    type('1. first');
    expect(labels()).toEqual(['1.']);
    press('Enter');
    press('Enter');
    type('## Heading');
    expect(paragraphs()).toEqual([
      ['first', null, 0],
      ['Heading', 'Heading2', null],
    ]);
  });

  it('merges and splits table cells into valid files', () => {
    start(createDocx());
    editor.commands.insertTable({ rows: 3, cols: 3, withHeaderRow: true });
    const cells: number[] = [];
    editor.state.doc.descendants((node, pos) => {
      if (node.type.name === 'tableHeader') cells.push(pos);
    });
    editor.commands.setCellSelection({ anchorCell: cells[0]!, headCell: cells[1]! });
    expect(editor.can().mergeCells()).toBe(true);
    editor.commands.mergeCells();
    editor.commands.addRowAfter();
    const { bytes, warnings } = saveDocx(editor);
    expect(warnings).toEqual([]);
    const table = openDocx(bytes).content.content!.find((n) => n.type === 'table')!;
    expect(table.content).toHaveLength(4);
    expect(table.content![0]!.content![0]!.attrs!.colspan).toBe(2);
    expect(table.content![0]!.content![0]!.type).toBe('tableHeader');
  });

  it('ignores unsafe pasted content', () => {
    start(createDocx());
    editor.commands.setContent(
      '<p data-docx-p=\'{"align":"x;position:fixed","indentLeft":"9pt;color:red"}\'><a href="javascript:alert(1)">x</a><img src="https://t.example/p.png"><img src=x onerror=alert(1)></p>',
    );
    const html = editor.getHTML();
    expect(html).not.toMatch(/javascript|fixed|red|<img/);
  });

  it('removes its style sheet with the editor', () => {
    const before = document.head.children.length;
    const own = start(createDocx());
    expect(document.head.querySelectorAll('style').length).toBeGreaterThan(0);
    own.destroy();
    expect(
      [...document.head.querySelectorAll('style')].filter((s) =>
        s.textContent!.includes('.postwell-docx-'),
      ),
    ).toEqual([]);
    expect(document.head.children.length).toBeLessThanOrEqual(before + 1);
  });
});

it('flattens nested HTML lists', () => {
  const out = document.createElement('div');
  out.innerHTML = flattenLists('<ul><li>a<ol><li><p>b</p><p>c</p></li></ol></li><li>d</li></ul>');
  const attrs = [...out.children].map((p) => JSON.parse(p.getAttribute('data-docx-p')!));
  expect([...out.children].map((p) => p.textContent)).toEqual(['a', 'b', 'c', 'd']);
  expect(attrs.map((a) => a.level ?? a.indentLeft)).toEqual([0, 1, 72, 0]);
  expect(attrs[0].numId).toBe(attrs[3].numId);
});
