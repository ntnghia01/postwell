import { createDocx, type DocNode, newListId, openDocx } from '@docxwell/core';

const t = (text: string, ...marks: DocNode['marks'] & {}): DocNode => ({
  type: 'text',
  text,
  marks,
});
const p = (attrs: object, ...content: DocNode[]): DocNode => ({
  type: 'paragraph',
  attrs,
  content,
});
const cell = (text: string, attrs = {}): DocNode => ({
  type: 'tableCell',
  attrs,
  content: [p({}, t(text))],
});

/** Built with the library itself, then opened like any other file. */
export function sampleDocument() {
  const steps = newListId('decimal');
  const points = newListId('bullet');
  const { bytes } = createDocx().save({
    type: 'doc',
    content: [
      p({ styleId: 'Title' }, t('Welcome to Docxwell')),
      p(
        {},
        t('This is a real '),
        t('.docx', { type: 'bold' }),
        t(' file, opened and edited in your browser. Nothing is uploaded. See the '),
        t('OOXML standard', {
          type: 'link',
          attrs: {
            href: 'https://ecma-international.org/publications-and-standards/standards/ecma-376/',
          },
        }),
        t(' for the format.'),
      ),
      p({ styleId: 'Heading1' }, t('Try it')),
      p({ numId: steps, level: 0 }, t('Open one of your own files.')),
      p({ numId: steps, level: 0 }, t('Change something.')),
      p({ numId: steps, level: 1 }, t('Tab and Shift+Tab move list items.')),
      p({ numId: steps, level: 0 }, t('Save it and open the result in Word.')),
      p({ styleId: 'Heading1' }, t('What it handles')),
      p(
        { numId: points, level: 0 },
        t('Text: ', { type: 'bold' }),
        t('italic', { type: 'italic' }),
        t(', '),
        t('underline', { type: 'underline' }),
        t(', '),
        t('color', { type: 'textStyle', attrs: { color: '#c0392b' } }),
        t(' and '),
        t('highlight', { type: 'highlight', attrs: { color: '#ffff00' } }),
        t('.'),
      ),
      p({ numId: points, level: 0 }, t('Styles, lists, tables, images and links.')),
      {
        type: 'table',
        content: [
          {
            type: 'tableRow',
            content: ['Feature', 'Status'].map((s) => cell(s, { background: '#dfe8fb' })),
          },
          { type: 'tableRow', content: [cell('Merged cells'), cell('Supported')] },
          { type: 'tableRow', content: [cell('Anything unknown'), cell('Kept as it was')] },
        ],
      },
      p({ align: 'center', spaceBefore: 12 }, t('Happy editing!')),
    ],
  });
  return openDocx(bytes);
}
