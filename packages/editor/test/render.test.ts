// Runs in Node, without a DOM.
import { expect, it } from 'vitest';
import { isSafeUrl, renderPost } from '../src/index.js';

const doc = (...content: any[]) => ({ type: 'doc', content });
const p = (...content: any[]) => ({ type: 'paragraph', content });
const t = (text: string, ...marks: any[]) => ({ type: 'text', text, marks });

it('renders clean HTML', () => {
  const html = renderPost(
    doc(
      { type: 'heading', attrs: { level: 2 }, content: [t('Title')] },
      p(t('a '), t('b', { type: 'bold' }), t('c', { type: 'bold' }, { type: 'italic' })),
      { type: 'bulletList', content: [{ type: 'listItem', content: [p(t('one'))] }] },
      { type: 'codeBlock', attrs: { language: 'js' }, content: [t('a < b')] },
      { type: 'image', attrs: { src: '/a.png', alt: 'A "cat"' } },
      { type: 'horizontalRule' },
      {
        type: 'table',
        content: [{ type: 'tableRow', content: [{ type: 'tableCell', content: [p(t('x'))] }] }],
      },
      p(t('link', { type: 'link', attrs: { href: '/about' } })),
      p(),
    ),
  );
  expect(html).toBe(
    '<h2>Title</h2><p>a <strong>b<em>c</em></strong></p><ul><li><p>one</p></li></ul>' +
      '<pre><code class="language-js">a &lt; b</code></pre>' +
      '<img src="/a.png" alt="A &quot;cat&quot;"><hr>' +
      '<table><tbody><tr><td><p>x</p></td></tr></tbody></table><p><a href="/about">link</a></p>',
  );
  expect(renderPost(doc(p()))).toBe('');
});

it('is safe with hostile JSON', () => {
  const html = renderPost(
    doc(
      p(t('<script>x</script>', { type: 'link', attrs: { href: 'java\nscript:x', onclick: 'x' } })),
      { type: 'image', attrs: { src: '"><script>x</script>', onerror: 'x' } },
      { type: 'heading', attrs: { level: '2><script>' }, content: [t('h')] },
      { type: 'codeBlock', attrs: { language: '"><script>' }, content: [t('c')] },
    ),
  );
  expect(html).not.toMatch(/<script|onclick|onerror|java/);
  expect(() => renderPost(doc({ type: 'script' }))).toThrow();
  expect(() => renderPost(doc({ type: 'listItem', content: [p()] }))).toThrow();
});

it('checks link addresses', () => {
  for (const ok of ['https://a.b', '/x', '#x', 'x?y=a:b', 'mailto:a@b.c', 'tel:+84'])
    expect(isSafeUrl(ok), ok).toBe(true);
  for (const bad of ['', null, ' javascript:x', 'java\tscript:x', 'data:text/html,x', 'VBScript:x'])
    expect(isSafeUrl(bad), String(bad)).toBe(false);
});
