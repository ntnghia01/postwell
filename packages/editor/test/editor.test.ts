// @vitest-environment jsdom
import { Editor } from '@tiptap/core';
import { afterEach, expect, it, vi } from 'vitest';
import { isUploading, type PostOptions, postExtensions, renderPost, toHTML } from '../src/index.js';

URL.createObjectURL = () => 'blob:preview';
URL.revokeObjectURL = () => {};

let editor: Editor;
const create = (content: string, options?: PostOptions) => {
  editor = new Editor({
    element: document.body.appendChild(document.createElement('div')),
    extensions: postExtensions(options),
    content,
  });
  return editor;
};
const html = () => toHTML(editor.state.doc);
const file = (name: string, type = 'image/png') => new File(['x'], name, { type });
const settle = () => new Promise((resolve) => setTimeout(resolve, 5));
const paste = (text: string) => editor.view.pasteHTML(text, new Event('paste') as ClipboardEvent);
afterEach(() => editor.destroy());

/** Uploads that finish when the test says so. */
function uploads() {
  const done: Record<string, (value: any) => void> = {};
  const fail: Record<string, (error: Error) => void> = {};
  const onImageUpload = vi.fn(
    (f: File) =>
      new Promise<any>((resolve, reject) => {
        done[f.name] = resolve;
        fail[f.name] = reject;
      }),
  );
  return { done, fail, onImageUpload };
}

it('keeps its own HTML unchanged', () => {
  const post =
    '<h2>T</h2><p>a <strong>b</strong> <em>c</em> <u>d</u> <s>e</s> <code>f</code><br>g</p><p></p>' +
    '<ul><li><p>1</p><ol start="3"><li><p>2</p></li></ol></li></ul>' +
    '<blockquote><p>q</p></blockquote><pre><code class="language-js">x\n  y</code></pre>' +
    '<img src="https://a.b/c.png" alt="c" title="t" width="10" height="20"><hr>' +
    '<table><tbody><tr><th colspan="2"><p>h</p></th></tr><tr><td><p>1</p></td><td><p>2</p></td></tr></tbody></table>' +
    '<p><a target="_blank" rel="sponsored" href="https://a.b">l</a></p>';
  create(post);
  expect(html()).toBe(post);
  // The server renders the same as the browser.
  expect(renderPost(editor.getJSON())).toBe(post);
  editor.commands.setContent(html());
  expect(html()).toBe(post);
});

it('cleans pasted content and keeps every heading', () => {
  create('');
  paste(
    '<h1 class="x" style="color:red">One</h1><h6>Six</h6>' +
      '<p style="font-size:40px"><a class="btn" href="https://a.b">ok</a> <a href="javascript:x">bad</a></p>' +
      '<img src="data:image/png;base64,AAAA"><img src="file:///c/a.png"><img src="https://a.b/c.png">',
  );
  expect(html()).toBe(
    '<h2>One</h2><h4>Six</h4><p><a href="https://a.b">ok</a> bad</p><img src="https://a.b/c.png">',
  );
});

it('uploads images in order and never puts the file in the post', async () => {
  const { done, onImageUpload } = uploads();
  create('<p>before</p><p></p><p>after</p>', { onImageUpload });
  editor.commands.setTextSelection(9);
  editor.commands.uploadImages([file('a'), file('b'), file('n', 'text/plain')]);
  await settle();
  expect(onImageUpload).toHaveBeenCalledTimes(2);
  expect(isUploading(editor)).toBe(true);
  expect(editor.view.dom.querySelectorAll('.postwell-uploading')).toHaveLength(2);
  expect(html()).toBe('<p>before</p><p></p><p>after</p>');

  // Writing goes on while the files are on their way.
  editor.view.dispatch(editor.state.tr.insertText('well ', 1));
  done.b!({ src: '/b.png', alt: 'B', width: 5 });
  await settle();
  expect(html()).not.toContain('<img');
  done.a!('/a.png');
  await settle();
  expect(html()).toBe(
    '<p>well before</p><img src="/a.png"><img src="/b.png" alt="B" width="5"><p></p><p>after</p>',
  );
  expect(isUploading(editor)).toBe(false);
  // The cursor stays in the empty line, below the images.
  editor.commands.insertContent('!');
  expect(html()).toContain('<p>!</p><p>after</p>');
});

it('places images after the block being written, also in lists', async () => {
  create('<ul><li><p>one</p></li><li><p>two</p></li></ul>', {
    onImageUpload: async () => '/a.png',
  });
  editor.commands.uploadImages([file('a')], 5);
  await settle();
  expect(html()).toBe('<ul><li><p>one</p><img src="/a.png"></li><li><p>two</p></li></ul>');
});

it('reports failed uploads and goes on with the others', async () => {
  const onImageUploadError = vi.fn();
  const onImageUpload = (f: File) => {
    if (f.name === 'a') throw new Error('too large');
    return Promise.resolve('/b.png');
  };
  create('<p>x</p>', { onImageUpload, onImageUploadError });
  editor.commands.uploadImages([file('a'), file('b')]);
  await settle();
  expect(onImageUploadError.mock.calls[0]![0].message).toBe('too large');
  expect(html()).toContain('<img src="/b.png">');
  expect(isUploading(editor)).toBe(false);
});

it('forgets an upload whose place was deleted, or whose editor is gone', async () => {
  const { done, onImageUpload } = uploads();
  create('<p>one</p><p>two</p><p>three</p>', { onImageUpload });
  editor.commands.uploadImages([file('a')], 7);
  await settle();
  editor.commands.deleteRange({ from: 3, to: 13 });
  done.a!('/a.png');
  await settle();
  expect(html()).not.toContain('<img');

  editor.commands.uploadImages([file('b')]);
  await settle();
  editor.destroy();
  done.b!('/b.png');
  await settle();
});

it('uploads pasted image files, but prefers text over the picture of it', async () => {
  const onImageUpload = vi.fn(async () => '/a.png');
  create('', { onImageUpload });
  const event = (content: string) =>
    Object.assign(new Event('paste', { bubbles: true, cancelable: true }), {
      clipboardData: {
        files: [file('a')],
        getData: (t: string) => (t === 'text/html' ? content : ''),
      },
    });
  editor.view.dom.dispatchEvent(event('<p>from Word</p>'));
  expect(onImageUpload).not.toHaveBeenCalled();
  expect(html()).toBe('<p>from Word</p>');
  editor.view.dom.dispatchEvent(event('<img src="https://a.b/c.png">'));
  await settle();
  expect(html()).toBe('<p>from Word</p><img src="/a.png">');
});

it('ignores image files without an upload handler', () => {
  create('<p>x</p>');
  expect(editor.commands.uploadImages([file('a')])).toBe(false);
});
