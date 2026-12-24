// @vitest-environment jsdom
import type { Editor } from '@tiptap/core';
import { act, createRef, StrictMode, useState } from 'react';
import { createRoot, type Root } from 'react-dom/client';
import { renderToString } from 'react-dom/server';
import { afterEach, beforeEach, expect, it, vi as mock } from 'vitest';
import { PostEditor, type PostEditorProps, vi } from '../src/index.js';

(globalThis as any).IS_REACT_ACT_ENVIRONMENT = true;
URL.createObjectURL = () => 'blob:preview';
URL.revokeObjectURL = () => {};

let host: HTMLElement;
let root: Root;
const ref = createRef<Editor | null>();
beforeEach(() => {
  host = document.body.appendChild(document.createElement('div'));
  root = createRoot(host);
});
afterEach(() => act(async () => root.unmount()));
const render = (props: PostEditorProps) =>
  act(async () =>
    root.render(
      <StrictMode>
        <PostEditor ref={ref} {...props} />
      </StrictMode>,
    ),
  );
const button = (name: string) =>
  host.querySelector<HTMLButtonElement>(`button[aria-label="${name}"]`)!;

it('works like a form field', async () => {
  const seen: string[] = [];
  function Form() {
    const [value, setValue] = useState('<p>one</p>');
    seen.push(value);
    return <PostEditor ref={ref} value={value} onChange={setValue} />;
  }
  await act(async () => root.render(<Form />));
  await act(async () => ref.current!.commands.insertContentAt(4, ' two'));
  expect(seen.at(-1)).toBe('<p>one two</p>');
  // The cursor does not jump when the value comes back.
  expect(ref.current!.state.selection.from).toBe(8);
  await act(async () => ref.current!.commands.clearContent(true));
  expect(seen.at(-1)).toBe('');
});

it('shows another post when the value changes, without undo leading back', async () => {
  const onChange = mock.fn();
  await render({ value: '<p>first</p>', onChange });
  await act(async () => ref.current!.commands.insertContent('x'));
  onChange.mockClear();
  await render({ value: '<p>second</p>', onChange });
  expect(ref.current!.getText()).toBe('second');
  await act(async () => ref.current!.commands.undo());
  expect(ref.current!.getText()).toBe('second');
  expect(onChange).not.toHaveBeenCalled();
});

it('speaks JSON', async () => {
  const onChange = mock.fn();
  await render({ format: 'json', value: null, onChange });
  await act(async () => ref.current!.commands.insertContent('hi'));
  expect(onChange.mock.lastCall![0].content[0]).toEqual({
    type: 'paragraph',
    content: [{ type: 'text', text: 'hi' }],
  });
});

it('formats from the toolbar, in Vietnamese, and can be read-only', async () => {
  await render({ value: '<p>xin chào</p>', labels: vi });
  await act(async () => ref.current!.commands.selectAll());
  await act(async () => button('Đậm').click());
  expect(button('Đậm').getAttribute('aria-pressed')).toBe('true');
  await act(async () => button('Danh sách dấu đầu dòng').click());
  expect(ref.current!.getHTML()).toContain('<ul><li><p><strong>xin chào</strong></p></li></ul>');
  await render({ value: '<p>xin chào</p>', labels: vi, editable: false });
  expect(host.querySelector('[contenteditable="false"][role="textbox"]')).toBeTruthy();
  expect(button('Đậm').disabled).toBe(true);
});

it('offers images only with an upload handler, uses the newest one and shows failures', async () => {
  await render({});
  expect(button('Insert image')).toBeNull();
  await act(async () => root.unmount());
  root = createRoot(host);
  await render({ onImageUpload: async () => '/old.png' });
  expect(button('Insert image')).toBeTruthy();
  await render({ onImageUpload: () => Promise.reject(new Error('no')) });
  await act(async () => {
    ref.current!.commands.uploadImages([new File(['x'], 'cat.png', { type: 'image/png' })]);
    await new Promise((resolve) => setTimeout(resolve, 5));
  });
  expect(host.querySelector('[role="alert"]')!.textContent).toContain('cat.png');
});

it('renders on a server', () => {
  expect(renderToString(<PostEditor value="<p>x</p>" />)).toContain('postwell-editor');
});
