// @vitest-environment jsdom
import { createDocx, openDocx } from '@docxwell/core';
import { act, createRef } from 'react';
import { createRoot } from 'react-dom/client';
import { expect, it } from 'vitest';
import { DocxEditor, type DocxEditorHandle, vi } from '../src/index.js';

(globalThis as any).IS_REACT_ACT_ENVIRONMENT = true;

it('edits, saves, translates and switches documents', async () => {
  const host = document.body.appendChild(document.createElement('div'));
  const root = createRoot(host);
  const ref = createRef<DocxEditorHandle | null>();
  const first = createDocx();
  await act(async () => root.render(<DocxEditor ref={ref} document={first} labels={vi} />));
  await act(async () => {
    ref.current!.editor.commands.insertContent('xin chào');
    ref.current!.editor.commands.selectAll();
  });
  const bold = host.querySelector<HTMLButtonElement>('button[aria-label="Đậm"]')!;
  await act(async () => bold.click());
  expect(bold.getAttribute('aria-pressed')).toBe('true');

  const { bytes, warnings } = ref.current!.save();
  expect(warnings).toEqual([]);
  expect(openDocx(bytes).content.content![0]!.content).toEqual([
    { type: 'text', text: 'xin chào', marks: [{ type: 'bold' }] },
  ]);

  await act(async () => root.render(<DocxEditor ref={ref} document={createDocx()} />));
  expect(ref.current!.editor.getText()).toBe('');
  await act(async () => root.render(<DocxEditor document={first} editable={false} />));
  expect(host.querySelector('[contenteditable="false"][role="textbox"]')).toBeTruthy();
  await act(async () => root.unmount());
});
