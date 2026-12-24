import { fileURLToPath } from 'node:url';
import { defineConfig } from 'vitest/config';

const src = (name: string) =>
  fileURLToPath(new URL(`./packages/${name}/src/index.ts`, import.meta.url));

export default defineConfig({
  resolve: {
    alias: {
      '@postwell/docx': src('docx'),
      '@postwell/docx-tiptap': src('docx-tiptap'),
      '@postwell/editor': src('editor'),
      '@postwell/react': src('react'),
    },
  },
  test: { include: ['packages/*/test/**/*.test.{ts,tsx}'] },
});
