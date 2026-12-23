import { fileURLToPath } from 'node:url';
import { defineConfig } from 'vitest/config';

const src = (name: string) =>
  fileURLToPath(new URL(`./packages/${name}/src/index.ts`, import.meta.url));

export default defineConfig({
  resolve: {
    alias: {
      '@docxwell/core': src('core'),
      '@docxwell/tiptap': src('tiptap'),
      '@docxwell/react': src('react'),
    },
  },
  test: { include: ['packages/*/test/**/*.test.{ts,tsx}'] },
});
