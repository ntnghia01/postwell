import { type Editor, Extension } from '@tiptap/core';
import type { Node as PMNode } from '@tiptap/pm/model';
import { Plugin, PluginKey } from '@tiptap/pm/state';
import { Decoration, DecorationSet } from '@tiptap/pm/view';

export interface UploadedImage {
  src: string;
  alt?: string;
  title?: string;
  /** In pixels. Measured from the file when left out. */
  width?: number;
  height?: number;
}

/** Stores a file and returns its public address. */
export type UploadImage = (file: File) => Promise<string | UploadedImage>;

export interface ImageUploadOptions {
  /** Without it, image files are ignored. */
  upload: UploadImage | null;
  onError: (error: unknown, file: File) => void;
}

interface Pending {
  id: object;
  preview: HTMLImageElement;
}
type Action = { add: Pending[]; pos: number } | { remove: object };

const key = new PluginKey<DecorationSet>('postwellUpload');

declare module '@tiptap/core' {
  interface Commands<ReturnType> {
    imageUpload: {
      /** Uploads the image files and inserts them at `pos`, or at the selection. */
      uploadImages: (files: Iterable<File>, pos?: number) => ReturnType;
    };
  }
}

/** True while images are on their way. They are not part of the content until they arrive. */
export const isUploading = (editor: Editor): boolean => !!key.getState(editor.state)?.find().length;

/** The nearest place for a block: before an empty block or its start, otherwise after it. */
function blockPosition(doc: PMNode, pos: number): number {
  const $pos = doc.resolve(pos);
  const { image } = doc.type.schema.nodes;
  if ($pos.parent.canReplaceWith($pos.index(), $pos.index(), image!)) return pos;
  for (let depth = $pos.depth; depth > 0; depth--) {
    const parent = $pos.node(depth - 1);
    const index = $pos.index(depth - 1);
    const fits = (i: number) => parent.canReplaceWith(i, i, image!);
    if ($pos.pos === $pos.start(depth) && fits(index)) return $pos.before(depth);
    if (fits(index + 1)) return $pos.after(depth);
  }
  return pos;
}

const imagesOf = (files: Iterable<File> | null | undefined) =>
  [...(files ?? [])].filter((f) => f.type.startsWith('image/'));

const hasText = (html: string) =>
  !!new DOMParser().parseFromString(html, 'text/html').body.textContent?.trim();

function placeholder({ preview }: Pending) {
  const element = document.createElement('div');
  element.className = 'postwell-uploading';
  element.append(preview);
  return element;
}

export const ImageUpload = Extension.create<ImageUploadOptions>({
  name: 'imageUpload',

  addOptions: () => ({
    upload: null,
    onError: (error) => console.error('[postwell] Image upload failed', error),
  }),

  addCommands() {
    return {
      uploadImages:
        (files, at) =>
        ({ editor, tr, dispatch }) => {
          const { upload, onError } = this.options;
          const images = imagesOf(files);
          if (!upload || !images.length) return false;
          if (!dispatch) return true;

          const tasks = images.map((file) => {
            const preview = document.createElement('img');
            preview.alt = '';
            preview.src = URL.createObjectURL(file);
            // `then` also catches handlers that throw before returning a promise. The result is
            // wrapped so that a failure is not "unhandled" while earlier files are awaited.
            const result = Promise.resolve(file)
              .then(upload)
              .then(
                (value) => ({ value }),
                (error: unknown) => ({ error }),
              );
            return { file, result, pending: { id: {}, preview } };
          });
          const pos = blockPosition(tr.doc, at ?? tr.selection.from);
          tr.setMeta(key, { add: tasks.map((t) => t.pending), pos } satisfies Action);

          (async () => {
            // Files upload together but are inserted in order.
            for (const { file, result, pending } of tasks) {
              const outcome = await result;
              URL.revokeObjectURL(pending.preview.src);
              if (editor.isDestroyed) continue;
              const found = key.getState(editor.state)?.find(undefined, undefined, (spec) => {
                return spec.id === pending.id;
              })[0];
              const { tr } = editor.state;
              tr.setMeta(key, { remove: pending.id } satisfies Action);
              // Nothing is found when the surrounding text was deleted in the meantime.
              if (found && 'value' in outcome) {
                const { value } = outcome;
                const image = typeof value === 'string' ? { src: value } : value;
                const { naturalWidth, naturalHeight } = pending.preview;
                const size = naturalWidth ? { width: naturalWidth, height: naturalHeight } : {};
                const node = editor.schema.nodes.image!.create({
                  ...(image.width || image.height ? {} : size),
                  ...image,
                });
                tr.insert(blockPosition(tr.doc, found.from), node);
              }
              editor.view.dispatch(tr);
              if ('error' in outcome) onError(outcome.error, file);
            }
          })();
          return true;
        },
    };
  },

  addProseMirrorPlugins() {
    const { editor } = this;
    return [
      new Plugin<DecorationSet>({
        key,
        state: {
          init: () => DecorationSet.empty,
          apply(tr, old) {
            const set = old.map(tr.mapping, tr.doc);
            const action = tr.getMeta(key) as Action | undefined;
            if (!action) return set;
            if ('add' in action) {
              return set.add(
                tr.doc,
                action.add.map((p) =>
                  Decoration.widget(action.pos, () => placeholder(p), { id: p.id, side: 1 }),
                ),
              );
            }
            return set.remove(set.find(undefined, undefined, (spec) => spec.id === action.remove));
          },
        },
        props: {
          decorations: (state) => key.getState(state),
          handlePaste(_view, event) {
            const files = imagesOf(event.clipboardData?.files);
            // Word and Excel add a picture of the copied text. The text is what is wanted.
            if (!files.length || hasText(event.clipboardData!.getData('text/html'))) return false;
            return editor.commands.uploadImages(files);
          },
          handleDrop(view, event, _slice, moved) {
            const files = imagesOf(event.dataTransfer?.files);
            if (moved || !files.length) return false;
            const at = view.posAtCoords({ left: event.clientX, top: event.clientY });
            editor.commands.uploadImages(files, at?.pos);
            // Without this the browser would leave the page to show the file.
            event.preventDefault();
            return true;
          },
          // Images from other apps that only exist on this computer, or that would put the whole
          // file into the post.
          transformPastedHTML(html) {
            if (!/<img/i.test(html) || /data-pm-slice/.test(html)) return html;
            const { body } = new DOMParser().parseFromString(html, 'text/html');
            for (const image of body.querySelectorAll('img')) {
              if (
                /^\s*(data|blob|file|cid|webkit-fake-url):/i.test(image.getAttribute('src') ?? '')
              )
                image.remove();
            }
            return body.innerHTML;
          },
        },
      }),
    ];
  },
});
