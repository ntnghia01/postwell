import type { Extensions } from '@tiptap/core';
import type { Level } from '@tiptap/extension-heading';
import { Placeholder } from '@tiptap/extensions';
import { StarterKit } from '@tiptap/starter-kit';
import { contentNodes } from './nodes.js';
import { ImageUpload, type ImageUploadOptions, type UploadImage } from './upload.js';

export interface PostOptions {
  /** Heading levels authors can use. Default 2 to 4, because the title of the post is level 1. */
  headingLevels?: Level[];
  /** Shown while the post is empty. */
  placeholder?: string;
  /** Stores an image and returns its address. Without it, image files are ignored. */
  onImageUpload?: UploadImage;
  onImageUploadError?: ImageUploadOptions['onError'];
}

/** The Tiptap extensions of a blog post. Use them instead of StarterKit. */
export function postExtensions(options: PostOptions = {}): Extensions {
  const { headingLevels = [2, 3, 4], placeholder, onImageUpload, onImageUploadError } = options;
  return [
    StarterKit.configure({ heading: false, link: false }),
    ...contentNodes(headingLevels),
    ImageUpload.configure({
      upload: onImageUpload ?? null,
      ...(onImageUploadError && { onError: onImageUploadError }),
    }),
    ...(placeholder ? [Placeholder.configure({ placeholder })] : []),
  ];
}
