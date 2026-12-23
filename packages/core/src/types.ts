/** A document node. The shape is the JSON that ProseMirror and Tiptap use. */
export interface DocNode {
  type: string;
  attrs?: Record<string, any>;
  content?: DocNode[];
  marks?: DocMark[];
  text?: string;
}

export interface DocMark {
  type: string;
  attrs?: Record<string, any>;
}

export type Align = 'left' | 'center' | 'right' | 'justify';

/** Paragraph formatting. Lengths are in points. `null` means "inherited". */
export interface ParagraphAttrs {
  styleId: string | null;
  align: Align | null;
  /** Numbering id from the document, `new:…` for a list to create, `'0'` for "no list". */
  numId: string | null;
  level: number | null;
  indentLeft: number | null;
  indentRight: number | null;
  /** Negative values are hanging indents. */
  indentFirstLine: number | null;
  spaceBefore: number | null;
  spaceAfter: number | null;
  /** Multiple of single line spacing. */
  lineHeight: number | null;
  pageBreakBefore: boolean | null;
}

export interface PageSetup {
  /** All values in points. */
  width: number;
  height: number;
  margin: { top: number; right: number; bottom: number; left: number };
}

export interface SaveResult {
  bytes: Uint8Array;
  /** Content that could not be written. Empty when everything was saved. */
  warnings: string[];
}

export interface OpenOptions {
  /** Largest total uncompressed size, in bytes. Default 200 MB. */
  maxUncompressedSize?: number;
  /** Largest number of files in the package. Default 10,000. */
  maxFiles?: number;
}

export class DocxError extends Error {
  override name = 'DocxError';
}
