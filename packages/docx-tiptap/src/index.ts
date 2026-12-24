// Type declarations of the commands these extensions add, for users of this package.
import '@tiptap/extension-highlight';
import '@tiptap/extension-subscript';
import '@tiptap/extension-superscript';
import '@tiptap/extension-table';
import '@tiptap/extension-text-style';
import '@tiptap/starter-kit';

export {
  DocxKit,
  type DocxKitOptions,
  docxEditorOptions,
  getDocxDocument,
  saveDocx,
} from './kit.js';
export {
  DocxBlock,
  DocxImage,
  DocxInline,
  DocxRun,
  DocxTable,
  DocxTableCell,
  DocxTableHeader,
  DocxTableRow,
  PageBreak,
} from './nodes.js';
export { DocxParagraph, flattenLists, headingLevel, headingStyleId, listOf } from './paragraph.js';
