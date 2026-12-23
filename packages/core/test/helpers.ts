import { strToU8, unzipSync, zipSync } from 'fflate';
import { expect } from 'vitest';
import { createDocx, type DocNode, type DocxDocument, openDocx } from '../src/index.js';
import { parseXml, serialize } from '../src/xml.js';

const NS =
  'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"';

/** A DOCX file with this body, plus any extra parts. */
export function docx(body: string, extra: Record<string, string | Uint8Array> = {}): Uint8Array {
  const files: Record<string, Uint8Array> = unzipSync(createDocx().save().bytes);
  files['word/document.xml'] = strToU8(
    `<w:document ${NS}><w:body>${body}<w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr></w:body></w:document>`,
  );
  for (const [name, data] of Object.entries(extra)) {
    files[name] = typeof data === 'string' ? strToU8(data) : data;
  }
  return zipSync(files);
}

export const open = (body: string, extra?: Record<string, string | Uint8Array>) =>
  openDocx(docx(body, extra));

export const part = (bytes: Uint8Array, name: string) => {
  const data = unzipSync(bytes)[name];
  return data && new TextDecoder().decode(data);
};

/** The XML inside `w:body`, without the section properties. */
export function bodyOf(bytes: Uint8Array): string {
  const xml = serialize(parseXml(part(bytes, 'word/document.xml')!));
  return xml.replace(/^.*?<w:body>/s, '').replace(/<w:sectPr>(?!.*<w:sectPr>).*$/s, '');
}

export const saved = (doc: DocxDocument, content?: DocNode) => {
  const result = doc.save(content);
  expect(result.warnings).toEqual([]);
  return bodyOf(result.bytes);
};

export const edit = (doc: DocxDocument, change: (content: DocNode[]) => void): DocNode => {
  const content = structuredClone(doc.content);
  change(content.content!);
  return content;
};
