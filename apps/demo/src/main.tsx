import { createDocx, openDocx } from '@docxwell/core';
import { DocxEditor, type DocxEditorHandle, en, vi } from '@docxwell/react';
import '@docxwell/react/style.css';
import { useRef, useState } from 'react';
import { createRoot } from 'react-dom/client';
import './main.css';
import { sampleDocument } from './sample.js';

const isVietnamese = navigator.language.startsWith('vi');
const text = isVietnamese
  ? { create: 'Tạo mới', open: 'Mở', save: 'Lưu' }
  : { create: 'New', open: 'Open', save: 'Save' };

function App() {
  const [document, setDocument] = useState(sampleDocument);
  const [name, setName] = useState('docxwell.docx');
  const [message, setMessage] = useState('');
  const editor = useRef<DocxEditorHandle>(null);

  const open = async (file: File | undefined) => {
    if (!file) return;
    try {
      setDocument(openDocx(await file.arrayBuffer()));
      setName(file.name);
      setMessage('');
    } catch (error) {
      setMessage(error instanceof Error ? error.message : String(error));
    }
  };

  const save = () => {
    if (!editor.current) return;
    const { bytes, warnings } = editor.current.save();
    setMessage(warnings.join(' · '));
    const url = URL.createObjectURL(new Blob([bytes as Uint8Array<ArrayBuffer>]));
    const link = window.document.createElement('a');
    link.href = url;
    link.download = name;
    link.click();
    setTimeout(() => URL.revokeObjectURL(url), 10_000);
  };

  return (
    <main>
      <header>
        <strong>Docxwell</strong>
        <span>{name}</span>
        <button
          type="button"
          onClick={() => {
            setDocument(createDocx());
            setName('untitled.docx');
          }}
        >
          {text.create}
        </button>
        <label>
          {text.open}
          <input
            type="file"
            accept=".docx"
            onChange={(e) => {
              open(e.target.files?.[0]);
              e.target.value = '';
            }}
          />
        </label>
        <button type="button" className="primary" onClick={save}>
          {text.save}
        </button>
      </header>
      {message && <p role="alert">{message}</p>}
      <DocxEditor ref={editor} document={document} labels={isVietnamese ? vi : en} />
    </main>
  );
}

createRoot(window.document.getElementById('root')!).render(<App />);
