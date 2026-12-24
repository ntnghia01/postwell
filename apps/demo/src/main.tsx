import { isUploading } from '@postwell/editor';
import { en, PostEditor, vi } from '@postwell/react';
import '@postwell/react/style.css';
import type { Editor } from '@tiptap/core';
import { useRef, useState } from 'react';
import { createRoot } from 'react-dom/client';
import './main.css';

const isVietnamese = navigator.language.startsWith('vi');
const text = isVietnamese
  ? {
      title: 'Tiêu đề bài viết',
      preview: 'Bài đã đăng',
      html: 'HTML',
      publish: 'Đăng',
      wait: 'Ảnh vẫn đang được tải lên.',
      empty: 'Bấm “Đăng” để xem bài ở đây.',
    }
  : {
      title: 'Post title',
      preview: 'Published post',
      html: 'HTML',
      publish: 'Publish',
      wait: 'Images are still uploading.',
      empty: 'Press “Publish” to see the post here.',
    };

const SAMPLE = `<p>Postwell is an editor for <strong>blog posts</strong>. It gives you clean HTML and leaves the storage to you.</p>
<h2>Try it</h2>
<ul><li><p>Type <code>## </code> for a heading or <code>- </code> for a list.</p></li><li><p>Paste or drop an image.</p></li></ul>
<blockquote><p>Good writing is rewriting.</p></blockquote>
<pre><code class="language-tsx">&lt;PostEditor value={html} onChange={setHtml} /&gt;</code></pre>`;

/** Stands in for a real upload. The address works until the page is closed. */
const upload = async (file: File) => {
  await new Promise((resolve) => setTimeout(resolve, 1200));
  return URL.createObjectURL(file);
};

function App() {
  const [title, setTitle] = useState('Hello, Postwell');
  const [html, setHtml] = useState(SAMPLE);
  const [published, setPublished] = useState<{ title: string; html: string }>();
  const [message, setMessage] = useState('');
  const editor = useRef<Editor>(null);

  const publish = () => {
    const wait = editor.current && isUploading(editor.current);
    setMessage(wait ? text.wait : '');
    if (!wait) setPublished({ title, html });
  };

  return (
    <main>
      <section>
        <header>
          <input
            value={title}
            aria-label={text.title}
            placeholder={text.title}
            onChange={(e) => setTitle(e.target.value)}
          />
          <button type="button" onClick={publish}>
            {text.publish}
          </button>
        </header>
        {message && <p role="alert">{message}</p>}
        <PostEditor
          ref={editor}
          value={html}
          onChange={setHtml}
          onImageUpload={upload}
          labels={isVietnamese ? vi : en}
        />
      </section>
      <section>
        <h2 className="label">{text.preview}</h2>
        {published ? (
          <article>
            <h1>{published.title}</h1>
            <div
              className="postwell-content"
              // Written in this same tab. Posts from a server go through renderPost there.
              dangerouslySetInnerHTML={{ __html: published.html }}
            />
          </article>
        ) : (
          <p>{text.empty}</p>
        )}
        <h2 className="label">{text.html}</h2>
        <pre className="source">{html}</pre>
      </section>
    </main>
  );
}

createRoot(window.document.getElementById('root')!).render(<App />);
