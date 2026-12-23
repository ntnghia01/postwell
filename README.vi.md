# Docxwell

DOCX editor mã nguồn mở cho web, xây trên [Tiptap](https://tiptap.dev). Mở, sửa và lưu file `.docx` thật ngay trong trình duyệt: không cần server, không tải file lên đâu cả, không có bản trả phí.

> **Trạng thái: 0.1, giai đoạn đầu.** Hãy giữ bản sao của file quan trọng. Phân trang và tracked changes nằm trong lộ trình.

## Vì sao có dự án này

- **Giữ lại những gì chưa hiểu.** Footnote, comment, tracked changes, field, công thức, header và XML tùy chỉnh vẫn nằm trong file. Đoạn nào bạn không sửa thì được ghi lại như cũ.
- **Chạy hoàn toàn ở client.** Engine cũng chạy được trên Node.
- **Giấy phép Apache-2.0**, dùng được cho cả sản phẩm thương mại và mã nguồn đóng.

## Bắt đầu nhanh

```bash
npm install @docxwell/react @docxwell/core
```

```tsx
import { openDocx } from '@docxwell/core';
import { DocxEditor, vi } from '@docxwell/react';
import '@docxwell/react/style.css';

const document = openDocx(await file.arrayBuffer());

<DocxEditor ref={editor} document={document} labels={vi} />;

const { bytes, warnings } = editor.current.save();
```

Ví dụ đầy đủ, cách dùng với Tiptap có sẵn, bảng tính năng và các giới hạn đã biết: xem [README tiếng Anh](README.md).

## Lộ trình

1. **0.2** Phân trang, header và footer
2. **0.3** Comment và tracked changes
3. **0.4** Cộng tác thời gian thực (Yjs), Vue, widget Python cho Jupyter và Streamlit

## Giấy phép

[Apache-2.0](LICENSE)
