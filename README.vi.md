# Postwell

Trình soạn thảo bài blog mã nguồn mở cho ứng dụng web, xây trên [Tiptap](https://tiptap.dev). Thêm tính năng viết bài bằng một component React; nội dung và ảnh nằm trên server của bạn.

> **Trạng thái: 0.2, giai đoạn đầu, chưa có trên npm.** Trước bản phát hành đầu tiên, hãy clone repo rồi chạy `pnpm install && pnpm dev`. API còn có thể thay đổi.

## Vì sao có dự án này

- **HTML sạch.** `<h2>`, `<ul>`, `<blockquote>`, `<pre>`, không có style chèn thẳng vào thẻ. Font và màu khi dán bị bỏ, nên bài viết theo đúng thiết kế của bạn.
- **Lưu ảnh ở đâu là do bạn.** Bạn viết một hàm lưu ảnh và trả về địa chỉ. Bài viết không chứa base64.
- **An toàn trên server.** `renderPost` đổi JSON thành HTML mà không cần DOM, và chỉ ghi ra những gì editor biết.
- **Không bị khóa chặt.** Bên dưới là editor Tiptap bình thường, giấy phép Apache-2.0, dùng được cho cả sản phẩm thương mại và mã nguồn đóng.

## Bắt đầu nhanh

```bash
npm install @postwell/react @postwell/editor
```

```tsx
import { PostEditor, vi } from '@postwell/react';
import '@postwell/react/style.css';

<PostEditor value={html} onChange={setHtml} onImageUpload={upload} labels={vi} />;
```

`upload` nhận một `File` và trả về địa chỉ ảnh đã lưu.

**Đừng hiển thị HTML do client gửi lên khi chưa kiểm tra.** Cách an toàn đơn giản nhất là dùng `format="json"`, lưu JSON, rồi gọi `renderPost(json)` từ `@postwell/editor` trên server.

Ví dụ đầy đủ, danh sách thuộc tính, cách dùng không cần React và phần file Word: xem [README tiếng Anh](README.md).

## Lộ trình

1. **0.3** Trải nghiệm viết: menu `/`, thanh công cụ nổi, chú thích và alt cho ảnh, nhúng video, tô màu code
2. **0.4** Nhập từ Word: mở `.docx` hoặc dán từ Word thành bài viết sạch
3. Sau đó: Vue

## Giấy phép

[Apache-2.0](LICENSE)
