# CONTEXT - Dự án Web Đọc & Nghe Truyện Cá Nhân "Tủ Truyện"

Dự án web đọc & nghe truyện cá nhân **"Tủ Truyện"** chạy tĩnh trên GitHub Pages:
- **URL triển khai**: https://lth165.github.io/t-truy-n-/

## 1. Cấu trúc hiện tại
- `index.html`: Toàn bộ giao diện & logic (hiện là bản v8, PWA single-file).
- `auto_books.json`: Kho truyện cục bộ do Google Apps Script (`CauNoi_TuTruyen`) tự động đẩy từ Google Drive sang GitHub. **KHÔNG sửa tay file này.**
- `manifest.json` & `sw.js`: Cấu hình PWA và Service Worker (`tu-truyen-v8-shell`).

## 2. Cầu nối Kho truyện Online (Google Apps Script Web App)
- **Endpoint**: `https://script.google.com/macros/s/AKfycbz2Hf4S1QdwdKz3QkTPbzaP162e50cWUuOGM2yHLjsSG7qHeDs0-r7UWgcxWjO5HkPMIg/exec`
- **Các action hỗ trợ**:
  - `ping`
  - `list` (`cat`, `page`)
  - `search` (`q`, `page`)
  - `book` (`url`, `page`)
  - `chapter` (`url`)

## 3. Lưu trữ trình duyệt
> **QUAN TRỌNG**: PHẢI giữ nguyên tên key/DB để không mất dữ liệu đang đọc của người dùng.

- **IndexedDB**:
  - Database: `TuTruyenDB_v5` (version `2`)
  - Stores: `books`, `offline_chapters`
- **localStorage keys**:
  - `tt_v5_settings`
  - `tt_v5_progress`
  - `tt_v5_bookmarks`
  - `tt_v5_meta`
  - `tt_v5_pinned`
  - `tt_v5_last_book`
  - `tt_v6_online_saved`
  - `tt_v6_online_last`
  - `tt_v7_online_progress`
  - `tt_v8_online_bookmarks` *(trích dẫn ★ cho truyện Online)*
  - `tt_v8_online_history` *(lịch sử tối đa 20 truyện Online đọc gần đây)*
  - `tt_v8_online_browse` *(nhớ danh mục/từ khóa/trang đang duyệt ở Kho Online)*

## 4. Nguyên tắc phát triển
- Giữ giao diện tối giản, mượt trên cả điện thoại Android lẫn laptop, ưu tiên nền tối và bộ 8 phông chữ tiếng Việt hiện có.
- Không nhồi thêm backend phức tạp cần trả phí; đảm bảo chạy thẳng được trên GitHub Pages.
