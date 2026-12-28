# Flashcard HSK 4 & IELTS

Web app tĩnh (HTML/JS thuần, không cần server, không phụ thuộc thư viện ngoài) để học từ vựng từ hai file Excel:

- **Tiếng Trung** – 1000 từ HSK 4 (21 chủ đề) + 803 chữ Hán đơn (bộ thủ, cách nhớ).
- **Tiếng Anh** – 1835 từ IELTS (21 chủ đề, riêng sheet 03 chia 10 nhóm chuyên ngành công nghệ) + 152 idiom.

## Tính năng
- **Học theo lịch** (lặp lại ngắt quãng, kiểu SM-2): chấm Lại / Khó / Tốt / Dễ, mỗi nút hiện khoảng ôn kế tiếp. Giới hạn thẻ mới mỗi ngày chỉnh được.
- **Ôn nhanh** (xáo trộn, không ghi vào lịch), **trắc nghiệm** 4 đáp án, **gõ từ** (tiếng Anh: gõ chính tả; tiếng Trung: gõ chữ Hán hoặc pinyin, bỏ dấu thanh cũng được).
- Hướng thẻ: từ → nghĩa, nghĩa → từ, hoặc trộn. Phát âm bằng giọng đọc của trình duyệt (zh-CN / en-US).
- Đánh dấu ★, bộ “thẻ khó”, danh sách có tìm kiếm, lọc theo trạng thái, chuỗi ngày học.
- Giao diện sáng/tối, dùng tốt trên điện thoại, phím tắt trên máy tính (Space, 1–4, S, F).
- Cài như app (PWA) và chạy offline sau lần mở đầu tiên khi host qua HTTPS.
- Tiến độ lưu trong `localStorage` của trình duyệt – không có tài khoản, không gửi dữ liệu đi đâu. Có xuất/nhập file sao lưu trong **Cài đặt**.

## Chạy thử trên máy
Mở thẳng `index.html` trong trình duyệt, hoặc:

```bash
cd Ielts-10.0 && python3 -m http.server 8000   # rồi mở http://localhost:8000
```
(Chế độ offline/PWA chỉ hoạt động khi chạy qua http://localhost hoặc HTTPS.)

## Đưa lên mạng (host tĩnh, miễn phí)
Chỉ cần đưa cả thư mục này lên một dịch vụ host tĩnh:

- **Netlify Drop**: vào app.netlify.com/drop, kéo thả thư mục `Ielts-10.0`.
- **GitHub Pages**: đưa nội dung thư mục vào một repo, Settings → Pages → chọn nhánh `main`, thư mục `/ (root)`.
- **Cloudflare Pages / Vercel**: tạo project tĩnh, thư mục build rỗng, thư mục output là `Ielts-10.0`.

Lưu ý: tiến độ học gắn với từng địa chỉ (tên miền) và từng trình duyệt; đổi tên miền hoặc đổi máy thì dùng xuất/nhập sao lưu. Dữ liệu từ vựng nằm trong `data-zh.js` và `data-en.js`, nên ai có link đều xem được toàn bộ nội dung hai file Excel.

## Cập nhật từ vựng
Sửa file Excel, chạy lại `python3 tools/export_cards.py` (cần `openpyxl`; đường dẫn file Excel nằm ở đầu script) để tạo lại hai file `data-*.js`, rồi đổi `VERSION` trong `sw.js` để người dùng đã cài app nhận bản mới. Tiến độ cũ được giữ vì khóa thẻ là chính từ vựng (`zh|爱情`, `en|curriculum`).
# IELTS-10.0
# IELTS-10.0
# IELTS-10.0
