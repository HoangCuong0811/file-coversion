# Chuyển PDF luyện đọc TOEIC (song ngữ Anh–Việt) sang DOCX

Script `pdf_to_docx.py` chuyển toàn bộ file PDF trong thư mục `input/` sang DOCX
trong thư mục `output/`, đặt tên `{tên file cũ}_new.docx`.

## Cách chạy

```bash
source venv/bin/activate          # môi trường ảo đã cài sẵn thư viện
python pdf_to_docx.py
```

Thư viện cần: `pymupdf`, `python-docx` (đã cài trong `venv/`).

## Cách xử lý (đáp ứng 3 yêu cầu)

1. **Đáp án chỉ in đậm, không màu mè.** Đáp án đúng vốn đã được in đậm sẵn trong
   PDF nên được giữ nguyên; đồng thời đáp án tương ứng ở cột tiếng Việt cũng được
   bôi đậm theo. Mọi màu sắc trang trí trong PDF đều được lược bỏ.
2. **File DOCX chỉnh sửa được bình thường.** Bản dịch, câu hỏi và đáp án đều là
   **text thật** (không phải ảnh), gõ/sửa được như Word thông thường. Dấu tiếng
   Việt bị tách rời trong PDF đã được ghép lại và chuẩn hoá (NFC).
3. **Bám sát định dạng PDF nhất có thể.**
   - Các **đoạn văn tiếng Anh** (ô quảng cáo, email, biểu mẫu…) trong PDF vốn là
     **ảnh** (không có text) nên được render lại đúng vùng đó và nhúng vào DOCX —
     trông y hệt bản gốc.
   - Phần **câu hỏi** được dựng lại thành **bảng 2 cột có viền** (Anh | Việt),
     mỗi câu một ô, giống bố cục PDF.
   - Giữ đúng thứ tự đọc; mỗi đoạn văn mới bắt đầu ở một trang mới.

Script tự nhận diện được cả hai bố cục: bài đọc hiểu (Part 7) và bài ngữ pháp
(Part 5/6 – cột phải là phần giải thích), kể cả khi hai cột Anh/Việt lệch dòng.

## Giới hạn từ chính file PDF gốc (không phải lỗi chuyển đổi)

Một số **câu hỏi nằm vắt qua ranh giới trang** trong PDF bị mất phần **đề câu
hỏi** (câu văn + số thứ tự) ngay trong bản gốc — phần đó không tồn tại ở cả lớp
text lẫn lớp ảnh, nên không thể khôi phục. Các phương án (A–D) và đáp án của những
câu này vẫn còn đầy đủ. Cụ thể:

| File | Câu bị thiếu phần đề trong bản gốc |
|------|-----------------------------------|
| BO. RC. LESSON 18 | 186 |
| BO. RC. LESSON 19 | 106, 111, 116, 122, 127, 137 |
| BO. RC. LESSON 21 | 149, 154, 158, 164, 168 |
| BO. RC. BTVN 19   | 158 |
| BO. RC. BTVN 18   | (không có – đầy đủ) |

Nếu cần, có thể tự gõ bổ sung phần đề cho vài câu này.
