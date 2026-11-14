# SmartMinutes AI — Tự động tạo Biên bản họp Word (.docx) Đa mô hình & Song ngữ Việt - Trung

Ứng dụng web chuyên nghiệp xây dựng bằng **Next.js (App Router)**, **TypeScript**, **Tailwind CSS**, **Google Gemini SDK (`@google/genai`)**, **Busboy Streaming**, **PizZip** và **Docxtemplater**.

## 4 Nâng cấp Trọng tâm Đã Triển khai

1. **Lưu API Key Tự động (`.env.local`) & Đa Mô hình AI (Multi-Provider)**:
   - Tự động đọc và ghi `GEMINI_API_KEY`, `OPENAI_API_KEY`, `ANTHROPIC_API_KEY`, `OPENROUTER_API_KEY` trong file `.env.local` thông qua API `/api/config` (kèm fallback `localStorage`).
   - Menu chọn Model 2 cấp gọn gàng trên Header: Chọn Nhà cung cấp (`Google Gemini`, `OpenAI`, `Anthropic`, `OpenRouter`) $\rightarrow$ Chọn Model cụ thể.
   - Nút **"Cài đặt API Keys"** mở Modal quản lý tập trung toàn bộ API Keys.

2. **Hỗ trợ File Ghi âm Dài tới 8–9 Tiếng (Tối đa 2GB)**:
   - Sử dụng `busboy` kết hợp Node.js Streams trong `/api/analyze` để ghi luồng trực tiếp xuống ổ cứng, không nạp toàn bộ file vào RAM.
   - Thanh tiến trình 3 giai đoạn trực quan: *(1) Đang tải file âm thanh lên (% thực tế) $\rightarrow$ (2) AI đang nghe & phân tích nội dung $\rightarrow$ (3) Đang định dạng & điền vào file Word*.

3. **Tự động Thích ứng với MỌI Mẫu Biên bản `.docx` của Công ty (Không ép cú pháp `{{...}}`)**:
   - Hỗ trợ song song cả mẫu có thẻ `{{ten_bien}}` lẫn bất kỳ file biên bản `.docx` thực tế nào của công ty/nhà máy (kể cả biên bản cũ đã có nội dung).
   - Tự động nhận diện **Bảng Thành phần tham dự**, **Các mục nội dung/ý kiến bộ phận**, và **Bảng Công việc cần thực hiện**.
   - Giữ nguyên 100% Header, Logo, Font chữ, khung bảng của file gốc và tự động thêm/bớt số dòng (`<w:tr>`) trong các bảng cho khớp với cuộc họp mới.

4. **Xuất Biên bản Song ngữ Việt - Trung Chuẩn Văn phòng / Nhà máy**:
   - Tùy chọn 3 chế độ ngôn ngữ: `Tiếng Việt`, `Song ngữ Việt - Trung (Mặc định)`, `Tiếng Trung (中文)`.
   - Chuẩn hóa dịch thuật chuyên ngành sản xuất, nhà máy, dệt nhuộm, QC/QA, HCNS:
     - Tiêu đề mục lớn: `1. Tiêu đề tiếng Việt / 中文标题`
     - Nội dung gạch đầu dòng theo cặp dòng trên Tiếng Việt, dòng dưới Tiếng Trung.
     - Các bảng Thành phần tham dự và Bảng Công việc cần thực hiện đều hiển thị và cho phép chỉnh sửa song ngữ trực tiếp trước khi xuất file `.docx`.
