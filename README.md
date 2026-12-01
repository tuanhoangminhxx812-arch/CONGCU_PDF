# 📄 Công cụ Xử lý PDF & Văn bản

Ứng dụng web viết bằng **Python & Streamlit** với giao diện 100% tiếng Việt, tối giản và thân thiện cho người dùng văn phòng. Sẵn sàng triển khai trực tiếp lên **Streamlit Community Cloud**.

## ✨ Các chức năng chính

1. **Gộp file PDF (Merge PDF):** Tải nhiều file cùng lúc, sắp xếp thứ tự (Lên/Xuống, A→Z, Đảo ngược) và gộp thành 1 file PDF duy nhất.
2. **Tách file PDF (Split PDF):** Hiển thị tổng số trang, hỗ trợ tách theo khoảng trang tùy chọn (`1-3, 5, 8-10`) hoặc tách rời từng trang nén thành 1 file `.zip`.
3. **Chuyển PDF sang Word (`.docx`) – Hỗ trợ OCR:**
   - **PDF gốc (dạng chữ):** Dùng `pdf2docx` giữ nguyên bố cục và bảng biểu.
   - **PDF Scan (OCR):** Dùng `PyMuPDF` + `pytesseract` (hỗ trợ tiếng Việt `vie+eng`).
   - **OCR nâng cao bằng Gemini AI (tùy chọn):** Nhập Gemini API Key ở thanh bên để xử lý chính xác tài liệu scan có bảng biểu phức tạp.
4. **Chuyển PDF sang Excel (`.xlsx`) – Hỗ trợ OCR:**
   - Trích xuất bảng từ PDF gốc (`pdfplumber`) hoặc PDF Scan (`pytesseract` / Gemini AI).
   - **Chuẩn định dạng văn phòng tự động (`openpyxl`):** Font **Times New Roman cỡ 12**, tự động căn chỉnh độ rộng cột (*auto-fit*), kẻ khung bảng gọn gàng và giữ đúng định dạng số của Excel.
5. **Chuyển Word (`.docx`) & Excel (`.xlsx`) sang PDF:**
   - Dùng `libreoffice --headless --convert-to pdf` (cô lập profile tạm để an toàn khi nhiều người dùng cùng lúc).
   - Tự động phát hiện môi trường Windows và hỗ trợ fallback sang `docx2pdf` (nếu đã cài Microsoft Word) hoặc hiển thị hướng dẫn cài đặt rõ ràng.

---

## 📁 Cấu trúc dự án

```text
CONGCU_PDF/
├── app.py                      # Giao diện chính & điều hướng Streamlit
├── requirements.txt            # Thư viện Python
├── packages.txt                # Gói hệ thống Linux cho Streamlit Cloud
├── .streamlit/
│   └── config.toml             # Cấu hình giao diện & giới hạn upload
├── utils/
│   ├── __init__.py
│   ├── pdf_tools.py            # Gộp, tách, pdf2docx, pdfplumber
│   ├── ocr_tools.py            # PyMuPDF + Tesseract OCR + Gemini AI
│   ├── excel_formatter.py      # Định dạng chuẩn Excel bằng openpyxl
│   └── office_converter.py     # Chuyển Word/Excel sang PDF (LibreOffice / fallback)
└── README.md
```

---

## 💻 Cách chạy trên máy cá nhân (Local)

### 1. Tạo môi trường ảo và cài đặt thư viện Python

```bash
python -m venv .venv

# Trên Windows (PowerShell):
.venv\Scripts\Activate.ps1

# Trên macOS / Linux:
source .venv/bin/activate

pip install -r requirements.txt
```

### 2. Cài đặt công cụ hệ thống (tùy chọn cho OCR & Office -> PDF trên Windows)

- **Tesseract OCR (cho PDF Scan):** Tải bản cài đặt Windows tại [UB-Mannheim Tesseract](https://github.com/UB-Mannheim/tesseract/wiki) và nhớ tích chọn gói ngôn ngữ **Vietnamese (`vie`)** khi cài.
- **LibreOffice (cho Word/Excel sang PDF):** Tải miễn phí tại [libreoffice.org](https://www.libreoffice.org/download/).
  - *(Hoặc trên Windows có sẵn MS Word, bạn có thể cài thêm `pip install docx2pdf` để chuyển riêng file `.docx`.)*

### 3. Khởi chạy ứng dụng

```bash
streamlit run app.py
```

Trình duyệt sẽ tự động mở tại địa chỉ `http://localhost:8501`.

---

## ☁️ Cách triển khai lên Streamlit Community Cloud

1. Đẩy toàn bộ thư mục dự án này lên một kho lưu trữ (repository) trên **GitHub**.
2. Truy cập [share.streamlit.io](https://share.streamlit.io/) và đăng nhập bằng tài khoản GitHub.
3. Chọn **New app** → chọn repository, nhánh (thường là `main`), và điền Main file path là `app.py`.
4. Nhấn **Deploy!**.
   - Streamlit Cloud sẽ tự động đọc `packages.txt` để cài sẵn `libreoffice`, `tesseract-ocr`, `tesseract-ocr-vie`, `poppler-utils` và cài các thư viện Python từ `requirements.txt`.
   - Không cần cấu hình thêm gì khác — toàn bộ 5 chức năng đều hoạt động ngay lập tức!
