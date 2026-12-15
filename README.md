# 🔒 Công cụ Xử lý PDF & Văn bản (Phiên bản 100% Offline)

Ứng dụng web chạy **100% cục bộ (localhost)** viết bằng **Python & Streamlit**, giao diện tiếng Việt tối giản cho người dùng văn phòng. **Tuyệt đối không gửi dữ liệu ra internet hay gọi bất kỳ API AI bên ngoài nào.**

## ✨ Các chức năng chính

1. **Gộp file PDF (Merge PDF):** Tải nhiều file, sắp xếp thứ tự (Lên/Xuống, A→Z, Đảo ngược) và gộp thành 1 file PDF.
2. **Tách file PDF (Split PDF):** Hiển thị tổng số trang, tách theo khoảng tùy chọn (`1-3, 5, 8-10`) hoặc tách rời từng trang nén `.zip`.
3. **Chuyển PDF sang Word (`.docx`) — 100% Offline:**
   - **PDF gốc:** Dùng `pdf2docx` giữ nguyên bố cục, bảng biểu.
   - **PDF Scan (OCR Offline):** Dùng `rapidocr-onnxruntime` (cài gọn qua pip, không cần phần mềm ngoài) hoặc `pytesseract` (Tiếng Việt `vie+eng`).
4. **Chuyển PDF sang Excel (`.xlsx`) — 100% Offline:**
   - Trích xuất bảng từ PDF gốc (`pdfplumber`) hoặc PDF Scan (`RapidOCR` / `Tesseract`).
   - Tự động định dạng chuẩn bằng `openpyxl`: **Times New Roman cỡ 12**, tự giãn cột (*auto-fit*), kẻ khung bảng và định dạng số chuẩn Excel.
5. **Chuyển Word (`.docx`) & Excel (`.xlsx`) sang PDF:** Dùng LibreOffice headless (hoặc dự phòng `docx2pdf` trên Windows nếu có MS Word).
6. **🛡️ Làm sạch & Khử nhận dạng cho AI (Offline) + Khôi phục tên thật:**
   - Tải 1 hoặc nhiều file PDF (gốc/scan), Word, Excel — tự động trích xuất chỉ văn bản & bảng biểu, **loại bỏ hoàn toàn hình ảnh, chữ ký, con dấu đỏ**.
   - Tự động quét & thay thế bằng Regex: CCCD/CMND → `[CCCD_x]`, SĐT → `[SDT_x]`, Email → `[EMAIL_x]`, MST → `[MST_x]`, Số tài khoản → `[STK_x]`.
   - Hỗ trợ nhập **Danh sách từ khóa ẩn thủ công** (tên công ty, nhà thầu, lãnh đạo, địa chỉ → `[DON_VI_1]`, `[CA_NHAN_1]`, `[DIA_CHI_1]`...).
   - Xem trước (*Preview*) nội dung sạch và xuất **2 file riêng biệt**:
     - **File 1 (File sạch cho AI):** `.txt` hoặc `.xlsx` (Times New Roman 12, chuẩn số Excel).
     - **File 2 (Bảng ánh xạ giải mã — CHỈ LƯU TẠI MÁY):** `.json` hoặc `.xlsx`.
   - **Khôi phục tên thật:** Dán kết quả từ AI trả về + tải File 2 để đổi ngược các mã giả về tên thật ngay trên máy tính.

---

## 🚀 Cách chạy nhanh Offline (Windows)

Chỉ cần **nhấp đúp chuột** vào file `chay_app_offline.bat` ở thư mục gốc dự án.

Ứng dụng sẽ tự động khởi động tại địa chỉ nội bộ `http://127.0.0.1:8501` và mở sẵn trình duyệt mà không cần gõ lệnh hay kết nối internet.

## 💻 Hoặc chạy bằng dòng lệnh

```powershell
.venv\Scripts\python.exe -m streamlit run app.py --server.address 127.0.0.1 --server.port 8501
```
