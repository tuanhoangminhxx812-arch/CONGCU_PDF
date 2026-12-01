"""Module xử lý các thao tác PDF cốt lõi:
- Kiểm tra file PDF hợp lệ
- Gộp file PDF (Merge)
- Tách file PDF (Split theo khoảng trang hoặc tách từng trang ra ZIP)
- Chuyển PDF gốc (dạng chữ) sang Word (.docx) bằng pdf2docx
- Trích xuất bảng từ PDF gốc sang Excel (.xlsx) bằng pdfplumber
"""

from __future__ import annotations

import io
import os
import re
import tempfile
import zipfile
from typing import Callable

import pdfplumber
from pypdf import PdfReader, PdfWriter

from utils.excel_formatter import build_formatted_workbook

ProgressCallback = Callable[[float, str], None]


def validate_pdf_bytes(pdf_bytes: bytes) -> tuple[bool, int, str]:
    """Kiểm tra file PDF hợp lệ và trả về (hợp_lệ, số_trang, thông_báo_lỗi)."""
    if not pdf_bytes:
        return False, 0, "File tải lên bị rỗng."

    try:
        reader = PdfReader(io.BytesIO(pdf_bytes))
        if reader.is_encrypted:
            # Thử mở khóa với mật khẩu rỗng (một số file PDF chỉ khóa quyền chỉnh sửa)
            try:
                decrypt_result = reader.decrypt("")
                if decrypt_result == 0:
                    return (
                        False,
                        0,
                        "File PDF đang được bảo vệ bằng mật khẩu. Vui lòng gỡ mật khẩu trước khi xử lý.",
                    )
            except Exception:
                return (
                    False,
                    0,
                    "File PDF đang được bảo vệ bằng mật khẩu. Vui lòng gỡ mật khẩu trước khi xử lý.",
                )

        num_pages = len(reader.pages)
        if num_pages == 0:
            return False, 0, "File PDF không có trang nào."
        return True, num_pages, ""
    except Exception as exc:
        return False, 0, f"File PDF không hợp lệ hoặc bị hỏng ({exc})."


def merge_pdfs(
    pdf_files: list[tuple[str, bytes]],
    progress_callback: ProgressCallback | None = None,
) -> bytes:
    """Gộp danh sách file PDF theo đúng thứ tự truyền vào."""
    if not pdf_files or len(pdf_files) < 2:
        raise ValueError("Cần ít nhất 2 file PDF để thực hiện gộp.")

    writer = PdfWriter()
    total = len(pdf_files)

    for idx, (filename, data) in enumerate(pdf_files, start=1):
        if progress_callback:
            progress_callback(
                (idx - 1) / total,
                f"Đang xử lý file {idx}/{total}: {filename}...",
            )

        is_valid, _, err = validate_pdf_bytes(data)
        if not is_valid:
            raise ValueError(f"Lỗi ở file '{filename}': {err}")

        reader = PdfReader(io.BytesIO(data))
        if reader.is_encrypted:
            reader.decrypt("")

        for page in reader.pages:
            writer.add_page(page)

    if progress_callback:
        progress_callback(0.95, "Đang xuất file PDF đã gộp...")

    output = io.BytesIO()
    writer.write(output)
    writer.close()

    if progress_callback:
        progress_callback(1.0, "Hoàn tất gộp file PDF!")

    return output.getvalue()


def parse_page_ranges(range_str: str, total_pages: int) -> list[list[int]]:
    """Phân tích chuỗi khoảng trang (VD: '1-3, 5, 8-10') thành danh sách các nhóm số trang (1-based).

    Ném ValueError với thông báo tiếng Việt rõ ràng nếu cú pháp sai hoặc vượt quá tổng số trang.
    """
    if not range_str or not range_str.strip():
        raise ValueError("Vui lòng nhập khoảng trang cần tách (ví dụ: 1-3, 5, 8-10).")

    parts = [p.strip() for p in range_str.split(",") if p.strip()]
    if not parts:
        raise ValueError("Khoảng trang không hợp lệ. Ví dụ đúng: 1-3, 5, 8-10.")

    groups: list[list[int]] = []
    for part in parts:
        if "-" in part:
            match = re.fullmatch(r"(\d+)\s*-\s*(\d+)", part)
            if not match:
                raise ValueError(
                    f"Đoạn '{part}' không đúng định dạng. Vui lòng nhập dạng 'số-số' (ví dụ: 1-3)."
                )
            start, end = int(match.group(1)), int(match.group(2))
            if start < 1 or end > total_pages:
                raise ValueError(
                    f"Khoảng trang '{part}' vượt quá giới hạn của tài liệu (từ 1 đến {total_pages})."
                )
            if start > end:
                raise ValueError(
                    f"Khoảng trang '{part}' không hợp lệ (trang bắt đầu phải nhỏ hơn hoặc bằng trang kết thúc)."
                )
            groups.append(list(range(start, end + 1)))
        else:
            if not part.isdigit():
                raise ValueError(
                    f"Giá trị '{part}' không phải là số trang hợp lệ. Chỉ nhập số, dấu '-' và dấu ','."
                )
            page_num = int(part)
            if page_num < 1 or page_num > total_pages:
                raise ValueError(
                    f"Trang {page_num} vượt quá giới hạn của tài liệu (từ 1 đến {total_pages})."
                )
            groups.append([page_num])

    return groups


def split_pdf_by_ranges(
    pdf_bytes: bytes,
    range_str: str,
    separate_files: bool = False,
    base_name: str = "tai_lieu",
    progress_callback: ProgressCallback | None = None,
) -> tuple[bytes, str, str]:
    """Tách PDF theo khoảng trang tùy chọn.

    Tham số:
        separate_files:
            - False: Gộp tất cả các trang đã chọn vào 1 file PDF mới.
            - True: Mỗi khoảng trang xuất thành 1 file PDF riêng và nén vào 1 file .zip.

    Trả về:
        (dữ_liệu_bytes, tên_file_tải_về, mime_type)
    """
    is_valid, total_pages, err = validate_pdf_bytes(pdf_bytes)
    if not is_valid:
        raise ValueError(err)

    groups = parse_page_ranges(range_str, total_pages)
    reader = PdfReader(io.BytesIO(pdf_bytes))
    if reader.is_encrypted:
        reader.decrypt("")

    safe_base = re.sub(r"[^\w\-]+", "_", base_name).strip("_") or "tai_lieu"

    if not separate_files:
        writer = PdfWriter()
        all_pages = [p for group in groups for p in group]
        for idx, page_num in enumerate(all_pages, start=1):
            if progress_callback:
                progress_callback(idx / len(all_pages), f"Đang trích xuất trang {page_num}...")
            writer.add_page(reader.pages[page_num - 1])

        out = io.BytesIO()
        writer.write(out)
        writer.close()
        return out.getvalue(), f"{safe_base}_da_tach.pdf", "application/pdf"

    # Xuất mỗi khoảng thành 1 file PDF riêng rồi nén .zip
    zip_buffer = io.BytesIO()
    with zipfile.ZipFile(zip_buffer, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        for idx, group in enumerate(groups, start=1):
            if progress_callback:
                progress_callback(
                    idx / len(groups),
                    f"Đang tạo phần {idx}/{len(groups)}...",
                )
            writer = PdfWriter()
            for page_num in group:
                writer.add_page(reader.pages[page_num - 1])
            part_buf = io.BytesIO()
            writer.write(part_buf)
            writer.close()

            label = f"trang_{group[0]}" if len(group) == 1 else f"trang_{group[0]}-{group[-1]}"
            zf.writestr(f"{safe_base}_{idx:02d}_{label}.pdf", part_buf.getvalue())

    return zip_buffer.getvalue(), f"{safe_base}_tach_theo_khoang.zip", "application/zip"


def split_pdf_all_pages_zip(
    pdf_bytes: bytes,
    base_name: str = "tai_lieu",
    progress_callback: ProgressCallback | None = None,
) -> bytes:
    """Tách rời từng trang PDF thành các file riêng lẻ và nén toàn bộ vào 1 file .zip."""
    is_valid, total_pages, err = validate_pdf_bytes(pdf_bytes)
    if not is_valid:
        raise ValueError(err)

    reader = PdfReader(io.BytesIO(pdf_bytes))
    if reader.is_encrypted:
        reader.decrypt("")

    safe_base = re.sub(r"[^\w\-]+", "_", base_name).strip("_") or "tai_lieu"
    pad = max(3, len(str(total_pages)))

    zip_buffer = io.BytesIO()
    with zipfile.ZipFile(zip_buffer, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        for idx in range(total_pages):
            if progress_callback:
                progress_callback(
                    (idx + 1) / total_pages,
                    f"Đang tách trang {idx + 1}/{total_pages}...",
                )
            writer = PdfWriter()
            writer.add_page(reader.pages[idx])
            page_buf = io.BytesIO()
            writer.write(page_buf)
            writer.close()
            zf.writestr(
                f"{safe_base}_trang_{idx + 1:0{pad}d}.pdf",
                page_buf.getvalue(),
            )

    return zip_buffer.getvalue()


def convert_native_pdf_to_docx(
    pdf_bytes: bytes,
    progress_callback: ProgressCallback | None = None,
) -> bytes:
    """Chuyển đổi PDF gốc (dạng chữ) sang Word (.docx) bằng pdf2docx.

    Sử dụng tempfile.TemporaryDirectory() để đảm bảo an toàn khi nhiều người dùng xử lý song song
    và tự động dọn dẹp file tạm sau khi hoàn tất.
    """
    from pdf2docx import Converter

    is_valid, _, err = validate_pdf_bytes(pdf_bytes)
    if not is_valid:
        raise ValueError(err)

    if progress_callback:
        progress_callback(0.15, "Đang phân tích bố cục file PDF...")

    with tempfile.TemporaryDirectory(prefix="pdf2docx_") as tmpdir:
        pdf_path = os.path.join(tmpdir, "input.pdf")
        docx_path = os.path.join(tmpdir, "output.docx")

        with open(pdf_path, "wb") as f:
            f.write(pdf_bytes)

        if progress_callback:
            progress_callback(0.4, "Đang chuyển đổi sang định dạng Word (.docx)...")

        cv = Converter(pdf_path)
        try:
            cv.convert(docx_path, start=0, end=None)
        finally:
            cv.close()

        if progress_callback:
            progress_callback(0.9, "Đang hoàn thiện file Word...")

        if not os.path.exists(docx_path):
            raise RuntimeError("Không thể tạo file Word từ tài liệu PDF này.")

        with open(docx_path, "rb") as f:
            result_bytes = f.read()

    if progress_callback:
        progress_callback(1.0, "Hoàn tất chuyển đổi PDF sang Word!")

    return result_bytes


def extract_tables_from_native_pdf(
    pdf_bytes: bytes,
    combine_sheets: bool = False,
    progress_callback: ProgressCallback | None = None,
) -> tuple[bytes, int]:
    """Trích xuất bảng biểu từ PDF gốc sang Excel (.xlsx) bằng pdfplumber
    và định dạng chuẩn bằng openpyxl.

    Trả về:
        (xlsx_bytes, tổng_số_bảng_trích_xuất)
    """
    is_valid, _, err = validate_pdf_bytes(pdf_bytes)
    if not is_valid:
        raise ValueError(err)

    extracted_tables: list[tuple[str, list[list[str]]]] = []

    with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
        total_pages = len(pdf.pages)

        for page_idx, page in enumerate(pdf.pages, start=1):
            if progress_callback:
                progress_callback(
                    page_idx / (total_pages + 1),
                    f"Đang quét bảng biểu trang {page_idx}/{total_pages}...",
                )

            tables = page.extract_tables() or []

            # Nếu chiến lược mặc định (dựa vào đường kẻ) không thấy bảng,
            # thử chiến lược mềm hơn dựa trên khoảng cách văn bản
            if not tables:
                tables = (
                    page.extract_tables(
                        table_settings={
                            "vertical_strategy": "text",
                            "horizontal_strategy": "text",
                            "snap_tolerance": 4,
                            "join_tolerance": 4,
                        }
                    )
                    or []
                )

            for tbl_idx, table in enumerate(tables, start=1):
                cleaned_rows = []
                for row in table:
                    if row is None:
                        continue
                    cleaned_row = [
                        (cell.strip() if isinstance(cell, str) else "")
                        for cell in row
                    ]
                    if any(cell != "" for cell in cleaned_row):
                        cleaned_rows.append(cleaned_row)

                if cleaned_rows:
                    sheet_label = (
                        f"Trang_{page_idx}"
                        if len(tables) == 1
                        else f"Trang_{page_idx}_Bang_{tbl_idx}"
                    )
                    extracted_tables.append((sheet_label, cleaned_rows))

    table_count = len(extracted_tables)
    if table_count == 0:
        raise ValueError(
            "Không tìm thấy bảng biểu nào trong file PDF gốc này. "
            "Nếu đây là file PDF scan (dạng ảnh), vui lòng chuyển sang chế độ 'PDF Scan (OCR)'."
        )

    if progress_callback:
        progress_callback(0.92, "Đang định dạng chuẩn file Excel (Times New Roman 12, kẻ khung, số liệu)...")

    if combine_sheets:
        combined_rows: list[list[str]] = []
        for idx, (label, rows) in enumerate(extracted_tables):
            if idx > 0:
                combined_rows.append([])  # Dòng trống ngăn cách giữa các bảng
            combined_rows.extend(rows)
        sheets_data = [("Tong_hop_bang", combined_rows)]
    else:
        sheets_data = extracted_tables

    xlsx_bytes = build_formatted_workbook(sheets_data)

    if progress_callback:
        progress_callback(1.0, f"Hoàn tất! Đã trích xuất {table_count} bảng dữ liệu.")

    return xlsx_bytes, table_count
