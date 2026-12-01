"""Module chuẩn hóa và định dạng file Excel đầu ra bằng openpyxl.

Định dạng bắt buộc:
- Font chữ: Times New Roman, cỡ 12
- Tự động căn chỉnh độ rộng cột (auto-fit)
- Kẻ khung bảng gọn gàng
- Giữ đúng định dạng số (native Excel number format) cho các ô chứa số liệu
"""

from __future__ import annotations

import io
import re
from typing import Any

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

FONT_NAME = "Times New Roman"
FONT_SIZE = 12

_THIN_SIDE = Side(border_style="thin", color="000000")
_TABLE_BORDER = Border(
    left=_THIN_SIDE,
    right=_THIN_SIDE,
    top=_THIN_SIDE,
    bottom=_THIN_SIDE,
)

_HEADER_FILL = PatternFill(start_color="E8EEF5", end_color="E8EEF5", fill_type="solid")
_HEADER_FONT = Font(name=FONT_NAME, size=FONT_SIZE, bold=True, color="0F172A")
_BODY_FONT = Font(name=FONT_NAME, size=FONT_SIZE, bold=False, color="0F172A")

_INVALID_SHEET_CHARS = re.compile(r"[\\/*?:\[\]]")

# Nhận diện chuỗi số có số 0 ở đầu (VD: số điện thoại, mã hồ sơ 00123) -> giữ dạng text
_LEADING_ZERO_ID = re.compile(r"^0\d+$")

# Số nguyên có dấu phân cách hàng nghìn theo kiểu Việt (1.234.567) hoặc Anh (1,234,567)
_VN_THOUSAND_INT = re.compile(r"^-?\d{1,3}(\.\d{3})+$")
_EN_THOUSAND_INT = re.compile(r"^-?\d{1,3}(,\d{3})+$")

# Số thập phân kiểu Việt (1.234,56 hoặc 123,45) và kiểu Anh (1,234.56 hoặc 123.45)
_VN_DECIMAL = re.compile(r"^-?\d{1,3}(\.\d{3})*,\d+$")
_EN_DECIMAL = re.compile(r"^-?\d{1,3}(,\d{3})*\.\d+$")
_PLAIN_INT = re.compile(r"^-?\d+$")
_PLAIN_FLOAT = re.compile(r"^-?\d+\.\d+$")


def sanitize_sheet_name(name: str, existing_names: set[str]) -> str:
    """Làm sạch tên sheet Excel (tối đa 31 ký tự, không trùng, không chứa ký tự cấm)."""
    cleaned = _INVALID_SHEET_CHARS.sub("_", str(name or "Sheet")).strip() or "Sheet"
    cleaned = cleaned[:31]

    candidate = cleaned
    counter = 2
    while candidate in existing_names:
        suffix = f"_{counter}"
        candidate = f"{cleaned[: 31 - len(suffix)]}{suffix}"
        counter += 1

    existing_names.add(candidate)
    return candidate


def parse_cell_value(raw_value: Any) -> tuple[Any, str | None]:
    """Chuyển đổi chuỗi số sang kiểu số chuẩn của Excel kèm number_format.

    Trả về:
        (giá_trị_chuẩn, excel_number_format hoặc None)
    """
    if raw_value is None:
        return "", None

    if isinstance(raw_value, bool):
        return raw_value, None

    if isinstance(raw_value, int):
        return raw_value, "#,##0"

    if isinstance(raw_value, float):
        if raw_value.is_integer():
            return int(raw_value), "#,##0"
        return raw_value, "#,##0.##"

    text = str(raw_value).strip()
    if not text:
        return "", None

    # Giữ nguyên các mã số/số điện thoại bắt đầu bằng 0 (VD: 0912345678, 0012)
    if _LEADING_ZERO_ID.match(text):
        return text, "@"

    # Xử lý phần trăm (VD: 12.5%, 12,5%, 100%)
    if text.endswith("%"):
        inner = text[:-1].strip()
        num_val, _ = _parse_numeric_string(inner)
        if num_val is not None:
            pct_val = float(num_val) / 100.0
            if float(num_val).is_integer():
                return pct_val, "0%"
            return pct_val, "0.00%"

    # Xử lý số âm trong ngoặc kế toán: (1,234.56) hoặc (1.234,56)
    is_accounting_neg = text.startswith("(") and text.endswith(")") and len(text) > 2
    candidate = text[1:-1].strip() if is_accounting_neg else text

    num_val, fmt = _parse_numeric_string(candidate)
    if num_val is not None:
        if is_accounting_neg:
            num_val = -abs(num_val)
        return num_val, fmt

    return text, None


def _parse_numeric_string(s: str) -> tuple[int | float | None, str | None]:
    """Phân tích chuỗi số theo chuẩn Việt Nam và Quốc tế."""
    # Xóa khoảng trắng thừa giữa các chữ số (hay gặp khi OCR: "1 200 000")
    compact = re.sub(r"\s+", "", s)
    if not compact:
        return None, None

    if _LEADING_ZERO_ID.match(compact):
        return None, None

    # Số nguyên thuần (tránh nhầm mã số quá dài > 15 chữ số như số CCCD/tài khoản ngân hàng)
    if _PLAIN_INT.match(compact):
        digits = compact.lstrip("-")
        if len(digits) > 15:
            return None, None
        val = int(compact)
        return val, "#,##0"

    # Số nguyên có dấu chấm phân cách nghìn kiểu Việt (VD: 1.500.000)
    if _VN_THOUSAND_INT.match(compact):
        val = int(compact.replace(".", ""))
        return val, "#,##0"

    # Số nguyên có dấu phẩy phân cách nghìn kiểu Anh (VD: 1,500,000)
    if _EN_THOUSAND_INT.match(compact):
        val = int(compact.replace(",", ""))
        return val, "#,##0"

    # Số thập phân kiểu Việt (VD: 1.234,56 hoặc 12,5)
    if _VN_DECIMAL.match(compact):
        normalized = compact.replace(".", "").replace(",", ".")
        val = float(normalized)
        decimals = len(normalized.split(".")[1])
        fmt = "#,##0." + ("0" * min(decimals, 4))
        return val, fmt

    # Số thập phân kiểu Anh (VD: 1,234.56)
    if _EN_DECIMAL.match(compact):
        normalized = compact.replace(",", "")
        val = float(normalized)
        decimals = len(normalized.split(".")[1])
        fmt = "#,##0." + ("0" * min(decimals, 4))
        return val, fmt

    # Số thực thuần (VD: 123.45)
    if _PLAIN_FLOAT.match(compact):
        val = float(compact)
        decimals = len(compact.split(".")[1])
        fmt = "#,##0." + ("0" * min(decimals, 4))
        return val, fmt

    return None, None


def _estimate_display_length(value: Any, num_format: str | None) -> int:
    """Ước lượng độ rộng hiển thị của ô để tự động căn chỉnh cột (auto-fit)."""
    if value is None or value == "":
        return 0

    if isinstance(value, (int, float)):
        if num_format and "%" in num_format:
            text = f"{value * 100:,.2f}%"
        elif isinstance(value, int):
            text = f"{value:,}"
        else:
            text = f"{value:,.2f}"
        return len(text)

    lines = str(value).splitlines() or [""]
    return max(len(line) for line in lines)


def build_formatted_workbook(
    sheets_data: list[tuple[str, list[list[Any]]]],
) -> bytes:
    """Tạo file Excel (.xlsx) đã định dạng chuẩn từ danh sách (tên_sheet, dữ_liệu_bảng).

    Tham số:
        sheets_data: Danh sách các tuple (sheet_name, rows), với rows là list các hàng.

    Trả về:
        Nội dung file .xlsx dạng bytes.
    """
    wb = Workbook()
    # Xóa sheet mặc định ban đầu
    default_ws = wb.active
    wb.remove(default_ws)

    used_names: set[str] = set()

    if not sheets_data:
        sheets_data = [("Ket_qua", [["Không tìm thấy bảng dữ liệu nào."]])]

    for raw_name, rows in sheets_data:
        sheet_name = sanitize_sheet_name(raw_name, used_names)
        ws = wb.create_sheet(title=sheet_name)

        # Chuẩn hóa số cột trong bảng
        cleaned_rows = [list(row) for row in rows if row is not None]
        if not cleaned_rows:
            cleaned_rows = [[""]]
        max_cols = max((len(r) for r in cleaned_rows), default=1)
        if max_cols == 0:
            max_cols = 1

        col_max_widths = [10] * max_cols

        for row_idx, row in enumerate(cleaned_rows, start=1):
            is_header = row_idx == 1 and len(cleaned_rows) > 1
            padded_row = row + [""] * (max_cols - len(row))
            max_lines_in_row = 1

            for col_idx, raw_cell in enumerate(padded_row, start=1):
                cell = ws.cell(row=row_idx, column=col_idx)

                if is_header:
                    val = "" if raw_cell is None else str(raw_cell).strip()
                    cell.value = val
                    cell.font = _HEADER_FONT
                    cell.fill = _HEADER_FILL
                    cell.alignment = Alignment(
                        horizontal="center",
                        vertical="center",
                        wrap_text=True,
                    )
                    display_len = _estimate_display_length(val, None)
                    line_count = max(1, len(val.splitlines()))
                else:
                    typed_val, num_fmt = parse_cell_value(raw_cell)
                    cell.value = typed_val
                    cell.font = _BODY_FONT
                    if num_fmt:
                        cell.number_format = num_fmt

                    is_numeric = isinstance(typed_val, (int, float))
                    text_str = str(typed_val)
                    has_multiline = "\n" in text_str or len(text_str) > 45

                    cell.alignment = Alignment(
                        horizontal="right" if is_numeric else "left",
                        vertical="center",
                        wrap_text=has_multiline,
                    )
                    display_len = _estimate_display_length(typed_val, num_fmt)
                    line_count = max(1, len(text_str.splitlines()))
                    if has_multiline and "\n" not in text_str:
                        line_count = max(1, (len(text_str) // 45) + 1)

                cell.border = _TABLE_BORDER
                max_lines_in_row = max(max_lines_in_row, line_count)

                # Cộng thêm lề thoáng cho font Times New Roman cỡ 12
                estimated_width = min(max(display_len + 4, 10), 55)
                if estimated_width > col_max_widths[col_idx - 1]:
                    col_max_widths[col_idx - 1] = estimated_width

            # Điều chỉnh chiều cao hàng gọn gàng cho cỡ chữ 12
            if is_header:
                ws.row_dimensions[row_idx].height = max(24, max_lines_in_row * 18)
            else:
                ws.row_dimensions[row_idx].height = max(20, min(max_lines_in_row * 18, 120))

        # Auto-fit độ rộng từng cột
        for col_idx, width in enumerate(col_max_widths, start=1):
            col_letter = get_column_letter(col_idx)
            ws.column_dimensions[col_letter].width = width

        # Cố định dòng tiêu đề nếu bảng có nhiều hơn 1 dòng
        if len(cleaned_rows) > 1:
            ws.freeze_panes = "A2"

    output = io.BytesIO()
    wb.save(output)
    return output.getvalue()
