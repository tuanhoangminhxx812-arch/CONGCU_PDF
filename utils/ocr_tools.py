"""Module OCR cho PDF Scan (dạng ảnh):
- Render từng trang PDF sang ảnh bằng PyMuPDF (fitz)
- OCR tiếng Việt + tiếng Anh (vie+eng) bằng pytesseract -> Word (.docx) và Excel (.xlsx)
- Tùy chọn OCR nâng cao bằng Google Gemini AI (google-genai) để xử lý bảng biểu phức tạp
"""

from __future__ import annotations

import io
import json
import os
import platform
import re
import shutil
from typing import Any, Callable

import fitz  # PyMuPDF
import pytesseract
from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt
from PIL import Image

from utils.excel_formatter import build_formatted_workbook
from utils.pdf_tools import validate_pdf_bytes

ProgressCallback = Callable[[float, str], None]

DEFAULT_GEMINI_MODEL = "gemini-2.5-flash"


def _configure_tesseract_cmd() -> str | None:
    """Tìm đường dẫn tesseract trên Linux/macOS/Windows và gán cho pytesseract."""
    found = shutil.which("tesseract")
    if found:
        pytesseract.pytesseract.tesseract_cmd = found
        return found

    if platform.system() == "Windows":
        common_paths = [
            r"C:\Program Files\Tesseract-OCR\tesseract.exe",
            r"C:\Program Files (x86)\Tesseract-OCR\tesseract.exe",
            os.path.expandvars(r"%LOCALAPPDATA%\Programs\Tesseract-OCR\tesseract.exe"),
        ]
        for path in common_paths:
            if os.path.isfile(path):
                pytesseract.pytesseract.tesseract_cmd = path
                return path
    return None


def check_tesseract_status() -> dict[str, Any]:
    """Kiểm tra trạng thái cài đặt Tesseract OCR và gói ngôn ngữ tiếng Việt."""
    cmd = _configure_tesseract_cmd()
    if not cmd:
        return {
            "available": False,
            "path": None,
            "has_vie": False,
            "languages": [],
        }

    try:
        langs = pytesseract.get_languages(config="")
    except Exception:
        langs = []

    return {
        "available": True,
        "path": cmd,
        "has_vie": "vie" in langs,
        "languages": langs,
    }


def render_pdf_page_to_image(doc: fitz.Document, page_index: int, dpi: int = 250) -> Image.Image:
    """Chuyển 1 trang PDF sang ảnh PIL bằng PyMuPDF."""
    page = doc.load_page(page_index)
    zoom = dpi / 72.0
    mat = fitz.Matrix(zoom, zoom)
    pix = page.get_pixmap(matrix=mat, alpha=False)
    return Image.frombytes("RGB", [pix.width, pix.height], pix.samples)


def _init_clean_docx() -> Document:
    """Khởi tạo tài liệu Word với font mặc định Times New Roman cỡ 12."""
    document = Document()
    normal_style = document.styles["Normal"]
    normal_style.font.name = "Times New Roman"
    normal_style.font.size = Pt(12)
    # Thiết lập font cho bộ ký tự Đông Á / Unicode tiếng Việt
    rpr = normal_style.element.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.insert(0, rfonts)
    rfonts.set(qn("w:ascii"), "Times New Roman")
    rfonts.set(qn("w:hAnsi"), "Times New Roman")
    rfonts.set(qn("w:cs"), "Times New Roman")
    return document


def _set_docx_table_borders(table) -> None:
    """Kẻ khung viền mảnh gọn gàng cho bảng trong Word."""
    tbl_pr = table._tbl.tblPr
    borders = OxmlElement("w:tblBorders")
    for border_name in ("top", "left", "bottom", "right", "insideH", "insideV"):
        border = OxmlElement(f"w:{border_name}")
        border.set(qn("w:val"), "single")
        border.set(qn("w:sz"), "4")
        border.set(qn("w:space"), "0")
        border.set(qn("w:color"), "333333")
        borders.append(border)
    tbl_pr.append(borders)


def _resolve_tesseract_lang(requested_lang: str) -> str:
    """Kiểm tra Tesseract và chọn ngôn ngữ hợp lệ."""
    status = check_tesseract_status()
    if not status["available"]:
        raise RuntimeError(
            "Không tìm thấy phần mềm Tesseract OCR trên máy tính. "
            "Nếu bạn đang chạy trên Windows, hãy cài đặt Tesseract OCR (kèm gói ngôn ngữ tiếng Việt 'vie') "
            "hoặc nhập Gemini API Key ở thanh bên để dùng chế độ OCR bằng AI."
        )

    langs = status["languages"]
    if "vie" in requested_lang and langs and "vie" not in langs:
        raise RuntimeError(
            "Tesseract OCR đã được cài đặt nhưng chưa có gói ngôn ngữ tiếng Việt (tesseract-ocr-vie). "
            "Vui lòng cài thêm dữ liệu ngôn ngữ 'vie' hoặc chọn ngôn ngữ 'eng'."
        )
    return requested_lang


def ocr_pdf_to_docx_tesseract(
    pdf_bytes: bytes,
    lang: str = "vie+eng",
    dpi: int = 250,
    progress_callback: ProgressCallback | None = None,
) -> bytes:
    """Nhận diện chữ từ PDF scan bằng pytesseract và xuất ra file Word (.docx)."""
    is_valid, _, err = validate_pdf_bytes(pdf_bytes)
    if not is_valid:
        raise ValueError(err)

    active_lang = _resolve_tesseract_lang(lang)
    document = _init_clean_docx()

    with fitz.open(stream=pdf_bytes, filetype="pdf") as pdf_doc:
        total_pages = len(pdf_doc)
        for idx in range(total_pages):
            if progress_callback:
                progress_callback(
                    idx / total_pages,
                    f"Đang OCR trang {idx + 1}/{total_pages} bằng Tesseract...",
                )

            img = render_pdf_page_to_image(pdf_doc, idx, dpi=dpi)
            text = pytesseract.image_to_string(img, lang=active_lang)

            paragraphs = [p.strip() for p in re.split(r"\n\s*\n", text) if p.strip()]
            if paragraphs:
                for para_text in paragraphs:
                    cleaned = " ".join(line.strip() for line in para_text.splitlines() if line.strip())
                    p = document.add_paragraph(cleaned)
                    for run in p.runs:
                        run.font.name = "Times New Roman"
                        run.font.size = Pt(12)
            else:
                p = document.add_paragraph("[Trang này không nhận diện được văn bản]")
                for run in p.runs:
                    run.italic = True

            if idx < total_pages - 1:
                document.add_page_break()

    if progress_callback:
        progress_callback(1.0, "Hoàn tất OCR sang Word!")

    out = io.BytesIO()
    document.save(out)
    return out.getvalue()


def _extract_grid_from_tesseract_data(img: Image.Image, lang: str) -> list[list[str]]:
    """Tái tạo cấu trúc dòng và cột từ tọa độ bounding-box của pytesseract.image_to_data."""
    data = pytesseract.image_to_data(img, lang=lang, output_type=pytesseract.Output.DICT)
    words = []
    n = len(data["text"])

    for i in range(n):
        txt = (data["text"][i] or "").strip()
        if not txt:
            continue
        left = int(data["left"][i])
        top = int(data["top"][i])
        width = int(data["width"][i])
        height = int(data["height"][i])
        words.append(
            {
                "text": txt,
                "left": left,
                "right": left + width,
                "top": top,
                "height": max(height, 10),
                "y_center": top + height / 2.0,
            }
        )

    if not words:
        return []

    # Bước 1: Gom các từ cùng dòng theo tọa độ y_center
    words.sort(key=lambda w: (w["y_center"], w["left"]))
    median_height = sorted(w["height"] for w in words)[len(words) // 2]
    row_tol = max(10.0, median_height * 0.65)

    lines: list[list[dict[str, Any]]] = []
    for w in words:
        if not lines:
            lines.append([w])
            continue
        last_line_y = sum(item["y_center"] for item in lines[-1]) / len(lines[-1])
        if abs(w["y_center"] - last_line_y) <= row_tol:
            lines[-1].append(w)
        else:
            lines.append([w])

    # Bước 2: Trong mỗi dòng, tách các cụm từ cách nhau một khoảng lớn thành từng ô (cell)
    col_gap_threshold = max(24.0, median_height * 1.6)
    line_segments: list[list[tuple[int, str]]] = []

    for line in lines:
        line.sort(key=lambda w: w["left"])
        segments: list[tuple[int, str]] = []
        cur_left = line[0]["left"]
        cur_right = line[0]["right"]
        cur_texts = [line[0]["text"]]

        for w in line[1:]:
            gap = w["left"] - cur_right
            if gap > col_gap_threshold:
                segments.append((cur_left, " ".join(cur_texts)))
                cur_left = w["left"]
                cur_right = w["right"]
                cur_texts = [w["text"]]
            else:
                cur_texts.append(w["text"])
                cur_right = max(cur_right, w["right"])
        segments.append((cur_left, " ".join(cur_texts)))
        line_segments.append(segments)

    # Bước 3: Gom tọa độ X của các cụm thành các cột chuẩn
    all_x = sorted(seg[0] for segs in line_segments for seg in segs)
    col_anchors: list[float] = []
    x_tol = max(35.0, median_height * 2.2)

    for x in all_x:
        if not col_anchors or abs(x - col_anchors[-1]) > x_tol:
            col_anchors.append(float(x))
        else:
            # Cập nhật nhẹ tâm cột
            col_anchors[-1] = (col_anchors[-1] * 0.7) + (x * 0.3)

    num_cols = max(1, len(col_anchors))
    grid: list[list[str]] = []

    for segs in line_segments:
        row = [""] * num_cols
        for seg_x, seg_text in segs:
            col_idx = min(range(num_cols), key=lambda c: abs(col_anchors[c] - seg_x))
            row[col_idx] = f"{row[col_idx]} {seg_text}".strip() if row[col_idx] else seg_text
        if any(cell != "" for cell in row):
            grid.append(row)

    return grid


def ocr_pdf_to_excel_tesseract(
    pdf_bytes: bytes,
    lang: str = "vie+eng",
    dpi: int = 250,
    combine_sheets: bool = False,
    progress_callback: ProgressCallback | None = None,
) -> tuple[bytes, int]:
    """OCR PDF scan sang bảng Excel (.xlsx) bằng pytesseract và định dạng chuẩn."""
    is_valid, _, err = validate_pdf_bytes(pdf_bytes)
    if not is_valid:
        raise ValueError(err)

    active_lang = _resolve_tesseract_lang(lang)
    sheets_data: list[tuple[str, list[list[str]]]] = []

    with fitz.open(stream=pdf_bytes, filetype="pdf") as pdf_doc:
        total_pages = len(pdf_doc)
        for idx in range(total_pages):
            if progress_callback:
                progress_callback(
                    idx / (total_pages + 1),
                    f"Đang OCR bảng biểu trang {idx + 1}/{total_pages} bằng Tesseract...",
                )
            img = render_pdf_page_to_image(pdf_doc, idx, dpi=dpi)
            grid = _extract_grid_from_tesseract_data(img, lang=active_lang)
            if grid:
                sheets_data.append((f"Trang_{idx + 1}", grid))

    if not sheets_data:
        raise ValueError("Không nhận diện được nội dung văn bản/bảng biểu nào từ file PDF scan này.")

    table_count = len(sheets_data)
    if combine_sheets:
        combined_rows: list[list[str]] = []
        for idx, (_, rows) in enumerate(sheets_data):
            if idx > 0:
                combined_rows.append([])
            combined_rows.extend(rows)
        sheets_data = [("Tong_hop_OCR", combined_rows)]

    if progress_callback:
        progress_callback(0.95, "Đang định dạng chuẩn file Excel...")

    xlsx_bytes = build_formatted_workbook(sheets_data)

    if progress_callback:
        progress_callback(1.0, "Hoàn tất OCR sang Excel!")

    return xlsx_bytes, table_count


def _parse_json_from_gemini(raw_text: str) -> dict[str, Any]:
    """Tách và parse JSON từ phản hồi của Gemini một cách an toàn."""
    cleaned = (raw_text or "").strip()
    if cleaned.startswith("```"):
        cleaned = re.sub(r"^```(?:json)?\s*", "", cleaned)
        cleaned = re.sub(r"\s*```$", "", cleaned)
    try:
        return json.loads(cleaned)
    except json.JSONDecodeError:
        match = re.search(r"\{.*\}", cleaned, flags=re.DOTALL)
        if match:
            return json.loads(match.group(0))
        raise


def _create_gemini_client(api_key: str):
    """Khởi tạo Gemini client dùng api_version='v1beta' để hỗ trợ JSON mode ổn định."""
    from google import genai
    from google.genai import types

    return genai.Client(
        api_key=api_key.strip(),
        http_options=types.HttpOptions(api_version="v1beta"),
    )


def _image_to_png_bytes(img: Image.Image) -> bytes:
    buf = io.BytesIO()
    img.save(buf, format="PNG")
    return buf.getvalue()


def ocr_pdf_to_docx_gemini(
    pdf_bytes: bytes,
    api_key: str,
    model_name: str = DEFAULT_GEMINI_MODEL,
    dpi: int = 200,
    progress_callback: ProgressCallback | None = None,
) -> bytes:
    """Dùng Google Gemini AI để đọc PDF scan có bố cục/bảng biểu phức tạp và xuất sang Word (.docx)."""
    from google.genai import types

    if not api_key or not api_key.strip():
        raise ValueError("Vui lòng nhập Gemini API Key ở thanh bên để sử dụng tính năng OCR nâng cao.")

    is_valid, _, err = validate_pdf_bytes(pdf_bytes)
    if not is_valid:
        raise ValueError(err)

    client = _create_gemini_client(api_key)
    document = _init_clean_docx()

    prompt = (
        "Hãy đọc chính xác toàn bộ nội dung tiếng Việt/tiếng Anh trong ảnh trang tài liệu này, "
        "giữ nguyên cấu trúc tiêu đề, đoạn văn và đặc biệt là các bảng biểu.\n"
        "Chỉ trả về DUY NHẤT một JSON hợp lệ theo đúng cấu trúc sau (không giải thích thêm):\n"
        "{\n"
        '  "blocks": [\n'
        '    {"type": "heading", "level": 1, "text": "Tiêu đề nếu có"},\n'
        '    {"type": "paragraph", "text": "Nội dung đoạn văn"},\n'
        '    {"type": "table", "rows": [["Cột 1", "Cột 2"], ["Giá trị 1", "Giá trị 2"]]}\n'
        "  ]\n"
        "}\n"
        "Lưu ý: giữ nguyên dấu tiếng Việt chính xác, không bỏ sót số liệu trong bảng."
    )

    with fitz.open(stream=pdf_bytes, filetype="pdf") as pdf_doc:
        total_pages = len(pdf_doc)
        for idx in range(total_pages):
            if progress_callback:
                progress_callback(
                    idx / total_pages,
                    f"Gemini AI đang đọc trang {idx + 1}/{total_pages}...",
                )

            img = render_pdf_page_to_image(pdf_doc, idx, dpi=dpi)
            img_bytes = _image_to_png_bytes(img)

            try:
                response = client.models.generate_content(
                    model=model_name,
                    contents=[
                        types.Part.from_bytes(data=img_bytes, mime_type="image/png"),
                        prompt,
                    ],
                    config=types.GenerateContentConfig(
                        temperature=0.1,
                    ),
                )
            except Exception as exc:
                raise RuntimeError(
                    f"Lỗi khi gọi Gemini API ở trang {idx + 1}: {exc}. "
                    "Vui lòng kiểm tra lại API Key hoặc hạn mức sử dụng."
                ) from exc

            try:
                parsed = _parse_json_from_gemini(response.text or "")
                blocks = parsed.get("blocks", [])
            except Exception:
                # Fallback nếu phản hồi không đúng JSON
                blocks = [{"type": "paragraph", "text": (response.text or "").strip()}]

            for block in blocks:
                btype = block.get("type", "paragraph")
                if btype == "heading":
                    text = str(block.get("text", "")).strip()
                    if text:
                        level = int(block.get("level", 1))
                        level = min(max(level, 1), 3)
                        h = document.add_heading(text, level=level)
                        for run in h.runs:
                            run.font.name = "Times New Roman"
                elif btype == "table":
                    rows = block.get("rows", [])
                    if rows and isinstance(rows, list):
                        max_cols = max((len(r) for r in rows if isinstance(r, list)), default=0)
                        if max_cols > 0:
                            tbl = document.add_table(rows=len(rows), cols=max_cols)
                            tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
                            _set_docx_table_borders(tbl)
                            for r_idx, row_data in enumerate(rows):
                                if not isinstance(row_data, list):
                                    continue
                                for c_idx in range(max_cols):
                                    val = str(row_data[c_idx]) if c_idx < len(row_data) and row_data[c_idx] is not None else ""
                                    cell = tbl.cell(r_idx, c_idx)
                                    cell.text = val
                                    for p in cell.paragraphs:
                                        for run in p.runs:
                                            run.font.name = "Times New Roman"
                                            run.font.size = Pt(12)
                                            if r_idx == 0:
                                                run.bold = True
                            document.add_paragraph("")
                else:
                    text = str(block.get("text", "")).strip()
                    if text:
                        p = document.add_paragraph(text)
                        for run in p.runs:
                            run.font.name = "Times New Roman"
                            run.font.size = Pt(12)

            if idx < total_pages - 1:
                document.add_page_break()

    if progress_callback:
        progress_callback(1.0, "Hoàn tất chuyển đổi bằng Gemini AI!")

    out = io.BytesIO()
    document.save(out)
    return out.getvalue()


def ocr_pdf_to_excel_gemini(
    pdf_bytes: bytes,
    api_key: str,
    model_name: str = DEFAULT_GEMINI_MODEL,
    dpi: int = 200,
    combine_sheets: bool = False,
    progress_callback: ProgressCallback | None = None,
) -> tuple[bytes, int]:
    """Dùng Google Gemini AI để trích xuất bảng biểu từ PDF scan sang Excel (.xlsx) chuẩn định dạng."""
    from google.genai import types

    if not api_key or not api_key.strip():
        raise ValueError("Vui lòng nhập Gemini API Key ở thanh bên để sử dụng tính năng OCR nâng cao.")

    is_valid, _, err = validate_pdf_bytes(pdf_bytes)
    if not is_valid:
        raise ValueError(err)

    client = _create_gemini_client(api_key)
    extracted_sheets: list[tuple[str, list[list[Any]]]] = []

    prompt = (
        "Hãy trích xuất TẤT CẢ các bảng biểu có trong ảnh trang tài liệu này, "
        "giữ nguyên chính xác cấu trúc cột và dòng, đúng dấu tiếng Việt và đúng số liệu.\n"
        "Chỉ trả về DUY NHẤT một JSON hợp lệ theo đúng cấu trúc:\n"
        "{\n"
        '  "tables": [\n'
        "    {\n"
        '      "name": "Ten_bang_ngan_gon",\n'
        '      "rows": [\n'
        '        ["Cột 1", "Cột 2", "Cột 3"],\n'
        '        ["Dòng 1", "100000", "12.5%"]\n'
        "      ]\n"
        "    }\n"
        "  ]\n"
        "}\n"
        "Nếu trang này không có bảng biểu nào, hãy trả về {\"tables\": []}."
    )

    with fitz.open(stream=pdf_bytes, filetype="pdf") as pdf_doc:
        total_pages = len(pdf_doc)
        for idx in range(total_pages):
            if progress_callback:
                progress_callback(
                    idx / (total_pages + 1),
                    f"Gemini AI đang trích xuất bảng trang {idx + 1}/{total_pages}...",
                )

            img = render_pdf_page_to_image(pdf_doc, idx, dpi=dpi)
            img_bytes = _image_to_png_bytes(img)

            try:
                response = client.models.generate_content(
                    model=model_name,
                    contents=[
                        types.Part.from_bytes(data=img_bytes, mime_type="image/png"),
                        prompt,
                    ],
                    config=types.GenerateContentConfig(
                        temperature=0.1,
                    ),
                )
            except Exception as exc:
                raise RuntimeError(
                    f"Lỗi khi gọi Gemini API ở trang {idx + 1}: {exc}. "
                    "Vui lòng kiểm tra lại API Key hoặc hạn mức sử dụng."
                ) from exc

            try:
                parsed = _parse_json_from_gemini(response.text or "")
                tables = parsed.get("tables", [])
            except Exception:
                tables = []

            for tbl_idx, tbl in enumerate(tables, start=1):
                rows = tbl.get("rows", [])
                if rows and isinstance(rows, list):
                    tbl_name = tbl.get("name") or f"Trang_{idx + 1}_Bang_{tbl_idx}"
                    extracted_sheets.append((f"T{idx + 1}_{tbl_name}", rows))

    table_count = len(extracted_sheets)
    if table_count == 0:
        raise ValueError("Gemini AI không tìm thấy bảng dữ liệu nào trong file PDF scan này.")

    if combine_sheets:
        combined_rows: list[list[Any]] = []
        for idx, (_, rows) in enumerate(extracted_sheets):
            if idx > 0:
                combined_rows.append([])
            combined_rows.extend(rows)
        sheets_data = [("Tong_hop_AI", combined_rows)]
    else:
        sheets_data = extracted_sheets

    if progress_callback:
        progress_callback(0.95, "Đang định dạng chuẩn file Excel (Times New Roman 12, kẻ khung, số liệu)...")

    xlsx_bytes = build_formatted_workbook(sheets_data)

    if progress_callback:
        progress_callback(1.0, f"Hoàn tất! Gemini AI đã trích xuất {table_count} bảng dữ liệu.")

    return xlsx_bytes, table_count
