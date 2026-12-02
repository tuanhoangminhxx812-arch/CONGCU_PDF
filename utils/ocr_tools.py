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
import time
from typing import Any, Callable

import fitz  # PyMuPDF
import pytesseract
from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor
from PIL import Image

from utils.excel_formatter import build_formatted_workbook
from utils.pdf_tools import validate_pdf_bytes

ProgressCallback = Callable[[float, str], None]

DEFAULT_GEMINI_MODEL = "gemini-2.5-flash"


def _configure_tesseract_cmd() -> str | None:
    """Tìm đường dẫn tesseract trên Linux/macOS/Windows và gán cho pytesseract."""
    cmd: str | None = shutil.which("tesseract")

    if not cmd and platform.system() == "Windows":
        common_paths = [
            r"C:\Program Files\Tesseract-OCR\tesseract.exe",
            r"C:\Program Files (x86)\Tesseract-OCR\tesseract.exe",
            os.path.expandvars(r"%LOCALAPPDATA%\Programs\Tesseract-OCR\tesseract.exe"),
        ]
        for path in common_paths:
            if os.path.isfile(path):
                cmd = path
                break

    if cmd:
        pytesseract.pytesseract.tesseract_cmd = cmd
        # Trên Windows: tự động dùng thư mục tessdata người dùng nếu có sẵn gói tiếng Việt 'vie'
        if platform.system() == "Windows" and not os.environ.get("TESSDATA_PREFIX"):
            user_tessdata = os.path.expandvars(r"%LOCALAPPDATA%\Tesseract-OCR\tessdata")
            if os.path.isfile(os.path.join(user_tessdata, "vie.traineddata")):
                os.environ["TESSDATA_PREFIX"] = user_tessdata
    return cmd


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
    """Khởi tạo tài liệu Word khổ A4 chuẩn hành chính (Times New Roman, lề chuẩn NĐ 30/2020)."""
    document = Document()

    # Khổ giấy A4 và căn lề chuẩn văn bản hành chính Việt Nam
    for section in document.sections:
        section.page_width = Cm(21.0)
        section.page_height = Cm(29.7)
        section.top_margin = Cm(2.0)
        section.bottom_margin = Cm(2.0)
        section.left_margin = Cm(3.0)
        section.right_margin = Cm(2.0)

    normal_style = document.styles["Normal"]
    normal_style.font.name = "Times New Roman"
    normal_style.font.size = Pt(13)
    normal_style.font.color.rgb = RGBColor(0, 0, 0)
    # Thiết lập font cho bộ ký tự Đông Á / Unicode tiếng Việt
    rpr = normal_style.element.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.insert(0, rfonts)
    rfonts.set(qn("w:ascii"), "Times New Roman")
    rfonts.set(qn("w:hAnsi"), "Times New Roman")
    rfonts.set(qn("w:cs"), "Times New Roman")
    rfonts.set(qn("w:eastAsia"), "Times New Roman")
    return document


def _set_run_font(
    run,
    size_pt: float = 13,
    bold: bool = False,
    italic: bool = False,
    underline: bool = False,
) -> None:
    """Áp dụng font Times New Roman màu đen chuẩn và thuộc tính định dạng cho run."""
    run.font.name = "Times New Roman"
    run.font.size = Pt(size_pt)
    run.font.color.rgb = RGBColor(0, 0, 0)
    run.bold = bool(bold)
    run.italic = bool(italic)
    run.underline = bool(underline)
    rpr = run._r.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.insert(0, rfonts)
    rfonts.set(qn("w:ascii"), "Times New Roman")
    rfonts.set(qn("w:hAnsi"), "Times New Roman")
    rfonts.set(qn("w:cs"), "Times New Roman")


_ALIGN_MAP = {
    "left": WD_ALIGN_PARAGRAPH.LEFT,
    "center": WD_ALIGN_PARAGRAPH.CENTER,
    "right": WD_ALIGN_PARAGRAPH.RIGHT,
    "justify": WD_ALIGN_PARAGRAPH.JUSTIFY,
}


def _add_formatted_paragraph(
    container,
    item: dict[str, Any],
    default_size: float = 13,
    default_space_after: float = 4,
    first_para: Any = None,
):
    """Thêm 1 đoạn văn với đầy đủ căn lề, thụt đầu dòng, cỡ chữ, đậm/nghiêng/gạch chân."""
    text = str(item.get("text", "")).strip()
    p = first_para if first_para is not None else container.add_paragraph()

    align_str = str(item.get("align", "left")).lower().strip()
    p.alignment = _ALIGN_MAP.get(align_str, WD_ALIGN_PARAGRAPH.LEFT)

    pf = p.paragraph_format
    pf.space_before = Pt(float(item.get("space_before", 0) or 0))
    pf.space_after = Pt(float(item.get("space_after", default_space_after) if item.get("space_after") is not None else default_space_after))
    pf.line_spacing = 1.15

    if item.get("first_line_indent"):
        pf.first_line_indent = Cm(1.27)

    try:
        size_pt = float(item.get("size", default_size) or default_size)
        size_pt = min(max(size_pt, 9.0), 22.0)
    except Exception:
        size_pt = default_size

    run = p.add_run(text)
    _set_run_font(
        run,
        size_pt=size_pt,
        bold=bool(item.get("bold", False)),
        italic=bool(item.get("italic", False)),
        underline=bool(item.get("underline", False)),
    )
    return p


def _set_docx_table_borders(table) -> None:
    """Kẻ khung viền mảnh gọn gàng cho bảng trong Word."""
    tbl_pr = table._tbl.tblPr
    borders = OxmlElement("w:tblBorders")
    for border_name in ("top", "left", "bottom", "right", "insideH", "insideV"):
        border = OxmlElement(f"w:{border_name}")
        border.set(qn("w:val"), "single")
        border.set(qn("w:sz"), "4")
        border.set(qn("w:space"), "0")
        border.set(qn("w:color"), "000000")
        borders.append(border)
    tbl_pr.append(borders)


def _set_docx_table_borderless(table) -> None:
    """Xóa toàn bộ đường viền của bảng (dùng cho bố cục 2 cột: Quốc hiệu/Cơ quan, Nơi nhận/Chữ ký)."""
    tbl_pr = table._tbl.tblPr
    borders = OxmlElement("w:tblBorders")
    for border_name in ("top", "left", "bottom", "right", "insideH", "insideV"):
        border = OxmlElement(f"w:{border_name}")
        border.set(qn("w:val"), "none")
        border.set(qn("w:sz"), "0")
        border.set(qn("w:space"), "0")
        border.set(qn("w:color"), "auto")
        borders.append(border)
    tbl_pr.append(borders)


def _set_cell_width_cm(cell, width_cm: float) -> None:
    """Thiết lập độ rộng cố định cho ô trong bảng Word."""
    cell.width = Cm(width_cm)
    tc_pr = cell._tc.get_or_add_tcPr()
    tc_w = tc_pr.find(qn("w:tcW"))
    if tc_w is None:
        tc_w = OxmlElement("w:tcW")
        tc_pr.append(tc_w)
    # 1 cm ≈ 567 twips
    tc_w.set(qn("w:w"), str(int(round(width_cm * 567))))
    tc_w.set(qn("w:type"), "dxa")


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
    """Khởi tạo Gemini client dùng api_version='v1beta' để hỗ trợ đầy đủ tính năng."""
    from google import genai
    from google.genai import types

    return genai.Client(
        api_key=api_key.strip(),
        http_options=types.HttpOptions(api_version="v1beta"),
    )


_TRANSIENT_GEMINI_MARKERS = (
    "503",
    "unavailable",
    "high demand",
    "overloaded",
    "429",
    "resource_exhausted",
    "rate limit",
    "quota",
    "timeout",
    "temporarily",
)

_FALLBACK_MODELS = {
    "gemini-2.5-flash": ["gemini-2.5-flash-lite", "gemini-2.0-flash"],
    "gemini-2.5-pro": ["gemini-2.5-flash", "gemini-2.5-flash-lite"],
}


def _is_transient_gemini_error(exc: Exception) -> bool:
    """Kiểm tra lỗi tạm thời do quá tải/giới hạn tốc độ của máy chủ Google Gemini."""
    msg = str(exc).lower()
    return any(marker in msg for marker in _TRANSIENT_GEMINI_MARKERS)


def _generate_content_with_retry(
    client,
    model_name: str,
    contents: list[Any],
    page_num: int,
    total_pages: int,
    progress_callback: ProgressCallback | None = None,
    progress_ratio: float = 0.0,
):
    """Gọi Gemini API có tự động thử lại (exponential backoff) và đổi model dự phòng khi gặp lỗi 503/429."""
    from google.genai import types

    retry_delays = [3, 6, 12]
    candidate_models = [model_name] + [
        m for m in _FALLBACK_MODELS.get(model_name, ["gemini-2.5-flash-lite"]) if m != model_name
    ]

    last_exc: Exception | None = None

    for m_idx, active_model in enumerate(candidate_models):
        max_attempts = len(retry_delays) + 1 if m_idx == 0 else 2
        for attempt in range(1, max_attempts + 1):
            try:
                return client.models.generate_content(
                    model=active_model,
                    contents=contents,
                    config=types.GenerateContentConfig(temperature=0.1),
                )
            except Exception as exc:
                last_exc = exc
                if not _is_transient_gemini_error(exc):
                    # Lỗi không phải tạm thời (VD: sai API Key) -> dừng ngay
                    raise RuntimeError(
                        f"Lỗi khi gọi Gemini API ở trang {page_num}: {exc}. "
                        "Vui lòng kiểm tra lại API Key."
                    ) from exc

                if attempt < max_attempts:
                    wait_sec = retry_delays[min(attempt - 1, len(retry_delays) - 1)]
                    if progress_callback:
                        progress_callback(
                            progress_ratio,
                            f"Máy chủ Gemini đang bận ở trang {page_num}/{total_pages} "
                            f"({active_model}), tự động thử lại lần {attempt + 1}/{max_attempts} sau {wait_sec}s...",
                        )
                    time.sleep(wait_sec)
                elif m_idx < len(candidate_models) - 1:
                    next_model = candidate_models[m_idx + 1]
                    if progress_callback:
                        progress_callback(
                            progress_ratio,
                            f"Model {active_model} đang quá tải ở trang {page_num}/{total_pages}, "
                            f"tự động chuyển sang {next_model}...",
                        )
                    time.sleep(2)

    raise RuntimeError(
        f"Máy chủ Google Gemini đang quá tải tạm thời ở trang {page_num}/{total_pages} "
        f"(đã tự động thử lại nhiều lần). Anh vui lòng thử lại sau 1–2 phút nhé! Chi tiết: {last_exc}"
    ) from last_exc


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
        "Bạn là chuyên gia số hóa và trình bày văn bản hành chính Việt Nam chuẩn xác theo bản gốc.\n"
        "Hãy phân tích ảnh trang tài liệu này và tái tạo ĐẦY ĐỦ NỘI DUNG KÈM BỐ CỤC, CĂN LỀ, ĐẬM/NGHIÊNG, CỠ CHỮ giống hệt bản gốc.\n\n"
        "QUY TẮC BẮT BUỘC VỀ BỐ CỤC:\n"
        "1. Nếu có 2 khối nội dung nằm SONG SONG trái - phải (ví dụ: Tên cơ quan & Số văn bản bên trái / Quốc hiệu 'CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM', Tiêu ngữ, Địa danh ngày tháng bên phải; HOẶC 'Nơi nhận' bên trái / Chức danh & Chữ ký bên phải), BẮT BUỘC dùng block type='columns' với 'left' và 'right'!\n"
        "2. Tiêu đề văn bản (VD: THÔNG BÁO, QUYẾT ĐỊNH, CÔNG VĂN, trích yếu 'Về việc...') căn giữa (align='center'), bold=true, size=14 (trích yếu size=13-14).\n"
        "3. Các đoạn nội dung chính: dùng align='justify' và first_line_indent=true nếu dòng đầu có thụt vào so với lề trái.\n"
        "4. Chữ ngày tháng năm (VD: 'Vũng Tàu, ngày ...') thường in nghiêng (italic=true), căn giữa ở cột phải.\n"
        "5. Giữ chính xác tuyệt đối dấu tiếng Việt, số liệu, ký hiệu văn bản.\n\n"
        "CHỈ trả về DUY NHẤT một JSON hợp lệ (không giải thích thêm) theo mẫu:\n"
        "{\n"
        '  "blocks": [\n'
        "    {\n"
        '      "type": "columns",\n'
        '      "col_widths_ratio": [0.45, 0.55],\n'
        '      "left": [\n'
        '        {"text": "TÊN CƠ QUAN CHỦ QUẢN", "align": "center", "bold": false, "italic": false, "size": 12},\n'
        '        {"text": "TÊN CƠ QUAN BAN HÀNH", "align": "center", "bold": true, "underline": true, "size": 12},\n'
        '        {"text": "Số: .../...", "align": "center", "size": 12, "space_before": 6}\n'
        "      ],\n"
        '      "right": [\n'
        '        {"text": "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM", "align": "center", "bold": true, "size": 12},\n'
        '        {"text": "Độc lập - Tự do - Hạnh phúc", "align": "center", "bold": true, "underline": true, "size": 13},\n'
        '        {"text": "Địa danh, ngày ... tháng ... năm ...", "align": "center", "italic": true, "size": 13, "space_before": 6}\n'
        "      ]\n"
        "    },\n"
        "    {\n"
        '      "type": "paragraph",\n'
        '      "text": "THÔNG BÁO",\n'
        '      "align": "center",\n'
        '      "bold": true,\n'
        '      "italic": false,\n'
        '      "underline": false,\n'
        '      "size": 14,\n'
        '      "first_line_indent": false,\n'
        '      "space_before": 10,\n'
        '      "space_after": 4\n'
        "    },\n"
        "    {\n"
        '      "type": "table",\n'
        '      "col_aligns": ["center", "left", "right"],\n'
        '      "bold_rows": [0],\n'
        '      "rows": [["STT", "Nội dung", "Số tiền"], ["1", "Hạng mục A", "1.000.000"]]\n'
        "    }\n"
        "  ]\n"
        "}\n"
    )

    # Bề rộng vùng in chuẩn A4 (21cm - 3cm lề trái - 2cm lề phải = 16cm)
    content_width_cm = 16.0

    with fitz.open(stream=pdf_bytes, filetype="pdf") as pdf_doc:
        total_pages = len(pdf_doc)
        for idx in range(total_pages):
            if progress_callback:
                progress_callback(
                    idx / total_pages,
                    f"Gemini AI đang đọc & giữ bố cục trang {idx + 1}/{total_pages}...",
                )

            img = render_pdf_page_to_image(pdf_doc, idx, dpi=dpi)
            img_bytes = _image_to_png_bytes(img)

            response = _generate_content_with_retry(
                client=client,
                model_name=model_name,
                contents=[
                    types.Part.from_bytes(data=img_bytes, mime_type="image/png"),
                    prompt,
                ],
                page_num=idx + 1,
                total_pages=total_pages,
                progress_callback=progress_callback,
                progress_ratio=idx / total_pages,
            )
            if idx < total_pages - 1:
                time.sleep(0.5)

            try:
                parsed = _parse_json_from_gemini(response.text or "")
                blocks = parsed.get("blocks", [])
            except Exception:
                # Fallback nếu phản hồi không đúng JSON
                blocks = [{"type": "paragraph", "text": (response.text or "").strip()}]

            for block in blocks:
                if not isinstance(block, dict):
                    continue
                btype = str(block.get("type", "paragraph")).lower()

                if btype == "columns":
                    left_items = block.get("left") or []
                    right_items = block.get("right") or []
                    ratio = block.get("col_widths_ratio") or [0.45, 0.55]
                    try:
                        r0, r1 = float(ratio[0]), float(ratio[1])
                        total_r = r0 + r1 if (r0 + r1) > 0 else 1.0
                        w_left = content_width_cm * (r0 / total_r)
                        w_right = content_width_cm * (r1 / total_r)
                    except Exception:
                        w_left, w_right = content_width_cm * 0.45, content_width_cm * 0.55

                    tbl = document.add_table(rows=1, cols=2)
                    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
                    tbl.autofit = False
                    _set_docx_table_borderless(tbl)

                    cell_left = tbl.cell(0, 0)
                    cell_right = tbl.cell(0, 1)
                    _set_cell_width_cm(cell_left, w_left)
                    _set_cell_width_cm(cell_right, w_right)

                    for c_cell, items in ((cell_left, left_items), (cell_right, right_items)):
                        valid_items = [
                            (it if isinstance(it, dict) else {"text": str(it)})
                            for it in items
                            if (isinstance(it, dict) and str(it.get("text", "")).strip())
                            or (not isinstance(it, dict) and str(it).strip())
                        ]
                        for i_idx, it in enumerate(valid_items):
                            _add_formatted_paragraph(
                                c_cell,
                                it,
                                default_size=12,
                                default_space_after=2,
                                first_para=c_cell.paragraphs[0] if i_idx == 0 else None,
                            )

                    # Chừa khoảng trống nhỏ sau khối 2 cột
                    spacer = document.add_paragraph()
                    spacer.paragraph_format.space_before = Pt(0)
                    spacer.paragraph_format.space_after = Pt(4)

                elif btype == "heading":
                    text = str(block.get("text", "")).strip()
                    if text:
                        _add_formatted_paragraph(
                            document,
                            {
                                "text": text,
                                "align": block.get("align", "center"),
                                "bold": True,
                                "italic": bool(block.get("italic", False)),
                                "size": block.get("size", 14),
                                "space_before": 8,
                                "space_after": 4,
                            },
                        )

                elif btype == "table":
                    rows = block.get("rows", [])
                    col_aligns = block.get("col_aligns") or []
                    bold_rows = set(int(r) for r in (block.get("bold_rows") or [0]) if isinstance(r, int))
                    if rows and isinstance(rows, list):
                        max_cols = max((len(r) for r in rows if isinstance(r, list)), default=0)
                        if max_cols > 0:
                            tbl = document.add_table(rows=len(rows), cols=max_cols)
                            tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
                            _set_docx_table_borders(tbl)
                            for r_idx, row_data in enumerate(rows):
                                if not isinstance(row_data, list):
                                    continue
                                is_bold_row = r_idx in bold_rows
                                for c_idx in range(max_cols):
                                    val = (
                                        str(row_data[c_idx])
                                        if c_idx < len(row_data) and row_data[c_idx] is not None
                                        else ""
                                    )
                                    cell = tbl.cell(r_idx, c_idx)
                                    c_align = "center" if r_idx == 0 else (
                                        col_aligns[c_idx] if c_idx < len(col_aligns) else "left"
                                    )
                                    _add_formatted_paragraph(
                                        cell,
                                        {
                                            "text": val,
                                            "align": c_align,
                                            "bold": is_bold_row,
                                            "size": 12,
                                            "space_before": 2,
                                            "space_after": 2,
                                        },
                                        first_para=cell.paragraphs[0],
                                    )
                            spacer = document.add_paragraph()
                            spacer.paragraph_format.space_after = Pt(4)

                else:
                    text = str(block.get("text", "")).strip()
                    if text:
                        _add_formatted_paragraph(
                            document,
                            block,
                            default_size=13,
                            default_space_after=5,
                        )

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
    extracted_sheets: list[dict[str, Any]] = []

    prompt = (
        "Hãy trích xuất TẤT CẢ các bảng biểu có trong ảnh trang tài liệu này, "
        "giữ nguyên chính xác tiêu đề báo cáo phía trên bảng, cấu trúc cột/dòng, gộp ô tiêu đề (nếu có), "
        "dòng in đậm (tiêu đề, dòng Tổng cộng), căn lề từng cột, đúng dấu tiếng Việt và đúng số liệu.\n"
        "Chỉ trả về DUY NHẤT một JSON hợp lệ (không giải thích thêm) theo đúng cấu trúc:\n"
        "{\n"
        '  "tables": [\n'
        "    {\n"
        '      "name": "Ten_bang_ngan_gon",\n'
        '      "title_lines": ["TIÊU ĐỀ BÁO CÁO (nếu có)", "Đơn vị tính: đồng"],\n'
        '      "header_row_count": 1,\n'
        '      "bold_rows": [0, 3],\n'
        '      "col_aligns": ["center", "left", "right"],\n'
        '      "merges": [{"start_row": 0, "start_col": 0, "end_row": 0, "end_col": 0}],\n'
        '      "rows": [\n'
        '        ["STT", "Nội dung", "Số tiền"],\n'
        '        ["1", "Hạng mục A", "100000"],\n'
        '        ["", "Tổng cộng", "100000"]\n'
        "      ]\n"
        "    }\n"
        "  ]\n"
        "}\n"
        "Lưu ý:\n"
        "- Nếu không có ô gộp trong bảng, để \"merges\": [].\n"
        "- Mọi hàng trong \"rows\" phải có CÙNG số cột (điền \"\" vào các ô bị gộp phủ qua).\n"
        "- Nếu trang này không có bảng biểu nào, hãy trả về {\"tables\": []}."
    )

    with fitz.open(stream=pdf_bytes, filetype="pdf") as pdf_doc:
        total_pages = len(pdf_doc)
        for idx in range(total_pages):
            if progress_callback:
                progress_callback(
                    idx / (total_pages + 1),
                    f"Gemini AI đang trích xuất bảng & định dạng trang {idx + 1}/{total_pages}...",
                )

            img = render_pdf_page_to_image(pdf_doc, idx, dpi=dpi)
            img_bytes = _image_to_png_bytes(img)

            response = _generate_content_with_retry(
                client=client,
                model_name=model_name,
                contents=[
                    types.Part.from_bytes(data=img_bytes, mime_type="image/png"),
                    prompt,
                ],
                page_num=idx + 1,
                total_pages=total_pages,
                progress_callback=progress_callback,
                progress_ratio=idx / total_pages,
            )
            if idx < total_pages - 1:
                time.sleep(0.5)

            try:
                parsed = _parse_json_from_gemini(response.text or "")
                tables = parsed.get("tables", [])
            except Exception:
                tables = []

            for tbl_idx, tbl in enumerate(tables, start=1):
                rows = tbl.get("rows", [])
                if rows and isinstance(rows, list):
                    tbl_name = tbl.get("name") or f"Trang_{idx + 1}_Bang_{tbl_idx}"
                    extracted_sheets.append(
                        {
                            "name": f"T{idx + 1}_{tbl_name}",
                            "title_lines": tbl.get("title_lines") or [],
                            "header_row_count": tbl.get("header_row_count", 1),
                            "bold_rows": tbl.get("bold_rows") or [],
                            "col_aligns": tbl.get("col_aligns") or [],
                            "merges": tbl.get("merges") or [],
                            "rows": rows,
                        }
                    )

    table_count = len(extracted_sheets)
    if table_count == 0:
        raise ValueError("Gemini AI không tìm thấy bảng dữ liệu nào trong file PDF scan này.")

    if combine_sheets:
        combined_rows: list[list[Any]] = []
        for idx, sheet_dict in enumerate(extracted_sheets):
            if idx > 0:
                combined_rows.append([])
            combined_rows.extend(sheet_dict["rows"])
        sheets_data: Any = [("Tong_hop_AI", combined_rows)]
    else:
        sheets_data = extracted_sheets

    if progress_callback:
        progress_callback(0.95, "Đang định dạng chuẩn file Excel (Times New Roman 12, kẻ khung, số liệu)...")

    xlsx_bytes = build_formatted_workbook(sheets_data)

    if progress_callback:
        progress_callback(1.0, f"Hoàn tất! Gemini AI đã trích xuất {table_count} bảng dữ liệu.")

    return xlsx_bytes, table_count
