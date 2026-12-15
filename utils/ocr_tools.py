"""Module OCR 100% OFFLINE cho PDF Scan (dạng ảnh) — Có tái tạo bố cục & bảng biểu bằng OpenCV.

Tuyệt đối không gửi dữ liệu ra internet hay gọi bất kỳ API bên ngoài nào.
Hỗ trợ 2 công cụ OCR chạy hoàn toàn cục bộ trên máy:
1. RapidOCR (rapidocr-onnxruntime): Cài gọn qua pip, chạy nhanh qua ONNX Runtime, không cần cài phần mềm ngoài.
2. Tesseract OCR (pytesseract): Hỗ trợ tiếng Việt có dấu (vie+eng) chuẩn xác khi máy đã cài Tesseract.

Kỹ thuật tái tạo bố cục Offline:
- Tiền xử lý ảnh bằng OpenCV (lọc nhiễu, nhị phân hóa Otsu) giúp OCR rõ dấu tiếng Việt.
- Tự động phát hiện bảng có đường kẻ bằng OpenCV (horizontal/vertical line morphology) -> cắt từng ô
  để OCR độc lập, loại bỏ ký tự rác '|' và dựng lại bảng thật trong Word (.docx) & Excel (.xlsx).
- Tự động phát hiện khối 2 cột song song (Quốc hiệu/Cơ quan, Nơi nhận/Chữ ký) -> dựng bảng 2 cột không viền.
- Tự động căn giữa tiêu đề, căn đều 2 bên & thụt đầu dòng cho đoạn văn bản hành chính.
"""

from __future__ import annotations

import io
import os
import platform
import re
import shutil
from typing import Any, Callable

try:
    import pymupdf as fitz
except ImportError:
    import fitz  # type: ignore

import cv2
import numpy as np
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

_RAPIDOCR_INSTANCE = None


# ---------------------------------------------------------------------------
# Kiểm tra & khởi tạo các công cụ OCR Offline
# ---------------------------------------------------------------------------
def check_rapidocr_status() -> dict[str, Any]:
    """Kiểm tra thư viện rapidocr-onnxruntime có sẵn sàng chạy offline hay không."""
    try:
        import rapidocr_onnxruntime  # noqa: F401
        return {"available": True}
    except ImportError:
        return {"available": False}


def _get_rapidocr_engine():
    """Khởi tạo và tái sử dụng RapidOCR engine trong bộ nhớ (100% offline)."""
    global _RAPIDOCR_INSTANCE
    if _RAPIDOCR_INSTANCE is None:
        try:
            from rapidocr_onnxruntime import RapidOCR
        except ImportError as exc:
            raise RuntimeError(
                "Chưa cài thư viện `rapidocr-onnxruntime`. "
                "Vui lòng chạy `pip install rapidocr-onnxruntime` trong môi trường ảo `.venv`."
            ) from exc
        _RAPIDOCR_INSTANCE = RapidOCR()
    return _RAPIDOCR_INSTANCE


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


def _resolve_tesseract_lang(requested_lang: str) -> str:
    """Kiểm tra Tesseract và chọn ngôn ngữ hợp lệ."""
    status = check_tesseract_status()
    if not status["available"]:
        raise RuntimeError(
            "Không tìm thấy phần mềm Tesseract OCR trên máy tính. "
            "Bạn có thể chuyển sang công cụ **RapidOCR (Offline - không cần cài phần mềm ngoài)**."
        )

    langs = status["languages"]
    if "vie" in requested_lang and langs and "vie" not in langs:
        raise RuntimeError(
            "Tesseract OCR đã được cài đặt nhưng chưa có gói ngôn ngữ tiếng Việt ('vie'). "
            "Vui lòng chuyển sang RapidOCR hoặc chọn ngôn ngữ 'eng'."
        )
    return requested_lang


# ---------------------------------------------------------------------------
# Render trang PDF & chuẩn bị tài liệu Word chuẩn văn phòng (NĐ 30/2020)
# ---------------------------------------------------------------------------
def render_pdf_page_to_image(doc: fitz.Document, page_index: int, dpi: int = 260) -> Image.Image:
    """Chuyển 1 trang PDF sang ảnh PIL bằng PyMuPDF (xử lý hoàn toàn trong RAM)."""
    page = doc.load_page(page_index)
    zoom = dpi / 72.0
    mat = fitz.Matrix(zoom, zoom)
    pix = page.get_pixmap(matrix=mat, alpha=False)
    return Image.frombytes("RGB", [pix.width, pix.height], pix.samples)


def _init_clean_docx() -> Document:
    """Khởi tạo tài liệu Word khổ A4 chuẩn hành chính (Times New Roman cỡ 12, lề chuẩn NĐ 30/2020)."""
    document = Document()
    for section in document.sections:
        section.page_width = Cm(21.0)
        section.page_height = Cm(29.7)
        section.top_margin = Cm(2.0)
        section.bottom_margin = Cm(2.0)
        section.left_margin = Cm(3.0)
        section.right_margin = Cm(2.0)

    normal_style = document.styles["Normal"]
    normal_style.font.name = "Times New Roman"
    normal_style.font.size = Pt(12)
    normal_style.font.color.rgb = RGBColor(0, 0, 0)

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


def _style_run(
    run,
    size_pt: float = 12,
    bold: bool = False,
    italic: bool = False,
) -> None:
    run.font.name = "Times New Roman"
    run.font.size = Pt(size_pt)
    run.font.color.rgb = RGBColor(0, 0, 0)
    run.bold = bold
    run.italic = italic
    rpr = run._r.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.insert(0, rfonts)
    rfonts.set(qn("w:ascii"), "Times New Roman")
    rfonts.set(qn("w:hAnsi"), "Times New Roman")
    rfonts.set(qn("w:cs"), "Times New Roman")


def _add_styled_paragraph(
    container,
    text: str,
    align=WD_ALIGN_PARAGRAPH.LEFT,
    size_pt: float = 12,
    bold: bool = False,
    italic: bool = False,
    first_line_indent: bool = False,
    space_before: float = 0,
    space_after: float = 4,
    first_para: Any = None,
) -> None:
    p = first_para if first_para is not None else container.add_paragraph()
    p.alignment = align
    pf = p.paragraph_format
    pf.space_before = Pt(space_before)
    pf.space_after = Pt(space_after)
    pf.line_spacing = 1.15
    if first_line_indent:
        pf.first_line_indent = Cm(1.27)
    run = p.add_run(text)
    _style_run(run, size_pt=size_pt, bold=bold, italic=italic)


def _set_docx_table_borders(table) -> None:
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
    cell.width = Cm(width_cm)
    tc_pr = cell._tc.get_or_add_tcPr()
    tc_w = tc_pr.find(qn("w:tcW"))
    if tc_w is None:
        tc_w = OxmlElement("w:tcW")
        tc_pr.append(tc_w)
    tc_w.set(qn("w:w"), str(int(round(width_cm * 567))))
    tc_w.set(qn("w:type"), "dxa")


# ---------------------------------------------------------------------------
# Tiền xử lý ảnh & Phát hiện bảng biểu có đường kẻ bằng OpenCV (100% Offline)
# ---------------------------------------------------------------------------
def _preprocess_pil_for_ocr(img: Image.Image) -> Image.Image:
    """Làm sắc nét ảnh scan (grayscale + lọc nhiễu + Otsu) giúp OCR chuẩn dấu tiếng Việt."""
    arr = np.array(img)
    if arr.ndim == 3:
        gray = cv2.cvtColor(arr, cv2.COLOR_RGB2GRAY)
    else:
        gray = arr

    # Lọc nhiễu nhẹ giữ nguyên nét chữ mảnh của dấu tiếng Việt
    blur = cv2.GaussianBlur(gray, (3, 3), 0)
    _, binary = cv2.threshold(blur, 0, 255, cv2.THRESH_BINARY + cv2.THRESH_OTSU)
    return Image.fromarray(binary)


def _merge_positions(positions: list[int], tolerance: int = 10) -> list[int]:
    """Gom các tọa độ đường kẻ gần nhau thành 1 tọa độ trung tâm duy nhất."""
    if not positions:
        return []
    positions = sorted(positions)
    groups: list[list[int]] = [[positions[0]]]
    for p in positions[1:]:
        if p - groups[-1][-1] <= tolerance:
            groups[-1].append(p)
        else:
            groups.append([p])
    return [int(round(sum(g) / len(g))) for g in groups]


def _detect_tables_opencv(img: Image.Image) -> list[dict[str, Any]]:
    """Phát hiện tự động các bảng có đường kẻ trên trang ảnh scan bằng OpenCV.

    Trả về danh sách các bảng (từ trên xuống dưới):
      {"bbox": (x1, y1, x2, y2), "x_lines": [...], "y_lines": [...]}
    """
    arr = np.array(img)
    gray = cv2.cvtColor(arr, cv2.COLOR_RGB2GRAY) if arr.ndim == 3 else arr
    h, w = gray.shape

    # Nhị phân hóa đảo màu (nét chữ & đường kẻ = trắng trên nền đen)
    inv = cv2.adaptiveThreshold(
        gray, 255, cv2.ADAPTIVE_THRESH_MEAN_C, cv2.THRESH_BINARY_INV, 15, 10
    )

    # Tách đường kẻ ngang và đường kẻ dọc
    horiz_len = max(40, w // 18)
    vert_len = max(35, h // 28)

    horiz_kernel = cv2.getStructuringElement(cv2.MORPH_RECT, (horiz_len, 1))
    vert_kernel = cv2.getStructuringElement(cv2.MORPH_RECT, (1, vert_len))

    horiz_mask = cv2.morphologyEx(inv, cv2.MORPH_OPEN, horiz_kernel, iterations=1)
    vert_mask = cv2.morphologyEx(inv, cv2.MORPH_OPEN, vert_kernel, iterations=1)

    # Làm dày nhẹ để nối các góc giao bị hở 1-2px do scan mờ
    dilate_k = cv2.getStructuringElement(cv2.MORPH_RECT, (5, 5))
    grid_mask = cv2.dilate(cv2.add(horiz_mask, vert_mask), dilate_k, iterations=1)

    contours, _ = cv2.findContours(grid_mask, cv2.RETR_EXTERNAL, cv2.CHAIN_APPROX_SIMPLE)

    tables: list[dict[str, Any]] = []
    min_table_w = int(w * 0.35)
    min_table_h = max(60, int(h * 0.04))

    for cnt in contours:
        tx, ty, tw, th = cv2.boundingRect(cnt)
        if tw < min_table_w or th < min_table_h:
            continue

        # Chiếu đường kẻ ngang và dọc bên trong vùng bảng để lấy tọa độ từng dòng & cột
        roi_h = horiz_mask[ty : ty + th, tx : tx + tw]
        roi_v = vert_mask[ty : ty + th, tx : tx + tw]

        row_proj = np.sum(roi_h > 0, axis=1)
        col_proj = np.sum(roi_v > 0, axis=0)

        # Một đường kẻ ngang hợp lệ phủ ít nhất 35% bề rộng bảng
        raw_ys = [int(y) + ty for y in np.where(row_proj >= tw * 0.35)[0]]
        # Một đường kẻ dọc hợp lệ phủ ít nhất 25% chiều cao bảng
        raw_xs = [int(x) + tx for x in np.where(col_proj >= th * 0.25)[0]]

        y_lines = _merge_positions(raw_ys, tolerance=max(8, int(h * 0.005)))
        x_lines = _merge_positions(raw_xs, tolerance=max(8, int(w * 0.005)))

        # Bổ sung biên trên/dưới/trái/phải của bảng nếu đường viền ngoài bị scan mờ
        if not y_lines or abs(y_lines[0] - ty) > 15:
            y_lines = [ty] + y_lines
        if abs(y_lines[-1] - (ty + th)) > 15:
            y_lines.append(ty + th)

        if not x_lines or abs(x_lines[0] - tx) > 15:
            x_lines = [tx] + x_lines
        if abs(x_lines[-1] - (tx + tw)) > 15:
            x_lines.append(tx + tw)

        # Phải có ít nhất 2 hàng và 2 cột thực sự
        if len(y_lines) >= 3 and len(x_lines) >= 3:
            tables.append(
                {
                    "bbox": (tx, ty, tx + tw, ty + th),
                    "x_lines": x_lines,
                    "y_lines": y_lines,
                }
            )

    tables.sort(key=lambda t: t["bbox"][1])
    return tables


def _clean_ocr_cell_text(text: str) -> str:
    """Làm sạch ký tự rác do đường kẻ bảng gây ra trong từng ô."""
    cleaned = text.replace("|", " ").replace("¦", " ")
    lines = [re.sub(r"\s+", " ", ln).strip() for ln in cleaned.splitlines() if ln.strip()]
    return " ".join(lines).strip()


def _ocr_single_cell(
    img: Image.Image,
    box: tuple[int, int, int, int],
    engine: str,
    lang: str,
) -> str:
    """Cắt 1 ô bảng (lùi vào trong để bỏ viền đen) và chạy OCR độc lập."""
    x1, y1, x2, y2 = box
    pad = 4
    cx1 = min(x1 + pad, x2 - 1)
    cy1 = min(y1 + pad, y2 - 1)
    cx2 = max(x2 - pad, cx1 + 1)
    cy2 = max(y2 - pad, cy1 + 1)

    if (cx2 - cx1) < 8 or (cy2 - cy1) < 8:
        return ""

    crop = img.crop((cx1, cy1, cx2, cy2))

    # Kiểm tra nhanh ô có hoàn toàn trắng (không có chữ) không để tăng tốc
    gray = np.array(crop.convert("L"))
    if np.mean(gray < 180) < 0.004:
        return ""

    # Phóng to nhẹ ô nhỏ để Tesseract đọc rõ dấu tiếng Việt và chữ số
    if crop.height < 48:
        scale = 2
        crop = crop.resize((crop.width * scale, crop.height * scale), Image.Resampling.BICUBIC)

    # Thêm lề trắng xung quanh ô (Tesseract nhận diện chính xác hơn nhiều khi có lề trắng)
    bordered = Image.new("RGB", (crop.width + 20, crop.height + 20), (255, 255, 255))
    bordered.paste(crop, (10, 10))

    if engine == "tesseract":
        prep = _preprocess_pil_for_ocr(bordered)
        txt = pytesseract.image_to_string(prep, lang=lang, config="--psm 6")
        return _clean_ocr_cell_text(txt)

    words = _extract_words_rapidocr(bordered)
    return _clean_ocr_cell_text(" ".join(_words_to_lines_text(words)))


def _ocr_table_cells_offline(
    img: Image.Image,
    table_info: dict[str, Any],
    engine: str,
    lang: str = "vie+eng",
) -> list[list[str]]:
    """OCR từng ô trong bảng đã phát hiện bởi OpenCV."""
    x_lines = table_info["x_lines"]
    y_lines = table_info["y_lines"]

    rows: list[list[str]] = []
    for r in range(len(y_lines) - 1):
        y1, y2 = y_lines[r], y_lines[r + 1]
        if (y2 - y1) < 12:
            continue
        row_cells: list[str] = []
        for c in range(len(x_lines) - 1):
            x1, x2 = x_lines[c], x_lines[c + 1]
            if (x2 - x1) < 12:
                continue
            cell_text = _ocr_single_cell(img, (x1, y1, x2, y2), engine=engine, lang=lang)
            row_cells.append(cell_text)
        if any(val != "" for val in row_cells):
            rows.append(row_cells)
    return rows


# ---------------------------------------------------------------------------
# Trích xuất từ kèm tọa độ (RapidOCR & Tesseract) + Tái tạo bố cục Word
# ---------------------------------------------------------------------------
def _extract_words_rapidocr(img: Image.Image) -> list[dict[str, Any]]:
    """Chạy RapidOCR trên ảnh PIL và trả về danh sách khối chữ kèm tọa độ."""
    engine = _get_rapidocr_engine()
    img_np = np.array(img)
    result, _ = engine(img_np)

    words: list[dict[str, Any]] = []
    if not result:
        return words

    for item in result:
        if not item or len(item) < 2:
            continue
        box, txt = item[0], str(item[1] or "").strip()
        if not txt or not box:
            continue
        xs = [float(pt[0]) for pt in box]
        ys = [float(pt[1]) for pt in box]
        left = int(min(xs))
        right = int(max(xs))
        top = int(min(ys))
        bottom = int(max(ys))
        height = max(bottom - top, 10)
        words.append(
            {
                "text": txt,
                "left": left,
                "right": right,
                "top": top,
                "height": height,
                "y_center": top + height / 2.0,
            }
        )
    return words


def _extract_words_tesseract(img: Image.Image, lang: str) -> list[dict[str, Any]]:
    """Chạy pytesseract.image_to_data trên ảnh PIL đã tiền xử lý và trả về danh sách từ kèm tọa độ."""
    prep = _preprocess_pil_for_ocr(img)
    data = pytesseract.image_to_data(
        prep, lang=lang, config="--psm 6", output_type=pytesseract.Output.DICT
    )
    words: list[dict[str, Any]] = []
    n = len(data["text"])

    for i in range(n):
        txt = (data["text"][i] or "").strip()
        if not txt or txt in ("|", "¦"):
            continue
        conf = int(data["conf"][i]) if str(data["conf"][i]).lstrip("-").isdigit() else 0
        if conf < 20 and len(txt) == 1 and not txt.isalnum():
            continue
        left = int(data["left"][i])
        top = int(data["top"][i])
        width = int(data["width"][i])
        height = max(int(data["height"][i]), 10)
        words.append(
            {
                "text": txt,
                "left": left,
                "right": left + width,
                "top": top,
                "height": height,
                "y_center": top + height / 2.0,
            }
        )
    return words


def _group_words_into_lines(words: list[dict[str, Any]]) -> list[list[dict[str, Any]]]:
    """Gom các từ cùng dòng theo tọa độ y_center."""
    if not words:
        return []
    words_sorted = sorted(words, key=lambda w: (w["y_center"], w["left"]))
    median_height = sorted(w["height"] for w in words_sorted)[len(words_sorted) // 2]
    row_tol = max(10.0, median_height * 0.65)

    lines: list[list[dict[str, Any]]] = []
    for w in words_sorted:
        if not lines:
            lines.append([w])
            continue
        last_y = sum(item["y_center"] for item in lines[-1]) / len(lines[-1])
        if abs(w["y_center"] - last_y) <= row_tol:
            lines[-1].append(w)
        else:
            lines.append([w])

    for line in lines:
        line.sort(key=lambda w: w["left"])
    return lines


def _words_to_lines_text(words: list[dict[str, Any]]) -> list[str]:
    lines = _group_words_into_lines(words)
    return [" ".join(w["text"] for w in line).strip() for line in lines if line]


def _words_to_grid(words: list[dict[str, Any]]) -> list[list[str]]:
    """Tái tạo cấu trúc bảng (dòng & cột) từ tọa độ bounding-box OCR (fallback khi bảng không kẻ viền)."""
    lines = _group_words_into_lines(words)
    if not lines:
        return []

    median_height = sorted(w["height"] for ln in lines for w in ln)[
        sum(len(ln) for ln in lines) // 2
    ]
    col_gap_threshold = max(24.0, median_height * 1.5)
    line_segments: list[list[tuple[int, str]]] = []

    for line in lines:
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

    all_x = sorted(seg[0] for segs in line_segments for seg in segs)
    col_anchors: list[float] = []
    x_tol = max(35.0, median_height * 2.2)

    for x in all_x:
        if not col_anchors or abs(x - col_anchors[-1]) > x_tol:
            col_anchors.append(float(x))
        else:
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


def _split_line_into_two_columns(
    line: list[dict[str, Any]], page_width_px: int
) -> tuple[str, str] | None:
    """Kiểm tra 1 dòng có phải là bố cục 2 cột trái-phải (Quốc hiệu/Cơ quan, Nơi nhận/Chữ ký) không."""
    if len(line) < 2:
        return None

    min_gap = max(70, int(page_width_px * 0.11))
    best_gap = 0
    split_idx = -1

    for i in range(len(line) - 1):
        gap = line[i + 1]["left"] - line[i]["right"]
        if gap > best_gap:
            best_gap = gap
            split_idx = i + 1

    if best_gap >= min_gap and split_idx > 0:
        left_part = line[:split_idx]
        right_part = line[split_idx:]
        # Cột trái nằm nửa trái, cột phải nằm nửa phải
        if left_part[0]["left"] < page_width_px * 0.48 and right_part[0]["left"] > page_width_px * 0.38:
            left_text = " ".join(w["text"] for w in left_part).strip()
            right_text = " ".join(w["text"] for w in right_part).strip()
            if left_text and right_text:
                return left_text, right_text
    return None


def _is_centered_line(line: list[dict[str, Any]], page_width_px: int) -> bool:
    """Kiểm tra dòng văn bản có được căn giữa trang hay không (VD: GIẤY ĐỀ NGHỊ, THÔNG BÁO)."""
    left = line[0]["left"]
    right = line[-1]["right"]
    line_width = right - left
    if line_width > page_width_px * 0.78:
        return False
    center = (left + right) / 2.0
    return abs(center - (page_width_px / 2.0)) <= page_width_px * 0.08 and left > page_width_px * 0.14


def _is_mostly_uppercase(text: str) -> bool:
    letters = [ch for ch in text if ch.isalpha()]
    if len(letters) < 3:
        return False
    upper_count = sum(1 for ch in letters if ch.isupper())
    return (upper_count / len(letters)) >= 0.75


def _render_two_col_block_to_docx(
    document: Document,
    left_lines: list[str],
    right_lines: list[str],
) -> None:
    """Dựng khối 2 cột không viền chuẩn hành chính (tổng rộng 16cm trên khổ A4)."""
    tbl = document.add_table(rows=1, cols=2)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    _set_docx_table_borderless(tbl)

    cell_l = tbl.cell(0, 0)
    cell_r = tbl.cell(0, 1)
    _set_cell_width_cm(cell_l, 7.2)
    _set_cell_width_cm(cell_r, 8.8)

    # Xác định cột trái là "Nơi nhận" (căn trái) hay "Tên cơ quan" (căn giữa)
    is_noi_nhan = any("nơi nhận" in ln.lower() for ln in left_lines)
    left_align = WD_ALIGN_PARAGRAPH.LEFT if is_noi_nhan else WD_ALIGN_PARAGRAPH.CENTER

    for c_cell, lines_list, align_mode in (
        (cell_l, left_lines, left_align),
        (cell_r, right_lines, WD_ALIGN_PARAGRAPH.CENTER),
    ):
        for i, txt in enumerate(lines_list):
            low = txt.lower()
            is_date_line = ("ngày" in low and "tháng" in low and "năm" in low)
            is_bold = _is_mostly_uppercase(txt) or ("độc lập" in low) or ("nơi nhận" in low)
            _add_styled_paragraph(
                c_cell,
                txt,
                align=align_mode,
                size_pt=11.5 if is_noi_nhan else 12,
                bold=is_bold and not is_date_line,
                italic=is_date_line,
                space_before=0,
                space_after=2,
                first_para=c_cell.paragraphs[0] if i == 0 else None,
            )

    spacer = document.add_paragraph()
    spacer.paragraph_format.space_before = Pt(0)
    spacer.paragraph_format.space_after = Pt(4)


def _render_region_layout_to_docx(
    document: Document,
    region_img: Image.Image,
    page_width_px: int,
    engine: str,
    lang: str,
) -> None:
    """OCR 1 vùng văn bản (không chứa bảng kẻ) và giữ đúng bố cục 2 cột / căn giữa / thụt đầu dòng."""
    if region_img.height < 18 or region_img.width < 18:
        return

    words = (
        _extract_words_tesseract(region_img, lang=lang)
        if engine == "tesseract"
        else _extract_words_rapidocr(region_img)
    )
    lines = _group_words_into_lines(words)
    if not lines:
        return

    # Ước lượng lề trái phổ biến của văn bản trên trang
    single_lefts = [ln[0]["left"] for ln in lines if ln[0]["left"] < page_width_px * 0.35]
    base_left_margin = min(single_lefts) if single_lefts else int(page_width_px * 0.1)
    median_h = sorted(w["height"] for ln in lines for w in ln)[
        sum(len(ln) for ln in lines) // 2
    ]

    # Duyệt từng dòng, gom nhóm khối 2 cột hoặc gom đoạn văn liên tục
    i = 0
    while i < len(lines):
        two_col = _split_line_into_two_columns(lines[i], page_width_px)
        if two_col:
            left_col_lines = [two_col[0]]
            right_col_lines = [two_col[1]]
            i += 1
            while i < len(lines):
                nxt = _split_line_into_two_columns(lines[i], page_width_px)
                if nxt:
                    left_col_lines.append(nxt[0])
                    right_col_lines.append(nxt[1])
                    i += 1
                    continue
                # Nếu dòng tiếp theo chỉ nằm trọn ở cột phải (VD: "Độc lập - Tự do..." hoặc ngày tháng)
                if lines[i][0]["left"] > page_width_px * 0.45 and (
                    lines[i][0]["top"] - lines[i - 1][0]["top"] < median_h * 3.0
                ):
                    right_col_lines.append(" ".join(w["text"] for w in lines[i]).strip())
                    i += 1
                    continue
                # Nếu dòng tiếp theo chỉ nằm trọn ở cột trái (VD: "Số: 353/..." hoặc dòng dưới Nơi nhận)
                if lines[i][-1]["right"] < page_width_px * 0.48 and (
                    lines[i][0]["top"] - lines[i - 1][0]["top"] < median_h * 3.0
                ):
                    left_col_lines.append(" ".join(w["text"] for w in lines[i]).strip())
                    i += 1
                    continue
                break
            _render_two_col_block_to_docx(document, left_col_lines, right_col_lines)
            continue

        line = lines[i]
        text = " ".join(w["text"] for w in line).strip()
        if not text:
            i += 1
            continue

        # Dòng căn giữa (tiêu đề văn bản, trích yếu...)
        if _is_centered_line(line, page_width_px):
            is_upper = _is_mostly_uppercase(text)
            _add_styled_paragraph(
                document,
                text,
                align=WD_ALIGN_PARAGRAPH.CENTER,
                size_pt=13.5 if is_upper else 12.5,
                bold=True,
                space_before=6 if is_upper else 2,
                space_after=4,
            )
            i += 1
            continue

        # Đoạn văn thường: gom các dòng nối tiếp thuộc cùng 1 đoạn
        is_indented = (line[0]["left"] - base_left_margin) > max(22, int(median_h * 1.1))
        para_parts = [text]
        prev_line = line
        i += 1

        while i < len(lines):
            cur = lines[i]
            if _split_line_into_two_columns(cur, page_width_px) or _is_centered_line(cur, page_width_px):
                break
            v_gap = cur[0]["top"] - (prev_line[0]["top"] + prev_line[0]["height"])
            cur_indented = (cur[0]["left"] - base_left_margin) > max(22, int(median_h * 1.1))
            cur_text = " ".join(w["text"] for w in cur).strip()
            starts_new_bullet = cur_text.startswith(("-", "+", "•", "–"))

            # Tách đoạn mới nếu có khoảng cách dọc lớn, thụt đầu dòng mới, hoặc gạch đầu dòng mới
            if v_gap > median_h * 1.15 or cur_indented or starts_new_bullet:
                break
            # Nếu dòng trước quá ngắn (< 65% bề rộng) thường là kết thúc đoạn
            if prev_line[-1]["right"] < page_width_px * 0.65:
                break

            para_parts.append(cur_text)
            prev_line = cur
            i += 1

        full_para = " ".join(para_parts)
        _add_styled_paragraph(
            document,
            full_para,
            align=WD_ALIGN_PARAGRAPH.JUSTIFY if len(para_parts) > 1 else WD_ALIGN_PARAGRAPH.LEFT,
            size_pt=12,
            bold=False,
            first_line_indent=is_indented,
            space_after=4,
        )


def _render_detected_table_to_docx(document: Document, rows: list[list[str]]) -> None:
    """Dựng bảng dữ liệu thật có kẻ viền chuẩn vào file Word (.docx)."""
    if not rows:
        return
    max_cols = max(len(r) for r in rows)
    if max_cols == 0:
        return

    tbl = document.add_table(rows=len(rows), cols=max_cols)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    _set_docx_table_borders(tbl)

    for r_idx, row_data in enumerate(rows):
        is_header = r_idx == 0
        row_joined = " ".join(row_data).lower()
        is_total = any(kw in row_joined for kw in ("tổng cộng", "tổng số", "cộng:"))
        for c_idx in range(max_cols):
            val = row_data[c_idx] if c_idx < len(row_data) else ""
            cell = tbl.cell(r_idx, c_idx)
            # Căn phải ô chứa số liệu, căn giữa tiêu đề & cột STT
            is_num_like = bool(re.fullmatch(r"[\d.,\-%\s]+", val.strip())) and any(
                ch.isdigit() for ch in val
            )
            if is_header or (c_idx == 0 and len(val.strip()) <= 4):
                c_align = WD_ALIGN_PARAGRAPH.CENTER
            elif is_num_like:
                c_align = WD_ALIGN_PARAGRAPH.RIGHT
            else:
                c_align = WD_ALIGN_PARAGRAPH.LEFT

            _add_styled_paragraph(
                cell,
                val,
                align=c_align,
                size_pt=11.5,
                bold=(is_header or is_total),
                space_before=2,
                space_after=2,
                first_para=cell.paragraphs[0],
            )

    spacer = document.add_paragraph()
    spacer.paragraph_format.space_before = Pt(0)
    spacer.paragraph_format.space_after = Pt(4)


def _ocr_page_to_docx_structured(
    document: Document,
    img: Image.Image,
    engine: str,
    lang: str,
) -> None:
    """Phân tách 1 trang ảnh scan thành các vùng văn bản & bảng biểu rồi dựng vào Word giữ đúng bố cục."""
    tables = _detect_tables_opencv(img)
    page_w, page_h = img.width, img.height

    if not tables:
        _render_region_layout_to_docx(document, img, page_w, engine=engine, lang=lang)
        return

    cursor_y = 0
    for tbl_info in tables:
        _, ty1, _, ty2 = tbl_info["bbox"]

        # Vùng văn bản phía trên bảng
        if ty1 - cursor_y > 18:
            top_crop = img.crop((0, cursor_y, page_w, ty1))
            _render_region_layout_to_docx(document, top_crop, page_w, engine=engine, lang=lang)

        # Vùng bảng -> OCR từng ô và dựng bảng Word thật
        table_rows = _ocr_table_cells_offline(img, tbl_info, engine=engine, lang=lang)
        _render_detected_table_to_docx(document, table_rows)
        cursor_y = min(ty2 + 2, page_h)

    # Vùng văn bản phía dưới bảng cuối cùng
    if page_h - cursor_y > 18:
        bottom_crop = img.crop((0, cursor_y, page_w, page_h))
        _render_region_layout_to_docx(document, bottom_crop, page_w, engine=engine, lang=lang)


# ---------------------------------------------------------------------------
# Hàm OCR tiện ích cho ảnh đơn (dùng cho module làm sạch dữ liệu)
# ---------------------------------------------------------------------------
def ocr_image_to_text_offline(
    img: Image.Image,
    engine: str = "auto",
    lang: str = "vie+eng",
) -> str:
    """Nhận diện văn bản từ 1 ảnh PIL hoàn toàn offline."""
    chosen = engine
    if chosen == "auto":
        tess = check_tesseract_status()
        chosen = "tesseract" if (tess["available"] and tess["has_vie"]) else "rapidocr"

    if chosen == "tesseract":
        active_lang = _resolve_tesseract_lang(lang)
        prep = _preprocess_pil_for_ocr(img)
        return pytesseract.image_to_string(prep, lang=active_lang, config="--psm 6").strip()

    words = _extract_words_rapidocr(img)
    return "\n".join(_words_to_lines_text(words))


# ---------------------------------------------------------------------------
# 1. PDF Scan -> Word (.docx) hoàn toàn Offline (giữ bố cục & bảng)
# ---------------------------------------------------------------------------
def ocr_pdf_to_docx_rapidocr(
    pdf_bytes: bytes,
    dpi: int = 240,
    progress_callback: ProgressCallback | None = None,
) -> bytes:
    """OCR PDF scan sang Word (.docx) 100% offline bằng RapidOCR + tái tạo bảng & bố cục OpenCV."""
    is_valid, _, err = validate_pdf_bytes(pdf_bytes)
    if not is_valid:
        raise ValueError(err)

    _get_rapidocr_engine()
    document = _init_clean_docx()

    with fitz.open(stream=pdf_bytes, filetype="pdf") as pdf_doc:
        total_pages = len(pdf_doc)
        for idx in range(total_pages):
            if progress_callback:
                progress_callback(
                    idx / total_pages,
                    f"RapidOCR (Offline) đang phân tích bố cục & bảng trang {idx + 1}/{total_pages}...",
                )
            img = render_pdf_page_to_image(pdf_doc, idx, dpi=dpi)
            _ocr_page_to_docx_structured(document, img, engine="rapidocr", lang="vie+eng")

            if idx < total_pages - 1:
                document.add_page_break()

    if progress_callback:
        progress_callback(1.0, "Hoàn tất OCR sang Word (100% Offline)!")

    out = io.BytesIO()
    document.save(out)
    return out.getvalue()


def ocr_pdf_to_docx_tesseract(
    pdf_bytes: bytes,
    lang: str = "vie+eng",
    dpi: int = 260,
    progress_callback: ProgressCallback | None = None,
) -> bytes:
    """OCR PDF scan sang Word (.docx) 100% offline bằng Tesseract + tái tạo bảng & bố cục OpenCV."""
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
                    f"Tesseract OCR (Offline) đang phân tích bố cục & bảng trang {idx + 1}/{total_pages}...",
                )
            img = render_pdf_page_to_image(pdf_doc, idx, dpi=dpi)
            _ocr_page_to_docx_structured(document, img, engine="tesseract", lang=active_lang)

            if idx < total_pages - 1:
                document.add_page_break()

    if progress_callback:
        progress_callback(1.0, "Hoàn tất OCR sang Word (100% Offline)!")

    out = io.BytesIO()
    document.save(out)
    return out.getvalue()


# ---------------------------------------------------------------------------
# 2. PDF Scan -> Excel (.xlsx) hoàn toàn Offline (ưu tiên phát hiện bảng OpenCV)
# ---------------------------------------------------------------------------
def _ocr_page_tables_for_excel(
    img: Image.Image,
    page_num: int,
    engine: str,
    lang: str = "vie+eng",
) -> list[tuple[str, list[list[str]]]]:
    """Trích xuất bảng từ 1 trang PDF scan: ưu tiên OpenCV cell-by-cell, fallback tọa độ."""
    detected = _detect_tables_opencv(img)
    results: list[tuple[str, list[list[str]]]] = []

    if detected:
        for t_idx, tbl_info in enumerate(detected, start=1):
            rows = _ocr_table_cells_offline(img, tbl_info, engine=engine, lang=lang)
            if rows:
                label = (
                    f"Trang_{page_num}"
                    if len(detected) == 1
                    else f"Trang_{page_num}_Bang_{t_idx}"
                )
                results.append((label, rows))
        if results:
            return results

    # Fallback nếu bảng không có đường kẻ viền
    words = (
        _extract_words_tesseract(img, lang=lang)
        if engine == "tesseract"
        else _extract_words_rapidocr(img)
    )
    grid = _words_to_grid(words)
    if grid:
        results.append((f"Trang_{page_num}", grid))
    return results


def ocr_pdf_to_excel_rapidocr(
    pdf_bytes: bytes,
    dpi: int = 240,
    combine_sheets: bool = False,
    progress_callback: ProgressCallback | None = None,
) -> tuple[bytes, int]:
    """OCR PDF scan sang bảng Excel (.xlsx) 100% offline bằng RapidOCR + OpenCV."""
    is_valid, _, err = validate_pdf_bytes(pdf_bytes)
    if not is_valid:
        raise ValueError(err)

    _get_rapidocr_engine()
    sheets_data: list[tuple[str, list[list[str]]]] = []

    with fitz.open(stream=pdf_bytes, filetype="pdf") as pdf_doc:
        total_pages = len(pdf_doc)
        for idx in range(total_pages):
            if progress_callback:
                progress_callback(
                    idx / (total_pages + 1),
                    f"RapidOCR (Offline) đang quét bảng trang {idx + 1}/{total_pages}...",
                )
            img = render_pdf_page_to_image(pdf_doc, idx, dpi=dpi)
            sheets_data.extend(
                _ocr_page_tables_for_excel(img, page_num=idx + 1, engine="rapidocr")
            )

    if not sheets_data:
        raise ValueError(
            "RapidOCR không nhận diện được nội dung văn bản/bảng biểu nào từ file PDF scan này."
        )

    table_count = len(sheets_data)
    if combine_sheets:
        combined_rows: list[list[str]] = []
        for idx, (_, rows) in enumerate(sheets_data):
            if idx > 0:
                combined_rows.append([])
            combined_rows.extend(rows)
        sheets_data = [("Tong_hop_OCR", combined_rows)]

    if progress_callback:
        progress_callback(0.95, "Đang định dạng chuẩn file Excel (Times New Roman 12, kẻ khung, số liệu)...")

    xlsx_bytes = build_formatted_workbook(sheets_data)

    if progress_callback:
        progress_callback(1.0, f"Hoàn tất! Đã trích xuất {table_count} bảng (100% Offline).")

    return xlsx_bytes, table_count


def ocr_pdf_to_excel_tesseract(
    pdf_bytes: bytes,
    lang: str = "vie+eng",
    dpi: int = 260,
    combine_sheets: bool = False,
    progress_callback: ProgressCallback | None = None,
) -> tuple[bytes, int]:
    """OCR PDF scan sang bảng Excel (.xlsx) 100% offline bằng Tesseract + OpenCV."""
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
                    f"Tesseract OCR (Offline) đang quét bảng trang {idx + 1}/{total_pages}...",
                )
            img = render_pdf_page_to_image(pdf_doc, idx, dpi=dpi)
            sheets_data.extend(
                _ocr_page_tables_for_excel(
                    img, page_num=idx + 1, engine="tesseract", lang=active_lang
                )
            )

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
        progress_callback(1.0, f"Hoàn tất! Đã trích xuất {table_count} bảng (100% Offline).")

    return xlsx_bytes, table_count
