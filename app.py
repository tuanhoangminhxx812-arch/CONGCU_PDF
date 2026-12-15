"""Công cụ Xử lý PDF & Văn bản — Phiên bản 100% OFFLINE.

Tuyệt đối không gửi dữ liệu ra internet hay gọi bất kỳ API bên ngoài nào.
Mọi thao tác xử lý PDF, OCR, làm sạch dữ liệu và khôi phục tên thật đều chạy cục bộ trên máy tính.
"""

from __future__ import annotations

import pathlib

import streamlit as st

from utils.anonymizer import (
    CATEGORY_LABELS,
    export_restored_docx,
    load_mapping_from_bytes,
    process_files_for_ai_offline,
    restore_text_with_mapping,
)
from utils.ocr_tools import (
    check_rapidocr_status,
    check_tesseract_status,
    ocr_pdf_to_docx_rapidocr,
    ocr_pdf_to_docx_tesseract,
    ocr_pdf_to_excel_rapidocr,
    ocr_pdf_to_excel_tesseract,
)
from utils.office_converter import (
    check_office_converter_status,
    convert_office_to_pdf,
)
from utils.pdf_tools import (
    convert_native_pdf_to_docx,
    extract_tables_from_native_pdf,
    merge_pdfs,
    split_pdf_all_pages_zip,
    split_pdf_by_ranges,
    validate_pdf_bytes,
)

# ---------------------------------------------------------------------------
# Cấu hình trang & giao diện tối giản (Clean & Minimalist)
# ---------------------------------------------------------------------------
st.set_page_config(
    page_title="Công cụ Xử lý PDF & Văn bản (100% Offline)",
    page_icon="🔒",
    layout="wide",
    initial_sidebar_state="expanded",
)

CUSTOM_CSS = """
<style>
    .block-container {
        padding-top: 1.5rem;
        padding-bottom: 3rem;
        max-width: 1020px;
    }

    /* Thanh cảnh báo chế độ 100% Offline màu xanh nổi bật trên đầu trang */
    .offline-banner {
        display: flex;
        align-items: center;
        gap: 0.6rem;
        padding: 0.7rem 1.1rem;
        border-radius: 10px;
        background: #ECFDF5;
        border: 1px solid #6EE7B7;
        color: #065F46;
        font-weight: 600;
        font-size: 0.95rem;
        margin-bottom: 1.1rem;
    }

    /* Thẻ tiêu đề chức năng */
    .feature-header {
        padding: 1.1rem 1.4rem;
        border-radius: 12px;
        background: #F8FAFC;
        border: 1px solid #E2E8F0;
        margin-bottom: 1.25rem;
    }
    .feature-header h2 {
        margin: 0 0 0.25rem 0;
        font-size: 1.45rem;
        color: #0F172A;
    }
    .feature-header p {
        margin: 0;
        color: #475569;
        font-size: 0.95rem;
    }

    /* Nhãn tiêu chuẩn định dạng */
    .badge-info {
        display: inline-block;
        padding: 0.25rem 0.65rem;
        border-radius: 999px;
        background: #EFF6FF;
        color: #1D4ED8;
        font-size: 0.82rem;
        font-weight: 500;
        border: 1px solid #BFDBFE;
        margin-bottom: 0.75rem;
    }

    /* Hộp phân biệt File 1 (sạch) và File 2 (bí mật tại máy) */
    .export-card-safe {
        padding: 1rem 1.15rem;
        border-radius: 10px;
        background: #F0FDF4;
        border: 1px solid #86EFAC;
        margin-bottom: 0.75rem;
    }
    .export-card-secret {
        padding: 1rem 1.15rem;
        border-radius: 10px;
        background: #FEF2F2;
        border: 1px solid #FCA5A5;
        margin-bottom: 0.75rem;
    }

    /* Nút bấm gọn gàng */
    div.stButton > button[kind="primary"] {
        border-radius: 8px;
        font-weight: 600;
        padding: 0.55rem 1.2rem;
    }
    div.stDownloadButton > button {
        border-radius: 8px;
        font-weight: 600;
        background-color: #16A34A;
        color: #FFFFFF;
        border: none;
    }
    div.stDownloadButton > button:hover {
        background-color: #15803D;
        color: #FFFFFF;
    }
</style>
"""
st.markdown(CUSTOM_CSS, unsafe_allow_html=True)

# Hiển thị banner bảo mật màu xanh ở đầu mọi trang
st.markdown(
    '<div class="offline-banner">🔒 Chế độ 100% Offline - Dữ liệu chỉ xử lý trên máy tính của bạn</div>',
    unsafe_allow_html=True,
)


def format_file_size(num_bytes: int) -> str:
    """Hiển thị dung lượng file dễ đọc (KB / MB)."""
    if num_bytes < 1024:
        return f"{num_bytes} B"
    if num_bytes < 1024 * 1024:
        return f"{num_bytes / 1024:.1f} KB"
    return f"{num_bytes / (1024 * 1024):.2f} MB"


def render_header(title: str, subtitle: str) -> None:
    """Hiển thị phần đầu trang gọn gàng cho từng chức năng."""
    st.markdown(
        f"""
        <div class="feature-header">
            <h2>{title}</h2>
            <p>{subtitle}</p>
        </div>
        """,
        unsafe_allow_html=True,
    )


# ---------------------------------------------------------------------------
# Thanh điều hướng bên trái (Sidebar)
# ---------------------------------------------------------------------------
MENU_ITEMS = [
    "📎 Gộp file PDF",
    "✂️ Tách file PDF",
    "📝 PDF sang Word (.docx)",
    "📊 PDF sang Excel (.xlsx)",
    "📑 Word & Excel sang PDF",
    "🛡️ Làm sạch & Khử nhận dạng cho AI",
]

with st.sidebar:
    st.title("🔒 Xử lý PDF & Văn bản")
    st.caption("Phiên bản 100% Offline • Không kết nối API ngoài • Bảo mật dữ liệu nội bộ.")

    selected_menu = st.radio(
        "Chọn chức năng",
        MENU_ITEMS,
        label_visibility="collapsed",
    )

    st.divider()
    with st.expander("ℹ️ Trạng thái công cụ Offline", expanded=True):
        rapid_status = check_rapidocr_status()
        tess_status = check_tesseract_status()
        office_status = check_office_converter_status()

        if rapid_status["available"]:
            st.markdown("- **RapidOCR (ONNX Offline):** ✅ Sẵn sàng")
        else:
            st.markdown("- **RapidOCR (ONNX Offline):** ⚠️ Chưa cài")

        if tess_status["available"]:
            vie_txt = "có tiếng Việt" if tess_status["has_vie"] else "chỉ có tiếng Anh"
            st.markdown(f"- **Tesseract OCR Offline:** ✅ Sẵn sàng ({vie_txt})")
        else:
            st.markdown("- **Tesseract OCR Offline:** ➖ Chưa cài (tùy chọn)")

        if office_status["libreoffice_available"]:
            st.markdown("- **LibreOffice:** ✅ Sẵn sàng")
        elif office_status["docx2pdf_fallback"]:
            st.markdown("- **Chuyển Office:** ⚠️ Dự phòng MS Word (`docx2pdf`)")
        else:
            st.markdown("- **LibreOffice:** ⚠️ Chưa cài trên máy")

        st.caption("Toàn bộ file chỉ được xử lý tạm trong RAM/ổ đĩa cục bộ, tuyệt đối không gửi ra internet.")


# ---------------------------------------------------------------------------
# 1. CHỨC NĂNG GỘP FILE PDF (MERGE PDF)
# ---------------------------------------------------------------------------
def render_merge_pdf() -> None:
    render_header(
        "📎 Gộp nhiều file PDF thành một",
        "Tải lên nhiều file PDF, sắp xếp lại đúng thứ tự mong muốn rồi nhấn gộp.",
    )

    uploaded_files = st.file_uploader(
        "Chọn các file PDF cần gộp (có thể chọn nhiều file cùng lúc)",
        type=["pdf"],
        accept_multiple_files=True,
        key="merge_uploader",
    )

    if not uploaded_files:
        st.info("Hãy kéo thả hoặc chọn ít nhất **2 file PDF** để bắt đầu.")
        st.session_state.pop("merge_order", None)
        return

    file_map = {}
    valid_keys = []
    invalid_messages = []

    for f in uploaded_files:
        file_id = f"{f.name}__{f.size}"
        data = f.getvalue()
        is_valid, page_count, err = validate_pdf_bytes(data)
        if not is_valid:
            invalid_messages.append(f"**{f.name}**: {err}")
        else:
            file_map[file_id] = {
                "name": f.name,
                "size": f.size,
                "pages": page_count,
                "bytes": data,
            }
            valid_keys.append(file_id)

    for msg in invalid_messages:
        st.error(f"Không thể đọc file {msg}")

    if not valid_keys:
        return

    current_order = st.session_state.get("merge_order", [])
    synced_order = [k for k in current_order if k in file_map]
    for k in valid_keys:
        if k not in synced_order:
            synced_order.append(k)
    st.session_state["merge_order"] = synced_order

    col_title, col_az, col_rev = st.columns([5, 1.5, 1.5])
    with col_title:
        total_pages = sum(file_map[k]["pages"] for k in synced_order)
        st.markdown(
            f"**Danh sách sắp xếp ({len(synced_order)} file • Tổng cộng {total_pages} trang):**"
        )
    with col_az:
        if st.button("Sắp xếp A → Z", use_container_width=True):
            st.session_state["merge_order"] = sorted(
                synced_order, key=lambda k: file_map[k]["name"].lower()
            )
            st.rerun()
    with col_rev:
        if st.button("Đảo ngược", use_container_width=True):
            st.session_state["merge_order"] = list(reversed(synced_order))
            st.rerun()

    for idx, key in enumerate(synced_order):
        info = file_map[key]
        c_idx, c_name, c_meta, c_up, c_down = st.columns([0.6, 5.4, 2.4, 0.8, 0.8])
        with c_idx:
            st.markdown(f"**#{idx + 1}**")
        with c_name:
            st.markdown(f"📄 `{info['name']}`")
        with c_meta:
            st.caption(f"{info['pages']} trang • {format_file_size(info['size'])}")
        with c_up:
            if st.button("⬆️", key=f"up_{idx}_{key}", disabled=(idx == 0), help="Đưa lên trên"):
                order = list(synced_order)
                order[idx - 1], order[idx] = order[idx], order[idx - 1]
                st.session_state["merge_order"] = order
                st.rerun()
        with c_down:
            if st.button(
                "⬇️",
                key=f"down_{idx}_{key}",
                disabled=(idx == len(synced_order) - 1),
                help="Đưa xuống dưới",
            ):
                order = list(synced_order)
                order[idx + 1], order[idx] = order[idx], order[idx + 1]
                st.session_state["merge_order"] = order
                st.rerun()

    st.divider()
    out_name = st.text_input(
        "Tên file PDF sau khi gộp",
        value="tai_lieu_da_gop.pdf",
        help="Bạn có thể đổi tên tùy ý trước khi gộp.",
    ).strip()
    if not out_name:
        out_name = "tai_lieu_da_gop.pdf"
    if not out_name.lower().endswith(".pdf"):
        out_name += ".pdf"

    if len(synced_order) < 2:
        st.warning("Vui lòng tải lên ít nhất 2 file PDF hợp lệ để tiến hành gộp.")
        return

    if st.button("🚀 Gộp file PDF ngay", type="primary"):
        progress_bar = st.progress(0.0)
        status_text = st.empty()

        def _on_progress(pct: float, msg: str) -> None:
            progress_bar.progress(min(max(pct, 0.0), 1.0))
            status_text.caption(msg)

        try:
            ordered_payload = [(file_map[k]["name"], file_map[k]["bytes"]) for k in synced_order]
            merged_bytes = merge_pdfs(ordered_payload, progress_callback=_on_progress)
            status_text.empty()
            st.success(
                f"Đã gộp thành công **{len(synced_order)} file** ({total_pages} trang, "
                f"{format_file_size(len(merged_bytes))})."
            )
            st.download_button(
                label="⬇️ Tải về file PDF đã gộp",
                data=merged_bytes,
                file_name=out_name,
                mime="application/pdf",
            )
        except Exception as exc:
            progress_bar.empty()
            status_text.empty()
            st.error(f"Có lỗi xảy ra khi gộp PDF: {exc}")


# ---------------------------------------------------------------------------
# 2. CHỨC NĂNG TÁCH FILE PDF (SPLIT PDF)
# ---------------------------------------------------------------------------
def render_split_pdf() -> None:
    render_header(
        "✂️ Tách file PDF",
        "Trích xuất các trang cần thiết theo khoảng tùy chọn hoặc tách rời từng trang thành file nén (.zip).",
    )

    uploaded = st.file_uploader("Chọn 1 file PDF cần tách", type=["pdf"], key="split_uploader")
    if not uploaded:
        st.info("Hãy tải lên 1 file PDF để xem số trang và chọn chế độ tách.")
        return

    pdf_bytes = uploaded.getvalue()
    is_valid, total_pages, err = validate_pdf_bytes(pdf_bytes)
    if not is_valid:
        st.error(err)
        return

    base_name = pathlib.Path(uploaded.name).stem
    c1, c2, c3 = st.columns(3)
    c1.metric("Tên file", uploaded.name if len(uploaded.name) <= 26 else uploaded.name[:23] + "...")
    c2.metric("Tổng số trang", f"{total_pages} trang")
    c3.metric("Dung lượng", format_file_size(uploaded.size))

    st.divider()
    mode = st.radio(
        "Chọn chế độ tách",
        options=[
            "Tách theo khoảng trang tùy chọn (ví dụ: 1-3, 5, 8-10)",
            "Tách rời từng trang và nén toàn bộ thành 1 file .zip",
        ],
    )

    if mode.startswith("Tách theo khoảng"):
        range_input = st.text_input(
            "Nhập khoảng trang cần tách",
            placeholder=f"Ví dụ: 1-3, 5, 8-10 (tối đa trang {total_pages})",
            help="Dùng dấu '-' cho khoảng liên tiếp và dấu ',' để ngăn cách nhiều khoảng.",
        )
        separate_files = st.checkbox(
            "Xuất mỗi khoảng trang thành 1 file PDF riêng (nén trong 1 file .zip)",
            value=False,
            help="Nếu không chọn, tất cả các trang bạn nhập sẽ được gộp vào 1 file PDF mới.",
        )

        if st.button("✂️ Thực hiện tách PDF", type="primary"):
            progress_bar = st.progress(0.0)
            status_text = st.empty()

            def _on_progress(pct: float, msg: str) -> None:
                progress_bar.progress(min(max(pct, 0.0), 1.0))
                status_text.caption(msg)

            try:
                out_bytes, out_filename, out_mime = split_pdf_by_ranges(
                    pdf_bytes=pdf_bytes,
                    range_str=range_input,
                    separate_files=separate_files,
                    base_name=base_name,
                    progress_callback=_on_progress,
                )
                progress_bar.progress(1.0)
                status_text.empty()
                st.success(
                    f"Tách PDF thành công! File đầu ra: **{out_filename}** "
                    f"({format_file_size(len(out_bytes))})."
                )
                st.download_button(
                    label=f"⬇️ Tải về {out_filename}",
                    data=out_bytes,
                    file_name=out_filename,
                    mime=out_mime,
                )
            except Exception as exc:
                progress_bar.empty()
                status_text.empty()
                st.error(str(exc))
    else:
        st.caption(
            f"Hệ thống sẽ tách toàn bộ **{total_pages} trang** thành {total_pages} file PDF riêng lẻ "
            "và đóng gói gọn gàng vào 1 file `.zip`."
        )
        if st.button("📦 Tách từng trang & Nén ZIP", type="primary"):
            progress_bar = st.progress(0.0)
            status_text = st.empty()

            def _on_progress(pct: float, msg: str) -> None:
                progress_bar.progress(min(max(pct, 0.0), 1.0))
                status_text.caption(msg)

            try:
                zip_bytes = split_pdf_all_pages_zip(
                    pdf_bytes=pdf_bytes,
                    base_name=base_name,
                    progress_callback=_on_progress,
                )
                progress_bar.progress(1.0)
                status_text.empty()
                zip_name = f"{base_name}_tach_{total_pages}_trang.zip"
                st.success(
                    f"Đã tách xong {total_pages} trang vào file **{zip_name}** "
                    f"({format_file_size(len(zip_bytes))})."
                )
                st.download_button(
                    label="⬇️ Tải về file .zip",
                    data=zip_bytes,
                    file_name=zip_name,
                    mime="application/zip",
                )
            except Exception as exc:
                progress_bar.empty()
                status_text.empty()
                st.error(f"Không thể tách file PDF: {exc}")


# ---------------------------------------------------------------------------
# 3. CHỨC NĂNG CHUYỂN PDF SANG WORD (.DOCX) — 100% OFFLINE
# ---------------------------------------------------------------------------
def render_pdf_to_word() -> None:
    render_header(
        "📝 Chuyển PDF sang Word (.docx) — 100% Offline",
        "Hỗ trợ PDF gốc dạng chữ (giữ bố cục) và PDF scan dạng ảnh bằng RapidOCR / Tesseract ngay trên máy.",
    )

    uploaded = st.file_uploader("Chọn file PDF cần chuyển sang Word", type=["pdf"], key="word_uploader")
    if not uploaded:
        st.info("Hãy tải lên 1 file PDF để bắt đầu chuyển đổi sang Word (.docx).")
        return

    pdf_bytes = uploaded.getvalue()
    is_valid, total_pages, err = validate_pdf_bytes(pdf_bytes)
    if not is_valid:
        st.error(err)
        return

    st.caption(
        f"📄 **{uploaded.name}** • {total_pages} trang • {format_file_size(uploaded.size)}"
    )

    mode = st.radio(
        "Chọn chế độ xử lý (100% chạy trên máy)",
        options=[
            "PDF gốc (dạng chữ) — giữ nguyên bố cục, bảng biểu (pdf2docx)",
            "PDF Scan (OCR Offline bằng RapidOCR — nhanh, không cần cài phần mềm ngoài)",
            "PDF Scan (OCR Offline bằng Tesseract tiếng Việt — chuẩn dấu tiếng Việt)",
        ],
    )

    ocr_lang = "vie+eng"
    ocr_dpi = 240

    if "RapidOCR" in mode:
        ocr_dpi = st.select_slider(
            "Độ nét ảnh quét (DPI)",
            options=[180, 220, 260, 300],
            value=220,
            key="word_rapid_dpi",
        )
    elif "Tesseract" in mode:
        c1, c2 = st.columns(2)
        with c1:
            ocr_lang = st.selectbox(
                "Ngôn ngữ nhận diện (OCR)",
                options=["vie+eng", "vie", "eng"],
                format_func=lambda x: {
                    "vie+eng": "Tiếng Việt + Tiếng Anh (Khuyên dùng)",
                    "vie": "Chỉ Tiếng Việt",
                    "eng": "Chỉ Tiếng Anh",
                }[x],
                key="word_tess_lang",
            )
        with c2:
            ocr_dpi = st.select_slider(
                "Độ nét ảnh quét (DPI)",
                options=[200, 250, 300],
                value=250,
                key="word_tess_dpi",
            )

    if st.button("📝 Chuyển sang Word (.docx)", type="primary"):
        progress_bar = st.progress(0.0)
        status_text = st.empty()

        def _on_progress(pct: float, msg: str) -> None:
            progress_bar.progress(min(max(pct, 0.0), 1.0))
            status_text.caption(msg)

        try:
            with st.spinner("Đang xử lý cục bộ trên máy tính..."):
                if mode.startswith("PDF gốc"):
                    docx_bytes = convert_native_pdf_to_docx(
                        pdf_bytes, progress_callback=_on_progress
                    )
                elif "RapidOCR" in mode:
                    docx_bytes = ocr_pdf_to_docx_rapidocr(
                        pdf_bytes,
                        dpi=ocr_dpi,
                        progress_callback=_on_progress,
                    )
                else:
                    docx_bytes = ocr_pdf_to_docx_tesseract(
                        pdf_bytes,
                        lang=ocr_lang,
                        dpi=ocr_dpi,
                        progress_callback=_on_progress,
                    )

            progress_bar.progress(1.0)
            status_text.empty()
            out_name = f"{pathlib.Path(uploaded.name).stem}.docx"
            st.success(
                f"Chuyển đổi hoàn tất! File **{out_name}** ({format_file_size(len(docx_bytes))}) đã sẵn sàng."
            )
            st.download_button(
                label="⬇️ Tải về file Word (.docx)",
                data=docx_bytes,
                file_name=out_name,
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            )
        except Exception as exc:
            progress_bar.empty()
            status_text.empty()
            st.error(str(exc))


# ---------------------------------------------------------------------------
# 4. CHỨC NĂNG CHUYỂN PDF SANG EXCEL (.XLSX) — 100% OFFLINE
# ---------------------------------------------------------------------------
def render_pdf_to_excel() -> None:
    render_header(
        "📊 Chuyển PDF sang Excel (.xlsx) — 100% Offline",
        "Trích xuất bảng biểu từ PDF gốc hoặc PDF scan sang file Excel chuẩn định dạng văn phòng.",
    )
    st.markdown(
        '<div class="badge-info">✓ Tự động định dạng: Times New Roman cỡ 12 • Giãn cột Auto-fit • Kẻ khung gọn gàng • Chuẩn định dạng số Excel</div>',
        unsafe_allow_html=True,
    )

    uploaded = st.file_uploader("Chọn file PDF chứa bảng biểu", type=["pdf"], key="excel_uploader")
    if not uploaded:
        st.info("Hãy tải lên 1 file PDF có chứa bảng biểu để trích xuất sang Excel (.xlsx).")
        return

    pdf_bytes = uploaded.getvalue()
    is_valid, total_pages, err = validate_pdf_bytes(pdf_bytes)
    if not is_valid:
        st.error(err)
        return

    st.caption(
        f"📄 **{uploaded.name}** • {total_pages} trang • {format_file_size(uploaded.size)}"
    )

    mode = st.radio(
        "Chọn chế độ trích xuất bảng (100% chạy trên máy)",
        options=[
            "PDF gốc (dạng chữ) — trích xuất bảng bằng pdfplumber",
            "PDF Scan (OCR Offline bằng RapidOCR — nhanh, gọn)",
            "PDF Scan (OCR Offline bằng Tesseract tiếng Việt)",
        ],
    )

    ocr_lang = "vie+eng"
    if "Tesseract" in mode:
        ocr_lang = st.selectbox(
            "Ngôn ngữ OCR",
            options=["vie+eng", "vie", "eng"],
            format_func=lambda x: {
                "vie+eng": "Tiếng Việt + Tiếng Anh (Khuyên dùng)",
                "vie": "Chỉ Tiếng Việt",
                "eng": "Chỉ Tiếng Anh",
            }[x],
            key="excel_ocr_lang",
        )

    combine_sheets = st.checkbox(
        "Gộp tất cả các bảng vào chung 1 sheet duy nhất",
        value=False,
        help="Mặc định mỗi trang/bảng sẽ nằm ở một sheet riêng để dễ đối chiếu.",
    )

    if st.button("📊 Chuyển sang Excel (.xlsx)", type="primary"):
        progress_bar = st.progress(0.0)
        status_text = st.empty()

        def _on_progress(pct: float, msg: str) -> None:
            progress_bar.progress(min(max(pct, 0.0), 1.0))
            status_text.caption(msg)

        try:
            with st.spinner("Đang trích xuất bảng dữ liệu và định dạng file Excel..."):
                if mode.startswith("PDF gốc"):
                    xlsx_bytes, table_count = extract_tables_from_native_pdf(
                        pdf_bytes,
                        combine_sheets=combine_sheets,
                        progress_callback=_on_progress,
                    )
                elif "RapidOCR" in mode:
                    xlsx_bytes, table_count = ocr_pdf_to_excel_rapidocr(
                        pdf_bytes,
                        combine_sheets=combine_sheets,
                        progress_callback=_on_progress,
                    )
                else:
                    xlsx_bytes, table_count = ocr_pdf_to_excel_tesseract(
                        pdf_bytes,
                        lang=ocr_lang,
                        combine_sheets=combine_sheets,
                        progress_callback=_on_progress,
                    )

            progress_bar.progress(1.0)
            status_text.empty()
            out_name = f"{pathlib.Path(uploaded.name).stem}.xlsx"
            st.success(
                f"Đã trích xuất thành công **{table_count} bảng dữ liệu** và định dạng chuẩn Excel "
                f"({format_file_size(len(xlsx_bytes))})."
            )
            st.download_button(
                label="⬇️ Tải về file Excel (.xlsx)",
                data=xlsx_bytes,
                file_name=out_name,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            )
        except Exception as exc:
            progress_bar.empty()
            status_text.empty()
            st.error(str(exc))


# ---------------------------------------------------------------------------
# 5. CHỨC NĂNG CHUYỂN WORD (.DOCX) & EXCEL (.XLSX) SANG PDF
# ---------------------------------------------------------------------------
def render_office_to_pdf() -> None:
    render_header(
        "📑 Chuyển Word & Excel sang PDF",
        "Chuyển đổi nhanh file .docx, .doc, .xlsx, .xls sang định dạng PDF chuẩn in ấn ngay trên máy.",
    )

    status = check_office_converter_status()
    if not status["libreoffice_available"]:
        if status["os"] == "Windows":
            if status["docx2pdf_fallback"]:
                st.info(
                    "Máy Windows hiện chưa có LibreOffice. Hệ thống sẽ dùng **Microsoft Word (`docx2pdf`)** "
                    "để hỗ trợ chuyển file `.docx`. Để chuyển cả Excel (`.xlsx`), bạn nên cài thêm LibreOffice miễn phí."
                )
            else:
                st.warning(
                    "**Lưu ý trên Windows:** Chưa phát hiện LibreOffice trên máy này. "
                    "Hãy cài miễn phí LibreOffice để chuyển cả Word & Excel sang PDF hoàn toàn offline."
                )

    uploaded = st.file_uploader(
        "Chọn file Word (.docx, .doc) hoặc Excel (.xlsx, .xls)",
        type=["docx", "doc", "xlsx", "xls"],
        key="office_uploader",
    )

    if not uploaded:
        st.info("Hãy tải lên 1 file Word hoặc Excel để chuyển sang PDF.")
        return

    st.caption(f"📄 **{uploaded.name}** • {format_file_size(uploaded.size)}")

    if st.button("📑 Chuyển sang PDF", type="primary"):
        try:
            with st.spinner("Đang chuyển đổi tài liệu sang PDF..."):
                pdf_bytes, out_name = convert_office_to_pdf(
                    file_bytes=uploaded.getvalue(),
                    filename=uploaded.name,
                )
            st.success(
                f"Chuyển đổi thành công! File **{out_name}** ({format_file_size(len(pdf_bytes))}) đã sẵn sàng."
            )
            st.download_button(
                label="⬇️ Tải về file PDF",
                data=pdf_bytes,
                file_name=out_name,
                mime="application/pdf",
            )
        except Exception as exc:
            st.error(str(exc))


# ---------------------------------------------------------------------------
# 6. TAB MỚI: LÀM SẠCH & KHỬ NHẬN DẠNG CHO AI (OFFLINE) + KHÔI PHỤC TÊN THẬT
# ---------------------------------------------------------------------------
def render_ai_anonymizer() -> None:
    render_header(
        "🛡️ Làm sạch & Khử nhận dạng cho AI (100% Offline)",
        "Loại bỏ ảnh, chữ ký, con dấu đỏ và ẩn toàn bộ thông tin nhạy cảm trước khi đưa tài liệu lên AI — kèm công cụ khôi phục tên thật ngay trên máy.",
    )

    tab_clean, tab_restore = st.tabs(
        [
            "🧹 Bước 1: Làm sạch & Ẩn thông tin nhạy cảm",
            "🔄 Bước 2: Khôi phục tên thật từ kết quả AI",
        ]
    )

    # --- SUB-TAB 1: LÀM SẠCH & KHỬ NHẬN DẠNG ---
    with tab_clean:
        uploaded_files = st.file_uploader(
            "Tải lên 1 hoặc nhiều file tài liệu (PDF gốc/scan, Word .docx, Excel .xlsx, .txt)",
            type=["pdf", "docx", "xlsx", "txt"],
            accept_multiple_files=True,
            key="anon_uploader",
            help="Hệ thống chỉ trích xuất văn bản & bảng biểu, tự động loại bỏ hoàn toàn hình ảnh, chữ ký và con dấu đỏ.",
        )

        st.markdown("**1. Tự động quét & ẩn dữ liệu nhạy cảm (100% Offline):**")
        c1, c2, c3, c4 = st.columns(4)
        mask_org = c1.checkbox("Tên Công ty / Đơn vị → `[DON_VI_x]`", value=True)
        mask_person = c2.checkbox("Họ tên cá nhân → `[CA_NHAN_x]`", value=True)
        mask_address = c3.checkbox("Địa chỉ → `[DIA_CHI_x]`", value=True)
        mask_cccd = c4.checkbox("CCCD/CMND → `[CCCD_x]`", value=True)

        c5, c6, c7, c8 = st.columns(4)
        mask_phone = c5.checkbox("Số ĐT → `[SDT_x]`", value=True)
        mask_email = c6.checkbox("Email → `[EMAIL_x]`", value=True)
        mask_mst = c7.checkbox("Mã số thuế → `[MST_x]`", value=True)
        mask_stk = c8.checkbox("Số TK NH → `[STK_x]`", value=True)

        st.markdown("**2. Danh sách từ khóa cần ẩn thủ công (mỗi dòng 1 từ khóa):**")
        manual_raw = st.text_area(
            "Nhập tên công ty, nhà thầu, lãnh đạo, địa chỉ...",
            height=130,
            placeholder=(
                "Ví dụ (mỗi dòng 1 từ):\n"
                "Công ty Điện lực Vũng Tàu\n"
                "Trần Thanh Hải\n"
                "Ngân hàng Thương mại Cổ phần Hàng Hải Việt Nam\n"
                "DON_VI: Nhà thầu ABC\n"
                "CA_NHAN: Nguyễn Văn B"
            ),
            help=(
                "Tự động phân loại thành [DON_VI_x], [CA_NHAN_x], [DIA_CHI_x]. "
                "Bạn cũng có thể chủ động ghi tiền tố như 'DON_VI: Tên đơn vị' hoặc 'CA_NHAN: Họ tên'."
            ),
            label_visibility="collapsed",
        )

        ocr_engine_choice = st.selectbox(
            "Công cụ OCR Offline (chỉ dùng nếu file PDF tải lên là bản scan dạng ảnh)",
            options=["auto", "rapidocr", "tesseract"],
            format_func=lambda x: {
                "auto": "Tự động (Ưu tiên Tesseract tiếng Việt, dự phòng RapidOCR)",
                "rapidocr": "RapidOCR (ONNX Offline - nhanh)",
                "tesseract": "Tesseract OCR Offline (Tiếng Việt vie+eng)",
            }[x],
        )

        if st.button("🛡️ Làm sạch & Khử nhận dạng ngay (Offline)", type="primary"):
            if not uploaded_files:
                st.warning("Vui lòng tải lên ít nhất 1 file (PDF, Word, Excel hoặc TXT).")
            else:
                progress_bar = st.progress(0.0)
                status_text = st.empty()

                def _on_progress(pct: float, msg: str) -> None:
                    progress_bar.progress(min(max(pct, 0.0), 1.0))
                    status_text.caption(msg)

                try:
                    manual_keywords = [
                        line.strip() for line in manual_raw.splitlines() if line.strip()
                    ]
                    payload = [(f.name, f.getvalue()) for f in uploaded_files]
                    with st.spinner("Đang trích xuất & khử nhận dạng 100% cục bộ trên máy..."):
                        result = process_files_for_ai_offline(
                            files=payload,
                            manual_keywords=manual_keywords,
                            mask_cccd=mask_cccd,
                            mask_phone=mask_phone,
                            mask_email=mask_email,
                            mask_mst=mask_mst,
                            mask_stk=mask_stk,
                            mask_org=mask_org,
                            mask_person=mask_person,
                            mask_address=mask_address,
                            ocr_engine=ocr_engine_choice,
                            progress_callback=_on_progress,
                        )
                    progress_bar.progress(1.0)
                    status_text.empty()
                    st.session_state["clean_ai_result"] = result
                except Exception as exc:
                    progress_bar.empty()
                    status_text.empty()
                    st.error(f"Lỗi khi làm sạch dữ liệu: {exc}")

        # Hiển thị kết quả Preview & nút tải 2 file riêng biệt
        res = st.session_state.get("clean_ai_result")
        if res:
            st.divider()
            total_masked = res["total_masked"]
            records = res["mapping_records"]
            summary = res["summary_counts"]

            st.success(
                f"Hoàn tất làm sạch! Đã loại bỏ toàn bộ hình ảnh/chữ ký/con dấu và ẩn **{total_masked} lượt** "
                f"({len(records)} mục riêng biệt) thông tin nhạy cảm."
            )

            if summary:
                cols = st.columns(min(len(summary), 5))
                for idx, (cat, cnt) in enumerate(summary.items()):
                    cols[idx % len(cols)].metric(CATEGORY_LABELS.get(cat, cat), f"{cnt} lượt")

            # Preview nội dung sạch
            st.subheader("👁️ Xem trước nội dung sau khi làm sạch (kiểm tra trước khi gửi lên AI)")
            st.text_area(
                "Nội dung sạch (Preview)",
                value=res["clean_text"],
                height=260,
                label_visibility="collapsed",
            )

            if records:
                with st.expander(f"📋 Xem bảng ánh xạ giải mã ({len(records)} mục đã ẩn)", expanded=False):
                    table_preview = [
                        {
                            "Mã giả (trên AI)": r["token"],
                            "Thông tin thật": r["original"],
                            "Loại dữ liệu": r["category_label"],
                            "Số lần": r["count"],
                        }
                        for r in records
                    ]
                    st.dataframe(table_preview, use_container_width=True, hide_index=True)

            st.divider()
            col_f1, col_f2 = st.columns(2)

            with col_f1:
                st.markdown(
                    """
                    <div class="export-card-safe">
                        <strong>✅ FILE 1: File sạch (AN TOÀN để đưa lên AI)</strong><br>
                        <small>Đã loại bỏ ảnh, chữ ký, con dấu và thay thế toàn bộ thông tin nhạy cảm. File Excel chuẩn Times New Roman cỡ 12.</small>
                    </div>
                    """,
                    unsafe_allow_html=True,
                )
                d1, d2 = st.columns(2)
                with d1:
                    st.download_button(
                        label="⬇️ Tải File sạch (.txt)",
                        data=res["clean_txt_bytes"],
                        file_name="file_sach_cho_AI.txt",
                        mime="text/plain; charset=utf-8",
                        use_container_width=True,
                    )
                with d2:
                    st.download_button(
                        label="⬇️ Tải File sạch (.xlsx)",
                        data=res["clean_xlsx_bytes"],
                        file_name="file_sach_cho_AI.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        use_container_width=True,
                    )

            with col_f2:
                st.markdown(
                    """
                    <div class="export-card-secret">
                        <strong>🔐 FILE 2: Bảng ánh xạ giải mã (CHỈ LƯU TẠI MÁY)</strong><br>
                        <small>⚠️ TUYỆT ĐỐI KHÔNG gửi file này lên AI! Dùng file này ở Bước 2 để khôi phục lại tên thật.</small>
                    </div>
                    """,
                    unsafe_allow_html=True,
                )
                m1, m2 = st.columns(2)
                with m1:
                    st.download_button(
                        label="⬇️ Tải Bảng ánh xạ (.json)",
                        data=res["mapping_json_bytes"],
                        file_name="bang_anh_xa_BI_MAT.json",
                        mime="application/json",
                        use_container_width=True,
                    )
                with m2:
                    st.download_button(
                        label="⬇️ Tải Bảng ánh xạ (.xlsx)",
                        data=res["mapping_xlsx_bytes"],
                        file_name="bang_anh_xa_BI_MAT.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        use_container_width=True,
                    )

    # --- SUB-TAB 2: KHÔI PHỤC TÊN THẬT ---
    with tab_restore:
        st.markdown(
            "Sau khi AI xử lý xong File sạch (File 1) và trả về kết quả có chứa các mã như "
            "`[DON_VI_1]`, `[CA_NHAN_1]`, `[CCCD_1]`..., hãy dán kết quả vào đây cùng với "
            "**File bảng ánh xạ (File 2)** để đổi ngược về tên thật hoàn toàn offline."
        )

        mapping_file = st.file_uploader(
            "1. Tải lên File bảng ánh xạ giải mã (File 2: .json hoặc .xlsx)",
            type=["json", "xlsx"],
            key="restore_mapping_uploader",
        )

        ai_response_text = st.text_area(
            "2. Dán đoạn văn bản kết quả từ AI trả về",
            height=220,
            placeholder="Dán nội dung AI trả về có chứa [DON_VI_1], [CA_NHAN_1], [STK_1]...",
        )

        if st.button("🔄 Khôi phục tên thật ngay (Offline)", type="primary"):
            if not mapping_file:
                st.warning("Vui lòng tải lên File bảng ánh xạ (.json hoặc .xlsx) trước.")
            elif not ai_response_text.strip():
                st.warning("Vui lòng dán đoạn văn bản kết quả từ AI cần khôi phục.")
            else:
                try:
                    token_map = load_mapping_from_bytes(
                        mapping_file.getvalue(), mapping_file.name
                    )
                    restored_text, replaced_count = restore_text_with_mapping(
                        ai_response_text, token_map
                    )
                    st.session_state["restored_result"] = {
                        "text": restored_text,
                        "count": replaced_count,
                        "docx_bytes": export_restored_docx(restored_text),
                    }
                except Exception as exc:
                    st.error(f"Không thể khôi phục: {exc}")

        restored = st.session_state.get("restored_result")
        if restored:
            st.success(
                f"Đã khôi phục thành công **{restored['count']} mã giả** về lại thông tin thật ngay trên máy tính!"
            )
            st.text_area(
                "Kết quả đã khôi phục tên thật",
                value=restored["text"],
                height=260,
            )
            r1, r2 = st.columns(2)
            with r1:
                st.download_button(
                    label="⬇️ Tải kết quả khôi phục (.txt)",
                    data=restored["text"].encode("utf-8"),
                    file_name="ket_qua_khoi_phuc.txt",
                    mime="text/plain; charset=utf-8",
                    use_container_width=True,
                )
            with r2:
                st.download_button(
                    label="⬇️ Tải kết quả khôi phục (.docx)",
                    data=restored["docx_bytes"],
                    file_name="ket_qua_khoi_phuc.docx",
                    mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                    use_container_width=True,
                )


# ---------------------------------------------------------------------------
# Điều hướng nội dung chính
# ---------------------------------------------------------------------------
if selected_menu == MENU_ITEMS[0]:
    render_merge_pdf()
elif selected_menu == MENU_ITEMS[1]:
    render_split_pdf()
elif selected_menu == MENU_ITEMS[2]:
    render_pdf_to_word()
elif selected_menu == MENU_ITEMS[3]:
    render_pdf_to_excel()
elif selected_menu == MENU_ITEMS[4]:
    render_office_to_pdf()
elif selected_menu == MENU_ITEMS[5]:
    render_ai_anonymizer()
