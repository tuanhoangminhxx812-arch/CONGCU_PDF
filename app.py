"""Công cụ Xử lý PDF & Văn bản — Ứng dụng web Streamlit tối giản dành cho văn phòng.

Triển khai sẵn sàng trên Streamlit Community Cloud (GitHub) và chạy tốt trên máy cá nhân.
"""

from __future__ import annotations

import os
import pathlib

import streamlit as st

from utils.ocr_tools import (
    DEFAULT_GEMINI_MODEL,
    check_tesseract_status,
    ocr_pdf_to_docx_gemini,
    ocr_pdf_to_docx_tesseract,
    ocr_pdf_to_excel_gemini,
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
    page_title="Công cụ Xử lý PDF & Văn bản",
    page_icon="📄",
    layout="wide",
    initial_sidebar_state="expanded",
)

CUSTOM_CSS = """
<style>
    /* Giới hạn độ rộng vùng nội dung chính cho dễ đọc */
    .block-container {
        padding-top: 2rem;
        padding-bottom: 3rem;
        max-width: 980px;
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

    /* Thẻ hiển thị thông tin file */
    .file-card {
        padding: 0.75rem 1rem;
        border-radius: 10px;
        background: #FFFFFF;
        border: 1px solid #E2E8F0;
        margin-bottom: 0.5rem;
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


def get_default_gemini_api_key() -> str:
    """Lấy Gemini API Key dùng chung từ Streamlit Secrets hoặc biến môi trường (nếu đã cấu hình)."""
    try:
        secret_key = st.secrets.get("GEMINI_API_KEY", "")
        if secret_key and str(secret_key).strip():
            return str(secret_key).strip()
    except Exception:
        pass
    return os.environ.get("GEMINI_API_KEY", "").strip()


# ---------------------------------------------------------------------------
# Thanh điều hướng bên trái (Sidebar)
# ---------------------------------------------------------------------------
MENU_ITEMS = [
    "📎 Gộp file PDF",
    "✂️ Tách file PDF",
    "📝 PDF sang Word (.docx)",
    "📊 PDF sang Excel (.xlsx)",
    "📑 Word & Excel sang PDF",
]

shared_api_key = get_default_gemini_api_key()

with st.sidebar:
    st.title("📄 Xử lý PDF & Văn bản")
    st.caption("Bộ công cụ văn phòng trực tuyến — gọn nhẹ, bảo mật, dễ sử dụng.")

    selected_menu = st.radio(
        "Chọn chức năng",
        MENU_ITEMS,
        label_visibility="collapsed",
    )

    st.divider()
    st.subheader("✨ Cấu hình AI (Tùy chọn)")

    if shared_api_key:
        st.success("Đã cấu hình sẵn Gemini AI dùng chung.", icon="✅")
        with st.expander("Nhập API Key riêng (nếu muốn đổi)", expanded=False):
            custom_api_key = st.text_input(
                "Gemini API Key riêng",
                type="password",
                placeholder="Để trống để dùng key mặc định...",
            )
        gemini_api_key = custom_api_key.strip() or shared_api_key
    else:
        gemini_api_key = st.text_input(
            "Gemini API Key",
            type="password",
            placeholder="Nhập API Key nếu dùng OCR AI...",
            help=(
                "Không bắt buộc. Nhập Gemini API Key giúp nhận diện file PDF scan có "
                "bảng biểu phức tạp chính xác hơn hẳn khi chuyển sang Word/Excel."
            ),
        ).strip()

    gemini_model = DEFAULT_GEMINI_MODEL
    if gemini_api_key:
        gemini_model = st.selectbox(
            "Mô hình Gemini",
            options=["gemini-2.5-flash", "gemini-2.5-pro"],
            index=0,
            help="gemini-2.5-flash xử lý nhanh và tiết kiệm; gemini-2.5-pro phù hợp bảng rất phức tạp.",
        )
        if not shared_api_key:
            st.success("Đã sẵn sàng chế độ OCR bằng Gemini AI.", icon="✅")
    else:
        st.caption(
            "Chưa có key? Lấy miễn phí tại "
            "[Google AI Studio](https://aistudio.google.com/apikey)."
        )

    st.divider()
    with st.expander("ℹ️ Trạng thái hệ thống", expanded=False):
        tess_status = check_tesseract_status()
        office_status = check_office_converter_status()

        if tess_status["available"]:
            vie_txt = "có tiếng Việt" if tess_status["has_vie"] else "thiếu gói 'vie'"
            st.markdown(f"- **Tesseract OCR:** ✅ Sẵn sàng ({vie_txt})")
        else:
            st.markdown("- **Tesseract OCR:** ⚠️ Chưa cài trên máy này")

        if office_status["libreoffice_available"]:
            st.markdown("- **LibreOffice:** ✅ Sẵn sàng")
        elif office_status["docx2pdf_fallback"]:
            st.markdown("- **Chuyển Office:** ⚠️ Dùng dự phòng MS Word (`docx2pdf`)")
        else:
            st.markdown("- **LibreOffice:** ⚠️ Chưa cài trên máy này")

        st.caption("Mọi file tải lên chỉ được xử lý tạm thời trong bộ nhớ và tự động xóa ngay sau đó.")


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

    # Tạo khóa định danh ổn định cho từng file vừa tải lên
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

    # Đồng bộ thứ tự lưu trong session_state
    current_order = st.session_state.get("merge_order", [])
    synced_order = [k for k in current_order if k in file_map]
    for k in valid_keys:
        if k not in synced_order:
            synced_order.append(k)
    st.session_state["merge_order"] = synced_order

    # Thanh công cụ sắp xếp nhanh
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

    # Hiển thị từng file với nút Lên / Xuống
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
# 3. CHỨC NĂNG CHUYỂN PDF SANG WORD (.DOCX) - CÓ HỖ TRỢ OCR
# ---------------------------------------------------------------------------
def render_pdf_to_word() -> None:
    render_header(
        "📝 Chuyển PDF sang Word (.docx)",
        "Hỗ trợ cả PDF gốc dạng chữ (giữ bố cục) và PDF scan dạng ảnh (OCR tiếng Việt & Gemini AI).",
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
        "Chọn chế độ xử lý phù hợp với file của bạn",
        options=[
            "PDF gốc (dạng chữ) — giữ nguyên bố cục, bảng biểu",
            "PDF Scan (dạng ảnh - OCR bằng Tesseract tiếng Việt)",
            "PDF Scan nâng cao (OCR bằng Gemini AI — chuẩn bảng biểu phức tạp)",
        ],
    )

    ocr_lang = "vie+eng"
    ocr_dpi = 250

    if "Tesseract" in mode:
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
            )
        with c2:
            ocr_dpi = st.select_slider(
                "Độ nét ảnh quét (DPI)",
                options=[200, 250, 300],
                value=250,
                help="DPI càng cao chữ càng nét nhưng thời gian xử lý lâu hơn một chút.",
            )
    elif "Gemini AI" in mode:
        if not gemini_api_key.strip():
            st.warning(
                "Bạn chưa nhập **Gemini API Key** ở thanh bên trái. "
                "Hãy nhập API Key để sử dụng chế độ OCR nâng cao bằng AI."
            )
        else:
            st.info(
                f"Đang sử dụng mô hình **{gemini_model}** để đọc chính xác nội dung và bảng biểu phức tạp."
            )

    if st.button("📝 Chuyển sang Word (.docx)", type="primary"):
        progress_bar = st.progress(0.0)
        status_text = st.empty()

        def _on_progress(pct: float, msg: str) -> None:
            progress_bar.progress(min(max(pct, 0.0), 1.0))
            status_text.caption(msg)

        try:
            with st.spinner("Đang xử lý tài liệu, vui lòng chờ trong giây lát..."):
                if mode.startswith("PDF gốc"):
                    docx_bytes = convert_native_pdf_to_docx(
                        pdf_bytes, progress_callback=_on_progress
                    )
                elif "Tesseract" in mode:
                    docx_bytes = ocr_pdf_to_docx_tesseract(
                        pdf_bytes,
                        lang=ocr_lang,
                        dpi=ocr_dpi,
                        progress_callback=_on_progress,
                    )
                else:
                    docx_bytes = ocr_pdf_to_docx_gemini(
                        pdf_bytes,
                        api_key=gemini_api_key,
                        model_name=gemini_model,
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
# 4. CHỨC NĂNG CHUYỂN PDF SANG EXCEL (.XLSX) - CÓ HỖ TRỢ OCR
# ---------------------------------------------------------------------------
def render_pdf_to_excel() -> None:
    render_header(
        "📊 Chuyển PDF sang Excel (.xlsx)",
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
        "Chọn chế độ trích xuất bảng",
        options=[
            "PDF gốc (dạng chữ) — trích xuất bảng bằng pdfplumber",
            "PDF Scan (OCR bằng Tesseract tiếng Việt)",
            "PDF Scan nâng cao (OCR bằng Gemini AI — giữ nguyên cấu trúc cột/dòng)",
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
    elif "Gemini AI" in mode and not gemini_api_key.strip():
        st.warning(
            "Bạn chưa nhập **Gemini API Key** ở thanh bên trái. "
            "Hãy nhập API Key để dùng Gemini AI trích xuất bảng phức tạp."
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
                elif "Tesseract" in mode:
                    xlsx_bytes, table_count = ocr_pdf_to_excel_tesseract(
                        pdf_bytes,
                        lang=ocr_lang,
                        combine_sheets=combine_sheets,
                        progress_callback=_on_progress,
                    )
                else:
                    xlsx_bytes, table_count = ocr_pdf_to_excel_gemini(
                        pdf_bytes,
                        api_key=gemini_api_key,
                        model_name=gemini_model,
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
        "Chuyển đổi nhanh file .docx, .doc, .xlsx, .xls sang định dạng PDF chuẩn in ấn.",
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
                    "Bạn có thể cài miễn phí tại [libreoffice.org](https://www.libreoffice.org/download/) "
                    "hoặc triển khai lên **Streamlit Community Cloud** (đã tự động cấu hình sẵn qua `packages.txt`)."
                )
        else:
            st.warning(
                "Chưa phát hiện LibreOffice trên hệ thống. Vui lòng đảm bảo gói `libreoffice` đã được cài đặt."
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
