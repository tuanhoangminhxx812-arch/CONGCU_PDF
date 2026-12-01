"""Module chuyển đổi tài liệu văn phòng Word (.docx/.doc) & Excel (.xlsx/.xls) sang PDF.

Ưu tiên sử dụng LibreOffice headless (`libreoffice --headless --convert-to pdf`) với profile tạm
riêng biệt cho mỗi lần chạy để đảm bảo tương thích 100% trên Linux (Streamlit Community Cloud)
và không bị xung đột khi nhiều người dùng chuyển đổi cùng lúc.

Trên Windows: nếu chưa cài LibreOffice, tự động thử fallback sang `docx2pdf` (cho file Word
khi máy đã cài Microsoft Word) hoặc trả về hướng dẫn cài đặt rõ ràng.
"""

from __future__ import annotations

import os
import pathlib
import platform
import shutil
import subprocess
import tempfile
from typing import Any


SUPPORTED_OFFICE_EXTENSIONS = {".docx", ".doc", ".xlsx", ".xls"}


def find_libreoffice() -> str | None:
    """Tìm file thực thi LibreOffice trên Linux, macOS hoặc Windows."""
    for candidate in ("libreoffice", "soffice"):
        found = shutil.which(candidate)
        if found:
            return found

    system = platform.system()
    if system == "Windows":
        win_paths = [
            r"C:\Program Files\LibreOffice\program\soffice.exe",
            r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
        ]
        for p in win_paths:
            if os.path.isfile(p):
                return p
    elif system == "Darwin":
        mac_path = "/Applications/LibreOffice.app/Contents/MacOS/soffice"
        if os.path.isfile(mac_path):
            return mac_path

    return None


def _has_docx2pdf() -> bool:
    """Kiểm tra thư viện docx2pdf có sẵn trên Windows hay không."""
    if platform.system() != "Windows":
        return False
    try:
        import docx2pdf  # noqa: F401
        return True
    except ImportError:
        return False


def check_office_converter_status() -> dict[str, Any]:
    """Trả về thông tin môi trường chuyển đổi Office -> PDF."""
    lo_path = find_libreoffice()
    return {
        "os": platform.system(),
        "libreoffice_available": lo_path is not None,
        "libreoffice_path": lo_path,
        "docx2pdf_fallback": _has_docx2pdf(),
    }


def _convert_with_libreoffice(
    lo_path: str,
    input_path: str,
    output_dir: str,
) -> str:
    """Chạy LibreOffice headless trong một user profile cô lập."""
    profile_dir = os.path.join(output_dir, "lo_profile")
    os.makedirs(profile_dir, exist_ok=True)
    profile_uri = pathlib.Path(profile_dir).as_uri()

    cmd = [
        lo_path,
        "--headless",
        "--nologo",
        "--nodefault",
        "--nofirststartwizard",
        f"-env:UserInstallation={profile_uri}",
        "--convert-to",
        "pdf",
        "--outdir",
        output_dir,
        input_path,
    ]

    proc = subprocess.run(
        cmd,
        stdout=subprocess.PIPE,
        stderr=subprocess.PIPE,
        text=True,
        timeout=120,
        check=False,
    )

    stem = pathlib.Path(input_path).stem
    expected_pdf = os.path.join(output_dir, f"{stem}.pdf")

    if proc.returncode != 0 or not os.path.isfile(expected_pdf):
        err_detail = (proc.stderr or proc.stdout or "").strip()
        raise RuntimeError(
            f"LibreOffice không thể chuyển đổi file này sang PDF. Chi tiết: {err_detail}"
        )

    return expected_pdf


def _convert_docx_with_fallback(input_path: str, output_pdf_path: str) -> str:
    """Fallback trên Windows sử dụng docx2pdf (yêu cầu đã cài Microsoft Word)."""
    import docx2pdf

    # Khởi tạo COM cho luồng hiện tại của Streamlit trên Windows
    com_initialized = False
    try:
        import pythoncom

        pythoncom.CoInitialize()
        com_initialized = True
    except Exception:
        pass

    try:
        docx2pdf.convert(input_path, output_pdf_path)
    finally:
        if com_initialized:
            try:
                import pythoncom

                pythoncom.CoUninitialize()
            except Exception:
                pass

    if not os.path.isfile(output_pdf_path):
        raise RuntimeError("Không thể chuyển đổi file Word bằng Microsoft Word (docx2pdf).")
    return output_pdf_path


def convert_office_to_pdf(file_bytes: bytes, filename: str) -> tuple[bytes, str]:
    """Chuyển đổi file Word (.docx/.doc) hoặc Excel (.xlsx/.xls) sang PDF.

    Trả về:
        (pdf_bytes, tên_file_pdf_đầu_ra)
    """
    if not file_bytes:
        raise ValueError("File tải lên bị rỗng.")

    ext = pathlib.Path(filename).suffix.lower()
    if ext not in SUPPORTED_OFFICE_EXTENSIONS:
        raise ValueError(
            f"Định dạng '{ext}' không được hỗ trợ. Vui lòng chọn file .docx, .doc, .xlsx hoặc .xls."
        )

    stem = pathlib.Path(filename).stem
    output_filename = f"{stem}.pdf"
    lo_path = find_libreoffice()

    with tempfile.TemporaryDirectory(prefix="office2pdf_") as tmpdir:
        safe_input_path = os.path.join(tmpdir, f"input{ext}")
        with open(safe_input_path, "wb") as f:
            f.write(file_bytes)

        if lo_path:
            pdf_path = _convert_with_libreoffice(lo_path, safe_input_path, tmpdir)
            with open(pdf_path, "rb") as f:
                return f.read(), output_filename

        # Nếu không có LibreOffice: thử fallback trên Windows cho file Word
        if platform.system() == "Windows" and ext in {".docx", ".doc"} and _has_docx2pdf():
            out_pdf = os.path.join(tmpdir, "output.pdf")
            try:
                pdf_path = _convert_docx_with_fallback(safe_input_path, out_pdf)
                with open(pdf_path, "rb") as f:
                    return f.read(), output_filename
            except Exception as exc:
                raise RuntimeError(
                    f"Không tìm thấy LibreOffice và thử chuyển đổi dự phòng bằng MS Word thất bại ({exc}).\n"
                    "Vui lòng cài đặt LibreOffice miễn phí tại https://www.libreoffice.org/download/ "
                    "hoặc triển khai ứng dụng lên Streamlit Community Cloud (hỗ trợ sẵn LibreOffice)."
                ) from exc

        # Thông báo hướng dẫn rõ ràng nếu thiếu LibreOffice
        if platform.system() == "Windows":
            raise RuntimeError(
                "Máy tính Windows hiện chưa cài đặt LibreOffice nên chưa thể chuyển đổi trực tiếp sang PDF.\n\n"
                "👉 Cách khắc phục nhanh:\n"
                "1. Tải và cài đặt miễn phí **LibreOffice** tại https://www.libreoffice.org/download/ (khuyên dùng cho cả Word và Excel).\n"
                "2. Hoặc cài thêm `pip install docx2pdf` nếu máy bạn đã có sẵn Microsoft Word (chỉ hỗ trợ file `.docx`).\n"
                "3. Khi triển khai lên **Streamlit Community Cloud**, hệ thống sẽ tự động cài LibreOffice từ file `packages.txt`."
            )

        raise RuntimeError(
            "Không tìm thấy LibreOffice trên hệ thống. "
            "Vui lòng cài đặt gói `libreoffice` (đã được khai báo sẵn trong `packages.txt` cho Streamlit Cloud)."
        )
