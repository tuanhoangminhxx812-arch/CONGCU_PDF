"""Module Làm sạch & Khử nhận dạng dữ liệu cho AI (100% OFFLINE).

Chức năng:
1. Trích xuất toàn bộ văn bản & bảng biểu từ PDF (gốc hoặc scan), Word (.docx), Excel (.xlsx)
   — loại bỏ hoàn toàn hình ảnh, chữ ký, con dấu đỏ.
2. Quét và thay thế dữ liệu nhạy cảm bằng Regex (CCCD/CMND, SĐT, Email, MST, STK)
   và danh sách từ khóa thủ công (tên đơn vị, cá nhân, địa chỉ...).
3. Xuất File 1 (File sạch .txt / .xlsx chuẩn định dạng Times New Roman 12) để đưa lên AI.
4. Xuất File 2 (Bảng ánh xạ giải mã .json / .xlsx) — CHỈ LƯU TẠI MÁY.
5. Khôi phục tên thật từ đoạn kết quả AI trả về bằng File bảng ánh xạ.
"""

from __future__ import annotations

import io
import json
import pathlib
import re
from typing import Any, Callable

try:
    import pymupdf as fitz
except ImportError:
    import fitz  # type: ignore

import openpyxl
import pdfplumber
from docx import Document
from docx.shared import Cm, Pt, RGBColor

from utils.excel_formatter import build_formatted_workbook
from utils.ocr_tools import ocr_image_to_text_offline, render_pdf_page_to_image
from utils.pdf_tools import validate_pdf_bytes

ProgressCallback = Callable[[float, str], None]

# ---------------------------------------------------------------------------
# Biểu thức Regex nhận diện dữ liệu nhạy cảm Việt Nam
# ---------------------------------------------------------------------------
_RE_EMAIL = re.compile(r"\b[A-Za-z0-9._%+\-]+@[A-Za-z0-9.\-]+\.[A-Za-z]{2,}\b")

# Mã số thuế: có ngữ cảnh MST hoặc dạng chuẩn 10 số - 3 số chi nhánh
_RE_MST_CTX = re.compile(
    r"(?i)((?:mã\s*số\s*thuế|mst)\s*[:.\-]?\s*)(\d{10}(?:\s*-\s*\d{3})?)\b"
)
_RE_MST_BRANCH = re.compile(r"(?<!\d)(\d{10}-\d{3})(?!\d)")

# Số tài khoản ngân hàng: có ngữ cảnh STK / Số tài khoản / TK
_RE_STK_CTX = re.compile(
    r"(?i)((?:số\s*tài\s*khoản|số\s*tk|stk|tài\s*khoản(?:\s*số)?|tk\s*ngân\s*hàng|tk)\s*[:.\-]?\s*)(\d[\d\s.\-]{5,18}\d)(?!\d)"
)

# Số điện thoại Việt Nam (di động 03x/05x/07x/08x/09x, cố định 02x, hoặc đầu +84/84)
_RE_PHONE = re.compile(
    r"(?<!\d)((?:\+84|84|0)(?:3[2-9]|5[25689]|7[06-9]|8[1-9]|9[0-9]|2[0-9])(?:[\s.\-]?\d){7,9})(?!\d)"
)

# CCCD/CMND: có ngữ cảnh rõ ràng (9 hoặc 12 số)
_RE_CCCD_CTX = re.compile(
    r"(?i)((?:cccd|cmnd|cmtnd|cmt|căn\s*cước(?:\s*công\s*dân)?|số\s*định\s*danh(?:\s*cá\s*nhân)?)\s*(?:số)?\s*[:.\-]?\s*)(\d{9}|\d{12})(?!\d)"
)
# CCCD 12 số đứng độc lập (bắt đầu bằng 0 theo mã tỉnh Việt Nam 001..096)
_RE_CCCD_12 = re.compile(r"(?<![\d.,])(0\d{11})(?![\d.,])")
# CMND 9 số đứng độc lập (không đứng cạnh dấu phân cách nghìn/thập phân của tiền tệ)
_RE_CMND_9 = re.compile(r"(?<![\d.,])([0-9]{9})(?![\d.,])")

# ---------------------------------------------------------------------------
# Nhận diện tự động 100% Offline: Tên đơn vị/công ty, Họ tên cá nhân, Địa chỉ
# ---------------------------------------------------------------------------
_RE_ADDRESS_CTX = re.compile(
    r"(?i)((?:địa\s*chỉ|trụ\s*sở(?:\s*chính)?|nơi\s*(?:thường\s*trú|cư\s*trú|ở))\s*[:]\s*)([^\n]{8,180})"
)

# Nhận diện tự động tên tổ chức / công ty / ngân hàng / cơ quan
_ORG_PREFIX_PAT = (
    r"(?:Ban\s+[Cc]hấp\s+hành\s+[Cc]ông\s+đoàn|"
    r"Tổng\s+[Cc]ông\s+ty|"
    r"Công\s+ty\s+(?:TNHH|Cổ\s+phần|CP|Điện\s+lực|Trách\s+nhiệm\s+hữu\s+hạn)|"
    r"Công\s+ty|"
    r"Tập\s+đoàn|"
    r"Công\s+đoàn|"
    r"Ngân\s+hàng\s+(?:TMCP|Thương\s+mại\s+Cổ\s+phần|Nông\s+nghiệp|Chính\s+sách)|"
    r"Ngân\s+hàng|"
    r"Tổng\s+Liên\s+đoàn|"
    r"Chi\s+nhánh|"
    r"Xí\s+nghiệp|"
    r"Nhà\s+thầu|"
    r"Hợp\s+tác\s+xã|"
    r"UBND|"
    r"Ủy\s+ban\s+[Nn]hân\s+dân)"
)
_ORG_STOP_WORDS = (
    r"(?=\s+(?:về\s+việc|v/v|trân\s+trọng|nộp|kính|mở\s+tại|tại|theo|căn\s+cứ|ngày|số\s+tài\s+khoản|"
    r"số\s+tk|stk|mst|mã\s+số|địa\s+chỉ|điện\s+thoại|để|cho|với|gửi|đề\s+nghị|thông\s+báo|nay|"
    r"đã|đang|sẽ|phối\s+hợp|chuyển\s+khoản|duyệt|thực\s+hiện|ban\s+hành)\b|[.,;:\n\(\)\[\]]|$)"
)
_RE_ORG_AUTO = re.compile(
    rf"(?i)\b({_ORG_PREFIX_PAT}(?:\s+[^\s.,;:\n\(\)\[\]]+){{1,12}}?){_ORG_STOP_WORDS}"
)
_RE_ORG_LABEL_CTX = re.compile(
    r"(?i)((?:tên\s*đơn\s*vị|đơn\s*vị\s*(?:thụ\s*hưởng|ban\s*hành|đề\s*nghị|nhận)?|tên\s*công\s*ty|nhà\s*thầu)\s*[:]\s*)([^\n.;]{4,120})"
)

# Danh sách họ phổ biến tại Việt Nam (dùng để nhận diện họ tên cá nhân 100% offline)
_VN_SURNAMES = {
    "Nguyễn", "Trần", "Lê", "Phạm", "Hoàng", "Huỳnh", "Phan", "Vũ", "Võ", "Đặng",
    "Bùi", "Đỗ", "Hồ", "Ngô", "Dương", "Lý", "Đào", "Đinh", "Lâm", "Phùng", "Mai",
    "Tô", "Trương", "Vương", "Tạ", "Trịnh", "Cao", "Đoàn", "Lương", "Châu", "Thái",
    "Tăng", "Quách", "Nghiêm", "Lưu", "Kiều", "Chu", "La", "Hà", "Tống", "Thạch",
    "Mạc", "Khổng", "Nông", "Bạch", "Quản", "Hứa", "Âu", "Lục", "Diệp", "Từ",
    "Trình", "Ninh", "Doãn", "Cù", "Đàm", "Thân", "Viên", "Biện", "Lữ", "Mạnh",
    "Triệu", "Lại", "Ngụy", "Thiều", "Tiêu", "Tôn", "Trầm", "Khưu", "Giang",
    "Văn", "Quang", "Thế", "Đức", "Minh", "Hồng", "Thanh", "Ngọc", "Kim",
}

# Các họ chắc chắn là họ người (để tách ranh giới khi nhiều tên đứng sát nhau không có dấu phẩy)
_STRONG_VN_SURNAMES = {
    "Nguyễn", "Trần", "Lê", "Phạm", "Hoàng", "Huỳnh", "Phan", "Vũ", "Võ", "Đặng",
    "Bùi", "Đỗ", "Hồ", "Ngô", "Dương", "Lý", "Đào", "Đinh", "Lâm", "Phùng", "Mai",
    "Tô", "Trương", "Vương", "Tạ", "Trịnh", "Cao", "Đoàn", "Lương", "Châu", "Thái",
    "Tăng", "Quách", "Nghiêm", "Lưu", "Kiều", "Chu", "Hà", "Tống", "Thạch", "Mạc",
    "Khổng", "Nông", "Bạch", "Quản", "Hứa", "Âu", "Lục", "Diệp", "Trình", "Ninh",
    "Doãn", "Đàm", "Thân", "Triệu", "Lại", "Tôn",
}

# Các từ viết hoa phổ biến KHÔNG phải thành phần tên người (tránh ẩn nhầm tiêu đề, địa danh, chức vụ)
_NON_NAME_WORDS = {
    "Cộng", "Hòa", "Hoà", "Xã", "Hội", "Chủ", "Nghĩa", "Việt", "Nam", "Độc", "Lập",
    "Tự", "Do", "Hạnh", "Phúc", "Thông", "Báo", "Quyết", "Định", "Giấy", "Đề", "Nghị",
    "Công", "Ty", "Tổng", "Đoàn", "Điện", "Lực", "Phòng", "Ban", "Sở", "Bộ", "Ngân",
    "Hàng", "Thương", "Mại", "Cổ", "Phần", "Đầu", "Tư", "Phát", "Triển", "Chi", "Nhánh",
    "Giám", "Đốc", "Phó", "Tịch", "Kế", "Toán", "Trưởng", "Thủ", "Quỹ", "Người", "Nhận",
    "Tiền", "Nộp", "Ký", "Họ", "Tên", "Đóng", "Dấu", "Phụ", "Trách", "Kèm", "Theo",
    "Ngày", "Tháng", "Năm", "Số", "Bằng", "Chữ", "Tỷ", "Giá", "Ngoại", "Tệ", "Quy", "Đổi",
    "Nơi", "Lưu", "Kính", "Gửi", "Căn", "Cứ", "Hình", "Thức", "Thanh", "Nội", "Dung",
    "Thời", "Gian", "Địa", "Chỉ", "Trân", "Trọng", "Đã", "Đủ", "Vũng", "Tàu", "Nội",
    "Nẵng", "Thơ", "Hải", "Dương", "Nai", "Bình", "Minh", "Hồ", "Chí", "Sài", "Gòn",
    "Đơn", "Vị", "Thụ", "Hưởng", "Tài", "Khoản", "Ghi", "Có", "Hồ", "Sơ", "Trích",
    "Quỹ", "Lương", "Đối", "Tượng", "Chú", "Kinh", "Phí", "Biên", "Bản", "Hợp", "Đồng",
    "Một", "Hai", "Ba", "Bốn", "Năm", "Sáu", "Bảy", "Tám", "Chín", "Mười", "Trăm", "Triệu", "Nghìn",
}

_VN_CAP_WORD = r"[A-ZÀÁÂÃÈÉÊÌÍÒÓÔÕÙÚĂĐĨŨƠƯẠẢẤẦẨẪẬẮẰẲẴẶẸẺẼẾỀỂỄỆỈỊỌỎỐỒỔỖỘỚỜỞỠỢỤỦỨỪỬỮỰỲỴÝỶỸ][a-zàáâãèéêìíòóôõùúăđĩũơưạảấầẩẫậắằẳẵặẹẻẽếềểễệỉịọỏốồổỗộớờởỡợụủứừửữựỳỵýỷỹ]+"
# Chỉ ghép các từ viết hoa trên CÙNG MỘT DÒNG ([ \t]+) để không bao giờ dính xuyên dòng
_RE_VN_CAP_SEQ = re.compile(rf"\b(?:{_VN_CAP_WORD})(?:[ \t]+{_VN_CAP_WORD}){{1,12}}\b")
_RE_PERSON_CTX = re.compile(
    rf"(?i)((?:(?:họ[ \t]*và[ \t]*tên(?:[ \t]*người[ \t]*(?:nhận|nộp)[ \t]*tiền)?|người[ \t]*(?:nhận|nộp|lập)[ \t]*(?:tiền|biểu)?)[ \t]*:[ \t]*|(?:ông|bà|đ/c|đồng[ \t]*chí)[ \t]*\.?[ \t]+))({_VN_CAP_WORD}(?:[ \t]+{_VN_CAP_WORD}){{1,3}})\b"
)

_ALLOWED_GIVEN_NAMES = {
    "Hải", "Minh", "Bình", "Dương", "Nam", "Phúc", "Thành", "Tâm", "Đức",
    "Thị", "Văn", "Ngọc", "Thanh", "Hồng", "Quang", "Quốc", "Tuấn", "Thu", "Anh",
}

# Từ khóa gợi ý phân loại khi người dùng nhập danh sách từ khóa thủ công
_ORG_CUES = (
    "công ty",
    "cty",
    "tổng công ty",
    "tập đoàn",
    "công đoàn",
    "ngân hàng",
    "nhà thầu",
    "ubnd",
    "sở ",
    "phòng ",
    "ban ",
    "chi nhánh",
    "đơn vị",
    "xí nghiệp",
    "trung tâm",
    "bệnh viện",
    "trường ",
    "hợp tác xã",
    "tnhh",
    "cổ phần",
    "cp ",
)
_ADDR_CUES = (
    "đường ",
    "phường ",
    "xã ",
    "quận ",
    "huyện ",
    "thị xã",
    "thành phố",
    "tp.",
    "tỉnh ",
    "số nhà",
    "khu phố",
    "tổ dân phố",
    "ấp ",
)

CATEGORY_LABELS = {
    "CCCD": "CCCD / CMND",
    "SDT": "Số điện thoại",
    "EMAIL": "Email",
    "MST": "Mã số thuế",
    "STK": "Số tài khoản ngân hàng",
    "DON_VI": "Đơn vị / Công ty",
    "CA_NHAN": "Họ tên cá nhân",
    "DIA_CHI": "Địa chỉ",
    "TU_KHOA": "Từ khóa khác",
}


def _classify_manual_keyword(raw_line: str) -> tuple[str, str]:
    """Phân loại 1 dòng từ khóa thủ công thành (nhóm, từ_khóa).

    Hỗ trợ tiền tố tùy chọn như:
      DON_VI: Công ty ABC
      CA_NHAN: Nguyễn Văn A
      DIA_CHI: 123 Lê Lợi
    Nếu không ghi tiền tố, tự động phân loại thông minh sang DON_VI / DIA_CHI / CA_NHAN.
    """
    line = raw_line.strip()
    prefix_match = re.match(r"^(DON_VI|CA_NHAN|DIA_CHI|TU_KHOA)\s*[:=]\s*(.+)$", line, flags=re.IGNORECASE)
    if prefix_match:
        return prefix_match.group(1).upper(), prefix_match.group(2).strip()

    lower = line.lower()
    if any(cue in lower for cue in _ORG_CUES):
        return "DON_VI", line
    if any(cue in lower for cue in _ADDR_CUES):
        return "DIA_CHI", line
    return "CA_NHAN", line


class SensitiveDataAnonymizer:
    """Bộ khử nhận dạng dữ liệu nhạy cảm nhất quán trên toàn bộ các file tải lên."""

    def __init__(
        self,
        manual_keywords: list[str] | None = None,
        mask_cccd: bool = True,
        mask_phone: bool = True,
        mask_email: bool = True,
        mask_mst: bool = True,
        mask_stk: bool = True,
        mask_org: bool = True,
        mask_person: bool = True,
        mask_address: bool = True,
    ) -> None:
        self.mask_cccd = mask_cccd
        self.mask_phone = mask_phone
        self.mask_email = mask_email
        self.mask_mst = mask_mst
        self.mask_stk = mask_stk
        self.mask_org = mask_org
        self.mask_person = mask_person
        self.mask_address = mask_address

        self._counters: dict[str, int] = {}
        self._key_to_token: dict[tuple[str, str], str] = {}
        self._records: dict[str, dict[str, Any]] = {}

        # Chuẩn bị danh sách từ khóa thủ công (sắp xếp dài nhất trước để tránh thay thế cắt ngang)
        parsed_manual: list[tuple[str, str]] = []
        for raw in manual_keywords or []:
            cleaned = raw.strip()
            if cleaned:
                parsed_manual.append(_classify_manual_keyword(cleaned))
        parsed_manual.sort(key=lambda item: len(item[1]), reverse=True)
        self._manual_entries = parsed_manual

    def _mask_vietnamese_names_in_sequence(self, seq_text: str) -> str:
        """Tách và ẩn tự động một hoặc nhiều họ tên Việt Nam đứng liền nhau (VD: 'Trần Thanh Hải Trần Thị Thu Hoàng Minh Tuấn')."""
        tokens = seq_text.split()
        out: list[str] = []
        i = 0
        n = len(tokens)

        while i < n:
            word = tokens[i]
            # Bắt đầu tên người khi gặp họ phổ biến Việt Nam và không nằm trong cụm địa danh/tiêu đề
            if word in _STRONG_VN_SURNAMES and i + 1 < n:
                # Loại trừ cụm cố định như "Hồ Chí Minh", "Hồ Sơ"
                if word == "Hồ" and tokens[i + 1] in ("Chí", "Sơ"):
                    out.append(word)
                    i += 1
                    continue

                # Thu thập tối đa 3 từ tiếp theo (tổng 2..4 từ cho 1 họ tên Việt Nam)
                name_parts = [word]
                j = i + 1
                while j < n and len(name_parts) < 4:
                    w_next = tokens[j]
                    # Nếu đã có ít nhất 2 từ và từ tiếp theo là một họ mạnh bắt đầu tên người MỚI (còn >=1 từ sau nó)
                    next_after_valid = (j + 1 < n) and (
                        tokens[j + 1] not in _NON_NAME_WORDS or tokens[j + 1] in _ALLOWED_GIVEN_NAMES
                    )
                    if len(name_parts) >= 2 and w_next in _STRONG_VN_SURNAMES and next_after_valid:
                        break
                    # Dừng nếu gặp từ rõ ràng là danh từ hành chính/chức vụ/tiêu đề
                    if w_next in _NON_NAME_WORDS and w_next not in _ALLOWED_GIVEN_NAMES:
                        break
                    name_parts.append(w_next)
                    j += 1

                if len(name_parts) >= 2:
                    # Kiểm tra tránh ẩn nhầm địa danh 2 từ phổ biến như "Vũng Tàu", "Hà Nội", "Hồ Chí"
                    candidate = " ".join(name_parts)
                    if candidate not in {"Hà Nội", "Hải Phòng", "Hải Dương", "Hồ Chí", "Đà Nẵng", "Vũng Tàu", "Bình Dương", "Đồng Nai", "Cần Thơ", "Thái Nguyên", "Thái Bình", "Lâm Đồng", "Cao Bằng", "Bắc Ninh", "Bắc Giang", "Quảng Ninh", "Quảng Nam", "Quảng Ngãi", "Phú Thọ", "Phú Yên", "Hòa Bình", "Trà Vinh", "Vĩnh Long", "Tiền Giang", "Hậu Giang", "Kiên Giang", "An Giang", "Bến Tre", "Long An", "Tây Ninh"}:
                        out.append(self._get_or_create_token("CA_NHAN", candidate))
                        i = j
                        continue

            out.append(word)
            i += 1

        return " ".join(out)

    def _get_or_create_token(self, category: str, original_value: str) -> str:
        """Trả về mã giả ổn định (VD: [CCCD_1], [DON_VI_1]) cho cùng một giá trị thật."""
        norm_key = (category, re.sub(r"\s+", " ", original_value.strip()).lower())
        if norm_key in self._key_to_token:
            token = self._key_to_token[norm_key]
            self._records[token]["count"] += 1
            return token

        self._counters[category] = self._counters.get(category, 0) + 1
        token = f"[{category}_{self._counters[category]}]"
        self._key_to_token[norm_key] = token
        self._records[token] = {
            "token": token,
            "category": category,
            "category_label": CATEGORY_LABELS.get(category, category),
            "original": original_value.strip(),
            "count": 1,
        }
        return token

    def anonymize_text(self, text: str) -> str:
        """Làm sạch và thay thế toàn bộ thông tin nhạy cảm trong một chuỗi văn bản."""
        if not text:
            return ""

        result = str(text)

        # 1. Từ khóa thủ công (ưu tiên cao nhất, dài nhất trước)
        for category, keyword in self._manual_entries:
            pattern = re.compile(re.escape(keyword), flags=re.IGNORECASE)

            def _replace_manual(match: re.Match, cat: str = category, kw: str = keyword) -> str:
                return self._get_or_create_token(cat, kw)

            result = pattern.sub(_replace_manual, result)

        # 2. Email
        if self.mask_email:
            result = _RE_EMAIL.sub(
                lambda m: self._get_or_create_token("EMAIL", m.group(0)),
                result,
            )

        # 3. Mã số thuế (MST)
        if self.mask_mst:
            result = _RE_MST_CTX.sub(
                lambda m: m.group(1) + self._get_or_create_token("MST", m.group(2)),
                result,
            )
            result = _RE_MST_BRANCH.sub(
                lambda m: self._get_or_create_token("MST", m.group(1)),
                result,
            )

        # 4. Số tài khoản ngân hàng (STK)
        if self.mask_stk:
            def _replace_stk(match: re.Match) -> str:
                prefix, candidate = match.group(1), match.group(2).strip()
                digits = re.sub(r"\D", "", candidate)
                if 6 <= len(digits) <= 18:
                    return prefix + self._get_or_create_token("STK", candidate)
                return match.group(0)

            result = _RE_STK_CTX.sub(_replace_stk, result)

        # 5. Số điện thoại (SĐT)
        if self.mask_phone:
            def _replace_phone(match: re.Match) -> str:
                candidate = match.group(1).strip()
                digits = re.sub(r"\D", "", candidate)
                if (digits.startswith("0") and 10 <= len(digits) <= 11) or (
                    digits.startswith("84") and 11 <= len(digits) <= 12
                ):
                    return self._get_or_create_token("SDT", candidate)
                return match.group(0)

            result = _RE_PHONE.sub(_replace_phone, result)

        # 6. Số CCCD / CMND (9-12 chữ số)
        if self.mask_cccd:
            result = _RE_CCCD_CTX.sub(
                lambda m: m.group(1) + self._get_or_create_token("CCCD", m.group(2)),
                result,
            )
            result = _RE_CCCD_12.sub(
                lambda m: self._get_or_create_token("CCCD", m.group(1)),
                result,
            )
            result = _RE_CMND_9.sub(
                lambda m: self._get_or_create_token("CCCD", m.group(1)),
                result,
            )

        # 7. Địa chỉ (tự động theo nhãn "Địa chỉ:", "Trụ sở:")
        if self.mask_address:
            def _replace_addr(match: re.Match) -> str:
                val = match.group(2).strip()
                if len(val) >= 6 and not val.startswith("["):
                    return match.group(1) + self._get_or_create_token("DIA_CHI", val)
                return match.group(0)

            result = _RE_ADDRESS_CTX.sub(_replace_addr, result)

        # 8. Tên công ty / đơn vị / tổ chức / ngân hàng (tự động)
        if self.mask_org:
            def _replace_org_label(match: re.Match) -> str:
                val = match.group(2).strip()
                if len(val) >= 4 and not val.startswith("["):
                    return match.group(1) + self._get_or_create_token("DON_VI", val)
                return match.group(0)

            result = _RE_ORG_LABEL_CTX.sub(_replace_org_label, result)

            def _replace_org_auto(match: re.Match) -> str:
                val = match.group(1).strip()
                if len(val) >= 8 and "[" not in val:
                    return self._get_or_create_token("DON_VI", val)
                return match.group(0)

            result = _RE_ORG_AUTO.sub(_replace_org_auto, result)

        # 9. Họ tên cá nhân Việt Nam (tự động theo ngữ cảnh & từ điển họ Việt Nam)
        if self.mask_person:
            def _replace_person_ctx(match: re.Match) -> str:
                val = match.group(2).strip()
                words = val.split()
                if len(words) >= 2 and not all(w in _NON_NAME_WORDS for w in words):
                    return match.group(1) + self._get_or_create_token("CA_NHAN", val)
                return match.group(0)

            result = _RE_PERSON_CTX.sub(_replace_person_ctx, result)
            result = _RE_VN_CAP_SEQ.sub(
                lambda m: self._mask_vietnamese_names_in_sequence(m.group(0)),
                result,
            )

        return result

    def anonymize_table(self, rows: list[list[Any]]) -> list[list[Any]]:
        """Làm sạch toàn bộ các ô trong một bảng dữ liệu."""
        cleaned_rows: list[list[Any]] = []
        for row in rows:
            cleaned_row = []
            for cell in row:
                if cell is None:
                    cleaned_row.append("")
                elif isinstance(cell, (int, float)) and not isinstance(cell, bool):
                    # Kiểm tra xem số nguyên có nằm trong nhóm CCCD/SĐT/MST không
                    s = str(int(cell)) if float(cell).is_integer() else str(cell)
                    masked = self.anonymize_text(s)
                    cleaned_row.append(masked if masked != s else cell)
                else:
                    cleaned_row.append(self.anonymize_text(str(cell)))
            cleaned_rows.append(cleaned_row)
        return cleaned_rows

    def get_mapping_records(self) -> list[dict[str, Any]]:
        """Trả về danh sách bảng ánh xạ giải mã (sắp xếp theo nhóm và mã)."""
        return list(self._records.values())

    def get_summary_counts(self) -> dict[str, int]:
        """Thống kê số lượng mục đã ẩn theo từng nhóm."""
        summary: dict[str, int] = {}
        for rec in self._records.values():
            cat = rec["category"]
            summary[cat] = summary.get(cat, 0) + rec["count"]
        return summary


# ---------------------------------------------------------------------------
# Trích xuất nội dung sạch (KHÔNG hình ảnh, KHÔNG chữ ký, KHÔNG con dấu)
# ---------------------------------------------------------------------------
def _extract_from_pdf(
    file_bytes: bytes,
    filename: str,
    ocr_engine: str = "auto",
) -> tuple[str, list[tuple[str, list[list[Any]]]]]:
    """Trích xuất văn bản và bảng biểu từ PDF (tự động OCR offline nếu trang là ảnh scan)."""
    is_valid, _, err = validate_pdf_bytes(file_bytes)
    if not is_valid:
        raise ValueError(f"File '{filename}': {err}")

    text_parts: list[str] = []
    tables_out: list[tuple[str, list[list[Any]]]] = []
    stem = pathlib.Path(filename).stem

    with pdfplumber.open(io.BytesIO(file_bytes)) as pdf, fitz.open(
        stream=file_bytes, filetype="pdf"
    ) as fitz_doc:
        for idx, page in enumerate(pdf.pages):
            page_text = (page.extract_text() or "").strip()
            page_tables = page.extract_tables() or []

            # Nếu trang không có lớp chữ (PDF scan) -> tự động OCR offline
            if len(page_text) < 15 and not page_tables:
                img = render_pdf_page_to_image(fitz_doc, idx, dpi=220)
                page_text = ocr_image_to_text_offline(img, engine=ocr_engine)

            if page_text:
                text_parts.append(f"--- Trang {idx + 1} ---\n{page_text}")

            for t_idx, tbl in enumerate(page_tables, start=1):
                cleaned = [
                    [(c.strip() if isinstance(c, str) else "") for c in row]
                    for row in tbl
                    if row is not None and any((c or "").strip() for c in row)
                ]
                if cleaned:
                    sheet_name = f"{stem[:15]}_T{idx + 1}_B{t_idx}"
                    tables_out.append((sheet_name, cleaned))

    return "\n\n".join(text_parts), tables_out


def _extract_from_docx(
    file_bytes: bytes,
    filename: str,
) -> tuple[str, list[tuple[str, list[list[Any]]]]]:
    """Trích xuất chỉ văn bản và bảng từ Word (.docx), loại bỏ hoàn toàn ảnh/chữ ký/con dấu."""
    doc = Document(io.BytesIO(file_bytes))
    stem = pathlib.Path(filename).stem

    paragraphs = [p.text.strip() for p in doc.paragraphs if p.text and p.text.strip()]
    tables_out: list[tuple[str, list[list[Any]]]] = []

    for t_idx, tbl in enumerate(doc.tables, start=1):
        rows: list[list[str]] = []
        for row in tbl.rows:
            row_vals = [cell.text.strip() for cell in row.cells]
            if any(v != "" for v in row_vals):
                rows.append(row_vals)
        if rows:
            tables_out.append((f"{stem[:18]}_Bang_{t_idx}", rows))
            # Đưa thêm dạng text ngăn cách bằng " | " vào bản preview .txt
            paragraphs.append(
                f"[Bảng {t_idx}]\n" + "\n".join(" | ".join(r) for r in rows)
            )

    return "\n\n".join(paragraphs), tables_out


def _extract_from_xlsx(
    file_bytes: bytes,
    filename: str,
) -> tuple[str, list[tuple[str, list[list[Any]]]]]:
    """Trích xuất chỉ dữ liệu chữ và số từ Excel (.xlsx), bỏ qua hình ảnh/drawing."""
    wb = openpyxl.load_workbook(io.BytesIO(file_bytes), data_only=True)
    text_parts: list[str] = []
    tables_out: list[tuple[str, list[list[Any]]]] = []

    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        rows: list[list[Any]] = []
        for row in ws.iter_rows(values_only=True):
            row_list = ["" if v is None else v for v in row]
            if any(str(v).strip() != "" for v in row_list):
                rows.append(row_list)
        if rows:
            tables_out.append((sheet_name, rows))
            lines = [" | ".join(str(v).strip() for v in r) for r in rows]
            text_parts.append(f"=== Sheet: {sheet_name} ===\n" + "\n".join(lines))

    return "\n\n".join(text_parts), tables_out


def process_files_for_ai_offline(
    files: list[tuple[str, bytes]],
    manual_keywords: list[str] | None = None,
    mask_cccd: bool = True,
    mask_phone: bool = True,
    mask_email: bool = True,
    mask_mst: bool = True,
    mask_stk: bool = True,
    mask_org: bool = True,
    mask_person: bool = True,
    mask_address: bool = True,
    ocr_engine: str = "auto",
    progress_callback: ProgressCallback | None = None,
) -> dict[str, Any]:
    """Xử lý 1 hoặc nhiều file (PDF/Word/Excel) để làm sạch & khử nhận dạng 100% offline.

    Trả về dict gồm:
      - clean_text: str (nội dung sạch tổng hợp để xem trước & xuất .txt)
      - clean_txt_bytes: bytes
      - clean_xlsx_bytes: bytes (chuẩn Times New Roman 12, auto-fit, định dạng số)
      - mapping_records: list[dict]
      - mapping_json_bytes: bytes
      - mapping_xlsx_bytes: bytes
      - summary_counts: dict[str, int]
      - total_masked: int
    """
    if not files:
        raise ValueError("Vui lòng tải lên ít nhất 1 file (PDF, Word hoặc Excel).")

    anonymizer = SensitiveDataAnonymizer(
        manual_keywords=manual_keywords,
        mask_cccd=mask_cccd,
        mask_phone=mask_phone,
        mask_email=mask_email,
        mask_mst=mask_mst,
        mask_stk=mask_stk,
        mask_org=mask_org,
        mask_person=mask_person,
        mask_address=mask_address,
    )

    clean_text_blocks: list[str] = []
    clean_excel_sheets: list[tuple[str, list[list[Any]]]] = []

    total_files = len(files)
    for idx, (filename, data) in enumerate(files, start=1):
        if progress_callback:
            progress_callback(
                (idx - 1) / total_files,
                f"Đang trích xuất & làm sạch file {idx}/{total_files}: {filename}...",
            )

        ext = pathlib.Path(filename).suffix.lower()
        if ext == ".pdf":
            raw_text, raw_tables = _extract_from_pdf(data, filename, ocr_engine=ocr_engine)
        elif ext == ".docx":
            raw_text, raw_tables = _extract_from_docx(data, filename)
        elif ext == ".xlsx":
            raw_text, raw_tables = _extract_from_xlsx(data, filename)
        elif ext == ".txt":
            raw_text = data.decode("utf-8", errors="replace")
            raw_tables = []
        else:
            raise ValueError(
                f"Định dạng file '{filename}' chưa được hỗ trợ. Vui lòng dùng .pdf, .docx, .xlsx hoặc .txt."
            )

        masked_text = anonymizer.anonymize_text(raw_text)
        clean_text_blocks.append(f"================ FILE: {filename} ================\n{masked_text}")

        if raw_tables:
            for sheet_name, rows in raw_tables:
                clean_excel_sheets.append((sheet_name, anonymizer.anonymize_table(rows)))
        else:
            # Nếu file chỉ có văn bản (không có bảng), đưa các dòng sạch vào 1 sheet Excel
            lines = [[line] for line in masked_text.splitlines() if line.strip()]
            if lines:
                stem = pathlib.Path(filename).stem[:25]
                clean_excel_sheets.append((stem or f"File_{idx}", [["Nội dung đã làm sạch"]] + lines))

    if progress_callback:
        progress_callback(0.92, "Đang tạo File sạch và File bảng ánh xạ giải mã...")

    full_clean_text = "\n\n".join(clean_text_blocks).strip()
    clean_txt_bytes = full_clean_text.encode("utf-8")
    clean_xlsx_bytes = build_formatted_workbook(
        clean_excel_sheets or [("Noi_dung_sach", [["Nội dung"], [full_clean_text]])]
    )

    records = anonymizer.get_mapping_records()
    summary = anonymizer.get_summary_counts()
    total_masked = sum(summary.values())

    # File 2: Bảng ánh xạ giải mã (.json và .xlsx)
    mapping_payload = {
        "luu_y_bao_mat": "CHI LUU FILE NAY TREN MAY TINH CA NHAN - TUYET DOI KHONG TAI LEN AI",
        "mapping": {rec["token"]: rec["original"] for rec in records},
        "details": records,
    }
    mapping_json_bytes = json.dumps(mapping_payload, ensure_ascii=False, indent=2).encode("utf-8")

    mapping_rows: list[list[Any]] = [
        ["Mã giả (trên AI)", "Thông tin thật", "Loại dữ liệu", "Số lần xuất hiện"]
    ]
    for rec in records:
        mapping_rows.append(
            [rec["token"], rec["original"], rec["category_label"], rec["count"]]
        )
    if len(mapping_rows) == 1:
        mapping_rows.append(["(Không có)", "Không phát hiện dữ liệu nhạy cảm nào", "", 0])

    mapping_xlsx_bytes = build_formatted_workbook([("Bang_anh_xa_giai_ma", mapping_rows)])

    if progress_callback:
        progress_callback(1.0, "Hoàn tất làm sạch & khử nhận dạng 100% Offline!")

    return {
        "clean_text": full_clean_text,
        "clean_txt_bytes": clean_txt_bytes,
        "clean_xlsx_bytes": clean_xlsx_bytes,
        "mapping_records": records,
        "mapping_json_bytes": mapping_json_bytes,
        "mapping_xlsx_bytes": mapping_xlsx_bytes,
        "summary_counts": summary,
        "total_masked": total_masked,
    }


# ---------------------------------------------------------------------------
# Khôi phục tên thật từ kết quả AI trả về (100% OFFLINE)
# ---------------------------------------------------------------------------
def load_mapping_from_bytes(file_bytes: bytes, filename: str) -> dict[str, str]:
    """Đọc file bảng ánh xạ giải mã (.json hoặc .xlsx) thành dict {mã_giả: tên_thật}."""
    ext = pathlib.Path(filename).suffix.lower()

    if ext == ".json":
        try:
            data = json.loads(file_bytes.decode("utf-8"))
        except Exception as exc:
            raise ValueError(f"File JSON bảng ánh xạ không hợp lệ: {exc}") from exc

        if isinstance(data, dict) and isinstance(data.get("mapping"), dict):
            return {str(k).strip(): str(v) for k, v in data["mapping"].items() if str(k).strip()}
        if isinstance(data, dict):
            return {
                str(k).strip(): str(v)
                for k, v in data.items()
                if str(k).strip().startswith("[") and isinstance(v, str)
            }
        raise ValueError("Cấu trúc file JSON bảng ánh xạ không đúng định dạng.")

    if ext == ".xlsx":
        wb = openpyxl.load_workbook(io.BytesIO(file_bytes), data_only=True)
        ws = wb.active
        mapping: dict[str, str] = {}
        for row_idx, row in enumerate(ws.iter_rows(values_only=True), start=1):
            if row_idx == 1:
                continue  # Bỏ qua dòng tiêu đề
            if not row or len(row) < 2:
                continue
            token = str(row[0] or "").strip()
            real_val = str(row[1] or "").strip()
            if token and token != "(Không có)" and real_val:
                mapping[token] = real_val
        if not mapping:
            raise ValueError("Không tìm thấy cặp mã giả - thông tin thật nào trong file Excel ánh xạ.")
        return mapping

    raise ValueError("Vui lòng tải lên File bảng ánh xạ định dạng `.json` hoặc `.xlsx`.")


def restore_text_with_mapping(
    ai_text: str,
    token_to_real: dict[str, str],
) -> tuple[str, int]:
    """Đổi ngược toàn bộ mã giả ([DON_VI_1], [CA_NHAN_1], [CCCD_1]...) về lại tên thật."""
    if not ai_text or not ai_text.strip():
        raise ValueError("Vui lòng dán đoạn văn bản kết quả từ AI cần khôi phục.")
    if not token_to_real:
        raise ValueError("Bảng ánh xạ giải mã đang rỗng.")

    restored = ai_text
    total_replaced = 0

    # Thay mã dài hơn trước để tránh [CCCD_1] ghi đè nhầm vào [CCCD_10]
    for token in sorted(token_to_real.keys(), key=len, reverse=True):
        real_val = token_to_real[token]
        pattern = re.compile(re.escape(token), flags=re.IGNORECASE)
        restored, count = pattern.subn(lambda _m, rv=real_val: rv, restored)
        total_replaced += count

    return restored, total_replaced


def export_restored_docx(restored_text: str) -> bytes:
    """Xuất đoạn văn bản đã khôi phục tên thật ra file Word (.docx) chuẩn Times New Roman 12."""
    doc = Document()
    for section in doc.sections:
        section.page_width = Cm(21.0)
        section.page_height = Cm(29.7)
        section.top_margin = Cm(2.0)
        section.bottom_margin = Cm(2.0)
        section.left_margin = Cm(3.0)
        section.right_margin = Cm(2.0)

    for line in restored_text.splitlines():
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(4)
        p.paragraph_format.line_spacing = 1.15
        run = p.add_run(line)
        run.font.name = "Times New Roman"
        run.font.size = Pt(12)
        run.font.color.rgb = RGBColor(0, 0, 0)

    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue()
