# -*- coding: utf-8 -*-
"""
tms_parser.py
-------------
Bộ đọc & chuẩn hóa dữ liệu cho:
1. Sổ Tổng Quan hệ thống TMS (.xls, .xlsx, XML, HTML, CSV)
2. Bảng kê nghĩa vụ & chứng từ nộp tiền (Tab 2 tính TCN theo bảng kê)

Tuân thủ 100% quy tắc chuẩn hóa từ TOOL-KX_TCN & tax_xml_to_excel:
- Nhận diện linh hoạt dòng tiêu đề & cột (TMS chuẩn, TMS có STT, bảng kê tự lập).
- Parse kỳ báo cáo chính xác: '2001'..'2012' -> tháng 01..12/2020; '24Q1' -> Q1/2024; '24CN' -> Năm 2024.
- Xử lý làm sạch giao dịch TMS: loại bỏ bù trừ nội bộ (BT/HB) & cặp hủy chứng từ (HC theo sochungtubutru) cho luồng TCN,
  đồng thời giữ nguyên toàn bộ giao dịch thô cho luồng QHNS & DoiChieu_QHNS (đảm bảo đối chiếu 0 đồng).
"""

from __future__ import annotations

import calendar
import datetime
import re
import unicodedata
from dataclasses import dataclass, field
from typing import Any, Dict, List, Optional, Sequence, Tuple

from tabular_reader import read_tabular_sheets


TIEU_MUC_NAMES: Dict[str, str] = {
    "1001": "Thuế TNCN từ tiền lương, tiền công",
    "1003": "Thuế TNCN từ hoạt động SXKD cá nhân",
    "1004": "Thuế TNCN từ đầu tư vốn",
    "1005": "Thuế TNCN từ chuyển nhượng vốn",
    "1006": "Thuế TNCN từ chuyển nhượng BĐS",
    "1007": "Thuế TNCN từ trúng thưởng",
    "1008": "Thuế TNCN từ bản quyền, nhượng quyền TM",
    "1015": "Thuế TNCN từ chuyển nhượng chứng khoán",
    "1052": "Thuế TNDN (SXKD trong nước)",
    "1053": "Thuế TNDN từ hoạt động chuyển nhượng BĐS",
    "1056": "Thuế TNDN của nhà thầu nước ngoài",
    "1701": "Thuế GTGT hàng SXKD trong nước",
    "1702": "Thuế GTGT hàng nhập khẩu",
    "1704": "Thuế GTGT của nhà thầu nước ngoài",
    "1705": "Thuế GTGT vãng lai ngoại tỉnh",
    "1801": "Lệ phí môn bài bậc 1 (cũ)",
    "1802": "Lệ phí môn bài bậc 2 (cũ)",
    "1803": "Lệ phí môn bài bậc 3 (cũ)",
    "1804": "Lệ phí môn bài bậc 4 (cũ)",
    "2862": "Lệ phí môn bài bậc 1",
    "2863": "Lệ phí môn bài bậc 2",
    "2864": "Lệ phí môn bài bậc 3",
    "4254": "Phạt vi phạm hành chính về thuế",
    "4268": "Phạt khai sai / trốn thuế",
    "4272": "Tiền chậm nộp phạt vi phạm hành chính",
    "4917": "Tiền chậm nộp thuế TNCN",
    "4918": "Tiền chậm nộp thuế TNDN",
    "4931": "Tiền chậm nộp thuế GTGT",
    "4944": "Tiền chậm nộp khoản thu khác (LPMB)",
}

# Nhóm ký hiệu giao dịch thanh toán / chứng từ nộp tiền / hoàn trả
PAYMENT_GD_CODES = frozenset({"C1", "C2", "C3", "C5", "C8", "CT", "GNT", "NT", "HC"})

# Nhóm ký hiệu bù trừ nội bộ (luôn bỏ qua khi trích xuất & tính TCN / QHNS)
INTERNAL_OFFSET_GD_CODES = frozenset({"BT", "HB"})

# Nhóm ký hiệu phát sinh nghĩa vụ phải nộp
OBLIGATION_GD_CODES = frozenset({
    "TK", "TQ", "QT", "TH", "PP", "DK", "BS", "QD",
    "P1", "P2", "P3", "P4", "P5", "P6", "P7", "P8",
    "RV", "CD", "DP", "KH", "X1",
})

# Tiểu mục tiền phạt / tiền chậm nộp — mặc định KHÔNG tính tiền chậm nộp chồng lên tiền phạt/TCN
EXEMPT_TCN_TIEU_MUC = frozenset({"4254", "4268", "4272", "4917", "4918", "4931", "4944"})

# Ánh xạ tiểu mục thuế gốc -> tiểu mục Tiền chậm nộp tương ứng trên TMS (để đối chiếu)
TAX_TO_TCN_TIEU_MUC: Dict[str, str] = {
    "1701": "4931",
    "1704": "4931",
    "1705": "4931",
    "1052": "4918",
    "1053": "4918",
    "1056": "4918",
    "1001": "4917",
    "1003": "4917",
    "1004": "4917",
    "1005": "4917",
    "1015": "4917",
    "2862": "4944",
    "2863": "4944",
    "2864": "4944",
}


@dataclass
class TmsTransaction:
    """Một dòng giao dịch chuẩn hóa từ Sổ Tổng Quan TMS hoặc Bảng kê."""

    row_index: int
    cqt: str = ""
    cqt_raw: str = ""
    mst: str = ""
    so_he_thong: str = ""
    tieu_muc: str = ""
    mo_ta: str = ""
    giao_dich: str = ""
    ky_thue: str = ""
    ky_year: Optional[int] = None
    so_tien: float = 0.0
    tong_tien: float = 0.0
    han_nop: Optional[datetime.date] = None
    ngay_ht: Optional[datetime.date] = None
    ht_year: Optional[int] = None
    no_co: str = ""
    so_chung_tu_bu_tru: str = ""
    source: str = "TMS"  # "TMS" hoặc "BANGKE"
    ht_cham: bool = False
    ngay_ht_cham: int = 0
    extra: Dict[str, Any] = field(default_factory=dict)

    def to_qhns_dict(self) -> Dict[str, Any]:
        """Chuyển sang dict chuẩn tương thích hoàn toàn với engine QHNS."""
        ngay_ht_dt = (
            datetime.datetime(self.ngay_ht.year, self.ngay_ht.month, self.ngay_ht.day)
            if self.ngay_ht
            else None
        )
        return {
            "row": self.row_index,
            "cqt": self.cqt,
            "cqt_raw": self.cqt_raw,
            "mst": self.mst,
            "ky": self.ky_thue,
            "ky_year": self.ky_year,
            "gd": self.giao_dich,
            "tm": self.tieu_muc,
            "so_tien": float(self.so_tien),
            "ngay_ht": ngay_ht_dt,
            "ht_year": self.ht_year or (self.ngay_ht.year if self.ngay_ht else None),
            "no_co": self.no_co,
            "mo_ta": self.mo_ta,
            "han_nop": self.han_nop,
            "so_he_thong": self.so_he_thong,
        }


@dataclass
class ParsedTmsWorkbook:
    """Kết quả đọc 1 file Sổ Tổng Quan TMS hoặc Bảng kê."""

    file_path: str
    sheet_name: str
    mst: str = ""
    ten_nnt: str = ""
    header_row: int = 1
    raw_rows: List[List[Any]] = field(default_factory=list)
    transactions: List[TmsTransaction] = field(default_factory=list)
    cqt_list: List[str] = field(default_factory=list)
    tieu_muc_list: List[str] = field(default_factory=list)
    c2_is_negative: bool = True


def _norm_text(val: Any) -> str:
    if val is None:
        return ""
    s = unicodedata.normalize("NFC", str(val).strip().lower())
    return re.sub(r"\s+", " ", s)


def _strip_accents(s: str) -> str:
    s_nfd = unicodedata.normalize("NFD", s)
    out = "".join(ch for ch in s_nfd if unicodedata.category(ch) != "Mn")
    return out.replace("đ", "d").replace("Đ", "D")


def normalize_cqt(val: Any) -> str:
    """Chuẩn hóa mã Cơ quan thuế (VD: 7901, 7901.0, '7901 - Cục Thuế...' -> '7901')."""
    if val is None:
        return ""
    if isinstance(val, (int, float)) and not isinstance(val, bool):
        if float(val).is_integer():
            return str(int(val))
        return str(val).strip()
    s = str(val).strip()
    if not s:
        return ""
    m = re.match(r"^(\d{3,6})\b", s)
    if m:
        return m.group(1)
    return s.upper()


def normalize_tieu_muc(val: Any) -> str:
    if val is None:
        return ""
    if isinstance(val, (int, float)) and not isinstance(val, bool):
        if float(val).is_integer():
            return str(int(val))
    s = str(val).strip()
    if s.endswith(".0") and s[:-2].isdigit():
        s = s[:-2]
    m = re.match(r"^(\d{4})\b", s)
    return m.group(1) if m else s


def parse_number(val: Any) -> Optional[float]:
    if val is None or isinstance(val, bool):
        return None
    if isinstance(val, (int, float)):
        return float(val)
    s = str(val).strip()
    if not s or s in ("-", "--"):
        return None
    # Hỗ trợ số âm đặt trong ngoặc đơn (1,000)
    neg = False
    if s.startswith("(") and s.endswith(")"):
        neg = True
        s = s[1:-1].strip()
    s = s.replace(" ", "").replace("\u00a0", "")
    # Phân biệt dấu phẩy ngàn vs dấu chấm ngàn
    if "," in s and "." in s:
        if s.rfind(",") > s.rfind("."):
            s = s.replace(".", "").replace(",", ".")
        else:
            s = s.replace(",", "")
    elif "," in s:
        parts = s.split(",")
        if len(parts) > 1 and all(len(p) == 3 for p in parts[1:]):
            s = "".join(parts)
        else:
            s = s.replace(",", ".")
    elif "." in s:
        parts = s.split(".")
        if len(parts) > 2 or (len(parts) == 2 and len(parts[1]) == 3 and len(parts[0].lstrip("-")) <= 3):
            s = "".join(parts)
    try:
        num = float(s)
        return -abs(num) if neg else num
    except ValueError:
        return None


def parse_date(val: Any) -> Optional[datetime.date]:
    if val is None or val == "":
        return None
    if isinstance(val, datetime.datetime):
        return val.date()
    if isinstance(val, datetime.date):
        return val
    if isinstance(val, (int, float)) and not isinstance(val, bool):
        # Excel serial date (hợp lệ trong khoảng 1990..2099)
        if 32874 <= val <= 73050:
            try:
                return datetime.date(1899, 12, 30) + datetime.timedelta(days=int(val))
            except Exception:
                return None
        return None
    s = str(val).strip()
    if not s:
        return None
    s10 = s[:10]
    for fmt in ("%d/%m/%Y", "%Y-%m-%d", "%d-%m-%Y", "%Y/%m/%d", "%d.%m.%Y"):
        try:
            return datetime.datetime.strptime(s10, fmt).date()
        except ValueError:
            pass
    # Thử dd/mm/yyyy với 1 chữ số ngày/tháng
    m = re.match(r"^(\d{1,2})[/.\-](\d{1,2})[/.\-](20\d{2}|19\d{2})", s)
    if m:
        try:
            return datetime.date(int(m.group(3)), int(m.group(2)), int(m.group(1)))
        except ValueError:
            return None
    return None


def extract_ky_year(ky_val: Any, ngay_ht: Optional[datetime.date] = None) -> Optional[int]:
    """
    Trích xuất năm dương lịch của Kỳ báo cáo:
    - '2001'..'2012' -> 2020 (YY=20, MM=01..12)
    - '1912' -> 2019, '19CN' -> 2019, '16Q1' -> 2016
    - '01/2021', 'Q1/2021', '2021' -> 2021
    """
    if isinstance(ky_val, (datetime.datetime, datetime.date)):
        return ky_val.year
    if ky_val is not None:
        if isinstance(ky_val, float) and ky_val.is_integer():
            s = str(int(ky_val))
        else:
            s = str(ky_val).strip().upper()
            if s.endswith(".0") and s[:-2].isdigit():
                s = s[:-2]
        m_short = re.match(r"^(\d{2})(0[1-9]|1[0-2]|Q[1-4]|CN)$", s)
        if m_short:
            return 2000 + int(m_short.group(1))
        m_full = re.search(r"(20\d{2})", s)
        if m_full:
            return int(m_full.group(1))
    if ngay_ht:
        return ngay_ht.year
    return None


def infer_deadline_from_period(tieu_muc: str, ky_thue: str) -> Optional[datetime.date]:
    """
    Suy luận Hạn nộp chuẩn theo Luật QLT nếu bảng kê không ghi sẵn ngày Hạn nộp:
    - GTGT / TNCN tháng: ngày 20 tháng kế tiếp
    - GTGT / TNCN quý: ngày cuối tháng đầu quý sau (từ Q2/2020 theo Luật 38) hoặc ngày 30 (trước Q2/2020)
    - Quyết toán năm (TNDN 1052, TNCN 1001 CN): 31/03 năm sau
    - LPMB (2862/2863/2864): 30/01 hàng năm
    """
    tm = normalize_tieu_muc(tieu_muc)
    s = str(ky_thue or "").strip().upper()
    if not s:
        return None

    # Dạng tháng: YYMM hoặc MM/YYYY
    yr, mo = None, None
    m1 = re.match(r"^(\d{2})(0[1-9]|1[0-2])$", s)
    if m1:
        yr, mo = 2000 + int(m1.group(1)), int(m1.group(2))
    else:
        m2 = re.match(r"^T?(0?[1-9]|1[0-2])[/.\-](20\d{2})$", s)
        if m2:
            mo, yr = int(m2.group(1)), int(m2.group(2))
    if yr and mo:
        if mo == 12:
            return datetime.date(yr + 1, 1, 20)
        return datetime.date(yr, mo + 1, 20)

    # Dạng quý: YYQ# hoặc Q#/YYYY
    q = None
    mq1 = re.match(r"^(\d{2})Q([1-4])$", s)
    if mq1:
        yr, q = 2000 + int(mq1.group(1)), int(mq1.group(2))
    else:
        mq2 = re.match(r"^Q([1-4])[/.\-](20\d{2})$", s)
        if mq2:
            q, yr = int(mq2.group(1)), int(mq2.group(2))
    if yr and q:
        is_law_38 = (yr > 2020) or (yr == 2020 and q >= 2)
        if q == 4:
            ey, em = yr + 1, 1
        else:
            ey, em = yr, q * 3 + 1
        day = calendar.monthrange(ey, em)[1] if is_law_38 else min(30, calendar.monthrange(ey, em)[1])
        return datetime.date(ey, em, day)

    # Dạng cả năm: YYCN hoặc YYYY
    my = re.match(r"^(\d{2})CN$", s)
    if my:
        yr = 2000 + int(my.group(1))
    else:
        my2 = re.search(r"\b(20\d{2})\b", s)
        if my2:
            yr = int(my2.group(1))
    if yr:
        if tm in ("2862", "2863", "2864", "1801", "1802", "1803", "1804"):
            return datetime.date(yr, 1, 30)
        return datetime.date(yr + 1, 3, 31)
    return None


def _select_best_sheet(sheets: Dict[str, List[List[Any]]], prefer_keywords: Sequence[str]) -> Tuple[str, List[List[Any]]]:
    for kw in prefer_keywords:
        for sname, rows in sheets.items():
            if _strip_accents(sname.strip().lower()) == kw:
                return sname, rows
    for kw in prefer_keywords:
        for sname, rows in sheets.items():
            if kw in _strip_accents(sname.strip().lower()):
                return sname, rows
    # Mặc định chọn sheet có nhiều dòng dữ liệu nhất
    best_name = max(sheets.keys(), key=lambda k: len(sheets[k]))
    return best_name, sheets[best_name]


def _extract_metadata_above_header(rows: List[List[Any]], header_idx: int) -> Tuple[str, str]:
    """Quét các dòng phía trên tiêu đề bảng để lấy MST và Tên NNT nếu có."""
    mst = ""
    ten_nnt = ""
    for r in range(0, min(header_idx, len(rows))):
        line_vals = [str(v).strip() for v in rows[r] if v is not None and str(v).strip()]
        joined = " ".join(line_vals)
        if not mst:
            m_mst = re.search(r"(?:mst|mã\s*số\s*thuế)\s*[:\-]?\s*(\d{10}(?:-\d{3})?)", joined, re.IGNORECASE)
            if m_mst:
                mst = m_mst.group(1)
        if not ten_nnt:
            m_ten = re.search(
                r"(?:tên\s*(?:nnt|người\s*nộp\s*thuế|đơn\s*vị|doanh\s*nghiệp))\s*[:\-]\s*(.+)",
                joined,
                re.IGNORECASE,
            )
            if m_ten:
                ten_nnt = m_ten.group(1).strip()
    return mst, ten_nnt


def _detect_tms_columns(rows: List[List[Any]]) -> Tuple[int, Dict[str, int]]:
    """
    Tự động nhận diện dòng tiêu đề (0-based) và map cột (0-based) cho Sổ Tổng Quan TMS.
    Quét 2 vòng ưu tiên để tuyệt đối không nhận nhầm:
      - Ưu tiên tuyệt đối 'Ngày hạch toán' trước 'Ngày chứng từ' / 'Ngày nộp' / 'Ngày giao dịch'
      - Ưu tiên tuyệt đối 'Số tiền' nguyên bản trước 'Tổng tiền' / 'Số phát sinh'
    """
    scan_limit = min(len(rows), 25)
    for r_idx in range(scan_limit):
        row = rows[r_idx]
        norm_headers = [_strip_accents(_norm_text(raw_h)) for raw_h in row[:30]]
        col_map: Dict[str, int] = {}

        # Vòng 1: Khớp chính xác ưu tiên cao
        for c_idx, h in enumerate(norm_headers):
            if not h:
                continue
            if any(k in h for k in ("co quan thue", "ma cqt")) or h == "cqt":
                col_map.setdefault("cqt", c_idx)
            elif h in ("mst", "ma so thue") or "ma so thue" in h:
                col_map.setdefault("mst", c_idx)
            elif "bu tru" in h and "so" in h:
                col_map.setdefault("so_ct_bu_tru", c_idx)
            elif any(k in h for k in ("so he thong", "so chung tu", "so hieu")):
                col_map.setdefault("so_he_thong", c_idx)
            elif any(k in h for k in ("ky bao cao", "ky tinh thue")) or h == "ky thue":
                col_map.setdefault("ky", c_idx)
            elif any(k in h for k in ("ky hieu giao dich", "loai giao dich", "loai gd", "ma giao dich")):
                col_map.setdefault("gd", c_idx)
            elif "tieu muc" in h or h == "tm":
                col_map.setdefault("tm", c_idx)
            elif any(k in h for k in ("mo ta", "dien giai", "noi dung")):
                col_map.setdefault("mo_ta", c_idx)
            elif "han nop" in h:
                col_map.setdefault("han_nop", c_idx)
            elif "ngay hach toan" in h or h == "ngay ht":
                col_map.setdefault("ngay_ht", c_idx)
            elif h in ("no/co", "no co", "loai no co"):
                col_map.setdefault("no_co", c_idx)
            elif h == "so tien":
                col_map.setdefault("so_tien", c_idx)
            elif "tong tien" in h or h == "tong so tien":
                col_map.setdefault("tong_tien", c_idx)

        # Vòng 2: Fallback mềm nếu file không có tên cột chuẩn vòng 1
        for c_idx, h in enumerate(norm_headers):
            if not h:
                continue
            if "ky" not in col_map and h == "ky":
                col_map["ky"] = c_idx
            elif "gd" not in col_map and h in ("ky hieu", "giao dich"):
                col_map["gd"] = c_idx
            elif "ngay_ht" not in col_map and any(k in h for k in ("ngay giao dich", "ngay nop", "ngay chung tu")):
                col_map["ngay_ht"] = c_idx
            elif "so_tien" not in col_map and (
                h in ("so tien phat sinh", "so phat sinh")
                or ("so tien" in h and "tong" not in h and "con" not in h and "cham" not in h)
            ):
                col_map["so_tien"] = c_idx

        if "so_tien" not in col_map and "tong_tien" in col_map:
            col_map["so_tien"] = col_map["tong_tien"]

        if all(k in col_map for k in ("ky", "gd", "tm", "so_tien", "ngay_ht")):
            return r_idx, col_map

    # Fallback theo chuẩn Sổ Tổng Quan TMS truyền thống
    return 0, {"cqt": 0, "ky": 1, "gd": 3, "tm": 4, "so_tien": 6, "han_nop": 8, "ngay_ht": 9}


def parse_tms_file(file_path: str, sheet_name: Optional[str] = None) -> ParsedTmsWorkbook:
    """Đọc file Sổ Tổng Quan TMS (.xls / .xlsx / XML / HTML / CSV)."""
    sheets = read_tabular_sheets(file_path)
    if not sheets:
        raise ValueError("File không có sheet dữ liệu nào.")

    if sheet_name and sheet_name in sheets:
        chosen_sheet, rows = sheet_name, sheets[sheet_name]
    else:
        chosen_sheet, rows = _select_best_sheet(
            sheets, ("tq", "tq_ntnn", "tong quan", "so tong quan", "tongquantms", "ntnn")
        )

    header_idx, col_map = _detect_tms_columns(rows)
    mst_meta, ten_meta = _extract_metadata_above_header(rows, header_idx)

    txs: List[TmsTransaction] = []
    cqt_set = set()
    tm_set = set()

    def _cell(row: List[Any], key: str) -> Any:
        idx = col_map.get(key)
        if idx is None or idx >= len(row):
            return None
        return row[idx]

    for r_idx in range(header_idx + 1, len(rows)):
        row = rows[r_idx]
        if not row or all(v is None or str(v).strip() == "" for v in row):
            continue

        so_tien = parse_number(_cell(row, "so_tien"))
        tong_tien = parse_number(_cell(row, "tong_tien"))
        if so_tien is None and tong_tien is not None:
            so_tien = tong_tien
        if tong_tien is None and so_tien is not None:
            tong_tien = so_tien

        ngay_ht = parse_date(_cell(row, "ngay_ht"))
        han_nop = parse_date(_cell(row, "han_nop"))
        gd = str(_cell(row, "gd") or "").strip().upper()
        tm = normalize_tieu_muc(_cell(row, "tm"))

        raw_ky = _cell(row, "ky")
        if isinstance(raw_ky, float) and raw_ky.is_integer():
            ky = str(int(raw_ky))
        elif isinstance(raw_ky, (datetime.datetime, datetime.date)):
            ky = raw_ky.strftime("%d/%m/%Y")
        else:
            ky = str(raw_ky or "").strip().upper()
            if ky.endswith(".0") and ky[:-2].isdigit():
                ky = ky[:-2]

        if so_tien is None or not gd or not tm or (ngay_ht is None and han_nop is None):
            continue

        if ngay_ht is None:
            ngay_ht = han_nop

        cqt_raw = str(_cell(row, "cqt") or "").strip()
        cqt_code = normalize_cqt(cqt_raw)
        mst_val = str(_cell(row, "mst") or mst_meta or "").strip()
        if mst_val.endswith(".0") and mst_val[:-2].isdigit():
            mst_val = mst_val[:-2]
        if mst_val and not mst_meta:
            mst_meta = mst_val

        so_ht = str(_cell(row, "so_he_thong") or "").strip()
        if so_ht.endswith(".0") and so_ht[:-2].isdigit():
            so_ht = so_ht[:-2]
        mo_ta = str(_cell(row, "mo_ta") or "").strip()
        if not mo_ta:
            mo_ta = TIEU_MUC_NAMES.get(tm, f"Tiểu mục {tm}")
        no_co = str(_cell(row, "no_co") or "").strip().upper()
        so_ct_bt = str(_cell(row, "so_ct_bu_tru") or "").strip()

        eff_han_nop = han_nop or infer_deadline_from_period(tm, ky) or ngay_ht
        ht_cham = False
        ngay_ht_cham = 0
        if eff_han_nop and ngay_ht and gd not in PAYMENT_GD_CODES and gd not in INTERNAL_OFFSET_GD_CODES:
            if ngay_ht > eff_han_nop:
                ht_cham = True
                ngay_ht_cham = (ngay_ht - eff_han_nop).days

        if cqt_code:
            cqt_set.add(cqt_code)
        tm_set.add(tm)

        txs.append(
            TmsTransaction(
                row_index=r_idx + 1,
                cqt=cqt_code,
                cqt_raw=cqt_raw,
                mst=mst_val,
                so_he_thong=so_ht,
                tieu_muc=tm,
                mo_ta=mo_ta,
                giao_dich=gd,
                ky_thue=ky,
                ky_year=extract_ky_year(ky, ngay_ht),
                so_tien=float(so_tien),
                tong_tien=float(tong_tien if tong_tien is not None else so_tien),
                han_nop=eff_han_nop,
                ngay_ht=ngay_ht,
                ht_year=ngay_ht.year if ngay_ht else None,
                no_co=no_co,
                so_chung_tu_bu_tru=so_ct_bt,
                source="TMS",
                ht_cham=ht_cham,
                ngay_ht_cham=ngay_ht_cham,
            )
        )

    c2_vals = [t.so_tien for t in txs if t.giao_dich == "C2" and t.so_tien != 0]
    c2_is_neg = bool(c2_vals and sum(1 for v in c2_vals if v < 0) >= len(c2_vals) / 2)

    return ParsedTmsWorkbook(
        file_path=file_path,
        sheet_name=chosen_sheet,
        mst=mst_meta,
        ten_nnt=ten_meta,
        header_row=header_idx + 1,
        raw_rows=rows,
        transactions=txs,
        cqt_list=sorted(cqt_set),
        tieu_muc_list=sorted(tm_set),
        c2_is_negative=c2_is_neg,
    )


def parse_bang_ke_file(file_path: str, sheet_name: Optional[str] = None) -> ParsedTmsWorkbook:
    """
    Đọc file Excel Bảng kê tính TCN đầu vào (Tab 2 của TOOL-KX_TCN).
    Hỗ trợ linh hoạt cả 2 bố cục:
      - 1 cột số tiền (dương = phát sinh, âm hoặc ký hiệu GNT/C2 = đã nộp)
      - 2 cột riêng biệt ('Số phát sinh' và 'Số tiền đã nộp')
    """
    sheets = read_tabular_sheets(file_path)
    if not sheets:
        raise ValueError("File bảng kê không có sheet dữ liệu nào.")

    if sheet_name and sheet_name in sheets:
        chosen_sheet, rows = sheet_name, sheets[sheet_name]
    else:
        chosen_sheet, rows = _select_best_sheet(sheets, ("bang ke", "bangke", "du lieu", "tcn", "sheet1"))

    header_idx = 0
    col_map: Dict[str, int] = {}
    for r_idx in range(min(len(rows), 25)):
        row = rows[r_idx]
        cmap: Dict[str, int] = {}
        for c_idx, raw_h in enumerate(row[:25]):
            h = _strip_accents(_norm_text(raw_h))
            if not h:
                continue
            if h in ("mst", "ma so thue") or "ma so thue" in h:
                cmap.setdefault("mst", c_idx)
            elif "tieu muc" in h or h == "tm":
                cmap.setdefault("tm", c_idx)
            elif any(k in h for k in ("mo ta", "dien giai", "noi dung")):
                cmap.setdefault("mo_ta", c_idx)
            elif any(k in h for k in ("ky hieu", "giao dich", "loai gd")):
                cmap.setdefault("gd", c_idx)
            elif any(k in h for k in ("ky thue", "ky bao cao", "ky tinh")):
                cmap.setdefault("ky", c_idx)
            elif "han nop" in h:
                cmap.setdefault("han_nop", c_idx)
            elif any(k in h for k in ("ngay nop", "ngay giao dich", "ngay hach toan", "ngay ht", "ngay ct")):
                cmap.setdefault("ngay_nop", c_idx)
            elif any(k in h for k in ("so phat sinh", "phat sinh", "so phai nop", "tien thue")):
                cmap.setdefault("so_ps", c_idx)
            elif any(k in h for k in ("so tien da nop", "so da nop", "da nop")):
                cmap.setdefault("so_nop", c_idx)
            elif h in ("so tien", "tong tien"):
                cmap.setdefault("so_tien", c_idx)
        if ("so_ps" in cmap or "so_tien" in cmap) and ("han_nop" in cmap or "ngay_nop" in cmap or "ky" in cmap):
            header_idx = r_idx
            col_map = cmap
            break

    if not col_map:
        # Fallback theo cấu trúc bảng kê phổ biến: STT | MST | Tiểu mục | Mô tả | Ký hiệu | Kỳ thuế | Số tiền | Hạn nộp
        col_map = {"mst": 1, "tm": 2, "mo_ta": 3, "gd": 4, "ky": 5, "so_tien": 6, "han_nop": 7}

    mst_meta, ten_meta = _extract_metadata_above_header(rows, header_idx)
    txs: List[TmsTransaction] = []
    tm_set = set()

    def _cell(row: List[Any], key: str) -> Any:
        idx = col_map.get(key)
        if idx is None or idx >= len(row):
            return None
        return row[idx]

    for r_idx in range(header_idx + 1, len(rows)):
        row = rows[r_idx]
        if not row or all(v is None or str(v).strip() == "" for v in row):
            continue

        # Bỏ qua dòng tổng cộng cuối bảng
        joined_head = " ".join(_strip_accents(_norm_text(v)) for v in row[:5] if v is not None)
        if "tong cong" in joined_head or joined_head.startswith("tong"):
            continue

        mst_val = str(_cell(row, "mst") or mst_meta or "").strip()
        if mst_val.endswith(".0") and mst_val[:-2].isdigit():
            mst_val = mst_val[:-2]
        if mst_val and not mst_meta:
            mst_meta = mst_val

        tm = normalize_tieu_muc(_cell(row, "tm")) or "1701"
        gd = str(_cell(row, "gd") or "").strip().upper()
        mo_ta = str(_cell(row, "mo_ta") or "").strip()
        raw_ky = _cell(row, "ky")
        ky = str(int(raw_ky)) if isinstance(raw_ky, float) and raw_ky.is_integer() else str(raw_ky or "").strip().upper()
        han_nop = parse_date(_cell(row, "han_nop"))
        ngay_nop = parse_date(_cell(row, "ngay_nop"))

        so_ps = parse_number(_cell(row, "so_ps"))
        so_nop = parse_number(_cell(row, "so_nop"))
        so_tien = parse_number(_cell(row, "so_tien"))

        # Trường hợp 2 cột riêng (Số phát sinh + Số đã nộp) trên cùng 1 dòng hoặc khác dòng
        if "so_ps" in col_map or "so_nop" in col_map:
            if so_ps is not None and so_ps != 0:
                eff_gd = gd or "TK"
                eff_han = han_nop or infer_deadline_from_period(tm, ky) or ngay_nop
                if eff_han:
                    tm_set.add(tm)
                    txs.append(
                        TmsTransaction(
                            row_index=r_idx + 1,
                            mst=mst_val,
                            tieu_muc=tm,
                            mo_ta=mo_ta or TIEU_MUC_NAMES.get(tm, f"Tiểu mục {tm}"),
                            giao_dich=eff_gd,
                            ky_thue=ky,
                            ky_year=extract_ky_year(ky, eff_han),
                            so_tien=float(so_ps),
                            tong_tien=float(so_ps),
                            han_nop=eff_han,
                            ngay_ht=eff_han,
                            ht_year=eff_han.year,
                            source="BANGKE",
                        )
                    )
            if so_nop is not None and so_nop != 0:
                eff_pay_date = ngay_nop or han_nop
                if eff_pay_date:
                    tm_set.add(tm)
                    # Quy ước dấu chuẩn TMS: chứng từ nộp là số âm
                    signed_pay = -abs(float(so_nop))
                    txs.append(
                        TmsTransaction(
                            row_index=r_idx + 1,
                            mst=mst_val,
                            tieu_muc=tm,
                            mo_ta=mo_ta or "Giấy nộp tiền NSNN",
                            giao_dich="GNT" if (not gd or gd not in PAYMENT_GD_CODES) else gd,
                            ky_thue=ky,
                            ky_year=extract_ky_year(ky, eff_pay_date),
                            so_tien=signed_pay,
                            tong_tien=signed_pay,
                            han_nop=eff_pay_date,
                            ngay_ht=eff_pay_date,
                            ht_year=eff_pay_date.year,
                            source="BANGKE",
                        )
                    )
        elif so_tien is not None and so_tien != 0:
            eff_date = han_nop or ngay_nop or infer_deadline_from_period(tm, ky)
            if eff_date is None:
                continue
            eff_gd = gd or ("GNT" if so_tien < 0 else "TK")
            signed_val = float(so_tien)
            if eff_gd in PAYMENT_GD_CODES and signed_val > 0:
                signed_val = -signed_val
            tm_set.add(tm)
            txs.append(
                TmsTransaction(
                    row_index=r_idx + 1,
                    mst=mst_val,
                    tieu_muc=tm,
                    mo_ta=mo_ta or TIEU_MUC_NAMES.get(tm, f"Tiểu mục {tm}"),
                    giao_dich=eff_gd,
                    ky_thue=ky,
                    ky_year=extract_ky_year(ky, eff_date),
                    so_tien=signed_val,
                    tong_tien=signed_val,
                    han_nop=eff_date if eff_gd not in PAYMENT_GD_CODES else (ngay_nop or eff_date),
                    ngay_ht=ngay_nop or eff_date,
                    ht_year=(ngay_nop or eff_date).year,
                    source="BANGKE",
                )
            )

    return ParsedTmsWorkbook(
        file_path=file_path,
        sheet_name=chosen_sheet,
        mst=mst_meta,
        ten_nnt=ten_meta,
        header_row=header_idx + 1,
        raw_rows=rows,
        transactions=txs,
        cqt_list=[],
        tieu_muc_list=sorted(tm_set),
        c2_is_negative=True,
    )


def clean_tms_transactions(
    transactions: Sequence[TmsTransaction],
    cqt_filter: Optional[str] = None,
    tieu_muc_filter: Optional[str] = None,
    han_nop_from: Optional[datetime.date] = None,
    han_nop_to: Optional[datetime.date] = None,
    remove_hc_pairs: bool = True,
) -> List[TmsTransaction]:
    """
    Làm sạch giao dịch Sổ Tổng Quan TMS theo đúng logic TOOL-KX_TCN:
    1. Nếu remove_hc_pairs=True: tìm các dòng giaodich='HC' có so_chung_tu_bu_tru,
       loại bỏ dòng HC và chứng từ gốc bị hủy tương ứng.
    2. Loại bỏ toàn bộ giao dịch bù trừ nội bộ (BT, HB).
    3. Lọc theo Mã CQT, Tiểu mục, và khoảng thời gian Hạn nộp (nếu có).
    """
    norm_cqt = normalize_cqt(cqt_filter) if cqt_filter and cqt_filter != "Tất cả" else ""
    norm_tm = normalize_tieu_muc(tieu_muc_filter) if tieu_muc_filter and tieu_muc_filter != "Tất cả" else ""

    existing_so_ht = {tx.so_he_thong.strip() for tx in transactions if tx.so_he_thong and tx.giao_dich != "HC"}
    cancelled_refs = set()
    if remove_hc_pairs:
        for tx in transactions:
            ref = tx.so_chung_tu_bu_tru.strip()
            if tx.giao_dich == "HC" and ref and ref in existing_so_ht:
                cancelled_refs.add(ref)

    out: List[TmsTransaction] = []
    for tx in transactions:
        if tx.giao_dich in INTERNAL_OFFSET_GD_CODES:
            continue
        if remove_hc_pairs and cancelled_refs:
            if tx.giao_dich == "HC" and tx.so_chung_tu_bu_tru.strip() in cancelled_refs:
                continue
            if tx.so_he_thong and tx.so_he_thong.strip() in cancelled_refs:
                continue
        if norm_cqt and tx.cqt and tx.cqt != norm_cqt:
            continue
        if norm_tm and tx.tieu_muc != norm_tm:
            continue
        ref_date = tx.han_nop or tx.ngay_ht
        if han_nop_from and ref_date and ref_date < han_nop_from:
            continue
        if han_nop_to and ref_date and ref_date > han_nop_to:
            continue
        out.append(tx)
    return out
