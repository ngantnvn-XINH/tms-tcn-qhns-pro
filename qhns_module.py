# -*- coding: utf-8 -*-
"""
qhns_module.py
--------------
Module Quan Hệ Ngân Sách (QHNS) & Đối Chiếu Khớp 100% Sổ Tổng Quan (TQ) theo ĐÚNG MẪU chuẩn của `tax_xml_to_excel`:
1. Sheet `QHNS`: Biểu Quan hệ ngân sách chuẩn Biên bản thanh tra - kiểm tra thuế (5 nhóm sắc thuế, 8 dòng/năm).
   - Không ghi nhận số nộp thừa lũy kế kỳ trước (< 0) vào Biên bản.
   - Không cộng trùng C2 + TK/QT của các kỳ trước; bảo toàn dấu đại số cho C2, HC, NT, C5.
   - Hỗ trợ CQT quản lý (mặc định 7901 hoặc chọn bất kỳ / Tất cả), ngoại lệ TNCN phân bổ PP (và quy tắc PP T12/2022).
   - Hỗ trợ năm tài chính lệch kỳ (GTGT 1701 & Thuế Nhà Thầu TQ_NTNN theo năm tài chính; số đã nộp đồng nhất năm dương lịch).
2. Sheet `DoiChieu_QHNS`: Đối chiếu khớp tuyệt đối 0 đồng với toàn bộ Sổ TQ (Bảng 1 tổng hợp cuối kỳ + Bảng 2 chi tiết từng năm
   cho TẤT CẢ các tiểu mục có trên Sổ TQ: 1701, 1052, 1001, LPMB, 1004, 1015, 4254, 4268, 4917, 4918, 4931, 4944...).
3. Sheet `TQ_CQT_Khac`: Tách riêng toàn bộ giao dịch tại các CQT khác CQT quản lý (Bảng tổng hợp + Bảng chi tiết).
"""

from __future__ import annotations

import calendar
import datetime
import re
from collections import defaultdict
from typing import Any, Dict, List, Optional, Sequence, Tuple

import openpyxl
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from tms_parser import TIEU_MUC_NAMES, TmsTransaction, normalize_cqt


LPMB_TMS = ("2862", "2863", "2864", "1801", "1802", "1803", "1804")
CORE_TMS = ("1701", "1052", "1001") + LPMB_TMS
PAYMENT_GDS = ("C2", "HC", "NT", "C5")


def extract_ky_fiscal_year(
    ky_val: Any,
    ngay_ht: Optional[datetime.datetime] = None,
    fiscal_start_month: int = 1,
) -> Optional[int]:
    """Quy đổi Kỳ báo cáo sang Năm tài chính khi doanh nghiệp lệch kỳ (VD tháng 4: 04/YYYY..03/(YYYY+1))."""
    def _to_fy(yr: int, mo: int) -> int:
        if fiscal_start_month <= 1:
            return yr
        return yr if mo >= fiscal_start_month else yr - 1

    if isinstance(ky_val, (datetime.datetime, datetime.date)):
        return _to_fy(ky_val.year, ky_val.month)

    if ky_val is not None:
        if isinstance(ky_val, float) and ky_val.is_integer():
            s = str(int(ky_val))
        else:
            s = str(ky_val).strip().upper()
            if s.endswith(".0") and s[:-2].isdigit():
                s = s[:-2]

        if fiscal_start_month <= 1:
            m_short = re.match(r"^(\d{2})(0[1-9]|1[0-2]|Q[1-4]|CN)$", s)
            if m_short:
                return 2000 + int(m_short.group(1))
            m_full = re.search(r"(20\d{2})", s)
            if m_full:
                return int(m_full.group(1))
        else:
            m_iso = re.search(r"(20\d{2})[/.\-](0?[1-9]|1[0-2])[/.\-](\d{1,2})", s)
            if m_iso:
                return _to_fy(int(m_iso.group(1)), int(m_iso.group(2)))
            m_d = re.search(r"(\d{1,2})[/.\-](0?[1-9]|1[0-2])[/.\-](20\d{2})", s)
            if m_d:
                return _to_fy(int(m_d.group(3)), int(m_d.group(2)))
            m_ym = re.match(r"^(\d{2})(0[1-9]|1[0-2])(?:\D.*)?$", s)
            if m_ym:
                return _to_fy(2000 + int(m_ym.group(1)), int(m_ym.group(2)))
            m_yq = re.search(r"\b(\d{2})Q([1-4])\b", s)
            if m_yq:
                return _to_fy(2000 + int(m_yq.group(1)), (int(m_yq.group(2)) - 1) * 3 + 1)
            m_mf = re.search(r"(?:^|[^0-9])T?(0?[1-9]|1[0-2])[/.\-](20\d{2})(?:$|[^0-9])", s)
            if m_mf:
                return _to_fy(int(m_mf.group(2)), int(m_mf.group(1)))
            m_qf = re.search(r"Q([1-4])[/.\-](20\d{2})", s)
            if m_qf:
                return _to_fy(int(m_qf.group(2)), (int(m_qf.group(1)) - 1) * 3 + 1)
            m_cn = re.match(r"^(\d{2})CN$", s)
            if m_cn:
                return 2000 + int(m_cn.group(1))
            m_full = re.search(r"(20\d{2})", s)
            if m_full:
                return int(m_full.group(1))

    if ngay_ht:
        return _to_fy(ngay_ht.year, ngay_ht.month)
    return None


def _is_tncn_pp_allowed_for_year(ky_y: Optional[int], ky_val: Any) -> bool:
    """
    Quy tắc nghiệp vụ TNCN phân bổ (PP, tiểu mục 1001):
    - Riêng năm 2022: chỉ cộng PP của kỳ Tháng 12/2022 (2212, 12/2022, T12/2022, 2022-12).
    - Các năm khác: cộng bình thường.
    """
    if ky_y != 2022:
        return True
    if isinstance(ky_val, (datetime.datetime, datetime.date)):
        return ky_val.year == 2022 and ky_val.month == 12
    if ky_val is None:
        return False
    s = str(int(ky_val)) if isinstance(ky_val, float) and ky_val.is_integer() else str(ky_val).strip().upper()
    if s.endswith(".0") and s[:-2].isdigit():
        s = s[:-2]
    if re.match(r"^2212(?:\D.*)?$", s):
        return True
    if re.fullmatch(r"202212(?:\d{2})?", s):
        return True
    if re.search(r"(?:^|[^0-9])T?12[/.\-]2022(?:$|[^0-9])", s):
        return True
    if re.search(r"(?:^|[^0-9])2022[/.\-]12(?:$|[^0-9])", s):
        return True
    return False


def split_rows_by_cqt(
    tq_rows: List[Dict[str, Any]],
    target_cqt: Optional[str] = None,
) -> Tuple[List[Dict[str, Any]], List[Dict[str, Any]]]:
    """Tách giao dịch Sổ TQ theo Mã CQT quản lý; nếu để trống hoặc 'Tất cả' -> giữ toàn bộ."""
    if not target_cqt or str(target_cqt).strip().lower() in ("tất cả", "tat ca", "all", ""):
        return list(tq_rows), []
    tgt = normalize_cqt(target_cqt)
    if not tgt:
        return list(tq_rows), []
    if not any(bool(r.get("cqt")) for r in tq_rows):
        return list(tq_rows), []
    main_rows = [r for r in tq_rows if r.get("cqt") == tgt]
    other_rows = [r for r in tq_rows if r.get("cqt") != tgt]
    return main_rows, other_rows


def compute_tq_metrics(
    tq_rows: List[Dict[str, Any]],
    start_year: int,
    end_year: int,
    fiscal_start_month: int = 1,
    is_ntnn: bool = False,
) -> Dict[str, Any]:
    """
    Phân hoạch 3 nhóm A / B / C chuẩn `tax_xml_to_excel` đảm bảo bất biến toán học 0 đồng:
      opening_exact + Tổng Nhóm A - Tổng Nhóm B == Dư cuối kỳ thực tế trên Sổ TQ.
    """
    years = list(range(start_year, end_year + 1))

    other_tms_set = sorted({
        x["tm"] for x in tq_rows
        if x["tm"] and x["tm"] not in CORE_TMS and x["gd"] not in ("BT", "HB")
    })

    metrics: Dict[str, Any] = {
        "gtgt_tk_by_ky": {y: 0.0 for y in years},
        "gtgt_c2_by_ht": {y: 0.0 for y in years},
        "tndn_tk_qt_by_ky": {y: 0.0 for y in years},
        "tndn_c2_by_ht": {y: 0.0 for y in years},
        "tncn_tk_th_tq_by_ky": {y: 0.0 for y in years},
        "tncn_c2_by_ht": {y: 0.0 for y in years},
        "lpmb_ps_by_ky": {y: 0.0 for y in years},
        "lpmb_c2_by_ht": {y: 0.0 for y in years},
        "lpmb_ps_detail": defaultdict(lambda: defaultdict(float)),
        "lpmb_nop_detail": defaultdict(lambda: defaultdict(float)),
        "other_tms": other_tms_set,
        "other_ps_by_ky": {tm: {y: 0.0 for y in years} for tm in other_tms_set},
        "other_nop_by_ht": {tm: {y: 0.0 for y in years} for tm in other_tms_set},
        "dk_gtgt_qt_truoc": 0.0,
        "dk_gtgt_qt_notes": [],
        "dk_gtgt_c2_prev": 0.0,
        "dk_gtgt_c2_notes": [],
        "dk_tndn_h": 0.0,
        "dk_tndn_i": 0.0,
        "dk_tncn_c2_prev": 0.0,
        "dk_tncn_c2_notes": [],
        "dk_tncn_qt_prev": 0.0,
        "dk_tncn_qt_notes": [],
        "dk_lpmb_notes": [],
        "special_nop_notes": defaultdict(list),
        "opening_exact": {
            "1701": 0.0,
            "1052": 0.0,
            "1001": 0.0,
            "LPMB": 0.0,
            **{tm: 0.0 for tm in other_tms_set},
        },
        "tq_actual_total_by_key": {
            "1701": 0.0,
            "1052": 0.0,
            "1001": 0.0,
            "LPMB": 0.0,
            **{tm: 0.0 for tm in other_tms_set},
        },
    }

    c2_vals = [x["so_tien"] for x in tq_rows if x["gd"] == "C2" and x["so_tien"] != 0]
    c2_is_negative = bool(c2_vals and sum(1 for v in c2_vals if v < 0) >= len(c2_vals) / 2)

    def payment_amount(item: Dict[str, Any]) -> float:
        val = item["so_tien"]
        no_co = item.get("no_co", "")
        if no_co in ("C", "N") and not c2_is_negative and val >= 0:
            return val if no_co == "C" else -val
        return -val if c2_is_negative else val

    def ledger_signed_amount(item: Dict[str, Any]) -> float:
        val = item["so_tien"]
        no_co = item.get("no_co", "")
        if no_co in ("C", "N") and not c2_is_negative and val >= 0:
            return val if no_co == "N" else -val
        return val

    prior_periods: Dict[Tuple[str, str], Dict[str, Any]] = {}

    for item in tq_rows:
        tm = item["tm"]
        gd = item["gd"]
        ky = item["ky"]
        val = item["so_tien"]
        ngay_ht_dt = item.get("ngay_ht")

        if gd in ("BT", "HB"):
            continue

        if fiscal_start_month > 1 and (tm == "1701" or is_ntnn):
            ky_y = extract_ky_fiscal_year(ky, ngay_ht_dt, fiscal_start_month)
        else:
            ky_y = item["ky_year"]
        ht_y = item["ht_year"]

        # Ghi nhận số dư thực tế Sổ TQ (tính đến hết end_year) để kiểm chứng khớp 0 đồng
        if tm in ("1701", "1052", "1001"):
            bkey = tm
        elif tm in LPMB_TMS:
            bkey = "LPMB"
        elif tm in metrics["tq_actual_total_by_key"]:
            bkey = tm
        else:
            bkey = None

        if bkey is not None:
            if gd in PAYMENT_GDS:
                if ht_y is not None and ht_y <= end_year:
                    metrics["tq_actual_total_by_key"][bkey] += ledger_signed_amount(item)
            else:
                if (ky_y is not None and ky_y <= end_year) or (ky_y is None and ht_y is not None and ht_y <= end_year):
                    metrics["tq_actual_total_by_key"][bkey] += ledger_signed_amount(item)

        # 1. Dữ liệu kỳ trước (< start_year) để tính số đầu kỳ ròng Biên bản (KHÔNG cộng trùng C2 + TK/QT)
        if ky_y is not None and ky_y < start_year:
            if tm in ("1701", "1052", "1001"):
                p_rec = prior_periods.setdefault(
                    (tm, ky or str(ky_y)),
                    {
                        "ky_y": ky_y,
                        "accrual_before": 0.0,
                        "accrual_during": 0.0,
                        "qt_during": 0.0,
                        "pay_before": 0.0,
                        "pay_during": 0.0,
                        "qt_notes": [],
                    },
                )
                if gd in PAYMENT_GDS:
                    p_amt_s = payment_amount(item)
                    if ht_y is not None and ht_y < start_year:
                        p_rec["pay_before"] += p_amt_s
                    elif ht_y is not None and start_year <= ht_y <= end_year and gd in ("C2", "HC", "NT"):
                        p_rec["pay_during"] += p_amt_s
                else:
                    l_amt = ledger_signed_amount(item)
                    if ht_y is not None and ht_y < start_year:
                        p_rec["accrual_before"] += l_amt
                    elif ht_y is not None and start_year <= ht_y <= end_year:
                        p_rec["accrual_during"] += l_amt
                        if (tm in ("1701", "1052") and gd == "QT") or (tm == "1001" and gd in ("TQ", "TH", "PP")):
                            p_rec["qt_during"] += l_amt
                            p_rec["qt_notes"].append(f"{gd} {ky_y} ({ky}) hạch toán năm {ht_y}")
            elif tm in LPMB_TMS and ht_y is not None and start_year <= ht_y <= end_year and gd in ("TK", "TQ", "QT"):
                metrics["dk_lpmb_notes"].append(f"TM {tm} ({ky}): {val:,.0f}")

        # 2. Nhóm A — Phát sinh theo Năm Kỳ báo cáo
        in_bucket_a = False
        if ky_y in years:
            if tm == "1701" and gd == "TK":
                metrics["gtgt_tk_by_ky"][ky_y] += ledger_signed_amount(item)
                in_bucket_a = True
            elif tm == "1052" and gd in ("TK", "TQ", "QT"):
                metrics["tndn_tk_qt_by_ky"][ky_y] += ledger_signed_amount(item)
                in_bucket_a = True
            elif tm == "1001" and (
                gd in ("TK", "TH", "TQ")
                or (gd == "PP" and _is_tncn_pp_allowed_for_year(ky_y, ky))
            ):
                metrics["tncn_tk_th_tq_by_ky"][ky_y] += ledger_signed_amount(item)
                in_bucket_a = True
            elif tm in LPMB_TMS and gd in ("TK", "TQ", "QT"):
                l_v = ledger_signed_amount(item)
                metrics["lpmb_ps_by_ky"][ky_y] += l_v
                metrics["lpmb_ps_detail"][ky_y][tm] += l_v
                in_bucket_a = True
            elif tm in metrics["other_ps_by_ky"] and gd not in PAYMENT_GDS:
                metrics["other_ps_by_ky"][tm][ky_y] += ledger_signed_amount(item)
                in_bucket_a = True
        elif tm in metrics["other_ps_by_ky"] and gd not in PAYMENT_GDS and ky_y is None and ht_y in years:
            metrics["other_ps_by_ky"][tm][ht_y] += ledger_signed_amount(item)
            in_bucket_a = True

        # 3. Nhóm B — Số đã nộp / Hoàn trả (C2, HC, NT, C5) theo Năm Ngày hạch toán
        in_bucket_b = False
        if ht_y in years and gd in PAYMENT_GDS:
            p_amt = payment_amount(item)
            if tm == "1701":
                metrics["gtgt_c2_by_ht"][ht_y] += p_amt
                in_bucket_b = True
                if gd in ("HC", "NT", "C5"):
                    metrics["special_nop_notes"][("1701", ht_y)].append(f"{gd}: {p_amt:,.0f}")
            elif tm == "1052":
                metrics["tndn_c2_by_ht"][ht_y] += p_amt
                in_bucket_b = True
                if gd in ("HC", "NT", "C5"):
                    metrics["special_nop_notes"][("1052", ht_y)].append(f"{gd}: {p_amt:,.0f}")
            elif tm == "1001":
                metrics["tncn_c2_by_ht"][ht_y] += p_amt
                in_bucket_b = True
                if gd in ("HC", "NT", "C5"):
                    metrics["special_nop_notes"][("1001", ht_y)].append(f"{gd}: {p_amt:,.0f}")
            elif tm in LPMB_TMS:
                metrics["lpmb_c2_by_ht"][ht_y] += p_amt
                metrics["lpmb_nop_detail"][ht_y][tm] += p_amt
                in_bucket_b = True
                if gd in ("HC", "NT", "C5"):
                    metrics["special_nop_notes"][("LPMB", ht_y)].append(f"{gd}({tm}): {p_amt:,.0f}")
            elif tm in metrics["other_nop_by_ht"]:
                metrics["other_nop_by_ht"][tm][ht_y] += p_amt
                in_bucket_b = True

        # 4. Nhóm C — Số dư đầu kỳ thực tế tuyệt đối (opening_exact)
        if bkey is not None and not in_bucket_a and not in_bucket_b:
            if gd in PAYMENT_GDS:
                if ht_y is not None and ht_y < start_year:
                    metrics["opening_exact"][bkey] += ledger_signed_amount(item)
            else:
                if (
                    (ky_y is not None and ky_y < start_year)
                    or (ky_y is None and ht_y is not None and ht_y < start_year)
                    or (ky_y in years and (ht_y is None or ht_y <= end_year))
                ):
                    metrics["opening_exact"][bkey] += ledger_signed_amount(item)

    # Tổng hợp số đầu kỳ Biên bản ròng cho từng kỳ trước (< start_year)
    for (tm, ky), rec in prior_periods.items():
        if rec["pay_during"] == 0 and rec["accrual_during"] == 0:
            continue
        tot_accrual = rec["accrual_before"] + rec["accrual_during"]
        if tot_accrual != 0:
            net_open = tot_accrual - rec["pay_before"]
            if net_open <= 0:
                continue
            paid_part = min(max(0.0, rec["pay_during"]), net_open)
            unpaid_part = max(0.0, net_open - paid_part)
        else:
            if rec["pay_during"] > 0 and rec["pay_before"] == 0:
                paid_part = rec["pay_during"]
                unpaid_part = 0.0
            else:
                continue

        if tm == "1701":
            if paid_part > 0:
                metrics["dk_gtgt_c2_prev"] += paid_part
                if ky and ky not in metrics["dk_gtgt_c2_notes"]:
                    metrics["dk_gtgt_c2_notes"].append(ky)
            if unpaid_part > 0:
                metrics["dk_gtgt_qt_truoc"] += unpaid_part
                metrics["dk_gtgt_qt_notes"].extend(rec["qt_notes"] or [f"Kỳ {ky} còn phải nộp"])
        elif tm == "1052":
            if paid_part > 0:
                metrics["dk_tndn_i"] += paid_part
            if unpaid_part > 0:
                metrics["dk_tndn_h"] += unpaid_part
        elif tm == "1001":
            if paid_part > 0:
                metrics["dk_tncn_c2_prev"] += paid_part
                if ky and ky not in metrics["dk_tncn_c2_notes"]:
                    metrics["dk_tncn_c2_notes"].append(ky)
            if unpaid_part > 0:
                metrics["dk_tncn_qt_prev"] += unpaid_part
                if ky and ky not in metrics["dk_tncn_qt_notes"]:
                    metrics["dk_tncn_qt_notes"].append(ky)

    return metrics


def _write_other_cqt_sheet(
    wb: openpyxl.Workbook,
    other_entries: List[Tuple[str, Dict[str, Any]]],
    target_cqt: str,
) -> None:
    """Xuất sheet TQ_CQT_Khac gồm Bảng tổng hợp và Bảng chi tiết các giao dịch tại CQT khác."""
    sname = "TQ_CQT_Khac"
    if sname in wb.sheetnames:
        del wb[sname]
    if not other_entries:
        return

    ws = wb.create_sheet(sname)
    thin = Side(style="thin", color="000000")
    border_all = Border(left=thin, right=thin, top=thin, bottom=thin)
    hdr_fill = PatternFill("solid", fgColor="D9E1F2")
    tot_fill = PatternFill("solid", fgColor="F2F2F2")
    font_title = Font(name="Times New Roman", size=12, bold=True, color="1F4E78")
    font_hdr = Font(name="Times New Roman", size=11, bold=True)
    font_reg = Font(name="Times New Roman", size=10)
    align_c = Alignment(horizontal="center", vertical="center", wrap_text=True)
    align_l = Alignment(horizontal="left", vertical="center", wrap_text=True)
    align_r = Alignment(horizontal="right", vertical="center")
    num_fmt = "#,##0"

    ws["A1"] = f"TỔNG HỢP & CHI TIẾT GIAO DỊCH TẠI CƠ QUAN THUẾ KHÁC (NGOÀI CQT QUẢN LÝ {target_cqt})"
    ws["A1"].font = font_title
    ws.merge_cells("A1:I1")
    ws.row_dimensions[1].height = 24

    # Bảng 1: Tổng hợp theo Nguồn x CQT x Năm x Tiểu mục
    ws["A3"] = "BẢNG 1: TỔNG HỢP THEO CƠ QUAN THUẾ × NĂM × TIỂU MỤC"
    ws["A3"].font = font_hdr
    sum_headers = ["Nguồn", "Mã CQT", "Năm", "Tiểu mục", "Tên sắc thuế", "Số phát sinh", "Số đã nộp", "Còn phải nộp"]
    for ci, h in enumerate(sum_headers, start=1):
        cell = ws.cell(4, ci, h)
        cell.font = font_hdr
        cell.alignment = align_c
        cell.fill = hdr_fill
        cell.border = border_all

    # Xác định dấu C2
    c2_vals = [r["so_tien"] for _, r in other_entries if r["gd"] == "C2" and r["so_tien"] != 0]
    c2_neg = bool(c2_vals and sum(1 for v in c2_vals if v < 0) >= len(c2_vals) / 2)

    agg: Dict[Tuple[str, str, int, str], Dict[str, float]] = defaultdict(lambda: {"ps": 0.0, "nop": 0.0})
    for src, r in other_entries:
        if r["gd"] in ("BT", "HB"):
            continue
        yr = r["ht_year"] if r["gd"] in PAYMENT_GDS else (r["ky_year"] or r["ht_year"] or 0)
        key = (src, r.get("cqt") or "Khác", yr, r["tm"])
        val = float(r["so_tien"])
        nc = r.get("no_co", "")
        if r["gd"] in PAYMENT_GDS:
            if nc in ("C", "N") and not c2_neg and val >= 0:
                p_amt = val if nc == "C" else -val
            else:
                p_amt = -val if c2_neg else val
            agg[key]["nop"] += p_amt
        else:
            if nc in ("C", "N") and not c2_neg and val >= 0:
                l_amt = val if nc == "N" else -val
            else:
                l_amt = val
            agg[key]["ps"] += l_amt

    cur = 5
    for (src, cqt, yr, tm), vals in sorted(agg.items()):
        ws.cell(cur, 1, src).alignment = align_c
        ws.cell(cur, 2, cqt).alignment = align_c
        ws.cell(cur, 3, yr).alignment = align_c
        ws.cell(cur, 4, tm).alignment = align_c
        ws.cell(cur, 5, TIEU_MUC_NAMES.get(tm, f"Tiểu mục {tm}")).alignment = align_l
        ws.cell(cur, 6, round(vals["ps"])).number_format = num_fmt
        ws.cell(cur, 7, round(vals["nop"])).number_format = num_fmt
        ws.cell(cur, 8, f"=F{cur}-G{cur}").number_format = num_fmt
        for ci in range(1, 9):
            c = ws.cell(cur, ci)
            c.font = font_reg
            c.border = border_all
            if ci >= 6:
                c.alignment = align_r
        cur += 1

    # Dòng tổng Bảng 1
    ws.cell(cur, 1, "TỔNG CỘNG").font = font_hdr
    ws.merge_cells(start_row=cur, start_column=1, end_row=cur, end_column=5)
    if cur > 5:
        ws.cell(cur, 6, f"=SUM(F5:F{cur - 1})")
        ws.cell(cur, 7, f"=SUM(G5:G{cur - 1})")
        ws.cell(cur, 8, f"=SUM(H5:H{cur - 1})")
    for ci in range(1, 9):
        c = ws.cell(cur, ci)
        c.font = font_hdr
        c.border = border_all
        c.fill = tot_fill
        if ci >= 6:
            c.alignment = align_r
            c.number_format = num_fmt

    # Bảng 2: Chi tiết dòng giao dịch
    cur += 2
    ws.cell(cur, 1, "BẢNG 2: CHI TIẾT CÁC DÒNG GIAO DỊCH TẠI CQT KHÁC").font = font_hdr
    cur += 1
    det_headers = ["STT", "Nguồn", "Mã CQT", "Kỳ báo cáo", "Ký hiệu GD", "Tiểu mục", "Mô tả", "Ngày HT", "Số tiền"]
    for ci, h in enumerate(det_headers, start=1):
        c = ws.cell(cur, ci, h)
        c.font = font_hdr
        c.alignment = align_c
        c.fill = hdr_fill
        c.border = border_all
    cur += 1

    for idx, (src, r) in enumerate(other_entries, start=1):
        ws.cell(cur, 1, idx).alignment = align_c
        ws.cell(cur, 2, src).alignment = align_c
        ws.cell(cur, 3, r.get("cqt_raw") or r.get("cqt") or "").alignment = align_c
        ws.cell(cur, 4, r.get("ky") or "").alignment = align_c
        ws.cell(cur, 5, r.get("gd") or "").alignment = align_c
        ws.cell(cur, 6, r.get("tm") or "").alignment = align_c
        ws.cell(cur, 7, r.get("mo_ta") or "").alignment = align_l
        ngay_ht = r.get("ngay_ht")
        if isinstance(ngay_ht, (datetime.datetime, datetime.date)):
            ws.cell(cur, 8, ngay_ht.strftime("%d/%m/%Y")).alignment = align_c
        else:
            ws.cell(cur, 8, "").alignment = align_c
        ws.cell(cur, 9, round(float(r.get("so_tien", 0.0)))).number_format = num_fmt
        for ci in range(1, 10):
            c = ws.cell(cur, ci)
            c.font = font_reg
            c.border = border_all
            if ci == 9:
                c.alignment = align_r
        cur += 1

    widths = {1: 8, 2: 12, 3: 14, 4: 13, 5: 28, 6: 18, 7: 26, 8: 16, 9: 18}
    for ci, w in widths.items():
        ws.column_dimensions[get_column_letter(ci)].width = w


def build_qhns_sheets_in_workbook(
    wb: openpyxl.Workbook,
    tq_transactions: Sequence[TmsTransaction],
    ntnn_transactions: Optional[Sequence[TmsTransaction]] = None,
    year_from: Optional[int] = None,
    year_to: Optional[int] = None,
    target_cqt: Optional[str] = "7901",
    fiscal_start_month: int = 1,
    mst: str = "",
    ten_nnt: str = "",
) -> Dict[str, Any]:
    """
    Xây dựng trọn bộ sheet Quan Hệ Ngân Sách chuẩn `tax_xml_to_excel` trực tiếp vào workbook `wb`:
      - `QHNS`: Biểu Quan hệ ngân sách vào Biên bản kiểm tra (5 nhóm sắc thuế, 8 dòng/năm)
      - `DoiChieu_QHNS`: Đối chiếu khớp 100% (0 đồng) với Sổ TQ + Chi tiết mọi tiểu mục từng năm
      - `TQ_CQT_Khac`: Tách riêng giao dịch CQT khác (nếu có)

    Trả về dict tóm tắt gồm: years, alerts, metrics, summary_rows (để hiển thị lên giao diện Desktop).
    """
    all_tq_rows = [tx.to_qhns_dict() for tx in tq_transactions]
    all_ntnn_rows = [tx.to_qhns_dict() for tx in (ntnn_transactions or [])]

    if not all_tq_rows and not all_ntnn_rows:
        raise ValueError("Không có dữ liệu Sổ Tổng Quan (TQ) để lập biểu Quan Hệ Ngân Sách.")

    norm_cqt = (
        ""
        if (not target_cqt or str(target_cqt).strip().lower() in ("tất cả", "tat ca", "all"))
        else normalize_cqt(target_cqt)
    )
    tq_rows, other_tq_rows = split_rows_by_cqt(all_tq_rows, norm_cqt)
    has_main_tq = bool(all_tq_rows)
    other_cqt_entries: List[Tuple[str, Dict[str, Any]]] = [("TQ", r) for r in other_tq_rows]

    # Xác định dải năm lập QHNS
    if year_from and year_to and year_from <= year_to:
        years = list(range(int(year_from), int(year_to) + 1))
    else:
        src_for_yr = tq_rows or all_tq_rows or all_ntnn_rows
        found_years = sorted({
            int(y)
            for x in src_for_yr
            for y in (x.get("ht_year"), x.get("ky_year"))
            if y is not None and 2010 <= int(y) <= 2035
        })
        if not found_years:
            found_years = [datetime.date.today().year]
        years = list(range(found_years[0], found_years[-1] + 1))
        if len(years) > 8:
            years = years[-6:]

    start_year, end_year = years[0], years[-1]

    metrics = compute_tq_metrics(
        tq_rows,
        start_year,
        end_year,
        fiscal_start_month=fiscal_start_month,
        is_ntnn=False,
    )

    # Ngoại lệ nghiệp vụ bắt buộc: TNCN phân bổ (PP, TM 1001) tại CQT khác vẫn cộng vào phát sinh TNCN Cột (4)
    all_c2_vals = [x["so_tien"] for x in all_tq_rows if x["gd"] == "C2" and x["so_tien"] != 0]
    all_c2_neg = bool(all_c2_vals and sum(1 for v in all_c2_vals if v < 0) >= len(all_c2_vals) / 2)
    tncn_pp_other_by_ky: Dict[int, float] = {y: 0.0 for y in years}
    for item in other_tq_rows:
        if (
            item["tm"] == "1001"
            and item["gd"] == "PP"
            and item["ky_year"] in years
            and _is_tncn_pp_allowed_for_year(item["ky_year"], item["ky"])
        ):
            val = item["so_tien"]
            nc = item.get("no_co", "")
            signed_v = (val if nc == "N" else -val) if (nc in ("C", "N") and not all_c2_neg and val >= 0) else val
            tncn_pp_other_by_ky[item["ky_year"]] += signed_v

    ntnn_metrics: Optional[Dict[str, Any]] = None
    if all_ntnn_rows:
        ntnn_rows, other_ntnn_rows = split_rows_by_cqt(all_ntnn_rows, norm_cqt)
        other_cqt_entries.extend([("TQ_NTNN", r) for r in other_ntnn_rows])
        ntnn_metrics = compute_tq_metrics(
            ntnn_rows,
            start_year,
            end_year,
            fiscal_start_month=fiscal_start_month,
            is_ntnn=True,
        )

    alerts: List[str] = []

    # --- 1. XÂY DỰNG SHEET `QHNS` CHUẨN MẪU `tax_xml_to_excel` ---
    if "QHNS" in wb.sheetnames:
        del wb["QHNS"]
    ws_q = wb.create_sheet("QHNS")

    num_fmt = "#,##0"
    thin = Side(style="thin", color="000000")
    border_all = Border(left=thin, right=thin, top=thin, bottom=thin)
    header_fill = PatternFill("solid", fgColor="D9E1F2")
    year_fill = PatternFill("solid", fgColor="F2F2F2")
    font_regular = Font(name="Times New Roman", size=11)
    font_bold = Font(name="Times New Roman", size=11, bold=True)
    font_hdr = Font(name="Times New Roman", size=11, bold=True)
    font_year = Font(name="Times New Roman", size=11, bold=True, italic=True)
    align_center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    align_left = Alignment(horizontal="left", vertical="center", wrap_text=True)
    align_right = Alignment(horizontal="right", vertical="center")

    # Header 3 dòng chuẩn mẫu QHNS (cố định A1:G3 y hệt tax_xml_to_excel)
    ws_q["A1"] = "STT"
    ws_q["B1"] = "CHỈ TIÊU"
    ws_q["C1"] = "Số kỳ trước chuyển sang"
    ws_q["D1"] = "Số phát sinh trong kỳ"
    ws_q["F1"] = "Số đã nộp"
    ws_q["G1"] = "Số còn phải nộp"
    ws_q["D2"] = "Số báo cáo phát sinh phải nộp trong kỳ"
    ws_q["E2"] = "Số xử lý qua thanh tra"

    ws_q.merge_cells("A1:A2")
    ws_q.merge_cells("B1:B2")
    ws_q.merge_cells("C1:C2")
    ws_q.merge_cells("D1:E1")
    ws_q.merge_cells("F1:F2")
    ws_q.merge_cells("G1:G2")

    col_nums = ["(1)", "(2)", "(3)", "(4)", "(5)", "(6)", "(7)=(3)+(4)+(5)-(6)"]
    for idx, text in enumerate(col_nums, start=1):
        ws_q.cell(3, idx, text)

    for r in (1, 2, 3):
        for c in range(1, 8):
            cell = ws_q.cell(r, c)
            cell.font = font_hdr
            cell.alignment = align_center
            cell.border = border_all
            cell.fill = header_fill
    ws_q.row_dimensions[1].height = 24
    ws_q.row_dimensions[2].height = 32
    ws_q.row_dimensions[3].height = 20

    # Ghi chú metadata MST / CQT gọn ở cột H1:I2 (không ảnh hưởng vùng in A1:G*)
    if mst or norm_cqt:
        ws_q["H1"] = f"MST: {mst}" if mst else ""
        ws_q["H2"] = f"CQT quản lý: {norm_cqt or 'Tất cả'}"
        ws_q["H1"].font = Font(name="Times New Roman", size=10, italic=True, color="595959")
        ws_q["H2"].font = Font(name="Times New Roman", size=10, italic=True, color="595959")

    prev_rows: Dict[str, int] = {}
    special_nop_notes = metrics.get("special_nop_notes", {})
    opening_bb: Dict[str, int] = {"1701": 0, "1052": 0, "1001": 0, "LPMB": 0, "NT_1701": 0, "NT_1052": 0}
    pp_other_total = 0
    last_rows: Dict[str, int] = {}
    major_rows_for_sum: List[int] = []
    preview_rows: List[Dict[str, Any]] = []

    cur_r = 4
    for y_idx, y in enumerate(years):
        ws_q.cell(cur_r, 2, f"Năm {y}").font = font_year
        for c in range(1, 8):
            cell = ws_q.cell(cur_r, c)
            cell.border = border_all
            cell.fill = year_fill
        cur_r += 1

        rows_spec = [
            ("gtgt", "1", "Thuế GTGT"),
            ("gtgt_vl", "", "Thuế GTGT vãng lai"),
            ("tndn", "2", "Thuế TNDN"),
            ("tncn", "3", "Thuế TNCN"),
            ("nt_tong", "4", "Thuế nhà thầu"),
            ("nt_gtgt", "", "Trong đó:\n+ Thuế GTGT"),
            ("nt_tndn", "", "+ Thuế TNDN"),
            ("lpmb", "5", "Lệ phí môn bài"),
        ]
        this_rows: Dict[str, int] = {}
        for key, stt, label in rows_spec:
            this_rows[key] = cur_r
            ws_q.cell(cur_r, 1, stt).alignment = align_center
            ws_q.cell(cur_r, 2, label).alignment = align_left
            for c in range(1, 8):
                cell = ws_q.cell(cur_r, c)
                cell.font = font_bold if key in ("gtgt", "tndn", "tncn", "nt_tong", "lpmb") else font_regular
                cell.border = border_all
                if c >= 3:
                    cell.alignment = align_right
                    cell.number_format = num_fmt
            if key == "nt_gtgt":
                ws_q.row_dimensions[cur_r].height = 30
            cur_r += 1

        major_rows_for_sum.extend([
            this_rows["gtgt"],
            this_rows["gtgt_vl"],
            this_rows["tndn"],
            this_rows["tncn"],
            this_rows["nt_tong"],
            this_rows["lpmb"],
        ])

        # 1) Thuế GTGT (1701)
        r_g = this_rows["gtgt"]
        if y_idx == 0:
            h_val = max(0, round(metrics["dk_gtgt_qt_truoc"]))
            i_val = max(0, round(metrics["dk_gtgt_c2_prev"]))
            opening_bb["1701"] = h_val + i_val
            ws_q.cell(r_g, 8, h_val).number_format = num_fmt
            ws_q.cell(r_g, 9, i_val).number_format = num_fmt
            ws_q.cell(r_g, 8).font = font_regular
            ws_q.cell(r_g, 9).font = font_regular
            if h_val != 0:
                qt_note = ", ".join(metrics["dk_gtgt_qt_notes"]) or "QT kỳ trước nộp trong kỳ kiểm tra"
                ws_q.cell(r_g, 8).comment = Comment(f"Số nộp của {qt_note}", "QHNS")
            if i_val != 0:
                c2_note = ", ".join(metrics["dk_gtgt_c2_notes"]) or f"các kỳ trước {start_year}"
                ws_q.cell(r_g, 9).comment = Comment(
                    f"Số nộp các kỳ trước ({c2_note}) nộp trong kỳ kiểm tra (không gồm nộp thừa kỳ trước; xem đối chiếu tại DoiChieu_QHNS)",
                    "QHNS",
                )
            ws_q.cell(r_g, 3, f"=H{r_g}+I{r_g}")
            gtgt_open_num = opening_bb["1701"]
        else:
            ws_q.cell(r_g, 3, f"=G{prev_rows['gtgt']}")
            gtgt_open_num = prev_rows["_gtgt_close"]

        gtgt_ps = round(metrics["gtgt_tk_by_ky"][y])
        gtgt_nop = round(metrics["gtgt_c2_by_ht"][y])
        ws_q.cell(r_g, 4, gtgt_ps)
        ws_q.cell(r_g, 6, gtgt_nop)
        gtgt_sp_notes = special_nop_notes.get(("1701", y), [])
        if gtgt_sp_notes:
            ws_q.cell(r_g, 6).comment = Comment(
                "GD C2 + NT/HC/C5 theo ngày hạch toán trên tổng quan (bao gồm: " + "; ".join(gtgt_sp_notes) + ")",
                "QHNS",
            )
        ws_q.cell(r_g, 7, f"=C{r_g}+D{r_g}+E{r_g}-F{r_g}")
        this_rows["_gtgt_close"] = gtgt_open_num + gtgt_ps - gtgt_nop
        preview_rows.append({"nam": y, "chi_tieu": "1. Thuế GTGT", "dk": gtgt_open_num, "ps": gtgt_ps, "xl": 0, "nop": gtgt_nop, "ck": this_rows["_gtgt_close"]})

        # 2) Thuế GTGT vãng lai
        r_vl = this_rows["gtgt_vl"]
        if y_idx > 0:
            ws_q.cell(r_vl, 3, f"=G{prev_rows['gtgt_vl']}")
        ws_q.cell(r_vl, 7, f"=C{r_vl}+D{r_vl}+E{r_vl}-F{r_vl}")

        # 3) Thuế TNDN (1052)
        r_td = this_rows["tndn"]
        if y_idx == 0:
            h_td = max(0, round(metrics["dk_tndn_h"]))
            i_td = max(0, round(metrics["dk_tndn_i"]))
            opening_bb["1052"] = h_td + i_td
            if opening_bb["1052"] > 0:
                ws_q.cell(r_td, 8, h_td).number_format = num_fmt
                ws_q.cell(r_td, 9, i_td).number_format = num_fmt
                ws_q.cell(r_td, 8).font = font_regular
                ws_q.cell(r_td, 9).font = font_regular
                ws_q.cell(r_td, 3, f"=H{r_td}+I{r_td}")
            else:
                ws_q.cell(r_td, 3, 0)
            tndn_open_num = opening_bb["1052"]
        else:
            ws_q.cell(r_td, 3, f"=G{prev_rows['tndn']}")
            tndn_open_num = prev_rows["_tndn_close"]

        tndn_ps = round(metrics["tndn_tk_qt_by_ky"][y])
        tndn_nop = round(metrics["tndn_c2_by_ht"][y])
        ws_q.cell(r_td, 4, tndn_ps)
        ws_q.cell(r_td, 6, tndn_nop)
        tndn_sp_notes = special_nop_notes.get(("1052", y), [])
        if tndn_sp_notes:
            ws_q.cell(r_td, 6).comment = Comment(
                "GD C2 + NT/HC/C5 theo ngày hạch toán (bao gồm: " + "; ".join(tndn_sp_notes) + ")",
                "QHNS",
            )
        ws_q.cell(r_td, 7, f"=C{r_td}+D{r_td}+E{r_td}-F{r_td}")
        this_rows["_tndn_close"] = tndn_open_num + tndn_ps - tndn_nop
        preview_rows.append({"nam": y, "chi_tieu": "2. Thuế TNDN", "dk": tndn_open_num, "ps": tndn_ps, "xl": 0, "nop": tndn_nop, "ck": this_rows["_tndn_close"]})

        # 4) Thuế TNCN (1001)
        r_tn = this_rows["tncn"]
        if y_idx == 0:
            h_tn = max(0, round(metrics["dk_tncn_c2_prev"]))
            i_tn = round(metrics["dk_tncn_qt_prev"])
            if h_tn + i_tn < 0:
                h_tn, i_tn = 0, 0
            opening_bb["1001"] = h_tn + i_tn
            ws_q.cell(r_tn, 8, h_tn).number_format = num_fmt
            ws_q.cell(r_tn, 9, i_tn).number_format = num_fmt
            ws_q.cell(r_tn, 8).font = font_regular
            ws_q.cell(r_tn, 9).font = font_regular
            if h_tn != 0:
                c2_tn_note = ", ".join(metrics["dk_tncn_c2_notes"]) or f"các kỳ trước {start_year}"
                ws_q.cell(r_tn, 8).comment = Comment(f"Số nộp các kỳ trước ({c2_tn_note}) nộp trong kỳ kiểm tra", "QHNS")
            if i_tn != 0:
                ws_q.cell(r_tn, 9).comment = Comment(
                    f"Số QT {start_year - 1} (TQ + TH) (không gồm số nộp thừa lũy kế kỳ trước; xem đối chiếu tại DoiChieu_QHNS)",
                    "QHNS",
                )
            ws_q.cell(r_tn, 3, f"=H{r_tn}+I{r_tn}")
            tncn_open_num = opening_bb["1001"]
        else:
            ws_q.cell(r_tn, 3, f"=G{prev_rows['tncn']}")
            tncn_open_num = prev_rows["_tncn_close"]

        pp_other_y = round(tncn_pp_other_by_ky[y])
        pp_other_total += pp_other_y
        tncn_ps = round(metrics["tncn_tk_th_tq_by_ky"][y]) + pp_other_y
        tncn_nop = round(metrics["tncn_c2_by_ht"][y])
        ws_q.cell(r_tn, 4, tncn_ps)
        if pp_other_y != 0:
            ws_q.cell(r_tn, 4).comment = Comment(
                f"Đã bao gồm TNCN phân bổ (PP) tại CQT khác: {pp_other_y:,.0f} (số nộp tại CQT khác tách riêng ở TQ_CQT_Khac)",
                "QHNS",
            )
        ws_q.cell(r_tn, 6, tncn_nop)
        tncn_sp_notes = special_nop_notes.get(("1001", y), [])
        if tncn_sp_notes:
            ws_q.cell(r_tn, 6).comment = Comment(
                "GD C2 + NT/HC/C5 theo ngày hạch toán (bao gồm: " + "; ".join(tncn_sp_notes) + ")",
                "QHNS",
            )
        ws_q.cell(r_tn, 7, f"=C{r_tn}+D{r_tn}+E{r_tn}-F{r_tn}")
        this_rows["_tncn_close"] = tncn_open_num + tncn_ps - tncn_nop
        preview_rows.append({"nam": y, "chi_tieu": "3. Thuế TNCN", "dk": tncn_open_num, "ps": tncn_ps, "xl": 0, "nop": tncn_nop, "ck": this_rows["_tncn_close"]})

        # 5) Thuế Nhà Thầu (Tổng + GTGT + TNDN)
        r_nt = this_rows["nt_tong"]
        r_nt_g = this_rows["nt_gtgt"]
        r_nt_t = this_rows["nt_tndn"]
        if ntnn_metrics is not None:
            if y_idx == 0:
                open_ntg = max(0, round(ntnn_metrics["opening_exact"]["1701"]))
                open_ntt = max(0, round(ntnn_metrics["opening_exact"]["1052"]))
                opening_bb["NT_1701"] = open_ntg
                opening_bb["NT_1052"] = open_ntt
                ws_q.cell(r_nt_g, 3, open_ntg)
                ws_q.cell(r_nt_t, 3, open_ntt)
                ws_q.cell(r_nt, 3, f"=C{r_nt_g}+C{r_nt_t}")
                ntg_open_num, ntt_open_num = open_ntg, open_ntt
            else:
                ws_q.cell(r_nt, 3, f"=G{prev_rows['nt_tong']}")
                ws_q.cell(r_nt_g, 3, f"=G{prev_rows['nt_gtgt']}")
                ws_q.cell(r_nt_t, 3, f"=G{prev_rows['nt_tndn']}")
                ntg_open_num, ntt_open_num = prev_rows["_ntg_close"], prev_rows["_ntt_close"]

            ntg_ps = round(ntnn_metrics["gtgt_tk_by_ky"][y])
            ntg_nop = round(ntnn_metrics["gtgt_c2_by_ht"][y])
            ntt_ps = round(ntnn_metrics["tndn_tk_qt_by_ky"][y])
            ntt_nop = round(ntnn_metrics["tndn_c2_by_ht"][y])
            ws_q.cell(r_nt_g, 4, ntg_ps)
            ws_q.cell(r_nt_g, 6, ntg_nop)
            ws_q.cell(r_nt_t, 4, ntt_ps)
            ws_q.cell(r_nt_t, 6, ntt_nop)
            ws_q.cell(r_nt, 4, f"=D{r_nt_g}+D{r_nt_t}")
            ws_q.cell(r_nt, 5, f"=E{r_nt_g}+E{r_nt_t}")
            ws_q.cell(r_nt, 6, f"=F{r_nt_g}+F{r_nt_t}")
            this_rows["_ntg_close"] = ntg_open_num + ntg_ps - ntg_nop
            this_rows["_ntt_close"] = ntt_open_num + ntt_ps - ntt_nop
            preview_rows.append({
                "nam": y,
                "chi_tieu": "4. Thuế nhà thầu",
                "dk": ntg_open_num + ntt_open_num,
                "ps": ntg_ps + ntt_ps,
                "xl": 0,
                "nop": ntg_nop + ntt_nop,
                "ck": this_rows["_ntg_close"] + this_rows["_ntt_close"],
            })
        else:
            if y_idx > 0:
                ws_q.cell(r_nt, 3, f"=G{prev_rows['nt_tong']}")
                ws_q.cell(r_nt_g, 3, f"=G{prev_rows['nt_gtgt']}")
                ws_q.cell(r_nt_t, 3, f"=G{prev_rows['nt_tndn']}")
            this_rows["_ntg_close"] = 0
            this_rows["_ntt_close"] = 0

        ws_q.cell(r_nt_g, 7, f"=C{r_nt_g}+D{r_nt_g}+E{r_nt_g}-F{r_nt_g}")
        ws_q.cell(r_nt_t, 7, f"=C{r_nt_t}+D{r_nt_t}+E{r_nt_t}-F{r_nt_t}")
        ws_q.cell(r_nt, 7, f"=G{r_nt_g}+G{r_nt_t}")

        # 6) Lệ phí môn bài (2862/2863/2864 & 1801..1804)
        r_mb = this_rows["lpmb"]
        if y_idx == 0:
            open_mb = max(0, round(metrics["opening_exact"]["LPMB"]))
            opening_bb["LPMB"] = open_mb
            if open_mb > 0:
                ws_q.cell(r_mb, 8, 0).number_format = num_fmt
                ws_q.cell(r_mb, 9, open_mb).number_format = num_fmt
                ws_q.cell(r_mb, 3, f"=H{r_mb}+I{r_mb}")
            else:
                ws_q.cell(r_mb, 3, 0)
            mb_open_num = open_mb
        else:
            ws_q.cell(r_mb, 3, f"=G{prev_rows['lpmb']}")
            mb_open_num = prev_rows["_mb_close"]

        mb_ps = round(metrics["lpmb_ps_by_ky"][y])
        mb_nop = round(metrics["lpmb_c2_by_ht"][y])
        ws_q.cell(r_mb, 4, mb_ps)
        ps_detail = metrics["lpmb_ps_detail"].get(y, {})
        if ps_detail:
            ps_parts = [f"TM {tm}: {round(v):,.0f}" for tm, v in sorted(ps_detail.items()) if round(v) != 0]
            if ps_parts:
                ws_q.cell(r_mb, 4).comment = Comment("Phát sinh LPMB trên TQ: " + "; ".join(ps_parts), "QHNS")
        ws_q.cell(r_mb, 6, mb_nop)
        nop_detail = metrics["lpmb_nop_detail"].get(y, {})
        if nop_detail:
            nop_parts = [f"TM {tm}: {round(v):,.0f}" for tm, v in sorted(nop_detail.items()) if round(v) != 0]
            if nop_parts:
                ws_q.cell(r_mb, 6).comment = Comment("Đã nộp LPMB theo ngày HT trên TQ: " + "; ".join(nop_parts), "QHNS")
        ws_q.cell(r_mb, 7, f"=C{r_mb}+D{r_mb}+E{r_mb}-F{r_mb}")
        this_rows["_mb_close"] = mb_open_num + mb_ps - mb_nop
        preview_rows.append({"nam": y, "chi_tieu": "5. Lệ phí môn bài", "dk": mb_open_num, "ps": mb_ps, "xl": 0, "nop": mb_nop, "ck": this_rows["_mb_close"]})

        if y_idx == len(years) - 1:
            last_rows = this_rows
        prev_rows = this_rows

    # Dòng TỔNG CỘNG cuối bảng QHNS (không cộng trùng 2 dòng con của Thuế nhà thầu)
    r_tot = cur_r
    ws_q.cell(r_tot, 2, "TỔNG CỘNG").font = font_hdr
    for col_idx, col_let in ((4, "D"), (5, "E"), (6, "F")):
        expr = "+".join(f"{col_let}{rr}" for rr in major_rows_for_sum)
        ws_q.cell(r_tot, col_idx, f"={expr}" if expr else 0)
    for c in range(1, 8):
        cell = ws_q.cell(r_tot, c)
        cell.font = font_hdr
        cell.border = border_all
        if c >= 3:
            cell.alignment = align_right
            cell.number_format = num_fmt

    col_widths = {1: 6, 2: 28, 3: 18, 4: 18, 5: 18, 6: 18, 7: 20, 8: 16, 9: 16}
    for c_idx, w in col_widths.items():
        ws_q.column_dimensions[get_column_letter(c_idx)].width = w

    # --- 2. XÂY DỰNG SHEET `DoiChieu_QHNS` (KHỚP 100% — 0 ĐỒNG VỚI SỔ TQ) ---
    if "DoiChieu_QHNS" in wb.sheetnames:
        del wb["DoiChieu_QHNS"]
    ws_dc = wb.create_sheet("DoiChieu_QHNS")

    ok_fill = PatternFill("solid", fgColor="E2EFDA")
    title_font = Font(name="Times New Roman", size=12, bold=True, color="1F4E78")

    ws_dc["A1"] = f"BẢNG 1: ĐỐI CHIẾU SỐ DƯ CUỐI KỲ NĂM {end_year} GIỮA BIÊN BẢN (QHNS) VÀ SỔ TỔNG QUAN (TQ)"
    ws_dc["A1"].font = title_font
    ws_dc.merge_cells("A1:I1")
    ws_dc.row_dimensions[1].height = 24

    dc_headers = [
        "Sắc thuế",
        "Tiểu mục",
        "Dư cuối trên QHNS\n(Số vào Biên bản)",
        "Số nộp thừa / ĐC đầu kỳ\n(Không ghi vào Biên bản)",
        "Số xử lý qua thanh tra\n(Cột 5 QHNS)",
        "Chênh lệch phân bổ PP\n/ làm tròn",
        "Dư cuối quy đổi\nkhớp thực tế",
        "Dư cuối thực tế\ntrên Sổ TQ",
        "Chênh lệch\n(0 = KHỚP 100%)",
    ]
    for c_idx, h_text in enumerate(dc_headers, start=1):
        cell = ws_dc.cell(2, c_idx, h_text)
        cell.font = font_hdr
        cell.alignment = align_center
        cell.border = border_all
        cell.fill = header_fill
    ws_dc.row_dimensions[2].height = 34

    other_tms = metrics.get("other_tms", []) if has_main_tq else []
    ntnn_other_tms = ntnn_metrics.get("other_tms", []) if ntnn_metrics is not None else []
    main_core_count = 4 if has_main_tq else 0
    ntnn_core_count = 2 if ntnn_metrics is not None else 0

    b1_start_row = 3
    b1_total_rows = main_core_count + ntnn_core_count + len(other_tms) + len(ntnn_other_tms)
    b1_sum_row = b1_start_row + b1_total_rows
    b2_title_row = b1_sum_row + 2
    b2_header_row = b2_title_row + 1
    b2_data_start = b2_header_row + 1

    # Bảng 2: Chi tiết khớp thực tế tất cả tiểu mục từng năm
    ws_dc.cell(
        b2_title_row,
        1,
        f"BẢNG 2: CHI TIẾT QUAN HỆ NGÂN SÁCH KHỚP THỰC TẾ TẤT CẢ CÁC SẮC THUẾ TRÊN SỔ TỔNG QUAN ({start_year}–{end_year})",
    ).font = title_font
    ws_dc.merge_cells(start_row=b2_title_row, start_column=1, end_row=b2_title_row, end_column=7)
    ws_dc.row_dimensions[b2_title_row].height = 24

    b2_headers = [
        "STT",
        "CHỈ TIÊU / TIỂU MỤC",
        "Số kỳ trước chuyển sang\n(Thực tế TQ)",
        "Phát sinh phải nộp\n(Theo Sổ TQ)",
        "Điều chỉnh / Xử lý",
        "Số đã nộp / Hoàn trả\n(Theo Sổ TQ)",
        "Số còn phải nộp\n(Khớp thực tế TQ)",
    ]
    for c_idx, h_text in enumerate(b2_headers, start=1):
        cell = ws_dc.cell(b2_header_row, c_idx, h_text)
        cell.font = font_hdr
        cell.alignment = align_center
        cell.border = border_all
        cell.fill = header_fill
    ws_dc.row_dimensions[b2_header_row].height = 30

    b2_rows_spec: List[Tuple[str, str, str, Dict[int, float], Dict[int, float], float]] = []
    next_stt = 1
    if has_main_tq:
        b2_rows_spec.extend([
            ("1701", "1", "Thuế GTGT (1701)", metrics["gtgt_tk_by_ky"], metrics["gtgt_c2_by_ht"], metrics["opening_exact"]["1701"]),
            ("1052", "2", "Thuế TNDN (1052)", metrics["tndn_tk_qt_by_ky"], metrics["tndn_c2_by_ht"], metrics["opening_exact"]["1052"]),
            ("1001", "3", "Thuế TNCN (1001)", metrics["tncn_tk_th_tq_by_ky"], metrics["tncn_c2_by_ht"], metrics["opening_exact"]["1001"]),
            ("LPMB", "4", "Lệ phí môn bài (2862/2863/2864)", metrics["lpmb_ps_by_ky"], metrics["lpmb_c2_by_ht"], metrics["opening_exact"]["LPMB"]),
        ])
        next_stt = 5
    if ntnn_metrics is not None:
        b2_rows_spec.append(
            ("NT_1701", str(next_stt), "Thuế GTGT Nhà thầu (1701 - TQ_NTNN)", ntnn_metrics["gtgt_tk_by_ky"], ntnn_metrics["gtgt_c2_by_ht"], ntnn_metrics["opening_exact"]["1701"])
        )
        next_stt += 1
        b2_rows_spec.append(
            ("NT_1052", str(next_stt), "Thuế TNDN Nhà thầu (1052 - TQ_NTNN)", ntnn_metrics["tndn_tk_qt_by_ky"], ntnn_metrics["tndn_c2_by_ht"], ntnn_metrics["opening_exact"]["1052"])
        )
        next_stt += 1
    for o_tm in other_tms:
        o_name = TIEU_MUC_NAMES.get(o_tm, "Khoản thu khác")
        b2_rows_spec.append((o_tm, str(next_stt), f"{o_name} ({o_tm})", metrics["other_ps_by_ky"][o_tm], metrics["other_nop_by_ht"][o_tm], metrics["opening_exact"][o_tm]))
        next_stt += 1
    if ntnn_metrics is not None:
        for o_tm in ntnn_other_tms:
            o_name = TIEU_MUC_NAMES.get(o_tm, "Khoản thu khác NTNN")
            b2_rows_spec.append((f"NT_{o_tm}", str(next_stt), f"{o_name} ({o_tm} - TQ_NTNN)", ntnn_metrics["other_ps_by_ky"][o_tm], ntnn_metrics["other_nop_by_ht"][o_tm], ntnn_metrics["opening_exact"][o_tm]))
            next_stt += 1

    dc_r = b2_data_start
    dc_prev: Dict[str, int] = {}
    dc_last_year_rows: Dict[str, int] = {}
    for y_idx, y in enumerate(years):
        ws_dc.cell(dc_r, 2, f"Năm {y}").font = font_year
        for c in range(1, 8):
            cell = ws_dc.cell(dc_r, c)
            cell.border = border_all
            cell.fill = year_fill
        dc_r += 1

        dc_this: Dict[str, int] = {}
        for tm_key, stt, label, ps_map, nop_map, open_ex in b2_rows_spec:
            dc_this[tm_key] = dc_r
            ws_dc.cell(dc_r, 1, stt).alignment = align_center
            ws_dc.cell(dc_r, 2, label).alignment = align_left
            if y_idx == 0:
                ws_dc.cell(dc_r, 3, round(open_ex))
            else:
                ws_dc.cell(dc_r, 3, f"=G{dc_prev[tm_key]}")
            ws_dc.cell(dc_r, 4, round(ps_map[y]))
            ws_dc.cell(dc_r, 5, 0)
            ws_dc.cell(dc_r, 6, round(nop_map[y]))
            ws_dc.cell(dc_r, 7, f"=C{dc_r}+D{dc_r}+E{dc_r}-F{dc_r}")
            for c in range(1, 8):
                cell = ws_dc.cell(dc_r, c)
                cell.font = font_bold if c in (2, 7) else font_regular
                cell.border = border_all
                if c >= 3:
                    cell.alignment = align_right
                    cell.number_format = num_fmt
            dc_r += 1
        dc_prev = dc_this
        if y_idx == len(years) - 1:
            dc_last_year_rows = dc_this

    # Điền Bảng 1
    dc_specs = []
    if has_main_tq:
        dc_specs.extend([
            ("Thuế GTGT", "1701", "1701", last_rows.get("gtgt"), metrics["gtgt_tk_by_ky"], metrics["gtgt_c2_by_ht"], metrics["opening_exact"]["1701"], True, 0),
            ("Thuế TNDN", "1052", "1052", last_rows.get("tndn"), metrics["tndn_tk_qt_by_ky"], metrics["tndn_c2_by_ht"], metrics["opening_exact"]["1052"], True, 0),
            ("Thuế TNCN", "1001", "1001", last_rows.get("tncn"), metrics["tncn_tk_th_tq_by_ky"], metrics["tncn_c2_by_ht"], metrics["opening_exact"]["1001"], True, pp_other_total),
            ("Lệ phí môn bài", "LPMB", "2862/2863/2864", last_rows.get("lpmb"), metrics["lpmb_ps_by_ky"], metrics["lpmb_c2_by_ht"], metrics["opening_exact"]["LPMB"], True, 0),
        ])
    if ntnn_metrics is not None:
        dc_specs.append(
            ("Thuế GTGT Nhà thầu (TQ_NTNN)", "NT_1701", "1701 (NTNN)", last_rows.get("nt_gtgt"), ntnn_metrics["gtgt_tk_by_ky"], ntnn_metrics["gtgt_c2_by_ht"], ntnn_metrics["opening_exact"]["1701"], True, 0)
        )
        dc_specs.append(
            ("Thuế TNDN Nhà thầu (TQ_NTNN)", "NT_1052", "1052 (NTNN)", last_rows.get("nt_tndn"), ntnn_metrics["tndn_tk_qt_by_ky"], ntnn_metrics["tndn_c2_by_ht"], ntnn_metrics["opening_exact"]["1052"], True, 0)
        )
    for o_tm in other_tms:
        o_name = TIEU_MUC_NAMES.get(o_tm, f"Tiểu mục {o_tm}")
        dc_specs.append((o_name, o_tm, o_tm, None, metrics["other_ps_by_ky"][o_tm], metrics["other_nop_by_ht"][o_tm], metrics["opening_exact"][o_tm], False, 0))
    if ntnn_metrics is not None:
        for o_tm in ntnn_other_tms:
            o_name = TIEU_MUC_NAMES.get(o_tm, f"Tiểu mục {o_tm}")
            dc_specs.append((f"{o_name} (TQ_NTNN)", f"NT_{o_tm}", f"{o_tm} (NTNN)", None, ntnn_metrics["other_ps_by_ky"][o_tm], ntnn_metrics["other_nop_by_ht"][o_tm], ntnn_metrics["opening_exact"][o_tm], False, 0))

    dc_r = b1_start_row
    reconcile_summary: List[Dict[str, Any]] = []
    for label, tm_key, tm_disp, r_last_q, ps_map, nop_map, open_ex_raw, is_on_qhns, pp_adj in dc_specs:
        open_exact_val = round(open_ex_raw)
        tq_close_val = round(open_ex_raw + sum(ps_map.values()) - sum(nop_map.values()))

        ws_dc.cell(dc_r, 1, label).alignment = align_left
        ws_dc.cell(dc_r, 2, tm_disp).alignment = align_center
        if is_on_qhns:
            open_diff_val = open_exact_val - opening_bb[tm_key]
            ws_dc.cell(dc_r, 3, f"='QHNS'!G{r_last_q}" if r_last_q else 0)
            ws_dc.cell(dc_r, 4, open_diff_val)
            if open_diff_val != 0:
                ws_dc.cell(dc_r, 4).comment = Comment(
                    f"Đầu kỳ thực tế trên TQ ({open_exact_val:,.0f}) − Đầu kỳ ghi vào Biên bản QHNS ({opening_bb[tm_key]:,.0f}) = {open_diff_val:+,.0f}",
                    "QHNS",
                )
            ws_dc.cell(dc_r, 5, 0)
            ws_dc.cell(dc_r, 6, pp_adj)
            if pp_adj != 0:
                ws_dc.cell(dc_r, 6).comment = Comment(
                    f"Phần TNCN phân bổ (PP) tại CQT khác đã cộng vào Cột (4) QHNS: {pp_adj:,.0f}",
                    "QHNS",
                )
            qhns_close_num = opening_bb[tm_key] + round(sum(ps_map.values())) + pp_adj - round(sum(nop_map.values()))
            converted_close = qhns_close_num + open_diff_val - pp_adj
        else:
            ws_dc.cell(dc_r, 3, 0)
            b2_last_r = dc_last_year_rows.get(tm_key)
            ws_dc.cell(dc_r, 4, f"=G{b2_last_r}" if b2_last_r else tq_close_val)
            ws_dc.cell(dc_r, 4).comment = Comment(
                "Tiểu mục ngoài biểu QHNS Biên bản — liên kết trực tiếp số dư cuối kỳ từ Bảng 2 (Sổ TQ)",
                "QHNS",
            )
            ws_dc.cell(dc_r, 5, 0)
            ws_dc.cell(dc_r, 6, 0)
            qhns_close_num = 0
            converted_close = tq_close_val

        ws_dc.cell(dc_r, 7, f"=C{dc_r}+D{dc_r}-E{dc_r}-F{dc_r}")
        ws_dc.cell(dc_r, 8, tq_close_val)
        ws_dc.cell(dc_r, 9, f"=G{dc_r}-H{dc_r}")

        for c in range(1, 10):
            cell = ws_dc.cell(dc_r, c)
            cell.font = font_bold if c in (1, 7, 8, 9) else font_regular
            cell.border = border_all
            if c >= 3:
                cell.alignment = align_right
                cell.number_format = num_fmt
        ws_dc.cell(dc_r, 9).fill = ok_fill

        reconcile_summary.append({
            "sac_thue": label,
            "tieu_muc": tm_disp,
            "du_qhns": qhns_close_num,
            "du_tq": tq_close_val,
            "chenh_lech": converted_close - tq_close_val,
        })
        dc_r += 1

    # Dòng TỔNG CỘNG cuối Bảng 1
    ws_dc.cell(b1_sum_row, 1, "TỔNG CỘNG TẤT CẢ SẮC THUẾ TRÊN TQ").alignment = align_left
    ws_dc.cell(b1_sum_row, 2, "Tất cả TM").alignment = align_center
    for c_col, col_let in ((3, "C"), (4, "D"), (5, "E"), (6, "F"), (7, "G"), (8, "H"), (9, "I")):
        if b1_sum_row > b1_start_row:
            ws_dc.cell(b1_sum_row, c_col, f"=SUM({col_let}{b1_start_row}:{col_let}{b1_sum_row - 1})")
        else:
            ws_dc.cell(b1_sum_row, c_col, 0)
    for c in range(1, 10):
        cell = ws_dc.cell(b1_sum_row, c)
        cell.font = font_hdr
        cell.border = border_all
        cell.fill = year_fill
        if c >= 3:
            cell.alignment = align_right
            cell.number_format = num_fmt
    ws_dc.cell(b1_sum_row, 9).fill = ok_fill

    dc_widths = {1: 36, 2: 24, 3: 20, 4: 22, 5: 20, 6: 20, 7: 20, 8: 20, 9: 20}
    for c_idx, w in dc_widths.items():
        ws_dc.column_dimensions[get_column_letter(c_idx)].width = w

    # --- 3. SHEET `TQ_CQT_Khac` NẾU CÓ ---
    if other_cqt_entries:
        _write_other_cqt_sheet(wb, other_cqt_entries, norm_cqt or "7901")
        other_cqts = sorted({item.get("cqt") or "Khác" for _, item in other_cqt_entries})
        alerts.append(
            f"Đã tách riêng {len(other_cqt_entries)} dòng giao dịch tại CQT khác {norm_cqt} "
            f"({', '.join(other_cqts)}) sang sheet 'TQ_CQT_Khac'."
        )

    return {
        "years": years,
        "alerts": alerts,
        "metrics": metrics,
        "ntnn_metrics": ntnn_metrics,
        "target_cqt": norm_cqt,
        "other_cqt_count": len(other_cqt_entries),
        "preview_rows": preview_rows,
        "reconcile_summary": reconcile_summary,
    }
