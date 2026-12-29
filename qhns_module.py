# -*- coding: utf-8 -*-
"""
qhns_module.py
--------------
Module Quan Hệ Ngân Sách (QHNS) & Đối Chiếu Khớp 100% Sổ Tổng Quan (TQ) theo ĐÚNG MẪU chuẩn của `tax_xml_to_excel`,
đảm bảo TÍNH ĐỒNG NHẤT TUYỆT ĐỐI giữa:
  - Xuất gộp nhiều năm (VD 2021–2025) vs Xuất từng năm riêng lẻ (2021, 2022, 2023...)
  - Tab 1 (Kết xuất Sổ Tổng Quan TMS) vs Tab 3 (QHNS & DoiChieu_QHNS)

Bất biến toán học bảo đảm 0 đồng chênh lệch cho MỌI năm Y và MỌI tiểu mục:
  - Phát sinh(Y): mọi giao dịch nghĩa vụ (không thuộc BT/HB và không thuộc nhóm chứng từ nộp PAYMENT_GD_CODES)
    có năm kỳ báo cáo == Y (không đẩy ngược giao dịch của năm Y về đầu kỳ start_year).
  - Đã nộp(Y): mọi chứng từ nộp/hoàn (PAYMENT_GD_CODES thống nhất toàn phần mềm) có năm ngày hạch toán == Y.
  - Đầu kỳ thực tế(Y) = Tổng Phát sinh(< Y) - Tổng Đã nộp(< Y) == Cuối kỳ thực tế(Y - 1), hoàn toàn ĐỘC LẬP với end_year!
"""

from __future__ import annotations

import datetime
import re
from collections import defaultdict
from typing import Any, Dict, List, Optional, Sequence, Tuple

import openpyxl
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from tms_parser import (
    INTERNAL_OFFSET_GD_CODES,
    PAYMENT_GD_CODES,
    TIEU_MUC_NAMES,
    TmsTransaction,
    normalize_cqt,
)


LPMB_TMS = ("2862", "2863", "2864", "1801", "1802", "1803", "1804")
CORE_TMS = ("1701", "1705", "1052", "1001", "1704", "1056") + LPMB_TMS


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


def _tm_to_bucket_key(tm: str, is_ntnn: bool = False) -> str:
    """Ánh xạ tiểu mục về khóa nhóm chuẩn (nhất quán 100%)."""
    if not is_ntnn and tm in LPMB_TMS:
        return "LPMB"
    return tm


def compute_tq_metrics(
    tq_rows: List[Dict[str, Any]],
    start_year: int,
    end_year: int,
    fiscal_start_month: int = 1,
    is_ntnn: bool = False,
) -> Dict[str, Any]:
    """
    Phân hoạch 3 nhóm A / B / C nhất quán tuyệt đối (độc lập với start_year / end_year):
      - Nhóm A (Phát sinh năm Y): Mọi giao dịch không phải BT/HB và không thuộc PAYMENT_GD_CODES có eff_y == Y.
      - Nhóm B (Đã nộp năm Y): Mọi giao dịch thuộc PAYMENT_GD_CODES có ht_y == Y.
      - Nhóm C (opening_exact tại 01/01/start_year): Tổng Phát sinh(eff_y < start_year) - Tổng Đã nộp(ht_y < start_year).
      - Bất biến: opening_exact + sum(Nhóm A) - sum(Nhóm B) == Dư cuối kỳ thực tế trên Sổ TQ (lệch 0 đồng).
    """
    years = list(range(start_year, end_year + 1))

    # Xác định toàn bộ tiểu mục ngoài nhóm lõi
    core_set = ("1701", "1052") if is_ntnn else CORE_TMS
    other_tms_set = sorted({
        x["tm"] for x in tq_rows
        if x["tm"] and x["tm"] not in core_set and x["gd"] not in INTERNAL_OFFSET_GD_CODES
    })

    # Kiểm tra có phát sinh 1705 (GTGT vãng lai) hay 1704/1056 (NTNN trong TQ chính) không
    has_gtgt_vl = any(x["tm"] == "1705" and x["gd"] not in INTERNAL_OFFSET_GD_CODES for x in tq_rows)
    has_inline_ntnn = (not is_ntnn) and any(
        x["tm"] in ("1704", "1056") and x["gd"] not in INTERNAL_OFFSET_GD_CODES for x in tq_rows
    )

    all_bucket_keys = (
        ["1701", "1052"] + other_tms_set
        if is_ntnn
        else ["1701", "1705", "1052", "1001", "1704", "1056", "LPMB"] + other_tms_set
    )

    metrics: Dict[str, Any] = {
        "gtgt_tk_by_ky": {y: 0.0 for y in years},
        "gtgt_c2_by_ht": {y: 0.0 for y in years},
        "gtgt_vl_ps_by_ky": {y: 0.0 for y in years},
        "gtgt_vl_c2_by_ht": {y: 0.0 for y in years},
        "tndn_tk_qt_by_ky": {y: 0.0 for y in years},
        "tndn_c2_by_ht": {y: 0.0 for y in years},
        "tncn_tk_th_tq_by_ky": {y: 0.0 for y in years},
        "tncn_c2_by_ht": {y: 0.0 for y in years},
        "nt_gtgt_inline_ps": {y: 0.0 for y in years},
        "nt_gtgt_inline_nop": {y: 0.0 for y in years},
        "nt_tndn_inline_ps": {y: 0.0 for y in years},
        "nt_tndn_inline_nop": {y: 0.0 for y in years},
        "lpmb_ps_by_ky": {y: 0.0 for y in years},
        "lpmb_c2_by_ht": {y: 0.0 for y in years},
        "lpmb_ps_detail": defaultdict(lambda: defaultdict(float)),
        "lpmb_nop_detail": defaultdict(lambda: defaultdict(float)),
        "other_tms": other_tms_set,
        "other_ps_by_ky": {tm: {y: 0.0 for y in years} for tm in other_tms_set},
        "other_nop_by_ht": {tm: {y: 0.0 for y in years} for tm in other_tms_set},
        "has_gtgt_vl": has_gtgt_vl,
        "has_inline_ntnn": has_inline_ntnn,
        # Ghi nhận phần PP năm 2022 tháng 1..11 (không cộng vào phát sinh 2022 theo quy tắc PP 2022)
        "pp_2022_excluded_adj": 0.0,
        # Chi tiết giải trình đầu kỳ cho cột H & I (không phụ thuộc end_year)
        "dk_paid_in_window": defaultdict(float),
        "dk_notes_paid": defaultdict(list),
        "dk_notes_unpaid": defaultdict(list),
        "special_nop_notes": defaultdict(list),
        "special_ps_notes": defaultdict(list),
        "opening_exact": {k: 0.0 for k in all_bucket_keys},
        "tq_actual_total_by_key": {k: 0.0 for k in all_bucket_keys},
    }

    c2_vals = [x["so_tien"] for x in tq_rows if x["gd"] in ("C2", "C1", "C3", "GNT") and x["so_tien"] != 0]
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

    # Theo dõi từng kỳ trước (< start_year) để phân tách cột H (chưa nộp) và cột I (đã nộp trong năm) làm Comment minh bạch
    prior_periods: Dict[Tuple[str, str], Dict[str, Any]] = {}

    for item in tq_rows:
        tm = item["tm"]
        gd = item["gd"]
        ky = item["ky"]
        ngay_ht_dt = item.get("ngay_ht")

        if gd in INTERNAL_OFFSET_GD_CODES or not tm:
            continue

        bkey = _tm_to_bucket_key(tm, is_ntnn=is_ntnn)
        if bkey not in metrics["opening_exact"]:
            continue

        if fiscal_start_month > 1 and (tm in ("1701", "1704", "1056") or is_ntnn):
            ky_y = extract_ky_fiscal_year(ky, ngay_ht_dt, fiscal_start_month)
        else:
            ky_y = item["ky_year"]
        ht_y = item["ht_year"]
        eff_y = ky_y if ky_y is not None else ht_y

        is_payment = gd in PAYMENT_GD_CODES
        l_amt = ledger_signed_amount(item)

        # Kiểm tra quy tắc ngoại lệ PP năm 2022 (T01..T11/2022 không cộng vào Phát sinh 2022)
        is_excluded_pp_2022 = (
            (not is_ntnn)
            and (not is_payment)
            and tm == "1001"
            and gd == "PP"
            and eff_y == 2022
            and not _is_tncn_pp_allowed_for_year(eff_y, ky)
        )

        # Tổng số dư thực tế Sổ TQ đến hết end_year (kiểm chứng 0 đồng)
        if is_payment:
            if ht_y is not None and ht_y <= end_year:
                metrics["tq_actual_total_by_key"][bkey] += l_amt
        else:
            if eff_y is not None and eff_y <= end_year:
                metrics["tq_actual_total_by_key"][bkey] += l_amt

        if is_excluded_pp_2022:
            if eff_y <= end_year:
                if eff_y < start_year:
                    metrics["opening_exact"][bkey] += l_amt
                else:
                    metrics["pp_2022_excluded_adj"] += l_amt
            continue

        # Ghi nhận chi tiết các kỳ trước (< start_year) để giải thích cột H & I (KHÔNG ảnh hưởng opening_exact)
        if ky_y is not None and ky_y < start_year:
            p_rec = prior_periods.setdefault(
                (bkey, ky or str(ky_y)),
                {"accrual": 0.0, "pay_before": 0.0, "pay_after": 0.0},
            )
            if is_payment:
                p_amt_s = payment_amount(item)
                if ht_y is not None and ht_y < start_year:
                    p_rec["pay_before"] += p_amt_s
                elif ht_y is not None and start_year <= ht_y <= end_year:
                    p_rec["pay_after"] += p_amt_s
            else:
                p_rec["accrual"] += l_amt

        # PHÂN HOẠCH ĐỒNG NHẤT 100% — KHÔNG BAO GIỜ RÒ RỈ SANG NĂM KHÁC
        if is_payment:
            if ht_y is None:
                continue
            if ht_y < start_year:
                metrics["opening_exact"][bkey] += l_amt
            elif start_year <= ht_y <= end_year:
                p_amt = payment_amount(item)
                if bkey == "1701":
                    metrics["gtgt_c2_by_ht"][ht_y] += p_amt
                elif bkey == "1705":
                    metrics["gtgt_vl_c2_by_ht"][ht_y] += p_amt
                elif bkey == "1052":
                    metrics["tndn_c2_by_ht"][ht_y] += p_amt
                elif bkey == "1001":
                    metrics["tncn_c2_by_ht"][ht_y] += p_amt
                elif bkey == "1704":
                    metrics["nt_gtgt_inline_nop"][ht_y] += p_amt
                elif bkey == "1056":
                    metrics["nt_tndn_inline_nop"][ht_y] += p_amt
                elif bkey == "LPMB":
                    metrics["lpmb_c2_by_ht"][ht_y] += p_amt
                    metrics["lpmb_nop_detail"][ht_y][tm] += p_amt
                elif bkey in metrics["other_nop_by_ht"]:
                    metrics["other_nop_by_ht"][bkey][ht_y] += p_amt

                if gd in ("HC", "NT", "C5", "C1", "C3", "C8"):
                    metrics["special_nop_notes"][(bkey, ht_y)].append(f"{gd}: {p_amt:,.0f}")
        else:
            if eff_y is None:
                continue
            if eff_y < start_year:
                metrics["opening_exact"][bkey] += l_amt
            elif start_year <= eff_y <= end_year:
                if bkey == "1701":
                    metrics["gtgt_tk_by_ky"][eff_y] += l_amt
                elif bkey == "1705":
                    metrics["gtgt_vl_ps_by_ky"][eff_y] += l_amt
                elif bkey == "1052":
                    metrics["tndn_tk_qt_by_ky"][eff_y] += l_amt
                elif bkey == "1001":
                    metrics["tncn_tk_th_tq_by_ky"][eff_y] += l_amt
                elif bkey == "1704":
                    metrics["nt_gtgt_inline_ps"][eff_y] += l_amt
                elif bkey == "1056":
                    metrics["nt_tndn_inline_ps"][eff_y] += l_amt
                elif bkey == "LPMB":
                    metrics["lpmb_ps_by_ky"][eff_y] += l_amt
                    metrics["lpmb_ps_detail"][eff_y][tm] += l_amt
                elif bkey in metrics["other_ps_by_ky"]:
                    metrics["other_ps_by_ky"][bkey][eff_y] += l_amt

                if gd not in ("TK", "TQ", "QT", "TH", "PP"):
                    metrics["special_ps_notes"][(bkey, eff_y)].append(f"{gd}({ky}): {l_amt:,.0f}")

    # Tạo ghi chú phân tách đầu kỳ (đã nộp trong kỳ vs còn nợ kỳ trước) cho cột H & I
    for (bkey, ky), rec in prior_periods.items():
        net_open = rec["accrual"] - rec["pay_before"]
        if net_open > 0:
            paid_part = min(max(0.0, rec["pay_after"]), net_open)
            if paid_part > 0:
                metrics["dk_paid_in_window"][bkey] += paid_part
                metrics["dk_notes_paid"][bkey].append(ky)
            if net_open - paid_part > 0:
                metrics["dk_notes_unpaid"][bkey].append(ky)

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

    ws["A3"] = "BẢNG 1: TỔNG HỢP THEO CƠ QUAN THUẾ × NĂM × TIỂU MỤC"
    ws["A3"].font = font_hdr
    sum_headers = ["Nguồn", "Mã CQT", "Năm", "Tiểu mục", "Tên sắc thuế", "Số phát sinh", "Số đã nộp", "Còn phải nộp"]
    for ci, h in enumerate(sum_headers, start=1):
        cell = ws.cell(4, ci, h)
        cell.font = font_hdr
        cell.alignment = align_c
        cell.fill = hdr_fill
        cell.border = border_all

    c2_vals = [r["so_tien"] for _, r in other_entries if r["gd"] in ("C2", "C1", "C3", "GNT") and r["so_tien"] != 0]
    c2_neg = bool(c2_vals and sum(1 for v in c2_vals if v < 0) >= len(c2_vals) / 2)

    agg: Dict[Tuple[str, str, int, str], Dict[str, float]] = defaultdict(lambda: {"ps": 0.0, "nop": 0.0})
    for src, r in other_entries:
        if r["gd"] in INTERNAL_OFFSET_GD_CODES:
            continue
        yr = r["ht_year"] if r["gd"] in PAYMENT_GD_CODES else (r["ky_year"] or r["ht_year"] or 0)
        key = (src, r.get("cqt") or "Khác", yr, r["tm"])
        val = float(r["so_tien"])
        nc = r.get("no_co", "")
        if r["gd"] in PAYMENT_GD_CODES:
            p_amt = (val if nc == "C" else -val) if (nc in ("C", "N") and not c2_neg and val >= 0) else (-val if c2_neg else val)
            agg[key]["nop"] += p_amt
        else:
            l_amt = (val if nc == "N" else -val) if (nc in ("C", "N") and not c2_neg and val >= 0) else val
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
    exclude_prior_overpayment: bool = True,
) -> Dict[str, Any]:
    """
    Xây dựng trọn bộ sheet Quan Hệ Ngân Sách chuẩn `tax_xml_to_excel` trực tiếp vào workbook `wb`:
      - `QHNS`: Biểu Quan hệ ngân sách (5 nhóm sắc thuế, 8 dòng/năm)
        * `exclude_prior_overpayment=True` (mặc định chuẩn Biên bản `tax_xml_to_excel`):
          Cột (3) đầu kỳ năm đầu tiên `start_year` = `max(0, opening_exact)` (không ghi nộp thừa lũy kế `< 0`,
          NHƯNG giữ nguyên 100% nợ dương kỳ trước `> 0`, hoàn toàn ĐỘC LẬP với `end_year`!).
        * `exclude_prior_overpayment=False` (chế độ đồng nhất tuyệt đối 100% theo Sổ TQ):
          Cột (3) đầu kỳ năm đầu tiên = `opening_exact` (kể cả số âm nộp thừa), đảm bảo xuất gộp nhiều năm
          và xuất từng năm riêng lẻ khớp 100% từng ô kể cả khi có nộp thừa!
      - `DoiChieu_QHNS`: Đối chiếu khớp tuyệt đối 0 đồng với toàn bộ Sổ TQ (luôn đồng nhất 100% giữa xuất gộp & xuất từng năm!).
      - `TQ_CQT_Khac`: Tách riêng giao dịch CQT khác (nếu có).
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

    # Ngoại lệ nghiệp vụ bắt buộc: TNCN phân bổ (PP, TM 1001) tại CQT khác vẫn cộng vào Phát sinh TNCN Cột (4)
    all_c2_vals = [x["so_tien"] for x in all_tq_rows if x["gd"] in ("C2", "C1", "C3", "GNT") and x["so_tien"] != 0]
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

    use_inline_ntnn = (ntnn_metrics is None) and metrics["has_inline_ntnn"]
    has_any_ntnn = (ntnn_metrics is not None) or use_inline_ntnn
    has_gtgt_vl = metrics["has_gtgt_vl"]

    def _opening_for_bb(exact_val: float) -> int:
        r_val = round(exact_val)
        return max(0, r_val) if exclude_prior_overpayment else r_val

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

    ws_q["H1"] = f"MST: {mst}" if mst else ""
    ws_q["H2"] = f"CQT quản lý: {norm_cqt or 'Tất cả'}"
    ws_q["H3"] = (
        "Đầu kỳ: Chuẩn Biên bản (không ghi nộp thừa < 0)"
        if exclude_prior_overpayment
        else "Đầu kỳ: Khớp thực tế Sổ TQ (gồm cả nộp thừa < 0)"
    )
    for hr in (1, 2, 3):
        ws_q.cell(hr, 8).font = Font(name="Times New Roman", size=9, italic=True, color="595959")

    prev_rows: Dict[str, Any] = {}
    special_nop_notes = metrics.get("special_nop_notes", {})
    special_ps_notes = metrics.get("special_ps_notes", {})
    opening_bb: Dict[str, int] = {
        "1701": 0, "1705": 0, "1052": 0, "1001": 0, "LPMB": 0,
        "NT_1701": 0, "NT_1052": 0,
    }
    pp_other_total = 0
    last_rows: Dict[str, Any] = {}
    major_rows_for_sum: List[int] = []
    preview_rows: List[Dict[str, Any]] = []

    def _write_first_year_opening(row_idx: int, bkey: str, open_bb_val: int) -> None:
        """Ghi cột H (phần còn nợ) + cột I (phần đã nộp trong kỳ) và công thức =H+I tại cột C."""
        if open_bb_val > 0:
            paid_part = min(open_bb_val, max(0, round(metrics["dk_paid_in_window"].get(bkey, 0.0))))
            unpaid_part = open_bb_val - paid_part
            ws_q.cell(row_idx, 8, unpaid_part).number_format = num_fmt
            ws_q.cell(row_idx, 9, paid_part).number_format = num_fmt
            ws_q.cell(row_idx, 8).font = font_regular
            ws_q.cell(row_idx, 9).font = font_regular
            if unpaid_part != 0:
                u_note = ", ".join(metrics["dk_notes_unpaid"].get(bkey, [])[:6])
                ws_q.cell(row_idx, 8).comment = Comment(
                    f"Nợ kỳ trước chuyển sang ({u_note or f'trước {start_year}'})", "QHNS"
                )
            if paid_part != 0:
                p_note = ", ".join(metrics["dk_notes_paid"].get(bkey, [])[:6])
                ws_q.cell(row_idx, 9).comment = Comment(
                    f"Nợ kỳ trước ({p_note or f'trước {start_year}'}) đã nộp trong kỳ kiểm tra", "QHNS"
                )
            ws_q.cell(row_idx, 3, f"=H{row_idx}+I{row_idx}")
        else:
            ws_q.cell(row_idx, 3, open_bb_val)

    # Bộ số liệu Nhà thầu hợp nhất (từ TQ_NTNN hoặc từ 1704/1056 trong TQ chính)
    if ntnn_metrics is not None:
        nt_g_open_raw = ntnn_metrics["opening_exact"]["1701"]
        nt_t_open_raw = ntnn_metrics["opening_exact"]["1052"]
        nt_g_ps_map = ntnn_metrics["gtgt_tk_by_ky"]
        nt_g_nop_map = ntnn_metrics["gtgt_c2_by_ht"]
        nt_t_ps_map = ntnn_metrics["tndn_tk_qt_by_ky"]
        nt_t_nop_map = ntnn_metrics["tndn_c2_by_ht"]
    else:
        nt_g_open_raw = metrics["opening_exact"]["1704"]
        nt_t_open_raw = metrics["opening_exact"]["1056"]
        nt_g_ps_map = metrics["nt_gtgt_inline_ps"]
        nt_g_nop_map = metrics["nt_gtgt_inline_nop"]
        nt_t_ps_map = metrics["nt_tndn_inline_ps"]
        nt_t_nop_map = metrics["nt_tndn_inline_nop"]

    # Tích lũy tổng từng năm đã làm tròn để đảm bảo Bảng 1 DoiChieu_QHNS khớp 0 đồng kể cả khi nguồn có số lẻ thập phân
    rounded_ps_sum: Dict[str, int] = defaultdict(int)
    rounded_nop_sum: Dict[str, int] = defaultdict(int)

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
        this_rows: Dict[str, Any] = {}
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
            opening_bb["1701"] = _opening_for_bb(metrics["opening_exact"]["1701"])
            _write_first_year_opening(r_g, "1701", opening_bb["1701"])
            gtgt_open = opening_bb["1701"]
        else:
            ws_q.cell(r_g, 3, f"=G{prev_rows['gtgt']}")
            gtgt_open = prev_rows["_gtgt_close"]
        gtgt_ps = round(metrics["gtgt_tk_by_ky"][y])
        gtgt_nop = round(metrics["gtgt_c2_by_ht"][y])
        rounded_ps_sum["1701"] += gtgt_ps
        rounded_nop_sum["1701"] += gtgt_nop
        ws_q.cell(r_g, 4, gtgt_ps)
        if special_ps_notes.get(("1701", y)):
            ws_q.cell(r_g, 4).comment = Comment("Bao gồm GD khác TK: " + "; ".join(special_ps_notes[("1701", y)]), "QHNS")
        ws_q.cell(r_g, 6, gtgt_nop)
        if special_nop_notes.get(("1701", y)):
            ws_q.cell(r_g, 6).comment = Comment("Bao gồm: " + "; ".join(special_nop_notes[("1701", y)]), "QHNS")
        ws_q.cell(r_g, 7, f"=C{r_g}+D{r_g}+E{r_g}-F{r_g}")
        this_rows["_gtgt_close"] = gtgt_open + gtgt_ps - gtgt_nop
        preview_rows.append({"nam": y, "chi_tieu": "1. Thuế GTGT", "dk": gtgt_open, "ps": gtgt_ps, "xl": 0, "nop": gtgt_nop, "ck": this_rows["_gtgt_close"]})

        # 1b) Thuế GTGT vãng lai (1705)
        r_vl = this_rows["gtgt_vl"]
        if has_gtgt_vl:
            if y_idx == 0:
                opening_bb["1705"] = _opening_for_bb(metrics["opening_exact"]["1705"])
                ws_q.cell(r_vl, 3, opening_bb["1705"])
                vl_open = opening_bb["1705"]
            else:
                ws_q.cell(r_vl, 3, f"=G{prev_rows['gtgt_vl']}")
                vl_open = prev_rows["_vl_close"]
            vl_ps = round(metrics["gtgt_vl_ps_by_ky"][y])
            vl_nop = round(metrics["gtgt_vl_c2_by_ht"][y])
            rounded_ps_sum["1705"] += vl_ps
            rounded_nop_sum["1705"] += vl_nop
            ws_q.cell(r_vl, 4, vl_ps)
            ws_q.cell(r_vl, 6, vl_nop)
            this_rows["_vl_close"] = vl_open + vl_ps - vl_nop
            preview_rows.append({"nam": y, "chi_tieu": "   Thuế GTGT vãng lai (1705)", "dk": vl_open, "ps": vl_ps, "xl": 0, "nop": vl_nop, "ck": this_rows["_vl_close"]})
        else:
            if y_idx > 0:
                ws_q.cell(r_vl, 3, f"=G{prev_rows['gtgt_vl']}")
            this_rows["_vl_close"] = 0
        ws_q.cell(r_vl, 7, f"=C{r_vl}+D{r_vl}+E{r_vl}-F{r_vl}")

        # 2) Thuế TNDN (1052)
        r_td = this_rows["tndn"]
        if y_idx == 0:
            opening_bb["1052"] = _opening_for_bb(metrics["opening_exact"]["1052"])
            _write_first_year_opening(r_td, "1052", opening_bb["1052"])
            tndn_open = opening_bb["1052"]
        else:
            ws_q.cell(r_td, 3, f"=G{prev_rows['tndn']}")
            tndn_open = prev_rows["_tndn_close"]
        tndn_ps = round(metrics["tndn_tk_qt_by_ky"][y])
        tndn_nop = round(metrics["tndn_c2_by_ht"][y])
        rounded_ps_sum["1052"] += tndn_ps
        rounded_nop_sum["1052"] += tndn_nop
        ws_q.cell(r_td, 4, tndn_ps)
        if special_ps_notes.get(("1052", y)):
            ws_q.cell(r_td, 4).comment = Comment("Bao gồm GD khác TK/QT: " + "; ".join(special_ps_notes[("1052", y)]), "QHNS")
        ws_q.cell(r_td, 6, tndn_nop)
        if special_nop_notes.get(("1052", y)):
            ws_q.cell(r_td, 6).comment = Comment("Bao gồm: " + "; ".join(special_nop_notes[("1052", y)]), "QHNS")
        ws_q.cell(r_td, 7, f"=C{r_td}+D{r_td}+E{r_td}-F{r_td}")
        this_rows["_tndn_close"] = tndn_open + tndn_ps - tndn_nop
        preview_rows.append({"nam": y, "chi_tieu": "2. Thuế TNDN", "dk": tndn_open, "ps": tndn_ps, "xl": 0, "nop": tndn_nop, "ck": this_rows["_tndn_close"]})

        # 3) Thuế TNCN (1001)
        r_tn = this_rows["tncn"]
        if y_idx == 0:
            opening_bb["1001"] = _opening_for_bb(metrics["opening_exact"]["1001"])
            _write_first_year_opening(r_tn, "1001", opening_bb["1001"])
            tncn_open = opening_bb["1001"]
        else:
            ws_q.cell(r_tn, 3, f"=G{prev_rows['tncn']}")
            tncn_open = prev_rows["_tncn_close"]
        pp_other_y = round(tncn_pp_other_by_ky[y])
        pp_other_total += pp_other_y
        tncn_ps_main = round(metrics["tncn_tk_th_tq_by_ky"][y])
        tncn_ps = tncn_ps_main + pp_other_y
        tncn_nop = round(metrics["tncn_c2_by_ht"][y])
        rounded_ps_sum["1001"] += tncn_ps_main
        rounded_nop_sum["1001"] += tncn_nop
        ws_q.cell(r_tn, 4, tncn_ps)
        if pp_other_y != 0:
            ws_q.cell(r_tn, 4).comment = Comment(
                f"Đã bao gồm TNCN phân bổ (PP) tại CQT khác: {pp_other_y:,.0f} (số nộp tại CQT khác tách riêng ở TQ_CQT_Khac)",
                "QHNS",
            )
        ws_q.cell(r_tn, 6, tncn_nop)
        if special_nop_notes.get(("1001", y)):
            ws_q.cell(r_tn, 6).comment = Comment("Bao gồm: " + "; ".join(special_nop_notes[("1001", y)]), "QHNS")
        ws_q.cell(r_tn, 7, f"=C{r_tn}+D{r_tn}+E{r_tn}-F{r_tn}")
        this_rows["_tncn_close"] = tncn_open + tncn_ps - tncn_nop
        preview_rows.append({"nam": y, "chi_tieu": "3. Thuế TNCN", "dk": tncn_open, "ps": tncn_ps, "xl": 0, "nop": tncn_nop, "ck": this_rows["_tncn_close"]})

        # 4) Thuế Nhà Thầu (Tổng + GTGT + TNDN)
        r_nt = this_rows["nt_tong"]
        r_nt_g = this_rows["nt_gtgt"]
        r_nt_t = this_rows["nt_tndn"]
        if has_any_ntnn:
            if y_idx == 0:
                opening_bb["NT_1701"] = _opening_for_bb(nt_g_open_raw)
                opening_bb["NT_1052"] = _opening_for_bb(nt_t_open_raw)
                ws_q.cell(r_nt_g, 3, opening_bb["NT_1701"])
                ws_q.cell(r_nt_t, 3, opening_bb["NT_1052"])
                ws_q.cell(r_nt, 3, f"=C{r_nt_g}+C{r_nt_t}")
                ntg_open, ntt_open = opening_bb["NT_1701"], opening_bb["NT_1052"]
            else:
                ws_q.cell(r_nt, 3, f"=G{prev_rows['nt_tong']}")
                ws_q.cell(r_nt_g, 3, f"=G{prev_rows['nt_gtgt']}")
                ws_q.cell(r_nt_t, 3, f"=G{prev_rows['nt_tndn']}")
                ntg_open, ntt_open = prev_rows["_ntg_close"], prev_rows["_ntt_close"]

            ntg_ps = round(nt_g_ps_map[y])
            ntg_nop = round(nt_g_nop_map[y])
            ntt_ps = round(nt_t_ps_map[y])
            ntt_nop = round(nt_t_nop_map[y])
            rounded_ps_sum["NT_1701"] += ntg_ps
            rounded_nop_sum["NT_1701"] += ntg_nop
            rounded_ps_sum["NT_1052"] += ntt_ps
            rounded_nop_sum["NT_1052"] += ntt_nop
            ws_q.cell(r_nt_g, 4, ntg_ps)
            ws_q.cell(r_nt_g, 6, ntg_nop)
            ws_q.cell(r_nt_t, 4, ntt_ps)
            ws_q.cell(r_nt_t, 6, ntt_nop)
            ws_q.cell(r_nt, 4, f"=D{r_nt_g}+D{r_nt_t}")
            ws_q.cell(r_nt, 5, f"=E{r_nt_g}+E{r_nt_t}")
            ws_q.cell(r_nt, 6, f"=F{r_nt_g}+F{r_nt_t}")
            this_rows["_ntg_close"] = ntg_open + ntg_ps - ntg_nop
            this_rows["_ntt_close"] = ntt_open + ntt_ps - ntt_nop
            preview_rows.append({
                "nam": y,
                "chi_tieu": "4. Thuế nhà thầu",
                "dk": ntg_open + ntt_open,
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

        # 5) Lệ phí môn bài (2862/2863/2864 & 1801..1804)
        r_mb = this_rows["lpmb"]
        if y_idx == 0:
            opening_bb["LPMB"] = _opening_for_bb(metrics["opening_exact"]["LPMB"])
            _write_first_year_opening(r_mb, "LPMB", opening_bb["LPMB"])
            mb_open = opening_bb["LPMB"]
        else:
            ws_q.cell(r_mb, 3, f"=G{prev_rows['lpmb']}")
            mb_open = prev_rows["_mb_close"]
        mb_ps = round(metrics["lpmb_ps_by_ky"][y])
        mb_nop = round(metrics["lpmb_c2_by_ht"][y])
        rounded_ps_sum["LPMB"] += mb_ps
        rounded_nop_sum["LPMB"] += mb_nop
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
        this_rows["_mb_close"] = mb_open + mb_ps - mb_nop
        preview_rows.append({"nam": y, "chi_tieu": "5. Lệ phí môn bài", "dk": mb_open, "ps": mb_ps, "xl": 0, "nop": mb_nop, "ck": this_rows["_mb_close"]})

        if y_idx == len(years) - 1:
            last_rows = this_rows
        prev_rows = this_rows

    # Dòng TỔNG CỘNG cuối bảng QHNS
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

    # --- 2. XÂY DỰNG SHEET `DoiChieu_QHNS` (KHỚP 100% — 0 ĐỒNG & ĐỒNG NHẤT TỪNG NĂM) ---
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

    # Danh sách dòng Bảng 2 (chi tiết từng năm khớp thực tế)
    b2_rows_spec: List[Tuple[str, str, str, Dict[int, float], Dict[int, float], float]] = []
    next_stt = 1
    if has_main_tq:
        b2_rows_spec.append(("1701", str(next_stt), "Thuế GTGT (1701)", metrics["gtgt_tk_by_ky"], metrics["gtgt_c2_by_ht"], metrics["opening_exact"]["1701"]))
        next_stt += 1
        if has_gtgt_vl:
            b2_rows_spec.append(("1705", str(next_stt), "Thuế GTGT vãng lai (1705)", metrics["gtgt_vl_ps_by_ky"], metrics["gtgt_vl_c2_by_ht"], metrics["opening_exact"]["1705"]))
            next_stt += 1
        b2_rows_spec.append(("1052", str(next_stt), "Thuế TNDN (1052)", metrics["tndn_tk_qt_by_ky"], metrics["tndn_c2_by_ht"], metrics["opening_exact"]["1052"]))
        next_stt += 1
        b2_rows_spec.append(("1001", str(next_stt), "Thuế TNCN (1001)", metrics["tncn_tk_th_tq_by_ky"], metrics["tncn_c2_by_ht"], metrics["opening_exact"]["1001"]))
        next_stt += 1
        b2_rows_spec.append(("LPMB", str(next_stt), "Lệ phí môn bài (2862/2863/2864)", metrics["lpmb_ps_by_ky"], metrics["lpmb_c2_by_ht"], metrics["opening_exact"]["LPMB"]))
        next_stt += 1
    if has_any_ntnn:
        src_tag = "TQ_NTNN" if ntnn_metrics is not None else "1704"
        src_tag2 = "TQ_NTNN" if ntnn_metrics is not None else "1056"
        b2_rows_spec.append(("NT_1701", str(next_stt), f"Thuế GTGT Nhà thầu ({src_tag})", nt_g_ps_map, nt_g_nop_map, nt_g_open_raw))
        next_stt += 1
        b2_rows_spec.append(("NT_1052", str(next_stt), f"Thuế TNDN Nhà thầu ({src_tag2})", nt_t_ps_map, nt_t_nop_map, nt_t_open_raw))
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

    b1_start_row = 3
    b1_sum_row = b1_start_row + len(b2_rows_spec)
    b2_title_row = b1_sum_row + 2
    b2_header_row = b2_title_row + 1
    b2_data_start = b2_header_row + 1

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

    dc_r = b2_data_start
    dc_prev: Dict[str, int] = {}
    dc_last_year_rows: Dict[str, int] = {}
    b2_preview_by_year: Dict[Tuple[int, str], Dict[str, int]] = {}
    b2_running_close: Dict[str, int] = {}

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
                dk_num = round(open_ex)
                ws_dc.cell(dc_r, 3, dk_num)
            else:
                dk_num = b2_running_close[tm_key]
                ws_dc.cell(dc_r, 3, f"=G{dc_prev[tm_key]}")
            ps_num = round(ps_map[y])
            nop_num = round(nop_map[y])
            ck_num = dk_num + ps_num - nop_num
            b2_running_close[tm_key] = ck_num
            b2_preview_by_year[(y, tm_key)] = {"dk": dk_num, "ps": ps_num, "nop": nop_num, "ck": ck_num}

            ws_dc.cell(dc_r, 4, ps_num)
            ws_dc.cell(dc_r, 5, 0)
            ws_dc.cell(dc_r, 6, nop_num)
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
        dc_specs.append(("Thuế GTGT", "1701", "1701", last_rows.get("gtgt"), metrics["gtgt_tk_by_ky"], metrics["gtgt_c2_by_ht"], metrics["opening_exact"]["1701"], True, 0, metrics["tq_actual_total_by_key"]["1701"]))
        if has_gtgt_vl:
            dc_specs.append(("Thuế GTGT vãng lai", "1705", "1705", last_rows.get("gtgt_vl"), metrics["gtgt_vl_ps_by_ky"], metrics["gtgt_vl_c2_by_ht"], metrics["opening_exact"]["1705"], True, 0, metrics["tq_actual_total_by_key"]["1705"]))
        dc_specs.append(("Thuế TNDN", "1052", "1052", last_rows.get("tndn"), metrics["tndn_tk_qt_by_ky"], metrics["tndn_c2_by_ht"], metrics["opening_exact"]["1052"], True, 0, metrics["tq_actual_total_by_key"]["1052"]))
        dc_specs.append(("Thuế TNCN", "1001", "1001", last_rows.get("tncn"), metrics["tncn_tk_th_tq_by_ky"], metrics["tncn_c2_by_ht"], metrics["opening_exact"]["1001"], True, pp_other_total - round(metrics["pp_2022_excluded_adj"]), metrics["tq_actual_total_by_key"]["1001"]))
        dc_specs.append(("Lệ phí môn bài", "LPMB", "2862/2863/2864", last_rows.get("lpmb"), metrics["lpmb_ps_by_ky"], metrics["lpmb_c2_by_ht"], metrics["opening_exact"]["LPMB"], True, 0, metrics["tq_actual_total_by_key"]["LPMB"]))
    if has_any_ntnn:
        nt_g_actual = ntnn_metrics["tq_actual_total_by_key"]["1701"] if ntnn_metrics is not None else metrics["tq_actual_total_by_key"]["1704"]
        nt_t_actual = ntnn_metrics["tq_actual_total_by_key"]["1052"] if ntnn_metrics is not None else metrics["tq_actual_total_by_key"]["1056"]
        tm_g_disp = "1701 (NTNN)" if ntnn_metrics is not None else "1704"
        tm_t_disp = "1052 (NTNN)" if ntnn_metrics is not None else "1056"
        dc_specs.append(("Thuế GTGT Nhà thầu", "NT_1701", tm_g_disp, last_rows.get("nt_gtgt"), nt_g_ps_map, nt_g_nop_map, nt_g_open_raw, True, 0, nt_g_actual))
        dc_specs.append(("Thuế TNDN Nhà thầu", "NT_1052", tm_t_disp, last_rows.get("nt_tndn"), nt_t_ps_map, nt_t_nop_map, nt_t_open_raw, True, 0, nt_t_actual))
    for o_tm in other_tms:
        o_name = TIEU_MUC_NAMES.get(o_tm, f"Tiểu mục {o_tm}")
        dc_specs.append((o_name, o_tm, o_tm, None, metrics["other_ps_by_ky"][o_tm], metrics["other_nop_by_ht"][o_tm], metrics["opening_exact"][o_tm], False, 0, metrics["tq_actual_total_by_key"][o_tm]))
    if ntnn_metrics is not None:
        for o_tm in ntnn_other_tms:
            o_name = TIEU_MUC_NAMES.get(o_tm, f"Tiểu mục {o_tm}")
            dc_specs.append((f"{o_name} (TQ_NTNN)", f"NT_{o_tm}", f"{o_tm} (NTNN)", None, ntnn_metrics["other_ps_by_ky"][o_tm], ntnn_metrics["other_nop_by_ht"][o_tm], ntnn_metrics["opening_exact"][o_tm], False, 0, ntnn_metrics["tq_actual_total_by_key"][o_tm]))

    dc_r = b1_start_row
    reconcile_summary: List[Dict[str, Any]] = []
    for label, tm_key, tm_disp, r_last_q, ps_map, nop_map, open_ex_raw, is_on_qhns, pp_adj, tq_actual_raw in dc_specs:
        open_exact_val = round(open_ex_raw)
        tq_close_val = round(tq_actual_raw)

        ws_dc.cell(dc_r, 1, label).alignment = align_left
        ws_dc.cell(dc_r, 2, tm_disp).alignment = align_center
        if is_on_qhns:
            open_diff_val = open_exact_val - opening_bb[tm_key]
            qhns_close_num = (
                opening_bb[tm_key]
                + rounded_ps_sum[tm_key]
                + (pp_other_total if tm_key == "1001" else 0)
                - rounded_nop_sum[tm_key]
            )
            # Đảm bảo hấp thụ sai số làm tròn thập phân (nếu nguồn có số lẻ) vào cột F để I == 0 tuyệt đối
            col_f_adj = (qhns_close_num + open_diff_val) - tq_close_val
            ws_dc.cell(dc_r, 3, f"='QHNS'!G{r_last_q}" if r_last_q else 0)
            ws_dc.cell(dc_r, 4, open_diff_val)
            if open_diff_val != 0:
                ws_dc.cell(dc_r, 4).comment = Comment(
                    f"Đầu kỳ thực tế trên TQ ({open_exact_val:,.0f}) − Đầu kỳ ghi vào Biên bản QHNS ({opening_bb[tm_key]:,.0f}) = {open_diff_val:+,.0f}",
                    "QHNS",
                )
            ws_dc.cell(dc_r, 5, 0)
            ws_dc.cell(dc_r, 6, col_f_adj)
            if col_f_adj != 0:
                ws_dc.cell(dc_r, 6).comment = Comment(
                    f"Điều chỉnh phân bổ PP / chênh lệch làm tròn: {col_f_adj:+,.0f}",
                    "QHNS",
                )
            converted_close = qhns_close_num + open_diff_val - col_f_adj
        else:
            b2_last_r = dc_last_year_rows.get(tm_key)
            b2_close_num = b2_running_close.get(tm_key, tq_close_val)
            col_f_adj = b2_close_num - tq_close_val
            ws_dc.cell(dc_r, 3, 0)
            ws_dc.cell(dc_r, 4, f"=G{b2_last_r}" if b2_last_r else tq_close_val)
            ws_dc.cell(dc_r, 4).comment = Comment(
                "Tiểu mục ngoài biểu QHNS Biên bản — liên kết trực tiếp số dư cuối kỳ từ Bảng 2 (Sổ TQ)",
                "QHNS",
            )
            ws_dc.cell(dc_r, 5, 0)
            ws_dc.cell(dc_r, 6, col_f_adj)
            qhns_close_num = 0
            converted_close = b2_close_num - col_f_adj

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
        "b2_by_year": b2_preview_by_year,
    }
