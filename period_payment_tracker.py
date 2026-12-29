# -*- coding: utf-8 -*-
"""
period_payment_tracker.py
-------------------------
Module đối chiếu Kỳ phát sinh <-> Kỳ hạch toán nộp tiền & Số đã nộp theo từng Sắc thuế / Tiểu mục.
Giúp cán bộ thanh tra - kiểm tra thuế nhìn rõ ngay:
  - Mỗi kỳ phát sinh (Tháng / Quý / Năm / Lần phát sinh) của từng sắc thuế có phát sinh bao nhiêu?
  - Được hạch toán phát sinh ở kỳ/ngày nào, hạn nộp là ngày nào?
  - Đã được nộp tiền ở kỳ hạch toán (MM/YYYY) / ngày nào, số tiền đã nộp tương ứng là bao nhiêu?
  - Còn nợ bao nhiêu hay nộp thừa, nộp đúng hạn hay nộp chậm bao nhiêu ngày, hay chưa nộp tiền / thiếu TK trên TQ?
"""

from __future__ import annotations

import datetime
import re
from collections import defaultdict
from dataclasses import dataclass, field
from typing import Any, Dict, List, Optional, Sequence, Tuple

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from qhns_module import split_rows_by_cqt
from tms_parser import (
    INTERNAL_OFFSET_GD_CODES,
    PAYMENT_GD_CODES,
    TIEU_MUC_NAMES,
    TmsTransaction,
    normalize_cqt,
)


def normalize_period_key(
    ky_val: Any,
    fallback_date: Optional[datetime.date] = None,
) -> Tuple[int, int, int, str]:
    """
    Chuẩn hóa Kỳ phát sinh / Kỳ báo cáo về khóa sắp xếp thống nhất (year, kind_order, num, display_label):
      - kind_order: 1 = Tháng ('01/2024'), 2 = Quý ('Q1/2024'), 3 = Cả năm ('Năm 2024'), 4 = Ngày/lần PS
    Đồng nhất 100% quy tắc chuẩn hóa của tax_xml_to_excel (VD: '2001'..'2012' -> '01/2020'..'12/2020').
    """
    if isinstance(ky_val, (datetime.datetime, datetime.date)):
        d = ky_val.date() if isinstance(ky_val, datetime.datetime) else ky_val
        return (d.year, 4, d.month * 100 + d.day, d.strftime("%d/%m/%Y"))

    s = str(ky_val or "").strip().upper()
    if s.endswith(".0") and s[:-2].isdigit():
        s = s[:-2]

    # Dạng TMS ngắn: YYMM, YYQ#, YYCN
    m_tms_m = re.match(r"^(\d{2})(0[1-9]|1[0-2])$", s)
    if m_tms_m:
        yr = 2000 + int(m_tms_m.group(1))
        mo = int(m_tms_m.group(2))
        return (yr, 1, mo, f"{mo:02d}/{yr}")

    m_tms_q = re.match(r"^(\d{2})Q([1-4])$", s)
    if m_tms_q:
        yr = 2000 + int(m_tms_q.group(1))
        q = int(m_tms_q.group(2))
        return (yr, 2, q, f"Q{q}/{yr}")

    m_tms_y = re.match(r"^(\d{2})CN$", s)
    if m_tms_y:
        yr = 2000 + int(m_tms_y.group(1))
        return (yr, 3, 0, f"Năm {yr}")

    # Dạng ngày dd/mm/yyyy hoặc yyyy-mm-dd (NTNN theo lần phát sinh)
    m_d = re.match(r"^(\d{1,2})[/.\-](0?[1-9]|1[0-2])[/.\-](20\d{2})$", s)
    if m_d:
        dd, mo, yr = int(m_d.group(1)), int(m_d.group(2)), int(m_d.group(3))
        return (yr, 4, mo * 100 + dd, f"{dd:02d}/{mo:02d}/{yr}")

    m_iso = re.match(r"^(20\d{2})[/.\-](0?[1-9]|1[0-2])[/.\-](\d{1,2})$", s)
    if m_iso:
        yr, mo, dd = int(m_iso.group(1)), int(m_iso.group(2)), int(m_iso.group(3))
        return (yr, 4, mo * 100 + dd, f"{dd:02d}/{mo:02d}/{yr}")

    # Dạng Quý / Tháng / Năm chuẩn VN
    m_q = re.match(r"^Q([1-4])[/.\-](20\d{2})$", s)
    if m_q:
        q, yr = int(m_q.group(1)), int(m_q.group(2))
        return (yr, 2, q, f"Q{q}/{yr}")

    m_m = re.match(r"^T?(0?[1-9]|1[0-2])[/.\-](20\d{2})$", s)
    if m_m:
        mo, yr = int(m_m.group(1)), int(m_m.group(2))
        return (yr, 1, mo, f"{mo:02d}/{yr}")

    m_y = re.search(r"\b(20\d{2})\b", s)
    if m_y:
        yr = int(m_y.group(1))
        return (yr, 3, 0, f"Năm {yr}")

    if fallback_date:
        return (fallback_date.year, 3, 0, f"Năm {fallback_date.year}")
    return (0, 3, 0, s or "Khác")


@dataclass
class PeriodPaymentRow:
    """Một dòng theo dõi Kỳ phát sinh <-> Kỳ hạch toán nộp tiền & Số đã nộp của một sắc thuế."""

    nguon: str  # "TQ" hoặc "TQ_NTNN"
    tieu_muc: str
    ten_sac_thue: str
    ky_key: Tuple[int, int, int, str]
    ky_phat_sinh: str  # VD "01/2024", "Q1/2024", "Năm 2024"
    nam_ky: int
    ky_ht_phat_sinh: str  # VD "02/2024" (MM/YYYY của ngày HT tờ khai)
    ngay_ht_phat_sinh: str  # VD "18/02/2024"
    han_nop: Optional[datetime.date]
    gd_phat_sinh: str  # VD "TK", "TQ, QT"
    so_phat_sinh: float
    ky_ht_nop_tien: str  # VD "02/2024; 03/2024" (các kỳ hạch toán nộp tiền tương ứng)
    ngay_ht_nop_tien: str  # VD "20/02/2024 (C2); 05/03/2024 (C2)"
    gd_nop_tien: str  # VD "C2", "C2, NT"
    so_da_nop: float
    con_phai_nop: float  # so_phat_sinh - so_da_nop
    so_ngay_cham: int
    trang_thai: str
    ghi_chu: str = ""


@dataclass
class PeriodPaymentReport:
    """Báo cáo tổng hợp theo dõi nộp tiền theo từng kỳ phát sinh & sắc thuế."""

    rows: List[PeriodPaymentRow] = field(default_factory=list)
    target_cqt: str = ""
    year_from: Optional[int] = None
    year_to: Optional[int] = None
    total_ps: float = 0.0
    total_nop: float = 0.0
    total_con_no: float = 0.0
    count_paid_ok: int = 0
    count_paid_late: int = 0
    count_unpaid_or_short: int = 0
    count_overpaid: int = 0
    count_missing_tk: int = 0


def _fmt_unique_months(dates: Sequence[datetime.date]) -> str:
    seen: List[str] = []
    for d in sorted(dates):
        m_str = f"{d.month:02d}/{d.year}"
        if m_str not in seen:
            seen.append(m_str)
    return "; ".join(seen)


def _fmt_payment_details(entries: Sequence[Tuple[datetime.date, str, float]]) -> str:
    parts: List[str] = []
    for d, gd, amt in sorted(entries, key=lambda x: x[0]):
        parts.append(f"{d.strftime('%d/%m/%Y')} ({gd}: {round(amt):,})")
    return "; ".join(parts)


def build_period_payment_report(
    tq_transactions: Sequence[TmsTransaction],
    ntnn_transactions: Optional[Sequence[TmsTransaction]] = None,
    target_cqt: Optional[str] = None,
    year_from: Optional[int] = None,
    year_to: Optional[int] = None,
    tieu_muc_filter: Optional[str] = None,
) -> PeriodPaymentReport:
    """
    Tổng hợp bảng theo dõi Kỳ phát sinh <-> Kỳ hạch toán nộp tiền & Số đã nộp cho từng Sắc thuế / Tiểu mục.
    - Lọc đồng nhất theo `target_cqt`, bỏ qua `BT`/`HB`, dùng chung `PAYMENT_GD_CODES` và dấu đại số chuẩn TMS.
    - Nếu lọc theo `year_from..year_to`: lọc theo NĂM KỲ PHÁT SINH, nhưng VẪN GHÉP ĐẦY ĐỦ các khoản nộp
      thuộc đúng kỳ phát sinh đó kể cả khi nộp vào tháng 1–3 năm sau (VD kỳ 12/2023 nộp tháng 01/2024 -> hiện Đã nộp đủ!).
    """
    norm_cqt = (
        ""
        if (not target_cqt or str(target_cqt).strip().lower() in ("tất cả", "tat ca", "all"))
        else normalize_cqt(target_cqt)
    )
    norm_tm = (
        ""
        if (not tieu_muc_filter or str(tieu_muc_filter).strip().lower() in ("tất cả", "tat ca", "all"))
        else str(tieu_muc_filter).strip()
    )

    sources: List[Tuple[str, Sequence[TmsTransaction]]] = []
    if tq_transactions:
        sources.append(("TQ", tq_transactions))
    if ntnn_transactions:
        sources.append(("TQ_NTNN", ntnn_transactions))

    report = PeriodPaymentReport(
        target_cqt=norm_cqt or "Tất cả",
        year_from=year_from,
        year_to=year_to,
    )

    for src_name, tx_list in sources:
        dict_rows = [tx.to_qhns_dict() for tx in tx_list]
        main_rows, _other_rows = split_rows_by_cqt(dict_rows, norm_cqt)
        if not main_rows:
            continue

        c2_vals = [x["so_tien"] for x in main_rows if x["gd"] in ("C2", "C1", "C3", "GNT") and x["so_tien"] != 0]
        c2_is_neg = bool(c2_vals and sum(1 for v in c2_vals if v < 0) >= len(c2_vals) / 2)

        def _signed_ps(it: Dict[str, Any]) -> float:
            v = float(it["so_tien"])
            nc = it.get("no_co", "")
            if nc in ("C", "N") and not c2_is_neg and v >= 0:
                return v if nc == "N" else -v
            return v

        def _signed_pay(it: Dict[str, Any]) -> float:
            v = float(it["so_tien"])
            nc = it.get("no_co", "")
            if nc in ("C", "N") and not c2_is_neg and v >= 0:
                return v if nc == "C" else -v
            return -v if c2_is_neg else v

        # Gom theo (tieu_muc, period_key)
        buckets: Dict[Tuple[str, Tuple[int, int, int, str]], Dict[str, Any]] = {}

        for it in main_rows:
            gd = it["gd"]
            tm = it["tm"]
            if gd in INTERNAL_OFFSET_GD_CODES or not tm:
                continue
            if norm_tm and tm != norm_tm:
                continue

            ngay_ht_dt = it.get("ngay_ht")
            ngay_ht_d = ngay_ht_dt.date() if isinstance(ngay_ht_dt, datetime.datetime) else ngay_ht_dt
            han_nop_d = it.get("han_nop")
            if isinstance(han_nop_d, datetime.datetime):
                han_nop_d = han_nop_d.date()

            pk = normalize_period_key(it.get("ky"), ngay_ht_d)
            key = (tm, pk)
            rec = buckets.setdefault(
                key,
                {
                    "ps": 0.0,
                    "nop": 0.0,
                    "ps_dates": [],
                    "ps_gds": [],
                    "han_nop": None,
                    "pay_dates": [],
                    "pay_entries": [],
                    "pay_gds": [],
                    "has_ps_row": False,
                    "has_pay_row": False,
                },
            )

            if gd in PAYMENT_GD_CODES:
                p_amt = _signed_pay(it)
                rec["nop"] += p_amt
                rec["has_pay_row"] = True
                if gd not in rec["pay_gds"]:
                    rec["pay_gds"].append(gd)
                if ngay_ht_d:
                    rec["pay_dates"].append(ngay_ht_d)
                    rec["pay_entries"].append((ngay_ht_d, gd, p_amt))
            else:
                l_amt = _signed_ps(it)
                rec["ps"] += l_amt
                rec["has_ps_row"] = True
                if gd not in rec["ps_gds"]:
                    rec["ps_gds"].append(gd)
                if ngay_ht_d:
                    rec["ps_dates"].append(ngay_ht_d)
                if han_nop_d and (rec["han_nop"] is None or han_nop_d < rec["han_nop"]):
                    rec["han_nop"] = han_nop_d

        # Chuyển từng bucket thành dòng kết quả (lọc theo year_from..year_to dựa trên NĂM KỲ PHÁT SINH)
        for (tm, pk), rec in sorted(buckets.items(), key=lambda kv: (kv[0][0], kv[0][1])):
            nam_ky = pk[0]
            if year_from is not None and nam_ky > 0 and nam_ky < year_from:
                continue
            if year_to is not None and nam_ky > 0 and nam_ky > year_to:
                continue

            ps_val = round(rec["ps"])
            nop_val = round(rec["nop"])
            con_no = ps_val - nop_val
            if ps_val == 0 and nop_val == 0:
                continue

            han_nop = rec["han_nop"]
            # Xác định số ngày chậm nộp dựa trên ngày nộp thực dương sau cùng so với hạn nộp
            pos_pay_dates = [d for d, _gd, amt in rec["pay_entries"] if amt > 0]
            last_pay_date = max(pos_pay_dates) if pos_pay_dates else None
            so_ngay_cham = 0
            if han_nop and last_pay_date and last_pay_date > han_nop and ps_val > 0:
                so_ngay_cham = (last_pay_date - han_nop).days

            # Phân loại trạng thái rõ ràng cho công tác thanh tra - kiểm tra
            notes: List[str] = []
            if not rec["has_ps_row"] and nop_val > 0:
                trang_thai = "Có nộp - Thiếu TK trên TQ"
                report.count_missing_tk += 1
                notes.append("Có chứng từ nộp nhưng chưa thấy tờ khai phát sinh trên Sổ TQ")
            elif ps_val > 0 and nop_val <= 0:
                trang_thai = "Chưa nộp tiền"
                report.count_unpaid_or_short += 1
            elif con_no > 0:
                trang_thai = "Nộp thiếu (Còn nợ)"
                report.count_unpaid_or_short += 1
            elif con_no < 0:
                trang_thai = "Nộp thừa"
                report.count_overpaid += 1
            else:
                if so_ngay_cham > 0:
                    trang_thai = f"Đã nộp đủ (Chậm {so_ngay_cham} ngày)"
                    report.count_paid_late += 1
                else:
                    trang_thai = "Đã nộp đủ (Đúng hạn)"
                    report.count_paid_ok += 1

            # Ghi chú nếu nộp ở năm khác năm kỳ phát sinh (VD kỳ 12/2023 nộp vào 01/2024)
            if pos_pay_dates and nam_ky > 0:
                cross_yrs = sorted({d.year for d in pos_pay_dates if d.year != nam_ky})
                if cross_yrs:
                    notes.append(f"Nộp hạch toán năm {', '.join(str(y) for y in cross_yrs)}")

            base_name = TIEU_MUC_NAMES.get(tm, f"Tiểu mục {tm}")
            ten_st = f"{base_name} (NTNN)" if src_name == "TQ_NTNN" else base_name

            row_obj = PeriodPaymentRow(
                nguon=src_name,
                tieu_muc=tm,
                ten_sac_thue=ten_st,
                ky_key=pk,
                ky_phat_sinh=pk[3],
                nam_ky=nam_ky,
                ky_ht_phat_sinh=_fmt_unique_months(rec["ps_dates"]),
                ngay_ht_phat_sinh="; ".join(sorted({d.strftime("%d/%m/%Y") for d in rec["ps_dates"]})),
                han_nop=han_nop,
                gd_phat_sinh=", ".join(rec["ps_gds"]),
                so_phat_sinh=ps_val,
                ky_ht_nop_tien=_fmt_unique_months(rec["pay_dates"]),
                ngay_ht_nop_tien=_fmt_payment_details(rec["pay_entries"]),
                gd_nop_tien=", ".join(rec["pay_gds"]),
                so_da_nop=nop_val,
                con_phai_nop=con_no,
                so_ngay_cham=so_ngay_cham,
                trang_thai=trang_thai,
                ghi_chu="; ".join(notes),
            )
            report.rows.append(row_obj)
            report.total_ps += ps_val
            report.total_nop += nop_val
            report.total_con_no += con_no

    return report


def write_period_payment_sheet(
    wb: openpyxl.Workbook,
    report: PeriodPaymentReport,
    mst: str = "",
    ten_nnt: str = "",
    sheet_name: str = "TheoDoi_NopTheoKy",
) -> openpyxl.worksheet.worksheet.Worksheet:
    """
    Xuất sheet `TheoDoi_NopTheoKy` với công thức Excel sống (=H-K, =SUM(...)),
    có dòng tổng cộng cho từng Sắc thuế / Tiểu mục và tô màu trạng thái nộp tiền trực quan.
    """
    if sheet_name in wb.sheetnames:
        del wb[sheet_name]
    ws = wb.create_sheet(sheet_name)

    thin = Side(style="thin", color="000000")
    border_all = Border(left=thin, right=thin, top=thin, bottom=thin)
    fill_hdr = PatternFill("solid", fgColor="D9E1F2")
    fill_grp = PatternFill("solid", fgColor="EDF2F8")
    fill_sub = PatternFill("solid", fgColor="F2F2F2")
    fill_ok = PatternFill("solid", fgColor="E2EFDA")
    fill_late = PatternFill("solid", fgColor="FFF2CC")
    fill_unpaid = PatternFill("solid", fgColor="F8CBAD")
    fill_short = PatternFill("solid", fgColor="FCE4D6")
    fill_over = PatternFill("solid", fgColor="DDEBF7")

    f_title = Font(name="Times New Roman", size=12, bold=True, color="1F4E78")
    f_sub = Font(name="Times New Roman", size=10, italic=True, color="333333")
    f_hdr = Font(name="Times New Roman", size=10, bold=True)
    f_bold = Font(name="Times New Roman", size=10, bold=True)
    f_reg = Font(name="Times New Roman", size=10)

    al_c = Alignment(horizontal="center", vertical="center", wrap_text=True)
    al_l = Alignment(horizontal="left", vertical="center", wrap_text=True)
    al_r = Alignment(horizontal="right", vertical="center")
    num_fmt = "#,##0"
    date_fmt = "dd/mm/yyyy"

    yr_txt = (
        f" ({report.year_from}–{report.year_to})"
        if (report.year_from and report.year_to)
        else ""
    )
    ws["A1"] = f"THEO DÕI KỲ HẠCH TOÁN & SỐ ĐÃ NỘP TƯƠNG ỨNG THEO TỪNG KỲ PHÁT SINH{yr_txt}"
    ws["A1"].font = f_title
    ws.merge_cells("A1:K1")
    ws["L1"] = f"MST: {mst}" if mst else ""
    ws["L1"].font = f_bold
    ws.merge_cells("L1:N1")
    ws.row_dimensions[1].height = 24

    ws["A2"] = f"CQT quản lý: {report.target_cqt}   |   Đơn vị: {ten_nnt or '—'}   |   Tổng số kỳ: {len(report.rows)}"
    ws["A2"].font = f_sub
    ws.merge_cells("A2:N2")
    ws.row_dimensions[2].height = 18

    headers = [
        "STT",
        "Tiểu mục",
        "Tên sắc thuế",
        "Kỳ phát sinh",
        "Kỳ HT phát sinh\n(MM/YYYY)",
        "Ngày HT\nphát sinh",
        "Hạn nộp",
        "Số phát sinh\nphải nộp",
        "Kỳ HT nộp tiền\n(MM/YYYY)",
        "Chi tiết ngày HT nộp tiền\n& ký hiệu GD",
        "Số tiền đã nộp\ntương ứng kỳ",
        "Còn phải nộp /\n(Nộp thừa)",
        "Trạng thái\nnộp tiền",
        "Ghi chú",
    ]
    for ci, h in enumerate(headers, start=1):
        c = ws.cell(3, ci, h)
        c.font = f_hdr
        c.alignment = al_c
        c.fill = fill_hdr
        c.border = border_all
    ws.row_dimensions[3].height = 30

    # Nhóm theo (nguon, tieu_muc) để chèn tiêu đề nhóm + dòng Tổng cộng từng sắc thuế
    grouped: Dict[Tuple[str, str, str], List[PeriodPaymentRow]] = defaultdict(list)
    for r in report.rows:
        grouped[(r.nguon, r.tieu_muc, r.ten_sac_thue)].append(r)

    cur_r = 4
    stt = 0
    subtotal_rows: List[int] = []

    for (nguon, tm, ten_st), items in grouped.items():
        # Dòng tiêu đề nhóm Sắc thuế
        src_lbl = " [Nhà thầu]" if nguon == "TQ_NTNN" else ""
        ws.cell(cur_r, 1, f"TIỂU MỤC {tm} — {ten_st.upper()}{src_lbl}").font = f_bold
        ws.merge_cells(start_row=cur_r, start_column=1, end_row=cur_r, end_column=14)
        for ci in range(1, 15):
            cell = ws.cell(cur_r, ci)
            cell.fill = fill_grp
            cell.border = border_all
        ws.row_dimensions[cur_r].height = 20
        cur_r += 1

        grp_start = cur_r
        for item in items:
            stt += 1
            ws.cell(cur_r, 1, stt).alignment = al_c
            ws.cell(cur_r, 2, item.tieu_muc).alignment = al_c
            ws.cell(cur_r, 2).number_format = "@"
            ws.cell(cur_r, 3, item.ten_sac_thue).alignment = al_l
            ws.cell(cur_r, 4, item.ky_phat_sinh).alignment = al_c
            ws.cell(cur_r, 4).number_format = "@"
            ws.cell(cur_r, 5, item.ky_ht_phat_sinh).alignment = al_c
            ws.cell(cur_r, 6, item.ngay_ht_phat_sinh).alignment = al_c
            c_hn = ws.cell(cur_r, 7, item.han_nop)
            c_hn.alignment = al_c
            if item.han_nop:
                c_hn.number_format = date_fmt
            ws.cell(cur_r, 8, round(item.so_phat_sinh)).number_format = num_fmt
            ws.cell(cur_r, 9, item.ky_ht_nop_tien).alignment = al_c
            ws.cell(cur_r, 10, item.ngay_ht_nop_tien).alignment = al_l
            ws.cell(cur_r, 11, round(item.so_da_nop)).number_format = num_fmt
            ws.cell(cur_r, 12, f"=H{cur_r}-K{cur_r}").number_format = num_fmt
            ws.cell(cur_r, 13, item.trang_thai).alignment = al_c
            ws.cell(cur_r, 14, item.ghi_chu).alignment = al_l

            for ci in range(1, 15):
                cell = ws.cell(cur_r, ci)
                cell.font = f_bold if ci in (4, 12, 13) else f_reg
                cell.border = border_all
                if ci in (8, 11, 12):
                    cell.alignment = al_r

            # Tô màu cột Trạng thái (cột 13)
            st_low = item.trang_thai.lower()
            if "đúng hạn" in st_low:
                ws.cell(cur_r, 13).fill = fill_ok
            elif "chậm" in st_low:
                ws.cell(cur_r, 13).fill = fill_late
            elif "chưa nộp" in st_low:
                ws.cell(cur_r, 13).fill = fill_unpaid
            elif "nộp thiếu" in st_low or "thiếu tk" in st_low:
                ws.cell(cur_r, 13).fill = fill_short
            elif "nộp thừa" in st_low:
                ws.cell(cur_r, 13).fill = fill_over
            cur_r += 1

        # Dòng Tổng cộng của Tiểu mục
        grp_end = cur_r - 1
        ws.cell(cur_r, 1, f"Tổng cộng Tiểu mục {tm}").alignment = al_l
        ws.merge_cells(start_row=cur_r, start_column=1, end_row=cur_r, end_column=7)
        ws.cell(cur_r, 8, f"=SUM(H{grp_start}:H{grp_end})")
        ws.cell(cur_r, 11, f"=SUM(K{grp_start}:K{grp_end})")
        ws.cell(cur_r, 12, f"=H{cur_r}-K{cur_r}")
        for ci in range(1, 15):
            c = ws.cell(cur_r, ci)
            c.font = f_bold
            c.border = border_all
            c.fill = fill_sub
            if ci in (8, 11, 12):
                c.alignment = al_r
                c.number_format = num_fmt
        subtotal_rows.append(cur_r)
        cur_r += 1

    # Dòng TỔNG CỘNG TOÀN BỘ
    ws.cell(cur_r, 1, "TỔNG CỘNG TẤT CẢ SẮC THUẾ").alignment = al_l
    ws.merge_cells(start_row=cur_r, start_column=1, end_row=cur_r, end_column=7)
    if subtotal_rows:
        ws.cell(cur_r, 8, "=" + "+".join(f"H{r}" for r in subtotal_rows))
        ws.cell(cur_r, 11, "=" + "+".join(f"K{r}" for r in subtotal_rows))
        ws.cell(cur_r, 12, f"=H{cur_r}-K{cur_r}")
    else:
        ws.cell(cur_r, 8, 0)
        ws.cell(cur_r, 11, 0)
        ws.cell(cur_r, 12, 0)
    for ci in range(1, 15):
        c = ws.cell(cur_r, ci)
        c.font = f_hdr
        c.border = border_all
        c.fill = fill_hdr
        if ci in (8, 11, 12):
            c.alignment = al_r
            c.number_format = num_fmt

    widths = {
        1: 6, 2: 10, 3: 28, 4: 12, 5: 14, 6: 14, 7: 12,
        8: 16, 9: 15, 10: 32, 11: 16, 12: 16, 13: 23, 14: 26,
    }
    for ci, w in widths.items():
        ws.column_dimensions[get_column_letter(ci)].width = w
    ws.freeze_panes = "A4"
    return ws
