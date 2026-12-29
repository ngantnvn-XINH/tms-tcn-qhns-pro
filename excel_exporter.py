# -*- coding: utf-8 -*-
"""
excel_exporter.py
-----------------
Bộ xuất file Excel (.xlsx) chuẩn nghiệp vụ với CÔNG THỨC EXCEL SỐNG:
1. Kết xuất Sổ Tổng Quan TMS theo Ngày hạch toán (`DANH_SACH_TK_CT` — 17 cột chuẩn TOOL-KX_TCN).
2. Kết xuất Sổ Tổng Quan TMS theo Hạn nộp & Ngày nộp tiền (`So_TongQuan_TheoHanNop`).
3. Xuất Bảng tính Tiền Chậm Nộp (`Bang_tinh_TCN`, `TongHop_TCN_TheoTM`, `KiemTra_TamNop_80_TNDN`)
   với công thức Excel động (=L-K+1, =ROUND(J*M*N,0), =SUM(...)).
4. Xuất Bộ Quan Hệ Ngân Sách chuẩn `tax_xml_to_excel` (`QHNS`, `DoiChieu_QHNS`, `TQ_CQT_Khac`, `TQ`, `TQ_NTNN`).
5. Hỗ trợ xuất TRỌN GÓI 1 file Excel duy nhất kết hợp tất cả các phân hệ.
6. Tạo file Excel mẫu Bảng kê đầu vào cho Tab 2.
"""

from __future__ import annotations

from collections import defaultdict
import datetime
from typing import Any, Dict, List, Optional, Sequence, Tuple

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from period_payment_tracker import (
    PeriodPaymentReport,
    build_period_payment_report,
    write_period_payment_sheet,
)
from qhns_module import build_qhns_sheets_in_workbook
from tcn_engine import TcnCalculationResult
from tms_parser import PAYMENT_GD_CODES, ParsedTmsWorkbook, TmsTransaction


THIN = Side(style="thin", color="000000")
BORDER_ALL = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
FILL_HEADER = PatternFill("solid", fgColor="D9E1F2")
FILL_SUBHDR = PatternFill("solid", fgColor="EDF2F8")
FILL_TOTAL = PatternFill("solid", fgColor="F2F2F2")
FILL_WARN = PatternFill("solid", fgColor="FCE4D6")
FILL_OK = PatternFill("solid", fgColor="E2EFDA")

# Bảng màu chuẩn nguyên bản phần mềm gốc TOOL-KX_TCN (rất dễ nhìn)
FILL_KX_MST = PatternFill("solid", fgColor="CCFFFF")       # A1:B1 xanh băng
FILL_KX_GRAY = PatternFill("solid", fgColor="C0C0C0")      # A2, B2, Q2 xám bạc
FILL_KX_LEFT_HDR = PatternFill("solid", fgColor="FFFF00")  # C2:I2 vàng (Phát sinh)
FILL_KX_RIGHT_HDR = PatternFill("solid", fgColor="00FFFF") # J2:O2 xanh ngọc (Đã nộp)
FILL_KX_LUYKE_HDR = PatternFill("solid", fgColor="FF8080") # P2 đỏ hồng (Lũy kế)
FILL_KX_PASTEL = PatternFill("solid", fgColor="CCFFCC")    # Xanh lá pastel nhấn H, I(x), J, K, N, O(x), P

NUM_FMT_HIDE_ZERO = '#,##0;-#,##0;""'

FONT_TITLE = Font(name="Times New Roman", size=13, bold=True, color="1F4E78")
FONT_SUBTITLE = Font(name="Times New Roman", size=10, italic=True, color="333333")
FONT_HDR = Font(name="Times New Roman", size=10, bold=True)
FONT_REG = Font(name="Times New Roman", size=10)
FONT_BOLD = Font(name="Times New Roman", size=10, bold=True)

ALIGN_C = Alignment(horizontal="center", vertical="center", wrap_text=True)
ALIGN_L = Alignment(horizontal="left", vertical="center", wrap_text=True)
ALIGN_R = Alignment(horizontal="right", vertical="center")

NUM_FMT = "#,##0"
RATE_FMT = "0.00%"
DATE_FMT = "dd/mm/yyyy"


def _write_raw_sheet(wb: openpyxl.Workbook, parsed: ParsedTmsWorkbook, sheet_name: str) -> None:
    if sheet_name in wb.sheetnames:
        del wb[sheet_name]
    ws = wb.create_sheet(sheet_name)
    for r_idx, row in enumerate(parsed.raw_rows, start=1):
        for c_idx, val in enumerate(row, start=1):
            cell = ws.cell(r_idx, c_idx, val)
            cell.font = FONT_HDR if r_idx == parsed.header_row else FONT_REG
            if isinstance(val, (datetime.datetime, datetime.date)):
                cell.number_format = DATE_FMT
            elif isinstance(val, (int, float)) and not isinstance(val, bool) and abs(val) >= 1000:
                cell.number_format = NUM_FMT
    for ci in range(1, min(ws.max_column + 1, 25)):
        ws.column_dimensions[get_column_letter(ci)].width = 15


def write_tms_extract_sheet(
    wb: openpyxl.Workbook,
    transactions: Sequence[TmsTransaction],
    mode: str = "ngay_ht",  # "ngay_ht" hoặc "han_nop"
    mst: str = "",
    ten_nnt: str = "",
    c2_is_negative: bool = True,
    sheet_name: Optional[str] = None,
) -> openpyxl.worksheet.worksheet.Worksheet:
    """
    Xuất danh sách tờ khai - chứng từ từ Sổ Tổng Quan TMS (giống hệt Tab 1 của TOOL-KX_TCN).
    - mode='ngay_ht': sắp theo Ngày HT, Kỳ thuế, Giao dịch (sheet `DANH_SACH_TK_CT`)
    - mode='han_nop': sắp theo Hạn nộp, Kỳ thuế, Ngày HT, Giao dịch (sheet `Theo_HanNop_NgayNop`)
    """
    sname = sheet_name or ("DANH_SACH_TK_CT" if mode == "ngay_ht" else "Theo_HanNop_NgayNop")
    if sname in wb.sheetnames:
        del wb[sname]
    ws = wb.create_sheet(sname)

    title = (
        "DANH SÁCH TỜ KHAI - CHỨNG TỪ (THEO NGÀY HẠCH TOÁN)"
        if mode == "ngay_ht"
        else "DANH SÁCH TỜ KHAI - CHỨNG TỪ (THEO HẠN NỘP & NGÀY NỘP TIỀN)"
    )
    ws["A1"] = title
    ws["A1"].font = FONT_TITLE
    ws.merge_cells("A1:K1")
    ws["L1"] = f"MST: {mst}" if mst else ""
    ws["L1"].font = FONT_BOLD
    ws.merge_cells("L1:N1")
    ws["O1"] = ten_nnt
    ws["O1"].font = FONT_SUBTITLE
    ws.merge_cells("O1:Q1")
    ws.row_dimensions[1].height = 24

    headers = [
        "STT",
        "Mã CQT",
        "Tiểu mục",
        "Mô tả",
        "Ký hiệu",
        "Kỳ thuế",
        "Số hệ thống",
        "Ngày HT",
        "Hạn nộp",
        "Số phát sinh",
        "Số đã nộp",
        "Lũy kế",
        "HT chậm",
        "Số ngày HT chậm",
        "Nợ / Có",
        "Số CT bù trừ",
        "Ghi chú",
    ]
    for ci, h in enumerate(headers, start=1):
        cell = ws.cell(2, ci, h)
        cell.font = FONT_HDR
        cell.alignment = ALIGN_C
        cell.fill = FILL_HEADER
        cell.border = BORDER_ALL
    ws.row_dimensions[2].height = 28

    if mode == "ngay_ht":
        sorted_txs = sorted(
            transactions,
            key=lambda t: (
                t.ngay_ht or datetime.date(1900, 1, 1),
                t.tieu_muc,
                t.ky_thue,
                t.giao_dich,
                t.row_index,
            ),
        )
    else:
        sorted_txs = sorted(
            transactions,
            key=lambda t: (
                t.tieu_muc,
                t.han_nop or t.ngay_ht or datetime.date(1900, 1, 1),
                t.ky_thue,
                t.ngay_ht or datetime.date(1900, 1, 1),
                t.giao_dich,
                t.row_index,
            ),
        )

    cur_r = 3
    for idx, tx in enumerate(sorted_txs, start=1):
        val = float(tx.so_tien)
        nc = (tx.no_co or "").upper()
        if tx.giao_dich in PAYMENT_GD_CODES:
            if nc in ("C", "N") and not c2_is_negative and val >= 0:
                so_nop = val if nc == "C" else -val
            else:
                so_nop = -val if c2_is_negative else val
            so_ps = 0.0
        else:
            if nc in ("C", "N") and not c2_is_negative and val >= 0:
                so_ps = val if nc == "N" else -val
            else:
                so_ps = val
            so_nop = 0.0

        ws.cell(cur_r, 1, idx).alignment = ALIGN_C
        ws.cell(cur_r, 2, tx.cqt).alignment = ALIGN_C
        ws.cell(cur_r, 3, tx.tieu_muc).alignment = ALIGN_C
        ws.cell(cur_r, 4, tx.mo_ta).alignment = ALIGN_L
        ws.cell(cur_r, 5, tx.giao_dich).alignment = ALIGN_C
        ws.cell(cur_r, 6, tx.ky_thue).alignment = ALIGN_C
        ws.cell(cur_r, 7, tx.so_he_thong).alignment = ALIGN_C

        c_ht = ws.cell(cur_r, 8, tx.ngay_ht)
        c_ht.alignment = ALIGN_C
        c_ht.number_format = DATE_FMT

        c_hn = ws.cell(cur_r, 9, tx.han_nop)
        c_hn.alignment = ALIGN_C
        c_hn.number_format = DATE_FMT

        ws.cell(cur_r, 10, round(so_ps)).number_format = NUM_FMT
        ws.cell(cur_r, 11, round(so_nop)).number_format = NUM_FMT
        # Công thức lũy kế động
        if cur_r == 3:
            ws.cell(cur_r, 12, f"=J{cur_r}-K{cur_r}").number_format = NUM_FMT
        else:
            ws.cell(cur_r, 12, f"=L{cur_r - 1}+J{cur_r}-K{cur_r}").number_format = NUM_FMT

        ws.cell(cur_r, 13, "HT chậm" if tx.ht_cham else "").alignment = ALIGN_C
        ws.cell(cur_r, 14, tx.ngay_ht_cham if tx.ht_cham else 0).alignment = ALIGN_C
        ws.cell(cur_r, 15, tx.no_co).alignment = ALIGN_C
        ws.cell(cur_r, 16, tx.so_chung_tu_bu_tru).alignment = ALIGN_C
        ws.cell(cur_r, 17, "").alignment = ALIGN_L

        for ci in range(1, 18):
            cell = ws.cell(cur_r, ci)
            cell.font = FONT_REG
            cell.border = BORDER_ALL
            if ci in (10, 11, 12):
                cell.alignment = ALIGN_R
        if tx.ht_cham:
            ws.cell(cur_r, 13).fill = FILL_WARN
        cur_r += 1

    # Dòng tổng cộng
    ws.cell(cur_r, 1, "TỔNG CỘNG").font = FONT_HDR
    ws.merge_cells(start_row=cur_r, start_column=1, end_row=cur_r, end_column=9)
    if cur_r > 3:
        ws.cell(cur_r, 10, f"=SUM(J3:J{cur_r - 1})")
        ws.cell(cur_r, 11, f"=SUM(K3:K{cur_r - 1})")
        ws.cell(cur_r, 12, f"=J{cur_r}-K{cur_r}")
    for ci in range(1, 18):
        c = ws.cell(cur_r, ci)
        c.font = FONT_HDR
        c.border = BORDER_ALL
        c.fill = FILL_TOTAL
        if ci in (10, 11, 12):
            c.alignment = ALIGN_R
            c.number_format = NUM_FMT

    widths = {
        1: 6, 2: 10, 3: 10, 4: 30, 5: 9, 6: 11, 7: 16, 8: 12, 9: 12,
        10: 16, 11: 16, 12: 16, 13: 11, 14: 13, 15: 8, 16: 16, 17: 22,
    }
    for ci, w in widths.items():
        ws.column_dimensions[get_column_letter(ci)].width = w
    ws.freeze_panes = "A3"
    return ws


def _is_ht_cham_month(ref_date: Optional[datetime.date], ngay_ht: Optional[datetime.date]) -> bool:
    """
    Quy tắc đánh dấu 'HT cham = x' đúng nguyên bản TOOL-KX_TCN:
    Hạch toán sang tháng sau so với tháng của Hạn nộp (vế trái) hoặc Ngày nộp (vế phải).
    """
    if not ref_date or not ngay_ht:
        return False
    return (ngay_ht.year, ngay_ht.month) > (ref_date.year, ref_date.month)


def write_tool_kx_style_sheets(
    wb: openpyxl.Workbook,
    transactions: Sequence[TmsTransaction],
    mode: str = "han_nop",  # "han_nop" (mẫu chuẩn TOOL-KX_TCN) hoặc "ngay_ht"
    mst: str = "",
    c2_is_negative: bool = True,
) -> List[str]:
    """
    Xuất tách từng Tiểu mục ra từng sheet riêng ('1001', '1052', '1701', '2862', '4254', '4917', '4931'...)
    với đúng bố cục 17 cột A..Q chia 2 vế song song (Trái = Phát sinh | Phải = Đã nộp | P = Lũy kế)
    và đúng bảng màu trực quan nguyên bản của phần mềm gốc TOOL-KX_TCN, nâng cấp công thức Excel sống cho Lũy kế.
    """
    # Gom giao dịch theo từng Tiểu mục
    by_tm: Dict[str, List[TmsTransaction]] = defaultdict(list)
    for tx in transactions:
        if tx.tieu_muc:
            by_tm[tx.tieu_muc].append(tx)

    created_sheets: List[str] = []
    headers = [
        "STT",
        "Tieu muc",
        "Mo ta",
        "Ky hieu",
        "Ky thue",
        "So phat sinh",
        "Han nop",
        "Ngay HT",
        "HT cham",
        "Mo ta",
        "Ky hieu",
        "So da nop",
        "Ngay nop",
        "Ngay HT",
        "HT cham",
        "Luy ke",
        "Ghi chu",
    ]
    col_widths = {
        1: 6, 2: 10,
        3: 22, 4: 9, 5: 10, 6: 16, 7: 12, 8: 12, 9: 9,
        10: 18, 11: 9, 12: 16, 13: 12, 14: 12, 15: 9,
        16: 16, 17: 16,
    }

    for tm in sorted(by_tm.keys()):
        sname = tm[:31]
        if sname in wb.sheetnames:
            del wb[sname]
        ws = wb.create_sheet(sname)
        created_sheets.append(sname)

        # Dòng 1: MST (nền xanh băng #CCFFFF tại A1:B1)
        ws["A1"] = "MST:"
        ws["B1"] = mst
        for ci in (1, 2):
            c = ws.cell(1, ci)
            c.font = FONT_BOLD
            c.fill = FILL_KX_MST
            c.alignment = ALIGN_C if ci == 1 else ALIGN_L
            c.border = BORDER_ALL
        ws.row_dimensions[1].height = 20

        # Dòng 2: Tiêu đề 17 cột A..Q đúng màu nguyên bản TOOL-KX_TCN
        for ci, h in enumerate(headers, start=1):
            c = ws.cell(2, ci, h)
            c.font = FONT_HDR
            c.alignment = ALIGN_C
            c.border = BORDER_ALL
            if ci in (1, 2, 17):
                c.fill = FILL_KX_GRAY
            elif 3 <= ci <= 9:
                c.fill = FILL_KX_LEFT_HDR
            elif 10 <= ci <= 15:
                c.fill = FILL_KX_RIGHT_HDR
            elif ci == 16:
                c.fill = FILL_KX_LUYKE_HDR
        ws.row_dimensions[2].height = 24

        # Phân loại từng dòng của tiểu mục về vế Trái (Phát sinh) hay vế Phải (Đã nộp)
        # Quy tắc khớp 100% file gốc:
        # - Chứng từ nộp tiền (C1/C2/C3/C8/GNT/CT/NT) có dấu giảm nợ (âm trên TMS) -> Vế Phải (hiển thị dương ở So da nop).
        # - C5 / C2 dương (hoàn nộp thừa hoặc chứng từ dương tăng nợ) -> Vế Trái (So phat sinh dương).
        # - Giao dịch tờ khai / QĐ (TK, TQ, TH, QT, KH, QM, PT, QH, QP, NC, BS...) -> Vế Trái (giữ nguyên dấu âm/dương).
        # - Riêng DP mang dấu âm (giảm phải nộp sau CĐ trên LPMB) -> Vế Phải giống file gốc.
        events: List[Dict[str, Any]] = []
        for tx in by_tm[tm]:
            val = float(tx.so_tien)
            nc = (tx.no_co or "").upper()
            if nc in ("C", "N") and not c2_is_negative and val >= 0:
                signed_ledger = val if nc == "N" else -val
            elif tx.giao_dich in PAYMENT_GD_CODES and not c2_is_negative and val > 0:
                signed_ledger = -val
            else:
                signed_ledger = val

            is_right_side = (
                (tx.giao_dich in PAYMENT_GD_CODES and signed_ledger < 0)
                or (tx.giao_dich == "DP" and signed_ledger < 0)
            )
            eff_date = (
                (tx.ngay_ht or tx.han_nop or datetime.date(1900, 1, 1))
                if mode == "ngay_ht"
                else (tx.han_nop or tx.ngay_ht or datetime.date(1900, 1, 1))
            )
            events.append({
                "side": "R" if is_right_side else "L",
                "sort_date": eff_date,
                "han_or_nop": tx.han_nop or tx.ngay_ht,
                "ngay_ht": tx.ngay_ht or tx.han_nop,
                "amount": abs(signed_ledger) if is_right_side else signed_ledger,
                "tx": tx,
            })

        # Sắp xếp thời gian: cùng ngày ưu tiên vế Trái (Phát sinh) trước vế Phải (Đã nộp) để ghép cặp tự nhiên
        events.sort(
            key=lambda e: (
                e["sort_date"],
                0 if e["side"] == "L" else 1,
                e["tx"].ky_thue or "",
                e["ngay_ht"] or datetime.date(1900, 1, 1),
                e["tx"].row_index,
            )
        )

        # Ghép cặp song song Trái + Phải trên cùng 1 dòng chuẩn nguyên bản TOOL-KX_TCN:
        # Khi gặp dòng vế Phải (Đã nộp), tìm trong cụm các dòng vế Trái liền trước chưa có vế Phải
        # thuộc cùng (Năm, Tháng) (hoặc cùng kỳ thuế trong 45 ngày):
        #   - Ưu tiên 1: Khớp đúng số tiền (VD TK gốc 50tr khớp ngay với C2 50tr, không ghép nhầm vào dòng TK bổ sung!)
        #   - Ưu tiên 2: Dòng vế Trái đầu tiên chưa hạch toán chậm trong cùng tháng
        #   - Ưu tiên 3: Dòng vế Trái liền kề gần nhất trong cùng tháng
        paired_rows: List[Tuple[Optional[Dict[str, Any]], Optional[Dict[str, Any]]]] = []
        for ev in events:
            if ev["side"] == "R" and paired_rows:
                d_r = ev["sort_date"]
                cand_indices: List[int] = []
                # Quét ngược các dòng vế Trái thuộc cùng tháng / kỳ liền kề ngay phía trên
                for back_i in range(len(paired_rows) - 1, -1, -1):
                    p_l, p_r = paired_rows[back_i]
                    if p_l is None:
                        break
                    d_l = p_l["sort_date"]
                    if not (d_l.year == d_r.year and d_l.month == d_r.month):
                        break
                    if p_r is None:
                        cand_indices.append(back_i)

                if cand_indices:
                    cand_indices.reverse()  # Từ trên xuống dưới (dòng gốc trước dòng bổ sung)
                    chosen_idx = next(
                        (i for i in cand_indices if round(paired_rows[i][0]["amount"]) == round(ev["amount"])),
                        None,
                    )
                    if chosen_idx is None:
                        chosen_idx = next(
                            (
                                i
                                for i in cand_indices
                                if not _is_ht_cham_month(paired_rows[i][0]["han_or_nop"], paired_rows[i][0]["ngay_ht"])
                            ),
                            cand_indices[-1],
                        )
                    paired_rows[chosen_idx] = (paired_rows[chosen_idx][0], ev)
                    continue

            if ev["side"] == "L":
                paired_rows.append((ev, None))
            else:
                paired_rows.append((None, ev))

        # Ghi dữ liệu từng dòng từ dòng 3 trở đi
        cur_r = 3
        for idx, (ev_l, ev_r) in enumerate(paired_rows, start=1):
            ws.cell(cur_r, 1, idx).alignment = ALIGN_C
            ws.cell(cur_r, 2, tm).alignment = ALIGN_C
            ws.cell(cur_r, 2).number_format = "@"

            if ev_l is not None:
                tx_l: TmsTransaction = ev_l["tx"]
                ws.cell(cur_r, 3, tx_l.mo_ta).alignment = ALIGN_L
                ws.cell(cur_r, 4, tx_l.giao_dich).alignment = ALIGN_C
                ws.cell(cur_r, 5, tx_l.ky_thue).alignment = ALIGN_C
                ws.cell(cur_r, 5).number_format = "@"
                ws.cell(cur_r, 6, round(ev_l["amount"])).number_format = NUM_FMT
                ws.cell(cur_r, 6).alignment = ALIGN_R

                c_g = ws.cell(cur_r, 7, ev_l["han_or_nop"])
                c_g.alignment = ALIGN_C
                if ev_l["han_or_nop"]:
                    c_g.number_format = DATE_FMT

                c_h = ws.cell(cur_r, 8, ev_l["ngay_ht"])
                c_h.alignment = ALIGN_C
                c_h.fill = FILL_KX_PASTEL
                if ev_l["ngay_ht"]:
                    c_h.number_format = DATE_FMT

                if _is_ht_cham_month(ev_l["han_or_nop"], ev_l["ngay_ht"]):
                    c_i = ws.cell(cur_r, 9, "x")
                    c_i.alignment = ALIGN_C
                    c_i.fill = FILL_KX_PASTEL

            if ev_r is not None:
                tx_r: TmsTransaction = ev_r["tx"]
                c_j = ws.cell(cur_r, 10, tx_r.mo_ta)
                c_j.alignment = ALIGN_L
                c_j.fill = FILL_KX_PASTEL

                c_k = ws.cell(cur_r, 11, tx_r.giao_dich)
                c_k.alignment = ALIGN_C
                c_k.fill = FILL_KX_PASTEL

                ws.cell(cur_r, 12, round(ev_r["amount"])).number_format = NUM_FMT
                ws.cell(cur_r, 12).alignment = ALIGN_R

                c_m = ws.cell(cur_r, 13, ev_r["han_or_nop"])
                c_m.alignment = ALIGN_C
                if ev_r["han_or_nop"]:
                    c_m.number_format = DATE_FMT

                c_n = ws.cell(cur_r, 14, ev_r["ngay_ht"])
                c_n.alignment = ALIGN_C
                c_n.fill = FILL_KX_PASTEL
                if ev_r["ngay_ht"]:
                    c_n.number_format = DATE_FMT

                if _is_ht_cham_month(ev_r["han_or_nop"], ev_r["ngay_ht"]):
                    c_o = ws.cell(cur_r, 15, "x")
                    c_o.alignment = ALIGN_C
                    c_o.fill = FILL_KX_PASTEL

            # Cột P: Lũy kế dùng công thức Excel sống, ẩn số 0 giống file gốc để nhìn cực thoáng
            c_p = ws.cell(cur_r, 16, f"=F{cur_r}-L{cur_r}" if cur_r == 3 else f"=P{cur_r - 1}+F{cur_r}-L{cur_r}")
            c_p.alignment = ALIGN_R
            c_p.number_format = NUM_FMT_HIDE_ZERO
            c_p.fill = FILL_KX_PASTEL

            for ci in range(1, 18):
                cell = ws.cell(cur_r, ci)
                cell.font = FONT_REG
                cell.border = BORDER_ALL

            cur_r += 1

        # Dòng Tổng cộng cuối mỗi sheet Tiểu mục
        if cur_r > 3:
            last_data_r = cur_r - 1
            ws.cell(cur_r, 1, "TỔNG CỘNG").alignment = ALIGN_C
            ws.merge_cells(start_row=cur_r, start_column=1, end_row=cur_r, end_column=5)
            ws.cell(cur_r, 6, f"=SUM(F3:F{last_data_r})")
            ws.cell(cur_r, 12, f"=SUM(L3:L{last_data_r})")
            ws.cell(cur_r, 16, f"=F{cur_r}-L{cur_r}")
            for ci in range(1, 18):
                c = ws.cell(cur_r, ci)
                c.font = FONT_BOLD
                c.border = BORDER_ALL
                c.fill = FILL_TOTAL
                if ci in (6, 12, 16):
                    c.alignment = ALIGN_R
                    c.number_format = NUM_FMT

        for ci, w in col_widths.items():
            ws.column_dimensions[get_column_letter(ci)].width = w
        ws.freeze_panes = "A3"

    return created_sheets


def write_tcn_sheets(
    wb: openpyxl.Workbook,
    tcn_result: TcnCalculationResult,
    mst: str = "",
    ten_nnt: str = "",
) -> None:
    """
    Ghi bộ sheet Tính Tiền Chậm Nộp với công thức Excel sống:
      1. `Bang_tinh_TCN`: Chi tiết từng chặng chậm nộp (cột A..P chuẩn TOOL-KX_TCN + cột Tỷ lệ/ngày)
      2. `TongHop_TCN_TheoTM`: Tổng hợp theo Tiểu mục & đối chiếu với số TCN hạch toán trên TMS
      3. `KiemTra_TamNop_80_TNDN`: (nếu có dữ liệu TNDN 1052) Kiểm tra tạm nộp 80% theo NĐ 91/2022/NĐ-CP
    """
    # --- 1. Sheet `Bang_tinh_TCN` ---
    if "Bang_tinh_TCN" in wb.sheetnames:
        del wb["Bang_tinh_TCN"]
    ws = wb.create_sheet("Bang_tinh_TCN")

    ws["A1"] = "BẢNG TÍNH TIỀN CHẬM NỘP (NGUYÊN TẮC BÙ TRỪ NỢ XA - FIFO)"
    ws["A1"].font = FONT_TITLE
    ws.merge_cells("A1:J1")
    ws["K1"] = f"MST: {mst}" if mst else ""
    ws["K1"].font = FONT_BOLD
    ws.merge_cells("K1:M1")
    ws["N1"] = f"Ngày chốt: {tcn_result.config.cutoff_date.strftime('%d/%m/%Y')}"
    ws["N1"].font = FONT_BOLD
    ws.merge_cells("N1:P1")
    ws.row_dimensions[1].height = 24

    if ten_nnt:
        ws["A2"] = f"Đơn vị: {ten_nnt}"
        ws["A2"].font = FONT_SUBTITLE
        ws.merge_cells("A2:P2")
        hdr_row = 3
    else:
        hdr_row = 2

    headers = [
        "STT",
        "Tiểu mục",
        "Mô tả",
        "Ký hiệu",
        "Kỳ thuế",
        "Số phát sinh",
        "Hạn nộp",
        "Số tiền đã nộp",
        "Ngày nộp",
        "Số tiền bị tính CN",
        "Từ ngày",
        "Đến ngày",
        "Số ngày",
        "Tỷ lệ / ngày",
        "Tiền chậm nộp",
        "Trạng thái / Ghi chú",
    ]
    for ci, h in enumerate(headers, start=1):
        c = ws.cell(hdr_row, ci, h)
        c.font = FONT_HDR
        c.alignment = ALIGN_C
        c.fill = FILL_HEADER
        c.border = BORDER_ALL
    ws.row_dimensions[hdr_row].height = 28

    start_data_r = hdr_row + 1
    cur_r = start_data_r
    for idx, row in enumerate(tcn_result.details, start=1):
        ws.cell(cur_r, 1, idx).alignment = ALIGN_C
        ws.cell(cur_r, 2, row.tieu_muc).alignment = ALIGN_C
        ws.cell(cur_r, 3, row.mo_ta).alignment = ALIGN_L
        ws.cell(cur_r, 4, row.giao_dich).alignment = ALIGN_C
        ws.cell(cur_r, 5, row.ky_thue).alignment = ALIGN_C
        ws.cell(cur_r, 6, round(row.so_phat_sinh)).number_format = NUM_FMT

        c_hn = ws.cell(cur_r, 7, row.han_nop)
        c_hn.alignment = ALIGN_C
        c_hn.number_format = DATE_FMT

        ws.cell(cur_r, 8, round(row.so_tien_da_nop)).number_format = NUM_FMT
        c_nn = ws.cell(cur_r, 9, row.ngay_nop)
        c_nn.alignment = ALIGN_C
        if row.ngay_nop:
            c_nn.number_format = DATE_FMT

        ws.cell(cur_r, 10, round(row.con_phai_nop)).number_format = NUM_FMT

        c_tu = ws.cell(cur_r, 11, row.tu_ngay)
        c_tu.alignment = ALIGN_C
        c_tu.number_format = DATE_FMT

        c_den = ws.cell(cur_r, 12, row.den_ngay)
        c_den.alignment = ALIGN_C
        c_den.number_format = DATE_FMT

        # Công thức Excel động cho Số ngày và Tiền chậm nộp
        ws.cell(cur_r, 13, f"=MAX(0,L{cur_r}-K{cur_r}+1)").alignment = ALIGN_C
        ws.cell(cur_r, 13).number_format = "#,##0"

        ws.cell(cur_r, 14, row.ty_le_ngay).alignment = ALIGN_C
        ws.cell(cur_r, 14).number_format = RATE_FMT

        ws.cell(cur_r, 15, f"=ROUND(J{cur_r}*M{cur_r}*N{cur_r},0)").number_format = NUM_FMT
        note_str = f"{row.trang_thai} — {row.ghi_chu}" if row.ghi_chu else row.trang_thai
        ws.cell(cur_r, 16, note_str).alignment = ALIGN_L

        for ci in range(1, 17):
            cell = ws.cell(cur_r, ci)
            cell.font = FONT_BOLD if ci == 15 else FONT_REG
            cell.border = BORDER_ALL
            if ci in (6, 8, 10, 15):
                cell.alignment = ALIGN_R
        if row.trang_thai == "Còn nợ đến ngày chốt":
            ws.cell(cur_r, 16).fill = FILL_WARN
        cur_r += 1

    # Dòng TỔNG CỘNG
    ws.cell(cur_r, 1, "TỔNG CỘNG").font = FONT_HDR
    ws.merge_cells(start_row=cur_r, start_column=1, end_row=cur_r, end_column=9)
    if cur_r > start_data_r:
        ws.cell(cur_r, 10, f"=SUM(J{start_data_r}:J{cur_r - 1})")
        ws.cell(cur_r, 15, f"=SUM(O{start_data_r}:O{cur_r - 1})")
    else:
        ws.cell(cur_r, 10, 0)
        ws.cell(cur_r, 15, 0)
    for ci in range(1, 17):
        c = ws.cell(cur_r, ci)
        c.font = FONT_HDR
        c.border = BORDER_ALL
        c.fill = FILL_TOTAL
        if ci in (10, 15):
            c.alignment = ALIGN_R
            c.number_format = NUM_FMT

    tcn_widths = {
        1: 6, 2: 10, 3: 28, 4: 9, 5: 11, 6: 16, 7: 12, 8: 16, 9: 12,
        10: 18, 11: 12, 12: 12, 13: 10, 14: 11, 15: 18, 16: 34,
    }
    for ci, w in tcn_widths.items():
        ws.column_dimensions[get_column_letter(ci)].width = w
    ws.freeze_panes = f"A{start_data_r}"

    # --- 2. Sheet `TongHop_TCN_TheoTM` ---
    if "TongHop_TCN_TheoTM" in wb.sheetnames:
        del wb["TongHop_TCN_TheoTM"]
    ws_s = wb.create_sheet("TongHop_TCN_TheoTM")

    ws_s["A1"] = "TỔNG HỢP TIỀN CHẬM NỘP THEO TIỂU MỤC & ĐỐI CHIẾU SỔ TỔNG QUAN TMS"
    ws_s["A1"].font = FONT_TITLE
    ws_s.merge_cells("A1:J1")
    ws_s.row_dimensions[1].height = 24

    sum_headers = [
        "STT",
        "Tiểu mục",
        "Tên sắc thuế",
        "Tổng phát sinh",
        "Tổng đã nộp",
        "Còn nợ đến ngày chốt",
        "Số chặng CN",
        "TCN tự tính (FIFO)",
        "TM TCN trên TMS",
        "TCN đã hạch toán TMS",
        "Chênh lệch (Tự tính - TMS)",
    ]
    for ci, h in enumerate(sum_headers, start=1):
        c = ws_s.cell(2, ci, h)
        c.font = FONT_HDR
        c.alignment = ALIGN_C
        c.fill = FILL_HEADER
        c.border = BORDER_ALL
    ws_s.row_dimensions[2].height = 30

    sr = 3
    for idx, sm in enumerate(tcn_result.summaries, start=1):
        ws_s.cell(sr, 1, idx).alignment = ALIGN_C
        ws_s.cell(sr, 2, sm.tieu_muc).alignment = ALIGN_C
        ws_s.cell(sr, 3, sm.ten_tieu_muc).alignment = ALIGN_L
        ws_s.cell(sr, 4, round(sm.tong_phat_sinh)).number_format = NUM_FMT
        ws_s.cell(sr, 5, round(sm.tong_da_nop)).number_format = NUM_FMT
        ws_s.cell(sr, 6, round(sm.du_cuoi_con_no)).number_format = NUM_FMT
        ws_s.cell(sr, 7, sm.so_dong_cham_nop).alignment = ALIGN_C
        # Link công thức SUMIF động từ Bang_tinh_TCN
        if cur_r > start_data_r:
            ws_s.cell(sr, 8, f'=SUMIF(Bang_tinh_TCN!$B${start_data_r}:$B${cur_r - 1},B{sr},Bang_tinh_TCN!$O${start_data_r}:$O${cur_r - 1})')
        else:
            ws_s.cell(sr, 8, 0)
        ws_s.cell(sr, 8).number_format = NUM_FMT
        ws_s.cell(sr, 9, sm.tieu_muc_tcn_tms).alignment = ALIGN_C
        ws_s.cell(sr, 10, round(sm.tcn_tren_tms)).number_format = NUM_FMT
        ws_s.cell(sr, 11, f"=H{sr}-J{sr}").number_format = NUM_FMT

        for ci in range(1, 12):
            cell = ws_s.cell(sr, ci)
            cell.font = FONT_BOLD if ci in (2, 8, 11) else FONT_REG
            cell.border = BORDER_ALL
            if ci in (4, 5, 6, 8, 10, 11):
                cell.alignment = ALIGN_R
        sr += 1

    ws_s.cell(sr, 1, "TỔNG CỘNG").font = FONT_HDR
    ws_s.merge_cells(start_row=sr, start_column=1, end_row=sr, end_column=3)
    if sr > 3:
        for ci, col_let in ((4, "D"), (5, "E"), (6, "F"), (7, "G"), (8, "H"), (10, "J"), (11, "K")):
            ws_s.cell(sr, ci, f"=SUM({col_let}3:{col_let}{sr - 1})")
    for ci in range(1, 12):
        c = ws_s.cell(sr, ci)
        c.font = FONT_HDR
        c.border = BORDER_ALL
        c.fill = FILL_TOTAL
        if ci in (4, 5, 6, 8, 10, 11):
            c.alignment = ALIGN_R
            c.number_format = NUM_FMT

    s_widths = {1: 6, 2: 11, 3: 32, 4: 17, 5: 17, 6: 18, 7: 12, 8: 18, 9: 14, 10: 18, 11: 20}
    for ci, w in s_widths.items():
        ws_s.column_dimensions[get_column_letter(ci)].width = w

    # --- 3. Sheet `KiemTra_TamNop_80_TNDN` (nếu có dữ liệu TNDN 1052) ---
    if tcn_result.cit80_checks:
        if "KiemTra_TamNop_80_TNDN" in wb.sheetnames:
            del wb["KiemTra_TamNop_80_TNDN"]
        ws_c = wb.create_sheet("KiemTra_TamNop_80_TNDN")
        ws_c["A1"] = "KIỂM TRA NGHĨA VỤ TẠM NỘP 80% THUẾ TNDN 4 QUÝ (NGHỊ ĐỊNH 91/2022/NĐ-CP)"
        ws_c["A1"].font = FONT_TITLE
        ws_c.merge_cells("A1:K1")
        ws_c.row_dimensions[1].height = 24

        c_headers = [
            "Năm",
            "Số thuế QTT TNDN",
            "Mốc 80% phải tạm nộp",
            "Hạn tạm nộp 4 quý",
            "Đã tạm nộp đến hạn",
            "Số tạm nộp thiếu (<80%)",
            "Từ ngày",
            "Đến ngày",
            "Số ngày",
            "TCN tạm nộp thiếu",
            "Kết luận / Ghi chú",
        ]
        for ci, h in enumerate(c_headers, start=1):
            c = ws_c.cell(2, ci, h)
            c.font = FONT_HDR
            c.alignment = ALIGN_C
            c.fill = FILL_HEADER
            c.border = BORDER_ALL
        ws_c.row_dimensions[2].height = 28

        cr = 3
        for chk in tcn_result.cit80_checks:
            ws_c.cell(cr, 1, chk.nam).alignment = ALIGN_C
            ws_c.cell(cr, 2, round(chk.quyet_toan_tndn)).number_format = NUM_FMT
            ws_c.cell(cr, 3, f"=ROUND(B{cr}*0.8,0)").number_format = NUM_FMT
            c_d = ws_c.cell(cr, 4, chk.han_tam_nop_4_quy)
            c_d.alignment = ALIGN_C
            c_d.number_format = DATE_FMT
            ws_c.cell(cr, 5, round(chk.da_tam_nop_den_han)).number_format = NUM_FMT
            ws_c.cell(cr, 6, f"=MAX(0,C{cr}-E{cr})").number_format = NUM_FMT
            c_tu = ws_c.cell(cr, 7, chk.tu_ngay)
            c_tu.alignment = ALIGN_C
            if chk.tu_ngay:
                c_tu.number_format = DATE_FMT
            c_den = ws_c.cell(cr, 8, chk.den_ngay)
            c_den.alignment = ALIGN_C
            if chk.den_ngay:
                c_den.number_format = DATE_FMT
            ws_c.cell(cr, 9, chk.so_ngay).alignment = ALIGN_C
            ws_c.cell(cr, 10, round(chk.tien_cham_nop_80)).number_format = NUM_FMT
            ws_c.cell(cr, 11, chk.ghi_chu).alignment = ALIGN_L

            for ci in range(1, 12):
                cell = ws_c.cell(cr, ci)
                cell.font = FONT_BOLD if ci in (1, 6, 10) else FONT_REG
                cell.border = BORDER_ALL
                if ci in (2, 3, 5, 6, 10):
                    cell.alignment = ALIGN_R
            ws_c.cell(cr, 11).fill = FILL_WARN if chk.so_nop_thieu_80 > 0 else FILL_OK
            cr += 1

        c_widths = {1: 8, 2: 18, 3: 18, 4: 15, 5: 18, 6: 18, 7: 12, 8: 12, 9: 10, 10: 18, 11: 38}
        for ci, w in c_widths.items():
            ws_c.column_dimensions[get_column_letter(ci)].width = w


def export_full_workbook(
    output_path: str,
    parsed_tq: Optional[ParsedTmsWorkbook] = None,
    parsed_ntnn: Optional[ParsedTmsWorkbook] = None,
    cleaned_txs: Optional[Sequence[TmsTransaction]] = None,
    tcn_result: Optional[TcnCalculationResult] = None,
    include_tms_ngay_ht: bool = False,
    include_tms_han_nop: bool = False,
    include_tms_split_by_tm: bool = False,
    tms_split_mode: str = "han_nop",
    include_tcn: bool = False,
    include_qhns: bool = False,
    include_period_payment: bool = False,
    include_raw_tq: bool = True,
    qhns_year_from: Optional[int] = None,
    qhns_year_to: Optional[int] = None,
    qhns_target_cqt: Optional[str] = "7901",
    qhns_fiscal_start_month: int = 1,
    qhns_exclude_prior_overpayment: bool = True,
    period_payment_tm_filter: Optional[str] = None,
    period_payment_report: Optional[PeriodPaymentReport] = None,
    mst_override: str = "",
    ten_nnt_override: str = "",
) -> Dict[str, Any]:
    """
    Xuất workbook Excel linh hoạt (từng phân hệ riêng hoặc TRỌN GÓI: TMS + TCN + QHNS + DoiChieu_QHNS + TheoDoi_NopTheoKy).
    """
    wb = openpyxl.Workbook()
    # Xóa sheet mặc định sau khi tạo các sheet thật
    default_ws = wb.active

    mst = mst_override or (parsed_tq.mst if parsed_tq else "")
    ten_nnt = ten_nnt_override or (parsed_tq.ten_nnt if parsed_tq else "")
    c2_neg = parsed_tq.c2_is_negative if parsed_tq else True

    qhns_info: Optional[Dict[str, Any]] = None
    pp_report: Optional[PeriodPaymentReport] = period_payment_report

    if include_qhns and (parsed_tq is not None or parsed_ntnn is not None):
        qhns_info = build_qhns_sheets_in_workbook(
            wb=wb,
            tq_transactions=parsed_tq.transactions if parsed_tq else [],
            ntnn_transactions=parsed_ntnn.transactions if parsed_ntnn else None,
            year_from=qhns_year_from,
            year_to=qhns_year_to,
            target_cqt=qhns_target_cqt,
            fiscal_start_month=qhns_fiscal_start_month,
            mst=mst,
            ten_nnt=ten_nnt,
            exclude_prior_overpayment=qhns_exclude_prior_overpayment,
        )

    if include_period_payment and (pp_report is not None or parsed_tq is not None or parsed_ntnn is not None):
        if pp_report is None:
            pp_report = build_period_payment_report(
                tq_transactions=parsed_tq.transactions if parsed_tq else [],
                ntnn_transactions=parsed_ntnn.transactions if parsed_ntnn else None,
                target_cqt=qhns_target_cqt,
                year_from=qhns_year_from,
                year_to=qhns_year_to,
                tieu_muc_filter=period_payment_tm_filter,
            )
        write_period_payment_sheet(wb, pp_report, mst=mst, ten_nnt=ten_nnt)

    if include_tcn and tcn_result is not None:
        write_tcn_sheets(wb, tcn_result, mst=mst, ten_nnt=ten_nnt)

    if include_tms_split_by_tm and cleaned_txs is not None:
        write_tool_kx_style_sheets(
            wb,
            cleaned_txs,
            mode=tms_split_mode,
            mst=mst,
            c2_is_negative=c2_neg,
        )

    if include_tms_ngay_ht and cleaned_txs is not None:
        write_tms_extract_sheet(
            wb,
            cleaned_txs,
            mode="ngay_ht",
            mst=mst,
            ten_nnt=ten_nnt,
            c2_is_negative=c2_neg,
        )

    if include_tms_han_nop and cleaned_txs is not None:
        write_tms_extract_sheet(
            wb,
            cleaned_txs,
            mode="han_nop",
            mst=mst,
            ten_nnt=ten_nnt,
            c2_is_negative=c2_neg,
        )

    if include_raw_tq:
        if parsed_tq is not None and parsed_tq.raw_rows:
            _write_raw_sheet(wb, parsed_tq, "TQ")
        if parsed_ntnn is not None and parsed_ntnn.raw_rows:
            _write_raw_sheet(wb, parsed_ntnn, "TQ_NTNN")

    if len(wb.sheetnames) > 1 and default_ws.title in wb.sheetnames:
        del wb[default_ws.title]

    wb.save(output_path)
    return {
        "output_path": output_path,
        "sheets": list(wb.sheetnames),
        "qhns_info": qhns_info,
        "period_payment_report": pp_report,
    }


def create_bang_ke_template(output_path: str) -> str:
    """Tạo file Excel mẫu Bảng kê tính Tiền Chậm Nộp (dữ liệu giả lập 100%) cho Tab 2."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Bang_Ke_TCN"

    ws["A1"] = "BẢNG KÊ NGHĨA VỤ PHÁT SINH & CHỨNG TỪ NỘP TIỀN (MẪU ĐẦU VÀO TÍNH TCN)"
    ws["A1"].font = FONT_TITLE
    ws.merge_cells("A1:I1")
    ws["A2"] = "MST: 0100000001   |   Tên đơn vị: CÔNG TY TNHH MẪU GIẢ LẬP (Thay bằng số liệu thực tế của đơn vị)"
    ws["A2"].font = FONT_SUBTITLE
    ws.merge_cells("A2:I2")

    headers = [
        "STT",
        "MST",
        "Tiểu mục",
        "Mô tả",
        "Ký hiệu",
        "Kỳ thuế",
        "Số phát sinh",
        "Hạn nộp",
        "Số tiền đã nộp",
        "Ngày nộp",
    ]
    for ci, h in enumerate(headers, start=1):
        c = ws.cell(4, ci, h)
        c.font = FONT_HDR
        c.alignment = ALIGN_C
        c.fill = FILL_HEADER
        c.border = BORDER_ALL

    sample_rows = [
        (1, "0100000001", "1701", "Thuế GTGT kỳ Q1/2024", "TK", "Q1/2024", 100_000_000, datetime.date(2024, 5, 2), 0, None),
        (2, "0100000001", "1701", "Giấy nộp tiền đợt 1", "GNT", "Q1/2024", 0, None, 60_000_000, datetime.date(2024, 5, 20)),
        (3, "0100000001", "1701", "Giấy nộp tiền đợt 2", "GNT", "Q1/2024", 0, None, 40_000_000, datetime.date(2024, 6, 10)),
        (4, "0100000001", "1052", "Thuế TNDN quyết toán 2023", "QT", "2023", 200_000_000, datetime.date(2024, 4, 1), 0, None),
        (5, "0100000001", "1052", "Giấy nộp tiền TNDN", "GNT", "2023", 0, None, 200_000_000, datetime.date(2024, 4, 15)),
    ]
    for r_offset, srow in enumerate(sample_rows):
        r = 5 + r_offset
        for ci, val in enumerate(srow, start=1):
            c = ws.cell(r, ci, val)
            c.font = FONT_REG
            c.border = BORDER_ALL
            if ci in (1, 2, 3, 5, 6):
                c.alignment = ALIGN_C
            elif ci == 4:
                c.alignment = ALIGN_L
            elif ci in (7, 9):
                c.alignment = ALIGN_R
                c.number_format = NUM_FMT
            elif ci in (8, 10):
                c.alignment = ALIGN_C
                if val:
                    c.number_format = DATE_FMT

    widths = {1: 6, 2: 14, 3: 10, 4: 30, 5: 10, 6: 12, 7: 16, 8: 13, 9: 16, 10: 13}
    for ci, w in widths.items():
        ws.column_dimensions[get_column_letter(ci)].width = w

    wb.save(output_path)
    return output_path
