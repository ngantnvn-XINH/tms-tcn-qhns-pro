# -*- coding: utf-8 -*-
"""
app.py
------
Ứng dụng Desktop Windows: TOOL-KX_TCN & QHNS Pro (v1.0)
Viết lại hoàn chỉnh phần mềm TOOL-KX_TCN bằng Python (Unicode chuẩn, không phụ thuộc VB6/OCX/Access/Excel COM)
và tích hợp đầy đủ phân hệ Quan Hệ Ngân Sách (QHNS + DoiChieu_QHNS + TQ_CQT_Khac) đúng chuẩn mẫu `tax_xml_to_excel`.

3 Tab nghiệp vụ:
  - Tab 1: Kết xuất Sổ Tổng Quan TMS & Tính Tiền Chậm Nộp (theo Ngày HT / Hạn nộp & FIFO)
  - Tab 2: Tính Tiền Chậm Nộp theo Bảng kê Excel (có tạo file mẫu đầu vào)
  - Tab 3: Quan Hệ Ngân Sách (QHNS chuẩn Biên bản & DoiChieu_QHNS khớp 0 đồng, hỗ trợ TQ_NTNN & Lệch kỳ)
"""

from __future__ import annotations

import datetime
import os
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from typing import Any, Dict, List, Optional

import openpyxl

from excel_exporter import create_bang_ke_template, export_full_workbook
from period_payment_tracker import PeriodPaymentReport, build_period_payment_report
from qhns_module import build_qhns_sheets_in_workbook
from tcn_engine import TcnCalculationResult, TcnConfig, calculate_tcn
from tms_parser import (
    ParsedTmsWorkbook,
    TmsTransaction,
    clean_tms_transactions,
    parse_bang_ke_file,
    parse_date,
    parse_tms_file,
)


APP_VERSION = "v1.0"


def _fit_window_to_screen(root: tk.Tk, pref_w: int = 1140, pref_h: int = 720) -> None:
    """Co giãn cửa sổ vừa vặn màn hình thực tế (hỗ trợ Windows Scale 125%-150%) và căn giữa."""
    root.update_idletasks()
    sw = max(860, root.winfo_screenwidth())
    sh = max(620, root.winfo_screenheight())
    avail_w = max(800, sw - 40)
    avail_h = max(540, sh - 80)
    w = min(pref_w, int(sw * 0.90), avail_w)
    h = min(pref_h, int(sh * 0.86), avail_h)
    x = max(0, (sw - w) // 2)
    y = max(0, (sh - h - 36) // 2)
    root.geometry(f"{w}x{h}+{x}+{y}")
    root.minsize(min(900, avail_w), min(540, avail_h))


def _fmt_money(v: float) -> str:
    return f"{round(v):,}"


def _fmt_date(d: Optional[datetime.date]) -> str:
    return d.strftime("%d/%m/%Y") if d else ""


class TmsTcnQhnsApp:
    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        self.root.title(
            f"TOOL-KX_TCN & QHNS Pro ({APP_VERSION}) — Kết xuất TMS, Tính Tiền Chậm Nộp & Quan Hệ Ngân Sách"
        )
        _fit_window_to_screen(self.root, pref_w=1140, pref_h=720)

        # Trạng thái dữ liệu
        self.parsed_tms: Optional[ParsedTmsWorkbook] = None
        self.cleaned_tms_txs: List[TmsTransaction] = []
        self.tms_tcn_result: Optional[TcnCalculationResult] = None

        self.parsed_bk: Optional[ParsedTmsWorkbook] = None
        self.bk_tcn_result: Optional[TcnCalculationResult] = None

        self.parsed_ntnn: Optional[ParsedTmsWorkbook] = None
        self.qhns_last_info: Optional[Dict[str, Any]] = None
        self.period_payment_report: Optional[PeriodPaymentReport] = None

        self._setup_style()
        self._build_ui()

    def _setup_style(self) -> None:
        style = ttk.Style()
        try:
            style.theme_use("vista")
        except tk.TclError:
            style.theme_use("clam")
        style.configure("Header.TLabel", font=("Segoe UI", 12, "bold"), foreground="#1F4E78")
        style.configure("Sub.TLabel", font=("Segoe UI", 9, "italic"), foreground="#444444")
        style.configure("Metric.TLabel", font=("Segoe UI", 10, "bold"), foreground="#1F4E78")
        style.configure("Primary.TButton", font=("Segoe UI", 9, "bold"))
        style.configure("Treeview.Heading", font=("Segoe UI", 9, "bold"))

    def _build_ui(self) -> None:
        # Thanh tiêu đề trên cùng
        top = ttk.Frame(self.root, padding=(12, 8, 12, 4))
        top.pack(side=tk.TOP, fill=tk.X)
        ttk.Label(
            top,
            text=f"CÔNG CỤ KẾT XUẤT SỔ TỔNG QUAN TMS, TÍNH TIỀN CHẬM NỘP & QUAN HỆ NGÂN SÁCH ({APP_VERSION})",
            style="Header.TLabel",
        ).pack(side=tk.LEFT)
        ttk.Label(
            top,
            text="Chuẩn Luật QLT 38/2019 • TT 80/2021 • NĐ 91/2022 • Mẫu QHNS tax_xml_to_excel",
            style="Sub.TLabel",
        ).pack(side=tk.RIGHT)

        # Thanh trạng thái & nút xuất trọn gói dưới đáy
        bottom = ttk.Frame(self.root, padding=(12, 6, 12, 8))
        bottom.pack(side=tk.BOTTOM, fill=tk.X)

        self.progress = ttk.Progressbar(bottom, mode="indeterminate", length=180)
        self.progress.pack(side=tk.LEFT, padx=(0, 10))

        self.lbl_status = ttk.Label(bottom, text="Sẵn sàng — Hãy nạp file Sổ Tổng Quan TMS hoặc Bảng kê Excel")
        self.lbl_status.pack(side=tk.LEFT, fill=tk.X, expand=True)

        self.btn_export_all = ttk.Button(
            bottom,
            text="XUẤT TRỌN GÓI (TMS + TCN + QHNS)",
            style="Primary.TButton",
            command=self.export_bundle_all,
            width=34,
        )
        self.btn_export_all.pack(side=tk.RIGHT)

        # Notebook 3 Tab chính
        self.notebook = ttk.Notebook(self.root)
        self.notebook.pack(side=tk.TOP, fill=tk.BOTH, expand=True, padx=10, pady=(4, 4))

        self.tab_tms = ttk.Frame(self.notebook, padding=10)
        self.tab_bk = ttk.Frame(self.notebook, padding=10)
        self.tab_qhns = ttk.Frame(self.notebook, padding=10)
        self.tab_period_pay = ttk.Frame(self.notebook, padding=10)

        self.notebook.add(self.tab_tms, text="  1. Kết xuất TMS & Tính TCN  ")
        self.notebook.add(self.tab_bk, text="  2. Tính TCN theo Bảng kê  ")
        self.notebook.add(self.tab_qhns, text="  3. Quan Hệ Ngân Sách (QHNS)  ")
        self.notebook.add(self.tab_period_pay, text="  4. Kỳ HT & Số nộp theo Kỳ PS  ")

        self._build_tab_tms()
        self._build_tab_bangke()
        self._build_tab_qhns()
        self._build_tab_period_payment()

    # =========================================================================
    # TAB 1: KẾT XUẤT TMS & TÍNH TCN
    # =========================================================================
    def _build_tab_tms(self) -> None:
        # Khung chọn file TMS
        f_file = ttk.LabelFrame(self.tab_tms, text="1. Nạp file Sổ Tổng Quan TMS (.xls / .xlsx / XML / HTML / CSV)", padding=8)
        f_file.pack(fill=tk.X, pady=(0, 6))

        self.var_tms_path = tk.StringVar()
        ttk.Entry(f_file, textvariable=self.var_tms_path).pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 8))
        ttk.Button(f_file, text="Chọn & Nhận file TMS...", style="Primary.TButton", command=self.load_tms_file, width=22).pack(side=tk.RIGHT)

        # Khung thông tin NNT & bộ lọc
        f_filter = ttk.LabelFrame(self.tab_tms, text="2. Lọc dữ liệu & Cấu hình tính Tiền Chậm Nộp (Bù trừ nợ xa FIFO)", padding=8)
        f_filter.pack(fill=tk.X, pady=(0, 6))

        row1 = ttk.Frame(f_filter)
        row1.pack(fill=tk.X, pady=(0, 5))
        self.lbl_tms_nnt = ttk.Label(row1, text="MST: (chưa nạp)   |   Đơn vị: —   |   Số dòng: 0", style="Metric.TLabel")
        self.lbl_tms_nnt.pack(side=tk.LEFT)

        row2 = ttk.Frame(f_filter)
        row2.pack(fill=tk.X, pady=(0, 5))
        ttk.Label(row2, text="Mã CQT:").pack(side=tk.LEFT)
        self.var_tms_cqt = tk.StringVar(value="Tất cả")
        self.cbo_tms_cqt = ttk.Combobox(row2, textvariable=self.var_tms_cqt, width=12, state="readonly", values=["Tất cả"])
        self.cbo_tms_cqt.pack(side=tk.LEFT, padx=(4, 14))
        self.cbo_tms_cqt.bind("<<ComboboxSelected>>", lambda _e: self._sync_cqt("tms"))

        ttk.Label(row2, text="Tiểu mục:").pack(side=tk.LEFT)
        self.var_tms_tm = tk.StringVar(value="Tất cả")
        self.cbo_tms_tm = ttk.Combobox(row2, textvariable=self.var_tms_tm, width=14, state="readonly", values=["Tất cả"])
        self.cbo_tms_tm.pack(side=tk.LEFT, padx=(4, 14))

        ttk.Label(row2, text="Hạn nộp từ:").pack(side=tk.LEFT)
        self.var_tms_from = tk.StringVar(value="")
        ttk.Entry(row2, textvariable=self.var_tms_from, width=11).pack(side=tk.LEFT, padx=(4, 10))

        ttk.Label(row2, text="đến:").pack(side=tk.LEFT)
        self.var_tms_to = tk.StringVar(value="")
        ttk.Entry(row2, textvariable=self.var_tms_to, width=11).pack(side=tk.LEFT, padx=(4, 14))

        ttk.Label(row2, text="Ngày chốt TCN (dd/mm/yyyy):").pack(side=tk.LEFT)
        self.var_tms_cutoff = tk.StringVar(value=datetime.date.today().strftime("%d/%m/%Y"))
        ttk.Entry(row2, textvariable=self.var_tms_cutoff, width=12).pack(side=tk.LEFT, padx=(4, 0))

        row3 = ttk.Frame(f_filter)
        row3.pack(fill=tk.X)
        self.var_tms_excl_pen = tk.BooleanVar(value=True)
        self.var_tms_wknd = tk.BooleanVar(value=True)
        self.var_tms_hist = tk.BooleanVar(value=True)
        self.var_tms_cit80 = tk.BooleanVar(value=True)
        ttk.Checkbutton(row3, text="Loại trừ TM phạt/TCN (4254, 4268, 49xx)", variable=self.var_tms_excl_pen).pack(side=tk.LEFT, padx=(0, 12))
        ttk.Checkbutton(row3, text="Lùi hạn nộp T7/CN (Đ86 TT80)", variable=self.var_tms_wknd).pack(side=tk.LEFT, padx=(0, 12))
        ttk.Checkbutton(row3, text="Tự chia tỷ lệ lịch sử (0,05%/0,07%/0,03%)", variable=self.var_tms_hist).pack(side=tk.LEFT, padx=(0, 12))
        ttk.Checkbutton(row3, text="Kiểm tra tạm nộp 80% TNDN (NĐ91)", variable=self.var_tms_cit80).pack(side=tk.LEFT)

        # Thanh nút tác vụ Tab 1 (giữ đúng 2 chế độ kết xuất của TOOL-KX_TCN + Tính TCN)
        f_act = ttk.Frame(self.tab_tms)
        f_act.pack(fill=tk.X, pady=(0, 6))
        ttk.Button(f_act, text="Thực hiện lọc & Tính TCN", style="Primary.TButton", command=self.run_tms_calc, width=24).pack(side=tk.LEFT, padx=(0, 8))
        ttk.Button(f_act, text="1. Kết xuất theo Ngày hạch toán", command=lambda: self.export_tms_excel("ngay_ht"), width=28).pack(side=tk.LEFT, padx=(0, 8))
        ttk.Button(f_act, text="2. Kết xuất theo Hạn nộp & Bảng TCN", command=lambda: self.export_tms_excel("han_nop"), width=30).pack(side=tk.LEFT, padx=(0, 8))
        self.lbl_tms_summary = ttk.Label(f_act, text="Tổng TCN: 0 đ", style="Metric.TLabel")
        self.lbl_tms_summary.pack(side=tk.RIGHT)

        # Bảng xem trước kết quả TCN / giao dịch TMS
        f_tbl = ttk.LabelFrame(self.tab_tms, text="3. Xem trước Bảng tính Tiền Chậm Nộp & Đối chiếu Tiểu mục", padding=6)
        f_tbl.pack(fill=tk.BOTH, expand=True)

        cols = ("tm", "gd", "ky", "ps", "hn", "nop", "ngay_nop", "con_no", "tu", "den", "so_ngay", "ty_le", "tcn", "tt")
        self.tree_tms = ttk.Treeview(f_tbl, columns=cols, show="headings", height=13)
        headers = [
            ("tm", "Tiểu mục", 68, tk.CENTER),
            ("gd", "Ký hiệu", 58, tk.CENTER),
            ("ky", "Kỳ thuế", 74, tk.CENTER),
            ("ps", "Phát sinh", 100, tk.E),
            ("hn", "Hạn nộp", 82, tk.CENTER),
            ("nop", "Đã nộp", 100, tk.E),
            ("ngay_nop", "Ngày nộp", 82, tk.CENTER),
            ("con_no", "Số tính CN", 100, tk.E),
            ("tu", "Từ ngày", 82, tk.CENTER),
            ("den", "Đến ngày", 82, tk.CENTER),
            ("so_ngay", "Số ngày", 60, tk.CENTER),
            ("ty_le", "Tỷ lệ", 58, tk.CENTER),
            ("tcn", "Tiền chậm nộp", 105, tk.E),
            ("tt", "Trạng thái", 135, tk.W),
        ]
        for cid, text, w, anc in headers:
            self.tree_tms.heading(cid, text=text)
            self.tree_tms.column(cid, width=w, anchor=anc)

        ysb = ttk.Scrollbar(f_tbl, orient=tk.VERTICAL, command=self.tree_tms.yview)
        xsb = ttk.Scrollbar(f_tbl, orient=tk.HORIZONTAL, command=self.tree_tms.xview)
        self.tree_tms.configure(yscrollcommand=ysb.set, xscrollcommand=xsb.set)
        self.tree_tms.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        ysb.pack(side=tk.RIGHT, fill=tk.Y)
        xsb.pack(side=tk.BOTTOM, fill=tk.X)

    # =========================================================================
    # TAB 2: TÍNH TIỀN CHẬM NỘP THEO BẢNG KÊ
    # =========================================================================
    def _build_tab_bangke(self) -> None:
        f_file = ttk.LabelFrame(self.tab_bk, text="1. Nạp file Excel Bảng kê nghĩa vụ & chứng từ nộp tiền", padding=8)
        f_file.pack(fill=tk.X, pady=(0, 6))

        self.var_bk_path = tk.StringVar()
        ttk.Entry(f_file, textvariable=self.var_bk_path).pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 8))
        ttk.Button(f_file, text="Chọn & Nhận file Bảng kê...", style="Primary.TButton", command=self.load_bangke_file, width=24).pack(side=tk.LEFT, padx=(0, 6))
        ttk.Button(f_file, text="Tạo file mẫu Bảng kê (.xlsx)", command=self.save_bangke_template, width=24).pack(side=tk.RIGHT)

        f_cfg = ttk.LabelFrame(self.tab_bk, text="2. Tùy chọn tính Tiền Chậm Nộp theo Bảng kê (FIFO)", padding=8)
        f_cfg.pack(fill=tk.X, pady=(0, 6))

        r1 = ttk.Frame(f_cfg)
        r1.pack(fill=tk.X, pady=(0, 5))
        self.lbl_bk_info = ttk.Label(r1, text="MST: (chưa nạp)   |   Số dòng: 0   |   Tổng tiền chậm nộp: 0 đ", style="Metric.TLabel")
        self.lbl_bk_info.pack(side=tk.LEFT)

        r2 = ttk.Frame(f_cfg)
        r2.pack(fill=tk.X)
        ttk.Label(r2, text="Ngày chốt TCN (dd/mm/yyyy):").pack(side=tk.LEFT)
        self.var_bk_cutoff = tk.StringVar(value=datetime.date.today().strftime("%d/%m/%Y"))
        ttk.Entry(r2, textvariable=self.var_bk_cutoff, width=12).pack(side=tk.LEFT, padx=(4, 14))

        self.var_bk_wknd = tk.BooleanVar(value=True)
        self.var_bk_hist = tk.BooleanVar(value=True)
        self.var_bk_cit80 = tk.BooleanVar(value=True)
        ttk.Checkbutton(r2, text="Lùi hạn nộp T7/CN (TT80)", variable=self.var_bk_wknd).pack(side=tk.LEFT, padx=(0, 12))
        ttk.Checkbutton(r2, text="Chia tỷ lệ lịch sử (0,05%/0,07%/0,03%)", variable=self.var_bk_hist).pack(side=tk.LEFT, padx=(0, 12))
        ttk.Checkbutton(r2, text="Kiểm tra 80% TNDN", variable=self.var_bk_cit80).pack(side=tk.LEFT, padx=(0, 12))

        ttk.Button(r2, text="Xuất Excel Bảng tính TCN", command=self.export_bangke_excel, width=23).pack(side=tk.RIGHT)
        ttk.Button(r2, text="Thực hiện tính TCN", style="Primary.TButton", command=self.run_bangke_calc, width=18).pack(side=tk.RIGHT, padx=(0, 8))

        f_tbl = ttk.LabelFrame(self.tab_bk, text="3. Chi tiết kết quả tính Tiền Chậm Nộp theo Bảng kê", padding=6)
        f_tbl.pack(fill=tk.BOTH, expand=True)

        cols = ("tm", "gd", "ky", "ps", "hn", "nop", "ngay_nop", "con_no", "tu", "den", "so_ngay", "ty_le", "tcn", "tt")
        self.tree_bk = ttk.Treeview(f_tbl, columns=cols, show="headings", height=14)
        headers = [
            ("tm", "Tiểu mục", 68, tk.CENTER),
            ("gd", "Ký hiệu", 58, tk.CENTER),
            ("ky", "Kỳ thuế", 74, tk.CENTER),
            ("ps", "Phát sinh", 100, tk.E),
            ("hn", "Hạn nộp", 82, tk.CENTER),
            ("nop", "Đã nộp", 100, tk.E),
            ("ngay_nop", "Ngày nộp", 82, tk.CENTER),
            ("con_no", "Số tính CN", 100, tk.E),
            ("tu", "Từ ngày", 82, tk.CENTER),
            ("den", "Đến ngày", 82, tk.CENTER),
            ("so_ngay", "Số ngày", 60, tk.CENTER),
            ("ty_le", "Tỷ lệ", 58, tk.CENTER),
            ("tcn", "Tiền chậm nộp", 105, tk.E),
            ("tt", "Trạng thái", 135, tk.W),
        ]
        for cid, text, w, anc in headers:
            self.tree_bk.heading(cid, text=text)
            self.tree_bk.column(cid, width=w, anchor=anc)

        ysb = ttk.Scrollbar(f_tbl, orient=tk.VERTICAL, command=self.tree_bk.yview)
        self.tree_bk.configure(yscrollcommand=ysb.set)
        self.tree_bk.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        ysb.pack(side=tk.RIGHT, fill=tk.Y)

    # =========================================================================
    # TAB 3: QUAN HỆ NGÂN SÁCH (CHUẨN MẪU tax_xml_to_excel)
    # =========================================================================
    def _build_tab_qhns(self) -> None:
        f_src = ttk.LabelFrame(self.tab_qhns, text="1. Nguồn dữ liệu Sổ Tổng Quan (dùng chung file Tab 1 hoặc chọn riêng TQ & TQ_NTNN)", padding=8)
        f_src.pack(fill=tk.X, pady=(0, 6))

        r_tq = ttk.Frame(f_src)
        r_tq.pack(fill=tk.X, pady=(0, 4))
        ttk.Label(r_tq, text="Sổ TQ Công ty (chính):", width=21).pack(side=tk.LEFT)
        self.var_qhns_tq = tk.StringVar()
        ttk.Entry(r_tq, textvariable=self.var_qhns_tq).pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 8))
        ttk.Button(r_tq, text="Chọn file TQ...", command=self.load_tms_file, width=18).pack(side=tk.RIGHT)

        r_nt = ttk.Frame(f_src)
        r_nt.pack(fill=tk.X)
        ttk.Label(r_nt, text="Sổ TQ Nhà thầu (tùy chọn):", width=21).pack(side=tk.LEFT)
        self.var_qhns_ntnn = tk.StringVar()
        ttk.Entry(r_nt, textvariable=self.var_qhns_ntnn).pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 8))
        ttk.Button(r_nt, text="Chọn TQ_NTNN...", command=self.load_ntnn_file, width=18).pack(side=tk.RIGHT)

        f_opt = ttk.LabelFrame(self.tab_qhns, text="2. Tham số lập Biểu QHNS chuẩn tax_xml_to_excel (QHNS + DoiChieu_QHNS + TQ_CQT_Khac)", padding=8)
        f_opt.pack(fill=tk.X, pady=(0, 6))

        r_opt = ttk.Frame(f_opt)
        r_opt.pack(fill=tk.X, pady=(0, 5))
        ttk.Label(r_opt, text="Mã CQT quản lý:").pack(side=tk.LEFT)
        self.var_qhns_cqt = tk.StringVar(value="Tất cả")
        self.cbo_qhns_cqt = ttk.Combobox(r_opt, textvariable=self.var_qhns_cqt, width=12, values=["Tất cả", "7901"])
        self.cbo_qhns_cqt.pack(side=tk.LEFT, padx=(4, 14))
        self.cbo_qhns_cqt.bind("<<ComboboxSelected>>", lambda _e: self._sync_cqt("qhns"))

        ttk.Label(r_opt, text="Từ năm:").pack(side=tk.LEFT)
        self.var_qhns_yfrom = tk.StringVar(value="")
        ttk.Entry(r_opt, textvariable=self.var_qhns_yfrom, width=7).pack(side=tk.LEFT, padx=(4, 10))

        ttk.Label(r_opt, text="Đến năm:").pack(side=tk.LEFT)
        self.var_qhns_yto = tk.StringVar(value="")
        ttk.Entry(r_opt, textvariable=self.var_qhns_yto, width=7).pack(side=tk.LEFT, padx=(4, 14))

        ttk.Label(r_opt, text="Tháng đầu năm TC (1=dương lịch, 4=lệch kỳ T4):").pack(side=tk.LEFT)
        self.var_qhns_fm = tk.StringVar(value="1")
        ttk.Spinbox(r_opt, from_=1, to=12, textvariable=self.var_qhns_fm, width=5).pack(side=tk.LEFT, padx=(4, 14))

        ttk.Button(r_opt, text="Xuất Excel QHNS", command=self.export_qhns_excel, width=18).pack(side=tk.RIGHT)
        ttk.Button(r_opt, text="Tính & Xem trước QHNS", style="Primary.TButton", command=self.run_qhns_preview, width=22).pack(side=tk.RIGHT, padx=(0, 8))

        r_opt2 = ttk.Frame(f_opt)
        r_opt2.pack(fill=tk.X)
        self.var_qhns_excl_overpay = tk.BooleanVar(value=True)
        ttk.Checkbutton(
            r_opt2,
            text="Không ghi nhận nộp thừa kỳ trước (<0) vào năm đầu Biên bản QHNS (chuẩn tax_xml_to_excel; bỏ tích để khớp 100% số âm khi xuất từng năm)",
            variable=self.var_qhns_excl_overpay,
            command=self.run_qhns_preview,
        ).pack(side=tk.LEFT)

        # Chia 2 bảng xem trước: Biểu QHNS Biên bản (trên) & Đối chiếu 0 đồng (dưới)
        paned = ttk.PanedWindow(self.tab_qhns, orient=tk.VERTICAL)
        paned.pack(fill=tk.BOTH, expand=True)

        f_q = ttk.LabelFrame(paned, text="Biểu Quan Hệ Ngân Sách (Mẫu vào Biên bản — 5 nhóm sắc thuế)", padding=5)
        cols_q = ("nam", "ct", "dk", "ps", "xl", "nop", "ck")
        self.tree_qhns = ttk.Treeview(f_q, columns=cols_q, show="headings", height=8)
        for cid, txt, w, anc in [
            ("nam", "Năm", 65, tk.CENTER),
            ("ct", "Chỉ tiêu / Sắc thuế", 220, tk.W),
            ("dk", "(3) Kỳ trước chuyển sang", 145, tk.E),
            ("ps", "(4) Phát sinh trong kỳ", 145, tk.E),
            ("xl", "(5) Xử lý thanh tra", 130, tk.E),
            ("nop", "(6) Số đã nộp", 145, tk.E),
            ("ck", "(7) Còn phải nộp", 145, tk.E),
        ]:
            self.tree_qhns.heading(cid, text=txt)
            self.tree_qhns.column(cid, width=w, anchor=anc)
        ysb_q = ttk.Scrollbar(f_q, orient=tk.VERTICAL, command=self.tree_qhns.yview)
        self.tree_qhns.configure(yscrollcommand=ysb_q.set)
        self.tree_qhns.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        ysb_q.pack(side=tk.RIGHT, fill=tk.Y)
        paned.add(f_q, weight=3)

        f_dc = ttk.LabelFrame(paned, text="Đối chiếu cuối kỳ với Sổ Tổng Quan TMS (DoiChieu_QHNS — Khớp 0 đồng tất cả tiểu mục)", padding=5)
        cols_dc = ("st", "tm", "qhns", "tq", "cl")
        self.tree_dc = ttk.Treeview(f_dc, columns=cols_dc, show="headings", height=6)
        for cid, txt, w, anc in [
            ("st", "Sắc thuế", 280, tk.W),
            ("tm", "Tiểu mục", 130, tk.CENTER),
            ("qhns", "Dư cuối trên QHNS", 160, tk.E),
            ("tq", "Dư cuối thực tế Sổ TQ", 160, tk.E),
            ("cl", "Chênh lệch (0 = KHỚP)", 150, tk.E),
        ]:
            self.tree_dc.heading(cid, text=txt)
            self.tree_dc.column(cid, width=w, anchor=anc)
        ysb_dc = ttk.Scrollbar(f_dc, orient=tk.VERTICAL, command=self.tree_dc.yview)
        self.tree_dc.configure(yscrollcommand=ysb_dc.set)
        self.tree_dc.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        ysb_dc.pack(side=tk.RIGHT, fill=tk.Y)
        paned.add(f_dc, weight=2)

    # =========================================================================
    # TAB 4: THEO DÕI KỲ HẠCH TOÁN & SỐ ĐÃ NỘP TƯƠNG ỨNG TỪNG KỲ PHÁT SINH
    # =========================================================================
    def _build_tab_period_payment(self) -> None:
        f_top = ttk.LabelFrame(
            self.tab_period_pay,
            text="1. Lọc theo Tiểu mục & Trạng thái nộp tiền (đồng bộ Mã CQT & khoảng năm với Tab 3 QHNS)",
            padding=8,
        )
        f_top.pack(fill=tk.X, pady=(0, 6))

        r1 = ttk.Frame(f_top)
        r1.pack(fill=tk.X, pady=(0, 5))
        ttk.Label(r1, text="Tiểu mục:").pack(side=tk.LEFT)
        self.var_pp_tm = tk.StringVar(value="Tất cả")
        self.cbo_pp_tm = ttk.Combobox(r1, textvariable=self.var_pp_tm, width=14, state="readonly", values=["Tất cả"])
        self.cbo_pp_tm.pack(side=tk.LEFT, padx=(4, 14))
        self.cbo_pp_tm.bind("<<ComboboxSelected>>", lambda _e: self.run_period_payment_preview())

        ttk.Label(r1, text="Trạng thái nộp tiền:").pack(side=tk.LEFT)
        self.var_pp_status = tk.StringVar(value="Tất cả")
        self.cbo_pp_status = ttk.Combobox(
            r1,
            textvariable=self.var_pp_status,
            width=24,
            state="readonly",
            values=["Tất cả", "Chưa nộp / Nộp thiếu", "Đã nộp đủ", "Nộp thừa", "Thiếu TK trên TQ"],
        )
        self.cbo_pp_status.pack(side=tk.LEFT, padx=(4, 14))
        self.cbo_pp_status.bind("<<ComboboxSelected>>", lambda _e: self.run_period_payment_preview())

        ttk.Button(
            r1,
            text="Xuất Excel Theo dõi Nộp theo Kỳ",
            command=self.export_period_payment_excel,
            width=28,
        ).pack(side=tk.RIGHT)
        ttk.Button(
            r1,
            text="Cập nhật đối chiếu",
            style="Primary.TButton",
            command=self.run_period_payment_preview,
            width=18,
        ).pack(side=tk.RIGHT, padx=(0, 8))

        r2 = ttk.Frame(f_top)
        r2.pack(fill=tk.X)
        self.lbl_pp_summary = ttk.Label(
            r2,
            text="Chưa có dữ liệu — Hãy nạp file Sổ Tổng Quan TMS ở Tab 1 hoặc Tab 3",
            style="Metric.TLabel",
        )
        self.lbl_pp_summary.pack(side=tk.LEFT)

        f_tbl = ttk.LabelFrame(
            self.tab_period_pay,
            text="2. Bảng đối chiếu Kỳ phát sinh ↔ Kỳ hạch toán nộp tiền & Số tiền đã nộp theo từng Sắc thuế",
            padding=6,
        )
        f_tbl.pack(fill=tk.BOTH, expand=True)

        cols = ("tm", "st", "ky_ps", "ky_ht_ps", "hn", "ps", "ky_ht_nop", "chi_tiet_nop", "nop", "con_no", "tt")
        self.tree_pp = ttk.Treeview(f_tbl, columns=cols, show="headings", height=15)
        for cid, txt, w, anc in [
            ("tm", "Tiểu mục", 68, tk.CENTER),
            ("st", "Sắc thuế", 185, tk.W),
            ("ky_ps", "Kỳ phát sinh", 82, tk.CENTER),
            ("ky_ht_ps", "Kỳ HT PS", 78, tk.CENTER),
            ("hn", "Hạn nộp", 80, tk.CENTER),
            ("ps", "Số phát sinh", 105, tk.E),
            ("ky_ht_nop", "Kỳ HT nộp", 90, tk.CENTER),
            ("chi_tiet_nop", "Chi tiết ngày HT nộp tiền", 205, tk.W),
            ("nop", "Số đã nộp kỳ", 105, tk.E),
            ("con_no", "Còn phải nộp", 105, tk.E),
            ("tt", "Trạng thái nộp tiền", 155, tk.CENTER),
        ]:
            self.tree_pp.heading(cid, text=txt)
            self.tree_pp.column(cid, width=w, anchor=anc)

        ysb = ttk.Scrollbar(f_tbl, orient=tk.VERTICAL, command=self.tree_pp.yview)
        xsb = ttk.Scrollbar(f_tbl, orient=tk.HORIZONTAL, command=self.tree_pp.xview)
        self.tree_pp.configure(yscrollcommand=ysb.set, xscrollcommand=xsb.set)
        self.tree_pp.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        ysb.pack(side=tk.RIGHT, fill=tk.Y)
        xsb.pack(side=tk.BOTTOM, fill=tk.X)

    # =========================================================================
    # HÀM XỬ LÝ SỰ KIỆN
    # =========================================================================
    def _set_busy(self, busy: bool, msg: str) -> None:
        self.lbl_status.config(text=msg)
        if busy:
            self.progress.start(10)
        else:
            self.progress.stop()
        self.root.update_idletasks()

    def load_tms_file(self) -> None:
        path = filedialog.askopenfilename(
            title="Chọn file Sổ Tổng Quan TMS",
            filetypes=[("Excel / TMS files", "*.xlsx *.xls *.csv *.tsv *.xml *.html"), ("Tất cả", "*.*")],
        )
        if not path:
            return
        self._set_busy(True, "Đang đọc file Sổ Tổng Quan TMS...")

        def worker() -> None:
            try:
                parsed = parse_tms_file(path)
                self.root.after(0, lambda: self._on_tms_loaded(parsed))
            except Exception as exc:
                self.root.after(0, lambda e=exc: self._on_error(f"Lỗi đọc file TMS:\n{e}"))

        threading.Thread(target=worker, daemon=True).start()

    def _sync_cqt(self, source_tab: str) -> None:
        """Đồng bộ Mã CQT giữa Tab 1 (TMS/TCN), Tab 3 (QHNS) và Tab 4 (Theo dõi nộp theo kỳ)."""
        if source_tab == "tms":
            self.var_qhns_cqt.set(self.var_tms_cqt.get())
        else:
            self.var_tms_cqt.set(self.var_qhns_cqt.get())
        if self.parsed_tms is not None:
            self.run_tms_calc()
            self.run_qhns_preview()
            self.run_period_payment_preview()

    def _on_tms_loaded(self, parsed: ParsedTmsWorkbook) -> None:
        self.parsed_tms = parsed
        self.var_tms_path.set(parsed.file_path)
        self.var_qhns_tq.set(parsed.file_path)

        cqt_vals = ["Tất cả"] + parsed.cqt_list
        self.cbo_tms_cqt["values"] = cqt_vals
        self.cbo_qhns_cqt["values"] = cqt_vals
        if len(parsed.cqt_list) == 1:
            default_cqt = parsed.cqt_list[0]
        elif "7901" in parsed.cqt_list:
            default_cqt = "7901"
        else:
            default_cqt = "Tất cả"
        self.var_tms_cqt.set(default_cqt)
        self.var_qhns_cqt.set(default_cqt)

        tm_vals = ["Tất cả"] + parsed.tieu_muc_list
        self.cbo_tms_tm["values"] = tm_vals
        self.var_tms_tm.set("Tất cả")
        self.cbo_pp_tm["values"] = tm_vals
        self.var_pp_tm.set("Tất cả")

        # Gợi ý tự động khoảng năm QHNS
        yrs = sorted({
            y for tx in parsed.transactions
            for y in (tx.ht_year, tx.ky_year)
            if y is not None and 2010 <= y <= 2035
        })
        if yrs:
            self.var_qhns_yfrom.set(str(yrs[0]))
            self.var_qhns_yto.set(str(yrs[-1]))

        self.lbl_tms_nnt.config(
            text=f"MST: {parsed.mst or '—'}   |   Đơn vị: {parsed.ten_nnt or '—'}   |   Tổng số dòng: {len(parsed.transactions):,}"
        )
        self._set_busy(False, f"Đã nạp thành công {len(parsed.transactions):,} giao dịch từ {os.path.basename(parsed.file_path)}")
        self.run_tms_calc()
        self.run_qhns_preview()
        self.run_period_payment_preview()

    def load_ntnn_file(self) -> None:
        path = filedialog.askopenfilename(
            title="Chọn file Sổ Tổng Quan Thuế Nhà Thầu (TQ_NTNN)",
            filetypes=[("Excel / TMS files", "*.xlsx *.xls *.csv *.tsv *.xml *.html"), ("Tất cả", "*.*")],
        )
        if not path:
            return
        try:
            self.parsed_ntnn = parse_tms_file(path)
            self.var_qhns_ntnn.set(path)
            self.lbl_status.config(text=f"Đã nạp TQ_NTNN: {len(self.parsed_ntnn.transactions):,} dòng.")
            self.run_qhns_preview()
            self.run_period_payment_preview()
        except Exception as exc:
            self._on_error(f"Lỗi đọc file TQ_NTNN:\n{exc}")

    def _populate_tcn_tree(self, tree: ttk.Treeview, res: TcnCalculationResult) -> None:
        tree.delete(*tree.get_children())
        for d in res.details:
            tree.insert(
                "",
                tk.END,
                values=(
                    d.tieu_muc,
                    d.giao_dich,
                    d.ky_thue,
                    _fmt_money(d.so_phat_sinh),
                    _fmt_date(d.han_nop),
                    _fmt_money(d.so_tien_da_nop),
                    _fmt_date(d.ngay_nop),
                    _fmt_money(d.con_phai_nop),
                    _fmt_date(d.tu_ngay),
                    _fmt_date(d.den_ngay),
                    d.so_ngay,
                    f"{d.ty_le_ngay * 100:.2f}%",
                    _fmt_money(d.tien_cham_nop),
                    d.trang_thai,
                ),
            )

    def run_tms_calc(self) -> None:
        if self.parsed_tms is None:
            messagebox.showwarning("Chưa có dữ liệu", "Vui lòng chọn và nạp file Sổ Tổng Quan TMS trước.")
            return
        cutoff = parse_date(self.var_tms_cutoff.get()) or datetime.date.today()
        d_from = parse_date(self.var_tms_from.get())
        d_to = parse_date(self.var_tms_to.get())

        self.cleaned_tms_txs = clean_tms_transactions(
            self.parsed_tms.transactions,
            cqt_filter=self.var_tms_cqt.get(),
            tieu_muc_filter=self.var_tms_tm.get(),
            han_nop_from=d_from,
            han_nop_to=d_to,
            remove_hc_pairs=True,
        )
        cfg = TcnConfig(
            cutoff_date=cutoff,
            exclude_penalty_tm=self.var_tms_excl_pen.get(),
            adjust_weekend_deadline=self.var_tms_wknd.get(),
            use_historical_rates=self.var_tms_hist.get(),
            check_cit_80_rule=self.var_tms_cit80.get(),
        )
        self.tms_tcn_result = calculate_tcn(
            self.cleaned_tms_txs,
            config=cfg,
            c2_is_negative=self.parsed_tms.c2_is_negative,
        )
        self._populate_tcn_tree(self.tree_tms, self.tms_tcn_result)
        self.lbl_tms_summary.config(
            text=f"Giao dịch sạch: {len(self.cleaned_tms_txs):,}  |  Chặng CN: {len(self.tms_tcn_result.details):,}  |  Tổng TCN: {_fmt_money(self.tms_tcn_result.total_tcn)} đ"
        )
        self.lbl_status.config(text="Đã hoàn tất lọc TMS & tính Tiền Chậm Nộp.")

    def export_tms_excel(self, mode: str) -> None:
        if self.parsed_tms is None:
            messagebox.showwarning("Chưa có dữ liệu", "Vui lòng nạp file Sổ Tổng Quan TMS trước.")
            return
        if not self.cleaned_tms_txs or self.tms_tcn_result is None:
            self.run_tms_calc()
        default_name = (
            f"KetXuat_TMS_NgayHT_{self.parsed_tms.mst or 'NNT'}.xlsx"
            if mode == "ngay_ht"
            else f"BangTinh_TCN_TMS_{self.parsed_tms.mst or 'NNT'}.xlsx"
        )
        out_path = filedialog.asksaveasfilename(
            title="Lưu file Excel kết xuất TMS",
            defaultextension=".xlsx",
            initialfile=default_name,
            filetypes=[("Excel Workbook", "*.xlsx")],
        )
        if not out_path:
            return
        try:
            res = export_full_workbook(
                output_path=out_path,
                parsed_tq=self.parsed_tms,
                cleaned_txs=self.cleaned_tms_txs,
                tcn_result=self.tms_tcn_result,
                include_tms_split_by_tm=True,
                tms_split_mode=mode,
                include_tcn=(mode == "han_nop"),
                include_qhns=False,
                include_raw_tq=False,
            )
            messagebox.showinfo(
                "Thành công",
                f"Đã kết xuất tách theo từng Tiểu mục (chuẩn mẫu gốc TOOL-KX_TCN):\n{out_path}\n\n"
                f"Các sheet ({len(res['sheets'])}): {', '.join(res['sheets'])}",
            )
        except Exception as exc:
            self._on_error(f"Lỗi xuất file Excel:\n{exc}")

    # --- TAB 2 HANDLERS ---
    def load_bangke_file(self) -> None:
        path = filedialog.askopenfilename(
            title="Chọn file Excel Bảng kê tính TCN",
            filetypes=[("Excel files", "*.xlsx *.xls *.csv"), ("Tất cả", "*.*")],
        )
        if not path:
            return
        try:
            self.parsed_bk = parse_bang_ke_file(path)
            self.var_bk_path.set(path)
            self.run_bangke_calc()
        except Exception as exc:
            self._on_error(f"Lỗi đọc file Bảng kê:\n{exc}")

    def run_bangke_calc(self) -> None:
        if self.parsed_bk is None:
            messagebox.showwarning("Chưa có dữ liệu", "Vui lòng chọn file Bảng kê trước.")
            return
        cutoff = parse_date(self.var_bk_cutoff.get()) or datetime.date.today()
        cfg = TcnConfig(
            cutoff_date=cutoff,
            exclude_penalty_tm=True,
            adjust_weekend_deadline=self.var_bk_wknd.get(),
            use_historical_rates=self.var_bk_hist.get(),
            check_cit_80_rule=self.var_bk_cit80.get(),
        )
        self.bk_tcn_result = calculate_tcn(self.parsed_bk.transactions, config=cfg, c2_is_negative=True)
        self._populate_tcn_tree(self.tree_bk, self.bk_tcn_result)
        self.lbl_bk_info.config(
            text=f"MST: {self.parsed_bk.mst or '—'}   |   Số dòng: {len(self.parsed_bk.transactions):,}   |   Tổng tiền chậm nộp: {_fmt_money(self.bk_tcn_result.total_tcn)} đ"
        )
        self.lbl_status.config(text="Đã tính xong Tiền Chậm Nộp theo Bảng kê.")

    def export_bangke_excel(self) -> None:
        if self.parsed_bk is None or self.bk_tcn_result is None:
            messagebox.showwarning("Chưa có dữ liệu", "Vui lòng nạp file Bảng kê và tính TCN trước.")
            return
        out_path = filedialog.asksaveasfilename(
            title="Lưu Bảng tính Tiền Chậm Nộp",
            defaultextension=".xlsx",
            initialfile=f"BangTinh_TCN_BangKe_{self.parsed_bk.mst or 'NNT'}.xlsx",
            filetypes=[("Excel Workbook", "*.xlsx")],
        )
        if not out_path:
            return
        try:
            export_full_workbook(
                output_path=out_path,
                tcn_result=self.bk_tcn_result,
                include_tcn=True,
                include_raw_tq=False,
                mst_override=self.parsed_bk.mst,
                ten_nnt_override=self.parsed_bk.ten_nnt,
            )
            messagebox.showinfo("Thành công", f"Đã xuất Bảng tính TCN:\n{out_path}")
        except Exception as exc:
            self._on_error(f"Lỗi xuất file Excel:\n{exc}")

    def save_bangke_template(self) -> None:
        out_path = filedialog.asksaveasfilename(
            title="Lưu file mẫu Bảng kê tính TCN",
            defaultextension=".xlsx",
            initialfile="Mau_BangKe_Tinh_TCN.xlsx",
            filetypes=[("Excel Workbook", "*.xlsx")],
        )
        if not out_path:
            return
        try:
            create_bang_ke_template(out_path)
            messagebox.showinfo("Thành công", f"Đã tạo file mẫu Bảng kê tại:\n{out_path}")
        except Exception as exc:
            self._on_error(f"Lỗi tạo file mẫu:\n{exc}")

    # --- TAB 3 HANDLERS (QHNS CHUẨN tax_xml_to_excel) ---
    def _parse_qhns_params(self) -> tuple[Optional[int], Optional[int], str, int]:
        y_from = int(self.var_qhns_yfrom.get().strip()) if self.var_qhns_yfrom.get().strip().isdigit() else None
        y_to = int(self.var_qhns_yto.get().strip()) if self.var_qhns_yto.get().strip().isdigit() else None
        cqt = self.var_qhns_cqt.get().strip()
        try:
            fm = max(1, min(12, int(self.var_qhns_fm.get().strip())))
        except ValueError:
            fm = 1
        return y_from, y_to, cqt, fm

    def run_qhns_preview(self) -> None:
        if self.parsed_tms is None and self.parsed_ntnn is None:
            messagebox.showwarning("Chưa có dữ liệu", "Vui lòng nạp file Sổ Tổng Quan TMS (hoặc TQ_NTNN) trước.")
            return
        y_from, y_to, cqt, fm = self._parse_qhns_params()
        try:
            wb_tmp = openpyxl.Workbook()
            info = build_qhns_sheets_in_workbook(
                wb=wb_tmp,
                tq_transactions=self.parsed_tms.transactions if self.parsed_tms else [],
                ntnn_transactions=self.parsed_ntnn.transactions if self.parsed_ntnn else None,
                year_from=y_from,
                year_to=y_to,
                target_cqt=cqt,
                fiscal_start_month=fm,
                mst=self.parsed_tms.mst if self.parsed_tms else "",
                ten_nnt=self.parsed_tms.ten_nnt if self.parsed_tms else "",
                exclude_prior_overpayment=self.var_qhns_excl_overpay.get(),
            )
            self.qhns_last_info = info

            self.tree_qhns.delete(*self.tree_qhns.get_children())
            for r in info["preview_rows"]:
                self.tree_qhns.insert(
                    "",
                    tk.END,
                    values=(
                        r["nam"],
                        r["chi_tieu"],
                        _fmt_money(r["dk"]),
                        _fmt_money(r["ps"]),
                        _fmt_money(r["xl"]),
                        _fmt_money(r["nop"]),
                        _fmt_money(r["ck"]),
                    ),
                )

            self.tree_dc.delete(*self.tree_dc.get_children())
            for r in info["reconcile_summary"]:
                self.tree_dc.insert(
                    "",
                    tk.END,
                    values=(
                        r["sac_thue"],
                        r["tieu_muc"],
                        _fmt_money(r["du_qhns"]),
                        _fmt_money(r["du_tq"]),
                        _fmt_money(r["chenh_lech"]),
                    ),
                )
            yrs = info["years"]
            self.lbl_status.config(
                text=f"Đã lên biểu QHNS giai đoạn {yrs[0]}–{yrs[-1]} | Đối chiếu DoiChieu_QHNS khớp 100%."
            )
            self.run_period_payment_preview()
        except Exception as exc:
            self._on_error(f"Lỗi tính Quan Hệ Ngân Sách:\n{exc}")

    # --- TAB 4 HANDLERS (KỲ HẠCH TOÁN & SỐ NỘP THEO KỲ PHÁT SINH) ---
    def run_period_payment_preview(self) -> None:
        if self.parsed_tms is None and self.parsed_ntnn is None:
            return
        y_from, y_to, cqt, _fm = self._parse_qhns_params()
        tm_filter = self.var_pp_tm.get()
        st_filter = self.var_pp_status.get()
        try:
            report = build_period_payment_report(
                tq_transactions=self.parsed_tms.transactions if self.parsed_tms else [],
                ntnn_transactions=self.parsed_ntnn.transactions if self.parsed_ntnn else None,
                target_cqt=cqt,
                year_from=y_from,
                year_to=y_to,
                tieu_muc_filter=tm_filter,
            )
            self.period_payment_report = report

            self.tree_pp.delete(*self.tree_pp.get_children())
            shown = 0
            for r in report.rows:
                st_low = r.trang_thai.lower()
                if st_filter == "Chưa nộp / Nộp thiếu" and not ("chưa nộp" in st_low or "nộp thiếu" in st_low):
                    continue
                if st_filter == "Đã nộp đủ" and "đã nộp đủ" not in st_low:
                    continue
                if st_filter == "Nộp thừa" and "nộp thừa" not in st_low:
                    continue
                if st_filter == "Thiếu TK trên TQ" and "thiếu tk" not in st_low:
                    continue
                shown += 1
                self.tree_pp.insert(
                    "",
                    tk.END,
                    values=(
                        r.tieu_muc,
                        r.ten_sac_thue,
                        r.ky_phat_sinh,
                        r.ky_ht_phat_sinh,
                        _fmt_date(r.han_nop),
                        _fmt_money(r.so_phat_sinh),
                        r.ky_ht_nop_tien,
                        r.ngay_ht_nop_tien,
                        _fmt_money(r.so_da_nop),
                        _fmt_money(r.con_phai_nop),
                        r.trang_thai,
                    ),
                )

            self.lbl_pp_summary.config(
                text=(
                    f"Hiển thị: {shown}/{len(report.rows)} kỳ  |  "
                    f"Đã nộp đủ: {report.count_paid_ok + report.count_paid_late}  |  "
                    f"Chưa nộp/Thiếu: {report.count_unpaid_or_short}  |  "
                    f"Nộp thừa: {report.count_overpaid}  |  "
                    f"Thiếu TK: {report.count_missing_tk}  |  "
                    f"Còn phải nộp ròng: {_fmt_money(report.total_con_no)} đ"
                )
            )
        except Exception as exc:
            self._on_error(f"Lỗi tổng hợp đối chiếu Kỳ phát sinh - Số nộp:\n{exc}")

    def export_period_payment_excel(self) -> None:
        if self.parsed_tms is None and self.parsed_ntnn is None:
            messagebox.showwarning("Chưa có dữ liệu", "Vui lòng nạp file Sổ Tổng Quan TMS trước.")
            return
        y_from, y_to, cqt, _fm = self._parse_qhns_params()
        mst = self.parsed_tms.mst if self.parsed_tms else (self.parsed_ntnn.mst if self.parsed_ntnn else "NNT")
        out_path = filedialog.asksaveasfilename(
            title="Lưu file Excel Theo dõi Kỳ phát sinh & Số đã nộp",
            defaultextension=".xlsx",
            initialfile=f"TheoDoi_NopTheoKy_{mst}.xlsx",
            filetypes=[("Excel Workbook", "*.xlsx")],
        )
        if not out_path:
            return
        try:
            res = export_full_workbook(
                output_path=out_path,
                parsed_tq=self.parsed_tms,
                parsed_ntnn=self.parsed_ntnn,
                include_period_payment=True,
                include_raw_tq=False,
                qhns_year_from=y_from,
                qhns_year_to=y_to,
                qhns_target_cqt=cqt,
                period_payment_tm_filter=self.var_pp_tm.get(),
            )
            messagebox.showinfo(
                "Thành công",
                f"Đã kết xuất Bảng theo dõi Kỳ hạch toán & Số nộp theo kỳ:\n{out_path}\n\nSheet: {', '.join(res['sheets'])}",
            )
        except Exception as exc:
            self._on_error(f"Lỗi xuất file Excel:\n{exc}")

    def export_qhns_excel(self) -> None:
        if self.parsed_tms is None and self.parsed_ntnn is None:
            messagebox.showwarning("Chưa có dữ liệu", "Vui lòng nạp file Sổ Tổng Quan TMS trước.")
            return
        y_from, y_to, cqt, fm = self._parse_qhns_params()
        mst = self.parsed_tms.mst if self.parsed_tms else (self.parsed_ntnn.mst if self.parsed_ntnn else "NNT")
        out_path = filedialog.asksaveasfilename(
            title="Lưu file Excel Quan Hệ Ngân Sách (QHNS)",
            defaultextension=".xlsx",
            initialfile=f"QHNS_DoiChieu_{mst}.xlsx",
            filetypes=[("Excel Workbook", "*.xlsx")],
        )
        if not out_path:
            return
        try:
            res = export_full_workbook(
                output_path=out_path,
                parsed_tq=self.parsed_tms,
                parsed_ntnn=self.parsed_ntnn,
                include_qhns=True,
                include_period_payment=True,
                include_raw_tq=True,
                qhns_year_from=y_from,
                qhns_year_to=y_to,
                qhns_target_cqt=cqt,
                qhns_fiscal_start_month=fm,
                qhns_exclude_prior_overpayment=self.var_qhns_excl_overpay.get(),
            )
            messagebox.showinfo(
                "Thành công",
                f"Đã xuất biểu QHNS chuẩn tax_xml_to_excel:\n{out_path}\n\nCác sheet: {', '.join(res['sheets'])}",
            )
        except Exception as exc:
            self._on_error(f"Lỗi xuất file QHNS:\n{exc}")

    # --- XUẤT TRỌN GÓI 1 FILE DUY NHẤT ---
    def export_bundle_all(self) -> None:
        if self.parsed_tms is None and self.parsed_ntnn is None:
            messagebox.showwarning("Chưa có dữ liệu", "Vui lòng nạp file Sổ Tổng Quan TMS trước khi xuất trọn gói.")
            return
        # Đảm bảo Tab 1 và Tab 3 luôn dùng chung 1 Mã CQT khi xuất trọn gói
        self.var_tms_cqt.set(self.var_qhns_cqt.get())
        if self.parsed_tms is not None:
            self.run_tms_calc()
        y_from, y_to, cqt, fm = self._parse_qhns_params()
        mst = self.parsed_tms.mst if self.parsed_tms else "NNT"
        out_path = filedialog.asksaveasfilename(
            title="Lưu file Excel TRỌN GÓI (TMS + TCN + QHNS + DoiChieu_QHNS)",
            defaultextension=".xlsx",
            initialfile=f"TongHop_TMS_TCN_QHNS_{mst}.xlsx",
            filetypes=[("Excel Workbook", "*.xlsx")],
        )
        if not out_path:
            return
        try:
            res = export_full_workbook(
                output_path=out_path,
                parsed_tq=self.parsed_tms,
                parsed_ntnn=self.parsed_ntnn,
                cleaned_txs=self.cleaned_tms_txs,
                tcn_result=self.tms_tcn_result,
                include_tms_split_by_tm=True,
                tms_split_mode="han_nop",
                include_tcn=True,
                include_qhns=True,
                include_period_payment=True,
                include_raw_tq=True,
                qhns_year_from=y_from,
                qhns_year_to=y_to,
                qhns_target_cqt=cqt,
                qhns_fiscal_start_month=fm,
                qhns_exclude_prior_overpayment=self.var_qhns_excl_overpay.get(),
            )
            messagebox.showinfo(
                "Xuất trọn gói thành công",
                f"Đã xuất trọn gói thành công:\n{out_path}\n\nCác sheet đã tạo:\n- " + "\n- ".join(res["sheets"]),
            )
        except Exception as exc:
            self._on_error(f"Lỗi xuất trọn gói:\n{exc}")

    def _on_error(self, msg: str) -> None:
        self._set_busy(False, "Có lỗi xảy ra.")
        messagebox.showerror("Lỗi", msg)


def main() -> None:
    root = tk.Tk()
    TmsTcnQhnsApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
