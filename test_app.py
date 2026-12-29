# -*- coding: utf-8 -*-
"""
test_app.py
-----------
Bộ kiểm thử tự động toàn diện cho TOOL-KX_TCN & QHNS Pro (dữ liệu giả lập ẩn danh 100%).
Kiểm chứng:
  1. Đọc đa định dạng TMS (.xlsx, HTML .xls), chuẩn hóa kỳ 2001..2012 -> 2020.
  2. Làm sạch giao dịch TMS (lọc BT/HB, cặp hủy HC, HT chậm).
  3. Động cơ tính TCN FIFO: trả đúng hạn, trả chậm nhiều đợt, bù trừ nộp thừa, chia chặng 0,05%/0,07%/0,03%,
     điều chỉnh hạn nộp cuối tuần TT80, loại trừ tiểu mục phạt 4254/4268, kiểm tra tạm nộp 80% TNDN.
  4. Tab 2 Bảng kê: tạo file mẫu & đọc tính TCN khép kín.
  5. Tab 3 QHNS chuẩn tax_xml_to_excel: mẫu 8 dòng/năm, không ghi nộp thừa đầu kỳ vào Biên bản,
     không cộng trùng C2+TK/QT kỳ trước, tách TQ_CQT_Khac + ngoại lệ TNCN PP (và quy tắc PP T12/2022),
     lệch kỳ tháng 4, tích hợp TQ_NTNN, đối chiếu DoiChieu_QHNS khớp 0 đồng tất cả tiểu mục.
  6. Xuất trọn gói Excel kiểm chứng công thức sống.
"""

from __future__ import annotations

import datetime
import os
import tempfile
import unittest

import openpyxl

from excel_exporter import create_bang_ke_template, export_full_workbook
from period_payment_tracker import build_period_payment_report
from qhns_module import build_qhns_sheets_in_workbook
from tcn_engine import TcnConfig, calculate_tcn, split_interest_segments
from tms_parser import (
    TmsTransaction,
    clean_tms_transactions,
    extract_ky_year,
    parse_bang_ke_file,
    parse_tms_file,
)


def _make_sample_tms_xlsx(path: str) -> None:
    """Tạo file Sổ Tổng Quan TMS giả lập chuẩn để test."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "TQ"
    ws["A1"] = "SỔ TỔNG QUAN NGHĨA VỤ NGƯỜI NỘP THUẾ"
    ws["A2"] = "MST: 0100000001 - Tên NNT: CÔNG TY TNHH MẪU GIẢ LẬP"
    headers = [
        "Cơ quan thuế",
        "Kỳ báo cáo",
        "Số hệ thống",
        "Ký hiệu giao dịch",
        "Tiểu mục",
        "Mô tả",
        "Số tiền",
        "Hạn nộp",
        "Ngày hạch toán",
        "Số chứng từ bù trừ",
    ]
    for ci, h in enumerate(headers, start=1):
        ws.cell(4, ci, h)

    rows = [
        # Kỳ trước 2022: GTGT có số dư nộp thừa (-10tr) -> không đưa vào Biên bản QHNS, nhưng phải khớp 0đ trên DoiChieu_QHNS
        ("7901", "2211", "S001", "TK", "1701", "Tờ khai GTGT T11/2022", 20_000_000, datetime.date(2022, 12, 20), datetime.date(2022, 12, 18), ""),
        ("7901", "2211", "S002", "C2", "1701", "Nộp thừa GTGT T11/2022", -30_000_000, datetime.date(2022, 12, 19), datetime.date(2022, 12, 19), ""),
        # Kỳ trước 2022: TNDN QT năm 2022 (50tr) hạch toán & nộp năm 2023 -> không được cộng trùng C2+QT ở đầu kỳ!
        ("7901", "22CN", "S003", "QT", "1052", "QT TNDN năm 2022", 50_000_000, datetime.date(2023, 3, 31), datetime.date(2023, 3, 30), ""),
        ("7901", "22CN", "S004", "C2", "1052", "Nộp QT TNDN năm 2022", -50_000_000, datetime.date(2023, 3, 30), datetime.date(2023, 3, 30), ""),
        # Cặp bù trừ nội bộ BT (phải tự triệt tiêu / bỏ qua)
        ("7901", "2301", "BT01", "BT", "1701", "Bù trừ nội bộ (-)", -5_000_000, datetime.date(2023, 2, 20), datetime.date(2023, 2, 20), ""),
        ("7901", "2301", "BT02", "BT", "1701", "Bù trừ nội bộ (+)", 5_000_000, datetime.date(2023, 2, 20), datetime.date(2023, 2, 20), ""),
        # Năm 2023: GTGT 1701 phát sinh 100tr, nộp chậm 10 ngày (hạn 20/02/2023, nộp 02/03/2023)
        ("7901", "2301", "S010", "TK", "1701", "Tờ khai GTGT T01/2023", 100_000_000, datetime.date(2023, 2, 20), datetime.date(2023, 2, 25), ""),
        ("7901", "2301", "S011", "C2", "1701", "GNT GTGT T01/2023", -100_000_000, datetime.date(2023, 3, 2), datetime.date(2023, 3, 2), ""),
        # Năm 2023: TNDN 1052 QTT 200tr, tạm nộp chỉ 100tr (<80% = 160tr) -> phải cảnh báo 80%
        ("7901", "23CN", "S020", "TQ", "1052", "QT TNDN năm 2023", 200_000_000, datetime.date(2024, 4, 1), datetime.date(2024, 3, 29), ""),
        ("7901", "23CN", "S021", "C2", "1052", "Tạm nộp TNDN 2023", -100_000_000, datetime.date(2023, 10, 25), datetime.date(2023, 10, 25), ""),
        ("7901", "23CN", "S022", "C2", "1052", "Nộp phần còn lại TNDN 2023", -100_000_000, datetime.date(2024, 3, 29), datetime.date(2024, 3, 29), ""),
        # Năm 2023: TNCN 1001 chính tại 7901 + phân bổ PP tại CQT khác 0101
        ("7901", "2301", "S030", "TK", "1001", "TNCN T01/2023", 40_000_000, datetime.date(2023, 2, 20), datetime.date(2023, 2, 18), ""),
        ("7901", "2301", "S031", "C2", "1001", "Nộp TNCN T01/2023", -40_000_000, datetime.date(2023, 2, 18), datetime.date(2023, 2, 18), ""),
        ("0101", "2301", "S032", "PP", "1001", "TNCN phân bổ sang CQT 0101", 12_000_000, datetime.date(2023, 2, 20), datetime.date(2023, 2, 18), ""),
        ("0101", "2301", "S033", "C2", "1001", "Nộp TNCN tại CQT 0101", -12_000_000, datetime.date(2023, 2, 18), datetime.date(2023, 2, 18), ""),
        # Năm 2023: Lệ phí môn bài 2862
        ("7901", "23CN", "S040", "TK", "2862", "LPMB bậc 1 năm 2023", 3_000_000, datetime.date(2023, 1, 30), datetime.date(2023, 1, 15), ""),
        ("7901", "23CN", "S041", "C2", "2862", "Nộp LPMB năm 2023", -3_000_000, datetime.date(2023, 1, 20), datetime.date(2023, 1, 20), ""),
        # Tiểu mục khác: Phạt 4254 và TCN 4931 (phải xuất hiện trên DoiChieu_QHNS, nhưng KHÔNG bị tính TCN chồng)
        ("7901", "23CN", "S050", "QD", "4254", "Phạt VPHC thuế", 5_000_000, datetime.date(2023, 6, 10), datetime.date(2023, 6, 1), ""),
        ("7901", "23CN", "S051", "C2", "4254", "Nộp phạt VPHC", -5_000_000, datetime.date(2023, 6, 20), datetime.date(2023, 6, 20), ""),
        ("7901", "23CN", "S060", "TK", "4931", "TCN GTGT do TMS tính", 270_000, datetime.date(2023, 3, 2), datetime.date(2023, 3, 2), ""),
        # Năm 2024: GTGT 1701 còn nợ đến cuối năm
        ("7901", "2401", "S070", "TK", "1701", "Tờ khai GTGT T01/2024", 80_000_000, datetime.date(2024, 2, 20), datetime.date(2024, 2, 19), ""),
        ("7901", "2401", "S071", "C2", "1701", "Nộp 1 phần GTGT T01/2024", -50_000_000, datetime.date(2024, 3, 1), datetime.date(2024, 3, 1), ""),
    ]

    for idx, rdata in enumerate(rows, start=5):
        for ci, val in enumerate(rdata, start=1):
            ws.cell(idx, ci, val)
    wb.save(path)


def _make_sample_ntnn_xlsx(path: str) -> None:
    """Tạo file Sổ Tổng Quan Nhà thầu (TQ_NTNN) giả lập."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "TQ_NTNN"
    headers = ["Cơ quan thuế", "Kỳ báo cáo", "Số hệ thống", "Ký hiệu giao dịch", "Tiểu mục", "Mô tả", "Số tiền", "Hạn nộp", "Ngày hạch toán"]
    for ci, h in enumerate(headers, start=1):
        ws.cell(1, ci, h)
    rows = [
        ("7901", "2306", "N01", "TK", "1701", "Thuế GTGT NTNN T06/2023", 15_000_000, datetime.date(2023, 7, 20), datetime.date(2023, 7, 15)),
        ("7901", "2306", "N02", "C2", "1701", "Nộp GTGT NTNN T06/2023", -15_000_000, datetime.date(2023, 7, 18), datetime.date(2023, 7, 18)),
        ("7901", "2306", "N03", "TK", "1052", "Thuế TNDN NTNN T06/2023", 25_000_000, datetime.date(2023, 7, 20), datetime.date(2023, 7, 15)),
        ("7901", "2306", "N04", "C2", "1052", "Nộp TNDN NTNN T06/2023", -20_000_000, datetime.date(2023, 7, 18), datetime.date(2023, 7, 18)),
    ]
    for idx, rdata in enumerate(rows, start=2):
        for ci, val in enumerate(rdata, start=1):
            ws.cell(idx, ci, val)
    wb.save(path)


class TestTmsTcnQhnsPro(unittest.TestCase):
    def test_extract_ky_year_2001_2012(self) -> None:
        self.assertEqual(extract_ky_year("2001"), 2020)
        self.assertEqual(extract_ky_year("2012"), 2020)
        self.assertEqual(extract_ky_year("19CN"), 2019)
        self.assertEqual(extract_ky_year("24Q1"), 2024)
        self.assertEqual(extract_ky_year("05/2023"), 2023)

    def test_historical_interest_segments(self) -> None:
        # Từ 01/09/2014 đến 10/07/2016: trải qua 4 chặng (90d 0.05%, còn lại 2014 0.07%, 2015..30/6/2016 0.05%, từ 1/7/2016 0.03%)
        segs = split_interest_segments(datetime.date(2014, 9, 1), datetime.date(2016, 7, 10), use_historical_rates=True)
        self.assertEqual(len(segs), 4)
        self.assertEqual(segs[0][2], 90)
        self.assertAlmostEqual(segs[0][3], 0.0005)
        self.assertAlmostEqual(segs[1][3], 0.0007)
        self.assertAlmostEqual(segs[2][3], 0.0005)
        self.assertEqual(segs[3][2], 10)
        self.assertAlmostEqual(segs[3][3], 0.0003)

    def test_fifo_tcn_overpayment_and_weekend_adjustment(self) -> None:
        # Hạn nộp 20/04/2024 là Thứ 7 -> TT80 lùi sang Thứ 2 (22/04/2024) -> bắt đầu tính CN từ 23/04/2024
        txs = [
            # Nộp thừa 20tr trước đó
            TmsTransaction(1, tieu_muc="1701", giao_dich="C2", ky_thue="2402", so_tien=-20_000_000, han_nop=datetime.date(2024, 3, 15), ngay_ht=datetime.date(2024, 3, 15)),
            # Phát sinh 100tr hạn 20/04/2024 (T7 -> T2 22/04/2024)
            TmsTransaction(2, tieu_muc="1701", giao_dich="TK", ky_thue="2403", so_tien=100_000_000, han_nop=datetime.date(2024, 4, 20), ngay_ht=datetime.date(2024, 4, 18)),
            # Nộp 80tr ngày 02/05/2024 -> chậm từ 23/04 đến 02/05 = 10 ngày trên phần 80tr (20tr đã bù trừ nộp thừa!)
            TmsTransaction(3, tieu_muc="1701", giao_dich="C2", ky_thue="2403", so_tien=-80_000_000, han_nop=datetime.date(2024, 5, 2), ngay_ht=datetime.date(2024, 5, 2)),
            # Tiểu mục phạt 4254 phải bị loại trừ khỏi tính TCN
            TmsTransaction(4, tieu_muc="4254", giao_dich="QD", ky_thue="24CN", so_tien=10_000_000, han_nop=datetime.date(2024, 4, 1), ngay_ht=datetime.date(2024, 4, 1)),
        ]
        cfg = TcnConfig(
            cutoff_date=datetime.date(2024, 5, 10),
            exclude_penalty_tm=True,
            adjust_weekend_deadline=True,
            use_historical_rates=True,
        )
        res = calculate_tcn(txs, config=cfg, c2_is_negative=True)
        self.assertEqual(len(res.details), 1)
        d = res.details[0]
        self.assertEqual(d.con_phai_nop, 80_000_000)
        self.assertEqual(d.tu_ngay, datetime.date(2024, 4, 23))
        self.assertEqual(d.den_ngay, datetime.date(2024, 5, 2))
        self.assertEqual(d.so_ngay, 10)
        self.assertEqual(d.tien_cham_nop, round(80_000_000 * 10 * 0.0003))
        self.assertEqual(res.total_unpaid, 0.0)

    def test_tms_cleaning_hc_pairs_and_bt(self) -> None:
        txs = [
            TmsTransaction(1, cqt="7901", so_he_thong="CT01", tieu_muc="1701", giao_dich="C2", ky_thue="2401", so_tien=-10_000_000, han_nop=datetime.date(2024, 2, 10), ngay_ht=datetime.date(2024, 2, 10)),
            TmsTransaction(2, cqt="7901", so_he_thong="HC01", tieu_muc="1701", giao_dich="HC", ky_thue="2401", so_tien=10_000_000, han_nop=datetime.date(2024, 2, 12), ngay_ht=datetime.date(2024, 2, 12), so_chung_tu_bu_tru="CT01"),
            TmsTransaction(3, cqt="7901", so_he_thong="BT01", tieu_muc="1701", giao_dich="BT", ky_thue="2401", so_tien=5_000_000, han_nop=datetime.date(2024, 2, 15), ngay_ht=datetime.date(2024, 2, 15)),
            TmsTransaction(4, cqt="7901", so_he_thong="TK01", tieu_muc="1701", giao_dich="TK", ky_thue="2401", so_tien=30_000_000, han_nop=datetime.date(2024, 2, 20), ngay_ht=datetime.date(2024, 2, 22), ht_cham=True, ngay_ht_cham=2),
        ]
        cleaned = clean_tms_transactions(txs, cqt_filter="7901", remove_hc_pairs=True)
        self.assertEqual(len(cleaned), 1)
        self.assertEqual(cleaned[0].so_he_thong, "TK01")
        self.assertTrue(cleaned[0].ht_cham)

    def test_bang_ke_template_roundtrip(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            tpl_path = os.path.join(td, "mau_bk.xlsx")
            create_bang_ke_template(tpl_path)
            parsed = parse_bang_ke_file(tpl_path)
            self.assertEqual(parsed.mst, "0100000001")
            self.assertGreaterEqual(len(parsed.transactions), 5)
            res = calculate_tcn(
                parsed.transactions,
                config=TcnConfig(cutoff_date=datetime.date(2024, 6, 30)),
                c2_is_negative=True,
            )
            self.assertGreater(res.total_tcn, 0)
            self.assertEqual(res.total_unpaid, 0.0)

    def test_full_pipeline_tms_tcn_and_qhns_zero_diff(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            tms_path = os.path.join(td, "sample_tq.xlsx")
            ntnn_path = os.path.join(td, "sample_ntnn.xlsx")
            out_path = os.path.join(td, "bundle_out.xlsx")
            _make_sample_tms_xlsx(tms_path)
            _make_sample_ntnn_xlsx(ntnn_path)

            parsed_tq = parse_tms_file(tms_path)
            parsed_ntnn = parse_tms_file(ntnn_path)
            self.assertEqual(parsed_tq.mst, "0100000001")
            self.assertIn("7901", parsed_tq.cqt_list)
            self.assertIn("0101", parsed_tq.cqt_list)

            cleaned = clean_tms_transactions(parsed_tq.transactions, cqt_filter="7901")
            tcn_res = calculate_tcn(
                cleaned,
                config=TcnConfig(cutoff_date=datetime.date(2024, 4, 30), check_cit_80_rule=True),
                c2_is_negative=parsed_tq.c2_is_negative,
            )
            # Phải có cảnh báo tạm nộp 80% TNDN 2023 (tạm nộp 100tr < 80% của 200tr = 160tr)
            self.assertTrue(any(c.nam == 2023 and c.so_nop_thieu_80 == 60_000_000 for c in tcn_res.cit80_checks))

            res = export_full_workbook(
                output_path=out_path,
                parsed_tq=parsed_tq,
                parsed_ntnn=parsed_ntnn,
                cleaned_txs=cleaned,
                tcn_result=tcn_res,
                include_tms_ngay_ht=True,
                include_tms_han_nop=True,
                include_tcn=True,
                include_qhns=True,
                include_raw_tq=True,
                qhns_year_from=2023,
                qhns_year_to=2024,
                qhns_target_cqt="7901",
                qhns_fiscal_start_month=1,
            )

            expected_sheets = {
                "QHNS",
                "DoiChieu_QHNS",
                "TQ_CQT_Khac",
                "Bang_tinh_TCN",
                "TongHop_TCN_TheoTM",
                "KiemTra_TamNop_80_TNDN",
                "DANH_SACH_TK_CT",
                "Theo_HanNop_NgayNop",
                "TQ",
                "TQ_NTNN",
            }
            self.assertTrue(expected_sheets.issubset(set(res["sheets"])))

            # Kiểm tra đối chiếu DoiChieu_QHNS khớp 0 đồng cho MỌI tiểu mục (kể cả 1701 nộp thừa kỳ trước, 1001 PP CQT khác, 4254, 4931, NTNN)
            qhns_info = res["qhns_info"]
            self.assertIsNotNone(qhns_info)
            for row in qhns_info["reconcile_summary"]:
                self.assertEqual(row["chenh_lech"], 0, f"Lệch đối chiếu ở {row}")

            # Kiểm tra cấu trúc mẫu QHNS khớp 100% tax_xml_to_excel
            wb = openpyxl.load_workbook(out_path, data_only=False)
            ws_q = wb["QHNS"]
            self.assertEqual(ws_q["A1"].value, "STT")
            self.assertEqual(ws_q["B1"].value, "CHỈ TIÊU")
            self.assertEqual(ws_q["G3"].value, "(7)=(3)+(4)+(5)-(6)")
            self.assertEqual(ws_q["B4"].value, "Năm 2023")
            self.assertEqual(ws_q["B5"].value, "Thuế GTGT")
            self.assertEqual(ws_q["B6"].value, "Thuế GTGT vãng lai")
            self.assertEqual(ws_q["B7"].value, "Thuế TNDN")
            self.assertEqual(ws_q["B8"].value, "Thuế TNCN")
            self.assertEqual(ws_q["B9"].value, "Thuế nhà thầu")
            self.assertEqual(ws_q["B12"].value, "Lệ phí môn bài")
            # TNDN đầu kỳ 2023: chỉ được 50tr (KHÔNG cộng trùng 50tr QT + 50tr C2 = 100tr!)
            self.assertEqual(ws_q["H7"].value + ws_q["I7"].value, 50_000_000)
            # GTGT đầu kỳ 2023: KHÔNG ghi nhận số nộp thừa -10tr vào Biên bản (phải = 0)
            self.assertEqual(ws_q["C5"].value, 0)
            # TNCN phát sinh 2023: 40tr (7901) + 12tr (PP CQT khác 0101) = 52tr
            self.assertEqual(ws_q["D8"].value, 52_000_000)
            # Kiểm tra công thức sống trên Bang_tinh_TCN
            ws_tcn = wb["Bang_tinh_TCN"]
            found_formula = any(
                isinstance(ws_tcn.cell(r, 15).value, str) and ws_tcn.cell(r, 15).value.startswith("=ROUND(")
                for r in range(3, ws_tcn.max_row + 1)
            )
            self.assertTrue(found_formula)
            wb.close()

    def test_qhns_tncn_pp_2022_rule_and_fiscal_offset(self) -> None:
        """Kiểm chứng quy tắc PP năm 2022 (chỉ cộng T12/2022) & lệch kỳ tháng 4 (GTGT T01-T03/2023 thuộc năm TC 2022)."""
        txs = [
            # TNCN PP 2022: T06/2022 không cộng, T12/2022 được cộng
            TmsTransaction(1, cqt="7901", tieu_muc="1001", giao_dich="PP", ky_thue="2206", ky_year=2022, so_tien=5_000_000, ngay_ht=datetime.date(2022, 7, 20), ht_year=2022),
            TmsTransaction(2, cqt="7901", tieu_muc="1001", giao_dich="PP", ky_thue="2212", ky_year=2022, so_tien=8_000_000, ngay_ht=datetime.date(2023, 1, 18), ht_year=2023),
            # GTGT lệch kỳ T4: kỳ 2302 thuộc năm TC 2022; kỳ 2305 thuộc năm TC 2023; nộp C2 ngày 20/03/2023 tính vào năm dương lịch 2023!
            TmsTransaction(3, cqt="7901", tieu_muc="1701", giao_dich="TK", ky_thue="2302", ky_year=2023, so_tien=30_000_000, ngay_ht=datetime.date(2023, 3, 18), ht_year=2023),
            TmsTransaction(4, cqt="7901", tieu_muc="1701", giao_dich="C2", ky_thue="2302", ky_year=2023, so_tien=-30_000_000, ngay_ht=datetime.date(2023, 3, 20), ht_year=2023),
            TmsTransaction(5, cqt="7901", tieu_muc="1701", giao_dich="TK", ky_thue="2305", ky_year=2023, so_tien=45_000_000, ngay_ht=datetime.date(2023, 6, 18), ht_year=2023),
        ]
        wb = openpyxl.Workbook()
        info = build_qhns_sheets_in_workbook(
            wb=wb,
            tq_transactions=txs,
            year_from=2022,
            year_to=2023,
            target_cqt="7901",
            fiscal_start_month=4,
        )
        m = info["metrics"]
        self.assertEqual(m["tncn_tk_th_tq_by_ky"][2022], 8_000_000)
        self.assertEqual(m["gtgt_tk_by_ky"][2022], 30_000_000)
        self.assertEqual(m["gtgt_tk_by_ky"][2023], 45_000_000)
        self.assertEqual(m["gtgt_c2_by_ht"][2023], 30_000_000)
        for row in info["reconcile_summary"]:
            self.assertEqual(row["chenh_lech"], 0)

    def test_ngay_hach_toan_priority_over_ngay_chung_tu(self) -> None:
        """Đảm bảo cột 'Ngày hạch toán' luôn được ưu tiên hơn 'Ngày chứng từ' đứng trước nó."""
        with tempfile.TemporaryDirectory() as td:
            p = os.path.join(td, "priority_tq.xlsx")
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "TQ"
            headers = [
                "Cơ quan thuế", "Kỳ báo cáo", "Ngày chứng từ", "Ký hiệu giao dịch",
                "Tiểu mục", "Tổng tiền", "Số tiền", "Ngày hạch toán",
            ]
            for ci, h in enumerate(headers, start=1):
                ws.cell(1, ci, h)
            # Chứng từ lập 31/12/2023 nhưng hạch toán 02/01/2024 -> ht_year BẮT BUỘC là 2024!
            ws.append(["7901", "2312", datetime.date(2023, 12, 31), "C2", "1701", -99_000_000, -50_000_000, datetime.date(2024, 1, 2)])
            wb.save(p)

            parsed = parse_tms_file(p)
            self.assertEqual(len(parsed.transactions), 1)
            tx = parsed.transactions[0]
            self.assertEqual(tx.ngay_ht, datetime.date(2024, 1, 2))
            self.assertEqual(tx.ht_year, 2024)
            self.assertEqual(tx.so_tien, -50_000_000)

    def test_multi_year_vs_single_year_absolute_consistency(self) -> None:
        """
        Kiểm chứng BẤT BIẾN ĐỒNG NHẤT 100% giữa xuất gộp nhiều năm (2021-2024) và xuất từng năm (2021, 2022, 2023, 2024):
        - Có nợ cũ 2021 chưa nộp ở 2022 (đến 2023 mới nộp) -> KHÔNG mất nợ đầu kỳ 2022!
        - Có quyết định QD / mã P1 / mã nộp C1 trong năm 2022 & 2023 -> KHÔNG đẩy ngược về đầu kỳ 2021!
        - Có GTGT vãng lai (1705), NTNN nội tuyến (1704, 1056), nộp thừa TNCN 2021 (-15tr).
        """
        txs = [
            # 2021: GTGT phát sinh 100tr, nộp 60tr -> còn nợ 40tr (đến 2023 mới nộp, năm 2022 không nộp gì cho kỳ này)
            TmsTransaction(1, cqt="7901", tieu_muc="1701", giao_dich="TK", ky_thue="2112", ky_year=2021, so_tien=100_000_000, ngay_ht=datetime.date(2022, 1, 18), ht_year=2022),
            TmsTransaction(2, cqt="7901", tieu_muc="1701", giao_dich="C2", ky_thue="2112", ky_year=2021, so_tien=-60_000_000, ngay_ht=datetime.date(2021, 12, 28), ht_year=2021),
            TmsTransaction(3, cqt="7901", tieu_muc="1701", giao_dich="C2", ky_thue="2112", ky_year=2021, so_tien=-40_000_000, ngay_ht=datetime.date(2023, 2, 15), ht_year=2023),
            # 2022: GTGT có thêm QD truy thu 25tr (không được rò rỉ ngược về 2021!) và nộp bằng C1 25tr
            TmsTransaction(4, cqt="7901", tieu_muc="1701", giao_dich="QD", ky_thue="2206", ky_year=2022, so_tien=25_000_000, ngay_ht=datetime.date(2022, 8, 1), ht_year=2022),
            TmsTransaction(5, cqt="7901", tieu_muc="1701", giao_dich="C1", ky_thue="2206", ky_year=2022, so_tien=-25_000_000, ngay_ht=datetime.date(2022, 8, 5), ht_year=2022),
            # 2021: TNCN nộp thừa -15tr
            TmsTransaction(6, cqt="7901", tieu_muc="1001", giao_dich="TK", ky_thue="2112", ky_year=2021, so_tien=10_000_000, ngay_ht=datetime.date(2022, 1, 15), ht_year=2022),
            TmsTransaction(7, cqt="7901", tieu_muc="1001", giao_dich="C2", ky_thue="2112", ky_year=2021, so_tien=-25_000_000, ngay_ht=datetime.date(2021, 12, 29), ht_year=2021),
            # 2023: GTGT vãng lai 1705 & NTNN nội tuyến 1704 / 1056
            TmsTransaction(8, cqt="7901", tieu_muc="1705", giao_dich="TK", ky_thue="2305", ky_year=2023, so_tien=12_000_000, ngay_ht=datetime.date(2023, 6, 15), ht_year=2023),
            TmsTransaction(9, cqt="7901", tieu_muc="1705", giao_dich="C2", ky_thue="2305", ky_year=2023, so_tien=-12_000_000, ngay_ht=datetime.date(2023, 6, 18), ht_year=2023),
            TmsTransaction(10, cqt="7901", tieu_muc="1704", giao_dich="TK", ky_thue="2309", ky_year=2023, so_tien=18_000_000, ngay_ht=datetime.date(2023, 10, 15), ht_year=2023),
            TmsTransaction(11, cqt="7901", tieu_muc="1056", giao_dich="TK", ky_thue="2309", ky_year=2023, so_tien=22_000_000, ngay_ht=datetime.date(2023, 10, 15), ht_year=2023),
            TmsTransaction(12, cqt="7901", tieu_muc="1056", giao_dich="C2", ky_thue="2309", ky_year=2023, so_tien=-20_000_000, ngay_ht=datetime.date(2023, 10, 18), ht_year=2023),
            # 2024: TNDN P1 + C3
            TmsTransaction(13, cqt="7901", tieu_muc="1052", giao_dich="P1", ky_thue="24CN", ky_year=2024, so_tien=90_000_000, ngay_ht=datetime.date(2024, 12, 31), ht_year=2024),
            TmsTransaction(14, cqt="7901", tieu_muc="1052", giao_dich="C3", ky_thue="24CN", ky_year=2024, so_tien=-70_000_000, ngay_ht=datetime.date(2024, 12, 31), ht_year=2024),
        ]

        # 1) Chế độ đồng nhất tuyệt đối (exclude_prior_overpayment=False): MỌI ô trên QHNS & DoiChieu_QHNS khớp 100%
        wb_multi = openpyxl.Workbook()
        info_multi = build_qhns_sheets_in_workbook(
            wb_multi, txs, year_from=2021, year_to=2024, target_cqt="7901", exclude_prior_overpayment=False
        )
        multi_qhns_map = {(r["nam"], r["chi_tieu"]): r for r in info_multi["preview_rows"]}

        for y in (2021, 2022, 2023, 2024):
            wb_s = openpyxl.Workbook()
            info_s = build_qhns_sheets_in_workbook(
                wb_s, txs, year_from=y, year_to=y, target_cqt="7901", exclude_prior_overpayment=False
            )
            # Khớp 0đ trên DoiChieu_QHNS
            for rec in info_s["reconcile_summary"]:
                self.assertEqual(rec["chenh_lech"], 0, f"Lệch 0đ ở năm {y}: {rec}")
            # Khớp 100% từng dòng QHNS với bảng gộp 2021-2024
            for r in info_s["preview_rows"]:
                self.assertEqual(r, multi_qhns_map[(y, r["chi_tieu"])], f"Lệch QHNS năm {y}: {r}")
            # Khớp 100% Bảng 2 DoiChieu_QHNS với bảng gộp 2021-2024
            for (yy, tm_k), vals in info_s["b2_by_year"].items():
                self.assertEqual(vals, info_multi["b2_by_year"][(yy, tm_k)], f"Lệch Bảng 2 năm {yy} TM {tm_k}")

        # 2) Chế độ chuẩn Biên bản (exclude_prior_overpayment=True):
        #    - Nợ dương 40tr GTGT từ 2021 chuyển sang 2022 PHẢI giữ nguyên = 40tr dù xuất 2022-2022 hay 2022-2024!
        wb_bb_22 = openpyxl.Workbook()
        info_bb_22 = build_qhns_sheets_in_workbook(
            wb_bb_22, txs, year_from=2022, year_to=2022, target_cqt="7901", exclude_prior_overpayment=True
        )
        wb_bb_22_24 = openpyxl.Workbook()
        info_bb_22_24 = build_qhns_sheets_in_workbook(
            wb_bb_22_24, txs, year_from=2022, year_to=2024, target_cqt="7901", exclude_prior_overpayment=True
        )
        gtgt_22_single = next(r for r in info_bb_22["preview_rows"] if r["nam"] == 2022 and r["chi_tieu"] == "1. Thuế GTGT")
        gtgt_22_multi = next(r for r in info_bb_22_24["preview_rows"] if r["nam"] == 2022 and r["chi_tieu"] == "1. Thuế GTGT")
        self.assertEqual(gtgt_22_single["dk"], 40_000_000)
        self.assertEqual(gtgt_22_single, gtgt_22_multi)

        # 3) Đồng nhất Tab 1 vs Tab 3: Tổng (Phát sinh - Đã nộp) trên Tab 1 == Tổng dư cuối thực tế Sổ TQ trên Tab 3
        cleaned_tab1 = clean_tms_transactions(txs, cqt_filter="7901", remove_hc_pairs=True)
        tab1_net_total = round(sum(t.so_tien for t in cleaned_tab1))
        tab3_tq_total = sum(r["du_tq"] for r in info_multi["reconcile_summary"])
        self.assertEqual(tab1_net_total, tab3_tq_total)

    def test_period_payment_tracker_all_statuses_and_excel(self) -> None:
        """
        Kiểm chứng bảng theo dõi Kỳ hạch toán <-> Số đã nộp theo từng sắc thuế & kỳ phát sinh:
          - Đã nộp đủ (Đúng hạn)
          - Đã nộp đủ (Chậm X ngày) gồm cả kỳ 12/2023 nộp vào tháng 01/2024 (cross-year!)
          - Nộp thiếu (Còn nợ)
          - Chưa nộp tiền
          - Nộp thừa
          - Có nộp - Thiếu TK trên TQ
          - Công thức Excel động trên sheet TheoDoi_NopTheoKy
        """
        txs = [
            # 1) 01/2023 GTGT: nộp đúng hạn
            TmsTransaction(1, cqt="7901", tieu_muc="1701", giao_dich="TK", ky_thue="2301", ky_year=2023, so_tien=50_000_000, han_nop=datetime.date(2023, 2, 20), ngay_ht=datetime.date(2023, 2, 18), ht_year=2023),
            TmsTransaction(2, cqt="7901", tieu_muc="1701", giao_dich="C2", ky_thue="2301", ky_year=2023, so_tien=-50_000_000, han_nop=datetime.date(2023, 2, 20), ngay_ht=datetime.date(2023, 2, 19), ht_year=2023),
            # 2) 12/2023 GTGT: nộp đủ vào tháng 01/2024 (trễ 5 ngày so với hạn 22/01/2024 -> nộp 27/01/2024)
            TmsTransaction(3, cqt="7901", tieu_muc="1701", giao_dich="TK", ky_thue="2312", ky_year=2023, so_tien=80_000_000, han_nop=datetime.date(2024, 1, 22), ngay_ht=datetime.date(2024, 1, 18), ht_year=2024),
            TmsTransaction(4, cqt="7901", tieu_muc="1701", giao_dich="C2", ky_thue="2312", ky_year=2023, so_tien=-30_000_000, han_nop=datetime.date(2024, 1, 22), ngay_ht=datetime.date(2024, 1, 20), ht_year=2024),
            TmsTransaction(5, cqt="7901", tieu_muc="1701", giao_dich="C2", ky_thue="2312", ky_year=2023, so_tien=-50_000_000, han_nop=datetime.date(2024, 1, 22), ngay_ht=datetime.date(2024, 1, 27), ht_year=2024),
            # 3) 02/2023 GTGT: nộp thiếu (còn nợ 20tr)
            TmsTransaction(6, cqt="7901", tieu_muc="1701", giao_dich="TK", ky_thue="2302", ky_year=2023, so_tien=60_000_000, han_nop=datetime.date(2023, 3, 20), ngay_ht=datetime.date(2023, 3, 18), ht_year=2023),
            TmsTransaction(7, cqt="7901", tieu_muc="1701", giao_dich="C2", ky_thue="2302", ky_year=2023, so_tien=-40_000_000, han_nop=datetime.date(2023, 3, 20), ngay_ht=datetime.date(2023, 3, 19), ht_year=2023),
            # 4) 03/2023 GTGT: chưa nộp tiền
            TmsTransaction(8, cqt="7901", tieu_muc="1701", giao_dich="TK", ky_thue="2303", ky_year=2023, so_tien=25_000_000, han_nop=datetime.date(2023, 4, 20), ngay_ht=datetime.date(2023, 4, 18), ht_year=2023),
            # 5) 04/2023 TNCN: nộp thừa 5tr
            TmsTransaction(9, cqt="7901", tieu_muc="1001", giao_dich="TK", ky_thue="2304", ky_year=2023, so_tien=15_000_000, han_nop=datetime.date(2023, 5, 20), ngay_ht=datetime.date(2023, 5, 18), ht_year=2023),
            TmsTransaction(10, cqt="7901", tieu_muc="1001", giao_dich="C2", ky_thue="2304", ky_year=2023, so_tien=-20_000_000, han_nop=datetime.date(2023, 5, 20), ngay_ht=datetime.date(2023, 5, 19), ht_year=2023),
            # 6) 05/2023 TNCN: chỉ có chứng từ nộp, thiếu tờ khai trên TQ
            TmsTransaction(11, cqt="7901", tieu_muc="1001", giao_dich="C2", ky_thue="2305", ky_year=2023, so_tien=-10_000_000, han_nop=datetime.date(2023, 6, 20), ngay_ht=datetime.date(2023, 6, 19), ht_year=2023),
            # BT nội bộ phải bị bỏ qua
            TmsTransaction(12, cqt="7901", tieu_muc="1701", giao_dich="BT", ky_thue="2303", ky_year=2023, so_tien=-25_000_000, han_nop=datetime.date(2023, 4, 20), ngay_ht=datetime.date(2023, 4, 20), ht_year=2023),
        ]

        # Lọc riêng năm 2023 -> kỳ 12/2023 vẫn phải ghép đủ 2 chứng từ nộp vào 01/2024!
        report = build_period_payment_report(txs, target_cqt="7901", year_from=2023, year_to=2023)
        by_key = {(r.tieu_muc, r.ky_phat_sinh): r for r in report.rows}

        self.assertEqual(by_key[("1701", "01/2023")].trang_thai, "Đã nộp đủ (Đúng hạn)")
        self.assertEqual(by_key[("1701", "01/2023")].ky_ht_nop_tien, "02/2023")

        r_1223 = by_key[("1701", "12/2023")]
        self.assertEqual(r_1223.so_da_nop, 80_000_000)
        self.assertEqual(r_1223.con_phai_nop, 0)
        self.assertEqual(r_1223.ky_ht_nop_tien, "01/2024")
        self.assertEqual(r_1223.trang_thai, "Đã nộp đủ (Chậm 5 ngày)")
        self.assertIn("2024", r_1223.ghi_chu)

        self.assertEqual(by_key[("1701", "02/2023")].trang_thai, "Nộp thiếu (Còn nợ)")
        self.assertEqual(by_key[("1701", "02/2023")].con_phai_nop, 20_000_000)

        self.assertEqual(by_key[("1701", "03/2023")].trang_thai, "Chưa nộp tiền")
        self.assertEqual(by_key[("1001", "04/2023")].trang_thai, "Nộp thừa")
        self.assertEqual(by_key[("1001", "05/2023")].trang_thai, "Có nộp - Thiếu TK trên TQ")

        # Kiểm tra xuất Excel sheet TheoDoi_NopTheoKy với công thức động
        with tempfile.TemporaryDirectory() as td:
            out_path = os.path.join(td, "theo_doi_nop.xlsx")
            res = export_full_workbook(
                output_path=out_path,
                include_period_payment=True,
                include_raw_tq=False,
                period_payment_report=report,
                mst_override="0100000001",
            )
            self.assertIn("TheoDoi_NopTheoKy", res["sheets"])
            wb = openpyxl.load_workbook(out_path, data_only=False)
            ws = wb["TheoDoi_NopTheoKy"]
            has_diff_formula = any(
                isinstance(ws.cell(rr, 12).value, str) and ws.cell(rr, 12).value.startswith("=H")
                for rr in range(4, ws.max_row + 1)
            )
            has_sum_formula = any(
                isinstance(ws.cell(rr, 8).value, str) and ws.cell(rr, 8).value.startswith("=SUM(")
                for rr in range(4, ws.max_row + 1)
            )
            self.assertTrue(has_diff_formula)
            self.assertTrue(has_sum_formula)
            wb.close()

    def test_tool_kx_style_2_sided_per_subitem_sheets(self) -> None:
        """
        Kiểm chứng xuất tách từng Tiểu mục thành từng sheet riêng ('1001', '1052', '1701')
        đúng 17 cột A..Q chia 2 vế song song (Phát sinh | Đã nộp | Lũy kế) và đúng bảng màu của TOOL-KX_TCN gốc.
        """
        txs = [
            # 1001: TK & C2 cùng tháng 05/2024 -> PHẢI ghép chung trên cùng 1 dòng (Row 3)!
            TmsTransaction(1, cqt="7901", tieu_muc="1001", mo_ta="TK tháng/quý/năm", giao_dich="TK", ky_thue="2404", ky_year=2024, so_tien=50_000_000, han_nop=datetime.date(2024, 5, 20), ngay_ht=datetime.date(2024, 5, 24), ht_year=2024),
            TmsTransaction(2, cqt="7901", tieu_muc="1001", mo_ta="Giấy nộp tiền", giao_dich="C2", ky_thue="2404", ky_year=2024, so_tien=-50_000_000, han_nop=datetime.date(2024, 5, 20), ngay_ht=datetime.date(2024, 5, 20), ht_year=2024),
            # 1001: TK bổ sung tháng 05/2024 nhưng hạch toán sang tháng 07/2024 -> HT cham = 'x'
            TmsTransaction(3, cqt="7901", tieu_muc="1001", mo_ta="TK tháng/quý/năm", giao_dich="TK", ky_thue="2404", ky_year=2024, so_tien=10_000_000, han_nop=datetime.date(2024, 5, 20), ngay_ht=datetime.date(2024, 7, 10), ht_year=2024),
            # 1001: C2 nộp tháng 06/2024 nhưng hạch toán sang 07/2024 -> vế phải đứng riêng + HT cham phải = 'x'
            TmsTransaction(4, cqt="7901", tieu_muc="1001", mo_ta="Giấy nộp tiền", giao_dich="C2", ky_thue="2404", ky_year=2024, so_tien=-10_000_000, han_nop=datetime.date(2024, 6, 30), ngay_ht=datetime.date(2024, 7, 2), ht_year=2024),
            # 1052: C5 (Lệnh hoàn KBT dương +100tr) phải đặt ở vế Trái (So phat sinh), C2 (-100tr) ở vế Phải
            TmsTransaction(5, cqt="7901", tieu_muc="1052", mo_ta="Giấy nộp tiền", giao_dich="C2", ky_thue="2411", ky_year=2024, so_tien=-100_000_000, han_nop=datetime.date(2024, 1, 30), ngay_ht=datetime.date(2024, 1, 30), ht_year=2024),
            TmsTransaction(6, cqt="7901", tieu_muc="1052", mo_ta="Lệnh hoàn KBT thu NS", giao_dich="C5", ky_thue="2411", ky_year=2024, so_tien=100_000_000, han_nop=datetime.date(2024, 12, 16), ngay_ht=datetime.date(2024, 12, 17), ht_year=2024),
            # 1701: KH âm (-5tr) vẫn nằm ở vế Trái (So phat sinh âm)
            TmsTransaction(7, cqt="7901", tieu_muc="1701", mo_ta="ĐC tăng số khấu trừ", giao_dich="KH", ky_thue="24Q1", ky_year=2024, so_tien=-5_000_000, han_nop=datetime.date(2024, 5, 2), ngay_ht=datetime.date(2024, 6, 5), ht_year=2024),
        ]

        with tempfile.TemporaryDirectory() as td:
            out_path = os.path.join(td, "kx_style.xlsx")
            res = export_full_workbook(
                output_path=out_path,
                cleaned_txs=txs,
                include_tms_split_by_tm=True,
                tms_split_mode="han_nop",
                include_raw_tq=False,
                mst_override="0100000001",
            )
            self.assertEqual(res["sheets"], ["1001", "1052", "1701"])

            wb = openpyxl.load_workbook(out_path, data_only=False)
            ws1 = wb["1001"]
            # Kiểm tra dòng 1 MST và tiêu đề 17 cột A2:Q2 chuẩn TOOL-KX_TCN
            self.assertEqual(ws1["A1"].value, "MST:")
            self.assertEqual(ws1["B1"].value, "0100000001")
            self.assertEqual(ws1["C2"].value, "Mo ta")
            self.assertEqual(ws1["F2"].value, "So phat sinh")
            self.assertEqual(ws1["L2"].value, "So da nop")
            self.assertEqual(ws1["P2"].value, "Luy ke")
            self.assertEqual(ws1["C2"].fill.fgColor.rgb[-6:], "FFFF00")
            self.assertEqual(ws1["J2"].fill.fgColor.rgb[-6:], "00FFFF")
            self.assertEqual(ws1["P2"].fill.fgColor.rgb[-6:], "FF8080")

            # Dòng 3: TK & C2 cùng tháng 05/2024 ghép chung trên 1 dòng; HT cùng tháng 05/2024 -> I3 trống!
            self.assertEqual(ws1["D3"].value, "TK")
            self.assertEqual(ws1["F3"].value, 50_000_000)
            self.assertIsNone(ws1["I3"].value)
            self.assertEqual(ws1["K3"].value, "C2")
            self.assertEqual(ws1["L3"].value, 50_000_000)
            self.assertEqual(ws1["P3"].value, "=F3-L3")

            # Dòng 4: TK bổ sung HT tháng 07/2024 (> 05/2024) -> I4 == 'x'
            self.assertEqual(ws1["I4"].value, "x")
            self.assertEqual(ws1["P4"].value, "=P3+F4-L4")

            # Dòng 5: C2 nộp 30/06 HT 02/07 -> O5 == 'x'
            self.assertEqual(ws1["K5"].value, "C2")
            self.assertEqual(ws1["O5"].value, "x")

            # Sheet 1052: C2 ở vế Phải (Row 3), C5 dương ở vế Trái (Row 4)
            ws2 = wb["1052"]
            self.assertEqual(ws2["K3"].value, "C2")
            self.assertEqual(ws2["L3"].value, 100_000_000)
            self.assertEqual(ws2["D4"].value, "C5")
            self.assertEqual(ws2["F4"].value, 100_000_000)

            # Sheet 1701: KH âm ở vế Trái (So phat sinh = -5tr) + HT chậm 'x'
            ws3 = wb["1701"]
            self.assertEqual(ws3["D3"].value, "KH")
            self.assertEqual(ws3["F3"].value, -5_000_000)
            self.assertEqual(ws3["I3"].value, "x")
            wb.close()


if __name__ == "__main__":
    unittest.main()
