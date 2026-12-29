# -*- coding: utf-8 -*-
"""
tcn_engine.py
-------------
Động cơ tính Tiền Chậm Nộp (TCN) chuẩn nghiệp vụ thuế Việt Nam & tương thích 100% logic TOOL-KX_TCN:
1. Nguyên tắc bù trừ nợ xa trước (FIFO theo Hạn nộp tăng dần, cùng hạn nộp ưu tiên theo thứ tự phát sinh).
2. Tự động theo dõi và bù trừ số nộp thừa / còn khấu trừ (soconkhautru < 0) từ kỳ trước sang nghĩa vụ phát sinh kỳ sau.
3. Chia chặng tỷ lệ tính TCN tự động theo quy định pháp luật qua từng thời kỳ:
   - Trước 01/01/2015: 0,05%/ngày (<= 90 ngày), 0,07%/ngày (> 90 ngày) [Luật 21/2012/QH13]
   - 01/01/2015 -> 30/06/2016: 0,05%/ngày [Luật 71/2014/QH14]
   - Từ 01/07/2016 đến nay: 0,03%/ngày [Luật 106/2016/QH13, Luật QLT 38/2019/QH14, Luật 56/2024/QH15]
4. Hỗ trợ tùy chọn điều chỉnh hạn nộp rơi vào Thứ 7 / Chủ nhật theo Điều 86 TT 80/2021/TT-BTC.
5. Tự động loại trừ tiểu mục tiền phạt / TCN (4254, 4268, 4272, 4917, 4918, 4931, 4944) khi tính TCN.
6. Kiểm tra riêng mốc tạm nộp 80% thuế TNDN (TM 1052) theo Nghị định 91/2022/NĐ-CP.
7. Đối chiếu số TCN tự tính với số TCN đã hạch toán trên Sổ Tổng Quan TMS (4931, 4918, 4917, 4944).
"""

from __future__ import annotations

import datetime
from collections import defaultdict
from dataclasses import dataclass, field
from typing import Dict, List, Optional, Sequence, Tuple

from tms_parser import (
    EXEMPT_TCN_TIEU_MUC,
    INTERNAL_OFFSET_GD_CODES,
    PAYMENT_GD_CODES,
    TAX_TO_TCN_TIEU_MUC,
    TIEU_MUC_NAMES,
    TmsTransaction,
)


DATE_LAW_71_START = datetime.date(2015, 1, 1)
DATE_LAW_106_START = datetime.date(2016, 7, 1)


@dataclass
class TcnConfig:
    """Cấu hình tính Tiền Chậm Nộp."""

    cutoff_date: datetime.date = field(default_factory=datetime.date.today)
    exclude_penalty_tm: bool = True
    adjust_weekend_deadline: bool = True
    use_historical_rates: bool = True  # True: tự tách 0.05%/0.07%/0.03%; False: đồng nhất 0.03%/ngày
    check_cit_80_rule: bool = True


@dataclass
class TcnDetailRow:
    """Một dòng chi tiết trong Bảng tính Tiền Chậm Nộp (tương đương 1 dòng trong tienchamnop / tienchamnopbk)."""

    tieu_muc: str
    mo_ta: str
    giao_dich: str
    ky_thue: str
    so_phat_sinh: float
    han_nop: datetime.date
    so_tien_da_nop: float
    ngay_nop: Optional[datetime.date]
    giao_dich_bu_tru: str
    con_phai_nop: float  # Số tiền bị tính chậm nộp của chặng này
    tu_ngay: datetime.date
    den_ngay: datetime.date
    so_ngay: int
    ty_le_ngay: float
    tien_cham_nop: float
    trang_thai: str = ""  # "Đã nộp chậm" | "Còn nợ đến ngày chốt" | "Bù trừ nộp thừa"
    ghi_chu: str = ""
    so_he_thong: str = ""


@dataclass
class TcnSummaryByTm:
    """Tổng hợp kết quả tính TCN theo từng Tiểu mục và đối chiếu với TMS."""

    tieu_muc: str
    ten_tieu_muc: str
    tong_phat_sinh: float = 0.0
    tong_da_nop: float = 0.0
    du_cuoi_con_no: float = 0.0
    tcn_tu_tinh: float = 0.0
    tieu_muc_tcn_tms: str = ""
    tcn_tren_tms: float = 0.0
    chenh_lech: float = 0.0
    so_dong_cham_nop: int = 0


@dataclass
class Cit80CheckRow:
    """Kết quả kiểm tra tạm nộp 80% thuế TNDN theo NĐ 91/2022/NĐ-CP."""

    nam: int
    quyet_toan_tndn: float
    muc_80_phan_tram: float
    han_tam_nop_4_quy: datetime.date
    da_tam_nop_den_han: float
    so_nop_thieu_80: float
    tu_ngay: Optional[datetime.date] = None
    den_ngay: Optional[datetime.date] = None
    so_ngay: int = 0
    tien_cham_nop_80: float = 0.0
    ghi_chu: str = ""


@dataclass
class TcnCalculationResult:
    """Toàn bộ kết quả sau khi chạy thuật toán tính TCN."""

    config: TcnConfig
    details: List[TcnDetailRow] = field(default_factory=list)
    summaries: List[TcnSummaryByTm] = field(default_factory=list)
    cit80_checks: List[Cit80CheckRow] = field(default_factory=list)
    total_tcn: float = 0.0
    total_unpaid: float = 0.0
    alerts: List[str] = field(default_factory=list)


def adjust_deadline_for_weekend(deadline: datetime.date) -> datetime.date:
    """
    Điều 86 Thông tư 80/2021/TT-BTC:
    Nếu ngày cuối cùng của thời hạn nộp thuế rơi vào Thứ 7 hoặc Chủ nhật -> lùi sang Thứ 2 kế tiếp.
    """
    if deadline.weekday() == 5:  # Thứ 7
        return deadline + datetime.timedelta(days=2)
    if deadline.weekday() == 6:  # Chủ nhật
        return deadline + datetime.timedelta(days=1)
    return deadline


def split_interest_segments(
    start_date: datetime.date,
    end_date: datetime.date,
    use_historical_rates: bool = True,
) -> List[Tuple[datetime.date, datetime.date, int, float, str]]:
    """
    Tách khoảng [start_date, end_date] (tính cả 2 đầu ngày: days = (end - start).days + 1)
    thành các chặng theo tỷ lệ tính tiền chậm nộp quy định của pháp luật.
    Trả về list các tuple: (seg_start, seg_end, days, daily_rate, note).
    """
    if end_date < start_date:
        return []

    if not use_historical_rates or start_date >= DATE_LAW_106_START:
        days = (end_date - start_date).days + 1
        return [(start_date, end_date, days, 0.0003, "0,03%/ngày (Luật 106 / Luật QLT 38)")]

    segments: List[Tuple[datetime.date, datetime.date, int, float, str]] = []
    cur = start_date
    days_elapsed_before_2015 = 0

    # Giai đoạn 1: Trước 01/01/2015 (Luật 21/2012/QH13: <= 90 ngày = 0,05%; > 90 ngày = 0,07%)
    if cur < DATE_LAW_71_START:
        era1_end = min(end_date, datetime.date(2014, 12, 31))
        total_era1 = (era1_end - cur).days + 1
        if total_era1 <= 90:
            segments.append((cur, era1_end, total_era1, 0.0005, "0,05%/ngày (<=90 ngày, Luật 21/2012)"))
            days_elapsed_before_2015 = total_era1
        else:
            d90_end = cur + datetime.timedelta(days=89)
            segments.append((cur, d90_end, 90, 0.0005, "0,05%/ngày (90 ngày đầu, Luật 21/2012)"))
            d91_start = d90_end + datetime.timedelta(days=1)
            rem_days = (era1_end - d91_start).days + 1
            segments.append((d91_start, era1_end, rem_days, 0.0007, "0,07%/ngày (>90 ngày, Luật 21/2012)"))
            days_elapsed_before_2015 = total_era1
        cur = era1_end + datetime.timedelta(days=1)

    # Giai đoạn 2: 01/01/2015 -> 30/06/2016 (Luật 71/2014/QH14: 0,05%/ngày)
    if cur <= end_date and cur < DATE_LAW_106_START:
        era2_end = min(end_date, datetime.date(2016, 6, 30))
        d2 = (era2_end - cur).days + 1
        segments.append((cur, era2_end, d2, 0.0005, "0,05%/ngày (Luật 71/2014)"))
        cur = era2_end + datetime.timedelta(days=1)

    # Giai đoạn 3: Từ 01/07/2016 trở đi (Luật 106/2016 & Luật QLT 38/2019: 0,03%/ngày)
    if cur <= end_date:
        d3 = (end_date - cur).days + 1
        segments.append((cur, end_date, d3, 0.0003, "0,03%/ngày (Luật 106 / Luật QLT 38)"))

    return segments


def _signed_ledger_amount(tx: TmsTransaction, c2_is_negative: bool) -> float:
    """
    Quy đổi dấu chuẩn sổ công nợ:
      > 0: phát sinh tăng nghĩa vụ phải nộp
      < 0: giảm nghĩa vụ / nộp tiền / hoàn trả / khấu trừ âm
    """
    v = float(tx.so_tien)
    nc = (tx.no_co or "").upper()
    if nc in ("C", "N") and not c2_is_negative and v >= 0:
        return v if nc == "N" else -v
    if tx.giao_dich in PAYMENT_GD_CODES and not c2_is_negative and v > 0:
        return -v
    return v


def _classify_event(tx: TmsTransaction, c2_is_negative: bool) -> Tuple[str, float, datetime.date]:
    """
    Phân loại giao dịch thành:
      - ('OBLIGATION', +amount, deadline_date) : Nghĩa vụ phải nộp
      - ('CREDIT',     +amount, effective_date): Khoản thanh toán / điều chỉnh giảm / nộp thừa
    """
    signed = _signed_ledger_amount(tx, c2_is_negative)
    if tx.giao_dich in PAYMENT_GD_CODES:
        eff_date = tx.ngay_ht or tx.han_nop or datetime.date.today()
        if signed <= 0:
            return ("CREDIT", abs(signed), eff_date)
        # Trường hợp hủy chứng từ nộp / lệnh hoàn C5 làm tăng lại nghĩa vụ
        return ("OBLIGATION", signed, eff_date)

    # Giao dịch tờ khai / quyết toán / ấn định / đầu kỳ
    if signed >= 0:
        deadline = tx.han_nop or tx.ngay_ht or datetime.date.today()
        return ("OBLIGATION", signed, deadline)
    # Tờ khai điều chỉnh giảm / âm thuế -> tạo nguồn khấu trừ giảm nợ (soconkhautru < 0)
    eff_date = tx.han_nop or tx.ngay_ht or datetime.date.today()
    return ("CREDIT", abs(signed), eff_date)


def _compute_cit_80_checks(
    tm1052_txs: Sequence[TmsTransaction],
    c2_is_negative: bool,
    config: TcnConfig,
) -> List[Cit80CheckRow]:
    """
    Kiểm tra quy định tạm nộp 80% thuế TNDN (TM 1052) theo NĐ 91/2022/NĐ-CP:
    - Tổng số thuế TNDN đã tạm nộp của 04 quý không được thấp hơn 80% số thuế TNDN phải nộp theo quyết toán năm.
    - Thời hạn tạm nộp 4 quý: ngày 30/01 năm sau (với năm dương lịch).
    - Nếu tạm nộp thiếu: tính TCN từ ngày 31/01 năm sau (sau điều chỉnh cuối tuần nếu bật) đến ngày nộp đủ / ngày chốt.
    """
    qt_by_year: Dict[int, float] = defaultdict(float)
    payments: List[Tuple[datetime.date, float, Optional[int]]] = []

    for tx in tm1052_txs:
        if tx.giao_dich in INTERNAL_OFFSET_GD_CODES:
            continue
        signed = _signed_ledger_amount(tx, c2_is_negative)
        if tx.giao_dich in PAYMENT_GD_CODES:
            pay_date = tx.ngay_ht or tx.han_nop
            if pay_date:
                # Chỉ giữ ky_year thực của kỳ báo cáo (không dùng fallback năm hạch toán nếu kỳ trống)
                ky_y_explicit = tx.ky_year if tx.ky_thue else None
                payments.append((pay_date, -signed, ky_y_explicit))
        else:
            ky_y = tx.ky_year
            if ky_y and tx.giao_dich in ("TK", "TQ", "QT", "QD", "BS"):
                qt_by_year[ky_y] += signed

    payments.sort(key=lambda x: x[0])
    checks: List[Cit80CheckRow] = []

    for yr in sorted(qt_by_year.keys()):
        qt_amt = round(qt_by_year[yr])
        if qt_amt <= 0:
            continue
        # Hạn tạm nộp 4 quý = 30/01 năm yr+1 (NĐ 91/2022/NĐ-CP)
        deadline_4q = datetime.date(yr + 1, 1, 30)
        eff_deadline = adjust_deadline_for_weekend(deadline_4q) if config.adjust_weekend_deadline else deadline_4q
        if eff_deadline >= config.cutoff_date:
            continue

        target_80 = round(qt_amt * 0.8)
        # Chỉ tính các khoản nộp thuộc kỳ thuế năm yr (không cộng nhầm tiền nộp QT năm yr-1 hạch toán trong T1-T3/yr!)
        paid_by_deadline = 0.0
        late_payments_after: List[Tuple[datetime.date, float]] = []
        for p_date, p_amt, p_ky_yr in payments:
            if p_amt <= 0:
                continue
            if p_ky_yr is not None:
                if p_ky_yr != yr:
                    continue
            else:
                # Nếu bảng kê không ghi kỳ thuế: lấy khoản nộp sau hạn QT năm trước (từ 01/04/yr)
                if p_date < datetime.date(yr, 4, 1):
                    continue
            if p_date <= eff_deadline:
                paid_by_deadline += p_amt
            elif eff_deadline < p_date <= config.cutoff_date:
                late_payments_after.append((p_date, p_amt))

        shortfall = max(0.0, target_80 - paid_by_deadline)
        if shortfall <= 0:
            checks.append(
                Cit80CheckRow(
                    nam=yr,
                    quyet_toan_tndn=qt_amt,
                    muc_80_phan_tram=target_80,
                    han_tam_nop_4_quy=eff_deadline,
                    da_tam_nop_den_han=paid_by_deadline,
                    so_nop_thieu_80=0.0,
                    ghi_chu="Đạt mốc tạm nộp >= 80% theo NĐ 91/2022/NĐ-CP",
                )
            )
            continue

        # Tính TCN trên phần thiếu 80% từ (eff_deadline + 1 ngày) đến ngày nộp bù đủ (hoặc cutoff_date)
        start_d = eff_deadline + datetime.timedelta(days=1)
        rem = shortfall
        total_tcn_80 = 0.0
        last_end = start_d
        total_days_weighted = 0
        for p_date, p_amt in late_payments_after:
            if rem <= 0:
                break
            cover = min(rem, p_amt)
            if p_date >= start_d:
                segs = split_interest_segments(start_d, p_date, config.use_historical_rates)
                for _, _, d_cnt, rate, _ in segs:
                    total_tcn_80 += round(cover * d_cnt * rate)
                last_end = max(last_end, p_date)
                total_days_weighted = max(total_days_weighted, (p_date - start_d).days + 1)
            rem -= cover

        if rem > 0 and config.cutoff_date >= start_d:
            segs = split_interest_segments(start_d, config.cutoff_date, config.use_historical_rates)
            for _, _, d_cnt, rate, _ in segs:
                total_tcn_80 += round(rem * d_cnt * rate)
            last_end = config.cutoff_date
            total_days_weighted = (config.cutoff_date - start_d).days + 1

        checks.append(
            Cit80CheckRow(
                nam=yr,
                quyet_toan_tndn=qt_amt,
                muc_80_phan_tram=target_80,
                han_tam_nop_4_quy=eff_deadline,
                da_tam_nop_den_han=paid_by_deadline,
                so_nop_thieu_80=shortfall,
                tu_ngay=start_d,
                den_ngay=last_end,
                so_ngay=total_days_weighted,
                tien_cham_nop_80=total_tcn_80,
                ghi_chu=f"Tạm nộp thiếu {shortfall:,.0f} đ so với mốc 80% QTT TNDN năm {yr}",
            )
        )

    return checks


def calculate_tcn(
    transactions: Sequence[TmsTransaction],
    config: Optional[TcnConfig] = None,
    c2_is_negative: bool = True,
) -> TcnCalculationResult:
    """
    Chạy thuật toán tính Tiền Chậm Nộp theo nguyên tắc bù trừ nợ xa (FIFO) trên danh sách giao dịch đã làm sạch.
    """
    cfg = config or TcnConfig()
    result = TcnCalculationResult(config=cfg)

    # Nhóm giao dịch theo Tiểu mục
    by_tm: Dict[str, List[TmsTransaction]] = defaultdict(list)
    tms_tcn_booked: Dict[str, float] = defaultdict(float)

    for tx in transactions:
        if tx.giao_dich in INTERNAL_OFFSET_GD_CODES:
            continue
        by_tm[tx.tieu_muc].append(tx)
        # Ghi nhận số TCN đã hạch toán sẵn trên TMS (tiểu mục 4917, 4918, 4931, 4944) để đối chiếu
        if tx.tieu_muc in ("4917", "4918", "4931", "4944") and tx.giao_dich not in PAYMENT_GD_CODES:
            tms_tcn_booked[tx.tieu_muc] += _signed_ledger_amount(tx, c2_is_negative)

    for tm in sorted(by_tm.keys()):
        txs = by_tm[tm]
        if cfg.exclude_penalty_tm and tm in EXEMPT_TCN_TIEU_MUC:
            continue

        obligations: List[Dict] = []
        credits: List[Dict] = []
        tong_ps = 0.0
        tong_nop = 0.0

        for idx, tx in enumerate(txs):
            kind, amt, ev_date = _classify_event(tx, c2_is_negative)
            if amt <= 0:
                continue
            if kind == "OBLIGATION":
                eff_deadline = adjust_deadline_for_weekend(ev_date) if cfg.adjust_weekend_deadline else ev_date
                obligations.append({
                    "order": idx,
                    "tx": tx,
                    "amount": amt,
                    "remaining": amt,
                    "raw_deadline": ev_date,
                    "deadline": eff_deadline,
                })
                tong_ps += amt
            else:
                credits.append({
                    "order": idx,
                    "tx": tx,
                    "amount": amt,
                    "remaining": amt,
                    "date": ev_date,
                })
                tong_nop += amt

        # Sắp xếp FIFO chuẩn TOOL-KX_TCN: nợ xa trước (hannop tăng dần, rồi thứ tự dòng)
        obligations.sort(key=lambda o: (o["deadline"], o["order"]))
        credits.sort(key=lambda c: (c["date"], c["order"]))

        tm_tcn_total = 0.0
        tm_detail_count = 0

        # Bước 1: Đối trừ lần lượt từng khoản nộp / nộp thừa vào các khoản nợ xa nhất chưa tất toán
        for cred in credits:
            pay_date: datetime.date = cred["date"]
            if pay_date > cfg.cutoff_date:
                continue
            cred_tx: TmsTransaction = cred["tx"]

            for ob in obligations:
                if cred["remaining"] <= 1e-6:
                    break
                if ob["remaining"] <= 1e-6:
                    continue

                applied = min(ob["remaining"], cred["remaining"])
                ob["remaining"] -= applied
                cred["remaining"] -= applied

                ob_tx: TmsTransaction = ob["tx"]
                deadline: datetime.date = ob["deadline"]

                # Nếu nộp sau hạn nộp -> phát sinh tiền chậm nộp từ (deadline + 1 ngày) đến pay_date
                if pay_date > deadline:
                    start_d = deadline + datetime.timedelta(days=1)
                    segments = split_interest_segments(start_d, pay_date, cfg.use_historical_rates)
                    for seg_s, seg_e, seg_days, rate, seg_note in segments:
                        tcn_val = round(applied * seg_days * rate)
                        tm_tcn_total += tcn_val
                        tm_detail_count += 1
                        result.details.append(
                            TcnDetailRow(
                                tieu_muc=tm,
                                mo_ta=ob_tx.mo_ta,
                                giao_dich=ob_tx.giao_dich,
                                ky_thue=ob_tx.ky_thue,
                                so_phat_sinh=ob["amount"],
                                han_nop=deadline,
                                so_tien_da_nop=applied,
                                ngay_nop=pay_date,
                                giao_dich_bu_tru=cred_tx.giao_dich,
                                con_phai_nop=applied,
                                tu_ngay=seg_s,
                                den_ngay=seg_e,
                                so_ngay=seg_days,
                                ty_le_ngay=rate,
                                tien_cham_nop=tcn_val,
                                trang_thai="Đã nộp chậm",
                                ghi_chu=seg_note,
                                so_he_thong=ob_tx.so_he_thong,
                            )
                        )

        # Bước 2: Các khoản nợ vẫn còn số dư sau khi đối trừ hết chứng từ nộp -> tính TCN đến cutoff_date
        unpaid_tm = 0.0
        for ob in obligations:
            rem = round(ob["remaining"], 2)
            if rem <= 0:
                continue
            unpaid_tm += rem
            deadline = ob["deadline"]
            ob_tx = ob["tx"]
            if cfg.cutoff_date > deadline:
                start_d = deadline + datetime.timedelta(days=1)
                segments = split_interest_segments(start_d, cfg.cutoff_date, cfg.use_historical_rates)
                for seg_s, seg_e, seg_days, rate, seg_note in segments:
                    tcn_val = round(rem * seg_days * rate)
                    tm_tcn_total += tcn_val
                    tm_detail_count += 1
                    result.details.append(
                        TcnDetailRow(
                            tieu_muc=tm,
                            mo_ta=ob_tx.mo_ta,
                            giao_dich=ob_tx.giao_dich,
                            ky_thue=ob_tx.ky_thue,
                            so_phat_sinh=ob["amount"],
                            han_nop=deadline,
                            so_tien_da_nop=0.0,
                            ngay_nop=None,
                            giao_dich_bu_tru="",
                            con_phai_nop=rem,
                            tu_ngay=seg_s,
                            den_ngay=seg_e,
                            so_ngay=seg_days,
                            ty_le_ngay=rate,
                            tien_cham_nop=tcn_val,
                            trang_thai="Còn nợ đến ngày chốt",
                            ghi_chu=f"{seg_note} (tạm tính đến {cfg.cutoff_date.strftime('%d/%m/%Y')})",
                            so_he_thong=ob_tx.so_he_thong,
                        )
                    )

        # Tổng hợp tiểu mục & đối chiếu với TCN trên TMS
        tcn_tm_ref = TAX_TO_TCN_TIEU_MUC.get(tm, "")
        tms_booked_val = tms_tcn_booked.get(tcn_tm_ref, 0.0) if tcn_tm_ref else 0.0
        result.summaries.append(
            TcnSummaryByTm(
                tieu_muc=tm,
                ten_tieu_muc=TIEU_MUC_NAMES.get(tm, f"Tiểu mục {tm}"),
                tong_phat_sinh=tong_ps,
                tong_da_nop=tong_nop,
                du_cuoi_con_no=unpaid_tm,
                tcn_tu_tinh=tm_tcn_total,
                tieu_muc_tcn_tms=tcn_tm_ref,
                tcn_tren_tms=tms_booked_val,
                chenh_lech=tm_tcn_total - tms_booked_val if tcn_tm_ref else 0.0,
                so_dong_cham_nop=tm_detail_count,
            )
        )
        result.total_tcn += tm_tcn_total
        result.total_unpaid += unpaid_tm

    # Sắp xếp chi tiết theo Tiểu mục -> Hạn nộp -> Từ ngày -> Đến ngày
    result.details.sort(key=lambda d: (d.tieu_muc, d.han_nop, d.tu_ngay, d.den_ngay))

    # Kiểm tra tạm nộp 80% thuế TNDN (1052)
    if cfg.check_cit_80_rule and "1052" in by_tm:
        result.cit80_checks = _compute_cit_80_checks(by_tm["1052"], c2_is_negative, cfg)
        for chk in result.cit80_checks:
            if chk.so_nop_thieu_80 > 0:
                result.alerts.append(
                    f"TNDN năm {chk.nam}: Tạm nộp 4 quý thiếu {chk.so_nop_thieu_80:,.0f} đ so với mốc 80% QTT "
                    f"(TCN ước tính: {chk.tien_cham_nop_80:,.0f} đ)."
                )

    return result
