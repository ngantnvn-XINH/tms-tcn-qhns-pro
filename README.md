# TOOL-KX_TCN & QHNS Pro (v1.0)

Ứng dụng Desktop viết lại hoàn chỉnh công cụ **TOOL-KX_TCN** (Kết xuất Sổ Tổng Quan TMS & Tính Tiền Chậm Nộp) bằng **Python hiện đại** (Unicode chuẩn, không phụ thuộc VB6 / OCX 32-bit / Microsoft Access / Excel COM / font VNI), đồng thời **tích hợp đầy đủ phân hệ Quan Hệ Ngân Sách (`QHNS` + `DoiChieu_QHNS` + `TQ_CQT_Khac`) đúng chuẩn mẫu `tax_xml_to_excel`**.

## Tính năng chính

### 1. Tab 1 — Kết xuất Sổ Tổng Quan TMS & Tính Tiền Chậm Nộp
- Đọc đa định dạng file Sổ Tổng Quan xuất từ TMS: `.xlsx`, `.xls` (BIFF 97-2003), XML SpreadsheetML, HTML đổi đuôi `.xls`, CSV/TSV.
- Tự động lọc theo **Mã Cơ quan thuế**, **Tiểu mục**, và khoảng **Hạn nộp**.
- Tự động làm sạch dữ liệu TMS: loại bỏ bút toán bù trừ nội bộ (`BT`, `HB`), loại bỏ cặp hủy chứng từ (`HC` theo `sochungtubutru`), phát hiện và đánh dấu **Hạch toán chậm (`HT chậm`)**.
- 2 chế độ kết xuất Excel **đúng nguyên bản mẫu 2 vế song song của phần mềm gốc `TOOL-KX_TCN` — tách mỗi Tiểu mục thành 1 sheet riêng (`1001`, `1052`, `1701`, `2862`, `4254`, `4917`, `4931`...) với đúng 17 cột `A..Q` (Trái: Phát sinh nền vàng | Phải: Đã nộp nền xanh ngọc | Cột `P`: Lũy kế công thức sống ẩn số 0 để nhìn cực thoáng):**
  1. **Kết xuất theo Ngày hạch toán** (mỗi Tiểu mục 1 sheet riêng sắp theo Ngày HT).
  2. **Kết xuất theo Hạn nộp & Bảng tính TCN** (mỗi Tiểu mục 1 sheet riêng sắp theo Hạn nộp & Ngày nộp tiền + kèm `Bang_tinh_TCN`, `TongHop_TCN_TheoTM`, `KiemTra_TamNop_80_TNDN`).

### 2. Tab 2 — Tính Tiền Chậm Nộp theo Bảng kê Excel
- Hỗ trợ nạp file Excel bảng kê nghĩa vụ & chứng từ nộp tiền (cả kiểu 1 cột số tiền và 2 cột `Số phát sinh` / `Số tiền đã nộp`), kèm nút **Tạo file mẫu Bảng kê (`.xlsx`)**.
- Thuật toán tính TCN theo **nguyên tắc bù trừ nợ xa trước (FIFO)**:
  - Tự động bù trừ số nộp thừa / còn khấu trừ kỳ trước sang nghĩa vụ phát sinh kỳ sau.
  - Tự động tách chặng tỷ lệ tính TCN theo quy định pháp luật qua từng thời kỳ:
    - Trước `01/01/2015`: `0,05%/ngày` (≤ 90 ngày), `0,07%/ngày` (> 90 ngày) *(Luật 21/2012/QH13)*.
    - `01/01/2015` – `30/06/2016`: `0,05%/ngày` *(Luật 71/2014/QH14)*.
    - Từ `01/07/2016` đến nay: `0,03%/ngày` *(Luật 106/2016/QH13, Luật QLT 38/2019/QH14, Luật 56/2024/QH15)*.
  - Tùy chọn điều chỉnh hạn nộp rơi vào Thứ 7 / Chủ nhật theo **Điều 86 Thông tư 80/2021/TT-BTC**.
  - Tự động loại trừ tiểu mục phạt / tiền chậm nộp (`4254`, `4268`, `4272`, `4917`, `4918`, `4931`, `4944`).
  - Kiểm tra mốc **tạm nộp 80% thuế TNDN 4 quý** theo **Nghị định 91/2022/NĐ-CP**.
  - Toàn bộ cột `Số ngày`, `Tiền chậm nộp`, `Tổng cộng` trong Excel đều là **công thức Excel sống**.

### 3. Tab 3 — Quan Hệ Ngân Sách (Chuẩn mẫu `tax_xml_to_excel`)
- **`QHNS` (Biểu vào Biên bản kiểm tra):** 5 nhóm sắc thuế (`1. Thuế GTGT` + vãng lai, `2. Thuế TNDN`, `3. Thuế TNCN`, `4. Thuế nhà thầu` + GTGT/TNDN, `5. Lệ phí môn bài`), 8 dòng/năm, không ghi nhận nộp thừa kỳ trước vào Biên bản, không cộng trùng `C2 + TK/QT`.
- **`DoiChieu_QHNS`:** Đối chiếu khớp tuyệt đối **0 đồng chênh lệch** với Sổ Tổng Quan TMS cho **tất cả tiểu mục** (gồm cả tiểu mục ngoài Biên bản như `1004`, `1015`, `4254`, `4268`, `4917`, `4918`, `4931`, `4944`...).
- **`TQ_CQT_Khac`:** Tự động tách riêng giao dịch tại CQT khác CQT quản lý, bảo toàn ngoại lệ nghiệp vụ TNCN phân bổ (`PP`) và quy tắc `PP` Tháng 12/2022.
- Hỗ trợ ghép thêm Sổ Tổng Quan Thuế Nhà Thầu (`TQ_NTNN`) và doanh nghiệp **lệch kỳ tài chính** (`Tháng đầu năm TC = 1..12`).
- Tùy chọn linh hoạt xử lý số nộp thừa đầu kỳ (`< 0`), đảm bảo đồng nhất 100% giữa xuất gộp nhiều năm và xuất từng năm lẻ.
- Nút **XUẤT TRỌN GÓI (TMS + TCN + QHNS)** cho phép xuất tất cả các phân hệ vào **01 file Excel duy nhất**.

### 4. Tab 4 — Theo dõi Kỳ hạch toán & Số đã nộp theo từng Kỳ phát sinh (`TheoDoi_NopTheoKy`)
- Đối chiếu trực tiếp từng cặp **(Sắc thuế / Tiểu mục × Kỳ phát sinh)**: hiển thị **Kỳ HT phát sinh (`MM/YYYY`)**, **Ngày HT phát sinh**, **Hạn nộp**, **Số phát sinh**, **Kỳ HT nộp tiền tương ứng (`MM/YYYY`)**, **Chi tiết ngày HT nộp tiền & ký hiệu GD**, **Số tiền đã nộp tương ứng kỳ**, và **Còn phải nộp / (Nộp thừa)** bằng công thức Excel sống.
- Tự động ghép đầy đủ chứng từ nộp vào tháng 1–3 năm sau cho kỳ tháng 12 / quý 4 / quyết toán năm trước để nhận diện chính xác kỳ nào đã nộp đủ, nộp chậm bao nhiêu ngày, nộp thiếu, chưa nộp tiền, nộp thừa hay thiếu tờ khai trên Sổ TQ.
- Tự động đính kèm sheet **`TheoDoi_NopTheoKy`** khi bấm **Xuất Excel QHNS**, **Xuất trọn gói**, hoặc xuất riêng ngay trên Tab 4.

## Hướng dẫn cài đặt & chạy

```bash
pip install -r requirements.txt
python app.py
```

Hoặc nhấp đúp trực tiếp file `run.bat` trên Windows.

## Chạy kiểm thử tự động

```bash
python -m unittest test_app.py -v
```
