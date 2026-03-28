# SSI FiinTrade Financial Data Downloader

Tự động download và chuyển đổi báo cáo tài chính từ [fiin-fundamental.ssi.com.vn](https://fiin-fundamental.ssi.com.vn) cho các công ty niêm yết trên sàn chứng khoán Việt Nam.

## Setup

**Yêu cầu:** Python 3.10+

```bash
pip install -r requirements.txt
```

## Download báo cáo tài chính (`downloader.py`)

### Chạy

```bash
python downloader.py
```

Script sẽ download **5 loại báo cáo** cho mỗi mã cổ phiếu:

| # | Báo cáo | File |
|---|---------|------|
| 1 | Bảng cân đối kế toán | `<TICKER>_BalanceSheet_yearly_2026.xlsx` |
| 2 | Kết quả kinh doanh | `<TICKER>_IncomeStatement_yearly_2026.xlsx` |
| 3 | Lưu chuyển tiền tệ | `<TICKER>_CashFlow_yearly_2026.xlsx` |
| 4 | Chỉ số tài chính | `<TICKER>_FinancialRatios_yearly.xlsx` |
| 5 | Phân tích cổ tức | `<TICKER>_CashDividend.xlsx` |

Mặc định script download cho **200 mã cổ phiếu** được liệt kê trong danh sách `tickers`. Danh sách này bao gồm tất cả các công ty có **vốn hóa trên 1.000 tỷ VNĐ** tại thời điểm hiện tại. Ngoài ra còn có các mã bổ sung đã được comment out trong file, có thể bỏ comment để download thêm.

Để download cho một hoặc vài mã cụ thể, chỉnh phần `if __name__ == "__main__"`:

```python
# Download 1 loại báo cáo cho 1 mã
download_balance_sheet("VNM")

# Download toàn bộ 5 loại cho 1 mã
download_all("ACB")

# Download toàn bộ cho nhiều mã
download_all_for_tickers(["VNM", "ACB", "FPT"])
```

### Output

Tất cả file `.xlsx` được lưu vào thư mục `downloads/`.

### Ticker và Organ Code

API của FiinTrade sử dụng **Organ Code** (mã tổ chức) thay vì mã chứng khoán (ticker) để truy vấn dữ liệu. Đối với phần lớn các mã, organ code trùng với ticker (ví dụ: `VNM` → `VNM`, `FPT` → `FPT`). Tuy nhiên, nhiều mã có organ code khác biệt hoàn toàn, ví dụ:

| Ticker | Organ Code | Ghi chú |
|--------|------------|---------|
| `VHM` | `NHN` | Vinhomes |
| `VJC` | `VIETJET` | VietJet Air |
| `HVN` | `VNAIR` | Vietnam Airlines |
| `PLX` | `PETRO` | Petrolimex |
| `SAB` | `SBCO` | Sabeco |
| `FOX` | `FTEL` | FPT Telecom |
| `GVR` | `VNRG` | Tập đoàn Cao su |

File `downloader.py` chứa dict `TICKERS_TO_ORGAN_CODES` với mapping cho **200 mã đầu tiên** (tất cả các mã có organ code khác ticker). Nếu một ticker không có trong mapping, script sẽ tự động dùng chính ticker đó làm organ code. Khi thêm mã mới nằm ngoài 200 mã đã có mapping, cần kiểm tra xem organ code có khác ticker không — nếu có, thêm vào dict `TICKERS_TO_ORGAN_CODES`.

## Chuyển đổi XLSX sang CSV (`converter.py`)

### Chạy

```bash
# Xử lý tất cả file .xlsx trong thư mục downloads/
python converter.py

# Xử lý 1 file cụ thể
python converter.py downloads/VNM_BalanceSheet_yearly_2026.xlsx

# Xử lý tất cả file trong một thư mục khác
python converter.py path/to/directory/
```

### Output

File CSV được tổ chức theo cấu trúc:

```
csv/
└── <TICKER>/
    ├── raw/                                ← bản gốc (đơn vị VNĐ)
    │   ├── <TICKER>_BalanceSheet_*.csv
    │   ├── <TICKER>_IncomeStatement_*.csv
    │   └── <TICKER>_CashFlow_*.csv
    ├── <TICKER>_BalanceSheet_*.csv         ← đã convert sang tỉ đồng
    ├── <TICKER>_IncomeStatement_*.csv      ← đã convert sang tỉ đồng
    ├── <TICKER>_CashFlow_*.csv            ← đã convert sang tỉ đồng
    ├── <TICKER>_FinancialRatios_*.csv
    └── <TICKER>_CashDividend.csv
```

Cụ thể:

- **Balance Sheet, Income Statement, Cash Flow:** Được lưu 2 bản — bản gốc (đơn vị VNĐ) trong thư mục `raw/`, và bản đã quy đổi sang **tỉ đồng** ở thư mục gốc của ticker.
- **Financial Ratios:** Header 2 dòng được merge thành 1 dòng cho dễ xử lý. Lưu trực tiếp (không quy đổi đơn vị).
- **Cash Dividend:** Lưu trực tiếp, không xử lý đặc biệt.
