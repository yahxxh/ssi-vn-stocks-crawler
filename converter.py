"""
SSI FiinTrade XLSX → CSV Cleaner
=================================
Cấu trúc output:

  csv/
  └── <TICKER>/
      ├── raw/                              ← bản gốc (đơn vị VNĐ)
      │   ├── <TICKER>_BalanceSheet_*.csv
      │   ├── <TICKER>_IncomeStatement_*.csv
      │   └── <TICKER>_CashFlow_*.csv
      ├── <TICKER>_BalanceSheet_*.csv       ← đã convert sang tỉ đồng
      ├── <TICKER>_IncomeStatement_*.csv    ← đã convert sang tỉ đồng
      ├── <TICKER>_CashFlow_*.csv           ← đã convert sang tỉ đồng
      ├── <TICKER>_FinancialRatios_*.csv
      └── <TICKER>_CashDividend.csv

Cách dùng:
  python xlsx_to_csv.py                    # xử lý tất cả file trong downloads/
  python xlsx_to_csv.py path/to/file.xlsx  # xử lý 1 file cụ thể
"""

import os
import re
import sys
import glob
import pandas as pd


INPUT_DIR  = "downloads"
OUTPUT_DIR = "csv"

# Keywords nhận diện loại file từ tên
FINANCIAL_STATEMENTS = ("BalanceSheet", "IncomeStatement", "CashFlow")
FINANCIAL_RATIOS     = "FinancialRatios"


# ─────────────────────────────────────────────
# HELPERS
# ─────────────────────────────────────────────

def find_header_row(df_raw: pd.DataFrame) -> int:
    for i, row in df_raw.iterrows():
        non_empty = row.dropna().astype(str).str.strip().str.len().gt(0).sum()
        if non_empty >= 3:
            return i
    return 0


def find_footer_start(df_raw: pd.DataFrame, header_row: int) -> int:
    for i, row in df_raw.iterrows():
        if i <= header_row:
            continue
        row_str = " ".join(row.dropna().astype(str))
        if "Dữ liệu được cung cấp" in row_str or "fiintrade" in row_str.lower():
            return i
        if row.dropna().empty and i > header_row + 2:
            return i
    return len(df_raw)


def extract_ticker(basename: str) -> str:
    return basename.split("_")[0].upper()


def file_type(basename: str) -> str | None:
    """Trả về loại file: 'BalanceSheet' | 'IncomeStatement' | 'CashFlow' | 'FinancialRatios' | None"""
    for ft in FINANCIAL_STATEMENTS:
        if ft in basename:
            return ft
    if FINANCIAL_RATIOS in basename:
        return FINANCIAL_RATIOS
    return None


# ─────────────────────────────────────────────
# XỬ LÝ ĐẶC BIỆT: FinancialRatios (2-dòng → 1 dòng)
# ─────────────────────────────────────────────

def merge_financial_ratios(df: pd.DataFrame) -> pd.DataFrame:
    first_col = df.columns[0]
    result_rows = []
    rows = df.reset_index(drop=True)
    i = 0

    while i < len(rows):
        current = rows.iloc[i]
        label_val = str(current[first_col]).strip()
        rest_vals = current.iloc[1:].replace("nan", pd.NA).dropna()
        is_label_row = (len(rest_vals) == 0) and label_val and label_val.lower() != "nan"

        if is_label_row and (i + 1 < len(rows)):
            data_row = rows.iloc[i + 1].copy()
            data_row.iloc[0] = label_val
            result_rows.append(data_row)
            i += 2
        else:
            result_rows.append(current)
            i += 1

    df_merged = pd.DataFrame(result_rows).reset_index(drop=True)
    df_merged = df_merged.rename(columns={first_col: "Chỉ số"})

    cols = df_merged.columns.tolist()
    if len(cols) > 1 and not re.match(r"^\d{4}$", str(cols[1]).strip()):
        df_merged = df_merged.drop(columns=[cols[1]])

    return df_merged


# ─────────────────────────────────────────────
# CONVERT SANG TỶ ĐỒNG
# ─────────────────────────────────────────────

def convert_to_billion(df: pd.DataFrame) -> pd.DataFrame:
    """
    Chia tất cả cột số liệu (trừ cột đầu là tên chỉ tiêu) cho 10^9.
    Làm tròn về số nguyên. Các ô không parse được giữ nguyên giá trị gốc.
    """
    df_out = df.copy()

    for col in df_out.columns[1:]:
        original = df_out[col]
        numeric  = pd.to_numeric(original, errors="coerce")
        # Với mỗi ô: nếu parse được số thì chia 1e9 làm tròn, không thì giữ nguyên
        df_out[col] = [
            int(round(n / 1e9)) if pd.notna(n) else v
            for n, v in zip(numeric, original)
        ]

    return df_out


# ─────────────────────────────────────────────
# LƯU CSV
# ─────────────────────────────────────────────

def save_csv(df: pd.DataFrame, path: str) -> None:
    os.makedirs(os.path.dirname(path), exist_ok=True)
    df.to_csv(path, index=False, encoding="utf-8-sig")


# ─────────────────────────────────────────────
# HÀM CLEAN CHÍNH
# ─────────────────────────────────────────────

def clean_xlsx(filepath: str) -> list[str]:
    """
    Xử lý 1 file xlsx, trả về danh sách các path csv đã lưu.
    """
    basename = os.path.splitext(os.path.basename(filepath))[0]
    ticker   = extract_ticker(basename)
    ftype    = file_type(basename)

    # ── Đọc & cắt header/footer ──
    # Không dùng dtype=str trực tiếp vì một số cell type đặc biệt gây lỗi.
    # Đọc tự nhiên rồi convert từng cell sang str sau.
    df_raw = pd.read_excel(filepath, header=None)
    df_raw = df_raw.map(lambda x: str(x) if pd.notna(x) else pd.NA)
    header_row   = find_header_row(df_raw)
    footer_start = find_footer_start(df_raw, header_row)

    df_data = df_raw.iloc[header_row:footer_start].copy()
    df_data.columns = df_data.iloc[0].fillna("").astype(str).str.strip()
    df_data = df_data.iloc[1:].reset_index(drop=True)
    df_data = df_data.dropna(how="all", axis=1)
    df_data = df_data.dropna(how="all", axis=0)

    ticker_dir = os.path.join(OUTPUT_DIR, ticker)
    saved = []

    if ftype in FINANCIAL_STATEMENTS:
        # 1) Lưu bản gốc vào raw/
        raw_path = os.path.join(ticker_dir, "raw", f"{basename}.csv")
        save_csv(df_data, raw_path)
        saved.append(raw_path)

        # 2) Convert sang tỉ đồng, lưu vào thư mục ticker
        df_billion = convert_to_billion(df_data)
        main_path = os.path.join(ticker_dir, f"{basename}.csv")
        save_csv(df_billion, main_path)
        saved.append(main_path)

        rows, cols = df_data.shape
        print(
            f"  ✅ {basename}.xlsx\n"
            f"       raw  → csv/{ticker}/raw/{basename}.csv\n"
            f"       tỉ đ → csv/{ticker}/{basename}.csv  ({rows} dòng × {cols} cột)"
        )

    elif ftype == FINANCIAL_RATIOS:
        df_data = merge_financial_ratios(df_data)
        out_path = os.path.join(ticker_dir, f"{basename}.csv")
        save_csv(df_data, out_path)
        saved.append(out_path)

        rows, cols = df_data.shape
        print(f"  ✅ {basename}.xlsx  →  csv/{ticker}/{basename}.csv  ({rows} dòng × {cols} cột)")

    else:
        # CashDividend và các file khác
        out_path = os.path.join(ticker_dir, f"{basename}.csv")
        save_csv(df_data, out_path)
        saved.append(out_path)

        rows, cols = df_data.shape
        print(f"  ✅ {basename}.xlsx  →  csv/{ticker}/{basename}.csv  ({rows} dòng × {cols} cột)")

    return saved


# ─────────────────────────────────────────────
# BATCH
# ─────────────────────────────────────────────

def process_all(directory: str) -> list[str]:
    files = sorted(glob.glob(os.path.join(directory, "*.xlsx")))
    if not files:
        print(f"⚠️  Không tìm thấy file .xlsx trong '{directory}'")
        return []

    print(f"\n📂 Xử lý {len(files)} file từ '{directory}'...\n")
    all_saved = []
    errors = 0
    for f in files:
        try:
            all_saved.extend(clean_xlsx(f))
        except Exception as e:
            print(f"  ❌ {os.path.basename(f)}: {e}")
            errors += 1

    # Thống kê theo ticker
    tickers: dict[str, int] = {}
    for path in all_saved:
        parts = path.replace("\\", "/").split("/")
        t = parts[1] if len(parts) > 1 else "?"
        tickers[t] = tickers.get(t, 0) + 1

    print(f"\n📦 Hoàn thành: {len(files) - errors}/{len(files)} files → {len(all_saved)} CSVs")
    for t, count in sorted(tickers.items()):
        print(f"   📁 csv/{t}/  ({count} files)")
    return all_saved


# ─────────────────────────────────────────────
# ENTRY POINT
# ─────────────────────────────────────────────

if __name__ == "__main__":
    if len(sys.argv) > 1:
        target = sys.argv[1]
        if os.path.isfile(target):
            clean_xlsx(target)
        elif os.path.isdir(target):
            process_all(target)
        else:
            print(f"❌ Không tìm thấy: {target}")
    else:
        process_all(INPUT_DIR)