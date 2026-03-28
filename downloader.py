"""
SSI FiinTrade Downloader
========================
Tự động download 5 loại báo cáo tài chính từ fiin-fundamental.ssi.com.vn:
  1. Balance Sheet       - Bảng cân đối kế toán
  2. Income Statement    - Kết quả kinh doanh
  3. Cash Flow           - Lưu chuyển tiền tệ
  4. Financial Ratios    - Chỉ số tài chính
  5. Cash Dividend       - Phân tích cổ tức
"""

import os
import time
import requests

AUTH = {
    "X-Fiin-Seed":       "SEED",    
    "X-Fiin-Key":        "KEY",     
    "X-Fiin-User-ID":    "ID",      
    "X-Fiin-User-Token": "TOKEN",   
}

# ============================================================
# CẤU HÌNH MẶC ĐỊNH
# ============================================================

OUTPUT_DIR   = "downloads"
DELAY        = 1          # giây giữa các request, tránh rate limit
TIMEOUT      = 30

BASE_URL     = "https://fiin-fundamental.ssi.com.vn"

# Bộ chỉ số tài chính (tất cả ngành, bao gồm cả chỉ số đặc thù ngân hàng)
DEFAULT_RATIOS = [
    # Định giá
    "ryd21","ryd25","ryd26","ryd28","ryd14","ryd7","ryd30","rev","isa22",
    # Hiệu quả hoạt động
    "ryq27","ryq29","ryq25","ryq12","ryq14","ryq76","ryq3","ryq1","ryq2",
    "ryq77","ryq31","ryq91","ryq16","ryq18","ryq20","cashCycle",
    "ryq10","ryq6","ryq71",
    # Cấu trúc vốn & tăng trưởng
    "ryd11","ryd3",
    # Chất lượng tài sản (ngân hàng)
    "ryq44",    # Tỷ lệ nợ xấu (NPL)
    "ryq45",    # Tỷ lệ dự phòng / nợ xấu
    "ryq46",    # Chi phí tín dụng (Credit Cost)
    "ryq47",    # Tỷ lệ nợ nhóm 2
    "ryq48",    # Tỷ lệ bao phủ nợ xấu (LLR)
    # Thanh khoản & huy động (ngân hàng)
    "rtq50",    # LDR - Tỷ lệ cho vay / huy động
    "rtq51",    # CASA ratio
    "casa",     # CASA (tiền gửi không kỳ hạn)
    "nob151",   # NIM - Biên lãi thuần
    # Hiệu quả ngân hàng
    "ryq54",    # ROA ngân hàng
    "ryq55",    # ROE ngân hàng
    "ryq56",    # CIR - Tỷ lệ chi phí / thu nhập
    "ryq57",    # NII - Thu nhập lãi thuần
    "ryq58",    # Non-interest income
    "ryq59",    # Operating income
    "ryq60",    # Pre-provision profit
    "ryq61",    # CAR - Hệ số an toàn vốn
]

# ============================================================
# HEADERS (dùng chung)
# ============================================================

def _build_headers() -> dict:
    return {
        "User-Agent":      "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36",
        "Accept":          "application/json",
        "Accept-Language": "en-US,en;q=0.9",
        "Referer":         "https://iboard.ssi.com.vn/",
        "Content-Type":    "application/json",
        "Origin":          "https://iboard.ssi.com.vn",
        "Connection":      "keep-alive",
        "Sec-Fetch-Dest":  "empty",
        "Sec-Fetch-Mode":  "cors",
        "Sec-Fetch-Site":  "same-site",
        **AUTH,
    }

# ============================================================
# HÀM NỘI BỘ
# ============================================================

def _download(url: str, params: dict, filename: str) -> str:
    """Thực hiện GET request và lưu file .xlsx."""
    os.makedirs(OUTPUT_DIR, exist_ok=True)
    filepath = os.path.join(OUTPUT_DIR, filename)

    response = requests.get(url, headers=_build_headers(), params=params, timeout=TIMEOUT)
    response.raise_for_status()

    with open(filepath, "wb") as f:
        f.write(response.content)

    size_kb = len(response.content) / 1024
    print(f"  ✅ {filename} ({size_kb:.1f} kB)")
    return filepath

# ============================================================
# 5 HÀM DOWNLOAD CÔNG KHAI
# ============================================================

def download_balance_sheet(
    ticker: str,
    frequency: str = "yearly",
    number_of_periods: int = 15,
    latest_year: int = 2026,
    language: str = "vi",
) -> str:
    """Bảng cân đối kế toán."""
    organ_code = ticker if ticker not in TICKERS_TO_ORGAN_CODES else TICKERS_TO_ORGAN_CODES[ticker]
    params = {
        "language": language, "OrganCode": organ_code, "Skip": 0,
        "Frequency": frequency, "numberOfPeriod": number_of_periods,
        "latestYear": latest_year,
    }
    filename = f"{ticker}_BalanceSheet_{frequency}_{latest_year}.xlsx"
    return _download(f"{BASE_URL}/FinancialStatement/DownloadBalanceSheet", params, filename)


def download_income_statement(
    ticker: str,
    frequency: str = "yearly",
    number_of_periods: int = 15,
    latest_year: int = 2026,
    language: str = "vi",
) -> str:
    """Kết quả hoạt động kinh doanh."""
    organ_code = ticker if ticker not in TICKERS_TO_ORGAN_CODES else TICKERS_TO_ORGAN_CODES[ticker]
    params = {
        "language": language, "OrganCode": organ_code, "Skip": 0,
        "Frequency": frequency, "numberOfPeriod": number_of_periods,
        "latestYear": latest_year,
    }
    filename = f"{ticker}_IncomeStatement_{frequency}_{latest_year}.xlsx"
    return _download(f"{BASE_URL}/FinancialStatement/DownloadIncomeStatement", params, filename)


def download_cash_flow(
    ticker: str,
    frequency: str = "yearly",
    number_of_periods: int = 15,
    latest_year: int = 2026,
    language: str = "vi",
) -> str:
    """Lưu chuyển tiền tệ."""
    organ_code = ticker if ticker not in TICKERS_TO_ORGAN_CODES else TICKERS_TO_ORGAN_CODES[ticker]
    params = {
        "language": language, "OrganCode": organ_code, "Skip": 0,
        "Frequency": frequency, "numberOfPeriod": number_of_periods,
        "latestYear": latest_year,
    }
    filename = f"{ticker}_CashFlow_{frequency}_{latest_year}.xlsx"
    return _download(f"{BASE_URL}/FinancialStatement/DownloadCashFlow", params, filename)


def download_financial_ratios(
    ticker: str,
    frequency: str = "yearly",
    ratios: list[str] | None = None,
    timeline_from: str = "2012_5",
    timeline_to: str = "2026_5",
    compare_to_industry: bool = False,
    language: str = "vi",
) -> str:
    """Chỉ số tài chính (Financial Ratios)."""
    if ratios is None:
        ratios = DEFAULT_RATIOS

    organ_code = ticker if ticker not in TICKERS_TO_ORGAN_CODES else TICKERS_TO_ORGAN_CODES[ticker]

    # requests tự động serialize list thành ?Ratios=x&Ratios=y
    params = [
        ("language", language),
        ("OrganCode", organ_code),
        ("CompareToIndustry", str(compare_to_industry).lower()),
        ("Frequency", frequency),
        ("TimeLineFrom", timeline_from),
        ("TimeLineTo", timeline_to),
    ] + [("Ratios", r) for r in ratios]

    filename = f"{ticker}_FinancialRatios_{frequency}.xlsx"
    return _download(f"{BASE_URL}/FinancialAnalysis/DownloadFinancialRatio2", params, filename)


def download_cash_dividend(
    ticker: str,
    language: str = "vi",
) -> str:
    """Phân tích cổ tức tiền mặt."""
    organ_code = ticker if ticker not in TICKERS_TO_ORGAN_CODES else TICKERS_TO_ORGAN_CODES[ticker]

    params = {"language": language, "OrganCode": organ_code}
    filename = f"{ticker}_CashDividend.xlsx"
    return _download(f"{BASE_URL}/CashDividendAnalysis/DownloadAnalysis", params, filename)

# ============================================================
# HÀM TIỆN ÍCH: Download toàn bộ cho 1 mã
# ============================================================

def download_all(
    ticker: str,
    frequency: str = "yearly",
    number_of_periods: int = 15,
    latest_year: int = 2026,
) -> list[str]:
    """Download cả 5 loại báo cáo cho một mã cổ phiếu."""
    print(f"\n📂 [{ticker}] Bắt đầu download...")
    results = []
    tasks = [
        lambda: download_balance_sheet(ticker, frequency, number_of_periods, latest_year),
        lambda: download_income_statement(ticker, frequency, number_of_periods, latest_year),
        lambda: download_cash_flow(ticker, frequency, number_of_periods, latest_year),
        lambda: download_financial_ratios(ticker, frequency),
        lambda: download_cash_dividend(ticker),
    ]
    for task in tasks:
        try:
            results.append(task())
        except requests.HTTPError as e:
            print(f"  ❌ HTTP {e.response.status_code}: {e.request.url}")
        except Exception as e:
            print(f"  ❌ Lỗi: {e}")
        time.sleep(DELAY)

    print(f"  📦 {len(results)}/5 files thành công")
    return results


def download_all_for_tickers(tickers: list[str], **kwargs) -> dict[str, list[str]]:
    """Download toàn bộ báo cáo cho nhiều mã cổ phiếu."""
    results = {}
    for ticker in tickers:
        results[ticker] = download_all(ticker, **kwargs)
    print(f"\n✅ Xong: {sum(len(v) for v in results.values())} files cho {len(tickers)} mã")
    return results

# ============================================================
# CHẠY
# ============================================================

# CHỈ CÓ 200 TICKER ĐẦU TIÊN
TICKERS_TO_ORGAN_CODES = {
    "VHM": "NHN",
    "VGI": "VTGI",
    "MCH": "MSCC",
    "ACV": "ACVN",
    "BSR": "BSRC",
    "GVR": "VNRG",
    "LPB": "LVB",
    "TCX": "TCBS",
    "VJC": "VIETJET",
    "VCK": "VPBS",
    "KSF": "PTCOIN",
    "HVN": "VNAIR",
    "GEE": "GELEXTBD",
    "FOX": "FTEL",
    "MVN": "VNLINES",
    "VRE": "VRJSC",
    "SAB": "SBCO",
    "BCM": "BIDC",
    "MSR": "MSRC",
    "VPX": "ASIAS",
    "PLX": "PETRO",
    "SSB": "SEAB",
    "VEA": "VEAM",
    "POW": "PVPOWER",
    "GEX": "GELEX",
    "NVL": "NOVALAND",
    "GEL": "GELEXINFRAS",
    "VCI": "VCSC",
    "SSH": "10825",
    "FRT": "FPTR",
    "PGV": "GEN3",
    "CRV": "HUNGVIETTRA",
    "IDC": "IDICO",
    "VPI": "VPVICTO",
    "QNS": "QNSC",
    "TAL": "TASECOLAND",
    "MBS": "TLSC",
    "OIL": "PVOIL",
    "TCH": "HHSF",
    "F88": "2600948135",
    "SIP": "SGVRG",
    "CC1": "COC1",
    "VSF": "VNF2",
    "VTP": "VTPO",
    "PC1": "PCC1",
    "BAB": "NASB",
    "TIN": "CMFC",
    "SNZ": "SONA",
    "VBB": "VTTB",
    "HPA": "HPAGRI",
    "EVF": "EVNF",
    "MML": "MNSCORP",
    "BAF": "BAFVN",
    "DSE": "DNSE",
    "VNZ": "VNGC",
    "BWE": "BIWASE",
    "PAP": "PAPC",
    "FTS": "FPTS",
    "SJG": "SONGDA",
    "KOS": "KOSY",
    "TOS": "10729",
    "DTK": "VINACOMINPOWER",
    "AIG": "AIGASIA",
    "BVB": "GDB",
    "RGG": "DXMT",
    "HHV": "HAMADECO",
    "QTP": "QNTPC",
    "VGR": "VIPGP",
    "VGT": "VINATEX",
    "GEG": "GLEC",
    "TDM": "TDMWATER",
    "HND": "NDHP",
    "SEA": "SEAPRODEX",
    "VIF": "VINAFOR",
    "TVN": "VNSTEEL",
    "HNA": "HNHC",
    "SZC": "SIDC",
    "ACG": "ANCUONGWOOD",
    "SGP": "CSGC",
    "SCS": "SCSC",
    "SBH": "SBHEVN",
    "DPG": "DATPHUONG",
    "DVN": "VNPHARM",
    "DBD": "BIDIP",
    "DCV": "VNFM",
    "TID": "TINN",
    "MSH": "SHGC",
    "MIG": "MINC",
}

if __name__ == "__main__":
    tickers = [
        "VCB", "VHM", "BID", "VGI", "CTG", "TCB", "MBB", "VPB", "HPG", "GAS", "MCH", "ACV", "VPL", "BSR", "FPT", "VNM", "GVR", "HDB", "LPB", "ACB", "TCX", "MWG", "STB", "MSN", "VJC", "VCK", "KSF", "SHB", "HVN", "SSI", "GEE", "BVH", "FOX", "MVN", "VRE", "VIB", "SAB", "BCM", "MSR", "VPX", "PLX", "SSB", "TPB", "VEA", "EIB", "VIX", "POW", "REE", "PNJ", "MSB",
        "GMD", "GEX", "NVL", "GEL", "VCI", "OCB", "KDH", "KSV", "KBC", "SSH", "FRT", "PGV", "DCM", "VND", "HCM", "NAB", "PVS", "NVB", "DPM", "HAG", "VGC", "PVD", "ABB", "DGC", "SBT", "HUT", "CRV", "PVI", "IDC", "VPI", "DNH", "QNS", "PDR", "IDP", "DXG", "TAL", "MBS", "VEF", "OIL", "SHS", "TCH", "F88", "SJS", "KDC", "NLG", "VCG", "SIP", "CC1", "VSF", "DHG",
        "VHC", "CII", "LGC", "THD", "VTP", "PC1", "BAB", "TIN", "SNZ", "DIG", "VBB", "PHP", "HDG", "HPA", "EVF", "MML", "BAF", "BMP", "PVT", "HAH", "DSE", "VSH", "DGW", "CTR", "CEO", "VNZ", "NTP", "BWE", "PAP", "HSG", "CTD", "DBC", "VSC", "FTS", "VCR", "SJG", "VCF", "KOS", "IMP", "BSI", "PHR", "VAB", "ORS", "PGB", "NT2", "TOS", "DTK", "KLB", "AIG", "BVB",
        "RGG", "BHN", "CMG", "TMS", "HHV", "HNG", "VCS", "IJC", "MPC", "PAN", "ANV", "DHT", "QTP", "VGR", "NKG", "VGT", "GEG", "PDN", "TDM", "HND", "HT1", "CTS", "HHS", "SEA", "VIF", "TVN", "SCG", "HNA", "SZC", "ACG", "SGP", "SCS", "SBH", "PET", "DPG", "DVN", "BIC", "DBD", "SAS", "TLG", "CHP", "DCV", "SGB", "TID", "MSH", "VNR", "DCL", "MIG", "DDV", "VDS",
        # "DXS", "PTB", "TMP", "DTP", "DNW", "HDC", "DHB", "AVC", "TBD", "QCG", "VC3", "DSC", "PTI", "CRE", "DPR", "VUA", "SHP", "PPC", "NTC", "STG", "CMF", "DHC", "BWS", "AGR", "IPA", "TNG", "TSJ", "BFC", "AST", "PRT", "VFC", "CSV", "LSG", "CDN", "TVS", "NAF", "BMS", "VLC", "MCM", "TRA", "TDP", "DVP", "AAA", "LIC", "DNP", "SCR", "VVS", "PGS", "TV2", "TCM",
        # "BMI", "VPD", "C4G", "FIC", "FMC", "KHG", "SAM", "RTB", "HHC", "PXL", "BGE", "SHI", "HGM", "NCT", "PHS", "CQN", "PGD", "ASM", "SGT", "PRE", "TBC", "BCG", "AGX", "PGI", "TTA", "LDW", "TRC", "AGG", "ITA", "VLB", "LIX", "DRC", "GDA", "VFS", "DCF", "PPH", "VFG", "RAL", "FCN", "STK", "ABI", "LCG", "ELC", "DMC", "HTM", "NTL", "VCP", "BRR", "LAS", "AAS",
        # "YEG", "VGV", "SWC", "BVS", "IDI", "KSB", "PLC", "TLP", "VGG", "NBB", "TTD", "PAC", "VIW", "ND2", "VOS", "SZG", "HBC", "VIT", "SGN", "CTF", "PMW", "SVC", "TRV", "SBA", "MVB", "APF", "PAT", "HPW", "VAV", "MVC", "TNH", "BCF", "MZG", "SLS", "PVP", "CMM", "HQC", "LLM", "GTD", "SBM", "IFS", "VTZ", "BHA", "ASG", "HTG", "SRC", "MTA", "HRC", "SID", "PVC",
        # "DNA", "CKG", "LHC", "FIT", "DSP", "HPX", "CTI", "OPC", "VGS", "SEB", "NET", "S4A", "SBB", "LHG", "CLC", "TIG", "BVL", "BSA", "SZL", "TDC", "GIL", "EVG", "DHD", "THG", "APH", "VSN", "VEC", "HPI", "VDP", "DRG", "GHC", "QNP", "HWS", "ACC", "TIX", "CLX", "APG", "NSC", "NCG", "SZB", "LBM", "CSM", "TIP", "HAN", "HAC", "VES", "FOC", "ALC", "HLB", "DP3",
        # "MIE", "PMC", "SMB", "AGP", "TMG", "NNC", "HHP", "D2D", "NHH", "CDC", "ITC", "GMA", "HAX", "POM", "L18", "INN", "CRC", "IDV", "DTD", "OCH", "ISH", "BSG", "VLW", "SGR", "G36", "ABW", "NDC", "TTF", "SII", "PEG", "TCI", "CLL", "TV1", "TCL", "BMJ",
    ]

    # --- Download 1 loại báo cáo ---
    # download_balance_sheet("VNM")
    # download_income_statement("VNM")
    # download_cash_flow("VNM")
    # download_financial_ratios("ACB")
    # download_cash_dividend("VNM")

    # --- Download toàn bộ 5 loại cho 1 mã ---
    # download_all("ACB")

    # --- Download toàn bộ cho nhiều mã ---
    download_all_for_tickers(tickers)