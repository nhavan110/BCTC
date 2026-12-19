"""
Lấy BÁO CÁO TÀI CHÍNH ĐẦY ĐỦ theo NĂM hoặc theo QUÝ (Cân đối kế toán / Kết
quả kinh doanh / Lưu chuyển tiền tệ) của một hoặc nhiều mã chứng khoán trực
tiếp từ Vietcap IQ API (không cần vnstock hay API key), sắp xếp thứ tự khoản
mục theo chuẩn VAS/TT200 trong statement_forms.csv nhưng giữ nguyên tên khoản
mục tiếng Việt (titleVi) để không làm hỏng công thức Excel đang dò theo tên.

Với MỌI công ty script lấy thêm phần THUYẾT MINH (section=NOTE; ngân hàng có
mã nob*: nhóm nợ, tiền gửi không kỳ hạn, CAR...; loại hình khác có mã riêng) ghi ra
<MÃ>[_Q]_note.csv -> merge_financials.py đưa vào sheet `note`. Mỗi dòng của
sheet `note` có dạng "<tên tiếng Việt> [mã]", vd "Chứng khoán kinh doanh [nob152]" để công thức dò
theo MÃ (ổn định) thay vì theo tên.

Chạy:
    python fetch_full_financials.py                         # tất cả mã trong financials/, period=year
    python fetch_full_financials.py HPG                      # 1 mã, period=year
    python fetch_full_financials.py HPG,TCB,FPT,PNJ           # nhiều mã, period=year
    python fetch_full_financials.py HPG,TCB,FPT,PNJ quarter   # nhiều mã, period=quarter
    python fetch_full_financials.py HPG,TCB,FPT,PNJ both      # lấy cả năm và quý trong 1 lần gọi API
    python fetch_full_financials.py "" auto                  # tự đọc thư mục financials/<MÃ>/ để biết có năm/quý hay không
"""

import csv
import json
import os
import re
import sys
import time
import urllib.error
import urllib.request
import pandas as pd

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
DEFAULT_SYMBOLS = ["HPG"]
OUTPUT_DIR = os.path.join(SCRIPT_DIR, "financials")
STATEMENT_FORMS_PATH = os.path.join(SCRIPT_DIR, "statement_forms.csv")

VCI_IQ_BASE = "https://iq.vietcap.com.vn/api/iq-insight-service/v1/company"
VCI_HEADERS = {
    "Origin": "https://trading.vietcap.com.vn/",
    "Referer": "https://trading.vietcap.com.vn/",
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36",
    "Accept": "application/json",
}

PERIOD_FILE_SUFFIX = {"year": "", "quarter": "_Q"}

REQUEST_DELAY_SECONDS = 3.0
MAX_RETRIES = 3
RETRY_BACKOFF = (3, 10, 30)
TIMEOUT_SECONDS = 20

STATEMENTS = {
    "balance_sheet": ("BALANCE_SHEET", "BS"),
    "income_statement": ("INCOME_STATEMENT", "IS"),
    "cash_flow": ("CASH_FLOW", "CF"),
}

# Thuyết minh (lấy cho mọi loại hình doanh nghiệp). Nhãn file/sheet = "note".
NOTE_SECTION = "NOTE"
NOTE_LABEL = "note"
_NOTE_FIELD_RE = re.compile(r"no[a-z]\d+", re.IGNORECASE)

# Nhãn dự phòng khi endpoint /metrics không trả titleVi cho mã thuyết minh.
# Nguồn: repo dlck-vn (etl/ratios_normalize.py): NPL = (nob42+nob43+nob44)/dư nợ cho vay,
# CASA = nob66/nob65, CAR = nob151. Việc nob42/43/44 lần lượt là nhóm 3/4/5 là SUY RA
# từ thứ tự -- chỉ có TỔNG của ba mã được dlck-vn đối chiếu (khớp 0,0000 %).
KNOWN_NOTE_LABELS = {
    "nob42": "Nợ xấu - thành phần 1 (nhóm 3, suy ra từ dlck-vn)",
    "nob43": "Nợ xấu - thành phần 2 (nhóm 4, suy ra từ dlck-vn)",
    "nob44": "Nợ xấu - thành phần 3 (nhóm 5, suy ra từ dlck-vn)",
    "nob65": "Tiền gửi của khách hàng",
    "nob66": "Tiền gửi không kỳ hạn",
    "nob151": "Hệ số an toàn vốn (CAR)",
}


def _load_statement_forms(path: str) -> dict:
    """Đọc statement_forms.csv -> {(com_type, statement_type): {metric_code: position}}."""
    pos_map = {}
    if not os.path.exists(path):
        print(f"CẢNH BÁO: Không tìm thấy {path} -> giữ nguyên thứ tự gốc từ API.")
        return pos_map

    with open(path, encoding="utf-8-sig", newline="") as f:
        for row in csv.DictReader(f):
            ct = (row.get("com_type") or "").strip().upper()
            st = (row.get("statement_type") or "").strip().upper()
            code = (row.get("metric_code") or "").strip().lower()
            pos = row.get("position")
            if ct and st and code and pos:
                pos_map.setdefault((ct, st), {})[code] = int(pos)
    return pos_map


def _http_get_json(url: str) -> dict:
    last_err = None
    for attempt in range(1, MAX_RETRIES + 1):
        try:
            req = urllib.request.Request(url, headers=VCI_HEADERS)
            with urllib.request.urlopen(req, timeout=TIMEOUT_SECONDS) as resp:
                data = json.loads(resp.read().decode("utf-8"))
            if not isinstance(data, dict) or not data.get("successful"):
                raise RuntimeError(f"API trả về không hợp lệ cho {url}: {str(data)[:200]}")
            return data.get("data") or {}
        except urllib.error.HTTPError as e:
            last_err = e
            if e.code in (429, 500, 502, 503, 504) and attempt < MAX_RETRIES:
                wait = RETRY_BACKOFF[min(attempt - 1, len(RETRY_BACKOFF) - 1)]
                print(f"  HTTP {e.code} ở {url} (lần {attempt}/{MAX_RETRIES}). Chờ {wait}s...")
                time.sleep(wait)
                continue
            raise
        except Exception as e:
            last_err = e
            if attempt < MAX_RETRIES:
                wait = RETRY_BACKOFF[min(attempt - 1, len(RETRY_BACKOFF) - 1)]
                print(f"  Lỗi kết nối ở {url} ({e}) (lần {attempt}/{MAX_RETRIES}). Chờ {wait}s...")
                time.sleep(wait)
                continue
            raise
    raise last_err


def _detect_com_type(metrics_data: dict) -> str:
    """Tự động nhận diện loại hình doanh nghiệp (CT/NH/CK/BH) từ mã chỉ tiêu."""
    fields = set()
    for sec in ("BALANCE_SHEET", "INCOME_STATEMENT", "CASH_FLOW"):
        for item in metrics_data.get(sec) or []:
            f = (item.get("field") or "").strip().lower()
            if f:
                fields.add(f)

    counts = {
        "NH": sum(1 for f in fields if len(f) >= 3 and f[:2] in ("bs", "is", "cf") and f[2] == "b"),
        "CK": sum(1 for f in fields if len(f) >= 3 and f[:2] in ("bs", "is", "cf") and f[2] == "s"),
        "BH": sum(1 for f in fields if len(f) >= 3 and f[:2] in ("bs", "is", "cf") and f[2] == "i"),
    }
    best_ct, best_n = max(counts.items(), key=lambda kv: kv[1])
    return best_ct if best_n >= 10 else "CT"


def _sort_metrics(items: list, pos_lookup: dict) -> list:
    """Sắp xếp danh sách metric theo position chuẩn VAS/TT200 trong statement_forms.csv.
    Metric không có trong CSV sẽ được xếp ngay sau parent của nó (nếu có) hoặc xuống cuối."""
    clean = [x for x in items if x.get("field") and x.get("titleVi")]
    if not pos_lookup:
        return clean

    def sort_key(idx_item):
        idx, item = idx_item
        code = item["field"].strip().lower()
        if code in pos_lookup:
            return (0, pos_lookup[code], 0, idx)
        parent = (item.get("parent") or "").strip().lower()
        if parent in pos_lookup:
            return (0, pos_lookup[parent], 1, idx)
        return (1, idx, 0, idx)

    return [item for _, item in sorted(enumerate(clean), key=sort_key)]


def _build_dataframe(sorted_metrics: list, records: list, is_quarter: bool) -> pd.DataFrame:
    """Chuyển list bản ghi năm/quý từ Vietcap thành DataFrame với cột 'item' + các cột kỳ."""
    period_map = {}
    for rec in records or []:
        if not isinstance(rec, dict):
            continue
        yr = rec.get("yearReport")
        lr = rec.get("lengthReport") if "lengthReport" in rec else rec.get("quarterReport")
        if not isinstance(yr, int) or isinstance(yr, bool):
            continue
        if is_quarter:
            if lr not in (1, 2, 3, 4):
                continue
            label = f"{yr}-Q{lr}"
            sort_k = (yr, lr)
        else:
            if lr != 5:
                continue
            label = str(yr)
            sort_k = (yr, 0)
        if label in period_map:
            print(f"  CẢNH BÁO: trùng bản ghi kỳ {label} — giữ bản ghi mới hơn.")
        period_map[label] = (sort_k, rec)

    if not period_map:
        return pd.DataFrame(columns=["item"])

    sorted_periods = [k for k, _ in sorted(period_map.items(), key=lambda kv: kv[1][0])]

    rows = []
    for m in sorted_metrics:
        field = m["field"].strip()
        field_lower = field.lower()
        row = {"item": str(m["titleVi"]).strip()}
        for p in sorted_periods:
            rec = period_map[p][1]
            val = rec.get(field)
            if val is None and field_lower != field:
                val = rec.get(field_lower)
            row[p] = val
        rows.append(row)

    return pd.DataFrame(rows, columns=["item"] + sorted_periods)


def _note_code_key(code: str):
    m = re.fullmatch(r"([a-z]+)(\d+)", code.lower())
    return (m.group(1), int(m.group(2))) if m else (code.lower(), 0)


def _note_label(field: str, title: str) -> str:
    """Nhãn dòng của sheet note: '<tên tiếng Việt> [mã]' (hoặc '[mã]' nếu không có tên)."""
    code = field.strip().lower()
    title = (title or "").strip() or KNOWN_NOTE_LABELS.get(code, "")
    return f"{title} [{code}]" if title else f"[{code}]"


def _note_metrics(metrics_data: dict, records: list) -> list:
    """Danh sách mã thuyết minh: ưu tiên endpoint /metrics (có tên tiếng Việt), rồi bổ sung
    mọi mã nob*/no* có trong dữ liệu mà /metrics không liệt kê (để không sót)."""
    out, seen = [], set()
    for item in metrics_data.get(NOTE_SECTION) or []:
        field = (item.get("field") or "").strip()
        if not field or field.lower() in seen:
            continue
        seen.add(field.lower())
        out.append({"field": field, "titleVi": _note_label(field, item.get("titleVi"))})
    extra = set()
    for rec in records or []:
        if not isinstance(rec, dict):
            continue
        for key in rec:
            if _NOTE_FIELD_RE.fullmatch(str(key)) and str(key).lower() not in seen:
                extra.add(str(key))
    for field in sorted(extra, key=_note_code_key):
        seen.add(field.lower())
        out.append({"field": field, "titleVi": _note_label(field, "")})
    return out


def _drop_empty_rows(df: pd.DataFrame) -> pd.DataFrame:
    """Bỏ các dòng không có số ở kỳ nào (thuyết minh có hàng trăm mã, mỗi ngân hàng chỉ dùng một phần)."""
    if df.empty or len(df.columns) <= 1:
        return df
    return df[df.drop(columns=["item"]).notna().any(axis=1)].reset_index(drop=True)


def _fetch_note(symbol: str, periods: list, metrics_data: dict) -> dict:
    """Lấy thuyết minh (NOTE) của 1 ngân hàng. Trả về {period: DataFrame}."""
    print(f"  -> Đang lấy thuyết minh ({NOTE_LABEL}) cho {symbol}...")
    note_data = _http_get_json(f"{VCI_IQ_BASE}/{symbol}/financial-statement?section={NOTE_SECTION}")
    out = {}
    for p in periods:
        is_q = (p == "quarter")
        recs = note_data.get("quarters" if is_q else "years") or []
        df = _drop_empty_rows(_build_dataframe(_note_metrics(metrics_data, recs), recs, is_quarter=is_q))
        if not df.empty and len(df.columns) > 1:
            out[p] = df
        else:
            print(f"  CẢNH BÁO: {symbol}/{NOTE_LABEL} ({p}) không có dữ liệu kỳ.")
    return out


def fetch_symbol(symbol: str, periods: list, statement_forms: dict, is_last_symbol: bool = False) -> dict:
    """Lấy metrics + dữ liệu 3 báo cáo cho 1 mã. Trả về {period: {label: DataFrame}}."""
    metrics_url = f"{VCI_IQ_BASE}/{symbol}/financial-statement/metrics"
    print(f"  -> Đang lấy danh mục chỉ tiêu (metrics) cho {symbol}...")
    metrics_data = _http_get_json(metrics_url)
    time.sleep(REQUEST_DELAY_SECONDS)

    com_type = _detect_com_type(metrics_data)
    print(f"  -> Loại hình doanh nghiệp nhận diện: {com_type}")

    results = {p: {} for p in periods}
    for label, (section, st_code) in STATEMENTS.items():
        try:
            print(f"  -> Đang lấy {label} cho {symbol}...")
            stmt_url = f"{VCI_IQ_BASE}/{symbol}/financial-statement?section={section}"
            stmt_data = _http_get_json(stmt_url)

            pos_lookup = statement_forms.get((com_type, st_code), {})
            sorted_metrics = _sort_metrics(metrics_data.get(section) or [], pos_lookup)

            for p in periods:
                is_q = (p == "quarter")
                recs = stmt_data.get("quarters" if is_q else "years") or []
                df = _build_dataframe(sorted_metrics, recs, is_quarter=is_q)
                if not df.empty and len(df.columns) > 1:
                    results[p][label] = df
                else:
                    print(f"  CẢNH BÁO: {symbol}/{label} ({p}) không có dữ liệu kỳ.")
        except Exception as e:
            print(f"  LỖI khi lấy {label} cho {symbol}: {e}")
        finally:
            time.sleep(REQUEST_DELAY_SECONDS)

    # Thuyết minh BCTC: lấy cho MỌI loại hình (CT/NH/CK/BH) -> sheet `note` (vị trí thứ 4 trong Excel).
    try:
        for p, df in _fetch_note(symbol, periods, metrics_data).items():
            results[p][NOTE_LABEL] = df
    except Exception as e:
        print(f"  LỖI khi lấy {NOTE_LABEL} cho {symbol}: {e}")
    finally:
        if not is_last_symbol:
            time.sleep(REQUEST_DELAY_SECONDS)

    return results


def _resolve_symbols() -> list:
    if len(sys.argv) > 1 and sys.argv[1].strip():
        return [s.strip().upper() for s in sys.argv[1].split(",") if s.strip()]
    if os.path.isdir(OUTPUT_DIR):
        found = sorted(
            d for d in os.listdir(OUTPUT_DIR)
            if os.path.isdir(os.path.join(OUTPUT_DIR, d))
        )
        if found:
            return found
    return DEFAULT_SYMBOLS


def _periods_for_symbol(symbol: str, period_arg: str) -> list:
    if period_arg == "both":
        return ["year", "quarter"]
    if period_arg == "auto":
        sym_dir = os.path.join(OUTPUT_DIR, symbol)
        periods = []
        if os.path.exists(os.path.join(sym_dir, f"{symbol}.xlsx")):
            periods.append("year")
        if os.path.exists(os.path.join(sym_dir, f"{symbol}_Q.xlsx")):
            periods.append("quarter")
        return periods or ["year"]
    return [period_arg]


def main():
    symbols = _resolve_symbols()

    period_arg = sys.argv[2].strip().lower() if len(sys.argv) > 2 else "auto"
    if period_arg not in ("year", "quarter", "both", "auto"):
        print(f"Tham số period không hợp lệ: '{period_arg}'. Chỉ chấp nhận 'year', 'quarter', 'both' hoặc 'auto'.")
        sys.exit(1)

    statement_forms = _load_statement_forms(STATEMENT_FORMS_PATH)
    any_success = False

    for idx, symbol in enumerate(symbols):
        periods = _periods_for_symbol(symbol, period_arg)
        print(f"\n=== Mã {symbol} ({', '.join(periods)}) ===")
        out_dir = os.path.join(OUTPUT_DIR, symbol)
        os.makedirs(out_dir, exist_ok=True)

        try:
            by_period = fetch_symbol(
                symbol, periods, statement_forms, is_last_symbol=(idx == len(symbols) - 1)
            )
        except Exception as e:
            import traceback
            print(f"Lỗi khi gọi API Vietcap IQ cho {symbol}: {e}")
            traceback.print_exc()
            continue

        for p in periods:
            file_suffix = PERIOD_FILE_SUFFIX[p]
            statements = by_period.get(p) or {}
            for label, df in statements.items():
                out_path = os.path.join(out_dir, f"{symbol}{file_suffix}_{label}.csv")
                df.to_csv(out_path, index=False, encoding="utf-8-sig")
                print(f"  Đã ghi {out_path}  (shape={df.shape})")
                any_success = True

    if not any_success:
        print("\nKhông lấy được dữ liệu cho bất kỳ mã nào.")
        sys.exit(1)

    print(f"\nHoàn tất. Dữ liệu nằm trong thư mục '{OUTPUT_DIR}/<MÃ>/'.")


if __name__ == "__main__":
    main()
