"""
Gộp 3 file CSV (balance_sheet, income_statement, cash_flow) + note (thuyết minh) của mỗi mã trong
thư mục financials/<MÃ>/ thành 1 file Excel financials/<MÃ>/<MÃ>.xlsx
với 3 sheet cùng tên.

Cách gộp dữ liệu qua thời gian (để không mất các năm cũ khi vnstock chỉ trả
về vài năm gần nhất mỗi lần fetch):
    - Dữ liệu mới được đối chiếu với dữ liệu cũ đã có trong file Excel theo
      cột "item" (tên khoản mục). Khi so khớp, KHÔNG phân biệt hoa/thường và
      bỏ qua khoảng trắng thừa; mọi khác biệt khác đều coi là KHÔNG khớp.
    - Nếu "item" KHỚP với 1 dòng đã có -> merge các cột kỳ mới vào dòng đó
      (đè giá trị nếu kỳ đã tồn tại, thêm cột nếu là kỳ mới) -> qua nhiều
      lần chạy sẽ tích luỹ dữ liệu nhiều năm/quý. Giá trị mới rỗng (NaN)
      không đè lên số cũ.
    - Nếu "item" KHÔNG KHỚP -> thêm nguyên dòng đó từ dữ liệu mới thành 1
      dòng MỚI ở CUỐI sheet (không chèn giữa để không làm lệch địa chỉ ô mà
      các sheet công thức tự tạo đang tham chiếu). Dòng cũ giữ nguyên. Script
      in cảnh báo kèm gợi ý "có thể là đổi tên của ..." để đối chiếu thủ công.
    - Tên khoản mục trùng nhau trong cùng 1 báo cáo được ghép theo thứ tự
      xuất hiện (dòng trùng thứ n bên mới ghép với dòng trùng thứ n bên cũ).
    - Nếu file Excel chưa tồn tại (lần chạy đầu tiên) -> dùng toàn bộ CSV
      hiện tại làm dữ liệu nền ban đầu.

Ngân hàng: các dòng nhóm nợ / KDBĐS / tiền gửi theo kỳ hạn (khai báo ở bank_note_map.json, khoá
"balance_sheet_layout") nằm ngay trong balance_sheet, dưới "Cho vay khách hàng" và "Tiền gửi của khách
hàng". Chúng không có trong dữ liệu API nên khi gộp được GỠ RA trước rồi CHÈN LẠI đúng chỗ (xem
bank_rows.py); số liệu của chúng do link_bank_notes.py điền.

Chỉ ghi lại file Excel của 1 mã khi dữ liệu thực sự thay đổi. Mã không có gì
mới thì file giữ nguyên và không cần upload lên Google Drive. Danh sách file
có thay đổi được ghi vào $GITHUB_OUTPUT (changed=HPG.xlsx,TCB.xlsx hoặc
changed=HPG_Q.xlsx,... với period=quarter) để workflow quyết định có upload
hay không; cảnh báo/tóm tắt ghi vào $GITHUB_STEP_SUMMARY.

Nếu file Excel đã có thêm sheet khác (vd "chi_so_tai_chinh" tự thêm sau
này, có thể chứa công thức link tới workbook khác), sheet đó được giữ
nguyên 100%, không bị đụng tới: cách làm là MỞ THẲNG workbook cũ bằng
openpyxl rồi chỉ xoá/ghi lại đúng 3 sheet báo cáo TRONG CHÍNH workbook đó,
không tạo workbook mới rồi chép nội dung các sheet khác sang (cách chép
thủ công từng phần dễ bỏ sót các thứ nằm ở cấp WORKBOOK chứ không phải cấp
sheet - ví dụ external links khi 1 công thức tham chiếu sang file Excel
khác - làm Excel báo lỗi "unreadable content" dù openpyxl vẫn đọc được).

Hỗ trợ cả 2 kỳ báo cáo, chạy độc lập, ra 2 file Excel riêng biệt cho mỗi mã:
    - period=year (mặc định)  -> đọc CSV "<MÃ>_<report>.csv"      -> ghi "<MÃ>.xlsx"
    - period=quarter          -> đọc CSV "<MÃ>_Q_<report>.csv"    -> ghi "<MÃ>_Q.xlsx"
Cách merge dữ liệu qua thời gian (theo cột "item") áp dụng như nhau cho cả
2 kỳ; với period=quarter, tên cột kỳ có dạng "2024-Q1", "2024-Q2"... (sắp
xếp tăng dần đúng thứ tự thời gian nhờ định dạng chuỗi cố định độ dài).

Chạy:
    python merge_financials.py                          # gộp tất cả mã, period=year
    python merge_financials.py HPG                       # 1 mã, period=year
    python merge_financials.py HPG,TCB,FPT,PNJ            # nhiều mã, period=year
    python merge_financials.py HPG,TCB,FPT,PNJ quarter     # nhiều mã, period=quarter
    python merge_financials.py HPG,TCB,FPT,PNJ both        # nhiều mã, cả năm và quý
    python merge_financials.py "" auto                     # tự đọc thư mục financials/<MÃ>/ để biết gộp năm/quý
"""

import difflib
import os
import re
import shutil
import sys
import tempfile
import numpy as np
import pandas as pd
import openpyxl
import bank_rows
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

FINANCIALS_DIR = "financials"

FONT_NAME = "Tahoma"
HEADER_FILL = PatternFill("solid", fgColor="1F4E78")
THIN = Side(style="thin", color="BFBFBF")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
EXTRA_FILL = PatternFill("solid", fgColor="EAF1FB")   # dòng chi tiết ngân hàng thêm vào balance_sheet

# Tên sheet <-> hậu tố tên file CSV, theo đúng thứ tự hiển thị trong Excel.
STATEMENT_SHEETS = {
    "balance_sheet": "balance_sheet",
    "income_statement": "income_statement",
    "cash_flow": "cash_flow",
    # Thuyết minh BCTC (mọi công ty), luôn đứng thứ 4. Mỗi dòng "<tên> [mã]", vd "Chứng khoán kinh doanh [nob152]".
    "note": "note",
}
# Sheet không bắt buộc: công ty nào API không trả thuyết minh thì lặng lẽ bỏ qua, không in cảnh báo.
OPTIONAL_SHEETS = {"note"}

DROP_COLUMNS = ["item_en", "item_id"]

# period="year" -> hậu tố rỗng (giữ nguyên hành vi cũ: "<MÃ>_<report>.csv" -> "<MÃ>.xlsx").
# period="quarter" -> hậu tố "_Q" ("<MÃ>_Q_<report>.csv" -> "<MÃ>_Q.xlsx").
PERIOD_FILE_SUFFIX = {"year": "", "quarter": "_Q"}

# Số dòng tối đa in ra / ghi vào summary cho mỗi danh sách cảnh báo.
MAX_LISTED = 30


def _load_csv(path: str) -> pd.DataFrame:
    df = pd.read_csv(path, encoding="utf-8-sig")
    drop_cols = [c for c in DROP_COLUMNS if c in df.columns]
    if drop_cols:
        df = df.drop(columns=drop_cols)
    return df


def _sort_year_columns(cols):
    """Sắp xếp các cột năm tăng dần (cũ nhất bên trái, mới nhất bên phải),
    cột không phải số năm (nếu có) được đẩy xuống cuối, giữ nguyên thứ tự gốc."""

    def key(c):
        try:
            return (0, int(c))
        except (TypeError, ValueError):
            return (1, str(c))

    return sorted(cols, key=key)


def _norm_item(value) -> str:
    """Khoá so khớp tên khoản mục: không phân biệt hoa/thường, gộp khoảng
    trắng thừa (kể cả NBSP). Mọi khác biệt khác đều là KHÔNG khớp."""
    return " ".join(str(value).replace("\xa0", " ").split()).casefold()


_CODE_SUFFIX_RE = re.compile(r"\[([a-z]+\d+)\]\s*$", re.IGNORECASE)


def _extract_code(value) -> str | None:
    m = _CODE_SUFFIX_RE.search(str(value or ""))
    return m.group(1).lower() if m else None


def _keys_with_occurrence(items):
    """Gán cho mỗi dòng khoá (tên chuẩn hoá, lần xuất hiện thứ k) để các
    khoản mục trùng tên trong cùng 1 báo cáo ghép được theo thứ tự thay vì
    cùng đè lên 1 dòng."""
    counter = {}
    keys = []
    for v in items:
        n = _norm_item(v)
        k = counter.get(n, 0)
        counter[n] = k + 1
        keys.append((n, k))
    return keys


def merge_sheet(old_df: pd.DataFrame, new_df: pd.DataFrame):
    """Merge new_df vào old_df theo cột 'item'. Xem quy tắc ở đầu file.

    Trả về (merged_df, info) với info = {
        "appended": [(tên khoản mục mới không khớp, gợi ý tên cũ hoặc None)],
        "orphans":  [tên khoản mục cũ không xuất hiện trong dữ liệu mới],
    }"""
    info = {"appended": [], "orphans": []}

    new_df = new_df.copy()
    new_df.columns = [str(c) for c in new_df.columns]
    period_cols_new = [c for c in new_df.columns if c != "item"]

    if old_df is None or old_df.empty:
        # Chưa có dữ liệu cũ -> dùng dữ liệu mới làm nền.
        merged = new_df.copy()
    else:
        merged = old_df.copy().reset_index(drop=True)
        merged.columns = [str(c) for c in merged.columns]

        # Đảm bảo các cột kỳ mới tồn tại trong merged.
        for pc in period_cols_new:
            if pc not in merged.columns:
                merged[pc] = np.nan

        old_keys = _keys_with_occurrence(merged["item"])
        key_to_index = {}
        code_to_index = {}
        for i, k in enumerate(old_keys):
            key_to_index.setdefault(k, i)
            code = _extract_code(merged["item"].iloc[i])
            if code:
                code_to_index.setdefault(code, i)

        matched = set()
        matched_in_new_order = []
        unmatched_rows = []
        new_keys = _keys_with_occurrence(new_df["item"])
        for key, (_, row) in zip(new_keys, new_df.iterrows()):
            old_idx = key_to_index.get(key)
            if old_idx is None:
                code = _extract_code(row["item"])
                if code and code in code_to_index and code_to_index[code] not in matched:
                    old_idx = code_to_index[code]
                    merged.at[old_idx, "item"] = row["item"]
            if old_idx is None:
                unmatched_rows.append(row)
                continue
            matched.add(old_idx)
            matched_in_new_order.append(old_idx)
            for pc in period_cols_new:
                val = row[pc]
                if pd.isna(val):
                    continue  # không đè số cũ bằng giá trị rỗng
                merged.loc[old_idx, pc] = val

        # Khoản mục cũ không còn xuất hiện trong dữ liệu mới.
        # Chỉ giữ lại khoản mục cũ có dữ liệu thực sự (bỏ qua dòng rỗng hoàn toàn
        # từ schema ngành khác như trong bản vnstock cũ).
        val_cols = [c for c in merged.columns if c != "item"]
        non_empty_orphan_indices = []
        orphan_items = []
        for i in range(len(old_keys)):
            if i not in matched:
                if merged.loc[i, val_cols].notna().any():
                    non_empty_orphan_indices.append(i)
                    orphan_items.append(str(merged["item"].iloc[i]))
        info["orphans"] = orphan_items
        lookup = {o.casefold(): o for o in orphan_items}

        # Sắp xếp lại thứ tự dòng theo đúng chuẩn VAS/TT200 của new_df,
        # giữ các dòng cũ có dữ liệu (không khớp) ở cuối trước khi nối dòng mới.
        reorder_indices = matched_in_new_order + non_empty_orphan_indices
        merged = merged.iloc[reorder_indices].reset_index(drop=True)

        # Không khớp -> thêm nguyên dòng mới xuống CUỐI sheet.
        if unmatched_rows:
            for row in unmatched_rows:
                name = str(row["item"])
                guess = difflib.get_close_matches(name.casefold(), list(lookup), n=1, cutoff=0.6)
                info["appended"].append((name, lookup[guess[0]] if guess else None))
            add_df = pd.DataFrame(unmatched_rows).reindex(columns=merged.columns)
            merged = pd.concat([merged, add_df], ignore_index=True)

    period_cols = _sort_year_columns([c for c in merged.columns if c != "item"])
    merged = merged[["item"] + period_cols]
    return merged, info


def _frames_same(old_df, new_df) -> bool:
    """True nếu merged (new_df) không khác gì dữ liệu cũ (old_df): cùng cột,
    cùng danh sách khoản mục theo thứ tự, giá trị số bằng nhau (có dung sai)."""
    if old_df is None:
        return False
    a = old_df.reset_index(drop=True).copy()
    b = new_df.reset_index(drop=True).copy()
    a.columns = [str(c) for c in a.columns]
    b.columns = [str(c) for c in b.columns]
    if list(a.columns) != list(b.columns) or len(a) != len(b):
        return False
    if not (a["item"].astype(str) == b["item"].astype(str)).all():
        return False
    for c in a.columns:
        if c == "item":
            continue
        x = pd.to_numeric(a[c], errors="coerce").to_numpy(dtype=float)
        y = pd.to_numeric(b[c], errors="coerce").to_numpy(dtype=float)
        if not np.allclose(x, y, rtol=1e-9, atol=1e-6, equal_nan=True):
            return False
    return True


def _report_mismatch(label: str, sheet_info: dict) -> None:
    """In cảnh báo khoản mục không khớp tên (hiện thành annotation trên GitHub
    Actions). `label` là tên file không đuôi, vd HPG hoặc HPG_Q."""
    for sheet, info in sheet_info.items():
        appended = info["appended"]
        orphans = info["orphans"]
        if appended:
            print(
                f"::warning::{label}/{sheet}: {len(appended)} khoản mục KHÔNG khớp tên với "
                f"dữ liệu cũ -> đã thêm thành dòng mới ở cuối sheet, cần đối chiếu thủ công"
            )
            for name, guess in appended[:MAX_LISTED]:
                hint = f"  (có thể là đổi tên của: {guess})" if guess else ""
                print(f"    + {name}{hint}")
            if len(appended) > MAX_LISTED:
                print(f"    ... và {len(appended) - MAX_LISTED} khoản mục khác")
        if orphans:
            print(f"  [{label}/{sheet}] {len(orphans)} khoản mục cũ không có trong dữ liệu mới:")
            for name in orphans[:MAX_LISTED]:
                print(f"    - {name}")
            if len(orphans) > MAX_LISTED:
                print(f"    ... và {len(orphans) - MAX_LISTED} khoản mục khác")


def _write_github_outputs(period, changed, unchanged, report, write_changed_output: bool = True) -> None:
    """Ghi output cho workflow (changed=<file .xlsx có thay đổi>) và tóm tắt
    hiển thị trên tab Actions."""
    out_path = os.environ.get("GITHUB_OUTPUT")
    if out_path and write_changed_output:
        with open(out_path, "a", encoding="utf-8") as f:
            f.write(f"changed={','.join(changed)}\n")

    summary_path = os.environ.get("GITHUB_STEP_SUMMARY")
    if not summary_path:
        return

    lines = [f"## Kết quả gộp BCTC ({period})", ""]
    if changed:
        lines.append(f"- Có cập nhật (sẽ upload Google Drive): **{', '.join(changed)}**")
    if unchanged:
        lines.append(f"- Không có dữ liệu mới: {', '.join(unchanged)}")
    if not changed:
        lines += ["", f"**Không có nội dung cập nhật ({period}) -> bỏ qua upload Google Drive.**"]

    mismatch_lines = []
    for label, sheet_info in report.items():
        for sheet, info in sheet_info.items():
            for name, guess in info["appended"][:MAX_LISTED]:
                hint = f" — có thể là đổi tên của `{guess}`" if guess else ""
                mismatch_lines.append(f"- `{label}/{sheet}`: `{name}`{hint}")
    if mismatch_lines:
        lines += [
            "",
            "### Khoản mục không khớp tên",
            "Đã thêm thành dòng mới ở cuối sheet, cần đối chiếu thủ công:",
            *mismatch_lines,
        ]

    with open(summary_path, "a", encoding="utf-8") as f:
        f.write("\n".join(lines) + "\n")


def _write_dataframe(ws, df: pd.DataFrame) -> None:
    """Ghi DataFrame vào worksheet openpyxl trống (tương đương df.to_excel
    nhưng thao tác trực tiếp trên 1 sheet của workbook đang mở, không qua
    pandas ExcelWriter/workbook riêng). NaN/NA -> ô trống (giống to_excel)."""
    ws.append(list(df.columns))
    for row in df.itertuples(index=False):
        ws.append([None if pd.isna(v) else v for v in row])


_HEADER_FONT = Font(name=FONT_NAME, bold=True, color="FFFFFF")
_BODY_FONT = Font(name=FONT_NAME, size=10)
_ALIGN_HEADER_NUM = Alignment(horizontal="center")
_ALIGN_HEADER_TEXT = Alignment(horizontal="left")


def _is_num_value(v) -> bool:
    return isinstance(v, (int, float)) and not isinstance(v, bool)


def _format_statement_sheet(ws) -> None:
    """Định dạng chuẩn cho 1 sheet báo cáo (balance_sheet/income_statement/
    cash_flow) vừa được ghi: font Tahoma, dòng tiêu đề (năm) in đậm/nền
    màu, số có dấu phân cách nghìn, cố định dòng 1 + cột A, viền mảnh cho
    toàn vùng dữ liệu."""
    if ws.max_row < 1 or ws.max_column < 1:
        return

    ws.sheet_view.showGridLines = False
    ws.column_dimensions["A"].width = 80 if ws.title == "note" else 42

    extra = set()
    if ws.title == "balance_sheet":
        extra = {bank_rows.norm(n) for n in bank_rows.extra_names(bank_rows.load_layout())}

    col_max_lens = {c: 4 for c in range(2, ws.max_column + 1)}
    is_note = (ws.title == "note")

    for row in ws.iter_rows(min_row=1, max_row=ws.max_row, max_col=ws.max_column):
        r_idx = row[0].row
        is_extra_row = bool(extra and r_idx > 1 and bank_rows.norm(row[0].value) in extra)
        for cell in row:
            cell.border = BORDER
            c_idx = cell.column
            if r_idx == 1:
                cell.font = _HEADER_FONT
                cell.fill = HEADER_FILL
                cell.alignment = _ALIGN_HEADER_NUM if c_idx > 1 else _ALIGN_HEADER_TEXT
            else:
                cell.font = _BODY_FONT
                if is_extra_row:
                    cell.fill = EXTRA_FILL
                if c_idx > 1:
                    val = cell.value
                    if is_note and _is_num_value(val) and abs(val) < 1000 and val != int(val):
                        # Thuyết minh lẫn số tiền và tỷ lệ (vd CAR = 0,1234): giữ số lẻ cho tỷ lệ.
                        cell.number_format = "0.0000"
                    else:
                        cell.number_format = "#,##0;(#,##0);\"-\""
            if c_idx > 1 and cell.value is not None:
                val = cell.value
                text = f"{val:,.0f}" if _is_num_value(val) else str(val)
                if len(text) > col_max_lens[c_idx]:
                    col_max_lens[c_idx] = len(text)

    for col_idx, max_len in col_max_lens.items():
        ws.column_dimensions[get_column_letter(col_idx)].width = max(10, min(24, max_len + 2))

    ws.freeze_panes = "B2"


def _read_existing_sheets(out_path: str, sheet_names: list) -> dict:
    """Đọc các sheet báo cáo từ workbook cũ bằng openpyxl (không phụ thuộc
    version check của pandas.read_excel) và đóng file ngay sau khi đọc."""
    result = {}
    wb = openpyxl.load_workbook(out_path, read_only=True, data_only=True)
    try:
        for name in sheet_names:
            if name not in wb.sheetnames:
                continue
            ws = wb[name]
            row_iter = ws.iter_rows(values_only=True)
            first_row = next(row_iter, None)
            if not first_row:
                continue
            # Chỉ lấy tới cột tiêu đề cuối cùng khác rỗng (tránh đọc 16384 cột XFD)
            last_col = 0
            for idx, val in enumerate(first_row, 1):
                if val is not None and str(val).strip() != "":
                    last_col = idx
            if last_col == 0:
                continue
            headers = [str(c) if c is not None else "" for c in first_row[:last_col]]
            data_rows = []
            empty_streak = 0
            for row in row_iter:
                sliced = row[:last_col]
                if sliced[0] is None or str(sliced[0]).strip() == "":
                    empty_streak += 1
                    if empty_streak >= 20:
                        break
                    continue
                empty_streak = 0
                data_rows.append(sliced)
            df = pd.DataFrame(data_rows, columns=headers)
            result[name] = df
    finally:
        wb.close()
    return result


_BANK_CODE_RE = re.compile(r"\[nob\d+\]\s*$", re.IGNORECASE)


def _has_bank_notes(csv_path: str, old_note_df) -> bool:
    """True nếu thuyết minh (CSV mới hoặc sheet note cũ) có mã nob* = thuyết minh của ngân hàng."""
    frames = [old_note_df]
    if os.path.exists(csv_path):
        try:
            frames.append(_load_csv(csv_path))
        except Exception:
            pass
    for df in frames:
        if df is not None and not df.empty and df["item"].astype(str).str.contains(_BANK_CODE_RE).any():
            return True
    return False


def process_symbol(symbol: str, report: dict, file_suffix: str = "") -> str:
    """Xử lý 1 mã. Trả về 'changed' (đã ghi file mới), 'unchanged' (không có
    dữ liệu mới, không ghi file) hoặc 'skipped' (không xử lý được)."""
    sym_dir = os.path.join(FINANCIALS_DIR, symbol)
    out_path = os.path.join(sym_dir, f"{symbol}{file_suffix}.xlsx")
    label = f"{symbol}{file_suffix}"

    if not os.path.isdir(sym_dir):
        print(f"  Bỏ qua {symbol}: không tìm thấy thư mục {sym_dir}")
        return "skipped"

    # Chỉ đọc bằng pandas 3 sheet báo cáo gốc (dữ liệu thuần, không công
    # thức) để lấy dữ liệu NỀN cho merge_sheet(). Việc GHI thì làm trực
    # tiếp trên workbook openpyxl mở từ out_path (xem bên dưới) chứ không
    # dùng pandas ExcelWriter, để các sheet/thứ khác (external links, named
    # ranges, comment, v.v.) không hề bị workbook mới "quên" mất.
    existing_sheets = {}
    if os.path.exists(out_path):
        try:
            print(f"  [1/3] Đọc dữ liệu cũ từ {out_path} ({os.path.getsize(out_path):,} bytes)...")
            existing_sheets = _read_existing_sheets(
                out_path, list(STATEMENT_SHEETS.keys()))
        except Exception as e:
            print(f"  CẢNH BÁO: không đọc được file Excel cũ {out_path} ({e}) -> tạo mới.")
            existing_sheets = {}

    output_sheets = {}
    sheet_info = {}
    changed = not os.path.exists(out_path)  # chưa có file -> coi là có thay đổi

    # Ngân hàng = có sheet thuyết minh `note` (mới lấy về hoặc đã có trong file Excel cũ).
    bank_layout = bank_rows.load_layout()
    # Mọi công ty đều có sheet note; chỉ NGÂN HÀNG (note có mã nob*) mới có các dòng chi tiết trong balance_sheet.
    is_bank = _has_bank_notes(os.path.join(sym_dir, f"{symbol}{file_suffix}_note.csv"),
                              existing_sheets.get("note"))
    if not is_bank:
        bank_layout = []
    old_full_bs, old_bank_extras, bank_exclude = None, None, set()

    for sheet_name, suffix in STATEMENT_SHEETS.items():
        csv_path = os.path.join(sym_dir, f"{symbol}{file_suffix}_{suffix}.csv")
        if not os.path.exists(csv_path):
            if sheet_name not in OPTIONAL_SHEETS:
                print(f"  Bỏ qua sheet '{sheet_name}': không tìm thấy {csv_path}")
            continue

        new_df = _load_csv(csv_path)
        old_df = existing_sheets.get(sheet_name)
        if sheet_name == "balance_sheet" and bank_layout:
            # Gỡ các dòng chi tiết ngân hàng ra khỏi dữ liệu cũ để merge không coi chúng là "khoản mục cũ
            # không khớp"; sau vòng lặp sẽ chèn lại (xem bank_rows.py). Dòng nào API tự có thì để nguyên.
            api_names = {bank_rows.norm(v) for v in new_df["item"]}
            old_full_bs = old_df
            old_df, old_bank_extras = bank_rows.strip_extras(old_df, bank_layout, exclude=api_names)
            bank_exclude = api_names
        merged, info = merge_sheet(old_df, new_df)
        output_sheets[sheet_name] = merged
        sheet_info[sheet_name] = info
        if sheet_name == "balance_sheet" and bank_layout:
            continue  # so sánh thay đổi để sau khi đã chèn lại dòng chi tiết
        if not _frames_same(old_df, merged):
            changed = True

    if not sheet_info:
        print(f"  Không có CSV nào cho {symbol}, bỏ qua.")
        return "skipped"

    if bank_layout and "balance_sheet" in output_sheets:
        main = output_sheets["balance_sheet"]
        extras = bank_rows.align_extras(old_bank_extras, list(main.columns), bank_layout, bank_exclude)
        final_bs, missing = bank_rows.inject_extras(main, extras, bank_layout)
        for anchor in missing:
            print(f"  CẢNH BÁO: không thấy dòng '{anchor}' trong balance_sheet -> các dòng chi tiết "
                  f"ngân hàng đi kèm được nối xuống cuối sheet.")
        output_sheets["balance_sheet"] = final_bs
        if not _frames_same(old_full_bs, final_bs):
            changed = True

    report[label] = sheet_info
    _report_mismatch(label, sheet_info)

    if not changed:
        print(f"  Không có dữ liệu mới cho {label} -> giữ nguyên file, không cần upload.")
        return "unchanged"

    tmp_path = None
    try:
        ordered_names = [n for n in STATEMENT_SHEETS if n in output_sheets]

        # Mở NGUYÊN workbook cũ (nếu có) bằng openpyxl - giữ nguyên 100%
        # mọi thứ (sheet khác, công thức, external links, named ranges,
        # conditional formatting, comment...) vì chưa hề đụng tới. Nếu chưa
        # có file cũ hoặc file cũ đọc lỗi -> tạo workbook mới trống.
        wb = None
        if os.path.exists(out_path):
            try:
                print(f"  [2/3] Mở workbook cũ {out_path} bằng openpyxl...")
                wb = openpyxl.load_workbook(out_path)
            except Exception as e:
                print(f"  CẢNH BÁO: không mở được workbook cũ {out_path} bằng openpyxl "
                      f"({e}) -> tạo workbook mới (CÁC SHEET TỰ TẠO KHÁC SẼ MẤT).")
                wb = None
        is_new_wb = wb is None
        if wb is None:
            wb = openpyxl.Workbook()

        # Ghi lại đúng 3 sheet báo cáo: nếu đã tồn tại -> xoá rồi tạo lại
        # ĐÚNG VỊ TRÍ CŨ (giữ nguyên thứ tự sheet); nếu chưa có -> thêm mới
        # theo đúng thứ tự STATEMENT_SHEETS.
        for name in ordered_names:
            if name in wb.sheetnames:
                idx = wb.sheetnames.index(name)
                del wb[name]
                ws = wb.create_sheet(name, idx)
            else:
                ws = wb.create_sheet(name)
            _write_dataframe(ws, output_sheets[name])
            _format_statement_sheet(ws)

        # Xoá sheet mặc định "Sheet" nếu là workbook mới tạo trống.
        if is_new_wb and "Sheet" in wb.sheetnames and "Sheet" not in ordered_names:
            del wb["Sheet"]

        # Đảm bảo 3 sheet báo cáo luôn đứng đầu, đúng thứ tự cố định; các
        # sheet khác (tự tạo, vd "chi_so_tai_chinh") theo sau, giữ nguyên
        # thứ tự tương đối cũ của chúng.
        canonical = [n for n in STATEMENT_SHEETS if n in wb.sheetnames]
        desired_order = canonical + [n for n in wb.sheetnames if n not in canonical]
        wb._sheets = [wb[n] for n in desired_order]

        # Ghi an toàn (atomic write): lưu ra file tạm CÙNG THƯ MỤC với
        # out_path rồi mới os.replace ở bước cuối (atomic, cùng
        # filesystem). Nếu có lỗi giữa chừng, out_path thật không hề bị
        # đụng tới -> không bao giờ bị hỏng/dở dang.
        tmp_fd, tmp_path = tempfile.mkstemp(
            suffix=".xlsx", prefix=f".{symbol}{file_suffix}_", dir=sym_dir)
        os.close(tmp_fd)
        wb.save(tmp_path)
        wb.close()
        wb = None
        try:
            os.replace(tmp_path, out_path)
        except PermissionError:
            shutil.copyfile(tmp_path, out_path)
            os.remove(tmp_path)
        tmp_path = None  # đã đổi tên thành out_path, không còn để dọn dẹp
    finally:
        if wb is not None:
            wb.close()
        if tmp_path and os.path.exists(tmp_path):
            os.remove(tmp_path)

    print(f"  Đã ghi {out_path}  (sheets: {', '.join(desired_order)})")
    return "changed"


def main():
    if len(sys.argv) > 1 and sys.argv[1].strip():
        symbols = [s.strip().upper() for s in sys.argv[1].split(",") if s.strip()]
    else:
        # Mặc định: gộp tất cả các mã đang có sẵn trong financials/
        if os.path.isdir(FINANCIALS_DIR):
            symbols = sorted(
                d for d in os.listdir(FINANCIALS_DIR)
                if os.path.isdir(os.path.join(FINANCIALS_DIR, d))
            )
        else:
            symbols = []

    symbols = list(dict.fromkeys(symbols))  # bỏ mã trùng, giữ thứ tự

    if not symbols:
        print(f"Không tìm thấy mã nào trong '{FINANCIALS_DIR}/'.")
        sys.exit(1)

    period_arg = sys.argv[2].strip().lower() if len(sys.argv) > 2 else "auto"
    if period_arg in ("both", "auto"):
        periods = ["year", "quarter"]
    elif period_arg in PERIOD_FILE_SUFFIX:
        periods = [period_arg]
    else:
        print(f"Tham số period không hợp lệ: '{period_arg}'. Chỉ chấp nhận 'year', 'quarter', 'both' hoặc 'auto'.")
        sys.exit(1)

    all_changed = []
    all_unchanged = []
    for period in periods:
        file_suffix = PERIOD_FILE_SUFFIX[period]
        changed_files = []
        unchanged_files = []
        failed_symbols = []
        report = {}
        for symbol in symbols:
            if period_arg == "auto":
                sym_dir = os.path.join(FINANCIALS_DIR, symbol)
                xlsx_exists = os.path.exists(os.path.join(sym_dir, f"{symbol}{file_suffix}.xlsx"))
                csv_exists = any(
                    os.path.exists(os.path.join(sym_dir, f"{symbol}{file_suffix}_{s}.csv"))
                    for s in STATEMENT_SHEETS.values()
                )
                if not xlsx_exists and not (period == "year" and csv_exists):
                    continue
                if not csv_exists:
                    continue
            print(f"\n=== Mã {symbol} ({period}) ===")
            try:
                status = process_symbol(symbol, report, file_suffix)
            except Exception as e:
                print(f"  LỖI khi xử lý {symbol}: {e} -> bỏ qua mã này, giữ nguyên file cũ.")
                failed_symbols.append(symbol)
                continue
            file_name = f"{symbol}{file_suffix}.xlsx"
            if status == "changed":
                changed_files.append(file_name)
            elif status == "unchanged":
                unchanged_files.append(file_name)

        if failed_symbols:
            print(f"\nCác mã lỗi ({period}), đã bỏ qua: {', '.join(failed_symbols)}")
        all_changed.extend(changed_files)
        all_unchanged.extend(unchanged_files)
        _write_github_outputs(period, changed_files, unchanged_files, report, write_changed_output=False)

    out_path = os.environ.get("GITHUB_OUTPUT")
    if out_path:
        with open(out_path, "a", encoding="utf-8") as f:
            f.write(f"changed={','.join(all_changed)}\n")

    if not all_changed and not all_unchanged:
        print("\nKhông gộp được dữ liệu cho bất kỳ mã nào.")
        sys.exit(1)

    if all_changed:
        print(f"\nCó cập nhật: {', '.join(all_changed)}")
    else:
        print("\nKhông có nội dung cập nhật ở mã nào -> không cần upload Google Drive.")
    print("\nHoàn tất.")


if __name__ == "__main__":
    main()
