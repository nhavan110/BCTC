"""
Đưa số liệu thuyết minh của NGÂN HÀNG vào sheet `balance_sheet` (các dòng nhóm nợ 1-5, Cho vay KDBĐS,
tiền gửi không kỳ hạn / có kỳ hạn / vốn chuyên dùng / ký quỹ nằm ngay dưới "Cho vay khách hàng" và
"Tiền gửi của khách hàng" - xem bank_rows.py), rồi cho `chi_so_tai_chinh` tra các dòng đó theo tên như
mọi khoản mục khác.

Mỗi lần chạy, với từng file <MÃ>.xlsx / <MÃ>_Q.xlsx có sheet balance_sheet và chi_so_tai_chinh:
  1. Chèn (nếu chưa có) các dòng chi tiết vào balance_sheet đúng vị trí khai báo ở bank_note_map.json.
  2. Điền các ô còn TRỐNG của những dòng đó. Thứ tự ưu tiên mỗi ô: số đã có > số bạn từng nhập tay ở
     chi_so_tai_chinh (được CHUYỂN sang balance_sheet, không mất) > số thuyết minh (sheet `note`, theo mã).
  3. Thay các ô số nhập tay / ô trống tương ứng ở chi_so_tai_chinh bằng công thức tra balance_sheet.
     Công thức riêng của bạn không bao giờ bị đè.
  4. Dòng tỷ lệ (CAR) vẫn tra thẳng sheet `note` theo mã.
Ánh xạ "tên dòng -> mã thuyết minh" nằm ở bank_note_map.json; mã = null thì dòng đó chỉ có số nhập tay cũ.

Chạy:
    python link_bank_notes.py                    # mọi mã có file Excel; CHỈ điền ô đang TRỐNG
    python link_bank_notes.py TCB,MBB            # chọn mã
    python link_bank_notes.py TCB --check        # KHÔNG ghi; so số trong balance_sheet với thuyết minh
    python link_bank_notes.py TCB --overwrite    # ô của dòng đã có mã: ghi đè bằng số thuyết minh (khi sửa mã sai)
    python link_bank_notes.py TCB --find \"kỳ hạn\" # liệt kê dòng thuyết minh có tên chứa từ khoá
    python link_bank_notes.py TCB,MBB --learn    # DÒ MÃ: so số đã nhập tay với mọi mã trong sheet note
    python link_bank_notes.py TCB,MBB --learn --detail  # thêm bảng từng kỳ; trên GitHub Actions bảng ghi vào tab Summary
    python link_bank_notes.py TCB,MBB --learn --write   # ghi mã dò được (chắc chắn, không trùng) vào bank_note_map.json

Chạy lại nhiều lần là an toàn. Lưu ý: sau khi số thuyết minh đã được điền vào balance_sheet, các ô đó
trở thành "số đã có"; --learn coi mọi số trong các dòng này là số nhập tay nên chỉ nên tin kết quả
dò mã khi chạy TRƯỚC lần điền đầu tiên (hoặc đối chiếu ở kỳ bạn thật sự nhập tay).
"""

import argparse
import json
import os
import re
import sys
import tempfile

import numpy as np
import openpyxl
import pandas as pd
from openpyxl.utils import get_column_letter

import bank_rows

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
FINANCIALS_DIR = os.path.join(SCRIPT_DIR, "financials")
MAP_PATH = os.path.join(SCRIPT_DIR, "bank_note_map.json")

NOTE_SHEET = "note"
RATIO_SHEET = "chi_so_tai_chinh"
BS_SHEET = "balance_sheet"
TEMPLATE_LABEL = "Cho vay khách hàng"   # dòng mẫu trong chi_so_tai_chinh để sao công thức tra balance_sheet
HEADER_LABEL = "Khoản mục"          # dòng tiêu đề của khối "DỮ LIỆU TRÍCH XUẤT"
PERIOD_SUFFIXES = ("", "_Q")        # <MÃ>.xlsx (năm) và <MÃ>_Q.xlsx (quý)
ZERO_IS_MISSING = {"nob151"}        # nguồn ghi 0 cho CAR khi không có số (giống dlck-vn)
CODE_RE = re.compile(r"\[([a-z]+\d+)\]\s*$", re.IGNORECASE)
HEADER_REF_RE = re.compile(r"^=\s*balance_sheet!\$?([A-Z]+)\$?1\s*$")
CHECK_TOLERANCE = 0.005             # lệch > 0,5 % mới báo


def _norm(value) -> str:
    return " ".join(str(value).replace("\xa0", " ").split()).casefold() if value is not None else ""


def load_map(path: str = MAP_PATH) -> dict:
    """Trả về {"rows": {tên dòng: mã}, "ratio_rows": {tên dòng: mã}} (bỏ mục null và khoá bắt đầu bằng '_')."""
    with open(path, encoding="utf-8") as f:
        raw = json.load(f)
    out = {}
    for section in ("rows", "ratio_rows"):
        out[section] = {
            k: v.strip().lower()
            for k, v in (raw.get(section) or {}).items()
            if not k.startswith("_") and isinstance(v, str) and v.strip()
        }
    out["all_rows"] = [k for k in (raw.get("rows") or {}) if not k.startswith("_")]
    out["layout"] = bank_rows.load_layout(path)
    out["unmapped"] = [
        k for section in ("rows", "ratio_rows") for k, v in (raw.get(section) or {}).items()
        if not k.startswith("_") and not (isinstance(v, str) and v.strip())
    ]
    return out


def _find_header_row(ws):
    for r in range(1, ws.max_row + 1):
        if _norm(ws.cell(r, 1).value) == _norm(HEADER_LABEL):
            return r
    return None


def _period_columns(ws, header_row: int) -> list:
    """Cột kỳ = mọi cột từ B có ô tiêu đề (ở dòng 'Khoản mục') khác rỗng; cột dự phóng bỏ trống tiêu đề nên bị loại."""
    return [c for c in range(2, ws.max_column + 1)
            if ws.cell(header_row, c).value not in (None, "")]


def _period_label(wb, ws, header_row: int, col: int):
    """Nhãn kỳ ('2024' / '2024-Q1') của một cột: giải công thức =balance_sheet!X1 về giá trị thật."""
    v = ws.cell(header_row, col).value
    if isinstance(v, str):
        m = HEADER_REF_RE.match(v)
        if m and "balance_sheet" in wb.sheetnames:
            ref = wb["balance_sheet"][f"{m.group(1)}1"].value
            return None if ref is None else str(ref).strip()
        if not v.startswith("="):
            return v.strip()
        return None
    return None if v is None else str(v).strip()


def read_note_values(wb) -> tuple:
    """Đọc sheet note -> ({mã: {nhãn kỳ: số}}, {mã: nhãn dòng})."""
    ws = wb[NOTE_SHEET]
    headers = {c: str(ws.cell(1, c).value).strip() for c in range(2, ws.max_column + 1)
               if ws.cell(1, c).value not in (None, "")}
    values, labels = {}, {}
    for r in range(2, ws.max_row + 1):
        label = ws.cell(r, 1).value
        m = CODE_RE.search(str(label)) if label else None
        if not m:
            continue
        code = m.group(1).lower()
        labels[code] = str(label)
        values[code] = {p: ws.cell(r, c).value for c, p in headers.items()
                        if isinstance(ws.cell(r, c).value, (int, float))}
    return values, labels


def build_formula(code: str, col_letter: str, header_row: int) -> str:
    look = (f'INDEX({NOTE_SHEET}!$B:$XFD,MATCH("*[{code}]",{NOTE_SHEET}!$A:$A,0),'
            f'MATCH({col_letter}${header_row},{NOTE_SHEET}!$B$1:$XFD$1,0))')
    if code in ZERO_IS_MISSING:
        return f'=IFERROR(1/(1/{look}),"")'            # 0 (hoặc rỗng) -> ô trống
    return f'=IFERROR(IF({look}="","",{look}),"")'      # ô rỗng -> "", số 0 thật vẫn là 0


def _is_empty(v) -> bool:
    return v is None or (isinstance(v, str) and v.strip() == "")


def _targets(ws, header_row: int, mapping: dict) -> list:
    """[(số dòng, tên dòng, mã, header_row dùng cho công thức)] cho mọi dòng tìm thấy."""
    found = []
    rows_by_label = {}
    for r in range(1, ws.max_row + 1):
        rows_by_label.setdefault(_norm(ws.cell(r, 1).value), []).append(r)
    for label, code in mapping["rows"].items():
        cand = [r for r in rows_by_label.get(_norm(label), []) if r > header_row]
        if cand:
            found.append((cand[0], label, code))
    for label, code in mapping["ratio_rows"].items():
        cand = [r for r in rows_by_label.get(_norm(label), []) if r < header_row]
        if cand:
            found.append((cand[0], label, code))
    return found


def _is_num(v) -> bool:
    return isinstance(v, (int, float)) and not isinstance(v, bool)


def _bs_headers(ws) -> dict:
    return {c: str(ws.cell(1, c).value).strip() for c in range(2, ws.max_column + 1)
            if ws.cell(1, c).value not in (None, "")}


def read_hand_values(wb, labels) -> dict:
    """{tên dòng: {nhãn kỳ: số}}: số đang có ở các dòng chi tiết của balance_sheet, cộng số nhập tay
    CÒN nằm ở chi_so_tai_chinh (chưa chuyển sang balance_sheet). balance_sheet được ưu tiên."""
    out = {lb: {} for lb in labels}
    if BS_SHEET in wb.sheetnames:
        ws = wb[BS_SHEET]
        headers = _bs_headers(ws)
        want = {_norm(lb): lb for lb in labels}
        for r in range(2, ws.max_row + 1):
            lb = want.get(_norm(ws.cell(r, 1).value))
            if lb is None:
                continue
            for c, p in headers.items():
                v = ws.cell(r, c).value
                if _is_num(v):
                    out[lb].setdefault(p, v)
    if RATIO_SHEET in wb.sheetnames:
        ws = wb[RATIO_SHEET]
        hr = _find_header_row(ws)
        if hr is not None:
            cols = _period_columns(ws, hr)
            for row, label, _ in _targets(ws, hr, {"rows": {lb: "?" for lb in labels}, "ratio_rows": {}}):
                for c in cols:
                    v = ws.cell(row, c).value
                    if _is_num(v):
                        p = _period_label(wb, ws, hr, c)
                        if p is not None:
                            out[label].setdefault(p, v)
    return out


def _read_bs_df(ws) -> pd.DataFrame:
    """Sheet balance_sheet -> DataFrame ('item' + các cột kỳ dạng chuỗi, số hoặc NaN)."""
    last = max((c for c in range(1, ws.max_column + 1) if ws.cell(1, c).value not in (None, "")), default=1)
    cols = ["item"] + [str(ws.cell(1, c).value).strip() for c in range(2, last + 1)]
    rows = []
    for r in range(2, ws.max_row + 1):
        name = ws.cell(r, 1).value
        if name is None or str(name).strip() == "":
            continue
        rows.append([name] + [ws.cell(r, c).value if _is_num(ws.cell(r, c).value) else None
                              for c in range(2, last + 1)])
    df = pd.DataFrame(rows, columns=cols)
    for c in cols[1:]:
        df[c] = pd.to_numeric(df[c], errors="coerce")
    return df


def _same_frames(a: pd.DataFrame, b: pd.DataFrame) -> bool:
    if list(a.columns) != list(b.columns) or len(a) != len(b):
        return False
    if not (a["item"].astype(str) == b["item"].astype(str)).all():
        return False
    for c in a.columns[1:]:
        if not np.allclose(a[c].to_numpy(dtype=float), b[c].to_numpy(dtype=float),
                           rtol=1e-9, atol=1e-6, equal_nan=True):
            return False
    return True


def sync_balance_sheet(wb, mapping: dict, overwrite: bool):
    """Chèn + điền các dòng chi tiết ngân hàng trong balance_sheet. Trả về (trạng thái, thống kê, {tên dòng: {kỳ: số}})."""
    layout = mapping["layout"]
    if not layout or BS_SHEET not in wb.sheetnames:
        return "skipped", {}, {}
    import merge_financials  # dùng chung cách ghi + định dạng sheet báo cáo

    ws = wb[BS_SHEET]
    df = _read_bs_df(ws)
    names = bank_rows.extra_names(layout)
    main, old_extras = bank_rows.strip_extras(df, layout)
    extras = bank_rows.align_extras(old_extras, list(main.columns), layout)
    hand = read_hand_values(wb, names)
    note_values = read_note_values(wb)[0] if NOTE_SHEET in wb.sheetnames else {}
    extras, stat = bank_rows.fill_extras(extras, hand, note_values, mapping["rows"],
                                         overwrite=overwrite, skip_zero_codes=ZERO_IS_MISSING)
    final, missing = bank_rows.inject_extras(main, extras, layout)
    for anchor in missing:
        print(f"    CẢNH BÁO: không thấy dòng '{anchor}' trong balance_sheet -> nhóm dòng đi kèm được nối xuống cuối sheet.")

    values = {}
    for _, r in extras.iterrows():
        values[r["item"]] = {p: r[p] for p in extras.columns[1:] if not pd.isna(r[p])}

    if _same_frames(df, final):
        return "unchanged", stat, values

    # Ghi lại đúng sheet balance_sheet tại vị trí cũ (giống merge_financials). Số nguyên giữ dạng số nguyên.
    out = final.astype(object).where(final.notna(), None)
    for c in out.columns[1:]:
        out[c] = [int(v) if isinstance(v, float) and v == int(v) and abs(v) < 1e18 else v for v in out[c]]
    idx = wb.sheetnames.index(BS_SHEET)
    del wb[BS_SHEET]
    ws2 = wb.create_sheet(BS_SHEET, idx)
    merge_financials._write_dataframe(ws2, out)
    merge_financials._format_statement_sheet(ws2)
    return "changed", stat, values


def _bs_formula(ws, tmpl_row, col: int, header_row: int, label: str) -> str:
    """Công thức tra balance_sheet theo tên dòng, SAO từ dòng mẫu 'Cho vay khách hàng' cùng cột (giữ
    nguyên dải cột $B:$I / $B:$XFD của file và cách xử lý ô trống = 0 như mọi khoản mục khác)."""
    tmpl = ws.cell(tmpl_row, col).value if tmpl_row else None
    if (isinstance(tmpl, str) and tmpl.startswith("=IFERROR(INDEX(" + BS_SHEET + "!")
            and f'"{TEMPLATE_LABEL}"' in tmpl):
        return tmpl.replace(f'"{TEMPLATE_LABEL}"', f'"{label}"')
    col_letter = get_column_letter(col)
    return (f'=IFERROR(INDEX({BS_SHEET}!$B:$XFD,MATCH("{label}",{BS_SHEET}!$A:$A,0),'
            f'MATCH({col_letter}${header_row},{BS_SHEET}!$B$1:$XFD$1,0)),"")')


def _is_bs_link(v, label: str) -> bool:
    return isinstance(v, str) and v.startswith("=") and f'MATCH("{label}",{BS_SHEET}!' in v


def link_ratio_sheet(wb, ws, header_row: int, cols: list, mapping: dict, bs_values: dict, overwrite: bool) -> dict:
    """Ghi công thức vào chi_so_tai_chinh. Trả về thống kê."""
    st = {"filled": 0, "manual_kept": 0, "formula_kept": 0, "already": 0, "bs_linked": 0, "car_filled": 0}

    # (a) các dòng đã chuyển vào balance_sheet -> công thức tra balance_sheet
    if bs_values:
        all_rows = {lb: "?" for lb in mapping["all_rows"]}
        tmpl_row = next((r for r in range(header_row + 1, ws.max_row + 1)
                         if _norm(ws.cell(r, 1).value) == _norm(TEMPLATE_LABEL)), None)
        for row, label, _ in _targets(ws, header_row, {"rows": all_rows, "ratio_rows": {}}):
            have = bs_values.get(label)
            if have is None:
                continue
            for c in cols:
                v = ws.cell(row, c).value
                period = _period_label(wb, ws, header_row, c)
                if isinstance(v, str) and v.startswith("="):
                    if _is_bs_link(v, label):
                        st["already"] += 1
                    else:
                        st["formula_kept"] += 1
                    continue
                if _is_num(v) and period not in have:
                    st["manual_kept"] += 1      # số nhập tay chưa sang được balance_sheet -> không xoá
                    continue
                ws.cell(row, c).value = _bs_formula(ws, tmpl_row, c, header_row, label)
                st["bs_linked"] += 1

    # (b) dòng tỷ lệ (CAR): tra thẳng sheet note theo mã
    if NOTE_SHEET in wb.sheetnames:
        for row, label, code in _targets(ws, header_row, {"rows": {}, "ratio_rows": mapping["ratio_rows"]}):
            for c in cols:
                v = ws.cell(row, c).value
                if isinstance(v, str) and v.startswith("="):
                    st["already" if f"[{code}]" in v else "formula_kept"] += 1
                    continue
                if not _is_empty(v) and not overwrite:
                    st["manual_kept"] += 1
                    continue
                ws.cell(row, c).value = build_formula(code, get_column_letter(c), header_row)
                st["car_filled"] += 1
    st["filled"] = st["bs_linked"] + st["car_filled"]
    return st


def process_file(path: str, mapping: dict, overwrite: bool, check: bool) -> str:
    """Trả về 'changed' | 'unchanged' | 'skipped'."""
    wb = openpyxl.load_workbook(path)
    name = os.path.basename(path)
    try:
        if RATIO_SHEET not in wb.sheetnames or BS_SHEET not in wb.sheetnames:
            print(f"  Bỏ qua {name}: thiếu sheet '{BS_SHEET}' hoặc '{RATIO_SHEET}'.")
            return "skipped"
        ws = wb[RATIO_SHEET]
        header_row = _find_header_row(ws)
        if header_row is None:
            print(f"  Bỏ qua {name}: không thấy dòng '{HEADER_LABEL}' trong {RATIO_SHEET}.")
            return "skipped"
        cols = _period_columns(ws, header_row)

        # Chỉ áp dụng cho ngân hàng: có sheet note, hoặc chi_so_tai_chinh có các dòng nhóm nợ/tiền gửi.
        if NOTE_SHEET not in wb.sheetnames and not _targets(
                ws, header_row, {"rows": {lb: "?" for lb in mapping["all_rows"]}, "ratio_rows": {}}):
            print(f"  Bỏ qua {name}: không phải file ngân hàng (không có sheet '{NOTE_SHEET}' và không có dòng nhóm nợ/tiền gửi).")
            return "skipped"

        if check:
            if NOTE_SHEET not in wb.sheetnames:
                print(f"  Bỏ qua {name}: chưa có sheet '{NOTE_SHEET}'.")
                return "skipped"
            note_values, _ = read_note_values(wb)
            hand = read_hand_values(wb, mapping["all_rows"])
            compared = matched = 0
            mismatches = []
            for label, code in mapping["rows"].items():
                for period, v in hand.get(label, {}).items():
                    nv = note_values.get(code, {}).get(period)
                    if nv is None or (code in ZERO_IS_MISSING and nv == 0):
                        continue
                    compared += 1
                    if abs(nv - v) / max(abs(nv), abs(v), 1e-12) <= CHECK_TOLERANCE:
                        matched += 1
                    else:
                        mismatches.append((label, period, v, nv))
            print(f"  [{name}] so với thuyết minh: khớp {matched}/{compared} ô"
                  f" (dung sai {CHECK_TOLERANCE:.1%}).")
            for label, period, hand_v, nv in mismatches[:40]:
                print(f"    LỆCH  {label} | {period}: trong balance_sheet {hand_v:,.0f}  vs  thuyết minh {nv:,.0f}")
            if len(mismatches) > 40:
                print(f"    ... và {len(mismatches) - 40} ô lệch khác")
            return "unchanged"

        bs_status, stat, bs_values = sync_balance_sheet(wb, mapping, overwrite)
        ws = wb[RATIO_SHEET]           # sheet balance_sheet vừa ghi lại; chi_so_tai_chinh giữ nguyên
        st = link_ratio_sheet(wb, ws, header_row, cols, mapping, bs_values, overwrite)

        if bs_status != "skipped":
            print(f"  [{name}] balance_sheet: lấy {stat['hand']} ô từ số nhập tay cũ, {stat['note']} ô từ thuyết minh"
                  + (f", ghi đè {stat['overwritten']} ô" if stat["overwritten"] else "") + ".")
        print(f"  [{name}] chi_so_tai_chinh: nối {st['bs_linked']} ô vào balance_sheet, {st['car_filled']} ô CAR vào note;"
              f" giữ {st['manual_kept']} ô số, {st['formula_kept']} ô công thức riêng; {st['already']} ô đã nối từ trước.")
        if bs_status != "changed" and st["filled"] == 0:
            return "unchanged"

        tmp_fd, tmp_path = tempfile.mkstemp(suffix=".xlsx", prefix=".link_", dir=os.path.dirname(path))
        os.close(tmp_fd)
        try:
            wb.save(tmp_path)
            os.replace(tmp_path, path)
        finally:
            if os.path.exists(tmp_path):
                os.remove(tmp_path)
        return "changed"
    finally:
        wb.close()


def _ty(x) -> str:
    """Số tiền (VND) -> tỷ đồng, có dấu phân cách nghìn."""
    return f"{x / 1e9:,.0f}"


def _report_tables(labels, verdicts, details, code_names, current_map, detail: bool) -> None:
    """In (console) và ghi (GITHUB_STEP_SUMMARY) bảng so khớp: tổng hợp từng dòng + chi tiết từng kỳ."""
    md = ["## Dò mã thuyết minh: so khớp số nhập tay với sheet `note`", "",
          "| Dòng nhập tay | Mã đang trong map | Mã khớp nhất | Khớp | Kết luận |", "|---|---|---|---|---|"]
    print("\n=== BẢNG TỔNG HỢP ===")
    print(f"{'Dòng nhập tay':<34}{'Map hiện tại':<14}{'Khớp nhất':<12}{'Khớp':<10}Kết luận")
    for lb in labels:
        code, ok_n, cmp_n, verdict = verdicts.get(lb, (None, 0, 0, "không có dữ liệu"))
        cur = current_map.get(lb) or "-"
        print(f"{lb:<34}{cur:<14}{(code or '-'):<12}{f'{ok_n}/{cmp_n}':<10}{verdict}")
        md.append(f"| {lb} | {cur} | {code or '-'} | {ok_n}/{cmp_n} | {verdict} |")

    for lb in labels:
        code = verdicts.get(lb, (None,))[0]
        rows = details.get(lb, {}).get(code) if code else None
        if not rows:
            continue
        md += ["", f"### {lb} ↔ `{code}` {code_names.get(code, '')}".rstrip(), "",
               "| File | Kỳ | Nhập tay (tỷ) | Thuyết minh (tỷ) | Chênh | |", "|---|---|---:|---:|---:|---|"]
        if detail:
            print(f"\n--- {lb} <-> {code} ---")
            print(f"{'File':<12}{'Kỳ':<10}{'Nhập tay (tỷ)':>18}{'Thuyết minh (tỷ)':>20}{'Chênh':>9}")
        for fname, period, hand, nv in sorted(rows):
            diff = (nv - hand) / max(abs(hand), 1e-12)
            ok = abs(diff) <= LEARN_TOLERANCE
            md.append(f"| {fname} | {period} | {_ty(hand)} | {_ty(nv)} | {diff:+.2%} | {'✅' if ok else '❌'} |")
            if detail:
                print(f"{fname:<12}{period:<10}{_ty(hand):>18}{_ty(nv):>20}{diff:>+9.2%}{'' if ok else '  <-- LỆCH'}")

    summary = os.environ.get("GITHUB_STEP_SUMMARY")
    if summary:
        with open(summary, "a", encoding="utf-8") as f:
            f.write("\n".join(md) + "\n")


LEARN_TOLERANCE = 0.005     # số nhập tay thường làm tròn đến tỷ đồng -> cho lệch 0,5 %
LEARN_MIN_MATCHED = 3       # ít nhất 3 ô (kỳ) khớp mới tin
LEARN_MIN_RATIO = 0.8       # và khớp >= 80 % số ô so sánh được


def learn(symbols: list, write: bool, detail: bool = False) -> None:
    """Dò mã thuyết minh cho từng dòng nhập tay: với mỗi dòng, so số bạn đã nhập (khác 0) ở mọi kỳ,
    mọi mã trong `symbols`, với MỌI mã trong sheet note cùng kỳ; mã khớp nhiều nhất là ứng viên."""
    with open(MAP_PATH, encoding="utf-8") as f:
        raw = json.load(f)
    labels = [k for k in (raw.get("rows") or {}) if not k.startswith("_")]
    stats = {lb: {} for lb in labels}       # nhãn -> {mã: [so sánh được, khớp]}
    details = {lb: {} for lb in labels}     # nhãn -> {mã: [(file, kỳ, nhập tay, thuyết minh)]}
    code_names = {}
    files = 0
    for symbol in symbols:
        for suffix in PERIOD_SUFFIXES:
            path = os.path.join(FINANCIALS_DIR, symbol, f"{symbol}{suffix}.xlsx")
            if not os.path.exists(path):
                continue
            wb = openpyxl.load_workbook(path)
            try:
                if NOTE_SHEET not in wb.sheetnames:
                    print(f"  Bỏ qua {symbol}{suffix}.xlsx: chưa có sheet '{NOTE_SHEET}' (chạy fetch + merge trước).")
                    continue
                files += 1
                note_values, names = read_note_values(wb)
                code_names.update(names)
                hand = read_hand_values(wb, labels)     # balance_sheet (dòng chi tiết) + số nhập tay còn ở chi_so_tai_chinh
                for label in labels:
                    for period, v in hand[label].items():
                        if v == 0:
                            continue
                        for code, by_period in note_values.items():
                            nv = by_period.get(period)
                            if nv is None or nv == 0:
                                continue
                            st = stats[label].setdefault(code, [0, 0])
                            details[label].setdefault(code, []).append((f"{symbol}{suffix}", period, v, nv))
                            st[0] += 1
                            if abs(nv - v) / max(abs(nv), abs(v)) <= LEARN_TOLERANCE:
                                st[1] += 1
            finally:
                wb.close()
    if not files:
        print("Không có file nào có sheet note để dò.")
        return

    chosen = {}
    verdicts = {}                            # nhãn -> (mã hiển thị, khớp, so sánh, kết luận)
    for label in labels:
        ranked = sorted(((c, st) for c, st in stats[label].items() if st[1] > 0),
                        key=lambda kv: (kv[1][1] / kv[1][0], kv[1][1]), reverse=True)
        hand_cells = max((st[0] for st in stats[label].values()), default=0)
        print(f"\n{label}   (số nhập tay đối chiếu được: {hand_cells} ô)")
        if not ranked:
            print("   -> KHÔNG có mã nào khớp (thiếu số nhập tay, hoặc thuyết minh không có mục này).")
            verdicts[label] = (None, 0, hand_cells, "không có mã nào khớp")
            continue
        for code, (cmp_n, ok_n) in ranked[:3]:
            print(f"   {code}: khớp {ok_n}/{cmp_n}   {code_names.get(code, '')}")
        best_code, (b_cmp, b_ok) = ranked[0]
        ratio = b_ok / b_cmp
        ambiguous = False
        if len(ranked) > 1:
            r_cmp, r_ok = ranked[1][1]
            ambiguous = r_ok / r_cmp >= ratio - 0.1 and r_ok >= 0.8 * b_ok
        if b_ok < LEARN_MIN_MATCHED or ratio < LEARN_MIN_RATIO:
            print("   -> chưa đủ chắc chắn (ít ô khớp) — KHÔNG chọn.")
            verdicts[label] = (best_code, b_ok, b_cmp, "chưa đủ chắc chắn")
        elif ambiguous:
            print("   -> NHIỀU mã cùng khớp (chuỗi số trùng nhau) — KHÔNG chọn, cần xem tay.")
            verdicts[label] = (best_code, b_ok, b_cmp, "nhiều mã cùng khớp")
        else:
            chosen[label] = best_code
            print(f"   -> chọn {best_code}")
            verdicts[label] = (best_code, b_ok, b_cmp, "chọn")

    # một mã không được gán cho hai dòng
    by_code = {}
    for label, code in chosen.items():
        by_code.setdefault(code, []).append(label)
    for code, lbs in by_code.items():
        if len(lbs) > 1:
            print(f"\nMã {code} khớp cùng lúc {len(lbs)} dòng ({'; '.join(lbs)}) — bỏ cả hai, cần xem tay.")
            for lb in lbs:
                chosen.pop(lb, None)
                code_v = verdicts[lb]
                verdicts[lb] = (code_v[0], code_v[1], code_v[2], f"trùng với dòng khác ({code})")

    _report_tables(labels, verdicts, details, code_names, raw["rows"], detail)

    changes = {lb: c for lb, c in chosen.items() if (raw["rows"].get(lb) or "").lower() != c}
    print("\n=== KẾT LUẬN ===")
    if not changes:
        print("Không có thay đổi so với bank_note_map.json.")
    for lb, c in changes.items():
        old = raw["rows"].get(lb)
        print(f"  {lb}: {old or 'null'} -> {c}")
    if write and changes:
        raw["rows"].update(changes)
        raw["_da_do_tu_du_lieu_nhap_tay"] = ",".join(symbols)
        with open(MAP_PATH, "w", encoding="utf-8") as f:
            json.dump(raw, f, ensure_ascii=False, indent=2)
            f.write("\n")
        print("Đã ghi bank_note_map.json. Chạy lại link_bank_notes.py (không kèm --learn) để điền công thức.")
    elif changes:
        print("(Chưa ghi gì. Thêm --write để ghi vào bank_note_map.json.)")


def find_codes(path: str, keyword: str) -> None:
    wb = openpyxl.load_workbook(path, read_only=False, data_only=True)
    try:
        if NOTE_SHEET not in wb.sheetnames:
            print(f"  {os.path.basename(path)}: không có sheet '{NOTE_SHEET}'.")
            return
        ws = wb[NOTE_SHEET]
        kw = _norm(keyword)
        hits = 0
        for r in range(2, ws.max_row + 1):
            label = ws.cell(r, 1).value
            if label and kw in _norm(label):
                latest = next((ws.cell(r, c).value for c in range(ws.max_column, 1, -1)
                               if ws.cell(r, c).value is not None), None)
                shown = f"{latest:,.4f}".rstrip("0").rstrip(".") if isinstance(latest, (int, float)) else latest
                print(f"    {label}   (kỳ mới nhất có số: {shown})")
                hits += 1
        if not hits:
            print(f"    Không có dòng nào chứa '{keyword}'.")
    finally:
        wb.close()


def _resolve_symbols(arg: str) -> list:
    if arg and arg.strip():
        return [s.strip().upper() for s in arg.split(",") if s.strip()]
    if os.path.isdir(FINANCIALS_DIR):
        return sorted(d for d in os.listdir(FINANCIALS_DIR) if os.path.isdir(os.path.join(FINANCIALS_DIR, d)))
    return []


def main() -> None:
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("symbols", nargs="?", default="", help="Mã cách nhau dấu phẩy; bỏ trống = tất cả")
    ap.add_argument("--overwrite", action="store_true", help="Dòng đã có mã: ghi đè ô trong balance_sheet bằng số thuyết minh (khi đã sửa mã); CAR: thay luôn số nhập tay")
    ap.add_argument("--check", action="store_true", help="Chỉ so sánh số trong balance_sheet (và số nhập tay còn lại) với thuyết minh, không ghi")
    ap.add_argument("--find", metavar="TỪ_KHOÁ", help="Liệt kê dòng thuyết minh có tên chứa từ khoá")
    ap.add_argument("--learn", action="store_true", help="Dò mã thuyết minh bằng cách đối chiếu với số nhập tay")
    ap.add_argument("--write", action="store_true", help="Dùng với --learn: ghi kết quả vào bank_note_map.json")
    ap.add_argument("--detail", action="store_true", help="Dùng với --learn: in thêm bảng từng kỳ (nhập tay vs thuyết minh)")
    args = ap.parse_args()

    if args.learn:
        learn(_resolve_symbols(args.symbols), args.write, args.detail)
        return

    mapping = load_map()
    changed = []
    for symbol in _resolve_symbols(args.symbols):
        for suffix in PERIOD_SUFFIXES:
            path = os.path.join(FINANCIALS_DIR, symbol, f"{symbol}{suffix}.xlsx")
            if not os.path.exists(path):
                continue
            print(f"=== {symbol}{suffix} ===")
            try:
                if args.find:
                    find_codes(path, args.find)
                    continue
                if process_file(path, mapping, args.overwrite, args.check) == "changed":
                    changed.append(f"{symbol}{suffix}.xlsx")
            except Exception as e:  # một mã lỗi không làm hỏng các mã còn lại
                print(f"  LỖI khi xử lý {path}: {e}")

    if mapping["unmapped"] and not args.find:
        print("\nChưa có mã thuyết minh cho các dòng (điền vào bank_note_map.json sau khi xem sheet `note`):")
        for k in mapping["unmapped"]:
            print(f"  - {k}")

    out_path = os.environ.get("GITHUB_OUTPUT")
    if out_path and not (args.check or args.find):
        with open(out_path, "a", encoding="utf-8") as f:
            f.write(f"changed={','.join(changed)}\n")


if __name__ == "__main__":
    sys.exit(main())
