"""
Các dòng chi tiết của NGÂN HÀNG nằm ngay trong sheet `balance_sheet`:

    Cho vay khách hàng            (dòng cha)
      Cho vay khách hàng          (dòng gộp)
        + Nợ đủ tiêu chuẩn        <- dòng thêm
        + Nợ cần chú ý
        + Nợ dưới tiêu chuẩn
        + Nợ nghi ngờ
        + Nợ có khả năng mất vốn
        Cho vay KDBĐS
      Dự phòng rủi ro cho vay khách hàng
    ...
    Tiền gửi của khách hàng
        + Tiền gửi không kỳ hạn   <- dòng thêm
        + Tiền gửi có kỳ hạn
        + Tiền gửi vốn chuyên dùng
        + Tiền ký quỹ

Tên dòng và vị trí chèn khai báo ở `bank_note_map.json` (khoá "balance_sheet_layout"):
    {"after": "<tên dòng đứng trước>", "occurrence": <lần xuất hiện thứ n của tên đó, tính từ 1>,
     "rows": ["<dòng 1>", "<dòng 2>", ...]}

Module này chỉ xử lý DataFrame (cột 'item' + các cột kỳ dạng chuỗi), dùng chung cho:
    - merge_financials.py : gỡ các dòng thêm ra trước khi gộp rồi chèn lại đúng chỗ, để các dòng này
                            không bị coi là "khoản mục cũ không khớp" và không bị đẩy xuống cuối sheet.
    - link_bank_notes.py  : điền số (nhập tay cũ + thuyết minh) và chèn dòng vào file Excel.
"""

import json
import os

import numpy as np
import pandas as pd

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
MAP_PATH = os.path.join(SCRIPT_DIR, "bank_note_map.json")


def norm(value) -> str:
    """Khoá so khớp tên dòng: không phân biệt hoa/thường, gộp khoảng trắng (kể cả NBSP)."""
    return " ".join(str(value).replace("\xa0", " ").split()).casefold() if value is not None else ""


def load_layout(path: str = MAP_PATH) -> list:
    """Trả về [{"after": str, "occurrence": int, "rows": [str, ...]}, ...]; [] nếu không có khai báo."""
    if not os.path.exists(path):
        return []
    with open(path, encoding="utf-8") as f:
        raw = json.load(f)
    out = []
    for g in raw.get("balance_sheet_layout") or []:
        rows = [r for r in (g.get("rows") or []) if isinstance(r, str) and r.strip()]
        if g.get("after") and rows:
            out.append({"after": g["after"], "occurrence": int(g.get("occurrence") or 1), "rows": rows})
    return out


def extra_names(layout: list) -> list:
    """Tên các dòng thêm theo đúng thứ tự khai báo."""
    return [r for g in layout for r in g["rows"]]


def strip_extras(df: pd.DataFrame, layout: list, exclude=()):
    """Tách df thành (df không có dòng thêm, df chỉ gồm dòng thêm).

    `exclude`: tên (đã chuẩn hoá) mà dữ liệu API TỰ có -> không coi là dòng thêm, để nguyên.
    """
    if df is None:
        return None, None
    names = {norm(n) for n in extra_names(layout)} - set(exclude)
    if not names:
        return df, df.iloc[0:0].copy()
    is_extra = df["item"].map(norm).isin(names)
    return df[~is_extra].reset_index(drop=True), df[is_extra].reset_index(drop=True)


def blank_extras(columns, layout: list, exclude=()) -> pd.DataFrame:
    """DataFrame các dòng thêm với toàn bộ giá trị rỗng (theo đúng thứ tự khai báo)."""
    names = [n for n in extra_names(layout) if norm(n) not in set(exclude)]
    df = pd.DataFrame({"item": names})
    for c in columns:
        if c != "item":
            df[c] = np.nan
    return df[list(columns)] if "item" in columns else df


def align_extras(extras: pd.DataFrame, columns, layout: list, exclude=()) -> pd.DataFrame:
    """Đưa các dòng thêm cũ về đúng tập cột `columns`, đủ mọi dòng khai báo, đúng thứ tự khai báo."""
    base = blank_extras(columns, layout, exclude)
    if extras is None or extras.empty:
        return base
    old = {norm(r["item"]): r for _, r in extras.iterrows()}
    for i, name in enumerate(base["item"]):
        src = old.get(norm(name))
        if src is None:
            continue
        for c in columns:
            if c != "item" and c in src.index and not pd.isna(src[c]):
                base.loc[i, c] = src[c]
    return base


def inject_extras(main: pd.DataFrame, extras: pd.DataFrame, layout: list):
    """Chèn các dòng thêm vào `main` ngay dưới dòng neo của từng nhóm.

    Trả về (df, thiếu_neo): thiếu_neo là danh sách tên neo không tìm thấy -> nhóm đó bị nối xuống cuối sheet.
    """
    by_name = {norm(r["item"]): r for _, r in extras.iterrows()}
    columns = list(main.columns)

    # vị trí neo -> các dòng cần chèn dưới nó
    seen, anchors = {}, {}
    wanted = {}
    for g in layout:
        wanted.setdefault((norm(g["after"]), g["occurrence"]), []).append(g)
    for idx, name in enumerate(main["item"].map(norm)):
        seen[name] = seen.get(name, 0) + 1
        for g in wanted.get((name, seen[name]), []):
            anchors.setdefault(idx, []).append(g)

    placed = {id(g) for gs in anchors.values() for g in gs}
    missing = [g["after"] for g in layout if id(g) not in placed]

    pieces = []
    for idx in range(len(main)):
        pieces.append(main.iloc[[idx]])
        for g in anchors.get(idx, []):
            rows = [by_name[norm(n)] for n in g["rows"] if norm(n) in by_name]
            if rows:
                pieces.append(pd.DataFrame(rows).reindex(columns=columns))
    for g in layout:
        if id(g) not in placed:
            rows = [by_name[norm(n)] for n in g["rows"] if norm(n) in by_name]
            if rows:
                pieces.append(pd.DataFrame(rows).reindex(columns=columns))
    out = pd.concat(pieces, ignore_index=True) if pieces else main.copy()
    return out.reset_index(drop=True), missing


def fill_extras(extras: pd.DataFrame, hand: dict, note_values: dict, codes: dict,
                overwrite: bool = False, skip_zero_codes=()):
    """Điền ô còn trống của các dòng thêm.

    Thứ tự ưu tiên cho MỖI ô:  số đã có trong ô  >  số bạn nhập tay trước đây (`hand`)  >  thuyết minh (`note_values`).
      hand        : {tên dòng: {nhãn kỳ: số}}
      note_values : {mã nob: {nhãn kỳ: số}}
      codes       : {tên dòng: mã nob}  (dòng chưa có mã thì không điền từ thuyết minh)
    overwrite=True: với dòng ĐÃ có mã, ô nào thuyết minh có số thì ghi đè (dùng khi sửa lại mã sai).
    Trả về (extras mới, {"hand": số ô lấy từ nhập tay, "note": số ô lấy từ thuyết minh, "overwritten": số ô bị ghi đè}).
    """
    out = extras.copy()
    stat = {"hand": 0, "note": 0, "overwritten": 0}
    periods = [c for c in out.columns if c != "item"]
    for i, name in out["item"].items():
        hv = hand.get(name) or {}
        code = codes.get(name)
        nv = (note_values.get(code) or {}) if code else {}
        for p in periods:
            cur = out.at[i, p]
            note_v = nv.get(p)
            if note_v is not None and code in skip_zero_codes and note_v == 0:
                note_v = None
            if overwrite and note_v is not None:
                if not pd.isna(cur) and abs(float(cur) - float(note_v)) > 0.5:
                    stat["overwritten"] += 1
                if pd.isna(cur) or abs(float(cur) - float(note_v)) > 0.5:
                    out.at[i, p] = note_v
                continue
            if not pd.isna(cur):
                continue
            if p in hv and hv[p] is not None:
                out.at[i, p] = hv[p]
                stat["hand"] += 1
            elif note_v is not None:
                out.at[i, p] = note_v
                stat["note"] += 1
    return out, stat
