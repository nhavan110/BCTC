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

    rows = []
    main_records = main.to_dict("records")
    for idx, rec in enumerate(main_records):
        rows.append(rec)
        for g in anchors.get(idx, []):
            rows.extend(by_name[norm(n)] for n in g["rows"] if norm(n) in by_name)
    for g in layout:
        if id(g) not in placed:
            rows.extend(by_name[norm(n)] for n in g["rows"] if norm(n) in by_name)
    out = pd.DataFrame(rows, columns=columns) if rows else main.copy()
    return out.reset_index(drop=True), missing


def fill_extras(extras: pd.DataFrame, note_values: dict, codes: dict, skip_zero_codes=()):
    """Điền các dòng thêm bằng NGUYÊN số thuyết minh theo mã (không làm tròn, không chỉnh).

    Với mỗi ô: nếu thuyết minh có số ở kỳ đó thì ghi số đó (đè số cũ trong ô); nếu không thì để nguyên ô.
      note_values : {mã nob: {nhãn kỳ: số}}
      codes       : {tên dòng: mã nob}
    Trả về (extras mới, {"note": ô điền mới, "overwritten": ô số cũ bị thay}).
    """
    import math

    out = extras.copy()
    stat = {"note": 0, "overwritten": 0}
    periods = [c for c in out.columns if c != "item"]
    norm_codes = {norm(k): v for k, v in codes.items()}
    for i, name in out["item"].items():
        code = codes.get(name) or norm_codes.get(norm(name))
        nv = (note_values.get(code) or {}) if code else {}
        for p in periods:
            note_v = nv.get(p)
            if note_v is None or (code in skip_zero_codes and note_v == 0):
                continue
            cur = out.at[i, p]
            if pd.isna(cur):
                stat["note"] += 1
            elif (
                isinstance(cur, (int, float))
                and not isinstance(cur, bool)
                and isinstance(note_v, (int, float))
                and not isinstance(note_v, bool)
            ):
                if not math.isclose(float(cur), float(note_v), rel_tol=1e-9, abs_tol=1e-6):
                    stat["overwritten"] += 1
            elif cur != note_v:
                stat["overwritten"] += 1
            out.at[i, p] = note_v
    return out, stat
