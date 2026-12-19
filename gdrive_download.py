# -*- coding: utf-8 -*-
"""
Tải các file <MÃ>.xlsx (dữ liệu năm) VÀ <MÃ>_Q.xlsx (dữ liệu quý, nếu có)
từ thư mục Google Drive (GDRIVE_FOLDER_ID) về đúng vị trí
financials/<MÃ>/<MÃ>.xlsx và financials/<MÃ>/<MÃ>_Q.xlsx, để dùng làm bản
NỀN cho merge_financials.py (giữ nguyên sheet do bạn tự tạo, vd
"chi_so_tai_chinh", và giữ lịch sử dữ liệu đã có).

Cấu trúc thư mục trên Google Drive (GDRIVE_FOLDER_ID là thư mục GỐC):
    <thư mục gốc>/
        FPT/
            FPT.xlsx
        HPG/
            HPG.xlsx
        MWG/
            MWG.xlsx
            MWG_Q.xlsx        (tự tạo thêm nếu muốn theo dõi theo quý)
        ...
Mỗi mã có 1 thư mục con cùng tên; bên trong có thể chứa file <MÃ>.xlsx
(năm) và/hoặc file <MÃ>_Q.xlsx (quý). File nào không có trên Drive thì
được bỏ qua (không lỗi) — vd nếu chưa tạo <MÃ>_Q.xlsx cho mã nào thì
script chỉ tải phần dữ liệu năm cho mã đó.

Chạy TRƯỚC fetch_full_financials.py và merge_financials.py.

Chạy:
    python gdrive_download.py                    # tải tất cả mã có thư mục con trên Drive
    python gdrive_download.py HPG,TCB,FPT          # chỉ tải các mã chỉ định (nếu có trên Drive)
"""

import os
import shutil
import sys

from gdrive_utils import (
    get_drive_service,
    get_folder_id,
    list_subfolders,
    list_xlsx_files,
    download_file,
)

FINANCIALS_DIR = "financials"

# "" -> file năm (<MÃ>.xlsx), "_Q" -> file quý (<MÃ>_Q.xlsx).
FILE_SUFFIXES = ["", "_Q"]


def main():
    prune = "--prune" in sys.argv[1:]
    args = [a for a in sys.argv[1:] if a != "--prune"]
    wanted_symbols = None
    if args:
        wanted_symbols = {s.strip().upper() for s in args[0].split(",") if s.strip()}

    service = get_drive_service()
    folder_id = get_folder_id()
    symbol_folders = list_subfolders(service, folder_id)

    if not symbol_folders:
        print("Không tìm thấy thư mục con nào (theo mã) trong thư mục Drive gốc. Bỏ qua bước tải xuống.")
        return

    drive_symbols = {s.upper() for s in symbol_folders}

    # Chỉ xoá thư mục mã ở cục bộ khi chạy với --prune để tránh xoá nhầm mã mới thêm trên Git.
    if prune and not wanted_symbols and os.path.isdir(FINANCIALS_DIR):
        for local_sym in sorted(os.listdir(FINANCIALS_DIR)):
            local_path = os.path.join(FINANCIALS_DIR, local_sym)
            if os.path.isdir(local_path) and local_sym.upper() not in drive_symbols:
                print(f"  Xoá thư mục '{local_sym}' ở cục bộ (không còn trên Google Drive).")
                shutil.rmtree(local_path)

    downloaded = 0
    for symbol, sub_folder_id in sorted(symbol_folders.items()):
        symbol_upper = symbol.upper()
        if wanted_symbols and symbol_upper not in wanted_symbols:
            continue

        files_in_subfolder = list_xlsx_files(service, sub_folder_id)

        found_any = False
        for suffix in FILE_SUFFIXES:
            name = f"{symbol_upper}{suffix}.xlsx"
            file_id = files_in_subfolder.get(name)
            dest_path = os.path.join(FINANCIALS_DIR, symbol_upper, name)
            if file_id is None:
                # Nếu trên Drive không còn file này (vd đã bỏ <MÃ>_Q.xlsx) -> chỉ xoá khi --prune
                if prune and not wanted_symbols and os.path.exists(dest_path):
                    print(f"  Xoá {dest_path} (không còn trên Google Drive).")
                    os.remove(dest_path)
                continue
            found_any = True
            print(f"  Tải {symbol}/{name} (Drive id={file_id}) -> {dest_path}")
            download_file(service, file_id, dest_path)
            downloaded += 1

        if not found_any:
            print(f"  Bỏ qua '{symbol}': không tìm thấy file .xlsx nào trong thư mục con.")
            local_sym_dir = os.path.join(FINANCIALS_DIR, symbol_upper)
            if prune and not wanted_symbols and os.path.isdir(local_sym_dir):
                shutil.rmtree(local_sym_dir)

    print(f"Hoàn tất: đã tải {downloaded} file từ Google Drive.")


if __name__ == "__main__":
    main()
