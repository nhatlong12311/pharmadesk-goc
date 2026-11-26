"""Discover the current batch and prepare an isolated input set for Crystal or Excel."""
import hashlib
import json
import os
import shutil
from pathlib import Path

from slip_metadata import OUTPUT_NAMES

IGNORED = {name.casefold() for name in (*OUTPUT_NAMES.values(), "Mau tong.xlsx")}


def scan(folder, app_root, config_dir):
    folder = Path(folder).resolve()
    if not folder.is_dir():
        raise ValueError(f"Không mở được thư mục nguồn: {folder}. Hãy kết nối lại hoặc đổi thư mục.")
    if folder == folder.parent or folder == app_root or folder == config_dir or config_dir in folder.parents:
        raise ValueError("Hãy chọn thư mục chứa phiếu, thay vì thư mục ổ đĩa hoặc thư mục phần mềm.")

    if app_root in folder.parents and not any(base == folder or base in folder.parents
                                              for base in (app_root / "RPT", app_root / "Excel_xuat")):
        raise ValueError("Hãy chọn thư mục RPT, Excel_xuat hoặc thư mục phiếu bên ngoài phần mềm.")

    files = []

    def scan_error(exc):
        raise exc

    for directory, dirs, names in os.walk(folder, onerror=scan_error):
        parent = Path(directory)
        dirs[:] = [d for d in dirs if parent / d not in (app_root, config_dir) and (parent / d).resolve() == parent / d]
        for name in names:
            path = parent/name
            if (name.startswith("~$") or name.casefold() in IGNORED or
                    path.suffix.lower() not in (".rpt", ".xls", ".xlsx") or path.is_symlink()):
                continue
            if path.is_file():
                st = path.stat()
                files.append((path.relative_to(folder).as_posix(), st.st_size, st.st_mtime_ns))
    files.sort()
    signature = hashlib.sha256(json.dumps([str(folder), files], ensure_ascii=True).encode()).hexdigest()
    return files, signature


def stage(folder, rows, target):
    """Flatten nested folders for Crystal, keeping colliding basenames distinct."""
    target.mkdir()
    names = set()
    staged = {}
    for relative, size, modified in rows:
        src = folder / relative
        dest = target / src.name
        index = 2
        while dest.name.casefold() in names:
            dest = target / f"{src.stem}_{index}{src.suffix}"
            index += 1
        if src.resolve() != src:
            raise ValueError(f"Đường dẫn đã thay đổi: {relative}. Hãy làm mới danh sách.")
        shutil.copyfile(src, dest)
        st = src.stat()
        if (st.st_size, st.st_mtime_ns) != (size, modified) or dest.stat().st_size != size:
            raise ValueError(f"Tệp đang thay đổi: {relative}. Hãy chờ lưu xong rồi tổng hợp lại.")
        names.add(dest.name.casefold())
        staged[dest.name] = relative
    return staged
