"""Discover the current batch and prepare an isolated input set for Crystal or Excel."""
import hashlib
import json
import os
import shutil
import stat
from pathlib import Path

import merge_outputs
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

    # DirEntry reuses the directory listing's metadata on Windows. Avoid a
    # separate lstat and Path allocation for every file on every refresh.
    pending = [folder]
    while pending:
        parent = pending.pop()
        prefix = "" if parent == folder else parent.relative_to(folder).as_posix() + "/"
        with os.scandir(parent) as entries:
            for entry in entries:
                name = entry.name
                try:
                    if entry.is_dir(follow_symlinks=False):
                        child = parent / name
                        if child not in (app_root, config_dir) and child.resolve() == child:
                            pending.append(child)
                        continue
                    if (name.startswith("~$") or name.casefold() in IGNORED or
                            not name.lower().endswith((".rpt", ".xls", ".xlsx")) or name.rfind(".") <= 0):
                        continue
                    st = entry.stat(follow_symlinks=False)
                    if (stat.S_ISREG(st.st_mode) and name.lower().endswith(".xlsx")
                            and merge_outputs.is_report_copy(parent / name)):
                        continue
                except FileNotFoundError:
                    continue  # The producer may move a file during the scan.
                if stat.S_ISREG(st.st_mode):
                    files.append((prefix + name, st.st_size, st.st_mtime_ns))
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


def cleanup_plan(folder, root, config, exports):
    """Collect only ordinary files within the explicitly named cleanup locations."""
    folder = Path(folder)
    scan(folder, root, config)  # apply the same source restrictions as a merge
    files = {}
    directories = []
    output_names = {name.casefold() for name in OUTPUT_NAMES.values()}

    def fail(exc):
        raise exc

    def collect(base, kind):
        if not base.exists() or base.resolve() != base:
            return
        for directory, children, names in os.walk(base, onerror=fail):
            parent = Path(directory)
            children[:] = [n for n in children if parent / n not in (root, config) and (parent / n).resolve() == parent / n]
            if kind == "workspace":
                directories.append(parent)
            rpt_stems = {Path(n).stem.casefold() for n in names if n.lower().endswith(".rpt")}
            for name in names:
                path = parent / name
                suffix = path.suffix.lower()
                if path.resolve() != path or not path.is_file():
                    continue
                if kind == "workspace":
                    files[path] = "temp"
                elif name.casefold() == "mau tong.xlsx" or name.startswith("~$"):
                    continue
                elif suffix == ".rpt" and kind == "source":
                    files[path] = "rpt"
                elif suffix in (".xls", ".xlsx") and (
                        kind == "excel" or name.casefold() in output_names or path.stem.casefold() in rpt_stems):
                    files[path] = "excel"
                elif suffix == ".tmp" or (kind in ("stage", "excel") and
                                          name.startswith("tmp") and len(name) == 11 and not suffix):
                    files[path] = "temp"

    collect(folder, "source")
    collect(root / "Excel_xuat", "excel")
    collect(root / "RPT", "stage")
    # Only synchronized copies are owned by PharmaDesk when an external source is in use.
    manifest = config / "SelectedFolder.json"
    if manifest.is_file():
        managed = json.loads(manifest.read_text(encoding="utf-8")).get("managed", {})
        for name in managed.get("rpt", []):
            if Path(name).name == name and name.lower().endswith(".rpt"):
                path = root / "RPT" / name
                if path.resolve() == path and path.is_file():
                    files.setdefault(path, "temp")
    for path in exports:
        if path.resolve() == path and path.is_file():
            files[path] = "excel"
    for base in (root, root / merge_outputs.DIRECTORY):
        if base.is_dir() and base.resolve() == base:
            for path in base.glob("pharmadesk-merge-*.xlsx"):
                if path.resolve() == path and path.is_file():
                    files[path] = "temp"
    for path in config.glob("pharmadesk-slips-*"):
        if path.is_dir():
            collect(path, "workspace")
    digest = hashlib.sha256(str(folder).encode())
    for path in sorted(files):
        st = path.stat()
        digest.update(json.dumps([str(path), st.st_mtime_ns, st.st_size, st.st_ino]).encode())
    return files, directories, digest.hexdigest()
