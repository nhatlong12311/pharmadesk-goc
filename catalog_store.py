"""Append reviewed codes to the live template without reserializing its pivot caches or links."""
import hashlib
import io
import os
import posixpath
import re
import tempfile
from contextlib import contextmanager
from pathlib import Path
from zipfile import ZipFile

from lxml import etree
from openpyxl.utils.cell import range_boundaries, get_column_letter
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE

SHEET = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
REL = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"


def reviewed_rows(items, decisions):
    if not isinstance(decisions, list) or not decisions:
        raise ValueError("Hãy chọn ít nhất một mã để lưu.")
    pending = {item["code"]: item for item in items}
    rows = []
    for entry in decisions:
        if not isinstance(entry, dict) or not isinstance(entry.get("code"), str):
            raise ValueError("Dữ liệu mã thuốc chưa hợp lệ.")
        code = entry["code"]
        original = pending.pop(code, None)
        if original is None:
            raise ValueError("Danh sách có mã trùng hoặc mã ngoài lần tổng hợp này.")
        values = []
        for field, label in [("name", "tên hiển thị"), ("group", "phân nhóm")]:
            value = entry.get(field)
            if not isinstance(value, str) or not value.strip() or len(value.strip()) > 255 or ILLEGAL_CHARACTERS_RE.search(value):
                raise ValueError(f"Mã {code}: hãy nhập {label} từ 1 đến 255 ký tự hợp lệ.")
            values.append(value.strip())
        rows.append((code, *values, original["unit"]))
    return rows


def _extend_range(ref, old_end, new_end, absolute=False):
    first_col, first_row, last_col, last_row = range_boundaries(ref)
    if last_row != old_end:
        return ref
    mark = "$" if absolute else ""
    return (f"{mark}{get_column_letter(first_col)}{mark}{first_row}:"
            f"{mark}{get_column_letter(last_col)}{mark}{new_end}")


def _append_to_workbook(original, destination, rows):
    with ZipFile(io.BytesIO(original)) as source, ZipFile(destination, "w") as target:
        workbook = etree.fromstring(source.read("xl/workbook.xml"))
        sheets = workbook.find(SHEET + "sheets")
        sheet = next(s for s in sheets if s.get("name") == "Sheet2")
        relations = etree.fromstring(source.read("xl/_rels/workbook.xml.rels"))
        rel = next(r for r in relations if r.get("Id") == sheet.get(REL))
        path = posixpath.normpath(posixpath.join("xl", rel.get("Target"))).lstrip("/")
        ws = etree.fromstring(source.read(path))
        data = ws.find(SHEET + "sheetData")
        last = data[-1] if len(data) else None
        old_end = int(last.get("r")) if last is not None else 0
        new_end = old_end + len(rows)
        if new_end > 1048576:
            raise ValueError("Sheet2 đã hết dòng trống.")
        for i, (code, name, group, unit) in enumerate(rows, old_end + 1):
            row = etree.SubElement(data, SHEET + "row", r=str(i))
            for col, value in (("B", code), ("C", name), ("I", unit), ("O", group)):
                if value:
                    cell = etree.SubElement(row, SHEET + "c", r=f"{col}{i}", t="inlineStr")
                    etree.SubElement(etree.SubElement(cell, SHEET + "is"), SHEET + "t").text = value
        dimension = ws.find(SHEET + "dimension")
        if dimension is not None:
            c1, r1, c2, r2 = range_boundaries(dimension.get("ref"))
            dimension.set("ref", f"{get_column_letter(min(2, c1))}{r1}:{get_column_letter(max(15, c2))}{max(new_end, r2)}")
        filters = ws.find(SHEET + "autoFilter")
        if filters is not None:
            filters.set("ref", _extend_range(filters.get("ref"), old_end, new_end))
        changed = {path: ws}
        for name in workbook.iter(SHEET + "definedName"):
            if name.get("name") != "_xlnm._FilterDatabase":
                continue
            m = re.fullmatch(r"('Sheet2'|Sheet2)!(\$?[A-Z]+\$?\d+:\$?[A-Z]+\$?\d+)", name.text or "")
            if m:
                name.text = m[1] + "!" + _extend_range(m[2], old_end, new_end, absolute=True)
                changed["xl/workbook.xml"] = workbook
        for entry in source.infolist():
            content = (etree.tostring(changed[entry.filename], encoding="UTF-8", xml_declaration=True, standalone=True)
                       if entry.filename in changed else source.read(entry))
            target.writestr(entry, content)


@contextmanager
def _catalog_lock(path):
    # Each application instance shares this lock when installed in the same folder.
    with path.with_suffix(".catalog.lock").open("a+b") as lock:
        if os.name == "nt":
            import msvcrt
            lock.seek(0)
            msvcrt.locking(lock.fileno(), msvcrt.LK_NBLCK, 1)
        else:
            import fcntl
            fcntl.flock(lock, fcntl.LOCK_EX | fcntl.LOCK_NB)
        yield  # Closing the handle also releases the OS lock.


def save_catalog(path, expected_digest, rows):
    with _catalog_lock(path):
        original = path.read_bytes()
        if hashlib.sha256(original).hexdigest() != expected_digest:
            raise ValueError("Mẫu tổng đã thay đổi. Hãy tổng hợp lại để rà soát theo Sheet2 mới nhất.")
        with tempfile.TemporaryDirectory(dir=path.parent, prefix=".catalog-") as tmp:
            new = Path(tmp) / path.name
            _append_to_workbook(original, new, rows)
            backup = Path(tmp) / "backup"
            backup.write_bytes(original)
            if path.read_bytes() != original:
                raise ValueError("Mẫu tổng vừa được sửa. Hãy tổng hợp lại.")
            os.replace(backup, path.with_suffix(".xlsx.bak"))
            os.replace(new, path)
