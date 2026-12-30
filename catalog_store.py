"""Read and edit the shared catalog without reserializing template caches or links."""
import hashlib
import io
import os
import posixpath
import re
import tempfile
from contextlib import contextmanager
from functools import lru_cache
from itertools import groupby
from pathlib import Path
from threading import Lock
from zipfile import ZipFile

from lxml import etree
from openpyxl.utils.cell import range_boundaries, get_column_letter, column_index_from_string
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
from openpyxl.cell.rich_text import CellRichText, TextBlock

SHEET = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
REL = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"
CATALOG_NAME_HEADER = "Tên hiển thị PharmaDesk"
CATALOG_SEARCH_LIMIT = 50


class CatalogConflictError(ValueError):
    """The workbook changed after the caller selected a catalog entry."""


class CatalogPublishError(RuntimeError):
    """Publishing failed and the original template could not be restored."""


def catalog_name_column(ws, headers=None):
    """Find the optional display-name override without assuming a column position."""
    cells = ws[1] if headers is None else headers
    return min((cell.column for cell in cells if _cell_text(cell.value) == CATALOG_NAME_HEADER),
               default=None)


def catalog_name_override(ws, row, column=None):
    """Read the literal override with its formatting, if the drug has one."""
    column = catalog_name_column(ws) if column is None else column
    if column is None:
        return None
    value = ws.cell(row, column).value
    if value is None or not str(value).strip():
        return None
    return value if isinstance(value, CellRichText) else str(value).strip()


def display_name_runs(value):
    """Canonical (literal text, bold) pairs for the editor and print preview."""
    parts = value if isinstance(value, CellRichText) else (value,)
    runs = []
    for part in parts:
        text = str(part)
        if text:
            bold = isinstance(part, TextBlock) and bool(part.font.b)
            if runs and runs[-1][1] == bold:
                runs[-1] = (runs[-1][0] + text, bold)
            else:
                runs.append((text, bold))
    return tuple(runs)


def _validate_runs(name, runs):
    if not isinstance(runs, list) or not 1 <= len(runs) <= len(name):
        raise ValueError("Định dạng tên thuốc không hợp lệ.")
    validated = []
    for run in runs:
        if (not isinstance(run, list) or len(run) != 2 or not isinstance(run[0], str)
                or not run[0] or not isinstance(run[1], bool)):
            raise ValueError("Định dạng tên thuốc không hợp lệ.")
        text, bold = run
        if validated and validated[-1][1] == bold:
            validated[-1] = (validated[-1][0] + text, bold)
        else:
            validated.append((text, bold))
    if "".join(text for text, _ in validated) != name:
        raise ValueError("Định dạng chưa khớp với tên hiển thị.")
    return tuple(validated)


def _cell_text(value):
    return "" if value is None else str(value).strip()


def _source_runs(cell):
    """Mirror the merge's trimmed text, including whole-cell and inline bold."""
    from Gop_va_sort_AZ import bold_characters

    text = _cell_text(cell.value)
    if not text:
        return ()
    if not isinstance(cell.value, CellRichText):
        return ((text, True),) if cell.font.b else ()
    raw = str(cell.value)
    start = len(raw) - len(raw.lstrip())
    chars = list(bold_characters(cell))[start:start + len(text)]
    if not any(bold for _, bold in chars):
        return ()
    return tuple(("".join(ch for ch, _ in parts), bold)
                 for bold, parts in groupby(chars, key=lambda pair: pair[1]))


def catalog_layout(ws):
    """Collect codes, the last occupied column and headers in one pass over Sheet2."""
    # With openpyxl 3.1, iter_rows() creates every missing cell in the rectangle.
    # One formatted cell at XFD1048576 must not expand that rectangle in memory.
    codes, headers = [], []
    last_column = 15  # O is reserved for the group, even on an empty sheet.
    for cell in ws._cells.values():
        if cell.value is not None:
            last_column = max(last_column, cell.column)
            if cell.row == 1:
                headers.append(cell)
            elif cell.column == 2:
                codes.append(cell)
    codes.sort(key=lambda cell: cell.row)
    return codes, last_column, headers


_snapshot_lock = Lock()


def _snapshot_for(original):
    # Concurrent searches for a newly edited file should only parse it once.
    with _snapshot_lock:
        return _catalog_snapshot(original)


@lru_cache(maxsize=2)
def _catalog_snapshot(original):
    # Keying by bytes makes external Excel edits visible even when file timestamps
    # are preserved. The cached dictionaries are internal and never mutated.
    from merge_template import read_template
    from common import norm
    from Gop_va_sort_AZ import catalog_display_name, is_blank

    wb = read_template(original)
    try:
        if "Sheet2" not in wb.sheetnames:
            raise ValueError("Mẫu tổng chưa có Sheet2 để tra cứu thuốc.")
        ws = wb["Sheet2"]
        by_code, rows_by_code, groups = {}, {}, {"Khác"}
        overrides, ambiguous, source_formats = set(), set(), {}
        names_differ, groups_differ = set(), set()
        codes, last_column, headers = catalog_layout(ws)
        name_column = catalog_name_column(ws, headers)
        for cell in codes:
            number = cell.row
            code = _cell_text(cell.value)
            if not code:
                continue
            name_cell, strength_cell = ws.cell(number, 3), ws.cell(number, 6)
            override = catalog_name_override(ws, number, name_column) if name_column else None
            if override is not None:
                overrides.add(code)
            else:
                overrides.discard(code)
            name = override if override is not None else (
                catalog_display_name(name_cell, strength_cell) if not is_blank(name_cell.value) else "")
            raw_group = _cell_text(ws.cell(number, 15).value)
            group = raw_group or "Khác"
            groups.add(group)
            # Existing merge lookup selects the last row for duplicate codes.
            item = {"code": code, "name": str(name), "name_runs": display_name_runs(name), "group": group,
                    "unit": _cell_text(ws.cell(number, 9).value),
                    "source_name": _cell_text(name_cell.value),
                    "strength": _cell_text(strength_cell.value)}
            source_formats[code] = {
                field: runs for field, source in (("source_runs", name_cell), ("strength_runs", strength_cell))
                if (runs := _source_runs(source))
            }
            previous = by_code.get(code)
            if previous:
                if any(previous[key] != item[key] for key in ("source_name", "strength", "unit")):
                    ambiguous.add(code)
                # The last row drives lookup, but every row must match after a sync.
                if previous["name_runs"] != item["name_runs"]:
                    names_differ.add(code)
                if previous["group"] != item["group"]:
                    groups_differ.add(code)
            by_code[code] = item
            rows_by_code.setdefault(code, []).append((number, raw_group))
        # Normalize once per workbook revision, after duplicate codes have been
        # resolved. Entries contain folded code, normalized code/name, and item.
        search_index = tuple((code.casefold(), norm(code), norm(item["name"]), item)
                             for code, item in by_code.items())
        # For a blank search no code can match exactly. Punctuation-only codes
        # normalize to the empty string and still sort ahead of other codes.
        initial = sorted(search_index, key=lambda e: (bool(e[1]), e[0]))[:CATALOG_SEARCH_LIMIT]
        return {"revision": hashlib.sha256(original).hexdigest(), "by_code": by_code,
                "overrides": overrides, "ambiguous": ambiguous, "source_formats": source_formats,
                "names_differ": names_differ, "groups_differ": groups_differ,
                "rows_by_code": rows_by_code, "groups": sorted(groups, key=str.casefold),
                "name_column": name_column, "last_column": last_column,
                "search_index": search_index, "initial": initial}
    finally:
        wb.close()


def export_catalog(path):
    """Read all codes for synchronization without exposing the cached dictionaries."""
    snapshot = _snapshot_for(Path(path).read_bytes())
    return snapshot["revision"], {
        code: dict(item, override=code in snapshot["overrides"], ambiguous=code in snapshot["ambiguous"],
                   names_differ=code in snapshot["names_differ"], groups_differ=code in snapshot["groups_differ"],
                   group_set=bool(snapshot["rows_by_code"][code][-1][1]), **snapshot["source_formats"][code])
        for code, item in snapshot["by_code"].items()
    }


def search_catalog(path, query=""):
    from common import norm

    snapshot = _snapshot_for(Path(path).read_bytes())
    query = str(query or "").strip()
    if query:
        folded_query = query.casefold()
        term = norm(query)
        items = [entry for entry in snapshot["search_index"]
                 if not term or term in entry[1] or term in entry[2]]
        items.sort(key=lambda entry: (entry[0] != folded_query, entry[1] != term,
                                      not entry[1].startswith(term), entry[0]))
        matched = len(items)
    else:
        items = snapshot["initial"]
        matched = len(snapshot["by_code"])
    return {"ok": True, "revision": snapshot["revision"],
            "items": [dict(entry[3]) for entry in items[:CATALOG_SEARCH_LIMIT]],
            "groups": list(snapshot["groups"]), "total": len(snapshot["by_code"]),
            "matched": matched, "limit": CATALOG_SEARCH_LIMIT}


def _validated_edit_text(value, label, limit=255):
    if not isinstance(value, str) or not value.strip() or len(value.strip()) > limit:
        raise ValueError(f"Hãy nhập {label} từ 1 đến {limit} ký tự.")
    if any(not (ch in "\t\n\r" or 0x20 <= ord(ch) <= 0xD7FF or
                0xE000 <= ord(ch) <= 0xFFFD or 0x10000 <= ord(ch) <= 0x10FFFF) for ch in value):
        raise ValueError(f"{label.capitalize()} chứa ký tự không hợp lệ.")
    return value.strip()


def _set_xml_text(row, column, value, runs=()):
    reference = f"{get_column_letter(column)}{row.get('r')}"
    cell = next((c for c in row if c.tag == SHEET + "c" and c.get("r") == reference), None)
    if cell is None:
        cell = etree.Element(SHEET + "c", r=reference)
        position = len(row)
        for i, other in enumerate(row):
            if other.tag != SHEET + "c" or column_index_from_string(re.sub(r"\d", "", other.get("r"))) > column:
                position = i
                break
        row.insert(position, cell)
    for child in list(cell):
        cell.remove(child)
    cell.set("t", "inlineStr")
    inline = etree.SubElement(cell, SHEET + "is")
    formatted = any(bold for _, bold in runs)
    parts = runs if formatted else ((value, False),)
    for part, bold in parts:
        parent = etree.SubElement(inline, SHEET + "r") if formatted else inline
        if formatted:
            props = etree.SubElement(parent, SHEET + "rPr")
            etree.SubElement(props, SHEET + "b", val="1" if bold else "0")
        text = etree.SubElement(parent, SHEET + "t")
        text.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
        text.text = part
    if row.get("spans"):
        first, last = (int(n) for n in row.get("spans").split(":", 1))
        row.set("spans", f"{min(first, column)}:{max(last, column)}")


def _edit_workbook(original, destination, snapshot, changes, additions=()):
    """Patch Sheet2 once for both existing codes and new rows, including filters."""
    with ZipFile(io.BytesIO(original)) as source, ZipFile(destination, "w") as target:
        workbook = etree.fromstring(source.read("xl/workbook.xml"))
        sheet = next(s for s in workbook.find(SHEET + "sheets") if s.get("name") == "Sheet2")
        relations = etree.fromstring(source.read("xl/_rels/workbook.xml.rels"))
        rel = next(r for r in relations if r.get("Id") == sheet.get(REL))
        path = posixpath.normpath(posixpath.join("xl", rel.get("Target"))).lstrip("/")
        ws = etree.fromstring(source.read(path))
        data = ws.find(SHEET + "sheetData")
        xml_rows = {int(row.get("r")): row for row in data}
        old_end = max(xml_rows, default=1)
        new_end = old_end + len(additions)
        if new_end > 1048576:
            raise ValueError("Sheet2 đã hết dòng trống.")
        column = snapshot["name_column"] if snapshot else None
        rename = (any(name is not None for name, _, _ in changes.values()) or
                  any(name is not None for _, _, name, _, _ in additions))
        if rename and column is None:
            column = snapshot["last_column"] + 1
            if column > 16384:
                raise ValueError("Sheet2 đã hết cột trống để lưu tên hiển thị.")
            if 1 not in xml_rows:
                xml_rows[1] = etree.Element(SHEET + "row", r="1")
                data.insert(0, xml_rows[1])
            _set_xml_text(xml_rows[1], column, CATALOG_NAME_HEADER)
        for code, (name, runs, group) in changes.items():
            for number, raw_group in snapshot["rows_by_code"][code]:
                row = xml_rows[number]
                if group is not None and raw_group != group:
                    _set_xml_text(row, 15, group)
                if name is not None:
                    _set_xml_text(row, column, name, runs)
        for number, (code, drug, name, runs, group) in enumerate(additions, old_end + 1):
            row = etree.SubElement(data, SHEET + "row", r=str(number))
            _set_xml_text(row, 2, code)
            _set_xml_text(row, 3, drug["source_name"], drug.get("source_runs", ()))
            if drug["strength"]:
                _set_xml_text(row, 6, drug["strength"], drug.get("strength_runs", ()))
            if drug["unit"]:
                _set_xml_text(row, 9, drug["unit"])
            if group:
                _set_xml_text(row, 15, group)
            if name is not None:
                _set_xml_text(row, column, name, runs)
        dimension = ws.find(SHEET + "dimension")
        if dimension is not None:
            c1, r1, c2, r2 = range_boundaries(dimension.get("ref"))
            if additions:
                c1, r2 = min(c1, 2), max(r2, new_end)
            dimension.set("ref", f"{get_column_letter(c1)}{min(r1, 1)}:"
                          f"{get_column_letter(max(c2, 15, column if rename else 0))}{r2}")
        changed = {path: ws}
        if additions and _extend_filters(ws, workbook, old_end, new_end):
            changed["xl/workbook.xml"] = workbook
        target.comment = source.comment
        for entry in source.infolist():
            content = (etree.tostring(changed[entry.filename], encoding="UTF-8", xml_declaration=True, standalone=True)
                       if entry.filename in changed else source.read(entry))
            target.writestr(entry, content)


def _validated_drug(drug, *, sync=False):
    fields = {"source_name": "tên gốc", "strength": "hàm lượng", "unit": "đơn vị tính"}
    if (not isinstance(drug, dict) or not fields.keys() <= drug.keys()
            or drug.keys() - fields.keys() - {"source_runs", "strength_runs"}):
        raise ValueError("Thông tin thuốc mới không hợp lệ.")
    result = {}
    for key, label in fields.items():
        text = drug[key]
        if text == "" and (sync or key != "source_name"):
            result[key] = ""
            continue
        if _validated_edit_text(text, label, limit=32767) != text:
            raise ValueError(f"{label.capitalize()} có khoảng trắng ở đầu hoặc cuối.")
        result[key] = text
    for field, value in (("source_runs", "source_name"), ("strength_runs", "strength")):
        if field in drug:
            result[field] = _validate_runs(result[value], drug[field])
    return result


def _validated_edits(edits, *, sync=False):
    if not isinstance(edits, list):
        raise ValueError("Danh sách thay đổi danh mục không hợp lệ.")
    result = {}
    limit = 32767 if sync else 255
    for edit in edits:
        if (not isinstance(edit, dict) or set(edit) - {"code", "name", "name_runs", "group", "new"}
                or not ("name" in edit or "group" in edit or "new" in edit)
                or ("name_runs" in edit and "name" not in edit)):
            raise ValueError("Thông tin thay đổi thuốc không hợp lệ.")
        code = edit.get("code")
        if not isinstance(code, str) or not code or code != code.strip():
            raise ValueError("Hãy chọn một mã thuốc có sẵn trong danh mục.")
        if code in result:
            raise ValueError("Danh sách thay đổi có mã thuốc trùng.")
        if sync or "new" in edit:
            _validated_edit_text(code, "mã dược", limit)
        name = _validated_edit_text(edit["name"], "tên hiển thị", limit) if "name" in edit else None
        group = _validated_edit_text(edit["group"], "phân nhóm", limit) if "group" in edit else None
        runs = _validate_runs(name, edit["name_runs"]) if "name_runs" in edit else None
        drug = _validated_drug(edit["new"], sync=sync) if "new" in edit else None
        result[code] = name, runs, group, drug
    return result


def _save_edits(path, expected_digest, edits, *, sync):
    if not isinstance(expected_digest, str) or not expected_digest:
        raise ValueError("Hãy tải lại danh mục trước khi lưu thuốc.")
    validated = _validated_edits(edits, sync=sync)
    path = Path(path)
    with _catalog_lock(path):
        original = path.read_bytes()
        if hashlib.sha256(original).hexdigest() != expected_digest:
            raise CatalogConflictError("Danh mục đã thay đổi. Hãy tìm và chọn lại thuốc trước khi lưu.")
        snapshot = _snapshot_for(original)
        changes, additions = {}, []
        for code, (name, runs, group, drug) in validated.items():
            current = snapshot["by_code"].get(code)
            if drug is not None:
                if current is not None:
                    raise CatalogConflictError(f"Mã {code} đã có trong danh mục. Hãy tìm lại thuốc trước khi sửa.")
                additions.append((code, drug, name, runs or (), group))
                continue
            if current is None:
                if sync:
                    raise CatalogConflictError(f"Mã {code} chưa có trong danh mục.")
                raise ValueError("Mã thuốc không còn trong danh mục. Hãy tìm và chọn lại thuốc.")
            rename = name is not None and ((sync and code in snapshot["names_differ"]) or
                                           name != current["name"] or
                                           (runs is not None and runs != current["name_runs"]))
            if sync:
                regroup = group is not None and (group != current["group"] or code in snapshot["groups_differ"])
            else:
                regroup = group is not None and any(raw != group for _, raw in snapshot["rows_by_code"][code])
            if rename or regroup:
                changes[code] = (name if rename else None, runs or (), group if regroup else None)
        if not changes and not additions:
            return snapshot, 0
        with tempfile.TemporaryDirectory(dir=path.parent, prefix=".catalog-") as tmp:
            new = Path(tmp) / path.name
            _edit_workbook(original, new, snapshot, changes, additions)
            updated = new.read_bytes()
            # Parse before replacing the live file so malformed edits cannot be published.
            updated_snapshot = _snapshot_for(updated)
            backup = Path(tmp) / "backup"
            backup.write_bytes(original)
            if path.read_bytes() != original:
                raise CatalogConflictError("Mẫu tổng vừa được sửa. Hãy tìm và chọn lại thuốc trước khi lưu.")
            os.replace(backup, path.with_suffix(".xlsx.bak"))
            os.replace(new, path)
        return updated_snapshot, len(changes) + len(additions)


def update_catalog_drug(path, expected_digest, code, name, group, name_runs=None):
    """Edit one known code, applying its chosen group/name to duplicate rows too."""
    edit = {"code": code, "name": name, "group": group}
    if name_runs is not None:
        edit["name_runs"] = name_runs
    snapshot, count = _save_edits(path, expected_digest, [edit], sync=False)
    return {"revision": snapshot["revision"], "item": dict(snapshot["by_code"][code]), "changed": bool(count)}


def add_catalog_drug(path, expected_digest, code, source_name, strength, unit, group, name=""):
    """Append one drug from the local editor without replacing an existing code."""
    edit = {"code": code, "new": {"source_name": source_name, "strength": strength, "unit": unit},
            "group": group}
    if name != "":
        edit["name"] = name
    snapshot, count = _save_edits(path, expected_digest, [edit], sync=False)
    return {"revision": snapshot["revision"], "item": dict(snapshot["by_code"][code]), "changed": bool(count)}


def apply_catalog_edits(path, expected_digest, edits):
    """Apply matching edits and explicit new codes as one revision and one backup, or none."""
    snapshot, count = _save_edits(path, expected_digest, edits, sync=True)
    return {"revision": snapshot["revision"], "changed": bool(count), "count": count}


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


def _extend_filters(ws, workbook, old_end, new_end):
    """Expand matching filters and indicate whether workbook.xml changed."""
    filters = ws.find(SHEET + "autoFilter")
    if filters is not None:
        filters.set("ref", _extend_range(filters.get("ref"), old_end, new_end))
    changed = False
    for name in workbook.iter(SHEET + "definedName"):
        if name.get("name") != "_xlnm._FilterDatabase":
            continue
        m = re.fullmatch(r"('Sheet2'|Sheet2)!(\$?[A-Z]+\$?\d+:\$?[A-Z]+\$?\d+)", name.text or "")
        if m:
            ref = m[1] + "!" + _extend_range(m[2], old_end, new_end, absolute=True)
            if name.text != ref:
                name.text = ref
                changed = True
    return changed


def _append_to_workbook(original, destination, rows):
    additions = [(code, {"source_name": name, "unit": unit, "strength": ""}, None, (), group)
                 for code, name, group, unit in rows]
    _edit_workbook(original, destination, None, {}, additions)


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


def save_catalog_with_report(path, expected_digest, rows, report_path,
                             render_report, validate_current):
    """Prepare both workbooks; restore the template if publishing the report fails.

    render_report(new_template, new_report) writes only the staged report.
    validate_current() checks the caller's source/report/template identities and
    is called under the catalog lock, before preparation and before publication.
    """
    path, report_path = Path(path), Path(report_path)
    with _catalog_lock(path):
        validate_current()
        original = path.read_bytes()
        if hashlib.sha256(original).hexdigest() != expected_digest:
            raise CatalogConflictError("Mẫu tổng đã thay đổi. Hãy tổng hợp lại trước khi lưu danh mục.")
        original_report = report_path.read_bytes()
        with tempfile.TemporaryDirectory(dir=path.parent, prefix=".catalog-") as temp:
            work = Path(temp)
            new_template, new_report = work / path.name, work / report_path.name
            _append_to_workbook(original, new_template, rows)
            render_report(new_template, new_report)
            updated_template, updated_report = new_template.read_bytes(), new_report.read_bytes()
            if not updated_report:
                raise ValueError("Chưa tạo được phiếu đã cập nhật. Hãy thử lưu lại.")
            identities = {"template_digest": hashlib.sha256(updated_template).hexdigest(),
                          "report_digest": hashlib.sha256(updated_report).hexdigest()}
            backup, rollback = work / "backup", work / "rollback"
            backup.write_bytes(original)
            rollback.write_bytes(original)
            validate_current()
            if path.read_bytes() != original or report_path.read_bytes() != original_report:
                raise CatalogConflictError("Mẫu hoặc phiếu vừa được sửa. Hãy kiểm tra và tổng hợp lại trước khi lưu.")
            os.replace(backup, path.with_suffix(".xlsx.bak"))
            template_published = False
            try:
                os.replace(new_template, path)
                template_published = True
                os.replace(new_report, report_path)
            except OSError:
                if template_published:
                    try:
                        # Never overwrite an independent edit while recovering.
                        if path.read_bytes() != updated_template:
                            raise CatalogConflictError("Mẫu tổng đã được sửa trong lúc khôi phục.")
                        os.replace(rollback, path)
                    except Exception as restore_error:
                        raise CatalogPublishError(
                            "Chưa cập nhật được phiếu và chưa khôi phục được mẫu tổng. "
                            "Không lưu tiếp phiên này. Bản mẫu trước lần lưu nằm ở Mau tong.xlsx.bak."
                        ) from restore_error
                raise
        return identities

