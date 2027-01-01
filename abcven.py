# -*- coding: utf-8 -*-
"""
PharmaDesk - Báo cáo phân tích ABC/VEN
Nguon vao: file Excel (danh muc thuoc su dung trong thang) -> phan tich ABC/VEN -> dien vao mau Word.
Chi dung openpyxl/xlrd/python-docx (khong nap pandas) de mo nhanh.
"""
import hashlib
import shutil
import tempfile
import unicodedata
from decimal import Decimal
from functools import lru_cache
from itertools import chain
import bisect, copy, datetime, json, math, re, threading
from pathlib import Path

from common import save_document, iter_sheets, sheet_headers, sheet_rows, atomic_write_json, save_data_workbook, fill_rows, file_routes, find_par, guarded, norm, repl_group, safe, set_cell, set_par, upload

CFG = {"root": Path("."), "data": Path(".")}
_LOCK = threading.Lock()

# ----------------------------------------------------------------------------- tien ich
def num(v):
    if v is None or isinstance(v, bool):
        return 0.0
    if isinstance(v, (int, float)):
        value = float(v)
        if not math.isfinite(value):
            raise ValueError("Số liệu phải là số hữu hạn.")
        return value
    s = str(v).strip().replace(" ", "")
    if not s:
        return 0.0
    if re.fullmatch(r"-?\d{1,3}(\.\d{3})+(,\d+)?", s):
        s = s.replace(".", "").replace(",", ".")
    elif "," in s and "." not in s and s.count(",") == 1:
        s = s.replace(",", ".")
    elif re.fullmatch(r"-?\d{1,3}(,\d{3})+(\.\d+)?", s):
        s = s.replace(",", "")
    try:
        value = float(s)
    except ValueError:
        raise ValueError(f"Số liệu không hợp lệ: {v!r}") from None
    if not math.isfinite(value):
        raise ValueError("Số liệu phải là số hữu hạn.")
    return value


def validate_period(month, year):
    if not 1 <= month <= 12 or not 2000 <= year <= 2100:
        raise ValueError("Tháng hoặc năm báo cáo không hợp lệ.")


def f0(n):
    return f"{int(round(n)):,}".replace(",", ".")


def pct(x, d=2):
    return f"{x:.{d}f}".replace(".", ",") + "%"


def word(d):
    return "tăng" if d > 0 else "giảm" if d < 0 else "không đổi"


def prev_period(m, y):
    return (12, y - 1) if m == 1 else (m - 1, y)


def next_period(m, y):
    return (1, y + 1) if m == 12 else (m + 1, y)


def init(root, data_dir):
    CFG["root"] = Path(root)
    CFG["data"] = Path(data_dir)
    for sub in ("Lich_su", "Bao_cao"):
        (CFG["data"] / sub).mkdir(parents=True, exist_ok=True)


def _map_header(row):
    hs = [norm(c) for c in row]
    cols, used = {}, set()

    def take(field, test):
        if field in cols:
            return
        for i, h in enumerate(hs):
            if i in used or not h:
                continue
            if test(h):
                cols[field] = i
                used.add(i)
                return

    take("ma", lambda h: h in ("ma duoc", "ma thuoc"))
    take("ten", lambda h: h == "ten thuoc")
    take("ten", lambda h: h.startswith("ten thuoc") or h == "ten biet duoc")
    take("hc", lambda h: h in ("hoat chat", "ten hoat chat"))
    take("hl", lambda h: h in ("ham luong", "nong do ham luong"))
    take("qc", lambda h: h in ("quy cach", "quy cach dong goi", "quy cach dong goi thuoc"))
    take("ven", lambda h: h == "ven")
    take("provisional", lambda h: h == "tien tam ven e")
    take("nuoc", lambda h: h.startswith("nuoc san xuat") or h == "nuoc sx")
    take("dvt", lambda h: h in ("dvt", "don vi tinh"))
    take("gia", lambda h: h in ("don gia", "gia", "don gia binh quan"))
    take("sl", lambda h: "so luong" in h or h.startswith("bhyt") or h == "sl")
    take("tt", lambda h: "thanh tien" in h or h == "thanhtien")
    take("hang", lambda h: h in ("phan hang", "phan hang abc", "hang abc", "hang"))
    take("nhom", lambda h: h in ("phan nhom", "nhom"))
    take("stt", lambda h: h == "stt")
    return cols


def _valid_header(c):
    return "ten" in c and "ven" in c and ("tt" in c or ("gia" in c and "sl" in c))


def _text(value):
    # Excel .xls readers return integral codes as floats. Keep text codes and their leading zeroes.
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return "" if value is None else str(value).strip()


def _source_totals():
    return {"rows": 0, "invalid": 0, "total": 0.0, "excluded": 0.0, "unknown": 0}


def _exclude(stats, reviews, line, status, note):
    """Keep signed known adjustments separate from unquantifiable exclusions."""
    stats["invalid"] += 1
    if line["amount"] is None:
        stats["unknown"] += 1
    else:
        stats["excluded"] += line["amount"]
    reviews.append(dict(line, status=status, note="Không tính vào ABC/VEN. " + note, excluded=True))


def _input_info(rows, sources, reviews, warnings, temporary_ven_total, period=None):
    for name, stats in sources.items():
        if not stats["rows"]:
            warnings.append(f"{name} không có dòng nào được tính. Kiểm tra tệp và các cột dữ liệu.")
        if stats["invalid"]:
            warnings.append(f"{name} có {stats['invalid']} dòng không tính vào báo cáo, "
                            f"tổng đã xác định {f0(stats['excluded'])} đồng, "
                            f"{stats['unknown']} dòng chưa xác định số tiền.")
    if temporary_ven_total:
        warnings.append(f"Tạm tính VEN E cho {f0(temporary_ven_total)} đồng thiếu hoặc sai nhóm VEN.")
    if not rows:
        raise ValueError("Không có dòng thuốc hợp lệ có thành tiền dương. " + " ".join(warnings))
    info = {"rows": len(rows), "total": sum(r["tt"] for r in rows),
            "raw_rows": sum(s["rows"] for s in sources.values()), "sources": sources,
            "warnings": warnings, "reviews": reviews, "has_class": all(r["hang"] for r in rows),
            "temporary_ven_total": temporary_ven_total, "period": period}
    if reviews:
        warnings.append(f"{len(reviews)} cảnh báo cần rà soát trước khi lập báo cáo.")
        # An acknowledgement covers only the current data and its original source lines.
        payload = json.dumps([reviews, rows, sources, period], ensure_ascii=False, sort_keys=True).encode()
        info["review_id"] = hashlib.sha256(payload).hexdigest()
    return info


def _verified_ven(value, issues, notes):
    ven = _text(value).upper()
    if ven in ("V", "E", "N"):
        return ven, False
    issues.append("VEN không hợp lệ" if ven else "Chưa có VEN")
    notes.append(f"VEN gốc {ven or '(trống)'}. Tạm tính E, cần xác minh.")
    return "E", True


def _summary_period(value):
    if isinstance(value, datetime.date):
        month, year = value.month, value.year
    else:
        match = re.fullmatch(r"(?:thang )?(\d{1,2}) (?:nam )?(\d{4})", norm(value))
        if not match:
            return None
        month, year = map(int, match.groups())
    validate_period(month, year)
    return {"month": month, "year": year}


def read_drug_file(path, sheet=None):
    """Read the best matching drug table and its workbook-level reporting period."""
    best = period = reported_total = None
    prior_warnings = []
    for name, count, headers in sheet_headers(path, 15):
        if name.casefold() == "tong_hop" and headers and len(headers[0]) >= 2:
            period = _summary_period(headers[0][1])
            if (norm(headers[0][0]) == "bao cao abc ven" and len(headers) >= 3
                    and len(headers[2]) >= 2 and norm(headers[2][0]) == "tong thanh tien"
                    and _text(headers[2][1])):
                reported_total = num(headers[2][1])
        if name.casefold() == "doi_soat_nguon":
            for entry in headers[1:]:
                if len(entry) >= 6 and entry[0] == "Tổng" and num(entry[3]) > 0:
                    prior_warnings.append(f"Tệp đã xuất từng loại {f0(num(entry[3]))} dòng, "
                                          f"số tiền đã xác định {f0(num(entry[4]))} đồng. "
                                          "Xem trang Doi_soat_nguon của tệp đầu vào.")
        if sheet is not None and name != sheet:
            continue
        for hi, row in enumerate(headers):
            c = _map_header(row)
            if _valid_header(c):
                score = len(c) + (3 if "hang" in c else 0) + (2 if "ma" in c else 0)
                n = count - hi - 1
                if best is None or (score, n) > (best[0], best[1]):
                    best = (score, n, name, hi, c)
                break
    if best is None:
        raise ValueError("Không tìm thấy bảng thuốc trong file Excel. Cần có các cột: Tên thuốc, VEN và Thành tiền "
                         "(hoặc Đơn giá + Số lượng).")
    _, _, sname, hi, c = best
    rows, warnings, reviews = [], prior_warnings, []
    stats, temporary_ven_total = _source_totals(), 0.0
    for rowno, r in enumerate(sheet_rows(path, sname, hi + 2), hi + 2):
        def get(key):
            return r[c[key]] if key in c and c[key] < len(r) else None
        ten, ma = _text(get("ten")), _text(get("ma"))
        if norm(ten or ma or get("stt") or r[0]) in ("grand total", "total", "tong", "tong cong"):
            continue
        if not ten and not ma and not any(_text(get(k)) for k in ("sl", "gia", "tt")):
            continue
        if not ma and isinstance(get("stt"), str) and re.search(r"[A-Za-z]", get("stt")):
            ma = _text(get("stt"))  # Older files store the drug code in STT.
        try:
            gia, sl = num(get("gia")), num(get("sl"))
            # An explicit zero or credit must never be replaced by a positive product.
            if _text(get("tt")):
                tt = num(get("tt"))
            elif _text(get("gia")) and _text(get("sl")) and not (gia < 0 and sl < 0):
                tt = num(gia * sl)
            else:
                tt = None
        except ValueError as exc:
            raise ValueError(f"{sname}, dòng {rowno}. {exc}") from exc
        line = dict(source=sname, row=rowno, ma=ma, ten=ten, amount=tt,
                    hl=_text(get("hl")), qc=_text(get("qc")))
        if tt is None or tt <= 0:
            _exclude(stats, reviews, line, "Thiếu thành tiền" if tt is None else "Thành tiền không dương",
                     "Kiểm tra thành tiền, hàng trả hoặc điều chỉnh trong tệp nguồn.")
            continue
        issues, notes = [], []
        if gia > 0 and sl > 0 and not math.isclose(tt, gia*sl, rel_tol=1e-9, abs_tol=.5):
            issues.append("Chênh lệch thành tiền")
            notes.append(f"Giữ thành tiền gốc {f0(tt)} đồng. Đơn giá nhân số lượng bằng {f0(gia*sl)} đồng.")
        if not ten:
            ten = f"Chưa rõ tên ({ma or f'dòng {rowno}'})"
            issues.append("Thiếu tên thuốc")
            notes.append(f"Tạm ghi {ten}.")
        ven, temporary = _verified_ven(get("ven"), issues, notes)
        provisional = tt if temporary else 0
        if not temporary and ven == "E" and num(get("provisional")) > 0:
            provisional = num(get("provisional"))
            if provisional > tt and not math.isclose(provisional, tt):
                raise ValueError(f"Dòng {rowno} có tiền tạm VEN E lớn hơn thành tiền.")
            issues.append("Tạm tính VEN E từ lần xuất trước")
            notes.append(f"Cần xác minh VEN cho {f0(provisional)} đồng.")
        temporary_ven_total += provisional
        if issues:
            reviews.append(dict(line, status=" / ".join(issues), note=" ".join(notes)))
        hang = _text(get("hang")).upper()
        rows.append(dict(ma=ma, ten=ten, hc=_text(get("hc")), hl=line["hl"], qc=line["qc"],
                         ven=ven, dvt=_text(get("dvt")), gia=gia, sl=sl, tt=tt, provisional=provisional,
                         hang=hang if hang in ("A", "B", "C") else ""))
        stats["rows"] += 1
        stats["total"] += tt
    if reported_total is not None and not math.isclose(reported_total, stats["total"], rel_tol=1e-9, abs_tol=.005):
        reviews.append(dict(source=sname, row=None, ma="", ten="", amount=stats["total"]-reported_total,
                            status="Tổng tiền khác trang Tong_hop",
                            note=f"Chi tiết {f0(stats['total'])} đồng, trang Tong_hop {f0(reported_total)} đồng. "
                                 "Kiểm tra tệp gốc trước khi dùng số tiền từ chi tiết."))
    if "hc" not in c:
        warnings.append("File không có cột Hoạt chất, mục theo dõi hoạt chất sẽ trống.")
    info = _input_info(rows, {sname: stats}, reviews, warnings, temporary_ven_total, period)
    info["sheet"] = sname
    return rows, info


# ----------------------------------------------------------------------------- 4 nguon xuat + danh muc

def _read_strict_catalog(path):
    """Fallback for ISO Strict OOXML exports (not handled by older openpyxl)."""
    import zipfile, xml.etree.ElementTree as ET
    with zipfile.ZipFile(path) as z:
        shared = []
        if 'xl/sharedStrings.xml' in z.namelist():
            root = ET.fromstring(z.read('xl/sharedStrings.xml'))
            shared = [''.join(t.text or '' for t in si.iter() if t.tag.endswith('}t')) for si in root]
        names = [x for x in z.namelist() if re.fullmatch(r'xl/worksheets/sheet\d+\.xml', x, re.I)]
        if not names: raise ValueError('Không tìm thấy sheet trong danh mục.')
        all_rows = []
        with z.open(names[0]) as stream:
            for _, el in ET.iterparse(stream, events=('end',)):
                if not el.tag.endswith('}row'): continue
                cells = [None] * 35
                for cell in el:
                    if not cell.tag.endswith('}c'): continue
                    ref = cell.attrib.get('r',''); letters = re.match(r'[A-Z]+',ref)
                    if not letters: continue
                    col = 0
                    for ch in letters.group():col=col*26+ord(ch)-64
                    if col > 35: continue
                    val = next((x.text for x in cell if x.tag.endswith('}v')),None)
                    if cell.attrib.get('t') == 's' and val is not None:val=shared[int(val)]
                    if cell.attrib.get('t') == 'inlineStr':
                        val=''.join(x.text or '' for x in cell.iter() if x.tag.endswith('}t'))
                    cells[col-1] = val
                all_rows.append(cells)
                el.clear()
        return all_rows


def _valid_drug_code(code):
    # Short codes and all-numeric codes (including zero) occur in real exports.
    return bool(code) and norm(code) not in ("ma duoc", "ma thuoc", "ma duoc vat tu", "ma dvt", "ma vt")


def _largest_sheet_rows(path):
    # max giữ sheet đầu tiên khi có nhiều sheet dài bằng nhau.
    name, _, _ = max(sheet_headers(path, 0), key=lambda sheet: sheet[1])
    return sheet_rows(path, name)


def _load_catalog(path):
    try:
        data = _largest_sheet_rows(path)
    except Exception:
        data = _read_strict_catalog(path)
    found, duplicates = {}, []
    for line, row in enumerate(data, 1):
        # In a sparse workbook AA may be empty for every code. Still require
        # the layout through I, so an outpatient B/C/E/G report is not a catalog.
        if len(row) < 9:
            continue
        def get(i):
            return _text(row[i]) if i < len(row) else ""
        code = get(1).upper()
        if not _valid_drug_code(code) or not get(2) or norm(code) in ("tong", "tong cong", "total"):
            continue
        item = dict(ma=code, ten=get(2), hl=get(5), hc=get(4), dvt=get(8),
                    qc=get(10), ven=get(26).upper(), line=line)
        old = found.setdefault(code, item)
        if old is not item and (unit_identity(old["ten"]) != unit_identity(item["ten"])
                                or _catalog_identity(old) != _catalog_identity(item)):
            duplicates.append(code)
    if not found:
        raise ValueError("Kiểm tra cấu trúc danh mục dược, mã ở cột B, tên ở C, đơn vị ở I và VEN ở AA.")
    return found, duplicates


@lru_cache(maxsize=8192)
def unit_identity(value):
    """Fold case and spacing, retaining symbols such as %, /, + and micro."""
    text = unicodedata.normalize("NFKC", _text(value)).casefold().replace("đ", "d")
    text = "".join(c for c in unicodedata.normalize("NFD", text) if unicodedata.category(c) != "Mn")
    text = re.sub(r"(?:μg|mcg)\b", "ug", text)
    text = re.sub(r"(?<=\d),(?=\d)", ".", text)
    text = re.sub(r"(?<=\d)\s+(?=(?:ug|mg|kg|g|ml|l|mmol|mol|meq|iu|ui)\b)", "", text)
    return re.sub(r"\s*([/+%])\s*", r"\1", " ".join(text.split()))


def drug_identity(row):
    return tuple(unit_identity(row.get(k)) for k in ("ten", "hl", "qc"))


_UNITS = r"(?:mcg|ug|mg|kg|g|ml|l|mmol|mol|meq|iu|ui|%)"
_NUMBER = r"\d+(?:[.,]\d+)?"
_STRENGTH = re.compile(
    rf"({_NUMBER})\s*({_UNITS})(?![a-z])"
    rf"(?:\s*/\s*({_NUMBER})?\s*({_UNITS})(?![a-z]))?", re.I)


@lru_cache(maxsize=8192)
def _strengths(value):
    text = unicodedata.normalize("NFKC", str(value)).casefold().replace("μg", "ug")
    result = []
    for amount, unit, divisor, denominator in _STRENGTH.findall(text):
        result.append((Decimal(amount.replace(",", ".")), unit.replace("mcg", "ug"),
                       Decimal((divisor or "1").replace(",", ".")), denominator))
    return tuple(result)


def _catalog_identity(drug):
    return tuple(unit_identity(drug[k]) for k in ('hl', 'qc', 'ven', 'hc', 'dvt'))


def _match_reported(raw, by_name):
    # Match decorations only for suggestions. Never strip the original name from the review.
    name = norm(raw.split(' (')[0])
    candidates = by_name.get(name, [])
    if not candidates:
        candidates = [drug for space in re.finditer(" ", name) if space.start() >= 8
                      for drug in by_name.get(name[:space.start()], ())]
    if len({norm(d['ten']) for d in candidates}) != 1:
        return None
    doses = _strengths(raw)
    if doses:
        candidates = [d for d in candidates if doses == (_strengths(d['hl']) or _strengths(d['ten']))]
    elif name not in by_name:
        # An unrecognised suffix may be a strength or another formulation.
        return None
    if len({_catalog_identity(d) for d in candidates}) == 1:
        return candidates[0]
    return None


def _issue_values(row, inpatient):
    """Return (quantity, signed amount, problem, note) for a fixed-column issue record."""
    def value(i):
        return row[i] if i < len(row) and _text(row[i]) else None

    if inpatient:
        p, j, q = value(15), value(9), value(16)
        if p is None or q is None:
            return None, None, "Thiếu dữ liệu nội trú", "Kiểm tra đúng tệp nội trú và cột J, P, Q."
        issued = num(p)
        if issued <= 0:
            return None, None, "Số lượng P không dương", "Không thể tính đơn giá nội trú Q/P."
        qty, price = issued - num(j), num(q) / issued
    else:
        if value(4) is None or value(6) is None:
            return None, None, "Thiếu dữ liệu ngoại trú", "Kiểm tra đúng tệp ngoại trú và cột E, G."
        qty, price = num(value(4)), num(value(6))
    amount = num(qty * price)
    if qty <= 0:
        return qty, amount, "Số lượng không dương", "Kiểm tra hàng trả hoặc điều chỉnh."
    if price <= 0:
        return qty, amount, "Đơn giá không hợp lệ", "Kiểm tra đơn giá ở tệp nguồn."
    return qty, amount, "", ""


def prepare_four_files(khu, bhyt, noi, dm):
    """Reconcile issues against the catalog, keeping excluded and tentative amounts traceable."""
    catalog, duplicates = _load_catalog(dm)
    duplicate_codes = set(duplicates)
    by_name = None
    warnings, reviews, conflicts = [], [], []
    stats, grouped, seen_ven = {}, {}, {}
    temporary_ven_total = 0.0
    if duplicate_codes:
        warnings.append(f"{len(duplicate_codes)} mã lặp có thông tin khác nhau trong danh mục, cần đối chiếu VEN.")
    for name, path in [("Ngoại trú khu C", khu), ("Ngoại trú BHYT", bhyt), ("Nội trú", noi)]:
        inpatient = name == "Nội trú"
        source = stats[name] = _source_totals()
        for rowno, row in enumerate(_largest_sheet_rows(path), 1):
            def get(i):
                return _text(row[i]) if i < len(row) else ""
            code, reported = get(1).upper(), get(2)
            if norm(code or reported or get(0)) in ("tong", "tong cong", "total", "grand total"):
                continue
            if code and not _valid_drug_code(code):
                continue
            if norm(reported) in ("ten thuoc", "ten duoc", "ten biet duoc") and norm(code) in ("ma", ""):
                continue
            if not any(get(i) for i in (4, 6, 9, 15, 16)) and not (code and reported):
                continue
            line = dict(source=name, row=rowno, ma=get(1), ten=reported)
            try:
                qty, amount, problem, note = _issue_values(row, inpatient)
            except ValueError as exc:
                qty, amount, problem, note = None, None, "Sai dữ liệu số", str(exc)
            line["amount"] = amount
            if problem:
                _exclude(source, reviews, line, problem, note)
                continue
            if not (code or reported):
                _exclude(source, reviews, line, "Thiếu cả mã và tên thuốc", "Kiểm tra dòng xuất.")
                continue
            item = None if code in duplicate_codes else catalog.get(code)
            issues, notes = [], []
            doses = _strengths(reported)
            expected = item and (_strengths(item["hl"]) or _strengths(item["ten"]))
            if doses and expected and doses != expected:
                issues.append("Chưa đối chiếu")
                notes.append(f"Hàm lượng khác danh mục ({item['ten']} {item['hl']}). Giữ riêng theo tên nguồn.")
                item = None
            elif item is None:
                if by_name is None:
                    by_name = {}
                    for drug in catalog.values():
                        if drug["ma"] not in duplicate_codes:
                            by_name.setdefault(norm(drug["ten"]), []).append(drug)
                if code not in duplicate_codes and reported:
                    item = _match_reported(reported, by_name)
                if item:
                    issues.append("Tự tìm theo tên/hàm lượng/quy cách")
                    notes.append(f"Đề xuất {item['ma']} ({item['ten']}). Kiểm tra trước khi chấp nhận.")
                else:
                    issues.append("Chưa đối chiếu")
                    notes.append("Mã trùng trong danh mục." if code in duplicate_codes else "Không khớp danh mục.")
            source_unit = "" if inpatient else get(3)
            if item:
                ten, hl, qc, hc, dvt = (item[k] for k in ("ten", "hl", "qc", "hc", "dvt"))
                if source_unit and dvt and unit_identity(source_unit) != unit_identity(dvt):
                    issues.append("Khác đơn vị")
                    notes.append(f"Nguồn ghi {source_unit}, danh mục ghi {dvt}. Giữ riêng, không quy đổi.")
                    dvt = source_unit
                elif not dvt:
                    dvt = source_unit
            else:
                ten, hl, qc, hc, dvt = reported, "", "", "", source_unit
            if not ten:
                ten = f"Chưa rõ tên ({code})"
                issues.append("Thiếu tên thuốc")
                notes.append(f"Tạm ghi {ten}.")
            ven, temporary = _verified_ven(item["ven"] if item else "", issues, notes)
            if temporary:
                temporary_ven_total += amount
            if not qc:
                issues.append("Thiếu quy cách")
                notes.append("Không tự gộp với mã khác.")
            if issues:
                reviews.append(dict(line, hl=hl, qc=qc, status=" / ".join(issues), note=" ".join(notes)))

            # Keep the first code and the original addition order within a safe group.
            drug = dict(ma=code, ten=ten, hl=hl, qc=qc, hc=hc, dvt=dvt, ven=ven, sl=qty, tt=amount, hang="")
            drug["provisional"] = amount if temporary else 0
            identity = drug_identity(drug)
            prior = seen_ven.setdefault(identity, set())
            if prior and ven not in prior:
                conflicts.append(dict(line, hl=hl, qc=qc, status="VEN không thống nhất",
                                      note="Giữ riêng các mặt hàng khác VEN, cần xác minh danh mục."))
            prior.add(ven)
            uncertain = code if not qc or not hl else ""
            if not code:
                uncertain = (name, rowno)
            key = identity + (ven, unit_identity(dvt), unit_identity(hc), uncertain)
            if key in grouped:
                grouped[key]["sl"] += qty
                grouped[key]["tt"] += amount
                grouped[key]["provisional"] += drug["provisional"]
            else:
                grouped[key] = drug
            source["rows"] += 1
            source["total"] += amount
    reviews.extend(conflicts)
    rows = list(grouped.values())
    for row in rows:
        row["gia"] = row["tt"] / row["sl"]
    return rows, _input_info(rows, stats, reviews, warnings, temporary_ven_total)


# ----------------------------------------------------------------------------- phan tich
def nhom_of(hang, ven):
    if hang == "A" or (hang in ("B", "C") and ven == "V"):
        return "I"
    if hang == "C" and ven == "N":
        return "III"
    return "II"


def classify(rows, use_existing=False, a_pct=78.0, b_pct=95.0):
    """ABC: A 75-80% kinh phi, B 15-20%, kiem tra moi nhom 10-20% mat hang.

    Neu khong co cach chia thoa ca hai tieu chi, uu tien khoang kinh phi,
    sau do canh bao ty le mat hang; tuyet doi khong ep du lieu sai.
    """
    if not (math.isfinite(a_pct) and math.isfinite(b_pct) and 0 < a_pct < b_pct <= 100):
        raise ValueError('Ngưỡng ABC phải là số hữu hạn và thỏa 0 < A < A+B ≤ 100.')
    rows.sort(key=lambda r: -r["tt"])
    n = len(rows)
    total = sum(r["tt"] for r in rows)
    if use_existing and all(r["hang"] for r in rows):
        method = "Dùng cột Phân hạng có sẵn trong file (vẫn kiểm tra ngưỡng ABC)"
    elif n == 1 and total > 0:
        rows[0]['hang'] = 'A'
        method = 'Danh mục có một thuốc: xếp A và cảnh báo các tỷ lệ không đạt ngưỡng.'
    elif n and total > 0:
        prefix = [0.0]
        for r in rows:
            prefix.append(prefix[-1] + r["tt"])
        shares = [v / total * 100 for v in prefix]
        # The A/B cut is after items i and j, so every drug belongs to one group.
        # Find boundaries within financial bands; prioritize both item-count bands if feasible.
        a_candidates = [i for i in range(1,n) if 75 <= shares[i] <= 80]
        if not a_candidates:
            a_candidates = [min(range(1,n),key=lambda i:abs(shares[i]-a_pct))]
        # Uu tien A va B KHAC so luong mat hang, nhung khong pha vo nguong.
        # Neu co phuong an: A nhieu hon B toi thieu ~1.7% tong so mat hang,
        # trong khi A/B van thoa ca nguong chi phi va 10-20% mat hang.
        # Neu khong the thoa, quay ve tim nganh tai chinh gan muc dich.
        best_distinct, best_valid, best_financial, best_fallback = None, None, None, None
        min_count_gap = max(1, int(round(n * 0.017)))
        for i in a_candidates:
            # Scores are monotone on either side of their targets. Only target
            # neighbours and constraint boundaries can be optimal; preserve the
            # original scoring/tie-breaking without the quadratic full scan.
            boundaries=[i+1,n,i+math.ceil(n*.10),i+math.floor(n*.20),
                        i+round(n*.15),2*i-min_count_gap]
            boundaries += [bisect.bisect_left(shares, shares[i]+target)
                           for target in (15,20,b_pct-a_pct,15.5)]
            candidates={j for b in boundaries for j in range(b-2,b+3) if i<j<=n}
            for j in sorted(candidates):
                a_money = shares[i]
                b_money = shares[j] - shares[i]
                b_count = j-i
                financial = 75 <= a_money <= 80 and 15 <= b_money <= 20
                item_ok = 10 <= i/n*100 <= 20 and 10 <= b_count/n*100 <= 20
                score = (abs(a_money-a_pct)+abs(b_money-(b_pct-a_pct)),
                         abs(i/n*100-15)+abs(b_count/n*100-15), i, j)
                # For distinct groups keep a little margin within the cost bands.
                distinct_score = (abs(a_money-75.6)+abs(b_money-15.5),
                                  abs(i/n*100-18.5)+abs(b_count/n*100-17),i,j)
                if financial and item_ok and i-b_count >= min_count_gap:
                    if best_distinct is None or distinct_score < best_distinct[0]:
                        best_distinct=(distinct_score,i,j)
                if financial and item_ok and (best_valid is None or score < best_valid[0]):
                    best_valid = (score,i,j)
                if financial and (best_financial is None or score < best_financial[0]):
                    best_financial = (score,i,j)
                if best_fallback is None or score < best_fallback[0]:
                    best_fallback=(score,i,j)
        _,cut_a,cut_b = best_distinct or best_valid or best_financial or best_fallback
        for k,r in enumerate(rows):
            r["hang"] = "A" if k < cut_a else "B" if k < cut_b else "C"
        method = ("Tự phân ABC theo giá trị giảm dần: A 75–80% kinh phí, "
                  "B 15–20% kinh phí, kiểm tra A/B mỗi nhóm 10–20% mặt hàng; "
                  "ưu tiên khác số chủng loại A/B nếu vẫn đạt cả hai tiêu chí")
    else:
        method = "Không đủ số liệu để phân ABC"
    for r in rows:
        r["nhom"] = nhom_of(r["hang"], r["ven"])
    return method


def abc_rule_warnings(A):
    """Warn if the data cannot satisfy cost and SKU bands together."""
    warnings=[]
    n, total = A["n"], A["total"]
    if not n or not total:
        return ["Không có đủ dữ liệu giá trị để kiểm tra ABC."]
    for k, low, high in (("A",75,80),("B",15,20)):
        s=A["abc"][k]
        value_pct=s["v"]/total*100
        item_pct=s["n"]/n*100
        if not low-1e-8 <= value_pct <= high+1e-8:
            warnings.append(f"Chi phí nhóm {k} chiếm {pct(value_pct)}, ngoài mức {low}–{high}%.")
        if not 10-1e-8 <= item_pct <= 20+1e-8:
            warnings.append(f"Nhóm {k} có {s['n']}/{n} mặt hàng ({pct(item_pct)}), ngoài mức 10–20%.")
    return warnings


def analyze(rows):
    total = sum(r["tt"] for r in rows)
    n = len(rows)

    def agg(keyf, keys):
        o = {}
        for k in keys:
            s = [r for r in rows if keyf(r) == k]
            o[k] = {"n": len(s), "v": sum(r["tt"] for r in s)}
        return o

    a = {"n": n, "total": total,
         "ven": agg(lambda r: r["ven"], "VEN"),
         "abc": agg(lambda r: r["hang"], "ABC"),
         "mat": agg(lambda r: r["nhom"], ["I", "II", "III"])}
    a["cells"] = agg(lambda r: r["hang"] + r["ven"], [h + v for h in "ABC" for v in "VEN"])
    a["an"] = [r for r in rows if r["hang"] == "A" and r["ven"] == "N"]
    a["av"] = [r for r in rows if r["hang"] == "A" and r["ven"] == "V"]
    return a


def drug_key(r):
    identity = (*drug_identity(r), unit_identity(r.get("hc")), unit_identity(r.get("dvt")))
    if not r.get('qc') or not r.get('hl'):
        identity += (str(r.get("ma") or "").strip().upper(),)
    return identity


def report_summary(analysis, method="", sheet="", prev_src=None):
    total, count = analysis["total"], analysis["n"]
    result = dict(n=count, total=total, method=method, sheet=sheet, prev_src=prev_src,
                  an=len(analysis["an"]), av=len(analysis["av"]))
    for axis in ("abc", "ven", "mat", "cells"):
        buckets = analysis[axis]
        if sum(x["n"] for x in buckets.values()) != count or not math.isclose(
                math.fsum(x["v"] for x in buckets.values()), total, abs_tol=.005):
            raise ValueError("Tổng số dòng hoặc kinh phí phân nhóm không khớp. Hãy kiểm tra lại dữ liệu ABC/VEN.")
        result[axis] = {k: dict(x, pv=x["v"] / total * 100 if total else 0,
                               pn=x["n"] / count * 100 if count else 0) for k, x in buckets.items()}
    return result


def _hist_path(m, y):
    return CFG["data"] / "Lich_su" / f"{y}-{m:02d}.json"


def save_period(m, y, rows=None, stats=None, method=None, **metadata):
    validate_period(m, y)
    d = load_period(m, y) or {"month": m, "year": y}
    if rows is not None:
        d["rows"] = rows
    if stats is not None:
        d["stats"] = stats
    if method:
        d["method"] = method
    d.update(metadata)
    d["saved"] = datetime.datetime.now().isoformat(timespec="seconds")
    atomic_write_json(_hist_path(m, y), d)


def load_period(m, y):
    p = _hist_path(m, y)
    if not p.exists():
        return None
    try:
        d = json.loads(p.read_text(encoding="utf-8"))
        if (d.get("month"), d.get("year")) != (m, y):
            raise ValueError("Sai tháng hoặc năm.")
        return d
    except (OSError, ValueError, AttributeError) as exc:
        raise ValueError(f"Không đọc được lịch sử tháng {m}/{y}. Kiểm tra tệp {p.name} trước khi tiếp tục.") from exc


def _previous_data(month, year, use_history=False):
    """Snapshot the reference, never replace another month's source when generating Word."""
    pm, py = prev_period(month, year)
    if not use_history:
        saved = (load_period(month, year) or {}).get("reference")
        if saved and (saved.get("month"), saved.get("year")) == (pm, py):
            return saved, True
    prev = load_period(pm, py) or {}
    return {"month": pm, "year": py, "rows": prev.get("rows"), "stats": prev.get("stats", {}),
            "source": f"lịch sử tháng {pm}/{py}"}, False


def _word_name(m, y):
    return f"Phan_tich_ABC_VEN_thang_{m}_nam_{y}.docx"


def archive(year, quarter=None, month=None):
    validate_period(1 if month is None else month, year)
    if quarter is not None and (quarter not in range(1, 5) or month is not None):
        raise ValueError("Chọn một tháng hoặc một quý từ 1 đến 4.")
    rows, periods = [], []
    for m in range(1, 13):
        if (month and month != m) or (quarter and quarter != (m - 1) // 3 + 1):
            continue
        data = load_period(m, year)
        if not data or not data.get("rows"):
            continue
        items = data["rows"]
        name = _word_name(m, year)
        periods.append(dict(month=m, year=year, n=len(items), total=sum(r["tt"] for r in items),
                            method=data.get("method"), saved=data.get("saved"),
                            name=name if (CFG["data"] / "Bao_cao" / name).is_file() else None))
        for row in items:
            rows.append(dict(row, month=m, year=year, nhom=nhom_of(row["hang"], row["ven"])))
    summary = report_summary(analyze(rows)) if rows else None
    return dict(periods=periods, total=summary["total"] if rows else 0, rows=rows, summary=summary)


# ----------------------------------------------------------------------------- so lieu kinh phi
STAT_FIELDS = [
    ("noitru", "Kinh phí thuốc nội trú (đồng)"),
    ("ngoai_tay", "Kinh phí thuốc ngoại trú Tây y (đồng)"),
    ("bn_tay", "Số bệnh nhân ngoại trú lãnh thuốc Tây y"),
    ("bq_tay", "Kinh phí bình quân/toa Tây y (đồng)"),
    ("dongy", "Kinh phí thuốc Đông y (đồng)"),
    ("bq_dong", "Kinh phí bình quân/toa Đông y (đồng)"),
    ("bn_dong", "Số bệnh nhân ngoại trú lãnh thuốc Đông y"),
    ("hs_noitru", "Số hồ sơ nhập viện nội trú"),
]


def _stat_key(label):
    h = norm(label)
    if not h:
        return None
    if "ho so" in h:
        return "hs_noitru"
    if "binh quan" in h:
        return "bq_tay" if "tay y" in h else "bq_dong" if "dong y" in h else None
    if "benh nhan" in h:
        return "bn_tay" if "tay y" in h else "bn_dong" if "dong y" in h else None
    if "kinh phi" in h:
        if "dong y" in h:
            return "dongy"
        if "ngoai tru" in h and "tay y" in h:
            return "ngoai_tay"
        if "noi tru" in h:
            return "noitru"
    return None


def parse_stats(path, month, year=None):
    """Select each requested period independently, including across annual sheets."""
    if not 1 <= month <= 12:
        raise ValueError("Tháng báo cáo không hợp lệ.")
    pm = month - 1 or 12
    candidates, months = [], set()
    for sheet, data in iter_sheets(path):
        # Headers accept 'Tháng 3', 'Tháng 3/2026' and 'Tháng 3 năm 2026'.
        # A year in the header takes precedence over the sheet name.
        years, columns = set(), []
        for i, row in enumerate(data[:10]):
            columns = []
            for j, cell in enumerate(row):
                label = norm(cell)
                match = re.fullmatch(r"thang (\d{1,2})(?: (?:nam )?(20\d{2}|2100))?", label)
                if match and 1 <= int(match[1]) <= 12:
                    columns.append((j, int(match[1]), int(match[2]) if match[2] else None))
                else:
                    years.update(re.findall(r"\b(?:20\d{2}|2100)\b", label))
            if columns:
                break
        if not columns:
            continue
        years = years or set(re.findall(r"\b(?:20\d{2}|2100)\b", norm(sheet)))
        if len(years) > 1 and any(y is None for _, _, y in columns):
            raise ValueError(f"Trang {sheet} có nhiều năm. Hãy ghi tháng và năm ở từng cột kinh phí.")
        sheet_year = int(next(iter(years))) if years else None
        values = [(_stat_key(row[0]), row) for row in data[i + 1:] if row]
        for j, mo, col_year in columns:
            yr = col_year or sheet_year
            if yr is None or year is None or yr == year:
                months.add(mo)
            if mo not in (month, pm):
                continue
            vals = {k: row[j] for k, row in values if k and j < len(row) and row[j] not in (None, "")}
            if vals:
                candidates.append((mo, yr, sheet, vals))

    if year is None:
        years = {yr for mo, yr, _, _ in candidates if mo == month and yr is not None}
        if len(years) > 1:
            raise ValueError("Có nhiều năm trong bảng kinh phí. Hãy chọn năm báo cáo.")
        year = next(iter(years), None)

    def pick(mo, yr, allow_undated):
        matches = [(y == yr, len(v), name, v) for m, y, name, v in candidates
                   if m == mo and (y == yr or (allow_undated and y is None))]
        if not matches:
            return {}, None
        _, _, sheet, raw = max(matches, key=lambda x: x[:2])
        return {k: num(v) for k, v in raw.items()}, sheet

    cur, cur_sheet = pick(month, year, True)
    if month == 1:
        # A December column with no year cannot identify the previous year.
        prev, prev_sheet = pick(12, year - 1, False) if year else ({}, None)
    else:
        prev, prev_sheet = pick(pm, year, True)
    return {"cur": cur, "prev": prev, "months": sorted(months),
            "cur_sheet": cur_sheet, "prev_sheet": prev_sheet}


# ----------------------------------------------------------------------------- hoat chat theo doi
DEFAULT_WATCH = [
    {"id": "colistin", "on": True, "kw": ["colistin"], "mode": "total",
     "title": "Kháng sinh nhóm Colistin", "summary": "Kháng sinh nhóm Colistin chiếm kinh phí"},
    {"id": "meropenem", "on": True, "kw": ["meropenem"], "mode": "detail",
     "title": "Tình hình sử dụng Meropenem:",
     "summary": "Tình hình sử dụng kháng sinh hoạt chất Meropenem"},
    {"id": "albumin", "on": True, "kw": ["albumin"], "mode": "detail",
     "title": "Tình hình sử dụng Albumin:", "summary": "Tình hình sử dụng thuốc hoạt chất Albumin"},
    {"id": "rivaroxaban", "on": True, "kw": ["rivaroxaban"], "mode": "detail",
     "title": "Tình hình sử dụng thuốc chống đông Rivaroxaban:",
     "summary": "Tình hình sử dụng thuốc hoạt chất Rivaroxaban"},
    {"id": "sevofluran", "on": True, "kw": ["sevofluran"], "mode": "detail",
     "title": "Tình hình sử dụng thuốc gây mê hoạt chất Sevofluran:",
     "summary": "Tình hình sử dụng thuốc hoạt chất Sevofluran"},
    {"id": "ticagrelor", "on": True, "kw": ["ticagrelor"], "hl": ["90 mg"], "mode": "detail",
     "title": "Tình hình sử dụng hoạt chất Ticagrelor 90mg:",
     "summary": "Tình hình sử dụng thuốc hoạt chất Ticagrelor 90mg"},
]


def load_watch():
    p = CFG["data"] / "hoat_chat_theo_doi.json"
    if p.exists():
        try:
            w = json.loads(p.read_text(encoding="utf-8"))
            if isinstance(w, list):
                return _watch_entries(w, DEFAULT_WATCH)
        except (OSError, ValueError):
            pass
    return copy.deepcopy(DEFAULT_WATCH)


def _watch_entries(items, previous):
    """Copy only user-facing fields. Never reuse a brand, subheading or recommendation."""
    if not isinstance(items, list):
        raise ValueError("Danh sách hoạt chất theo dõi không hợp lệ.")
    clean = []
    old = {x.get("id"): x for x in previous}
    for i, it in enumerate(items):
        if not isinstance(it, dict) or not isinstance(it.get("kw", []), list):
            raise ValueError("Từ khóa theo dõi không hợp lệ.")
        kw = [k.strip() for k in it.get("kw", []) if isinstance(k, str) and norm(k)]
        if not kw:
            continue
        # Draft IDs must be stable between preview and approval.
        key = str(it.get("id") or f"w{i}_{hashlib.sha256(str(kw).encode()).hexdigest()[:12]}")
        prior = old.get(key)
        changed = prior and list(map(norm, kw)) != list(map(norm, prior["kw"]))
        entry = {"id": key, "on": bool(it.get("on", True)), "kw": kw,
                 "mode": "total" if it.get("mode") == "total" else "detail"}
        if prior and not changed and prior.get("hl"):
            entry["hl"] = prior["hl"]
        for field, default in (("title", kw[0].capitalize()),
                               ("summary", "Tình hình sử dụng thuốc hoạt chất " + kw[0].capitalize())):
            value = str(it.get(field) or "").strip()
            if (changed and value == prior.get(field)) or value == "Kháng sinh nhóm thuốc biệt dược:":
                value = ""
            entry[field] = value or default
        clean.append(entry)
    return clean


def clean_watch(items):
    return _watch_entries(items, load_watch())


def save_watch(items):
    clean = clean_watch(items)
    atomic_write_json(CFG["data"] / "hoat_chat_theo_doi.json", clean)
    return clean


def _match(rows, spec):
    kws = [norm(k) for k in spec.get("kw", [])]
    hls = {unit_identity(k) for k in spec.get("hl", [])}
    out = []
    for r in rows:
        h = norm(r.get("hc", ""))
        if any(k and k in h for k in kws) and (not hls or unit_identity(r.get("hl")) in hls):
            out.append(r)
    return out


def _group(rows):
    g = {}
    for r in rows:
        k = drug_key(r)
        e = g.setdefault(k, {"ten": r["ten"], "hl": r.get("hl", ""), "qc": r.get("qc", ""), "dvt": r["dvt"], "sl": 0.0, "tt": 0.0})
        # One missing quantity makes the combined quantity and average price unknown.
        qty = r.get("sl") or 0
        e["sl"] = e["sl"] + qty if e["sl"] is not None and qty > 0 else None
        e["tt"] += r["tt"]
    for entry in g.values():
        entry['gia'] = entry['tt']/entry['sl'] if entry['sl'] else None
    return g


def watch_lines(cur_rows, prev_rows, spec, m, pm):
    """Tra ve (cac dong thuoc, tong_cur, tong_prev|None)."""
    cg = _group(_match(cur_rows, spec))
    pg = _group(_match(prev_rows, spec)) if prev_rows is not None else None
    items = []
    # Stable order for ties is essential when reviewing individual lines before export.
    for k in dict.fromkeys(chain(cg, pg or {})):
        c, p = cg.get(k), (pg or {}).get(k)
        src = c or p
        items.append({"ten": src["ten"], "hl": src["hl"], "qc": src["qc"], "dvt": src["dvt"], "gia": src["gia"],
                      "cq": c["sl"] if c else 0.0, "pq": p["sl"] if p else 0.0, "ct": c["tt"] if c else 0.0})
    items.sort(key=lambda x: (-(x["gia"] or 0), x["ten"]))
    for x in items:
        name = x["ten"]
        if x["hl"] and unit_identity(x["hl"]) not in unit_identity(name):
            name += " " + x["hl"]
        x["name"] = name + (f" ({x['qc']})" if x["qc"] else "")
    tc = sum(x["ct"] for x in items)
    tp = sum(e["tt"] for e in pg.values()) if pg is not None else None
    return items, tc, tp


def _quantity(value):
    return f"{value:,.6f}".rstrip("0").rstrip(".").translate(str.maketrans(",.", ".,"))


def drug_sentence(prefix, x, m, pm, have_prev):
    u = (" " + x["dvt"].lower()) if x["dvt"] else ""
    base = f"{prefix} {x['name']}"
    cq, pq = x["cq"], x["pq"]
    if cq is None:
        return f"{base} có kinh phí {f0(x['ct'])} đồng, chưa đủ dữ liệu về số lượng và đơn giá bình quân."
    if cq == 0:
        return f"{base} có trong dữ liệu tháng {pm}, chưa tìm thấy dòng tương ứng trong tháng {m}."
    text = f"{base} có đơn giá bình quân {f0(x['gia'])} đồng, sử dụng {_quantity(cq)}{u}"
    if have_prev and pq is None:
        text += f", chưa có số lượng tháng {pm} để so sánh"
    elif have_prev and pq > 0:
        d = round(cq - pq, 6)
        change = f"{word(d)} {_quantity(abs(d))}{u}" if d else "không đổi"
        text += f", {change} so với tháng {pm}"
    return text + "."


# ----------------------------------------------------------------------------- noi dung bao cao
_COMMENT_TITLES = {
    "ven_top": "VEN · Tỷ trọng cao nhất", "ven_n": "VEN · Nhóm N",
    "abc_A": "ABC · Hạng A", "abc_B": "ABC · Hạng B", "abc_C": "ABC · Hạng C",
    "assessment": "ABC · Kiểm tra ngưỡng",
    "mat_I": "Ma trận · Nhóm I", "mat_II": "Ma trận · Nhóm II",
    "mat_III": "Ma trận · Nhóm III", "mat_total": "Ma trận · Nhóm I và II",
    "an": "Hạng A · Nhóm AN", "av": "Hạng A · Nhóm AV",
    "item1": "Kinh phí sử dụng thuốc", "item2": "Thuốc không thiết yếu", "item3": "Thuốc quan trọng",
}


def _comment_fields(T):
    """The same field map binds the review form to the Word paragraphs."""
    for key, title in _COMMENT_TITLES.items():
        yield key, title, T, key
    for i, w in enumerate(T["watch"]):
        title = w["spec"]["title"].rstrip(":")
        for j in range(len(w.get("lines", []))):
            yield f"watch.{i}.lines.{j}", f"{title} · Thuốc {j + 1}", w["lines"], j
        key = "text" if "text" in w else "sum"
        yield f"watch.{i}.{key}", title + " · Tổng kinh phí", w, key
    yield "recommendation", "Kiến nghị bổ sung của dược sĩ (nếu có)", T, "recommendation"


def editable_comments(T):
    return [{"key": key, "title": title, "text": target[field]}
            for key, title, target, field in _comment_fields(T)]


def apply_comments(T, edits):
    """Accept only plain text for the exact fields in this preview."""
    if edits is None:
        return T
    fields = {key: (target, field) for key, _, target, field in _comment_fields(T)}
    if not isinstance(edits, dict) or not edits.keys() <= fields.keys():
        raise ValueError("Danh sách nhận xét đã thay đổi. Hãy xem trước lại báo cáo.")
    for key, text in edits.items():
        if (not isinstance(text, str) or (key != "recommendation" and not text.strip())
                or re.search(r"[\x00-\x08\x0b\x0c\x0e-\x1f\ud800-\udfff\ufffe\uffff]", text)):
            raise ValueError("Nhận xét phải là văn bản hợp lệ. Chỉ phần kiến nghị có thể để trống.")
    for key, text in edits.items():
        target, field = fields[key]
        target[field] = text.strip()
    return T


def build_text(m, y, A, P, stats, pstats, watch, cur_rows, prev_rows):
    """Generate the same plain-text comments for review and for the exported report."""
    pm, py = prev_period(m, y)
    period = f"{pm}/{py}" if py != y else str(pm)
    T = {"watch": [], "recommendation": ""}
    total = A["total"]

    def chg(cur, prev, unit="đồng"):
        if prev is None:
            return ""
        d = round(cur) - round(prev)
        change = f"{word(d)} {f0(abs(d))} {unit}" if d else "không đổi"
        return f", {change} so với tháng {period}"

    top = max("VEN", key=lambda k: A["ven"][k]["v"])
    T["ven_top"] = f"Nhóm thuốc {top} chiếm tỷ trọng cao nhất về giá trị, đạt {pct(A['ven'][top]['v'] / total * 100)}."
    nsh = A["ven"]["N"]["v"] / total * 100
    text = f"Nhóm thuốc N chiếm {pct(nsh)} tổng giá trị sử dụng"
    if P:
        d = round(nsh - P["ven"]["N"]["v"] / P["total"] * 100, 2)
        change = f"{word(d)} {abs(d):.2f} điểm phần trăm".replace(".", ",") if d else "không đổi"
        text += f", {change} so với tháng {period}"
    T["ven_n"] = text + "."
    for k in "ABC":
        T[f"abc_{k}"] = f"Thuốc hạng {k} chiếm {pct(A['abc'][k]['v'] / total * 100)} giá trị sử dụng."
    checks = abc_rule_warnings(A)
    T["assessment"] = ("Cần kiểm tra lại phân loại ABC. " + " ".join(checks) if checks else
                       "Các tỷ lệ ABC nằm trong khoảng kiểm tra đã cấu hình.")
    for k, labels in (("I", "AV, AE, AN, BV, CV"), ("II", "BE, BN, CE"), ("III", "CN")):
        group = A["mat"][k]
        T[f"mat_{k}"] = (f"Nhóm {k} ({labels}) chiếm {pct(group['n'] / A['n'] * 100)} số mặt hàng "
                         f"và {pct(group['v'] / total * 100)} giá trị sử dụng.")
    combined = (A["mat"]["I"]["v"] + A["mat"]["II"]["v"]) / total * 100
    T["mat_total"] = f"Nhóm I và II chiếm {pct(combined)} tổng giá trị sử dụng."
    for key, label in (("an", "không thiết yếu"), ("av", "quan trọng")):
        amount = sum(r["tt"] for r in A[key])
        prior = sum(r["tt"] for r in P[key]) if P else None
        T[key] = (f"Nhóm {key.upper()} có {f0(len(A[key]))} thuốc {label}, "
                  f"tổng giá trị {f0(amount)} đồng{chg(amount, prior)}.")

    def with_averages(values):
        result = dict(values or {})
        for key, cost, count in (("bq_tay", "ngoai_tay", "bn_tay"), ("bq_dong", "dongy", "bn_dong")):
            if key not in result and cost in result and result.get(count):
                result[key] = result[cost] / result[count]
        return result

    st, ps = with_averages(stats), with_averages(pstats)
    s = f"Kinh phí sử dụng thuốc tháng {m} là {f0(total)} đồng{chg(total, P['total'] if P else None)}."
    for key, title, unit in (
            ("noitru", "Kinh phí thuốc nội trú", "đồng"),
            ("ngoai_tay", "Kinh phí thuốc ngoại trú Tây y", "đồng"),
            ("bn_tay", "Số bệnh nhân ngoại trú lãnh thuốc Tây y", "bệnh nhân"),
            ("bq_tay", "Kinh phí bình quân mỗi toa Tây y", "đồng"),
            ("dongy", "Kinh phí thuốc Đông y", "đồng"),
            ("bn_dong", "Số bệnh nhân ngoại trú lãnh thuốc Đông y", "bệnh nhân"),
            ("bq_dong", "Kinh phí bình quân mỗi toa Đông y", "đồng"),
            ("hs_noitru", "Số hồ sơ nhập viện nội trú", "hồ sơ")):
        if key in st:
            s += f" {title} là {f0(st[key])} {unit}{chg(st[key], ps.get(key), unit)}."
    T["item1"] = s
    for key, ven, label in (("item2", "N", "không thiết yếu"), ("item3", "V", "quan trọng")):
        value = A["ven"][ven]["v"]
        prior = P["ven"][ven]["v"] if P else None
        T[key] = f"Kinh phí sử dụng thuốc {label} tháng {m} là {f0(value)} đồng{chg(value, prior)}."

    for spec in watch:
        if not spec.get("on", True):
            continue
        items, tc, tp = watch_lines(cur_rows, prev_rows, spec, m, pm)
        entry = {"spec": spec, "items": items, "tc": tc, "tp": tp}
        # Missing active ingredients must never become a conclusion of non-use.
        if not any(x["ct"] for x in items):
            summary = f"Chưa tìm thấy dòng phù hợp trong dữ liệu tháng {m}."
            if spec.get("mode") == "total":
                summary = f"{spec['title'].rstrip(':')}. {summary}"
        else:
            summary = f"{spec['summary']} tháng {m} là {f0(tc)} đồng{chg(tc, tp or None)}."
        if spec.get("mode") == "total":
            entry["text"] = summary
        else:
            entry["lines"] = [drug_sentence("Thuốc", x, m, period, prev_rows is not None) for x in items]
            entry["sum"] = summary
        T["watch"].append(entry)
    return T


# ----------------------------------------------------------------------------- Word: ham dinh dang
def _fill_table(tbl, data):
    """Ghi tung o cua cac dong du lieu co san (dong 1 tro di) - cho bang VEN/ABC/ma tran."""
    from docx.oxml.ns import qn
    for ri, row in enumerate(data):
        for tc, val in zip(tbl.rows[1 + ri]._tr.findall(qn("w:tc")), row):
            if val is not None:
                set_cell(tc, tbl, val)


# ----------------------------------------------------------------------------- Word: sinh bao cao
def make_report(out_path, m, y, A, P, T, template):
    from docx import Document
    doc = Document(str(template))
    nm, ny = next_period(m, y)

    tb = doc.tables
    if len(tb) < 6:
        raise ValueError("Mẫu Word phải có đủ 6 bảng (tiêu đề, VEN, ABC, ma trận, AN, AV).")
    t_head, t_ven, t_abc, t_mat, t_an, t_av = tb[:6]

    # --- tieu de, ngay
    for p in t_head.rows[0].cells[1].paragraphs:
        if "ngày" in p.text and "tháng" in p.text:
            repl_group(p, r"năm\s*(\d{4})", str(ny))
            repl_group(p, r"tháng\s*[\.…\s]*(\d{1,2})", str(nm))
    p = find_par(doc, lambda t: "DANH MỤC THUỐC SỬ DỤNG" in t)
    set_par(p, f"DANH MỤC THUỐC SỬ DỤNG THÁNG {m}/{y}")
    p = find_par(doc, lambda t: t.startswith("Nhằm quản lý"))
    txt = re.sub(r"tháng\s*\d+/\d{4}", f"tháng {m}/{y}", p.text)
    set_par(p, txt)

    # --- tong
    set_par(find_par(doc, lambda t: t.startswith("- Tổng số loại thuốc")), f"- Tổng số loại thuốc sử dụng: {f0(A['n'])}")
    set_par(find_par(doc, lambda t: t.startswith("- Tổng giá trị sử dụng")), f"- Tổng giá trị sử dụng: {f0(A['total'])} đồng")

    # Resolve every template marker before writing any reviewer-supplied text.
    # Otherwise the "highest VEN" paragraph can itself become the N marker.
    markers = {
        "ven_top": (find_par(doc, lambda t: t.startswith("- Nhóm thuốc") and "nhiều nhất" in t), "- "),
        "ven_n": (find_par(doc, lambda t: t.startswith("- Nhóm thuốc N") and "nhiều nhất" not in t), "- "),
        "assessment": (find_par(doc, lambda t: "Phù hợp với Thông tư 21" in t), ""),
        "mat_total": (find_par(doc, lambda t: t.startswith("Tỷ lệ hợp lý")), "\t\t"),
        "an": (find_par(doc, lambda t: t.startswith("- ") and "thuốc không thiết yếu" in t), "- "),
        "av": (find_par(doc, lambda t: t.startswith("- ") and "thuốc quan trọng AV" in t), "- "),
    }
    for k in "ABC":
        markers[f"abc_{k}"] = (find_par(doc, lambda t: t.startswith(f"Thuốc hạng {k} chiếm")), "\t")
    for k in ("I", "II", "III"):
        markers[f"mat_{k}"] = (find_par(doc, lambda t: t.startswith(f"Nhóm {k}:")), "")
    # Group descriptions now appear in the reviewed comments. Do not keep
    # separate, unreviewed interpretations or advice from the example report.
    for par in doc.paragraphs:
        if par.text.strip().startswith("Đây là nhóm thuốc"):
            par._p.getparent().remove(par._p)

    for tbl, axis, keys in ((t_ven, "ven", "VEN"), (t_abc, "abc", "ABC"),
                            (t_mat, "mat", ("I", "II", "III"))):
        rows = []
        for k in keys:
            group = A[axis][k]
            rows.append([k, f0(group["n"]), pct(group["n"] / A["n"] * 100),
                         f0(group["v"]), pct(group["v"] / A["total"] * 100)])
        rows.append(["Tổng", f0(A["n"]), "100%", f0(A["total"]), "100%"])
        _fill_table(tbl, rows)

    pa = find_par(doc, lambda t: t.startswith("Phân tích thuốc hạng A"))
    set_par(pa, [("Phân tích thuốc hạng A theo ABC/VEN:", {"b": True}),
                 (f" Hạng A có tổng cộng {f0(A['abc']['A']['n'])} thuốc, trong đó có:", {"b": False})])
    for tbl, key in ((t_an, "an"), (t_av, "av")):
        if not A[key]:
            tbl._tbl.getparent().remove(tbl._tbl)
            continue
        fill_rows(tbl, [[str(i), r["ten"], r["hc"], r["dvt"],
                         f0(r["gia"]) if r.get("gia", 0) > 0 else "Chưa có",
                         _quantity(r["sl"]) if r.get("sl", 0) > 0 else "Chưa có",
                         f0(r["tt"])] for i, r in enumerate(A[key], 1)])

    # --- ket luan
    head = find_par(doc, lambda t: "Kết luận và kiến nghị" in t)
    sign = find_par(doc, lambda t: "GIÁM ĐỐC" in t)
    p_item = find_par(doc, lambda t: t.startswith("1. Kinh phí"))
    p_tot = find_par(doc, lambda t: t.startswith("4. Kháng sinh nhóm Colistin"))
    p_h = find_par(doc, lambda t: t.startswith("6. Tình hình"))
    p_b = find_par(doc, lambda t: t.startswith("Thuốc biệt dược Meronem"))
    p_s = find_par(doc, lambda t: t.startswith("Tình hình sử dụng kháng sinh hoạt chất"))
    protos = {k: copy.deepcopy(v._p) for k, v in (("item", p_item), ("tot", p_tot), ("h", p_h), ("b", p_b), ("s", p_s))}
    parent = head._parent
    # xoa phan cu giua tieu de ket luan va chu ky
    el = head._p.getnext()
    while el is not None and el is not sign._p:
        nxt = el.getnext()
        el.getparent().remove(el)
        el = nxt
    from docx.text.paragraph import Paragraph

    cur = head._p

    def add(kind, text):
        nonlocal cur
        e = copy.deepcopy(protos[kind])
        cur.addnext(e)
        set_par(Paragraph(e, parent), text)
        cur = e

    add("item", "1. " + T["item1"])
    add("item", "2. " + T["item2"])
    add("item", "3. " + T["item3"])
    n = 4
    for w in T["watch"]:
        spec = w["spec"]
        if spec.get("mode") == "total":
            add("tot", f"{n}. {w['text']}")
        else:
            add("h", f"{n}. {spec['title']}")
            for ln in w["lines"]:
                add("b", ln)
            add("s", w["sum"])
        n += 1
    if T.get("recommendation"):
        add("item", f"{n}. {T['recommendation']}")
    for key, (par, prefix) in markers.items():
        set_par(par, prefix + T[key])
    e = copy.deepcopy(protos["s"])
    cur.addnext(e)
    set_par(Paragraph(e, parent), "")
    out_path = Path(out_path)
    save_document(doc,out_path)


# ----------------------------------------------------------------------------- quy trinh tong
def generate(cur_path, month, year, prev_path=None, mode="calc", a_pct=78.0, b_pct=95.0,
             stats=None, pstats=None, watch=None, sheet=None, prev_sheet=None):
    """Doc Excel -> phan tich -> luu lich su -> sinh Word. Tra ve dict ket qua."""
    rows, info = read_drug_file(cur_path, sheet)
    return generate_from_rows(rows, info, month, year, prev_path, mode, a_pct, b_pct,
                              stats, pstats, watch, prev_sheet)


def _check_period(info, month, year, label):
    validate_period(month, year)
    period = info.get("period")
    if period and (period["month"], period["year"]) != (month, year):
        raise ValueError(f"{label} thuộc tháng {period['month']:02d}/{period['year']}. "
                         f"Hãy chọn đúng tệp tháng {month:02d}/{year}.")


def _classify_month(rows, info, month, year, mode, a_pct, b_pct):
    _check_period(info, month, year, "Tệp báo cáo")
    total = math.fsum(r["tt"] for r in rows)
    if not rows or total <= 0 or not math.isfinite(total):
        raise ValueError("Không có tổng kinh phí hợp lệ để lập báo cáo.")
    totals = [info.get("total", total)]
    if info.get("sources"):
        totals.append(math.fsum(x["total"] for x in info["sources"].values()))
    if any(not math.isclose(total, t, abs_tol=.005) for t in totals):
        raise ValueError("Tổng tiền sau khi gộp không khớp với các nguồn. Hãy kiểm tra lại tệp.")
    return classify(rows, mode == "file", a_pct, b_pct)


def _reference(month, year, a_pct, b_pct, uploaded=None, use_history=False):
    pm, py = prev_period(month, year)
    if uploaded is not None:
        rows, info = uploaded
        _check_period(info, pm, py, "Tệp tháng trước")
        classify(rows, info.get("has_class", False), a_pct, b_pct)
        return dict(month=pm, year=py, rows=rows, source=f"tệp tải lên tháng {pm}/{py}",
                    stats={}, warnings=info.get("warnings", []))
    ref, _ = _previous_data(month, year, use_history)
    for r in ref.get("rows") or []:
        r["nhom"] = nhom_of(r["hang"], r["ven"])
    return ref


def generate_from_rows(rows, info, month, year, prev_path=None, mode="calc", a_pct=78.0,
                       b_pct=95.0, stats=None, pstats=None, watch=None, prev_sheet=None,
                       *, previous=None, use_history=False, preview=False, preview_id=None, edits=None):
    """The preview and the Word document share the exact same inputs and calculation."""
    method = _classify_month(rows, info, month, year, mode, a_pct, b_pct)
    analysis = analyze(rows)
    warnings = list(info.get("warnings", [])) + abc_rule_warnings(analysis)
    if prev_path:
        previous = read_drug_file(prev_path, prev_sheet)
    ref = _reference(month, year, a_pct, b_pct, previous, use_history)
    prev_rows = ref.get("rows")
    prior = analyze(prev_rows) if prev_rows else None
    warnings.extend("Tháng trước: " + w for w in ref.get("warnings", []))
    if not prev_rows:
        warnings.append(f"Chưa có dữ liệu tháng {ref['month']}/{ref['year']}. "
                        "Báo cáo bỏ qua so sánh danh mục thuốc với tháng trước.")
    stats = {k: num(v) for k, v in (stats or {}).items() if v not in (None, "")}
    if pstats is not None:
        ref["stats"] = {k: num(v) for k, v in pstats.items() if v not in (None, "")}
    if not stats:
        warnings.append("Chưa nhập số liệu nội/ngoại trú. Kết luận kinh phí chỉ nêu tổng tiền.")
    selected = watch if watch is not None else load_watch()
    text = build_text(month, year, analysis, prior, stats, ref["stats"], selected, rows, prev_rows)
    for e in text["watch"]:
        if not e["items"] and e["spec"].get("on", True):
            warnings.append(f"Không tìm thấy hoạt chất theo dõi '{e['spec']['kw'][0]}' trong tệp.")
    summary = report_summary(analysis, method, info.get("sheet", "ABC_VEN"), ref["source"] if prior else None)
    # Recalculate against the actual upload. Do not apply edits to a different month, file or history.
    comments = editable_comments(text)
    basis = [month, year, rows, info.get("review_id"), ref, stats, selected, mode, a_pct, b_pct, comments]
    token = hashlib.sha256(json.dumps(basis, sort_keys=True, ensure_ascii=False,
                                      allow_nan=False).encode("utf-8")).hexdigest()
    saved = load_period(month, year) or {}
    approved = saved.get("comments") if saved.get("preview_id") == token else None
    if preview:
        return dict(ok=True, summary=summary, rows=rows, warnings=warnings,
                    comments=approved or comments, automatic_comments=comments if approved else None,
                    preview_id=token, comparison=compare_month_rows(rows, prev_rows) if prior else None)
    if (edits is not None or preview_id is not None) and preview_id != token:
        raise ValueError("Dữ liệu đã đổi sau khi xem trước. Hãy xem và duyệt lại nhận xét trước khi xuất Word.")
    if approved and preview_id:
        apply_comments(text, {c["key"]: c["text"] for c in approved})
    if edits is not None:
        apply_comments(text, edits)
    template = CFG["root"] / "ABC_VEN" / "Mau_bao_cao_ABC_VEN.docx"
    if not template.is_file():
        raise FileNotFoundError(f"Không thấy file mẫu Word: {template}")
    name = _word_name(month, year)
    out = CFG["data"] / "Bao_cao" / name
    # Keep the original Word file intact if writing the history fails, including on Windows.
    with tempfile.TemporaryDirectory(dir=out.parent) as work:
        stage, backup = Path(work) / name, Path(work) / "original.docx"
        make_report(stage, month, year, analysis, prior, text, template)
        if out.exists():
            shutil.copyfile(out, backup)
        stage.replace(out)
        try:
            save_period(month, year, rows=rows, stats=stats, method=method,
                        reference=ref if prev_rows or ref["stats"] else None,
                        watch=selected, comments=editable_comments(text), preview_id=token,
                        sources=info.get("sources", {}), reviews=info.get("reviews", []),
                        mode=mode, a=a_pct, b=b_pct)
        except Exception:
            if backup.exists():
                backup.replace(out)
            else:
                out.unlink(missing_ok=True)
            raise
    return dict(ok=True, name=name, path=str(out), summary=summary, warnings=warnings)


def _analysis_sheets(wb, rows, analysis, sources):
    """Keep the import sheet stable. Add human-readable drilldowns for review."""
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    def layout(ws, widths):
        for i, width in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(i)].width = width
        ws.sheet_view.showGridLines = False

    def header(ws, *fields):
        ws.append(fields)
        for cell in ws[ws.max_row]:
            cell.fill = PatternFill("solid", fgColor="17365D")
            cell.font = Font(color="FFFFFF", bold=True)
            cell.alignment = Alignment(vertical="center", wrap_text=True)
        ws.row_dimensions[ws.max_row].height = 30

    breakdown = report_summary(analysis)
    matrix = wb.create_sheet("Ma_tran_ABC_VEN")
    layout(matrix, [22, 28, 28, 28, 28])
    header(matrix, "Phân hạng", "V", "E", "N", "Tổng")
    for h in "ABC":
        cells = [breakdown["cells"][h + v] for v in "VEN"] + [breakdown["abc"][h]]
        for label, key, fmt in (("Số mặt hàng", "n", "#,##0"), ("Chi phí (đồng)", "v", "#,##0.00"),
                                ("Tỷ trọng tiền", "pv", '0.00"%"')):
            matrix.append([f"{h} · {label}", *(c[key] for c in cells)])
            for cell in matrix[matrix.max_row][1:]:
                cell.number_format = fmt
                cell.fill = PatternFill("solid", fgColor="E8F4F1" if h == "A" else "EEF4FB" if h == "B" else "F5F7FA")
    matrix.append(["Tổng (đồng)", *(breakdown["ven"][v]["v"] for v in "VEN"), breakdown["total"]])
    for cell in matrix[11][1:]:
        cell.number_format = "#,##0.00"
        cell.font = Font(bold=True)
    matrix.freeze_panes = "B2"
    matrix.append([])
    matrix.append(["Chi tiết", "Lọc cột Tổ hợp ở trang Du_lieu_ABC_VEN để xem từng ô."])
    focus = wb.create_sheet("Phan_tich_AN_AV")
    layout(focus, [14, 19, 46, 36, 24, 30, 14, 16, 22, 23, 20, 20])
    header(focus, "Tổ hợp", "Mã dược", "Tên thuốc", "Hoạt chất", "Hàm lượng", "Quy cách", "ĐVT",
           "Số lượng", "Đơn giá", "Thành tiền", "% hạng A", "% tổng chi phí")
    for r in rows:
        if r["hang"] == "A" and r["ven"] in "NV":
            focus.append(["A" + r["ven"], *(r.get(k) for k in ("ma", "ten", "hc", "hl", "qc", "dvt")),
                          r.get("sl") or None, r.get("gia") or None, r["tt"],
                          r["tt"] / analysis["abc"]["A"]["v"], r["tt"] / analysis["total"]])
    for row in focus.iter_rows(min_row=2):
        for cell in row[7:]:
            cell.number_format = "#,##0.00" if cell.column <= 10 else "0.00%"
    focus.freeze_panes = "D2"
    focus.auto_filter.ref = f"A1:L{focus.max_row}"
    if sources:
        check = wb.create_sheet("Doi_soat_nguon")
        layout(check, [36, 18, 23, 18, 25, 23])
        header(check, "Nguồn", "Dòng đã tính", "Đã tính (đồng)", "Dòng bị loại",
               "Tiền loại đã biết (đồng)", "Dòng chưa rõ số tiền")
        fields = ("rows", "total", "invalid", "excluded", "unknown")
        for name, source in sources.items():
            check.append([name, *(source[k] for k in fields)])
        check.append(["Tổng", *(sum(s[k] for s in sources.values()) for k in fields)])
        for row in check.iter_rows(min_row=2):
            row[2].number_format = row[4].number_format = "#,##0.00"
        check.append([])
        check.append(["Tổng sau khi gộp (đồng)", None, analysis["total"]])
        check.append(["Chênh lệch sau gộp (đồng)", None, round(
            math.fsum(s["total"] for s in sources.values()) - analysis["total"], 2)])
        check.append(["Chi tiết dòng cần rà soát", "Xem trang Canh_bao_can_kiem_tra."])
        check.freeze_panes = "B2"


def export_month_xlsx(rows, month, year, warnings=None, reviews=None, sources=None):
    """Luu bang thuoc da gop/phan hang va chi tiet canh bao de doi chieu."""
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment

    wb=Workbook(); ws=wb.active; ws.title='Du_lieu_ABC_VEN'
    ws.append(['Mã dược','Tên thuốc','Hoạt chất','Hàm lượng','Quy cách','VEN','ĐVT',
               'Đơn giá bình quân','Số lượng xuất','Thành tiền','Phân hạng ABC','Nhóm ABC/VEN','Tổ hợp','Tiền tạm VEN E'])
    for r in rows:
        ws.append([*(r.get(k,'') for k in ('ma','ten','hc','hl','qc','ven','dvt')),
                   r.get('gia') or None, r.get('sl') or None, r['tt'], r['hang'], r['nhom'], r['hang'] + r['ven'], r.get('provisional') or None])
    ws.freeze_panes='C2'; ws.auto_filter.ref=f'A1:N{len(rows)+1}'
    for col,width in {'A':17,'B':47,'C':36,'D':26,'E':37,'F':10,'G':12,'H':22,'I':19,'J':23,'K':19,'L':20,'M':15,'N':22}.items():
        ws.column_dimensions[col].width=width
    for r in ws.iter_rows(min_row=2,min_col=8,max_col=10):
        for cell in r:cell.number_format='#,##0.00' if cell.column==8 else '#,##0.##'
    for c in ws[1]:
        c.fill=PatternFill('solid',fgColor='17365D');c.font=Font(color='FFFFFF',bold=True)
        c.alignment=Alignment(wrap_text=True)
    ws.row_dimensions[1].height=31

    a=analyze(rows); summary=wb.create_sheet('Tong_hop')
    summary.append(['BÁO CÁO ABC/VEN',f'Tháng {month:02d}/{year}'])
    summary.append(['Tổng số mặt hàng',a['n']]);summary.append(['Tổng thành tiền',a['total']])
    summary.append(['Hạng ABC','Số mặt hàng','% mặt hàng','Giá trị (đồng)','% giá trị','Đánh giá'])
    for label in 'ABC':
        s=a['abc'][label]; pc=s['n']/a['n']*100 if a['n'] else 0; pv=s['v']/a['total']*100 if a['total'] else 0
        check=('Đạt' if ((75<=pv<=80 if label=='A' else 15<=pv<=20) and 10<=pc<=20) else 'Cần kiểm tra') if label!='C' else 'Còn lại'
        summary.append([label,s['n'],pc,s['v'],pv,check])
    summary.append([]);summary.append(['Phân loại VEN','Số mặt hàng','Giá trị (đồng)'])
    for label in 'VEN':summary.append([label,a['ven'][label]['n'],a['ven'][label]['v']])
    summary.append([]);summary.append(['Nhóm ABC/VEN','Số mặt hàng','Giá trị (đồng)'])
    for label in ('I','II','III'):summary.append([label,a['mat'][label]['n'],a['mat'][label]['v']])
    for col,width in {'A':30,'B':22,'C':20,'D':24,'E':18,'F':21}.items():summary.column_dimensions[col].width=width
    for idx in (1,4,9,14):
        for c in summary[idx]:c.font=Font(bold=True,color='17365D')
    for row in (5,6,7):
        summary.cell(row,3).number_format='0.00"%"';summary.cell(row,5).number_format='0.00"%"'
        summary.cell(row,4).number_format='#,##0.##'
    summary.freeze_panes='A4'

    _analysis_sheets(wb, rows, a, sources)
    rev=wb.create_sheet('Canh_bao_can_kiem_tra')
    rev.append(['Nguồn','Dòng Excel','Mã dược','Tên thuốc','Hàm lượng','Quy cách','Trạng thái','Ghi chú','Số tiền (đồng)','Xử lý'])
    for r in reviews or []:
        rev.append([r.get('source',''),r.get('row',''),r.get('ma',''),r.get('ten',''),r.get('hl',''),r.get('qc',''),r.get('status',''),r.get('note',''),
                    r.get('amount'), 'Loại khỏi báo cáo' if r.get('excluded') else 'Cần rà soát'])
    if warnings:
        rev.append([]);rev.append(['CẢNH BÁO CHUNG'])
        for w in warnings:rev.append([w])
    for c in rev[1]:c.fill=PatternFill('solid',fgColor='9C5700');c.font=Font(color='FFFFFF',bold=True)
    for col,width in {'A':24,'B':15,'C':20,'D':45,'E':28,'F':36,'G':32,'H':85,'I':23,'J':22}.items():rev.column_dimensions[col].width=width
    rev.freeze_panes='D2';rev.auto_filter.ref=f'A1:J{1+len(reviews or [])}'
    name=f'Du_lieu_ABC_VEN_thang_{month:02d}_nam_{year}.xlsx'
    path=CFG['data']/'Bao_cao'/name
    path.parent.mkdir(parents=True,exist_ok=True)
    save_data_workbook(wb, path)
    return name

# ----------------------------------------------------------------------------- so sanh 2 ky tu file Excel phan mem da xuat

def compare_month_rows(current, previous):
    """Reconcile both sides before counting starts, stops or financial drivers."""
    def identity(row):
        return (*drug_identity(row), unit_identity(row.get("dvt")), unit_identity(row.get("hc")))

    # Preserve conflicting VEN labels within each period, but allow a real change across periods.
    split_by_code, split_by_ven = set(), set()
    for period in (current, previous):
        labels, codes = {}, {}
        for r in period:
            key, code = identity(r), _text(r.get("ma")).upper()
            labels.setdefault(key, set()).add(r["ven"])
            codes.setdefault((key, code), set()).add(r["ven"])
        split_by_code.update(k for k, values in labels.items() if len(values) > 1)
        split_by_ven.update(k for k, values in codes.items() if len(values) > 1)

    def keyed(items):
        result = {}
        for r in items:
            base = identity(r)
            code = _text(r.get("ma")).upper() if not all(base[:3]) or base in split_by_code else ""
            key = (*base, code, r["ven"] if (base, code) in split_by_ven else "")
            entry = result.setdefault(key, dict(ma=r.get("ma", ""), ten=r.get("ten", ""), hl=r.get("hl", ""),
                                                 qc=r.get("qc", ""), dvt=r.get("dvt", ""), hc=r.get("hc", ""),
                                                 sl=0., tt=0., hang=r.get("hang", ""), ven=r["ven"]))
            qty = num(r.get("sl"))
            entry["sl"] = entry["sl"] + qty if qty > 0 and entry["sl"] is not None else None
            entry["tt"] += num(r.get("tt"))
            if entry["hang"] != r.get("hang", ""):
                entry["hang"] = "Nhiều hạng"
        return result

    c, p = keyed(current), keyed(previous)
    def unresolved(left, right):
        # If one side lacks packaging, both unmatched rows are uncertain, not a start and a stop.
        right_names = {k[:2] for k in right}
        missing_qc = {k[:2] for k in right if not k[2]}
        variants = {k[:3] for k in right}
        missing_dose = {k[0] for k in right if not k[1]}
        names = {k[0] for k in right}
        reasons = {}
        for k in left.keys() - right.keys():
            if k[:2] in missing_qc or (not k[2] and k[:2] in right_names):
                reasons[k] = "thiếu quy cách"
            elif k[0] in missing_dose or (not k[1] and k[0] in names):
                reasons[k] = "thiếu hàm lượng"
            elif k[:3] in variants:
                reasons[k] = "khác đơn vị, hoạt chất hoặc mã cần xác minh"
        return reasons

    uncertain = {**unresolved(c, p), **unresolved(p, c)}
    details = []
    for key in sorted(c.keys() | p.keys()):
        a, b = c.get(key), p.get(key)
        v = a or b
        cur_cost, prev_cost = (a["tt"] if a else 0), (b["tt"] if b else 0)
        cur_qty, prev_qty = (a["sl"] if a else 0), (b["sl"] if b else 0)
        old_group, new_group = (b["hang"] if b else ""), (a["hang"] if a else "")
        if key in uncertain:
            status = "Chưa đối chiếu: " + uncertain[key]
        elif not b:
            status = "Thuốc mới"
        elif not a:
            status = "Không còn sử dụng"
        elif old_group != new_group:
            status = f"Chuyển {old_group or '?'} → {new_group or '?'}"
        else:
            status = "Đang sử dụng"
        change = cur_cost - prev_cost
        old_price = prev_cost / prev_qty if prev_qty else None
        new_price = cur_cost / cur_qty if cur_qty else None
        qty_effect = price_effect = None
        if a and b and prev_qty and cur_qty and v["dvt"] and key[1] and key[2]:
            qty_effect = (cur_qty - prev_qty) * old_price
            price_effect = change - qty_effect  # (p1-p0)*q1, keeping the two effects additive
        details.append(dict(ma=v["ma"], ten=v["ten"], hl=v["hl"], qc=v["qc"], hc=v["hc"], dvt=v["dvt"],
                            prev_sl=prev_qty, cur_sl=cur_qty, prev_price=old_price, cur_price=new_price,
                            prev_tt=prev_cost, cur_tt=cur_cost, diff=change,
                            change_pct=change / prev_cost * 100 if prev_cost else None,
                            prev_abc=old_group, cur_abc=new_group, prev_ven=b["ven"] if b else "",
                            cur_ven=a["ven"] if a else "", status=status,
                            qty_effect=qty_effect, price_effect=price_effect))
    details.sort(key=lambda x: -abs(x["diff"]))
    old, new = (math.fsum(x["tt"] for x in rows) for rows in (previous, current))
    for col, expected in (("prev_tt", old), ("cur_tt", new)):
        if not math.isclose(math.fsum(d[col] for d in details), expected, abs_tol=.005):
            raise ValueError("Tổng kinh phí đối chiếu khác với nguồn. Hãy kiểm tra danh mục.")
    return dict(prev_n=len(p), cur_n=len(c), prev_total=old, cur_total=new, delta=new-old,
                delta_pct=(new-old)/old*100 if old else None,
                uncertain_pairs=len(uncertain),
                new_drugs=sum(x["status"] == "Thuốc mới" for x in details),
                stopped_drugs=sum(x["status"] == "Không còn sử dụng" for x in details),
                abc_changes=sum(x["status"].startswith("Chuyển ") for x in details),
                ven_changes=sum(bool(x["prev_ven"] and x["cur_ven"] and x["prev_ven"] != x["cur_ven"]) for x in details),
                qty_effect=math.fsum(x["qty_effect"] or 0 for x in details),
                price_effect=math.fsum(x["price_effect"] or 0 for x in details),
                other_effect=math.fsum(x["diff"] for x in details if x["qty_effect"] is None),
                details=details)


def export_compare_xlsx(cmp, month, year):
    from openpyxl import Workbook
    from openpyxl.styles import Font,PatternFill,Alignment
    wb=Workbook();ws=wb.active;ws.title='So_sanh_hai_thang'
    ws.append(['Mã dược','Tên thuốc','Hàm lượng','Quy cách','SL tháng trước','SL tháng này',
               'Đơn giá tháng trước','Đơn giá tháng này','Tiền tháng trước','Tiền tháng này',
               'Chênh lệch tiền','% thay đổi','ABC trước','ABC này','VEN trước','VEN này','Tình trạng',
               'ĐVT', 'Do số lượng (đồng)', 'Do đơn giá (đồng)', 'Khác / chưa tách (đồng)', 'Hoạt chất'])
    for r in cmp['details']:
        ws.append([*(r[k] for k in ('ma','ten','hl','qc','prev_sl','cur_sl','prev_price','cur_price',
                                  'prev_tt','cur_tt','diff','change_pct','prev_abc','cur_abc',
                                  'prev_ven','cur_ven','status','dvt','qty_effect','price_effect')),
                   r['diff'] if r['qty_effect'] is None else None, r['hc']])
    ws.freeze_panes='D2';ws.auto_filter.ref=f'A1:V{ws.max_row}'
    for c,w in {'A':18,'B':47,'C':23,'D':37,'E':18,'F':18,'G':22,'H':22,'I':22,'J':22,'K':22,'L':16,'M':13,'N':13,'O':13,'P':13,'Q':43,'R':15,'S':23,'T':23,'U':24,'V':42}.items():ws.column_dimensions[c].width=w
    for row in ws.iter_rows(min_row=2):
        for cell in row[18:21]:
            cell.number_format = '#,##0.00'
        for cell in row[4:12]:cell.number_format='#,##0.00' if cell.column in (7,8,12) else '#,##0.##'
    for c in ws[1]:c.fill=PatternFill('solid',fgColor='17365D');c.font=Font(color='FFFFFF',bold=True);c.alignment=Alignment(wrap_text=True)
    ws.row_dimensions[1].height=32
    summary=wb.create_sheet('Tong_hop_so_sanh',0)
    pm,py=prev_period(month,year)
    summary.append(['Đối chiếu ABC/VEN',f'Tháng {pm:02d}/{py} → {month:02d}/{year}'])
    for label,key in [('Mặt hàng tháng trước','prev_n'),('Mặt hàng tháng này','cur_n'),('Tiền tháng trước','prev_total'),('Tiền tháng này','cur_total'),('Chênh lệch tiền','delta'),('% thay đổi','delta_pct'),('Thuốc mới','new_drugs'),('Thuốc không còn dùng','stopped_drugs'),('Dòng chưa đối chiếu','uncertain_pairs'),('Thuốc đổi nhóm ABC','abc_changes')]:summary.append([label,cmp[key]])
    for label, field in (('Thuốc đổi VEN', 'ven_changes'), ('Do số lượng (đồng)', 'qty_effect'),
                         ('Do đơn giá (đồng)', 'price_effect'), ('Khác / chưa tách (đồng)', 'other_effect')):
        summary.append([label, cmp[field]])
    summary.column_dimensions['A'].width=36
    summary.column_dimensions['B'].width=42
    for idx in (4,5,6,13,14,15):
        summary.cell(idx,2).number_format='#,##0.00'
    summary.append([])
    summary.append(['Ảnh hưởng do số lượng', 'Chênh lệch lượng × đơn giá kỳ trước'])
    summary.append(['Ảnh hưởng do đơn giá', 'Chênh lệch giá × số lượng kỳ này'])
    summary.append(['Khác / chưa tách', 'Thuốc mới, ngừng dùng hoặc chưa đủ thông tin để tách.'])
    summary.append(['Tổng ba phần', 'Bằng chênh lệch kinh phí giữa hai kỳ.'])
    for c in summary[1]:c.font=Font(bold=True,color='17365D')
    summary['B7'].number_format='0.00"%"'
    name=f'So_sanh_ABC_VEN_thang_{month:02d}_nam_{year}.xlsx'
    out=CFG['data']/'Bao_cao'/name;out.parent.mkdir(parents=True,exist_ok=True);save_data_workbook(wb,out)
    return name

# ----------------------------------------------------------------------------- Flask
def make_blueprint():
    from flask import Blueprint, jsonify, request
    bp = Blueprint("abcven", __name__)
    file_routes(bp, "abc", lambda: CFG["data"] / "Bao_cao", (".docx", ".xlsx"))

    @bp.get("/api/abc/state")
    def state():
        today = datetime.date.today()
        m, y = prev_period(today.month, today.year)
        return jsonify(month=m, year=y, watch=load_watch(), fields=[{"key": k, "label": l} for k, l in STAT_FIELDS],
                       template=(CFG["root"] / "ABC_VEN" / "Mau_bao_cao_ABC_VEN.docx").exists())

    def history_data(m, y):
        validate_period(m, y)
        pm, py = prev_period(m, y)
        current = load_period(m, y) or {}
        ref, saved = _previous_data(m, y)
        latest, _ = _previous_data(m, y, True)
        return dict(prev_has_rows=bool(ref.get("rows")), prev_stats=ref["stats"],
                       cur_stats=current.get("stats") or {}, pm=pm, py=py,
                       has_reference=saved, reference_source=ref["source"],
                       history_has_rows=bool(latest.get("rows")), history_stats=latest["stats"])

    @bp.get("/api/abc/history")
    @safe
    def history():
        return jsonify(history_data(int(request.args.get("month", 0)), int(request.args.get("year", 0))))

    @bp.get("/api/abc/archive")
    @safe
    def archive_periods():
        def optional(key):
            return int(request.args[key]) if request.args.get(key) else None
        return jsonify(ok=True, **archive(int(request.args.get("year", 0)), optional("quarter"), optional("month")))

    def read_input(four=False):
        from contextlib import ExitStack
        if four:
            with ExitStack() as stack:
                paths = [stack.enter_context(upload(k)) for k in ("khu", "bhyt", "noi", "dm")]
                if any(p is None for p in paths):
                    raise ValueError("Hãy chọn đủ ba tệp xuất thuốc và danh mục dược.")
                return prepare_four_files(*paths)
        with upload("cur") as path:
            if not path:
                raise ValueError("Hãy chọn Excel ABC/VEN tháng báo cáo.")
            return read_drug_file(path)

    @bp.post("/api/abc/inspect")
    @safe
    def inspect():
        with upload("file") as path:
            if not path:
                raise ValueError("Chưa chọn tệp Excel.")
            _, info = read_drug_file(path)
        return jsonify(ok=True, **info)

    @bp.post("/api/abc/inspect-four")
    @safe
    def inspect_four():
        _, info = read_input(True)
        return jsonify(ok=True, **info)

    def require_review(info, field="review_id"):
        if info.get("review_id") and request.form.get(field) != info["review_id"]:
            which = "tháng trước" if field == "prev_review_id" else "tháng báo cáo"
            raise ValueError(f"Hãy rà soát và xác nhận các dòng cần kiểm tra của {which} trước khi xuất.")

    def inputs(force_four=False, include_previous=True):
        opts = json.loads(request.form.get("opts", "{}"))
        m, y = int(opts.get("month", 0)), int(opts.get("year", 0))
        validate_period(m, y)
        rows, info = read_input(force_four or request.form.get("four") == "1")
        _check_period(info, m, y, "Tệp báo cáo")
        require_review(info)
        prev = None
        if include_previous:
            with upload("prev") as path:
                if path:
                    prev = read_drug_file(path)
                    pm, py = prev_period(m, y)
                    _check_period(prev[1], pm, py, "Tệp tháng trước")
                    if not prev[1].get("period") and opts.get("confirm_prev_period") is not True:
                        raise ValueError(f"Không xác định được kỳ của tệp tháng trước. Xác nhận đúng tháng {pm:02d}/{py}.")
                    require_review(prev[1], "prev_review_id")
        args = (m, y, opts.get("mode", "calc"), float(opts.get("a", 78)), float(opts.get("b", 95)))
        return rows, info, args, prev, opts

    @bp.post("/api/abc/export-month")
    @guarded(_LOCK, ("openpyxl",), perm="Hãy đóng tệp Excel tháng rồi thử lại.")
    def export_month():
        rows, info, args, _, _ = inputs(include_previous=False)
        method = _classify_month(rows, info, *args)
        warnings = info["warnings"] + abc_rule_warnings(analyze(rows))
        name = export_month_xlsx(rows, *args[:2], warnings, info["reviews"], info["sources"])
        return jsonify(ok=True, name=name, rows=len(rows), warnings=warnings, reviews=len(info["reviews"]),
                       method=method, total=info["total"])

    @bp.post("/api/abc/compare-month")
    @guarded(_LOCK, ("openpyxl",), perm="Hãy đóng tệp Excel so sánh rồi thử lại.")
    def compare_month():
        rows, info, args, previous, opts = inputs()
        m, y, mode, a_pct, b_pct = args
        _classify_month(rows, info, *args)
        ref = _reference(m, y, a_pct, b_pct, previous, opts.get("use_history", False))
        if not ref.get("rows"):
            raise ValueError("Chưa có dữ liệu trong lịch sử. Hãy chọn tệp Excel tháng trước để so sánh.")
        result = compare_month_rows(rows, ref["rows"])
        warnings = info["warnings"] + ["Tháng trước: " + w for w in ref.get("warnings", [])]
        if result["uncertain_pairs"]:
            warnings.append("Các dòng chưa đủ thông tin đối chiếu được tách riêng khỏi thuốc mới và ngừng dùng.")
        name = export_compare_xlsx(result, m, y)
        return jsonify(ok=True, name=name, summary={k: v for k, v in result.items() if k != "details"},
                       top=result["details"][:15], warnings=warnings, prev_src=ref["source"])

    @bp.post("/api/abc/parse-stats")
    @safe
    def pstats():
        m = int(request.form.get("month", 0))
        y = int(request.form.get("year") or 0) or None
        validate_period(m, y or 2000)
        with upload("file") as path:
            if not path:
                raise ValueError("Hãy chọn tệp kinh phí.")
            result = parse_stats(path, m, y)
        if not result["cur"]:
            raise ValueError("Không có số liệu cho tháng báo cáo. Kiểm tra năm, cột tháng và các dòng kinh phí.")
        return jsonify(ok=True, **result)

    @bp.post("/api/abc/watch")
    @guarded(_LOCK)
    def watch():
        d = request.get_json(silent=True) or {}
        if d.get("reset"):
            (CFG["data"] / "hoat_chat_theo_doi.json").unlink(missing_ok=True)
            return jsonify(ok=True, watch=load_watch())
        return jsonify(ok=True, watch=save_watch(d.get("watch", [])))

    @bp.post("/api/abc/preview")
    @bp.post("/api/abc/generate-four")
    @bp.post("/api/abc/generate")
    @guarded(_LOCK, ("docx",), perm="Không ghi được báo cáo. Hãy đóng tệp Word rồi thử lại.")
    def gen():
        is_preview = request.path.endswith("/preview")
        rows, info, args, previous, opts = inputs(request.path.endswith("/generate-four"))
        m, y, mode, a_pct, b_pct = args
        watch_items = clean_watch(opts["watch"]) if opts.get("watch") is not None else None
        result = generate_from_rows(
            rows, info, m, y, mode=mode, a_pct=a_pct, b_pct=b_pct, previous=previous,
            stats=opts.get("stats"), pstats=opts.get("pstats"), watch=watch_items,
            preview=is_preview, preview_id=opts.get("preview_id"), edits=opts.get("edits"),
            use_history=opts.get("use_history", False))
        if not is_preview and watch_items is not None:
            atomic_write_json(CFG["data"] / "hoat_chat_theo_doi.json", watch_items)
        result.pop("path", None)
        if not is_preview:
            result["history"] = history_data(m, y)
        return jsonify(**result, reviews=info["reviews"])

    return bp
