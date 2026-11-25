"""Receiving wards and output names shared by the slip preview and merge engine."""
import re
import unicodedata

OUTPUT_NAMES = {
    "boi": "Tong_hop_boi_hoan_tu_truc.xlsx",
    "khoa": "Tong_hop_phieu_linh_khoa.xlsx",
}

_RECEIVER = re.compile(r"\b(?:kho\s*(?:nhận|nhập|nhan|nhap)|khoa\s*nhận)\b\s*[:：]?\s*", re.I)
_NEXT_FIELD = re.compile(
    r"\b(?:kho\s*(?:xuất|xuat|nhận|nhập)|số\s*(?:PX|PL|phiếu)|ghi\s*chú|"
    r"ngày\s*(?:tháng|\d|:)|STT\b|mã\s*(?:dược|thuốc)\b)\s*[:：]?", re.I
)


def receiving_ward(rows):
    """Find a labeled receiver in the report header, preserving its original spelling."""
    header = []
    for values in rows:
        row = [unicodedata.normalize("NFC", " ".join(v.split())) if isinstance(v, str) else ""
               for v in values]
        if any(v.casefold() in {"stt", "mã", "mã dược", "mã thuốc"} for v in row):
            break
        header.append(row)

    for i, row in enumerate(header):
        for col, cell in enumerate(row):
            end = col + 1
            if cell.casefold() in {"kho", "khoa"} and end < len(row):
                cell += " " + row[end]
                end += 1
            match = _RECEIVER.search(cell)
            if not match:
                continue
            value = cell[match.end():].strip(" :：;-")
            if not value:
                value = next((v for v in row[end:] if v.strip(" :：;-")), "")
                if not value and i + 1 < len(header) and col < len(header[i + 1]):
                    value = header[i + 1][col]
            value = _NEXT_FIELD.split(value, maxsplit=1)[0].strip(" :：;-")
            if value.casefold() not in {"", "kho", "khoa", "không xác định", "n/a", "#n/a", "chưa xác định"}:
                return value
    return ""


def ward_names(values):
    """Treat case, spacing and conventional ward prefixes as display differences."""
    unique = {}
    for value in values:
        name = unicodedata.normalize("NFC", " ".join((value or "").split()))
        name = re.sub(r"^(?:kho\s+)?(?:khoa\s+)?", "", name, flags=re.I)
        if name:
            unique.setdefault(name.casefold(), name)
    return list(unique.values())
