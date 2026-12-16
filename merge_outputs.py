"""Numbered Excel reports. Only PharmaDesk's own dated exports expire."""
from datetime import date, timedelta
import hashlib
import os
from pathlib import Path
import re
import stat
import tempfile
import unicodedata
from xml.etree import ElementTree
from zipfile import BadZipFile, ZipFile
from zlib import error as ZlibError

DIRECTORY = "Ket_qua_tong_hop"
_NAMES = re.compile(
    r"(?:(?P<boi>Bồi hoàn tủ trực)|Phiếu lĩnh khoa .+) - "
    r"(?P<day>\d{2})-(?P<month>\d{2})-(?P<year>\d{4})(?: \((?P<number>[1-9]\d{0,9})\))?\.xlsx",
    re.IGNORECASE,
)
_INVALID = re.compile(r'[<>:"/\\|?*\[\]\x00-\x1f]+')


def today():
    return date.today()


def _directory(root):
    folder = Path(root).resolve() / DIRECTORY
    if folder.is_symlink() or folder.resolve() != folder:
        raise ValueError("Thư mục kết quả không được là liên kết đến thư mục khác.")
    return folder


def _stem(mode, wards, day):
    if mode == "boi":
        title = "Bồi hoàn tủ trực"
    else:
        ward = _INVALID.sub(" ", unicodedata.normalize("NFC", wards[0]))
        # Leave room for the installation path, date and suffix in Excel on Windows.
        ward = " ".join(ward.split())[:70].strip(" .")
        title = "Phiếu lĩnh khoa " + (ward or "Chưa xác định")
    return f"{title} - {day:%d-%m-%Y}"


def report_date(name):
    match = _NAMES.fullmatch(name)
    if match:
        try:
            return date(int(match["year"]), int(match["month"]), int(match["day"]))
        except ValueError:
            pass
    return None


def expiry(path):
    if path.parent.name == DIRECTORY:
        day = report_date(path.name)
        if day:
            return day + timedelta(days=1)
    return None


def identifier(name):
    # The workbook carries its receipt. A renamed copy or unrelated file with
    # the same date is not owned by the automatic cleanup task.
    return "urn:pharmadesk:merge:" + hashlib.sha256(name.encode("utf-8")).hexdigest()


def _read_identifier(path):
    try:
        with ZipFile(path) as archive:
            info = archive.getinfo("docProps/core.xml")
            if info.file_size > 65536:
                return None
            props = ElementTree.fromstring(archive.read(info))
        return props.findtext("{http://purl.org/dc/elements/1.1/}identifier")
    except (BadZipFile, LookupError, ElementTree.ParseError, ValueError, ZlibError, RuntimeError):
        return None


def _marked(path):
    return _read_identifier(path) == identifier(path.name)


def is_report_copy(path):
    """Ignore a downloaded copy in the input folder without ignoring a real slip by name."""
    if not path.name.casefold().startswith(("phiếu lĩnh khoa ", "bồi hoàn tủ trực - ")):
        return False
    # Browsers append an extra " (1)" even to a numbered download. Accept
    # that spelling only for input filtering, never as authority to delete.
    original = re.sub(r" \([0-9]+\)(?=\.xlsx$)", "", path.name, flags=re.I)
    if not report_date(original):
        return False
    return _read_identifier(path) in (identifier(path.name), identifier(original))


def publish(root, mode, wards, workbook, save):
    """Write a complete workbook privately, then claim its final name without clobbering."""
    folder = _directory(root)
    folder.mkdir(exist_ok=True)
    fd, temp = tempfile.mkstemp(prefix="pharmadesk-merge-", suffix=".xlsx", dir=folder)
    os.close(fd)
    try:
        day = None
        while True:
            current = today()
            if current != day:
                day = current
                stem = _stem(mode, wards, day)
                pattern = re.compile(re.escape(stem) + r"(?: \(([1-9]\d{0,9})\))?\.xlsx", re.I)
                number = 1 + max((int(m[1] or 1) for name in os.listdir(folder)
                                  if (m := pattern.fullmatch(name))), default=0)
            suffix = f" ({number})" if number > 1 else ""
            path = folder / f"{stem}{suffix}.xlsx"
            workbook.properties.identifier = identifier(path.name)
            save(workbook, temp)
            if today() != day:
                continue  # A merge that crossed midnight belongs to the new day.
            try:
                # Windows rename refuses existing destinations. POSIX rename
                # would overwrite them, so use an exclusive hard link there.
                if os.name == "nt":
                    os.rename(temp, path)
                else:
                    os.link(temp, path)
            except FileExistsError:
                number += 1
                continue
            return path
    finally:
        Path(temp).unlink(missing_ok=True)


def _candidates(root):
    folder = _directory(root)
    if not folder.is_dir():
        return
    for path in folder.iterdir():
        day = report_date(path.name)
        if day:
            yield path, day


def _regular(path):
    st = path.lstat()
    if stat.S_ISREG(st.st_mode) and path.resolve() == path:
        return st
    return None


def managed_reports(root):
    """All generated files for the existing two-step, confirmed manual purge."""
    for path, _ in _candidates(root):
        if _regular(path) and _marked(path):
            yield path


def latest(root):
    """Restore the most recent completed output per mode after reopening PharmaDesk."""
    candidates = []
    current = today()
    try:
        for path, day in _candidates(root):
            if day != current:
                continue
            try:
                st = _regular(path)
            except OSError:
                continue
            if st:
                match = _NAMES.fullmatch(path.name)
                mode = "boi" if match["boi"] else "khoa"
                candidates.append((st.st_mtime_ns, int(match["number"] or 1), path, mode))
    except (OSError, ValueError):
        pass  # An inaccessible results folder must not prevent startup.

    # Check the most recent files first. Avoid opening every workbook on a busy day.
    found = {}
    for _, _, path, mode in sorted(candidates, reverse=True):
        try:
            if mode not in found and _marked(path):
                found[mode] = path
        except OSError:
            continue
    return found


def cleanup(root):
    """Expire only verified reports from past local days. Return True if a retry is needed."""
    current = today()
    retry = False
    try:
        for path, day in _candidates(root):
            if day >= current:
                continue
            try:
                before = _regular(path)
                if not before:
                    continue
                if path.with_name("~$" + path.name).exists():
                    retry = True
                    continue
                if not _marked(path):
                    continue
                after = _regular(path)
                if (after and os.path.samestat(before, after)
                        and before.st_mtime_ns == after.st_mtime_ns and before.st_size == after.st_size):
                    path.unlink()
            except FileNotFoundError:
                continue
            except OSError:
                retry = True  # Excel may still have the file open.
    except (OSError, ValueError):
        return True
    return retry
