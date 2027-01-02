import time
_T0 = time.perf_counter()
import os, sys, io, re, tempfile, traceback, subprocess, threading, webbrowser, unicodedata, shutil, json, secrets, hashlib
from contextlib import ExitStack
from functools import lru_cache
from pathlib import Path
from urllib.parse import urlsplit

IS_WIN = os.name == "nt"  # nhanh hơn hàm platform (Python 3.12 trên Windows có thể gọi WMI, chậm)


def _proc_age():
    """Giây kể từ lúc tiến trình được tạo (Windows). Gồm cả bootloader/Python/antivirus, trước khi app.py chạy."""
    try:
        import ctypes
        from ctypes import wintypes
        k = ctypes.windll.kernel32
        k.GetCurrentProcess.restype = wintypes.HANDLE
        k.GetProcessTimes.argtypes = [wintypes.HANDLE] + [ctypes.POINTER(wintypes.FILETIME)] * 4
        c, e, kt, ut = (wintypes.FILETIME() for _ in range(4))
        k.GetProcessTimes(k.GetCurrentProcess(), ctypes.byref(c), ctypes.byref(e), ctypes.byref(kt), ctypes.byref(ut))
        return time.time() - ((c.dwHighDateTime << 32 | c.dwLowDateTime) / 1e7 - 11644473600)
    except Exception:
        return None


_AGE0 = _proc_age()
from flask import Flask, g, jsonify, request, send_file, send_from_directory
from werkzeug.exceptions import HTTPException
import merge_outputs
import slip_source
import windows_updates
from catalog_sync import CatalogSync
from common import atomic_write_json
from slip_metadata import OUTPUT_NAMES, receiving_ward, ward_names

ROOT = Path(sys.executable).parent if getattr(sys, "frozen", False) else Path(__file__).parent
RPT, XLS = ROOT / "RPT", ROOT / "Excel_xuat"
OUTS = {mode: ROOT / name for mode, name in OUTPUT_NAMES.items()}
OUTS.update(merge_outputs.latest(ROOT))


def available_report(path):
    expires = merge_outputs.expiry(path)
    if expires and (merge_outputs.today() >= expires or path.resolve() != path):
        return False
    return path.is_file()


def expiry_info(path):
    expires = merge_outputs.expiry(path)
    return {"expires_on": expires.isoformat()} if expires else {}


def result_mode():
    requested = request.args.get("mode")
    if requested in OUTS:
        return requested
    # A new window can reopen the latest successful report, including pre-upgrade files.
    available = {}
    for mode, path in OUTS.copy().items():
        try:
            if available_report(path):
                available[mode] = path.stat().st_mtime_ns
        except FileNotFoundError:
            continue
    return max(available, key=available.get, default="khoa")


for d in (RPT, XLS):
    d.mkdir(exist_ok=True)

app = Flask(__name__, static_folder=str(ROOT / 'ui' / 'assets'), static_url_path='/ui/assets')
import logging
logging.getLogger("werkzeug").setLevel(logging.ERROR)  # bớt ghi log từng request
LOCK = threading.Lock()
PACKAGED_WINDOWS = IS_WIN and getattr(sys, "frozen", False)
INSTALLED_VERSION = windows_updates.installed_version(ROOT) if PACKAGED_WINDOWS else ""
VERSION = "V" + (INSTALLED_VERSION or "4.5.2")
_activity_lock = threading.Lock()
_active_posts = 0
_updating = False
SESSION_TOKEN = secrets.token_urlsafe(32)
app.config['MAX_CONTENT_LENGTH'] = 128 * 1024 * 1024
_STAGING_MUTATIONS = {'/api/reset-session', '/api/clear-rpt', '/api/select-folder',
                      '/api/refresh-folder', '/api/upload', '/api/remove', '/api/slips/inspect', '/api/slips/run', '/api/slips/clean', '/api/slips/purge', '/api/slips/catalog',
                      '/api/catalog/drugs', '/api/catalog/drugs/add', '/api/open'}


@app.before_request
def validate_request():
    if urlsplit('http://' + request.host).hostname not in ('localhost', '127.0.0.1', '::1'):
        return jsonify(ok=False, msg='Máy chủ không hợp lệ.'), 403
    if request.method not in ('GET', 'HEAD', 'OPTIONS'):
        origin = request.headers.get('Origin')
        if origin and origin.rstrip('/') != request.host_url.rstrip('/'):
            return jsonify(ok=False, msg='Nguồn yêu cầu không hợp lệ.'), 403
        if not secrets.compare_digest(request.headers.get('X-PharmaDesk-Token', ''), SESSION_TOKEN):
            return jsonify(ok=False, msg='Phiên làm việc đã thay đổi. Hãy tải lại trang.'), 403
        if request.is_json and not isinstance(request.get_json(silent=True), dict):
            return jsonify(ok=False, msg='Nội dung yêu cầu phải là một đối tượng JSON.'), 400
        if PACKAGED_WINDOWS:
            global _active_posts, _updating
            with _activity_lock:
                if _updating:
                    return jsonify(ok=False, msg="PharmaDesk đang chuẩn bị cập nhật."), 409
                if request.endpoint == "install_update":
                    if _active_posts:
                        return jsonify(ok=False, msg="Có tác vụ đang chạy. Hãy chờ hoàn tất rồi cập nhật."), 409
                    _updating = g.update_request = True
                else:
                    _active_posts += 1
                    g.active_post = True
        if request.path in _STAGING_MUTATIONS:
            if not LOCK.acquire(blocking=False):
                return jsonify(ok=False, msg='Đang tổng hợp. Vui lòng chờ rồi thử lại.'), 409
            g.staging_locked = True


@app.teardown_request
def release_staging_lock(error=None):
    global _active_posts, _updating
    if g.pop("active_post", False):
        with _activity_lock:
            _active_posts -= 1
    if g.pop("update_request", False) and not getattr(g, "installer_ready", False):
        with _activity_lock:
            _updating = False
    if getattr(g, 'staging_locked', False):
        g.staging_locked = False
        LOCK.release()


@app.errorhandler(Exception)
def api_error(error):
    if isinstance(error, HTTPException):
        return jsonify(ok=False, msg=error.description), error.code
    if isinstance(error, (ValueError, TypeError, KeyError)):
        return jsonify(ok=False, msg=str(error)), 400
    app.logger.exception('Request failed')
    return jsonify(ok=False, msg='Không xử lý được yêu cầu. Vui lòng xem nhật ký ứng dụng.'), 500


@app.after_request
def response_cache_policy(r):
    # Static files may be reused after validating Flask's ETag. Revalidate on
    # every load so an installer upgrade never relies on a freshness timeout.
    # The session token, API data, downloads and errors remain outside caches.
    r.headers["Cache-Control"] = (
        "private, no-cache" if request.endpoint == "static" and r.status_code in (200, 304)
        else "no-store"
    )
    return r


@app.get("/api/version")
def version():
    return jsonify(v=VERSION, windows_updates=PACKAGED_WINDOWS)


@app.post("/api/updates/check")
def check_update():
    if not PACKAGED_WINDOWS:
        return jsonify(ok=False, msg="Cập nhật dùng cho bản EXE trên Windows."), 400
    version, _ = windows_updates.latest_release()
    available = windows_updates.version_parts(version) > windows_updates.version_parts(INSTALLED_VERSION)
    return jsonify(ok=True, available=available, version=version)


@app.post("/api/updates/install")
def install_update():
    if not PACKAGED_WINDOWS:
        return jsonify(ok=False, msg="Cập nhật dùng cho bản EXE trên Windows."), 400
    expected = (request.get_json(silent=True) or {}).get("version")
    if windows_updates.macro_running():
        return jsonify(ok=False, msg="Hãy đóng cửa sổ Ngủ xuất phiếu rồi bấm cập nhật lại."), 409
    windows_updates.download_and_open(ROOT, CONFIG_DIR.parent / "Updates", expected)
    response = quit_app()
    g.installer_ready = True
    return response


def listing(folder, exts):
    return [{"name": p.name, "size": p.stat().st_size}
            for p in sorted(folder.iterdir())
            if p.is_file() and p.suffix.lower() in exts and not p.name.startswith("~$")]


def sh(cmd):
    kw = {}
    if os.name == "nt":  # ẩn cửa sổ console của cscript
        si = subprocess.STARTUPINFO()
        si.dwFlags |= subprocess.STARTF_USESHOWWINDOW
        si.wShowWindow = 0
        kw = {"startupinfo": si, "creationflags": 0x08000000}
    p = subprocess.run(cmd, cwd=ROOT, capture_output=True, stdin=subprocess.DEVNULL,
                       env={**os.environ, "PYTHONIOENCODING": "utf-8"}, timeout=600, **kw)
    return p.returncode, (p.stdout + p.stderr).decode("utf-8", "replace")


def merge(source_dir=None, source_labels=None, catalog_review=None, preview_metadata=None):
    from Gop_va_sort_AZ import DuplicateSlipError, write_merge_report
    buf = io.StringIO()
    try:
        info = {}
        job = {"root": ROOT, "source_labels": source_labels or {}, "catalog_review": catalog_review,
               "report_info": info}
        if source_dir is not None:
            job["source_dir"] = source_dir
        if preview_metadata is not None:
            job.update(preview_reader=meta, preview_metadata=preview_metadata)
        mode, _ = write_merge_report(job, log=lambda message: print(message, file=buf))
        OUTS[mode] = info["output"]
        return mode, buf.getvalue()
    except DuplicateSlipError as exc:
        if source_labels is not None:
            raise
        return None, str(exc)
    except (ValueError, PermissionError) as exc:
        return None, buf.getvalue() + str(exc)
    except Exception:
        return None, buf.getvalue() + traceback.format_exc()


def _isnum(v):
    if v is None:
        return False
    if isinstance(v, (int, float)):
        return True
    try:
        float(str(v).strip())
        return True
    except ValueError:
        return False


def meta(path, book=None):
    """Read preview fields, optionally borrowing the workbook before pandas parses it."""
    is_xls = path.suffix.lower() == ".xls"
    owns_book = book is None
    sheet = None
    try:
        if is_xls:
            if book is None:
                import xlrd
                book = xlrd.open_workbook(str(path), on_demand=True)
            sheet = book.sheet_by_index(0)
            max_rows = sheet.nrows
            sample = [
                [sheet.cell_value(r, c) for c in range(sheet.ncols)]
                for r in range(min(max_rows, 60))
            ]
        else:
            if book is None:
                import openpyxl
                book = openpyxl.load_workbook(path, read_only=True, data_only=True)
            sheet = book.worksheets[0]
            max_rows = sheet.max_row or 0
            sample = (
                [
                    list(row)
                    for row in sheet.iter_rows(
                        min_row=1, max_row=min(max_rows, 60), values_only=True
                    )
                ]
                if max_rows else []
            )

        cells = [
            str(v).strip()
            for row in sample[:50]
            for v in row[:20]
            if v is not None
        ]
        text = re.sub(r"\s+", " ", " ".join(cells))

        def g(pattern):
            match = re.search(pattern, text, re.I)
            return match.group(1).strip(" :;-") if match else ""

        px_match = re.search(
            r"(?:Số\s*PX|Số\s*phiếu\s*xuất(?:\s*kho)?)\s*:?\s*([A-Z0-9./-]*\d[A-Z0-9./-]*)",
            text, re.I
        )
        px = re.sub(r"\s+", "", px_match.group(1)).rstrip(".") if px_match else ""
        pl_match = re.search(
            r"Số\s*PL\s*:?\s*([A-Z0-9][A-Z0-9./-]*\d[A-Z0-9./-]*)",
            text, re.I
        )
        if not pl_match:
            pl_match = re.search(
                r"(?<![A-Z0-9])K\s*\d+\s*(?:\.\s*\d+)?\s*PL\s*\d+(?!\d)",
                text, re.I
            )
        pl = (
            re.sub(r"\s+", "", pl_match.group(1) if pl_match.lastindex else pl_match.group(0)).rstrip(".")
            if pl_match else ""
        )
        date_match = re.search(r"Ngày\s*(\d+)\s*Tháng\s*(\d+)\s*Năm\s*(\d+)", text, re.I)
        line_count = g(r"Cộng\s*khoản\s*:?\s*(\d+)")

        if not line_count:
            def norm(value):
                # Exported sheets can have formatting across thousands of empty
                # columns. Keep all real headers, but skip work for empty cells.
                if value is None:
                    return ""
                text_value = str(value or "").strip().lower()
                text_value = unicodedata.normalize("NFD", text_value)
                text_value = "".join(
                    ch for ch in text_value if unicodedata.category(ch) != "Mn"
                )
                return re.sub(r"\s+", " ", text_value).strip()

            header_idx = None
            headers = []
            for idx, row in enumerate(sample[:60]):
                values = [norm(v) for v in row]
                code_col = next(
                    (j for j, value in enumerate(values)
                     if value in ("ma", "ma thuoc", "ma duoc", "code")),
                    None
                )
                name_col = next(
                    (j for j, value in enumerate(values)
                     if "ten thuoc" in value or "ten duoc" in value),
                    None
                )
                if code_col is not None and name_col is not None:
                    header_idx, headers = idx, values
                    break

            if header_idx is not None:
                code_col = next(
                    j for j, value in enumerate(headers)
                    if value in ("ma", "ma thuoc", "ma duoc", "code")
                )
                stt_col = next(
                    (j for j, value in enumerate(headers)
                     if value in ("stt", "so thu tu")),
                    None
                )
                count_col = stt_col if stt_col is not None else code_col
                count = 0
                first_data_excel_row = header_idx + 2

                if is_xls:
                    for row_idx in range(first_data_excel_row - 1, max_rows):
                        value = sheet.cell_value(row_idx, count_col)
                        if stt_col is not None:
                            if _isnum(value):
                                count += 1
                        elif value is not None and str(value).strip().lower() not in ("", "nan"):
                            count += 1
                else:
                    for row in sheet.iter_rows(
                        min_row=first_data_excel_row,
                        min_col=count_col + 1,
                        max_col=count_col + 1,
                        values_only=True
                    ):
                        value = row[0] if row else None
                        if stt_col is not None:
                            if _isnum(value):
                                count += 1
                        elif value is not None and str(value).strip().lower() not in ("", "nan"):
                            count += 1
                line_count = str(count)

        return {
            "px": px,
            "px3": re.sub(r"\D", "", px)[-3:].zfill(3) if px else "",
            "pl": pl,
            "kho": receiving_ward(row[:20] for row in sample),
            "ngay": f"{int(date_match[1]):02d}/{int(date_match[2]):02d}/{date_match[3]}" if date_match else "",
            "lines": line_count,
        }
    finally:
        if owns_book and book is not None:
            try:
                if is_xls:
                    book.release_resources()
                else:
                    book.close()
            except Exception:
                pass


def _warm():
    """Nạp sẵn pandas (chỉ cần cho bước Gộp) khi app đã mở xong và đang rảnh."""
    try:
        t = time.perf_counter()
        import pandas, openpyxl, xlrd  # noqa: F401
        print(f"Nap san pandas/openpyxl/xlrd: {time.perf_counter() - t:.2f}s")
    except Exception as e:
        print("Bo qua nap san:", e)


@lru_cache(maxsize=300)
def _cached_metadata(path, modified_ns, size, file_id):
    return meta(path)


def meta_cached(p):
    """Đọc lại khi tệp Excel bị thay thế, đổi thời gian sửa hoặc dung lượng."""
    st = p.stat()
    return _cached_metadata(p, st.st_mtime_ns, st.st_size, st.st_ino)


def preview_rows(directory, labels=None, metadata=None):
    out = []
    for i in listing(directory, {".xls", ".xlsx"}):
        try:
            path = directory / i["name"]
            if metadata is not None and i["name"] in metadata:
                m = metadata[i["name"]]
            else:
                m = meta(path) if labels is not None else meta_cached(path)
        except Exception as e:
            m = {"error": str(e)[:120]}
        name = i["name"]
        out.append({"file": labels.get(name, name) if labels is not None else name, **m})
    return {"files": out, "wards": ward_names(row.get("kho") for row in out)}


@app.get("/api/preview")
def preview():
    return jsonify(preview_rows(XLS))


@app.get("/")
def index():
    html = (ROOT / 'ui' / 'index.html').read_text(encoding='utf-8')
    return html.replace('__PHARMADESK_TOKEN__', SESSION_TOKEN), 200, {'Content-Type': 'text/html; charset=utf-8'}


@app.get("/api/state")
def state():
    folder = ""
    try:
        if FOLDER_CONFIG.exists():
            folder = json.loads(FOLDER_CONFIG.read_text(encoding="utf-8")).get("folder", "")
    except Exception:
        folder = ""
    return jsonify(rpt=listing(RPT, {".rpt"}), xls=listing(XLS, {".xls", ".xlsx"}),
                   folder=folder, has_result=any(available_report(path) for path in OUTS.values()),
                   windows=IS_WIN,
                   template=(ROOT / "Mau tong.xlsx").exists())


# Store user settings in a writable per-user location, not beside the EXE.
# The EXE folder may be read-only (e.g. extracted from a protected ZIP or installed under Program Files).
_USER_DATA = Path(os.environ.get("LOCALAPPDATA") or os.environ.get("APPDATA") or Path.home())
CONFIG_DIR = _USER_DATA / "PharmaDesk" / "PhanMemBoiHoan"
CONFIG_DIR.mkdir(parents=True, exist_ok=True)
FOLDER_CONFIG = CONFIG_DIR / "SelectedFolder.json"

# Các module báo cáo (ABC/VEN, tương tác thuốc, ADR, TDM): module nào lỗi thì bỏ qua, không ảnh hưởng phần Gộp phiếu.
import importlib
for _name, _sub in (("rpt_test", "TestPhieuLinh"), ("abcven", "ABCVEN"), ("ttt", "TuongTac"), ("adr", "ADR"), ("tdm", None)):
    try:
        _m = importlib.import_module(_name)
        if _sub:
            _m.init(ROOT, _USER_DATA / "PharmaDesk" / _sub)
        app.register_blueprint(_m.make_blueprint())
    except Exception as _e:
        print(f"Khong nap duoc module {_name}:", _e)


def sync_selected_folder(folder):
    """Đồng bộ tăng dần: chỉ chép file mới/đã đổi, xóa bản chép của file đã biến mất ở nguồn."""
    folder = Path(folder).resolve()
    if not folder.is_dir():
        return {"ok": False, "msg": "Thư mục đã chọn không còn tồn tại."}
    app_root = ROOT.resolve()
    internal_dirs = {(ROOT / "RPT").resolve(), (ROOT / "Excel_xuat").resolve()}
    if folder == app_root or folder in internal_dirs or app_root in folder.parents:
        return {"ok": False, "msg": "Không chọn thư mục nội bộ RPT/Excel_xuat của Pharma Desk. Hãy chọn thư mục chứa phiếu gốc bên ngoài thư mục phần mềm."}
    cfg = {}
    if FOLDER_CONFIG.exists():
        try:
            cfg = json.loads(FOLDER_CONFIG.read_text(encoding="utf-8"))
        except (OSError, ValueError) as exc:
            return {"ok": False, "msg": f"Không đọc được danh sách phiếu đã đồng bộ: {exc}"}
    previous = cfg.get("managed", {})
    source_names = cfg.get("sources", {}) if cfg.get("folder") == str(folder) else {}
    reserved = {k: {os.path.normcase(n) for n in names.values()}
                for k, names in source_names.items()}
    files = []

    def scan_error(exc):
        raise exc

    try:
        for directory, dirs, names in os.walk(folder, onerror=scan_error):
            parent = Path(directory)
            dirs[:] = [d for d in dirs if (parent / d).resolve() != app_root]
            for name in names:
                if name.startswith("~$"):
                    continue
                src = parent / name
                if src.suffix.lower() in (".rpt", ".xls", ".xlsx"):
                    resolved = src.resolve()
                    if (app_root not in resolved.parents and resolved != app_root
                            and not merge_outputs.is_report_copy(src)):
                        files.append(src)
    except OSError as exc:
        return {"ok": False, "msg": f"Không đọc được thư mục nguồn: {exc}"}

    managed = {"rpt": [], "xls": []}
    sources = {"rpt": {}, "xls": {}}
    used = {"rpt": set(), "xls": set()}
    saved = {"rpt": 0, "xls": 0}
    errors = []
    changed = False
    for src in sorted(files):
        kind = "rpt" if src.suffix.lower() == ".rpt" else "xls"
        target = RPT if kind == "rpt" else XLS
        relative = src.relative_to(folder).as_posix()
        old_name = source_names.get(kind, {}).get(relative)
        dest = target / (Path(old_name).name if old_name else src.name)
        if not old_name:
            number = 2
            while (os.path.normcase(dest.name) in used[kind]
                   or os.path.normcase(dest.name) in reserved.get(kind, ())
                   or (dest.exists() and dest.name not in previous.get(kind, []))):
                dest = target / f"{src.stem}_{number}{src.suffix}"
                number += 1
        used[kind].add(os.path.normcase(dest.name))
        sources[kind][relative] = dest.name
        managed[kind].append(dest.name)
        try:
            a = src.stat()
            b = dest.stat() if dest.exists() else None
            if not b or (a.st_size, a.st_mtime_ns) != (b.st_size, b.st_mtime_ns):
                with tempfile.NamedTemporaryFile(dir=target, delete=False) as tmp:
                    pending = Path(tmp.name)
                try:
                    shutil.copy2(src, pending)
                    os.replace(pending, dest)
                finally:
                    pending.unlink(missing_ok=True)
                changed = True
            saved[kind] += 1
        except OSError as exc:
            errors.append(f"{relative}: {exc}")

    for kind, target in (("rpt", RPT), ("xls", XLS)):
        for name in set(previous.get(kind, [])) - set(managed[kind]):
            try:
                (target / Path(name).name).unlink(missing_ok=True)
                changed = True
            except OSError as exc:
                managed[kind].append(name)
                errors.append(f"{name}: {exc}")
    atomic_write_json(FOLDER_CONFIG, {"folder": str(folder), "managed": managed, "sources": sources})
    return {"ok": not errors, "saved": sum(saved.values()), **saved, "skipped": len(errors),
            "folder": str(folder), "changed": changed, "errors": errors,
            "msg": "Không đồng bộ được: " + "; ".join(errors) if errors else ""}



def clean_staging():
    """Xóa file nhập tạm trong RPT/Excel_xuat; không đụng dữ liệu thư mục nguồn."""
    removed = {"rpt": 0, "xls": 0}
    errors = []
    for folder, kind, exts in ((RPT, "rpt", {".rpt"}),
                               (XLS, "xls", {".xls", ".xlsx"})):
        folder.mkdir(exist_ok=True)
        for item in folder.iterdir():
            if item.is_file() and item.suffix.lower() in exts and not item.name.startswith("~$"):
                try:
                    item.unlink()
                    removed[kind] += 1
                except OSError as exc:
                    errors.append(f"{item.name}: {exc}")
    # Keep the last chosen folder, but do not treat its old copies as currently loaded.
    cfg = {}
    try:
        if FOLDER_CONFIG.exists():
            cfg = json.loads(FOLDER_CONFIG.read_text(encoding="utf-8"))
    except Exception:
        cfg = {}
    if cfg.get("folder"):
        cfg["managed"] = {"rpt": [], "xls": []}
        cfg.pop("sources", None)
        atomic_write_json(FOLDER_CONFIG, cfg)
    return {"ok": not errors, "removed": removed, "errors": errors}


@app.post("/api/reset-session")
def reset_session():
    return jsonify(clean_staging())


# Keep staged inputs across restarts and when opening a second application window.


@app.post("/api/select-folder")
def select_folder():
    """Open the native Windows folder picker, then synchronize selected folder."""
    if not IS_WIN:
        return jsonify(ok=False, msg="Chức năng chọn thư mục trực tiếp chỉ hỗ trợ Windows.")
    try:
        import tkinter as tk
        from tkinter import filedialog

        root = tk.Tk()
        root.withdraw()
        try:
            root.attributes("-topmost", True)
        except Exception:
            pass
        folder = filedialog.askdirectory(
            parent=root, title="Chọn thư mục chứa phiếu RPT / Excel", mustexist=True
        )
        root.destroy()
        if not folder:
            return jsonify(ok=True, cancelled=True, saved=0, rpt=0, xls=0)
        if (request.get_json(silent=True) or {}).get("quick"):
            folder = Path(folder).resolve()
            inventory = slip_inventory(folder)
            atomic_write_json(CONFIG_DIR / "SlipSource.json", {"folder": str(folder)})
            return jsonify(inventory)
        return jsonify(sync_selected_folder(folder))
    except Exception as e:
        return jsonify(ok=False, msg=f"Không thể chọn hoặc lưu thông tin thư mục: {e}")


@app.post("/api/refresh-folder")
def refresh_folder():
    """Re-scan the last selected folder and update imported files."""
    try:
        if not FOLDER_CONFIG.exists():
            return jsonify(ok=False, msg="Bạn chưa chọn thư mục nguồn. Hãy bấm Chọn thư mục trước.")
        cfg = json.loads(FOLDER_CONFIG.read_text(encoding="utf-8"))
        folder = cfg.get("folder", "")
        if not folder:
            return jsonify(ok=False, msg="Chưa lưu thư mục nguồn. Hãy chọn lại thư mục.")
        return jsonify(sync_selected_folder(folder))
    except Exception as e:
        return jsonify(ok=False, msg=f"Không làm mới được thư mục: {e}")


def slip_folder():
    for path in (CONFIG_DIR / "SlipSource.json", FOLDER_CONFIG):
        if path.is_file():
            config = json.loads(path.read_text(encoding="utf-8"))
            if not isinstance(config, dict) or not isinstance(config.get("folder", ""), str):
                raise ValueError("Không đọc được thư mục đã lưu. Hãy bấm Chọn thư mục.")
            folder = config.get("folder")
            if folder:
                return Path(folder).resolve()
    return RPT.resolve()


def slip_inventory(folder, known_signature=None):
    rows, signature = slip_source.scan(folder, ROOT.resolve(), CONFIG_DIR.resolve())
    has_result = any(available_report(path) for path in OUTS.values())
    if signature == known_signature:
        return {"ok": True, "unchanged": True, "has_result": has_result}
    names = [row[0] for row in rows]
    return {"ok": True, "folder": str(folder), "signature": signature,
            "rpt": [n for n in names if n.lower().endswith(".rpt")],
            "xls": [n for n in names if not n.lower().endswith(".rpt")],
            "has_result": has_result}


@app.get("/api/slips")
def slips():
    try:
        return jsonify(slip_inventory(slip_folder(), request.args.get("known")))
    except (ValueError, OSError) as exc:
        return jsonify(ok=False, msg=str(exc)), 400


# The latest review is kept in memory. Input copies and Crystal exports live only during a run.
_slip_review = None


def _review_report_identity(mode):
    from catalog_store import CatalogConflictError
    path = OUTS[mode]
    before = path.stat()
    digest = hashlib.sha256(path.read_bytes()).hexdigest()
    revision = report_revision(mode, path.stat())
    if revision != report_revision(mode, before):
        raise CatalogConflictError("Phiếu vừa được sửa. Hãy kiểm tra và tổng hợp lại trước khi lưu.")
    return {"revision": revision, "report_digest": digest}


def _validate_catalog_review(review, expected=None):
    from catalog_store import CatalogConflictError
    if not available_report(OUTS[review["mode"]]):
        raise CatalogConflictError("Phiếu không còn khả dụng. Hãy tổng hợp lại trước khi lưu danh mục.")
    expected = expected or {"revision": review["revision"], "report_digest": review["report_digest"],
                            "template_digest": review["catalog"]["digest"]}
    try:
        folder = slip_folder()
        if str(folder) != review["folder"]:
            raise CatalogConflictError("Thư mục nguồn đã thay đổi. Hãy tổng hợp lại trước khi lưu.")
        identity = _review_report_identity(review["mode"])
        if (identity["revision"] != expected["revision"] or
                identity["report_digest"] != expected["report_digest"]):
            raise CatalogConflictError("Phiếu đã thay đổi. Hãy tổng hợp lại trước khi lưu danh mục.")
        if slip_source.scan(folder, ROOT.resolve(), CONFIG_DIR.resolve())[1] != review["signature"]:
            raise CatalogConflictError("Danh sách phiếu nguồn đã thay đổi. Hãy tổng hợp lại trước khi lưu.")
        digest = hashlib.sha256((ROOT / "Mau tong.xlsx").read_bytes()).hexdigest()
        if digest != expected["template_digest"]:
            raise CatalogConflictError("Mẫu tổng đã thay đổi. Hãy tổng hợp lại trước khi lưu danh mục.")
    except CatalogConflictError:
        raise
    except (OSError, ValueError) as exc:
        raise CatalogConflictError("Chưa kiểm tra được mẫu, phiếu hoặc thư mục nguồn. Hãy kiểm tra tệp rồi thử lưu lại.") from exc


def _finish_catalog_receipt(review, receipt):
    if not receipt["summary_saved"]:
        try:
            atomic_write_json(CONFIG_DIR / f"MergeSummary-{review['mode']}.json",
                              {"revision": review["revision"], "summary": review["summary"]})
        except OSError:
            return jsonify(ok=False, msg="Đã lưu danh mục và cập nhật phiếu. Chưa lưu được thông tin phiên; hãy bấm Lưu lại để hoàn tất."), 409
        receipt["summary_saved"] = True
    return jsonify(receipt["response"])


@app.post("/api/slips/clean")
def clean_slips():
    global _slip_review
    _slip_review = None
    return jsonify(ok=True)


@app.post("/api/slips/inspect", defaults={"inspect_only": True})
@app.post("/api/slips/run", defaults={"inspect_only": False})
def run_slips(inspect_only=False):
    global _slip_review
    options = request.get_json() or {}
    try:
        folder = slip_folder()
        if options.get("folder") and options["folder"] != str(folder):
            raise ValueError("Thư mục nguồn đã đổi. Hãy làm mới rồi tổng hợp lại.")
        rows, signature = slip_source.scan(folder, ROOT.resolve(), CONFIG_DIR.resolve())
        if options.get("expectedSignature") and options["expectedSignature"] != signature:
            raise ValueError("Danh sách phiếu đã thay đổi. Hãy làm mới và tổng hợp lại.")
        reports = [row for row in rows if row[0].lower().endswith(".rpt")]
        export = bool(reports) and not options.get("excelOnly", False)
        files = reports if export else [row for row in rows if not row[0].lower().endswith(".rpt")]
        if not files:
            raise ValueError("Không tìm thấy phiếu phù hợp trong thư mục nguồn. Hãy thêm phiếu hoặc đổi thư mục.")
        if export and not IS_WIN:
            raise ValueError("Đọc RPT cần Windows và Crystal Reports 10 RDC.")
        with tempfile.TemporaryDirectory(prefix="pharmadesk-slips-", dir=CONFIG_DIR) as temp:
            work = Path(temp)
            excel = work / "Excel_xuat"
            mapping = slip_source.stage(folder, files, work / "RPT" if export else excel)
            log = ""
            if export:
                script = work / "Xuat_RPT_sang_XLS.vbs"
                shutil.copyfile(ROOT / script.name, script)
                if not inspect_only:
                    from Gop_va_sort_AZ import preload_merge_template
                    preload_merge_template(ROOT)
                code, log = export_reports(script)
                if code:
                    return jsonify(ok=False, log=log)
                mapping = {Path(name).stem + ".xls": relative for name, relative in mapping.items()}
                for name, relative in mapping.items():
                    if not (excel / name).is_file() or not (excel / name).stat().st_size:
                        raise ValueError(f"Phiếu {relative} chưa chuyển được sang Excel. Hãy kiểm tra tệp RPT.")
            if inspect_only:
                preview = preview_rows(excel, mapping)
                missing = sum(not row.get("kho") for row in preview["files"])
                return jsonify(ok=True, signature=signature, wards=preview["wards"],
                               missing=missing, count=len(preview["files"]))
            catalog = {}
            preview_metadata = {}
            mode, merge_log = merge(excel, mapping, catalog, preview_metadata)
            if not mode:
                return jsonify(ok=False, log=log + "\n" + merge_log)
            report = read_result(mode)
            if not report.get("revision"):
                raise ValueError("Phiếu vừa tạo không còn khả dụng. Hãy tổng hợp lại.")
            preview = preview_rows(excel, mapping, preview_metadata)
            summary = catalog["summary"]
            report["merge_summary"] = summary
            atomic_write_json(CONFIG_DIR / f"MergeSummary-{mode}.json",
                              {"revision": report["revision"], "summary": summary})
            identity = _review_report_identity(mode)
            if identity["revision"] != report["revision"]:
                raise ValueError("Phiếu vừa được sửa. Hãy tổng hợp lại trước khi rà soát mã thuốc.")
            _slip_review = {"revision": report["revision"], "mode": mode, "preview": preview,
                            "folder": str(folder), "signature": signature, "catalog": catalog,
                            "report_digest": identity["report_digest"], "summary": summary}
            choices = {key: catalog[key] for key in ("items", "groups")} if catalog.get("items") else None
            return jsonify(ok=True, mode=mode, signature=signature, log=log + "\n" + merge_log,
                           report=report, preview=preview, catalog_review=choices)
    except (ValueError, OSError, subprocess.TimeoutExpired) as exc:
        return jsonify(ok=False, msg=str(exc), log=str(exc))


@app.post("/api/slips/catalog")
def update_slip_catalog():
    from catalog_store import CatalogConflictError, CatalogPublishError, reviewed_rows, save_catalog_with_report
    from Gop_va_sort_AZ import render_prepared_report
    global _slip_review
    body = request.get_json() or {}
    review = _slip_review
    if not review:
        return jsonify(ok=False, msg="Phiên rà soát đã đổi. Hãy tổng hợp lại."), 409
    requested_revision = body.get("revision")
    receipt = review.get("catalog_receipt")
    retry = receipt is not None and requested_revision == receipt["request_revision"]
    if not retry and review["revision"] != requested_revision:
        return jsonify(ok=False, msg="Phiên rà soát đã đổi. Hãy tổng hợp lại."), 409
    catalog = review["catalog"]
    allowed_items = receipt["allowed_items"] if retry else catalog.get("items", [])
    rows = reviewed_rows(allowed_items, body.get("entries"))
    canonical_rows = tuple(sorted(rows))
    try:
        if retry:
            if canonical_rows != receipt["rows"]:
                raise CatalogConflictError("Lựa chọn đã thay đổi sau lần lưu. Hãy mở lại kết quả mới nhất.")
            _validate_catalog_review(review, receipt)
            return _finish_catalog_receipt(review, receipt)
        prepared = catalog.get("prepared")
        if prepared is None:
            raise CatalogConflictError("Phiên rà soát không còn dữ liệu tổng hợp. Hãy tổng hợp lại trước khi lưu.")
        mode = review["mode"]
        path = OUTS[mode]
        new_catalog, staged = {}, {}

        def render_report(new_template, new_report):
            rendered_mode, _ = render_prepared_report(
                {"root": ROOT, "template": new_template, "output": new_report,
                 "managed_review": True, "catalog_review": new_catalog}, prepared, log=lambda _: None)
            if rendered_mode != mode:
                raise ValueError("Loại phiếu đã thay đổi trong lúc cập nhật danh mục.")
            stat = new_report.stat()
            staged["report"] = {"mode": mode, "filename": path.name,
                                "revision": report_revision(mode, stat), "mtime": stat.st_mtime,
                                **_read_report_data(new_report), **expiry_info(path),
                                "merge_summary": review["summary"]}

        identities = save_catalog_with_report(
            ROOT / "Mau tong.xlsx", catalog["digest"], rows, path,
            render_report, lambda: _validate_catalog_review(review))
        report = staged["report"]
        choices = {key: new_catalog[key] for key in ("items", "groups")} if new_catalog.get("items") else None
        response = {"ok": True, "count": len(rows), "report": report, "mode": mode,
                    "signature": review["signature"], "preview": review["preview"],
                    "catalog_review": choices}
        receipt = {"request_revision": requested_revision, "rows": canonical_rows,
                   "allowed_items": [dict(item) for item in allowed_items],
                   "revision": report["revision"], **identities,
                   "response": response, "summary_saved": False}
        # Commit the in-memory receipt before the summary write. A retry can then
        # finish that write without appending codes or rendering the report again.
        _slip_review = {**review, "revision": report["revision"], "catalog": new_catalog,
                        "report_digest": identities["report_digest"], "catalog_receipt": receipt}
        _cached_report.cache_clear()
        if catalog_sync.role == "publish":
            catalog_sync.wake()
        return _finish_catalog_receipt(_slip_review, receipt)
    except CatalogConflictError as exc:
        return jsonify(ok=False, msg=str(exc)), 409
    except CatalogPublishError as exc:
        _slip_review = None
        _cached_report.cache_clear()
        return jsonify(ok=False, msg=str(exc)), 409
    except (PermissionError, BlockingIOError):
        return jsonify(ok=False, msg="Chưa ghi được mẫu hoặc phiếu kết quả. Hãy đóng các tệp này trong Excel, kiểm tra quyền ghi thư mục PharmaDesk rồi bấm Lưu lại."), 409
    except OSError:
        return jsonify(ok=False, msg="Chưa lưu được mẫu và phiếu đã cập nhật. Hãy kiểm tra dung lượng, quyền ghi thư mục rồi bấm Lưu lại."), 409


def _apply_received_catalog(path, revision, edits):
    """Only the local write joins the two report locks and installer interlock."""
    import rpt_test
    from catalog_store import apply_catalog_edits
    global _active_posts
    with ExitStack() as locks:
        for lock in (LOCK, rpt_test.LOCK):
            if not lock.acquire(blocking=False):
                return None
            locks.callback(lock.release)
        review = _slip_review or {}
        if not review.get("review_done") and (review.get("catalog", {}).get("items") or
                not review.get("catalog_receipt", {}).get("summary_saved", True)):
            return None
        with _activity_lock:
            if _updating:
                return None
            _active_posts += 1
        try:
            result = apply_catalog_edits(path, revision, edits)
            if result["changed"]:
                _cached_report.cache_clear()
                _cached_metadata.cache_clear()
            return result
        finally:
            with _activity_lock:
                _active_posts -= 1


# Pairings are private to this Windows profile and installation. Do not share
# them with another installation that happens to use the same user data folder.
_install_id = hashlib.sha256(os.path.normcase(str(ROOT.resolve())).encode()).hexdigest()[:16]
catalog_sync = CatalogSync(ROOT / "Mau tong.xlsx", CONFIG_DIR / "CatalogLAN" / _install_id,
                           _apply_received_catalog, version=VERSION.removeprefix("V"))


@app.post("/api/slips/review-done")
def end_catalog_review():
    # Mark only the exact dialog that closed. A concurrent merge can replace
    # the review, in which case this flag stays on the old object.
    review = _slip_review
    revision = (request.get_json(silent=True) or {}).get("revision")
    if review and revision and revision in (review["revision"], review.get("catalog_receipt", {}).get("request_revision")):
        review["review_done"] = True
        if catalog_sync.role == "receive":
            catalog_sync.wake()
    return jsonify(ok=True)


@app.get("/api/catalog/sync")
def catalog_sync_status():
    return jsonify(catalog_sync.status())


@app.post("/api/catalog/sync/config")
def configure_catalog_sync():
    body = request.get_json(silent=True) or {}
    try:
        return jsonify(catalog_sync.configure(body.get("role"), body.get("host"), body.get("code")))
    except OSError:
        return jsonify(ok=False, msg="Chưa thể ghép hoặc lưu kết nối. Kiểm tra IP, mạng nội bộ và quyền ghi cài đặt."), 409


@app.post("/api/catalog/sync/pair")
def catalog_pair_code():
    return jsonify(ok=True, code=catalog_sync.issue_code())


@app.post("/api/catalog/sync/now")
def refresh_catalog_sync():
    catalog_sync.wake(manual=True)
    return jsonify(catalog_sync.status())


@app.get("/api/catalog/drugs")
def catalog_drugs():
    from catalog_store import search_catalog
    try:
        return jsonify(search_catalog(ROOT / "Mau tong.xlsx", request.args.get("q", "")))
    except FileNotFoundError:
        return jsonify(ok=False, msg="Không tìm thấy Mau tong.xlsx. Hãy kiểm tra thư mục PharmaDesk."), 404
    except PermissionError:
        return jsonify(ok=False, msg="Chưa đọc được mẫu tổng. Hãy đóng Mau tong.xlsx trong Excel rồi thử lại."), 409


@app.post("/api/catalog/drugs/add", defaults={"adding": True})
@app.post("/api/catalog/drugs", defaults={"adding": False})
def edit_catalog_drug(adding):
    from catalog_store import CatalogConflictError, add_catalog_drug, update_catalog_drug, _validated_edit_text
    global _slip_review
    if catalog_sync.role == "receive":
        return jsonify(ok=False, msg="Máy này chỉ nhận danh mục. Hãy thêm hoặc sửa thuốc trên máy chủ."), 403
    body = request.get_json(silent=True) or {}
    try:
        path = ROOT / "Mau tong.xlsx"
        if adding:
            fields = {}
            for key, label in (("code", "mã dược"), ("source_name", "tên gốc"), ("strength", "hàm lượng"),
                               ("unit", "đơn vị tính"), ("group", "phân nhóm"), ("name", "tên hiển thị")):
                value = body.get(key, "")
                optional = key in ("strength", "name") and isinstance(value, str) and not value.strip()
                fields[key] = "" if optional else _validated_edit_text(value, label)
            result = add_catalog_drug(path, body.get("revision"), **fields)
        else:
            result = update_catalog_drug(path, body.get("revision"), body.get("code"), body.get("name"),
                                         body.get("group"), body.get("name_runs"))
    except CatalogConflictError as exc:
        return jsonify(ok=False, msg=str(exc)), 409
    except (PermissionError, BlockingIOError):
        return jsonify(ok=False, msg="Chưa ghi được mẫu. Hãy đóng Mau tong.xlsx trong Excel và kiểm tra quyền ghi thư mục PharmaDesk rồi thử lại."), 409
    except OSError:
        return jsonify(ok=False, msg="Không lưu được mẫu tổng. Hãy kiểm tra dung lượng và quyền ghi thư mục rồi thử lại."), 409
    if result["changed"]:
        _slip_review = None
        _cached_report.cache_clear()
        _cached_metadata.cache_clear()
        if catalog_sync.role == "publish":
            catalog_sync.wake()
    return jsonify(ok=True, **result)


def export_reports(script):
    cs = Path(os.environ.get("SystemRoot", r"C:\Windows")) / "SysWOW64" / "cscript.exe"
    return sh([str(cs) if cs.exists() else "cscript", "//nologo", str(script)])


@app.post("/api/upload")
def upload():
    n = 0
    for f in request.files.getlist("files"):
        name = Path(f.filename).name
        ext = Path(name).suffix.lower()
        dest = RPT if ext == ".rpt" else XLS if ext in (".xls", ".xlsx") else None
        if dest:
            f.save(dest / name)
            n += 1
    return jsonify(saved=n)


@app.post("/api/slips/purge")
def purge_slips():
    global _slip_review
    body = request.get_json() or {}
    folder = slip_folder()
    if body.get("folder") != str(folder):
        return jsonify(ok=False, msg="Thư mục đã thay đổi. Hãy làm mới rồi thử lại."), 409
    exports = [ROOT / name for name in OUTPUT_NAMES.values()]
    exports.extend(merge_outputs.managed_reports(ROOT))
    files, directories, signature = slip_source.cleanup_plan(folder, ROOT.resolve(), CONFIG_DIR.resolve(), exports)
    if "signature" not in body:
        counts = {kind: list(files.values()).count(kind) for kind in ("rpt", "excel", "temp")}
        return jsonify(ok=True, signature=signature, counts=counts, paths=[str(p) for p in sorted(files)])
    if body["signature"] != signature:
        return jsonify(ok=False, msg="Danh sách tệp đã thay đổi. Hãy bấm Làm sạch để kiểm tra lại."), 409
    errors = []
    removed = 0
    # A failed Excel deletion can be retried while its matching source RPT still exists.
    for path in sorted(files, key=lambda p: files[p] == "rpt"):
        if files[path] == "rpt" and errors:
            break
        try:
            if path.resolve() != path:
                raise OSError("Đường dẫn đã thay đổi")
            path.unlink()
            removed += 1
        except OSError as exc:
            errors.append(f"{path}: {exc}")
    for directory in sorted(directories, key=lambda p: len(p.parts), reverse=True):
        try:
            if directory.resolve() == directory:
                directory.rmdir()
        except OSError as exc:
            errors.append(str(exc))
    _slip_review = None
    _cached_report.cache_clear()
    _cached_metadata.cache_clear()
    msg = f"Đã xóa {removed} tệp."
    if errors:
        msg += " Hãy đóng tệp đang mở rồi thử lại. " + "\n".join(errors)
    return jsonify(ok=not errors, msg=msg, removed=removed)


@app.post("/api/clear-rpt")
def clear_rpt():
    """Delete originals only in the separately confirmed source folder."""
    global _slip_review
    body = request.get_json(silent=True) or {}
    confirmed = body.get("folder")
    quick = body.get("quick") is True
    try:
        if quick:
            selected = str(slip_folder())
        else:
            cfg = json.loads(FOLDER_CONFIG.read_text(encoding="utf-8")) if FOLDER_CONFIG.exists() else {}
            selected = cfg.get("folder")
        if not selected or confirmed != selected:
            return jsonify(ok=False, msg="Thư mục nguồn chưa được chọn hoặc đã thay đổi. Hãy kiểm tra và xác nhận lại."), 409

        folder = Path(selected)
        resolved = folder.resolve(strict=True)
        app_root = ROOT.resolve()
        quick_input = quick and any(p == resolved or p in resolved.parents for p in (RPT.resolve(), XLS.resolve()))
        if (not resolved.is_dir() or resolved != folder or resolved == resolved.parent
                or resolved == app_root or (app_root in resolved.parents and not quick_input)
                or resolved == CONFIG_DIR.resolve() or CONFIG_DIR.resolve() in resolved.parents):
            return jsonify(ok=False, msg="Thư mục nguồn không hợp lệ. Hãy chọn lại thư mục chứa phiếu gốc."), 400

        def fail_scan(exc):
            raise exc

        originals = []
        for directory, subfolders, filenames in os.walk(resolved, onerror=fail_scan):
            parent = Path(directory)
            for name in subfolders[:]:
                child = parent / name
                # Exclude symlinks and Windows junctions, and skip app files.
                if child in (app_root, CONFIG_DIR.resolve()) or child.is_symlink() or child.resolve() != child:
                    subfolders.remove(name)
            for name in filenames:
                item = parent / name
                if (item.suffix.lower() == ".rpt" and not name.startswith("~$")
                        and not item.is_symlink() and item.is_file()):
                    originals.append(item)
    except (OSError, ValueError) as exc:
        return jsonify(ok=False, msg=f"Không đọc được thư mục nguồn: {exc}"), 400

    removed_source = 0
    errors = []
    for item in originals:
        try:
            if item.is_symlink() or item.resolve() != item:
                raise OSError("Đường dẫn đã thay đổi trong lúc làm sạch.")
            item.unlink()
            removed_source += 1
        except OSError as exc:
            errors.append(f"{item.relative_to(resolved)}: {exc}")

    if errors:
        return jsonify(ok=False, removed_source=removed_source, errors=errors,
                       msg="Có file RPT gốc chưa xóa được. Hãy đóng file đang mở rồi thử lại.")

    if quick:
        _slip_review = None
        return jsonify(ok=True, msg=f"Đã xóa {removed_source} tệp RPT gốc.")
    result = clean_staging()
    return jsonify(ok=result["ok"], removed_source=removed_source,
                   removed_staging=result["removed"]["rpt"], removed_xls=result["removed"]["xls"],
                   errors=result["errors"], msg=f"Đã xóa {removed_source} file RPT gốc trong {folder}.")


@app.post("/api/remove")
def remove():
    d = request.get_json()
    folder, exts = (RPT, {".rpt"}) if d.get("kind") == "rpt" else (XLS, {".xls", ".xlsx"})
    names = [Path(d["name"]).name] if d.get("name") else [i["name"] for i in listing(folder, exts)]
    for n in names:
        (folder / n).unlink(missing_ok=True)
    return jsonify(ok=True)


@app.post("/api/run")
def run():
    if not LOCK.acquire(blocking=False):
        return jsonify(ok=False, log="Đang xử lý, vui lòng chờ...")
    try:
        d = request.get_json()
        log = ""
        if d.get("export", True):
            export_t0 = time.perf_counter()
            if not IS_WIN:
                return jsonify(ok=False, log="Bước xuất RPT chỉ chạy trên Windows có Crystal Reports. "
                                             "Hãy bật 'Chỉ gộp' và dùng file .xls đã xuất.")
            code, out = export_reports(ROOT / "Xuat_RPT_sang_XLS.vbs")
            log += "== BƯỚC 1: XUẤT RPT -> XLS ==\n" + out + "\n"
            log += f"\n[TIME] Thoi gian xuat RPT: {time.perf_counter()-export_t0:.2f}s\n"
            if code:
                return jsonify(ok=False, log=log)
        merge_t0 = time.perf_counter()
        mode, out = merge()
        log += "== BƯỚC 2: GỘP & SẮP XẾP A-Z ==\n" + out
        log += f"\n[TIME] Thoi gian gop Excel: {time.perf_counter()-merge_t0:.2f}s\n"
        return jsonify(ok=mode is not None, mode=mode, log=log)
    finally:
        LOCK.release()


def report_revision(mode, stat):
    # Atomic replacements can have identical sizes and Windows timestamps.
    # Path.stat() also provides the underlying file ID on Windows.
    return f"{mode}-{stat.st_mtime_ns}-{stat.st_size}-{stat.st_ino}"


def _read_report_data(fp):
    import openpyxl
    wb = openpyxl.load_workbook(fp, data_only=True, read_only=True)
    try:
        rows = wb["In"].iter_rows(max_col=6, values_only=True)
        title = next(rows, (None,))[0]
        subtitle = next(rows, (None,))[0]
        next(rows, None)  # column headers
        items = [{"group": r[0], "code": r[1], "name": str(r[2] if r[2] is not None else "").strip(),
                  "qty": r[3], "unit": r[4], "amount": r[5]} for r in rows if r[1]]
        return {"title": title, "sub": subtitle, "items": items}
    finally:
        wb.close()


@lru_cache(maxsize=2)
def _cached_report(path, revision):
    # One entry per recent revision. Concurrent invalidation cannot remove a
    # caller's local result between a cache hit and constructing its response.
    return _read_report_data(path)


def read_result(mode):
    fp = OUTS[mode]
    if not available_report(fp):
        return {"items": []}
    try:
        st = fp.stat()
        revision = report_revision(mode, st)
        report = _cached_report(fp, revision)
    except FileNotFoundError:
        return {"items": []}
    return {"mode": mode, "filename": fp.name, "revision": revision, "mtime": st.st_mtime, **expiry_info(fp), **report}


@app.get("/api/result")
def result():
    report = read_result(result_mode())
    if report.get("revision"):
        try:
            saved = json.loads((CONFIG_DIR / f"MergeSummary-{report['mode']}.json").read_text(encoding="utf-8"))
            # Summaries from previous versions predate the file ID suffix.
            revision = report["revision"]
            if isinstance(saved, dict) and saved.get("revision") in (revision, revision.rsplit("-", 1)[0]):
                report["merge_summary"] = saved["summary"]
        except (OSError, ValueError, KeyError):
            pass
    review = _slip_review
    if request.args.get("preview") and review and review["revision"] == report.get("revision"):
        report["preview"] = review["preview"]
    return jsonify(report)


@app.get("/api/download")
def download():
    mode = result_mode()
    fp = OUTS[mode]
    if not available_report(fp):
        return jsonify(ok=False, msg="Chưa có file kết quả."), 404
    expected = request.args.get("revision")
    if expected and expected != report_revision(mode, fp.stat()):
        return jsonify(ok=False, msg="Kết quả đã thay đổi. Hãy xem lại phiếu mới nhất rồi tải Excel."), 409
    return send_file(fp, as_attachment=True)


_macro_lock = threading.Lock()
_macro_process = None
_macro_folder = None


@app.post("/api/launch-phieu-macro")
def launch_phieu_macro():
    global _macro_process, _macro_folder
    if not IS_WIN:
        return jsonify(ok=False, msg="Ngủ xuất phiếu chạy trên máy Windows có FPT.eHospital."), 400
    tool = ROOT / "tools" / "PharmaAutoPhieu" / "PharmaAutoPhieu_Macro.exe"
    with _macro_lock:
        if _macro_process is not None and _macro_process.poll() is None:
            return jsonify(ok=True, msg=f"Macro đang mở. Thư mục RPT của phiên này: {_macro_folder}")
        if not tool.is_file() or not tool.with_name("OpenMcdf.dll").is_file():
            return jsonify(ok=False, msg="Thiếu bộ Ngủ xuất phiếu. Hãy dùng trọn thư mục PharmaDesk."), 503
        folder = slip_folder()
        try:
            _macro_process = subprocess.Popen(
                [str(tool.resolve())], cwd=tool.parent,
                env={**os.environ, "PHARMADESK_RPT_FOLDER": str(folder)},
            )
        except OSError as exc:
            return jsonify(ok=False, msg=f"Windows chưa mở được macro: {exc}"), 503
        _macro_folder = folder
    return jsonify(ok=True, msg="Đã mở Ngủ xuất phiếu. Chọn chế độ trong cửa sổ macro.")


@app.post("/api/quit")
def quit_app():
    threading.Timer(0.3, lambda: os._exit(0)).start()
    return jsonify(ok=True)


@app.post("/api/open")
def open_excel():
    mode = result_mode()
    fp = OUTS[mode]
    if not available_report(fp):
        return jsonify(ok=False, msg="Chưa có tệp kết quả. Hãy bấm Tổng hợp trước.")
    expected = (request.get_json(silent=True) or {}).get("revision")
    if expected and expected != report_revision(mode, fp.stat()):
        return jsonify(ok=False, msg="Tệp kết quả đã thay đổi. Hãy xem kết quả gần nhất rồi mở Excel."), 409
    if not IS_WIN:
        return jsonify(ok=False, msg="Chỉ mở được bằng Excel trên Windows. Hãy dùng nút Tải Excel.")
    try:
        os.startfile(str(fp))
    except OSError:
        return jsonify(ok=False, msg="Windows chưa mở được tệp. Hãy kiểm tra ứng dụng mở tệp .xlsx hoặc chọn Tải Excel.")
    return jsonify(ok=True)


def cleanup_expired_reports():
    """Run under the same lock as merges, catalog reviews and manual purges."""
    global _slip_review
    retry = merge_outputs.cleanup(ROOT)
    if _slip_review and not available_report(OUTS[_slip_review["mode"]]):
        _slip_review = None
        _cached_report.cache_clear()
    return retry


def daily_report_cleanup():
    # Local calendar days, including machines that resume after midnight.
    last_cleaned = None
    while True:
        current = merge_outputs.today()
        if current != last_cleaned:
            with LOCK:
                try:
                    if not cleanup_expired_reports():
                        last_cleaned = current
                except Exception:
                    app.logger.exception("Không dọn được phiếu tổng hợp cũ.")
        time.sleep(60)


if __name__ == "__main__":
    import socket, json

    if PACKAGED_WINDOWS:
        windows_updates.mark_running()

    # Khi đóng gói --noconsole, lưu nhật ký vào Logs thay vì hiện cửa sổ đen.
    LOG_DIR = ROOT / "Logs"
    LOG_DIR.mkdir(exist_ok=True)
    LOG_FILE = LOG_DIR / "PhanMemBoiHoan.log"
    _log_stream = open(LOG_FILE, "a", encoding="utf-8", buffering=1)
    sys.stdout = _log_stream
    sys.stderr = _log_stream

    print()
    print("=" * 60)
    print(f"Khoi dong Phan mem Boi hoan {VERSION}")

    def free(pt):
        s = socket.socket()
        ok = s.connect_ex(("127.0.0.1", pt)) != 0
        s.close()
        return ok

    port = 5173
    if not free(port):
        base = f"http://127.0.0.1:{port}"
        import urllib.request
        try:
            with urllib.request.urlopen(base + "/api/version", timeout=1.5) as r:
                same = json.load(r).get("v") == VERSION
        except Exception:
            same = False
        if same:  # đã chạy đúng bản này: chỉ mở lại trang
            webbrowser.open(base)
            sys.exit()
        try:  # bản cũ đang chạy: yêu cầu nó thoát để thay bằng bản mới
            urllib.request.urlopen(urllib.request.Request(base + "/api/quit", method="POST"), timeout=2)
        except Exception:
            pass
        for _ in range(30):
            if free(port):
                break
            time.sleep(0.1)
        while not free(port) and port < 5183:  # bản quá cũ không tự thoát được: dùng cổng khác
            port += 1
    url = f"http://127.0.0.1:{port}"
    from werkzeug.serving import make_server
    srv = make_server("127.0.0.1", port, app, threaded=True)  # đã lắng nghe: trình duyệt mở được ngay
    # Nạp thư viện nặng khi phần mềm đang rảnh, không tranh tài nguyên với Crystal Reports ở bước 3.
    threading.Timer(1.5, lambda: threading.Thread(target=_warm, daemon=True).start()).start()
    catalog_sync.start()
    threading.Thread(target=daily_report_cleanup, name="PharmaDesk-ReportCleanup", daemon=True).start()
    threading.Thread(target=webbrowser.open, args=(url,), daemon=True).start()
    age = _proc_age()
    extra = (f" | TU LUC MO EXE: {age:.2f}s (Python/exe khoi dong truoc app.py: {_AGE0:.2f}s)"
             if age is not None and _AGE0 is not None else "")
    print(f"Phan mem {VERSION} san sang sau {time.perf_counter() - _T0:.2f}s{extra} tai {url}")
    srv.serve_forever()

