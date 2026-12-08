"""Check the Windows release channel and open a verified per-user installer."""

import hashlib
import json
import os
from pathlib import Path
import re
import secrets
import subprocess
import tempfile
import threading
import time
from http.client import HTTPException
from urllib.parse import urlsplit
from urllib.request import HTTPRedirectHandler, Request, build_opener

RELEASES = "https://github.com/nhatlong12311/pharmadesk-updates/releases"
ASSET = "PharmaDesk-Setup.exe"
VERSION_FILE = "windows-version.txt"
_install_lock = threading.Lock()


def version_parts(value):
    if isinstance(value, str) and re.fullmatch(r"[0-9]{1,6}(?:\.[0-9]{1,6}){2}", value):
        return tuple(map(int, value.split(".")))
    return ()


def installed_version(root):
    try:
        version = (root / VERSION_FILE).read_text(encoding="ascii").strip()
        if version_parts(version):
            return version
    except (OSError, UnicodeError):
        pass
    return ""  # Portable builds made before the release channel have no marker.


class HTTPSRedirect(HTTPRedirectHandler):
    def redirect_request(self, req, fp, code, msg, headers, newurl):
        if urlsplit(newurl).scheme.lower() != "https":
            raise ValueError("Kênh cập nhật yêu cầu kết nối HTTPS.")
        return super().redirect_request(req, fp, code, msg, headers, newurl)


def open_release_url(url, timeout):
    request = Request(url, headers={"User-Agent": "PharmaDesk-Updater"})
    return build_opener(HTTPSRedirect()).open(request, timeout=timeout)


def latest_release():
    try:
        with open_release_url(RELEASES + "/latest/download/windows-update.json", 8) as response:
            raw = response.read(4097)
        if len(raw) > 4096:
            raise ValueError
        data = json.loads(raw)
        if not isinstance(data, dict):
            raise ValueError
        version, size, digest = data.get("version"), data.get("size"), data.get("sha256")
        if (not version_parts(version) or type(size) is not int or size <= 0
                or not isinstance(digest, str) or not re.fullmatch(r"[0-9a-f]{64}", digest)):
            raise ValueError
        return version, data
    except (OSError, HTTPException) as exc:
        raise ValueError("Chưa kết nối được kênh cập nhật. Bạn vẫn có thể làm việc và kiểm tra lại sau.") from exc
    except ValueError as exc:
        raise ValueError("Thông tin bộ cài trên kênh phát hành chưa hợp lệ. Hãy thử lại sau.") from exc


def download_installer(version, asset, output):
    digest = hashlib.sha256()
    size = 0
    try:
        with open_release_url(f"{RELEASES}/download/windows-{version}/{ASSET}", 30) as response:
            while chunk := response.read(256 * 1024):
                size += len(chunk)
                if size > asset["size"]:
                    raise ValueError("Bộ cài vượt quá kích thước đã công bố. Hãy tải lại.")
                output.write(chunk)
                digest.update(chunk)
    except (OSError, HTTPException) as exc:
        raise ValueError("Chưa tải xong bộ cài. Kiểm tra kết nối Internet và dung lượng trống rồi thử lại.") from exc
    if size != asset["size"] or digest.hexdigest() != asset["sha256"]:
        raise ValueError("Bộ cài tải về không khớp SHA-256 hoặc kích thước đã công bố. Hãy tải lại.")


def cached_installer_matches(installer, asset):
    try:
        with installer.open("rb") as stream:
            return (os.fstat(stream.fileno()).st_size == asset["size"]
                    and hashlib.file_digest(stream, "sha256").hexdigest() == asset["sha256"])
    except OSError:
        return False


def macro_running():
    import pywintypes
    import win32event

    try:
        handle = win32event.OpenMutex(0x00100000, False, r"Local\PharmaAutoPhieu.Desktop.v1")
    except pywintypes.error as exc:
        if exc.winerror == 2:  # ERROR_FILE_NOT_FOUND
            return False
        raise
    handle.Close()
    return True


def launch_verified_installer(installer, root):
    import win32event

    nonce = secrets.token_hex(16)
    ready = win32event.CreateEvent(None, True, False, r"Local\PharmaDesk.Update." + nonce)
    try:
        process = subprocess.Popen(
            [str(installer), "/SILENT", "/NORESTART", f"/DIR={root}", "/PDUPDATE=" + nonce],
            cwd=installer.parent, env={**os.environ, "PYINSTALLER_RESET_ENVIRONMENT": "1"},
            stdin=subprocess.DEVNULL, stdout=subprocess.DEVNULL,
            stderr=subprocess.DEVNULL,
        )
        deadline = time.monotonic() + 90
        while time.monotonic() < deadline:
            if win32event.WaitForSingleObject(ready, 150) == win32event.WAIT_OBJECT_0:
                return
            if process.poll() is not None:
                break
        raise ValueError("Bộ cài chưa sẵn sàng. PharmaDesk vẫn đang mở. Bạn có thể thử lại.")
    finally:
        ready.Close()


def download_and_open(root, cache, expected):
    if not _install_lock.acquire(blocking=False):
        raise ValueError("PharmaDesk đang chuẩn bị bộ cài. Vui lòng chờ.")
    try:
        version, asset = latest_release()
        if expected != version or version_parts(version) <= version_parts(installed_version(root)):
            raise ValueError("Phiên bản đã thay đổi. Hãy kiểm tra cập nhật lại.")
        cache.mkdir(parents=True, exist_ok=True)
        installer = cache / f"PharmaDesk-Setup-{version}.exe"
        if not cached_installer_matches(installer, asset):
            fd, name = tempfile.mkstemp(suffix=".part", dir=cache)
            temp = Path(name)
            try:
                with os.fdopen(fd, "wb") as stream:
                    download_installer(version, asset, stream)
                os.replace(temp, installer)
            finally:
                temp.unlink(missing_ok=True)
        launch_verified_installer(installer, root)
        for older in cache.glob("PharmaDesk-Setup-*.exe"):
            if older != installer and version_parts(older.stem.removeprefix("PharmaDesk-Setup-")):
                try:
                    older.unlink()
                except OSError:
                    pass
    finally:
        _install_lock.release()


def mark_running():
    # Inno Setup waits for this process to release its files before installation.
    import ctypes
    from ctypes import wintypes
    create_mutex = ctypes.windll.kernel32.CreateMutexW
    create_mutex.argtypes = [ctypes.c_void_p, wintypes.BOOL, wintypes.LPCWSTR]
    create_mutex.restype = wintypes.HANDLE
    if not create_mutex(None, False, r"Local\PharmaDesk.Goc.Running"):
        raise ctypes.WinError()
