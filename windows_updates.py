"""Check the Windows release channel and open a verified per-user installer."""

import hashlib
import json
import os
from pathlib import Path
import re
import shutil
import subprocess
import tempfile
import threading

REPO = "nhatlong12311/pharmadesk-goc"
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


def github_api(endpoint, *, output=None):
    cli = shutil.which("gh.exe")
    if not cli:
        raise ValueError("Để cập nhật trong ứng dụng, cài GitHub CLI rồi chạy gh auth login. Bạn cũng có thể tải bộ cài bằng trình duyệt.")
    args = [cli, "api", "--hostname", "github.com", f"repos/{REPO}/{endpoint}"]
    if output is not None:
        args.extend(["-H", "Accept: application/octet-stream"])
    try:
        result = subprocess.run(
            args, stdin=subprocess.DEVNULL, stdout=output or subprocess.PIPE,
            stderr=subprocess.DEVNULL, check=True, timeout=600 if output else 15,
            creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
            env={**os.environ, "GH_PROMPT_DISABLED": "1"},
        )
    except (OSError, subprocess.SubprocessError) as exc:
        raise ValueError("Chưa tải được bản phát hành. Kiểm tra Internet và tài khoản gh auth login có quyền đọc pharmadesk-goc, hoặc mở trang phát hành.") from exc
    if output is None:
        return json.loads(result.stdout)


def installer_release(release):
    if release.get("draft") or release.get("prerelease"):
        return None
    tag = release.get("tag_name", "")
    version = tag.removeprefix("windows-")
    if tag == version or not version_parts(version):
        return None
    for asset in release.get("assets", []):
        if asset.get("name") == ASSET and asset.get("state") == "uploaded":
            digest = asset.get("digest") or ""
            if (not re.fullmatch(r"sha256:[0-9a-f]{64}", digest)
                    or type(asset.get("id")) is not int or asset["id"] <= 0
                    or type(asset.get("size")) is not int or asset["size"] <= 0):
                raise ValueError("GitHub chưa cung cấp đủ thông tin để kiểm tra bộ cài. Hãy thử lại sau.")
            return version, asset
    return None


def latest_release():
    # Legacy release tags coexist with the Windows builds. Skip tags without an installer.
    page = 1
    while True:
        releases = github_api(f"releases?per_page=30&page={page}")
        for release in releases:
            match = installer_release(release)
            if match:
                return match
        if len(releases) < 30:
            raise ValueError("Chưa có bản Windows đã đóng gói trên GitHub.")
        page += 1


def download_and_open(root, cache, expected):
    if not _install_lock.acquire(blocking=False):
        raise ValueError("PharmaDesk đang chuẩn bị bộ cài. Vui lòng chờ.")
    try:
        version, asset = latest_release()
        if expected != version or version_parts(version) <= version_parts(installed_version(root)):
            raise ValueError("Phiên bản đã thay đổi. Hãy kiểm tra cập nhật lại.")
        cache.mkdir(parents=True, exist_ok=True)
        installer = cache / f"PharmaDesk-Setup-{version}.exe"
        fd, name = tempfile.mkstemp(suffix=".part", dir=cache)
        temp = Path(name)
        try:
            with os.fdopen(fd, "wb") as stream:
                github_api(f"releases/assets/{asset['id']}", output=stream)
            with temp.open("rb") as stream:
                if (temp.stat().st_size != asset["size"] or
                        "sha256:" + hashlib.file_digest(stream, "sha256").hexdigest() != asset["digest"]):
                    raise ValueError("Bộ cài tải về không khớp SHA-256 hoặc kích thước trên GitHub. Hãy tải lại.")
            os.replace(temp, installer)
            subprocess.Popen([str(installer), "/NORESTART", f"/DIR={root}"], cwd=cache,
                             stdin=subprocess.DEVNULL, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
        finally:
            temp.unlink(missing_ok=True)
        for older in cache.glob("PharmaDesk-Setup-*.exe"):
            if older != installer and version_parts(older.stem.removeprefix("PharmaDesk-Setup-")):
                try:
                    older.unlink()
                except OSError:
                    pass
    finally:
        _install_lock.release()


def mark_running():
    # Inno Setup waits for the user to finish work and exit before replacing files.
    import ctypes
    from ctypes import wintypes
    create_mutex = ctypes.windll.kernel32.CreateMutexW
    create_mutex.argtypes = [ctypes.c_void_p, wintypes.BOOL, wintypes.LPCWSTR]
    create_mutex.restype = wintypes.HANDLE
    if not create_mutex(None, False, r"Local\PharmaDesk.Goc.Running"):
        raise ctypes.WinError()
