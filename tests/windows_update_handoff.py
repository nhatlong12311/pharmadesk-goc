"""CI upgrade probe using an offline copy of the actual Windows installer."""
import hashlib
import io
import json
import os
from pathlib import Path
import re
import subprocess
import sys
import time
from urllib.error import URLError
from urllib.request import Request, urlopen

BASE = "http://127.0.0.1:5173"


def worker(dest, installer, version):
    sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
    import app
    import windows_updates as updates
    from werkzeug.serving import make_server

    manifest = json.dumps({"version": version, "size": installer.stat().st_size,
                           "sha256": hashlib.sha256(installer.read_bytes()).hexdigest()}).encode()
    def offline(url, timeout):
        if url.endswith("/windows-update.json"):
            return io.BytesIO(manifest)
        if url == f"{updates.RELEASES}/download/windows-{version}/{updates.ASSET}":
            return installer.open("rb")
        raise AssertionError(url)

    updates.open_release_url = offline
    app.PACKAGED_WINDOWS = True
    app.ROOT = dest
    app.VERSION = "V" + updates.installed_version(dest)
    app.CONFIG_DIR = Path(os.environ["RUNNER_TEMP"]) / "UpdateProbe" / "Config"
    updates.mark_running()
    make_server("127.0.0.1", 5173, app.app, threaded=True).serve_forever()


def wait_version(version):
    deadline = time.monotonic() + 90
    while time.monotonic() < deadline:
        try:
            with urlopen(BASE + "/api/version", timeout=2) as response:
                if json.load(response)["v"] == "V" + version:
                    return
        except (OSError, URLError):
            pass
        time.sleep(.2)
    raise RuntimeError("Did not start PharmaDesk " + version)


def post(path, data):
    with urlopen(BASE, timeout=3) as page:
        token = re.search(r"sessionToken='([^']+)'", page.read().decode()).group(1)
    req = Request(BASE + path, data=json.dumps(data).encode(),
                  headers={"X-PharmaDesk-Token": token, "Content-Type": "application/json"})
    with urlopen(req, timeout=120) as result:
        assert json.load(result)["ok"]


def verify(dest, installer, version):
    old = "4.2.53"
    (dest / "windows-version.txt").write_text(old, encoding="ascii")
    process = subprocess.Popen([sys.executable, __file__, "--worker", dest, installer, version])
    try:
        wait_version(old)
        post("/api/updates/install", {"version": version})
        assert process.wait(timeout=15) == 0
        wait_version(version)
        post("/api/quit", {})
        assert (dest / "Mau tong.xlsx").read_bytes() == b"local catalog"
        assert (dest / "RPT/test.rpt").read_bytes() == b"local slip"
    finally:
        if process.poll() is None:
            process.kill()
            process.wait()


if __name__ == "__main__":
    mode, dest, installer, version = sys.argv[1:]
    (worker if mode == "--worker" else verify)(Path(dest).resolve(), Path(installer).resolve(), version)
