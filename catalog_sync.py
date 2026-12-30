"""One-way sharing of catalog rows and display settings over the paired LAN."""
import hashlib
import json
import logging
import re
import secrets
import threading
import time
from datetime import datetime
from pathlib import Path

from common import atomic_write_json
from windows_updates import version_parts

PUBLISH_INTERVAL = 30
# Sample only the local clock. Desktops need not all connect at second zero.
CLOCK_RECHECK_SECONDS = 30
RECEIVE_HOURS = (8, 15)
MAX_BYTES = 8 * 1024 * 1024
log = logging.getLogger(__name__)


def _local_now():
    return datetime.now()


def _digest(data):
    return hashlib.sha256(data).hexdigest()


def _identity(item):
    # Verify newly fetched rows against the index. Existing rows match by code.
    fields = [item[key] for key in ("source_name", "strength", "unit")]
    return _digest(json.dumps(fields, ensure_ascii=False).encode())


def build_snapshot(path):
    from catalog_store import export_catalog
    revision, catalog = export_catalog(path)
    settings, extended, rows = [], [], {}
    for code, item in catalog.items():
        # Match the editor and printed slips: the last Sheet2 row wins. Publish
        # the effective values, including auto-generated names and default groups.
        entry = {"code": code, "identity": _identity(item), "group": item["group"]}
        if item["name"]:
            entry.update(name=item["name"], name_runs=item["name_runs"])
        # Older receivers reject the entire batch on long Excel values or a
        # missing original name. They can still process the regular entries.
        needs_extension = not item["source_name"] or max(len(code), len(item["group"]), len(item["name"])) > 255
        (extended if needs_extension else settings).append(entry)
        rows[code] = {k: item[k] for k in ("source_name", "strength", "unit", "source_runs", "strength_runs")
                      if k in item}
    # Presence of unassigned advertises row lookup to existing clients.
    doc = {"schema": 1, "settings": settings, "skipped": [], "unassigned": []}
    if extended:
        doc["extended"] = extended
    payload = json.dumps(doc, ensure_ascii=False, separators=(",", ":")).encode()
    if len(payload) > MAX_BYTES:
        raise ValueError("Danh mục vượt quá giới hạn đồng bộ 8 MB.")
    return revision, payload, [], rows


def plan_changes(path, payload):
    from catalog_store import export_catalog, _validated_edits
    if len(payload) > MAX_BYTES:
        raise ValueError("Gói danh mục quá lớn.")
    doc = json.loads(payload)
    if (not isinstance(doc, dict) or doc.get("schema") != 1
            or not isinstance(doc.get("settings"), list) or not isinstance(doc.get("skipped"), list)
            or not isinstance(doc.get("unassigned", []), list) or not isinstance(doc.get("extended", []), list)
            or any(not isinstance(code, str) for code in doc["skipped"])):
        raise ValueError("Gói danh mục không đúng phiên bản.")
    skipped = list(doc["skipped"])
    seen = set(skipped)
    revision, catalog = export_catalog(path)
    edits, missing = [], {}
    settings = doc["settings"] + doc.get("extended", [])
    for index, entry in enumerate(settings + doc.get("unassigned", [])):
        plain = index >= len(settings)
        if (not isinstance(entry, dict) or (plain and set(entry) != {"code", "identity"}) or
                (not plain and set(entry) not in (
                    {"code", "identity", "group"}, {"code", "identity", "name", "name_runs"},
                    {"code", "identity", "group", "name", "name_runs"}))):
            raise ValueError("Thiếu thông tin nhận diện thuốc.")
        code = entry["code"]
        if (not isinstance(code, str) or code in seen or not 1 <= len(code) <= 32767
                or code != code.strip() or not isinstance(entry["identity"], str)
                or not re.fullmatch(r"[0-9a-f]{64}", entry["identity"])):
            raise ValueError("Mã thuốc trùng hoặc không hợp lệ.")
        seen.add(code)
        item = catalog.get(code)
        if item is None:
            if "unassigned" in doc:
                missing[code] = entry
            else:
                skipped.append(code)  # Legacy publisher cannot supply the new row.
            continue
        edit = {"code": code}
        if "group" in entry and (item["groups_differ"] or entry["group"] != item["group"]):
            edit["group"] = entry["group"]
        if "name" in entry and (item["names_differ"] or entry["name"] != item["name"] or
                                entry["name_runs"] != list(map(list, item["name_runs"]))):
            edit.update(name=entry["name"], name_runs=entry["name_runs"])
        if len(edit) > 1:
            edits.append(edit)
    _validated_edits(edits, sync=True)
    return revision, edits, skipped, missing


def _code_batches(codes, limit):
    """Stay within both the HTTPS row limit and the 512 KiB JSON request limit."""
    batch, size = [], 0
    for code in codes:
        # json.dumps(list, ensure_ascii=False) uses two bytes for each separator
        # and two for the surrounding brackets.
        length = len(json.dumps(code, ensure_ascii=False).encode()) + 2
        if batch and (len(batch) == limit or size + length > 512 * 1024):
            yield batch
            batch, size = [], 0
        batch.append(code)
        size += length
    if batch:
        yield batch


def fetch_additions(peer, digest, missing):
    """Fetch only missing codes. Abort the whole batch if the server changed mid-read."""
    from catalog_lan import pull, ROW_BATCH
    from catalog_store import _validated_drug
    additions = []
    size = 0
    for batch in _code_batches(missing, ROW_BATCH):
        data = pull(peer, digest, codes=batch)
        size += len(data)
        if size > MAX_BYTES:
            raise ValueError("Thông tin thuốc mới vượt quá 8 MB.")
        rows = json.loads(data)
        if not isinstance(rows, dict) or rows.keys() != set(batch):
            raise ValueError("Danh sách thuốc mới không khớp. Hãy bấm Đồng bộ ngay hoặc chờ lần kiểm tra tiếp theo.")
        for code in batch:
            entry, row = missing[code], rows[code]
            _validated_drug(row, sync=True)
            if _identity(row) != entry["identity"]:
                raise ValueError("Thông tin nhận diện thuốc mới không khớp. Hãy kiểm tra lại danh mục máy chủ.")
            additions.append(dict(new=row, **{k: v for k, v in entry.items() if k != "identity"}))
    return additions


class CatalogSync:
    """One worker per desktop app. Network requests never hold a report lock."""

    def __init__(self, template, config_dir, apply, *, version=""):
        self.template = Path(template)
        self.folder = Path(config_dir)
        self.config = self.folder / "connection.json"
        self.apply = apply
        self._version = version
        self._mutex = threading.Lock()
        self._event = threading.Event()
        self._manual = threading.Event()
        self._pending = None
        self._worker = None
        self._server = None
        self._snapshot = None
        self._settings = {"role": "off"}
        self._revision = self._etag = ""
        self._status = dict(msg="Danh mục đang lưu riêng trên máy này.", tone="ok", applied=0,
                            skipped=[], skipped_count=0, addresses=[], last_success="")

    @property
    def role(self):
        return self._settings["role"]

    def status(self):
        settings = self._settings
        return dict(self._status, ok=True, role=settings["role"], host=settings.get("host", ""))

    def _note(self, msg, tone="waiting", **fields):
        self._status = dict(self._status, msg=msg, tone=tone, **fields)

    def _success(self, msg, skipped=None, **fields):
        if skipped is not None:
            fields.update(skipped=skipped[:25], skipped_count=len(skipped))
        self._note(msg, "ok", last_success=time.strftime("%H:%M %d/%m/%Y"), **fields)

    def start(self):
        """Restore only an explicit opt-in. A damaged local file must not enable publishing."""
        if self.config.is_file():
            try:
                settings = json.loads(self.config.read_bytes())
                role = settings["role"]
                required = {"off": (), "publish": ("token",),
                            "receive": ("host", "token", "fingerprint")}[role]
                if not all(isinstance(settings[k], str) and settings[k] for k in required):
                    raise ValueError
                if role == "receive" and "last_check" in settings:
                    datetime.strptime(settings["last_check"], "%Y-%m-%dT%H")
                self._settings = settings
            except (KeyError, TypeError, ValueError, OSError):
                self._note("Chưa đọc được cài đặt đồng bộ. Hãy thiết lập lại.", "error")
        if self.role == "receive" and self._upgrade_due():
            self._note("Đang đồng bộ danh mục sau khi cập nhật PharmaDesk…")
        elif self.role == "receive":
            self._note("Đã ghép máy. Chờ lần kiểm tra lúc 08:00 hoặc 15:00.", "ok")
        elif self.role == "publish":
            self._note("Đang kết nối lại…")
        self._worker = threading.Thread(target=self._run, name="PharmaDesk-Catalog", daemon=True)
        self._worker.start()
        self.wake()

    def _serve(self, token):
        from catalog_lan import Server
        server = Server(self.folder, token, lambda: self._snapshot)
        try:
            server.start()
        except OSError as exc:
            raise ValueError("Chưa mở được máy chủ. Kiểm tra cổng 5188 và quyền dùng mạng riêng.") from exc
        return server

    def configure(self, role, host="", code=""):
        if role not in ("off", "publish", "receive"):
            raise ValueError("Hãy chọn cách đồng bộ.")
        with self._mutex:
            if role == "publish" and self.role == role:
                self.wake()
                return self.status()
            settings = {"role": role}
            new_server = None
            if role == "receive":
                from catalog_lan import pair
                if not isinstance(host, str) or not isinstance(code, str):
                    raise ValueError("Hãy nhập IP và mã ghép.")
                settings.update(pair(host.strip(), code.strip()))
                # Pairing already triggers an immediate check on this version.
                if version_parts(self._version):
                    settings["last_version"] = self._version
            elif role == "publish":
                settings["token"] = secrets.token_urlsafe(32)
                new_server = self._serve(settings["token"])
            try:
                atomic_write_json(self.config, settings)
            except OSError:
                if new_server:
                    new_server.stop()
                raise
            if self._server:
                self._server.stop()
            self._server = new_server
            self._settings = settings
            self._snapshot = None
            self._pending = None
            self._manual.clear()
            self._revision = self._etag = ""
            self._note("Đang chuẩn bị đồng bộ…" if role != "off" else "Đã tắt đồng bộ. Dữ liệu trên máy được giữ nguyên.",
                       "waiting" if role != "off" else "ok", addresses=[], skipped=[], skipped_count=0, last_success="")
            self.wake(manual=role == "receive")
            return self.status()

    def issue_code(self):
        with self._mutex:
            if self.role != "publish" or not self._server:
                raise ValueError("Hãy bật máy chủ và chờ kết nối sẵn sàng.")
            return self._server.issue_code()

    def wake(self, *, manual=False):
        # Pairing and "Đồng bộ ngay" are independent of automatic checks.
        if manual:
            self._manual.set()
        self._event.set()

    def _run(self):
        timeout = {"publish": PUBLISH_INTERVAL, "receive": CLOCK_RECHECK_SECONDS, "off": None}
        while True:
            self._event.wait(timeout[self.role])
            self._event.clear()
            self.tick()

    def _upgrade_due(self):
        # Pre-4.4.1 pairings have no marker. Treat them as a first upgrade.
        return version_parts(self._version) > version_parts(self._settings.get("last_version"))

    def _receive_due(self):
        manual = self._manual.is_set()
        if manual:
            self._manual.clear()
        changes = {}
        if self._upgrade_due():
            changes["last_version"] = self._version
        now = _local_now()
        # After startup or sleep, only the latest elapsed slot today matters.
        # One pull includes every change, even when both checks were missed.
        hour = next((h for h in reversed(RECEIVE_HOURS) if h <= now.hour), None)
        if hour is not None:
            slot = now.replace(hour=hour).isoformat(timespec="hours")
            previous = self._settings.get("last_check", "")
            if previous[:10] != slot[:10] or slot > previous:
                changes["last_check"] = slot
        if not changes:
            return manual
        # One pull covers both an upgrade and any due slot. Persist the attempt
        # before network I/O so restarting offline cannot repeat the check.
        settings = dict(self._settings, **changes)
        try:
            atomic_write_json(self.config, settings)
        except OSError:
            if not manual:
                self._note("Không lưu được lần kiểm tra. Hãy kiểm tra quyền ghi cài đặt.", "error")
                return False
        self._settings = settings
        return True

    def tick(self):
        with self._mutex:
            if self.role == "off":
                return
            try:
                if self.role == "publish":
                    self._publish()
                elif self._receive_due():
                    self._receive()
                elif self._pending:
                    self._apply_pending()
            except PermissionError:
                self._note("Chưa ghi hoặc đọc được mẫu. Hãy đóng Mau tong.xlsx trong Excel. Máy sẽ tự thử lại.", "error")
            except FileNotFoundError:
                self._note("Không tìm thấy tệp cần thiết. Kiểm tra Mau tong.xlsx và thư mục cấu hình.", "error")
            except OSError:
                self._note("Chưa kết nối được. Đang dùng danh mục trên máy. Bấm Đồng bộ ngay hoặc chờ lần kiểm tra tiếp theo.", "waiting")
            except ValueError as exc:
                self._note(str(exc), "error")
            except Exception as exc:
                log.warning("Catalog sync failed (%s)", type(exc).__name__)
                self._note("Chưa đồng bộ được. Đã giữ danh mục hiện tại và sẽ thử lại.", "error")

    def _publish(self):
        from catalog_lan import addresses
        if not self._server:
            self._server = self._serve(self._settings["token"])
        ips = addresses()
        if not self._snapshot or _digest(self.template.read_bytes()) != self._revision:
            revision, data, skipped, rows = build_snapshot(self.template)
            self._snapshot = (_digest(data), data, rows)
            self._revision = revision
        else:
            skipped = None
        self._success("Máy chủ đang chia sẻ danh mục." if ips else "Chưa tìm thấy địa chỉ IP trong mạng nội bộ.",
                      skipped, addresses=ips)

    def _receive(self):
        from catalog_lan import pull
        # A repaired workbook or newly added local code should be rechecked even
        # when nothing has changed on the publisher.
        same = self._revision and _digest(self.template.read_bytes()) == self._revision
        data = pull(self._settings, self._etag if same else "")
        self._pending = None
        if data is None:
            self._success("Danh mục đã cập nhật.")
            return
        revision, edits, skipped, missing = plan_changes(self.template, data)
        digest = _digest(data)
        if missing:
            edits.extend(fetch_additions(self._settings, digest, missing))
        self._pending = (revision, edits, skipped, digest, len(missing))
        self._apply_pending()

    def _apply_pending(self):
        """Retry a busy local workbook without contacting the publisher again."""
        from catalog_store import CatalogConflictError
        revision, edits, skipped, digest, added = self._pending
        count = 0
        if edits:
            try:
                result = self.apply(self.template, revision, edits)
            except PermissionError:
                raise  # Excel may still be holding the file open.
            except CatalogConflictError:
                self._pending = None
                self._note("Danh mục trên máy vừa thay đổi. Bấm Đồng bộ ngay hoặc chờ lần kiểm tra tiếp theo.")
                return
            except Exception:
                self._pending = None
                raise
            if result is None:
                self._note("Đã tải danh mục. Máy sẽ ghi khi hoàn tất thao tác trên phiếu.")
                return
            revision, count = result["revision"], result["count"]
        self._pending = None
        self._revision, self._etag = revision, digest
        if added:
            msg = f"Đã thêm {added} thuốc mới"
            if count > added:
                msg += f" và cập nhật {count - added} mã thuốc"
            msg += "."
        else:
            msg = f"Đã cập nhật {count} mã thuốc." if count else "Đã kiểm tra danh mục."
        self._success(msg, skipped, applied=self._status["applied"] + count)
