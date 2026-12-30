"""Two disposable PharmaDesk installations, with both web and HTTPS traffic on loopback."""
from datetime import datetime
from functools import partial
from hashlib import sha256
from io import BytesIO
import os
from pathlib import Path
import re
import shutil
import subprocess
import sys
import tempfile
from threading import Thread
import time
import unittest

from openpyxl import Workbook, load_workbook

try:
    from playwright.sync_api import expect, sync_playwright
except ImportError:
    sync_playwright = None

ROOT = Path(__file__).resolve().parents[1]


def serve(folder, port):
    # Isolate app.py's per-installation globals, worker thread, and Windows settings.
    os.environ['LOCALAPPDATA'] = str(folder / 'profile')
    sys.path[:0] = [str(folder), str(ROOT)]
    import app
    import catalog_lan as lan
    import catalog_sync
    from werkzeug.serving import make_server

    lan.addresses = lambda: ['127.0.0.1']
    class LocalServer(lan.Server):
        def start(self):
            super().start()
            (folder / 'lan-port').write_text(str(self.port))

    lan.Server = partial(LocalServer, port=0)
    lan.pair = partial(lan.pair, port=port)
    if port:
        # Advance the receiver's local clock without touching TLS or browser time.
        def local_now():
            for hour in (16, 15, 8):
                if (folder / f'hour-{hour}').exists():
                    return datetime(2026, 1, 5, hour)
            return datetime(2026, 1, 5, 7, 59)

        catalog_sync._local_now = local_now
        catalog_sync.CLOCK_RECHECK_SECONDS = .1
        pull = partial(lan.pull, port=port)

        def record_check(peer, etag='', *, codes=None):
            if codes is None:  # Row lookups belong to the same check.
                with (folder / 'checks').open('a') as log:
                    print(local_now().strftime('%H:%M'), file=log)
            return pull(peer, etag, codes=codes)

        lan.pull = record_check
    else:
        publish = app.catalog_sync._publish

        def record_publication():
            publish()
            (folder / app.catalog_sync._revision).touch()

        app.catalog_sync._publish = record_publication
    app.catalog_sync.start()
    server = make_server('127.0.0.1', 0, app.app, threaded=True)
    Thread(target=server.serve_forever, daemon=True).start()
    (folder / 'web-port').write_text(str(server.server_port))
    # Quit cleanly even if a Windows virtualenv launches Python via a wrapper.
    sys.stdin.buffer.read(1)
    server.shutdown()
    server.server_close()


@unittest.skipUnless(sync_playwright, 'Browser tests require Playwright and Chromium')
class CatalogSyncUI(unittest.TestCase):
    def installation(self, browser, port=0, duplicate=None):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        folder = Path(tmp.name)
        shutil.copy2(ROOT / 'app.py', folder)
        shutil.copytree(ROOT / 'ui', folder / 'ui')
        workbook = Workbook()
        sheet = workbook.active
        sheet.title = 'Sheet2'
        for col, title, value in [(2, 'MÃ', 'T001'), (3, 'TÊN DƯỢC', 'Thuốc thử'), (6, 'HÀM LƯỢNG', '10mg'),
                                  (9, 'ĐVT', 'Viên'), (15, 'PHÂN NHÓM', 'Nhóm cũ')]:
            sheet.cell(1, col, title)
            sheet.cell(2, col, value)
        if duplicate:
            source, strength, unit, group, display = duplicate
            sheet.cell(1, 16, 'Tên hiển thị PharmaDesk')
            sheet.cell(2, 16, 'Tên dòng đầu')
            sheet.append({2: 'T001', 3: source, 6: strength, 9: unit, 15: group, 16: display})
        workbook.save(folder / 'Mau tong.xlsx')
        proc = subprocess.Popen([sys.executable, str(Path(__file__).resolve()), '--serve', str(folder), str(port)],
                                cwd=folder, stdin=subprocess.PIPE)
        self.addCleanup(proc.wait, 10)
        self.addCleanup(proc.stdin.close)
        ready = folder / 'web-port'
        deadline = time.monotonic() + 25
        while not ready.exists() or not ready.stat().st_size:
            self.assertIsNone(proc.poll(), 'Local PharmaDesk stopped during startup')
            self.assertLess(time.monotonic(), deadline, 'Local PharmaDesk did not start')
            time.sleep(.1)
        if not port:
            self.lan_port = folder / 'lan-port'
        page = browser.new_page(viewport={'width': 390 if port else 1366, 'height': 780})
        self.addCleanup(page.close)
        page.goto('http://127.0.0.1:' + ready.read_text())
        page.locator('#openDrugCatalog').click()
        page.locator('#drugCatalogResults [data-code="T001"]').click()
        page.locator('#catalogSyncOpen').click()
        return page, folder / 'Mau tong.xlsx'

    def paired_installations(self, master_duplicate=None, receiver_duplicate=None):
        driver = sync_playwright().start()
        self.addCleanup(driver.stop)
        executable = shutil.which('chromium') or driver.chromium.executable_path
        if not Path(executable).is_file():
            self.skipTest('Chromium is not installed')
        browser = driver.chromium.launch(executable_path=executable)
        self.addCleanup(browser.close)
        master, master_file = self.installation(browser, duplicate=master_duplicate)
        master.locator('[name=syncRole][value=publish]').check()
        master.locator('#catalogSyncSave').click()
        master.locator('#catalogSyncPair').click()
        code = master.locator('#catalogSyncPairCode')
        expect(code).to_have_text(re.compile(r'^\d{8}$'))
        pin = code.text_content()
        master.locator('#catalogSyncClose').click()
        expect(code).to_be_empty()

        receiver, receiver_file = self.installation(browser, int(self.lan_port.read_text()), receiver_duplicate)
        receiver.locator('[name=syncRole][value=receive]').check()
        receiver.locator('#catalogSyncHost').fill('127.0.0.1')
        receiver.locator('#catalogSyncCode').fill(pin)
        receiver.locator('#catalogSyncSave').click()
        expect(receiver.locator('#catalogSyncNow')).to_be_visible()
        expect(receiver.locator('#catalogSyncCode')).to_have_value('')
        expect(receiver.locator('#drugCatalogGroup')).to_be_disabled()
        expect(receiver.locator('#catalogSyncLast')).not_to_be_empty(timeout=15000)
        return master, master_file, receiver, receiver_file

    def test_pair_uses_last_publisher_settings_for_every_duplicate_code(self):
        _, _, receiver, receiver_file = self.paired_installations(
            master_duplicate=('Thuốc máy chủ', '25mg', 'Gói', 'Nhóm chung', 'Tên dùng chung'),
            receiver_duplicate=('Thuốc riêng', '50mg', 'Lọ', 'Nhóm riêng', 'Tên riêng'))
        expect(receiver.locator('#catalogSyncSkipped')).to_be_hidden()
        receiver.locator('#catalogSyncClose').click()
        expect(receiver.locator('#drugCatalogName')).to_have_text('Tên dùng chung')
        expect(receiver.locator('#drugCatalogGroup')).to_have_value('Nhóm chung')

        # The editor shows the last row only. Check both rows on disk, including local originals.
        workbook = load_workbook(BytesIO(receiver_file.read_bytes()), read_only=True)
        try:
            rows = workbook['Sheet2'].iter_rows(min_row=2, values_only=True)
            self.assertEqual([(r[1], r[2], r[5], r[8], r[14], r[15]) for r in rows], [
                ('T001', 'Thuốc thử', '10mg', 'Viên', 'Nhóm chung', 'Tên dùng chung'),
                ('T001', 'Thuốc riêng', '50mg', 'Lọ', 'Nhóm chung', 'Tên dùng chung'),
            ])
        finally:
            workbook.close()

    def test_pair_and_auto_refresh_selected_drug(self):
        master, master_file, receiver, receiver_file = self.paired_installations()

        def advance_to(hour):
            # Saving the workbook wakes a separate publisher thread. A scheduled
            # check is one-shot, so wait for the exact saved version to be served.
            marker = master_file.parent / sha256(master_file.read_bytes()).hexdigest()
            deadline = time.monotonic() + 10
            while not marker.exists():
                self.assertLess(time.monotonic(), deadline, 'Catalog was not published')
                time.sleep(.05)
            (receiver_file.parent / f'hour-{hour}').touch()

        master.locator('#drugCatalogName').fill('Tên dùng chung')
        master.locator('#drugCatalogName').press('Control+a')
        master.locator('#drugCatalogBold').click()
        master.locator('#drugCatalogGroup').fill('Nhóm mới')
        master.locator('#drugCatalogSave').click()
        expect(master.locator('#drugCatalogNotice')).to_contain_text('Đã lưu')
        # The receiver stays on its selected drug without using the manual sync button.
        advance_to(8)
        expect(receiver.locator('#drugCatalogGroup')).to_have_value('Nhóm mới', timeout=15000)

        # Add a drug after pairing. Keep the receiver open without typing,
        # reloading the catalog or pressing the sync button.
        new_row = '#drugCatalogResults [data-code="00012"]'
        expect(receiver.locator(new_row)).to_have_count(0)
        master.locator('#drugCatalogAdd').click()
        master.locator('#drugAddCode').fill('00012')
        master.locator('#drugAddSource').fill('Thuốc bổ sung')
        master.locator('#drugAddStrength').fill('20 mg')
        master.locator('#drugAddUnit').fill('Chai')
        master.locator('#drugAddGroup').fill('Dung dịch')
        master.locator('#drugAddName').fill('Tên ban đầu')
        master.locator('#drugAddSave').click()
        expect(master.locator('#drugAddDialog')).to_be_hidden()
        expect(master.locator('#drugCatalogCode')).to_have_text('00012')
        expect(master.locator('#drugCatalogSearch')).to_have_value('00012')
        advance_to(15)
        expect(receiver.locator(new_row)).to_have_count(1, timeout=15000)
        expect(receiver.locator(new_row + ' .drug-catalog-result-name')).to_have_text('Tên ban đầu')
        expect(receiver.locator(new_row + ' .drug-catalog-result-group')).to_have_text('Dung dịch')

        # Editing the new code must update the inserted row, never append a second one.
        master.locator('#drugCatalogName').fill('Tên hiển thị mới')
        master.locator('#drugCatalogName').press('Control+a')
        master.locator('#drugCatalogBold').click()
        master.locator('#drugCatalogGroup').fill('Nhóm bổ sung')
        master.locator('#drugCatalogSave').click()
        expect(master.locator('#drugCatalogNotice')).to_contain_text('Đã lưu')
        advance_to(16)
        receiver.locator('#catalogSyncNow').click()
        expect(receiver.locator(new_row + ' .drug-catalog-result-name')).to_have_text('Tên hiển thị mới', timeout=15000)
        self.assertEqual((receiver_file.parent / 'checks').read_text().splitlines(),
                         ['07:59', '08:00', '15:00', '16:00'])  # Pair, two automatic checks, manual.
        receiver.locator('#catalogSyncClose').click()
        expect(receiver.locator('#drugCatalogName strong')).to_have_text('Tên dùng chung')
        expect(receiver.locator('#drugCatalogName')).to_have_attribute('contenteditable', 'false')
        expect(receiver.locator('#drugCatalogSave')).to_be_disabled()
        expect(receiver.locator('#drugCatalogAdd')).to_be_hidden()
        receiver.locator(new_row).click()
        expect(receiver.locator('#drugCatalogName strong')).to_have_text('Tên hiển thị mới')
        expect(receiver.locator('#drugCatalogGroup')).to_have_value('Nhóm bổ sung')
        expect(receiver.locator('#drugCatalogSource')).to_have_text('Thuốc bổ sung')
        expect(receiver.locator('#drugCatalogStrength')).to_have_text('20 mg')
        expect(receiver.locator('#drugCatalogUnit')).to_have_text('Chai')
        workbook = load_workbook(BytesIO(receiver_file.read_bytes()), read_only=True)
        try:
            rows = workbook['Sheet2'].iter_rows(min_row=2, min_col=2, max_col=2, values_only=True)
            self.assertCountEqual([row[0] for row in rows], ['T001', '00012'])
        finally:
            workbook.close()


if __name__ == '__main__':
    if sys.argv[1:2] == ['--serve']:
        serve(Path(sys.argv[2]), int(sys.argv[3]))
    else:
        unittest.main()
