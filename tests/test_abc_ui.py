"""Run the shipped ABC/VEN interface with controlled, out-of-order responses."""
from pathlib import Path
import shutil
import unittest
from urllib.parse import parse_qs, urlsplit

try:
    from playwright.sync_api import expect, sync_playwright
except ImportError:
    sync_playwright = None


UI = Path(__file__).resolve().parents[1] / 'ui'


def file(name):
    return dict(name=name + '.xlsx', mimeType='application/octet-stream', buffer=b'fixture')


def inspection(sheet, **extra):
    return dict(ok=True, sheet=sheet, rows=1, total=100, reviews=[], warnings=[],
                sources={sheet: dict(rows=1, total=100, invalid=0, excluded=0, unknown=0)}, **extra)


def preview():
    row = dict(ma='ABC1', ten='Thuốc thử', hc='Dược chất', hl='10 mg', qc='Hộp', dvt='Viên',
               tt=100, sl=2, gia=50, hang='A', ven='N', nhom='I')

    def groups(keys, used):
        return {key: dict(n=int(key == used), v=100 if key == used else 0, pv=100 if key == used else 0)
                for key in keys}

    summary = dict(n=1, total=100, abc=groups('ABC', 'A'), ven=groups('VEN', 'N'),
                   cells=groups([a + v for a in 'ABC' for v in 'VEN'], 'AN'),
                   mat=groups(['I', 'II', 'III'], 'I'))
    return dict(ok=True, preview_id='test', summary=summary, rows=[row],
                comments=[dict(key='item1', title='Kinh phí', text='Nhận xét mẫu')])


@unittest.skipUnless(sync_playwright, 'Browser tests require Playwright and Chromium')
class ABCInterface(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        driver = sync_playwright().start()
        cls.addClassCleanup(driver.stop)
        executable = shutil.which('chromium') or driver.chromium.executable_path
        if not Path(executable).is_file():
            raise unittest.SkipTest('Chromium is not installed')
        cls.browser = driver.chromium.launch(executable_path=executable)
        cls.addClassCleanup(cls.browser.close)

    def setUp(self):
        self.page = self.browser.new_page(viewport={'width': 1366, 'height': 800})
        self.addCleanup(self.page.close)
        self.page.set_default_timeout(6000)
        self.find = self.page.locator
        self.page.route('**/*', self.serve)
        self.page.goto('http://127.0.0.1/')
        self.find('#tabAbc').click()
        expect(self.find('#sc_noitru')).to_have_value('30')
        self.find('#abcUseFour').uncheck()

    def serve(self, route):
        url = urlsplit(route.request.url)
        if url.path == '/':
            return route.fulfill(path=UI / 'index.html')
        if url.path.startswith('/ui/assets/'):
            return route.fulfill(path=UI / url.path.removeprefix('/ui/'))
        endpoint = url.path.removeprefix('/api/abc/')
        reply = {'ok': True}
        if endpoint == 'state':
            reply.update(month=3, year=2026, template=True, watch=[], fields=[
                dict(key='noitru', label='Nội trú'), dict(key='dongy', label='Đông y')])
        elif endpoint == 'history':
            month = int(parse_qs(url.query)['month'][0])
            reply.update(pm=month-1, py=2026, cur_stats={'noitru': month * 10}, prev_stats={})
        elif endpoint == 'inspect':
            reply = inspection('Dữ liệu mới', has_class=True)
        elif endpoint == 'preview':
            reply = preview()
        elif endpoint == 'parse-stats':
            reply.update(cur={'noitru': 88}, prev={}, months=[3])
        return route.fulfill(json=reply)

    def pause(self, endpoint, action):
        # Hold one fetch, allowing the replacement selection to finish before it.
        self.page.evaluate("""url => {
            const original = window.fetch;
            window.fetch = (path, opts) => {
                if (path !== url) return original(path, opts);
                window.fetch = original;
                return new Promise(resolve => {
                    window.releaseABC = data => resolve({json: async () => data});
                });
            };
        }""", '/api/abc/' + endpoint)
        action()
        self.page.wait_for_function("typeof window.releaseABC === 'function'")

    def resume(self, response):
        self.page.evaluate("""data => {
            window.releaseABC(data);
            delete window.releaseABC;
            return new Promise(requestAnimationFrame);
        }""", response)

    def test_late_inspection_and_export_cannot_replace_current_data(self):
        current = self.find('#abcCur')
        self.pause('inspect', lambda: current.set_input_files(file('old')))
        current.set_input_files(file('current'))
        expect(self.find('#abcInfo')).to_contain_text('Dữ liệu mới')
        mode = self.find('[name=abcMode][value=file]')
        mode.check()
        self.resume(inspection('Dữ liệu cũ', has_class=False))
        expect(self.find('#abcInfo')).to_contain_text('Dữ liệu mới')
        expect(mode).to_be_checked()

        self.pause('export-month', self.find('#abcExcelGo').click)
        current.set_input_files(file('replacement'))
        expect(self.find('#abcInfo')).to_contain_text('Dữ liệu mới')
        self.resume(dict(ok=True, name='old.xlsx', total=100, rows=1))
        expect(self.find('#abcExcelGo')).to_be_enabled()
        expect(self.find('#abcExcelOut')).to_be_empty()
        self.find('#abcPrev').set_input_files(file('previous'))
        expect(self.find('#abcPrevPeriodAck')).to_be_visible()
        self.find('#abcPrevPeriodAck').check()
        self.find('#abcM').fill('4')
        self.find('#abcM').press('Tab')
        expect(self.find('#sc_noitru')).to_have_value('40')
        expect(current).to_have_value('')
        expect(self.find('#abcPrev')).to_have_value('')
        expect(self.find('#abcPrevPeriodAck')).not_to_be_checked()

    def test_manual_edit_during_import_and_partial_replacement(self):
        table = self.find('#abcStatsFile')
        self.pause('parse-stats', lambda: table.set_input_files(file('first')))
        amount = self.find('#sc_noitru')
        amount.fill('123')
        self.resume(dict(ok=True, cur={'noitru': 777, 'dongy': 666}, prev={}, months=[3]))
        expect(self.find('#sc_dongy')).to_have_value('666')
        expect(amount).to_have_value('123')
        with self.page.expect_response('**/api/abc/parse-stats'):
            table.set_input_files(file('second'))
        expect(self.find('#abcStatsImportStatus')).to_contain_text('second.xlsx')
        expect(self.find('#sc_dongy')).to_have_value('')
        expect(amount).to_have_value('123')
        amount.fill('12abc')
        expect(amount).to_have_attribute('aria-invalid', 'true')
        amount.fill('1,234,567')
        expect(amount).to_have_attribute('aria-invalid', 'false')

    def test_narrow_matrix_filters_and_preview_invalidation(self):
        self.page.set_viewport_size({'width': 390, 'height': 780})
        self.find('#abcCur').set_input_files(file('current'))
        expect(self.find('#abcInfo')).to_contain_text('Dữ liệu mới')
        self.find('#abcPreviewGo').click()
        expect(self.find('#abcPreview .abc-matrix button')).to_have_count(9)
        expect(self.find('#abcComments textarea')).to_have_value('Nhận xét mẫu')
        self.find('#abcPreview [data-filter=AV]').click()
        expect(self.find('#abcPreview [data-list]')).not_to_contain_text('Thuốc thử')
        self.find('#abcPreview [data-filter=AN]').click()
        expect(self.find('#abcPreview [data-list]')).to_contain_text('Thuốc thử')
        self.assertTrue(self.page.evaluate('document.documentElement.scrollWidth <= innerWidth'))
        self.find('#abcA').fill('79')
        expect(self.find('#abcPreview')).to_be_empty()
        expect(self.find('#abcApproval')).to_be_hidden()
