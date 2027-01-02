"""Exercise the shipped workspace in Chromium without touching any real pharmacy data."""
import re
import shutil
import unittest
from pathlib import Path
from urllib.parse import parse_qs, urlsplit

try:
    from playwright.sync_api import expect, sync_playwright
except ImportError:
    sync_playwright = None

UI = Path(__file__).resolve().parents[1] / 'ui'


@unittest.skipUnless(sync_playwright, "Browser tests require Playwright and Chromium")
class WorkspaceUI(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        driver = sync_playwright().start()
        cls.addClassCleanup(driver.stop)
        executable = shutil.which('chromium') or driver.chromium.executable_path
        if not Path(executable).is_file():
            raise unittest.SkipTest("Chromium is not installed")
        cls.browser = driver.chromium.launch(executable_path=executable)
        cls.addClassCleanup(cls.browser.close)

    def setUp(self):
        self.page = self.browser.new_page(viewport={'width': 1366, 'height': 768})
        self.addCleanup(self.page.close)
        self.page.set_default_timeout(5000)
        self.page.add_init_script("""
            if (window === top && !localStorage.getItem('pharmadesk.themeMode'))
                localStorage.setItem('pharmadesk.themeMode', 'default')
        """)
        self.page.route('**/*', self.serve)
        self.files = [f'Phieu_{i:03}.rpt' for i in range(1, 13)]
        self.folder = r'D:\Kho thuốc\Ca sáng'
        self.purges = []
        self.opens = []
        self.report = {'mode': 'boi', 'revision': 'new', 'filename': 'Boi_hoan.xlsx'}
        self.page.goto('http://127.0.0.1/')
        self.find = self.page.locator
        expect(self.find('#slipFileCount')).to_have_text('12 tệp RPT')

    def serve(self, route):
        url = urlsplit(route.request.url)
        path = url.path
        if path == '/':
            return route.fulfill(path=UI / 'index.html')
        if path.startswith('/ui/assets/'):
            return route.fulfill(path=UI / path.removeprefix('/ui/'))
        reply = {'ok': True}
        if path == '/api/slips':
            reply.update(rpt=self.files, xls=[], signature=str(len(self.files)), folder=self.folder)
        elif path == '/api/slips/purge':
            self.purges.append(route.request.post_data_json)
            if 'signature' in self.purges[-1]:
                reply.update(removed=len(self.files), msg='Đã làm sạch.')
                self.files.clear()
            else:
                reply.update(signature='checked', paths=self.files,
                             counts={'rpt': len(self.files), 'excel': 0, 'temp': 0})
        elif path == '/api/slips/run':
            wards = ['Nội tổng hợp', 'Nội hô hấp']
            preview = [{'file': name, 'px': 'PX01', 'pl': 'PL01', 'kho': wards[i % 2],
                        'lines': 2, 'ngay': '10/10/2026'} for i, name in enumerate(self.files)]
            reply.update(signature=str(len(self.files)), preview={'files': preview, 'wards': wards},
                         report={**self.report,
                                 'merge_summary': {'count': len(self.files), 'wards': wards}})
        elif path == '/api/open':
            self.opens.append(route.request.post_data_json)
        elif path == '/api/test/compare':
            reply.update(rows=[], token='example')
        elif path == '/api/abc/state':
            reply.update(month=3, year=2026, fields=[{'key': 'test', 'label': 'Nội trú'}],
                         watch=[], template=True)
        elif path == '/api/abc/history':
            month = int(parse_qs(url.query)['month'][0])
            reply.update(pm=month-1, py=2026, cur_stats={'test': month * 10}, prev_stats={})
        elif path == '/api/ttt/state':
            reply.update(template=True, rules={'drugs': 3, 'pairs': 1}, month=3, year=2026)
        elif path == '/api/version':
            reply.update(v='V4.2.28', windows_updates=True)
        return route.fulfill(json=reply)

    def choose_theme(self, value):
        self.find('#chooseTheme').click()
        self.find(f'#themeDialog .theme-choice[value="{value}"]').click()
        expect(self.find('#themeDialog')).to_be_hidden()

    def set_local_date(self, day):
        noon = self.page.evaluate("day => Date.parse(day + 'T12:00:00') / 1000", day)
        self.page.clock.set_fixed_time(noon)
        self.page.evaluate("document.dispatchEvent(new Event('visibilitychange'))")

    def test_monthly_greetings_follow_the_local_calendar(self):
        self.set_local_date('2028-01-10')
        self.choose_theme('monthly')
        january = self.find('.workspace-header[data-month="1"] .season-greeting')
        expect(january).to_be_visible()
        expect(january).to_contain_text('Happy New Year')
        expect(january).to_contain_text('2028')
        self.set_local_date('2028-02-10')
        february = self.find('.workspace-header[data-month="2"] .season-greeting')
        expect(february).to_be_visible()
        expect(february).to_contain_text('Happy Lunar New Year')
        for month, date in enumerate(('08/03', '30/04', '01/05', '01/06', '27/07',
                                      '19/08', '02/09', '20/10', '20/11'), start=3):
            with self.subTest(month=month):
                self.set_local_date(f'2026-{month:02}-10')
                greeting = self.find(f'.workspace-header[data-month="{month}"] .season-greeting')
                expect(greeting).to_be_visible()
                expect(greeting).to_contain_text(date)
        self.choose_theme('december')
        expect(self.find('.season-scene strong')).to_have_text('25/12')
        self.set_local_date('2026-12-18')
        expect(self.find('.season-scene strong')).to_have_text('7')
        self.choose_theme('november')
        expect(self.find('.season-greeting')).to_contain_text('Nhà giáo Việt Nam')
        self.choose_theme('default')
        expect(self.find('.workspace-header:is([data-month], [data-event])')).to_have_count(0)
        expect(self.find('.season-scene')).to_be_empty()
        expect(self.find('.season-greeting')).to_be_hidden()

    def test_christmas_eve_only_replaces_the_monthly_card_on_december_24(self):
        self.set_local_date('2026-12-23')
        self.choose_theme('monthly')
        countdown = self.find('.season-scene strong')
        expect(countdown).to_have_text('2')
        self.set_local_date('2026-12-24')
        header = self.find('.workspace-header[data-month="12"]')
        expect(header).to_have_attribute('data-event', 'christmas-eve')
        expect(header.locator('.season-greeting')).to_have_text('24/12 Đêm Noel')
        expect(self.find('.season-scene')).to_be_visible()
        expect(self.find('.season-scene')).to_be_empty()
        expect(self.find('.season-scene')).to_have_attribute('aria-hidden', 'true')
        self.set_local_date('2026-12-25')
        expect(header.locator('.season-greeting')).to_have_text('Merry Christmas')
        expect(countdown).to_have_text('25/12')
        expect(self.find('.season-scene')).to_have_attribute('aria-hidden', 'false')

    def test_new_years_eve_between_december_and_january(self):
        self.page.emulate_media(reduced_motion='reduce')
        self.set_local_date('2026-12-30')
        self.choose_theme('monthly')
        expect(self.find('.season-scene strong')).to_have_text('25/12')
        self.set_local_date('2026-12-31')
        header = self.find('.workspace-header[data-month="12"]')
        expect(header).to_have_attribute('data-event', 'new-years-eve')
        expect(header.locator('.season-greeting')).to_have_text('31/12 Đêm giao thừa')
        scene = header.locator('.season-scene')
        expect(scene).to_be_visible()
        expect(scene).to_be_empty()
        expect(scene).to_have_attribute('aria-hidden', 'true')
        self.set_local_date('2027-01-01')
        expect(self.find('[data-month="1"] .season-greeting')).to_have_text('Happy New Year 2027')

    def test_fireworks_stop_and_can_be_replayed(self):
        self.page.emulate_media(reduced_motion='no-preference')
        self.page.clock.install()
        self.choose_theme('new-years-eve')
        fireworks = self.find('.season-scene canvas')
        expect(fireworks).to_be_visible()
        self.page.clock.fast_forward(5000)
        expect(fireworks).to_have_count(0)
        self.choose_theme('new-years-eve')
        expect(fireworks).to_be_visible()
        self.page.emulate_media(reduced_motion='reduce')
        expect(fireworks).to_have_count(0)
        expect(self.find('.season-scene')).to_be_visible()

    def test_december_and_its_holidays_are_independent_fixed_themes(self):
        self.set_local_date('2026-12-24')
        self.choose_theme('december')
        expect(self.find('.season-scene strong')).to_have_text('1')
        self.set_local_date('2026-12-31')
        expect(self.find('.season-scene strong')).to_have_text('25/12')
        self.set_local_date('2027-01-01')
        for theme, greeting in [('christmas-eve', '24/12 Đêm Noel'), ('new-years-eve', '31/12 Đêm giao thừa')]:
            self.choose_theme(theme)
            self.page.reload()
            expect(self.find('.season-greeting')).to_have_text(greeting)
        self.choose_theme('monthly')
        expect(self.find('.season-greeting')).to_contain_text('Happy New Year')

    def test_vietnamese_lunar_windows_include_two_days_before_and_end_after_the_holiday(self):
        self.choose_theme('monthly')
        for day, event in [
            ('2026-04-23', 'april'), ('2026-04-24', 'hung-kings'),
            ('2026-04-26', 'hung-kings'), ('2026-04-27', 'april'),
            ('2026-09-25', 'mid-autumn'), ('2028-10-03', 'mid-autumn'),
            ('2020-09-28', 'september'), ('2020-09-29', 'mid-autumn'),
            ('2020-10-01', 'mid-autumn'), ('2020-10-02', 'october'),
            # The Vietnamese and Chinese lunar calendars differ by one day in 2034.
            ('2034-09-26', 'mid-autumn'), ('2034-09-27', 'september'),
            ('2061-03-31', 'hung-kings'), ('2061-04-01', 'april'),
            ('2100-04-26', 'april'), ('2100-09-25', 'september'),
        ]:
            with self.subTest(day=day):
                self.set_local_date(day)
                header = self.find('.workspace-header')
                expect(header).to_have_attribute('data-event', event)
                expect(header).to_have_attribute('data-month', str(int(day[5:7])))

    def test_manual_themes_override_holidays_in_the_phone_picker(self):
        self.page.set_viewport_size({'width': 320, 'height': 570})
        self.set_local_date('2026-09-25')
        self.find('#chooseTheme').click()
        dialog = self.find('#themeDialog')
        expect(dialog.locator('#monthChoices button')).to_have_count(12)
        self.assertTrue(dialog.evaluate('e => e.scrollWidth <= e.clientWidth && e.clientWidth <= innerWidth'))
        dialog.locator('[value=september]').click()
        self.page.reload()
        expect(self.find('.season-greeting')).to_contain_text('Quốc khánh')
        self.choose_theme('monthly')
        expect(self.find('.season-greeting')).to_contain_text('Trung thu')
        self.choose_theme('hung-kings')
        self.set_local_date('2026-12-10')
        expect(self.find('.season-greeting')).to_contain_text('Giỗ Tổ Hùng Vương')
        self.choose_theme('mid-autumn')
        expect(self.find('.season-greeting')).to_contain_text('Trung thu')
        self.find('#openDrugCatalog').click(trial=True)

    def test_manual_holidays_preserve_active_form_and_survive_reload(self):
        self.set_local_date('2028-06-10')
        self.find('#tabTru').click()
        self.find('#testKhoa').fill('Khoa nội')
        for theme, month in [('january', '1'), ('february', '2')]:
            self.choose_theme(theme)
            expect(self.find('.workspace-header')).to_have_attribute('data-month', month)
            expect(self.find('#testKhoa')).to_be_visible()
            expect(self.find('#testKhoa')).to_have_value('Khoa nội')
            expect(self.find('#mergeContext')).to_be_hidden()
        self.page.reload()
        expect(self.find('.workspace-header')).to_have_attribute('data-month', '2')
        self.choose_theme('monthly')
        expect(self.find('.workspace-header')).to_have_attribute('data-month', '6')

    def test_holiday_heading_and_controls_fit_narrow_windows(self):
        self.page.evaluate('document.fonts.ready')
        for theme in ('january', 'february', 'christmas-eve', 'new-years-eve'):
            self.choose_theme(theme)
            for width in (1093, 390, 320):
                with self.subTest(theme=theme, width=width):
                    self.page.set_viewport_size({'width': width, 'height': 640})
                    self.assertLessEqual(self.page.evaluate('document.documentElement.scrollWidth'), width)
                    title = self.find('.banner-text').bounding_box()
                    tools = self.find('.session-tools').bounding_box()
                    self.assertTrue(title['y'] + title['height'] <= tools['y'] + 1 or
                                    title['x'] + title['width'] <= tools['x'] + 1)
                    self.find('#openDrugCatalog').click(trial=True)
                    self.find('#openSlipDemo').click(trial=True)

    def test_department_schedule_opens_in_a_new_tab_without_losing_form_data(self):
        self.find('#tabTru').click()
        self.find('#testKhoa').fill('Khoa nội')
        link = self.find('.topbar').get_by_role('link', name=re.compile('^Lịch công tác khoa'))
        # The first navigation of a new tab bypasses page-level routes.
        context = self.page.context
        context.route('**/*', lambda route: route.fulfill(content_type='text/html', body='<title>Lịch</title>'))
        with context.expect_page(timeout=5000) as opened:
            link.click()
        schedule = opened.value
        self.addCleanup(schedule.close)
        expect(schedule).to_have_url('https://lich-cong-tac-khoa-duoc-business.pliantmyrrh16.chatgpt.site/#trang-chu')
        self.assertTrue(schedule.evaluate("window.opener === null && document.referrer === ''"))
        expect(self.find('#testKhoa')).to_be_visible()
        expect(self.find('#testKhoa')).to_have_value('Khoa nội')

    def test_cleanup_cancel_and_escape_never_confirm_a_previous_deletion(self):
        page = self.page
        self.find('#slipClean').click()
        expect(self.find('#cleanupFiles li')).to_have_count(12)
        expect(self.find('#cleanupDialog [value=cancel]')).to_be_focused()
        page.keyboard.press('Enter')
        expect(self.find('#slipClean')).to_be_enabled()
        self.assertEqual(self.purges, [{'folder': self.folder}])
        self.find('#slipClean').click()
        self.find('#cleanupConfirm').click()
        expect(self.find('#slipFileCount')).to_have_text('0 tệp')
        expect(self.find('#slipRun')).to_be_disabled()
        self.assertEqual(self.purges[-1], {'folder': self.folder, 'signature': 'checked'})
        self.files.append('new.rpt')
        self.find('#slipRefresh').click()
        expect(self.find('#slipFileCount')).to_have_text('1 tệp RPT')
        self.find('#slipClean').click()
        expect(self.find('#cleanupDialog')).to_be_visible()
        page.keyboard.press('Escape')
        expect(self.find('#slipClean')).to_be_enabled()
        self.assertEqual(len(self.purges), 4)
        self.assertEqual(self.files, ['new.rpt'])

    def test_folder_states_and_merge_preview(self):
        self.find('#slipOptions summary').click()
        self.find('#only').check()
        expect(self.find('#slipStatus')).to_contain_text('Bỏ chọn')
        expect(self.find('#slipRun')).to_be_disabled()
        self.find('#only').uncheck()
        with self.page.expect_response('**/api/open?*'):
            self.find('#slipRun').click()
        expect(self.find('#slipOpen')).to_be_enabled()
        expect(self.find('#legacyPreview[open]')).to_be_visible()
        expect(self.find('#reportExpiry')).to_be_hidden()
        expect(self.find('#pv tr')).to_have_count(12)
        expect(self.find('#mergedCount')).to_have_text('12 phiếu')
        expect(self.find('#mergedWards')).to_contain_text('Nội hô hấp')
        expect(self.find('#slipFiles')).to_be_hidden()
        self.assertEqual(self.opens, [{'revision': 'new'}])
        self.files.append('new.rpt')
        self.page.evaluate('scanSlips(true)')
        expect(self.find('#legacyResult')).to_be_hidden()
        expect(self.find('#slipFiles li')).to_have_count(13)

    def test_daily_report_download_and_midnight_expiry(self):
        self.set_local_date('2026-12-31')
        self.page.set_viewport_size({'width': 320, 'height': 640})
        filename = 'Phiếu lĩnh khoa ' + 'A'*64 + ' - 31-12-2026 (2).xlsx'
        self.report.update(filename=filename, revision='khoa-2', mode='khoa', expires_on='2027-01-01')
        requests = []

        def download(route):
            requests.append(parse_qs(urlsplit(route.request.url).query))
            if len(requests) == 1:
                return route.fulfill(body=b'Excel', content_type='application/octet-stream')
            return route.fulfill(status=409, json={'msg': 'Phiếu đã thay đổi.'})

        self.page.route('**/api/download?*', download)
        # displayReport enables the button before the automatic open request arrives.
        with self.page.expect_response('**/api/open?*'):
            self.find('#slipRun').click()
        expect(self.find('#slipOpen')).to_be_enabled()
        self.assertEqual(self.opens, [{'revision': 'khoa-2'}])
        expect(self.find('#reportFilename')).to_have_text(filename)
        expect(self.find('#reportExpiry')).to_contain_text('Tải Excel')
        expect(self.find('#reportExpiry')).to_contain_text('2027')
        self.assertLessEqual(self.page.evaluate('document.documentElement.scrollWidth'), 320)
        button = self.find('#legacyResult').get_by_role('button', name='Tải Excel')
        with self.page.expect_download() as saved:
            button.click()
        self.assertEqual(saved.value.suggested_filename, filename)
        self.assertEqual(requests, [{'mode': ['khoa'], 'revision': ['khoa-2']}])
        button.click()
        expect(self.find('#toast')).to_contain_text('Phiếu đã thay đổi.')
        self.set_local_date('2027-01-01')
        self.page.evaluate('scanSlips(true)')
        expect(self.find('#legacyResult')).to_be_hidden()
        expect(self.find('#slipOpen')).to_be_hidden()
        expect(self.find('#slipStatus')).to_contain_text('hết hạn')
        expect(self.find('#slipRun')).to_be_enabled()
        expect(self.find('#slipFiles li')).to_have_count(12)

    def test_compact_navigation_labels_and_small_screen_keyboard(self):
        page = self.page
        for width in (1366, 1093, 960, 390, 320):
            page.set_viewport_size({'width': width, 'height': 650})
            self.assertLessEqual(page.evaluate('document.documentElement.scrollWidth'), width)
        self.find('#mobileNav').click()
        page.keyboard.press('Tab')
        expect(self.find('#tabGop')).to_be_focused()
        page.keyboard.press('Escape')
        expect(self.find('#mobileNav')).to_be_focused()
        self.find('#mobileNav').click()
        self.find('#tabAdr').focus()
        page.keyboard.press('Tab')
        expect(self.find('#sidebarNav')).to_be_hidden()
        page.set_viewport_size({'width': 1093, 'height': 614})
        self.find('#tabTtt').click()
        expect(self.find('#tabTtt span')).to_be_visible()
        expect(self.find('#tabGop span')).to_be_hidden()
        self.find('label:has(#tttDmy) span').click()
        expect(self.find('#tttDmy')).to_be_checked()
        expect(self.find('#tttByName')).not_to_be_checked()

    def test_classification_and_stats_for_each_period(self):
        self.find('#tabAbc').click()
        expect(self.find('#sc_test')).to_have_value('30')
        self.find('label:has([name=abcMode][value=file]) span').click()
        self.find('label:has([name=abcMode][value=calc]) span').click()
        expect(self.find('[name=abcMode][value=calc]')).to_be_checked()
        self.find('#sc_test').fill('123')
        self.find('#abcM').fill('4')
        self.find('#abcM').press('Tab')
        expect(self.find('#sc_test')).to_have_value('40')
        self.find('#abcM').fill('3')
        self.find('#abcM').press('Tab')
        expect(self.find('#sc_test')).to_have_value('123')

    def test_comparison_results_disappear_on_ward_input(self):
        self.find('#tabTru').click()
        self.find('#testAfter').set_input_files({'name': 'test.rpt', 'mimeType': 'application/octet-stream',
                                                 'buffer': b'test'})
        self.find('#testRun').click()
        expect(self.find('#testLinks')).to_be_visible()
        self.find('#testKhoa').fill('Khoa khác')
        expect(self.find('#testLinks')).to_be_hidden()
        expect(self.find('#testPreview')).to_be_empty()
