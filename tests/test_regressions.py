"""Run: python -m unittest discover -s tests -v (uses disposable copies only)."""
import contextlib
import gc
import io
import json
import math
import os
import runpy
from pathlib import Path
import shutil
import sys
import tempfile
import unittest
from unittest.mock import patch
import datetime

from docx import Document
from openpyxl import Workbook, load_workbook

ROOT = Path(__file__).resolve().parents[1]


def workbook(path, rows):
    wb = Workbook()
    for row in rows:
        wb.active.append(row)
    wb.save(path)


class Regressions(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.temp = tempfile.TemporaryDirectory(prefix='pharmadesk_regression_')
        cls.scratch = Path(cls.temp.name).resolve()
        cls.root = cls.scratch/'application'
        ignore = shutil.ignore_patterns('.git', '.venv', '.pharmadesk-build-*',
                                        '__pycache__', 'build', 'dist', 'Logs',
                                        'Excel_xuat', 'RPT', 'Tong_hop_*.xlsx', 'Ket_qua_tong_hop')
        shutil.copytree(ROOT, cls.root, ignore=ignore)
        (cls.root/'Excel_xuat').mkdir(exist_ok=True)
        staged = cls.root/'Excel_xuat'/'prior_session.xlsx'
        staged.write_bytes(b'prior session fixture')
        sys.path.insert(0, str(cls.root))
        with patch.dict(os.environ, {'LOCALAPPDATA': str(cls.scratch/'user_data')}):
            import app, abcven, adr, tdm, ttt, common
        cls.appmod, cls.abc, cls.adr, cls.tdm, cls.ttt, cls.common = app, abcven, adr, tdm, ttt, common
        cls.staging_survived_import = staged.exists()
        app.app.config['TESTING'] = True
        cls.client = app.app.test_client()

    @classmethod
    def tearDownClass(cls):
        # Pillow holds fixture font files open on Windows, including fonts used via runpy.
        import Gop_va_sort_AZ
        Gop_va_sort_AZ.print_font.cache_clear()
        gc.collect()
        cls.temp.cleanup()

    def post(self, path, **kwargs):
        kwargs.setdefault('headers', {})['X-PharmaDesk-Token'] = self.appmod.SESSION_TOKEN
        return self.client.post(path, **kwargs)

    def test_01_existing_staging_survives_import(self):
        self.assertTrue(self.staging_survived_import)

    def test_windows_update_closes_only_after_verified_handoff(self):
        module = self.appmod
        with (patch.object(module, 'PACKAGED_WINDOWS', True),
              patch.object(module, '_updating', False),
              patch.object(module.windows_updates, 'macro_running', return_value=False) as macro,
              patch.object(module.windows_updates, 'download_and_open') as prepare,
              patch.object(module, 'quit_app', return_value=({'ok': True}, 200)) as quit_app):
            with patch.object(module, '_active_posts', 1):
                self.assertEqual(self.post('/api/updates/install').status_code, 409)
            macro.return_value = True
            self.assertEqual(self.post('/api/updates/install').status_code, 409)
            prepare.assert_not_called()
            macro.return_value = False
            prepare.side_effect = ValueError("Bộ cài chưa sẵn sàng.")
            self.assertEqual(self.post('/api/updates/install').status_code, 400)
            quit_app.assert_not_called()
            self.assertFalse(module._updating)
            prepare.side_effect = None
            self.assertEqual(self.post('/api/updates/install').status_code, 200)
            quit_app.assert_called_once()
            self.assertEqual(self.post('/api/updates/install').status_code, 409)

    def test_02_mutations_require_token_and_origin(self):
        self.assertEqual(self.client.post('/api/reset-session').status_code, 403)
        response = self.post('/api/reset-session', headers={'Origin':'https://review.invalid'})
        self.assertEqual(response.status_code, 403)
        self.assertEqual(self.client.get('/api/state', headers={'Host':'review.invalid'}).status_code, 403)

    def test_static_cache_revalidates_unchanged_assets_and_delivers_updates(self):
        with tempfile.TemporaryDirectory(dir=self.scratch) as directory:
            asset = Path(directory) / 'example.css'
            asset.write_text('body { color: black; }', encoding='utf-8')
            with patch.object(self.appmod.app, '_static_folder', directory):
                url = '/ui/assets/example.css'
                with self.client.get(url) as response:
                    self.assertEqual(response.status_code, 200)
                    self.assertEqual(response.data, asset.read_bytes())
                    self.assertEqual(response.headers['Cache-Control'], 'private, no-cache')
                    etag = response.headers['ETag']
                with self.client.get(url, headers={'If-None-Match': etag}) as response:
                    self.assertEqual(response.status_code, 304)
                    self.assertEqual(response.data, b'')
                    self.assertEqual(response.headers['Cache-Control'], 'private, no-cache')
                asset.write_text('body { color: rebeccapurple; }', encoding='utf-8')
                with self.client.get(url, headers={'If-None-Match': etag}) as response:
                    self.assertEqual(response.status_code, 200)
                    self.assertEqual(response.data, asset.read_bytes())
                    self.assertNotEqual(response.headers['ETag'], etag)

    def test_cache_keeps_session_data_reports_and_errors_out_of_storage(self):
        for url in ('/', '/api/version', '/api/state', '/ui/assets/not-present.css'):
            with self.subTest(url=url), self.client.get(url) as response:
                self.assertEqual(response.headers['Cache-Control'], 'no-store')
        with self.client.get('/ui/assets/workspace.css', headers={'Host': 'review.invalid'}) as response:
            self.assertEqual(response.status_code, 403)
            self.assertEqual(response.headers['Cache-Control'], 'no-store')
        with tempfile.TemporaryDirectory(dir=self.scratch) as directory:
            report = Path(directory) / 'report.xlsx'
            report.write_bytes(b'private report fixture')
            with patch.object(self.appmod, 'OUTS', {'khoa': report}):
                with self.client.get('/api/download?mode=khoa') as response:
                    self.assertEqual(response.status_code, 200)
                    self.assertEqual(response.data, report.read_bytes())
                    self.assertEqual(response.headers['Cache-Control'], 'no-store')

    def test_windows_update_notice_only_for_newer_published_build(self):
        module = self.appmod
        updates = module.windows_updates
        endpoint = "/api/updates/check"
        def public_manifest(url, timeout):
            self.assertTrue(url.endswith("/latest/download/windows-update.json"))
            return io.BytesIO(json.dumps({"version": "4.2.3", "size": 10, "sha256": "a"*64}).encode())
        with (patch.object(module, "PACKAGED_WINDOWS", True),
              patch.object(updates, "open_release_url", side_effect=public_manifest)):
            self.assertEqual(self.client.post(endpoint).status_code, 403)
            for installed, available in [("4.2.2", True), ("4.2.3", False), ("4.2.4", False)]:
                with self.subTest(installed=installed), patch.object(module, "INSTALLED_VERSION", installed):
                    self.assertEqual(self.post(endpoint).get_json(),
                                     {"ok": True, "version": "4.2.3", "available": available})

    def test_phieu_macro_launch_uses_current_folder_and_reuses_one_process(self):
        module = self.appmod
        endpoint = '/api/launch-phieu-macro'
        self.assertEqual(self.client.post(endpoint).status_code, 403)
        with patch.object(module, 'IS_WIN', False):
            self.assertEqual(self.post(endpoint).status_code, 400)
        source = self.scratch / 'Nguồn phiếu'
        with (patch.object(module, 'IS_WIN', True),
              patch.object(module, '_macro_process', None),
              patch.object(module, '_macro_folder', None),
              patch.object(module, 'slip_folder', return_value=source),
              patch.object(module.subprocess, 'Popen') as launch):
            launch.return_value.poll.return_value = None
            self.assertTrue(self.post(endpoint).get_json()['ok'])
            self.assertIn(str(source), self.post(endpoint).get_json()['msg'])
            launch.assert_called_once()
            args, kwargs = launch.call_args
            self.assertEqual(Path(args[0][0]), module.ROOT / 'tools/PharmaAutoPhieu/PharmaAutoPhieu_Macro.exe')
            self.assertEqual(kwargs['env']['PHARMADESK_RPT_FOLDER'], str(source))

    def test_removed_assistant_is_not_served(self):
        with self.client.get('/') as response:
            self.assertEqual(response.status_code, 200)
            for marker in (b'id="askAi"', b'id="aiDialog"', b'/assets/assistant.js',
                           b'/assets/assistant.css'):
                self.assertNotIn(marker, response.data)
        for name in ('assistant.js', 'assistant.css'):
            with self.subTest(asset=name):
                self.assertEqual(self.client.get(f'/ui/assets/{name}').status_code, 404)
        for method, path in (('POST', 'chat'), ('GET', 'models'), ('GET', 'credential'),
                             ('PUT', 'credential'), ('DELETE', 'credential')):
            with self.subTest(method=method, path=path):
                response = self.client.open('/api/assistant/' + path, method=method,
                                            headers={'X-PharmaDesk-Token': self.appmod.SESSION_TOKEN})
                self.assertEqual(response.status_code, 404)

    def test_03_cleanup_preserves_originals(self):
        source = self.scratch/'source'
        source.mkdir(exist_ok=True)
        original = source/'preserve.rpt'
        original.write_bytes(b'original')
        self.common.atomic_write_json(self.appmod.FOLDER_CONFIG, {'folder':str(source)})
        staged = self.appmod.RPT/'copy.rpt'
        staged.write_bytes(b'copy')
        response = self.post('/api/reset-session')
        self.assertTrue(response.json['ok'])
        self.assertTrue(original.exists())
        self.assertFalse(staged.exists())

    def test_clear_rpt_deletes_only_confirmed_source_rpt(self):
        source = self.scratch/'clear-source'
        source.mkdir()
        original = source/'original.RPT'
        original.write_bytes(b'original')
        spreadsheet = source/'keep.xlsx'
        spreadsheet.write_bytes(b'excel')
        child = source/'nested'
        child.mkdir()
        nested = child/'keep.rpt'
        nested.write_bytes(b'nested')
        outside = self.scratch/'outside.rpt'
        outside.write_bytes(b'outside')
        if os.name != 'nt':
            (source/'linked.rpt').symlink_to(outside)
        staged = self.appmod.RPT/'copy.rpt'
        staged.write_bytes(b'copy')
        self.common.atomic_write_json(self.appmod.FOLDER_CONFIG, {'folder':str(source)})
        try:
            self.assertEqual(self.post('/api/clear-rpt', json={'folder':str(child)}).status_code, 409)
            self.assertTrue(original.exists())
            response = self.post('/api/clear-rpt', json={'folder':str(source)})
            self.assertTrue(response.json['ok'])
            self.assertEqual(response.json['removed_source'], 2)
            self.assertFalse(original.exists())
            self.assertFalse(staged.exists())
            self.assertTrue(spreadsheet.exists())
            self.assertFalse(nested.exists())
            self.assertTrue(outside.exists())
        finally:
            self.appmod.FOLDER_CONFIG.unlink(missing_ok=True)

    def test_04_cleanup_respects_merge_lock(self):
        staged = self.appmod.XLS/'locked.xlsx'
        staged.write_bytes(b'locked')
        self.appmod.LOCK.acquire()
        try:
            self.assertEqual(self.post('/api/reset-session').status_code, 409)
            self.assertTrue(staged.exists())
        finally:
            self.appmod.LOCK.release()
            staged.unlink(missing_ok=True)

    def test_05_json_null_is_a_json_client_error(self):
        response = self.post('/api/run', data='null', content_type='application/json')
        self.assertEqual(response.status_code, 400)
        self.assertTrue(response.is_json)

    def test_06_session_token_is_in_the_served_page(self):
        response = self.client.get('/')
        self.assertIn(self.appmod.SESSION_TOKEN.encode(), response.data)
        self.assertNotIn(b'__PHARMADESK_TOKEN__', response.data)

    def test_07_number_formats(self):
        for text, value in [('0,5',.5),('1.234,56',1234.56),('1,234.56',1234.56),('12.5',12.5),(None,0)]:
            with self.subTest(text=text):
                self.assertAlmostEqual(self.abc.num(text),value)
        for value in ['NaN','Infinity','bad',float('nan')]:
            with self.subTest(value=value), self.assertRaises(ValueError):
                self.abc.num(value)

    def test_08_one_drug_classifies_without_crashing(self):
        rows=[{'tt':100,'hang':'','ven':'E'}]
        self.abc.classify(rows)
        self.assertEqual(rows[0]['hang'],'A')
        self.assertTrue(self.abc.abc_rule_warnings(self.abc.analyze(rows)))

    def test_09_classification_matches_reference_cases(self):
        for index, case in enumerate(json.loads((ROOT/'tests/abc_reference_cases.json').read_text(encoding='utf-8'))):
            with self.subTest(case=index):
                rows=[{'tt':v,'hang':'','ven':'E'} for v in case['values']]
                self.abc.classify(rows,False,case['a'],case['b'])
                self.assertEqual(''.join(r['hang'] for r in rows),case['expected'])

    def four_files(self, packaging, vens=('V','N'), concentration=False):
        folder=self.scratch/('input_'+str(len(list(self.scratch.glob('input_*')))))
        folder.mkdir()
        catalog=[]
        for code,ven in zip(('ABCD','EFGH'),vens):
            row=[None]*27
            for i,v in {1:code,2:'Review drug',4:'Review active',5:'10mg/1ml' if concentration else '10mg',8:'Vien',10:packaging,26:ven}.items():row[i]=v
            catalog.append(row)
        workbook(folder/'dm.xlsx',catalog)
        if concentration:
            data=[[None,'ZZZZ','Review drug 10mg/1ml','Vien',10,None,1000]]
        else:
            data=[[None,'ABCD','Review drug','Vien',10,None,1000],[None,'EFGH','Review drug','Vien',10,None,1000]]
        workbook(folder/'khu.xlsx',data)
        workbook(folder/'bhyt.xlsx',[]);workbook(folder/'noi.xlsx',[])
        return self.abc.prepare_four_files(*(folder/f'{name}.xlsx' for name in ('khu','bhyt','noi','dm')))

    def test_10_missing_packaging_preserves_codes_and_ven(self):
        rows,info=self.four_files(None)
        self.assertEqual(len(rows),2)
        self.assertEqual({r['ven'] for r in rows},{'V','N'})
        self.assertEqual(sum(r['tt'] for r in rows),20000)

    def test_11_conflicting_ven_is_not_silently_merged(self):
        rows,info=self.four_files('Hop')
        self.assertEqual(len(rows),2)
        self.assertTrue(any(r['status']=='VEN không thống nhất' for r in info['reviews']))

    def test_12_concentration_lookup_uses_normalized_units(self):
        rows,info=self.four_files('Hop',('V','V'),concentration=True)
        self.assertEqual(rows[0]['ven'],'V')
        self.assertEqual(rows[0]['hl'],'10mg/1ml')

    def test_name_lookup_preserves_exact_matches_and_ambiguous_prefixes(self):
        folder = self.scratch / 'catalog_matches'
        folder.mkdir()
        catalog = []
        for code, name in [('DM01', 'Thuốc mẫu'), ('DM02', 'Thuốc mẫu Plus')]:
            row = [None] * 27
            row[1:3] = [code, name]
            row[5], row[10], row[26] = '10mg', 'Hộp', 'V'
            catalog.append(row)
        workbook(folder / 'dm.xlsx', catalog)
        workbook(folder / 'empty.xlsx', [])
        workbook(folder / 'orders.xlsx', [
            [None, 'ALT1', 'Thuoc mau Plus', 'Viên', 1, None, 20],
            [None, 'ALT2', 'Thuoc mau Plus 10mg', 'Viên', 2, None, 20],
            [None, 'ALT3', 'Thuoc mau 10mg', 'Viên', 3, None, 20],
        ])
        rows, info = self.abc.prepare_four_files(
            folder / 'orders.xlsx', folder / 'empty.xlsx', folder / 'empty.xlsx', folder / 'dm.xlsx')
        self.assertEqual([(r['ten'], r['ven']) for r in rows],
                         [('Thuốc mẫu Plus', 'V'), ('Thuoc mau Plus 10mg', 'E'), ('Thuốc mẫu', 'V')])
        self.assertIn('Chưa đối chiếu', info['reviews'][1]['status'])

    def test_merge_retains_quantity_parts_and_catalog_group_for_new_code(self):
        from openpyxl.cell.rich_text import CellRichText, TextBlock
        from openpyxl.cell.text import InlineFont

        folder = self.scratch / 'quantity_parts'
        source = folder / 'Excel_xuat'
        source.mkdir(parents=True)
        template = Workbook()
        catalog = template.active
        catalog.title = 'Sheet2'
        catalog.cell(2, 2, 'TEST01')
        catalog.cell(2, 3, 'Phenytoin')
        catalog.cell(2, 6, CellRichText([TextBlock(InlineFont(b=True), '100mg')]))
        catalog.cell(2, 9, 'Viên')
        catalog.cell(2, 15, 'Nhóm mẫu')
        template.create_sheet('In')
        template.create_sheet('Pivot')
        template.save(folder / 'Mau tong.xlsx')
        headers = ['STT', 'Mã', 'Tên thuốc', 'ĐVT', 'Đơn giá', 'Thành tiền']
        workbook(source / 'a.xlsx', [['Kho nhận: Nội'], headers, [1, 'TEST01', 'Phenytoin', 'Viên', 1.5, 5]])
        workbook(source / 'b.xlsx', [['Kho nhận: Ngoại'], headers, [1, 'TEST01', 'Phenytoin', 'Viên', 2, 6],
                                     [2, 'NEW01', 'Phenytoin 100mg', 'Viên', 4, 8]])
        output = folder / 'result.xlsx'
        job = {'root': folder, 'output': output, 'mode': 'boi'}
        with contextlib.redirect_stdout(io.StringIO()):
            runpy.run_path(str(self.root / 'Gop_va_sort_AZ.py'), init_globals={'MERGE_JOB': job})
        report = load_workbook(output, rich_text=True)
        try:
            items = {r[1].value: r for r in report['In'].iter_rows(min_row=4) if r[1].value}
            known, new = items['TEST01'], items['NEW01']
            self.assertEqual(str(known[2].value), 'Phenytoin 100mg (1,5 + 2)')
            self.assertTrue(any(isinstance(part, TextBlock) and part.font.b and '100mg' in part.text
                                for part in known[2].value))
            self.assertEqual((known[3].value, known[5].value), (3.5, 11))
            self.assertEqual((new[0].value, new[3].value), ('Nhóm mẫu', 4))
        finally:
            report.close()

    @staticmethod
    def drug(**kwargs):
        r={'ma':'REVIEW','ten':'Review drug','hc':'Review active','hl':'10mg','qc':'Hop','dvt':'Vien',
           'ven':'E','hang':'A','nhom':'I','gia':100,'sl':1,'tt':100}
        r.update(kwargs)
        return r

    def test_13_excel_formulas_are_exported_as_literal_data(self):
        name=self.abc.export_month_xlsx([self.drug(ten='=1+1')],11,2026)
        wb=load_workbook(self.abc.CFG['data']/'Bao_cao'/name,data_only=False)
        try:
            self.assertEqual(wb['Du_lieu_ABC_VEN']['B2'].value,'=1+1')
            self.assertEqual(wb['Du_lieu_ABC_VEN']['B2'].data_type,'s')
        finally:wb.close()

    def test_14_comparison_does_not_merge_unknown_packaging(self):
        a=self.drug(ma='AAAA',qc='');b=self.drug(ma='BBBB',qc='')
        result=self.abc.compare_month_rows([a,b],[a,b])
        self.assertEqual(result['cur_n'],2)
        self.assertEqual(result['prev_n'],2)
        a=self.drug(ma='AAAA',ven='V');b=self.drug(ma='BBBB',ven='N')
        result=self.abc.compare_month_rows([a,b],[a,b])
        self.assertEqual(result['cur_n'],2)
        self.assertEqual({r['cur_ven'] for r in result['details']},{'V','N'})

    def test_15_report_updates_template_and_does_not_claim_compliance(self):
        folder=self.scratch/'word_input';folder.mkdir(exist_ok=True)
        cur=folder/'current.xlsx'
        workbook(cur,[['Ma duoc','Ten thuoc','Hoat chat','Ham luong','Quy cach','VEN','DVT','Don gia','So luong','Thanh tien','Phan hang ABC'],
                      ['ABCD','AN review','Active','10mg','Hop','N','Vien',100,1,100,'A'],
                      ['EFGH','AV review','Active','10mg','Hop','V','Vien',100,1,100,'A']])
        result=self.abc.generate(cur,12,2026,mode='file',watch=[])
        doc=Document(result['path']);text='\n'.join(p.text for p in doc.paragraphs)
        self.assertIn('THÁNG 12/2026',text)
        self.assertIn('Cần kiểm tra lại phân loại ABC',text)
        self.assertNotIn('Phù hợp với Thông tư 21',text)
        self.assertNotIn('36.025.550.225',text)
        self.assertEqual(len(doc.tables),7)
        header=doc.tables[0].rows[0].cells[1].text
        self.assertIn('tháng 1 năm 2027',header)

    def test_16_failed_report_preserves_history(self):
        self.abc.save_period(5,2026,rows=[self.drug()],stats={'noitru':123})
        before=self.abc._hist_path(5,2026).read_bytes()
        file=self.scratch/'failing.xlsx'
        workbook(file,[['Ten thuoc','VEN','Thanh tien'],['Review','E',100]])
        with patch.object(self.abc,'make_report',side_effect=PermissionError('locked')):
            with self.assertRaises(PermissionError):self.abc.generate(file,5,2026,watch=[])
        self.assertEqual(self.abc._hist_path(5,2026).read_bytes(),before)

    def test_17_distinct_drafts_and_explicit_update(self):
        patient='Patient Name With At Least Forty Characters For Review'
        first=self.post('/api/adr/draft',json={'data':{'ten_bn':patient,'mo_ta':'first'}}).json
        second=self.post('/api/adr/draft',json={'data':{'ten_bn':patient,'mo_ta':'second'}}).json
        self.assertNotEqual(first['name'],second['name'])
        response=self.post('/api/adr/draft',json={'name':first['name'],'data':{'ten_bn':patient,'mo_ta':'updated'}})
        self.assertTrue(response.json['ok'])
        for name,text in [(first['name'],'updated'),(second['name'],'second')]:
            response=self.client.get('/api/adr/draft',query_string={'name':name})
            self.assertEqual(response.json['data']['mo_ta'],text)
        self.assertEqual(self.client.get('/api/adr/draft?name=../bad').status_code,400)

    def test_adr_drafts_skip_invalid_json_objects(self):
        data = self.scratch / "draft_listing"
        drafts = data / "Ban_nhap"
        drafts.mkdir(parents=True)
        for name, content in (("ok", '{"ten_bn":"Sample"}'), ("invalid", "{"), ("array", "[]")):
            (drafts / (name + ".json")).write_text(content, encoding="utf-8")
        with patch.dict(self.adr.CFG, data=data):
            result = self.client.get("/api/adr/drafts")
        self.assertEqual(result.status_code, 200)
        self.assertEqual([row["name"] for row in result.json["drafts"]], ["ok"])

    def test_result_cache_separates_modes_and_refreshes_changed_report(self):
        from zipfile import ZipFile
        app = self.appmod
        paths = {mode: self.scratch / ("result-" + mode + ".xlsx") for mode in ("khoa", "boi")}
        for mode, path in paths.items():
            book = Workbook()
            book.active.title = "In"
            for row in [[mode], ["Subtitle"], ["Header"], ["Group"], ["Group", "A001", 123, 4, "Viên", 20]]:
                book.active.append(row)
            book.save(path)
        # Force a timestamp and size collision instead of relying on clock precision.
        size = max(path.stat().st_size for path in paths.values())
        for path in paths.values():
            with ZipFile(path, "a") as archive:
                archive.comment = b"x" * (size - path.stat().st_size)
            os.utime(path, (1700000000, 1700000000))
        self.assertEqual(len({(p.stat().st_size, p.stat().st_mtime_ns) for p in paths.values()}), 1)
        with patch.dict(app.OUTS, paths), patch.object(app, "_read_report_data", wraps=app._read_report_data) as read:
            for mode in ("khoa", "boi", "khoa"):
                report = app.read_result(mode)
                self.assertEqual(report["title"], mode)
                self.assertEqual(report["items"][0]["name"], "123")
            self.assertEqual(read.call_count, 2)
            paths["boi"].replace(paths["khoa"])
            replaced = app.read_result("khoa")
            self.assertEqual(replaced["title"], "boi")
            self.assertNotEqual(replaced["revision"], report["revision"])
            self.assertEqual(read.call_count, 3)

    def test_18_auc_windows_match_the_concentration_model(self):
        for doses,t12 in [([(0,1000,0)],12), ([(0,1000,1),(12,1000,1),(24,1000,1),(36,1000,1)],1),
                          ([(-12,500,.1),(0,1000,.1),(16,700,1),(32,800,1)],2)]:
            k=math.log(2)/t12;V=50
            iv=[r for r in self.tdm.intervals(doses,k,V,t12,48) if r['ts']>=0]
            for which in (0,1):
                start=24*which;step=.005;n=int(24/step)
                numerical=sum(self.tdm.conc(start+(i+.5)*step,doses,k,V,False,t12=t12)*step for i in range(n))
                self.assertAlmostEqual(self.tdm.window_auc(iv,48,which),numerical,delta=max(.001,numerical*1e-5))
        first=self.tdm.intervals([(0,1000,0)],math.log(2)/12,50,12,48)
        self.assertGreater(self.tdm.window_auc(first,48,0),self.tdm.window_auc(first,48,1))

    def test_19_nonfinite_tdm_inputs_are_rejected(self):
        response=self.post('/api/tdm/vanco/empiric',json={'age':60,'weight':70,'height':170,'scr':1,'thr_peak':'NaN'})
        self.assertEqual(response.status_code,400)
        self.assertFalse(response.json['ok'])
        self.assertNotIn(b': NaN',response.data)

    def test_20_valid_tdm_inputs_remain_successful(self):
        response=self.post('/api/tdm/vanco/empiric',json={'age':60,'weight':70,'height':170,'scr':1})
        self.assertTrue(response.json['ok'])
        self.assertGreater(response.json['with_ld']['auc0_24'],0)
        self.assertGreater(response.json['without_ld']['auc24_48'],0)

    def test_21_invalid_dates_are_skipped_consistently(self):
        self.assertIsNone(self.ttt.to_date('2026-02-30'))
        self.assertIsNone(self.ttt.to_date('30/02/2026',True))
        self.assertEqual(self.ttt.to_date('2026-10-01'),datetime.date(2026,10,1))

    def test_22_inpatient_and_outpatient_events_remain_distinct(self):
        rules={'drugs':{'a':{'ten':'A','codes':['a']},'b':{'ten':'B','codes':['b']}},'pairs':[['a','b']]}
        rows=[]
        for day,encounter in [(datetime.date(2026,10,1),'BA01'),(datetime.date(2026,10,2),'')]:
            for drug in ('a','b'):
                rows.append({'mabn':'PATIENT01','so_ba':encounter,'ten':'Synthetic patient','ns':'1980','day':day,'khoa':'Review','thuoc':drug,'hc':drug,'ma':drug})
        events,_=self.ttt.detect(rows,rules)
        result=self.ttt.aggregate(events,rows,rules,[])
        self.assertEqual(result['n_noi'],1)
        self.assertEqual(result['n_ngoai'],1)
        self.assertEqual(result['noi'][0]['id'],'BA01')

    def test_23_corrupt_input_blocks_partial_merge(self):
        self.appmod.clean_staging()
        workbook(self.appmod.XLS/'valid.xlsx',[['Kho nhận: Nội'],['STT','Mã','Tên thuốc','ĐVT','Đơn giá','Thành tiền'],[1,'REVIEW01','Review drug','Vien',10,1000]])
        (self.appmod.XLS/'corrupt.xlsx').write_bytes(b'not an Excel file')
        out=self.appmod.OUTS['khoa'];out.write_bytes(b'last good report')
        with contextlib.redirect_stdout(io.StringIO()),contextlib.redirect_stderr(io.StringIO()):
            response=self.post('/api/run',json={'export':False,'mode':'boi'})
        self.assertFalse(response.json['ok'])
        self.assertIn('corrupt.xlsx',response.json['log'])
        self.assertEqual(out.read_bytes(),b'last good report')
        (self.appmod.XLS/'corrupt.xlsx').unlink()
        with contextlib.redirect_stdout(io.StringIO()),contextlib.redirect_stderr(io.StringIO()):
            response=self.post('/api/run',json={'export':False,'mode':'boi'})
        self.assertTrue(response.json['ok'],response.json.get('log'))
        new_report = self.appmod.OUTS['khoa']
        self.assertNotEqual(new_report, out)
        self.assertEqual(out.read_bytes(), b'last good report')
        with contextlib.closing(load_workbook(new_report, read_only=True)) as wb:
            self.assertIn('In', wb.sheetnames)


    def test_review_new_drugs_updates_only_selected_codes_and_reuses_names(self):
        from zipfile import ZipFile
        import Gop_va_sort_AZ as merger
        app = self.appmod
        with tempfile.TemporaryDirectory(dir=self.scratch) as temp:
            root = Path(temp)
            template = root / 'Mau tong.xlsx'
            shutil.copy2(ROOT / template.name, template)
            original = template.read_bytes()
            source = root / 'RPT'
            source.mkdir()
            settings = root / 'settings'
            settings.mkdir()
            config = settings / 'SelectedFolder.json'
            self.common.atomic_write_json(config, {'folder': str(source)})
            outs = {mode: root / name for mode, name in app.OUTPUT_NAMES.items()}
            head = ['STT', 'Mã', 'Tên thuốc', 'ĐVT', 'Đơn giá', 'Thành tiền']
            for i, ward in enumerate(('Nội', 'Ngoại'), 1):
                workbook(source / f'{i}.xlsx', [['Kho nhận: ' + ward], head,
                         [1, 'ZZ-001', f'Tên {i} (500 mg)', 'Viên', 1, 10],
                         [2, 'ZZ-002', 'Mẫu khác', 'Viên', 2, 20]])
            with patch.object(app, 'ROOT', root), patch.object(app, 'OUTS', outs), \
                 patch.object(app, 'CONFIG_DIR', settings), patch.object(app, 'FOLDER_CONFIG', config):
                def run():
                    result = self.post('/api/slips/run', json={'excelOnly': True}).json
                    self.assertTrue(result['ok'], result)
                    return result

                report = run()
                pending = report['catalog_review']
                self.assertEqual([i['code'] for i in pending['items']], ['ZZ-001', 'ZZ-002'])
                self.assertEqual(pending['items'][0]['names'], ['Tên 1 (500 mg)', 'Tên 2 (500 mg)'])
                self.assertIn('Khác', pending['groups'])
                self.assertEqual(template.read_bytes(), original)
                output = outs[report['mode']]
                before = load_workbook(output, rich_text=True)
                try:
                    source_rows = list(before['Dulieu'].values)
                    title = [before['In']['A1'].value, before['In']['A2'].value]
                finally:
                    before.close()
                choice = {'code': 'ZZ-001', 'name': '=Tên đã chọn (500 mg)', 'group': 'Nhóm riêng'}
                def save(entries, revision=report['report']['revision']):
                    return self.post('/api/slips/catalog', json={'revision': revision, 'entries': entries})
                for entries in ([dict(choice, name=' ')], [choice, choice], [dict(choice, code='X')]):
                    self.assertEqual(save(entries).status_code, 400)
                self.assertEqual(save([choice], 'old').status_code, 409)
                self.assertEqual(template.read_bytes(), original)
                with patch('catalog_store.os.replace', side_effect=PermissionError):
                    self.assertEqual(save([choice]).status_code, 409)
                self.assertEqual(template.read_bytes(), original)
                # Saving a review uses the completed batch, even though its
                # staged Excel directory has already been removed. None of the
                # expensive input, export or numeric aggregation steps may run.
                with contextlib.ExitStack() as blocked:
                    for owner, name in ((app, 'merge'), (app, 'export_reports'),
                                        (app.slip_source, 'stage'), (merger.pd, 'read_excel'),
                                        (merger.pd, 'ExcelFile'), (merger.pd, 'concat'),
                                        (merger.pd.DataFrame, 'groupby')):
                        blocked.enter_context(patch.object(owner, name,
                            side_effect=AssertionError('Review must not repeat ' + name)))
                    saved = save([choice]).json
                    self.assertTrue(saved['ok'], saved)
                    retry = save([choice]).json
                    self.assertEqual(retry, saved)
                immediate = saved['report']
                self.assertNotEqual(immediate['revision'], report['report']['revision'])
                self.assertEqual(immediate['filename'], output.name)
                self.assertEqual(immediate['expires_on'], report['report']['expires_on'])
                self.assertEqual(immediate['merge_summary'], report['report']['merge_summary'])
                self.assertEqual([row['code'] for row in immediate['items']], ['ZZ-002', 'ZZ-001'])
                item = next(row for row in immediate['items'] if row['code'] == choice['code'])
                self.assertEqual((item['name'], item['group'], item['qty'], item['amount']),
                                 (choice['name'], choice['group'], 2, 20))
                latest = self.client.get('/api/result?mode=boi&preview=1').json
                self.assertEqual(latest['revision'], immediate['revision'])
                self.assertEqual(latest['items'], immediate['items'])
                self.assertEqual(latest['preview'], report['preview'])
                self.assertEqual(latest['merge_summary'], immediate['merge_summary'])
                summary = json.loads((settings / 'MergeSummary-boi.json').read_text(encoding='utf-8'))
                self.assertEqual(summary, {'revision': immediate['revision'],
                                          'summary': immediate['merge_summary']})
                self.assertEqual(self.post('/api/open?mode=boi',
                    json={'revision': report['report']['revision']}).status_code, 409)
                updated_output = load_workbook(output, rich_text=True)
                try:
                    self.assertEqual(list(updated_output['Dulieu'].values), source_rows)
                    self.assertEqual([updated_output['In']['A1'].value,
                                      updated_output['In']['A2'].value], title)
                    for sheet_name, code_col, name_col in (('In', 2, 3), ('Pivot', 1, 2)):
                        sheet = updated_output[sheet_name]
                        row = next(c.row for (c,) in sheet.iter_rows(min_col=code_col, max_col=code_col)
                                   if c.value == choice['code'])
                        self.assertEqual(sheet.cell(row, name_col).value, choice['name'])
                        self.assertEqual(sheet.cell(row, name_col).data_type, 's')
                finally:
                    updated_output.close()
                self.assertEqual(template.with_suffix('.xlsx.bak').read_bytes(), original)
                with ZipFile(io.BytesIO(original)) as old, ZipFile(template) as new:
                    self.assertEqual(old.namelist(), new.namelist())
                    changed = {n for n in old.namelist() if old.read(n) != new.read(n)}
                    self.assertEqual(changed, {'xl/workbook.xml', 'xl/worksheets/sheet6.xml'})
                book = load_workbook(template, rich_text=True)
                try:
                    sheet = book['Sheet2']
                    row = sheet.max_row
                    self.assertEqual(sheet.auto_filter.ref, f'A1:O{row}')
                    self.assertEqual([sheet.cell(row,c).value for c in (2,3,9,15)],
                                     [choice['code'], choice['name'], 'Viên', choice['group']])
                    self.assertEqual(sheet.cell(row,3).data_type, 's')
                finally:
                    book.close()
                updated = run()
                self.assertEqual(updated['report']['items'], immediate['items'])
                self.assertEqual(updated['report']['title'], immediate['title'])
                self.assertEqual(updated['report']['sub'], immediate['sub'])
                self.assertEqual([i['code'] for i in updated['catalog_review']['items']], ['ZZ-002'])
                item = next(i for i in updated['report']['items'] if i['code'] == choice['code'])
                self.assertEqual((item['name'], item['group'], item['qty']), (choice['name'], choice['group'], 2))
                # The second approval must never overwrite an independent template edit.
                with template.open('ab') as stream:
                    stream.write(b'changed')
                reply = save([dict(choice, code='ZZ-002')], updated['report']['revision'])
                self.assertFalse(reply.json['ok'])
                self.assertTrue(template.read_bytes().endswith(b'changed'))

    def test_preview_metadata_preserves_raw_values_and_borrowed_workbook(self):
        app = self.appmod
        for marker in ('NA', 'NaN', 'NULL'):
            with self.subTest(receiver=marker):
                path = self.scratch / ('preview-' + marker + '.xlsx')
                rows = [
                    ['Số PX: PX260007', 'Số PL: K17PL2600023'],
                    ['Kho nhận:', marker],
                    ['Ngày 6 Tháng 12 Năm 2026'],
                ]
                if marker != 'NaN':
                    rows.append(['Cộng khoản: 3'])
                rows.extend([['Mã', 'Tên thuốc'], ['NA', 'Thuốc A'],
                             ['NaN', 'Thuốc B'], ['NULL', 'Thuốc C']])
                workbook(path, rows)
                # Keep the existing fallback rule: without STT or an explicit
                # total, literal NaN is not counted, while NA and NULL are.
                expected = {'px': 'PX260007', 'px3': '007', 'pl': 'K17PL2600023',
                            'kho': marker, 'ngay': '06/12/2026',
                            'lines': '2' if marker == 'NaN' else '3'}

                borrowed = load_workbook(path, read_only=True, data_only=True)
                try:
                    with patch('openpyxl.load_workbook', side_effect=AssertionError('Borrowed workbook must not reopen')), \
                         patch.object(borrowed, 'close', wraps=borrowed.close) as close:
                        self.assertEqual(app.meta(path, borrowed), expected)
                        close.assert_not_called()
                        self.assertEqual(borrowed.worksheets[0].max_row, len(rows))
                        remaining = list(borrowed.worksheets[0].iter_rows(values_only=True))
                        self.assertEqual([row[0] for row in remaining[-3:]], ['NA', 'NaN', 'NULL'])
                finally:
                    borrowed.close()

                owned = load_workbook(path, read_only=True, data_only=True)
                with patch('openpyxl.load_workbook', return_value=owned) as opening, \
                     patch.object(owned, 'close', wraps=owned.close) as closing:
                    self.assertEqual(app.meta(path), expected)
                    opening.assert_called_once_with(path, read_only=True, data_only=True)
                    closing.assert_called_once()

    @contextlib.contextmanager
    def pending_catalog_review(self):
        """A small completed quick-merge batch awaiting a new-code decision."""
        app = self.appmod
        with self.editable_catalog() as root:
            source = root / 'RPT'
            source.mkdir()
            settings = root / 'settings'
            settings.mkdir()
            template = root / 'Mau tong.xlsx'
            outs = {mode: root / name for mode, name in app.OUTPUT_NAMES.items()}
            workbook(source / 'review.xlsx', [
                ['Kho nhận: Nội', 'Số PX: PX260007', 'Số PL: K17PL260007'],
                ['STT', 'Mã', 'Tên thuốc', 'ĐVT', 'Đơn giá', 'Thành tiền'],
                [1, 'NEW-REVIEW', 'Thuốc mới', 'Viên', 3.5, 35],
                [2, '000123', 'Tên nguồn khác', 'Chai', 2, 20],
            ])
            with patch.object(app, 'OUTS', outs), patch.object(app, 'CONFIG_DIR', settings), \
                 patch.object(app, 'slip_folder', return_value=source), patch.object(app, '_slip_review', None):
                initial = self.post('/api/slips/run', json={'excelOnly': True}).json
                self.assertTrue(initial['ok'], initial)
                choice = {'code': 'NEW-REVIEW', 'name': '=Tên đã chọn (50 mg)', 'group': '0.1'}
                body = {'revision': initial['report']['revision'], 'entries': [choice]}
                yield {'template': template, 'source': source / 'review.xlsx',
                       'output': outs[initial['mode']], 'initial': initial,
                       'body': body, 'settings': settings}

    def test_quick_merge_keeps_open_workbook_and_uses_latest_numbered_copy(self):
        from werkzeug.http import parse_options_header
        app = self.appmod
        with patch('merge_outputs.today', return_value=datetime.date(2026, 12, 31)), \
             self.pending_catalog_review() as batch:
            first = batch['output']
            previous = batch['initial']['report']
            self.assertEqual(first, app.ROOT / 'Ket_qua_tong_hop' / 'Phiếu lĩnh khoa Nội - 31-12-2026.xlsx')
            self.assertEqual(previous['filename'], first.name)
            self.assertEqual(previous['expires_on'], '2027-01-01')
            original = first.read_bytes()
            # Keep a real Windows file handle open so replacing the first output would fail.
            with first.open('rb'):
                workbook(batch['source'], [
                    ['Kho nhận: Nội'],
                    ['STT', 'Mã', 'Tên thuốc', 'ĐVT', 'Đơn giá', 'Thành tiền'],
                    [1, '000123', 'Mẫu lần hai', 'Chai', 8, 90],
                ])
                result = self.post('/api/slips/run', json={'excelOnly': True}).json
                self.assertTrue(result['ok'], result)
            self.assertEqual(first.read_bytes(), original)
            second = first.with_name(first.stem + ' (2).xlsx')
            self.assertEqual(app.OUTS['khoa'], second)
            current = result['report']
            self.assertEqual(current['filename'], second.name)
            self.assertNotEqual(current['revision'], previous['revision'])
            self.assertEqual(current['items'][0]['qty'], 8)
            self.assertEqual(self.client.get('/api/result').json, current)
            with patch.object(app, 'IS_WIN', True), patch.object(os, 'startfile', create=True) as launch:
                open_url = '/api/open?mode=khoa'
                self.assertEqual(self.post(open_url, json={'revision': previous['revision']}).status_code, 409)
                self.assertTrue(self.post(open_url, json={'revision': current['revision']}).json['ok'])
                launch.assert_called_once_with(str(second))
            url = '/api/download?mode=khoa&revision='
            with self.client.get(url + previous['revision']) as stale:
                self.assertEqual(stale.status_code, 409)
            with self.client.get(url + current['revision']) as download:
                self.assertEqual(download.status_code, 200)
                _, params = parse_options_header(download.headers['Content-Disposition'])
                self.assertEqual(params['filename'], second.name)
                self.assertEqual(download.data, second.read_bytes())

    def test_multi_ward_repeats_ignore_saved_copies_and_purge_only_managed_results(self):
        app = self.appmod
        with patch('merge_outputs.today', return_value=datetime.date(2027, 1, 2)), \
             self.pending_catalog_review() as batch:
            source = batch['source'].parent
            workbook(source / 'other.xlsx', [
                ['Kho nhận: Ngoại'],
                ['STT', 'Mã', 'Tên thuốc', 'ĐVT', 'Đơn giá', 'Thành tiền'],
                [1, '000123', 'Mẫu', 'Chai', 2, 20],
            ])
            reports = [batch['output']]
            for suffix in ('', ' (2)', ' (3)'):
                result = self.post('/api/slips/run', json={'excelOnly': True}).json
                self.assertTrue(result['ok'], result)
                self.assertEqual(result['mode'], 'boi')
                self.assertEqual(result['report']['filename'], f'Bồi hoàn tủ trực - 02-01-2027{suffix}.xlsx')
                reports.append(app.OUTS['boi'])
            # Copies saved separately must not be treated as new slips or managed outputs.
            copy = source / reports[-1].name
            shutil.copyfile(reports[-1], copy)
            extra = reports[0].parent / 'catalog.xlsx'
            extra.touch()
            self.assertEqual(self.client.get('/api/slips').json['xls'], ['other.xlsx', 'review.xlsx'])
            body = {'folder': str(source)}
            plan = self.post('/api/slips/purge', json=body).json
            self.assertCountEqual(plan['paths'], [str(path) for path in reports])
            done = self.post('/api/slips/purge', json={**body, 'signature': plan['signature']}).json
            self.assertTrue(done['ok'], done)
            self.assertFalse(any(p.exists() for p in reports))
            self.assertFalse(self.client.get('/api/slips').json['has_result'])
            for path in (batch['source'], source / 'other.xlsx', batch['template'], copy, extra):
                self.assertTrue(path.is_file(), path)

    def test_overnight_review_cannot_modify_template_before_first_cleanup(self):
        with patch('merge_outputs.today', return_value=datetime.date(2026, 12, 31)) as day, \
             self.pending_catalog_review() as batch:
            template = batch['template'].read_bytes()
            day.return_value = datetime.date(2027, 1, 1)
            self.assertEqual(self.post('/api/slips/catalog', json=batch['body']).status_code, 409)
            self.assertEqual(batch['template'].read_bytes(), template)

    def test_expired_catalog_update_disappears_while_excel_delays_deletion(self):
        app = self.appmod
        with patch('merge_outputs.today', return_value=datetime.date(2028, 2, 29)) as today, \
             self.pending_catalog_review() as batch:
            saved = self.post('/api/slips/catalog', json=batch['body']).json
            self.assertTrue(saved['ok'], saved)
            self.assertEqual(saved['report']['expires_on'], '2028-03-01')
            path = batch['output']
            retained = {key: batch[key].read_bytes() for key in ('source', 'template')}
            self.assertTrue(self.client.get('/api/slips').json['has_result'])
            lock_file = path.with_name('~$' + path.name)
            lock_file.touch()
            today.return_value = datetime.date(2028, 3, 1)
            self.assertTrue(app.cleanup_expired_reports())
            self.assertTrue(path.is_file())
            self.assertFalse(self.client.get('/api/slips').json['has_result'])
            self.assertNotIn('revision', self.client.get('/api/result').json)
            with self.client.get('/api/download?mode=khoa') as response:
                self.assertEqual(response.status_code, 404)
            lock_file.unlink()
            self.assertFalse(app.cleanup_expired_reports())
            self.assertFalse(path.exists())
            for key, data in retained.items():
                self.assertEqual(batch[key].read_bytes(), data)

    def test_catalog_review_failed_render_or_publish_preserves_both_files_and_retries(self):
        import Gop_va_sort_AZ as merger
        with self.pending_catalog_review() as batch:
            template, output = batch['template'], batch['output']
            original_template, original_output = template.read_bytes(), output.read_bytes()
            with patch.object(merger, 'render_prepared_report', side_effect=OSError('Cannot prepare report')):
                failed = self.post('/api/slips/catalog', json=batch['body'])
            self.assertEqual(failed.status_code, 409, failed.json)
            self.assertEqual(template.read_bytes(), original_template)
            self.assertEqual(output.read_bytes(), original_output)

            replace = os.replace
            publish_attempts = []
            def fail_report_publish(src, dst):
                if Path(dst) == output:
                    publish_attempts.append(str(dst))
                    raise PermissionError('Report is open in Excel')
                return replace(src, dst)
            with patch('catalog_store.os.replace', side_effect=fail_report_publish):
                failed = self.post('/api/slips/catalog', json=batch['body'])
            self.assertEqual(failed.status_code, 409, failed.json)
            self.assertEqual(len(publish_attempts), 1)
            self.assertEqual(template.read_bytes(), original_template)
            self.assertEqual(output.read_bytes(), original_output)
            retry = self.post('/api/slips/catalog', json=batch['body'])
            self.assertTrue(retry.json['ok'], retry.json)
            self.assertEqual(retry.json['report']['items'][0]['code'], 'NEW-REVIEW')
            self.assertEqual((retry.json['report']['items'][0]['qty'], retry.json['report']['items'][0]['amount']),
                             (3.5, 35))

    def test_catalog_review_revalidates_external_changes_before_publish_and_on_retry(self):
        import Gop_va_sort_AZ as merger
        render = merger.render_prepared_report
        for target in ('source', 'template', 'output'):
            with self.subTest(changed=target), self.pending_catalog_review() as batch:
                originals = {key: batch[key].read_bytes() for key in ('source', 'template', 'output')}
                def external_edit(*args, **kwargs):
                    result = render(*args, **kwargs)
                    batch[target].write_bytes(originals[target] + b'external edit')
                    return result
                with patch.object(merger, 'render_prepared_report', side_effect=external_edit):
                    rejected = self.post('/api/slips/catalog', json=batch['body'])
                self.assertEqual(rejected.status_code, 409, rejected.json)
                for key, original in originals.items():
                    self.assertEqual(batch[key].read_bytes(), original + (b'external edit' if key == target else b''))

            with self.subTest(retry_changed=target), self.pending_catalog_review() as batch:
                saved = self.post('/api/slips/catalog', json=batch['body'])
                self.assertTrue(saved.json['ok'], saved.json)
                before = {key: batch[key].read_bytes() for key in ('source', 'template', 'output')}
                batch[target].write_bytes(before[target] + b'external edit')
                with patch.object(merger, 'render_prepared_report', side_effect=AssertionError('Retry must not render')):
                    rejected = self.post('/api/slips/catalog', json=batch['body'])
                self.assertEqual(rejected.status_code, 409, rejected.json)
                for key, original in before.items():
                    self.assertEqual(batch[key].read_bytes(), original + (b'external edit' if key == target else b''))

    def test_catalog_review_summary_failure_retries_without_adding_or_rendering_again(self):
        import Gop_va_sort_AZ as merger
        app = self.appmod
        with self.pending_catalog_review() as batch:
            with patch.object(app, 'atomic_write_json', side_effect=OSError('Summary temporarily unavailable')):
                failed = self.post('/api/slips/catalog', json=batch['body'])
            self.assertEqual(failed.status_code, 409, failed.json)
            saved_template = batch['template'].read_bytes()
            saved_output = batch['output'].read_bytes()
            with patch.object(merger, 'render_prepared_report', side_effect=AssertionError('Retry must not render')):
                retry = self.post('/api/slips/catalog', json=batch['body'])
            self.assertTrue(retry.json['ok'], retry.json)
            self.assertEqual(batch['template'].read_bytes(), saved_template)
            self.assertEqual(batch['output'].read_bytes(), saved_output)
            latest = self.client.get('/api/result?mode=khoa&preview=1').json
            self.assertEqual(latest['revision'], retry.json['report']['revision'])
            self.assertEqual(latest['merge_summary'], batch['initial']['report']['merge_summary'])
            self.assertEqual(latest['preview'], batch['initial']['preview'])

    def test_preview_retains_metadata_and_late_headers_in_wide_formatted_sheets(self):
        path = self.scratch / 'wide-preview.xlsx'
        for code_column, name_column, count_column in ((2, 3, 1), (141, 142, 200)):
            with self.subTest(code_column=code_column):
                book = Workbook()
                sheet = book.active
                sheet.cell(1, 1, 'Số PX: PX260001')
                sheet.cell(2, 1, 'Số PL: K17PL260023')
                sheet.cell(3, 1, 'Kho nhận: Nội')
                sheet.cell(3, 2, 'Ngày 8 Tháng 12 Năm 2026')
                sheet.cell(1, 16384).number_format = '0'
                for column, value in ((code_column, 'Mã'), (name_column, 'Tên thuốc'),
                                      (count_column, 'STT')):
                    sheet.cell(4, column, value)
                for row, code, count in ((5, 'NA', 1), (6, '000123', 2), (7, 'footer', None)):
                    sheet.cell(row, code_column, code)
                    sheet.cell(row, name_column, 'Thuốc mẫu')
                    sheet.cell(row, count_column, count)
                book.save(path)
                book.close()
                original = path.read_bytes()
                expected = {'px': 'PX260001', 'px3': '001', 'pl': 'K17PL260023',
                            'kho': 'Nội', 'ngay': '08/12/2026', 'lines': '2'}
                self.assertEqual(self.appmod.meta(path), expected)
                borrowed = load_workbook(path, read_only=True, data_only=True)
                try:
                    dimensions = (borrowed.active.max_row, borrowed.active.max_column)
                    self.assertEqual(dimensions, (7, 16384))
                    self.assertEqual(self.appmod.meta(path, borrowed), expected)
                    self.assertEqual((borrowed.active.max_row, borrowed.active.max_column), dimensions)
                    self.assertEqual(borrowed.active.cell(5, code_column).value, 'NA')
                finally:
                    borrowed.close()
                self.assertEqual(path.read_bytes(), original)

    def test_quick_merge_reuses_input_workbooks_and_isolates_preview_errors(self):
        from collections import Counter
        import openpyxl
        import Gop_va_sort_AZ as merger

        app = self.appmod
        source = self.scratch / 'shared-preview-source'
        settings = self.scratch / 'shared-preview-settings'
        settings.mkdir()
        header = ['STT', 'Mã', 'Tên thuốc', 'ĐVT', 'Đơn giá', 'Thành tiền']
        labels = ['A/first.xlsx', 'B/first.xlsx', 'z.xlsx']
        staged = ['first.xlsx', 'first_2.xlsx', 'z.xlsx']
        wards = ['Nội', 'Ngoại', 'Cấp cứu']
        for index, (relative, ward, quantity) in enumerate(zip(labels, wards, (1, 2, 4)), 1):
            path = source / relative
            path.parent.mkdir(parents=True, exist_ok=True)
            workbook(path, [
                ['Số PX: PX260001' if index < 3 else '', f'Số PL: K17PL260001{index}'],
                ['Kho nhận: ' + ward], ['Ngày 6 Tháng 12 Năm 2026'], ['Cộng khoản: 1'],
                header, [1, 'NA', 'Mẫu kiểm thử', 'Viên', quantity, quantity * 10],
            ])

        real_open, real_meta, real_parse = openpyxl.load_workbook, app.meta, merger.pd.ExcelFile.parse
        opened, events = [], []
        preview_error = 'Lỗi chỉ ở phần xem trước: ' + 'x' * 140

        def track_open(filename, *args, **kwargs):
            candidate = getattr(filename, 'name', filename)
            if isinstance(candidate, (str, os.PathLike)):
                candidate = Path(candidate)
                if candidate.parent.name == 'Excel_xuat' and candidate.name in staged:
                    opened.append(candidate.name)
            return real_open(filename, *args, **kwargs)

        def collect_preview(path, book=None):
            self.assertIsNotNone(book, 'Quick merge must pass its already-open workbook')
            # pandas may reset read-only worksheet dimensions during parse.
            # Preview must receive the original dimensions and raw cell values.
            self.assertEqual((book.worksheets[0].max_row, book.worksheets[0].max_column), (6, 6))
            events.append(('preview', path.name))
            if path.name == 'z.xlsx':
                raise ValueError(preview_error)
            return real_meta(path, book)

        def parse_after_preview(excel_file, *args, **kwargs):
            name = Path(excel_file.io).name
            self.assertEqual(events[-1], ('preview', name))
            events.append(('parse', name))
            return real_parse(excel_file, *args, **kwargs)

        with patch.object(app, 'slip_folder', return_value=source), patch.object(app, 'CONFIG_DIR', settings), \
             patch('openpyxl.load_workbook', side_effect=track_open), \
             patch.object(app, 'meta', side_effect=collect_preview) as preview_reader, \
             patch.object(merger.pd.ExcelFile, 'parse', new=parse_after_preview):
            response = self.post('/api/slips/run', json={})
        result = response.json
        self.assertTrue(result['ok'], result)
        self.assertEqual(result['mode'], 'boi')
        self.assertEqual(Counter(opened), Counter(staged))
        self.assertEqual(preview_reader.call_count, 3)
        self.assertEqual(events, [(stage, name) for name in staged for stage in ('preview', 'parse')])
        self.assertEqual(result['report']['merge_summary'], {'count': 3, 'wards': wards, 'missing_ward': False})
        preview = result['preview']
        self.assertEqual([row['file'] for row in preview['files']], labels)
        self.assertEqual(preview['wards'], ['Nội', 'Ngoại'])
        for index, row in enumerate(preview['files'][:2], 1):
            self.assertEqual((row['px'], row['px3'], row['pl'], row['kho'], row['ngay'], row['lines']),
                             ('PX260001', '001', f'K17PL260001{index}',
                              wards[index - 1], '06/12/2026', '1'))
        self.assertEqual(preview['files'][2], {'file': 'z.xlsx', 'error': preview_error[:120]})
        item = next(row for row in result['report']['items'] if row['code'] == 'NA')
        self.assertEqual((item['qty'], item['amount']), (7, 70))
        report = load_workbook(app.OUTS['boi'], read_only=True, data_only=True)
        try:
            rows = list(report['Dulieu'].iter_rows(values_only=True))
            file_column = rows[0].index('File nguồn')
            self.assertEqual([row[file_column] for row in rows[1:]], staged)
        finally:
            report.close()

    def test_quick_merge_rescans_and_clean_preserves_source(self):
        app = self.appmod
        source = self.scratch / 'quick-source'
        (source / 'Khoa').mkdir(parents=True)
        settings = self.scratch / 'quick-settings'
        settings.mkdir()
        old_config = settings / 'SelectedFolder.json'
        self.common.atomic_write_json(old_config, {'folder': str(source)})
        header = ['STT', 'Mã', 'Tên thuốc', 'ĐVT', 'Đơn giá', 'Thành tiền']

        def slip(path, ward):
            workbook(path, [['Kho nhận: ' + ward], header, [1, 'Q', 'Thuốc mẫu', 'Viên', 2, 10]])

        with patch.object(app, 'CONFIG_DIR', settings), patch.object(app, 'FOLDER_CONFIG', old_config):
            slip(source / 'first.xlsx', 'Nội')
            self.assertEqual(self.client.get('/api/slips').json['xls'], ['first.xlsx'])
            slip(source / 'Khoa' / 'first.xlsx', 'Ngoại')
            (source / '~$open.xlsx').touch()
            (source / app.OUTPUT_NAMES['khoa']).touch()
            with patch.object(app, 'merge', side_effect=AssertionError('Inspection must not merge')):
                info = self.post('/api/slips/inspect', json={}).json
                self.assertEqual(sorted(info['wards']), ['Ngoại', 'Nội'])
                self.assertEqual((info['count'], info['missing']), (2, 0))
                self.assertEqual(info['signature'], self.client.get('/api/slips').json['signature'])
            merged = self.post('/api/slips/run', json={}).json
            self.assertTrue(merged['ok'], merged)
            self.assertEqual(merged['mode'], 'boi')
            self.assertEqual(sorted(p['file'] for p in merged['preview']['files']), ['Khoa/first.xlsx', 'first.xlsx'])
            with patch.object(app, 'IS_WIN', True), patch.object(os, 'startfile', create=True) as launch:
                current = merged['report']['revision']
                self.assertTrue(self.post('/api/open?mode=boi', json={'revision': current}).json['ok'])
                launch.assert_called_once_with(str(app.OUTS['boi']))
                self.assertEqual(self.post('/api/open?mode=boi', json={'revision': 'older'}).status_code, 409)
                self.assertEqual(launch.call_count, 1)
            self.assertEqual(len(list(settings.glob('pharmadesk-slips-*'))), 0)
            self.assertIn('preview', self.client.get('/api/result?preview=1').json)
            self.assertTrue(self.post('/api/slips/clean', json={}).json['ok'])
            self.assertNotIn('preview', self.client.get('/api/result?preview=1').json)
            self.assertTrue((source / 'first.xlsx').is_file())
            self.assertTrue(app.OUTS['boi'].is_file())
            (source / 'Khoa' / 'first.xlsx').unlink()
            self.assertEqual(self.post('/api/slips/run', json={}).json['mode'], 'khoa')
            old_config.write_text(json.dumps({'folder': str(source / 'missing')}))
            self.assertFalse(self.post('/api/slips/run', json={}).json['ok'])

    def test_purge_requires_current_plan_and_preserves_unrelated_workbooks(self):
        app = self.appmod
        with tempfile.TemporaryDirectory(dir=self.scratch) as temporary:
            root = Path(temporary)
            source = root / "RPT"
            config = root / "settings"
            excel = root / "Excel_xuat"
            for directory in (source, config, excel):
                directory.mkdir()
            report = root / "Tong_hop_phieu_linh_khoa.xlsx"
            rpt = source / "slip.RPT"
            converted = source / "slip.xls"
            other = source / "catalog.xlsx"
            for file in (report, rpt, converted, other, excel / "previous.xlsx"):
                file.touch()
            with patch.object(app, "ROOT", root), patch.object(app, "CONFIG_DIR", config), \
                 patch.object(app, "slip_folder", return_value=source), patch.object(app, "OUTS", {"khoa": report}):
                url = "/api/slips/purge"
                body = {"folder": str(source)}
                plan = self.post(url, json=body).json
                self.assertEqual(plan["counts"], {"rpt": 1, "excel": 3, "temp": 0})
                tmp = source / "slip.tmp"
                tmp.touch()
                self.assertEqual(self.post(url, json={**body, "signature": plan["signature"]}).status_code, 409)
                self.assertTrue(rpt.exists())
                plan = self.post(url, json=body).json
                done = self.post(url, json={**body, "signature": plan["signature"]}).json
                self.assertEqual(done["removed"], 5)
                self.assertTrue(done["ok"])
                self.assertEqual(list(source.iterdir()), [other])
                self.assertFalse(report.exists())

    def test_quick_folder_choice_is_remembered_without_staging(self):
        app = self.appmod
        source = self.scratch / 'quick-picker'
        source.mkdir()
        settings = self.scratch / 'quick-picker-settings'
        settings.mkdir()
        (source / 'picked.RPT').write_bytes(b'fixture')
        with patch.object(app, 'CONFIG_DIR', settings), patch.object(app, 'IS_WIN', True), \
             patch('tkinter.Tk'), patch('tkinter.filedialog.askdirectory', side_effect=[str(source), '']):
            selected = self.post('/api/select-folder', json={'quick': True}).json
            self.assertEqual(selected['rpt'], ['picked.RPT'])
            self.assertTrue(self.post('/api/select-folder', json={'quick': True}).json['cancelled'])
            stored = self.client.get('/api/slips').json
            self.assertEqual(stored['folder'], str(source))
            self.assertTrue(self.client.get('/api/slips', query_string={'known': stored['signature']}).json['unchanged'])
            self.assertFalse((app.RPT / 'picked.RPT').exists())
            response = self.post('/api/slips/run', json={'folder': str(source.parent)})
            self.assertFalse(response.json['ok'])
            self.assertTrue((source / 'picked.RPT').is_file())

    def test_quick_rpt_requires_every_conversion_and_ignores_staged_excel(self):
        app = self.appmod
        source = self.scratch / 'quick-rpt'
        source.mkdir()
        (source / 'shift.RPT').write_bytes(b'RPT fixture')
        (source / 'worksheet.xls').write_bytes(b'Excel fixture')
        config = source / 'SelectedFolder.json'
        def incomplete(script):
            self.assertTrue((script.parent / 'RPT' / 'shift.RPT').exists())
            return 0, 'Fixture conversion with no output'
        with patch.object(app, 'RPT', source), patch.object(app, 'FOLDER_CONFIG', config), \
             patch.object(app, 'IS_WIN', True), patch.object(app, 'export_reports', side_effect=incomplete), \
             patch('Gop_va_sort_AZ.preload_merge_template') as preload, \
             patch.object(app, 'merge', side_effect=AssertionError("must not publish a partial report")):
            inventory = self.client.get('/api/slips').json
            self.assertEqual(inventory['folder'], str(source))
            self.assertEqual(inventory['rpt'], ['shift.RPT'])
            self.assertFalse(self.post('/api/slips/inspect', json={}).json['ok'])
            preload.assert_not_called()
            result = self.post('/api/slips/run', json={}).json
            preload.assert_called_once_with(app.ROOT)
            self.assertFalse(result['ok'])
            self.assertIn('shift.RPT', result['msg'])
            self.assertTrue((source / 'worksheet.xls').is_file())
            with app.LOCK:
                self.assertEqual(self.post('/api/slips/clean', json={}).status_code, 409)
                self.assertEqual(self.post('/api/slips/run', json={}).status_code, 409)

    def test_auto_merge_classifies_wards_and_preserves_slip_numbers(self):
        self.appmod.clean_staging()
        headers = ['STT', 'Mã', 'Tên thuốc', 'ĐVT', 'Đơn giá', 'Thành tiền']

        def slip(name, receiver, pl, px):
            workbook(self.appmod.XLS / name, [
                ['Số PX: ' + px, 'Số PL: ' + pl],
                receiver, headers, [1, 'TEST', 'Thuốc mẫu', 'Viên', 2, 10],
            ])

        def run_report(expected_mode, title, subtitle, **options):
            result = self.post('/api/run', json={'export': False, **options}).json
            self.assertTrue(result['ok'], result['log'])
            self.assertEqual(result['mode'], expected_mode)
            latest = self.client.get('/api/result').json
            self.assertEqual((latest['mode'], latest['title'], latest['sub']), (expected_mode, title, subtitle))
            response = self.client.get('/api/download?mode=' + expected_mode)
            try:
                report = load_workbook(io.BytesIO(response.data))
                try:
                    sheet = report['In']
                    self.assertEqual((sheet['A1'].value, sheet['A2'].value), (title, subtitle))
                    self.assertIn('A1:F1', sheet.merged_cells)
                    self.assertIn('A2:F2', sheet.merged_cells)
                    self.assertFalse(sheet._images)
                finally:
                    report.close()
            finally:
                response.close()

        slip('a.xlsx', ['Kho nhận: Kho Nội'], 'K17PL2600007', 'PX269991')
        slip('b.xlsx', ['KHO NHẬP', '  khoa   NỘI  '], 'K17PL2600023', 'PX269992')
        slip('c.xlsx', ['Kho nhận: Nội   Kho xuất: Kho Chính'], 'K17PL2610007', 'PX269991')
        self.assertEqual(self.client.get('/api/preview').json['wards'], ['Nội'])
        run_report('khoa', 'TỔNG HỢP PHIẾU LĨNH KHOA NỘI', 'Tổng hợp phiếu lĩnh số: 007, 023', mode='boi')

        slip('d.xlsx', ['Kho nhận:', 'Kho xuất: Kho Chính'], 'K00PL2600888', 'PX269994')
        old_report = self.appmod.OUTS['khoa'].read_bytes()
        failed = self.post('/api/run', json={'export': False}).json
        self.assertFalse(failed['ok'])
        self.assertIn('d.xlsx', failed['log'])
        self.assertEqual(self.appmod.OUTS['khoa'].read_bytes(), old_report)
        slip('d.xlsx', ['Kho nhập: Khoa Ngoại'], 'K02PL2600333', 'PX269994')
        run_report('boi', 'TỔNG HỢP PHIẾU BỒI HOÀN TỦ TRỰC', 'Số phiếu xuất kho: 991, 992, 994', mode='khoa')

    def test_receiver_fields_stop_before_headings_and_preserve_distinct_names(self):
        from slip_metadata import receiving_ward, ward_names
        self.assertEqual(receiving_ward([['Kho', 'nhận:', 'Kho Mắt']]), 'Kho Mắt')
        self.assertEqual(receiving_ward([['', 'Kho nhập:'], ['', 'Khoa Ngoại']]), 'Khoa Ngoại')
        self.assertEqual(receiving_ward([['Kho nhận:'], ['STT', 'Mã', 'Tên thuốc']]), '')
        self.assertEqual(receiving_ward([['Kho xuất: Kho dược', 'Số PX: 123']]), '')
        self.assertEqual(ward_names(['Kho Mắt', 'KHOA MẮT', '  Mật  ']), ['Mắt', 'Mật'])

    def test_auto_merge_uses_converted_workbooks(self):
        self.appmod.clean_staging()
        headers = ['STT', 'Mã', 'Tên thuốc', 'ĐVT', 'Đơn giá', 'Thành tiền']
        workbook(self.appmod.XLS/'a.xlsx', [['Kho nhận: Nội'], headers, [1, 'A', 'Mẫu', 'Viên', 1, 10]])
        def convert(_cmd):
            workbook(self.appmod.XLS/'b.xlsx', [['Kho nhận: Ngoại', 'Số PX: 125'], headers, [1, 'A', 'Mẫu', 'Viên', 2, 20]])
            return 0, 'Conversion complete'
        with patch.object(self.appmod, 'IS_WIN', True), patch.object(self.appmod, 'sh', side_effect=convert):
            result = self.post('/api/run', json={'export': True}).json
        self.assertTrue(result['ok'], result['log'])
        self.assertEqual(result['mode'], 'boi')
        self.assertEqual(self.client.get('/api/result?mode=boi').json['sub'], 'Số phiếu xuất kho: 125')

    def test_template_contains_only_empty_data_prototypes(self):
        doc = Document(self.root / 'TUONG_TAC' / 'Mau_tuong_tac_thuoc.docx')
        for index in (1, 3, 4):
            table = doc.tables[index]
            self.assertEqual(len(table.rows), 2)
            self.assertTrue(any(c.text.strip() for c in table.rows[0].cells))
            self.assertTrue(all(not c.text.strip() for c in table.rows[1].cells))

    def test_duplicate_slips_checked_before_replacing_output(self):
        from Gop_va_sort_AZ import merge_reports
        folder = self.scratch / 'duplicate_inputs'
        folder.mkdir()
        output = self.scratch / 'duplicate_result.xlsx'
        first, second = folder/'a.xlsx', folder/'b.xlsx'
        job = {'source_dir': folder, 'root': self.root, 'output': output,
               'source_labels': {'a.xlsx': 'A/Phieu.rpt', 'b.xlsx': 'B/Phieu.rpt'}}
        rows = [['Kho nhận: Nội', 'Số PX: PX260001'],
                ['STT', 'Mã', 'Tên thuốc', 'Đơn giá', 'Thành tiền'], [1, 'TEST', 'Mẫu', 2, 20]]
        workbook(first, rows)
        workbook(second, [['Kho nhận: Nội', 'Số PX: PX270001'], *rows[1:]])
        merge_reports(job, lambda _: None)
        previous = output.read_bytes()
        workbook(second, rows)
        with self.assertRaisesRegex(ValueError, 'A/Phieu.rpt.*B/Phieu.rpt'):
            merge_reports(job, lambda _: None)
        for path in (first, second):
            workbook(path, [['Kho nhận: Nội'], *rows[1:]])
        with self.assertRaisesRegex(ValueError, 'Phát hiện phiếu trùng'):
            merge_reports(job, lambda _: None)
        self.assertEqual(output.read_bytes(), previous)

    def test_merge_recognises_uppercase_price_and_aborts_on_bad_detail(self):
        from Gop_va_sort_AZ import merge_reports
        folder = self.scratch / 'numeric_inputs'
        folder.mkdir()
        src = folder / 'rows.xlsx'
        output = self.scratch / 'checked.xlsx'
        job = {'source_dir': folder, 'output': output, 'root': self.root}
        header = ['STT', 'Mã', 'Tên thuốc', 'ĐƠN GIÁ', 'Thành tiền']
        workbook(src, [['Kho nhận: Nội'], header, [1, 'NA', 'Thuốc mẫu', '7,5', 20]])
        record = merge_reports(job, lambda _: None)[0]
        self.assertEqual((record['code'], record['qty']), ('NA', 7.5))
        expected = output.read_bytes()
        for columns, row, message in [
            (header, [1, None, 'Thuốc', 3, 4], 'Dòng 2: thiếu mã'),
            (header, [1, 'TEST', 'Thuốc', 'lỗi', 4], 'Dòng 2: Đơn giá'),
            (header[:3], [1, 'TEST', 'Thuốc'], 'Dòng 1: thiếu cột')]:
            workbook(src, [columns, row])
            with self.assertRaisesRegex(ValueError, 'rows.xlsx.*' + message):
                merge_reports(job, lambda _: None)
            self.assertEqual(output.read_bytes(), expected)

    def test_ambiguous_catalog_requires_review_for_all_four_file_outputs(self):
        folder = self.scratch / 'reviewed_four_files'
        folder.mkdir()
        paths = {k: folder / (k + '.xlsx') for k in ('khu', 'bhyt', 'noi', 'dm')}
        def catalog_line(code, ven, dose):
            r = [None] * 27
            r[1], r[2], r[4], r[5], r[8], r[10], r[26] = code, 'Thuốc mẫu', 'Mẫu', dose, 'Viên', 'Hộp', ven
            return r
        def request_four(endpoint, review_id=''):
            uploads = {k: (io.BytesIO(v.read_bytes()), v.name) for k, v in paths.items()}
            if endpoint == 'compare-month':
                prev = folder / 'previous.xlsx'
                workbook(prev, [['Tên thuốc','VEN','Thành tiền'],['Mẫu','V',15]])
                uploads['prev'] = (io.BytesIO(prev.read_bytes()), prev.name)
            return self.post('/api/abc/' + endpoint, data=dict(
                uploads, four='1', opts=json.dumps({'month': 8, 'year': 2025, 'confirm_prev_period': True}), review_id=review_id))
        workbook(paths['bhyt'], [])
        workbook(paths['noi'], [])
        workbook(paths['khu'], [[None, 'NEW1', 'Thuoc mau 50mg', 'Viên', 2, None, 10]])
        for order in [('V', 'N'), ('N', 'V')]:
            workbook(paths['dm'], [catalog_line('M001', order[0], '10mg'), catalog_line('M002', order[1], '10mg')])
            rows, info = self.abc.prepare_four_files(*(paths[k] for k in ('khu','bhyt','noi','dm')))
            self.assertEqual((rows[0]['hl'], rows[0]['ven']), ('', 'E'))
            self.assertIn('Chưa đối chiếu', info['reviews'][0]['status'])
        workbook(paths['khu'], [[None, 'NEW1', 'Thuoc mau 10mg', 'Viên', 2, None, 10]])
        info = request_four('inspect-four').json
        self.assertIn('Chưa đối chiếu', info['reviews'][0]['status'])
        for endpoint in ('generate-four', 'export-month', 'compare-month'):
            self.assertEqual(request_four(endpoint).status_code, 400)
            self.assertTrue(request_four(endpoint, info['review_id']).json['ok'])
        workbook(paths['khu'], [[None, 'NEW1', 'Thuoc mau 10mg', 'Viên', 3, None, 10]])
        self.assertEqual(request_four('export-month', info['review_id']).status_code, 400)

    def test_same_day_visits_and_daily_cross_visit_pairs(self):
        day = datetime.date(2026, 3, 1)
        rules = {'drugs': {d: {'ten': d, 'codes':[d]} for d in ('a','b')}, 'pairs':[['a','b']]}
        def calculate(orders):
            rows = [dict(mabn='TEST', day=day, so_ba=visit, ma=drug, ten='Mẫu', ns='', khoa='Khoa',
                         thuoc='', hc='') for visit, drug in orders]
            events, _ = self.ttt.detect(rows, rules)
            return self.ttt.aggregate(events, rows, rules, [])
        split = calculate([('BA01','a'), ('','b')])
        self.assertEqual((split['n_noi'], split['n_ngoai'], len(split['cross_visit'])), (0,0,1))
        self.assertEqual(split['pairs'][0]['n'], 1)
        out = self.scratch / 'interactions.docx'
        self.ttt.make_report(out, 3, 2026, split, self.root / 'TUONG_TAC' / 'Mau_tuong_tac_thuoc.docx')
        self.assertEqual(Document(out).tables[-1].rows[1].cells[1].text, 'TEST')
        both = calculate([(visit, drug) for visit in ('BA01','') for drug in ('a','b')])
        self.assertEqual((both['n_noi'],both['n_ngoai'],len(both['cross_visit'])), (1,1,0))
        self.ttt.make_report(out, 3, 2026, both, self.root / 'TUONG_TAC' / 'Mau_tuong_tac_thuoc.docx')
        doc = Document(out)
        self.assertEqual(doc.tables[-1].cell(1, 2).text, 'TEST')
        self.assertIn('1 đơn thuốc ngoại trú', ' '.join(p.text for p in doc.paragraphs))

    def test_late_tdm_sample_requires_dose_history(self):
        payload = dict(dose1=1000, tinf1=2, tau=12, weight=70, t1=2, c1=30, c2=15)
        url = '/api/tdm/vanco/two'
        for steady in ('Y', 'N'):
            for t2 in (10, 11):
                params = dict(payload, steady=steady, t2=t2)
                for decision in ('','given'):
                    response = self.post(url, json=dict(params, intervening_dose=decision))
                    self.assertEqual(response.status_code, 400)
                response = self.post(url, json=dict(params, intervening_dose='held'))
                self.assertTrue(response.json['ok'])
                self.assertTrue(response.json['warnings'])
        self.assertTrue(self.post(url, json=dict(payload, t2=9.9)).json['ok'])

    def test_failed_sync_preserves_bytes_and_supports_retry(self):
        source = self.scratch / 'sync_inputs'
        source.mkdir()
        src = source / 'synctest.rpt'
        dest = self.appmod.RPT / src.name
        src.write_bytes(b'first')
        self.assertTrue(self.appmod.sync_selected_folder(source)['ok'])
        src.write_bytes(b'updated source')
        def fail_copy(source_path, destination):
            Path(destination).write_bytes(b'partial')
            raise OSError('simulated copy failure')
        with patch.object(shutil, 'copy2', side_effect=fail_copy):
            result = self.appmod.sync_selected_folder(source)
        self.assertFalse(result['ok'])
        self.assertIn(src.name, result['msg'])
        self.assertEqual(dest.read_bytes(), b'first')
        self.assertTrue(self.appmod.sync_selected_folder(source)['ok'])
        self.assertEqual(dest.read_bytes(), src.read_bytes())

    def test_sheet_selection_preserves_header_score_and_row_count(self):
        path = self.scratch / 'many_sheets.xlsx'
        wb = Workbook()
        wb.active.append(['Chú thích'])
        for name, count in [('Nhỏ',1), ('Lớn',3), ('Cùng kích thước',3)]:
            ws = wb.create_sheet(name)
            ws.append(['Tên thuốc','VEN','Thành tiền'])
            for i in range(count):
                ws.append([f'Mẫu {i}', 'V', 10])
        wb.save(path)
        rows, info = self.abc.read_drug_file(path)
        self.assertEqual((info['sheet'], len(rows)), ('Lớn',3))
        rows, info = self.abc.read_drug_file(path, 'Nhỏ')
        self.assertEqual((info['sheet'], len(rows)), ('Nhỏ',1))


    def test_browser_refresh_counts_files_without_reading_or_exporting(self):
        from threading import Thread
        from werkzeug.serving import make_server
        try:
            from playwright.sync_api import expect, sync_playwright
        except ImportError:
            self.skipTest('Kiểm thử giao diện cần Playwright và Chromium.')
        app = self.appmod
        with tempfile.TemporaryDirectory(dir=self.scratch) as temp, sync_playwright() as driver:
            executable = shutil.which('chromium') or driver.chromium.executable_path
            if not Path(executable).is_file():
                self.skipTest('Chưa cài Chromium cho kiểm thử giao diện.')
            source = Path(temp)
            (source / 'Ca sáng').mkdir()
            (source / 'Ca sáng' / '01.RPT').touch()
            (source / '01.xls').touch()
            with patch.object(app, 'slip_folder', return_value=source), \
                 patch.object(app, 'export_reports') as export, patch.object(app, 'preview_rows') as preview, \
                 patch.object(app.slip_source, 'stage') as stage:
                server = make_server('127.0.0.1', 0, app.app, threaded=True)
                thread = Thread(target=server.serve_forever)
                thread.start()
                try:
                    browser = driver.chromium.launch(executable_path=executable)
                    page = browser.new_page()
                    page.goto(f'http://127.0.0.1:{server.server_port}/')
                    expect(page.locator('#slipFileCount')).to_have_text('1 tệp RPT')
                    (source / '02.rpt').touch()
                    page.locator('#slipRefresh').click()
                    expect(page.locator('#slipStatus')).to_contain_text('2 RPT · 1 Excel')
                    expect(page.locator('#slipFileCount')).to_have_text('2 tệp RPT')
                    expect(page.locator('#mergeSteps [aria-current=step]')).to_contain_text('Nhận phiếu')
                    expect(page.locator('#wardSummary')).to_be_empty()
                    export.assert_not_called()
                    preview.assert_not_called()
                    stage.assert_not_called()
                finally:
                    server.shutdown()
                    thread.join()
                    server.server_close()

    def test_browser_adr_draft_lifecycle(self):
        import threading
        from werkzeug.serving import make_server
        try:
            from playwright.sync_api import sync_playwright, expect
        except ImportError:
            self.skipTest('Kiểm thử giao diện cần Playwright và Chromium.')
        server = make_server('127.0.0.1', 0, self.appmod.app, threaded=True)
        thread = threading.Thread(target=server.serve_forever)
        thread.start()
        try:
            with sync_playwright() as driver:
                executable = shutil.which('chromium') or driver.chromium.executable_path
                if not Path(executable).is_file():
                    self.skipTest('Chưa cài Chromium cho kiểm thử giao diện.')
                browser = driver.chromium.launch(executable_path=executable)
                try:
                    page = browser.new_page()
                    page.on('dialog', lambda dialog: dialog.accept())
                    page.goto(f'http://127.0.0.1:{server.server_port}/')
                    controls = page.locator('#slipPanel')
                    clean = controls.get_by_role('button', name='Làm sạch', exact=True)
                    expect(controls).to_be_visible()
                    expect(clean).to_be_visible()
                    page.locator('#sidebarToggle').click()
                    page.locator('#tabAdr').click()
                    expect(controls).to_be_hidden()
                    expect(clean).to_be_hidden()
                    name = page.locator('[data-ap="ten_bn"]')
                    select = page.locator('#adrDraftSel')
                    save = page.get_by_role('button', name='Lưu bản nháp', exact=True)
                    name.fill('Biểu mẫu giả lập')
                    with page.expect_response(lambda r: r.url.endswith('/api/adr/draft') and r.request.method == 'POST') as first:
                        save.click()
                    draft = first.value.json()['name']
                    expect(select).to_have_value(draft)
                    page.get_by_role('button', name='Báo cáo mới', exact=True).click()
                    expect(select).to_have_value('')
                    select.select_option(draft)
                    page.get_by_role('button', name='Mở', exact=True).click()
                    expect(name).to_have_value('Biểu mẫu giả lập')
                    total = select.locator('option').count()
                    name.fill('Bản nháp đã chỉnh sửa')
                    with page.expect_response(lambda r: r.url.endswith('/api/adr/drafts')) as updated:
                        save.click()
                    self.assertEqual(len(updated.value.json()['drafts']), total - 1)
                    expect(select).to_have_value(draft)
                    expect(select.locator('option:checked')).to_contain_text('Bản nháp đã chỉnh sửa')
                    page.get_by_role('button', name='Xóa nháp', exact=True).click()
                    expect(select).to_have_value('')
                    expect(select.locator('option')).to_have_count(total - 1)
                    page.locator('#tabGop').click()
                    expect(controls.get_by_role("button", name="Tổng hợp", exact=True)).to_be_visible()
                    expect(clean).to_be_visible()
                finally:
                    browser.close()
        finally:
            server.shutdown()
            thread.join()
            server.server_close()


    @contextlib.contextmanager
    def editable_catalog(self):
        """A disposable template; exercise the real API without touching the bundled catalog."""
        from openpyxl.cell.rich_text import CellRichText, TextBlock
        from openpyxl.cell.text import InlineFont
        with tempfile.TemporaryDirectory(dir=self.scratch, prefix='catalog_editor_') as tmp:
            root = Path(tmp)
            wb = Workbook()
            sheet = wb.active
            sheet.title = 'Sheet2'
            for column, title in [(2, 'MÃ'), (3, 'TÊN DƯỢC'), (6, 'HÀM LƯỢNG'),
                                  (9, 'ĐVT'), (15, 'PHÂN NHÓM'), (16, 'Ghi chú riêng')]:
                sheet.cell(1, column, title)
            for row, code, name, strength, group in [
                (2, 'NS001', 'Natri clorid', '0,9%', '2.1'),
                (3, 'NS001', 'Natri clorid', '0,9%', '2.1'),
                (4, '000123', 'Thuốc thử', '10mg', '1.1'),
                (5, 'NS001X', 'Thuốc khác', '', 'Khác'),
            ]:
                sheet.cell(row, 2, code)
                sheet.cell(row, 3, name)
                sheet.cell(row, 6, CellRichText([TextBlock(InlineFont(b=True), strength)]) if strength else '')
                sheet.cell(row, 9, 'Chai')
                sheet.cell(row, 15, group)
                sheet.cell(row, 16, 'Giữ nguyên ghi chú')
            wb.create_sheet('In')
            wb.create_sheet('Pivot')
            wb.save(root / 'Mau tong.xlsx')
            (root / 'reports').mkdir()
            with patch.object(self.appmod, 'ROOT', root):
                yield root

    def catalog_get(self, query=''):
        response = self.client.get('/api/catalog/drugs', query_string={'q': query})
        self.assertEqual(response.status_code, 200, response.get_json())
        self.assertTrue(response.json['ok'])
        return response.json

    @contextlib.contextmanager
    def crystal_fixture_reader(self):
        """Keep Crystal's .xls filenames while using OOXML fixtures without a Windows converter."""
        import Gop_va_sort_AZ as merger
        read = merger.pd.read_excel
        def read_fixture(path, *args, **kwargs):
            if Path(path).suffix == '.xls':
                kwargs['engine'] = 'openpyxl'
                with Path(path).open('rb') as stream:
                    return read(stream, *args, **kwargs)
            return read(path, *args, **kwargs)
        with patch.object(merger.pd, 'read_excel', side_effect=read_fixture):
            yield

    def test_catalog_search_and_edit_preserve_template_and_share_both_outputs(self):
        from zipfile import ZipFile
        from catalog_store import catalog_name_column
        from Gop_va_sort_AZ import merge_reports
        import rpt_test
        with self.editable_catalog() as root:
            template = root / 'Mau tong.xlsx'
            original = template.read_bytes()
            found = self.catalog_get('ns001')
            self.assertEqual(found['items'][0]['code'], 'NS001')
            self.assertEqual(len([r for r in found['items'] if r['code'] == 'NS001']), 1)
            self.assertEqual(self.catalog_get('thuoc thu')['items'][0]['code'], '000123')
            edited_name = 'Nước muối sinh lý (chai dùng ngoài)'
            saved = self.post('/api/catalog/drugs', json={
                'revision': found['revision'], 'code': 'NS001', 'name': edited_name, 'group': 'Dung dịch dùng ngoài'})
            self.assertEqual(saved.status_code, 200, saved.json)
            self.assertTrue(saved.json['ok'])
            self.assertTrue(saved.json['changed'])
            self.assertEqual(template.with_suffix('.xlsx.bak').read_bytes(), original)
            self.assertNotEqual(saved.json['revision'], found['revision'])
            current = self.catalog_get('nuoc muoi sinh ly')
            self.assertEqual(current['items'][0]['name'], edited_name)
            self.assertEqual(current['items'][0]['group'], 'Dung dịch dùng ngoài')
            with ZipFile(io.BytesIO(original)) as before, ZipFile(template) as after:
                self.assertEqual(set(before.namelist()), set(after.namelist()))
                changed = [name for name in before.namelist() if before.read(name) != after.read(name)]
                self.assertEqual(changed, ['xl/worksheets/sheet1.xml'])
            book = load_workbook(template, rich_text=True)
            try:
                sheet = book['Sheet2']
                name_column = catalog_name_column(sheet)
                self.assertEqual(name_column, 17)
                for row in (2, 3):
                    self.assertEqual(sheet.cell(row, 3).value, 'Natri clorid')
                    self.assertEqual(str(sheet.cell(row, 6).value), '0,9%')
                    self.assertEqual(sheet.cell(row, 16).value, 'Giữ nguyên ghi chú')
                    self.assertEqual(sheet.cell(row, name_column).value, edited_name)
                    self.assertEqual(sheet.cell(row, 15).value, 'Dung dịch dùng ngoài')
            finally:
                book.close()
            source = root / 'source'
            source.mkdir()
            workbook(source / 'normal.xlsx', [
                ['Kho nhận: Nội'], ['STT', 'Mã', 'Tên thuốc', 'ĐVT', 'Đơn giá', 'Thành tiền'],
                [1, 'NS001', 'Tên từ phiếu nguồn', 'Chai', 7, 12]])
            normal = merge_reports({'root': root, 'source_dir': source, 'output': root / 'normal.xlsx'}, lambda _: None)
            compare = root / 'comparison'
            (compare / 'Excel_xuat').mkdir(parents=True)
            for name, quantity in [('before', 3), ('after', 5)]:
                workbook(compare / 'Excel_xuat' / (name + '.xls'), [
                    ['Kho nhận: Nội'], ['STT', 'Mã', 'Tên thuốc', 'ĐVT', 'Thực xuất', 'Đơn giá'],
                    [1, 'NS001', 'Tên khác trên phiếu ' + name, 'Chai', quantity, 12]])
            with patch.object(rpt_test, 'ROOT', root), self.crystal_fixture_reader(), contextlib.redirect_stdout(io.StringIO()):
                info = {}
                difference = rpt_test.merge_test(compare, root / 'difference.xlsx', 'before.rpt', 'after.rpt',
                                                 report_info=info)
            exported = load_workbook(root / 'difference.xlsx', read_only=True, data_only=True)
            try:
                self.assertEqual(info['title'], exported['In']['A1'].value)
            finally:
                exported.close()
            for rows in (normal, difference):
                self.assertEqual(str(rows[0]['name']), edited_name)
                self.assertEqual(rows[0]['group'], 'Dung dịch dùng ngoài')
                self.assertEqual(rows[0]['code'], 'NS001')
            self.assertEqual(normal[0]['qty'], 7)
            self.assertEqual(difference[0]['qty'], 2)
            self.assertEqual(difference[0]['price'], 12)

    def test_catalog_group_only_keeps_original_rich_text_and_leading_zero_code(self):
        from catalog_store import catalog_name_column
        from openpyxl.cell.rich_text import CellRichText, TextBlock
        import Gop_va_sort_AZ as merger
        with self.editable_catalog() as root:
            found = self.catalog_get('000123')
            item = found['items'][0]
            self.assertEqual(item['code'], '000123')
            response = self.post('/api/catalog/drugs', json={
                'revision': found['revision'], 'code': item['code'], 'name': item['name'], 'group': 'Nhóm mới'})
            self.assertEqual(response.status_code, 200, response.json)
            book = load_workbook(root / 'Mau tong.xlsx', rich_text=True)
            try:
                self.assertIsNone(catalog_name_column(book['Sheet2']))
                strength = book['Sheet2']['F4'].value
                self.assertIsInstance(strength, CellRichText)
                self.assertTrue(any(isinstance(p, TextBlock) and p.font.b for p in strength))
                self.assertEqual(book['Sheet2']['B4'].value, '000123')
            finally:
                book.close()
            source = root / 'Excel_xuat'
            source.mkdir()
            workbook(source / 'after.xls', [
                ['STT', 'Mã', 'Tên thuốc', 'ĐVT', 'Thực xuất', 'Đơn giá'],
                [1, '000123', 'Tên nguồn', 'Chai', 2, 9],
                [2, 'NS001', 'Tên khác trên phiếu', 'Chai', 3, 12]])
            # A template without overrides is common. Detect the absent column
            # once, rather than scanning the catalog again for every drug.
            # Observe both aliases so a fallback inside catalog_name_override
            # cannot hide repeated detection behind the imported function.
            with self.crystal_fixture_reader(), \
                 patch.object(merger, 'catalog_name_column', wraps=catalog_name_column) as find_column, \
                 patch('catalog_store.catalog_name_column', find_column):
                rows = merger.merge_reports({'root': root, 'source_dir': source, 'output': root / 'difference.xlsx',
                                             'test': True, 'zero_baseline': True, 'after_name': 'after.rpt'}, lambda _: None)
                find_column.assert_called_once()
            by_code = {row['code']: row for row in rows}
            self.assertEqual(set(by_code), {'000123', 'NS001'})
            self.assertEqual(str(by_code['000123']['name']), item['name'])
            self.assertIsInstance(by_code['000123']['name'], CellRichText)
            self.assertEqual((by_code['000123']['group'], by_code['000123']['qty']), ('Nhóm mới', 2))
            self.assertEqual((str(by_code['NS001']['name']), by_code['NS001']['group'], by_code['NS001']['qty']),
                             ('Natri clorid 0,9%', '2.1', 3))

    def test_catalog_format_only_round_trip_and_excel(self):
        from Gop_va_sort_AZ import merge_reports
        from catalog_store import catalog_name_column, display_name_runs
        with self.editable_catalog() as root:
            found = self.catalog_get('NS001')
            item = found['items'][0]
            self.assertEqual(item['name_runs'], [['Natri clorid ', False], ['0,9%', True]])
            runs = [['Natri', True], [' clorid ', False], ['0,9%', True]]
            def save(revision, runs):
                response = self.post('/api/catalog/drugs', json=dict(
                    revision=revision, code=item['code'], name=item['name'], group=item['group'], name_runs=runs))
                self.assertEqual(response.status_code, 200, response.json)
                return response.json
            saved = save(found['revision'], runs)
            self.assertTrue(saved['changed'])
            self.assertEqual(self.catalog_get('NS001')['items'][0]['name_runs'], runs)
            self.assertFalse(save(saved['revision'], runs)['changed'])
            template = load_workbook(root / 'Mau tong.xlsx', rich_text=True)
            try:
                sheet = template['Sheet2']
                for row in (2, 3):
                    value = sheet.cell(row, catalog_name_column(sheet)).value
                    self.assertEqual(display_name_runs(value), tuple(map(tuple, runs)))
            finally:
                template.close()
            source = root / 'source'
            source.mkdir()
            workbook(source / 'slip.xlsx', [['Kho nhận: Nội'], ['STT', 'Mã', 'Tên thuốc', 'ĐVT', 'Đơn giá', 'Thành tiền'],
                                           [1, 'NS001', 'Tên nguồn', 'Chai', 3, 12]])
            path = root / 'out.xlsx'
            merge_reports({'root': root, 'source_dir': source, 'output': path}, lambda _: None)
            book = load_workbook(path, rich_text=True)
            try:
                printed = next(row[2].value for row in book['In'].iter_rows() if row[1].value == 'NS001')
                for value in (printed, book['Pivot']['B4'].value):
                    self.assertEqual(display_name_runs(value), tuple(map(tuple, runs)))
            finally:
                book.close()
            cleared = save(saved['revision'], [[item['name'], False]])
            self.assertTrue(cleared['changed'])
            self.assertEqual(self.catalog_get('NS001')['items'][0]['name_runs'], [[item['name'], False]])

    def test_browser_catalog_bold_selected_words_and_reopen(self):
        from threading import Thread
        from werkzeug.serving import make_server
        try:
            from playwright.sync_api import expect, sync_playwright
        except ImportError:
            self.skipTest('Kiểm thử giao diện cần Playwright và Chromium.')
        with self.editable_catalog() as root, sync_playwright() as driver:
            executable = shutil.which('chromium') or driver.chromium.executable_path
            if not Path(executable).is_file():
                self.skipTest('Chưa cài Chromium cho kiểm thử giao diện.')
            (root / 'ui').mkdir()
            shutil.copy2(self.root / 'ui' / 'index.html', root / 'ui')
            server = make_server('127.0.0.1', 0, self.appmod.app, threaded=True)
            thread = Thread(target=server.serve_forever)
            thread.start()
            try:
                browser = driver.chromium.launch(executable_path=executable)
                page = browser.new_page()
                page.goto(f'http://127.0.0.1:{server.server_port}/')
                open_editor = page.locator('#openDrugCatalog')
                open_editor.click()
                drug = page.locator('#drugCatalogResults [data-code="NS001"]')
                drug.click()
                name = page.get_by_role('textbox', name='Tên hiển thị')
                name.press('Home')
                name.press('Shift+End')
                page.keyboard.insert_text('💊 Natri clorid 0,9%')
                name.press('End')
                for _ in '0,9%':
                    name.press('Shift+ArrowLeft')
                name.press('Control+b')
                name.press('Home')
                for _ in '💊 ':
                    name.press('ArrowRight')
                for _ in 'Natri':
                    name.press('Shift+ArrowRight')
                page.locator('#drugCatalogBold').click()
                save = page.locator('#drugCatalogSave')
                with page.expect_response(lambda r: r.url.endswith('/api/catalog/drugs') and r.request.method == 'POST') as posted:
                    save.click()
                runs = [['💊 ', False], ['Natri', True], [' clorid ', False], ['0,9%', True]]
                self.assertEqual(posted.value.json()['item']['name_runs'], runs)
                expect(save).to_be_disabled()
                page.locator('#drugCatalogClose').click()
                open_editor.click()
                drug.click()
                self.assertEqual(name.locator('strong').all_text_contents(), ['Natri', '0,9%'])
                browser.close()
            finally:
                server.shutdown()
                thread.join()
                server.server_close()

    def test_add_catalog_drug_validates_new_code_and_notifies_publisher(self):
        route = "/api/catalog/drugs/add"
        with self.editable_catalog() as root, patch.object(self.appmod, "catalog_sync") as sync:
            path = root / "Mau tong.xlsx"
            before = path.read_bytes()
            sync.role = "publish"
            body = dict(revision=self.catalog_get()["revision"], code="000010", source_name="Thuốc mới",
                        unit="Lọ", strength="10 mg", group="Nhóm 1")
            self.assertEqual(self.client.post(route, json=body).status_code, 403)
            with self.appmod.LOCK:
                self.assertEqual(self.post(route, json=body).status_code, 409)
            sync.role = "receive"
            self.assertEqual(self.post(route, json=body).status_code, 403)
            sync.role = "publish"
            for key in ("code", "source_name", "unit", "group"):
                self.assertEqual(self.post(route, json=dict(body, **{key: "  "})).status_code, 400)
            for invalid in ({"code": "NS001"}, {"revision": "stale"}):
                self.assertEqual(self.post(route, json=dict(body, **invalid)).status_code, 409)
            self.assertEqual(path.read_bytes(), before)
            sync.wake.assert_not_called()
            added = self.post(route, json=body)
            self.assertEqual(added.status_code, 200, added.json)
            sync.wake.assert_called_once()
            self.assertEqual(added.json["item"]["name"], "Thuốc mới 10 mg")
            self.assertEqual(added.json["item"]["code"], "000010")
            self.assertEqual(path.with_suffix(".xlsx.bak").read_bytes(), before)
            self.assertEqual(self.catalog_get("000010")["items"][0], added.json["item"])
            retry = self.post(route, json=dict(body, revision=added.json["revision"]))
            self.assertEqual(retry.status_code, 409)
            self.assertEqual(self.catalog_get("000010")["matched"], 1)

    def test_catalog_sync_uses_local_session_and_receiver_is_read_only(self):
        module = self.appmod
        base = '/api/catalog/sync'
        for action in ['/config', '/pair', '/now']:
            self.assertEqual(self.client.post(base + action, json={}).status_code, 403)
            self.assertEqual(self.post(base + action, json={}, headers={'Origin': 'https://other.invalid'}).status_code, 403)
        with self.editable_catalog() as root:
            path = root / 'Mau tong.xlsx'
            original = path.read_bytes()
            service = module.CatalogSync(path, root / 'settings', module._apply_received_catalog)
            with patch.object(module, 'catalog_sync', service):
                self.assertEqual(self.client.get(base).json['role'], 'off')
                self.assertEqual(self.post(base + '/pair', json={}).status_code, 400)
                self.assertEqual(self.post(base + '/config', json={'role': 'unknown'}).status_code, 400)
                peer = {'host': '192.168.1.12', 'token': 'test-read-key', 'fingerprint': 'test-pin'}
                with patch('catalog_lan.pair', return_value=peer):
                    paired = self.post(base + '/config', json={'role': 'receive', 'host': peer['host'], 'code': '01234567'})
                for response in (paired, self.client.get(base), self.post(base + '/now', json={})):
                    self.assertEqual(response.json['role'], 'receive')
                    self.assertNotIn('test-read-key', response.text)
                    self.assertNotIn('test-pin', response.text)
                    self.assertNotIn('01234567', response.text)
                edit = dict(revision=self.catalog_get('NS001')['revision'], code='NS001', name='Tên mới', group='2.3')
                self.assertEqual(self.post('/api/catalog/drugs', json=edit).status_code, 403)
                self.assertEqual(path.read_bytes(), original)
                self.assertEqual(self.post(base + '/config', json={'role': 'off'}).json['role'], 'off')
                self.assertTrue(self.post('/api/catalog/drugs', json=edit).json['ok'])
                self.assertNotIn('test-read-key', service.config.read_text(encoding='utf8'))

    def test_catalog_sync_defers_while_merging_reviewing_or_updating(self):
        import rpt_test
        module = self.appmod
        review = {'revision': 'r1', 'catalog': {'items': [{'code': 'Other'}]}, 'preview': {'retained': True}}
        with self.editable_catalog() as root, patch.object(module, '_slip_review', review):
            path = root / 'Mau tong.xlsx'
            original = path.read_bytes()
            revision = self.catalog_get('NS001')['revision']

            def apply():
                return module._apply_received_catalog(path, revision, [{'code': 'NS001', 'group': '2.4'}])

            self.assertIsNone(apply())
            self.post('/api/slips/review-done', json={'revision': 'stale'})
            self.assertIsNone(apply())
            self.post('/api/slips/review-done', json={'revision': 'r1'})
            with module.LOCK:
                self.assertIsNone(apply())
            with rpt_test.LOCK:
                self.assertIsNone(apply())
            with patch.object(module, '_updating', True):
                self.assertIsNone(apply())
            self.assertEqual(path.read_bytes(), original)
            self.assertTrue(apply()['changed'])
            self.assertEqual(module._active_posts, 0)
            self.assertEqual(self.catalog_get('NS001')['items'][0]['group'], '2.4')
            self.assertTrue(module._slip_review['preview']['retained'])
            self.assertEqual(path.with_suffix('.xlsx.bak').read_bytes(), original)

    def test_catalog_rejects_stale_revision_unknown_code_and_invalid_input(self):
        with self.editable_catalog() as root:
            template = root / 'Mau tong.xlsx'
            found = self.catalog_get('NS001')
            valid = dict(revision=found['revision'], code='NS001', name='Tên đã chọn', group='Nhóm đã chọn')
            original = template.read_bytes()
            for changes in [{'code': 'NOT_IN_CATALOG'}, {'name': ''}, {'name': '  '},
                            {'name_runs': [['Khác', True]]}, {'name_runs': [['Tên đã chọn', 1]]},
                            {'name': 'x' * 256}, {'group': ''}, {'group': '\x00'}, {'revision': 123}]:
                with self.subTest(changes=changes):
                    response = self.post('/api/catalog/drugs', json=dict(valid, **changes))
                    self.assertIn(response.status_code, (400, 409), response.json)
                    self.assertFalse(response.json['ok'])
                    self.assertEqual(template.read_bytes(), original)
            first = self.post('/api/catalog/drugs', json=valid)
            self.assertEqual(first.status_code, 200, first.json)
            saved = template.read_bytes()
            backup = template.with_suffix('.xlsx.bak').read_bytes()
            stale = self.post('/api/catalog/drugs', json=dict(valid, name='Ghi đè từ cửa sổ cũ'))
            self.assertEqual(stale.status_code, 409, stale.json)
            self.assertEqual(template.read_bytes(), saved)
            self.assertEqual(template.with_suffix('.xlsx.bak').read_bytes(), backup)

    def test_catalog_save_requires_session_and_does_not_process_slips(self):
        with self.editable_catalog() as root:
            found = self.catalog_get('NS001')
            body = dict(revision=found['revision'], code='NS001', name='Nước muối dùng ngoài', group='2.2')
            self.assertEqual(self.client.post('/api/catalog/drugs', json=body).status_code, 403)
            self.assertEqual(self.post('/api/catalog/drugs', json=body,
                                      headers={'Origin': 'https://review.invalid'}).status_code, 403)
            self.appmod.LOCK.acquire()
            try:
                self.assertEqual(self.post('/api/catalog/drugs', json=body).status_code, 409)
            finally:
                self.appmod.LOCK.release()
            with patch.object(self.appmod, 'merge') as merge, \
                 patch.object(self.appmod, 'export_reports') as export, \
                 patch.object(self.appmod.slip_source, 'stage') as stage:
                response = self.post('/api/catalog/drugs', json=body)
                self.assertEqual(response.status_code, 200, response.json)
                merge.assert_not_called()
                export.assert_not_called()
                stage.assert_not_called()

    def test_catalog_compare_json_print_and_excel_keep_literal_display_name(self):
        import rpt_test
        with self.editable_catalog() as root:
            found = self.catalog_get('NS001')
            name = '=Nước muối (dùng ngoài) <b>nguyên văn</b>'
            saved = self.post('/api/catalog/drugs', json={
                'revision': found['revision'], 'code': 'NS001', 'name': name, 'group': 'Dung dịch'})
            self.assertEqual(saved.status_code, 200, saved.json)
            def converted(files, folder):
                source = folder / 'Excel_xuat'
                source.mkdir()
                paths = {}
                for key in files:
                    paths[key] = source / (key + '.xls')
                    workbook(paths[key], [['STT', 'Mã', 'Tên thuốc', 'ĐVT', 'Thực xuất', 'Đơn giá'],
                                          [1, 'NS001', 'Nguồn', 'Chai', 4, 12]])
                return paths
            with patch.object(rpt_test, 'ROOT', root), patch.object(rpt_test, 'DATA', root / 'reports'), \
                 patch.object(rpt_test, 'convert_rpt', side_effect=converted), self.crystal_fixture_reader(), \
                 contextlib.redirect_stdout(io.StringIO()):
                from catalog_store import display_name_runs
                literal = '<b>nguyên văn</b>'
                for bold in (False, True):
                    runs = [[name.removesuffix(literal), False], [literal, True]] if bold else [[name, False]]
                    if bold:
                        formatted = self.post('/api/catalog/drugs', json=dict(
                            revision=saved.json['revision'], code='NS001', name=name, group='Dung dịch', name_runs=runs))
                        self.assertEqual(formatted.status_code, 200, formatted.json)
                    response = self.post('/api/test/compare', data={'after': (io.BytesIO(b'fixture'), 'after.rpt')})
                    self.assertEqual(response.status_code, 200, response.json)
                    self.assertTrue(response.json['ok'], response.json)
                    self.assertEqual(response.json['rows'][0]['name'], name)
                    self.assertEqual(response.json['rows'][0]['name_runs'], runs)
                    token = response.json['token']
                    with self.client.get('/api/test/' + token + '/print') as preview:
                        html = preview.data.decode()
                    self.assertIn('&lt;b&gt;nguyên văn&lt;/b&gt;', html)
                    self.assertEqual('<strong>&lt;b&gt;nguyên văn&lt;/b&gt;</strong>' in html, bold)
                    with self.client.get('/api/test/' + token + '/excel') as output:
                        book = load_workbook(io.BytesIO(output.data), rich_text=True)
                    try:
                        rows = [r for r in book['In'].iter_rows() if len(r) > 2 and r[1].value == 'NS001']
                        self.assertEqual(str(rows[0][2].value), name)
                        self.assertEqual(display_name_runs(rows[0][2].value), tuple(map(tuple, runs)))
                        self.assertEqual(rows[0][2].data_type, 's')
                    finally:
                        book.close()


if __name__=='__main__':
    unittest.main()

