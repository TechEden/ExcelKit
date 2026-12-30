"""ExcelKit 冒烟测试：覆盖页面、授权状态、上传、分类拆分、固定行数拆分、多表合并。

使用临时 APP_DATA_DIR，不会污染仓库目录；可在本机或 GitHub Actions 中直接运行：
    python -m unittest discover -s tests -v
"""
import io
import os
import shutil
import sys
import tempfile
import time
import unittest

BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
TEST_DATA_DIR = tempfile.mkdtemp(prefix='excelkit-test-')
os.environ['APP_DATA_DIR'] = TEST_DATA_DIR
os.environ['FLASK_PORT'] = '5001'
os.environ.setdefault('FLASK_DEBUG', '0')
os.makedirs(os.path.join(TEST_DATA_DIR, 'license'), exist_ok=True)
shutil.copy(
    os.path.join(BASE_DIR, 'license', 'public_key.pem'),
    os.path.join(TEST_DATA_DIR, 'license', 'public_key.pem'),
)
if BASE_DIR not in sys.path:
    sys.path.insert(0, BASE_DIR)

from openpyxl import Workbook, load_workbook  # noqa: E402
from app import app  # noqa: E402
import core  # noqa: E402


def make_xlsx_bytes(rows, sheet_title='数据'):
    wb = Workbook()
    ws = wb.active
    ws.title = sheet_title
    for row in rows:
        ws.append(row)
    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf.getvalue()


def poll_job(client, url, timeout=20):
    deadline = time.time() + timeout
    last = {}
    while time.time() < deadline:
        resp = client.get(url)
        last = resp.get_json() or {}
        if last.get('status') in ('done', 'error', 'cancelled'):
            return last
        time.sleep(0.15)
    raise AssertionError('任务超时：%r' % (last,))


class ExcelKitSmokeTest(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.client = app.test_client()

    @classmethod
    def tearDownClass(cls):
        shutil.rmtree(TEST_DATA_DIR, ignore_errors=True)

    def upload(self, filename, content):
        resp = self.client.post(
            '/upload',
            data={'file': (io.BytesIO(content), filename)},
            content_type='multipart/form-data',
        )
        self.assertEqual(resp.status_code, 200, resp.get_data(as_text=True)[:300])
        return resp.get_json()

    def test_pages_and_license_status(self):
        for path in ('/', '/split', '/merge'):
            resp = self.client.get(path)
            self.assertEqual(resp.status_code, 200, path)
            self.assertIn('Excel', resp.get_data(as_text=True))
        self.assertIn('ExcelKit', self.client.get('/').get_data(as_text=True))
        status = self.client.get('/license/status').get_json()
        self.assertTrue(status.get('enabled'))
        self.assertEqual(status.get('plan_code'), 'trial')
        self.assertEqual(status.get('monthly_limit'), core.DEFAULT_TRIAL_LIMIT)
        self.assertTrue(status.get('machine_code'))

    def test_upload_rejects_non_xlsx(self):
        resp = self.client.post(
            '/upload',
            data={'file': (io.BytesIO(b'not an excel file'), 'notes.txt')},
            content_type='multipart/form-data',
        )
        self.assertEqual(resp.status_code, 400)

    def test_split_by_category(self):
        content = make_xlsx_bytes([
            ['姓名', '部门', '金额'],
            ['张三', '财务', 100],
            ['李四', '销售', 200],
            ['王五', '财务', 300],
        ])
        meta = self.upload('台账.xlsx', content)
        session_id = meta['session_id']
        self.assertEqual(meta['sheets'], ['数据'])

        resp = self.client.post('/split', json={
            'session_id': session_id,
            'sheet_name': '数据',
            'split_column': 2,
            'header_rows': 1,
            'group_values': ['财务', '销售'],
            'output_path_mode': 'by_file_time',
            'split_category_name': '部门',
        })
        self.assertEqual(resp.status_code, 200, resp.get_data(as_text=True)[:300])
        data = resp.get_json()
        self.assertEqual(data['total'], 2)
        by_group = {item['group_value']: item for item in data['results']}
        self.assertEqual(set(by_group), {'财务', '销售'})
        self.assertEqual(by_group['财务']['row_count'], 2)
        self.assertEqual(by_group['销售']['row_count'], 1)

        finance_file = os.path.join(data['output_dir'], by_group['财务']['filename'])
        self.assertTrue(os.path.isfile(finance_file), finance_file)
        ws = load_workbook(finance_file).active
        self.assertEqual(ws.max_row, 3)  # 表头 + 2 行
        self.assertEqual(ws.cell(row=2, column=1).value, '张三')
        self.assertEqual(ws.cell(row=3, column=1).value, '王五')

    def test_split_fixed_rows(self):
        content = make_xlsx_bytes([
            ['序号', '名称'],
            [1, 'A'], [2, 'B'], [3, 'C'], [4, 'D'], [5, 'E'],
        ])
        meta = self.upload('固定行数.xlsx', content)
        resp = self.client.post('/split_fixed_rows/start', json={
            'session_id': meta['session_id'],
            'sheet_names': ['数据'],
            'sheet_configs': {'数据': {'header_rows': 1}},
            'rows_per_file': 2,
        })
        self.assertEqual(resp.status_code, 200, resp.get_data(as_text=True)[:300])
        job = poll_job(self.client, '/split/progress/%s' % resp.get_json()['job_id'])
        self.assertEqual(job.get('status'), 'done', job)
        result = job.get('result') or {}
        files = result.get('results') or result.get('files') or []
        self.assertEqual(len(files), 3, result)

    def test_merge_folder(self):
        source_dir = tempfile.mkdtemp(prefix='excelkit-merge-', dir=TEST_DATA_DIR)
        for name, rows in (
            ('一月.xlsx', [['姓名', '部门', '金额'], ['张三', '财务', 100], ['李四', '销售', 200]]),
            ('二月.xlsx', [['姓名', '部门', '金额'], ['王五', '财务', 300]]),
        ):
            with open(os.path.join(source_dir, name), 'wb') as f:
                f.write(make_xlsx_bytes(rows))

        scan = self.client.post('/merge/scan-folder', json={'folder_path': source_dir})
        self.assertEqual(scan.status_code, 200, scan.get_data(as_text=True)[:300])
        scan_data = scan.get_json()
        filenames = [f['filename'] for f in scan_data['files']]
        self.assertEqual(sorted(filenames), ['一月.xlsx', '二月.xlsx'])

        analysis = self.client.post('/merge/analyze-folder-sheets', json={
            'folder_path': source_dir,
            'filenames': filenames,
        })
        self.assertEqual(analysis.status_code, 200, analysis.get_data(as_text=True)[:300])
        self.assertIn('数据', analysis.get_json()['sheet_names'])

        start = self.client.post('/merge/start', json={
            'folder_path': source_dir,
            'filenames': filenames,
            'sheet_names': ['数据'],
            'output_filename': 'merged_test.xlsx',
        })
        self.assertEqual(start.status_code, 200, start.get_data(as_text=True)[:300])
        job = poll_job(self.client, '/merge/progress/%s' % start.get_json()['job_id'])
        self.assertEqual(job.get('status'), 'done', job)
        merged_path = os.path.join(core.OUTPUT_DIR, os.path.basename(source_dir), 'merged_test.xlsx')
        self.assertTrue(os.path.isfile(merged_path), merged_path)
        ws = load_workbook(merged_path).active
        names = [ws.cell(row=r, column=1).value for r in range(2, ws.max_row + 1)]
        self.assertEqual(names, ['张三', '李四', '王五'])


if __name__ == '__main__':
    unittest.main()
