import http.server
import io
from pathlib import Path
import subprocess
import sys
import tarfile
import tempfile
import threading
import unittest

from openpyxl import load_workbook
import yaml

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
from export_plugin_images import PluginError, read_images, write_excel
SCRIPT = Path(__file__).resolve().parents[1] / 'export_plugin_images.py'


def package(path, images, member='/manifest.yaml'):
    content = yaml.safe_dump({'spec': {'relatedImages': images}}).encode()
    with tarfile.open(path, 'w:gz') as archive:
        info = tarfile.TarInfo(member)
        info.size = len(content)
        archive.addfile(info, io.BytesIO(content))


class Tests(unittest.TestCase):
    def test_manifest_paths_types_and_missing(self):
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / 'p.tgz'
            for name in ['/manifest.yaml', './manifest.yaml', 'manifest.yaml']:
                package(path, ['registry/a:1', {'name': 'b', 'image': 'registry/b:2'}], name)
                self.assertEqual(read_images(path), ['registry/a:1', 'registry/b:2'])
            package(path, ['r:a'], 'nested/manifest.yaml')
            with self.assertRaises(PluginError):
                read_images(path)
            package(path, [None])
            with self.assertRaises(PluginError):
                read_images(path)

    def test_excel_merges_blank_extension_and_literal_names(self):
        with tempfile.TemporaryDirectory() as tmp:
            output = Path(tmp) / 'out.xlsx'
            write_excel([('=package.tgz', [f'r/image:{i}' for i in range(5)], '', 'local'),
                         ('one.tgz', ['r/one:1'], '', 'local')], output)
            wb = load_workbook(output)
            ws = wb['镜像清单']
            self.assertEqual(ws['A1'].value, 'extension name')
            self.assertEqual({str(m) for m in ws.merged_cells.ranges}, {'A2:A6', 'B2:B6'})
            self.assertIsNone(ws['A2'].value)
            self.assertEqual(ws['B2'].value, '=package.tgz')
            self.assertEqual(ws['B2'].data_type, 's')
            self.assertEqual(ws['C6'].value, 'r/image:4')
            self.assertEqual(ws['B7'].value, 'one.tgz')
            wb.close()

    def test_url_and_directory_integration_partial_failure_and_redaction(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            package(root / 'sample.tgz', ['r/a:1', 'r/b:2'])
            package(root / 'empty.tgz', [])
            class Handler(http.server.SimpleHTTPRequestHandler):
                def __init__(self, *a, **kw):
                    super().__init__(*a, directory=tmp, **kw)
                def log_message(self, *a):
                    pass
            server = http.server.ThreadingHTTPServer(('127.0.0.1', 0), Handler)
            worker = threading.Thread(target=server.serve_forever, daemon=True)
            worker.start()
            try:
                base = f'http://127.0.0.1:{server.server_port}'
                urls = root / 'urls.txt'
                urls.write_text(f'# comment\n\n{base}/sample.tgz?q-sign-time=1;2&q-signature=SECRET\n{base}/missing.tgz?q-signature=SECRET\n')
                result = subprocess.run([sys.executable, '-u', str(SCRIPT), '--urls', str(urls),
                                         '--packages', tmp, '--output', str(root / 'out.xlsx'),
                                         '--retries', '0'], capture_output=True, text=True)
                self.assertEqual(result.returncode, 1, result.stderr)
                self.assertNotIn('SECRET', result.stdout + result.stderr)
                self.assertIn('HTTP 404', result.stdout)
                self.assertIn('4 个插件任务', result.stdout)
                wb = load_workbook(root / 'out.xlsx')
                self.assertEqual(wb['处理结果'].max_row, 5)
                self.assertEqual(wb['镜像清单']['C2'].value, 'r/a:1')
                self.assertIn('A2:A3', {str(m) for m in wb['镜像清单'].merged_cells.ranges})
                wb.close()
            finally:
                server.shutdown()
                server.server_close()
                worker.join()


if __name__ == '__main__':
    unittest.main()
