"""CLI runtime failures do not echo filesystem or workbook details."""
import json
from pathlib import Path
import subprocess
import sys
import tempfile
import unittest
from openpyxl import Workbook, load_workbook
from excel_copy import copy_values


class DiagnosticsTests(unittest.TestCase):
    @staticmethod
    def run_cli(*args):
        script = Path(__file__).resolve().parents[1] / 'excel_copy.py'
        return subprocess.run([sys.executable, str(script), *map(str, args)],
                              capture_output=True, text=True, timeout=15)

    def rejected(self, result):
        self.assertEqual(result.returncode, 2)
        self.assertEqual(result.stdout, '')
        self.assertEqual(result.stderr, 'error: workbook export failed\n')

    @staticmethod
    def workbook(path, value=7):
        book = Workbook()
        book.active['A1'] = value
        book.save(path)
        book.close()

    def test_missing_source_and_output_parent(self):
        with tempfile.TemporaryDirectory() as d:
            source = Path(d) / 'private-source-marker.xlsx'
            output = Path(d) / 'private-output-marker.xlsx'
            self.rejected(self.run_cli(source, output))
            self.assertFalse(output.exists())
            self.workbook(source)
            raw = source.read_bytes()
            self.rejected(self.run_cli(source, Path(d) / 'private-dir' / 'out.xlsx'))
            self.assertEqual(source.read_bytes(), raw)
            self.assertFalse(output.exists())

    def test_formula_invalid_sheet_and_archive(self):
        with tempfile.TemporaryDirectory() as d:
            source, output = Path(d)/'source.xlsx', Path(d)/'out.xlsx'
            self.workbook(source, '=1+1')
            raw = source.read_bytes()
            self.rejected(self.run_cli(source, output))
            self.rejected(self.run_cli(source, output, '--sheet', 'private-sheet-marker'))
            self.assertEqual(source.read_bytes(), raw)
            self.assertFalse(output.exists())
            source.write_bytes(b'private-invalid-package-marker')
            self.rejected(self.run_cli(source, output))
            self.assertEqual(source.read_bytes(), b'private-invalid-package-marker')

    def test_existing_output_and_api_detail_preserved(self):
        with tempfile.TemporaryDirectory() as d:
            source, output = Path(d)/'source.xlsx', Path(d)/'out.xlsx'
            self.workbook(source)
            output.write_bytes(b'keep-output')
            raw = source.read_bytes()
            self.rejected(self.run_cli(source, output))
            self.assertEqual(output.read_bytes(), b'keep-output')
            self.assertEqual(source.read_bytes(), raw)
            with self.assertRaisesRegex(ValueError, 'output must be a new path'):
                copy_values(source, output)

    def test_success_and_usage_unchanged(self):
        with tempfile.TemporaryDirectory() as d:
            source, output = Path(d)/'source.xlsx', Path(d)/'out.xlsx'
            self.workbook(source)
            raw = source.read_bytes()
            result = self.run_cli(source, output)
            self.assertEqual(result.returncode, 0, result.stderr)
            self.assertEqual(result.stderr, '')
            self.assertEqual(json.loads(result.stdout), {
                'sheet': 'Sheet', 'values_copied': 1, 'output': str(output)})
            book = load_workbook(output, read_only=True)
            self.assertEqual(book.active['A1'].value, 7)
            book.close()
            self.assertEqual(source.read_bytes(), raw)
        self.assertEqual(self.run_cli('--help').returncode, 0)
        self.assertEqual(self.run_cli().returncode, 2)


if __name__ == '__main__':
    unittest.main()
