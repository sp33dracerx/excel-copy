import hashlib
from pathlib import Path
import subprocess
import sys
import tempfile
import unittest
from datetime import datetime
from openpyxl import Workbook, load_workbook
from excel_copy import copy_values


class CopyTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self.tmp.cleanup)
        self.root = Path(self.tmp.name)
        self.src = self.root / 'source.xlsx'
        self.out = self.root / 'out.xlsx'
        w = Workbook()
        w.active.title = 'Data'
        w.active.append([42, False, 'text', datetime(2020, 1, 2)])
        w.active['F3'] = '=literal'
        w.active['F3'].data_type = 's'
        w.create_sheet('Other')['A1'] = 99
        w.save(self.src)
        w.close()

    def test_values_coordinates_and_source_immutable(self):
        before = self.src.read_bytes()
        self.assertEqual(copy_values(self.src, self.out)['values_copied'], 5)
        w = load_workbook(self.out)
        self.addCleanup(w.close)
        self.assertEqual(w.active['A1'].value, 42)
        self.assertIs(w.active['B1'].value, False)
        self.assertEqual(w.active['D1'].value, datetime(2020, 1, 2))
        self.assertEqual(w.active['F3'].data_type, 's')
        self.assertEqual(w.active['F3'].value, '=literal')
        self.assertEqual(self.src.read_bytes(), before)
        self.assertEqual(w.sheetnames, ['Data'])

    def test_sheet_selection(self):
        copy_values(self.src, self.out, sheet='Other')
        w = load_workbook(self.out)
        self.addCleanup(w.close)
        self.assertEqual(w.active['A1'].value, 99)

    def test_output_rejection(self):
        self.out.write_bytes(b'keep')
        for p in [self.out, self.src]:
            with self.assertRaises(ValueError):
                copy_values(self.src, p)
        self.assertEqual(self.out.read_bytes(), b'keep')

    def test_formula_error_and_missing_sheet(self):
        for value in ['=1+2', '#DIV/0!']:
            w = load_workbook(self.src)
            w.active['A1'] = value
            w.save(self.src)
            w.close()
            with self.assertRaises(ValueError):
                copy_values(self.src, self.out)
            self.assertFalse(self.out.exists())
        with self.assertRaises(ValueError):
            copy_values(self.src, self.out, sheet='Missing')

    def test_bad_format(self):
        self.src.write_bytes(b'bad')
        with self.assertRaises(Exception):
            copy_values(self.src, self.out)
        self.assertFalse(self.out.exists())
        with self.assertRaises(ValueError):
            copy_values(self.src, self.root / 'out.xlsm')

    def test_size_limit(self):
        w = load_workbook(self.src)
        w.active['XFD20'] = 1
        w.save(self.src)
        w.close()
        with self.assertRaises(ValueError):
            copy_values(self.src, self.out)

    def test_publication_race_no_clobber_and_temp_cleanup(self):
        from unittest.mock import patch
        def race(src, dst):
            Path(dst).write_bytes(b'concurrent')
            raise FileExistsError('race')
        with patch('excel_copy.os.link', side_effect=race):
            with self.assertRaises(FileExistsError):
                copy_values(self.src, self.out)
        self.assertEqual(self.out.read_bytes(), b'concurrent')
        self.assertEqual(sorted(p.name for p in self.root.iterdir()), ['out.xlsx', 'source.xlsx'])

    def test_actual_cli(self):
        script = str(Path(__file__).resolve().parents[1] / 'excel_copy.py')
        run = subprocess.run([sys.executable, script, str(self.src), str(self.out)], capture_output=True, text=True)
        self.assertEqual(run.returncode, 0, run.stderr)
        self.assertIn('"values_copied": 5', run.stdout)
        run = subprocess.run([sys.executable, script, str(self.src), str(self.out)], capture_output=True)
        self.assertEqual(run.returncode, 2)
