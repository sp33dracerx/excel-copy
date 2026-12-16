from pathlib import Path
import subprocess
import sys
import tempfile
import unittest
from unittest.mock import patch
import warnings
from zipfile import ZipFile, ZIP_DEFLATED
from openpyxl import Workbook
import excel_copy


class PreflightTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.source = Path(self.temp.name) / 'source.xlsx'
        self.output = Path(self.temp.name) / 'output.xlsx'

    def archive(self, names):
        with warnings.catch_warnings():
            warnings.simplefilter('ignore', UserWarning)
            with ZipFile(self.source, 'w', compression=ZIP_DEFLATED) as archive:
                for name in names: archive.writestr(name, b'<r/>' if name.lower().endswith(('.xml', '.rels')) else b'x')

    def test_canonical_names_and_directory_entries(self):
        self.archive(['xl/', 'xl/worksheets/sheet1.xml', '[Content_Types].xml'])
        before = self.source.read_bytes()
        excel_copy.preflight(self.source)
        self.assertEqual(self.source.read_bytes(), before)

    def test_duplicate_and_ambiguous_names(self):
        for names in (['a', 'a'], ['a', 'A'], ['a', 'a/'], ['../a'], ['/a'],
                      ['a//b'], ['a/./b'], ['C:a'], ['a\\b'], ['a\nb']):
            with self.subTest(names=names):
                self.archive(names)
                with self.assertRaises(ValueError): excel_copy.preflight(self.source)

    def test_count_and_size_boundaries(self):
        self.archive(['a', 'b'])
        with patch.object(excel_copy, 'MAX_MEMBERS', 2): excel_copy.preflight(self.source)
        with patch.object(excel_copy, 'MAX_MEMBERS', 1):
            with self.assertRaises(ValueError): excel_copy.preflight(self.source)
        self.archive(['a'])
        size = self.source.stat().st_size
        with patch.object(excel_copy, 'MAX_ARCHIVE_BYTES', size): excel_copy.preflight(self.source)
        with patch.object(excel_copy, 'MAX_ARCHIVE_BYTES', size-1):
            with self.assertRaises(ValueError): excel_copy.preflight(self.source)
        with patch.object(excel_copy, 'MAX_MEMBER_BYTES', 0):
            with self.assertRaises(ValueError): excel_copy.preflight(self.source)
        with patch.object(excel_copy, 'MAX_TOTAL_BYTES', 0):
            with self.assertRaises(ValueError): excel_copy.preflight(self.source)
        with patch.object(excel_copy, 'MAX_COMPRESSED_BYTES', 0):
            with self.assertRaises(ValueError): excel_copy.preflight(self.source)

    def test_encrypted_flag_and_truncated_name(self):
        for flag in (1, 64):
            self.archive(['a'])
            data = bytearray(self.source.read_bytes())
            central = data.index(b'PK\x01\x02')
            data[central+8] |= flag
            self.source.write_bytes(data)
            with self.assertRaises(ValueError): excel_copy.preflight(self.source)
        self.archive(['a'])
        data = bytearray(self.source.read_bytes())
        central = data.index(b'PK\x01\x02')
        data[central+46] = 0
        self.source.write_bytes(data)
        with self.assertRaises(ValueError): excel_copy.preflight(self.source)

    def test_preflight_rejects_before_parser_and_output(self):
        self.archive(['../a'])
        before = self.source.read_bytes()
        with patch.object(excel_copy, 'load_workbook') as parser:
            with self.assertRaises(ValueError): excel_copy.copy_values(self.source, self.output)
            parser.assert_not_called()
        self.assertEqual(self.source.read_bytes(), before)
        self.assertFalse(self.output.exists())

    def test_actual_cli_success_and_preflight_error(self):
        workbook = Workbook(); workbook.active['A1'] = 42
        workbook.save(self.source); workbook.close()
        command = [sys.executable, excel_copy.__file__, str(self.source), str(self.output)]
        run = subprocess.run(command, capture_output=True, text=True)
        self.assertEqual(run.returncode, 0, run.stderr)
        self.output.unlink()
        self.archive(['../a'])
        before = self.source.read_bytes()
        run = subprocess.run(command, capture_output=True, text=True)
        self.assertEqual(run.returncode, 2, run.stderr)
        self.assertEqual(run.stdout, '')
        self.assertFalse(self.output.exists())
        self.assertEqual(self.source.read_bytes(), before)
