from pathlib import Path
import subprocess
import sys
import tempfile
import unittest
from unittest.mock import patch
from zipfile import ZipFile
from openpyxl import Workbook, load_workbook
import excel_copy as ec

NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
SHEET = 'xl/worksheets/sheet1.xml'


class CoordinateTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self.tmp.cleanup)
        self.source = Path(self.tmp.name)/'source.xlsx'
        self.output = Path(self.tmp.name)/'out.xlsx'
        w = Workbook()
        w.active['A1'] = 42
        w.create_sheet('Second')
        w.save(self.source)
        w.close()
        with ZipFile(self.source) as z:
            self.parts = {n: z.read(n) for n in z.namelist()}

    def write(self, rows, target=SHEET):
        xml = (f'<worksheet xmlns="{NS}"><dimension ref="A1:C3"/>'
               f'<sheetData>{rows}</sheetData></worksheet>')
        with ZipFile(self.source, 'w') as z:
            for name, data in self.parts.items():
                z.writestr(name, xml.encode() if name == target else data)

    def reject(self, rows, target=SHEET):
        self.write(rows, target)
        before = self.source.read_bytes()
        ec.preflight(self.source)  # Default syntax checks retain acceptance.
        with patch.object(ec, 'load_workbook') as loader:
            with self.assertRaisesRegex(ValueError, 'coordinate'):
                ec.copy_values(self.source, self.output, sheet='Sheet', strict_sheet_references=True)
            loader.assert_not_called()
        self.assertEqual(before, self.source.read_bytes())
        self.assertFalse(self.output.exists())

    def test_invalid_missing_and_out_of_order_rows(self):
        for attr in ('', ' r="0"', ' r="01"', ' r="-1"', ' r="1.0"',
                     ' r="1048577"', ' r="999999999999999999999999999"', ' r="１"'):
            with self.subTest(attr=attr):
                self.reject(f'<row{attr}/>')
        for rows in ('<row r="1"/><row r="1"/>', '<row r="2"/><row r="1"/>'):
            self.reject(rows)

    def test_cell_lexical_bounds_mismatch_duplicates_and_order(self):
        for attr in ('', ' r="A2"', ' r="a1"', ' r="A01"', ' r="$A$1"',
                     ' r="XFE1"', ' r="A1048577"', ' r="A0"', ' r="Ａ1"',
                     ' r="A1:B1"', ' r="Sheet!A1"', ' r=" A1"'):
            with self.subTest(attr=attr):
                self.reject(f'<row r="1"><c{attr}/></row>')
        for cells in ('<c r="A1"/><c r="A1"/>', '<c r="B1"/><c r="A1"/>'):
            self.reject(f'<row r="1">{cells}</row>')

    def test_sparse_prefix_tiny_chunks_bounds_and_no_clobber(self):
        rows = '<row r="1"><c r="A1" t="n"><v>42</v></c></row><row r="3"><c r="C3" t="n"><v>7</v></c></row>'
        self.write(rows)
        before = self.source.read_bytes()
        with patch.object(ec, 'STREAM_CHUNK_BYTES', 3):
            ec.copy_values(self.source, self.output, strict_sheet_references=True, strict_content_types=True)
        w = load_workbook(self.output)
        self.assertEqual(w.active['A1'].value, 42)
        self.assertEqual(w.active['C3'].value, 7)
        w.close()
        saved = self.output.read_bytes()
        with self.assertRaises(ValueError):
            ec.copy_values(self.source, self.output, strict_sheet_references=True)
        self.assertEqual(saved, self.output.read_bytes())
        self.assertEqual(before, self.source.read_bytes())
        for rows in ('<row r="1"/><row r="1048576"><c r="XFD1048576"/></row>', ''):
            self.write(rows)
            ec.preflight(self.source, strict_sheet_references=True)
        sink = ec._WorksheetRootSink()
        for name, attrs in [('worksheet', {}), ('sheetData', {}), ('row', {'r':'1'}), ('c', {'r':'XFD1'})]:
            sink.start('{'+NS+'}'+name, attrs)
        for name in ('c', 'row', 'sheetData', 'worksheet'):
            sink.end('{'+NS+'}'+name)

    def test_all_targets_checked_and_tiny_chunk_rejection(self):
        self.reject('<row r="1"><c r="A2"/></row>', 'xl/worksheets/sheet2.xml')
        self.write('<row r="1"><c r="A2"/></row>')
        with patch.object(ec, 'STREAM_CHUNK_BYTES', 3), self.assertRaisesRegex(ValueError, 'coordinate'):
            ec.preflight(self.source, strict_sheet_references=True)

    def test_actual_cli_success_and_coordinate_rejection(self):
        command = [sys.executable, str(Path(ec.__file__).resolve()), str(self.source),
                   str(self.output), '--strict-sheet-references']
        ok = subprocess.run(command, capture_output=True, text=True, timeout=10)
        self.assertEqual(ok.returncode, 0, ok.stderr)
        self.output.unlink()
        self.write('<row r="1"><c r="A2"/></row>')
        before = self.source.read_bytes()
        bad = subprocess.run(command, capture_output=True, text=True, timeout=10)
        self.assertEqual(bad.returncode, 2)
        self.assertEqual(bad.stdout, '')
        self.assertEqual(bad.stderr, 'error: workbook export failed\n')
        self.assertNotIn('Traceback', bad.stderr)
        self.assertEqual(before, self.source.read_bytes())
        self.assertFalse(self.output.exists())
