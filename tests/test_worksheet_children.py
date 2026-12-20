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


class WorksheetChildTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self.tmp.cleanup)
        self.source = Path(self.tmp.name) / 'source.xlsx'
        self.output = Path(self.tmp.name) / 'out.xlsx'
        w = Workbook()
        w.active['A1'] = 42
        w.create_sheet('Second')
        w.save(self.source)
        w.close()
        with ZipFile(self.source) as z:
            self.parts = {n: z.read(n) for n in z.namelist()}

    def write(self, body, target=SHEET):
        xml = f'<worksheet xmlns="{NS}" xmlns:f="urn:foreign">{body}</worksheet>'
        with ZipFile(self.source, 'w') as z:
            for name, data in self.parts.items():
                z.writestr(name, xml.encode() if name == target else data)

    def reject(self, body, target=SHEET):
        self.write(body, target)
        before = self.source.read_bytes()
        # Syntax/internal-relationship policy alone retains its previous behavior.
        ec.preflight(self.source, strict_relationships=True)
        with patch.object(ec, 'load_workbook') as loader:
            with self.assertRaisesRegex(ValueError, 'worksheet child'):
                ec.copy_values(self.source, self.output, sheet='Sheet',
                               strict_sheet_references=True)
            loader.assert_not_called()
        self.assertEqual(before, self.source.read_bytes())
        self.assertFalse(self.output.exists())

    def test_foreign_and_unqualified_core_names_rejected(self):
        for body in ('<f:sheetData/>', '<sheetData xmlns=""/>',
                     '<sheetData><f:row/></sheetData>',
                     '<sheetData><row><f:c/></row></sheetData>',
                     '<sheetData><row xmlns=""/></sheetData>',
                     '<sheetData><row><c xmlns=""/></row></sheetData>'):
            with self.subTest(body=body):
                self.reject(body)

    def test_wrong_parents_duplicate_table_and_wrappers_rejected(self):
        for body in ('<row/>', '<c/>', '<sheetData><c/></sheetData>',
                     '<sheetData/><sheetData/>',
                     '<f:wrapper><sheetData/></f:wrapper>',
                     '<sheetData><f:wrapper><row/></f:wrapper></sheetData>',
                     '<sheetData><row><f:wrapper><c/></f:wrapper></row></sheetData>',
                     '<sheetData><row><c><row/></c></row></sheetData>'):
            with self.subTest(body=body):
                self.reject(body)

    def test_unselected_target_checked(self):
        self.reject('<sheetData><f:row/></sheetData>', 'xl/worksheets/sheet2.xml')

    def test_prefixed_populated_empty_and_absent_table_policy(self):
        xml = (f'<s:worksheet xmlns:s="{NS}"><s:dimension ref="A1:A1"/><s:sheetData><s:row r="1">'
               '<s:c r="A1" t="n"><s:v>42</s:v></s:c></s:row></s:sheetData></s:worksheet>')
        with ZipFile(self.source, 'w') as z:
            for name, data in self.parts.items():
                z.writestr(name, xml.encode() if name == SHEET else data)
        with patch.object(ec, 'STREAM_CHUNK_BYTES', 3):
            ec.preflight(self.source, strict_sheet_references=True, strict_content_types=True)
        before = self.source.read_bytes()
        ec.copy_values(self.source, self.output, strict_sheet_references=True)
        w = load_workbook(self.output)
        self.assertEqual(w.active['A1'].value, 42)
        w.close()
        saved = self.output.read_bytes()
        with self.assertRaises(ValueError):
            ec.copy_values(self.source, self.output, strict_sheet_references=True)
        self.assertEqual(saved, self.output.read_bytes())
        self.assertEqual(before, self.source.read_bytes())
        for body in ('<sheetData/>', '', '<f:other/>'):
            self.write(body)
            ec.preflight(self.source, strict_sheet_references=True)

    def test_tiny_chunks_do_not_hide_foreign_children(self):
        self.write('<sheetData><row><f:c/></row></sheetData>')
        with patch.object(ec, 'STREAM_CHUNK_BYTES', 3):
            with self.assertRaisesRegex(ValueError, 'worksheet child'):
                ec.preflight(self.source, strict_sheet_references=True)

    def test_actual_cli_success_rejection_and_no_clobber(self):
        command = [sys.executable, str(Path(ec.__file__).resolve()),
                   str(self.source), str(self.output), '--strict-sheet-references']
        before = self.source.read_bytes()
        ok = subprocess.run(command, capture_output=True, text=True, timeout=10)
        self.assertEqual(ok.returncode, 0, ok.stderr)
        saved = self.output.read_bytes()
        refused = subprocess.run(command, capture_output=True, text=True, timeout=10)
        self.assertEqual(refused.returncode, 2)
        self.assertEqual(saved, self.output.read_bytes())
        self.assertEqual(before, self.source.read_bytes())
        self.output.unlink()
        self.write('<sheetData><f:row/></sheetData>')
        before = self.source.read_bytes()
        bad = subprocess.run(command, capture_output=True, text=True, timeout=10)
        self.assertEqual(bad.returncode, 2)
        self.assertEqual(bad.stdout, '')
        self.assertEqual(bad.stderr, 'error: workbook export failed\n')
        self.assertNotIn('Traceback', bad.stderr)
        self.assertEqual(before, self.source.read_bytes())
        self.assertFalse(self.output.exists())
