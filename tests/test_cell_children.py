import test_coordinates as fixtures
SHEET = fixtures.SHEET
from unittest.mock import patch
import unittest
import subprocess
import sys
from pathlib import Path
from openpyxl import load_workbook
import excel_copy as ec


class CellChildTests(unittest.TestCase):
    setUp = fixtures.CoordinateTests.setUp
    write = fixtures.CoordinateTests.write

    def reject_cell(self, content, target=SHEET):
        self.write('<row r="1"><c r="A1">'+content+'</c></row>', target)
        before = self.source.read_bytes()
        ec.preflight(self.source)
        with patch.object(ec, 'load_workbook') as loader:
            with self.assertRaisesRegex(ValueError, 'cell child'):
                ec.copy_values(self.source, self.output, strict_sheet_references=True)
            loader.assert_not_called()
        self.assertEqual(before, self.source.read_bytes())
        self.assertFalse(self.output.exists())

    def test_duplicate_and_conflicting_values(self):
        for content in ('<v>1</v><v>2</v>', '<f>1</f><f>2</f>', '<is/><is/>',
                        '<v>1</v><is/>', '<is/><v>1</v>', '<f>1</f><is/>',
                        '<is/><f>1</f>', '<v>1</v><f>1</f>'):
            with self.subTest(content=content): self.reject_cell(content)

    def test_namespace_placement_and_scalar_children(self):
        for content in ('<v xmlns="urn:other">1</v>', '<f xmlns=""/>',
                        '<is xmlns="urn:other"/>', '<wrapper><v>1</v></wrapper>',
                        '<v><x>1</x></v>', '<f><x/></f>', '<is><v>1</v></is>'):
            with self.subTest(content=content): self.reject_cell(content)

    def test_valid_cached_formula_inline_empty_and_reset(self):
        for content in ('', '<v/>', '<v>42</v>', '<f>1+1</f>',
                        '<f>1+1</f><v>2</v>', '<is><t>text</t></is>'):
            self.write('<row r="1"><c r="A1">'+content+'</c><c r="B1"><v>3</v></c></row>')
            with patch.object(ec, 'STREAM_CHUNK_BYTES', 3): ec.preflight(self.source, strict_sheet_references=True)
        self.write('<row r="1"><c r="A1" t="inlineStr"><is><t>text</t></is></c><c r="B1"><v>3</v></c></row>')
        before = self.source.read_bytes()
        ec.copy_values(self.source, self.output, strict_sheet_references=True)
        w=load_workbook(self.output)
        self.assertEqual(w.active['A1'].value, 'text'); self.assertEqual(w.active['B1'].value, 3); w.close()
        saved=self.output.read_bytes()
        with self.assertRaises(ValueError): ec.copy_values(self.source,self.output,strict_sheet_references=True)
        self.assertEqual(saved,self.output.read_bytes()); self.assertEqual(before,self.source.read_bytes())

    def test_all_targets_and_small_chunks(self):
        self.reject_cell('<v>1</v><v>2</v>', 'xl/worksheets/sheet2.xml')
        self.write('<row r="1"><c r="A1"><v>1</v><v>2</v></c></row>')
        with patch.object(ec,'STREAM_CHUNK_BYTES',3),self.assertRaisesRegex(ValueError,'cell child'):
            ec.preflight(self.source,strict_sheet_references=True)
        self.write('<v>1</v>')
        with self.assertRaises(ValueError): ec.preflight(self.source,strict_sheet_references=True)

    def test_actual_cli_success_and_refusal(self):
        command=[sys.executable,str(Path(ec.__file__).resolve()),str(self.source),str(self.output),'--strict-sheet-references']
        ok=subprocess.run(command,capture_output=True,text=True,timeout=10)
        self.assertEqual(ok.returncode,0,ok.stderr); self.output.unlink()
        self.write('<row r="1"><c r="A1"><v>1</v><v>2</v></c></row>')
        before=self.source.read_bytes()
        bad=subprocess.run(command,capture_output=True,text=True,timeout=10)
        self.assertEqual(bad.returncode,2); self.assertEqual(bad.stdout,''); self.assertEqual(bad.stderr, 'error: workbook export failed\n')
        self.assertNotIn('Traceback',bad.stderr); self.assertEqual(before,self.source.read_bytes()); self.assertFalse(self.output.exists())
