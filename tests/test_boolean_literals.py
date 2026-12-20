import test_coordinates as fixtures
from pathlib import Path
import subprocess
import sys
import unittest
from unittest.mock import patch
from openpyxl import load_workbook
import excel_copy as ec


class BooleanLiteralTests(unittest.TestCase):
    setUp=fixtures.CoordinateTests.setUp
    write=fixtures.CoordinateTests.write

    def cell(self,content,target=fixtures.SHEET):
        self.write('<row r="1"><c r="A1" t="b">'+content+'</c></row>',target)

    def reject(self,content,target=fixtures.SHEET):
        self.cell(content,target);before=self.source.read_bytes()
        ec.preflight(self.source)
        with self.assertRaisesRegex(ValueError,'Boolean literal'):
            ec.preflight(self.source,strict_sheet_references=True)
        with patch.object(ec,'load_workbook') as loader,self.assertRaises(ValueError):
            ec.copy_values(self.source,self.output,strict_sheet_references=True)
        loader.assert_not_called();self.assertEqual(before,self.source.read_bytes());self.assertFalse(self.output.exists())

    def test_demonstrated_default_coercion_is_preserved_but_opt_in_refuses(self):
        self.cell('<v>2</v>');before=self.source.read_bytes()
        ec.copy_values(self.source,self.output)
        w=load_workbook(self.output);self.assertIs(w.active['A1'].value,True);w.close()
        self.output.unlink();self.assertEqual(before,self.source.read_bytes())
        self.reject('<v>2</v>')

    def test_invalid_lexical_values_empty_and_wrong_inline_content(self):
        for text in ('2','-1','00','01','+1','1.0','true','false',' 1','1 ','１','', '1'*10000):
            with self.subTest(text=text[:20]):self.reject('<v>'+text+'</v>')
        self.reject('<is><t>1</t></is>')

    def test_valid_zero_one_blank_formula_and_other_type_scope(self):
        self.write('<row r="1"><c r="A1" t="b"><v>0</v></c><c r="B1" t="b"><v>&#49;</v></c><c r="C1" t="b"/></row>')
        before=self.source.read_bytes()
        with patch.object(ec,'STREAM_CHUNK_BYTES',1):ec.copy_values(self.source,self.output,strict_sheet_references=True)
        w=load_workbook(self.output);self.assertIs(w.active['A1'].value,False);self.assertIs(w.active['B1'].value,True);self.assertIsNone(w.active['C1'].value);w.close()
        saved=self.output.read_bytes()
        with self.assertRaises(ValueError):ec.copy_values(self.source,self.output,strict_sheet_references=True)
        self.assertEqual(saved,self.output.read_bytes());self.assertEqual(before,self.source.read_bytes())
        self.cell('<f>1=1</f><v>2</v>');ec.preflight(self.source,strict_sheet_references=True)
        with self.assertRaises(ValueError):ec.copy_values(self.source,self.output.with_name('formula.xlsx'),strict_sheet_references=True)
        self.write('<row r="1"><c r="A1" t="n"><v>2</v></c></row>');ec.preflight(self.source,strict_sheet_references=True)

    def test_all_targets_and_tiny_chunks_reject(self):
        self.reject('<v>2</v>','xl/worksheets/sheet2.xml')
        self.cell('<v>01</v>')
        with patch.object(ec,'STREAM_CHUNK_BYTES',1),self.assertRaisesRegex(ValueError,'Boolean literal'):
            ec.preflight(self.source,strict_sheet_references=True)

    def test_actual_cli_success_refusal_and_source_immutability(self):
        command=[sys.executable,str(Path(ec.__file__).resolve()),str(self.source),str(self.output),'--strict-sheet-references']
        self.cell('<v>1</v>');ok=subprocess.run(command,capture_output=True,text=True,timeout=10)
        self.assertEqual(ok.returncode,0,ok.stderr);self.output.unlink()
        self.cell('<v>2</v>');before=self.source.read_bytes();bad=subprocess.run(command,capture_output=True,text=True,timeout=10)
        self.assertEqual(bad.returncode,2);self.assertEqual(bad.stdout,'');self.assertEqual(bad.stderr, 'error: workbook export failed\n')
        self.assertNotIn('Traceback',bad.stderr);self.assertEqual(before,self.source.read_bytes());self.assertFalse(self.output.exists())
