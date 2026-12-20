import test_coordinates as fixtures
from pathlib import Path
import subprocess
import sys
import unittest
from unittest.mock import patch
from openpyxl import load_workbook
import excel_copy as ec


class NumericLiteralTests(unittest.TestCase):
    setUp=fixtures.CoordinateTests.setUp
    write=fixtures.CoordinateTests.write

    def cell(self,value,target=fixtures.SHEET):
        self.write('<row r="1"><c r="A1" t="n"><v>'+value+'</v></c></row>',target)

    def reject(self,value,target=fixtures.SHEET):
        self.cell(value,target);before=self.source.read_bytes()
        with self.assertRaisesRegex(ValueError,'numeric literal'):
            ec.preflight(self.source,strict_sheet_references=True)
        with patch.object(ec,'load_workbook') as loader,self.assertRaises(ValueError):
            ec.copy_values(self.source,self.output,strict_sheet_references=True)
        loader.assert_not_called();self.assertFalse(self.output.exists());self.assertEqual(before,self.source.read_bytes())

    def test_default_loss_demonstration_and_opt_in_refusal(self):
        self.cell('1e309');ec.copy_values(self.source,self.output)
        w=load_workbook(self.output);self.assertIsNone(w.active['A1'].value);w.close();self.output.unlink()
        self.reject('1e309')

    def test_nonfinite_malformed_and_bounded_lexical_policy(self):
        for value in ('-1e309','NaN','nan','INF','Infinity','1e9999','1_000',' 1','1 ','１', '.', '1e', '1'*129):
            with self.subTest(value=value[:20]):self.reject(value)

    def test_valid_forms_default_numeric_blank_and_formula_scope(self):
        for value,expected in (('0',0),('-2',-2),('+2',2),('1.',1),('.5',.5),('-1.25E+2',-125),('&#49;',1),('1e308',1e308)):
            self.cell(value)
            with patch.object(ec,'STREAM_CHUNK_BYTES',1):ec.copy_values(self.source,self.output,strict_sheet_references=True)
            w=load_workbook(self.output);self.assertEqual(w.active['A1'].value,expected);w.close()
            saved=self.output.read_bytes()
            with self.assertRaises(ValueError):ec.copy_values(self.source,self.output,strict_sheet_references=True)
            self.assertEqual(saved,self.output.read_bytes());self.output.unlink()
        self.write('<row r="1"><c r="A1"><v>2</v></c><c r="B1" t="n"/><c r="C1" t="str"><v>NaN</v></c></row>')
        ec.copy_values(self.source,self.output,strict_sheet_references=True)
        w=load_workbook(self.output);self.assertEqual(w.active['A1'].value,2);self.assertIsNone(w.active['B1'].value);self.assertEqual(w.active['C1'].value,'NaN');w.close();self.output.unlink()
        self.write('<row r="1"><c r="A1"><f>1/0</f><v>1e309</v></c></row>')
        ec.preflight(self.source,strict_sheet_references=True)
        with self.assertRaises(ValueError):ec.copy_values(self.source,self.output,strict_sheet_references=True)

    def test_unselected_targets_and_chunk_independence(self):
        self.reject('1e309','xl/worksheets/sheet2.xml')
        self.cell('1'*129)
        with patch.object(ec,'STREAM_CHUNK_BYTES',1),self.assertRaisesRegex(ValueError,'numeric literal'):
            ec.preflight(self.source,strict_sheet_references=True)

    def test_actual_cli_and_source_immutability(self):
        cmd=[sys.executable,str(Path(ec.__file__).resolve()),str(self.source),str(self.output),'--strict-sheet-references']
        self.cell('1.25e2');r=subprocess.run(cmd,capture_output=True,text=True)
        self.assertEqual(r.returncode,0,r.stderr);self.output.unlink()
        self.cell('1e309');before=self.source.read_bytes();r=subprocess.run(cmd,capture_output=True,text=True)
        self.assertEqual(r.returncode,2);self.assertEqual(r.stdout,'');self.assertEqual(r.stderr, 'error: workbook export failed\n')
        self.assertNotIn('Traceback',r.stderr);self.assertEqual(before,self.source.read_bytes());self.assertFalse(self.output.exists())
