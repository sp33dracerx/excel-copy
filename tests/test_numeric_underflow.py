from decimal import Decimal
from pathlib import Path
import subprocess
import sys
import unittest
from unittest.mock import patch
from openpyxl import load_workbook
import test_numeric_literals as fixtures
import excel_copy as ec


class NumericUnderflowTests(unittest.TestCase):
    setUp=fixtures.NumericLiteralTests.setUp
    write=fixtures.NumericLiteralTests.write
    cell=fixtures.NumericLiteralTests.cell
    reject=fixtures.NumericLiteralTests.reject

    def test_demonstrated_loss_and_independent_decimal_reference(self):
        self.cell('1e-9999');ec.copy_values(self.source,self.output)
        w=load_workbook(self.output);self.assertEqual(w.active['A1'].value,0);w.close();self.output.unlink()
        for value in ('1e-9999','-1E-9999','+0.01e-9999','2.4e-324','-1e-999999'):
            self.assertFalse(Decimal(value).is_zero());self.assertEqual(float(value),0)
            with self.subTest(value=value):self.reject(value)

    def test_exact_zeros_ignore_sign_and_exponent_digits(self):
        for value in ('0','-0','+0.0','00.000E-9999','0e9999','0e-123456789012345678901234567890'):
            self.cell(value);ec.copy_values(self.source,self.output,strict_sheet_references=True)
            w=load_workbook(self.output);self.assertEqual(w.active['A1'].value,0);w.close()
            before=self.output.read_bytes()
            with self.assertRaises(ValueError):ec.copy_values(self.source,self.output,strict_sheet_references=True)
            self.assertEqual(before,self.output.read_bytes());self.output.unlink()

    def test_representable_subnormal_and_state_reset(self):
        for value in ('5e-324','-5e-324','2.5e-324','1e-308','-1.25'):
            self.cell(value)
            with patch.object(ec,'STREAM_CHUNK_BYTES',1):ec.copy_values(self.source,self.output,strict_sheet_references=True)
            w=load_workbook(self.output);self.assertEqual(w.active['A1'].value,float(value));self.assertNotEqual(w.active['A1'].value,0);w.close();self.output.unlink()
        self.write('<row r="1"><c r="A1"><v>0e-9999</v></c><c r="B1"><v>1e-9999</v></c></row>')
        with self.assertRaisesRegex(ValueError,'underflows'):ec.preflight(self.source,strict_sheet_references=True)

    def test_unselected_chunks_actual_cli_and_immutable_source(self):
        self.reject('1e-9999','xl/worksheets/sheet2.xml')
        self.cell('1e-9999')
        with patch.object(ec,'STREAM_CHUNK_BYTES',1),self.assertRaisesRegex(ValueError,'underflows'):
            ec.preflight(self.source,strict_sheet_references=True)
        cmd=[sys.executable,str(Path(ec.__file__).resolve()),str(self.source),str(self.output),'--strict-sheet-references']
        before=self.source.read_bytes();bad=subprocess.run(cmd,capture_output=True,text=True)
        self.assertEqual(bad.returncode,2);self.assertEqual(bad.stdout,'');self.assertEqual(bad.stderr, 'error: workbook export failed\n')
        self.assertNotIn('Traceback',bad.stderr);self.assertFalse(self.output.exists());self.assertEqual(before,self.source.read_bytes())
        self.cell('0e-9999');ok=subprocess.run(cmd,capture_output=True,text=True)
        self.assertEqual(ok.returncode,0,ok.stderr)
