from pathlib import Path
import subprocess
import sys
import tempfile
import unittest
from unittest.mock import patch
from zipfile import ZipFile
from openpyxl import Workbook
import excel_copy as ec

BOOK='xl/workbook.xml'
RELS='xl/_rels/workbook.xml.rels'
KIND='http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet'


class SheetReferenceTests(unittest.TestCase):
    def setUp(self):
        self.temp=tempfile.TemporaryDirectory();self.addCleanup(self.temp.cleanup)
        self.source=Path(self.temp.name)/'source.xlsx';self.output=Path(self.temp.name)/'output.xlsx'
        w=Workbook();w.active['A1']='literal';w.save(self.source);w.close()
        with ZipFile(self.source) as z:self.parts={n:z.read(n) for n in z.namelist()}

    def write(self,part,change):
        parts=dict(self.parts);parts[part]=change(parts[part].decode()).encode()
        with ZipFile(self.source,'w') as z:
            for n,v in parts.items():z.writestr(n,v)

    def test_valid_combined_flags_and_small_chunks(self):
        with patch.object(ec,'STREAM_CHUNK_BYTES',3):
            ec.preflight(self.source,strict_sheet_references=True,strict_content_types=True)
        ec.copy_values(self.source,self.output,strict_sheet_references=True,strict_content_types=True)
        self.assertTrue(self.output.exists())

    def test_missing_duplicate_empty_and_wrong_type_before_loader(self):
        fixtures=[(BOOK,lambda s:s.replace('r:id="rId1"','r:id="missing"')),
                  (BOOK,lambda s:s.replace('r:id="rId1"','r:id=""')),
                  (BOOK,lambda s:s.replace('r:id="rId1"','')),
                  (BOOK,lambda s:s.replace('</sheets>',s[s.index('<sheet '):s.index('</sheets>')]+'</sheets>')),
                  (RELS,lambda s:s.replace(KIND,'urn:wrong'))]
        for part,change in fixtures:
            self.write(part,change);before=self.source.read_bytes()
            ec.preflight(self.source,strict_relationships=True)
            with patch.object(ec,'load_workbook') as loader:
                with self.subTest(part=part),self.assertRaises(ValueError):ec.copy_values(self.source,self.output,strict_sheet_references=True)
                loader.assert_not_called()
            self.assertEqual(self.source.read_bytes(),before);self.assertFalse(self.output.exists())

    def test_implied_relationship_checks_and_reference_budget(self):
        self.write(RELS,lambda s:s.replace('Target="/xl/worksheets/sheet1.xml"','Target="missing.xml"'))
        with self.assertRaises(ValueError):ec.preflight(self.source,strict_sheet_references=True)
        self.write(BOOK,lambda s:s)
        with patch.object(ec,'MAX_RELATIONSHIPS',0),self.assertRaises(ValueError):ec.preflight(self.source,strict_sheet_references=True)

    def test_actual_cli_and_no_clobber(self):
        script=Path(ec.__file__).resolve()
        for bad,code in ((False,0),(True,2)):
            self.write(RELS,lambda s:s.replace(KIND,'urn:wrong') if bad else s);before=self.source.read_bytes()
            r=subprocess.run([sys.executable,str(script),str(self.source),str(self.output),'--strict-sheet-references'],capture_output=True,text=True,timeout=10)
            self.assertEqual(r.returncode,code,r.stderr);self.assertEqual(self.source.read_bytes(),before)
            if code:self.assertEqual(r.stdout,'');self.assertFalse(self.output.exists())
            else:
                saved=self.output.read_bytes()
                with self.assertRaises(ValueError):ec.copy_values(self.source,self.output,strict_sheet_references=True)
                self.assertEqual(saved,self.output.read_bytes());self.output.unlink()
