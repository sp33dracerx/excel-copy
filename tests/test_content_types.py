from pathlib import Path
import subprocess
import sys
import tempfile
import unittest
from unittest.mock import patch
from zipfile import ZipFile
from openpyxl import Workbook
import excel_copy as ec

NS='http://schemas.openxmlformats.org/package/2006/content-types'
PREFIX='application/vnd.openxmlformats-officedocument.spreadsheetml.'


class ContentTests(unittest.TestCase):
    def setUp(self):
        self.temp=tempfile.TemporaryDirectory();self.addCleanup(self.temp.cleanup)
        self.source=Path(self.temp.name)/'source.xlsx';self.output=Path(self.temp.name)/'output.xlsx'
        w=Workbook();w.active['A1']='literal';w.save(self.source);w.close()
        with ZipFile(self.source) as z: self.parts={n:z.read(n) for n in z.namelist()}

    def write(self,transform):
        parts=dict(self.parts);raw=parts['[Content_Types].xml'].decode();result=transform(raw)
        if result is None: del parts['[Content_Types].xml']
        else: parts['[Content_Types].xml']=result.encode()
        with ZipFile(self.source,'w') as z:
            for n,v in parts.items():z.writestr(n,v)

    def test_valid_export_and_default_fallback(self):
        ec.copy_values(self.source,self.output,strict_content_types=True);self.output.unlink()
        self.write(lambda s:s.replace('ContentType="application/xml"','ContentType="'+PREFIX+'worksheet+xml"').replace('<Override PartName="/xl/worksheets/sheet1.xml" ContentType="'+PREFIX+'worksheet+xml"/>',''))
        ec.preflight(self.source,strict_content_types=True)

    def test_mismatch_rejected_before_loader_without_mutation(self):
        self.write(lambda s:s.replace(PREFIX+'worksheet+xml','text/plain'))
        before=self.source.read_bytes()
        ec.preflight(self.source)  # Compatibility: legacy syntax-only policy.
        with patch.object(ec,'load_workbook') as loader:
            with self.assertRaises(ValueError):ec.copy_values(self.source,self.output,strict_content_types=True)
            loader.assert_not_called()
        self.assertEqual(self.source.read_bytes(),before);self.assertFalse(self.output.exists())

    def test_missing_duplicate_namespace_and_unknown_fields(self):
        changes=[lambda s:None,lambda s:s.replace(NS,'urn:wrong'),
                 lambda s:s.replace(PREFIX+'worksheet+xml','text/plain:extra'),
                 lambda s:s.replace('</Types>','<Default Extension="'+chr(0x212a)+'" ContentType="application/xml"/></Types>'),
                 lambda s:s.replace('</Types>','<Default Extension="XML" ContentType="application/xml"/></Types>'),
                 lambda s:s.replace('</Types>','<Override PartName="/xl/workbook.xml" ContentType="text/plain"/></Types>'),
                 lambda s:s.replace('PartName="/xl/workbook.xml"','Other="x" PartName="/xl/workbook.xml"'),
                 lambda s:s.replace('/xl/workbook.xml','/xl/missing.xml'),
                 lambda s:s.replace(PREFIX+'sheet.main+xml','text/plain')]
        for change in changes:
            self.write(change)
            with self.subTest(change=change),self.assertRaises(ValueError):ec.preflight(self.source,strict_content_types=True)

    def test_actual_cli_and_no_clobber(self):
        script=Path(ec.__file__).resolve()
        for bad,code in ((False,0),(True,2)):
            self.write(lambda s:s.replace(PREFIX+'worksheet+xml','text/plain') if bad else s)
            before=self.source.read_bytes()
            r=subprocess.run([sys.executable,str(script),str(self.source),str(self.output),'--strict-content-types'],capture_output=True,text=True,timeout=10)
            self.assertEqual(r.returncode,code,r.stderr);self.assertEqual(self.source.read_bytes(),before)
            if code:self.assertEqual(r.stdout,'');self.assertFalse(self.output.exists())
            else:
                saved=self.output.read_bytes()
                with self.assertRaises(ValueError):ec.copy_values(self.source,self.output,strict_content_types=True)
                self.assertEqual(self.output.read_bytes(),saved);self.output.unlink()
