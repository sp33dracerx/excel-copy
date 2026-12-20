from pathlib import Path
import subprocess
import sys
import tempfile
import unittest
from unittest.mock import patch
from zipfile import ZipFile
from openpyxl import Workbook
import excel_copy as ec

NS='http://schemas.openxmlformats.org/spreadsheetml/2006/main'
SHEET='xl/worksheets/sheet1.xml'
RELS='xl/_rels/workbook.xml.rels'


class WorksheetRootTests(unittest.TestCase):
    def setUp(self):
        self.tmp=tempfile.TemporaryDirectory();self.addCleanup(self.tmp.cleanup)
        self.source=Path(self.tmp.name)/'source.xlsx';self.output=Path(self.tmp.name)/'out.xlsx'
        w=Workbook();w.active['A1']='literal';w.save(self.source);w.close()
        with ZipFile(self.source) as z:self.parts={n:z.read(n) for n in z.namelist()}

    def write(self,changes):
        with ZipFile(self.source,'w') as z:
            for name,data in dict(self.parts,**changes).items():z.writestr(name,data)

    def test_wrong_roots_namespaces_and_nested_decoy_before_loader(self):
        for xml in (f'<chartsheet xmlns="{NS}"/>', '<worksheet/>',
                    '<worksheet xmlns="urn:foreign"/>',
                    f'<wrapper><worksheet xmlns="{NS}"/></wrapper>',
                    '<worksheet xmlns="http://purl.oclc.org/ooxml/spreadsheetml/main"/>'):
            with self.subTest(xml=xml):
                self.write({SHEET:xml.encode()});before=self.source.read_bytes()
                ec.preflight(self.source,strict_relationships=True)
                with patch.object(ec,'load_workbook') as loader:
                    with self.assertRaisesRegex(ValueError,'worksheet root'):
                        ec.copy_values(self.source,self.output,strict_sheet_references=True)
                    loader.assert_not_called()
                self.assertEqual(before,self.source.read_bytes());self.assertFalse(self.output.exists())

    def test_prefixed_root_tiny_chunks_and_no_clobber(self):
        self.write({SHEET:f'<s:worksheet xmlns:s="{NS}"><s:sheetData/></s:worksheet>'.encode()})
        with patch.object(ec,'STREAM_CHUNK_BYTES',3):
            ec.preflight(self.source,strict_sheet_references=True,strict_content_types=True)
        self.write({});before=self.source.read_bytes()
        ec.copy_values(self.source,self.output,strict_sheet_references=True)
        saved=self.output.read_bytes()
        with self.assertRaises(ValueError):ec.copy_values(self.source,self.output,strict_sheet_references=True)
        self.assertEqual(saved,self.output.read_bytes());self.assertEqual(before,self.source.read_bytes())

    def test_all_referenced_targets_even_if_not_selected(self):
        w=Workbook();w.create_sheet('Second');w.save(self.source);w.close()
        with ZipFile(self.source) as z:self.parts={n:z.read(n) for n in z.namelist()}
        self.write({'xl/worksheets/sheet2.xml':b'<notworksheet/>'})
        with patch.object(ec,'load_workbook') as loader,self.assertRaisesRegex(ValueError,'worksheet root'):
            ec.copy_values(self.source,self.output,sheet='Sheet',strict_sheet_references=True)
        loader.assert_not_called();self.assertFalse(self.output.exists())

    def test_mislabeled_target_and_unused_foreign_part(self):
        rels=self.parts[RELS].replace(b'/xl/worksheets/sheet1.xml',b'/xl/worksheets/renamed.bin')
        self.write({RELS:rels,'xl/worksheets/renamed.bin':b'<foreign/>'})
        with self.assertRaisesRegex(ValueError,'worksheet root'):ec.preflight(self.source,strict_sheet_references=True)
        self.write({RELS:rels,'xl/worksheets/renamed.bin':f'<worksheet xmlns="{NS}"/>'.encode()})
        ec.preflight(self.source,strict_sheet_references=True)
        self.write({'xl/unused.xml':b'<foreign/>'})
        ec.preflight(self.source,strict_sheet_references=True)

    def test_actual_cli_rejects_without_output_or_source_changes(self):
        self.write({SHEET:b'<foreign/>'});before=self.source.read_bytes()
        run=subprocess.run([sys.executable,str(Path(ec.__file__).resolve()),str(self.source),str(self.output),
                            '--strict-sheet-references'],capture_output=True,text=True,timeout=10)
        self.assertEqual(run.returncode,2);self.assertEqual(run.stdout,'')
        self.assertEqual(run.stderr, 'error: workbook export failed\n');self.assertNotIn('Traceback',run.stderr)
        self.assertEqual(before,self.source.read_bytes());self.assertFalse(self.output.exists())

    def test_target_xml_failures_and_depth_are_explicit(self):
        rels=self.parts[RELS].replace(b'/xl/worksheets/sheet1.xml',b'/xl/worksheets/renamed.bin')
        for data in (b'<worksheet', b'not XML',
                     ('<!DOCTYPE worksheet><worksheet xmlns="'+NS+'"/>').encode(),
                     ('<worksheet xmlns="'+NS+'">'+'<x>'*64+'</x>'*64+'</worksheet>').encode()):
            with self.subTest(data=data[:60]):
                self.write({RELS:rels,'xl/worksheets/renamed.bin':data})
                with self.assertRaises(ValueError):ec.preflight(self.source,strict_sheet_references=True)
