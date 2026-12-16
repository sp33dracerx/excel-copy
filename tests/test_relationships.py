from pathlib import Path
import subprocess
import sys
import tempfile
import unittest
from unittest.mock import patch
from zipfile import ZipFile
from openpyxl import Workbook
import excel_copy

NS = 'http://schemas.openxmlformats.org/package/2006/relationships'


def relationships(target='worksheets/sheet1.xml', extra='', identifier='r1'):
    return f'<Relationships xmlns="{NS}"><Relationship Id="{identifier}" Type="urn:synthetic" Target="{target}" {extra}/></Relationships>'


class RelationshipTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory(); self.addCleanup(self.temp.cleanup)
        self.source = Path(self.temp.name)/'source.xlsx'
        self.output = Path(self.temp.name)/'output.xlsx'

    def archive(self, xml, name='xl/_rels/workbook.xml.rels'):
        with ZipFile(self.source,'w') as z:
            z.writestr('xl/workbook.xml','<r/>')
            z.writestr('xl/worksheets/sheet1.xml','<r/>')
            z.writestr(name,xml)

    def test_valid_relative_root_and_parent_resolution(self):
        for name,target in [('xl/_rels/workbook.xml.rels','worksheets/sheet1.xml'),
                            ('xl/_rels/workbook.xml.rels','/xl/worksheets/sheet1.xml'),
                            ('xl/worksheets/_rels/sheet1.xml.rels','../workbook.xml'),
                            ('_rels/.rels','xl/workbook.xml')]:
            self.archive(relationships(target),name)
            with self.subTest(target=target),patch.object(excel_copy,'STREAM_CHUNK_BYTES',3):
                excel_copy.preflight(self.source,strict_relationships=True)

    def test_external_and_unknown_modes_rejected_before_loader(self):
        for mode in ('External','external','Unknown',''):
            self.archive(relationships('https://example.invalid/no-fetch',f'TargetMode="{mode}"'))
            before=self.source.read_bytes()
            with self.subTest(mode=mode),patch.object(excel_copy,'load_workbook') as loader:
                with self.assertRaises(ValueError): excel_copy.copy_values(self.source,self.output,strict_relationships=True)
                loader.assert_not_called()
            self.assertEqual(self.source.read_bytes(),before);self.assertFalse(self.output.exists())

    def test_missing_case_escape_and_unsupported_uri_targets(self):
        for target in ('missing.xml','worksheets/Sheet1.xml','../../outside.xml','//host/a',
                       'worksheets/sheet1.xml#fragment','worksheets/sheet1.xml?x=1',
                       'worksheets/%73heet1.xml','file:/a','worksheets//sheet1.xml','worksheets/./sheet1.xml/'):
            self.archive(relationships(target))
            with self.subTest(target=target),self.assertRaises(ValueError): excel_copy.preflight(self.source,strict_relationships=True)

    def test_duplicate_ids_attributes_and_namespaces(self):
        root=relationships()
        child=root[root.index('<Relationship Id'):root.index('</Relationships>')]
        fixtures=[root.replace('</Relationships>',child+'</Relationships>'),
                  relationships(identifier=''), relationships(identifier='1bad'),
                  root.replace('Type="urn:synthetic"',''),root.replace('Type="urn:synthetic"','Type=""'),
                  relationships(extra='Other="x"'),root.replace(NS,'urn:wrong'),root.replace('/></Relationships>','><x/></Relationship></Relationships>')]
        for xml in fixtures:
            self.archive(xml)
            with self.subTest(xml=xml),self.assertRaises(ValueError): excel_copy.preflight(self.source,strict_relationships=True)

    def test_part_naming_and_source_existence(self):
        for name in ('wrong.rels','xl/_rels/missing.xml.rels','xl/_rels/workbook.xml.RELS'):
            self.archive(relationships(),name)
            with self.subTest(name=name),self.assertRaises(ValueError): excel_copy.preflight(self.source,strict_relationships=True)

    def test_global_relationship_budget(self):
        self.archive(relationships())
        with patch.object(excel_copy,'MAX_RELATIONSHIPS',0),self.assertRaises(ValueError):
            excel_copy.preflight(self.source,strict_relationships=True)

    def test_actual_cli_normal_workbook_and_policy_rejection(self):
        w=Workbook();w.active['A1']='literal';w.save(self.source);w.close()
        script=Path(excel_copy.__file__).resolve()
        r=subprocess.run([sys.executable,str(script),str(self.source),str(self.output),'--strict-relationships'],capture_output=True,text=True)
        self.assertEqual(r.returncode,0,r.stderr);self.output.unlink()
        self.archive(relationships('missing.xml'));before=self.source.read_bytes()
        excel_copy.preflight(self.source)  # Legacy default remains syntax-only.
        r=subprocess.run([sys.executable,str(script),str(self.source),str(self.output),'--strict-relationships'],capture_output=True,text=True)
        self.assertEqual(r.returncode,2);self.assertEqual(r.stdout,'');self.assertFalse(self.output.exists())
        self.assertEqual(self.source.read_bytes(),before)


if __name__ == '__main__': unittest.main()
