import os
from pathlib import Path
import subprocess
import sys
import tempfile
import unittest
from unittest.mock import patch
from zipfile import ZipFile
from openpyxl import Workbook
import excel_copy


class XMLTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory(); self.addCleanup(self.temp.cleanup)
        self.source = Path(self.temp.name) / 'source.xlsx'
        self.output = Path(self.temp.name) / 'output.xlsx'

    def archive(self, name, content):
        with ZipFile(self.source, 'w') as z: z.writestr(name, content)

    def test_dtd_entities_encodings_and_relationships_reject_before_workbook(self):
        fixtures = ['<!DOCTYPE r><r/>', '<!DOCTYPE r [<!ENTITY x "small">]><r>&x;</r>',
                    '<!DOCTYPE r SYSTEM "https://example.invalid/no-fetch"><r/>',
                    '<!DOCTYPE r [<!ENTITY x SYSTEM "file:///nonexistent-synthetic">]><r>&x;</r>']
        for name in ('xl/worksheets/sheet1.xml', '_rels/.rels', 'unused.XML'):
            for text in fixtures:
                for encoding in ('utf-8', 'utf-16'):
                    self.archive(name, text.encode(encoding)); before = self.source.read_bytes()
                    with self.subTest(name=name,encoding=encoding,text=text), patch.object(excel_copy,'load_workbook') as loader:
                        with self.assertRaises(ValueError): excel_copy.copy_values(self.source,self.output)
                        loader.assert_not_called()
                    self.assertEqual(self.source.read_bytes(),before)
                    self.assertFalse(self.output.exists())

    def test_malformed_and_truncated_xml_rejected(self):
        for content in (b'<r>', b'<r></s>', b'', b'not xml'):
            self.archive('xl/workbook.xml',content)
            with self.subTest(content=content), self.assertRaises(ValueError): excel_copy.preflight(self.source)

    def test_chunked_valid_unicode_comments_and_predefined_entities(self):
        content = '<?xml version="1.0"?><r><!-- literal &lt;!DOCTYPE -->café &amp; &#65;<s/></r>'
        for encoding in ('utf-8','utf-16'):
            self.archive('safe.xml',content.encode(encoding))
            with patch.object(excel_copy,'STREAM_CHUNK_BYTES',3): excel_copy.preflight(self.source)
        self.archive('opaque.bin',b'not XML')
        excel_copy.preflight(self.source)

    def test_unsafe_backend_rejected_before_load(self):
        w=Workbook();w.save(self.source);w.close()
        with patch.object(excel_copy._xml_functions,'fromstring',object()), patch.object(excel_copy,'load_workbook') as loader:
            with self.assertRaisesRegex(ValueError,'defusedxml'): excel_copy.copy_values(self.source,self.output)
            loader.assert_not_called()
        self.assertFalse(self.output.exists())

    def test_real_cli_and_no_clobber(self):
        script=Path(__file__).resolve().parents[1]/'excel_copy.py'
        w=Workbook();w.active['A1']='safe';w.save(self.source);w.close()
        r=subprocess.run([sys.executable,str(script),str(self.source),str(self.output)],capture_output=True,text=True)
        self.assertEqual(r.returncode,0,r.stderr)
        self.output.unlink()
        env = {**os.environ, 'OPENPYXL_DEFUSEDXML':'False'}
        r=subprocess.run([sys.executable,str(script),str(self.source),str(self.output)],capture_output=True,text=True,env=env)
        self.assertEqual(r.returncode,2);self.assertEqual(r.stderr, 'error: workbook export failed\n');self.assertFalse(self.output.exists())
        self.archive('unused.xml',b'<!DOCTYPE r><r/>');before=self.source.read_bytes()
        r=subprocess.run([sys.executable,str(script),str(self.source),str(self.output)],capture_output=True,text=True)
        self.assertEqual(r.returncode,2);self.assertEqual(r.stdout,'');self.assertFalse(self.output.exists())
        self.assertEqual(self.source.read_bytes(),before)
        self.output.write_bytes(b'keep')
        with self.assertRaises(ValueError): excel_copy.copy_values(self.source,self.output)
        self.assertEqual(self.output.read_bytes(),b'keep')
