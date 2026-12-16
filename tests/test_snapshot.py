import builtins
import os
from pathlib import Path
import subprocess
import sys
import tempfile
import unittest
from unittest.mock import patch
from openpyxl import Workbook, load_workbook
import excel_copy


class SnapshotTests(unittest.TestCase):
    def setUp(self):
        self.temp=tempfile.TemporaryDirectory();self.addCleanup(self.temp.cleanup)
        self.root=Path(self.temp.name);self.source=self.root/'source.xlsx';self.output=self.root/'output.xlsx'
        self.other=self.root/'other.xlsx'
        for path,value in ((self.source,'captured'),(self.other,'replacement')):
            w=Workbook();w.active['A1']=value;w.save(path);w.close()

    def assert_captured(self):
        w=load_workbook(self.output)
        try: self.assertEqual(w.active['A1'].value,'captured')
        finally: w.close()

    def test_replacement_after_validation_does_not_change_export(self):
        check=excel_copy._check_streams
        def replace(archive,entries):
            check(archive,entries)
            self.source.write_bytes(self.other.read_bytes())
        with patch.object(excel_copy,'_check_streams',side_effect=replace):
            excel_copy.copy_values(self.source,self.output)
        self.assert_captured()
        self.assertEqual(self.source.read_bytes(),self.other.read_bytes())

    @unittest.skipUnless(os.name=='posix','symlink replacement fixture requires POSIX')
    def test_symlink_retarget_after_capture(self):
        link=self.root/'link.xlsx';link.symlink_to(self.source)
        check=excel_copy._check_streams
        def retarget(archive,entries):
            check(archive,entries);link.unlink();link.symlink_to(self.other)
        with patch.object(excel_copy,'_check_streams',side_effect=retarget):
            excel_copy.copy_values(link,self.output)
        self.assert_captured()
        self.assertEqual(link.resolve(),self.other)

    def test_capture_mutation_rejected_and_descriptor_closed(self):
        handles=[]
        class Reader:
            def __init__(this,path,mode):
                this.stream=builtins.open(path,mode);handles.append(this.stream)
            def __enter__(this): return this
            def __exit__(this,*args): this.stream.close()
            def fileno(this): return this.stream.fileno()
            def read(this,size):
                data=this.stream.read(size)
                with builtins.open(self.source,'ab') as writer: writer.write(b'changed')
                return data
        with patch.object(excel_copy,'open',Reader,create=True):
            with self.assertRaisesRegex(ValueError,'changed'): excel_copy.copy_values(self.source,self.output)
        self.assertTrue(all(h.closed for h in handles));self.assertFalse(self.output.exists())

    def test_capture_budget_exact_bound_and_nonregular(self):
        self.source.write_bytes(b'abcd');requests=[]
        class Reader:
            def __init__(this,path,mode): this.stream=builtins.open(path,mode)
            def __enter__(this): return this
            def __exit__(this,*args): this.stream.close()
            def fileno(this): return this.stream.fileno()
            def read(this,size): requests.append(size);return this.stream.read(size)
        with patch.object(excel_copy,'MAX_ARCHIVE_BYTES',4),patch.object(excel_copy,'open',Reader,create=True):
            with excel_copy._snapshot(self.source) as captured: self.assertEqual(captured.read(),b'abcd')
        self.assertEqual(requests,[5])
        with patch.object(excel_copy,'MAX_ARCHIVE_BYTES',3):
            with self.assertRaises(ValueError): excel_copy._snapshot(self.source)
        with self.assertRaises(ValueError): excel_copy._snapshot(os.devnull)

    def test_cleanup_and_real_cli(self):
        capture=excel_copy._snapshot;seen=[]
        def track(path):
            stream=capture(path);seen.append(stream);return stream
        with patch.object(excel_copy,'_snapshot',side_effect=track),patch.object(excel_copy,'load_workbook',side_effect=ValueError('synthetic')):
            with self.assertRaises(ValueError): excel_copy.copy_values(self.source,self.output)
        self.assertTrue(seen[0].closed);self.assertFalse(self.output.exists())
        script=Path(__file__).resolve().parents[1]/'excel_copy.py'
        r=subprocess.run([sys.executable,str(script),str(self.source),str(self.output)],capture_output=True,text=True)
        self.assertEqual(r.returncode,0,r.stderr);self.assert_captured()
        self.output.unlink();self.source.write_bytes(b'x'*(20_000_000+1))
        r=subprocess.run([sys.executable,str(script),str(self.source),str(self.output)],capture_output=True,text=True)
        self.assertEqual(r.returncode,2);self.assertEqual(r.stdout,'');self.assertFalse(self.output.exists())
