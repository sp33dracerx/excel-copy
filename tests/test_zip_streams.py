import binascii
import io
from pathlib import Path
import struct
import subprocess
import sys
import tempfile
from types import SimpleNamespace
import unittest
from unittest.mock import patch
from zipfile import ZipFile, ZIP_STORED, BadZipFile
import excel_copy


class StreamTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory(); self.addCleanup(self.temp.cleanup)
        self.source = Path(self.temp.name) / 'source.xlsx'
        self.output = Path(self.temp.name) / 'output.xlsx'
        with ZipFile(self.source, 'w', compression=ZIP_STORED) as z:
            z.writestr('sample', b'abcd')

    def corrupt_payload(self):
        data = bytearray(self.source.read_bytes())
        offset = data.index(b'abcd'); data[offset] ^= 1
        self.source.write_bytes(data)

    def test_crc_rejection_precedes_parser_and_preserves_source(self):
        self.corrupt_payload(); before = self.source.read_bytes()
        with patch.object(excel_copy, 'load_workbook') as parser:
            with self.assertRaises(BadZipFile): excel_copy.copy_values(self.source, self.output)
            parser.assert_not_called()
        self.assertEqual(self.source.read_bytes(), before)
        self.assertFalse(self.output.exists())

    def test_declared_length_mismatch_and_zero_truncation(self):
        original = self.source.read_bytes()
        for size in (5, 0):
            data = bytearray(original); at = data.index(b'PK\x01\x02')
            struct.pack_into('<I', data, at+24, size)
            self.source.write_bytes(data)
            with self.subTest(size=size), self.assertRaises((ValueError, BadZipFile)):
                excel_copy.preflight(self.source)

    def test_bounded_reads_empty_member_and_exact_budget(self):
        requests = []
        class Reader(io.BytesIO):
            def read(self, n=-1):
                requests.append(n); return super().read(n)
        archive = SimpleNamespace(open=lambda info: Reader(info.payload))
        entries = [SimpleNamespace(payload=x, file_size=len(x), CRC=binascii.crc32(x))
                   for x in (b'', b'abcdefgh')]
        with patch.object(excel_copy, 'STREAM_CHUNK_BYTES', 3), \
             patch.object(excel_copy, 'MAX_MEMBER_BYTES', 8), \
             patch.object(excel_copy, 'MAX_TOTAL_BYTES', 8):
            excel_copy._check_streams(archive, entries)
        self.assertTrue(requests); self.assertTrue(all(1 <= n <= 3 for n in requests))

    def test_returned_byte_budgets_independent_of_metadata(self):
        archive = SimpleNamespace(open=lambda info: io.BytesIO(info.payload))
        cases = [(2, 10, [b'abc']), (3, 3, [b'ab', b'cd'])]
        for member_limit, total_limit, payloads in cases:
            entries = [SimpleNamespace(payload=x, file_size=len(x), CRC=binascii.crc32(x)) for x in payloads]
            with patch.object(excel_copy, 'MAX_MEMBER_BYTES', member_limit), \
                 patch.object(excel_copy, 'MAX_TOTAL_BYTES', total_limit), self.assertRaises(ValueError):
                excel_copy._check_streams(archive, entries)
        entry = SimpleNamespace(payload=b'abc', file_size=3, CRC=0)
        with self.assertRaises(ValueError): excel_copy._check_streams(archive, [entry])

    def test_actual_cli_corrupt_member_no_output(self):
        self.corrupt_payload(); before = self.source.read_bytes()
        r = subprocess.run([sys.executable, excel_copy.__file__, str(self.source), str(self.output)],
                           capture_output=True, text=True)
        self.assertEqual(r.returncode, 2); self.assertEqual(r.stdout, '')
        self.assertEqual(r.stderr, 'error: workbook export failed\n')
        self.assertEqual(self.source.read_bytes(), before); self.assertFalse(self.output.exists())
