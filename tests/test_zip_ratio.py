from pathlib import Path
import subprocess
import sys
import tempfile
import unittest
from unittest.mock import patch
from zipfile import ZipFile, ZIP_DEFLATED, ZIP_STORED
import excel_copy


class ExpansionTests(unittest.TestCase):
    def test_declared_boundary_before_streams(self):
        with tempfile.TemporaryDirectory() as root:
            path = Path(root) / 'source.xlsx'
            with ZipFile(path, 'w', compression=ZIP_STORED) as z:
                z.writestr('data.bin', b'x')
            for size, compressed, reject in [(1000, 1, False), (1001, 1, True),
                                               (1, 0, True), (0, 0, False)]:
                raw = bytearray(path.read_bytes())
                offset = raw.index(b'PK\x01\x02')
                raw[offset+20:offset+24] = compressed.to_bytes(4, 'little')
                raw[offset+24:offset+28] = size.to_bytes(4, 'little')
                path.write_bytes(raw)
                with patch.object(excel_copy, '_check_streams') as streams:
                    if reject:
                        with self.assertRaisesRegex(ValueError, 'expansion'):
                            excel_copy.preflight(path)
                        streams.assert_not_called()
                    else:
                        excel_copy.preflight(path)
                        streams.assert_called_once()

    def test_real_expansion_precedes_loader_and_cli_is_immutable(self):
        with tempfile.TemporaryDirectory() as root:
            path = Path(root) / 'source.xlsx'
            output = Path(root) / 'output.xlsx'
            with ZipFile(path, 'w', compression=ZIP_DEFLATED, compresslevel=9) as z:
                z.writestr('padding.bin', b'0' * 2_000_000)
            with ZipFile(path) as z:
                info = z.infolist()[0]
                self.assertGreater(info.file_size, info.compress_size * 1000)
            before = path.read_bytes()
            with patch.object(excel_copy, 'load_workbook') as loader:
                with self.assertRaisesRegex(ValueError, 'expansion'):
                    excel_copy.copy_values(path, output)
                loader.assert_not_called()
            run = subprocess.run([sys.executable, excel_copy.__file__, str(path), str(output)],
                                 capture_output=True)
            self.assertEqual(run.returncode, 2, run.stderr)
            self.assertEqual(run.stdout, b'')
            self.assertEqual(path.read_bytes(), before)
            self.assertFalse(output.exists())
            output.write_bytes(b'existing')
            with self.assertRaises((ValueError, FileExistsError)):
                excel_copy.copy_values(path, output)
            self.assertEqual(output.read_bytes(), b'existing')

    def test_low_ratio_and_empty_members_still_stream(self):
        with tempfile.TemporaryDirectory() as root:
            path = Path(root) / 'source.xlsx'
            with ZipFile(path, 'w', compression=ZIP_STORED) as z:
                z.writestr('data.bin', bytes(range(256)))
                z.writestr('empty.bin', b'')
            excel_copy.preflight(path)
