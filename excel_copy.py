"""Offline literal-value XLSX export. Never calculates formulas or edits inputs."""
import argparse
import binascii
import io
import stat
import json
from pathlib import Path
import tempfile
import os
import re
from openpyxl.utils.cell import range_boundaries
from zipfile import ZipFile
from openpyxl import Workbook, load_workbook
from openpyxl.xml import functions as _xml_functions
from defusedxml.ElementTree import XMLParser, ParseError
from defusedxml.ElementTree import fromstring as _safe_fromstring, iterparse as _safe_iterparse
from defusedxml.common import DefusedXmlException


MAX_ARCHIVE_BYTES = 20_000_000
MAX_MEMBERS = 1000
MAX_MEMBER_BYTES = 10_000_000
MAX_TOTAL_BYTES = 20_000_000
MAX_COMPRESSED_BYTES = 20_000_000
STREAM_CHUNK_BYTES = 65_536


def _snapshot(source):
    """Capture bounded bytes from one descriptor; metadata is not authenticity."""
    with open(source, 'rb') as stream:
        before = os.fstat(stream.fileno())
        if not stat.S_ISREG(before.st_mode):
            raise ValueError('source must be a regular file')
        if before.st_size > MAX_ARCHIVE_BYTES:
            raise ValueError('archive exceeds 20000000-byte file limit')
        raw = stream.read(MAX_ARCHIVE_BYTES + 1)
        after = os.fstat(stream.fileno())
    if len(raw) > MAX_ARCHIVE_BYTES:
        raise ValueError('archive exceeds 20000000-byte file limit')
    attributes = ('st_dev', 'st_ino', 'st_size', 'st_mtime_ns', 'st_ctime_ns')
    if len(raw) != before.st_size or any(getattr(before, key) != getattr(after, key) for key in attributes):
        raise ValueError('source changed while snapshot was captured')
    return io.BytesIO(raw)


def preflight(source):
    """Validate a bounded capture of a local path without exporting values."""
    with _snapshot(source) as captured:
        _preflight_snapshot(captured)


def _preflight_snapshot(source):
    """Validate the same in-memory bytes later supplied to workbook parsing."""
    with ZipFile(source) as archive:
        entries = archive.infolist()
        if not 1 <= len(entries) <= MAX_MEMBERS:
            raise ValueError('archive must contain 1..1000 members')
        names = set()
        total = compressed = 0
        for info in entries:
            name = info.orig_filename
            parts = name.rstrip('/').split('/')
            if (name != info.filename or not name or name.startswith('/')
                    or '\\' in name or ':' in name or name.endswith('//')
                    or any(not part or part in ('.', '..') for part in parts)
                    or any(ord(c) < 32 or ord(c) == 127 for c in name)):
                raise ValueError('ambiguous ZIP member path')
            canonical = name.rstrip('/').casefold()
            if canonical in names:
                raise ValueError('duplicate or case-ambiguous ZIP member name')
            names.add(canonical)
            if info.flag_bits & 65:
                raise ValueError('encrypted ZIP members are unsupported')
            if info.file_size > MAX_MEMBER_BYTES:
                raise ValueError('declared member size exceeds 10000000 bytes')
            total += info.file_size
            compressed += info.compress_size
            if total > MAX_TOTAL_BYTES or compressed > MAX_COMPRESSED_BYTES:
                raise ValueError('declared ZIP totals exceed 20000000 bytes')
        _check_streams(archive, entries)


class _XMLSink:
    """Discard element/text events instead of retaining a document tree."""
    def start(self, tag, attrs):
        pass

    def end(self, tag):
        pass

    def data(self, text):
        pass

    def close(self):
        return None


def _check_streams(archive, entries):
    """Count returned bytes and compare CRC/size; never retain whole members."""
    total = 0
    for info in entries:
        count = crc = 0
        name = getattr(info, "filename", "").casefold()
        parser = XMLParser(target=_XMLSink(), forbid_dtd=True, forbid_entities=True, forbid_external=True) if name.endswith((".xml", ".rels")) else None
        with archive.open(info) as stream:
            while True:
                # A one-byte sentinel distinguishes exact-budget EOF from excess.
                size = min(STREAM_CHUNK_BYTES, MAX_MEMBER_BYTES-count+1, MAX_TOTAL_BYTES-total+1)
                chunk = stream.read(size)
                if not chunk:
                    break
                count += len(chunk)
                total += len(chunk)
                if count > MAX_MEMBER_BYTES or total > MAX_TOTAL_BYTES:
                    raise ValueError('returned ZIP stream bytes exceed budget')
                crc = binascii.crc32(chunk, crc)
                if parser is not None:
                    try:
                        parser.feed(chunk)
                    except (DefusedXmlException, ParseError) as exc:
                        raise ValueError("XML member rejected: " + info.filename) from exc
        if count != info.file_size or crc != info.CRC:
            raise ValueError('ZIP stream size or CRC mismatch')
        if parser is not None:
            try:
                parser.close()
            except (DefusedXmlException, ParseError) as exc:
                raise ValueError('XML member rejected: ' + info.filename) from exc


def bounds(value):
    if not isinstance(value, str) or not re.fullmatch(r'[A-Z]{1,3}[1-9][0-9]{0,6}:[A-Z]{1,3}[1-9][0-9]{0,6}', value):
        raise ValueError('range must be uppercase A1:B2 notation without dollar signs')
    c1, r1, c2, r2 = range_boundaries(value)
    if c1 > c2 or r1 > r2 or c2 > 16384 or r2 > 1048576 or r2*c2 > 100000:
        raise ValueError('range is reversed, out of bounds or exceeds origin rectangle limit')
    return c1, r1, c2, r2


def copy_values(source, output, *, sheet=None, cell_range=None):
    """Export one literal-only sheet to a new XLSX, preserving cell coordinates."""
    selected = bounds(cell_range) if cell_range is not None else None
    source, output = Path(source), Path(output)
    if source.suffix.lower() != '.xlsx' or output.suffix.lower() != '.xlsx':
        raise ValueError('source and output must use .xlsx')
    if source.resolve() == output.resolve() or output.exists() or output.is_symlink():
        raise ValueError('output must be a new path distinct from source')
    if _xml_functions.fromstring is not _safe_fromstring or _xml_functions.iterparse is not _safe_iterparse:
        raise ValueError('openpyxl requires defusedxml backend without lxml; use the pinned clean environment')
    with _snapshot(source) as captured:
        _preflight_snapshot(captured)
        captured.seek(0)
        return _export_snapshot(captured, output, sheet=sheet, selected=selected)


def _export_snapshot(captured, output, *, sheet, selected):
    src = load_workbook(captured, read_only=True, data_only=False, keep_links=False)
    dst = Workbook()
    temp = None
    try:
        if sheet is not None and sheet not in src.sheetnames:
            raise ValueError('selected sheet does not exist')
        ws = src[sheet] if sheet is not None else src.worksheets[0]
        declared = (ws.max_row, ws.max_column)
        ws.reset_dimensions()
        ws.calculate_dimension(force=True)
        if not selected and (None in declared or ws.max_row > declared[0] or ws.max_column > declared[1]):
            raise ValueError('missing or underreported dimensions; choose an explicit bounded range')
        if ws.max_row * ws.max_column > 100_000:
            raise ValueError('sheet rectangle exceeds 100000 cells')
        target = dst.active
        target.title = ws.title
        count = 0
        options = {} if selected is None else dict(min_col=selected[0], min_row=selected[1], max_col=selected[2], max_row=selected[3])
        for row in ws.iter_rows(**options):
            for cell in row:
                if cell.data_type in ('f', 'e'):
                    raise ValueError('formula or error cell at ' + cell.coordinate)
                if cell.value is not None:
                    out = target.cell(cell.row, cell.column, cell.value)
                    # Preserve literal text beginning with = as text, never a formula.
                    if cell.data_type == 's':
                        out.data_type = 's'
                    count += 1
        with tempfile.NamedTemporaryFile(dir=output.parent, suffix='.xlsx', delete=False) as f:
            temp = Path(f.name)
        dst.save(temp)
        # Atomic no-clobber publication on a filesystem supporting hard links.
        os.link(temp, output)
        return {'sheet': ws.title, 'values_copied': count, 'output': str(output)}
    finally:
        src.close()
        dst.close()
        if temp is not None:
            temp.unlink(missing_ok=True)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('source')
    parser.add_argument('output')
    parser.add_argument('--sheet')
    parser.add_argument('--range', dest='cell_range')
    args = parser.parse_args()
    try:
        result = copy_values(args.source, args.output, sheet=args.sheet, cell_range=args.cell_range)
    except Exception as exc:
        parser.exit(2, f'error: {exc}\n')
    print(json.dumps(result, sort_keys=True))


if __name__ == '__main__':
    main()
