"""Offline literal-value XLSX export. Never calculates formulas or edits inputs."""
import argparse
import math
import binascii
import io
import stat
import json
from pathlib import Path
import tempfile
import os
import re
import posixpath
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
MAX_EXPANSION_RATIO = 1000
STREAM_CHUNK_BYTES = 65_536
MAX_RELATIONSHIPS = 10000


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


def preflight(source, *, strict_relationships=False, strict_content_types=False, strict_sheet_references=False):
    """Validate a bounded capture of a local path without exporting values."""
    with _snapshot(source) as captured:
        _preflight_snapshot(captured, strict_relationships=strict_relationships or strict_sheet_references)
        if strict_sheet_references:
            _check_sheet_references(captured)
        if strict_content_types:
            _check_content_types(captured)


def _preflight_snapshot(source, *, strict_relationships=False):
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
            if info.file_size > info.compress_size * MAX_EXPANSION_RATIO:
                raise ValueError('declared ZIP member expansion exceeds 1000:1')
            total += info.file_size
            compressed += info.compress_size
            if total > MAX_TOTAL_BYTES or compressed > MAX_COMPRESSED_BYTES:
                raise ValueError('declared ZIP totals exceed 20000000 bytes')
        if strict_relationships:
            _check_streams(archive, entries, strict_relationships=True)
        else:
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


class _RelationshipSink(_XMLSink):
    """Strict internal-only package policy, not complete OPC schema validation."""
    NS = '{http://schemas.openxmlformats.org/package/2006/relationships}'

    def __init__(self, name, members, budget):
        self.members, self.budget = members, budget
        self.depth, self.ids = 0, set()
        if name == '_rels/.rels':
            self.base = []
        else:
            parts = name.split('/')
            if len(parts) < 2 or parts[-2] != '_rels' or not name.endswith('.rels'):
                raise ValueError('unsupported relationship part name')
            source = '/'.join(parts[:-2] + [parts[-1][:-5]])
            if source not in members or source.casefold().endswith('.rels'):
                raise ValueError('relationship source part is missing or unsupported')
            self.base = parts[:-2]

    def start(self, tag, attrs):
        if self.depth == 0:
            if tag != self.NS + 'Relationships' or attrs:
                raise ValueError('unsupported Relationships root')
        elif self.depth == 1:
            if tag != self.NS + 'Relationship' or not {'Id','Type','Target'} <= set(attrs) or set(attrs) - {'Id','Type','Target','TargetMode'}:
                raise ValueError('unsupported Relationship fields')
            identifier = attrs['Id']
            if not re.fullmatch(r'[A-Za-z_][A-Za-z0-9_.-]{0,127}', identifier) or identifier in self.ids:
                raise ValueError('invalid or duplicate relationship Id')
            self.ids.add(identifier)
            self.budget[0] += 1
            if self.budget[0] > MAX_RELATIONSHIPS:
                raise ValueError('relationship count exceeds budget')
            kind = attrs['Type']
            if not kind or len(kind) > 2048 or any(ord(c) <= 32 or ord(c) >= 127 for c in kind):
                raise ValueError('unsupported relationship Type')
            if attrs.get('TargetMode', 'Internal') != 'Internal':
                raise ValueError('only Internal relationships are supported')
            target = attrs['Target']
            if not re.fullmatch(r'[A-Za-z0-9_./-]{1,2048}', target) or target.startswith('//'):
                raise ValueError('unsupported relationship target URI')
            resolved = [] if target.startswith('/') else list(self.base)
            for part in target.lstrip('/').split('/'):
                if not part:
                    raise ValueError('empty relationship path component')
                if part == '..':
                    if not resolved:
                        raise ValueError('relationship target escapes package root')
                    resolved.pop()
                elif part != '.':
                    resolved.append(part)
            dest = '/'.join(resolved)
            if dest not in self.members or dest.casefold().endswith('.rels'):
                raise ValueError('relationship target is missing or unsupported')
        else:
            raise ValueError('nested relationship markup is unsupported')
        self.depth += 1

    def end(self, tag):
        self.depth -= 1

    def data(self, text):
        if text.strip():
            raise ValueError('relationship text is unsupported')


def _check_streams(archive, entries, *, strict_relationships=False):
    """Count returned bytes and compare CRC/size; never retain whole members."""
    total = 0
    members = {getattr(info, 'filename', '') for info in entries
               if getattr(info, 'filename', '') and not info.filename.endswith('/')}
    budget = [0]
    for info in entries:
        count = crc = 0
        name = getattr(info, "filename", "").casefold()
        sink = _RelationshipSink(info.filename, members, budget) if strict_relationships and name.endswith('.rels') else _XMLSink()
        parser = XMLParser(target=sink, forbid_dtd=True, forbid_entities=True, forbid_external=True) if name.endswith((".xml", ".rels")) else None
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


class _SheetReferenceSink(_XMLSink):
    NS = '{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
    RID = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id'

    def __init__(self):
        self.stack, self.references = [], set()

    def start(self, tag, attrs):
        if not self.stack and tag != self.NS + 'workbook':
            raise ValueError('unsupported workbook root')
        if tag == self.NS + 'sheet':
            identifier = attrs.get(self.RID, '')
            if self.stack != [self.NS + 'workbook', self.NS + 'sheets'] or not re.fullmatch(r'[A-Za-z_][A-Za-z0-9_.-]{0,127}', identifier) or identifier in self.references:
                raise ValueError('missing, duplicate or unsupported sheet relationship Id')
            self.references.add(identifier)
            if len(self.references) > MAX_RELATIONSHIPS:
                raise ValueError('sheet reference budget exceeded')
        if len(self.stack) >= 64:
            raise ValueError('workbook XML nesting exceeds policy')
        self.stack.append(tag)

    def end(self, tag):
        self.stack.pop()


class _WorkbookLinksSink(_RelationshipSink):
    def __init__(self, members):
        super().__init__('xl/_rels/workbook.xml.rels', members, [0])
        self.types, self.targets = {}, {}

    def start(self, tag, attrs):
        super().start(tag, attrs)
        if self.depth == 2:
            self.types[attrs['Id']] = attrs['Type']
            # The parent has already validated the literal internal path.
            self.targets[attrs['Id']] = posixpath.normpath(
                posixpath.join('xl', attrs['Target'])).lstrip('/')


class _WorksheetRootSink(_XMLSink):
    def __init__(self):
        self.stack = []
        self.tables = 0
        self.row = self.column = 0
        self.cell_children = set()
        self.boolean_cell = False
        self.boolean_value = None
        self.numeric_cell = False
        self.numeric_value = None

    def start(self, tag, attrs):
        ns = _SheetReferenceSink.NS
        if not self.stack and tag != ns + 'worksheet':
            raise ValueError('unsupported worksheet root or namespace')
        if len(self.stack) >= 64:
            raise ValueError('worksheet XML nesting exceeds policy')
        local = tag.rsplit('}', 1)[-1]
        if self.stack and self.stack[-1] in (ns + 'v', ns + 'f'):
            raise ValueError('unsupported cell child nested scalar markup')
        if local in ('v', 'f', 'is'):
            if tag != ns + local or self.stack != [ns + n for n in ('worksheet', 'sheetData', 'row', 'c')]:
                raise ValueError('unsupported cell child namespace or placement')
            seen = self.cell_children
            if local in seen or (local == 'is' and seen) or ('is' in seen) or (local == 'f' and 'v' in seen):
                raise ValueError('duplicate, conflicting or out-of-order cell child')
            seen.add(local)
            if self.boolean_cell and local == 'is':
                raise ValueError('unsupported Boolean literal inline content')
            if self.boolean_cell and local == 'v' and 'f' not in seen:
                self.boolean_value = ''
            if self.numeric_cell and local == 'v' and 'f' not in seen:
                self.numeric_value = ''
        parents = {'sheetData': [ns + 'worksheet'],
                   'row': [ns + 'worksheet', ns + 'sheetData'],
                   'c': [ns + 'worksheet', ns + 'sheetData', ns + 'row']}
        if local in parents:
            if tag != ns + local or self.stack != parents[local]:
                raise ValueError('unsupported worksheet child namespace or placement')
            if local == 'sheetData':
                self.tables += 1
                if self.tables > 1:
                    raise ValueError('duplicate worksheet child sheetData')
        if self.stack and self.stack[-1] in (ns + 'sheetData', ns + 'row'):
            expected = ns + ('row' if self.stack[-1] == ns + 'sheetData' else 'c')
            if tag != expected:
                raise ValueError('unsupported worksheet child in cell table')
        if tag == ns + 'row':
            index = attrs.get('r', '')
            if not re.fullmatch(r'[1-9][0-9]{0,6}', index) or not self.row < int(index) <= 1048576:
                raise ValueError('unsupported worksheet child row coordinate')
            self.row, self.column = int(index), 0
        elif tag == ns + 'c':
            self.cell_children = set()
            self.boolean_cell = attrs.get('t') == 'b'
            self.boolean_value = None
            self.numeric_cell = attrs.get('t', 'n') == 'n'
            self.numeric_value = None
            match = re.fullmatch(r'([A-Z]{1,3})([1-9][0-9]{0,6})', attrs.get('r', ''))
            if match is None or int(match[2]) != self.row:
                raise ValueError('unsupported worksheet child cell coordinate')
            column = 0
            for letter in match[1]:
                column = column * 26 + ord(letter) - ord('A') + 1
            if not self.column < column <= 16384:
                raise ValueError('unsupported worksheet child column coordinate')
            self.column = column
        self.stack.append(tag)

    def data(self, text):
        if self.numeric_value is not None and self.stack[-1] == _SheetReferenceSink.NS + 'v':
            if len(self.numeric_value) + len(text) > 128:
                raise ValueError('numeric literal exceeds 128 characters')
            self.numeric_value += text
        if self.boolean_value is not None and self.stack[-1] == _SheetReferenceSink.NS + 'v':
            if len(self.boolean_value) + len(text) > 1:
                raise ValueError('Boolean literal must be exactly 0 or 1')
            self.boolean_value += text

    def end(self, tag):
        if tag == _SheetReferenceSink.NS + 'v' and self.numeric_value is not None:
            value = self.numeric_value
            if value and (not re.fullmatch(r'[+-]?(?:[0-9]+(?:\.[0-9]*)?|\.[0-9]+)(?:[eE][+-]?[0-9]+)?', value)
                    or not math.isfinite(float(value))):
                raise ValueError('numeric literal must be a finite decimal')
            if value and float(value) == 0 and any(d in '123456789' for d in value.lower().partition('e')[0]):
                raise ValueError('numeric literal underflows to zero')
            self.numeric_value = None
        if tag == _SheetReferenceSink.NS + 'v' and self.boolean_value is not None:
            if self.boolean_value not in ('0', '1'):
                raise ValueError('Boolean literal must be exactly 0 or 1')
            self.boolean_value = None
        self.stack.pop()


def _check_sheet_references(captured):
    captured.seek(0)
    with ZipFile(captured) as archive:
        members = {i.filename for i in archive.infolist() if not i.is_dir()}
        if not {'xl/workbook.xml', 'xl/_rels/workbook.xml.rels'} <= members:
            raise ValueError('conventional workbook and relationships required')
        sheets, links = _SheetReferenceSink(), _WorkbookLinksSink(members)
        for name, sink in [('xl/workbook.xml', sheets), ('xl/_rels/workbook.xml.rels', links)]:
            parser = XMLParser(target=sink, forbid_dtd=True, forbid_entities=True, forbid_external=True)
            with archive.open(name) as stream:
                for chunk in iter(lambda: stream.read(STREAM_CHUNK_BYTES), b''):
                    parser.feed(chunk)
            parser.close()
        kind = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet'
        if not sheets.references or any(links.types.get(identifier) != kind for identifier in sheets.references):
            raise ValueError('missing or wrong-type worksheet relationship')
        # Validate each unique referenced target, including non-XML suffixes.
        for name in sorted({links.targets[i] for i in sheets.references}):
            parser = XMLParser(target=_WorksheetRootSink(), forbid_dtd=True,
                               forbid_entities=True, forbid_external=True)
            try:
                with archive.open(name) as stream:
                    for chunk in iter(lambda: stream.read(STREAM_CHUNK_BYTES), b''):
                        parser.feed(chunk)
                parser.close()
            except (DefusedXmlException, ParseError) as exc:
                raise ValueError('worksheet target XML rejected: ' + name) from exc


class _ContentTypesSink(_XMLSink):
    """Original optional conventional-path policy, not full OPC validation."""
    NS = '{http://schemas.openxmlformats.org/package/2006/content-types}'

    def __init__(self, members):
        self.members = members
        self.depth = 0
        self.defaults, self.overrides = {}, {}

    def start(self, tag, attrs):
        if self.depth == 0:
            if tag != self.NS + 'Types' or attrs:
                raise ValueError('unsupported content-types root')
        elif self.depth == 1:
            if tag == self.NS + 'Default' and set(attrs) == {'Extension', 'ContentType'}:
                key = attrs['Extension'].lower()
                if not attrs['Extension'].isascii() or not re.fullmatch(r'[a-z0-9]{1,32}', key):
                    raise ValueError('unsupported content-type extension')
                mapping = self.defaults
            elif tag == self.NS + 'Override' and set(attrs) == {'PartName', 'ContentType'}:
                key = attrs['PartName']
                if not key.startswith('/') or key[1:] not in self.members:
                    raise ValueError('content-type part is missing or unsupported')
                mapping = self.overrides
            else:
                raise ValueError('unsupported content-type declaration')
            value = attrs['ContentType']
            if key in mapping or not re.fullmatch(r'[A-Za-z0-9!#$&^_.+-]+/[A-Za-z0-9!#$&^_.+-]{1,200}', value):
                raise ValueError('duplicate or unsupported content type')
            mapping[key] = value
            if len(self.defaults) + len(self.overrides) > 2000:
                raise ValueError('content-type declaration budget exceeded')
        else:
            raise ValueError('nested content-type markup unsupported')
        self.depth += 1

    def end(self, tag):
        self.depth -= 1

    def data(self, text):
        if text.strip():
            raise ValueError('content-type text unsupported')


def _check_content_types(captured):
    captured.seek(0)
    with ZipFile(captured) as archive:
        members = {i.filename for i in archive.infolist() if not i.is_dir()}
        if '[Content_Types].xml' not in members or 'xl/workbook.xml' not in members:
            raise ValueError('conventional content-types/workbook parts required')
        sink = _ContentTypesSink(members)
        parser = XMLParser(target=sink, forbid_dtd=True, forbid_entities=True, forbid_external=True)
        with archive.open('[Content_Types].xml') as stream:
            for chunk in iter(lambda: stream.read(STREAM_CHUNK_BYTES), b''):
                parser.feed(chunk)
        parser.close()
        prefix = 'application/vnd.openxmlformats-officedocument.spreadsheetml.'
        for name in members:
            expected = prefix + 'sheet.main+xml' if name == 'xl/workbook.xml' else prefix + 'worksheet+xml' if re.fullmatch(r'xl/worksheets/[^/]+\.xml', name) else None
            if expected and sink.overrides.get('/' + name, sink.defaults.get('xml')) != expected:
                raise ValueError('missing or mismatched supported content type: ' + name)


def bounds(value):
    if not isinstance(value, str) or not re.fullmatch(r'[A-Z]{1,3}[1-9][0-9]{0,6}:[A-Z]{1,3}[1-9][0-9]{0,6}', value):
        raise ValueError('range must be uppercase A1:B2 notation without dollar signs')
    c1, r1, c2, r2 = range_boundaries(value)
    if c1 > c2 or r1 > r2 or c2 > 16384 or r2 > 1048576 or r2*c2 > 100000:
        raise ValueError('range is reversed, out of bounds or exceeds origin rectangle limit')
    return c1, r1, c2, r2


def copy_values(source, output, *, sheet=None, cell_range=None, strict_relationships=False, strict_content_types=False, strict_sheet_references=False):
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
        _preflight_snapshot(captured, strict_relationships=strict_relationships or strict_sheet_references)
        if strict_sheet_references:
            _check_sheet_references(captured)
        if strict_content_types:
            _check_content_types(captured)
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
    parser.add_argument('--strict-relationships', action='store_true', help='require supported internal package relationships')
    parser.add_argument('--strict-content-types', action='store_true', help='require supported conventional workbook content types')
    parser.add_argument('--strict-sheet-references', action='store_true', help='require supported workbook worksheet references and internal relationships')
    args = parser.parse_args()
    try:
        result = copy_values(args.source, args.output, sheet=args.sheet, cell_range=args.cell_range, strict_relationships=args.strict_relationships, strict_content_types=args.strict_content_types, strict_sheet_references=args.strict_sheet_references)
    except Exception:
        parser.exit(2, 'error: workbook export failed\n')
    print(json.dumps(result, sort_keys=True))


if __name__ == '__main__':
    main()
