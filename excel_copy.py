"""Offline literal-value XLSX export. Never calculates formulas or edits inputs."""
import argparse
import json
from pathlib import Path
import tempfile
import os
import re
from openpyxl.utils.cell import range_boundaries
from zipfile import ZipFile
from openpyxl import Workbook, load_workbook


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
    # Bound normal local workbooks; this is not an untrusted-document sandbox.
    with ZipFile(source) as archive:
        if sum(i.file_size for i in archive.infolist()) > 20_000_000:
            raise ValueError('expanded workbook exceeds 20 MB limit')
    src = load_workbook(source, read_only=True, data_only=False, keep_links=False)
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
