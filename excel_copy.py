"""Offline literal-value XLSX export. Never calculates formulas or edits inputs."""
import argparse
import json
from pathlib import Path
import tempfile
import os
from zipfile import ZipFile
from openpyxl import Workbook, load_workbook


def copy_values(source, output, *, sheet=None):
    """Export one literal-only sheet to a new XLSX, preserving cell coordinates."""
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
        if ws.max_row * ws.max_column > 100_000:
            raise ValueError('sheet rectangle exceeds 100000 cells')
        target = dst.active
        target.title = ws.title
        count = 0
        for row in ws.iter_rows():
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
    args = parser.parse_args()
    try:
        result = copy_values(args.source, args.output, sheet=args.sheet)
    except Exception as exc:
        parser.exit(2, f'error: {exc}\n')
    print(json.dumps(result, sort_keys=True))


if __name__ == '__main__':
    main()
