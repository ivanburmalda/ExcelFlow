"""Combine flat Excel sheets and audit discarded rows."""
import argparse
from io import BytesIO
from pathlib import Path
from zipfile import BadZipFile

from openpyxl import Workbook, load_workbook
from openpyxl.utils.exceptions import InvalidFileException
from openpyxl.cell import Cell
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter


def clean(value):
    if isinstance(value, str):
        return value.strip() or None
    return value


def read_table(path, sheet):
    book = load_workbook(path, read_only=True)
    try:
        table = book[sheet] if sheet else book.worksheets[0]
        for number, cells in enumerate(table.rows, 1):
            if any(cell.data_type in ("f", "e") for cell in cells):
                raise ValueError(f"{path}, row {number}: export formulas/errors as values first")
            yield tuple(clean(cell.value) for cell in cells)
    finally:
        book.close()


def append(table, row):
    cells = [Cell(table, value=value) for value in row]
    for cell in cells:
        if isinstance(cell.value, str):
            cell.data_type = "s"
    table.append(cells)


def format_table(table):
    table.freeze_panes = "A2"
    table.auto_filter.ref = table.dimensions
    for i, cell in enumerate(table[1], 1):
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="145D62")
        table.column_dimensions[get_column_letter(i)].width = min(50, max(20, len(cell.value)+4))


def merge(paths, output, sheet=None, dedupe=False):
    if output.suffix.lower() != ".xlsx":
        raise ValueError("Output must end in .xlsx")
    if output.exists():
        raise FileExistsError(f"File already exists: {output}")
    book = Workbook()
    data = book.active
    data.title = "Data"
    audit = book.create_sheet("Audit")
    append(audit, ("Source", "Rows read", "Blank", "Duplicates removed", "Kept"))
    headers = None
    seen = set()
    for path in paths:
        rows = read_table(path, sheet)
        try:
            labels = list(next(rows, ()))
            while labels and labels[-1] is None:
                labels.pop()
            if not labels or not all(isinstance(x, str) for x in labels) or len(set(labels)) != len(labels):
                raise ValueError(f"{path}: first row must contain unique text headers")
            if headers is None:
                headers = labels
                append(data, headers)
            if set(labels) != set(headers):
                raise ValueError(f"{path}: column names differ from first file")
            positions = {name: i for i, name in enumerate(labels)}
            blank = dropped = kept = 0
            for number, values in enumerate(rows, 2):
                if any(x is not None for x in values[len(labels):]):
                    raise ValueError(f"{path}, row {number}: data outside headers")
                row = tuple(values[positions[name]] for name in headers)
                if all(x is None for x in row):
                    blank += 1
                    continue
                if dedupe:
                    key = tuple((type(x), x) for x in row)
                    if key in seen:
                        dropped += 1
                        continue
                    seen.add(key)
                append(data, row)
                kept += 1
            append(audit, (path.name, kept + dropped + blank, blank, dropped, kept))
        finally:
            rows.close()
    for table in (data, audit):
        format_table(table)
    buffer = BytesIO()
    book.save(buffer)
    with output.open("xb") as stream:
        stream.write(buffer.getvalue())
    return data.max_row - 1


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("inputs", nargs="+", type=Path, help="Input .xlsx files in priority order")
    parser.add_argument("-o", "--output", required=True, type=Path)
    parser.add_argument("--sheet", help="Sheet name in every file (default: first worksheet)")
    parser.add_argument("--dedupe", action="store_true", help="Keep first copy of each full row")
    args = parser.parse_args()
    try:
        count = merge(args.inputs, args.output, args.sheet, args.dedupe)
    except (OSError, ValueError, KeyError, BadZipFile, InvalidFileException, IndexError) as error:
        parser.error(str(error))
    print(f"Saved {count} rows to {args.output}")


if __name__ == "__main__":
    main()
