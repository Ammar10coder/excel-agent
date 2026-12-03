"""Bounded spreadsheet loading, inspection, and export."""

import csv
import io
import zipfile
from pathlib import Path

from openpyxl import Workbook, load_workbook

MAX_BYTES = 8 * 1024 * 1024
MAX_CELLS = 100_000


def load(data: bytes, filename: str):
    if len(data) > MAX_BYTES:
        raise ValueError("Upload exceeds 8 MiB.")
    extension = Path(filename).suffix.lower()
    if extension == ".csv":
        book = Workbook()
        sheet = book.active
        sheet.title = "Data"
        for index, row in enumerate(csv.reader(io.StringIO(data.decode("utf-8-sig"), newline=""), strict=True), 1):
            if index > MAX_CELLS or index * max(sheet.max_column, len(row)) > MAX_CELLS or len(row) > 16384:
                raise ValueError("CSV exceeds spreadsheet limits.")
            for column, value in enumerate(row, 1):
                cell = sheet.cell(index, column)
                cell.value = value
                cell.data_type = "s"
        return book
    if extension != ".xlsx":
        raise ValueError("Supported input types are .xlsx and UTF-8 .csv.")
    with zipfile.ZipFile(io.BytesIO(data)) as archive:
        entries = archive.infolist()
        if len(entries) > 1000 or sum(item.file_size for item in entries) > 40 * 1024 * 1024:
            raise ValueError("Expanded workbook exceeds processing limits.")
        if any("vbaproject" in name.lower() or "externallinks/" in name.lower()
               for name in archive.namelist()):
            raise ValueError("Workbooks with macros or external workbook links are unsupported.")
    book = load_workbook(io.BytesIO(data), keep_links=False)
    if len(book.worksheets) > 30 or sum(ws.max_row * ws.max_column for ws in book.worksheets) > MAX_CELLS:
        raise ValueError("Workbook exceeds the limit of 30 sheets or 100,000 grid cells.")
    return book


def inspect(book, include_values=True):
    result = []
    for ws in book.worksheets:
        types = {}
        formulas = []
        formula_count = 0
        for row in ws.iter_rows():
            for cell in row:
                if cell.value is None:
                    continue
                kind = "formula" if cell.data_type == "f" else type(cell.value).__name__
                types.setdefault(cell.column, set()).add(kind)
                if cell.data_type == "f":
                    formula_count += 1
                    if len(formulas) < 10:
                        formulas.append({"cell": cell.coordinate, "formula": str(cell.value)[:200]})
        sample = [
            [str(c.value)[:150] if c.value is not None else None for c in row]
            for row in ws.iter_rows(max_row=min(ws.max_row, 6), max_col=min(ws.max_column, 30))
        ] if include_values else []
        result.append({
            "sheet": ws.title, "rows": ws.max_row, "columns": ws.max_column,
            "headers": sample[0] if sample else [], "sample_rows": sample[1:],
            "column_types": {str(k): sorted(v) for k, v in types.items()},
            "formula_count": formula_count, "formulas": formulas if include_values else [],
        })
    return result


def export(book):
    stream = io.BytesIO()
    book.save(stream)
    return stream.getvalue()
