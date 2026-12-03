"""Validated spreadsheet tools. All mutations are applied to a request-local copy."""

import math
import re
from copy import copy
from typing import Literal

from openpyxl.chart import BarChart, Reference
from openpyxl.formula.tokenizer import Tokenizer
from openpyxl.formula.translate import Translator
from openpyxl.styles import Font, PatternFill
from openpyxl.utils.cell import range_boundaries
from pydantic import BaseModel, ConfigDict, Field

from .workbook import MAX_CELLS

CELL = r"\$?[A-Z]{1,3}\$?[1-9][0-9]{0,6}"
FUNCTIONS = {"SUM", "AVERAGE", "MIN", "MAX", "COUNT", "COUNTA", "IF", "IFERROR",
             "ROUND", "ABS", "SUMIF", "COUNTIF", "AND", "OR", "NOT"}


class Action(BaseModel):
    model_config = ConfigDict(extra="forbid", allow_inf_nan=False)
    op: Literal["create_sheet", "set", "fill_formula", "sort", "filter", "deduplicate",
                "fill_missing", "summary", "chart", "format", "highlight_above"]
    sheet: str = Field(min_length=1, max_length=31)
    target: str = Field(default="A1", max_length=30)
    value: str | int | float | bool | None = None
    formula: str | None = Field(default=None, max_length=1024)
    column: int = Field(default=1, ge=1, le=16384)
    metric_column: int = Field(default=2, ge=1, le=16384)
    descending: bool = False
    output: str | None = Field(default=None, max_length=31)


class Plan(BaseModel):
    model_config = ConfigDict(extra="forbid")
    actions: list[Action] = Field(min_length=1, max_length=12)


def bounds(target):
    if not re.fullmatch(rf"{CELL}(?::{CELL})?", target.upper()):
        raise ValueError(f"Invalid cell or range: {target}")
    x1, y1, x2, y2 = range_boundaries(target.upper())
    if not (1 <= x1 <= x2 <= 16384 and 1 <= y1 <= y2 <= 1048576):
        raise ValueError("Range exceeds Excel boundaries or is reversed.")
    return x1, y1, x2, y2


def validate_formula(formula):
    if not formula or not formula.startswith("="):
        raise ValueError("A formula must begin with '='.")
    tokens = Tokenizer(formula).items
    if not tokens:
        raise ValueError("Formula is empty.")
    expecting_value = True
    scopes = []
    for token in tokens:
        if token.type == "WHITE-SPACE":
            continue
        if token.type in {"FUNC", "PAREN"} and token.subtype == "OPEN":
            if not expecting_value:
                raise ValueError("Missing operator before parentheses.")
            scopes.append(token.type)
        elif token.type in {"FUNC", "PAREN"} and token.subtype == "CLOSE":
            if expecting_value or not scopes or scopes.pop() != token.type:
                raise ValueError("Unbalanced parentheses or missing argument.")
        elif token.type == "OPERAND" or token.type == "OPERATOR-POSTFIX":
            if expecting_value != (token.type == "OPERAND"):
                raise ValueError("Missing formula operand or operator.")
            expecting_value = False
        elif token.type == "OPERATOR-PREFIX":
            if not expecting_value:
                raise ValueError("Unexpected unary operator.")
        elif token.type == "OPERATOR-INFIX" or (token.type == "SEP" and token.subtype == "ARG"):
            if expecting_value or (token.type == "SEP" and (not scopes or scopes[-1] != "FUNC")):
                raise ValueError("Unexpected operator or separator.")
            expecting_value = True
        else:
            raise ValueError("Unsupported formula token.")
        if token.type == "FUNC" and token.subtype == "OPEN":
            if token.value[:-1].upper() not in FUNCTIONS:
                raise ValueError(f"Unsupported formula function: {token.value[:-1]}")
        elif token.type == "OPERAND" and token.subtype == "RANGE":
            bounds(token.value)
        elif token.type == "ARRAY" or token.subtype == "ERROR":
            raise ValueError("Formula contains an unsupported array or error literal.")
    if expecting_value or scopes:
        raise ValueError("Formula is incomplete.")
    # Excel performs full formula evaluation when opening the exported workbook.


def write_value(cell, value):
    if isinstance(value, str) and len(value) > 10_000:
        raise ValueError("Text exceeds the per-cell length limit.")
    cell.value = value
    if isinstance(value, str):
        cell.data_type = "s"


def add_sheet(book, title):
    if not title or title.casefold() in {name.casefold() for name in book.sheetnames}:
        raise ValueError("Choose a new, non-empty worksheet name.")
    if re.search(r"[\\/:*?\[\]]", title) or title.startswith("'") or title.endswith("'"):
        raise ValueError("Invalid worksheet name.")
    if len(book.worksheets) >= 30:
        raise ValueError("At most 30 worksheets are supported.")
    return book.create_sheet(title)


def numeric(value):
    if isinstance(value, str):
        try:
            value = float(value)
        except ValueError:
            return None
    return value if type(value) in (int, float) and math.isfinite(value) else None


def execute(book, plan):
    changes = []
    for action in plan.actions:
        try:
            changes.append(apply(book, action))
        except (ValueError, TypeError, IndexError, ArithmeticError) as exc:
            raise ValueError(f"{action.op} on {action.sheet}: {exc}") from exc
    return changes


def apply(book, action):
    op = action.op
    report = {"action": op, "sheet": action.sheet, "range": action.target,
              "changed": 0, "destructive": False, "examples": []}
    if op == "create_sheet":
        add_sheet(book, action.sheet)
        report["changed"] = 1
        return report
    if action.sheet not in book.sheetnames:
        raise ValueError("Worksheet does not exist.")
    ws = book[action.sheet]
    x1, y1, x2, y2 = bounds(action.target)
    other_cells = sum(s.max_column * s.max_row for s in book.worksheets if s != ws)
    if other_cells + max(x2, ws.max_column) * max(y2, ws.max_row) > MAX_CELLS:
        raise ValueError("Requested range exceeds the workbook grid budget.")
    if op in {"set", "fill_formula", "fill_missing", "sort", "deduplicate"}:
        for merged in ws.merged_cells.ranges:
            if x1 <= merged.max_col and x2 >= merged.min_col and y1 <= merged.max_row and y2 >= merged.min_row:
                raise ValueError("Edits intersect merged cells.")
    rows = list(ws.iter_rows(min_col=x1, min_row=y1, max_col=x2, max_row=y2))
    width = x2 - x1 + 1

    def change(cell, value, formula=False):
        previous = cell.value
        if previous == value and (not formula or cell.data_type == "f"):
            return
        if formula:
            cell.value = value
        else:
            write_value(cell, value)
        report["changed"] += 1
        report["destructive"] |= previous is not None
        if len(report["examples"]) < 8:
            report["examples"].append({"cell": cell.coordinate,
                                       "before": str(previous)[:150] if previous is not None else None,
                                       "after": str(value)[:150] if value is not None else None})

    if op in {"set", "fill_missing", "fill_formula"}:
        if op == "fill_formula":
            validate_formula(action.formula)
            translator = Translator(action.formula, origin=rows[0][0].coordinate)
        for row in rows:
            for cell in row:
                if op == "fill_formula":
                    translated = translator.translate_formula(cell.coordinate)
                    validate_formula(translated)
                    change(cell, translated, True)
                elif op == "set" or cell.value in (None, ""):
                    change(cell, action.value)

    elif op in {"sort", "deduplicate"}:
        if x1 != 1 or x2 < ws.max_column:
            raise ValueError("Sorting and deduplication must include all occupied columns.")
        if any(cell.data_type == "f" for row in rows[1:] for cell in row):
            raise ValueError("Sorting or deduplicating formula rows can break references.")
        if not 1 <= action.column <= width:
            raise ValueError("Sort or deduplication column is outside the range.")
        index = action.column - 1
        records = [tuple(cell.value for cell in row) for row in rows[1:]]
        if op == "sort":
            def key(record):
                value = record[index]
                number = numeric(value)
                return (0, number) if number is not None else (1, str(value).casefold())
            present = [r for r in records if r[index] is not None]
            records = sorted(present, key=key, reverse=action.descending) + [r for r in records if r[index] is None]
        else:
            seen = set()
            unique = []
            for record in records:
                marker = record[index]
                if marker is None or marker not in seen:
                    unique.append(record)
                    seen.add(marker)
            records = unique + [(None,) * width] * (len(records) - len(unique))
        for row, record in zip(rows[1:], records):
            for cell, value in zip(row, record):
                change(cell, value)

    elif op == "filter":
        if action.column > width:
            raise ValueError("Filter column is outside the range.")
        if ws.auto_filter.ref:
            report["destructive"] = True
        ws.auto_filter.ref = action.target
        ws.auto_filter.filterColumn = []
        if action.value is not None:
            ws.auto_filter.add_filter_column(action.column - 1, [str(action.value)])
        report["changed"] = 1

    elif op == "summary":
        if max(action.column, action.metric_column) > width:
            raise ValueError("Summary columns are outside the range.")
        totals = {}
        for row in rows[1:]:
            category = row[action.column - 1].value
            metric = numeric(row[action.metric_column - 1].value)
            if category is not None:
                key = str(category)
                total, count = totals.get(key, (0, 0))
                total += metric if metric is not None else 0
                if not math.isfinite(total):
                    raise ValueError("Summary total exceeds numeric limits.")
                totals[key] = (total, count + 1)
        if other_cells + ws.max_column * ws.max_row + 3 * (len(totals) + 1) > MAX_CELLS:
            raise ValueError("Summary would exceed the workbook grid budget.")
        output = add_sheet(book, action.output or "Summary")
        output.append(["Category", "Total", "Rows"])
        for row, (category, (total, count)) in enumerate(totals.items(), 2):
            write_value(output.cell(row, 1), category)
            output.cell(row, 2, total)
            output.cell(row, 3, count)
        report.update(changed=len(totals), output=output.title)

    elif op == "chart":
        if width < 2 or y2 <= y1 or x2 > 16381:
            raise ValueError("Select a category column and numeric columns with headers.")
        chart = BarChart()
        chart.title = "Spreadsheet summary"
        chart.add_data(Reference(ws, min_col=x1 + 1, max_col=x2, min_row=y1, max_row=y2),
                       titles_from_data=True)
        chart.set_categories(Reference(ws, min_col=x1, min_row=y1 + 1, max_row=y2))
        ws.add_chart(chart, ws.cell(y1, x2 + 2).coordinate)
        report["changed"] = 1

    else:
        threshold = numeric(action.value)
        if op == "highlight_above" and threshold is None:
            raise ValueError("Highlighting requires a numeric threshold.")
        for row in rows:
            for cell in row:
                if op == "format":
                    font = copy(cell.font)
                    font.bold = True
                    cell.font = font
                elif (number := numeric(cell.value)) is not None and number > threshold:
                    cell.fill = PatternFill("solid", fgColor="FFF0AD")
                else:
                    continue
                report["changed"] += 1
                report["destructive"] = True
    return report
