"""FastAPI entry point. Original files stay in the browser between requests."""

import csv
import hashlib
import hmac
import io
import secrets
import time
from pathlib import Path
from zipfile import BadZipFile
from xml.etree.ElementTree import ParseError

from defusedxml.common import DefusedXmlException
from dotenv import load_dotenv
from fastapi import FastAPI, File, Form, HTTPException, UploadFile
from fastapi.responses import Response
from fastapi.staticfiles import StaticFiles
from openpyxl import Workbook
from openpyxl.formula.tokenizer import TokenizerError
from openpyxl.formula.translate import TranslatorError
from openpyxl.utils.exceptions import InvalidFileException

from .actions import Plan, execute
from .planner import plan_request
from .workbook import MAX_BYTES, export, inspect, load

load_dotenv()
app = FastAPI(title="Excel Agent", version="1.0.0")
_SIGNING_KEY = secrets.token_bytes(32)
WORKBOOK_TYPE = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
ERRORS = (ValueError, BadZipFile, ParseError, InvalidFileException, DefusedXmlException,
          KeyError, IndexError, TypeError, TokenizerError, TranslatorError, csv.Error)


def read(file):
    data = file.file.read(MAX_BYTES + 1)
    if len(data) > MAX_BYTES:
        raise HTTPException(413, "Upload exceeds 8 MiB.")
    return data


def sign(data, filename, plan, expires):
    payload = "\n".join((hashlib.sha256(data).hexdigest(), filename, plan.model_dump_json(), str(expires)))
    return hmac.new(_SIGNING_KEY, payload.encode(), hashlib.sha256).hexdigest()


def error(exc):
    return HTTPException(422, str(exc)[:300] or "The spreadsheet could not be processed.")


@app.get("/api/health")
def health():
    return {"status": "ok"}


@app.get("/api/new")
def new_workbook():
    return Response(export(Workbook()), media_type=WORKBOOK_TYPE)


@app.post("/api/inspect")
def inspect_file(file: UploadFile = File(...)):
    data = read(file)
    try:
        return {"sheets": inspect(load(data, file.filename))}
    except ERRORS as exc:
        raise error(exc) from exc


@app.post("/api/preview")
def preview(file: UploadFile = File(...), instruction: str = Form("", max_length=2000),
                  ai: bool = Form(False), tool_plan: str = Form("", max_length=24_000)):
    data = read(file)
    try:
        book = load(data, file.filename)
        metadata = inspect(book, include_values=ai) if not tool_plan else []
        # Send column headers and types, never sample rows or formula bodies, for AI planning.
        for sheet in metadata:
            sheet.pop("sample_rows")
            sheet.pop("formulas")
        plan = Plan.model_validate_json(tool_plan) if tool_plan else plan_request(instruction, metadata, ai)
        changes = execute(book, plan)
        expires = int(time.time()) + 900
        return {"plan": plan.model_dump(), "changes": changes,
                "confirmation_required": any(row["destructive"] for row in changes),
                "token": f"{expires}.{sign(data, file.filename, plan, expires)}"}
    except ERRORS as exc:
        raise error(exc) from exc


def csv_export(book, name):
    if name and name not in book.sheetnames:
        raise ValueError("Worksheet does not exist.")
    ws = book[name] if name else book.active
    buffer = io.StringIO(newline="")
    writer = csv.writer(buffer)
    for row in ws.iter_rows(values_only=True):
        writer.writerow([
            "'" + val if isinstance(val, str) and val.lstrip().startswith(("=", "+", "-", "@"))
            else val for val in row
        ])
    return buffer.getvalue().encode("utf-8-sig")


@app.post("/api/export")
def export_file(file: UploadFile = File(...), tool_plan: str = Form(..., max_length=24_000),
                      token: str = Form(..., max_length=100), confirmed: bool = Form(False),
                      format: str = Form("xlsx"), csv_sheet: str = Form("", max_length=31)):
    data = read(file)
    try:
        plan = Plan.model_validate_json(tool_plan)
        expires, digest = token.split(".", 1)
        if int(expires) < time.time() or not hmac.compare_digest(digest, sign(data, file.filename, plan, expires)):
            raise ValueError("Preview expired or the file or plan changed. Preview again.")
        book = load(data, file.filename)
        changes = execute(book, plan)
        if not confirmed and any(row["destructive"] for row in changes):
            raise HTTPException(409, "Confirm the changes before exporting.")
        if format == "csv":
            body, media = csv_export(book, csv_sheet), "text/csv"
        elif format == "xlsx":
            body, media = export(book), WORKBOOK_TYPE
        else:
            raise ValueError("Choose xlsx or csv.")
        return Response(body, media_type=media, headers={
            "Content-Disposition": f'attachment; filename="excel-agent-updated.{format}"',
            "Cache-Control": "no-store",
        })
    except ERRORS as exc:
        raise error(exc) from exc


app.mount("/", StaticFiles(directory=Path(__file__).parent / "static", html=True), name="frontend")
