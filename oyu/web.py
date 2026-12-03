"""A one-page web app: upload a rent roll and/or T-12, get the workbook back.

Files are read in memory and never written to disk or a database.
Run: uvicorn oyu.web:app --reload
"""

from __future__ import annotations

import html
import os
from datetime import date

from fastapi import FastAPI, File, Form, HTTPException, UploadFile
from fastapi.responses import HTMLResponse, Response

from . import __version__
from .pipeline import process, to_workbook

MAX_BYTES = int(os.environ.get("OYU_MAX_UPLOAD_MB", "15")) * 1024 * 1024
app = FastAPI(title="Own Your Underwriting", version=__version__)

PAGE = """<!doctype html><html lang="en"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>Own Your Underwriting</title>
<style>
body{font:16px/1.5 system-ui,sans-serif;max-width:720px;margin:40px auto;padding:0 20px;color:#111}
h1{font-size:28px;margin:0 0 6px} p.lead{color:#555;margin:0 0 24px}
form{border:1px solid #ddd;border-radius:12px;padding:20px;display:grid;gap:14px}
label{font-weight:600;display:grid;gap:6px} input[type=file],input[type=date]{font:inherit}
button{font:inherit;font-weight:600;background:#111;color:#fff;border:0;border-radius:8px;padding:10px 16px;cursor:pointer}
small{color:#666;font-weight:400} footer{margin-top:28px;color:#777;font-size:14px}
</style></head><body>
<h1>Own Your Underwriting</h1>
<p class="lead">Upload a rent roll and a T-12. Get back one clean workbook: unit mix, occupancy, loss-to-lease,
a T-12 mapped to a standard chart of accounts, NOI, and a Sources tab that traces every number to its cell.</p>
<form action="/process" method="post" enctype="multipart/form-data">
<label>Rent roll <small>.xlsx or .csv, one row per unit</small><input type="file" name="rent_roll" accept=".xlsx,.csv"></label>
<label>T-12 <small>.xlsx or .csv, line items with 12 month columns</small><input type="file" name="t12" accept=".xlsx,.csv"></label>
<label>Rent roll as-of date <small>optional, for lease expirations</small><input type="date" name="as_of"></label>
<button type="submit">Build my workbook</button>
</form>
<footer>Your files are processed in memory and never stored. Open source under AGPLv3, v{version}.</footer>
</body></html>"""


@app.get("/", response_class=HTMLResponse)
def index() -> str:
    return PAGE.replace("{version}", __version__)


@app.get("/health")
def health() -> dict:
    return {"ok": True, "version": __version__}


async def _read(f: UploadFile | None) -> tuple[bytes, str] | None:
    if f is None or not f.filename:
        return None
    data = await f.read(MAX_BYTES + 1)
    if len(data) > MAX_BYTES:
        raise HTTPException(413, f"{f.filename} is larger than {MAX_BYTES // (1024 * 1024)} MB.")
    if not data:
        return None
    return data, f.filename


@app.post("/process")
async def process_upload(
    rent_roll: UploadFile | None = File(None),
    t12: UploadFile | None = File(None),
    as_of: str | None = Form(None),
):
    rr = await _read(rent_roll)
    tt = await _read(t12)
    try:
        report = process(rent_roll=rr, t12=tt, as_of=date.fromisoformat(as_of) if as_of else None)
    except ValueError as e:
        return HTMLResponse(f"<p style='font:16px system-ui;max-width:720px;margin:40px auto'><b>Couldn't read that file.</b> {html.escape(str(e))} <a href='/'>Try again</a></p>", status_code=422)
    return Response(
        content=to_workbook(report),
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": 'attachment; filename="underwriting.xlsx"'},
    )
