"""A one-page web app: upload a rent roll and/or T-12, review the mapping, get the workbook back.

Files are read in memory and never written to disk or a database. The server keeps no state
between requests: the browser holds the files and sends them again with each step, along with
any line items the user re-mapped.
Run: uvicorn oyu.web:app --reload
"""

from __future__ import annotations

import html
import json
import os
from datetime import date

from fastapi import FastAPI, File, Form, HTTPException, UploadFile
from fastapi.responses import HTMLResponse, JSONResponse, Response
from starlette.formparsers import MultiPartParser

from . import __version__
from .coa import CATEGORIES, DEFAULT_MAPPING, Mapping, load_mapping
from .thresholds import export_thresholds, load_thresholds
from .pipeline import Report, process, to_workbook

MAX_BYTES = int(os.environ.get("OYU_MAX_UPLOAD_MB", "15")) * 1024 * 1024
# A request carries at most a rent roll, a T-12 and a mapping file, plus small form fields.
MAX_REQUEST_BYTES = 3 * MAX_BYTES + 1024 * 1024

# Starlette writes any uploaded file over 1 MB to a temp file on disk. Raise that line above the
# largest request we accept, so an upload always stays in memory (UploadLimit below enforces the cap).
MultiPartParser.spool_max_size = MAX_REQUEST_BYTES + 1


class UploadLimit:
    """Refuse any request body over MAX_REQUEST_BYTES with a plain 413, before the form is parsed.

    Reads the body into memory as it arrives (counting bytes, so a missing or false Content-Length
    can't get around the cap), then hands it to the app. Together with the spool size above, this is
    what keeps uploads off disk: nothing larger than the cap is ever accepted, and nothing under it rolls over."""

    def __init__(self, app, max_bytes: int | None = None):
        self.app = app
        self.max_bytes = max_bytes or MAX_REQUEST_BYTES

    def _too_big(self) -> JSONResponse:
        mb = MAX_BYTES // (1024 * 1024)
        return JSONResponse({"detail": f"That upload is too large. Each file can be up to {mb} MB."}, status_code=413)

    async def __call__(self, scope, receive, send):
        if scope["type"] != "http" or scope["method"] not in ("POST", "PUT", "PATCH"):
            return await self.app(scope, receive, send)
        length = dict(scope.get("headers") or []).get(b"content-length")
        if length is not None and length.isdigit() and int(length) > self.max_bytes:
            return await self._too_big()(scope, receive, send)
        chunks, total, more = [], 0, True
        while more:
            message = await receive()
            if message["type"] == "http.disconnect":
                return
            body = message.get("body", b"")
            total += len(body)
            if total > self.max_bytes:
                return await self._too_big()(scope, receive, send)
            chunks.append(body)
            more = message.get("more_body", False)
        body, sent = b"".join(chunks), False

        async def replay():
            nonlocal sent
            if not sent:
                sent = True
                return {"type": "http.request", "body": body, "more_body": False}
            return await receive()

        return await self.app(scope, replay, send)


app = FastAPI(title="Own Your Underwriting", version=__version__)
app.add_middleware(UploadLimit)

PAGE = """<!doctype html><html lang="en"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>Own Your Underwriting</title>
<style>
body{font:16px/1.5 system-ui,sans-serif;max-width:980px;margin:40px auto;padding:0 20px;color:#111}
h1{font-size:28px;margin:0 0 6px} h2{font-size:20px;margin:28px 0 8px} p.lead{color:#555;margin:0 0 24px}
form{border:1px solid #ddd;border-radius:12px;padding:20px;display:grid;gap:14px}
label{font-weight:600;display:grid;gap:6px} input[type=file],input[type=date],select{font:inherit}
button{font:inherit;font-weight:600;background:#111;color:#fff;border:0;border-radius:8px;padding:10px 16px;cursor:pointer}
button.secondary{background:#fff;color:#111;border:1px solid #111}
small,.muted{color:#666;font-weight:400} footer{margin-top:28px;color:#777;font-size:14px}
table{border-collapse:collapse;width:100%;font-size:14px} th,td{text-align:left;padding:6px 8px;border-bottom:1px solid #eee;vertical-align:top}
th{background:#f6f6f6} td.num{text-align:right;font-variant-numeric:tabular-nums}
tr.review{background:#fef3c7} .res-ok{color:#166534;font-weight:600} .res-close{color:#1e40af;font-weight:600} .res-check{color:#92400e;font-weight:600} .sev-error{color:#b91c1c;font-weight:600} .sev-warning{color:#92400e;font-weight:600}
.actions{display:flex;gap:10px;flex-wrap:wrap;margin:14px 0} #status{margin:10px 0;color:#555} .hidden{display:none}
.kpis{display:grid;grid-template-columns:repeat(auto-fit,minmax(170px,1fr));gap:10px} .kpi{border:1px solid #eee;border-radius:10px;padding:10px}
.kpi b{display:block;font-size:18px}
</style></head><body>
{topbar}<h1>Own Your Underwriting</h1>
<p class="lead">Upload a rent roll and a T-12. Review anything the tool wasn't sure about, then download one clean workbook:
unit mix, occupancy, loss-to-lease, a T-12 mapped to a standard chart of accounts, NOI, a rent roll vs T-12 reconciliation,
and a Sources tab that traces every number to its cell.</p>
<form id="f" action="/process" method="post" enctype="multipart/form-data">
<label>Rent roll <small>.xlsx, .csv or text PDF</small><input type="file" name="rent_roll" accept=".xlsx,.csv,.pdf"></label>
<label>T-12 <small>.xlsx, .csv or text PDF, line items with month columns</small><input type="file" name="t12" accept=".xlsx,.csv,.pdf"></label>
<label>Rent roll as-of date <small>optional; if blank, the date printed on the rent roll is used</small><input type="date" name="as_of"></label>
<label>Your mapping file <small>optional .csv from a previous review, to map line items your way</small><input type="file" name="mapping" accept=".csv"></label>
<label>Your thresholds file <small>optional .csv (key,value) to change when checks warn; <a href="/api/thresholds">download ours</a> with the source for each</small><input type="file" name="thresholds" accept=".csv"></label>
{extra_form}<div class="actions"><button type="submit" id="review-btn">Review</button><button type="submit" class="secondary" formaction="/process">Skip review, download workbook</button></div>
</form>
<div id="status"></div>
<div id="out" class="hidden">
<h2>Summary</h2><div class="kpis" id="kpis"></div>
<h2>Flags</h2><p class="muted">Errors mean a number can't be trusted yet. Warnings need a human look.</p><table id="flags"></table>
<h2>Checks</h2><p class="muted">Tie-outs to the files' own totals, and the rent roll vs T-12 cross-checks.</p><table id="checks"></table>
<div id="t12-block">
<h2>T-12 line items</h2>
<p class="muted">Highlighted lines weren't mapped with confidence. Pick a category, press Recheck to see the new tie-outs, then download.</p>
<label style="font-weight:400;display:flex;gap:8px;align-items:center"><input type="checkbox" id="show-all"> Show all lines, not just the ones to review</label>
<table id="lines"></table>
</div>
<div id="units-block">
<h2>Rent roll units</h2>
<p class="muted">Highlighted units have a status we couldn't read or a flag on their row. Set the status if the file got it wrong, then press Recheck. Your choice is listed on the Flags tab.</p>
<label style="font-weight:400;display:flex;gap:8px;align-items:center"><input type="checkbox" id="show-all-units"> Show all units</label>
<table id="units"></table>
</div>
<div class="actions"><button id="recheck">Recheck</button><button id="download">Download workbook</button><button class="secondary" id="download-map">Download my mapping file</button></div>
<h2>Fill your own model</h2>
<p class="muted">Pick your underwriting template and we write these numbers into a copy of it. Only the cells in your map change; formulas, charts and every other cell stay as they are. Your template is read in memory and never stored. See <a href="https://github.com/mlevine93/own-your-underwriting/blob/main/docs/TEMPLATES.md">how to write the map</a>.</p>
<div style="display:grid;gap:10px">
<label>Your template <small>.xlsx or .xlsm</small><input type="file" id="tpl" accept=".xlsx,.xlsm"></label>
<label>Cell map <small>.csv with sheet,cell,key. Not needed if your template names its input cells oyu_&lt;key&gt;</small><input type="file" id="tplmap" accept=".csv"></label>
</div>
<div class="actions"><button id="fill">Download my filled model</button></div><div id="fill-status" class="muted"></div>
</div>
{scrub}<footer>Your files are processed in memory and never stored. Open source under AGPLv3, v{version}.</footer>
<script>
const f = document.getElementById('f'), out = document.getElementById('out'), statusEl = document.getElementById('status');
let overrides = {}, unitOverrides = {}, lastData = null, runTicket = '';
const el = (tag, text, cls) => { const e = document.createElement(tag); if (text !== undefined && text !== null) e.textContent = text; if (cls) e.className = cls; return e; };
const money = v => v === null || v === undefined ? '' : Math.round(v).toLocaleString('en-US');
function form(extra) { const d = new FormData(f); if (extra) extra(d);
  const ov = Object.keys(unitOverrides).length ? {...overrides, __units__: unitOverrides} : overrides; d.append('overrides', JSON.stringify(ov)); if (runTicket) d.append('run_ticket', runTicket); return d; }
async function call(url, extra) {
  statusEl.textContent = 'Working...';
  const r = await fetch(url, {method: 'POST', body: form(extra)});
  if (!r.ok) { const t = await r.text(); let m = t; try { m = JSON.parse(t).detail } catch (e) {} statusEl.textContent = 'Couldn\\'t read that: ' + m; throw new Error(m); }
  const t = r.headers.get('X-OYU-Run'); if (t) runTicket = t;
  const u = r.headers.get('X-OYU-Usage'), ue = document.getElementById('usage'); if (u && ue) ue.textContent = u;
  statusEl.textContent = ''; return r;
}
function render(d) {
  lastData = d; out.classList.remove('hidden');
  const k = document.getElementById('kpis'); k.replaceChildren();
  d.summary.forEach(s => { const b = el('div', null, 'kpi'); b.append(el('span', s.name, 'muted'), el('b', s.text)); k.append(b); });
  const ft = document.getElementById('flags'); ft.replaceChildren();
  const fh = el('tr'); ['Severity', 'File', 'What to check', 'Cell'].forEach(h => fh.append(el('th', h))); ft.append(fh);
  d.flags.forEach(x => { const tr = el('tr'); tr.append(el('td', x.severity, 'sev-' + x.severity), el('td', x.file), el('td', x.message), el('td', x.ref)); ft.append(tr); });
  if (!d.flags.length) { const tr = el('tr'); tr.append(el('td', 'No errors or warnings.')); ft.append(tr); }
  const ct = document.getElementById('checks'); ct.replaceChildren();
  const ch = el('tr'); ['Check', 'Result', 'Detail'].forEach(h => ch.append(el('th', h))); ct.append(ch);
  (d.checks || []).forEach(x => { const tr = el('tr'); tr.append(el('td', x.name), el('td', x.result, 'res-' + x.result.toLowerCase()), el('td', x.detail)); ct.append(tr); });
  if (!(d.checks || []).length) { const tr = el('tr'); tr.append(el('td', 'The files print no totals to tie out to.')); ct.append(tr); }
  document.getElementById('t12-block').classList.toggle('hidden', !d.lines.length);
  document.getElementById('units-block').classList.toggle('hidden', !(d.units || []).length);
  drawLines(); drawUnits();
}
const STATUSES = [['occupied', 'Occupied'], ['vacant', 'Vacant'], ['non_revenue', 'Non-revenue (model, down, staff)']];
function drawUnits() {
  const d = lastData, all = document.getElementById('show-all-units').checked, t = document.getElementById('units'); t.replaceChildren();
  const h = el('tr'); ['Unit', 'Status in file', 'Read as', 'Market', 'In-place', 'Lease end', 'Row'].forEach(x => h.append(el('th', x))); t.append(h);
  const rows = (d.units || []).filter(u => all || u.needs_review || unitOverrides[u.unit] !== undefined);
  if (!rows.length) { const tr = el('tr'); tr.append(el('td', 'Every unit read with confidence. Tick "Show all units" to change any of them.')); t.append(tr); }
  rows.forEach(u => {
    const tr = el('tr', null, u.needs_review ? 'review' : '');
    const sel = document.createElement('select');
    if (u.status === 'unknown') { const o = el('option', '-- not recognized --'); o.value = ''; sel.append(o); }
    STATUSES.forEach(([k, n]) => { const o = el('option', n); o.value = k; sel.append(o); });
    sel.value = unitOverrides[u.unit] ?? (u.status === 'unknown' ? '' : u.status);
    sel.onchange = () => { if (sel.value) unitOverrides[u.unit] = sel.value; else delete unitOverrides[u.unit]; };
    const c3 = el('td'); c3.append(sel);
    tr.append(el('td', u.unit), el('td', u.raw_status), c3, el('td', money(u.market_rent), 'num'), el('td', money(u.rent), 'num'), el('td', u.lease_end), el('td', u.row_ref)); t.append(tr);
  });
}
function drawLines() {
  const d = lastData, all = document.getElementById('show-all').checked, t = document.getElementById('lines'); t.replaceChildren();
  const h = el('tr'); ['Line item', 'Section', d.period || 'T-12', 'Category', 'Why', 'Row'].forEach(x => h.append(el('th', x))); t.append(h);
  const rows = d.lines.filter(l => all || l.needs_review || overrides[l.label] !== undefined);
  if (!rows.length) { const tr = el('tr'); tr.append(el('td', 'Every line mapped with confidence. Tick "Show all lines" to change any of them.')); t.append(tr); }
  rows.forEach(l => {
    const tr = el('tr', null, l.needs_review ? 'review' : '');
    const sel = document.createElement('select');
    const none = el('option', '-- not mapped --'); none.value = ''; sel.append(none);
    let group = null, og = null;
    d.categories.forEach(c => { if (c.group !== group) { group = c.group; og = document.createElement('optgroup'); og.label = group; sel.append(og); }
      const o = el('option', c.name); o.value = c.key; og.append(o); });
    sel.value = overrides[l.label] ?? l.category ?? '';
    sel.onchange = () => { if (sel.value) overrides[l.label] = sel.value; else delete overrides[l.label]; };
    const c4 = el('td'); c4.append(sel);
    tr.append(el('td', l.label), el('td', l.section), el('td', money(l.total), 'num'), c4, el('td', l.reason), el('td', l.row_ref)); t.append(tr);
  });
}
async function download(url, name, extra) {
  const r = await call(url, extra); const b = await r.blob(); const a = document.createElement('a');
  a.href = URL.createObjectURL(b); a.download = name; a.click(); URL.revokeObjectURL(a.href); return r;
}
f.addEventListener('submit', async e => {
  if (e.submitter && e.submitter.id !== 'review-btn') { e.preventDefault(); overrides = {}; unitOverrides = {}; await download('/process', 'underwriting.xlsx'); return; }
  e.preventDefault(); overrides = {}; unitOverrides = {}; render(await (await call('/api/review')).json());
});
document.getElementById('show-all').onchange = drawLines;
document.getElementById('show-all-units').onchange = drawUnits;
document.getElementById('recheck').onclick = async () => render(await (await call('/api/review')).json());
document.getElementById('download').onclick = () => download('/process', 'underwriting.xlsx');
document.getElementById('fill').onclick = async () => {
  const t = document.getElementById('tpl').files[0], m = document.getElementById('tplmap').files[0], fs = document.getElementById('fill-status');
  if (!t) { fs.textContent = 'Pick your template first.'; return; }
  const name = t.name.replace(/(\\.xls[xm])$/i, ' (filled)$1');
  const r = await download('/api/fill', name, d => { d.append('template', t); if (m) d.append('fill_map', m); });
  const info = JSON.parse(r.headers.get('X-OYU-Fill') || '{}');
  fs.textContent = `Wrote ${info.written || 0} cell(s).` + (info.skipped && info.skipped.length ? ' Skipped: ' + info.skipped.join('; ') : '');
};
const scrubBtn = document.getElementById('scrub');
if (scrubBtn) scrubBtn.onclick = async () => {
  const file = document.getElementById('scrub-file').files[0], st = document.getElementById('scrub-status');
  if (!file) { st.textContent = 'Pick a file first.'; return; }
  const d = new FormData(); d.append('file', file); const extra = document.getElementById('scrub-names').value; if (extra) d.append('names', extra);
  st.textContent = 'Working...';
  const r = await fetch('/api/scrub', {method: 'POST', body: d});
  if (!r.ok) { const t = await r.text(); let m = t; try { m = JSON.parse(t).detail } catch (e) {} st.textContent = m; return; }
  const notes = JSON.parse(r.headers.get('X-OYU-Scrub') || '{}');
  const a = document.createElement('a'); a.href = URL.createObjectURL(await r.blob()); a.download = file.name.replace(/(\.[a-z]+)$/i, ' (scrubbed)$1'); a.click();
  st.replaceChildren(); (notes.notes || []).forEach(n => st.append(el('div', n))); if (notes.kept && notes.kept.length) st.append(el('div', 'Left as they were (look before you share): ' + notes.kept.join(', ')));
  st.append(el('div', 'Open the scrubbed file and look it over before you send it: no tool catches every name.'));
};
document.getElementById('download-map').onclick = () => download('/api/mapping', 'oyu-mapping.csv');
</script>
</body></html>"""


SCRUB_SECTION = """<div class="card" style="margin-top:24px"><h2>Scrub a file before you share it</h2>
<p class="muted">Takes out tenant names, emails, phone numbers, IDs, notes and the property name. Every number stays exactly as it was,
and the tool checks that by reading the file before and after. Runs on this computer only.</p>
<div style="display:grid;gap:10px">
<label>Rent roll or T-12 <small>.xlsx or .csv</small><input type="file" id="scrub-file" accept=".xlsx,.xlsm,.csv"></label>
<label>Other text to take out <small>optional: property name, address, owner, separated by commas</small><input type="text" id="scrub-names"></label>
</div>
<div class="actions"><button id="scrub" type="button">Download scrubbed copy</button></div><div id="scrub-status" class="muted"></div></div>
"""


def render_page(topbar: str = "", extra_form: str = "", scrub: bool = True) -> str:
    """The tool page. The hosted app adds a top bar (account, usage) and extra form fields, and leaves out the scrub
    tool: the point of scrubbing is that the real file never leaves the user's computer."""
    return (PAGE.replace("{version}", __version__).replace("{topbar}", topbar).replace("{extra_form}", extra_form)
            .replace("{scrub}", SCRUB_SECTION if scrub else ""))


@app.get("/", response_class=HTMLResponse)
def index() -> str:
    return render_page()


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


def build_mapping(mf: tuple[bytes, str] | None, overrides: str | None, saved_lines: dict[str, str] | None = None) -> Mapping:
    """Mapping in use: uploaded file (or built-in rules), then saved team lines, then on-screen overrides.
    Raises ValueError / JSONDecodeError for anything it can't read."""
    m = load_mapping(mf[0], mf[1]) if mf else DEFAULT_MAPPING
    if saved_lines:
        m = m.with_lines(saved_lines)
    if overrides:
        ov = json.loads(overrides)
        if not isinstance(ov, dict):
            raise ValueError("overrides must be an object of line item -> category")
        m = m.with_lines({str(k): str(v) for k, v in ov.items()})
    return m


UNITS_KEY = "__units__"  # inside the overrides JSON: rent roll statuses set on the review screen, unit -> status


def split_overrides(overrides: str | None) -> tuple[str | None, dict[str, str] | None]:
    """(T-12 line overrides as JSON, unit statuses). Unit statuses ride in the same form field so every endpoint gets them."""
    if not overrides:
        return overrides, None
    ov = json.loads(overrides)
    if not isinstance(ov, dict) or UNITS_KEY not in ov:
        return overrides, None
    units = ov.pop(UNITS_KEY)
    if not isinstance(units, dict):
        raise ValueError("unit statuses must be an object of unit -> status")
    return json.dumps(ov), {str(k): str(v) for k, v in units.items()}


def run(rr, tt, mf, as_of, overrides, saved_lines: dict[str, str] | None = None, thf: tuple[bytes, str] | None = None) -> tuple[Report, Mapping]:
    """Build the mapping and run the pipeline on uploads already read into memory. thf = an optional thresholds CSV."""
    try:
        overrides, unit_status = split_overrides(overrides)
        m = build_mapping(mf, overrides, saved_lines)
        th = load_thresholds(thf[0]) if thf else None
        report = process(rent_roll=rr, t12=tt, as_of=date.fromisoformat(as_of) if as_of else None, mapping=m, unit_status=unit_status, thresholds=th)
    except (ValueError, json.JSONDecodeError) as e:
        raise HTTPException(422, str(e)) from e
    return report, m


async def _inputs(rent_roll, t12, as_of, mapping, overrides, thresholds=None) -> tuple[Report, Mapping]:
    """Read the uploads, build the mapping (file + on-screen overrides) and run the pipeline."""
    rr = await _read(rent_roll)
    tt = await _read(t12)
    mf = await _read(mapping)
    return run(rr, tt, mf, as_of, overrides, thf=await _read(thresholds))


@app.post("/process")
async def process_upload(
    rent_roll: UploadFile | None = File(None),
    t12: UploadFile | None = File(None),
    as_of: str | None = Form(None),
    mapping: UploadFile | None = File(None),
    overrides: str | None = Form(None),
    thresholds: UploadFile | None = File(None),
):
    try:
        report, _ = await _inputs(rent_roll, t12, as_of, mapping, overrides, thresholds)
    except HTTPException as e:
        if e.status_code != 422:
            raise
        return HTMLResponse(f"<p style='font:16px system-ui;max-width:720px;margin:40px auto'><b>Couldn't read that file.</b> {html.escape(str(e.detail))} <a href='/'>Try again</a></p>", status_code=422)
    return Response(
        content=to_workbook(report),
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": 'attachment; filename="underwriting.xlsx"'},
    )


@app.post("/api/scrub")
async def scrub_upload(file: UploadFile = File(...), names: str | None = Form(None)) -> Response:
    """One file in, its scrubbed copy out (in memory, never stored). Notes ride in the X-OYU-Scrub header."""
    from .scrub import scrub_file, scrubbed_name

    got = await _read(file)
    if not got:
        raise HTTPException(422, "Pick a rent roll or T-12 to scrub.")
    data, name = got
    try:
        res = scrub_file(data, name, [n.strip() for n in (names or "").split(",") if n.strip()])
    except ValueError as e:
        raise HTTPException(422, str(e)) from e
    media = "text/csv" if name.lower().endswith(".csv") else "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    info = {"notes": res.notes, "numbers_ok": res.numbers_ok, "kept": res.kept_text_columns[:20]}
    safe = scrubbed_name(os.path.basename(name)).replace('"', "")
    return Response(res.data, media_type=media, headers={
        "Content-Disposition": f'attachment; filename="{safe}"',
        "X-OYU-Scrub": json.dumps(info, ensure_ascii=True)})


@app.post("/api/fill")
async def fill_upload(
    rent_roll: UploadFile | None = File(None),
    t12: UploadFile | None = File(None),
    as_of: str | None = Form(None),
    mapping: UploadFile | None = File(None),
    overrides: str | None = Form(None),
    thresholds: UploadFile | None = File(None),
    template: UploadFile | None = File(None),
    fill_map: UploadFile | None = File(None),
):
    """The user's own template with our numbers in the mapped cells. Everything stays in memory."""
    report, _ = await _inputs(rent_roll, t12, as_of, mapping, overrides, thresholds)
    return await fill_response(report, template, fill_map)


async def fill_response(report: Report, template: UploadFile | None, fill_map: UploadFile | None, headers: dict | None = None) -> Response:
    """Shared by the self-hosted and hosted apps."""
    from .fill import fill_template, link_values, load_fill_map

    tpl = await _read(template)
    if not tpl:
        raise HTTPException(422, "Pick your template (.xlsx or .xlsm).")
    if not tpl[1].lower().endswith((".xlsx", ".xlsm")):
        raise HTTPException(422, "The template has to be .xlsx or .xlsm (save an old .xls as .xlsx first).")
    fm = await _read(fill_map)
    try:
        res = fill_template(tpl[0], link_values(report), load_fill_map(fm[0], fm[1]) if fm else None)
    except ValueError as e:
        raise HTTPException(422, str(e)) from e
    macro = tpl[1].lower().endswith(".xlsm")
    info = {"written": len(res.written), "skipped": [f"{s}!{c} ({k}): {why}" for s, c, k, why in res.skipped]}
    return Response(
        content=res.data,
        media_type="application/vnd.ms-excel.sheet.macroEnabled.12" if macro else "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f'attachment; filename="filled-model.{"xlsm" if macro else "xlsx"}"', "X-OYU-Fill": json.dumps(info), **(headers or {})},
    )


def review_payload(report: Report) -> dict:
    """What the review screen needs: summary, flags, T-12 lines and the category list."""
    P = report.t12.period if report.t12 else "T-12"
    A = report.t12.annual if report.t12 else "T-12"
    wanted = ("Total units", "Physical occupancy", "Leased %", "Exposure %", "Market rent, all units (monthly)", "Subsidized / affordable units", "In-place rent, subsidized units (monthly)", "Concessions, occupied units (monthly)", f"Total income ({P})", f"Total operating expenses ({P})", f"NOI ({P})",
              f"NOI ({A})", "NOI (T-3 annualized)")
    summary = []
    for _, m in report.metrics:
        if m.name in wanted and m.value is not None:
            pct = "occupancy" in m.name.lower() or "%" in m.name
            summary.append({"name": m.name, "value": m.value, "text": f"{m.value:.1%}" if pct else f"{m.value:,.0f}"})
    if report.rent_roll and report.rent_roll.as_of:
        summary.insert(0, {"name": "Rent roll as of", "value": None, "text": report.rent_roll.as_of.isoformat()})
    summary.append({"name": "Flags", "value": None, "text": f"{len(report.errors)} errors, {sum(f.severity == 'warning' for f in report.flags)} warnings"})
    flagged = {f.ref for f in report.flags if f.severity in ("error", "warning") and f.ref}
    lines = []
    if report.t12:
        for it in report.t12.items:
            lines.append({
                "label": it.label, "section": it.section or "", "category": it.category, "reason": it.reason,
                "total": it.total, "row_ref": it.row_ref,
                "needs_review": it.category is None or it.category.startswith("unmapped") or it.row_ref in flagged or (bool(it.total_ref) and it.total_ref in flagged),
            })
    units = []
    if report.rent_roll:
        for u in report.rent_roll.units:
            units.append({
                "unit": u.unit, "status": u.status, "raw_status": u.raw_status, "market_rent": u.market_rent, "rent": u.rent,
                "lease_end": u.lease_end.isoformat() if u.lease_end else ("MTM" if u.month_to_month else ""), "row_ref": u.row_ref,
                "needs_review": u.status == "unknown" or u.row_ref in flagged or any(r in flagged for r in u.refs.values() if r),
            })
    return {
        "summary": summary,
        "units": units,
        "flags": [{"severity": f.severity, "file": "Rent roll" if f.source == "rent_roll" else "T-12", "message": _for_web(f.message), "ref": f.ref}
                  for f in report.flags if f.severity != "info"],
        # The good news too: a user starts trusting the tool when they see it tie out.
        "checks": [{"name": ("Rent roll: " if f.source == "rent_roll" else "T-12: ") + f.message.split(" ties to ")[0], "result": "OK",
                    "detail": f"Ties to {f.message.split(' ties to ', 1)[1].rstrip('.')}" + (f" ({f.ref})" if f.ref else "")}
                   for f in report.flags if f.severity == "info" and " ties to " in f.message]
                  + [{"name": c.name, "result": c.result.upper(), "detail": _check_detail(c)} for c in report.checks],
        "lines": lines,
        "period": P,
        "categories": [{"key": k, "name": n, "group": g} for k, n, g in CATEGORIES],
    }


def _for_web(message: str) -> str:
    """Flag text written for the command line, reworded for the web page."""
    return message.replace("in a mapping file (oyu --export-mapping)", "with \"Download my mapping file\" to reuse your choices")


def _check_detail(c) -> str:
    if c.difference is None:
        return c.basis
    fmt = (lambda v: f"{v:.1%}") if c.is_pct else (lambda v: f"{v:,.0f}")
    diff = f"{c.difference * 100:+.1f} pts" if c.is_pct else f"{c.difference:+.1%}"
    return f"Rent roll {fmt(c.rent_roll)}, T-12 {fmt(c.t12)}: {diff} (OK if {c.tolerance})"


@app.post("/api/review")
async def review(
    rent_roll: UploadFile | None = File(None),
    t12: UploadFile | None = File(None),
    as_of: str | None = Form(None),
    mapping: UploadFile | None = File(None),
    overrides: str | None = Form(None),
    thresholds: UploadFile | None = File(None),
):
    report, _ = await _inputs(rent_roll, t12, as_of, mapping, overrides, thresholds)
    return JSONResponse(review_payload(report))


@app.get("/api/thresholds")
def thresholds_file() -> Response:
    """Every warning threshold with its default and its source (or why it's ours), as a CSV to edit and upload back."""
    return Response(content=export_thresholds(), media_type="text/csv", headers={"Content-Disposition": 'attachment; filename="oyu-thresholds.csv"'})


@app.post("/api/mapping")
async def mapping_file(
    mapping: UploadFile | None = File(None),
    overrides: str | None = Form(None),
    rent_roll: UploadFile | None = File(None),
    t12: UploadFile | None = File(None),
    as_of: str | None = Form(None),
):
    """The mapping in use (uploaded file or built-in rules) plus on-screen overrides, as a CSV."""
    mf = await _read(mapping)
    try:
        m = build_mapping(mf, split_overrides(overrides)[0])
    except (ValueError, json.JSONDecodeError) as e:
        raise HTTPException(422, str(e)) from e
    return Response(content=m.to_csv(), media_type="text/csv", headers={"Content-Disposition": 'attachment; filename="oyu-mapping.csv"'})
