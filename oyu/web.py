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
import re
from contextvars import ContextVar
from datetime import date

from fastapi import FastAPI, File, Form, HTTPException, Query, Request, UploadFile
from fastapi.responses import HTMLResponse, JSONResponse, RedirectResponse, Response
from starlette.concurrency import run_in_threadpool
from starlette.formparsers import MultiPartParser

from . import __version__
from .coa import Mapping
from .offer_page import OFFER_BUTTON, OFFER_BUTTON_2, OFFER_CSS, OFFER_JS, OFFER_LEAD, OFFER_SAVE, OFFER_SAVE_JS, OFFER_SECTION
from .theme import APP_CSS
from .thresholds import export_thresholds, load_thresholds
from .pipeline import Report, process, to_workbook
from .review import UNITS_KEY, _check_detail, _for_web, build_mapping, review_payload, split_labels, split_overrides, workbook_name  # noqa: F401  (re-exported)

MAX_BYTES = int(os.environ.get("OYU_MAX_UPLOAD_MB", "15")) * 1024 * 1024
# A request carries at most a rent roll, a T-12 and a mapping file, plus small form fields.
MAX_REQUEST_BYTES = 3 * MAX_BYTES + 1024 * 1024
# A portfolio request (/api/portfolio...) carries up to this many rent roll and T-12 files together.
MAX_PORTFOLIO_FILES = 12
MAX_PORTFOLIO_BYTES = MAX_PORTFOLIO_FILES * MAX_BYTES + 1024 * 1024

# Starlette writes any uploaded file over 1 MB to a temp file on disk. Raise that line above the
# largest request we accept, so an upload always stays in memory (UploadLimit below enforces the cap).
MultiPartParser.spool_max_size = max(MAX_REQUEST_BYTES, MAX_PORTFOLIO_BYTES) + 1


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
        cap = MAX_PORTFOLIO_BYTES if scope.get("path", "").startswith(("/api/portfolio", "/api/deals/from-portfolio")) and self.max_bytes == MAX_REQUEST_BYTES else self.max_bytes
        length = dict(scope.get("headers") or []).get(b"content-length")
        if length is not None and length.isdigit() and int(length) > cap:
            return await self._too_big()(scope, receive, send)
        chunks, total, more = [], 0, True
        while more:
            message = await receive()
            if message["type"] == "http.disconnect":
                return
            body = message.get("body", b"")
            total += len(body)
            if total > cap:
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


# ---------------------------------------------------------------- team sign-in (self-host, only with a team.json)
#
# No team (the default, and always on the hosted app's own routes): nothing here runs. With a team in the workspace
# folder (oyu-team init), every page and API asks for a signed-in member first, except the sign-in page itself and
# /health. Sign-in is a one-time link the team's owner makes (oyu/team.py); the browser then holds a session cookie.

TEAM_COOKIE = "oyu_session"
OPEN_PATHS = {"/signin", "/api/team/signin", "/api/team/local-signin", "/health",
              "/auth/google/start", "/auth/google/callback", "/auth/microsoft/start", "/auth/microsoft/callback"}


def _team():
    """The workspace's Team when it has one, else None."""
    from .deals import workspace_from_env
    from .team import Team

    root = workspace_from_env()
    if root is None:
        return None
    t = Team(root)
    return t if t.exists() else None


@app.middleware("http")
async def team_gate(request: Request, call_next):
    _on_this_computer.set(_local(request))
    team = _team()
    request.state.member = None
    if team is None:
        if _is_deals_path(request.url.path) and not _local(request):
            # Saved deals with no team have no sign-in, so they're for this computer only. Sharing them over a network
            # without a team would let anyone who can reach the server read and delete them.
            return JSONResponse({"detail": "Saved deals on a shared server need a team, so everyone signs in. "
                                 "Run oyu-team init on the server (docs/TEAMS.md)."}, 403)
        return await call_next(request)
    if request.url.path in OPEN_PATHS:
        return await call_next(request)
    try:
        member = await run_in_threadpool(team.session, request.cookies.get(TEAM_COOKIE))
    except ValueError:  # team.json can't be read: say so, don't let anyone in
        return JSONResponse({"detail": "The team file in the workspace folder can't be read. Nothing was changed."}, 500)
    if member is None:
        if request.method == "GET" and not request.url.path.startswith("/api/"):
            return RedirectResponse("/signin", 303)
        return JSONResponse({"detail": "Sign in first: open the sign-in link your team's owner sent you."}, 401)
    request.state.member = member
    return await call_next(request)


LOCAL_HOSTS = {"127.0.0.1", "::1", "localhost", "testclient"}  # testclient = FastAPI's test client


def _local(request: Request) -> bool:
    return bool(request.client) and request.client.host in LOCAL_HOSTS


def _is_deals_path(path: str) -> bool:
    return path == "/deals" or path.startswith(("/api/deals", "/api/workspace"))


def _me(request: Request) -> dict | None:
    return getattr(request.state, "member", None)


def _allow(request: Request, action: str) -> dict | None:
    """The signed-in member (None with no team), if their role may do this; else a plain 403."""
    from .team import NotAllowed, require

    me = _me(request)
    try:
        require(me, action)
    except NotAllowed as e:
        raise HTTPException(403, str(e)) from e
    return me

PAGE = """<!doctype html><html lang="en"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>Own Your Underwriting</title>
{style}{offer_css}</head><body><main class="app">
{topbar}<h1 class="brand"><span class="mark-icon" aria-hidden="true"></span>Own Your Underwriting</h1>
<p class="lead">Upload a rent roll and a T-12. Review anything the tool wasn't sure about, then download one clean workbook:
unit mix, occupancy, loss-to-lease, a T-12 mapped to a standard chart of accounts, NOI, a rent roll vs T-12 reconciliation,
and a Sources tab that traces every number to its cell.{offer_lead}</p>
{portfolio_link}<form id="f" action="/process" method="post" enctype="multipart/form-data">
<h3 class="group">{step1}The rent roll and T-12 <small>either one works on its own</small></h3>
<label>Rent roll <small>.xlsx, .csv or {pdf_kind}</small><input type="file" name="rent_roll" accept=".xlsx,.csv,.pdf"></label>
<label>T-12 <small>.xlsx, .csv or {pdf_kind}, line items with month columns</small><input type="file" name="t12" accept=".xlsx,.csv,.pdf"></label>
{om_field}{market_field}{labels_field}<details class="more"><summary>Options: as-of date, your mapping file, your thresholds</summary><div class="stack">
<label>Rent roll as-of date <small>optional; if blank, the date printed on the rent roll is used</small><input type="date" name="as_of"></label>
<label>Your mapping file <small>optional .csv from a previous review, to map line items your way</small><input type="file" name="mapping" accept=".csv"></label>
<label>Your thresholds file <small>optional .csv (key,value) to change when checks warn; <a href="/api/thresholds">download ours</a> with the source for each</small><input type="file" name="thresholds" accept=".csv"></label>
</div></details>
{extra_form}<div class="actions">{offer_btn}<button type="submit" id="review-btn"{review_cls}>Review</button><button type="submit" class="secondary" formaction="/process">Skip review, download workbook</button></div>
</form>
<div id="status"></div>
<div id="out" class="hidden">
<p id="error-banner" class="error-banner hidden" role="alert"></p>
<h2 id="summary-title">Summary</h2><div class="kpis" id="kpis"></div>
<div id="analytics-block" class="hidden"><h2>Rent roll analytics</h2><p class="muted">Leasing, rollover, concessions and balances owed, from the Rent Roll Analytics tab in the workbook (by floorplan and month there). Hover a figure to see how it's worked out. Anything your files don't show is left out.</p><div class="kpis" id="analytics"></div></div>
<h2>Flags</h2><p class="muted">Errors mean a number can't be trusted yet. Warnings need a human look.</p><div class="table-scroll"><table id="flags"></table></div>
<h2>Checks</h2><p class="muted">Tie-outs to the files' own totals, and the rent roll vs T-12 cross-checks.</p><div class="table-scroll"><table id="checks"></table></div>
{labels_block}<div id="t12-block">
<h2>T-12 line items</h2>
<p class="muted">Highlighted lines weren't mapped with confidence. Pick a category, press Recheck to see the new tie-outs, then download.</p>
<label class="check"><input type="checkbox" id="show-all"> Show all lines, not just the ones to review</label>
<div class="table-scroll"><table id="lines"></table></div>
</div>
<div id="units-block">
<h2>Rent roll units</h2>
<p class="muted">Highlighted units have a status we couldn't read or a flag on their row. Set the status if the file got it wrong, then press Recheck. Your choice is listed on the Flags tab.</p>
<label class="check"><input type="checkbox" id="show-all-units"> Show all units</label>
<div class="table-scroll"><table id="units"></table></div>
</div>
<div class="actions"><button class="secondary" id="recheck">Recheck</button>{offer_btn2}<button id="download"{review_cls}>Download workbook</button><button class="secondary" id="download-map">Download my mapping file</button>{save_deal}</div>{save_deal_status}
<div class="next"><b>What to do next</b><ol>
<li>Download the workbook and open it in Excel. Start on the Flags tab: it lists everything above, each with its cell.</li>
<li>Type your price, loan, rate and amortization in the yellow cells on Quick Underwrite, and your growth, exit cap and hold on Pro Forma. Blank inputs stay blank: nothing is assumed for you.{om_tip}</li>
<li>Save it in Excel.{next_after}</li>
</ol></div>
<h2>Fill your own model</h2>
<p class="muted">Pick your underwriting template and we write these numbers into a copy of it: single inputs, the whole rent roll one unit per row, and the T-12 line by line or month by month. Only the cells in your map change; formulas, charts and every other cell stay as they are. Your template is read in memory and never stored. </p>
<details class="more"><summary>How the map works</summary><p class="muted">Map once, reuse on every deal. A map is a .csv with
<code>sheet,cell,key,rows</code>, one line per cell or block: <code>Inputs,D6,units</code> for one cell, <code>Rent Roll,A4,rr.unit,400</code>
for a column of the rent roll (one unit per row, 400 rows set aside), <code>Historicals,B9,t12m.payroll</code> for payroll month by month across 12 cells.
Single keys are the first column of the Model Link tab. Rows past this deal's last unit are emptied, so an old deal never lingers; a deal bigger
than the rows you set aside is refused, never cut short. Easiest: pick your template and press "Draft a map from my template". Or keep the map
inside the template on a sheet called <code>OYU Map</code>, or name single input cells <code>oyu_</code> plus the key.</p></details>
<div class="stack">
<label>Your template <small>.xlsx or .xlsm</small><input type="file" id="tpl" accept=".xlsx,.xlsm"></label>
<label>Map <small>a saved map, a .csv, or none if the template carries an OYU Map sheet</small>
<select id="tplsaved"><option value="">None picked</option></select></label>
<label>Or a map file <small>.csv</small><input type="file" id="tplmap" accept=".csv"></label>
</div>
<div class="actions"><button class="secondary" id="suggest">Draft a map from my template</button></div>
<div id="draft" class="hidden">
<p class="muted">Drafted from your template's labels. Untick anything that's wrong and fix a cell or a row count in place. Rows marked CHECK are a judgment call: look at those first.</p>
<div class="table-scroll"><table id="draft-table"></table></div>
<div class="actions"><input type="text" id="mapname" placeholder="Name this map (e.g. Our model v3)" style="max-width:18rem"><button class="secondary" id="savemap">Save this map on this computer</button><button class="secondary" id="dlmap">Download map (.csv)</button></div>
<div id="map-status" class="muted"></div>
</div>
<div class="actions"><button id="fill">Download my filled model</button></div><div id="fill-status" class="muted"></div>
</div>
{offer}{report}{scrub}<footer>Your files are processed in memory and never stored.{deals_note} Open source under AGPLv3, v{version}.</footer></main>
<script>
const f = document.getElementById('f'), out = document.getElementById('out'), statusEl = document.getElementById('status');
let overrides = {}, unitOverrides = {}, lastData = null, runTicket = '';
const el = (tag, text, cls) => { const e = document.createElement(tag); if (text !== undefined && text !== null) e.textContent = text; if (cls) e.className = cls; return e; };
const money = v => v === null || v === undefined ? '' : Math.round(v).toLocaleString('en-US');
// Words Claude sorted for these files (null = not asked yet). The browser keeps them, so a deal is asked about once.
let words = null;
const labelsOn = () => { const b = document.getElementById('labels-on'); return !!b && b.checked; };
function form(extra, ask) { const d = new FormData(f); if (extra) extra(d);
  const ov = Object.keys(unitOverrides).length ? {...overrides, __units__: unitOverrides} : {...overrides};
  if (labelsOn()) ov.__labels__ = {answers: words || [], ...(ask ? {ask: true, key: document.getElementById('labels-key').value} : {})};
  d.append('overrides', JSON.stringify(ov)); if (runTicket) d.append('run_ticket', runTicket); return d; }
function hasPdf() { return [...f.querySelectorAll('input[type=file]')].some(i => i.files[0] && /\\.pdf$/i.test(i.files[0].name)); }
// Only a review asks Claude. Anything else first makes sure the words are sorted, then reuses them.
async function sortWords(note) {
  if (!labelsOn() || words) return;
  note.textContent = 'Claude is sorting the words...';
  const r = await fetch('/api/review', {method: 'POST', body: form(null, true)});
  if (!r.ok) { const t = await r.text(); let m = t; try { m = JSON.parse(t).detail } catch (e) {} note.textContent = 'Couldn\\'t read that: ' + m; throw new Error(m); }
  keepWords(await r.json());
}
function keepWords(d) { if (d.labels) words = d.labels.answers; }
async function call(url, extra) {
  const review = url === '/api/review'; if (!review) await sortWords(statusEl);
  const mkt = url !== '/api/review' && f.elements.market_consent && f.elements.market_consent.checked && (f.elements.market_address.value.trim() || f.elements.market_county.value.trim());
  const t0 = Date.now(), slow = (review && labelsOn() ? ' Claude is sorting the words.' : '') + (hasPdf() ? '{pdf_wait}' : '') + (mkt ? ' Fetching public market data (Census, BLS, HUD, FRED) can take up to a minute.' : '');
  const tick = () => { const s = Math.round((Date.now() - t0) / 1000); statusEl.textContent = 'Reading your files' + (s >= 2 ? ` (${s}s)` : '') + '...' + slow; };
  tick(); const timer = setInterval(tick, 1000);
  let r; try { r = await fetch(url, {method: 'POST', body: form(extra, review)}); } finally { clearInterval(timer); }
  if (!r.ok) { const t = await r.text(); let m = t; try { m = JSON.parse(t).detail } catch (e) {} statusEl.textContent = 'Couldn\\'t read that: ' + m; throw new Error(m); }
  const t = r.headers.get('X-OYU-Run'); if (t) runTicket = t;
  const u = r.headers.get('X-OYU-Usage'), ue = document.getElementById('usage'); if (u && ue) ue.textContent = u;
  statusEl.textContent = ''; return r;
}
// The review on screen always belongs to the files in the form: a new file or a failed review clears it.
function clearResults() { lastData = null; words = null; out.classList.add('hidden'); }
f.addEventListener('change', e => { if (e.target.type === 'file') clearResults(); });
function render(d, scroll) {
  lastData = d; keepWords(d); drawWords(); out.classList.remove('hidden');
  document.getElementById('summary-title').textContent = d.property ? 'Summary: ' + d.property : 'Summary';
  const errs = d.flags.filter(x => x.severity === 'error').length, eb = document.getElementById('error-banner');
  eb.textContent = errs ? `${errs} error(s): something in these files doesn't tie out (see Flags). The workbook still downloads, with every error on its Flags tab and a red note on each summary tab. Check them before you rely on any number.` : '';
  eb.classList.toggle('hidden', !errs);
  const k = document.getElementById('kpis'); k.replaceChildren();
  d.summary.forEach(s => { const b = el('div', null, 'kpi'); b.append(el('span', s.name, 'muted'), el('b', s.text)); k.append(b); });
  const an = document.getElementById('analytics'); an.replaceChildren();
  (d.analytics || []).forEach(s => { const b = el('div', null, 'kpi'); b.title = s.name + ': ' + s.how; b.append(el('span', s.short, 'muted'), el('b', s.text)); an.append(b); });
  document.getElementById('analytics-block').classList.toggle('hidden', !(d.analytics || []).length);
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
  if (scroll) document.getElementById('summary-title').scrollIntoView({behavior: 'smooth', block: 'start'});
}
function drawWords() {
  const box = document.getElementById('words-block'); if (!box) return;
  const L = lastData.labels, t = document.getElementById('words'); t.replaceChildren(); box.classList.toggle('hidden', !L || !L.ask.length); if (!L) return;
  const h = el('tr'); ['Word in your file', 'What it is', 'Our rules say', "Claude's guess", 'You say', 'Cell'].forEach(x => h.append(el('th', x))); t.append(h);
  L.ask.forEach(w => {
    const tr = el('tr', null, 'review'), sel = document.createElement('select'), none = el('option', '-- pick one --'); none.value = ''; sel.append(none);
    L.choices[w.kind].forEach(([k, n]) => { const o = el('option', n); o.value = k; sel.append(o); });
    sel.onchange = () => { Object.assign(words[w.i], sel.value ? {answer: sel.value, by: 'you', ask: false} : {answer: words[w.i].rule, by: 'rules', ask: true}); };
    const c = el('td'); c.append(sel);
    tr.append(el('td', w.label), el('td', w.what + (w.section ? ' (' + w.section + ')' : '')), el('td', w.rules), el('td', w.guess), c, el('td', w.ref)); t.append(tr);
  });
}
const GROUPS = {income: 'Income', expense: 'Operating expenses', one_time: 'One-time (left out of NOI)', below_line: 'Below NOI'};
const STATUSES = [['occupied', 'Occupied'], ['vacant', 'Vacant'], ['non_revenue', 'Non-revenue (model, down, staff)']];
function drawUnits() {
  const d = lastData, all = document.getElementById('show-all-units').checked, t = document.getElementById('units'); t.replaceChildren();
  const h = el('tr'); ['Unit', 'Status in file', 'Read as', 'Market', 'In-place', 'Lease end', 'Row'].forEach(x => h.append(el('th', x))); t.append(h);
  const rows = (d.units || []).filter(u => all || u.needs_review || unitOverrides[u.unit] !== undefined);
  if (!rows.length) { const tr = el('tr'); const td = el('td', 'Every unit read with confidence. Tick "Show all units" to change any of them.'); td.colSpan = 7; tr.append(td); t.append(tr); }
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
  const h = el('tr'); ['Line item', 'Section', d.period || 'T-12', 'Category', 'Mapped by', 'Row'].forEach(x => h.append(el('th', x))); t.append(h);
  const rows = d.lines.filter(l => all || l.needs_review || overrides[l.label] !== undefined);
  if (!rows.length) { const tr = el('tr'); const td = el('td', 'Every line mapped with confidence. Tick "Show all lines" to change any of them.'); td.colSpan = 6; tr.append(td); t.append(tr); }
  rows.forEach(l => {
    const tr = el('tr', null, l.needs_review ? 'review' : '');
    const sel = document.createElement('select');
    const none = el('option', '-- not mapped --'); none.value = ''; sel.append(none);
    let group = null, og = null;
    d.categories.forEach(c => { if (c.group !== group) { group = c.group; og = document.createElement('optgroup'); og.label = GROUPS[group] || group; sel.append(og); }
      const o = el('option', c.name); o.value = c.key; og.append(o); });
    sel.value = overrides[l.label] ?? l.category ?? '';
    sel.onchange = () => { if (sel.value) overrides[l.label] = sel.value; else delete overrides[l.label]; };
    const c4 = el('td'); c4.append(sel);
    const why = el('td', l.reason); if (l.flag) why.append(el('span', 'Flagged: ' + l.flag, 'flag-why'));
    tr.append(el('td', l.label), el('td', l.section), el('td', money(l.total), 'num'), c4, why, el('td', l.row_ref)); t.append(tr);
  });
}
async function download(url, name, extra) {
  const r = await call(url, extra); const b = await r.blob(); const a = document.createElement('a');
  const cd = /filename="([^"]+)"/.exec(r.headers.get('Content-Disposition') || '');
  a.href = URL.createObjectURL(b); a.download = name === 'underwriting.xlsx' && cd ? cd[1] : name; a.click(); URL.revokeObjectURL(a.href); return r;
}
f.addEventListener('submit', async e => {
  if (e.submitter && e.submitter.id !== 'review-btn') { e.preventDefault(); overrides = {}; unitOverrides = {}; await download('/process', 'underwriting.xlsx'); return; }
  e.preventDefault(); overrides = {}; unitOverrides = {};
  try { render(await (await call('/api/review')).json(), true); } catch (err) { clearResults(); }
});
document.getElementById('show-all').onchange = drawLines;
document.getElementById('show-all-units').onchange = drawUnits;
document.getElementById('recheck').onclick = async () => { try { render(await (await call('/api/review')).json()); } catch (err) { clearResults(); } };
document.getElementById('download').onclick = () => download('/process', 'underwriting.xlsx');
// Fill your own model. Maps are cell addresses, not deal data; "save on this computer" keeps them in this browser only.
const MAPS_KEY = 'oyu-fill-maps';
const esc = v => String(v == null ? '' : v).replace(/[&<>"']/g, c => ({'&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;'}[c]));
const savedMaps = () => { try { return JSON.parse(localStorage.getItem(MAPS_KEY) || '{}'); } catch (e) { return {}; } };
const tplSaved = document.getElementById('tplsaved');
function drawSaved(pick) {
  const m = savedMaps(); tplSaved.innerHTML = '<option value="">None picked</option>' + Object.keys(m).sort().map(n => `<option>${esc(n)}</option>`).join('');
  if (pick) tplSaved.value = pick;
}
drawSaved();
let draft = null;
const csvCell = v => /[",\\n]/.test(String(v)) ? '"' + String(v).replace(/"/g, '""') + '"' : String(v);
function draftCsv() {
  const rows = [['sheet', 'cell', 'key', 'rows']];
  document.querySelectorAll('#draft-table tbody tr').forEach((tr, i) => {
    if (!tr.querySelector('.use').checked) return;
    const d = draft[i]; rows.push([d.sheet, tr.querySelector('.cell').value.trim().toUpperCase(), d.key, d.rows ? tr.querySelector('.rows').value.trim() : '']);
  });
  return rows.length > 1 ? rows.map(r => r.map(csvCell).join(',')).join('\\n') + '\\n' : '';
}
document.getElementById('suggest').onclick = async () => {
  const t = document.getElementById('tpl').files[0], st = document.getElementById('fill-status');
  if (!t) { st.textContent = 'Pick your template first.'; return; }
  const d = new FormData(); d.append('template', t);
  const r = await fetch('/api/fill/suggest', {method: 'POST', body: d});
  if (!r.ok) { let m = await r.text(); try { m = JSON.parse(m).detail } catch (e) {} st.textContent = m; return; }
  draft = (await r.json()).suggestions;
  if (!draft.length) { st.textContent = 'No labels we know in this template. Write the map by hand (see How the map works).'; return; }
  st.textContent = '';
  document.getElementById('draft-table').innerHTML = '<thead><tr><th>Use</th><th>Sheet</th><th>Cell</th><th>Key</th><th>Rows</th><th>Why</th></tr></thead><tbody>' +
    draft.map(x => `<tr><td><input type="checkbox" class="use" checked></td><td>${esc(x.sheet)}</td><td><input class="cell" value="${esc(x.cell)}" size="6"></td>` +
      `<td><code>${esc(x.key)}</code>${x.what ? '<br><small class="muted">' + esc(x.what) + '</small>' : ''}</td>` +
      `<td>${x.rows ? `<input class="rows" value="${x.rows}" size="5">` : ''}</td><td>${x.check ? '<b class="sev-warning">CHECK</b> ' : ''}${esc(x.why)}</td></tr>`).join('') + '</tbody>';
  document.getElementById('draft').classList.remove('hidden');
  tplSaved.value = '';
};
document.getElementById('savemap').onclick = () => {
  const name = document.getElementById('mapname').value.trim(), csv = draftCsv(), ms = document.getElementById('map-status');
  if (!name) { ms.textContent = 'Give the map a name first.'; return; }
  if (!csv) { ms.textContent = 'Tick at least one row.'; return; }
  const m = savedMaps(); m[name] = csv; localStorage.setItem(MAPS_KEY, JSON.stringify(m)); drawSaved(name);
  ms.textContent = `Saved "${name}" in this browser. Pick it under Map on your next deal.`;
};
document.getElementById('dlmap').onclick = () => {
  const csv = draftCsv(); if (!csv) return;
  const a = document.createElement('a'); a.href = URL.createObjectURL(new Blob([csv], {type: 'text/csv'}));
  a.download = (document.getElementById('mapname').value.trim() || 'template map') + '.csv'; a.click(); URL.revokeObjectURL(a.href);
};
document.getElementById('fill').onclick = async () => {
  const t = document.getElementById('tpl').files[0], m = document.getElementById('tplmap').files[0], fs = document.getElementById('fill-status');
  if (!t) { fs.textContent = 'Pick your template first.'; return; }
  // Which map: the draft on screen, else a saved one, else a file, else the template's own (OYU Map sheet or oyu_ names).
  const drafted = draft && !document.getElementById('draft').classList.contains('hidden') && !tplSaved.value ? draftCsv() : '';
  const saved = tplSaved.value ? savedMaps()[tplSaved.value] : '';
  const blob = drafted || saved ? new Blob([drafted || saved], {type: 'text/csv'}) : m;
  const name = t.name.replace(/(\\.xls[xm])$/i, ' (filled)$1');
  const r = await download('/api/fill', name, d => { d.append('template', t); if (blob) d.append('fill_map', blob, 'map.csv'); });
  const info = JSON.parse(r.headers.get('X-OYU-Fill') || '{}');
  const probs = (info.problems || []).map(p => `<div class="sev-${p.severity}">${p.severity === 'error' ? 'Error' : 'Warning'}: ${esc(p.message)}</div>`).join('');
  fs.innerHTML = `Wrote ${info.written || 0} cell(s).` + (info.cleared ? ` Emptied ${info.cleared} cell(s) inside your table blocks (blank for that unit or line, or past the last one).` : '') + probs +
    (info.skipped && info.skipped.length ? '<div>Skipped: ' + info.skipped.map(esc).join('; ') + '</div>' : '');
};
const icFile = document.getElementById('ic-file');
if (icFile) [['ic-deck', 'deck', ' IC deck.pptx'], ['ic-memo', 'memo', ' IC memo.docx'], ['ic-md', 'md', ' IC memo.md']].forEach(([id, kind, suffix]) => {
  document.getElementById(id).onclick = async () => {
    const file = icFile.files[0], st = document.getElementById('ic-status');
    if (!file) { st.textContent = 'Pick your finished workbook first.'; return; }
    const d = new FormData(); d.append('model', file); d.append('kind', kind);
    st.textContent = 'Working...';
    const r = await fetch('/api/report', {method: 'POST', body: d});
    if (!r.ok) { const t = await r.text(); let m = t; try { m = JSON.parse(t).detail } catch (e) {} st.textContent = m; return; }
    const a = document.createElement('a'); a.href = URL.createObjectURL(await r.blob()); a.download = file.name.replace(/\\.xlsx$/i, '') + suffix; a.click();
    st.textContent = r.headers.get('X-OYU-Report') || '';
  };
});
const scrubBtn = document.getElementById('scrub');
if (scrubBtn) scrubBtn.onclick = async () => {
  const file = document.getElementById('scrub-file').files[0], st = document.getElementById('scrub-status');
  if (!file) { st.textContent = 'Pick a file first.'; return; }
  const d = new FormData(); d.append('file', file); const extra = document.getElementById('scrub-names').value; if (extra) d.append('names', extra); if (document.getElementById('scrub-shape').checked) d.append('shape_only', '1');
  st.textContent = 'Working...';
  const r = await fetch('/api/scrub', {method: 'POST', body: d});
  if (!r.ok) { const t = await r.text(); let m = t; try { m = JSON.parse(t).detail } catch (e) {} st.textContent = m; return; }
  const notes = JSON.parse(r.headers.get('X-OYU-Scrub') || '{}');
  const a = document.createElement('a'); a.href = URL.createObjectURL(await r.blob()); a.download = file.name.replace(/(\\.[a-z]+)$/i, ' (scrubbed)$1'); a.click();
  st.replaceChildren(); (notes.notes || []).forEach(n => st.append(el('div', n))); if (notes.kept && notes.kept.length) st.append(el('div', 'Left as they were (look before you share): ' + notes.kept.join(', ')));
  st.append(el('div', 'Open the scrubbed file and look it over before you send it: no tool catches every name.'));
};
document.getElementById('download-map').onclick = () => download('/api/mapping', 'oyu-mapping.csv');
{save_deal_js}{offer_js}</script>
</body></html>"""


OM_FIELD = """<h3 class="group">2. The rest of the deal package <small>all optional</small></h3>
<label>Offering memo <small>optional text PDF of the OM or broker package; its facts and financial summary go on a Broker vs Actual tab next to your files (rules only, never changes your numbers)</small><input type="file" name="om" accept=".pdf"></label>
<label>A/R aging <small>optional .xlsx, .csv or PDF (scans too) of the aged receivables / delinquency report; an AR Aging tab splits current and past residents and checks each current balance against the rent roll (rules only, never changes your numbers)</small><input type="file" name="ar" accept=".xlsx,.xlsm,.xls,.csv,.pdf"></label>
<label>Tax bill <small>optional text PDF; the tax total and millage go on a Quotes and Bills tab next to the input they belong in, with a Matches? check (rules only, never types into your inputs)</small><input type="file" name="tax_bill" accept=".pdf"></label>
<label>Insurance quote <small>optional text PDF; the premium goes on the same Quotes and Bills tab</small><input type="file" name="insurance_quote" accept=".pdf"></label>
<label>Loan quote or term sheet <small>optional text PDF; amount, rate, amortization, IO, LTV / DSCR / debt yield limits and fee go on the same tab</small><input type="file" name="loan_quote" accept=".pdf"></label>
"""

MARKET_FIELD = """<h3 class="group">3. Market data <small>optional; goes online only if you tick the box</small></h3>
<p class="muted">Free public data for the property's area (Census, BLS, HUD, FRED) and your own market export go on a Market tab, with
your rents next to HUD's Fair Market Rents and the Census median rent. Nothing on it feeds the model, and nothing is a forecast.
Fetched when you build your offer or download the workbook, not on Review.</p>
<label>Property address <small>street, city, state and ZIP; or leave blank and give the county code below</small><input type="text" name="market_address" autocomplete="off"></label>
<label>Or the county code <small>5-digit FIPS (2-digit state + 3-digit county), e.g. 06075; only this code leaves this computer, no address</small><input type="text" name="market_county" inputmode="numeric" maxlength="5" autocomplete="off"></label>
<label class="check"><input type="checkbox" name="market_consent" value="1"> Fetch public data. The address goes to the U.S. Census geocoder to find the county and tract; then only those codes go to Census, BLS, HUD and FRED. Your rent roll, T-12 and other files never leave this computer.</label>
<p class="muted">{market_keys}</p>
<label>Your market export <small>optional .xlsx or .csv from your market-data subscription (period rows: asking rent, vacancy, deliveries...); read on this computer, shown as printed</small><input type="file" name="market_file" accept=".xlsx,.xlsm,.csv"></label>
"""


def market_keys_line() -> str:
    """Which free keys this computer has (never the keys themselves), so a missing one isn't a surprise."""
    from .market import KEY_ENV, keys_from_env

    have = keys_from_env()
    names = (("census", "Census key"), ("hud", "HUD token"), ("fred", "FRED key"))
    parts = [f"{n} {'found' if k in have else 'not set'}" for k, n in names]
    missing = [k for k, _ in names if k not in have]
    tail = (" Without " + ", ".join(KEY_ENV[k] for k in missing) + " those figures are listed as missing, with how to get the free key "
            "(see docs/MARKET.md); everything else still comes through.") if missing else ""
    return "Keys on this computer: " + ", ".join(parts) + "." + tail


LABELS_FIELD = """<h3 class="group">4. Let Claude sort the words <small>optional; off unless you tick it</small></h3>
<p class="muted">Claude reads line names, statuses, charge codes and column headers the way a person would, and asks you when it isn't sure.
Our code still does every number and tie-out. Answers go in your mapping file, so the same word isn't asked twice.</p>
<label class="check"><input type="checkbox" id="labels-on"{labels_off}> Let Claude sort the words. {labels_sent}</label>
<label>Your Claude API key <small>{labels_key}</small><input type="password" id="labels-key" autocomplete="off"{labels_off}></label>
"""


def labels_key_line() -> str:
    """Whether Claude can run here (never the key itself)."""
    from .labels_ai import installed

    if not installed():
        return "not set up on this computer: run pip install \"own-your-underwriting[ai]\", then restart the app"
    if os.environ.get("ANTHROPIC_API_KEY"):
        return "found on this computer, so leave this blank to use it"
    return "from platform.claude.com; used for this page only and never saved. Leave it blank if you signed in with ant auth login"


REPORT_SECTION = """<div class="card" style="margin-top:28px"><h2 style="margin-top:0">Make an IC memo and deck</h2>
<p class="muted">Download the workbook, fill in the yellow cells in Excel and save it. Then pick it here for a Word memo, a Markdown memo
or a PowerPoint deck. Every number is read from your saved workbook and shown with its cell; blanks stay blank, and the thesis,
business plan and market sections are left for you to write. Read in memory, never stored.</p>
<div class="stack">
<label>Your finished workbook <small>.xlsx made by this tool, saved in Excel</small><input type="file" id="ic-file" accept=".xlsx"></label>
</div>
<div class="actions"><button id="ic-deck" type="button">Download deck (.pptx)</button><button class="secondary" id="ic-memo" type="button">Download memo (.docx)</button><button class="secondary" id="ic-md" type="button">Memo as Markdown</button></div><div id="ic-status" class="muted"></div></div>
"""


SCRUB_SECTION = """<div class="card" style="margin-top:28px"><h2 style="margin-top:0">Scrub a file before you share it</h2>
<p class="muted">Takes out tenant names, emails, phone numbers, IDs, notes and the property name. Every number stays exactly as it was,
and the tool checks that by reading the file before and after. Runs on this computer only.</p>
<div class="stack">
<label>Rent roll or T-12 <small>.xlsx or .csv</small><input type="file" id="scrub-file" accept=".xlsx,.xlsm,.csv"></label>
<label>Other text to take out <small>optional: property name, address, owner, separated by commas</small><input type="text" id="scrub-names"></label>
<label><input type="checkbox" id="scrub-shape"> Shape only <small>also scale every dollar by one hidden factor and replace unit numbers. The layout stays, totals still tie, no real rent or NOI survives. For sending a file outside your firm: only if you're allowed to.</small></label>
</div>
<div class="actions"><button id="scrub" type="button">Download scrubbed copy</button></div><div id="scrub-status" class="muted"></div></div>
"""


SAVE_DEAL_JS = r"""const saveDeal = document.getElementById('save-deal');
if (saveDeal) saveDeal.onclick = async () => {
  const st = document.getElementById('save-deal-status'); st.textContent = 'Saving...';
  await sortWords(document.getElementById('save-deal-status'));
  const r = await fetch('/api/deals/from-files', {method: 'POST', body: form(), headers: {'X-OYU-Deals': '1'}});
  if (!r.ok) { const t = await r.text(); let m = t; try { m = JSON.parse(t).detail } catch (e) {} st.textContent = m; return; }
  const d = await r.json(); st.replaceChildren(el('span', `Saved ${d.name} as a Screening deal (the workbook only, not your files). `)); const a = el('a', 'See your deals'); a.href = '/deals'; st.append(a);
};
"""
SAVE_DEAL_BUTTON = '<button class="secondary" id="save-deal" type="button">Save to my deals</button>'
DEALS_TOPBAR = '<div class="topbar"><span></span><span><a href="/deals">Your deals</a></span></div>'
DEALS_OFFER_TOPBAR = '<div class="topbar"><span></span><span><a href="/deals">Save deals on this computer</a></span></div>'
DEALS_NOTE = " Saved deals are on: only the workbooks you choose to save are kept, in a folder on this computer."


# Self-host: scanned pages are read with OCR on this computer (oyu/ocr.py). The hosted page keeps "text PDF".
SCAN_WAIT = " PDFs take longer: a scanned report is read page by page on this computer and can take a minute or more."
SCAN_PDF = "PDF (text or scanned; a scan is read on this computer and takes longer)"


def _labels_field() -> str:
    from .labels_ai import SENT, installed

    return (LABELS_FIELD.replace("{labels_off}", "" if installed() else " disabled").replace("{labels_sent}", html.escape(SENT))
            .replace("{labels_key}", html.escape(labels_key_line())))


LABELS_BLOCK = """<div id="words-block" class="hidden">
<h2>Words that need you</h2>
<p class="muted">Claude wasn't sure about these, or its answer would change NOI. Until you pick, our rules' reading stays. Pick what each one means, then press Recheck.</p>
<div class="table-scroll"><table id="words"></table></div>
</div>
"""


def render_page(topbar: str = "", extra_form: str = "", scrub: bool = True, report: bool | None = None, deals: bool = False, scans: bool = True,
                deals_offer: bool = False, portfolio: bool | None = None, market: bool | None = None, offer: bool | None = None, labels: bool = False) -> str:
    """The tool page. The hosted app adds a top bar (account, usage) and extra form fields, and leaves out the scrub
    tool: the point of scrubbing is that the real file never leaves the user's computer. The IC memo / deck section
    shows where /api/report exists (here; by default not on the hosted app). deals=True (self-host with a workspace
    folder only) adds the "Your deals" link and the "Save to my deals" button; the hosted app never sets it."""
    report = scrub if report is None else report
    portfolio = scrub if portfolio is None else portfolio  # self-host only, like the scrub tool
    market = report if market is None else market  # self-host only: an address leaving the server needs Mack's go on hosted
    offer = report if offer is None else offer  # self-host only until Mack says otherwise
    if deals and not topbar:
        topbar = DEALS_TOPBAR
    elif deals_offer and not topbar:  # the desktop app with saved deals off: a link to the on switch, nothing else
        topbar = DEALS_OFFER_TOPBAR
    return (PAGE.replace("{save_deal}", SAVE_DEAL_BUTTON if deals else "").replace("{save_deal_status}", '<div id="save-deal-status" class="muted"></div>' if deals else "").replace("{save_deal_js}", SAVE_DEAL_JS if deals else "").replace("{deals_note}", DEALS_NOTE if deals else "").replace("{style}", APP_CSS).replace("{version}", __version__).replace("{topbar}", topbar).replace("{extra_form}", extra_form)
            .replace("{report}", REPORT_SECTION if report else "").replace("{om_field}", OM_FIELD if report else "").replace("{scrub}", SCRUB_SECTION if scrub else "").replace("{pdf_kind}", SCAN_PDF if scans else "text PDF")
            .replace("{pdf_wait}", SCAN_WAIT if scans else " PDFs take a little longer.").replace("{step1}", "1. " if report else "").replace("{om_tip}", OM_TIP if report else "").replace("{next_after}", _next_after(report, deals))
            .replace("{portfolio_link}", PORTFOLIO_LINK if portfolio else "")
            .replace("{offer_css}", OFFER_CSS if offer else "").replace("{offer_lead}", OFFER_LEAD if offer else "").replace("{offer}", OFFER_SECTION.replace("{offer_save}", OFFER_SAVE if deals else "") if offer else "")
            .replace("{offer_js}", OFFER_JS.replace("{offer_save_js}", OFFER_SAVE_JS if deals else "") if offer else "").replace("{offer_btn}", OFFER_BUTTON if offer else "").replace("{offer_btn2}", OFFER_BUTTON_2 if offer else "")
            .replace("{review_cls}", ' class="secondary"' if offer else "")
            .replace("{labels_field}", _labels_field() if labels else "").replace("{labels_block}", LABELS_BLOCK if labels else "")
            .replace("{market_field}", MARKET_FIELD.replace("{market_keys}", html.escape(market_keys_line())) if market else ""))


PORTFOLIO_LINK = '<p class="muted">Buying several properties together? <a href="/portfolio">Underwrite a portfolio</a>: one rent roll and T-12 per property, or files that hold several.</p>\n'



OM_TIP = " If you added the OM and it prints an asking price, that price is on the Broker vs Actual tab."


def _next_after(report: bool, deals: bool) -> str:
    """The last "What to do next" step: where a saved workbook goes on this page."""
    if not report:
        return ""
    out = ' Then pick it below under "Make an IC memo and deck" for a Word memo or a PowerPoint deck.'
    if deals:
        out += ' To keep it in your pipeline, save the filled-in copy on <a href="/deals">Your deals</a> (Save a deal).'
    return out


@app.get("/", response_class=HTMLResponse)
def index(request: Request) -> str:
    from .deals import is_desktop, workspace_from_env

    on = workspace_from_env() is not None
    me = _me(request)
    topbar = (f'<div class="topbar"><span class="muted">Signed in as {html.escape(me["name"])} ({html.escape(me["role_name"])})</span>'
              '<span><a href="/deals">Your team\'s deals</a> &middot; <a href="/team">Team</a></span></div>') if me else ""
    return render_page(topbar=topbar, deals=on, deals_offer=is_desktop() and not on, labels=_local(request))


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


def run(rr, tt, mf, as_of, overrides, saved_lines: dict[str, str] | None = None, thf: tuple[bytes, str] | None = None,
        om: tuple[bytes, str] | None = None, docs: list[tuple[bytes, str, str]] | None = None,
        ar: tuple[bytes, str] | None = None, market=None, market_file: tuple[bytes, str] | None = None, labels: dict | None = None) -> tuple[Report, Mapping]:
    """Build the mapping and run the pipeline on uploads already read into memory. thf = an optional thresholds CSV.
    labels (self-host only) = {"ask", "client", "answers"} for oyu/labels_ai.py."""
    labels = labels or {}
    try:
        overrides, unit_status = split_overrides(overrides)
        m = build_mapping(mf, overrides, saved_lines)
        th = load_thresholds(thf[0]) if thf else None
        report = process(rent_roll=rr, t12=tt, as_of=date.fromisoformat(as_of) if as_of else None, mapping=m, unit_status=unit_status, thresholds=th, om=om, docs=docs, ar=ar,
                         market=market, market_file=market_file, labels_ai=bool(labels.get("ask")), label_answers=labels.get("answers"), ai_client=labels.get("client"))
    except (ValueError, json.JSONDecodeError) as e:
        raise HTTPException(422, str(e)) from e
    return report, m


DOC_FIELDS = (("tax_bill", "tax", "tax bill"), ("insurance_quote", "insurance", "insurance quote"), ("loan_quote", "loan", "loan quote"))


async def _inputs(rent_roll, t12, as_of, mapping, overrides, thresholds=None, om=None,
                  tax_bill=None, insurance_quote=None, loan_quote=None, ar=None, market: tuple | None = None) -> tuple[Report, Mapping]:
    """Read the uploads, build the mapping (file + on-screen overrides) and run the pipeline."""
    rr = await _read(rent_roll)
    tt = await _read(t12)
    mf = await _read(mapping)
    o = await _read(om)
    if o and not o[1].lower().endswith(".pdf"):
        raise HTTPException(422, "The offering memo has to be a text PDF.")
    docs = []
    for (_, kind, label), up in zip(DOC_FIELDS, (tax_bill, insurance_quote, loan_quote)):
        got = await _read(up)
        if not got:
            continue
        if not got[1].lower().endswith(".pdf"):
            raise HTTPException(422, f"The {label} has to be a text PDF.")
        docs.append((got[0], got[1], kind))
    mk, mkf = await _market(*market) if market else (None, None)
    overrides, labels = _labels(overrides)
    th, aging = await _read(thresholds), await _read(ar)
    return await run_in_threadpool(run, rr, tt, mf, as_of, overrides, thf=th, om=o, docs=docs or None, ar=aging,
                                   market=mk, market_file=mkf, labels=labels)


_on_this_computer: ContextVar[bool] = ContextVar("oyu_on_this_computer", default=False)


def _labels(overrides: str | None) -> tuple[str | None, dict]:
    """Self-host only: what the page said about letting Claude sort the words. Asking spends the API key's money and
    sends words out, so only a browser on the computer this app runs on may do it. The key is used and dropped."""
    from .labels_ai import read_answers

    try:
        overrides, got = split_labels(overrides)
        out: dict = {"answers": read_answers(got.get("answers") or [])}
    except (ValueError, json.JSONDecodeError) as e:
        raise HTTPException(422, str(e)) from e
    if got.get("ask") is True:
        if not _on_this_computer.get():
            raise HTTPException(403, "Claude can only sort words from a browser on the computer this app runs on. Untick it and try again.")
        out |= {"ask": True, "client": _label_client(str(got.get("key") or "").strip())}
    return overrides, out


def _label_client(key: str):
    from .labels_ai import LabelsAiError, make_client

    try:
        return make_client(key or None)
    except LabelsAiError:
        return None  # not installed: the run says so in a warning and uses our rules


async def _market(address: str | None, county: str | None, consent: str | None, file: UploadFile | None):
    """Self-host only. The market export is read here like any upload; public data is fetched only with an address or a
    county code AND the box ticked, because that is the one step where something (the address or county code) leaves
    this computer. A source that fails is listed on the Market tab with the reason; it never stops the workbook."""
    mkf = await _read(file)
    if mkf and not mkf[1].lower().endswith((".xlsx", ".xlsm", ".csv")):
        raise HTTPException(422, "The market export has to be an .xlsx or .csv file.")
    address, county = (address or "").strip(), (county or "").strip()
    if address and county:
        raise HTTPException(422, "Give the property address or the county code for market data, not both.")
    if not (address or county):
        return None, mkf
    if county and not (len(county) == 5 and county.isdigit()):
        raise HTTPException(422, "The county code is the 5-digit FIPS code (2-digit state + 3-digit county), e.g. 06075.")
    if consent not in ("1", "on", "true"):
        raise HTTPException(422, "To fetch market data, tick \"Fetch public data\" under Market data (the address or county code "
                                 "leaves this computer). Or clear the address and county code.")
    from .market import Http, default_cache_dir, fetch_market

    try:
        mk = await run_in_threadpool(fetch_market, address or None, county or None, http=Http(default_cache_dir()))
    except ValueError as e:  # a county code that isn't 5 digits
        raise HTTPException(422, str(e)) from e
    return mk, mkf


@app.post("/process")
async def process_upload(
    rent_roll: UploadFile | None = File(None),
    t12: UploadFile | None = File(None),
    as_of: str | None = Form(None),
    mapping: UploadFile | None = File(None),
    overrides: str | None = Form(None),
    thresholds: UploadFile | None = File(None),
    om: UploadFile | None = File(None),
    tax_bill: UploadFile | None = File(None),
    insurance_quote: UploadFile | None = File(None),
    loan_quote: UploadFile | None = File(None),
    ar: UploadFile | None = File(None),
    market_address: str | None = Form(None),
    market_county: str | None = Form(None),
    market_consent: str | None = Form(None),
    market_file: UploadFile | None = File(None),
):
    try:
        report, _ = await _inputs(rent_roll, t12, as_of, mapping, overrides, thresholds, om, tax_bill, insurance_quote, loan_quote, ar,
                                  (market_address, market_county, market_consent, market_file))
    except HTTPException as e:
        if e.status_code != 422:
            raise
        return HTMLResponse(f"<p style='font:16px system-ui;max-width:720px;margin:40px auto'><b>Couldn't read that file.</b> {html.escape(str(e.detail))} <a href='/'>Try again</a></p>", status_code=422)
    return Response(
        content=to_workbook(report),
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f'attachment; filename="{workbook_name(report)}"'},
    )


@app.post("/api/scrub")
async def scrub_upload(file: UploadFile = File(...), names: str | None = Form(None), shape_only: str | None = Form(None)) -> Response:
    """One file in, its scrubbed copy out (in memory, never stored). Notes ride in the X-OYU-Scrub header."""
    from .scrub import scrub_file, scrubbed_name

    got = await _read(file)
    if not got:
        raise HTTPException(422, "Pick a rent roll or T-12 to scrub.")
    data, name = got
    try:
        res = scrub_file(data, name, [n.strip() for n in (names or "").split(",") if n.strip()], shape_only=bool(shape_only))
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
    om: UploadFile | None = File(None),
    tax_bill: UploadFile | None = File(None),
    insurance_quote: UploadFile | None = File(None),
    loan_quote: UploadFile | None = File(None),
    ar: UploadFile | None = File(None),
):
    """The user's own template with our numbers in the mapped cells. Everything stays in memory."""
    report, _ = await _inputs(rent_roll, t12, as_of, mapping, overrides, thresholds, om, tax_bill, insurance_quote, loan_quote, ar)
    return await fill_response(report, template, fill_map)


async def fill_response(report: Report, template: UploadFile | None, fill_map: UploadFile | None, headers: dict | None = None) -> Response:
    """Shared by the self-hosted and hosted apps."""
    from .fill import deal_values, fill_template, load_fill_map

    tpl = await _read(template)
    if not tpl:
        raise HTTPException(422, "Pick your template (.xlsx or .xlsm).")
    if not tpl[1].lower().endswith((".xlsx", ".xlsm")):
        raise HTTPException(422, "The template has to be .xlsx or .xlsm (save an old .xls as .xlsx first).")
    fm = await _read(fill_map)
    try:
        res = fill_template(tpl[0], deal_values(report), load_fill_map(fm[0], fm[1]) if fm else None)
    except ValueError as e:
        raise HTTPException(422, str(e)) from e
    macro = tpl[1].lower().endswith(".xlsm")
    info = {"written": len(res.written), "cleared": len(res.cleared), "skipped": res.skip_lines(),
            "problems": [{"severity": sev, "message": msg} for sev, msg in res.problems]}
    return Response(
        content=res.data,
        media_type="application/vnd.ms-excel.sheet.macroEnabled.12" if macro else "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f'attachment; filename="filled-model.{"xlsm" if macro else "xlsx"}"', "X-OYU-Fill": json.dumps(info), **(headers or {})},
    )


async def suggest_response(template: UploadFile | None) -> dict:
    """A drafted fill map from the template's labels. Shared by the self-hosted and hosted apps. Read in memory, not kept."""
    from .fill import table_keys
    from .fill_suggest import suggest_map, suggestions_csv

    tpl = await _read(template)
    if not tpl:
        raise HTTPException(422, "Pick your template (.xlsx or .xlsm).")
    if not tpl[1].lower().endswith((".xlsx", ".xlsm")):
        raise HTTPException(422, "The template has to be .xlsx or .xlsm (save an old .xls as .xlsx first).")
    try:
        sugg = suggest_map(tpl[0])
    except ValueError as e:
        raise HTTPException(422, str(e)) from e
    desc = dict(table_keys())
    return {"suggestions": [{"sheet": x.sheet, "cell": x.cell, "key": x.key, "rows": x.rows, "why": x.why, "check": x.check,
                             "what": desc.get(x.key, "")} for x in sugg],
            "csv": suggestions_csv(sugg)}


@app.post("/api/fill/suggest")
async def fill_suggest(template: UploadFile | None = File(None)):
    """Draft a map for the user's template. Needs no deal files: only the template's labels are read."""
    return await suggest_response(template)


REPORT_TYPES = {
    "memo": ("application/vnd.openxmlformats-officedocument.wordprocessingml.document", "IC memo.docx"),
    "md": ("text/markdown; charset=utf-8", "IC memo.md"),
    "deck": ("application/vnd.openxmlformats-officedocument.presentationml.presentation", "IC deck.pptx"),
}


def _report_file(data: bytes, name: str, kind: str) -> bytes:
    """The memo (docx or md) or deck from a saved workbook."""
    from .report import build_memo, load_model, to_docx, to_markdown

    m = load_model(data, name, recalc=False)  # recalculating would write the file to disk
    if kind == "deck":
        from .deck import to_pptx

        return to_pptx(m)
    memo = build_memo(m)
    return to_docx(memo) if kind == "memo" else to_markdown(memo).encode("utf-8")


@app.post("/api/report")
async def report_upload(model: UploadFile | None = File(None), kind: str = Form("deck")) -> Response:
    """IC memo or deck from a finished workbook (oyu/report.py, oyu/deck.py). In memory only; nothing is stored."""
    if kind not in REPORT_TYPES:
        raise HTTPException(422, "Pick memo, md or deck.")
    up = await _read(model)
    if not up:
        raise HTTPException(422, "Pick your finished workbook (.xlsx).")
    if not up[1].lower().endswith(".xlsx"):
        raise HTTPException(422, "Pick the .xlsx workbook this tool made (after you filled it in and saved it).")
    try:
        data = _report_file(up[0], os.path.basename(up[1]), kind)
    except ValueError as e:
        raise HTTPException(422, str(e)) from e
    media, suffix = REPORT_TYPES[kind]
    return Response(data, media_type=media, headers={
        "Content-Disposition": f'attachment; filename="{suffix}"',
        "X-OYU-Report": "Every number is from your saved workbook, with its cell. Blanks are blank; write the thesis and market sections yourself."})


# ---------------------------------------------------------------- the offer screen (self-host only)
#
# /start and /export read the files (in memory, like everything else); /run, /ranges and /inputs only do arithmetic on
# the numbers the browser sends back, so nothing is kept between requests.

def _offer_call(fn):
    from .offer import DoesNotTie

    try:
        return fn()
    except (ValueError, DoesNotTie) as e:  # InputError is a ValueError with a plain reason
        raise HTTPException(422, str(e)) from e


def _price(v) -> float | None:
    if v in (None, ""):
        return None
    try:
        p = float(v)
    except (TypeError, ValueError):
        p = -1.0
    if not 0 < p < 1e11:
        raise HTTPException(422, "The price has to be a dollar amount above zero.")
    return p


async def _offer_body(request: Request) -> tuple[dict, dict, dict]:
    from .offer import check_deal

    try:
        body = json.loads(await request.body())
        deal, inputs = body["deal"], body.get("inputs") or {}
        if not isinstance(inputs, dict):
            raise TypeError
    except (ValueError, KeyError, TypeError, AttributeError) as e:
        raise HTTPException(422, "The inputs didn't come through. Press Build my offer again.") from e
    return _offer_call(lambda: check_deal(deal)), inputs, body


@app.post("/api/offer/start")
async def offer_start(
    rent_roll: UploadFile | None = File(None),
    t12: UploadFile | None = File(None),
    as_of: str | None = Form(None),
    mapping: UploadFile | None = File(None),
    overrides: str | None = Form(None),
    thresholds: UploadFile | None = File(None),
    om: UploadFile | None = File(None),
    tax_bill: UploadFile | None = File(None),
    insurance_quote: UploadFile | None = File(None),
    loan_quote: UploadFile | None = File(None),
    ar: UploadFile | None = File(None),
    market_address: str | None = Form(None),
    market_county: str | None = Form(None),
    market_consent: str | None = Form(None),
    market_file: UploadFile | None = File(None),
) -> JSONResponse:
    """The numbers the offer screen starts from, what your documents suggest for each input, and the list of inputs."""
    from .offer import start

    report, _ = await _inputs(rent_roll, t12, as_of, mapping, overrides, thresholds, om, tax_bill, insurance_quote, loan_quote, ar,
                              (market_address, market_county, market_consent, market_file))
    return JSONResponse(await run_in_threadpool(_offer_call, lambda: start(report)))


@app.post("/api/offer/run")
async def offer_run(request: Request) -> JSONResponse:
    from .offer import run as run_offer

    deal, inputs, body = await _offer_body(request)
    price = _price(body.get("price"))
    return JSONResponse(await run_in_threadpool(_offer_call, lambda: run_offer(deal, inputs, price)))


@app.post("/api/offer/ranges")
async def offer_ranges(request: Request) -> JSONResponse:
    from .offer import ranges

    deal, inputs, body = await _offer_body(request)
    price, rng = _price(body.get("price")), body.get("ranges")
    if not isinstance(rng, dict) or not all(isinstance(r, list) and len(r) == 2 for r in rng.values()):
        raise HTTPException(422, "Give at least one driver a low and a high.")
    return JSONResponse(await run_in_threadpool(_offer_call, lambda: ranges(deal, inputs, rng, price)))


@app.post("/api/offer/inputs")
async def offer_inputs(request: Request) -> Response:
    """Your inputs as a CSV, the same file `oyu --inputs` reads."""
    from .offer import clean_inputs, inputs_csv

    deal, inputs, body = await _offer_body(request)
    price = _price(body.get("price"))
    text = _offer_call(lambda: inputs_csv({**clean_inputs(inputs, tuple(deal["expenses"])), **({"price": price} if price else {})}))
    return Response(text, media_type="text/csv", headers={"Content-Disposition": 'attachment; filename="offer-inputs.csv"'})


@app.post("/api/offer/export")
async def offer_export(
    request: Request,
    kind: str = Form("xlsx"),
    inputs: str = Form("{}"),
    sources: str = Form("{}"),
    price: str | None = Form(None),
    rent_roll: UploadFile | None = File(None),
    t12: UploadFile | None = File(None),
    as_of: str | None = Form(None),
    mapping: UploadFile | None = File(None),
    overrides: str | None = Form(None),
    thresholds: UploadFile | None = File(None),
    om: UploadFile | None = File(None),
    tax_bill: UploadFile | None = File(None),
    insurance_quote: UploadFile | None = File(None),
    loan_quote: UploadFile | None = File(None),
    ar: UploadFile | None = File(None),
    market_address: str | None = Form(None),
    market_county: str | None = Form(None),
    market_consent: str | None = Form(None),
    market_file: UploadFile | None = File(None),
) -> Response:
    """The live workbook with your inputs typed in (xlsx), the IC memo or deck read from it (memo, md, deck), or the
    workbook saved to your deals (save, only with a workspace folder on)."""
    from .offer import to_offer_workbook

    if kind not in (*REPORT_TYPES, "xlsx", "save"):
        raise HTTPException(422, "Pick xlsx, memo, md, deck or save.")
    if kind == "save":
        _changing(request)
        me, ws = _allow(request, "edit"), _workspace()
    try:
        inp, src = json.loads(inputs), json.loads(sources)
        if not isinstance(inp, dict) or not isinstance(src, dict):
            raise ValueError
    except ValueError as e:
        raise HTTPException(422, "The inputs didn't come through. Press Build my offer again.") from e
    at = _price(price)
    report, _ = await _inputs(rent_roll, t12, as_of, mapping, overrides, thresholds, om, tax_bill, insurance_quote, loan_quote, ar,
                              (market_address, market_county, market_consent, market_file))
    data = await run_in_threadpool(_offer_call, lambda: to_offer_workbook(report, inp, at, {str(k): str(v)[:300] for k, v in src.items()}))
    name = workbook_name(report)
    if kind == "save":
        return JSONResponse(_deal_call(lambda: ws.save(data, name, stage="screening", actor=me)))
    if kind == "xlsx":
        return Response(data, media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        headers={"Content-Disposition": f'attachment; filename="{name}"'})
    made = await run_in_threadpool(_offer_call, lambda: _report_file(data, name, kind))
    return Response(made, media_type=REPORT_TYPES[kind][0], headers={"Content-Disposition": f'attachment; filename="{REPORT_TYPES[kind][1]}"'})


@app.post("/api/review")
async def review(
    rent_roll: UploadFile | None = File(None),
    t12: UploadFile | None = File(None),
    as_of: str | None = Form(None),
    mapping: UploadFile | None = File(None),
    overrides: str | None = Form(None),
    thresholds: UploadFile | None = File(None),
    om: UploadFile | None = File(None),
    tax_bill: UploadFile | None = File(None),
    insurance_quote: UploadFile | None = File(None),
    loan_quote: UploadFile | None = File(None),
    ar: UploadFile | None = File(None),
):
    report, _ = await _inputs(rent_roll, t12, as_of, mapping, overrides, thresholds, om, tax_bill, insurance_quote, loan_quote, ar)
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
    """The mapping in use (uploaded file or built-in rules) plus on-screen overrides and any words Claude sorted, as a CSV."""
    from .labels_ai import learn

    mf = await _read(mapping)
    try:
        overrides, labels = _labels(overrides)
        m = learn(build_mapping(mf, split_overrides(overrides)[0]), labels["answers"])
    except (ValueError, json.JSONDecodeError) as e:
        raise HTTPException(422, str(e)) from e
    return Response(content=m.to_csv(), media_type="text/csv", headers={"Content-Disposition": 'attachment; filename="oyu-mapping.csv"'})


# ---------------------------------------------------------------- saved deals (opt-in workspace, self-host only)
#
# Off unless OYU_WORKSPACE names a folder (oyu-app --workspace sets it). Off = every route below answers 404 and the
# page looks exactly as before. On = only the finished workbooks you choose to save are kept, in that folder on this
# computer (oyu/deals.py). Uploaded rent rolls, T-12s and OMs are still read in memory and never stored.
# Every request that changes something must carry the X-OYU-Deals header: a plain form on another website can post to
# this computer, but it can't add that header without the browser asking first, and this app never says yes.

DEALS_HEADER = "X-OYU-Deals"


def _workspace():
    from .deals import Workspace, workspace_from_env

    root = workspace_from_env()
    if root is None:
        raise HTTPException(404, "Saved deals are off. Start the app with a workspace folder (oyu-app --workspace FOLDER) to turn them on.")
    return Workspace(root)


def _changing(request) -> None:
    if request.headers.get(DEALS_HEADER) != "1":
        raise HTTPException(403, "Missing the app's request header.")


def _deal_call(fn):
    from .deals import WorkspaceError
    from .team import NotAllowed

    try:
        return fn()
    except NotAllowed as e:
        raise HTTPException(403, str(e)) from e
    except WorkspaceError as e:
        raise HTTPException(422, str(e)) from e
    except ValueError as e:  # not a workbook this tool made, or no saved results
        raise HTTPException(422, str(e)) from e


def _deals_json(ws, me: dict | None = None) -> dict:
    from .deals import PIPELINE_FIGS, STAGES
    from .team import CAN, can

    team = _team()
    info = team.info() if team else None
    names = {m["id"]: m["name"] for m in (info or {}).get("members", [])}
    deals = ws.deals()
    for d in deals:
        d["lead_name"] = names.get(d.get("lead") or "", "")
    return {"stages": [{"key": k, "name": n} for k, n in STAGES], "columns": PIPELINE_FIGS,
            "deals": deals, "rollup": ws.rollup(), "folder": str(ws.root), "desktop": _desktop(),
            "me": me, "team": {"firm": info["firm"], "members": info["members"]} if info else None,
            "can": sorted(CAN["owner"]) if me is None else sorted(a for a in CAN["owner"] if can(me, a)),
            "activity": ws.activity(limit=20)}


def _desktop() -> bool:
    from .deals import is_desktop

    return is_desktop()


@app.post("/api/workspace")
def workspace_on(request: Request, folder: str | None = Form(None)) -> JSONResponse:
    """Desktop app only: turn saved deals on in this folder (blank = Documents/Own Your Underwriting Deals), and
    remember it for the next launch."""
    from .deals import turn_on

    _changing(request)
    _allow(request, "manage")
    if not _desktop():
        raise HTTPException(404, "Only the desktop app can turn saved deals on from the page.")
    path = _deal_call(lambda: turn_on(folder))
    return JSONResponse({"folder": str(path)})


@app.post("/api/workspace/off")
def workspace_off(request: Request) -> JSONResponse:
    """Desktop app only: turn saved deals off. The folder and the deals in it stay; turn it back on to see them."""
    from .deals import turn_off

    _changing(request)
    _allow(request, "manage")
    if not _desktop():
        raise HTTPException(404, "Only the desktop app can turn saved deals off from the page.")
    turn_off()
    return JSONResponse({"off": True})


@app.get("/api/deals/compare")
def deals_compare(ids: list[str] = Query(default=[])) -> JSONResponse:
    ws = _workspace()
    return JSONResponse(_deal_call(lambda: ws.compare(ids)))


@app.get("/api/deals/compare.csv")
def deals_compare_csv(ids: list[str] = Query(default=[])) -> Response:
    ws = _workspace()
    return Response(_deal_call(lambda: ws.compare_csv(ids)), media_type="text/csv",
                    headers={"Content-Disposition": 'attachment; filename="deal-comparison.csv"'})


@app.get("/deals", response_class=HTMLResponse)
def deals_page() -> str:
    from .deals import default_folder, is_desktop, workspace_from_env

    if workspace_from_env() is None and is_desktop():
        return (SETUP_PAGE.replace("{style}", APP_CSS).replace("{version}", __version__)
                .replace("{folder}", html.escape(str(default_folder()), quote=True)))
    ws = _workspace()
    return DEALS_PAGE.replace("{style}", APP_CSS).replace("{version}", __version__).replace("{folder}", html.escape(str(ws.root)))


@app.get("/api/deals")
def deals_list(request: Request) -> JSONResponse:
    ws = _workspace()
    out = _deal_call(lambda: _deals_json(ws, _me(request)))
    out["can_make_team"] = out["team"] is None and _desktop_here(request)
    return JSONResponse(out)


@app.get("/api/deals.csv")
def deals_csv() -> Response:
    ws = _workspace()
    return Response(_deal_call(ws.to_csv), media_type="text/csv", headers={"Content-Disposition": 'attachment; filename="pipeline.csv"'})


@app.post("/api/deals")
async def deals_save(request: Request, model: UploadFile | None = File(None), name: str | None = Form(None),
                     stage: str | None = Form(None), deal_id: str | None = Form(None)) -> JSONResponse:
    """Save a finished workbook (.xlsx with saved results) as a new deal, or as a new version of deal_id."""
    _changing(request)
    me = _allow(request, "edit")
    ws = _workspace()
    up = await _read(model)
    if not up:
        raise HTTPException(422, "Pick your finished workbook (.xlsx).")
    if not up[1].lower().endswith(".xlsx"):
        raise HTTPException(422, "Pick the .xlsx workbook this tool made (after you filled it in and saved it).")
    d = _deal_call(lambda: ws.save(up[0], os.path.basename(up[1]), name=name or None, stage=stage or None, deal_id=deal_id or None, actor=me))
    return JSONResponse(d)


@app.post("/api/deals/from-files")
async def deals_save_from_files(
    request: Request,
    rent_roll: UploadFile | None = File(None),
    t12: UploadFile | None = File(None),
    as_of: str | None = Form(None),
    mapping: UploadFile | None = File(None),
    overrides: str | None = Form(None),
    thresholds: UploadFile | None = File(None),
    om: UploadFile | None = File(None),
    tax_bill: UploadFile | None = File(None),
    insurance_quote: UploadFile | None = File(None),
    loan_quote: UploadFile | None = File(None),
    ar: UploadFile | None = File(None),
    market_address: str | None = Form(None),
    market_county: str | None = Form(None),
    market_consent: str | None = Form(None),
    market_file: UploadFile | None = File(None),
    name: str | None = Form(None),
) -> JSONResponse:
    """Save the workbook these files make (same as Download workbook) as a new Screening deal. The files themselves
    are read in memory and not kept; only the workbook is saved."""
    _changing(request)
    me = _allow(request, "edit")
    ws = _workspace()
    report, _ = await _inputs(rent_roll, t12, as_of, mapping, overrides, thresholds, om, tax_bill, insurance_quote, loan_quote, ar,
                              (market_address, market_county, market_consent, market_file))
    data = to_workbook(report)
    d = _deal_call(lambda: ws.save(data, "underwriting.xlsx", name=name or None, stage="screening", actor=me))
    return JSONResponse(d)


@app.post("/api/deals/{deal_id}")
async def deals_update(request: Request, deal_id: str, stage: str | None = Form(None), name: str | None = Form(None),
                       notes: str | None = Form(None), lead: str | None = Form(None)) -> JSONResponse:
    _changing(request)
    me = _allow(request, "edit")
    ws = _workspace()
    lead_name = None
    if lead:
        team = _team()
        if team is None:
            raise HTTPException(422, "A lead is someone on your team; this workspace has no team.")
        lead_name = _deal_call(lambda: team.member(lead))["name"]
    from .alerts import alert

    before = _deal_call(lambda: ws.get(deal_id)).get("lead", "")
    d = _deal_call(lambda: ws.update(deal_id, stage=stage, name=name, notes=notes, lead=lead, actor=me, lead_name=lead_name))
    if lead and lead != before and lead != (me or {}).get("id"):
        alert({"what": "lead", "who": (me or {}).get("name"), "deal_name": d["name"], "notify": [lead]}, _team().members())
    return JSONResponse(d)


@app.post("/api/deals/{deal_id}/comments")
async def deals_comment(request: Request, deal_id: str, text: str = Form("")) -> JSONResponse:
    """Add a comment. Anyone on the team can comment, viewers too."""
    from .alerts import alert

    _changing(request)
    me = _allow(request, "comment")
    ws = _workspace()
    team = _team()
    members = team.members() if team else []
    d = _deal_call(lambda: ws.comment(deal_id, text, actor=me, members=members))
    c = d["comments"][-1]
    if c.get("mentions"):
        alert({"what": "comment", "who": (me or {}).get("name"), "deal_name": d["name"], "text": c["text"],
               "notify": [i for i in c["mentions"] if i != (me or {}).get("id")]}, members)
    return JSONResponse(d)


@app.post("/api/deals/{deal_id}/comments/{comment_id}/delete")
def deals_comment_delete(request: Request, deal_id: str, comment_id: str) -> JSONResponse:
    """Delete a comment: your own, or (owners) anyone's."""
    from .team import can

    _changing(request)
    me = _allow(request, "comment")
    ws = _workspace()
    return JSONResponse(_deal_call(lambda: ws.delete_comment(deal_id, comment_id, actor=me, any_comment=can(me, "manage"))))


@app.get("/api/deals/{deal_id}/activity")
def deals_activity(deal_id: str) -> JSONResponse:
    ws = _workspace()
    return JSONResponse({"activity": _deal_call(lambda: ws.activity(deal_id, limit=200))})


@app.post("/api/deals/{deal_id}/delete")
def deals_delete(request: Request, deal_id: str) -> JSONResponse:
    """Real delete: the deal's entry and every saved version of its workbook. No trash. On a team, owners only."""
    _changing(request)
    me = _allow(request, "delete")
    ws = _workspace()
    _deal_call(lambda: ws.delete(deal_id, actor=me))
    return JSONResponse({"deleted": deal_id})


@app.get("/api/deals/{deal_id}/workbook")
def deals_workbook(deal_id: str, v: int | None = None) -> Response:
    ws = _workspace()
    data, fname = _deal_call(lambda: ws.workbook(deal_id, v))
    safe = re.sub(r'[^A-Za-z0-9 ._()-]', "", fname) or "deal.xlsx"
    return Response(data, media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    headers={"Content-Disposition": f'attachment; filename="{safe}"'})


# ---------------------------------------------------------------- team pages (self-host, only with a team.json)


def _team_or_404():
    t = _team()
    if t is None:
        raise HTTPException(404, "This workspace has no team. Make one with: oyu-team init --owner \"Your Name\" (see docs/TEAMS.md).")
    return t


def _base_url(request: Request) -> str:
    """The address teammates open: OYU_PUBLIC_URL when set (a server behind HTTPS, or the desktop app sharing on the
    office network), else the address this request came in on."""
    from .sso import public_url

    return public_url() or str(request.base_url).rstrip("/")


def _link_url(request: Request, token: str) -> str:
    return _base_url(request) + "/signin?t=" + token


def _set_session(request: Request, r: Response, session: str) -> None:
    from .team import SESSION_DAYS

    r.set_cookie(TEAM_COOKIE, session, max_age=SESSION_DAYS * 86400, httponly=True, samesite="lax",
                 secure=request.url.scheme == "https", path="/")


def _desktop_here(request: Request) -> bool:
    """The desktop app, and this request comes from the computer it runs on."""
    return _desktop() and _local(request)


def _team_call(fn):
    from .team import NotAllowed, TeamError

    try:
        return fn()
    except NotAllowed as e:
        raise HTTPException(403, str(e)) from e
    except TeamError as e:
        raise HTTPException(422, str(e)) from e


def _page(body: str, title: str) -> str:
    return (SIMPLE_PAGE.replace("{style}", APP_CSS).replace("{version}", __version__).replace("{title}", html.escape(title))
            .replace("{body}", body))


SIGNIN_JS = """<script>
async function post(url, body) {
  const st = document.getElementById('si-status'); st.textContent = 'Signing in...';
  const r = await fetch(url, {method: 'POST', body: body || new FormData(), headers: {'X-OYU-Deals': '1'}});
  if (!r.ok) { const x = await r.text(); let m = x; try { m = JSON.parse(x).detail } catch (y) {} st.textContent = m; return; }
  location.href = '/deals';
}
const lo = document.getElementById('local-owner'); if (lo) lo.onclick = () => post('/api/team/local-signin');
</script>"""


def _other_ways(request: Request) -> str:
    """Google / Microsoft buttons when set up, and (desktop app, this computer) sign in as the owner."""
    from .sso import PROVIDERS, enabled

    out = ""
    ways = enabled()
    if ways:
        out += '<div class="actions" style="margin:12px 0 0">' + "".join(
            f'<a href="/auth/{p}/start"><button type="button" class="secondary">Sign in with {PROVIDERS[p]["name"]}</button></a>' for p in ways) + "</div>"
        out += '<p class="muted">Use the work email your team\'s owner added you with.</p>'
    if _desktop_here(request):
        out += ('<p class="muted" style="margin-top:16px">On the computer running the app you can sign in as the team\'s owner without a link.</p>'
                '<div class="actions" style="margin:0"><button type="button" class="secondary" id="local-owner">Sign in as the owner on this computer</button></div>')
    return out + '<div id="si-status" class="muted"></div>' + SIGNIN_JS


@app.get("/signin", response_class=HTMLResponse)
def signin_page(request: Request, t: str = "", e: str = "") -> str:
    """Shows whose link this is and a Sign in button. Opening the link alone doesn't use it up, so a chat app
    previewing it can't spend it."""
    team = _team()
    if team is None:
        return _page('<h1>Sign in</h1><p class="lead">This app has no team, so there is nothing to sign in to. <a href="/">Underwrite files</a>.</p>', "Sign in")
    who = team.link_owner(t) if t else None
    if who is None:
        note = f'<p class="sev-error">{html.escape(e[:200])}</p>' if e else ""
        return _page('<h1>Sign in</h1>' + note + '<p class="lead">' + ("This sign-in link has been used or is too old. " if t else "") +
                     "Ask your team's owner for a sign-in link. Each link works once, on one browser.</p>" + _other_ways(request), "Sign in")
    firm = team.info()["firm"]
    return _page(f"""<h1>Sign in{' to ' + html.escape(firm) if firm else ''}</h1>
<p class="lead">This link is for <b>{html.escape(who['name'])}</b> ({html.escape(who['role_name'].lower())}). It works once: after you sign in,
this browser stays signed in for 30 days.</p>
<form id="si"><input type="hidden" name="t" value="{html.escape(t, quote=True)}"><div class="actions" style="margin:0"><button type="submit">Sign in as {html.escape(who['name'])}</button></div><div id="si-status" class="muted"></div></form>
<script>
document.getElementById('si').addEventListener('submit', async e => {{
  e.preventDefault(); const st = document.getElementById('si-status'); st.textContent = 'Signing in...';
  const r = await fetch('/api/team/signin', {{method: 'POST', body: new FormData(e.target), headers: {{'X-OYU-Deals': '1'}}}});
  if (!r.ok) {{ const x = await r.text(); let m = x; try {{ m = JSON.parse(x).detail }} catch (y) {{}} st.textContent = m; return; }}
  location.href = '/deals';
}});
</script>""", "Sign in")


@app.post("/api/team/signin")
def team_signin(request: Request, t: str = Form("")) -> JSONResponse:
    _changing(request)
    team = _team_or_404()
    me, session = _team_call(lambda: team.redeem(t))
    r = JSONResponse({"me": me})
    _set_session(request, r, session)
    return r


@app.post("/api/team/local-signin")
def team_local_signin(request: Request) -> JSONResponse:
    """Desktop app only, from the computer it runs on: sign in as the (first) owner without a link. Whoever sits at
    this computer can open the deals folder anyway; people on the network can't use this."""
    _changing(request)
    if not _desktop_here(request):
        raise HTTPException(404, "Only on the computer running the desktop app.")
    team = _team_or_404()
    owner = next((m for m in team.members() if m["role"] == "owner"), None)
    if owner is None:
        raise HTTPException(422, "This team has no owner.")
    me, session = _team_call(lambda: team.sign_in(owner["id"], "on the desktop app's computer"))
    r = JSONResponse({"me": me})
    _set_session(request, r, session)
    return r


@app.post("/api/team/create")
def team_create(request: Request, owner: str = Form(""), firm: str = Form(""), email: str = Form("")) -> JSONResponse:
    """Desktop app only, from its own computer, with saved deals on and no team yet: make the team with you as owner
    and sign you in. No command line needed."""
    from .team import Team

    _changing(request)
    if not _desktop_here(request):
        raise HTTPException(404, "Make a team from the desktop app, or with oyu-team init on a server (docs/TEAMS.md).")
    ws = _workspace()
    if _team() is not None:
        raise HTTPException(422, "This deals folder already has a team.")
    team = Team(ws.root)
    m, tok = _team_call(lambda: team.init(owner, firm, email))
    me, session = _team_call(lambda: team.redeem(tok))
    r = JSONResponse({"me": me})
    _set_session(request, r, session)
    return r


@app.post("/api/team/share")
def team_share(request: Request, on: str = Form("")) -> JSONResponse:
    """Desktop app only, owner, from its own computer: share on the office network from the next start (or stop)."""
    from .deals import update_settings

    _changing(request)
    _allow(request, "manage")
    if not _desktop_here(request) or _team() is None:
        raise HTTPException(404, "Only the desktop app, with a team, can share on the network.")
    want = on in ("1", "true", "on", "yes")
    update_settings(share=want)
    return JSONResponse({"share_saved": want, **_share_state()})


def _share_state() -> dict:
    from .deals import read_settings

    return {"desktop": _desktop(), "share_saved": bool(read_settings().get("share")) if _desktop() else False,
            "sharing_now": os.environ.get("OYU_SHARING") == "1", "address": os.environ.get("OYU_SHARE_ADDRESS", "")}


@app.get("/auth/{provider}/start")
def sso_start(provider: str) -> Response:
    from .sso import COOKIE, STATE_SECONDS, SSOError, start

    team = _team()
    if team is None:
        return RedirectResponse("/signin", 303)
    try:
        url, cookie = start(provider, team.secret())
    except SSOError as e:
        return RedirectResponse("/signin?e=" + _q(str(e)), 303)
    r = RedirectResponse(url, 303)
    from .sso import public_url

    r.set_cookie(COOKIE, cookie, max_age=STATE_SECONDS, httponly=True, samesite="lax",
                 secure=public_url().startswith("https://"), path="/auth/")
    return r


@app.get("/auth/{provider}/callback")
def sso_callback(request: Request, provider: str, state: str = "", code: str = "", error: str = "") -> Response:
    from .sso import COOKIE, SSOError, finish

    team = _team()
    if team is None:
        return RedirectResponse("/signin", 303)
    try:
        if error:
            raise SSOError("Sign-in was cancelled." if error == "access_denied" else "The sign-in service said no. Try again.")
        email = finish(provider, team.secret(), request.cookies.get(COOKIE), state, code)
        m = team.by_email(email)
        if m is None:
            raise SSOError(f"{email} isn't on this team. Ask your team's owner to add you with that email.")
        me, session = team.sign_in(m["id"], "with " + provider.title())
    except SSOError as e:
        r = RedirectResponse("/signin?e=" + _q(str(e)), 303)
        r.delete_cookie(COOKIE, path="/auth/")
        return r
    r = RedirectResponse("/deals", 303)
    r.delete_cookie(COOKIE, path="/auth/")
    _set_session(request, r, session)
    return r


def _q(s: str) -> str:
    from urllib.parse import quote

    return quote(s[:200])


@app.post("/api/team/signout")
def team_signout(request: Request) -> JSONResponse:
    _changing(request)
    team = _team_or_404()
    team.sign_out(request.cookies.get(TEAM_COOKIE))
    r = JSONResponse({"signed_out": True})
    r.delete_cookie(TEAM_COOKIE, path="/")
    return r


@app.get("/api/team")
def team_info(request: Request) -> JSONResponse:
    from .team import ROLES, can

    team = _team_or_404()
    me = _me(request)
    info = _team_call(team.info)
    from .alerts import configured as email_on
    from .sso import enabled

    return JSONResponse({**info, "me": me, "manage": can(me, "manage"), "roles": [{"key": k, "name": n} for k, n in ROLES],
                         "activity": _workspace().activity(limit=50), "share": _share_state(), "local": _desktop_here(request),
                         "sso": enabled(), "email_alerts": email_on()})


@app.get("/api/inbox")
def inbox_list(request: Request) -> JSONResponse:
    """What's for you: comments that @mention you and deals you were made lead on. Needs a team."""
    from .deals import inbox

    team = _team_or_404()
    me = _me(request)
    if me is None:
        raise HTTPException(401, "Sign in first.")
    return JSONResponse(inbox(_workspace().root, me["id"], team.inbox_seen(me["id"])))


@app.post("/api/inbox/seen")
def inbox_seen(request: Request) -> JSONResponse:
    _changing(request)
    team = _team_or_404()
    me = _me(request)
    if me is None:
        raise HTTPException(401, "Sign in first.")
    return JSONResponse({"seen_at": team.mark_seen(me["id"])})


@app.post("/api/team/invite")
def team_invite(request: Request, name: str = Form(""), role: str = Form("viewer"), email: str = Form("")) -> JSONResponse:
    _changing(request)
    me = _allow(request, "manage")
    team = _team_or_404()
    m, token = _team_call(lambda: team.invite(me, name, role, email))
    return JSONResponse({"member": m, "link": _link_url(request, token)})


@app.post("/api/team/members/{member_id}")
def team_role(request: Request, member_id: str, role: str = Form("")) -> JSONResponse:
    _changing(request)
    me = _allow(request, "manage")
    team = _team_or_404()
    return JSONResponse(_team_call(lambda: team.set_role(me, member_id, role)))


@app.post("/api/team/members/{member_id}/email")
def team_email(request: Request, member_id: str, email: str = Form("")) -> JSONResponse:
    _changing(request)
    me = _allow(request, "manage")
    team = _team_or_404()
    return JSONResponse(_team_call(lambda: team.set_email(me, member_id, email)))


@app.post("/api/team/members/{member_id}/link")
def team_link(request: Request, member_id: str) -> JSONResponse:
    _changing(request)
    me = _allow(request, "manage")
    team = _team_or_404()
    return JSONResponse({"link": _link_url(request, _team_call(lambda: team.new_link(me, member_id)))})


@app.post("/api/team/members/{member_id}/remove")
def team_remove(request: Request, member_id: str) -> JSONResponse:
    _changing(request)
    me = _allow(request, "manage")
    team = _team_or_404()
    if me and me.get("id") == member_id:
        raise HTTPException(422, "You can't remove yourself. Ask another owner, or use oyu-team remove.")
    _team_call(lambda: team.remove(me, member_id))
    return JSONResponse({"removed": member_id})


@app.get("/team", response_class=HTMLResponse)
def team_page() -> str:
    if _team() is None:
        return _page("""<h1>Team</h1><p class="lead">This workspace has no team yet. To share your saved deals with your firm, run the
app on one computer or server everyone can reach, then make the team from a command line on it:</p>
<pre>oyu-team --workspace YOUR-DEALS-FOLDER --url https://your-server init --owner "Your Name" --firm "Your Firm"</pre>
<p class="muted">It prints your sign-in link. After that you add people from this page. See docs/TEAMS.md.</p>""", "Team")
    return TEAM_PAGE.replace("{style}", APP_CSS).replace("{version}", __version__)


SIMPLE_PAGE = """<!doctype html><html lang="en"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<meta name="referrer" content="no-referrer"><title>{title} · Own Your Underwriting</title>
{style}</head><body><main class="app">
<div class="topbar"><a class="brand" href="/" style="margin:0"><span class="mark-icon" aria-hidden="true"></span>Own Your Underwriting</a><span></span></div>
{body}
<footer>Open source under AGPLv3, v{version}.</footer></main></body></html>"""


TEAM_PAGE = """<!doctype html><html lang="en"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>Team · Own Your Underwriting</title>
{style}<style>
.linkbox{display:flex;gap:8px;align-items:center} .linkbox input{flex:1;font-family:ui-monospace,Menlo,Consolas,monospace;font-size:13px}
.feed{list-style:none;padding:0;margin:0} .feed li{padding:8px 0;border-bottom:1px solid var(--line)} .feed small{color:var(--ink-2)}
button:disabled{opacity:.55;cursor:not-allowed}
</style></head><body><main class="app">
<div class="topbar"><a class="brand" href="/" style="margin:0"><span class="mark-icon" aria-hidden="true"></span>Own Your Underwriting</a><span><a href="/deals">Your team's deals</a> &middot; <a href="/">Underwrite files</a> &middot; <button type="button" class="link" id="signout">Sign out</button></span></div>
<h1 id="firm">Team</h1>
<p class="lead" id="me"></p>
<p class="muted">Owners invite people, change roles and delete deals. Editors save deals and versions and change stage, name, notes and lead.
Viewers see everything, download and compare, and comment. Everyone's changes show in the history with their name.</p>
<div class="table-scroll"><table id="members"></table></div>
<form class="card hidden" id="invite"><h2 style="margin:0">Add someone</h2>
<p class="muted" style="margin:0">You get a sign-in link to send them yourself (email, Teams, Slack). It works once, for 7 days. Links aren't emailed by the app.</p>
<div class="grid2"><label>Name<input type="text" name="name" required maxlength="80"></label>
<label>Work email <small>optional; for alerts and Google / Microsoft sign-in</small><input type="email" name="email" maxlength="80"></label></div>
<label>Role<select name="role" id="invite-role"></select></label>
<div class="actions" style="margin:0"><button type="submit">Add and make a link</button></div>
<div id="invite-status" class="muted"></div></form>
<div id="link-out" class="card hidden"><b id="link-for"></b><div class="linkbox"><input type="text" id="link" readonly><button type="button" class="secondary" id="copy">Copy</button></div>
<p class="muted" style="margin:0">Anyone who opens this link and presses Sign in becomes this person, so send it only to them.</p></div>
<div id="share" class="card hidden"><h2 style="margin:0">Let your team connect</h2><p class="muted" style="margin:0" id="share-text"></p>
<div class="actions" style="margin:0"><button type="button" id="share-btn"></button></div><div id="share-status" class="muted"></div></div>
<div id="ways" class="card hidden"><h2 style="margin:0">How people sign in</h2><ul style="margin:0;padding-left:20px" id="ways-list"></ul>
<p class="muted" style="margin:0">Google / Microsoft sign-in and email alerts are switched on by whoever runs the server; steps in docs/TEAMS.md.</p></div>
<h2>History</h2><p class="muted">The latest 50 changes across the team: deals saved, moved, renamed, commented on and deleted, and people added or removed.</p>
<ul class="feed" id="feed"></ul>
<footer>Open source under AGPLv3, v{version}.</footer></main>
<script>
const H = {'X-OYU-Deals': '1'};
const el = (tag, text, cls) => { const e = document.createElement(tag); if (text !== undefined && text !== null) e.textContent = text; if (cls) e.className = cls; return e; };
async function api(url, body) {
  const r = await fetch(url, body ? {method: 'POST', body, headers: H} : {});
  if (r.status === 401) { location.href = '/signin'; throw new Error('Sign in first.'); }
  if (!r.ok) { const t = await r.text(); let m = t; try { m = JSON.parse(t).detail } catch (e) {} throw new Error(m); }
  return r.json();
}
const when = s => s ? s.slice(0, 16).replace('T', ' ') + ' UTC' : '';
function showLink(name, link) {
  document.getElementById('link-for').textContent = `Sign-in link for ${name}`; document.getElementById('link').value = link;
  const o = document.getElementById('link-out'); o.classList.remove('hidden'); o.scrollIntoView({behavior: 'smooth'});
}
document.getElementById('copy').onclick = async () => { const i = document.getElementById('link'); i.select(); try { await navigator.clipboard.writeText(i.value); } catch (e) { document.execCommand('copy'); } };
async function load() {
  const d = await api('/api/team');
  document.getElementById('firm').textContent = d.firm ? d.firm + ' team' : 'Team';
  document.getElementById('me').textContent = d.me ? `You're signed in as ${d.me.name} (${d.me.role_name.toLowerCase()}).` : '';
  const t = document.getElementById('members'); t.replaceChildren();
  const h = el('tr'); ['Name', 'Email', 'Role', 'Status', ...(d.manage ? [''] : [])].forEach(x => h.append(el('th', x))); t.append(h);
  d.members.forEach(m => {
    const tr = el('tr'), ec = el('td', m.email || ''); tr.append(el('td', m.name + (d.me && m.id === d.me.id ? ' (you)' : '')), ec);
    if (d.manage) { const eb = el('button', m.email ? 'Edit' : 'Add email', 'link'); eb.type = 'button';
      eb.onclick = async () => { const v = prompt(`Work email for ${m.name} (for alerts and Google / Microsoft sign-in). Leave blank to clear.`, m.email || ''); if (v === null) return;
        try { await api(`/api/team/members/${m.id}/email`, (() => { const f = new FormData(); f.append('email', v); return f; })()); } catch (e) { alert(e.message); } load(); };
      ec.append(document.createTextNode(' '), eb); }
    const rc = el('td');
    if (d.manage) { const s = document.createElement('select'); d.roles.forEach(r => { const o = el('option', r.name); o.value = r.key; s.append(o); }); s.value = m.role;
      s.onchange = async () => { try { await api(`/api/team/members/${m.id}`, (() => { const f = new FormData(); f.append('role', s.value); return f; })()); } catch (e) { alert(e.message); } load(); }; rc.append(s); }
    else rc.textContent = m.role_name;
    tr.append(rc, el('td', m.joined ? `Last seen ${when(m.last_seen)}` : 'Hasn\\'t signed in yet'));
    if (d.manage) { const c = el('td'); const lk = el('button', 'New sign-in link', 'secondary'); lk.type = 'button';
      lk.onclick = async () => { try { const r = await api(`/api/team/members/${m.id}/link`, new FormData()); showLink(m.name, r.link); } catch (e) { alert(e.message); } };
      const rm = el('button', 'Remove', 'secondary'); rm.type = 'button'; rm.disabled = !!(d.me && m.id === d.me.id);
      rm.onclick = async () => { if (!confirm(`Remove ${m.name} from the team? They're signed out at once. Their comments and history stay.`)) return;
        try { await api(`/api/team/members/${m.id}/remove`, new FormData()); } catch (e) { alert(e.message); } load(); };
      c.append(lk, document.createTextNode(' '), rm); tr.append(c); }
    t.append(tr);
  });
  const inv = document.getElementById('invite'); inv.classList.toggle('hidden', !d.manage);
  const rs = document.getElementById('invite-role'); if (!rs.options.length) { d.roles.forEach(r => { const o = el('option', r.name); o.value = r.key; rs.append(o); }); rs.value = 'viewer'; }
  const sh = d.share || {}, sc = document.getElementById('share'); sc.classList.toggle('hidden', !(d.manage && d.local && sh.desktop));
  if (d.manage && d.local && sh.desktop) {
    const t = document.getElementById('share-text'), b = document.getElementById('share-btn');
    if (sh.sharing_now) t.textContent = `Shared on your office network. Teammates open ${sh.address || 'the address of this computer'} (this computer must be on, with the app running). Sign-in links you make use that address.`;
    else if (sh.share_saved) t.textContent = 'Set to share. Close the app and start it again to share it on your network. When Windows asks, allow it on private networks only.';
    else t.textContent = 'Right now only this computer can open the app. Share it on your office network so teammates can sign in from their own computers. This computer stays the one that holds the deals, so it must be on while they work. Use it on a trusted office network, not public Wi-Fi.';
    b.textContent = sh.share_saved ? 'Stop sharing on the network' : 'Share on my office network';
    b.onclick = async () => { const f = new FormData(); f.append('on', sh.share_saved ? '' : '1');
      try { const r = await api('/api/team/share', f); document.getElementById('share-status').textContent = r.share_saved ? 'Saved. Restart the app to start sharing.' : 'Saved. Restart the app to stop sharing.'; } catch (e) { alert(e.message); } load(); };
  }
  const wl = document.getElementById('ways-list'); wl.replaceChildren(el('li', 'One-time sign-in links (always on)'));
  wl.append(el('li', d.sso.length ? `Sign in with ${d.sso.map(x => x === 'google' ? 'Google' : 'Microsoft').join(' or ')}: on (people need their work email on this page)` : 'Sign in with Google or Microsoft: off'));
  wl.append(el('li', d.email_alerts ? 'Email alerts for @mentions and new leads: on (people need an email on this page)' : 'Email alerts: off (the For you list on the deals page still shows mentions)'));
  document.getElementById('ways').classList.toggle('hidden', !d.manage);
  const f = document.getElementById('feed'); f.replaceChildren();
  if (!d.activity.length) f.append(el('li', 'Nothing yet.'));
  d.activity.forEach(a => { const li = el('li'); li.append(el('b', a.who || 'Someone (before the team)'), document.createTextNode(' ' + a.detail + (a.deal_name ? ` (${a.deal_name})` : '') + ' '), el('small', when(a.at))); f.append(li); });
}
document.getElementById('invite').addEventListener('submit', async e => {
  e.preventDefault(); const st = document.getElementById('invite-status'); st.textContent = 'Adding...';
  try { const r = await api('/api/team/invite', new FormData(e.target)); st.textContent = `Added ${r.member.name}.`; e.target.reset(); document.getElementById('invite-role').value = 'viewer'; showLink(r.member.name, r.link); load(); }
  catch (err) { st.textContent = err.message; }
});
document.getElementById('signout').onclick = async () => { await api('/api/team/signout', new FormData()); location.href = '/signin'; };
load().catch(err => { document.getElementById('me').textContent = err.message; });
</script></body></html>"""


DEALS_PAGE = """<!doctype html><html lang="en"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>Deals · Own Your Underwriting</title>
{style}<style>
.stages{display:grid;grid-template-columns:repeat(auto-fit,minmax(130px,1fr));gap:10px;margin:0 0 8px}
.stage{background:var(--surface);border:1px solid var(--line);border-radius:12px;padding:10px 12px;cursor:pointer;text-align:left;font-weight:400;min-height:0}
.stage:hover{background:var(--teal-tint)} .stage.on{border:2px solid var(--teal);background:var(--teal-tint)}
.stage span{display:block;font-size:13px;color:var(--ink-2)} .stage b{display:block;font-size:22px}
td.name{min-width:220px} td.name b{display:block} td.name small{display:block} tr.main td{border-bottom:0} tr.sub td{padding-top:0}
td [data-ref]{cursor:help;border-bottom:1px dotted var(--field)}
.mode{display:inline-block;background:var(--teal);color:#fff;border-radius:999px;padding:3px 10px;font-size:13px;font-weight:700}
details.deal{margin:6px 0} details.deal summary{cursor:pointer;color:var(--teal);font-weight:650}
.vers td,.vers th{font-size:13px;padding:6px 8px}
button:disabled{opacity:.55;cursor:not-allowed} button:disabled:hover{background:var(--gold)}
.comments{list-style:none;padding:0;margin:8px 0} .comments li{padding:8px 10px;background:var(--surface);border:1px solid var(--line);border-radius:10px;margin:6px 0;white-space:pre-wrap}
.comments small,.feed small{color:var(--ink-2)} .feed{list-style:none;padding:0;margin:0} .feed li{padding:6px 0;border-bottom:1px solid var(--line);font-size:14px}
.deal-body{max-width:min(980px,calc(100vw - 72px))} .deal-grid{display:grid;grid-template-columns:repeat(auto-fit,minmax(280px,1fr));gap:16px} .deal-grid h3{margin:8px 0 4px;font-size:15px}
</style></head><body><main class="app">
<div class="topbar"><a class="brand" href="/" style="margin:0"><span class="mark-icon" aria-hidden="true"></span>Own Your Underwriting</a><span id="who"><span class="mode">Workspace on</span> <a href="/">Underwrite files</a></span></div>
<h1 id="title">Your deals</h1>
<p class="lead" id="lead">Every deal you saved, by stage. Numbers are read from each deal's saved workbook (Deal Summary, by row label) and keep
their cell: hover a number to see it. A dash means that cell is blank in the workbook. Saved in <code>{folder}</code> on this computer.</p>
<div class="stages" id="stages"></div>
<div id="inbox" class="card hidden"><div style="display:flex;justify-content:space-between;align-items:center;gap:12px"><h2 style="margin:0">For you</h2>
<button type="button" class="secondary" id="inbox-seen">Mark all read</button></div>
<p class="muted" style="margin:0">Comments that mention you and deals you were made lead on. New ones are marked.</p><ul class="feed" id="inbox-list"></ul></div>
<p class="muted" id="rollup"></p>
<label class="hidden" id="mine-wrap" style="display:inline-flex;gap:6px;align-items:center;font-weight:400"><input type="checkbox" id="mine"> Only deals I lead</label>
<div class="table-scroll"><table id="deals"></table></div>
<div class="actions"><button type="button" id="compare-btn" disabled>Compare selected</button><a href="/api/deals.csv"><button type="button" class="secondary">Download pipeline (.csv)</button></a></div>
<div id="compare-out" class="hidden"><h2>Side by side</h2>
<p class="muted">Each deal's latest saved version. Hover a number to see its cell. A dash means that cell is blank in that workbook.</p>
<div class="table-scroll"><table id="compare"></table></div>
<div class="actions"><a id="compare-csv" href="#"><button type="button" class="secondary">Download comparison (.csv)</button></a><button type="button" class="secondary" id="compare-close">Close</button></div></div>
<form class="card" id="add"><h2 style="margin:0">Save a deal</h2>
<p class="muted" style="margin:0">Pick a workbook this tool made, after you filled in the yellow cells in Excel and saved it. To update a deal, pick it
under "New version of": the old version is kept and you can download it any time.</p>
<label>Finished workbook <small>.xlsx made by this tool, saved in Excel</small><input type="file" name="model" accept=".xlsx" required></label>
<div class="grid2"><label>Deal name <small>optional; blank = the property name printed in the files</small><input type="text" name="name"></label>
<label>New version of <small>optional</small><select name="deal_id" id="add-deal"><option value="">-- a new deal --</option></select></label></div>
<label>Stage <small>a new deal starts at Screening unless you pick another; a new version keeps its stage unless you pick one</small><select name="stage" id="add-stage"><option value="">-- default --</option></select></label>
<div class="actions" style="margin:0"><button type="submit">Save deal</button></div><div id="add-status" class="muted"></div></form>
<form class="card hidden" id="make-team"><h2 style="margin:0">Share these deals with your team</h2>
<p class="muted" style="margin:0">Make a team: you become its owner, then add people on the Team page. Each person signs in with a link you send them,
and sees only what their role allows (owner, editor, viewer). You can then let them connect over your office network.</p>
<div class="grid2"><label>Your name<input type="text" name="owner" required maxlength="80"></label>
<label>Firm name <small>optional</small><input type="text" name="firm" maxlength="80"></label></div>
<label>Your work email <small>optional; for alerts and Google / Microsoft sign-in</small><input type="email" name="email" maxlength="80"></label>
<div class="actions" style="margin:0"><button type="submit">Make the team</button></div><div id="make-team-status" class="muted"></div></form>
<div id="feed-wrap" class="hidden"><h2>Recent activity</h2><p class="muted">The latest 20 changes. Everything is on the <a href="/team">Team</a> page.</p><ul class="feed" id="feed"></ul></div>
<footer>Saved deals hold only the workbooks you chose to save, in the folder above, never your rent roll, T-12 or OM files.
Delete is real: the deal and every saved version are removed from the folder.<span id="off-wrap" class="hidden"> <button type="button" class="link" id="turn-off">Turn saved deals off</button> (your deals stay in the folder).</span> Open source under AGPLv3, v{version}.</footer></main>
<script>
const H = {'X-OYU-Deals': '1'};
const el = (tag, text, cls) => { const e = document.createElement(tag); if (text !== undefined && text !== null) e.textContent = text; if (cls) e.className = cls; return e; };
let data = null, filter = '';
const picked = new Set();
const MAX_COMPARE = 4;
async function api(url, body) {
  const r = await fetch(url, body ? {method: 'POST', body, headers: H} : {});
  if (r.status === 401) { location.href = '/signin'; throw new Error('Sign in first.'); }
  if (!r.ok) { const t = await r.text(); let m = t; try { m = JSON.parse(t).detail } catch (e) {} throw new Error(m); }
  return r.json();
}
const fig = (d, k) => ((d.latest || {}).figs || {})[k] || null;
function cell(f, cls) {
  const td = el('td', null, cls || 'num');
  if (!f) { td.textContent = '\\u2014'; return td; }
  const s = el('span', f.text); if (f.ref) { s.dataset.ref = f.ref; s.title = f.label + ': ' + f.ref; }
  td.append(s); return td;
}
async function load() { data = await api('/api/deals'); draw(); }
const can = a => data.can.includes(a);
const when = s => s ? s.slice(0, 16).replace('T', ' ') + ' UTC' : '';
const whoName = w => w || (data.team ? 'Someone (before the team)' : 'You');
const form = obj => { const f = new FormData(); Object.entries(obj).forEach(([k, v]) => f.append(k, v)); return f; };
async function act(fn) { try { await fn(); } catch (e) { alert(e.message); } load(); }
function feedItems(list, withDeal) {
  const ul = el('ul', null, 'feed');
  if (!list.length) ul.append(el('li', 'Nothing yet.'));
  list.forEach(a => { const li = el('li'); li.append(el('b', whoName(a.who)), document.createTextNode(' ' + a.detail + (withDeal && a.deal_name ? ` (${a.deal_name})` : '') + ' '), el('small', when(a.at))); ul.append(li); });
  return ul;
}
function header() {
  const w = document.getElementById('who'); if (!data.me) return;
  w.replaceChildren(el('span', `${data.me.name} (${data.me.role_name.toLowerCase()})`, 'muted'), document.createTextNode(' \u00b7 '));
  [['For you', '#inbox', 'team-link'], ['Team', '/team'], ['Underwrite files', '/']].forEach(([t, h, id]) => { const a = el('a', t); a.href = h; if (id) a.id = id; w.append(a, document.createTextNode(' \u00b7 ')); });
  const so = el('button', 'Sign out', 'link'); so.type = 'button'; so.onclick = async () => { await api('/api/team/signout', new FormData()); location.href = '/signin'; }; w.append(so);
  document.getElementById('title').textContent = (data.team.firm ? data.team.firm + ': ' : '') + 'team deals';
  const ld = document.getElementById('lead'); if (!ld.dataset.done) { ld.dataset.done = '1';
    ld.firstChild.textContent = ld.firstChild.textContent.replace('Every deal you saved', 'Every deal your team saved');
    ld.lastChild.textContent = ld.lastChild.textContent.replace('on this computer', 'on this server'); }
}
function draw() {
  header();
  const st = document.getElementById('stages'); st.replaceChildren();
  const all = el('button', null, 'stage' + (filter ? '' : ' on')); all.type = 'button'; all.append(el('span', 'All deals'), el('b', String(data.rollup.total))); all.onclick = () => { filter = ''; draw(); }; st.append(all);
  data.stages.forEach(s => { const b = el('button', null, 'stage' + (filter === s.key ? ' on' : '')); b.type = 'button';
    b.append(el('span', s.name), el('b', String(data.rollup.by_stage[s.key] || 0))); b.onclick = () => { filter = s.key; draw(); }; st.append(b); });
  const ru = data.rollup, money = v => '$' + Math.round(v).toLocaleString('en-US');
  document.getElementById('rollup').textContent = ru.active ? `Active (Screening to Under contract): ${ru.active} deal(s), ${Math.round(ru.units).toLocaleString('en-US')} units` +
    (ru.units_blank ? ` (+${ru.units_blank} with no unit count)` : '') + (ru.price_blank >= ru.active ? ', no price typed yet' : `, ${money(ru.price)} in price` + (ru.price_blank ? ` (${ru.price_blank} with no price yet)` : '')) +
    '. Sums of each deal\\'s saved Units and Price lines.' : '';
  const t = document.getElementById('deals'); t.replaceChildren();
  const first = data.deals.find(d => d.latest) || null;
  const labels = data.columns.map(k => { const f = first && fig(first, k); return f ? f.label : k; });
  const h = el('tr'); ['Compare', 'Deal', 'Stage', ...labels, ''].forEach(x => h.append(el('th', x))); t.append(h);
  [...picked].forEach(id => { if (!data.deals.some(d => d.id === id)) picked.delete(id); });
  const mine = data.me && document.getElementById('mine').checked;
  const rows = data.deals.filter(d => (!filter || d.stage === filter) && (!mine || d.lead === data.me.id));
  if (!rows.length) { const tr = el('tr'); const td = el('td', data.deals.length ? 'No deals at this stage.' : 'No saved deals yet. Save one below, or press "Save to my deals" after a review.'); td.colSpan = labels.length + 4; tr.append(td); t.append(tr); }
  rows.forEach(d => {
    const tr = el('tr', null, 'main'), n = el('td', null, 'name'); n.append(el('b', d.name), el('small', `v${d.latest ? d.latest.n : 0}, saved ${(d.updated_at || '').slice(0, 10)}` +
      (d.latest && d.latest.saved_by ? ` by ${d.latest.saved_by}` : '') + (data.team ? (d.lead_name ? ` \u00b7 Lead: ${d.lead_name}` : ' \u00b7 No lead') : '') +
      (d.comments.length ? ` \u00b7 ${d.comments.length} comment${d.comments.length > 1 ? 's' : ''}` : ''), 'muted'));
    const det = document.createElement('details'); det.className = 'deal'; det.open = openDeals.has(d.id);
    det.append(el('summary', data.team ? 'Versions, notes, comments and history' : 'Versions, notes and history'));
    det.ontoggle = () => { if (det.open) { openDeals.add(d.id); loadHistory(d, hist); } else openDeals.delete(d.id); };
    const vt = el('table', null, 'vers'); const vh = el('tr'); ['Version', 'Saved', 'From file', ''].forEach(x => vh.append(el('th', x))); vt.append(vh);
    d.versions.slice().reverse().forEach(v => { const r = el('tr'); const a = el('a', 'Download'); a.href = `/api/deals/${d.id}/workbook?v=${v.n}`;
      const c = el('td'); c.append(a); r.append(el('td', 'v' + v.n), el('td', when(v.saved_at) + (v.saved_by ? ` by ${v.saved_by}` : '')), el('td', v.source_name), c); vt.append(r); });
    const notes = document.createElement('textarea'); notes.value = d.notes || ''; notes.rows = 3; notes.style.width = '100%';
    notes.placeholder = data.team ? 'Notes (shared with the team; kept with the deal)' : 'Notes (yours; kept with the deal)'; notes.readOnly = !can('edit');
    const acts = el('div', null, 'actions');
    if (can('edit')) { const save = el('button', 'Save notes', 'secondary'); save.type = 'button'; save.onclick = () => act(() => api(`/api/deals/${d.id}`, form({notes: notes.value}))); acts.append(save); }
    if (can('delete')) { const del = el('button', 'Delete deal', 'secondary'); del.type = 'button'; del.onclick = async () => {
      if (!confirm(`Delete ${d.name} and all ${d.versions.length} saved version(s)? This can't be undone.`)) return; act(() => api(`/api/deals/${d.id}/delete`, new FormData())); }; acts.append(del); }
    const body = el('div', null, 'deal-body'); det.append(body); body.append(vt, notes, acts);
    const grid = el('div', null, 'deal-grid'), left = el('div'), right = el('div'), hist = el('div');
    if (data.team) {
      left.append(el('h3', 'Lead'));
      const ls = document.createElement('select'); ls.append(Object.assign(el('option', 'Nobody yet'), {value: ''}));
      data.team.members.forEach(m => ls.append(Object.assign(el('option', m.name), {value: m.id}))); ls.value = d.lead || ''; ls.disabled = !can('edit');
      ls.onchange = () => act(() => api(`/api/deals/${d.id}`, form({lead: ls.value}))); left.append(ls);
      left.append(el('h3', 'Comments'));
      const ul = el('ul', null, 'comments');
      if (!d.comments.length) ul.append(el('li', 'No comments yet.'));
      d.comments.forEach(c => { const li = el('li'); li.append(el('b', whoName(c.who)), el('small', ' ' + when(c.at)), document.createElement('br'), document.createTextNode(c.text));
        if (can('manage') || (data.me && c.who_id === data.me.id)) { const x = el('button', 'Delete', 'link'); x.type = 'button';
          x.onclick = () => { if (confirm('Delete this comment?')) act(() => api(`/api/deals/${d.id}/comments/${c.id}/delete`, new FormData())); }; li.append(document.createTextNode(' '), x); }
        ul.append(li); });
      const box = document.createElement('textarea'); box.rows = 2; box.style.width = '100%'; box.placeholder = 'Add a comment. Type @ and a name (like @' + ((data.team.members.find(m => !data.me || m.id !== data.me.id) || data.team.members[0]).name.split(' ')[0]) + ') to alert someone'; box.maxLength = 2000;
      const post = el('button', 'Comment', 'secondary'); post.type = 'button';
      post.onclick = () => { if (box.value.trim()) act(() => api(`/api/deals/${d.id}/comments`, form({text: box.value}))); };
      const pa = el('div', null, 'actions'); pa.append(post); left.append(ul, box, pa);
    }
    right.append(el('h3', 'History'), hist); hist.append(el('p', 'Loading...', 'muted'));
    if (data.team) { grid.append(left, right); body.append(grid); } else body.append(right);
    if (det.open) loadHistory(d, hist);
    const sub = el('tr', null, 'sub'), sd = el('td'); sd.colSpan = labels.length + 4; sd.append(det); sub.append(sd);
    const sel = document.createElement('select'); data.stages.forEach(s => { const o = el('option', s.name); o.value = s.key; sel.append(o); }); sel.value = d.stage;
    sel.disabled = !can('edit'); sel.onchange = () => act(() => api(`/api/deals/${d.id}`, form({stage: sel.value})));
    const sc = el('td'); sc.append(sel);
    const dl = el('td'); const a = el('a', 'Workbook'); a.href = `/api/deals/${d.id}/workbook`; dl.append(a);
    const pc = el('td'), box = document.createElement('input'); box.type = 'checkbox'; box.checked = picked.has(d.id);
    box.setAttribute('aria-label', 'Compare ' + d.name);
    box.onchange = () => { if (box.checked) { if (picked.size >= MAX_COMPARE) { box.checked = false; alert(`Compare up to ${MAX_COMPARE} deals at a time.`); return; } picked.add(d.id); } else picked.delete(d.id); pickState(); };
    pc.append(box);
    tr.append(pc, n, sc, ...data.columns.map(k => cell(fig(d, k), k === 'flags' ? '' : 'num')), dl); t.append(tr, sub);
  });
  const ad = document.getElementById('add-deal'), keep = ad.value; ad.replaceChildren(el('option', '-- a new deal --')); ad.firstChild.value = '';
  data.deals.forEach(d => { const o = el('option', d.name); o.value = d.id; ad.append(o); }); ad.value = keep;
  pickState();
  document.getElementById('off-wrap').classList.toggle('hidden', !data.desktop || !can('manage'));
  document.getElementById('add').classList.toggle('hidden', !can('edit'));
  document.getElementById('mine-wrap').classList.toggle('hidden', !data.me);
  const fw = document.getElementById('feed-wrap'); fw.classList.toggle('hidden', !data.team);
  document.getElementById('make-team').classList.toggle('hidden', !data.can_make_team);
  if (data.me) loadInbox();
  if (data.team) document.getElementById('feed').replaceWith(Object.assign(feedItems(data.activity, true), {id: 'feed'}));
  const as = document.getElementById('add-stage'); if (as.options.length === 1) data.stages.forEach(s => { const o = el('option', s.name); o.value = s.key; as.append(o); });
}
document.getElementById('add').addEventListener('submit', async e => {
  e.preventDefault(); const st = document.getElementById('add-status'); st.textContent = 'Saving...';
  try { const d = await api('/api/deals', new FormData(e.target)); st.textContent = `Saved ${d.name}, version ${d.latest.n}.`; e.target.reset(); load(); }
  catch (err) { st.textContent = err.message; }
});
const openDeals = new Set();
async function loadInbox() {
  const box = document.getElementById('inbox'); let r;
  try { r = await api('/api/inbox'); } catch (e) { return; }
  box.classList.toggle('hidden', !r.items.length);
  const ul = document.getElementById('inbox-list'); ul.replaceChildren();
  r.items.slice(0, 10).forEach((a, i) => { const li = el('li'); if (i < r.unread) li.append(el('span', 'New ', 'mode'), document.createTextNode(' '));
    li.append(el('b', whoName(a.who)), document.createTextNode(a.what === 'comment' ? ` mentioned you on ${a.deal_name}: ` : ` made you the lead on ${a.deal_name} `));
    if (a.what === 'comment') li.append(el('q', a.text || ''), document.createTextNode(' '));
    li.append(el('small', when(a.at))); ul.append(li); });
  const t = document.getElementById('team-link'); if (t) t.textContent = r.unread ? `For you (${r.unread})` : 'For you';
}
document.getElementById('inbox-seen').onclick = async () => { await api('/api/inbox/seen', new FormData()); loadInbox(); };
document.getElementById('make-team').addEventListener('submit', async e => {
  e.preventDefault(); const st = document.getElementById('make-team-status'); st.textContent = 'Making the team...';
  try { await api('/api/team/create', new FormData(e.target)); location.href = '/team'; } catch (err) { st.textContent = err.message; }
});
async function loadHistory(d, box) {
  try { const r = await api(`/api/deals/${d.id}/activity`); box.replaceChildren(feedItems(r.activity, false)); }
  catch (e) { box.replaceChildren(el('p', e.message, 'muted')); }
}
document.getElementById('mine').onchange = () => draw();
function pickState() {
  const b = document.getElementById('compare-btn'); b.disabled = picked.size < 2;
  b.textContent = picked.size >= 2 ? `Compare ${picked.size} deals` : 'Compare selected (pick 2 to 4)';
}
const q = () => [...picked].map(id => 'ids=' + encodeURIComponent(id)).join('&');
document.getElementById('compare-btn').onclick = async () => {
  const c = await api('/api/deals/compare?' + q()), t = document.getElementById('compare'); t.replaceChildren();
  const h = el('tr'); h.append(el('th', 'Line')); c.deals.forEach(d => h.append(el('th', `${d.name} (v${d.version}, ${d.stage_name})`))); t.append(h);
  c.rows.forEach(r => { const tr = el('tr'); tr.append(el('td', r.label)); r.cells.forEach(f => tr.append(cell(f, r.key === 'flags' ? '' : 'num'))); t.append(tr); });
  document.getElementById('compare-csv').href = '/api/deals/compare.csv?' + q();
  const o = document.getElementById('compare-out'); o.classList.remove('hidden'); o.scrollIntoView({behavior: 'smooth'});
};
document.getElementById('compare-close').onclick = () => document.getElementById('compare-out').classList.add('hidden');
document.getElementById('turn-off').onclick = async () => {
  if (!confirm('Turn saved deals off? Nothing is deleted: your deals stay in the folder, and turning it back on shows them again.')) return;
  await api('/api/workspace/off', new FormData()); location.href = '/';
};
load().catch(err => { document.getElementById('rollup').textContent = err.message; });
</script></body></html>"""


SETUP_PAGE = """<!doctype html><html lang="en"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>Saved deals · Own Your Underwriting</title>
{style}</head><body><main class="app">
<div class="topbar"><a class="brand" href="/" style="margin:0"><span class="mark-icon" aria-hidden="true"></span>Own Your Underwriting</a><span><a href="/">Underwrite files</a></span></div>
<h1>Save deals on this computer</h1>
<p class="lead">Right now nothing is saved: your files are read in memory and forgotten when you close the app. Turn on saved deals to
keep the workbooks you choose, track each deal by stage, keep versions and compare deals side by side.</p>
<form class="card" id="on">
<ul style="margin:0;padding-left:20px">
<li>Only the finished workbooks you choose to save are kept, never your rent roll, T-12 or OM files.</li>
<li>They stay in the folder below, on this computer. Nothing is sent anywhere.</li>
<li>Turn it off any time from the deals page. Your deals stay in the folder until you delete them.</li>
</ul>
<label>Folder <small>a full path; it's made if it isn't there</small><input type="text" name="folder" value="{folder}" autocomplete="off" spellcheck="false"></label>
<div class="actions" style="margin:0"><button type="submit">Turn on saved deals</button><a href="/"><button type="button" class="secondary">Not now</button></a></div>
<div id="on-status" class="muted"></div></form>
<footer>Open source under AGPLv3, v{version}.</footer></main>
<script>
document.getElementById('on').addEventListener('submit', async e => {
  e.preventDefault(); const st = document.getElementById('on-status'); st.textContent = 'Turning on...';
  const r = await fetch('/api/workspace', {method: 'POST', body: new FormData(e.target), headers: {'X-OYU-Deals': '1'}});
  if (!r.ok) { const t = await r.text(); let m = t; try { m = JSON.parse(t).detail } catch (x) {} st.textContent = m; return; }
  location.href = '/deals';
});
</script></body></html>"""


# ---------------------------------------------------------------- portfolio (self-host only)


async def _portfolio(rent_rolls: list[UploadFile], t12s: list[UploadFile], as_of: str | None, mapping: UploadFile | None,
                     thresholds: UploadFile | None, name: str | None):
    from .coa import DEFAULT_MAPPING, load_mapping
    from .portfolio import process_portfolio

    files = [f for f in (rent_rolls or []) + (t12s or []) if f is not None and f.filename]
    if len(files) > MAX_PORTFOLIO_FILES:
        raise HTTPException(422, f"Up to {MAX_PORTFOLIO_FILES} files at once. A file can hold several properties.")
    rr = [x for x in [await _read(f) for f in rent_rolls or []] if x]
    tt = [x for x in [await _read(f) for f in t12s or []] if x]
    mf = await _read(mapping)
    thf = await _read(thresholds)
    try:
        m = load_mapping(mf[0], mf[1]) if mf else DEFAULT_MAPPING
        th = load_thresholds(thf[0]) if thf else None
        return process_portfolio(rent_rolls=rr, t12s=tt, as_of=date.fromisoformat(as_of) if as_of else None, mapping=m, thresholds=th,
                                 name=(name or "")[:120])
    except ValueError as e:
        raise HTTPException(422, str(e)) from e


@app.get("/portfolio", response_class=HTMLResponse)
def portfolio_page() -> str:
    from .deals import workspace_from_env

    on = workspace_from_env() is not None
    return (PORTFOLIO_PAGE.replace("{style}", APP_CSS).replace("{version}", __version__)
            .replace("{save_deal}", '<button class="secondary" id="save-deal" type="button">Save to my deals</button>' if on else ""))


@app.post("/api/portfolio/review")
async def portfolio_review(rent_roll: list[UploadFile] = File(default=[]), t12: list[UploadFile] = File(default=[]),
                           as_of: str | None = Form(None), mapping: UploadFile | None = File(None),
                           thresholds: UploadFile | None = File(None), name: str | None = Form(None)) -> JSONResponse:
    """What the files hold, before the download: each property, where its rows came from, its headline numbers and the flags."""
    pf = await _portfolio(rent_roll, t12, as_of, mapping, thresholds, name)
    props = []
    for p in pf.properties:
        mv = {m.name: m.value for _, m in p.report.metrics}
        noi = next((v for k, v in mv.items() if k.startswith("NOI (T-") and "T-3" not in k), None)
        props.append({"name": p.name, "rent_roll": p.rr_from, "t12": p.t12_from, "units": mv.get("Total units"),
                      "occupancy": mv.get("Physical occupancy"), "noi": noi,
                      "errors": sum(f.severity == "error" for f in p.report.flags), "warnings": sum(f.severity == "warning" for f in p.report.flags)})
    flags = [{"property": prop, "severity": f.severity, "message": f.message, "ref": f.ref} for prop, f in pf.all_flags if f.severity != "info"]
    flags += [{"property": "Portfolio", "severity": f.severity, "message": f.message, "ref": f.ref} for f in pf.flags if f.severity == "info"]
    return JSONResponse({"properties": props, "flags": flags, "errors": len(pf.errors)})


@app.post("/api/portfolio")
async def portfolio_download(rent_roll: list[UploadFile] = File(default=[]), t12: list[UploadFile] = File(default=[]),
                             as_of: str | None = Form(None), mapping: UploadFile | None = File(None),
                             thresholds: UploadFile | None = File(None), name: str | None = Form(None)) -> Response:
    """A zip: the portfolio workbook, and each property's own workbook under properties/. Nothing is kept."""
    from .portfolio_cli import portfolio_zip

    pf = await _portfolio(rent_roll, t12, as_of, mapping, thresholds, name)
    data, fname = portfolio_zip(pf)
    return Response(data, media_type="application/zip", headers={"Content-Disposition": f'attachment; filename="{fname}"'})


@app.post("/api/deals/from-portfolio")
async def deals_save_from_portfolio(request: Request, rent_roll: list[UploadFile] = File(default=[]), t12: list[UploadFile] = File(default=[]),
                                    as_of: str | None = Form(None), mapping: UploadFile | None = File(None),
                                    thresholds: UploadFile | None = File(None), name: str | None = Form(None)) -> JSONResponse:
    """Save the portfolio workbook these files make as a new Screening deal (the workbook only, never the files)."""
    from .portfolio_book import to_portfolio_workbook

    _changing(request)
    me = _allow(request, "edit")
    ws = _workspace()
    pf = await _portfolio(rent_roll, t12, as_of, mapping, thresholds, name)
    data = to_portfolio_workbook(pf)
    return JSONResponse(_deal_call(lambda: ws.save(data, "portfolio underwriting.xlsx", name=name or None, stage="screening", actor=me)))


PORTFOLIO_PAGE = """<!doctype html><html lang="en"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>Portfolio · Own Your Underwriting</title>
{style}</head><body><main class="app">
<div class="topbar"><a class="brand" href="/" style="margin:0"><span class="mark-icon" aria-hidden="true"></span>Own Your Underwriting</a><span><a href="/">One property</a></span></div>
<h1>Underwrite a portfolio</h1>
<p class="lead">Several properties bought together. Add every rent roll and T-12: one file per property, or a file that holds several
(a multi-property export with a heading or a Property column for each, or one sheet per property). Each rent roll is paired with its
T-12 by the property name the files print. You get one portfolio workbook (each property side by side, the totals, the price and loan
split across them, and a combined pro forma) plus each property's own full workbook.</p>
<form id="f" action="/api/portfolio" method="post" enctype="multipart/form-data">
<label>Rent rolls <small>.xlsx, .csv or PDF; pick several at once</small><input type="file" name="rent_roll" multiple accept=".xlsx,.csv,.pdf"></label>
<label>T-12s <small>.xlsx, .csv or PDF; pick several at once</small><input type="file" name="t12" multiple accept=".xlsx,.csv,.pdf"></label>
<label>Portfolio name <small>optional; blank = the property names as the files print them</small><input type="text" name="name" maxlength="120"></label>
<details class="more"><summary>Options: as-of date, your mapping file, your thresholds</summary><div class="stack">
<label>Rent roll as-of date <small>optional; if blank, the date printed on each rent roll is used</small><input type="date" name="as_of"></label>
<label>Your mapping file <small>optional .csv</small><input type="file" name="mapping" accept=".csv"></label>
<label>Your thresholds file <small>optional .csv</small><input type="file" name="thresholds" accept=".csv"></label>
</div></details>
<div class="actions"><button type="button" id="review-btn">Review</button><button type="submit" class="secondary">Download workbooks (.zip)</button>{save_deal}</div>
</form>
<div id="status" class="muted"></div>
<div id="out" class="hidden">
<h2>Properties</h2><p class="muted">Check each rent roll found its T-12. A property with only one of the two is flagged below.</p>
<div class="table-scroll"><table id="props"></table></div>
<h2>Flags</h2><p class="muted">Errors mean a number can't be trusted yet (for example, a file's grand total that doesn't match its properties). Warnings need a human look.</p>
<div class="table-scroll"><table id="flags"></table></div>
</div>
<footer>Files are read in memory and never kept. Open source under AGPLv3, v{version}.</footer></main>
<script>
const el = (tag, text, cls) => { const e = document.createElement(tag); if (text !== undefined && text !== null) e.textContent = text; if (cls) e.className = cls; return e; };
const f = document.getElementById('f'), st = document.getElementById('status');
const money = v => v === null || v === undefined ? '-' : '$' + Math.round(v).toLocaleString();
const row = (cells, head) => { const tr = el('tr'); cells.forEach(c => tr.append(el(head ? 'th' : 'td', c))); return tr; };
async function send(url, headers) {
  st.textContent = 'Reading the files...';
  const r = await fetch(url, {method: 'POST', body: new FormData(f), headers: headers || {}});
  if (!r.ok) { const t = await r.text(); let m = t; try { m = JSON.parse(t).detail } catch (e) {} st.textContent = m; return null; }
  st.textContent = ''; return r.json();
}
document.getElementById('review-btn').onclick = async () => {
  const d = await send('/api/portfolio/review'); if (!d) return;
  const p = document.getElementById('props'); p.replaceChildren(row(['Property', 'Units', 'Occupancy', 'NOI', 'Rent roll from', 'T-12 from', 'Flags'], true));
  d.properties.forEach(x => p.append(row([x.name || 'Not printed', x.units ?? '-', x.occupancy == null ? '-' : (x.occupancy * 100).toFixed(1) + '%',
    money(x.noi), x.rent_roll || 'None', x.t12 || 'None', `${x.errors} error(s), ${x.warnings} warning(s)`])));
  const fl = document.getElementById('flags'); fl.replaceChildren(row(['', 'Property', 'What to check', 'Cell'], true));
  d.flags.forEach(x => { const tr = row([x.severity, x.property, x.message, x.ref]); tr.firstChild.className = 'sev-' + x.severity; fl.append(tr); });
  document.getElementById('out').classList.remove('hidden');
};
const save = document.getElementById('save-deal');
if (save) save.onclick = async () => {
  const d = await send('/api/deals/from-portfolio', {'X-OYU-Deals': '1'}); if (!d) return;
  st.replaceChildren(el('span', `Saved ${d.name} as a Screening deal (the portfolio workbook only, not your files). `));
  const a = el('a', 'See your deals'); a.href = '/deals'; st.append(a);
};
</script></body></html>"""
