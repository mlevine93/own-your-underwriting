// The "try it" page. Files the visitor picks are read with File.arrayBuffer() and handed to worker.js, which runs
// the parser in this tab. There is no fetch() with file contents anywhere on this page.
const $ = (id) => document.getElementById(id);
const el = (tag, text, cls) => { const e = document.createElement(tag); if (text !== undefined && text !== null) e.textContent = text; if (cls) e.className = cls; return e; };
const money = (v) => (v === null || v === undefined ? "" : Math.round(v).toLocaleString("en-US"));
const GROUPS = { income: "Income", expense: "Operating expenses", one_time: "One-time (left out of NOI)", below_line: "Below NOI" };
const STATUSES = [["occupied", "Occupied"], ["vacant", "Vacant"], ["non_revenue", "Non-revenue (model, down, staff)"]];

const files = { rentRoll: null, t12: null }; // { name, bytes: ArrayBuffer }
let overrides = {}, unitOverrides = {}, lastData = null, workbook = null, worker = null, busy = false, pending = null;
let filesVersion = 0; // goes up whenever a file changes, so a run that finishes after a new pick is thrown away

function getWorker() {
  if (!worker) {
    worker = new Worker(new URL("./worker.js", import.meta.url), { type: "module" });
    worker.onmessage = ({ data }) => {
      if (data.type === "progress") return status(data.text);
      if (data.type === "ready") return;
      const done = pending; pending = null; done?.(data);
    };
    worker.onerror = () => { const done = pending; pending = null; done?.({ type: "error", message: "The engine stopped. Reload the page and try again." }); };
  }
  return worker;
}

const status = (text, cls = "") => { const s = $("status"); s.textContent = text; s.className = "status " + cls; };

function ask(msg) {
  return new Promise((resolve) => { pending = resolve; getWorker().postMessage(msg); });
}

async function runParser() {
  if (busy) return;
  if (!files.rentRoll && !files.t12) { status("Pick a rent roll, a T-12, or both. Or use the sample.", "err"); return; }
  busy = true; $("run").disabled = true; $("recheck").disabled = true;
  const ov = Object.keys(unitOverrides).length ? { ...overrides, __units__: unitOverrides } : overrides;
  const pick = (f) => (f ? { name: f.name, bytes: f.bytes.slice(0) } : null); // a copy, so the originals stay here for Recheck
  const t0 = performance.now(), version = filesVersion;
  const res = await ask({ type: "run", rentRoll: pick(files.rentRoll), t12: pick(files.t12), asOf: $("as-of").value || null, overrides: JSON.stringify(ov) });
  busy = false; $("run").disabled = false; $("recheck").disabled = false;
  if (version !== filesVersion) { clearResults(); status("The files changed while that ran. Press Run again."); return; }
  if (res.type === "error") { clearResults(); status("Couldn't read that: " + res.message, "err"); return; }
  const d = JSON.parse(res.json);
  if (d.error) { clearResults(); status("Couldn't read that: " + d.error, "err"); return; }
  workbook = res.xlsx;
  const secs = ((performance.now() - t0) / 1000).toFixed(1);
  status(`Done in ${secs} s, on this computer.`, "ok");
  render(d);
}

// Results always belong to the files on screen: a failed run or a new file clears the old ones, so the Download
// button can never hand over a different property's workbook.
function clearResults() {
  workbook = null; lastData = null;
  $("out").classList.add("hidden");
  $("error-banner").classList.add("hidden");
}

function render(d) {
  lastData = d;
  $("out").classList.remove("hidden");
  const errs = d.flags.filter((x) => x.severity === "error").length;
  $("error-banner").textContent = errs
    ? `${errs} error${errs > 1 ? "s" : ""}: something in these files doesn't tie out (see the list below). The workbook still downloads, with every error on its Flags tab and a red note on each summary tab. Check them before you rely on any number.`
    : "";
  $("error-banner").classList.toggle("hidden", !errs);
  const names = [files.rentRoll?.name, files.t12?.name].filter(Boolean).join(" and ");
  $("out-sub").textContent = (d.property ? d.property + ". " : "") + "From " + names + ".";
  const k = $("kpis"); k.replaceChildren();
  d.summary.forEach((s) => { const b = el("div", null, "kpi"); b.append(el("span", s.name), el("b", s.text)); k.append(b); });
  const an = $("analytics"); an.replaceChildren();
  (d.analytics || []).forEach((s) => { const b = el("div", null, "kpi"); b.title = s.name + ": " + s.how; b.append(el("span", s.short), el("b", s.text)); an.append(b); });
  $("analytics-block").classList.toggle("hidden", !(d.analytics || []).length);

  const ct = $("checks"); ct.replaceChildren(head(["Check", "Result", "Detail"]));
  const body = el("tbody");
  (d.checks || []).forEach((x) => body.append(row([x.name, [x.result, "res res-" + x.result.toLowerCase()], x.detail], ["Check", "Result", "Detail"])));
  if (!(d.checks || []).length) body.append(row(["The files print no totals to tie out to."]));
  ct.append(body);

  const ft = $("flags"); ft.replaceChildren(head(["Severity", "File", "What to check", "Cell"]));
  const fb = el("tbody");
  d.flags.forEach((x) => fb.append(row([[x.severity, "sev sev-" + x.severity], x.file, x.message, x.ref], ["Severity", "File", "What to check", "Cell"])));
  if (!d.flags.length) fb.append(row(["No errors or warnings."]));
  ft.append(fb);

  $("t12-block").classList.toggle("hidden", !d.lines.length);
  $("units-block").classList.toggle("hidden", !(d.units || []).length);
  drawLines(); drawUnits();
  $("out").scrollIntoView({ behavior: matchMedia("(prefers-reduced-motion: reduce)").matches ? "auto" : "smooth", block: "start" });
}

function head(cols) { const h = el("thead"), tr = el("tr"); cols.forEach((c) => tr.append(el("th", c))); h.append(tr); return h; }
function row(cells, labels = []) {
  const tr = el("tr");
  cells.forEach((c, i) => {
    const td = c instanceof Node ? (() => { const t = el("td"); t.append(c); return t; })()
      : Array.isArray(c) ? el("td", c[0], c[1]) : el("td", c);
    if (labels[i]) td.dataset.label = labels[i];
    if (cells.length === 1) td.colSpan = 6;
    tr.append(td);
  });
  return tr;
}

function drawLines() {
  const d = lastData, all = $("show-all").checked, t = $("lines");
  const cols = ["Line item", "Section", d.period || "T-12", "Category", "Why", "Row"];
  t.replaceChildren(head(cols));
  const body = el("tbody");
  const rows = d.lines.filter((l) => all || l.needs_review || overrides[l.label] !== undefined);
  if (!rows.length) body.append(row(['Every line mapped with confidence. Tick "Show all lines" to change any of them.']));
  rows.forEach((l) => {
    const sel = document.createElement("select");
    sel.setAttribute("aria-label", "Category for " + l.label);
    const none = el("option", "-- not mapped --"); none.value = ""; sel.append(none);
    let group = null, og = null;
    d.categories.forEach((c) => {
      if (c.group !== group) { group = c.group; og = document.createElement("optgroup"); og.label = GROUPS[group] || group; sel.append(og); }
      const o = el("option", c.name); o.value = c.key; og.append(o);
    });
    sel.value = overrides[l.label] ?? l.category ?? "";
    sel.onchange = () => { if (sel.value) overrides[l.label] = sel.value; else delete overrides[l.label]; };
    const tr = row([l.label, l.section, [money(l.total), "num"], sel, l.reason, l.row_ref], cols);
    if (l.needs_review) tr.className = "review";
    body.append(tr);
  });
  t.append(body);
}

function drawUnits() {
  const d = lastData, all = $("show-all-units").checked, t = $("units");
  const cols = ["Unit", "Status in file", "Read as", "Market", "In-place", "Lease end", "Row"];
  t.replaceChildren(head(cols));
  const body = el("tbody");
  const rows = (d.units || []).filter((u) => all || u.needs_review || unitOverrides[u.unit] !== undefined);
  if (!rows.length) body.append(row(['Every unit read with confidence. Tick "Show all units" to change any of them.']));
  rows.forEach((u) => {
    const sel = document.createElement("select");
    sel.setAttribute("aria-label", "Status for unit " + u.unit);
    if (u.status === "unknown") { const o = el("option", "-- not recognized --"); o.value = ""; sel.append(o); }
    STATUSES.forEach(([k, n]) => { const o = el("option", n); o.value = k; sel.append(o); });
    sel.value = unitOverrides[u.unit] ?? (u.status === "unknown" ? "" : u.status);
    sel.onchange = () => { if (sel.value) unitOverrides[u.unit] = sel.value; else delete unitOverrides[u.unit]; };
    const tr = row([u.unit, u.raw_status, sel, [money(u.market_rent), "num"], [money(u.rent), "num"], u.lease_end, u.row_ref], cols);
    if (u.needs_review) tr.className = "review";
    body.append(tr);
  });
  t.append(body);
}

function saveWorkbook() {
  if (!workbook || !lastData) return;
  const blob = new Blob([workbook], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" });
  const base = (lastData?.property || "underwriting").replace(/\s*\(.*?\)\s*/g, " ").trim().replace(/[^\w\- ]+/g, "").replace(/\s+/g, "-").toLowerCase();
  const a = el("a"); a.href = URL.createObjectURL(blob); a.download = `${base || "underwriting"}-underwriting.xlsx`;
  document.body.append(a); a.click(); a.remove();
  setTimeout(() => URL.revokeObjectURL(a.href), 10000);
}

function setFile(role, name, bytes) {
  files[role] = { name, bytes };
  filesVersion++;
  clearResults();
  document.querySelector(`.drop[data-role="${role}"] .drop-file`).textContent = name;
  document.querySelector(`.drop[data-role="${role}"]`).classList.add("has-file");
  overrides = {}; unitOverrides = {};
  getWorker().postMessage({ type: "warm" }); // start the engine while they pick the other file
}

document.querySelectorAll('.drop[data-role] input[type="file"]').forEach((input) => {
  input.addEventListener("change", async () => {
    const f = input.files[0];
    if (f) setFile(input.dataset.role, f.name, await f.arrayBuffer());
  });
});
document.querySelectorAll(".drop[data-role]").forEach((zone) => {
  zone.addEventListener("dragover", (e) => { e.preventDefault(); zone.classList.add("over"); });
  zone.addEventListener("dragleave", () => zone.classList.remove("over"));
  zone.addEventListener("drop", async (e) => {
    e.preventDefault(); zone.classList.remove("over");
    const f = e.dataTransfer.files[0];
    if (f) setFile(zone.dataset.role, f.name, await f.arrayBuffer());
  });
});

$("sample").addEventListener("click", async () => {
  status("Loading the sample files...");
  getWorker().postMessage({ type: "warm" });
  for (const [role, name] of [["rentRoll", "larkspur-flats-rent-roll.xlsx"], ["t12", "larkspur-flats-t12.xlsx"]]) {
    const r = await fetch(`/try/vendor/samples/${name}`);
    setFile(role, name, await r.arrayBuffer());
  }
  $("as-of").value = "";
  runParser();
});
$("run").addEventListener("click", () => { overrides = {}; unitOverrides = {}; runParser(); });
$("recheck").addEventListener("click", runParser);
$("download").addEventListener("click", saveWorkbook);
$("show-all").addEventListener("change", drawLines);
$("show-all-units").addEventListener("change", drawUnits);

// Scramble a file for the bounty (shape-only scrub): the file is read here, scrambled in the worker, and the copy
// is saved back to the visitor's computer. Nothing is sent anywhere.
let scrubFile = null;
$("scrub-file").addEventListener("change", async (e) => {
  const f = e.target.files[0];
  scrubFile = f ? { name: f.name, bytes: await f.arrayBuffer() } : null;
  $("scrub-pick").textContent = f ? f.name : "No file picked";
  document.querySelector('label[for="scrub-file"]').classList.toggle("has-file", !!f);
  $("scrub-status").replaceChildren();
  if (f) getWorker().postMessage({ type: "warm" });
});
$("scrub-run").addEventListener("click", async () => {
  const st = $("scrub-status"), say = (text, cls = "") => { st.replaceChildren(el("p", text, "status " + cls)); };
  if (busy) return;
  if (!scrubFile) { say("Pick a rent roll or T-12 first.", "err"); return; }
  busy = true; $("scrub-run").disabled = true; say("Scrambling on this computer...");
  const res = await ask({ type: "scrub", file: { name: scrubFile.name, bytes: scrubFile.bytes.slice(0) }, names: $("scrub-names").value || null });
  busy = false; $("scrub-run").disabled = false;
  if (res.type === "error") { say("Couldn't scramble that: " + res.message, "err"); return; }
  const d = JSON.parse(res.json);
  if (d.error) { say("Couldn't scramble that: " + d.error, "err"); return; }
  st.replaceChildren();
  if (d.numbers_ok === false) {
    st.append(el("p", "The check failed, so there's no copy to download. Don't send this file: tell us instead, and we'll look at why.", "status err"));
  } else {
    const type = scrubFile.name.toLowerCase().endsWith(".csv") ? "text/csv" : "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";
    const a = el("a"); a.href = URL.createObjectURL(new Blob([res.file], { type })); a.download = d.name;
    document.body.append(a); a.click(); a.remove();
    setTimeout(() => URL.revokeObjectURL(a.href), 10000);
    st.append(el("p", `Saved "${d.name}" to your computer. Open it and look it over before you send it: no tool catches every name.`, "status ok"));
  }
  const ul = el("ul", null, "scrub-notes");
  d.notes.forEach((n) => ul.append(el("li", n)));
  if (d.kept?.length) ul.append(el("li", "Left as they were (look before you share): " + d.kept.join(", ")));
  st.append(ul);
});

// Early-access prompt: sends the email the visitor typed (and the bot honeypot) to the waitlist. Nothing else:
// no file name, no numbers, nothing about the run.
$("early-form").addEventListener("submit", async (e) => {
  e.preventDefault();
  const form = e.currentTarget, st = $("early-status"), email = $("early-email").value.trim();
  st.className = "early-status";
  if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) { st.textContent = "That email doesn't look right."; st.classList.add("err"); return; }
  const btn = form.querySelector("button"); btn.disabled = true; st.textContent = "Sending...";
  try {
    const res = await fetch("/api/waitlist", { method: "POST", headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ source: "try", email, website: form.elements.website.value }) });
    const out = await res.json().catch(() => ({}));
    if (!res.ok) throw new Error(out.error || "Something went wrong. Please try again.");
    form.reset(); st.textContent = "You're on the list. Thanks."; st.classList.add("ok");
  } catch (err) { st.textContent = err.message; st.classList.add("err"); }
  finally { btn.disabled = false; }
});

// How big the one-time download is, from the build's own manifest (not a number typed into this page).
fetch("/try/vendor/manifest.json").then((r) => r.json()).then((m) => {
  const total = Object.entries(m.files).reduce((s, [, n]) => s + n, 0);
  $("size-note").textContent = `The first run downloads the Python engine once: up to about ${Math.round(total / 1048576)} MB, from this site, not a third party. After that your browser keeps it.`;
}).catch(() => {});
