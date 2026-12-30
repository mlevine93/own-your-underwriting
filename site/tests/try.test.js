// The "try it" page's engine: the built bundle (npm run build) runs our parser under Pyodide in Node, the same
// WebAssembly the browser runs, and must give the sample's known answers. Expected values come from
// samples/expected.json (written by scripts/make_samples.py from the sample data), not from running the parser.
import { test } from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { readZip, writeZip } from "../scripts/zip.mjs";

const SITE = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "..");
const REPO = path.resolve(SITE, "..");
const VENDOR = path.join(SITE, "try", "vendor");
const built = fs.existsSync(path.join(VENDOR, "manifest.json"));
const expected = JSON.parse(fs.readFileSync(path.join(REPO, "samples", "expected.json"), "utf8"));

test("zip writer output reads back byte for byte", () => {
  const entries = [{ name: "a/b.py", data: Buffer.from("print('hi')\n") }, { name: "c.txt", data: Buffer.alloc(5000, 7) }];
  const back = readZip(writeZip(entries));
  assert.deepEqual(back.map((e) => e.name), ["a/b.py", "c.txt"]);
  assert.deepEqual(back[0].data, entries[0].data);
  assert.deepEqual(back[1].data, entries[1].data);
});

test("zip writer is deterministic", () => {
  const e = [{ name: "x.py", data: Buffer.from("x = 1\n") }];
  assert.deepEqual(writeZip(e), writeZip(e));
});

let py = null;
async function engine() {
  if (py) return py;
  const m = JSON.parse(fs.readFileSync(path.join(VENDOR, "manifest.json"), "utf8"));
  const { loadPyodide } = await import(path.join(VENDOR, m.pyodide_dir, "pyodide.mjs"));
  py = await loadPyodide({ indexURL: path.join(VENDOR, m.pyodide_dir) + "/" });
  const sp = py.runPython("import site; site.getsitepackages()[0]");
  for (const z of ["oyu-core.zip", "oyu-pdf.zip"]) py.unpackArchive(new Uint8Array(fs.readFileSync(path.join(VENDOR, z))), "zip", { extractDir: sp });
  return py;
}

function run(py, rr, t12, asOf = null, overrides = null) {
  const arg = (rel) => (rel ? py.toPy([new Uint8Array(fs.readFileSync(path.join(REPO, rel))), path.basename(rel)]) : null);
  const fn = py.runPython("import oyu.browser; oyu.browser.run");
  const [json, xlsx] = fn(arg(rr), arg(t12), asOf, overrides).toJs();
  return { data: JSON.parse(json), xlsx };
}

const metric = (d, name) => d.summary.find((s) => s.name === name)?.value;

test("the bundle leaves out the web servers and keeps the parser", { skip: !built && "run npm run build first" }, () => {
  const names = readZip(fs.readFileSync(path.join(VENDOR, "oyu-core.zip"))).map((e) => e.name);
  assert.ok(names.includes("oyu/browser.py") && names.includes("oyu/pipeline.py") && names.includes("openpyxl/__init__.py"));
  assert.ok(!names.includes("oyu/web.py") && !names.includes("oyu/desktop.py") && !names.includes("oyu/connector.py"));
  assert.ok(!names.some((n) => n.startsWith("oyu/hosted/")));
});

test("Larkspur Flats Excel files give the sample's known numbers in the browser engine", { skip: !built && "run npm run build first", timeout: 180000 }, async () => {
  const py = await engine();
  const { data, xlsx } = run(py, "samples/larkspur-flats-rent-roll.xlsx", "samples/larkspur-flats-t12.xlsx");
  assert.equal(data.error, undefined);
  assert.equal(data.property, "Larkspur Flats (sample data)");
  assert.equal(metric(data, "Total units"), expected.rent_roll.total_units);
  assert.equal(metric(data, "Market rent, all units (monthly)"), expected.rent_roll.market_rent_monthly);
  assert.ok(Math.abs(metric(data, "Physical occupancy") - expected.rent_roll.occupied / expected.rent_roll.total_units) < 1e-9);
  assert.ok(Math.abs(metric(data, "Total income (T-12)") - expected.t12.total_income) < 0.005);
  assert.ok(Math.abs(metric(data, "Total operating expenses (T-12)") - expected.t12.total_expenses) < 0.005);
  assert.ok(Math.abs(metric(data, "NOI (T-12)") - expected.t12.noi) < 0.005);
  assert.ok(Math.abs(metric(data, "NOI (T-3 annualized)") - expected.t12.noi_t3) < 0.005);
  assert.equal(data.lines.length, expected.t12.line_items);
  assert.equal(data.summary[0].text, expected.as_of);
  // a real .xlsx: a zip holding a workbook
  const parts = readZip(Buffer.from(xlsx)).map((e) => e.name);
  assert.ok(parts.includes("xl/workbook.xml"));
});

test("text PDFs read in the browser engine too", { skip: !built && "run npm run build first", timeout: 180000 }, async () => {
  const py = await engine();
  const { data } = run(py, "tests/fixtures/pdf/larkspur-rent-roll.pdf", "tests/fixtures/pdf/larkspur-t12.pdf");
  assert.equal(data.error, undefined);
  assert.equal(metric(data, "Total units"), expected.rent_roll.total_units);
  assert.ok(Math.abs(metric(data, "NOI (T-12)") - expected.t12.noi) < 0.005);
});

test("a scanned PDF is refused with a plain message, never guessed", { skip: !built && "run npm run build first", timeout: 180000 }, async () => {
  const py = await engine();
  const { data, xlsx } = run(py, "tests/fixtures/pdf/image-only.pdf", null);
  assert.match(data.error, /no text/i);
  assert.equal(xlsx, undefined);
});

test("re-mapping a line on the review screen moves it, like the web app", { skip: !built && "run npm run build first", timeout: 180000 }, async () => {
  const py = await engine();
  const before = run(py, null, "samples/larkspur-flats-t12.xlsx").data;
  const line = before.lines.find((l) => l.category === "marketing");
  assert.ok(line, "the sample has a marketing line");
  const after = run(py, null, "samples/larkspur-flats-t12.xlsx", null, JSON.stringify({ [line.label]: "general_admin" })).data;
  assert.equal(after.lines.find((l) => l.label === line.label).category, "general_admin");
});

// Audit fix (Dec 15): the browser hands Python a memoryview, and the CSV reader called .decode() on it, so every
// .csv failed on the live page while the same file worked everywhere else.
test("a CSV T-12 reads in the browser engine", { skip: !built && "run npm run build first", timeout: 180000 }, async () => {
  const py = await engine();
  const { data, xlsx } = run(py, "samples/larkspur-flats-rent-roll.xlsx", "samples/larkspur-flats-t12.csv");
  assert.equal(data.error, undefined);
  assert.ok(Math.abs(metric(data, "Total income (T-12)") - expected.t12.total_income) < 0.005);
  assert.ok(Math.abs(metric(data, "NOI (T-12)") - expected.t12.noi) < 0.005);
  assert.ok(xlsx);
});

test("a CSV rent roll reads in the browser engine", { skip: !built && "run npm run build first", timeout: 180000 }, async () => {
  const py = await engine();
  const pms = JSON.parse(fs.readFileSync(path.join(REPO, "tests", "fixtures", "pms", "expected.json"), "utf8"));
  const { data } = run(py, "tests/fixtures/pms/entrata-rent-roll.csv", null);
  assert.equal(data.error, undefined);
  assert.equal(metric(data, "Total units"), pms.rent_rolls["entrata-rent-roll.csv"].total_units);
});

test("a damaged .xlsx is refused with a plain message and no workbook", { skip: !built && "run npm run build first", timeout: 180000 }, async () => {
  const py = await engine();
  const fn = py.runPython("import oyu.browser; oyu.browser.run");
  const [json, xlsx] = fn(py.toPy([new Uint8Array(Buffer.from("not a spreadsheet")), "broken.xlsx"]), null, null, null).toJs();
  assert.match(JSON.parse(json).error, /couldn't be opened as an Excel/);
  assert.equal(xlsx, undefined);
});

test("the scramble card's scrub runs in the browser engine: counts kept, dollars moved", { skip: !built && "run npm run build first", timeout: 180000 }, async () => {
  const py = await engine();
  const fn = py.runPython("import oyu.browser; oyu.browser.scrub");
  const arg = py.toPy([new Uint8Array(fs.readFileSync(path.join(REPO, "samples/larkspur-flats-rent-roll.xlsx"))), "larkspur-flats-rent-roll.xlsx"]);
  const [json, bytes] = fn(arg, null).toJs();
  const d = JSON.parse(json);
  assert.equal(d.numbers_ok, true);
  assert.equal(d.name, "larkspur-flats-rent-roll (scrubbed).xlsx");
  // samples/expected.json: 48 units, 43 occupied. The scrambled copy must still read that way.
  fs.writeFileSync(path.join(REPO, "tmp-scrubbed.xlsx"), Buffer.from(bytes));
  try {
    const { data } = run(py, "tmp-scrubbed.xlsx", null);
    const rr = expected.rent_roll;
    assert.equal(metric(data, "Total units"), rr.total_units);
    assert.ok(Math.abs(metric(data, "Physical occupancy") - rr.occupied / rr.total_units) < 1e-9);
    assert.notEqual(metric(data, "Market rent, all units (monthly)"), rr.market_rent_monthly);
  } finally { fs.rmSync(path.join(REPO, "tmp-scrubbed.xlsx"), { force: true }); }
});
