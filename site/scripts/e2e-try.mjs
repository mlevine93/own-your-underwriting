// End-to-end check of the "try it" page in a real Chromium, under the same security headers as vercel.json.
// Needs `npm run build` first and Playwright (preinstalled in our sandboxes; not a site dependency).
//   node scripts/e2e-try.mjs            run the checks
//   SHOTS=dir node scripts/e2e-try.mjs  also save screenshots to dir
// Checks: the sample runs, numbers match samples/expected.json, a PDF runs, the workbook downloads,
// no request leaves this site, nothing is POSTed, and the Content-Security-Policy is never violated.
import http from "node:http";
import fs from "node:fs";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { createRequire } from "node:module";

// require(), not import: Playwright is installed globally, and only require() looks there (NODE_PATH).
const { chromium, devices } = createRequire(import.meta.url)("playwright");

const SITE = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "..");
const REPO = path.resolve(SITE, "..");
const expected = JSON.parse(fs.readFileSync(path.join(REPO, "samples", "expected.json"), "utf8"));
const vercel = JSON.parse(fs.readFileSync(path.join(SITE, "vercel.json"), "utf8"));
const TYPES = { ".html": "text/html; charset=utf-8", ".css": "text/css", ".js": "text/javascript", ".mjs": "text/javascript", ".json": "application/json",
  ".wasm": "application/wasm", ".zip": "application/zip", ".svg": "image/svg+xml", ".png": "image/png", ".ico": "image/x-icon",
  ".xlsx": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" };

// vercel.json "source" patterns here are plain regexes once anchored.
const rules = vercel.headers.map((r) => ({ re: new RegExp("^" + r.source + "$"), headers: r.headers }));

const server = http.createServer((req, res) => {
  let url = decodeURIComponent(new URL(req.url, "http://x").pathname);
  if (url.endsWith("/")) url += "index.html";
  const file = path.join(SITE, url);
  if (!file.startsWith(SITE) || !fs.existsSync(file) || fs.statSync(file).isDirectory()) { res.writeHead(404); return res.end("not found"); }
  const headers = { "Content-Type": TYPES[path.extname(file)] ?? "application/octet-stream" };
  for (const r of rules) if (r.re.test(url)) for (const h of r.headers) headers[h.key] = h.value;
  res.writeHead(200, headers);
  fs.createReadStream(file).pipe(res);
});
await new Promise((r) => server.listen(0, "127.0.0.1", r));
const origin = `http://127.0.0.1:${server.address().port}`;

const shots = process.env.SHOTS;
if (shots) fs.mkdirSync(shots, { recursive: true });
const failures = [];
const check = (ok, what) => { console.log(`${ok ? "ok  " : "FAIL"} ${what}`); if (!ok) failures.push(what); };

const browser = await chromium.launch();
try {
  const ctx = await browser.newContext({ viewport: { width: 1280, height: 900 }, deviceScaleFactor: shots ? 2 : 1, acceptDownloads: true });
  const page = await ctx.newPage();
  const requests = [], problems = [];
  ctx.on("request", (r) => requests.push({ url: r.url(), method: r.method() }));
  page.on("console", (m) => { if (m.type() === "error") problems.push(m.text()); });
  page.on("pageerror", (e) => problems.push(String(e)));
  await page.goto(`${origin}/try/`);
  await page.evaluate(() => document.addEventListener("securitypolicyviolation", (e) => console.error("CSP violation: " + e.violatedDirective + " " + e.blockedURI)));
  if (shots) await page.screenshot({ path: path.join(shots, "try-desktop-start.png") });

  const t0 = Date.now();
  await page.click("#sample");
  await page.waitForSelector("#out:not(.hidden)", { timeout: 120000 });
  console.log(`     first run with engine start: ${((Date.now() - t0) / 1000).toFixed(1)} s`);
  const kpi = async (name) => page.$$eval(".kpi", (ks, n) => ks.find((k) => k.querySelector("span").textContent === n)?.querySelector("b").textContent, name);
  const fmt = (v) => Math.round(v).toLocaleString("en-US");
  check(await kpi("Total units") === String(expected.rent_roll.total_units), "total units match the sample");
  check(await kpi("NOI (T-12)") === fmt(expected.t12.noi), `NOI matches the sample (${fmt(expected.t12.noi)})`);
  check(await kpi("Total income (T-12)") === fmt(expected.t12.total_income), "total income matches the sample");
  check(await kpi("Rent roll as of") === expected.as_of, "as-of date matches the sample");
  check((await page.textContent("#out-sub")).includes("Larkspur Flats"), "property name shown");
  if (shots) {
    await page.screenshot({ path: path.join(shots, "try-desktop-results.png") });
    await page.locator("#out").screenshot({ path: path.join(shots, "try-desktop-results-full.png") });
  }

  const [download] = await Promise.all([page.waitForEvent("download"), page.click("#download")]);
  const saved = await download.path();
  const head = fs.readFileSync(saved).subarray(0, 2).toString();
  check(head === "PK" && download.suggestedFilename().endsWith(".xlsx"), `workbook downloads (${download.suggestedFilename()})`);
  if (shots) fs.copyFileSync(saved, path.join(shots, download.suggestedFilename()));

  // A PDF pair, picked like a visitor would, then a Recheck.
  await page.setInputFiles('input[data-role="rentRoll"]', path.join(REPO, "tests/fixtures/pdf/larkspur-rent-roll.pdf"));
  await page.setInputFiles('input[data-role="t12"]', path.join(REPO, "tests/fixtures/pdf/larkspur-t12.pdf"));
  const t1 = Date.now();
  await page.click("#run");
  await page.waitForFunction(() => document.getElementById("status").textContent.startsWith("Done") && document.getElementById("out-sub").textContent.includes(".pdf"), null, { timeout: 60000 });
  console.log(`     PDF run (engine warm): ${((Date.now() - t1) / 1000).toFixed(1)} s`);
  check(await kpi("NOI (T-12)") === fmt(expected.t12.noi), "PDF pair gives the same NOI");
  await page.click("#recheck");
  await page.waitForFunction(() => document.getElementById("status").textContent.startsWith("Done"), null, { timeout: 60000 });

  await page.setInputFiles('input[data-role="rentRoll"]', path.join(REPO, "tests/fixtures/pdf/image-only.pdf"));
  await page.click("#run");
  await page.waitForSelector("#status.err", { timeout: 60000 });
  check(/no text/i.test(await page.textContent("#status")), "scanned PDF refused with a plain message");

  const offsite = requests.filter((r) => !r.url.startsWith(origin) && !r.url.startsWith("blob:") && !r.url.startsWith("data:"));
  check(offsite.length === 0, `no request leaves the site${offsite.length ? ": " + offsite.map((r) => r.url).join(", ") : ""}`);
  const posts = requests.filter((r) => r.method !== "GET");
  check(posts.length === 0, `nothing is sent (no POST/PUT)${posts.length ? ": " + posts.map((r) => r.method + " " + r.url).join(", ") : ""}`);
  check(problems.length === 0, `no console errors or CSP violations${problems.length ? ": " + problems.join(" | ") : ""}`);

  // Early-access prompt: the only thing it may send is the email (plus the empty bot trap).
  let sent = null;
  await page.route("**/api/waitlist", async (route) => { sent = route.request().postDataJSON(); await route.fulfill({ status: 200, contentType: "application/json", body: '{"ok":true}' }); });
  // The scanned-PDF refusal above hides the results, so run the sample again to bring them (and the prompt) back.
  await page.click("#sample");
  await page.waitForSelector("#out:not(.hidden)", { timeout: 60000 });
  check(await page.isVisible("#early-form"), "early-access prompt shows with the results");
  await page.fill("#early-email", "not-an-email");
  await page.click("#early-form button");
  check(sent === null && /look right/.test(await page.textContent("#early-status")), "bad email caught before anything is sent");
  await page.fill("#early-email", "tester@example.com");
  await page.click("#early-form button");
  await page.waitForSelector("#early-status.ok", { timeout: 10000 });
  check(sent && JSON.stringify(Object.keys(sent).sort()) === '["email","source","website"]' && sent.email === "tester@example.com" && sent.source === "try" && sent.website === "",
    `sign-up sends only the email (${JSON.stringify(sent)})`);
  if (shots) await page.locator("#early-form").screenshot({ path: path.join(shots, "try-early-access-done.png") });

  if (shots) {
    const phone = await browser.newContext({ ...devices["iPhone 13"], acceptDownloads: true });
    const p2 = await phone.newPage();
    await p2.goto(`${origin}/try/`);
    await p2.screenshot({ path: path.join(shots, "try-phone-start.png") });
    await p2.click("#sample");
    await p2.waitForSelector("#out:not(.hidden)", { timeout: 120000 });
    await p2.waitForTimeout(800);
    await p2.screenshot({ path: path.join(shots, "try-phone-results.png") });
    await phone.close();
  }
} finally {
  await browser.close();
  server.close();
}
if (failures.length) { console.error(`\n${failures.length} check(s) failed`); process.exit(1); }
console.log("\nall checks passed");
