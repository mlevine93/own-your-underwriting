// Runs the Own Your Underwriting parser in this browser tab, in a background thread so the page stays responsive.
// Python comes from Pyodide (WebAssembly). Every file below is served from this site; files the visitor picks
// arrive here as bytes from the page and are never sent anywhere.
const VENDOR = new URL("./vendor/", import.meta.url);
let py = null, run = null, scrub = null, booting = null, sitePackages = "";

const say = (text) => postMessage({ type: "progress", text });

async function fetchBytes(path) {
  const r = await fetch(new URL(path, VENDOR));
  if (!r.ok) throw new Error(`Couldn't load ${path} (${r.status}).`);
  return new Uint8Array(await r.arrayBuffer());
}

async function boot() {
  const manifest = await (await fetch(new URL("manifest.json", VENDOR))).json();
  say("Starting Python in this tab...");
  const { loadPyodide } = await import(new URL(`${manifest.pyodide_dir}/pyodide.mjs`, VENDOR).href);
  py = await loadPyodide({ indexURL: new URL(`${manifest.pyodide_dir}/`, VENDOR).href });
  say("Loading the parser...");
  sitePackages = py.runPython("import site; site.getsitepackages()[0]");
  py.unpackArchive(await fetchBytes("oyu-core.zip"), "zip", { extractDir: sitePackages });
  // The PDF reader is small; load it now so a PDF still works after the visitor goes offline.
  py.unpackArchive(await fetchBytes("oyu-pdf.zip"), "zip", { extractDir: sitePackages });
  run = py.runPython("import oyu.browser; oyu.browser.run");
  scrub = py.runPython("import oyu.browser; oyu.browser.scrub");
}

// The last line of a Python traceback is the part a person can act on.
const plainError = (e) => String(e?.message ?? e).trim().split("\n").filter(Boolean).pop() ?? "Unknown error";

onmessage = async ({ data }) => {
  try {
    booting ??= boot();
    await booting;
    if (data.type === "warm") return postMessage({ type: "ready" });
    if (data.type === "scrub") {
      say("Scrambling your file...");
      const arg = py.toPy([new Uint8Array(data.file.bytes), data.file.name]);
      const result = scrub(arg, data.names || null);
      const [json, out] = result.toJs();
      result.destroy(); arg.destroy();
      const bytes = out ? new Uint8Array(out) : null;
      return postMessage({ type: "scrubbed", json, file: bytes }, bytes ? [bytes.buffer] : []);
    }
    const files = [data.rentRoll, data.t12];
    say("Reading your files...");
    const args = files.map((f) => (f ? py.toPy([new Uint8Array(f.bytes), f.name]) : null));
    const started = performance.now();
    const result = run(args[0], args[1], data.asOf || null, data.overrides || null);
    const [json, xlsx] = result.toJs();
    result.destroy(); args.forEach((a) => a?.destroy());
    const bytes = xlsx ? new Uint8Array(xlsx) : null;
    postMessage({ type: "result", json, xlsx: bytes, ms: Math.round(performance.now() - started) }, bytes ? [bytes.buffer] : []);
  } catch (e) {
    if (!run) booting = null; // let the next click try starting Python again
    postMessage({ type: "error", message: plainError(e) });
  }
};
