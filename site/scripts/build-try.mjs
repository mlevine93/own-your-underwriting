// Builds site/try/vendor/: everything the "try it in your browser" page loads, all served from our own domain.
//
//   pyodide-<ver>/  Python compiled to WebAssembly, copied from the pinned `pyodide` npm package
//   oyu-core.zip    our parser (../oyu, minus the web servers) + openpyxl + et_xmlfile
//   oyu-pdf.zip     pdfminer.six + charset_normalizer, loaded only when a visitor drops in a PDF
//   samples/        the synthetic Larkspur Flats files from ../samples
//
// Wheels are downloaded from PyPI at pinned versions and checked against their SHA-256 before use.
// Run: npm run build (Vercel runs it on deploy). Output is git-ignored.
import { createHash } from "node:crypto";
import fs from "node:fs";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { readZip, writeZip } from "./zip.mjs";

const SITE = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "..");
const REPO = path.resolve(SITE, "..");
const OUT = path.join(SITE, "try", "vendor");
const CACHE = path.join(SITE, ".cache", "wheels");

const WHEELS = {
  openpyxl: ["https://files.pythonhosted.org/packages/c0/da/977ded879c29cbd04de313843e76868e6e13408a94ed6b987245dc7c8506/openpyxl-3.1.5-py2.py3-none-any.whl", "5282c12b107bffeef825f4617dc029afaf41d0ea60823bbb665ef3079dc79de2"],
  et_xmlfile: ["https://files.pythonhosted.org/packages/c1/8b/5fe2cc11fee489817272089c4203e679c63b570a5aaeb18d852ae3cbba6a/et_xmlfile-2.0.0-py3-none-any.whl", "7a91720bc756843502c3b7504c77b8fe44217c85c537d85037f0f536151b2caa"],
  pdfminer: ["https://files.pythonhosted.org/packages/20/8b/28c4eaec9d6b036a52cb44720408f26b1a143ca9bce76cc19e8f5de00ab4/pdfminer_six-20260107-py3-none-any.whl", "366585ba97e80dffa8f00cebe303d2f381884d8637af4ce422f1df3ef38111a9"],
  charset_normalizer: ["https://files.pythonhosted.org/packages/db/8f/61959034484a4a7c527811f4721e75d02d653a35afb0b6054474d8185d4c/charset_normalizer-3.4.7-py3-none-any.whl", "3dce51d0f5e7951f8bb4900c257dad282f49190fdbebecd4ba99bcc41fef404d"],
};

// Our modules that need a server, a browser window or a desktop; the page doesn't use them.
const SKIP_OYU = new Set(["web.py", "desktop.py", "connector.py"]);
const PYODIDE_FILES = ["pyodide.mjs", "pyodide.asm.mjs", "pyodide.asm.wasm", "python_stdlib.zip", "pyodide-lock.json"];

// pdfminer imports `cryptography` at the top of pdfdocument.py, but only calls it for AES-encrypted PDFs.
// Rather than ship a 2 MB native package for that, a stand-in that refuses with a plain message.
const CRYPTO_STUB = `class _NotInBrowser:
    def __init__(self, *a, **k):
        raise RuntimeError("This PDF is password-protected (AES). The browser demo can't open it; use the installed app.")
    def __getattr__(self, name):
        return _NotInBrowser
def default_backend(*a, **k):
    return None
Cipher = algorithms = modes = _NotInBrowser
`;

async function wheel(name) {
  const [url, sha] = WHEELS[name];
  const file = path.join(CACHE, path.basename(url));
  let buf = fs.existsSync(file) ? fs.readFileSync(file) : null;
  if (!buf || createHash("sha256").update(buf).digest("hex") !== sha) {
    const res = await fetch(url);
    if (!res.ok) throw new Error(`download failed: ${url} (${res.status})`);
    buf = Buffer.from(await res.arrayBuffer());
    const got = createHash("sha256").update(buf).digest("hex");
    if (got !== sha) throw new Error(`SHA-256 mismatch for ${path.basename(url)}: expected ${sha}, got ${got}`);
    fs.mkdirSync(CACHE, { recursive: true });
    fs.writeFileSync(file, buf);
  }
  // Package files only: no .dist-info, no console scripts, no type stubs.
  return readZip(buf).filter((e) => !e.name.includes(".dist-info/") && !e.name.includes(".data/") && !e.name.endsWith(".pyi"));
}

function oyuSources() {
  const dir = path.join(REPO, "oyu");
  if (!fs.existsSync(dir)) throw new Error(`can't find ${dir}: the build needs the whole repo, not just site/`);
  return fs.readdirSync(dir)
    .filter((f) => f.endsWith(".py") && !SKIP_OYU.has(f))
    .map((f) => ({ name: `oyu/${f}`, data: fs.readFileSync(path.join(dir, f)) }));
}

export async function build() {
  fs.rmSync(OUT, { recursive: true, force: true });
  const pyodideDir = path.join(SITE, "node_modules", "pyodide");
  const pyodideVersion = JSON.parse(fs.readFileSync(path.join(pyodideDir, "package.json"), "utf8")).version;
  // The version is in the folder name, so browsers can cache these big files for good (see vercel.json).
  const pyDir = `pyodide-${pyodideVersion}`;
  fs.mkdirSync(path.join(OUT, pyDir), { recursive: true });
  for (const f of PYODIDE_FILES) fs.copyFileSync(path.join(pyodideDir, f), path.join(OUT, pyDir, f));

  const core = [...oyuSources(), ...(await wheel("openpyxl")), ...(await wheel("et_xmlfile"))];
  fs.writeFileSync(path.join(OUT, "oyu-core.zip"), writeZip(core));

  // pdfminer's cmap/ folder (6 MB) maps Chinese/Japanese/Korean fonts; leave it out. A PDF that needs it
  // reads as unknown text, which the reader flags; it never turns into numbers.
  const pdfminer = (await wheel("pdfminer")).filter((e) => !e.name.startsWith("pdfminer/cmap/"));
  const pdf = [...pdfminer, ...(await wheel("charset_normalizer")),
    { name: "cryptography/__init__.py", data: Buffer.from("") },
    { name: "cryptography/hazmat/__init__.py", data: Buffer.from("") },
    { name: "cryptography/hazmat/backends/__init__.py", data: Buffer.from("from cryptography.hazmat.primitives.ciphers import default_backend\n") },
    { name: "cryptography/hazmat/primitives/__init__.py", data: Buffer.from("") },
    { name: "cryptography/hazmat/primitives/ciphers/__init__.py", data: Buffer.from(CRYPTO_STUB) }];
  fs.writeFileSync(path.join(OUT, "oyu-pdf.zip"), writeZip(pdf));

  fs.mkdirSync(path.join(OUT, "samples"));
  for (const f of ["larkspur-flats-rent-roll.xlsx", "larkspur-flats-t12.xlsx"]) {
    fs.copyFileSync(path.join(REPO, "samples", f), path.join(OUT, "samples", f));
  }
  const version = fs.readFileSync(path.join(REPO, "oyu", "__init__.py"), "utf8").match(/__version__\s*=\s*"([^"]+)"/)?.[1] ?? "";
  const manifest = { oyu: version, pyodide: pyodideVersion, pyodide_dir: pyDir, files: {} };
  for (const f of ["oyu-core.zip", "oyu-pdf.zip", ...PYODIDE_FILES.map((p) => `${pyDir}/${p}`)]) {
    manifest.files[f] = fs.statSync(path.join(OUT, f)).size;
  }
  fs.writeFileSync(path.join(OUT, "manifest.json"), JSON.stringify(manifest, null, 2) + "\n");
  return manifest;
}

if (process.argv[1] && path.resolve(process.argv[1]) === fileURLToPath(import.meta.url)) {
  const m = await build();
  const mb = (n) => (n / 1048576).toFixed(1) + " MB";
  for (const [f, n] of Object.entries(m.files)) console.log(`${f.padEnd(36)} ${mb(n)}`);
}
