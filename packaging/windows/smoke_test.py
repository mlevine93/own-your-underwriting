"""Check a built app actually works: start it, wait for it to answer, run the sample deal through it.

    python packaging/windows/smoke_test.py path/to/OwnYourUnderwriting(.exe)

Needs openpyxl (to read the workbook back). Checks:
1. the app starts, answers /health on 127.0.0.1, and only there;
2. the Larkspur Flats sample goes through /process and comes back as a workbook with the right NOI;
3. files given on the command line (or dropped on the icon) go through the command line instead: Excel, PDF, and
   a scanned PDF read with OCR (on Windows, the Tesseract copy bundled next to the app);
4. everything else the app does, through the built app (the part a packaged app most often gets wrong is a
   module or data file left out of the bundle): offering memo + tax bill / insurance / loan quote PDFs, the
   IC memo (Word, Markdown) and deck (PowerPoint), shape-only scrub, saved deals turned on from the page,
   saved, compared, remembered on the next start, then turned off, and the optional AI reader's library
   (run with no API key, so nothing is sent anywhere).
"""

from __future__ import annotations

import io
import json
import os
import socket
import subprocess
import sys
import tempfile
import time
import urllib.request
import uuid
import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parents[2]
SAMPLES = ROOT / "samples"
EXPECTED = json.loads((SAMPLES / "expected.json").read_text())
PORT = 8799


FIX = ROOT / "tests" / "fixtures"
DEALS = {"X-OYU-Deals": "1"}


def post_files(url: str, files: dict[str, Path], fields: dict[str, str] | None = None, headers: dict | None = None,
               full: bool = False):
    """POST a multipart form. Returns the body, or (body, response headers) with full=True."""
    boundary = uuid.uuid4().hex
    body = io.BytesIO()
    for field, value in (fields or {}).items():
        body.write(f"--{boundary}\r\nContent-Disposition: form-data; name=\"{field}\"\r\n\r\n{value}\r\n".encode())
    for field, path in files.items():
        body.write(f"--{boundary}\r\nContent-Disposition: form-data; name=\"{field}\"; filename=\"{path.name}\"\r\n"
                   "Content-Type: application/octet-stream\r\n\r\n".encode())
        body.write(path.read_bytes())
        body.write(b"\r\n")
    body.write(f"--{boundary}--\r\n".encode())
    req = urllib.request.Request(url, data=body.getvalue(), headers={"Content-Type": f"multipart/form-data; boundary={boundary}", **(headers or {})})
    with urllib.request.urlopen(req, timeout=120) as r:
        return (r.read(), r.headers) if full else r.read()


def get_json(url: str):
    with urllib.request.urlopen(url, timeout=60) as r:
        return json.load(r)


def start(exe: str, port: int, env: dict) -> subprocess.Popen:
    proc = subprocess.Popen([exe, "--no-browser", "--port", str(port)], stdout=subprocess.PIPE, stderr=subprocess.STDOUT,
                            text=True, env=env)
    for _ in range(120):
        try:
            with urllib.request.urlopen(f"http://127.0.0.1:{port}/health", timeout=1):
                return proc
        except Exception:
            if proc.poll() is not None:
                print(proc.stdout.read())
                raise SystemExit("the app exited before it answered")
            time.sleep(0.5)
    proc.kill()
    raise SystemExit("the app never answered /health")


def stop(proc: subprocess.Popen) -> None:
    proc.terminate()
    try:
        proc.wait(timeout=10)
    except subprocess.TimeoutExpired:
        proc.kill()


def zip_has(data: bytes, member: str) -> bool:
    return zipfile.is_zipfile(io.BytesIO(data)) and member in zipfile.ZipFile(io.BytesIO(data)).namelist()


def everything_else(exe: str) -> None:
    """Step 4: the features added since the first installer, end to end through the built app."""
    from openpyxl import load_workbook

    base = {"rent_roll": SAMPLES / "larkspur-flats-rent-roll.xlsx", "t12": SAMPLES / "larkspur-flats-t12.xlsx"}
    extra = {"om": FIX / "om" / "larkspur-flats-om.pdf", "tax_bill": FIX / "intake" / "larkspur-tax-bill.pdf",
             "insurance_quote": FIX / "intake" / "larkspur-insurance-quote.pdf", "loan_quote": FIX / "intake" / "larkspur-loan-quote.pdf"}
    om_want = json.loads((FIX / "om" / "expected.json").read_text())["larkspur-flats-om.pdf"]["facts"]
    docs_want = json.loads((FIX / "intake" / "expected.json").read_text())
    port = PORT + 1
    with tempfile.TemporaryDirectory() as d:
        d = Path(d)
        env = {**os.environ, "OYU_SETTINGS": str(d / "settings.json")}  # never the real %APPDATA% settings
        env.pop("OYU_WORKSPACE", None)
        url = f"http://127.0.0.1:{port}"
        proc = start(exe, port, env)
        try:
            # Offering memo + the three quote/bill PDFs, read and shown next to our numbers.
            xlsx = post_files(f"{url}/process", {**base, **extra})
            wb = load_workbook(io.BytesIO(xlsx), data_only=True)
            for tab in ("Broker vs Actual", "Quotes and Bills"):
                assert tab in wb.sheetnames, (tab, wb.sheetnames)
            assert abs(noi_in(xlsx) - EXPECTED["t12"]["noi"]) < 0.01
            seen = {c.value for ws in (wb["Broker vs Actual"], wb["Quotes and Bills"]) for row in ws.iter_rows() for c in row
                    if isinstance(c.value, (int, float))}
            for want in (om_want["units"], om_want["price"], docs_want["larkspur-tax-bill.pdf"]["total_tax"],
                         docs_want["larkspur-insurance-quote.pdf"]["premium"], docs_want["larkspur-loan-quote.pdf"]["loan_amount"]):
                assert any(abs(v - want) < 0.01 for v in seen), f"{want} not on the OM / quotes tabs"
            print("offering memo, tax bill, insurance and loan quote: read, on their tabs")
            # IC memo (Word, Markdown) and deck (PowerPoint) from that workbook.
            (d / "model.xlsx").write_bytes(xlsx)
            memo = post_files(f"{url}/api/report", {"model": d / "model.xlsx"}, {"kind": "memo"})
            assert zip_has(memo, "word/document.xml"), "IC memo is not a Word file"
            md = post_files(f"{url}/api/report", {"model": d / "model.xlsx"}, {"kind": "md"}).decode("utf-8")
            assert "Larkspur" in md and "487,916" in md, md[:500]
            deck = post_files(f"{url}/api/report", {"model": d / "model.xlsx"}, {"kind": "deck"})
            assert zip_has(deck, "ppt/presentation.xml"), "IC deck is not a PowerPoint file"
            print("IC memo (Word, Markdown) and deck (PowerPoint): built")
            # Shape-only scrub: numbers re-read and checked inside the app.
            scrubbed, h = post_files(f"{url}/api/scrub", {"file": base["rent_roll"]}, {"shape_only": "1"}, full=True)
            assert zipfile.is_zipfile(io.BytesIO(scrubbed)) and json.loads(h["X-OYU-Scrub"])["numbers_ok"] is True
            print("shape-only scrub: numbers check passed")
            # Saved deals: off until turned on from the page; then save two, compare, list.
            folder = d / "Deals"
            post_files(f"{url}/api/workspace", {}, {"folder": str(folder)}, headers=DEALS)
            ids = [json.loads(post_files(f"{url}/api/deals/from-files", base, {"name": n}, headers=DEALS))["id"]
                   for n in ("Larkspur Flats", "Larkspur Flats copy")]
            cmp = get_json(f"{url}/api/deals/compare?ids={ids[0]}&ids={ids[1]}")
            assert cmp, cmp
            kept = sorted(p.suffix for p in folder.rglob("*") if p.is_file())
            # .jsonl = the deal's history log and .lock = its write lock (both added with Teams, #99); no source files.
            assert set(kept) <= {".json", ".jsonl", ".lock", ".xlsx"}, f"saved deals kept more than workbooks: {kept}"
        finally:
            stop(proc)
        # Next start remembers the folder (settings file), then the page turns it off again.
        proc = start(exe, port, env)
        try:
            listed = get_json(f"{url}/api/deals")
            assert len(listed["deals"]) == 2, listed
            post_files(f"{url}/api/workspace/off", {}, headers=DEALS)
            assert json.loads((d / "settings.json").read_text())["workspace"] is None
        finally:
            stop(proc)
        print("saved deals: turned on, saved 2, compared, remembered after restart, turned off")
    # Optional AI reader: its library is bundled. With no key it must say so plainly and send nothing.
    env = {k: v for k, v in os.environ.items() if not k.startswith("ANTHROPIC_")}
    with tempfile.TemporaryDirectory() as d:
        env["HOME"] = env["USERPROFILE"] = d  # no saved `ant auth login` either
        r = subprocess.run([exe, str(base["rent_roll"]), str(base["t12"]), "--om", str(extra["om"]), "--om-ai",
                            "--out", str(Path(d, "ai.xlsx"))], capture_output=True, text=True, timeout=180, env=env)
    out = r.stdout + r.stderr
    assert r.returncode != 0 and "no API key" in out, (r.returncode, out[-1500:])
    print("AI reader: bundled; with no API key it stops before sending anything")


def noi_in(workbook: bytes) -> float:
    """NOI as stored on the Model Link tab (oyu_t12_noi)."""
    from openpyxl import load_workbook

    assert zipfile.is_zipfile(io.BytesIO(workbook)), "not an xlsx"
    wb = load_workbook(io.BytesIO(workbook), data_only=True)
    sheet, ref = next(iter(wb.defined_names["oyu_t12_noi"].destinations))
    return float(wb[sheet][ref.replace("$", "")].value)


def main(exe: str) -> int:
    proc = subprocess.Popen([exe, "--no-browser", "--port", str(PORT)], stdout=subprocess.PIPE, stderr=subprocess.STDOUT, text=True)
    try:
        for _ in range(120):
            try:
                with urllib.request.urlopen(f"http://127.0.0.1:{PORT}/health", timeout=1) as r:
                    print("health:", r.read().decode())
                    break
            except Exception:
                if proc.poll() is not None:
                    print(proc.stdout.read())
                    raise SystemExit("the app exited before it answered")
                time.sleep(0.5)
        else:
            raise SystemExit("the app never answered /health")
        # Bound to this computer only: another address of this machine must not answer.
        try:
            other = socket.gethostbyname(socket.gethostname())
        except OSError:
            other = None
        if other and not other.startswith("127."):
            with socket.socket() as s:
                s.settimeout(1)
                assert s.connect_ex((other, PORT)) != 0, f"the app answered on {other}; it should only listen on 127.0.0.1"
        with urllib.request.urlopen(f"http://127.0.0.1:{PORT}/", timeout=10) as r:
            assert b"Own Your Underwriting" in r.read()
        xlsx = post_files(f"http://127.0.0.1:{PORT}/process", {
            "rent_roll": SAMPLES / "larkspur-flats-rent-roll.xlsx", "t12": SAMPLES / "larkspur-flats-t12.xlsx"})
        noi = noi_in(xlsx)
        assert abs(noi - EXPECTED["t12"]["noi"]) < 0.01, (noi, EXPECTED["t12"]["noi"])
        print(f"web: Larkspur Flats NOI {noi:,.2f} matches expected.json")
    finally:
        proc.terminate()
        try:
            proc.wait(timeout=10)
        except subprocess.TimeoutExpired:
            proc.kill()

    with tempfile.TemporaryDirectory() as d:
        out = Path(d, "underwriting.xlsx")
        r = subprocess.run([exe, str(SAMPLES / "larkspur-flats-rent-roll.xlsx"), str(SAMPLES / "larkspur-flats-t12.xlsx"), "--out", str(out)],
                           capture_output=True, text=True, timeout=180)
        print(r.stdout, r.stderr)
        assert r.returncode == 0, r.returncode
        noi = noi_in(out.read_bytes())
        assert abs(noi - EXPECTED["t12"]["noi"]) < 0.01, noi
        print(f"command line: NOI {noi:,.2f} matches")
        # PDFs need pdfminer's bundled data files, the part most likely to go missing in a packaged app.
        pdf = ROOT / "tests" / "fixtures" / "pdf"
        out = Path(d, "from-pdf.xlsx")
        r = subprocess.run([exe, "--rent-roll", str(pdf / "larkspur-rent-roll.pdf"), "--t12", str(pdf / "larkspur-t12.pdf"), "--out", str(out)],
                           capture_output=True, text=True, timeout=180)
        assert r.returncode == 0, (r.returncode, r.stdout[-2000:], r.stderr[-2000:])
        noi = noi_in(out.read_bytes())
        assert abs(noi - EXPECTED["t12"]["noi"]) < 0.01, noi
        print(f"PDF: NOI {noi:,.2f} matches")
        # A scanned T-12 (picture only) goes through OCR: the bundled Tesseract on Windows.
        out = Path(d, "from-scan.xlsx")
        r = subprocess.run([exe, "--t12", str(ROOT / "tests" / "fixtures" / "scan" / "larkspur-t12-scan.pdf"), "--out", str(out)],
                           capture_output=True, text=True, timeout=300)
        assert r.returncode == 0, (r.returncode, r.stdout[-2000:], r.stderr[-2000:])
        noi = noi_in(out.read_bytes())
        assert abs(noi - EXPECTED["t12"]["noi"]) < 0.01, noi
        print(f"scanned PDF (OCR): NOI {noi:,.2f} matches")
    everything_else(exe)
    print("smoke test passed")
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv[1]))
