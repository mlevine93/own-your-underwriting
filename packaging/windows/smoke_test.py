"""Check a built app actually works: start it, wait for it to answer, run the sample deal through it.

    python packaging/windows/smoke_test.py path/to/OwnYourUnderwriting(.exe)

Needs openpyxl (to read the workbook back). Checks:
1. the app starts, answers /health on 127.0.0.1, and only there;
2. the Larkspur Flats sample goes through /process and comes back as a workbook with the right NOI;
3. files given on the command line (or dropped on the icon) go through the command line instead: Excel, PDF, and
   a scanned PDF read with OCR (on Windows, the Tesseract copy bundled next to the app).
"""

from __future__ import annotations

import io
import json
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


def post_files(url: str, files: dict[str, Path]) -> bytes:
    boundary = uuid.uuid4().hex
    body = io.BytesIO()
    for field, path in files.items():
        body.write(f"--{boundary}\r\nContent-Disposition: form-data; name=\"{field}\"; filename=\"{path.name}\"\r\n"
                   "Content-Type: application/octet-stream\r\n\r\n".encode())
        body.write(path.read_bytes())
        body.write(b"\r\n")
    body.write(f"--{boundary}--\r\n".encode())
    req = urllib.request.Request(url, data=body.getvalue(), headers={"Content-Type": f"multipart/form-data; boundary={boundary}"})
    with urllib.request.urlopen(req, timeout=120) as r:
        return r.read()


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
    print("smoke test passed")
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv[1]))
