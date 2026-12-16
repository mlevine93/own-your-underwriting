"""Build tests/fixtures/scan/: "office scans" of our own synthetic PDF reports, for the OCR reader (oyu/ocr.py).

Each file is a picture-only copy of a text PDF we already have, made the way a typical office scanner makes one:
200 dpi, gray, the page a little crooked, a few specks, slightly dingy paper. The text layer is gone, so the only way
to read it is OCR.

  larkspur-rent-roll-scan.pdf   from tests/fixtures/pdf/larkspur-rent-roll.pdf  (answers: samples/expected.json)
  larkspur-t12-scan.pdf         from tests/fixtures/pdf/larkspur-t12.pdf        (answers: samples/expected.json)
  wrenfield-t12-scan.pdf        from samples/wrenfield-commons/wrenfield-commons-t12.pdf (answers: its expected.json)

The rough Wrenfield scans in samples/wrenfield-commons/ (110 dpi, blurred) are the hard case; these are the normal one.
Because the data is the same, the right answers are the ones already written for the source files; expected.json here
says which is which. Nothing here is read by our parser to make the answers.

Needs pypdfium2 and Pillow (pip install -e ".[dev]").
"""

from __future__ import annotations

import io
import json
import random
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
OUT = ROOT / "tests" / "fixtures" / "scan"
SOURCES = {
    "larkspur-rent-roll-scan.pdf": ("tests/fixtures/pdf/larkspur-rent-roll.pdf", "samples/expected.json", "rent_roll"),
    "larkspur-t12-scan.pdf": ("tests/fixtures/pdf/larkspur-t12.pdf", "samples/expected.json", "t12"),
    "wrenfield-t12-scan.pdf": ("samples/wrenfield-commons/wrenfield-commons-t12.pdf", "samples/wrenfield-commons/expected.json", "t12"),
}


def office_scan(src: bytes, dpi: int = 200, seed: int = 11) -> bytes:
    """A picture-only copy: gray, turned by up to half a degree, light blur, a few specks, dingy paper."""
    import pypdfium2 as pdfium
    from PIL import Image, ImageFilter

    r = random.Random(seed)
    doc = pdfium.PdfDocument(src)
    pages = []
    for i in range(len(doc)):
        im = doc[i].render(scale=dpi / 72, grayscale=True).to_pil().convert("L")
        im = im.rotate(r.uniform(-0.5, 0.5), resample=Image.BICUBIC, expand=False, fillcolor=255)
        im = im.filter(ImageFilter.GaussianBlur(0.3))
        px = im.load()
        w, h = im.size
        for _ in range(w * h // 4000):  # specks
            px[r.randrange(w), r.randrange(h)] = r.randint(90, 200)
        im = im.point(lambda v: min(255, int(v * 0.95 + 8)))  # dingy paper
        pages.append(im)
    doc.close()
    buf = io.BytesIO()
    pages[0].save(buf, "PDF", resolution=dpi, save_all=True, append_images=pages[1:], quality=70,
                  creationDate=None, modDate=None, title="Scan", producer="", creator="")
    return buf.getvalue()


def main() -> None:
    OUT.mkdir(parents=True, exist_ok=True)
    answers = {}
    for name, (src, expected, kind) in SOURCES.items():
        (OUT / name).write_bytes(office_scan((ROOT / src).read_bytes()))
        answers[name] = {"source": src, "expected": expected, "kind": kind}
        print("wrote", OUT / name)
    (OUT / "expected.json").write_text(json.dumps(answers, indent=2) + "\n")


if __name__ == "__main__":
    main()
