"""Render the Dashboard sheet to PNG so the layout can be looked at before handing over.

Usage:
    python render_preview.py <dashboard.xlsx> [--out <dir>] [--pages 2] [--dpi 80]

Uses LibreOffice (headless) to print the workbook's first pages to PDF, then `pdftoppm`
(poppler) to turn them into PNGs. The Dashboard sheet is first in the workbook and is set
to print landscape, one page wide, so page 1 shows the title, filter, KPI cards and the
first charts. If `pdftoppm` is missing it stops at the PDF and says so.

LibreOffice draws Excel charts slightly differently from Excel and Google Sheets (fonts,
label spacing), so treat the image as a layout check, not a pixel-exact screenshot.
"""

from __future__ import annotations

import argparse
import json
import shutil
import subprocess
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from verify_dashboard import find_soffice  # noqa: E402


def render(xlsx: Path, out_dir: Path, pages: int = 2, dpi: int = 80) -> dict:
    soffice = find_soffice()
    if not soffice:
        return {"status": "SKIPPED", "reason": "LibreOffice (soffice) not found"}
    out_dir.mkdir(parents=True, exist_ok=True)
    page_range = json.dumps({"PageRange": {"type": "string", "value": f"1-{pages}"}})
    cmd = [soffice, "--headless", "--norestore", "--convert-to",
           f"pdf:calc_pdf_Export:{page_range}", "--outdir", str(out_dir), str(xlsx)]
    res = subprocess.run(cmd, capture_output=True, text=True, timeout=300)
    pdf = out_dir / (xlsx.stem + ".pdf")
    if res.returncode != 0 or not pdf.exists():
        return {"status": "FAILED", "reason": res.stderr or res.stdout}
    pdftoppm = shutil.which("pdftoppm")
    if not pdftoppm:
        return {"status": "PDF_ONLY", "pdf": str(pdf.resolve()),
                "reason": "pdftoppm (poppler-utils) not found; open the PDF instead"}
    prefix = out_dir / f"{xlsx.stem}_preview"
    subprocess.run([pdftoppm, "-r", str(dpi), "-png", "-f", "1", "-l", str(pages), str(pdf),
                    str(prefix)], check=True, timeout=120)
    pngs = sorted(str(p.resolve()) for p in out_dir.glob(f"{xlsx.stem}_preview*.png"))
    return {"status": "OK", "pdf": str(pdf.resolve()), "png": pngs}


def main() -> None:
    parser = argparse.ArgumentParser()
    parser.add_argument("xlsx")
    parser.add_argument("--out", help="output folder (default: <xlsx folder>/preview)")
    parser.add_argument("--pages", type=int, default=2)
    parser.add_argument("--dpi", type=int, default=80)
    args = parser.parse_args()
    xlsx = Path(args.xlsx)
    out = Path(args.out) if args.out else xlsx.parent / "preview"
    report = render(xlsx, out, args.pages, args.dpi)
    print(json.dumps(report, indent=2))
    sys.exit(0 if report["status"] in ("OK", "PDF_ONLY") else 4)


if __name__ == "__main__":
    main()
