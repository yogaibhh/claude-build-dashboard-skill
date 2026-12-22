"""Prove the dashboard's filter really works: recalculate it in LibreOffice for every
filter value and compare each KPI card and chart-table cell with pandas.

Usage:
    python verify_dashboard.py <spec.json> [--xlsx <built.xlsx>] [--max-values 6]

xlsxwriter never evaluates formulas, so the numbers you see on first open are cached
values computed in Python. This script is the check that the FORMULAS (what Excel or
Google Sheets will compute once someone changes the dropdown) give the same numbers.

For each filter value it: sets Dashboard!C4 with openpyxl, has LibreOffice (headless)
fully recalculate and re-save the file, reads the computed values back, and compares them
with an independent pandas computation. Exit code 0 = every cell matched.

Needs LibreOffice (`soffice` on PATH, or set SOFFICE=/path/to/soffice) and openpyxl.
If LibreOffice is missing it says so and exits with code 4, without pretending to pass.
"""

from __future__ import annotations

import argparse
import json
import os
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from dashboard_core import (  # noqa: E402
    ALL, close, expected_delta, expected_value, load_spec, prepare, read_any, resolve)

RECALC_ALWAYS = """<?xml version="1.0" encoding="UTF-8"?>
<oor:items xmlns:oor="http://openoffice.org/2001/registry"
           xmlns:xs="http://www.w3.org/2001/XMLSchema"
           xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">
<item oor:path="/org.openoffice.Office.Calc/Formula/Load">
  <prop oor:name="OOXMLRecalcMode" oor:op="fuse"><value>0</value></prop></item>
<item oor:path="/org.openoffice.Office.Calc/Formula/Load">
  <prop oor:name="ODFRecalcMode" oor:op="fuse"><value>0</value></prop></item>
</oor:items>
"""


def find_soffice() -> str | None:
    env = os.environ.get("SOFFICE")
    if env and Path(env).exists():
        return env
    for name in ("soffice", "libreoffice"):
        hit = shutil.which(name)
        if hit:
            return hit
    for cand in (r"C:\Program Files\LibreOffice\program\soffice.exe",
                 "/Applications/LibreOffice.app/Contents/MacOS/soffice"):
        if Path(cand).exists():
            return cand
    return None


def recalc(soffice: str, src: Path, out_dir: Path, profile: Path) -> Path:
    """Open src in LibreOffice with 'always recalculate', save a copy as xlsx."""
    out_dir.mkdir(parents=True, exist_ok=True)
    cmd = [soffice, f"-env:UserInstallation={profile.as_uri()}", "--headless",
           "--norestore", "--convert-to", "xlsx:Calc MS Excel 2007 XML",
           "--outdir", str(out_dir), str(src)]
    res = subprocess.run(cmd, capture_output=True, text=True, timeout=300)
    out = out_dir / (src.stem + ".xlsx")
    if res.returncode != 0 or not out.exists():
        raise RuntimeError(f"LibreOffice failed: {res.stderr or res.stdout}")
    return out


def read_cell(wb, ref: str):
    sheet, cell = ref.split("!")
    return wb[sheet][cell.replace("$", "")].value


def verify(spec_path: Path, xlsx: Path | None = None, max_values: int = 6) -> dict:
    from openpyxl import load_workbook

    spec = load_spec(spec_path)
    xlsx = xlsx or resolve(spec, spec["output"])
    manifest = json.loads(xlsx.with_suffix(".manifest.json").read_text(encoding="utf-8"))
    df, _ = prepare(read_any(resolve(spec, spec["source"]), spec.get("sheet")), spec)

    soffice = find_soffice()
    if not soffice:
        return {"status": "SKIPPED", "reason": "LibreOffice (soffice) not found"}

    fs = manifest.get("filters", [])
    scenarios = selection_scenarios(fs, max_values)
    results, mismatches = [], []
    with tempfile.TemporaryDirectory() as tmp:
        tmp = Path(tmp)
        profile = tmp / "lo-profile"
        (profile / "user").mkdir(parents=True)
        (profile / "user" / "registrymodifications.xcu").write_text(RECALC_ALWAYS)
        for i, sels in enumerate(scenarios):
            wb = load_workbook(xlsx)
            for f, sel in zip(fs, sels):
                sheet, ref = f["cell"].split("!")
                cell = wb[sheet][ref]
                cell.value = sel
                if isinstance(sel, str):
                    cell.data_type = "s"  # what a dropdown pick stores, even for "=x"
            staged = tmp / f"in_{i}" / "dash.xlsx"
            staged.parent.mkdir()
            wb.save(staged)
            computed = load_workbook(recalc(soffice, staged, tmp / f"out_{i}", profile),
                                     data_only=True)
            label = dict(zip([f["label"] for f in fs], sels)) or "(no filter)"

            def active(idx):
                return [(fs[j]["column"], sels[j]) for j in (idx or [])]

            def check(ref, exp, what):
                got = read_cell(computed, ref)
                if not close(got, exp):
                    mismatches.append({"filters": label, "cell": ref, "what": what,
                                       "got": got, "expected": exp})

            n_cells = 0
            for k in manifest["kpis"]:
                check(k["cell"], expected_value(df, k["agg"], k["y"],
                                                filters=active(k.get("filters"))), k["label"])
                n_cells += 1
                if k.get("compare_cell"):
                    yi = k.get("compare_year_filter")
                    exp = expected_delta(df, k["agg"], k["y"], active(k.get("compare_filters")),
                                         sels[yi] if yi is not None else None)
                    check(k["compare_cell"], exp, f'{k["label"]} vs previous year')
                    n_cells += 1
            for t in manifest["tables"]:
                flt = active(t.get("filters"))
                for row in t["rows"]:
                    exp = expected_value(df, t["agg"], t["y"], where=row.get("where"),
                                         exclude=row.get("exclude"), include=row.get("include"),
                                         filters=flt)
                    check(row["cell"], exp, f'{t["title"]} / {row["label"]} / {row["series"]}')
                    n_cells += 1
                s = t.get("sorted")
                if s:  # the live-sorted copy must be the same rows, largest first
                    n = len(s["label_cells"])
                    base = t["rows"][:n]
                    vals = [expected_value(df, t["agg"], t["y"], where=r.get("where"),
                                           filters=flt) for r in base]
                    order = sorted(range(n), key=lambda q: (-(vals[q] or 0), q))
                    for k, src in enumerate(order):
                        got_l = read_cell(computed, s["label_cells"][k])
                        got_v = read_cell(computed, s["value_cells"][k])
                        n_cells += 2
                        if str(got_l) != str(base[src]["label"]) or not close(got_v, vals[src]):
                            mismatches.append({"filters": label, "cell": s["value_cells"][k],
                                               "what": f'{t["title"]} sorted #{k + 1}',
                                               "got": [got_l, got_v],
                                               "expected": [base[src]["label"], vals[src]]})
            results.append({"filters": label, "cells_checked": n_cells})
    return {"status": "PASS" if not mismatches else "FAIL", "engine": "LibreOffice",
            "selections": results, "mismatches": mismatches[:50],
            "n_mismatches": len(mismatches)}


def selection_scenarios(fs: list, max_values: int) -> list[tuple]:
    """(All) everywhere; then each filter on its own; then the filters combined."""
    base = tuple(ALL for _ in fs)
    out = [base]
    for i, f in enumerate(fs):
        for v in f["values"][:max_values]:
            s = list(base)
            s[i] = v
            out.append(tuple(s))
    if len(fs) > 1:
        for k in range(min(max_values, min(len(f["values"]) for f in fs))):
            combo = tuple(f["values"][(k + i) % len(f["values"])] for i, f in enumerate(fs))
            if combo not in out:
                out.append(combo)
    return out


def main() -> None:
    parser = argparse.ArgumentParser()
    parser.add_argument("spec")
    parser.add_argument("--xlsx", help="workbook to check (default: the spec's output)")
    parser.add_argument("--max-values", type=int, default=6,
                        help="how many filter values to try besides (All)")
    args = parser.parse_args()
    report = verify(Path(args.spec), Path(args.xlsx) if args.xlsx else None, args.max_values)
    print(json.dumps(report, indent=2, default=str))
    sys.exit({"PASS": 0, "FAIL": 1, "SKIPPED": 4}[report["status"]])


if __name__ == "__main__":
    main()
