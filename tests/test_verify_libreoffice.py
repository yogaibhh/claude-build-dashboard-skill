"""These tests open the workbook in a real spreadsheet engine (LibreOffice), change the
dropdown, recalculate, and compare every formula cell with pandas."""

import shutil

import pandas as pd
import pytest
from openpyxl import load_workbook

from build_dashboard import build
from conftest import base_spec, needs_soffice
from verify_dashboard import verify


@needs_soffice
def test_region_filter_recalculates_correctly(sample_csv, write_spec):
    spec_path = write_spec(base_spec())
    build(spec_path)
    report = verify(spec_path, max_values=2)
    assert report["status"] == "PASS", report["mismatches"]
    assert len(report["selections"]) == 3


@needs_soffice
def test_year_filter_recalculates_correctly(sample_csv, write_spec):
    spec = base_spec(filter={"column": "order_date", "by": "year"})
    spec_path = write_spec(spec)
    build(spec_path)
    report = verify(spec_path, max_values=3)
    assert report["status"] == "PASS", report["mismatches"]


@needs_soffice
def test_tricky_category_values(tmp_path, write_spec):
    """Values that SUMIFS would otherwise read as wildcards, operators or numbers."""
    vals = ["A*B", "Q?", "=x", ">5", "~tilde", "2024", "Plain"]
    df = pd.DataFrame({"kind": [vals[i % len(vals)] for i in range(70)],
                       "group": ["g1", "g2"] * 35,
                       "amount": [float(i) for i in range(70)]})
    df.to_csv(tmp_path / "sales.csv", index=False)
    spec = {"title": "tricky", "source": "sales.csv", "output": "o/t.xlsx",
            "filter": {"column": "kind"},
            "kpis": [{"label": "Total", "column": "amount", "agg": "sum"},
                     {"label": "Avg", "column": "amount", "agg": "avg"}],
            "charts": [{"type": "column", "title": "By group", "x": "group", "y": "amount"}]}
    spec_path = write_spec(spec)
    build(spec_path)
    report = verify(spec_path, max_values=10)
    assert report["status"] == "PASS", report["mismatches"]


@needs_soffice
def test_verifier_catches_a_broken_formula(sample_csv, write_spec, tmp_path):
    """Negative control: if a formula is wrong, the verifier must fail, not pass."""
    spec_path = write_spec(base_spec())
    m = build(spec_path)
    out = spec_path.parent / "out/test.xlsx"
    broken = tmp_path / "broken.xlsx"
    wb = load_workbook(out)
    cell = m["kpis"][0]["cell"].split("!")[1]
    wb["Dashboard"][cell].value = "=SUM(Data!$J$2:$J$10)"
    wb.save(broken)
    shutil.copy(out.with_suffix(".manifest.json"), broken.with_suffix(".manifest.json"))
    report = verify(spec_path, xlsx=broken, max_values=1)
    assert report["status"] == "FAIL"
