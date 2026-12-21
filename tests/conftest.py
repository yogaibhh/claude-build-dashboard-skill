import json
import shutil
import sys
from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "scripts"))
sys.path.insert(0, str(ROOT / "examples"))

HAS_SOFFICE = bool(shutil.which("soffice") or shutil.which("libreoffice"))
needs_soffice = pytest.mark.skipif(not HAS_SOFFICE, reason="LibreOffice not installed")


@pytest.fixture()
def sample_csv(tmp_path):
    from make_sample_data import generate
    import csv
    rows = generate(600, seed=3)
    p = tmp_path / "sales.csv"
    with p.open("w", newline="", encoding="utf-8") as f:
        w = csv.DictWriter(f, fieldnames=list(rows[0]))
        w.writeheader()
        w.writerows(rows)
    return p


@pytest.fixture()
def write_spec(tmp_path):
    def _write(spec: dict, name="spec.json") -> Path:
        p = tmp_path / name
        p.write_text(json.dumps(spec), encoding="utf-8")
        return p
    return _write


def base_spec(**over):
    spec = {
        "title": "Test dashboard",
        "source": "sales.csv",
        "output": "out/test.xlsx",
        "date_column": "order_date",
        "filter": {"column": "region"},
        "kpis": [
            {"label": "Revenue", "column": "revenue", "agg": "sum"},
            {"label": "Orders", "agg": "count"},
            {"label": "Avg price", "column": "unit_price", "agg": "avg"},
            {"label": "Min units", "column": "units", "agg": "min"},
            {"label": "Max order", "column": "revenue", "agg": "max"},
        ],
        "charts": [
            {"type": "line", "title": "Trend", "x": "order_date", "y": "revenue", "bucket": "month"},
            {"type": "bar", "title": "By category", "x": "category", "y": "revenue"},
            {"type": "stacked_column", "title": "Channel x year", "x": "channel",
             "series": "@year", "y": "revenue"},
            {"type": "bar", "title": "Top products", "x": "product", "y": "revenue", "top_n": 5},
            {"type": "grouped_column", "title": "Avg price", "x": "channel", "series": "category",
             "y": "unit_price", "agg": "avg"},
        ],
    }
    spec.update(over)
    return spec
