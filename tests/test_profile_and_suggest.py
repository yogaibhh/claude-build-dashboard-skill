import json
import subprocess
import sys

from conftest import ROOT


def run(*args):
    return subprocess.run([sys.executable, *map(str, args)], capture_output=True, text=True,
                          check=True)


def test_profiler_roles_and_filter_candidates(sample_csv, tmp_path):
    run(ROOT / "scripts/profile_for_dashboard.py", sample_csv, "--out", tmp_path / "p")
    prof = json.loads((tmp_path / "p/profile.json").read_text())
    roles = {c["name"]: c["role"] for c in prof["raw"]["columns"]}
    assert roles["order_id"] == "identifier"
    assert roles["order_date"] == "date"
    assert roles["region"] == "categorical"
    assert roles["revenue"] == "measure"
    names = [c["column"] for c in prof["filter_candidates"]]
    assert "region" in names and "product" not in names  # 30 values is too many for a dropdown


def test_suggest_spec_builds(sample_csv, tmp_path):
    from build_dashboard import build
    run(ROOT / "scripts/profile_for_dashboard.py", sample_csv, "--out", tmp_path / "p")
    run(ROOT / "scripts/suggest_spec.py", tmp_path / "p/profile.json", "--out", tmp_path / "s.json")
    spec = json.loads((tmp_path / "s.json").read_text())
    assert 1 <= len(spec["kpis"]) <= 6 and 1 <= len(spec["charts"]) <= 6
    assert spec["kpis"][0]["column"] == "revenue"
    m = build(tmp_path / "s.json")
    assert all(c["ok"] for c in m["checks"])


def test_check_deps_reports_json():
    out = run(ROOT / "scripts/check_deps.py", "--formats", "tabular")
    data = json.loads(out.stdout)
    assert "pandas" in data["available"]
