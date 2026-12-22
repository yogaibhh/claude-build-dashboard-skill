import json

import pytest
from openpyxl import load_workbook

from build_dashboard import build
from conftest import base_spec
from dashboard_core import SpecError


def test_build_writes_workbook_and_manifest(sample_csv, write_spec):
    spec_path = write_spec(base_spec())
    m = build(spec_path)
    out = spec_path.parent / "out/test.xlsx"
    assert out.exists() and out.with_suffix(".manifest.json").exists()
    assert all(c["ok"] for c in m["checks"])
    wb = load_workbook(out)
    assert wb.sheetnames[:2] == ["Dashboard", "Insights"]
    assert wb["Calc"].sheet_state == "hidden"
    dv = wb["Dashboard"].data_validations.dataValidation
    assert dv and "Calc" in dv[0].formula1
    assert wb["Dashboard"]["C4"].value == "(All)"
    assert len(m["kpis"]) == 5 and len(m["tables"]) == 5
    # the line chart is static by default, the rest follow the filter
    assert [t["reactive"] for t in m["tables"]] == [False, True, True, True, True]


def test_top_n_adds_other_row(sample_csv, write_spec):
    m = build(write_spec(base_spec()))
    top = next(t for t in m["tables"] if t["title"] == "Top products")
    assert len(top["rows"]) == 6 and top["rows"][-1]["label"] == "Other"


def test_top_n_without_other(sample_csv, write_spec):
    charts = [{"type": "bar", "title": "Top products", "x": "product", "y": "revenue",
               "top_n": 5, "other": False}]
    m = build(write_spec(base_spec(charts=charts)))
    assert [r["label"] for r in m["tables"][0]["rows"]][-1] != "Other"
    assert len(m["tables"][0]["rows"]) == 5


def test_chart_on_filter_dimension_stays_static(sample_csv, write_spec):
    spec = base_spec(charts=[{"type": "column", "title": "By region", "x": "region",
                              "y": "revenue"}])
    m = build(write_spec(spec))
    assert m["tables"][0]["reactive"] is False
    assert any("stays static" in n for n in m["notes"])


def test_no_filter(sample_csv, write_spec):
    m = build(write_spec(base_spec(filter=None)))
    assert m["filter"] is None
    assert not any(k["reactive"] for k in m["kpis"])


@pytest.mark.parametrize("bad, msg", [
    ({"kpis": [{"label": "x", "agg": "median", "column": "revenue"}]}, "agg must be"),
    ({"kpis": [{"label": "x", "agg": "sum"}]}, "needs a \"column\""),
    ({"charts": [{"type": "pie", "title": "p", "x": "region", "y": "revenue"}]}, "type must be"),
    ({"filter": {"column": "product"}, "charts": []}, None),
    ({"kpis": [{"label": "x", "agg": "sum", "column": "nope"}], "charts": []}, "not in the data"),
])
def test_spec_errors(sample_csv, write_spec, bad, msg):
    spec = base_spec(**bad)
    if msg is None:  # 30 products is fine (<= 30); 31 would not be
        build(write_spec(spec))
        return
    with pytest.raises(SpecError, match=msg):
        build(write_spec(spec))


def test_too_many_filter_values(tmp_path, write_spec):
    import pandas as pd
    pd.DataFrame({"shop": [f"S{i}" for i in range(40)], "sales": range(40)}).to_csv(
        tmp_path / "sales.csv", index=False)
    spec = {"title": "t", "source": "sales.csv", "output": "o.xlsx",
            "filter": {"column": "shop"}, "kpis": [{"label": "s", "column": "sales", "agg": "sum"}]}
    with pytest.raises(SpecError, match="unusable"):
        build(write_spec(spec))


def test_indonesian_labels(sample_csv, write_spec):
    m = build(write_spec(base_spec(lang="id")))
    wb = load_workbook(json.loads(json.dumps(m))["output"])
    assert "Temuan" in wb.sheetnames and "Tentang" in wb.sheetnames


def test_xlsx_and_parquet_sources(sample_csv, write_spec, tmp_path):
    import pandas as pd
    df = pd.read_csv(sample_csv)
    df.to_excel(tmp_path / "sales.xlsx", index=False)
    m = build(write_spec(base_spec(source="sales.xlsx"), "x.json"))
    assert all(c["ok"] for c in m["checks"])
    pytest.importorskip("pyarrow")
    df.to_parquet(tmp_path / "sales.parquet")
    m = build(write_spec(base_spec(source="sales.parquet", output="out/p.xlsx"), "p.json"))
    assert all(c["ok"] for c in m["checks"])


def test_unknown_field_gets_a_suggestion(sample_csv, write_spec):
    spec = base_spec()
    spec["charts"][1]["agregate"] = "avg"
    with pytest.raises(SpecError, match='did you mean "agg"'):
        build(write_spec(spec))


def test_filter_default_sets_dropdown_and_cached_values(sample_csv, write_spec):
    import pandas as pd
    spec = base_spec(filter={"column": "region", "default": "East"})
    path = write_spec(spec)
    m = build(path)
    wb = load_workbook(m["output"])
    assert wb["Dashboard"]["C4"].value == "East"
    df = pd.read_csv(path.parent / "sales.csv")
    assert m["kpis"][0]["cached"] == df.loc[df.region == "East", "revenue"].sum()
    assert all(c["ok"] for c in m["checks"])


def test_filter_default_must_exist(sample_csv, write_spec):
    with pytest.raises(SpecError, match="not one of the filter values"):
        build(write_spec(base_spec(filter={"column": "region", "default": "Mars"})))


def test_compare_previous_year_cached_value(sample_csv, write_spec):
    import pandas as pd
    kpis = [{"label": "Revenue", "column": "revenue", "agg": "sum", "compare": "previous_year"}]
    path = write_spec(base_spec(kpis=kpis))
    m = build(path)
    df = pd.read_csv(path.parent / "sales.csv", parse_dates=["order_date"])
    last = df.order_date.dt.year.max()
    cut = df.loc[df.order_date.dt.year == last, "order_date"].dt.month.max()
    sub = df[df.order_date.dt.month <= cut]
    cur = sub.loc[sub.order_date.dt.year == last, "revenue"].sum()
    prev = sub.loc[sub.order_date.dt.year == last - 1, "revenue"].sum()
    assert m["kpis"][0]["compare_cached"] == pytest.approx(cur / prev - 1)


def test_compare_rejects_quarter_filter(sample_csv, write_spec):
    kpis = [{"label": "Revenue", "column": "revenue", "agg": "sum", "compare": "previous_year"}]
    spec = base_spec(kpis=kpis, filter={"column": "order_date", "by": "quarter"})
    with pytest.raises(SpecError, match="quarter"):
        build(write_spec(spec))


def test_reactive_bars_are_live_sorted(sample_csv, write_spec):
    m = build(write_spec(base_spec(filter={"column": "region", "default": "North"})))
    cat = next(t for t in m["tables"] if t["title"] == "By category")
    assert cat["sorted"] and len(cat["sorted"]["label_cells"]) == len(cat["rows"])
    stacked = next(t for t in m["tables"] if t["title"] == "Channel x year")
    assert stacked["sorted"] is None  # multi-series charts keep a fixed order


def test_sort_can_be_turned_off(sample_csv, write_spec):
    charts = [{"type": "bar", "title": "By category", "x": "category", "y": "revenue",
               "sort": False}]
    m = build(write_spec(base_spec(charts=charts)))
    assert m["tables"][0]["sorted"] is None


@pytest.mark.parametrize("theme", ["ocean", "forest", "sunset", "slate"])
def test_every_theme_builds(sample_csv, write_spec, theme):
    m = build(write_spec(base_spec(theme=theme), f"{theme}.json"))
    assert all(c["ok"] for c in m["checks"])
    ws = load_workbook(m["output"])["Dashboard"]
    assert ws["B1"].font.color.rgb.endswith("FFFFFF")  # white title on the header band
    assert ws.print_area


def test_unknown_theme(sample_csv, write_spec):
    with pytest.raises(SpecError, match="theme must be one of"):
        build(write_spec(base_spec(theme="neon")))
