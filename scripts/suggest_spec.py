"""Draft a dashboard spec from profile.json, following references/chart-selection-rules.md.

Usage:
    python suggest_spec.py <profile.json> --out <spec.json> [--title "..."] [--lang en|id]

The draft is a starting point for the Step 4 preview, not a decision: Claude reviews it,
adjusts it to what the user cares about, shows the plan, and only builds after the user
confirms. Deterministic: the same profile always gives the same draft.
"""

from __future__ import annotations

import argparse
import json
import os
import re
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from indonesia_provinces import province_code  # noqa: E402

RELEVANCE = [
    re.compile(r"revenue|sales|amount|total|gmv|omzet|pendapatan|penjualan|nilai", re.I),
    re.compile(r"units|quantity|qty|count|volume|jumlah", re.I),
]
AVG_RE = re.compile(r"price|rate|score|avg|average|ratio|share|pct|percent|harga|rating", re.I)
MAX_KPIS, MAX_CHARTS = 6, 6


def nice(name: str) -> str:
    return name.replace("_", " ").strip().title()


def measure_rank(col: dict) -> tuple:
    name = col["name"]
    rel = next((i for i, rx in enumerate(RELEVANCE) if rx.search(name)), len(RELEVANCE))
    return (rel, col.get("missing_pct", 0), name)


def suggest(profile: dict, title: str | None = None, lang: str = "en",
            spec_dir: Path | None = None) -> dict:
    if profile.get("mode") == "precomputed":
        pre = profile["precomputed"]
        if not pre.get("row_level_source"):
            raise SystemExit("precomputed mode without a row-level table: the filter engine "
                             "needs row-level data, so write a custom static script instead "
                             "(see SKILL.md, fallback path)")
        table, source = pre["row_level_profile"], pre["row_level_source"]
    else:
        table, source = profile["raw"], profile["raw"]["source_file"]
    cols = table["columns"]
    measures = sorted([c for c in cols if c["role"] == "measure"], key=measure_rank)
    if not measures:
        raise SystemExit("no numeric measure column: nothing to put on KPI cards or charts")
    dates = sorted([c for c in cols if c["role"] == "date"],
                   key=lambda c: (-c.get("n_years", 0), -c.get("span_days", 0)))
    cats = [c for c in cols if c["role"] == "categorical"]
    cats.sort(key=lambda c: (not c.get("business_name_match"), c["n_unique"] > 15,
                             c["n_unique"], c["name"]))
    primary = measures[0]
    p_agg = primary.get("suggested_agg", "sum")

    spec: dict = {
        "title": title or f"{nice(Path(source).stem)} Dashboard",
        "subtitle": "",
        "source": os.path.relpath(source, spec_dir) if spec_dir else source,
        "output": f"dashboard/{Path(source).stem}_dashboard.xlsx",
        "lang": lang,
    }
    date = dates[0] if dates else None
    if date:
        spec["date_column"] = date["name"]

    # ---- filter: the profiler's top-ranked candidate
    fc = (profile.get("filter_candidates") or
          profile.get("precomputed", {}).get("filter_candidates") or [])
    filt = None
    if fc:
        top = fc[0]
        if top["kind"] == "date":
            filt = {"column": top["column"], "by": "year", "label": "Year"}
            spec["date_column"] = top["column"]
        else:
            filt = {"column": top["column"], "label": nice(top["column"])}
    spec["filter"] = filt

    # ---- KPI cards
    kpis = []
    for m in measures[:MAX_KPIS - 1]:
        agg = "avg" if AVG_RE.search(m["name"]) else m.get("suggested_agg", "sum")
        label = ("Total " if agg == "sum" else "Avg ") + nice(m["name"])
        k = {"label": label, "column": m["name"], "agg": agg}
        if agg == "avg":
            k["format"] = "#,##0.00"
        kpis.append(k)
    kpis.insert(1 if kpis else 0, {"label": "Records", "agg": "count"})
    if date and date.get("n_years", 0) >= 2 and not (filt and filt.get("by") == "quarter"):
        for k in kpis[:2]:  # headline cards: change vs the same months last year
            k["compare"] = "previous_year"
    if filt and filt.get("by") == "year" and date and date.get("max"):
        filt["default"] = int(str(date["max"])[:4])  # open on the latest year
    spec["kpis"] = kpis[:MAX_KPIS]

    # ---- charts
    charts = []
    y = primary["name"]
    if date:
        span = date.get("span_days", 0)
        bucket = "day" if span <= 90 else ("month" if span <= 4 * 366 else "year")
        charts.append({"type": "line", "title": f"{nice(y)} over time", "x": date["name"],
                       "y": y, "agg": p_agg, "bucket": bucket})
    for c in cats:
        if len(charts) >= MAX_CHARTS - 1:
            break
        if c["n_unique"] > 15:
            charts.append({"type": "bar", "title": f"Top 10 {nice(c['name'])} by {nice(y)}",
                           "x": c["name"], "y": y, "agg": p_agg, "top_n": 10})
        else:
            typ = "bar" if c["n_unique"] > 8 else "column"
            charts.append({"type": typ, "title": f"{nice(y)} by {nice(c['name'])}",
                           "x": c["name"], "y": y, "agg": p_agg})
    small = [c for c in cats if c["n_unique"] <= 12]
    stack_type = "stacked_column" if p_agg == "sum" else "grouped_column"
    if len(charts) < MAX_CHARTS and small:
        if date and date.get("n_years", 0) >= 2 and not (filt and filt.get("by") == "year"):
            charts.append({"type": stack_type,
                           "title": f"{nice(y)} by {nice(small[0]['name'])} and year",
                           "x": small[0]["name"], "series": "@year", "y": y, "agg": p_agg})
        elif len(small) >= 2:
            a, b = small[0], small[1]
            if b["n_unique"] <= 8:
                charts.append({"type": stack_type,
                               "title": f"{nice(y)} by {nice(a['name'])} and {nice(b['name'])}",
                               "x": a["name"], "series": b["name"], "y": y, "agg": p_agg})
    spec["charts"] = charts[:MAX_CHARTS]
    # a column of Indonesian province names gets the province map
    for c in cats + [c for c in cols if c["role"] == "identifier"]:
        vals = c.get("values") or []
        if vals and sum(province_code(v) is not None for v in vals) / len(vals) >= 0.6:
            spec["map"] = {"column": c["name"], "y": y, "agg": p_agg,
                           "title": f"{nice(y)} by province"}
            break
    not_shown = [m["name"] for m in measures[MAX_KPIS - 1:]]
    if not_shown:
        spec["_not_surfaced"] = not_shown
    return spec


def main() -> None:
    parser = argparse.ArgumentParser()
    parser.add_argument("profile")
    parser.add_argument("--out", required=True)
    parser.add_argument("--title")
    parser.add_argument("--lang", default="en", choices=["en", "id"])
    args = parser.parse_args()
    profile = json.loads(Path(args.profile).read_text(encoding="utf-8"))
    out = Path(args.out)
    spec = suggest(profile, args.title, args.lang, out.resolve().parent)
    out.parent.mkdir(parents=True, exist_ok=True)
    out.write_text(json.dumps(spec, indent=2), encoding="utf-8")
    print(json.dumps(spec, indent=2))


if __name__ == "__main__":
    main()
