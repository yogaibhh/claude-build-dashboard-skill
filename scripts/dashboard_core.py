"""Shared pieces of the build-dashboard engine: reading data, validating a spec,
deriving the helper columns the formulas filter on, and computing expected values.

`build_dashboard.py` uses these to write cached formula values and run its sanity check;
`verify_dashboard.py` uses the same expected-value function to check what a real
spreadsheet engine (LibreOffice) computes from the formulas. The formulas themselves are
only ever written by `build_dashboard.py`, so the two sides stay independent.
"""

from __future__ import annotations

import json
import math
from pathlib import Path

import pandas as pd

AGGS = {"sum", "count", "avg", "min", "max"}
CHART_TYPES = {"line", "bar", "column", "stacked_column", "grouped_column"}
BUCKETS = {"day", "month", "quarter", "year"}
FILTER_BY = {"year", "quarter"}
PSEUDO = {"@year": "_year", "@quarter": "_yq_label", "@month": "_ym_label"}
ALL = "(All)"
MAX_KPIS = 6
MAX_CHARTS = 6
MAX_FILTER_VALUES = 30
MAX_SERIES = 8


THEMES = ("ocean", "forest", "sunset", "slate")
MAX_FILTERS = 3
TOP_KEYS = {"title", "subtitle", "source", "sheet", "output", "lang", "theme", "author", "about",
            "filters", "map",
            "date_column", "filter", "kpis", "charts", "data_columns", "insights_extra"}
FILTER_KEYS = {"column", "by", "label", "default"}
MAP_KEYS = {"column", "y", "agg", "title", "format", "reactive"}
KPI_KEYS = {"label", "column", "agg", "format", "reactive", "note", "compare"}
CHART_KEYS = {"type", "title", "x", "y", "agg", "series", "bucket", "split_by_year", "top_n",
              "other", "reactive", "format", "series_name", "sort"}


class SpecError(ValueError):
    """The spec asks for something the engine can't build. The message says what to fix."""


# ---------------------------------------------------------------- reading

def read_any(path: Path, sheet: str | int | None = None) -> pd.DataFrame:
    suffix = path.suffix.lower()
    if suffix in (".csv", ".tsv"):
        return pd.read_csv(path, sep="\t" if suffix == ".tsv" else ",")
    if suffix in (".xlsx", ".xlsm"):
        return pd.read_excel(path, sheet_name=sheet if sheet is not None else 0)
    if suffix == ".parquet":
        return pd.read_parquet(path)
    if suffix in (".jsonl", ".ndjson"):
        return pd.read_json(path, lines=True)
    if suffix == ".json":
        obj = json.loads(path.read_text(encoding="utf-8"))
        return pd.json_normalize(obj) if isinstance(obj, list) else pd.json_normalize([obj])
    raise SpecError(f"unsupported file type: {suffix} (use csv, tsv, xlsx, parquet, json, jsonl)")


def load_spec(spec_path: Path) -> dict:
    spec = json.loads(spec_path.read_text(encoding="utf-8"))
    spec["_base_dir"] = str(spec_path.resolve().parent)
    validate_spec(spec)
    return spec


def resolve(spec: dict, rel: str) -> Path:
    p = Path(rel)
    return p if p.is_absolute() else Path(spec["_base_dir"]) / p


# ---------------------------------------------------------------- validation

def _check_keys(obj: dict, allowed: set[str], where: str) -> None:
    """Reject unknown fields (a typo like "agregate" would otherwise be silently ignored).
    Keys starting with "_" are free-form notes and are ignored."""
    import difflib
    for key in obj:
        if key.startswith("_") or key in allowed:
            continue
        same_start = [a for a in sorted(allowed) if a[:2] == key[:2].lower()]
        hint = (difflib.get_close_matches(key, same_start, n=1, cutoff=0.3)
                or difflib.get_close_matches(key, sorted(allowed), n=1))
        raise SpecError(f'{where}: unknown field "{key}"'
                        + (f' (did you mean "{hint[0]}"?)' if hint else
                           f"; allowed: {sorted(allowed)}"))


def validate_spec(spec: dict) -> None:
    _check_keys(spec, TOP_KEYS, "spec")
    if spec.get("lang", "en") not in ("en", "id"):
        raise SpecError('lang must be "en" or "id"')
    if spec.get("theme", "ocean") not in THEMES:
        raise SpecError(f"theme must be one of {list(THEMES)}")
    for key in ("title", "source", "output"):
        if not spec.get(key):
            raise SpecError(f'spec is missing "{key}"')
    kpis = spec.get("kpis") or []
    charts = spec.get("charts") or []
    if not kpis and not charts:
        raise SpecError("spec has no kpis and no charts")
    if len(kpis) > MAX_KPIS:
        raise SpecError(f"{len(kpis)} KPI cards requested; the cap is {MAX_KPIS}")
    if len(charts) > MAX_CHARTS:
        raise SpecError(f"{len(charts)} charts requested; the cap is {MAX_CHARTS} on the Dashboard")
    for k in kpis:
        _check_keys(k, KPI_KEYS, f'KPI "{k.get("label")}"')
        if k.get("compare") not in (None, "previous_year"):
            raise SpecError(f'KPI "{k.get("label")}": compare must be "previous_year"')
        if k.get("agg") not in AGGS:
            raise SpecError(f'KPI "{k.get("label")}": agg must be one of {sorted(AGGS)}')
        if k["agg"] != "count" and not k.get("column"):
            raise SpecError(f'KPI "{k.get("label")}": agg "{k["agg"]}" needs a "column"')
    for c in charts:
        _check_keys(c, CHART_KEYS, f'chart "{c.get("title")}"')
        if c.get("type") not in CHART_TYPES:
            raise SpecError(f'chart "{c.get("title")}": type must be one of {sorted(CHART_TYPES)}')
        if not c.get("x"):
            raise SpecError(f'chart "{c.get("title")}" needs an "x"')
        agg = c.get("agg", "sum")
        if agg not in AGGS:
            raise SpecError(f'chart "{c.get("title")}": agg must be one of {sorted(AGGS)}')
        if agg != "count" and not c.get("y"):
            raise SpecError(f'chart "{c.get("title")}": agg "{agg}" needs a "y"')
        if c["type"] in ("stacked_column", "grouped_column") and not c.get("series"):
            raise SpecError(f'chart "{c.get("title")}": {c["type"]} needs a "series" column')
        if c["type"] == "line" and c.get("bucket", "month") not in BUCKETS:
            raise SpecError(f'chart "{c.get("title")}": bucket must be one of {sorted(BUCKETS)}')
    if spec.get("filter") and spec.get("filters"):
        raise SpecError('use either "filter" (one) or "filters" (a list), not both')
    fs = spec_filters(spec)
    if len(fs) > MAX_FILTERS:
        raise SpecError(f"{len(fs)} filters requested; the cap is {MAX_FILTERS}")
    for f in fs:
        _check_keys(f, FILTER_KEYS, "filter")
        if not f.get("column"):
            raise SpecError('filter needs a "column"')
        if f.get("by") and f["by"] not in FILTER_BY:
            raise SpecError(f'filter "by" must be one of {sorted(FILTER_BY)}')
    dims = [filter_dim(f) for f in fs]
    if len(set(dims)) != len(dims):
        raise SpecError("two filters use the same dimension")
    if sum(1 for f in fs if f.get("by")) > 1:
        raise SpecError("at most one period filter (year or quarter)")
    m = spec.get("map")
    if m:
        _check_keys(m, MAP_KEYS, "map")
        for key in ("column",):
            if not m.get(key):
                raise SpecError(f'map needs a "{key}"')
        if m.get("agg", "sum") not in AGGS:
            raise SpecError(f"map: agg must be one of {sorted(AGGS)}")
        if m.get("agg", "sum") != "count" and not m.get("y"):
            raise SpecError('map needs a "y" (or "agg": "count")')


# ---------------------------------------------------------------- preparing data

def prepare(df: pd.DataFrame, spec: dict) -> tuple[pd.DataFrame, list[str]]:
    """Return a copy of df with helper columns, and notes about anything dropped.

    Helper columns (all prefixed with "_" so they never collide with user columns):
      _one       1 on every row (count = SUM/SUMIFS of _one)
      _year      e.g. 2024 (number)
      _yq_label  e.g. "2024-Q1"  (text: unambiguous, never parsed as a date)
      _ym_label  e.g. "2024-01"  (text, used only as a chart label, never as a criterion)
      _ym        e.g. 202401     (number, used as the criterion for month buckets)
      _mnum, _qnum, _ymd (number keys)
    """
    notes: list[str] = []
    df = df.copy()
    df.columns = [str(c) for c in df.columns]
    df["_one"] = 1

    date_col = spec.get("date_column")
    needs_date = any(_uses_date(c, spec) for c in spec.get("charts", [])) or any(
        f.get("by") for f in spec_filters(spec))
    if needs_date and not date_col:
        raise SpecError('a chart or the filter needs dates, but the spec has no "date_column"')
    if date_col:
        if date_col not in df.columns:
            raise SpecError(f'date_column "{date_col}" is not in the data')
        dt = pd.to_datetime(df[date_col], errors="coerce", format="mixed")
        bad = int(dt.isna().sum())
        if bad:
            notes.append(f"{bad} rows have no parseable {date_col}; they count in totals "
                         f"but not in any date bucket")
        df["_dt"] = dt
        df["_year"] = dt.dt.year.astype("Int64")
        df["_mnum"] = dt.dt.month.astype("Int64")
        df["_qnum"] = dt.dt.quarter.astype("Int64")
        df["_ym"] = (dt.dt.year * 100 + dt.dt.month).astype("Int64")
        df["_ymd"] = (dt.dt.year * 10000 + dt.dt.month * 100 + dt.dt.day).astype("Int64")
        df["_yq_label"] = [f"{d.year}-Q{d.quarter}" if pd.notna(d) else None for d in dt]
        df["_ym_label"] = [f"{d.year}-{d.month:02d}" if pd.notna(d) else None for d in dt]

    if spec.get("map"):
        from indonesia_provinces import province_code
        col = spec["map"]["column"]
        if col not in df.columns:
            raise SpecError(f'map column "{col}" is not in the data')
        df["_prov"] = df[col].map(province_code)
    for col in _dimension_columns(spec):
        if col not in df.columns:
            raise SpecError(f'column "{col}" is not in the data')
        if df[col].dtype == object or pd.api.types.is_string_dtype(df[col]):
            if df[col].isna().any():
                notes.append(f'{int(df[col].isna().sum())} blank values in "{col}" shown as "(blank)"')
            df[col] = df[col].fillna("(blank)").astype(str)
    for col in _measure_columns(spec):
        if col not in df.columns:
            raise SpecError(f'column "{col}" is not in the data')
        if not pd.api.types.is_numeric_dtype(df[col]):
            coerced = pd.to_numeric(df[col], errors="coerce")
            lost = int(coerced.isna().sum() - df[col].isna().sum())
            if lost:
                notes.append(f'{lost} non-numeric values in "{col}" treated as blank')
            df[col] = coerced
    return df, notes


def col_of(name: str) -> str:
    """Map a spec column (or @year/@quarter/@month) to the dataframe column."""
    return PSEUDO.get(name, name)


def spec_filters(spec: dict) -> list[dict]:
    """The spec's filters as a list: "filters": [...] or the single "filter": {...}."""
    if spec.get("filters"):
        return list(spec["filters"])
    return [spec["filter"]] if spec.get("filter") else []


def filter_dim(f: dict) -> str:
    """The dimension a filter slices, in chart terms (@year, @quarter or a column)."""
    return {"year": "@year", "quarter": "@quarter"}.get(f.get("by"), f["column"])


def filter_column(f: dict) -> str:
    """The dataframe column a filter compares against."""
    if f.get("by") == "year":
        return "_year"
    if f.get("by") == "quarter":
        return "_yq_label"
    return col_of(f["column"])


def filter_values(df: pd.DataFrame, f: dict) -> list:
    fc = filter_column(f)
    vals = [v for v in df[fc].dropna().unique().tolist()]
    vals = sorted(vals, key=lambda v: (str(type(v)), v))
    if len(vals) > MAX_FILTER_VALUES:
        raise SpecError(f'filter "{f["column"]}" has {len(vals)} distinct values; a dropdown '
                        f"above {MAX_FILTER_VALUES} options is unusable, pick another dimension")
    return [py(v) for v in vals]


def _uses_date(chart: dict, spec: dict) -> bool:
    return chart.get("type") == "line" or any(
        str(chart.get(k, "")).startswith("@") for k in ("x", "series"))


def _dimension_columns(spec: dict) -> list[str]:
    cols = []
    for c in spec.get("charts", []):
        for k in ("series",) + (() if c["type"] == "line" else ("x",)):
            if c.get(k) and not str(c[k]).startswith("@"):
                cols.append(c[k])
    for f in spec_filters(spec):
        if not f.get("by"):
            cols.append(f["column"])
    if spec.get("map"):
        cols.append(spec["map"]["column"])
    return list(dict.fromkeys(cols))


def _measure_columns(spec: dict) -> list[str]:
    cols = [k["column"] for k in spec.get("kpis", []) if k.get("column")]
    cols += [c["y"] for c in spec.get("charts", []) if c.get("y")]
    return list(dict.fromkeys(cols))


# ---------------------------------------------------------------- expected values

def py(v):
    """numpy/pandas scalar -> plain python, for JSON and xlsxwriter."""
    if v is None:
        return None
    if hasattr(v, "item"):
        v = v.item()
    if isinstance(v, float) and math.isnan(v):
        return None
    return v


def text_key(v) -> str:
    """How a value reads as text in a spreadsheet (value & ""): 5.0 -> "5", 2024 -> "2024".
    The filter formulas compare text to text, so numbers and numeric text match."""
    if v is None or (isinstance(v, float) and math.isnan(v)):
        return ""
    if hasattr(v, "item"):
        v = v.item()
    if isinstance(v, bool):
        return "TRUE" if v else "FALSE"
    if isinstance(v, (int, float)) and float(v).is_integer():
        return str(int(v))
    return str(v).lower()  # spreadsheet "=" ignores case


def expected_value(df: pd.DataFrame, agg: str, y: str | None, where: dict | None = None,
                   exclude: dict | None = None, filters: list | None = None,
                   include: dict | None = None):
    """What the spreadsheet formula for one cell should evaluate to.

    filters: [(column, selection), ...] for the dropdowns this cell follows; (All) = no-op.
    include: {column: [values]} keeps rows whose value is any of these."""
    mask = pd.Series(True, index=df.index)
    for col, sel in (filters or []):
        if sel != ALL:
            mask &= df[col].map(text_key) == text_key(sel)
    for col, vals in (include or {}).items():
        mask &= df[col].isin(vals)
    for col, val in (where or {}).items():
        mask &= df[col] == val
    for col, vals in (exclude or {}).items():
        mask &= ~df[col].isin(vals)
    sub = df.loc[mask]
    if agg == "count":
        return int(len(sub))
    s = sub[y].dropna()
    if agg == "sum":
        return py(s.sum()) if len(s) else 0
    if agg == "avg":
        return py(s.mean()) if len(s) else None
    if agg == "min":
        return py(s.min()) if len(s) else 0
    if agg == "max":
        return py(s.max()) if len(s) else 0
    raise SpecError(f"unknown agg {agg}")


def expected_delta(df: pd.DataFrame, agg: str, y: str | None, filters: list | None,
                   year_sel=None):
    """Same-period change vs the previous year, as the KPI compare formula computes it.

    filters: the non-year dropdowns the card follows; year_sel: the year dropdown's value
    (None when there is no year filter or the card ignores it)."""
    if year_sel is not None and year_sel != ALL:
        year = int(year_sel)
    else:
        year = int(df["_year"].max())
    cutoff = df.loc[df["_year"] == year, "_mnum"].max()
    if pd.isna(cutoff):
        return None
    sub = df[df["_mnum"] <= cutoff]
    cur = expected_value(sub, agg, y, where={"_year": year}, filters=filters)
    prev = expected_value(sub, agg, y, where={"_year": year - 1}, filters=filters)
    if not prev or cur is None:
        return None
    return cur / prev - 1


def close(a, b, rel=1e-6, abs_=1e-6) -> bool:
    if a in (None, "") and b in (None, ""):
        return True
    if a in (None, "") or b in (None, ""):
        # an empty average shows as blank in the sheet; treat 0/blank as equal
        return (a in (None, "", 0)) and (b in (None, "", 0))
    try:
        return math.isclose(float(a), float(b), rel_tol=rel, abs_tol=abs_)
    except (TypeError, ValueError):
        return str(a) == str(b)
