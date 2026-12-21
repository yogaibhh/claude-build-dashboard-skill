"""Dashboard-oriented profiler for the build-dashboard skill.

Usage:
    python profile_for_dashboard.py <file-or-folder> --out <output_dir>

Unlike clean-data's profiler (which hunts for data-quality issues), this one classifies
columns by the ROLE they'd play in a dashboard: date/time, categorical (with cardinality),
numeric measure, or identifier (excluded). It also detects a precomputed
aggregates layout (a folder with several summary CSVs + kpis.json, e.g. this user's own
data/processed/ convention), finds the row-level source needed to power the interactive
filter engine even in that mode, and ranks filter-dimension candidates.

Writes <output_dir>/profile.json. Measures only — never modifies input files.
"""

import argparse
import json
import re
import sys
from pathlib import Path

import pandas as pd

BUSINESS_NAME_RE = re.compile(
    r"region|channel|category|segment|branch|store|department|product_?line|"
    r"country|city|state|team|division|platform|device|customer_?type|plan|tier|"
    r"brand|pack_?type", re.I)
DATE_NAME_RE = re.compile(r"date|time|period|month|year|day|timestamp", re.I)
IDENTIFIER_NAME_RE = re.compile(r"^id$|_id$|^sku$|^uuid$|^key$|^code$", re.I)
MEASURE_NAME_RE = re.compile(
    r"revenue|amount|total|sales|units|quantity|count|price|rate|score|avg|"
    r"average|ratio|share|pct|percent|cost|profit|margin", re.I)
SUM_NAME_RE = re.compile(r"revenue|amount|total|sales|units|quantity|count", re.I)

MIN_CAT_UNIQUE, MAX_CAT_UNIQUE = 2, 50
FILTER_MIN_UNIQUE, FILTER_MAX_UNIQUE = 2, 12
MAX_UNIQUE_RATIO = 0.5  # above this, treat as identifier/free text, not categorical
AGGREGATE_TABLE_MAX_ROWS = 500  # heuristic ceiling for "this is a summary table, not row-level data"


def jsonable(obj):
    if isinstance(obj, dict):
        return {str(k): jsonable(v) for k, v in obj.items()}
    if isinstance(obj, (list, tuple)):
        return [jsonable(v) for v in obj]
    if hasattr(obj, "item"):
        try:
            return obj.item()
        except Exception:
            return str(obj)
    if isinstance(obj, float) and obj != obj:  # NaN
        return None
    return obj


def read_any(path: Path) -> pd.DataFrame:
    suffix = path.suffix.lower()
    if suffix in (".csv", ".tsv"):
        return pd.read_csv(path, sep="\t" if suffix == ".tsv" else ",")
    if suffix in (".xlsx", ".xlsm"):
        return pd.read_excel(path)
    if suffix == ".parquet":
        return pd.read_parquet(path)
    if suffix in (".json", ".jsonl", ".ndjson"):
        if suffix in (".jsonl", ".ndjson"):
            return pd.read_json(path, lines=True)
        obj = json.loads(path.read_text(encoding="utf-8"))
        return pd.json_normalize(obj) if isinstance(obj, list) else pd.json_normalize([obj])
    raise ValueError(f"unsupported extension: {suffix}")


# ---------------------------------------------------------------- column roles

def classify_column(name: str, s: pd.Series, n_rows: int) -> dict:
    n_unique = int(s.nunique(dropna=True))
    missing_pct = round(float(s.isna().mean()), 4) if n_rows else 0.0
    base = {"name": str(name), "dtype": str(s.dtype), "n_unique": n_unique,
            "missing_pct": missing_pct}

    if IDENTIFIER_NAME_RE.search(str(name)):
        base["role"] = "identifier"
        return base

    is_numeric = pd.api.types.is_numeric_dtype(s) and not pd.api.types.is_bool_dtype(s)

    # dates are checked before the "mostly unique -> identifier" rule: a daily date column
    # in a small table is mostly unique too, and it is the most useful column there is
    if not is_numeric:
        parsed = pd.to_datetime(s, errors="coerce", format="mixed")
        parse_rate = float(parsed.notna().mean()) if n_rows else 0.0
        looks_date_name = bool(DATE_NAME_RE.search(str(name)))
        if parse_rate >= 0.95 and (looks_date_name or parse_rate == 1.0):
            valid = parsed.dropna()
            base["role"] = "date"
            if len(valid):
                base["min"] = str(valid.min())
                base["max"] = str(valid.max())
                base["n_years"] = int(valid.dt.year.nunique())
                base["span_days"] = int((valid.max() - valid.min()).days)
            return base

    if not is_numeric and n_rows and n_unique / n_rows > MAX_UNIQUE_RATIO:
        base["role"] = "identifier"
        return base

    if is_numeric:
        # numeric date-component columns (month=1..12, year=2022..) are grouping
        # dimensions, never a measure to sum/average, regardless of cardinality
        looks_date_component = bool(DATE_NAME_RE.search(str(name))) and not MEASURE_NAME_RE.search(str(name))
        if (n_unique <= 10 or looks_date_component) and not MEASURE_NAME_RE.search(str(name)):
            # low-cardinality (or date-component) numeric that isn't obviously a measure
            # -> grouping dimension
            base["role"] = "categorical"
            base["values"] = sorted(str(v) for v in s.dropna().unique())[:MAX_CAT_UNIQUE]
            base["business_name_match"] = bool(BUSINESS_NAME_RE.search(str(name)))
            return base
        base["role"] = "measure"
        base["suggested_agg"] = "sum" if SUM_NAME_RE.search(str(name)) else "avg"
        base["sum"] = float(s.sum()) if n_rows else 0.0
        base["mean"] = float(s.mean()) if n_rows else 0.0
        base["n_negative"] = int((s.dropna() < 0).sum())
        return base

    # object/string dtype, not date, not identifier
    if MIN_CAT_UNIQUE <= n_unique <= MAX_CAT_UNIQUE and (not n_rows or n_unique / n_rows <= MAX_UNIQUE_RATIO):
        base["role"] = "categorical"
        base["values"] = sorted(str(v) for v in s.dropna().unique())
        base["business_name_match"] = bool(BUSINESS_NAME_RE.search(str(name)))
        return base

    base["role"] = "identifier"
    return base


def profile_raw_table(df: pd.DataFrame) -> dict:
    n_rows = len(df)
    columns = [classify_column(c, df[c], n_rows) for c in df.columns]
    return {"n_rows": n_rows, "n_cols": len(df.columns), "columns": columns}


# ---------------------------------------------------------------- filter candidates

def rank_filter_candidates(columns: list[dict]) -> list[dict]:
    candidates = []
    for col in columns:
        if col["role"] == "date" and col.get("n_years", 1) >= 2:
            candidates.append({
                "column": col["name"], "kind": "date", "n_years": col["n_years"],
                "score": 1.0 + min(col["n_years"], 5) * 0.05,
            })
        elif col["role"] == "categorical":
            n = col["n_unique"]
            if not (FILTER_MIN_UNIQUE <= n <= FILTER_MAX_UNIQUE):
                continue
            score = 0.5 + (0.3 if col.get("business_name_match") else 0.0)
            score += max(0.0, (8 - abs(n - 4)) * 0.02)  # mild preference near 3-6 options
            candidates.append({"column": col["name"], "kind": "categorical",
                               "n_unique": n, "score": round(score, 3)})
    candidates.sort(key=lambda c: c["score"], reverse=True)
    return candidates


# ---------------------------------------------------------------- precomputed-mode detection

def find_precomputed_dir(input_path: Path) -> Path | None:
    """Look for a folder with kpis.json + aggregate CSVs: input itself, or a
    data/processed subpath at or above it."""
    candidates = [input_path]
    candidates += list(input_path.rglob("processed")) if input_path.is_dir() else []
    for base in [input_path] + ([input_path.parent] if input_path.is_file() else []):
        candidates.append(base / "data" / "processed")
        candidates.append(base / "processed")
    seen = set()
    for cand in candidates:
        if not cand.is_dir() or cand in seen:
            continue
        seen.add(cand)
        if (cand / "kpis.json").is_file():
            return cand
    return None


def profile_precomputed(pre_dir: Path) -> dict:
    kpis_path = pre_dir / "kpis.json"
    kpis = json.loads(kpis_path.read_text(encoding="utf-8"))

    tables = []
    row_level_source = None
    for csv_path in sorted(pre_dir.glob("*.csv")):
        try:
            df = pd.read_csv(csv_path)
        except Exception as e:
            tables.append({"name": csv_path.stem, "path": str(csv_path), "error": str(e)})
            continue
        year_cols = [c for c in df.columns if re.fullmatch(r"20\d{2}", str(c))]
        is_row_level = len(df) > AGGREGATE_TABLE_MAX_ROWS
        entry = {
            "name": csv_path.stem, "path": str(csv_path.resolve()),
            "n_rows": len(df), "n_cols": len(df.columns), "columns": list(map(str, df.columns)),
            "is_wide_pivot": bool(year_cols) and len(year_cols) >= 2,
            "pivot_value_cols": year_cols if year_cols else None,
            "looks_row_level": is_row_level,
        }
        tables.append(entry)
        if is_row_level and row_level_source is None:
            row_level_source = str(csv_path.resolve())

    result = {
        "kpis_json": str(kpis_path.resolve()),
        "kpis": kpis,
        "aggregate_tables": [t for t in tables if not t.get("looks_row_level")],
        "row_level_source": row_level_source,
    }

    if row_level_source:
        try:
            raw = profile_raw_table(pd.read_csv(row_level_source))
            result["row_level_profile"] = raw
            result["filter_candidates"] = rank_filter_candidates(raw["columns"])
        except Exception as e:
            result["row_level_profile_error"] = str(e)
            result["filter_candidates"] = []
    else:
        result["filter_candidates"] = []
        result["note"] = ("no row-level table found alongside the precomputed aggregates "
                          "(all files looked like summaries) -- the interactive filter "
                          "engine needs row-level data; without it, build a static-only "
                          "dashboard from the aggregates and say so in the plan")
    return result


# ---------------------------------------------------------------- main

def main() -> None:
    parser = argparse.ArgumentParser()
    parser.add_argument("input")
    parser.add_argument("--out", required=True)
    args = parser.parse_args()

    input_path = Path(args.input)
    if not input_path.exists():
        print(f"Input not found: {input_path}", file=sys.stderr)
        sys.exit(2)

    profile: dict = {
        "generated_by": "build-dashboard/scripts/profile_for_dashboard.py",
        "python": sys.version.split()[0],
        "pandas": pd.__version__,
        "input_path": str(input_path.resolve()),
    }

    pre_dir = find_precomputed_dir(input_path)
    if pre_dir is not None:
        profile["mode"] = "precomputed"
        profile["precomputed_dir"] = str(pre_dir.resolve())
        profile["precomputed"] = profile_precomputed(pre_dir)
    else:
        profile["mode"] = "raw"
        if input_path.is_dir():
            files = [p for p in sorted(input_path.iterdir())
                    if p.suffix.lower() in (".csv", ".tsv", ".xlsx", ".xlsm",
                                            ".parquet", ".json", ".jsonl", ".ndjson")]
            if not files:
                print(f"No supported tabular files found in {input_path}", file=sys.stderr)
                sys.exit(2)
            target = files[0]
            if len(files) > 1:
                profile["note"] = f"multiple files found; profiled the first ({target.name})"
        else:
            target = input_path

        try:
            df = read_any(target)
        except Exception as e:
            print(f"Failed to read {target}: {e}", file=sys.stderr)
            sys.exit(1)

        raw = profile_raw_table(df)
        profile["raw"] = raw
        profile["raw"]["source_file"] = str(target.resolve())
        profile["filter_candidates"] = rank_filter_candidates(raw["columns"])

    out_dir = Path(args.out)
    out_dir.mkdir(parents=True, exist_ok=True)
    out_path = out_dir / "profile.json"
    out_path.write_text(json.dumps(jsonable(profile), indent=2), encoding="utf-8")
    print(f"Mode: {profile['mode']}. Wrote {out_path.resolve()}")


if __name__ == "__main__":
    main()
