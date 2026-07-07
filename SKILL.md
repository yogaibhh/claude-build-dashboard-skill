---
description: Builds an interactive dashboard (Excel, optionally published as a native
  Google Sheet) from a dataset. Profiles the data, proposes a plan of KPI cards, charts,
  and a dropdown-driven filter, and waits for confirmation before generating anything.
  The filter is a real data-validation dropdown wired to SUMIFS/AVERAGEIFS formulas that
  drive the KPI cards and charts - genuinely interactive, not static snapshots. Reuses
  precomputed aggregate tables + kpis.json when present (e.g. a prior /clean-data or
  analysis output), otherwise derives them from raw/cleaned rows itself. Use when the user
  says buat dashboard, build a dashboard, bikin dashboard excel, visualize this data,
  buatkan laporan KPI, publish to Google Sheets, or wants an interactive filterable report
  from a spreadsheet/CSV/Parquet dataset.
argument-hint: "<data file | folder> [--sheets] [--out <dir>]"
allowed-tools: Bash(python *), Bash(py *), PowerShell(python *), PowerShell(py *), mcp__claude_ai_Google_Drive__create_file, mcp__claude_ai_Google_Drive__search_files
---

# build-dashboard — dynamic interactive dashboard builder

## Contract

- **Input**: `$ARGUMENTS` = a data file or folder. Optional `--sheets` publishes to Google
  Sheets in addition to the local file. Optional `--out <dir>` overrides the output root.
- **Output** (under `<dataset_dir>\dashboard\`): `<name>_dashboard.xlsx`,
  `build_dashboard_<slug>.py` (reproducible), `dashboard_report.md`, `profile.json`, and
  (if `--sheets`) a Google Sheets link.
- **Mandatory preview gate**: unlike a full-auto skill, this one ALWAYS stops after Step 3
  and posts its plan in chat, waiting for explicit confirmation before writing any file.
  Dashboard composition is a judgment call, not an objective rule — the user gets to react.
- **Genuinely interactive, not decorative**: every dashboard includes one dropdown filter
  (data-validation cell) that actually drives formulas feeding the KPI cards and at least
  one chart's source table. A dashboard with charts that don't respond to anything is not
  an acceptable output of this skill.
- Additive-only, same as `/clean-data`: never modify the input data files.

## Pipeline

### Step 0 — Dependencies

Run `python "${CLAUDE_SKILL_DIR}/scripts/check_deps.py" --formats <detected>` (add
`parquet` only if a `.parquet` file is in scope). `pandas`/`xlsxwriter`/`openpyxl` are
normally already present. If a package fails to install or crashes at import (binary wheel
issue on an alpha Python), switch the whole run to `py -3.12`, same fallback convention as
`/clean-data`. Never needed: matplotlib, python-docx, python-pptx, xlwings — out of scope.

### Step 1 — Input resolution & source detection

- Resolve `$ARGUMENTS` to a file or folder; `dataset_dir` = its parent (file) or itself
  (folder).
- **Prefer precomputed aggregates**: if the folder contains (or is itself, or has a sibling)
  a `data/processed/`-shaped layout — several aggregate CSVs plus a `kpis.json` — use those
  directly instead of re-deriving from raw rows. This is exactly the FMCG project's own
  convention (`data/processed/*.csv` + `kpis.json`).
- Otherwise treat the input as row-level tabular data (csv/tsv/xlsx/json/jsonl/parquet) and
  plan to derive aggregates yourself in Step 5.
- If the row-level data looks like the *raw*, uncleaned version (e.g. a candidate KPI
  column has notable missingness, negative values in a measure-like column, or an obvious
  `raw/` path segment) — say so and suggest running `/clean-data` first. Proceed anyway if
  the user wants to continue regardless; don't hard-block.

### Step 2 — Profile

Run:
`python "${CLAUDE_SKILL_DIR}/scripts/profile_for_dashboard.py" <input> --out <output_root>`

Writes `profile.json`: column roles (date/categorical/measure), cardinality per
categorical column, detected wide/pivoted tables (year-as-columns), whether a `kpis.json`
sibling exists, and ranked **filter-dimension candidates**. Read the JSON, not stdout.

### Step 3 — KPI, chart & filter selection (the plan)

Read `references/chart-selection-rules.md` and `references/interactive-filter.md`. Build
an explicit plan:

1. **KPI cards** (4–6 max): numeric measures → sum or avg by name heuristic
   (`revenue/amount/units/total/count` → sum; `price/rate/score/avg` → avg).
2. **Charts** (6 max): date+measure → trend line (stays a static overview across the whole
   period, for context); categorical+measure → bar/column (top-N + "Other" above the
   cardinality threshold); two categoricals → stacked/grouped column. Apply the "never
   automatic" list (no pie/donut, no 3D, no unlabeled dual-axis, no misleading truncated
   axis).
3. **Filter dimension** (exactly one): prefer a multi-year/multi-period date span; else the
   top-ranked categorical candidate from the profiler (2–12 distinct values, business-
   relevant name); else none — say so plainly rather than forcing a bad filter.
4. Mark which KPI cards / charts are **filter-reactive** (read from the dropdown-driven
   Filtered table) vs. **static** (the overview trend chart, by default).

### Step 4 — PREVIEW (stop here, always)

Post the plan in chat, concretely, e.g.:

```
KPI cards: Total Revenue (sum), Total Units (sum), Avg Price (avg), Promo Share (sum)
Charts: Monthly Revenue by Year (line, static overview) | Revenue by Category (bar, filter-reactive)
        | Revenue by Channel (stacked column, filter-reactive) | Top 10 SKUs (bar, filter-reactive)
Filter: Region (Retail / Discount / E-commerce / All) — reacts: all KPI cards, all charts except Monthly trend
Output: local xlsx (+ Google Sheets, since --sheets was requested)
```

Wait for the user's go / edits. **Do not write any file before confirmation.** If they
request changes, update the plan and show it again before proceeding.

### Step 5 — Generate `build_dashboard_<slug>.py`

Write it yourself (per-dataset layout judgment doesn't belong in a bundled script),
following:
- `references/xlsx-style.md` for visual style — palette, chart helpers, KPI card layout,
  sheet order, sanity-check pattern. This is distilled from the user's own
  `03_build_dashboard.py` and must be followed closely for visual consistency across every
  dashboard this skill produces.
- `references/interactive-filter.md` for the filter engine — dropdown cell, Filtered
  formula table, cached formula values, binding charts/KPIs to that table instead of
  literals.

The script must be standalone re-runnable (`python build_dashboard_<slug>.py` reproduces
the workbook from the same source data).

### Step 6 — Execute

Run the generated script → `<dataset_dir>\dashboard\<name>_dashboard.xlsx`. On failure,
diagnose, fix, retry (max 3 attempts), then report honestly if still failing.

### Step 7 — Publish to Google Sheets (only if `--sheets` or the user asked for Sheets)

Read the xlsx file, base64-encode its bytes, call:

```
mcp__claude_ai_Google_Drive__create_file
  title: "<Name> Dashboard"
  contentMimeType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
  base64Content: <bytes>
```

Leave `disableConversionToGoogleType` unset (default `false`) so Drive converts it to a
native Sheet. From the result's file id, the Sheet's URL is
`https://docs.google.com/spreadsheets/d/<fileId>/edit`. Note in the report (per
`references/google-sheets-publish.md`) that the dropdown+formula filter is expected to
survive the conversion, but some advanced chart styling may not.

### Step 8 — Report

Write `dashboard_report.md` per `references/report-template.md`: the confirmed KPI/chart/
filter plan, data source used (precomputed vs. derived), the sanity-check result,
reproduction command, and the Google Sheets link if published.

### Step 9 — Chat summary

5–8 lines: what was built, the filter dimension, absolute paths, and the Sheets link if
any.

## Failure & edge handling

- No usable numeric column → say so clearly, stop before Step 3, no crash.
- No viable filter-dimension candidate → dashboard still gets built (KPIs + charts), just
  without a filter; state this plainly in the preview and the report.
- If `--sheets` upload fails (auth/network) → the local xlsx is still valid output; report
  the failure honestly rather than silently dropping the Sheets step.
