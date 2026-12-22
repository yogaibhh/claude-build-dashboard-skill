---
name: build-dashboard
description: Builds an interactive Excel dashboard (optionally published as a native Google
  Sheet) from a CSV, Excel, Parquet or JSON dataset. Profiles the data, drafts KPI cards,
  charts and one dropdown filter, shows the plan and waits for confirmation, then builds the
  workbook with a tested engine where the dropdown really drives SUMIFS formulas behind the
  cards and charts, and verifies those formulas in LibreOffice. Use when the user asks to
  build, make or visualize a dashboard, KPI report or filterable report from a spreadsheet
  or data file, or says "buat dashboard", "bikin dashboard excel", "buatkan laporan KPI",
  "visualisasikan data ini", or "publish to Google Sheets".
license: MIT
argument-hint: "<data file | folder> [--sheets] [--out <dir>] [--lang id]"
allowed-tools: Bash(python *), Bash(python3 *), Bash(py *), PowerShell(python *), PowerShell(py *), mcp__claude_ai_Google_Drive__create_file, mcp__claude_ai_Google_Drive__search_files
---

# build-dashboard: interactive dashboard builder

`SKILL_DIR` below means the folder that holds this file (`${CLAUDE_SKILL_DIR}` in Claude
Code; on claude.ai, the folder the skill was uploaded to). Run scripts with whichever
Python command works (`python`, `python3`, or `py -3.12` on Windows).

## Contract

- **Input**: a data file or folder. `--sheets` also publishes to Google Sheets.
  `--out <dir>` changes the output folder (default `<dataset_dir>/dashboard/`).
  `--lang id` gives the workbook Indonesian labels; also use it when the user writes in
  Indonesian, unless they ask otherwise.
- **Output** in the output folder: `<name>_dashboard.xlsx`, `<name>_dashboard.manifest.json`,
  `dashboard_spec.json` (the confirmed plan; rebuilding is one command), `profile.json`,
  `dashboard_report.md`, `preview/` (PNG of the dashboard), and a Google Sheets link if
  published.
- **Preview gate, always**: stop after the plan (Step 4) and wait for the user's go before
  writing the workbook. Dashboard composition is a judgment call; the user gets to react.
- **Really interactive**: one data-validation dropdown drives the formulas behind the KPI
  cards and the filter-reactive charts. Charts that respond to nothing are not this skill's
  output.
- **Never modify the input data.**

## Pipeline

### Step 0: Dependencies

`python SKILL_DIR/scripts/check_deps.py --formats tabular` (add `,parquet` for Parquet).
Needs `pandas`, `xlsxwriter`, `openpyxl`. If one is missing, install it with the printed
command (`pip install -r SKILL_DIR/requirements.txt` covers all). LibreOffice is optional:
without it Steps 6 and 7 are skipped and the report says so.

### Step 1: Find the data

- `dataset_dir` = the file's folder, or the folder itself.
- If there is a `kpis.json` with aggregate CSVs (a processed-data layout), the profiler
  switches to precomputed mode and looks for the row-level table next to them: the filter
  engine needs row-level rows. Use the `kpis.json` numbers to cross-check the KPI cards.
- If the rows look raw (missing values in a measure, negative quantities, a `raw/` folder),
  say so and suggest cleaning first (e.g. with the clean-data skill). Continue if the user
  wants to.

### Step 2: Profile

`python SKILL_DIR/scripts/profile_for_dashboard.py <input> --out <output_dir>`

Read `profile.json`, not stdout: column roles (date / categorical / measure / identifier),
cardinality, and ranked filter candidates.

### Step 3: Draft the plan

`python SKILL_DIR/scripts/suggest_spec.py <output_dir>/profile.json --out <output_dir>/dashboard_spec.json [--lang id] [--title "..."]`

This writes a rule-based draft (see `references/chart-selection-rules.md`). Then improve
it with judgment, editing the JSON per `references/spec-format.md`:

- KPI cards (≤ 6): the numbers this user cares about, with clear labels and formats
  (currency, %, millions). Drop cards that mean nothing (an average of an ID, a sum of a
  rate). With 2+ years of dates, add `"compare": "previous_year"` to the headline cards.
- Charts (≤ 6): the clearest business reading first. Rename titles in the user's language.
- Filters (up to 3 with `"filters"`, or one with `"filter"`, or none): the dimensions the
  user will most want to slice by; two is usually right (e.g. year + region). A
  period (`"by": "year"`) when several years exist and time is the question; otherwise the
  top categorical candidate (2–12 values). If no candidate fits, no filter, and say so.
  For a year filter, `"default"` set to the latest year usually opens on the most useful
  view.
- A column of Indonesian province names gets the province map (`"map"`); say in the plan
  that it is a colored tile grid on its own sheet, not a geographic map.
- Anything left out (measures, charts over the cap) is named in the preview, not dropped
  silently. `suggest_spec.py` lists unshown measures under `_not_surfaced`.

### Step 4: PREVIEW (stop here, always)

Post the plan in chat, concretely, and wait:

```
KPI cards: Total Revenue (sum) | Orders (count) | Avg Order Value (avg) | Largest Order (max)
Charts: Monthly revenue by year (line, static overview) | Revenue by category (bar, follows filter)
        | Revenue by channel and year (stacked column, follows filter) | Top 10 products (bar, follows filter)
Filters: Region (All / East / North / South / West) + Year (opens on 2025): drive all cards and charts except the trend
Map: Revenue by province (tile map on the Map sheet, follows both filters)
Not shown: unit_price (available)
Output: <output_dir>/sales_dashboard.xlsx (+ Google Sheets, since --sheets was requested)
```

Write no workbook before the user confirms. If they ask for changes, update the spec and
show the plan again.

### Step 5: Build

`python SKILL_DIR/scripts/build_dashboard.py <output_dir>/dashboard_spec.json`

Exit 2 = spec problem: the message names the field; fix the spec and rerun. Exit 3 =
sanity check failed (numbers don't reconcile): investigate the data, don't paper over it.
Up to 3 attempts, then report honestly.

The engine builds: Dashboard (title, dropdown, KPI cards, charts), Insights, hidden Calc
(the formula tables), Data (rows + hidden helper columns), About. Look at the printed
`notes` (e.g. a large "Other" share) and mention the ones that matter.

**Fallback, only for what the engine can't express** (a chart type it doesn't have, a
dashboard from aggregates only with no row-level data): write a standalone
`build_dashboard_<slug>.py` yourself, following `references/xlsx-style.md` and
`references/interactive-filter.md`, with the same sanity check. Say in the report that
this part was custom and is not covered by the engine's tests.

### Step 6: Look at it

`python SKILL_DIR/scripts/render_preview.py <output_dir>/<name>_dashboard.xlsx`

Open the PNG(s) and check: titles readable, no overlapping charts, bars sorted, labels not
crowded, KPI formats right. Fix the spec and rebuild if something looks off. Skip if
LibreOffice is not installed, and say so.

### Step 7: Verify the filter

`python SKILL_DIR/scripts/verify_dashboard.py <output_dir>/dashboard_spec.json`

Recalculates the workbook in LibreOffice for (All), each filter value and combinations of
the filters, and compares every KPI, chart and map cell with pandas. Exit 0 = PASS. Exit 1 = a formula disagrees: fix
before handing over. Exit 4 = LibreOffice missing: the dashboard is still usable, but
report "filter not verified in a spreadsheet engine on this machine" (the cached numbers
are still checked by Step 5).

### Step 8: Publish to Google Sheets (only with `--sheets` or when asked)

Per `references/google-sheets-publish.md`: upload the xlsx through the Google Drive
connector's create-file tool with the xlsx MIME type, letting Drive convert it to a native
Sheet. If the upload fails, the local file is still the deliverable; report the failure.

### Step 9: Report and summary

Write `dashboard_report.md` per `references/report-template.md`. Then reply in 5–8 lines:
what was built, the filter, verification result, paths, Sheets link if any, and how to
rebuild (`python .../build_dashboard.py dashboard_spec.json`).

## Failure and edge handling

- No numeric measure: say so and stop before the plan; counts alone rarely make a dashboard
  worth building, but offer one if the user wants it.
- No usable filter: build without one (`"filter": null`) and say so in the plan and report.
- A filter dimension with > 30 values: the build refuses; pick another or bucket it.
- Very large data (> 200k rows): SUMIFS over the whole range still works but recalculates
  slowly in Excel and Sheets; suggest aggregating to a coarser grain first.
