# build-dashboard — interactive dashboard builder for Claude Code

A [Claude Code Agent Skill](https://code.claude.com/docs/en/skills), sibling to
[`clean-data`](https://github.com/yogaibhh/claude-clean-data-skill), that turns a dataset
into a portfolio-grade **interactive** dashboard — as an Excel workbook, and optionally
published as a native Google Sheet.

Drop this folder into a project's `.claude/skills/`, then ask Claude in plain language
("buat dashboard dari data ini", "build a dashboard", "publish to Google Sheets") or invoke
`/build-dashboard <path> [--sheets]` directly.

## What makes it different from a static chart export

Every dashboard ships with a **real dropdown filter**, not decorative charts. A
data-validation cell drives `SUMIFS`/`AVERAGEIFS` formulas that feed the KPI cards and at
least one chart's source table — change the dropdown, the numbers and the chart actually
recompute. This was a deliberate choice over native Excel Slicers/PivotTables (which are
only reachable via COM-automating a real, installed Excel, are Windows-only, and — the
deciding factor — do **not** reliably survive an xlsx → Google Sheets conversion). Plain
dropdowns and formulas do survive that conversion, so one mechanism works for both output
targets. See [`references/interactive-filter.md`](references/interactive-filter.md) for
the full design rationale and formula patterns.

## How it works

1. **Detects the data source** — if the input already has precomputed aggregate tables plus
   a `kpis.json` (this user's own `data/processed/` convention from an earlier analysis or
   `/clean-data` run), it reuses them; otherwise it derives aggregates itself from raw or
   cleaned rows.
2. **Profiles** the data to classify every column's role: date/time, categorical (with
   cardinality), numeric measure, or identifier — and ranks candidate filter dimensions.
3. **Proposes a plan** — which KPI cards, which charts, which single dimension becomes the
   interactive filter, and which charts stay as a static whole-period overview — and
   **waits for confirmation in chat before generating anything**. Dashboard composition is
   a matter of taste, so unlike `clean-data` this skill is not full-auto by design.
4. **Generates a reproducible script** (`build_dashboard_<name>.py`) that builds the
   workbook: KPI cards, native charts, the dropdown + formula filter engine, and a sanity
   check that chart-source sums reconcile with the headline KPIs.
5. **Optionally publishes to Google Sheets** by uploading the xlsx through the Google Drive
   connector, which converts it to a native Sheet — no separate Sheets API setup needed.

## Example plan (what gets posted in chat before anything is built)

```
KPI cards: Total Revenue (sum), Total Units (sum), Avg Price (avg), Promo Share (sum)
Charts: Monthly Revenue by Year (line, static overview) | Revenue by Category (bar, filter-reactive)
        | Revenue by Channel (stacked column, filter-reactive) | Top 10 SKUs (bar, filter-reactive)
Filter: Region (Retail / Discount / E-commerce / All) — reacts: all KPI cards, all charts except Monthly trend
Output: local xlsx (+ Google Sheets)
```

## Repository layout

```
SKILL.md                            # entry point: frontmatter + the 9-step orchestration pipeline
references/
├── chart-selection-rules.md        # which KPI/chart fits which column shapes, "never automatic" list
├── interactive-filter.md           # the dropdown+SUMIFS filter mechanism, with worked formula examples
├── xlsx-style.md                   # visual style guide (palette, chart helpers, sheet order, sanity check)
├── google-sheets-publish.md        # how the Drive-upload-and-convert path works, what does/doesn't survive
└── report-template.md              # canonical dashboard_report.md structure
scripts/
├── check_deps.py                   # reports pandas/xlsxwriter/openpyxl/pyarrow availability
└── profile_for_dashboard.py        # classifies columns by dashboard role, ranks filter-dimension candidates
```

`SKILL.md` is the router. The bundled profiler is deterministic measurement (column roles,
cardinality, filter-candidate ranking); which KPIs/charts to build and the actual layout
code is left to Claude, generated fresh per dataset, since that's where judgment matters.

## Verified

- **Generalization**: tested on both the original FMCG sales dataset (precomputed-aggregates
  path) and an unrelated synthetic helpdesk-tickets dataset (raw-derive path, different
  column names/shapes entirely) — column-role classification and filter-candidate ranking
  held up on both.
- **Filter engine correctness**: the dropdown+formula mechanism was verified by actually
  driving Microsoft Excel via COM automation — building a real interactive dashboard,
  changing the filter dropdown across three values, forcing recalculation, and confirming
  every KPI card and chart-source cell matched an independent pandas computation exactly.

## Requirements

- [Claude Code](https://code.claude.com) with skills support
- Python 3.10+ with `pandas`, `xlsxwriter`, `openpyxl` (installed lazily if missing);
  `pyarrow` only if reading Parquet input
- The Google Drive connector authenticated in Claude Code, only if publishing to Sheets

## Installing

Copy this folder into `.claude/skills/build-dashboard/` (project-level) or
`~/.claude/skills/build-dashboard/` (available across all projects). Claude Code picks it
up automatically.
