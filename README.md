# build-dashboard: interactive Excel dashboards from any dataset

[![tests](https://github.com/yogaibhh/claude-build-dashboard-skill/actions/workflows/tests.yml/badge.svg)](https://github.com/yogaibhh/claude-build-dashboard-skill/actions/workflows/tests.yml)

An [Agent Skill](https://code.claude.com/docs/en/skills) for Claude that turns a CSV,
Excel, Parquet or JSON file into an **interactive** Excel dashboard, optionally published
as a native Google Sheet. Sibling of
[`clean-data`](https://github.com/yogaibhh/claude-clean-data-skill).

![Dashboard built from the synthetic example data](docs/preview.png)

*Built from `examples/sample_spec.json` (synthetic data), rendered by LibreOffice.*

Ask Claude in plain language ("buat dashboard dari data ini", "build a dashboard from
sales.csv", "publish it to Google Sheets") or run `/build-dashboard <path> [--sheets]`.

## Why it's different from a chart export

- **The filter is real.** A dropdown cell drives `SUMIFS`/`AVERAGEIFS` formulas on a
  hidden sheet; the KPI cards and charts read from those formulas. Change the dropdown and
  the numbers recompute in Excel, LibreOffice or Google Sheets. No macros, no Slicers
  (Slicers need a real Excel install to create and don't survive conversion to Google
  Sheets; dropdowns and formulas do).
- **A tested engine, not a fresh script every time.** Claude decides *what* to show (a
  small JSON spec); `scripts/build_dashboard.py` decides *how* (layout, formulas, cached
  values, styling). The same spec always gives the same workbook.
- **It checks its own numbers.** The build fails if chart tables don't add up to the data.
  `verify_dashboard.py` then opens the workbook in LibreOffice, switches the dropdown to
  every value, recalculates, and compares every KPI and chart cell with pandas.
- **You approve the plan first.** Claude shows the KPI cards, charts and filter it intends
  to build and waits for your go.

## How it works

```
data file ──► profile_for_dashboard.py ──► profile.json
                                             │
                       suggest_spec.py ──────┘──► dashboard_spec.json (draft)
                                                    │  Claude refines it, shows you the plan,
                                                    │  you confirm
                       build_dashboard.py ◄─────────┘──► dashboard.xlsx + manifest.json
                       render_preview.py  ──► preview/*.png  (Claude looks at the layout)
                       verify_dashboard.py ──► PASS/FAIL per filter value (LibreOffice)
```

The workbook has five sheets: **Dashboard** (title, dropdown, up to 6 KPI cards, up to 6
charts), **Insights** (computed observations), **Calc** (hidden formula tables),
**Data** (the rows, with hidden helper columns) and **About**. Labels can be English or
Indonesian (`"lang": "id"`).

## Try it without Claude

```bash
pip install -r requirements.txt
python scripts/build_dashboard.py examples/sample_spec.json
python scripts/verify_dashboard.py examples/sample_spec.json      # needs LibreOffice
python scripts/render_preview.py examples/dashboard/sample_sales_dashboard.xlsx
```

Or from your own data:

```bash
python scripts/profile_for_dashboard.py mydata.csv --out out/
python scripts/suggest_spec.py out/profile.json --out out/dashboard_spec.json
python scripts/build_dashboard.py out/dashboard_spec.json
```

Every spec field is documented in [`references/spec-format.md`](references/spec-format.md).

## Install

**Claude Code**: copy this folder to `~/.claude/skills/build-dashboard/` (all projects)
or `.claude/skills/build-dashboard/` inside a project:

```bash
git clone https://github.com/yogaibhh/claude-build-dashboard-skill ~/.claude/skills/build-dashboard
```

**claude.ai / Claude desktop**: zip the folder (with `SKILL.md` at the top level of the
folder) and upload it under Settings > Capabilities > Skills. Code execution must be on.
Publishing to Google Sheets needs the Google Drive connector.

Requirements: Python 3.10+, `pandas`, `xlsxwriter`, `openpyxl` (`pyarrow` for Parquet).
LibreOffice is optional; without it the preview image and the formula verification are
skipped and the skill says so.

## Repository layout

```
SKILL.md                         entry point: the 9-step pipeline with a preview gate
scripts/
├── check_deps.py                which libraries (and LibreOffice) are available
├── profile_for_dashboard.py     column roles, cardinality, ranked filter candidates
├── suggest_spec.py              rule-based draft spec from the profile
├── build_dashboard.py           the engine: spec -> workbook + manifest + sanity check
├── dashboard_core.py            shared reading/validation/expected-value code
├── render_preview.py            Dashboard sheet -> PNG via LibreOffice
└── verify_dashboard.py          recalculates in LibreOffice per filter value, compares with pandas
references/
├── spec-format.md               every spec field
├── chart-selection-rules.md     which KPI/chart fits which data shape; the "never" list
├── interactive-filter.md        how the dropdown + SUMIFS engine works
├── xlsx-style.md                palette and layout (for custom fallback scripts)
├── google-sheets-publish.md     upload-and-convert path, what to check after
└── report-template.md           dashboard_report.md structure
examples/                        synthetic data generator, sample data, sample spec
tests/                           pytest suite (LibreOffice tests skip when it's missing)
```

## What is tested, and what isn't

Tested on every push (GitHub Actions, Python 3.10–3.13, plus a job with LibreOffice):

- Profiling and spec drafting on the synthetic example data.
- Building with every chart type, every aggregation, with and without a filter, a
  year filter, top-N with and without "Other", Indonesian labels, and spec errors.
- **Formula correctness in LibreOffice**: region filter, year filter, and awkward category
  values (`A*B`, `Q?`, `=x`, `>5`, `~tilde`, `2024`), every cell compared with pandas.
- A negative control: a deliberately broken formula must make the verifier fail.

Not tested automatically:

- **Microsoft Excel and Google Sheets.** The formulas only use functions both support, and
  the author checked an earlier version of this filter design in Excel (driven through
  COM automation), but CI only runs LibreOffice. After publishing to Sheets, change the dropdown once and check a card moves.
- Chart appearance outside LibreOffice (Excel/Sheets draw fonts and spacing differently).
- Very large files (hundreds of thousands of rows): it works, but formulas recalculate
  slowly; aggregate first.
- The Claude-side steps (plan quality, Google Drive upload) depend on the model and the
  connector and are not covered by the test suite.

## License

No license file yet. Until one is added, all rights are reserved by the author.
