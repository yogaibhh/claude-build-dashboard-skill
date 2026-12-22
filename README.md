# build-dashboard

**Turn a CSV or spreadsheet into an interactive Excel dashboard, just by asking Claude.**

[![tests](https://github.com/yogaibhh/claude-build-dashboard-skill/actions/workflows/tests.yml/badge.svg)](https://github.com/yogaibhh/claude-build-dashboard-skill/actions/workflows/tests.yml)
![Python 3.10–3.13](https://img.shields.io/badge/python-3.10%E2%80%933.13-2A78D6)
[![License: MIT](https://img.shields.io/badge/license-MIT-1BAF7A)](LICENSE)

![The region dropdown changing the KPI cards and charts](docs/filter-demo.gif)

*The same dashboard with the dropdown on (All), North, South, East and West. KPI cards,
the year-over-year change and the category bars all follow it, and the bars re-sort.
Synthetic data, rendered by LibreOffice.*

An [Agent Skill](https://code.claude.com/docs/en/skills) for Claude Code and claude.ai.
Say *"build a dashboard from sales.csv"* (or *"buat dashboard dari data ini"*), check the
plan Claude proposes, and get an `.xlsx` that works in Excel, LibreOffice and, once
uploaded, Google Sheets. No macros, no add-ins.

## Highlights

- **Filters that really work, up to three at once.** Dropdowns (say Year, Region and
  Channel) drive the formulas behind every card and chart, like slicers. Change one and
  everything recalculates, in any spreadsheet app.
- **A province map of Indonesia.** All 38 provinces as colored tiles that follow the
  filters; `Jawa Barat`, `JABAR`, `West Java` and `D.K.I. Jakarta` are all recognized.
- **Year-over-year at a glance.** KPI cards can show `▲ 6.3% vs same months last year`,
  comparing like with like even when the latest year isn't finished.
- **Bars that re-sort themselves.** Category charts stay largest-first for whatever is
  selected.
- **You approve the plan first.** Claude shows the cards, charts and filter it intends to
  build and waits for your go.
- **It proves its own numbers.** The build fails if totals don't reconcile, and a verifier
  recalculates the workbook in LibreOffice for every dropdown value and compares each cell
  with pandas.
- **Looks finished out of the box.** A colored header with the filter box, white KPI cards
  with accent edges, chart cards on a light page, in one of four themes.
- **English or Bahasa Indonesia** labels (`"lang": "id"`), number formats like
  `Rp 597 jt` or `1,710.4 M`.

<p align="center"><img src="docs/preview-id.png" alt="Indonesian example with year and region filters" width="85%"></p>
<p align="center"><em>Indonesian labels, the <code>forest</code> theme, Year and Region filters together, rupiah in millions.</em></p>

### Province map

![Revenue by province as a tile map of Indonesia](docs/map.png)

*Each tile is one province, placed roughly where it lies; darker means more. It's a grid of
cells with a color scale, so it works in Excel, Google Sheets and LibreOffice alike.*

### Four themes

`"theme": "ocean" | "forest" | "sunset" | "slate"` changes the header band, card accents and
chart colors. Cards, page and text stay neutral, so every theme stays easy to read.

![The same dashboard in the ocean, forest, sunset and slate themes](docs/themes.png)

## Compared with Power BI

This is an Excel file, not a BI tool, so here is what you get and what you don't:

| Power BI feature | Here |
|---|---|
| Slicers | ✅ Up to 3 dropdowns that combine (AND), e.g. year + region + channel |
| KPI cards with change vs last year | ✅ Same-months comparison, green ▲ / red ▼ |
| Bar, column, stacked, line charts | ✅ With live sorting and top N + "Other" |
| Map visual | 🟡 Province tile map of Indonesia (colored cells). A real geographic map can't be written into an xlsx by any Python library, and LibreOffice and Sheets wouldn't draw Excel's map chart anyway |
| Click a bar to filter the other visuals (cross-filtering) | ❌ Spreadsheets have no click events without macros; use the dropdowns |
| Drill-down, tooltips with extra fields | ❌ Not possible in plain cells and charts |
| Scheduled refresh from a database | 🟡 Rebuild with one command (`build_dashboard.py dashboard_spec.json`); schedule it yourself |
| Row-level security, sharing in a workspace | ❌ It's a file; share it like any file, or publish to Google Sheets |
| Pie, donut, 3D | ❌ Left out on purpose: bars read better |

What you get in exchange: one `.xlsx` that opens anywhere, no licence, no macros, and
numbers checked against pandas for every filter combination.

## How it works

```
your data ─► profile ─► draft plan (JSON) ─► you confirm ─► build ─► look ─► verify
               │              │                               │        │        │
     column roles,      KPI cards, charts,            the .xlsx with  PNG of  LibreOffice
     filter candidates  one dropdown filter           formulas and    the     recalculates per
                                                      cached values   layout  filter value
```

Claude decides **what** to show by writing a small JSON plan; a tested engine decides
**how** (layout, formulas, styling). The same plan always gives the same workbook, and
rebuilding after the data changes is one command.

```json
{
  "title": "Sales Dashboard",
  "source": "sales.csv",
  "output": "dashboard/sales_dashboard.xlsx",
  "date_column": "order_date",
  "filter": {"column": "region", "label": "Region"},
  "kpis": [
    {"label": "Total Revenue", "column": "revenue", "agg": "sum", "compare": "previous_year"},
    {"label": "Orders", "agg": "count"}
  ],
  "charts": [
    {"type": "line", "title": "Monthly revenue by year", "x": "order_date", "y": "revenue"},
    {"type": "bar", "title": "Revenue by category", "x": "category", "y": "revenue"}
  ]
}
```

Every field is in [`references/spec-format.md`](references/spec-format.md). The workbook
has five sheets: **Dashboard**, **Insights** (computed observations), **Calc** (hidden
formula tables), **Data** (your rows) and **About**.

## Install

**Claude Code**: clone into your skills folder, for all projects or just one:

```bash
git clone https://github.com/yogaibhh/claude-build-dashboard-skill ~/.claude/skills/build-dashboard
# or, inside a project: .claude/skills/build-dashboard
```

**claude.ai / Claude desktop**: build the upload zip and add it under
Settings > Capabilities > Skills (code execution must be on):

```bash
python scripts/package_skill.py        # writes dist/build-dashboard.zip
```

Each CI run on GitHub also attaches the zip as the `build-dashboard-skill-zip` artifact.

**Requirements**: Python 3.10+ with `pandas`, `xlsxwriter`, `openpyxl`
(`pip install -r requirements.txt`; add `pyarrow` for Parquet). LibreOffice is optional;
it powers the preview image and the formula verification, and the skill says when they
were skipped. Publishing to Google Sheets uses the Google Drive connector.

## Use it

In Claude: *"build a dashboard from data/sales.csv"*, *"bikin dashboard excel dari file
ini, filter per wilayah"*, or `/build-dashboard data/sales.csv --sheets`. Claude replies
with a plan like this and waits:

```
KPI cards: Total Revenue (sum, ▲▼ vs last year) | Orders (count) | Avg Order Value (avg)
Charts: Monthly revenue by year (line, static overview) | Revenue by category (bar, follows filter)
Filter: Region (All / East / North / South / West)
Output: data/dashboard/sales_dashboard.xlsx
```

Without Claude, the scripts work on their own:

```bash
pip install -r requirements.txt
python scripts/build_dashboard.py examples/sample_spec.json       # build the demo
python scripts/verify_dashboard.py examples/sample_spec.json      # needs LibreOffice
python scripts/render_preview.py examples/dashboard/sample_sales_dashboard.xlsx

# from your own data
python scripts/profile_for_dashboard.py mydata.csv --out out/
python scripts/suggest_spec.py out/profile.json --out out/dashboard_spec.json
python scripts/build_dashboard.py out/dashboard_spec.json
```

## What's tested, and what isn't

On every push, GitHub Actions runs 43 tests on Python 3.10–3.13 (pandas 2 and 3), plus a
job with LibreOffice that recalculates real workbooks:

- every chart type and aggregation, with no filter, one filter or three combined, year and
  region filters, the province map and its name matching,
  a starting selection, top N with and without "Other", Indonesian labels, all four
  themes, csv / xlsx / Parquet input, spec typos;
- **formula results in LibreOffice for each dropdown value and for combinations of
  dropdowns**: KPI cards, year-over-year changes, every chart cell, every map tile, the
  live-sorted bars (including ties and empty categories),
  and awkward values like `A*B`, `Q?`, `=x`, `>5`;
- a negative control: a deliberately broken formula must make the verifier fail;
- building, verifying and rendering both examples, and packaging the zip.

Not tested automatically, so worth a quick look:

- **Microsoft Excel and Google Sheets.** Only functions all three apps support are used,
  and the author checked an earlier version of the filter design in Excel by hand, but
  CI runs LibreOffice only. After publishing to Sheets, change the dropdown once and see
  a card move.
- Chart looks outside LibreOffice: Excel and Sheets draw fonts and spacing a bit
  differently.
- The Claude side (how good the plan is, the Google Drive upload) depends on the model and
  the connector.

## Limits

- Up to 3 filters of up to 30 values each; up to 6 KPI cards and 6 charts, plus the map.
- The map covers Indonesian provinces only (not cities or other countries).
- No pie, donut or 3D charts, on purpose.
- Which categories make a top N is decided from all data; a category that is small
  overall can land in "Other" for one filter value.
- Big files work: 100,000 rows build in under 10 seconds and verify in LibreOffice in
  about 50 seconds per dropdown value. Each filter setup adds one hidden formula per row,
  so hundreds of thousands of rows recalculate slowly in Excel and Sheets: aggregate first.
- Needs row-level data for the filter. With only summary tables, Claude falls back to a
  static dashboard and says so.

## Repository layout

```
SKILL.md                     what Claude follows: 9 steps with a plan-approval stop
scripts/
  profile_for_dashboard.py   column roles, cardinality, filter candidates
  suggest_spec.py            draft plan from the profile
  build_dashboard.py         the engine: plan -> workbook + manifest + sanity check
  indonesia_provinces.py     38 provinces: tile positions and accepted spellings
  dashboard_core.py          shared reading, validation and expected values
  render_preview.py          Dashboard sheet -> PNG (LibreOffice)
  verify_dashboard.py        recalculate per filter value, compare with pandas
  check_deps.py              what's installed
  package_skill.py           zip for claude.ai
references/                  spec format, chart rules, filter design, style, Sheets, report
examples/                    synthetic data generator, data, English and Indonesian plans
tests/                       pytest suite (LibreOffice tests skip when it's missing)
```

## Ringkasan (Bahasa Indonesia)

Skill ini mengubah file CSV, Excel, Parquet atau JSON menjadi dashboard Excel yang benar-benar
interaktif: sampai tiga dropdown (misalnya tahun, wilayah, kanal) menggerakkan rumus di
balik semua kartu KPI dan grafik, ada perbandingan dengan periode yang sama tahun lalu,
grafik batang otomatis terurut, dan peta kotak 38 provinsi Indonesia yang ikut filter.
Fitur Power BI yang butuh klik atau peta geografis asli tidak bisa dibuat di file Excel;
tabel "Compared with Power BI" di atas menjelaskan apa yang ada dan tidak.
Claude menunjukkan rencananya dulu dan baru membangun setelah kamu setuju. Label bisa
berbahasa Indonesia (`"lang": "id"`). Rumusnya diuji di LibreOffice untuk setiap pilihan
filter; Excel dan Google Sheets belum diuji otomatis.

## License

[MIT](LICENSE) © 2026 Muhamad Yoga Ibrahim
