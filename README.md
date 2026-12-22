# build-dashboard

A Claude skill that turns a CSV or spreadsheet into an Excel dashboard with working
dropdown filters. No macros, no add-ins.

[![tests](https://github.com/yogaibhh/claude-build-dashboard-skill/actions/workflows/tests.yml/badge.svg)](https://github.com/yogaibhh/claude-build-dashboard-skill/actions/workflows/tests.yml)
[![License: MIT](https://img.shields.io/badge/license-MIT-2A78D6)](LICENSE)

![Example dashboard built from synthetic sales data](docs/preview.png)

## Quick start

```bash
git clone https://github.com/yogaibhh/claude-build-dashboard-skill ~/.claude/skills/build-dashboard
pip install -r ~/.claude/skills/build-dashboard/requirements.txt
```

Then ask Claude Code: *"build a dashboard from sales.csv"*. It shows you a plan (which
cards, charts and filters) and builds only after you say yes.

For claude.ai, run `python scripts/package_skill.py` and upload `dist/build-dashboard.zip`
under Settings > Capabilities > Skills. Code execution has to be on.

## What you get

One `.xlsx` with a Dashboard sheet (KPI cards and up to six charts), an Insights sheet,
the cleaned data, and a short About sheet. It opens in Excel, LibreOffice and Google Sheets.

The filters are real formulas, not pivot tables. Pick a region in the box and every card
and chart that depends on it recalculates. You can combine up to three filters, for
example year, region and channel. Anything that ignores the filters is labelled
"(all data)".

![The region filter changing the cards and charts](docs/filter-demo.gif)

Other things it does:

- KPI cards can show the change against the same months of the previous year, so a
  half-finished year is compared fairly.
- Bar charts keep the largest category on top for whatever is selected.
- If a column holds Indonesian province names, it adds a tile map of the 38 provinces
  that follows the filters. Spellings like `Jawa Barat`, `JABAR` and `West Java` all work.
- Labels in English or Bahasa Indonesia, and four color themes (`ocean`, `forest`,
  `sunset`, `slate`).

![Revenue by province as a tile map](docs/map.png)

## How it works

Claude doesn't write the Excel code. It profiles your data and writes a small JSON plan,
and `scripts/build_dashboard.py` turns that plan into the workbook. The same plan always
gives the same file, and you can rebuild after the data changes without Claude:

```json
{
  "title": "Sales Dashboard",
  "source": "sales.csv",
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

```bash
python scripts/build_dashboard.py dashboard_spec.json
```

All fields are described in [references/spec-format.md](references/spec-format.md). A typo
in a field name stops the build with a suggestion instead of being ignored.

## Testing

CI runs 43 tests on Python 3.10 to 3.13. One job installs LibreOffice, recalculates the
example workbooks for every filter value and combination, and compares each card, chart
cell and map tile with the same numbers computed in pandas. A deliberately broken formula
has to make that check fail.

What isn't tested:

- Microsoft Excel and Google Sheets. The formulas only use functions all three apps
  support, but CI only runs LibreOffice. After you open a dashboard in Excel or Sheets,
  change a filter once and check that a card changes.
- How charts look outside LibreOffice. Fonts and spacing differ a little.
- The parts done by Claude: how good the plan is, and uploading to Google Sheets.

## Compared with Power BI

It's a spreadsheet, so some things aren't possible.

| Feature | Here |
|---|---|
| Slicers | Yes, up to 3 dropdowns combined |
| Change vs last year on cards | Yes |
| Bar, column, stacked and line charts | Yes |
| Map | Partly: a tile map of Indonesian provinces, not a geographic map |
| Click a chart to filter the others | No, spreadsheets can't do that without macros |
| Drill-down, rich tooltips | No |
| Scheduled refresh | Rebuild with one command and schedule it yourself |
| Pie, donut, 3D | Left out on purpose |

## Limits

- Up to 3 filters with 30 values each, 6 KPI cards and 6 charts, plus the map.
- The filter needs row-level data. With only summary tables you get a static dashboard.
- Each filter adds a hidden formula per row. 100,000 rows build in about 10 seconds, but
  Excel and Sheets get slow past a few hundred thousand rows, so aggregate first.
- Top N categories are chosen from all data, so a category can fall into "Other" for one
  filter value.

## Repository

```
SKILL.md        the steps Claude follows, including the plan check
scripts/        profiling, plan suggestion, the builder, preview and verification
references/     plan format, chart rules, filter design, styling, Google Sheets
examples/       synthetic sales data and two example plans (English and Indonesian)
tests/          pytest; LibreOffice tests skip when it isn't installed
```

## Bahasa Indonesia

Skill ini membuat dashboard Excel dari file CSV atau spreadsheet. Filter dropdown-nya
berupa rumus, jadi kartu dan grafik ikut berubah saat pilihan diganti, sampai tiga filter
sekaligus. Ada perbandingan dengan periode yang sama tahun lalu dan peta kotak provinsi
Indonesia. Label bisa berbahasa Indonesia dengan `"lang": "id"`. Rumusnya diuji di
LibreOffice, sedangkan Excel dan Google Sheets belum diuji otomatis.

## License

MIT, © 2026 Muhamad Yoga Ibrahim. See [LICENSE](LICENSE).
