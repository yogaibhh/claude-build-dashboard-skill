# Dashboard spec format (`dashboard_spec.json`)

The spec is the confirmed plan written as JSON. `scripts/build_dashboard.py` turns it into
the workbook; nothing about layout, formulas or styling goes in the spec. Paths are
relative to the spec file's own folder. A complete, working example is
`examples/sample_spec.json`.

```json
{
  "title": "Sales Dashboard",
  "subtitle": "Orders 2023-2025",
  "source": "../sales.csv",
  "sheet": null,
  "output": "sales_dashboard.xlsx",
  "lang": "en",
  "author": "",
  "about": "Where the data comes from, caveats.",
  "date_column": "order_date",
  "filter": {"column": "region", "label": "Region"},
  "kpis": [ ... up to 6 ... ],
  "charts": [ ... up to 6 ... ],
  "data_columns": null,
  "insights_extra": []
}
```

| Field | Required | Meaning |
|---|---|---|
| `title` | yes | Dashboard title (also the workbook title). |
| `subtitle` | no | One muted line under the title. |
| `source` | yes | Row-level data: csv, tsv, xlsx, parquet, json, jsonl. |
| `sheet` | no | Sheet name or index when `source` is an xlsx. |
| `output` | yes | Where to write the `.xlsx`. A `.manifest.json` is written next to it. |
| `theme` | no | `ocean` (default, navy header, blue accent), `forest` (green), `sunset` (plum header, orange accent) or `slate` (charcoal, indigo). Sets the header band, card accents and series colors; the page, cards and text stay neutral. |
| `lang` | no | `en` (default) or `id`: language of the workbook's own labels (hint text, sheet names Insights/Temuan and About/Tentang, month names, "Other"/"Lainnya"). Your titles and labels are used as written. |
| `date_column` | when any chart or the filter uses dates | Parsed with `pandas.to_datetime(format="mixed")`. Unparseable rows still count in totals but sit in no date bucket (noted on the About sheet). |
| `filters` | no | Up to 3 dropdowns at once, e.g. `[{"column": "region"}, {"column": "channel"}, {"column": "order_date", "by": "year"}]`. Each entry takes the same fields as `filter`. They combine with AND. At most one period filter, no dimension twice. Use either `filter` or `filters`. |
| `map` | no | Indonesian province map on its own sheet (Map / Peta): `{"column": "province", "y": "revenue", "agg": "sum", "title": "...", "format": "..."}`. See below. |
| `filter` | no | `null` for no filter. `{"column": "region"}` for a categorical dropdown, or `{"column": "<date_column>", "by": "year"}` / `"by": "quarter"` for a period dropdown. Optional `label`. Optional `default`: the value the dropdown starts on (default `(All)`), e.g. the latest year; the cached numbers match it. At most 30 distinct values. |
| `data_columns` | no | Columns to show on the Data sheet (default: all). Columns the dashboard needs are always kept. |
| `insights_extra` | no | Extra sentences for the Insights sheet, written by you from the data. |

## KPI cards

```json
{"label": "Total Revenue", "column": "revenue", "agg": "sum", "format": "#,##0", "reactive": true, "note": "IDR", "compare": "previous_year"}
```

- `agg`: `sum`, `avg`, `count` (rows; no `column` needed), `min`, `max`.
- `format`: Excel number format. Default `#,##0` (`#,##0.00` for `avg`). Examples:
  `"Rp #,##0"`, `"0.0%"` (for a 0–1 ratio), `"#,##0,,\" jt\""` (millions).
- `reactive` (default `true` when there is a filter): follows the dropdown.
- `note`: small line under the value. Default: empty for cards that follow the filters, "all data" for cards that don't (only when the dashboard has filters).
- `compare: "previous_year"`: replaces the note with the change against the same months of
  the year before, e.g. `+6.3% vs same months last year` (green up, red down). "The year"
  is the selected year with a year filter, otherwise the latest year in the data; "same
  months" means January up to the last month that year has data, so a half-finished year
  is compared fairly. Needs `date_column`; not available with a quarter filter.

## Charts

```json
{"type": "bar", "title": "Revenue by category", "x": "category", "y": "revenue", "agg": "sum", "top_n": 10}
```

| Field | Meaning |
|---|---|
| `type` | `line`, `bar` (horizontal), `column`, `stacked_column`, `grouped_column`. No pie, donut or 3D, on purpose (see chart-selection-rules.md). |
| `title` | Chart title. When the dashboard has filters, charts that ignore them get " (all data)" added automatically. |
| `x` | Category column. For `line` it is the date column. `@year`, `@quarter`, `@month` use periods derived from `date_column`. |
| `y`, `agg` | Measure and aggregation, same as KPI cards (`count` needs no `y`). |
| `series` | Second dimension for `stacked_column` / `grouped_column` (≤ 8 values), e.g. `"channel"` or `"@year"`. |
| `bucket` | `line` only: `day`, `month` (default), `quarter`, `year`. |
| `split_by_year` | `line` only, default `true`: with ≥ 2 years and a month/quarter bucket, draws one line per year (light→dark, oldest→newest) over Jan–Dec. |
| `top_n` | Categorical `x` only, default 10. The rest becomes one "Other" bar for `sum`/`count` (an `avg` has no meaningful "Other", so it is left out). A note is added if "Other" is over 20% of the total. |
| `other` | Default `true`. `false` shows only the top N, with no "Other" bar. |
| `sort` | Default `true`. Single-series `bar`/`column` charts that follow the filter re-sort live, largest first, when the dropdown changes ("Other" stays last). `false` keeps the build-time order. |
| `reactive` | Default `true`, except `line` (a whole-period overview, default `false`). A chart split by the filter's own dimension is always static: filtering it would leave one bar. |
| `format` | Number format for labels and axis. |
| `series_name` | Legend name for a single-series chart (default: the title). |

Which categories make the top N is decided at build time from all data; with a filter, a
category that is small overall but large in one region can fall into "Other". Stacked and
grouped charts keep a fixed order so colors don't jump around. Periods are always in
chronological order.

Unknown fields are rejected with a suggestion (`unknown field "agregate" (did you mean
"agg"?)`), so a typo never silently falls back to a default. Fields starting with `_` are
treated as notes and ignored.

## Several filters

With `filters`, every Data row gets a hidden 0/1 "match" column:
`=IF(AND(OR(region="(All)", row_region&""=region&""), OR(channel=...)), 1, 0)`, and every
cell that follows the filters adds `match = 1` to its `SUMIFS`. A chart split by one of the
filtered dimensions (e.g. "Revenue by region" with a Region filter) ignores that one filter
and still follows the others; a chart split by every filtered dimension stays static.
Year-over-year cards use the year dropdown to pick the year and the others to filter rows.
With 100k+ rows the match column adds one formula per row; Excel and LibreOffice handle it,
Google Sheets recalculates more slowly.

## Province map

Real map charts can't be written into an xlsx by any Python library, and LibreOffice and
Google Sheets wouldn't draw Excel's map chart anyway. So the map is a tile grid: one cell
per province (all 38), placed roughly where it lies, colored from light to dark by its value
with a color scale. Every tile is a formula, so it follows the dropdowns like a chart
(except a filter on the same column). Names are matched loosely: `Jawa Barat`, `JABAR`,
`West Java`, `Prov. Jawa Barat`, `D.K.I. Jakarta`, `DI Yogyakarta`, `Kep. Bangka Belitung`
all work. Values that aren't a province are listed in the build notes and left off the map
(they still count in the KPI cards). `suggest_spec.py` adds a map when most values of a
column are province names.

## What the engine guarantees

- Every formula cell has a cached value computed in pandas, so the file shows correct
  numbers on first open, before anything recalculates.
- Criteria are written as exact matches (`"=" & value`, with `*`, `?`, `~` escaped), so
  values like `A*B`, `Q?`, `>5` or `=x` don't turn into wildcards or comparisons.
- The build fails (exit code 3) if any chart table or KPI total doesn't reconcile with the
  data within 0.1%.
- Live sorting uses `SUMPRODUCT` ranks plus `INDEX`/`MATCH`, which Excel, LibreOffice and
  Google Sheets all support, and ties keep their original order.
- `verify_dashboard.py` can then prove the formulas give the same numbers for every
  filter value, in a real spreadsheet engine.

## Exit codes

`build_dashboard.py`: 0 built, 2 spec problem (message says what to fix), 3 sanity check
failed. `verify_dashboard.py`: 0 pass, 1 mismatch, 4 LibreOffice not available (not a pass).
