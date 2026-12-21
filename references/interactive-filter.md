# Interactive filter mechanism — dropdown + formulas

`scripts/build_dashboard.py` implements everything below (plus exact-match criteria
escaping and a dropdown list stored on `Calc`). Read this file to understand the engine, or
when writing a custom fallback script.

This is what makes the dashboard genuinely interactive rather than a static picture: one
data-validation dropdown cell drives real spreadsheet formulas, which the KPI cards and
selected charts read from. No macros, no COM automation, no Slicers — this works in plain
Excel and survives conversion to Google Sheets, which is exactly why it was chosen over
native PivotTable Slicers (see the README for that trade-off).

## Choosing the filter dimension

1. Prefer a date/time column spanning multiple years or periods (e.g. filter by Year).
2. Else the highest-ranked categorical candidate from `profile.json`: business-relevant
   name (`region|channel|category|segment|branch|store|department|product_line|...`) and
   cardinality in **2–12** (a dropdown with 40 options is unusable).
3. Else: no filter. Say so in the preview — do not force a bad filter dimension onto data
   that doesn't have one.

**If a candidate breakdown chart's own categorical axis IS the chosen filter dimension**
(e.g. filter = Region, and there's also a "Revenue by Region" chart), exclude that one
chart from filter-reactivity — filtering it would just collapse it to a single bar, which
tells the viewer nothing. Keep it static, and optionally highlight the selected category
with a distinct point color (see the existing promo-chart pattern in `xlsx-style.md`) if
you want visual echo of the filter selection.

## Layout

- The dropdown cell lives on the Dashboard sheet, near the title, clearly labeled ("Filter:
  Region") and styled as a control (light fill + border), not a bare cell.
- A `Calc` worksheet (hidden via `worksheet.hide()`) holds every formula table the filter
  drives — nothing on `Calc` is meant to be read directly by a viewer.

## Exact-match criteria

A bare `SUMIFS(..., range, "A*B")` treats `*` and `?` as wildcards and a leading `>`, `<`
or `=` as a comparison. The engine therefore writes every criterion as `"=" & value` with
`~`, `*` and `?` escaped (`~~`, `~*`, `~?`), both for category keys (literal strings on
`Calc`) and for the dropdown selection (a formula in `Calc!B1`). Do the same in a custom
script.

## Data validation dropdown

```python
dash.write("B2", "Filter: Region", f_filter_label)
dash.data_validation("C2", {
    "validate": "list",
    "source": ["(All)"] + sorted(df["region"].unique().tolist()),
})
dash.write("C2", "(All)", f_filter_value)   # default selection
```

## Filtered KPI cards

Each filter-reactive KPI card's value cell is written as a formula directly (no separate
Calc-sheet indirection needed for scalars) — an `IF` branch handles `"(All)"`:

```python
n = len(df)  # bound the range explicitly; never use whole-column $O:$O on large data
total_formula = (
    f'=IF(Dashboard!$C$2="(All)", SUM(Data!$O$2:$O${1+n}), '
    f'SUMIFS(Data!$O$2:$O${1+n}, Data!$G$2:$G${1+n}, Dashboard!$C$2))'
)
cached_value = df["revenue"].sum()  # default = unfiltered, matches the "(All)" default
dash.write_formula("C6", total_formula, kval_fmt("#,##0"), cached_value)
```

The `cached_value` argument is mandatory on every formula cell this skill writes —
`xlsxwriter` never evaluates formulas itself, so without a cached value the cell would show
0/blank until something recalculates it. Compute the cached value in Python from the same
data, using the same default (`"(All)"`) the dropdown starts on.

## Filtered chart-source tables

Charts bind to cell ranges, not literals, so each filter-reactive chart needs a small table
on `Calc` shaped exactly like the chart needs, with each value cell a two-criteria SUMIFS
(category AND filter):

```python
calc = wb.add_worksheet("Calc")
calc.hide()
categories = sorted(df["category"].unique())
calc.write_column("A2", categories)
last = 1 + n
for i, cat in enumerate(categories):
    row = 2 + i
    formula = (
        f'=IF(Dashboard!$C$2="(All)", '
        f'SUMIFS(Data!$O$2:$O${last}, Data!$E$2:$E${last}, Calc!$A{row}), '
        f'SUMIFS(Data!$O$2:$O${last}, Data!$E$2:$E${last}, Calc!$A{row}, '
        f'Data!$G$2:$G${last}, Dashboard!$C$2))'
    )
    cached = df.loc[df["category"] == cat, "revenue"].sum()  # "(All)" default
    calc.write_formula(row - 1, 1, formula, fmt_int, cached)

ch = wb.add_chart({"type": "bar"})
ch.add_series({
    "categories": f"=Calc!$A$2:$A${1 + len(categories)}",
    "values": f"=Calc!$B$2:$B${1 + len(categories)}",
    ...
})
```

- Static (non-filter-reactive) charts keep pointing at the ordinary aggregate sheets
  exactly as in `xlsx-style.md` — only filter-reactive charts point at `Calc`.
- Row/column bounds are always computed from the actual data (`len(df)`, `len(categories)`)
  — never hardcoded guesses.

## Verification the script itself should do

Before writing the workbook, compute the `"(All)"`-default cached values in pandas and
assert they match the corresponding static aggregate (e.g. the Calc category sums must sum
to the same total as the headline revenue KPI) — the same `assert drift < 0.001` sanity check the engine runs, extended to cover the
filter engine.
