# Excel style guide

`scripts/build_dashboard.py` already implements this style, so a spec-built dashboard
follows it automatically. Read this file only when writing a custom fallback script
(SKILL.md, Step 5), so that custom parts look like they came from the same hand.

## Layout the engine uses

A colored header band (title, subtitle, filter box) on a light gray page (`#F2F4F8`),
then "Key numbers" with white KPI cards in a 3-column grid (thin border, a 2 px top edge in the theme accent, left-aligned label, 22 pt value, an optional note or "+6.3% vs same months last year" line), then "Trends and breakdown" with white chart cards two per row, light dashed gridlines and no
plot border. Colors come from four themes (`ocean`, `forest`, `sunset`, `slate`) in
`build_dashboard.py`; the palette below is the `ocean` theme. Match this in a custom
fallback script.

## Palette (reuse verbatim unless the data demands a different accent)

```python
BLUE = "#2A78D6"          # categorical slot 1 / sequential base
AQUA = "#1BAF7A"          # categorical slot 2
YELLOW = "#EDA100"        # categorical slot 3
YEAR_RAMP = {"2022": "#86B6EF", "2023": "#2A78D6", "2024": "#0D366B"}  # ordinal, light->dark = old->new
INK = "#0B0B0B"
INK_2 = "#52514E"
MUTED = "#898781"
GRID = "#E1E0D9"
AXIS = "#C3C2B7"
CARD_FILL = "#F7F6F3"
BAD = "#D03B3B"           # negative/declining KPI values only
```

For an ordinal dimension with a different number of steps than 3 years, generate the ramp
by interpolating between the lightest and darkest `YEAR_RAMP` values — never introduce an
unrelated hue for what is still an ordinal sequence.

## Chart helpers (reuse verbatim)

```python
def money(chart_axis_kwargs=None):
    base = {
        "num_font": {"size": 9, "color": MUTED},
        "num_format": "#,##0",
        "line": {"none": True},
        "major_gridlines": {"visible": True, "line": {"color": GRID, "width": 0.75}},
        "major_tick_mark": "none",
    }
    if chart_axis_kwargs:
        base.update(chart_axis_kwargs)
    return base

def cat_axis(extra=None):
    base = {"num_font": {"size": 9, "color": MUTED}, "line": {"color": AXIS}, "major_tick_mark": "none"}
    if extra:
        base.update(extra)
    return base

def style_chart(chart, title, legend_bottom=False):
    chart.set_title({"name": title, "name_font": {"size": 11, "bold": True, "color": INK}})
    chart.set_chartarea({"border": {"none": True}, "fill": {"color": "#FFFFFF"}})
    chart.set_plotarea({"border": {"none": True}, "fill": {"color": "#FFFFFF"}})
    chart.set_legend({"position": "bottom", "font": {"size": 9, "color": INK_2}} if legend_bottom else {"none": True})
    chart.set_size({"width": 540, "height": 320})
```

Single-series bar/column charts get direct data labels and a hidden value axis instead of
a legend (`data_labels: {"value": True, "num_format": "#,##0", "font": {"size": 9, "color": INK_2}}`,
`{"visible": False, "major_gridlines": {"visible": False}}`). Multi-series charts (year
lines, stacked channel columns) get a bottom legend instead.

## KPI cards

Merged 3-column-wide cells per card, laid out in a row: label (small, bold, `CARD_FILL`
background) → big value (`font_size 20`, bold, `num_format` matched to the metric) →
subtitle (muted, small). Use `BAD` color for the value only when it represents a decline
(e.g. negative YoY growth) — everything else stays `INK`.

```python
def kval_fmt(num_format, color=INK):
    return wb.add_format({
        "font_size": 20, "bold": True, "font_color": color, "bg_color": CARD_FILL,
        "align": "center", "valign": "vcenter", "num_format": num_format,
    })
```

## Sheet order (always this order)

1. **Dashboard** — title, subtitle, filter dropdown, KPI card row, then charts.
2. **Insights** — numbered written observations computed from the data (not hand-waved).
3. Aggregate/source sheets feeding the static charts, one per chart family (e.g.
   `Monthly_Trend`, `Category`, `Channel_Region`) — each an `add_table` with a named table
   and light table style.
4. **Calc** (hidden) — the filter engine's formula tables, per `interactive-filter.md`.
5. **Data** — full row-level cleaned data, autofiltered, frozen header row.
6. **About** — data source, license/caveats, cleaning decisions, pipeline description,
   tools used.

## Sanity check (mandatory in every generated script)

Before writing the workbook, assert that the aggregate/chart-source sums reconcile with the
headline KPI totals (`assert drift < 0.001`, as the engine does), and
extend this to the filter engine's `"(All)"`-default cached values per
`interactive-filter.md`. Print the check result; let the script fail loudly if it doesn't
hold rather than shipping a dashboard with inconsistent numbers.

## Formatting conventions

- `hide_gridlines(2)` on every text/dashboard sheet (not on `Data`, where gridlines help
  readability of raw rows).
- Explicit column widths tuned to content — never leave default 8.43-character columns on
  a dashboard sheet.
- `set_zoom(90)` on the Dashboard sheet.
- Workbook properties (`wb.set_properties`) always set: title, author, a comment noting the
  data source.
