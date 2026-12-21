# dashboard_report.md — canonical structure

```markdown
# Dashboard report — <dataset name>

Run: <YYYY-MM-DD HH:MM> · Interpreter: <python path + version> · Skill: build-dashboard

## 1. Data source

| | |
|---|---|
| Input | <absolute path(s)> |
| Mode | Precomputed aggregates (data/processed/ + kpis.json) OR Derived from raw/cleaned rows |
| Output | <absolute path to dashboard/> |

## 2. KPI cards

| Card | Aggregation | Value | Filter-reactive? |
|---|---|---|---|
| Total Revenue | sum | 8,350,000 | yes |

## 3. Charts

| Chart | Type | Source | Filter-reactive? | Notes |
|---|---|---|---|---|
| Monthly Revenue by Year | line | Monthly_Trend sheet | no (static overview) | ordinal year ramp |
| Revenue by Category | bar | Calc (filtered) | yes | top 10 shown, no "Other" needed (5 categories) |

Measures considered but not surfaced (if any), and why: <list or "None — all qualifying
measures were shown">.

## 4. Filter

| | |
|---|---|
| Dimension | <e.g. Region> |
| Values | (All), Retail, Discount, E-commerce |
| Reacts | <KPI cards / charts listed> |
| Static (unaffected) | <charts listed, with reason> |

If no filter was applied: "No filter dimension — <reason, e.g. no categorical column had a
dropdown-friendly cardinality>."

## 5. Sanity check

<pass/fail + drift value, e.g. "PASS — chart-source sums match headline KPIs within 0.001,
including the filter engine's (All)-default cached values.">

## 6. Filter verification

<"PASS: LibreOffice recalculated the workbook for (All) and N filter values; all M cells
matched pandas." / "FAIL: ..." with the mismatching cells / "Not run: LibreOffice is not
installed here; cached values were checked by the build's sanity check only.">

## 7. Google Sheets

<Link, or "Not requested for this run.">  Conversion note (only if published): "data,
formulas, and the filter dropdown are expected to survive; verify the Calc sheet is still
hidden and check chart styling after opening."

## 8. Reproduce

    <interpreter> <SKILL_DIR>/scripts/build_dashboard.py <absolute path to dashboard_spec.json>

(or `<interpreter> build_dashboard_<slug>.py` if a custom fallback script was used)

Requires: pandas, xlsxwriter, openpyxl (pyarrow if reading .parquet).
```

Notes:
- §3's "measures not surfaced" and §4's "static (unaffected)" lines must never be omitted
  — silently dropping something the rules capped is exactly what this section exists to
  prevent.
- If the dataset had no viable filter, say so plainly in §4 rather than leaving it blank.
