"""Build an interactive Excel dashboard from a dashboard spec (JSON).

Usage:
    python build_dashboard.py <spec.json> [--out <file.xlsx>]

The spec says WHAT to show (KPI cards, charts, one filter); this script owns HOW: the
workbook layout, the dropdown + SUMIFS filter engine, cached formula values, styling, and
a sanity check that fails loudly if the numbers don't reconcile. See
references/spec-format.md for every field, and examples/ for a complete spec.

Writes the workbook plus `<name>.manifest.json` next to it: the cell address and meaning
of every formula cell, which `verify_dashboard.py` uses to recalculate the workbook in a
real spreadsheet engine and compare against pandas.
"""

from __future__ import annotations

import argparse
import json
import sys
from datetime import datetime
from pathlib import Path

import pandas as pd
import xlsxwriter
from xlsxwriter.utility import xl_col_to_name, xl_rowcol_to_cell

sys.path.insert(0, str(Path(__file__).resolve().parent))
from dashboard_core import (  # noqa: E402
    ALL, MAX_SERIES, SpecError, col_of, expected_delta, expected_value, filter_column,
    filter_values,
    load_spec, prepare, py, read_any, resolve)

# ---------------------------------------------------------------- style
INK, INK_2, MUTED = "#111827", "#4B5563", "#8A94A6"
GOOD, BAD = "#15803D", "#DC2626"
GRID, AXIS = "#E8EBF0", "#CBD2DC"
PAGE_BG, CARD_FILL, CARD_BORDER = "#F2F4F8", "#FFFFFF", "#E1E5EC"
FONT = "Calibri"

# A theme sets the header band, the accent and the series colors. Everything else
# (page, cards, text) stays neutral so any theme reads well.
THEMES = {
    "ocean": {"header": "#0F2747", "header_sub": "#A9BEDB", "accent": "#2A78D6",
              "palette": ["#2A78D6", "#1BAF7A", "#EDA100", "#7A5CC7", "#E0663A", "#3E8E9E",
                          "#C2417F", "#8A8F3C"],
              "ramp": ("#A7C9F2", "#0D366B")},
    "forest": {"header": "#123D26", "header_sub": "#A6CBB3", "accent": "#1B7A4A",
               "palette": ["#1B7A4A", "#E0A21B", "#2F7FB8", "#C2553A", "#6E8B3D", "#7A5CC7",
                           "#3E8E9E", "#C2417F"],
               "ramp": ("#A6D8B8", "#0E4A2B")},
    "sunset": {"header": "#3B1F3F", "header_sub": "#D6B6CF", "accent": "#E0663A",
               "palette": ["#E0663A", "#2A78D6", "#EDA100", "#7A5CC7", "#1BAF7A", "#C2417F",
                           "#3E8E9E", "#8A8F3C"],
               "ramp": ("#F6C1A6", "#8A2E12")},
    "slate": {"header": "#1F2937", "header_sub": "#B6BFCC", "accent": "#4F46E5",
              "palette": ["#4F46E5", "#0EA5A4", "#F59E0B", "#EC4899", "#10B981", "#6366F1",
                          "#64748B", "#EF4444"],
              "ramp": ("#C7D2FE", "#312E81")},
}

# Dashboard grid: A = margin, then three cards of 4 columns with a narrow gap column.
COL_W, GAP_W, MARGIN_W = 12, 2.5, 2.5
CARD_COLS = (1, 6, 11)          # B, G, L
GAP_COLS = (5, 10)              # F, K
COL_PX = int(COL_W * 7 + 0.5) + 5
GAP_PX = int(GAP_W * 7 + 0.5) + 5
CONTENT_PX = 12 * COL_PX + 2 * GAP_PX
CHART_W = (CONTENT_PX - GAP_PX) // 2
CHART_H = 320
CHART_ROWS = 17                 # 17 rows x 20 px = chart height + a 20 px gap
KPI_TOP = 7

TEXT = {
    "en": {"filter": "Filter", "all_data": "all data", "follows": "follows the filter",
           "hint": "Pick a value in the box. Cards and charts marked ● follow it.",
           "sec_kpi": "KEY NUMBERS", "sec_charts": "TRENDS & BREAKDOWN",
           "insights": "Insights", "about": "About", "other": "Other",
           "computed_on_all": "Computed on all data (the filter does not change this sheet).",
           "delta_fmt": '"▲ "0.0%" vs same months last year";"▼ "0.0%" vs same months last year";"0.0% vs same months last year"',
           "months": ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct",
                      "Nov", "Dec"]},
    "id": {"filter": "Filter", "all_data": "semua data", "follows": "ikut filter",
           "hint": "Pilih nilai di kotak. Kartu dan grafik bertanda ● ikut berubah.",
           "sec_kpi": "ANGKA UTAMA", "sec_charts": "TREN & RINCIAN",
           "insights": "Temuan", "about": "Tentang", "other": "Lainnya",
           "computed_on_all": "Dihitung dari semua data (filter tidak mengubah sheet ini).",
           "delta_fmt": '"▲ "0.0%" vs periode sama tahun lalu";"▼ "0.0%" vs periode sama tahun lalu";"0.0% vs periode sama tahun lalu"',
           "months": ["Jan", "Feb", "Mar", "Apr", "Mei", "Jun", "Jul", "Agu", "Sep", "Okt",
                      "Nov", "Des"]},
}

DASH, CALC, DATA = "Dashboard", "Calc", "Data"
SEL = f"{DASH}!$C$4"
CRIT = f"{CALC}!$B$1"


def initial_selection(spec: dict, values: list):
    """The dropdown's starting value: the spec's filter.default, else (All)."""
    default = (spec.get("filter") or {}).get("default", ALL)
    if default == ALL:
        return ALL
    for v in values:
        if v == default or str(v) == str(default):
            return v
    raise SpecError(f'filter default "{default}" is not one of the filter values {values}')


def ramp(n: int, theme: dict) -> list[str]:
    """Ordinal light->dark colors (oldest -> newest)."""
    if n <= 1:
        return [theme["accent"]]
    light, dark = theme["ramp"]
    a = [int(light[i:i + 2], 16) for i in (1, 3, 5)]
    b = [int(dark[i:i + 2], 16) for i in (1, 3, 5)]
    return ["#" + "".join(f"{round(a[c] + (b[c] - a[c]) * k / (n - 1)):02X}" for c in range(3))
            for k in range(n)]


def criterion(value) -> str:
    """A SUMIFS criterion that matches `value` exactly (no wildcard surprises)."""
    s = str(value)
    s = s.replace("~", "~~").replace("*", "~*").replace("?", "~?")
    return "=" + s


# ---------------------------------------------------------------- builder

class Builder:
    def __init__(self, spec: dict, df: pd.DataFrame, notes: list[str], out: Path):
        self.spec, self.df, self.notes, self.out = spec, df, notes, out
        self.lang = TEXT.get(spec.get("lang", "en"), TEXT["en"])
        self.t = THEMES[spec.get("theme", "ocean")]
        self.n = len(df)
        self.fcol = filter_column(spec)
        self.fvals = filter_values(df, spec)
        self.sel = initial_selection(spec, self.fvals)
        self.manifest = {"spec_title": spec["title"], "filter": None, "kpis": [], "tables": [],
                         "notes": notes}
        self.checks: list[dict] = []
        self.wb = xlsxwriter.Workbook(str(out), {"use_future_functions": True,
                                                 "nan_inf_to_errors": True})
        self.fmt = {}

    # ------------------------------------------------------------ helpers
    def f(self, **props):
        props.setdefault("font_name", FONT)
        key = tuple(sorted(props.items()))
        if key not in self.fmt:
            self.fmt[key] = self.wb.add_format(props)
        return self.fmt[key]

    def rng(self, col: str) -> str:
        letter = self.letters[col]
        return f"{DATA}!${letter}$2:${letter}${self.n + 1}"

    def agg_expr(self, agg: str, y: str | None, conds: list[tuple[str, str]]) -> str:
        yr = self.rng("_one" if agg == "count" else y)
        args = "".join(f", {self.rng(c)}, {crit}" for c, crit in conds)
        if agg in ("sum", "count"):
            return f"SUMIFS({yr}{args})" if conds else f"SUM({yr})"
        if agg == "avg":
            return f'IFERROR(AVERAGEIFS({yr}{args}),"")' if conds else f"AVERAGE({yr})"
        fn = {"min": "MIN", "max": "MAX"}[agg]
        return f"{fn}IFS({yr}{args})" if conds else f"{fn}({yr})"

    def cache(self, agg, y, reactive: bool, where=None, exclude=None):
        """Cached value for a formula cell, for the dropdown's starting selection."""
        return expected_value(self.df, agg, y, where=where, exclude=exclude,
                              filter_col=self.fcol if reactive else None,
                              filter_sel=self.sel if reactive else ALL)

    def formula(self, agg, y, conds, reactive: bool) -> str:
        base = self.agg_expr(agg, y, conds)
        if not reactive or not self.fcol:
            return "=" + base
        filt = self.agg_expr(agg, y, conds + [(self.fcol, CRIT)])
        return f'=IF({SEL}="{ALL}",{base},{filt})'

    # ------------------------------------------------------------ sheets
    def build(self) -> dict:
        wb = self.wb
        wb.set_properties({
            "title": self.spec["title"],
            "author": self.spec.get("author", ""),
            "comments": f"Built by build-dashboard from {Path(self.spec['source']).name}",
        })
        self.dash = wb.add_worksheet(DASH)
        self.ins = wb.add_worksheet(self.lang["insights"])
        self.calc = wb.add_worksheet(CALC)
        self.data = wb.add_worksheet(DATA)
        self.about = wb.add_worksheet(self.lang["about"])
        self.write_data()
        self.write_filter()
        self.write_kpis()
        self.write_charts()
        self.write_insights()
        self.write_about()
        self.calc.hide()
        self.dash.activate()
        self.sanity_check()
        wb.close()
        self.manifest["checks"] = self.checks
        return self.manifest

    def write_data(self):
        df = self.df
        user_cols = [c for c in df.columns if not c.startswith("_")]
        keep = self.spec.get("data_columns") or user_cols
        helper = [c for c in ("_one", "_year", "_qnum", "_mnum", "_ym", "_ymd", "_yq_label",
                              "_ym_label") if c in df.columns]
        cols = list(dict.fromkeys(list(keep) + [c for c in user_cols if c in self.needed()]))
        cols += helper
        self.letters = {c: xl_col_to_name(i) for i, c in enumerate(cols)}
        ws = self.data
        head = self.f(bold=True, font_color="#FFFFFF", bg_color=self.t["header"])
        date_fmt = self.f(num_format="yyyy-mm-dd")
        for i, c in enumerate(cols):
            ws.write_string(0, i, c, head)
            s = df[c]
            if pd.api.types.is_datetime64_any_dtype(s):
                vals = [v.to_pydatetime() if pd.notna(v) else None for v in s]
                fmt = date_fmt
            else:
                vals = [py(v) if not (isinstance(v, float) and pd.isna(v)) else None
                        for v in s.astype(object).where(s.notna(), None)]
                fmt = None
            for r, v in enumerate(vals, start=1):
                if v is None:
                    continue
                if isinstance(v, str):
                    ws.write_string(r, i, v)
                elif isinstance(v, datetime):
                    ws.write_datetime(r, i, v, fmt)
                else:
                    ws.write_number(r, i, v)
            width = 12 if c.startswith("_") else min(max(len(c) + 2, 10), 28)
            ws.set_column(i, i, width, None, {"hidden": c.startswith("_")})
        ws.freeze_panes(1, 0)
        ws.autofilter(0, 0, self.n, len(cols) - 1)

    def needed(self) -> set[str]:
        cols = set()
        for k in self.spec.get("kpis", []):
            cols.add(k.get("column"))
        for c in self.spec.get("charts", []):
            cols.update({c.get("x"), c.get("y"), c.get("series")})
        if self.spec.get("filter"):
            cols.add(self.spec["filter"]["column"])
        cols.add(self.spec.get("date_column"))
        return {c for c in cols if c and not str(c).startswith("@")}

    def write_filter(self):
        ws, calc = self.dash, self.calc
        ws.hide_gridlines(2)
        ws.set_zoom(90)
        ws.set_landscape()
        ws.set_paper(9)  # A4
        ws.fit_to_pages(1, 0)
        ws.set_margins(left=0.3, right=0.3, top=0.3, bottom=0.3)
        th = self.t
        page = self.f(bg_color=PAGE_BG)
        band = self.f(bg_color=th["header"])
        # neutral page everywhere, a colored header band on rows 1-5
        ws.set_column("A:A", MARGIN_W, page)
        for c in range(1, 15):
            ws.set_column(c, c, GAP_W if c in GAP_COLS else COL_W, page)
        ws.set_column("P:P", MARGIN_W, page)
        ws.set_column("Q:Z", 9, page)
        for r, h in enumerate((40, 20, 8, 26, 14)):
            ws.set_row(r, h, band)
        ws.set_row(5, 12, page)
        ws.write("B1", self.spec["title"],
                 self.f(font_size=20, bold=True, font_color="#FFFFFF", bg_color=th["header"],
                        valign="bottom"))
        ws.write("B2", self.spec.get("subtitle", ""),
                 self.f(font_size=10, font_color=th["header_sub"], bg_color=th["header"],
                        valign="top"))
        calc.write_string(0, 0, "filter criterion", self.f(italic=True, font_color=MUTED))
        calc.set_column("A:A", 24)
        calc.set_column("B:B", 16)
        if not self.fcol:
            calc.write_string(0, 1, "(no filter)")
            return
        f = self.spec["filter"]
        label = f.get("label") or f["column"].replace("_", " ").title()
        ws.write("B4", f"{self.lang['filter']}: {label}",
                 self.f(bold=True, font_color="#FFFFFF", bg_color=self.t["header"],
                        align="right", valign="vcenter"))
        # list of dropdown options lives on Calc (a literal list is capped at 255 chars)
        calc.write_string(1, 0, "filter options", self.f(italic=True, font_color=MUTED))
        opts = [ALL] + self.fvals
        for i, v in enumerate(opts):
            if isinstance(v, str):
                calc.write_string(1, 3 + i, v)
            else:
                calc.write_number(1, 3 + i, v)
        last = xl_col_to_name(3 + len(opts) - 1)
        ctl = self.f(bold=True, font_size=11, font_color=INK, bg_color="#FFFFFF", border=2,
                     border_color=self.t["accent"], align="center", valign="vcenter")
        ws.merge_range("C4:D4", "", ctl)
        ws.data_validation("C4", {"validate": "list", "source": f"={CALC}!$D$2:${last}$2",
                                  "error_message": "Pick a value from the list."})
        ws.write("E4", "  " + self.lang["hint"],
                 self.f(italic=True, font_size=9, font_color=self.t["header_sub"],
                        bg_color=self.t["header"], valign="vcenter"))
        calc.write_formula(0, 1, f'="="&SUBSTITUTE(SUBSTITUTE(SUBSTITUTE({SEL},"~","~~"),'
                                 f'"*","~*"),"?","~?")', None, criterion(self.sel))
        if isinstance(self.sel, str):
            ws.write_string("C4", self.sel, ctl)
        else:
            ws.write_number("C4", self.sel, ctl)
        self.manifest["filter"] = {"cell": "Dashboard!C4", "column": self.fcol,
                                   "initial": self.sel,
                                   "label": label, "values": self.fvals}

    def section(self, row: int, text: str):
        self.dash.set_row(row, 18)
        self.dash.write(row, 1, text, self.f(bold=True, font_size=9, font_color=MUTED,
                                             bg_color=PAGE_BG, valign="bottom"))

    def write_kpis(self):
        ws = self.dash
        kpis = self.spec.get("kpis", [])
        if not kpis:
            self.kpi_rows = KPI_TOP - 1
            return
        self.section(KPI_TOP - 1, self.lang["sec_kpi"])
        side = {"left": 1, "right": 1, "left_color": CARD_BORDER, "right_color": CARD_BORDER}
        base = {"bg_color": CARD_FILL, "valign": "vcenter", "align": "left", "indent": 1}
        for i, k in enumerate(kpis):
            row = KPI_TOP + (i // 3) * 5
            col = CARD_COLS[i % 3]
            for r, h in zip(range(row, row + 5), (24, 22, 22, 20, 14)):
                ws.set_row(r, h, self.f(bg_color=PAGE_BG) if r == row + 4 else None)
            accent = self.t["palette"][i % len(self.t["palette"])]
            reactive = k.get("reactive", True) and bool(self.fcol)
            agg, y = k["agg"], k.get("column")
            num_fmt = k.get("format") or ("#,##0.00" if agg == "avg" else "#,##0")
            lab = self.f(**base, **side, top=5, top_color=accent, bold=True, font_size=9,
                         font_color=INK_2)
            val = self.f(**base, **side, font_size=22, bold=True, font_color=INK,
                         num_format=num_fmt)
            sub = self.f(**base, **side, bottom=1, bottom_color=CARD_BORDER, font_size=8,
                         font_color=MUTED)
            title = ("● " if reactive else "") + k["label"]
            ws.merge_range(row, col, row, col + 3, title, lab)
            cached = self.cache(agg, y, reactive)
            ws.merge_range(row + 1, col, row + 2, col + 3, "", val)
            ws.write_formula(row + 1, col, self.formula(agg, y, [], reactive), val,
                             "" if cached is None else cached)
            cell = f"{DASH}!{xl_rowcol_to_cell(row + 1, col)}"
            entry = {"label": k["label"], "cell": cell, "agg": agg, "y": y,
                     "reactive": reactive, "cached": cached}
            if k.get("compare") == "previous_year":
                formula, cached_delta = self.compare_formula(agg, y, reactive)
                dfmt = self.f(**base, **side, bottom=1, bottom_color=CARD_BORDER, font_size=9,
                              bold=True, font_color=INK_2, num_format=self.lang["delta_fmt"])
                ws.merge_range(row + 3, col, row + 3, col + 3, "", dfmt)
                ws.write_formula(row + 3, col, formula, dfmt,
                                 "" if cached_delta is None else cached_delta)
                # color by sign with conditional formats (number-format colors render
                # differently across Excel, LibreOffice and Sheets)
                for crit, color in ((">", GOOD), ("<", BAD)):
                    ws.conditional_format(row + 3, col, row + 3, col + 3, {
                        "type": "cell", "criteria": crit, "value": 0,
                        "format": self.wb.add_format({"font_color": color})})
                entry["compare_cell"] = f"{DASH}!{xl_rowcol_to_cell(row + 3, col)}"
                entry["compare_cached"] = cached_delta
            else:
                note = k.get("note") or (self.lang["follows"] if reactive
                                         else self.lang["all_data"])
                ws.merge_range(row + 3, col, row + 3, col + 3, note, sub)
            self.manifest["kpis"].append(entry)
        self.kpi_rows = KPI_TOP + ((len(kpis) - 1) // 3 + 1) * 5

    def compare_formula(self, agg: str, y: str | None, reactive: bool):
        """Same-period change vs the previous year: the selected year (or the latest one)
        up to its last month with data, against the same months one year earlier."""
        if "_year" not in self.df.columns:
            raise SpecError('"compare": "previous_year" needs a "date_column"')
        by = (self.spec.get("filter") or {}).get("by")
        if by == "quarter":
            raise SpecError('"compare" can\'t be combined with a quarter filter')
        latest = int(self.df["_year"].max())
        if by == "year" and reactive:
            year = f'IF({SEL}="{ALL}",{latest},{SEL})'
        else:
            year = str(latest)
        cutoff = f'MAXIFS({self.rng("_mnum")},{self.rng("_year")},{year})'
        def part(yr: str) -> list[tuple[str, str]]:
            return [("_year", f'"="&({yr})'), ("_mnum", f'"<="&{cutoff}')]
        def ratio(extra):
            cur = self.agg_expr(agg, y, part(year) + extra)
            prev = self.agg_expr(agg, y, part(f"{year}-1") + extra)
            return f'IFERROR({cur}/{prev}-1,"")'
        if by != "year" and reactive and self.fcol:
            formula = f'=IF({SEL}="{ALL}",{ratio([])},{ratio([(self.fcol, CRIT)])})'
        else:
            formula = "=" + ratio([])
        cached = expected_delta(self.df, agg, y, self.fcol if reactive else None,
                                self.sel if reactive else ALL, by == "year")
        return formula, cached

    # ------------------------------------------------------------ charts
    def keys_for(self, name: str, chart: dict, is_x: bool):
        """Return (criteria column, label column, ordered keys, label for key)."""
        df = self.df
        if name in ("@year", "_year"):
            keys = sorted(df["_year"].dropna().unique().tolist())
            return "_year", [int(k) for k in keys], lambda k: str(k)
        if name == "@quarter":
            keys = sorted(df["_yq_label"].dropna().unique().tolist())
            return "_yq_label", keys, lambda k: k
        if name == "@month":
            keys = sorted(df["_ym"].dropna().unique().tolist())
            return "_ym", [int(k) for k in keys], lambda k: f"{k // 100}-{k % 100:02d}"
        col = col_of(name)
        agg, y = chart.get("agg", "sum"), chart.get("y")
        totals = {k: expected_value(df, agg, y, where={col: k})
                  for k in df[col].dropna().unique().tolist()}
        keys = sorted(totals, key=lambda k: (totals[k] is None, -(totals[k] or 0), str(k)))
        return col, [py(k) for k in keys], lambda k: str(k)

    def write_charts(self):
        charts = self.spec.get("charts", [])
        self.calc_row = 3
        if not charts:
            return
        self.section(self.kpi_rows, self.lang["sec_charts"])
        top = self.kpi_rows + 1
        for i, c in enumerate(charts):
            row = top + (i // 2) * CHART_ROWS
            chart = self.chart(c, i)
            # both charts are anchored at column B; the second sits one gap to the right
            x = 0 if i % 2 == 0 else CHART_W + GAP_PX
            self.dash.insert_chart(row, 1, chart, {"x_offset": x, "y_offset": 2})
        last = top + ((len(charts) - 1) // 2 + 1) * CHART_ROWS
        self.dash.print_area(0, 0, last, 15)

    def chart(self, c: dict, idx: int):
        agg, y = c.get("agg", "sum"), c.get("y")
        typ = c["type"]
        dims = {c.get("x"), c.get("series")}
        f = self.spec.get("filter") or {}
        fdim = "@year" if f.get("by") == "year" else ("@quarter" if f.get("by") == "quarter"
                                                    else f.get("column"))
        reactive = c.get("reactive", typ != "line") and bool(self.fcol)
        if reactive and fdim in dims:
            reactive = False
            self.notes.append(f'chart "{c["title"]}" is split by the filter dimension itself, '
                              "so it stays static (filtering it would collapse it to one bar)")

        series_specs: list[tuple[str, list, callable]] = []
        if typ == "line":
            bucket = c.get("bucket", "month")
            years = sorted(self.df["_year"].dropna().unique().tolist())
            if c.get("split_by_year", True) and bucket in ("month", "quarter") and len(years) >= 2:
                if bucket == "month":
                    xcol, xkeys = "_mnum", list(range(1, 13))
                    xlabel = lambda k: self.lang["months"][k - 1]  # noqa: E731
                else:
                    xcol, xkeys, xlabel = "_qnum", [1, 2, 3, 4], (lambda k: f"Q{k}")
                series_specs = [("_year", [int(v) for v in years], str)]
            else:
                xcol, xkeys, xlabel = {
                    "day": ("_ymd", None, lambda k: f"{k // 10000}-{k // 100 % 100:02d}-{k % 100:02d}"),
                    "month": ("_ym", None, lambda k: f"{k // 100}-{k % 100:02d}"),
                    "quarter": ("_yq_label", None, lambda k: k),
                    "year": ("_year", None, str),
                }[bucket]
                xkeys = sorted(int(k) if xcol != "_yq_label" else k
                               for k in self.df[xcol].dropna().unique().tolist())
        else:
            xcol, xkeys, xlabel = self.keys_for(c["x"], c, True)
            if c.get("series"):
                scol, skeys, slabel = self.keys_for(c["series"], c, False)
                if len(skeys) > MAX_SERIES:
                    raise SpecError(f'chart "{c["title"]}": "{c["series"]}" has {len(skeys)} '
                                    f"values; at most {MAX_SERIES} series fit a legend")
                if not str(c["series"]).startswith("@"):
                    skeys = sorted(skeys, key=str)
                series_specs = [(scol, skeys, slabel)]

        top_n = c.get("top_n", 10)
        other_keys = []
        if typ != "line" and not str(c["x"]).startswith("@") and len(xkeys) > top_n:
            other_keys = xkeys[top_n:]
            xkeys = xkeys[:top_n]
        add_other = bool(other_keys) and agg in ("sum", "count") and c.get("other", True)

        # ---- table on Calc
        calc = self.calc
        r0 = self.calc_row
        calc.write_string(r0, 0, f"[{idx + 1}] {c['title']}", self.f(bold=True))
        calc.write_string(r0, 2, "reactive" if reactive else "static",
                          self.f(italic=True, font_color=MUTED))
        hdr = r0 + 2
        calc.write_string(hdr, 0, "label", self.f(bold=True))
        calc.write_string(hdr, 1, "criterion", self.f(bold=True))
        if series_specs:
            scol, skeys, slabel = series_specs[0]
            cols = [(slabel(k), {scol: k}, criterion(k)) for k in skeys]
            for j, (name, _, crit) in enumerate(cols):
                calc.write_string(r0 + 1, 2 + j, crit)
        else:
            cols = [(c.get("series_name") or c["title"], {}, None)]
        for j, (name, _, _) in enumerate(cols):
            calc.write_string(hdr, 2 + j, name, self.f(bold=True))

        num_fmt = c.get("format") or ("#,##0.00" if agg == "avg" else "#,##0")
        vfmt = self.f(num_format=num_fmt)
        rows = []
        all_rows = [(xlabel(k), {xcol: k}, criterion(k)) for k in xkeys]
        for i, (label, where, crit) in enumerate(all_rows):
            r = hdr + 1 + i
            calc.write_string(r, 0, label)
            calc.write_string(r, 1, crit)
            for j, (_, swhere, scrit) in enumerate(cols):
                conds = [(xcol, f"{CALC}!$B${r + 1}")]
                if scrit is not None:
                    conds.append((series_specs[0][0], f"{CALC}!${xl_col_to_name(2 + j)}${r0 + 2}"))
                cached = self.cache(agg, y, reactive, where={**where, **swhere})
                calc.write_formula(r, 2 + j, self.formula(agg, y, conds, reactive), vfmt,
                                   "" if cached is None else cached)
                rows.append({"cell": f"{CALC}!{xl_rowcol_to_cell(r, 2 + j)}", "label": label,
                             "series": cols[j][0], "where": {**where, **swhere},
                             "cached": cached})
        n_rows = len(all_rows)
        if add_other:
            r = hdr + 1 + n_rows
            calc.write_string(r, 0, self.lang["other"])
            for j, (_, swhere, scrit) in enumerate(cols):
                conds = []
                if scrit is not None:
                    conds.append((series_specs[0][0], f"{CALC}!${xl_col_to_name(2 + j)}${r0 + 2}"))
                total = self.formula(agg, y, conds, reactive)[1:]
                first = xl_rowcol_to_cell(hdr + 1, 2 + j)
                last = xl_rowcol_to_cell(hdr + n_rows, 2 + j)
                cached = self.cache(agg, y, reactive, where=swhere, exclude={xcol: xkeys})
                calc.write_formula(r, 2 + j, f"=({total})-SUM({first}:{last})", vfmt, cached)
                rows.append({"cell": f"{CALC}!{xl_rowcol_to_cell(r, 2 + j)}",
                             "label": self.lang["other"], "series": cols[j][0],
                             "where": swhere, "exclude": {xcol: [py(k) for k in xkeys]},
                             "cached": cached})
            n_rows += 1
            share = (cached or 0) / (self.cache(agg, y, reactive) or 1)
            if share > 0.2 and len(cols) == 1:
                self.notes.append(f'chart "{c["title"]}": "{self.lang["other"]}" is '
                                  f"{share:.0%} of the total; consider a larger top_n")
        # ---- live sorting: when the filter changes, bars re-order largest first
        n_sorted = len(all_rows)
        dyn = (reactive and len(cols) == 1 and agg in ("sum", "count")
               and typ in ("bar", "column") and not str(c["x"]).startswith("@")
               and c.get("sort", True) and n_sorted > 1)
        label_col, value_col = 0, 2
        sorted_info = None
        if dyn:
            a, b = hdr + 1, hdr + n_sorted
            vr = f"$C${a + 1}:$C${b + 1}"
            calc.write_string(hdr, 3, "rank", self.f(bold=True))
            calc.write_string(hdr, 5, "sorted label", self.f(bold=True))
            calc.write_string(hdr, 6, c.get("series_name") or c["title"], self.f(bold=True))
            vals = [row["cached"] or 0 for row in rows[:n_sorted]]
            order = sorted(range(n_sorted), key=lambda i: (-vals[i], i))
            for i in range(n_sorted):
                r = a + i
                rank = sorted(range(n_sorted), key=lambda q: (-vals[q], q)).index(i) + 1
                calc.write_formula(r, 3, f"=SUMPRODUCT(--({vr}>C{r + 1}))"
                                         f"+SUMPRODUCT(--($C${a + 1}:C{r + 1}=C{r + 1}))",
                                   None, rank)
            for k in range(n_sorted):
                r = a + k
                src = order[k]
                match = f"MATCH({k + 1},$D${a + 1}:$D${b + 1},0)"
                calc.write_formula(r, 5, f"=INDEX($A${a + 1}:$A${b + 1},{match})", None,
                                   all_rows[src][0])
                calc.write_formula(r, 6, f"=INDEX({vr},{match})", vfmt, vals[src])
            if add_other:
                r = b + 1
                calc.write_string(r, 5, self.lang["other"])
                calc.write_formula(r, 6, f"=C{r + 1}", vfmt, rows[-1]["cached"])
            label_col, value_col = 5, 6
            sorted_info = {
                "label_cells": [f"{CALC}!{xl_rowcol_to_cell(a + k, 5)}" for k in range(n_sorted)],
                "value_cells": [f"{CALC}!{xl_rowcol_to_cell(a + k, 6)}" for k in range(n_sorted)]}
        self.calc_row = hdr + n_rows + 3

        self.manifest["tables"].append({"title": c["title"], "type": typ, "agg": agg, "y": y,
                                        "reactive": reactive, "rows": rows,
                                        "sorted": sorted_info})
        uses_dates = typ == "line" or any(str(c.get(k, "")).startswith("@")
                                          for k in ("x", "series"))
        if agg in ("sum", "count") and (not other_keys or add_other):
            total_cached = sum((row["cached"] or 0) for row in rows)
            expected_total = self.cache(agg, y, reactive)
            self.checks.append({"what": f'chart "{c["title"]}" table total vs data total',
                                "got": total_cached, "expected": expected_total,
                                "skip": uses_dates and "_dt" in self.df.columns
                                and bool(self.df["_dt"].isna().any())})

        # ---- chart object
        kind = {"line": "line", "bar": "bar", "column": "column", "stacked_column": "column",
                "grouped_column": "column"}[typ]
        opts = {"type": kind}
        if typ == "stacked_column":
            opts["subtype"] = "stacked"
        ch = self.wb.add_chart(opts)
        cat_ref = [CALC, hdr + 1, label_col, hdr + n_rows, label_col]
        multi = len(cols) > 1
        is_years = bool(series_specs) and series_specs[0][0] == "_year"
        colors = ramp(len(cols), self.t) if is_years else self.t["palette"]
        for j in range(len(cols)):
            color = colors[j % len(colors)]
            s = {"name": [CALC, hdr, 2 + j], "categories": cat_ref,
                 "values": [CALC, hdr + 1, value_col + j, hdr + n_rows, value_col + j]}
            if kind == "line":
                newest = j == len(cols) - 1
                s["line"] = {"color": color, "width": 3 if newest or not multi else 1.75}
                s["marker"] = {"type": "none"}
            else:
                s["fill"] = {"color": color}
                s["border"] = {"none": True}
                s["gap"] = 45 if kind == "bar" else 70
                if typ == "stacked_column":
                    s["border"] = {"color": "#FFFFFF", "width": 0.75}
            if not multi and kind != "line":
                s["data_labels"] = {"value": True, "num_format": num_fmt,
                                    "font": {"name": FONT, "size": 9, "color": INK_2}}
            ch.add_series(s)
        mark = "● " if reactive else ""
        ch.set_title({"name": mark + c["title"], "overlay": False,
                      "name_font": {"name": FONT, "size": 12, "bold": True, "color": INK}})
        ch.set_chartarea({"border": {"color": CARD_BORDER, "width": 0.75},
                          "fill": {"color": "#FFFFFF"}})
        ch.set_plotarea({"border": {"none": True}, "fill": {"none": True}})
        ch.set_legend({"position": "top", "font": {"name": FONT, "size": 9, "color": INK_2}}
                      if multi else {"none": True})
        tick_font = {"name": FONT, "size": 9, "color": MUTED}
        value_axis = {"num_font": tick_font, "num_format": num_fmt,
                      "line": {"none": True}, "min": 0, "major_tick_mark": "none",
                      "major_gridlines": {"visible": True,
                                          "line": {"color": GRID, "width": 0.75,
                                                   "dash_type": "dash"}}}
        if not multi and kind != "line":
            value_axis = {"visible": False, "min": 0, "major_gridlines": {"visible": False}}
        cat_axis = {"num_font": dict(tick_font, color=INK_2), "line": {"color": AXIS},
                    "major_tick_mark": "none"}
        if kind == "bar":
            cat_axis["reverse"] = True  # largest at the top
            ch.set_x_axis(value_axis)
            ch.set_y_axis(cat_axis)
        else:
            ch.set_x_axis(cat_axis)
            ch.set_y_axis(value_axis)
        ch.set_size({"width": CHART_W, "height": CHART_H})
        return ch

    # ------------------------------------------------------------ text sheets
    def write_insights(self):
        ws = self.ins
        ws.hide_gridlines(2)
        ws.set_column("A:A", 5)
        ws.set_column("B:B", 110)
        self.text_header(ws, self.lang["insights"], self.lang["computed_on_all"], 2)
        lines = self.insight_lines()
        num = self.f(bold=True, font_color=self.t["accent"], align="right", valign="top")
        for i, line in enumerate(lines):
            ws.set_row(3 + i, 22)
            ws.write(3 + i, 0, f"{i + 1}", num)
            ws.write_string(3 + i, 1, line, self.f(text_wrap=True, valign="top", font_color=INK))
        self.manifest["insights"] = lines

    def text_header(self, ws, title: str, sub: str, ncols: int):
        band = self.f(bg_color=self.t["header"])
        ws.set_row(0, 34, band)
        ws.set_row(1, 18, band)
        ws.write(0, 1 if ncols == 2 and ws is self.ins else 0, title,
                 self.f(font_size=16, bold=True, font_color="#FFFFFF",
                        bg_color=self.t["header"], valign="bottom"))
        if sub:
            ws.write(1, 1, sub, self.f(italic=True, font_size=9,
                                       font_color=self.t["header_sub"],
                                       bg_color=self.t["header"], valign="top"))

    def insight_lines(self) -> list[str]:
        out = list(self.spec.get("insights_extra", []))
        df = self.df
        id_ = self.spec.get("lang") == "id"
        for c in self.spec.get("charts", []):
            agg, y = c.get("agg", "sum"), c.get("y")
            if c["type"] in ("bar", "column") and agg in ("sum", "count") \
                    and not str(c["x"]).startswith("@"):
                col = col_of(c["x"])
                g = df.groupby(col)[y if agg == "sum" else "_one"].sum().sort_values(
                    ascending=False)
                total = g.sum()
                if total and len(g) >= 2:
                    share = g.iloc[0] / total
                    what = y if agg == "sum" else ("baris" if id_ else "rows")
                    out.append(
                        (f'{c["x"]} terbesar untuk {what}: {g.index[0]} '
                         f"({share:.0%} dari total, {len(g)} nilai berbeda).") if id_ else
                        (f'Largest {c["x"]} by {what}: {g.index[0]} '
                         f"({share:.0%} of the total across {len(g)} values)."))
        sum_kpi = next((k for k in self.spec.get("kpis", []) if k["agg"] == "sum"), None)
        if sum_kpi and "_year" in df.columns:
            by_year = df.groupby("_year")[sum_kpi["column"]].sum()
            months = df.groupby("_year")["_mnum"].nunique()
            if len(by_year) >= 2:
                y1, y0 = int(by_year.index[-1]), int(by_year.index[-2])
                if by_year[y0]:
                    ch = by_year[y1] / by_year[y0] - 1
                    partial = months.get(y1, 12) < 12
                    out.append(
                        (f'{sum_kpi["label"]} {y1} vs {y0}: {ch:+.1%}'
                         + (" (tahun terakhir belum penuh 12 bulan)." if partial else "."))
                        if id_ else
                        (f'{sum_kpi["label"]} {y1} vs {y0}: {ch:+.1%}'
                         + (" (the latest year has fewer than 12 months of data)."
                            if partial else ".")))
        return out

    def write_about(self):
        ws = self.about
        ws.hide_gridlines(2)
        ws.set_column("A:A", 22)
        ws.set_column("B:B", 100)
        bold = self.f(bold=True, valign="top")
        wrap = self.f(text_wrap=True, valign="top")
        rows = [
            ("Source", Path(self.spec["source"]).name),
            ("Rows", f"{self.n:,}"),
            ("Built", datetime.now().strftime("%Y-%m-%d %H:%M")),
            ("Filter", (f"{self.manifest['filter']['label']} — dropdown on Dashboard!C4 drives "
                        "SUMIFS/AVERAGEIFS formulas on the hidden Calc sheet; no macros.")
             if self.manifest["filter"] else "No filter."),
            ("Notes", " ".join(self.notes) or "None."),
        ]
        if self.spec.get("about"):
            rows.insert(2, ("About the data", self.spec["about"]))
        self.text_header(ws, self.lang["about"], "", 2)
        for i, (k, v) in enumerate(rows):
            ws.write_string(3 + i, 0, k, bold)
            ws.write_string(3 + i, 1, str(v), wrap)

    # ------------------------------------------------------------ checks
    def sanity_check(self):
        for k in self.manifest["kpis"]:
            if k["agg"] in ("sum", "count"):
                self.checks.append({"what": f"KPI {k['agg']}({k['y'] or 'rows'}) vs data",
                                    "got": k["cached"],
                                    "expected": self.cache(k["agg"], k["y"], k["reactive"])})
        failed = []
        for chk in self.checks:
            if chk.get("skip"):
                chk["ok"] = True
                continue
            exp, got = chk["expected"] or 0, chk["got"] or 0
            drift = abs(got - exp) / (abs(exp) or 1)
            chk["drift"] = drift
            chk["ok"] = drift < 0.001
            if not chk["ok"]:
                failed.append(chk)
        if failed:
            raise AssertionError("sanity check failed: " + json.dumps(failed, default=str))


def build(spec_path: Path, out: Path | None = None) -> dict:
    spec = load_spec(spec_path)
    src = resolve(spec, spec["source"])
    df = read_any(src, spec.get("sheet"))
    if df.empty:
        raise SpecError(f"{src} has no rows")
    df, notes = prepare(df, spec)
    out = out or resolve(spec, spec["output"])
    out.parent.mkdir(parents=True, exist_ok=True)
    manifest = Builder(spec, df, notes, out).build()
    manifest["output"] = str(out.resolve())
    manifest["source"] = str(src.resolve())
    manifest["rows"] = len(df)
    man_path = out.with_suffix(".manifest.json")
    man_path.write_text(json.dumps(manifest, indent=2, default=str), encoding="utf-8")
    return manifest


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__.split("\n\n")[0])
    parser.add_argument("spec")
    parser.add_argument("--out", help="output .xlsx (default: the spec's output)")
    args = parser.parse_args()
    try:
        m = build(Path(args.spec), Path(args.out) if args.out else None)
    except SpecError as e:
        print(f"Spec problem: {e}", file=sys.stderr)
        sys.exit(2)
    except AssertionError as e:
        print(str(e), file=sys.stderr)
        sys.exit(3)
    summary = {
        "output": m["output"], "rows": m["rows"],
        "filter": (m["filter"] or {}).get("label"),
        "filter_values": len((m["filter"] or {}).get("values", [])),
        "kpis": len(m["kpis"]), "charts": len(m["tables"]),
        "sanity_check": "PASS" if all(c["ok"] for c in m["checks"]) else "FAIL",
        "notes": m["notes"],
    }
    print(json.dumps(summary, indent=2))


if __name__ == "__main__":
    main()
