# Chart & KPI selection catalog

`scripts/suggest_spec.py` applies these rules to `profile.json` to draft the spec; use
them again when you review and adjust that draft in Step 3. This catalog governs WHAT to show; `interactive-filter.md` governs
HOW it becomes interactive.

## KPI cards (cap: 4–6)

- One numeric measure column → one KPI card candidate. Rank by: explicit presence in an
  existing `kpis.json` first (already-decided headline numbers), then by name relevance
  (`revenue/amount/total/sales` > `units/count/quantity` > others), then by lowest
  missingness.
- Aggregation by name heuristic:
  - `revenue|amount|total|sales|units|quantity|count` → **sum**
  - `price|rate|score|avg|average|ratio|share|pct|percent` → **avg** (or the value already
    computed, if it's a precomputed ratio like `promo_rev_share`)
- If more than 6 measure columns qualify, keep the top 4–6 by the ranking above; mention
  the rest were available but not surfaced, in the preview and report.
- A KPI with no sensible aggregation (e.g. an ID-like or free-text column) is never
  surfaced as a card.

## Charts (cap: 6)

| Profile shape | Chart | Notes |
|---|---|---|
| date/time column + numeric measure | Line (trend) | Bucket by span: ≤90 days → daily, ≤2 years → monthly, longer → yearly. If the series spans multiple years, split into one series per year with an ordinal color ramp (light → dark, oldest → newest) — this chart is the **static overview** by default (see interactive-filter.md), so a viewer always has whole-period context regardless of the active filter. |
| categorical column (2–15 distinct) + numeric measure | Bar (labels long or >8 categories) or column (short labels, ≤8) | Sort descending by value; direct data labels instead of a busy value axis. |
| categorical column (>15 distinct) + numeric measure | Bar, top-N (default 10) + "Other" | If "Other" exceeds 20% of the total, say so in the report — it means the long tail is material and the cutoff should be reconsidered. |
| two categorical dimensions (e.g. channel × year) + numeric measure | Stacked or grouped column | Stacked when parts naturally sum to a whole; grouped when comparing independent magnitudes. |
| ranked entities (top SKUs, top customers, ...) | Horizontal bar, top 10 | A long tail goes into one "Other" bar. |
| numeric measure alone, no groupable dimension | KPI card only | Not every measure needs a chart. |

If more candidates qualify than the cap allows, keep the ones with the clearest business
read (revenue/growth/share over minor operational metrics) and name the rest as available
but not shown, in both the preview and the report — never drop them silently.

## Never automatic

- Pie or donut charts (poor for comparing more than 2–3 slices; a bar reads better).
- 3D chart variants of anything.
- Dual-axis charts without both axes explicitly labeled with units.
- A value axis that doesn't start at zero, unless explicitly labeled as such with a stated
  reason (e.g. a rate chart where zero would waste all the visual range) — the default is
  always a zero baseline.
- More than 6 charts on the main Dashboard sheet — extras go to secondary/detail sheets
  instead of being dropped.
