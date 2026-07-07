# Publishing to Google Sheets

Only runs when `--sheets` is passed or the user's request mentions Google Sheets. Uses the
already-authenticated Google Drive MCP connector — no separate Sheets API auth exists in
this environment, which is exactly why the filter mechanism (`interactive-filter.md`) is
plain dropdown+formulas rather than a native Sheets Slicer: there's no API access to add a
Slicer after upload, and Slicers embedded in an xlsx don't reliably survive conversion
anyway.

## How

1. Read the generated `.xlsx` file as bytes; base64-encode.
2. Call `mcp__claude_ai_Google_Drive__create_file`:
   - `title`: a human-readable dashboard name (not the raw filename).
   - `contentMimeType`: `application/vnd.openxmlformats-officedocument.spreadsheetml.sheet`
   - `base64Content`: the encoded bytes.
   - Leave `disableConversionToGoogleType` unset — default `false` means Drive **converts**
     the upload into a native `application/vnd.google-apps.spreadsheet`, not just hosts the
     raw xlsx file.
3. The tool result contains the created file's id. Construct the edit URL as
   `https://docs.google.com/spreadsheets/d/<fileId>/edit`.

## What survives conversion (and what to tell the user)

- **Survives reliably**: data, formulas (including `SUMIFS`/`AVERAGEIFS`/`IF`), data
  validation dropdowns, cell formatting/colors, tables, autofilter. This is why the filter
  mechanism keeps working after publishing.
- **May degrade**: advanced Excel chart styling (custom chart-area fills, some font/legend
  positioning nuances), hidden-sheet visibility state (verify `Calc` is still hidden after
  conversion — re-hide manually in Sheets if not), exact column widths.
- Always state this trade-off in `dashboard_report.md` — don't let the user discover chart
  fidelity loss on their own.

## Failure handling

If the upload fails (auth expired, network, quota), the local `.xlsx` from Step 6 is still
a complete, valid deliverable — report the Sheets failure honestly and give the user the
local file path; don't treat it as a run failure.
