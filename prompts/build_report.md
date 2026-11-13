---
name: build_report
description: Build a summary sheet with totals, a chart and clean formatting from the data in a workbook
arguments: path, request
---
Using the excel MCP tools, build a report in the workbook at {path}:

<request>
{request}
</request>

1. `describe_workbook` and `profile_sheet` to understand the data.
2. Create a sheet for the report (`create_sheet`). Prefer live formulas (SUMIFS, COUNTIFS, AVERAGEIFS, XLOOKUP) that point at the data, so the report updates when the data changes; use `query_sheet output_sheet=...` for one-off snapshots.
3. Check the results with `read_range` (formula results are calculated there).
4. Format: header row bold with a fill, number formats (thousands, percent, inr/usd), autofit, freeze panes.
5. Add charts last (`create_chart`), anchored beside the summary.
6. Summarise what you built, where, and the backup id of the first change.
