---
name: hgi-material-excel-report
description: Process HGI material dashboard Excel files. Use when the user provides an HGI 素材看板 / 素材看板 .xlsx file and asks to generate media_source top materials, date-range new-material sheets, formatted tables, D3_ROAS highlighting, or simple channel analysis.
---

# HGI Material Excel Report

## When To Use

Use this for HGI material dashboard Excel files such as `HGI-素材看板_素材看板_*.xlsx` that contain fields like `media_source`, `ad`, `花费($)`, `收入($)`, `安装`, `ROAS`, `D3_ROAS`, `d3_revenue`.

## Standard Workflow

1. Read the workbook and find the main data sheet.
2. Exclude rows where `ad` is empty or `小计`.
3. Generate a processed workbook next to the source file using suffix `_处理结果.xlsx`.
4. Create `各渠道花费Top10素材`:
   - Group by `media_source`.
   - Sort each group by `花费($)` descending.
   - Keep top 10 per channel.
5. Create `全渠道花费Top10素材`:
   - Sort all non-subtotal material rows by `花费($)` descending.
   - Keep the overall top 10 across all channels.
6. Create a date-range material sheet:
   - Extract the first `YYYYMMDD` from `ad` as the material production date.
   - Use the date range requested by the user.
   - If the user does not specify a date range, ask for it.
   - Sheet name should be concise, e.g. `7.1-7.17制作素材`.
7. Format and beautify all data sheets:
   - Dark header, bold white text.
   - Freeze first row and enable autofilter.
   - Add borders and alternating row fill.
   - Widen `ad` and wrap text.
   - Format money/revenue/CPI/ARPU columns as `#,##0.00`.
   - Format installs/ranks as `#,##0`.
   - Format ROAS, rates, retention, and conversion columns as `0.00%`.
   - Format multiplier columns as `0.00`.
8. Highlight material names:
   - In every generated data sheet, if `D3_ROAS >= 0.08`, highlight only the `ad` cell.
9. Create `简单分析`:
   - Summarize overall and each `media_source` for every generated data sheet.
   - Include: material count, spend, revenue, ROAS, installs, CPI, D3_ROAS, count and share of `D3_ROAS >= 8%`.
   - Add brief conclusions/insights/focus points in the chat response.
10. Add `处理说明` with the source file, rules, row counts, and channel counts.
11. Verify:
   - Top sheet has at most 10 rows per channel.
   - Overall top sheet has exactly 10 rows when the source has at least 10 valid rows.
   - Date sheet dates all fall within the requested range.
   - Numeric formats are applied.
   - Highlight counts match `D3_ROAS >= 0.08`.
   - `简单分析` exists and is readable.

## Script

Use the helper script when possible:

```bash
python3 ~/.cursor/skills/hgi-material-excel-report/scripts/process_hgi_material_excel.py \
  /path/to/source.xlsx \
  --start-date 2026-07-01 \
  --end-date 2026-07-17
```

Optional arguments:

- `--top-n 10`
- `--output /path/to/output.xlsx`
- `--date-sheet-name "7.1-7.17制作素材"`

## Chat Summary Template

After processing, respond briefly:

- Output file path.
- Sheets created and row counts.
- Verification status.
- Key overall/channel insights from `简单分析`, especially top-performing channels and channels needing attention.
