---
name: hgi-excel-web-ui
description: Design and polish the online web UI for HGI Excel material report processing. Use when building or improving an upload website, dashboard, visualization page, Excel report preview, UX flow, or frontend for HGI 素材看板 automation.
---

# HGI Excel Web UI

## Purpose

Use this with `hgi-material-excel-report` when building an online website for HGI material Excel processing.

This skill covers only UI, UX, visualization, and frontend product quality. The Excel business logic remains in `hgi-material-excel-report`.

## Product Shape

Build a simple internal SaaS-style tool:

1. Upload Excel.
2. Choose material date range.
3. Run processing.
4. Preview summary and highlights.
5. Download processed `.xlsx`.

The interface should feel like a practical internal analytics tool: clean, fast, information-dense, and not decorative.

## Core Pages

### Upload Page

Required sections:

- Drag-and-drop upload card for `.xlsx`.
- Date range selector for material production date.
- Clear primary action: `开始处理`.
- Short rule summary:
  - 各渠道花费 Top10
  - 全渠道花费 Top10
  - 日期区间制作素材
  - D3_ROAS >= 8% 高亮
  - 简单分析

UX requirements:

- Show accepted file type and max size.
- Show selected file name and size.
- Disable submit until file and date range are valid.
- Show friendly errors for unsupported format, missing columns, or invalid date range.

### Processing State

Use a compact progress area:

- `读取 Excel`
- `生成 Top 素材`
- `筛选日期区间素材`
- `格式化与高亮`
- `生成简单分析`
- `输出文件`

Do not fake precise percentages unless the backend provides them.

### Results Page

Required sections:

- KPI cards:
  - 原始素材数
  - 渠道数
  - 各渠道 Top10 行数
  - 全渠道 Top10 行数
  - 日期区间素材数
  - D3_ROAS >= 8% 数量
- Download button for processed Excel.
- Summary panels for:
  - 总体结论
  - 渠道洞察
  - 需重点关注
- Small preview tables for generated sheets.

## Visual Design Rules

Use a modern SaaS dashboard style:

- Neutral background.
- One accent color for primary actions and key highlights.
- Dark, readable text.
- Clear section hierarchy.
- Avoid gradients, heavy shadows, decorative animation, and noisy colors.
- Prefer cards only where they group meaningful content.
- Use whitespace to separate workflow stages.
- Keep data tables compact and scannable.

## Layout Guidance

Recommended desktop layout:

- Top bar: product name + short subtitle.
- Main content width: 1100-1280px.
- Upload flow: centered card plus right-side rule summary.
- Results flow:
  - KPI card row at top.
  - Analysis text in left/main column.
  - Download and processing metadata in right column.
  - Tables below.

Mobile layout:

- Single column.
- KPI cards wrap to two columns or one column.
- Tables may horizontally scroll.

## Visualization Guidance

Use charts only when they clarify the analysis.

Recommended charts:

- Bar chart: spend by `media_source`.
- Bar chart: D3_ROAS >= 8% count by `media_source`.
- Scatter plot: spend vs D3_ROAS for material quality scan.
- Horizontal bar: top 10 materials by spend.

Avoid:

- Pie charts for many channels.
- 3D charts.
- Decorative charts with no decision value.

Every chart must include:

- Clear title.
- Axis labels with units.
- Tooltip showing exact values.
- Date range/source caption.

## Table Rules

Tables should support:

- Sticky header.
- Search by `ad`.
- Filter by `media_source`.
- Sort by `花费($)`, `ROAS`, `D3_ROAS`.
- Highlight `D3_ROAS >= 8%` in the `ad` cell or row marker.

Column display priority:

1. `media_source` / `渠道`
2. `ad`
3. `花费($)`
4. `收入($)`
5. `安装`
6. `ROAS`
7. `D3_ROAS`
8. `D7_ROAS`
9. `CPI`

Hide lower-priority columns behind an expand/details view when space is limited.

## Analysis Copy Style

Write analysis in Chinese, concise and business-oriented.

Use these headings:

- `结论`
- `洞察`
- `需重点关注`

Do not over-explain formulas. Focus on:

- Which channels perform best.
- Which channels spend high but underperform.
- Which new materials deserve follow-up.
- Whether D3_ROAS high performers are concentrated or scattered.

## UX Checklist

Before shipping, verify:

- A non-technical user can process a file in under 3 clicks after selecting it.
- Errors say what is wrong and how to fix it.
- Download remains available after processing completes.
- The page shows which date range was used.
- Generated sheet names are visible in the UI.
- No uploaded data is displayed beyond the current session unless persistence is explicitly required.
- The UI still works when there are no date-range rows or fewer than 10 materials.

## Technical Fit

Recommended stack for local or hosted implementation:

- Frontend: React + Vite + Tailwind CSS.
- Charts: Recharts.
- Backend: FastAPI + openpyxl.
- API:
  - `POST /api/process` accepts `.xlsx` and date range.
  - Response returns summary JSON and a download token or file URL.
  - `GET /api/download/{id}` downloads processed `.xlsx`.

Keep AI analysis optional:

- Default: deterministic rule-based analysis from computed metrics.
- Optional: model-generated analysis from aggregated metrics only, not the entire raw workbook.

## References

Design inspiration to consider, not copy verbatim:

- `ui-craft`: dashboard hierarchy and shippable UI standards.
- `ui-design-brain`: component layout and SaaS interface patterns.
- `ux-audit`: usability checks for forms, tables, and dashboards.
- `visualization-expert`: chart selection and visualization principles.
