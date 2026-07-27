#!/usr/bin/env python3
"""Process HGI material dashboard Excel reports."""

from __future__ import annotations

import argparse
import re
from collections import Counter, defaultdict
from datetime import date, datetime
from pathlib import Path
from typing import Any

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter


REQUIRED_COLUMNS = ["media_source", "ad", "花费($)", "收入($)", "安装", "D3_ROAS"]
DATE_RE = re.compile(r"(20\d{6})")


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("source", type=Path, help="Source .xlsx file")
    parser.add_argument("--start-date", required=True, type=parse_date, help="Material start date, YYYY-MM-DD")
    parser.add_argument("--end-date", required=True, type=parse_date, help="Material end date, YYYY-MM-DD")
    parser.add_argument("--top-n", type=int, default=10, help="Top N by spend per channel")
    parser.add_argument("--output", type=Path, help="Output .xlsx path")
    parser.add_argument("--date-sheet-name", help="Date range sheet name, e.g. 7.1-7.17制作素材")
    return parser.parse_args()


def parse_date(value: str) -> date:
    return datetime.strptime(value, "%Y-%m-%d").date()


def to_float(value: Any) -> float | None:
    if value is None or value == "" or value == "-":
        return None
    try:
        return float(value)
    except (TypeError, ValueError):
        return None


def extract_material_date(ad: Any) -> date | None:
    match = DATE_RE.search(str(ad or ""))
    if not match:
        return None
    try:
        return datetime.strptime(match.group(1), "%Y%m%d").date()
    except ValueError:
        return None


def read_rows(source: Path) -> tuple[list[str], list[list[Any]]]:
    wb = load_workbook(source, read_only=True, data_only=True)
    ws = wb[wb.sheetnames[0]]
    rows = ws.iter_rows(values_only=True)
    headers = list(next(rows))
    index = {header: i for i, header in enumerate(headers)}
    missing = [column for column in REQUIRED_COLUMNS if column not in index]
    if missing:
        raise SystemExit(f"Missing required columns: {missing}")

    data: list[list[Any]] = []
    ad_index = index["ad"]
    channel_index = index["media_source"]
    for values in rows:
        row = list(values)
        ad = row[ad_index]
        if ad is None or str(ad).strip() in {"", "小计"}:
            continue
        if row[channel_index] is None or str(row[channel_index]).strip() == "":
            row[channel_index] = "未标渠道"
        data.append(row)
    return headers, data


def build_sheets(
    headers: list[str],
    data: list[list[Any]],
    start_date: date,
    end_date: date,
    top_n: int,
) -> tuple[list[list[Any]], list[list[Any]], list[list[Any]], Counter[str], dict[str, int]]:
    index = {header: i for i, header in enumerate(headers)}
    channel_index = index["media_source"]
    ad_index = index["ad"]
    spend_index = index["花费($)"]

    by_channel: dict[str, list[list[Any]]] = defaultdict(list)
    for row in data:
        by_channel[row[channel_index]].append(row)

    top_rows: list[list[Any]] = []
    for channel in sorted(by_channel):
        ranked = sorted(
            by_channel[channel],
            key=lambda row: to_float(row[spend_index]) if to_float(row[spend_index]) is not None else float("-inf"),
            reverse=True,
        )
        for rank, row in enumerate(ranked[:top_n], start=1):
            top_rows.append([channel, rank] + row)

    all_top_rows = []
    all_ranked = sorted(
        data,
        key=lambda row: to_float(row[spend_index]) if to_float(row[spend_index]) is not None else float("-inf"),
        reverse=True,
    )
    for rank, row in enumerate(all_ranked[:top_n], start=1):
        all_top_rows.append([rank] + row)

    date_rows: list[list[Any]] = []
    for channel in sorted(by_channel):
        channel_rows: list[tuple[date, list[Any]]] = []
        for row in by_channel[channel]:
            material_date = extract_material_date(row[ad_index])
            if material_date and start_date <= material_date <= end_date:
                channel_rows.append((material_date, row))
        channel_rows.sort(key=lambda item: (item[0], to_float(item[1][spend_index]) or 0), reverse=True)
        for seq, (material_date, row) in enumerate(channel_rows, start=1):
            date_rows.append([channel, seq, material_date.isoformat()] + row)

    channel_counts = {channel: len(rows) for channel, rows in by_channel.items()}
    return top_rows, all_top_rows, date_rows, Counter(row[0] for row in date_rows), channel_counts


def write_data_sheet(ws, headers: list[str], rows: list[list[Any]]) -> None:
    ws.append(headers)
    for row in rows:
        ws.append(row)


def apply_table_style(wb: Workbook) -> None:
    currency_cols = {
        "花费($)",
        "收入($)",
        "CPI",
        "ARPU",
        "ARPPU",
        "D0_ARPU",
        "D7_ARPU",
        "D0_ARPPU",
        "D7_ARPPU",
        "d0_revenue",
        "d3_revenue",
        "d7_revenue",
        "d14_revenue",
        "d30_revenue",
    }
    integer_cols = {"安装", "渠道排名", "渠道内序号", "排名"}
    percent_cols = {
        "注册转换率",
        "ROAS",
        "付费率",
        "D0_ROAS",
        "D3_ROAS",
        "D7_ROAS",
        "D14_ROAS",
        "D30_ROAS",
        "D45_ROAS",
        "D60_ROAS",
        "D90_ROAS",
        "D180_ROAS",
        "D0_付费率",
        "D7_付费率",
        "次留",
        "三留",
        "七留",
        "十四留",
    }
    number_cols = {"0-3倍率", "3-7倍率", "7-14倍率", "14-30倍率"}
    text_cols = {"渠道", "media_source", "ad", "制作日期"}

    header_fill = PatternFill("solid", fgColor="1F4E78")
    header_font = Font(bold=True, color="FFFFFF")
    subtle_fill = PatternFill("solid", fgColor="EAF3F8")
    thin_gray = Side(style="thin", color="D9E2F3")
    border = Border(left=thin_gray, right=thin_gray, top=thin_gray, bottom=thin_gray)

    for ws in wb.worksheets:
        if ws.max_row == 0 or ws.max_column == 0:
            continue
        for cell in ws[1]:
            cell.font = header_font
            cell.fill = header_fill
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            cell.border = border
        ws.row_dimensions[1].height = 24
        if ws.max_row >= 2:
            ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions

        headers = [ws.cell(1, c).value for c in range(1, ws.max_column + 1)]
        for col_idx, header in enumerate(headers, start=1):
            if header in currency_cols:
                number_format = "#,##0.00"
                align = Alignment(horizontal="right", vertical="center")
            elif header in integer_cols:
                number_format = "#,##0"
                align = Alignment(horizontal="right", vertical="center")
            elif header in percent_cols:
                number_format = "0.00%"
                align = Alignment(horizontal="right", vertical="center")
            elif header in number_cols:
                number_format = "0.00"
                align = Alignment(horizontal="right", vertical="center")
            elif header in text_cols:
                number_format = "yyyy-mm-dd" if header == "制作日期" else "@"
                align = Alignment(horizontal="left", vertical="center", wrap_text=header == "ad")
            else:
                number_format = "General"
                align = Alignment(horizontal="left", vertical="center")

            for row_idx in range(2, ws.max_row + 1):
                cell = ws.cell(row_idx, col_idx)
                cell.number_format = number_format
                cell.alignment = align
                cell.border = border
                if row_idx % 2 == 0:
                    cell.fill = subtle_fill

        for col in range(1, ws.max_column + 1):
            header = ws.cell(1, col).value
            letter = get_column_letter(col)
            if header == "ad":
                ws.column_dimensions[letter].width = 58
            elif header in {"渠道", "media_source"}:
                ws.column_dimensions[letter].width = 18
            elif header == "制作日期":
                ws.column_dimensions[letter].width = 14
            else:
                max_len = max(
                    (min(len(str(cell.value)), 18) for cell in ws[letter] if cell.value is not None),
                    default=8,
                )
                ws.column_dimensions[letter].width = max(10, max_len + 2)


def highlight_d3(ws) -> int:
    headers = [ws.cell(1, c).value for c in range(1, ws.max_column + 1)]
    ad_col = headers.index("ad") + 1
    d3_col = headers.index("D3_ROAS") + 1
    fill = PatternFill("solid", fgColor="FFF2CC")
    font = Font(bold=True, color="9C6500")
    count = 0
    for row in range(2, ws.max_row + 1):
        d3 = to_float(ws.cell(row, d3_col).value)
        if d3 is not None and d3 >= 0.08:
            cell = ws.cell(row, ad_col)
            cell.fill = fill
            cell.font = font
            count += 1
    return count


def summarize(ws) -> list[dict[str, Any]]:
    headers = [ws.cell(1, c).value for c in range(1, ws.max_column + 1)]
    index = {header: i + 1 for i, header in enumerate(headers)}
    channel_field = "渠道" if "渠道" in index else "media_source"
    stats = defaultdict(lambda: {"count": 0, "spend": 0.0, "revenue": 0.0, "installs": 0.0, "d3_revenue": 0.0, "d3_valid": 0, "d3_hit": 0})
    for row_idx in range(2, ws.max_row + 1):
        channel = ws.cell(row_idx, index[channel_field]).value or "未标渠道"
        spend = to_float(ws.cell(row_idx, index["花费($)"]).value) or 0.0
        revenue = to_float(ws.cell(row_idx, index["收入($)"]).value) or 0.0
        installs = to_float(ws.cell(row_idx, index["安装"]).value) or 0.0
        d3 = to_float(ws.cell(row_idx, index["D3_ROAS"]).value)
        d3_revenue = to_float(ws.cell(row_idx, index["d3_revenue"]).value) if "d3_revenue" in index else None
        for key in ("整体", channel):
            item = stats[key]
            item["count"] += 1
            item["spend"] += spend
            item["revenue"] += revenue
            item["installs"] += installs
            if d3_revenue is not None:
                item["d3_revenue"] += d3_revenue
            if d3 is not None:
                item["d3_valid"] += 1
                item["d3_hit"] += int(d3 >= 0.08)

    rows = []
    for channel, item in stats.items():
        spend = item["spend"]
        installs = item["installs"]
        rows.append(
            {
                "范围": channel,
                "素材数": item["count"],
                "花费($)": spend,
                "收入($)": item["revenue"],
                "ROAS": item["revenue"] / spend if spend else None,
                "安装": installs,
                "CPI": spend / installs if installs else None,
                "D3_ROAS": item["d3_revenue"] / spend if spend else None,
                "D3>=8%数": item["d3_hit"],
                "D3>=8%占比": item["d3_hit"] / item["d3_valid"] if item["d3_valid"] else None,
            }
        )
    overall = [row for row in rows if row["范围"] == "整体"]
    channels = sorted([row for row in rows if row["范围"] != "整体"], key=lambda row: row["花费($)"], reverse=True)
    return overall + channels


def add_analysis_sheet(wb: Workbook, sheet_names: list[str]) -> None:
    if "简单分析" in wb.sheetnames:
        del wb["简单分析"]
    ws = wb.create_sheet("简单分析", 0)
    columns = ["范围", "素材数", "花费($)", "收入($)", "ROAS", "安装", "CPI", "D3_ROAS", "D3>=8%数", "D3>=8%占比"]
    for sheet_name in sheet_names:
        ws.append([f"{sheet_name} - 整体及各渠道汇总"])
        title_row = ws.max_row
        ws.cell(title_row, 1).font = Font(bold=True, color="1F4E78")
        ws.cell(title_row, 1).fill = PatternFill("solid", fgColor="D9EAF7")
        ws.append(columns)
        for row in summarize(wb[sheet_name]):
            ws.append([row[column] for column in columns])
        ws.append([])

    for row in range(1, ws.max_row + 1):
        for col in range(1, ws.max_column + 1):
            cell = ws.cell(row, col)
            if col in [3, 4, 7]:
                cell.number_format = "#,##0.00"
            elif col in [5, 8, 10]:
                cell.number_format = "0.00%"
            elif col in [2, 6, 9]:
                cell.number_format = "#,##0"
    for col in range(1, ws.max_column + 1):
        ws.column_dimensions[get_column_letter(col)].width = 16
    ws.freeze_panes = "A3"


def add_summary_sheet(
    wb: Workbook,
    source: Path,
    data_count: int,
    channel_counts: dict[str, int],
    date_counter: Counter[str],
    top_n: int,
    start_date: date,
    end_date: date,
    top_rows: int,
    all_top_rows: int,
    date_rows: int,
) -> None:
    ws = wb.create_sheet("处理说明")
    rows = [
        ["源文件", str(source)],
        ["Top规则", f"排除 ad=小计；每个 media_source 按 花费($) 降序取 Top {top_n}"],
        ["全渠道Top规则", f"排除 ad=小计；所有素材按 花费($) 降序取 Top {top_n}"],
        ["日期素材规则", f"从 ad 中提取第一个 YYYYMMDD，筛选 {start_date.isoformat()} 至 {end_date.isoformat()}（含首尾）"],
        ["原始素材行数", data_count],
        ["渠道数", len(channel_counts)],
        ["各渠道Top素材行数", top_rows],
        ["全渠道Top素材行数", all_top_rows],
        ["日期素材行数", date_rows],
    ]
    for row in rows:
        ws.append(row)
    ws.append([])
    ws.append(["渠道", "素材行数", "Top行数", "日期范围行数"])
    for channel in sorted(channel_counts):
        ws.append([channel, channel_counts[channel], min(top_n, channel_counts[channel]), date_counter[channel]])
    for col in range(1, ws.max_column + 1):
        ws.column_dimensions[get_column_letter(col)].width = 28 if col == 1 else 80


def main() -> None:
    args = parse_args()
    output = args.output or args.source.with_name(args.source.stem + "_处理结果.xlsx")
    date_sheet_name = args.date_sheet_name or f"{args.start_date.month}.{args.start_date.day}-{args.end_date.month}.{args.end_date.day}制作素材"

    headers, data = read_rows(args.source)
    top_rows, all_top_rows, date_rows, date_counter, channel_counts = build_sheets(headers, data, args.start_date, args.end_date, args.top_n)

    wb = Workbook()
    top_ws = wb.active
    top_ws.title = "各渠道花费Top10素材"
    write_data_sheet(top_ws, ["渠道", "渠道排名"] + headers, top_rows)

    all_top_ws = wb.create_sheet("全渠道花费Top10素材")
    write_data_sheet(all_top_ws, ["排名"] + headers, all_top_rows)

    date_ws = wb.create_sheet(date_sheet_name)
    write_data_sheet(date_ws, ["渠道", "渠道内序号", "制作日期"] + headers, date_rows)

    add_summary_sheet(
        wb,
        args.source,
        len(data),
        channel_counts,
        date_counter,
        args.top_n,
        args.start_date,
        args.end_date,
        len(top_rows),
        len(all_top_rows),
        len(date_rows),
    )
    apply_table_style(wb)
    highlights = {
        top_ws.title: highlight_d3(top_ws),
        all_top_ws.title: highlight_d3(all_top_ws),
        date_ws.title: highlight_d3(date_ws),
    }
    add_analysis_sheet(wb, [top_ws.title, all_top_ws.title, date_ws.title])

    wb.save(output)
    print(output)
    print(f"top_rows={len(top_rows)}")
    print(f"all_top_rows={len(all_top_rows)}")
    print(f"date_rows={len(date_rows)}")
    print(f"highlights={highlights}")


if __name__ == "__main__":
    main()
