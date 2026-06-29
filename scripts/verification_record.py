# -*- coding: utf-8 -*-
"""
verification_record.py — build the audit workbook for invoice verification.

The workbook is independent from 发票信息.xlsx: it focuses on verification
evidence, screenshot completeness, attempts, and handoff-friendly status.
"""
from __future__ import annotations

import argparse
import json
import os
import sys
from datetime import datetime
from typing import Dict, Iterable, List, Optional

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import utils  # noqa: E402
from utils import (  # noqa: E402
    BATCHES_DIR,
    SCREENSHOT_DIR,
    VERIFY_RECORD_PATH,
    get_verify_field,
    load_progress,
    normalize_date,
    parse_amount,
)


PARSED_PATH = os.path.join(BATCHES_DIR, "parsed.json")

DETAIL_COLUMNS = [
    "序号",
    "查验状态",
    "查验时间",
    "发票类型",
    "发票代码",
    "发票号码",
    "开票日期",
    "购买方",
    "销售方",
    "金额不含税",
    "价税合计含税",
    "查验用字段",
    "重试次数",
    "截图文件名",
    "截图尺寸",
    "截图完整性",
    "截图路径",
    "来源文件",
    "备注",
]

STATUS_LABELS = {
    "success": "成功",
    "failed": "失败",
    "need_manual": "需人工",
    "skipped": "跳过",
    "pending": "待查验",
}


def _status_label(raw_status: str, info: dict) -> str:
    if info.get("parse_status") == "need_manual":
        return "需人工"
    if info.get("parse_status") == "error":
        return "解析失败"
    return STATUS_LABELS.get(str(raw_status or "").strip(), "待查验")


def _load_rows(path: str = PARSED_PATH) -> List[dict]:
    if not os.path.exists(path):
        return []
    with open(path, "r", encoding="utf-8") as f:
        data = json.load(f)
    return data if isinstance(data, list) else []


def _merge_extra_rows(rows: List[dict], extra_rows: Optional[Iterable[dict]]) -> List[dict]:
    if not extra_rows:
        return rows
    merged = list(rows)
    seen = {str(r.get("发票号码", "")).strip() for r in merged}
    for row in extra_rows:
        fphm = str(row.get("发票号码", "")).strip()
        if fphm and fphm not in seen:
            merged.append(dict(row))
            seen.add(fphm)
    return merged


def _screenshot_info(filename: str) -> tuple[str, str, str]:
    if not filename:
        return "", "缺失", ""
    path = os.path.join(SCREENSHOT_DIR, filename)
    if not os.path.exists(path):
        return "", "缺失", path
    try:
        from PIL import Image

        with Image.open(path) as img:
            width, height = img.size
        size = f"{width}x{height}"
        completeness = utils.screenshot_completeness(width, height)
        return size, completeness, path
    except Exception:
        return "", "需复核", path


def _record_row(info: dict, idx: int, progress: Dict) -> list:
    fphm = str(info.get("发票号码", "")).strip()
    rec = progress.get("invoices", {}).get(fphm, {})
    status = _status_label(rec.get("status"), info)
    screenshot = rec.get("screenshot", "") if status == "成功" else rec.get("screenshot", "")
    shot_size, shot_ok, shot_path = _screenshot_info(str(screenshot or ""))
    note_parts = [str(info.get("parse_note", "") or "").strip(), str(rec.get("note", "") or "").strip()]
    note = "；".join(p for p in note_parts if p)
    info2 = dict(info)
    info2["开票日期"] = normalize_date(info.get("开票日期", ""))
    info2["金额不含税"] = parse_amount(info.get("金额不含税")) or info.get("金额不含税", "")
    info2["价税合计含税"] = parse_amount(info.get("价税合计含税")) or info.get("价税合计含税", "")
    info2["发票类型"] = info.get("发票类型") or utils.guess_invoice_type(info)

    return [
        idx,
        status,
        rec.get("updated", ""),
        info2.get("发票类型", ""),
        info2.get("发票代码", ""),
        fphm,
        info2.get("开票日期", ""),
        info2.get("购买方", ""),
        info2.get("销售方", ""),
        info2.get("金额不含税", ""),
        info2.get("价税合计含税", ""),
        get_verify_field(info2) or "",
        rec.get("attempts", ""),
        screenshot,
        shot_size,
        shot_ok,
        shot_path,
        info.get("来源文件", ""),
        note,
    ]


def _apply_sheet_style(wb, ws, table_range: str = "") -> None:
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

    header_fill = PatternFill("solid", fgColor="1F4E78")
    header_font = Font(bold=True, color="FFFFFF")
    thin = Side(style="thin", color="D9E2F3")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    for cell in ws[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = border
    for row in ws.iter_rows(min_row=2):
        for cell in row:
            cell.alignment = Alignment(vertical="center", wrap_text=True)
            cell.border = border
    ws.freeze_panes = "A2"
    if table_range:
        ws.auto_filter.ref = table_range


def _style_detail_sheet(wb, ws) -> None:
    from openpyxl.styles import PatternFill

    status_fills = {
        "成功": PatternFill("solid", fgColor="C6EFCE"),
        "失败": PatternFill("solid", fgColor="FFC7CE"),
        "需人工": PatternFill("solid", fgColor="FFEB9C"),
        "解析失败": PatternFill("solid", fgColor="FFC7CE"),
        "待查验": PatternFill("solid", fgColor="D9EAD3"),
    }
    headers = [c.value for c in ws[1]]
    idx = {h: i + 1 for i, h in enumerate(headers)}
    for row_no in range(2, ws.max_row + 1):
        status_cell = ws.cell(row=row_no, column=idx["查验状态"])
        status_cell.fill = status_fills.get(str(status_cell.value or ""), PatternFill())
        path_cell = ws.cell(row=row_no, column=idx["截图路径"])
        if path_cell.value and os.path.exists(str(path_cell.value)):
            path_cell.hyperlink = str(path_cell.value)
            path_cell.style = "Hyperlink"
    widths = {
        "序号": 6,
        "查验状态": 10,
        "查验时间": 20,
        "发票类型": 22,
        "发票代码": 16,
        "发票号码": 18,
        "开票日期": 14,
        "购买方": 32,
        "销售方": 32,
        "金额不含税": 14,
        "价税合计含税": 14,
        "查验用字段": 14,
        "重试次数": 10,
        "截图文件名": 28,
        "截图尺寸": 14,
        "截图完整性": 12,
        "截图路径": 56,
        "来源文件": 38,
        "备注": 36,
    }
    for name, width in widths.items():
        ws.column_dimensions[ws.cell(row=1, column=idx[name]).column_letter].width = width
    _apply_sheet_style(wb, ws, f"A1:{ws.cell(row=ws.max_row, column=ws.max_column).coordinate}")


def _build_summary_sheet(wb, rows: list, output: str) -> None:
    ws = wb.active
    ws.title = "查验汇总"
    statuses = [r[DETAIL_COLUMNS.index("查验状态")] for r in rows]
    summary = [
        ("生成时间", datetime.now().strftime("%Y-%m-%d %H:%M:%S")),
        ("记录文件", output),
        ("截图目录", SCREENSHOT_DIR),
        ("总张数", len(rows)),
        ("成功", statuses.count("成功")),
        ("失败", statuses.count("失败")),
        ("待查验", statuses.count("待查验")),
        ("需人工/解析失败", statuses.count("需人工") + statuses.count("解析失败")),
    ]
    ws.append(["项目", "值"])
    for item in summary:
        ws.append(list(item))
    ws.column_dimensions["A"].width = 18
    ws.column_dimensions["B"].width = 72
    _apply_sheet_style(wb, ws, f"A1:B{ws.max_row}")


def build_record_workbook(
    rows: List[dict],
    progress: Optional[Dict] = None,
    output: str = VERIFY_RECORD_PATH,
) -> str:
    from openpyxl import Workbook

    progress = progress if progress is not None else load_progress()
    detail_rows = [_record_row(info, i, progress) for i, info in enumerate(rows, start=1)]

    wb = Workbook()
    _build_summary_sheet(wb, detail_rows, output)
    ws = wb.create_sheet("查验明细")
    ws.append(DETAIL_COLUMNS)
    for row in detail_rows:
        ws.append(row)
    _style_detail_sheet(wb, ws)

    os.makedirs(os.path.dirname(output), exist_ok=True)
    wb.save(output)
    return output


def refresh_from_project(
    extra_rows: Optional[Iterable[dict]] = None,
    parsed_path: str = PARSED_PATH,
    output: str = VERIFY_RECORD_PATH,
) -> str:
    rows = _merge_extra_rows(_load_rows(parsed_path), extra_rows)
    return build_record_workbook(rows, progress=load_progress(), output=output)


def main() -> None:
    ap = argparse.ArgumentParser(description="生成/刷新 发票查验记录.xlsx")
    ap.add_argument("--input", default=PARSED_PATH, help="解析结果 JSON，默认 _batches/parsed.json")
    ap.add_argument("--output", default=VERIFY_RECORD_PATH, help="输出 xlsx 路径")
    args = ap.parse_args()
    rows = _load_rows(args.input)
    out = build_record_workbook(rows, progress=load_progress(), output=args.output)
    print(f"已生成: {out}")


if __name__ == "__main__":
    main()
