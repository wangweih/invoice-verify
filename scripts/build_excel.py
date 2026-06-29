# -*- coding: utf-8 -*-
"""
build_excel.py — 把解析出的发票信息列表写入 发票信息.xlsx。

列设计（加粗为用户原始要求的 6 列；其余为查验所需/结果列）：
  发票类型 / 发票代码 / 发票号码 / 开票日期 / 开具金额(不含税) /
  开具金额(含税) / 校验码后6位 / 购买方 / 销售方 /
  查验用字段 / 查验状态 / 截图文件名 / 备注

支持：
  - 从 JSON 数组文件生成（extract_invoice.py 的输出）
  - 从解析 dict 列表生成（被 run_all.py 直接调用）
  - 增量更新状态：若 xlsx 已存在，保留并更新「查验状态/截图文件名/备注」列

用法：
  python build_excel.py --input parsed.json --output 发票信息.xlsx
"""
from __future__ import annotations

import argparse
import json
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import utils  # noqa: E402
from utils import (  # noqa: E402
    EXCEL_PATH,
    get_verify_field,
    normalize_date,
    parse_amount,
)


COLUMNS = [
    "序号",
    "发票类型",
    "发票代码",
    "发票号码",
    "开票日期",
    "开具金额(不含税)",
    "开具金额(含税)",
    "校验码后6位",
    "购买方",
    "销售方",
    "查验用字段",
    "查验状态",
    "截图文件名",
    "来源文件",
    "备注",
]


def _row_from_info(info: dict, idx: int, prev_status: dict = None) -> list:
    """把单条解析 dict 转成一行。prev_status 用于增量保留状态。"""
    fphm = str(info.get("发票号码", "")).strip()
    # 归一化
    date_norm = normalize_date(info.get("开票日期", ""))
    info2 = dict(info)
    info2["开票日期"] = date_norm
    info2["发票类型"] = info.get("发票类型") or utils.guess_invoice_type(info)
    info2["金额不含税"] = parse_amount(info.get("金额不含税")) or ""
    info2["价税合计含税"] = parse_amount(info.get("价税合计含税")) or ""

    verify_field = get_verify_field(info2) or ""

    # 增量状态保留
    status = "待查验"
    shot = ""
    note = info.get("parse_note", "")
    if info.get("parse_status") == "need_manual":
        status = "需人工"
    elif info.get("parse_status") == "error":
        status = "解析失败"
    if prev_status and fphm and fphm in prev_status:
        ps = prev_status[fphm]
        if ps.get("status") == "success":
            status = "成功"
            shot = ps.get("screenshot", "")
        elif ps.get("status") == "failed":
            status = "失败"
        note = (note + ("；" if note and ps.get("note") else "") + ps.get("note", "")).strip("；")

    return [
        idx,
        info2["发票类型"],
        info2.get("发票代码", ""),
        fphm,
        date_norm,
        info2["金额不含税"],
        info2["价税合计含税"],
        info2.get("校验码后6位", ""),
        info2.get("购买方", ""),
        info2.get("销售方", ""),
        verify_field,
        status,
        shot,
        info.get("来源文件", ""),
        note,
    ]


def _load_prev_status(xlsx_path: str) -> dict:
    """读取已有 xlsx 和进度文件状态，返回 {发票号码: {status, screenshot, note}}。"""
    out = {}
    status_map = {
        "成功": "success",
        "失败": "failed",
        "需人工": "need_manual",
        "解析失败": "failed",
        "待查验": "pending",
        "success": "success",
        "failed": "failed",
        "need_manual": "need_manual",
        "pending": "pending",
    }
    try:
        from openpyxl import load_workbook
    except ImportError:
        load_workbook = None
    if load_workbook and os.path.exists(xlsx_path):
        try:
            wb = load_workbook(xlsx_path, read_only=True)
            ws = wb.active
            rows = ws.iter_rows(values_only=True)
            headers = next(rows, None)
            if headers:
                idx = {h: i for i, h in enumerate(headers)}
                for r in rows:
                    fphm = str(r[idx["发票号码"]]).strip() if "发票号码" in idx and r[idx["发票号码"]] else ""
                    if not fphm:
                        continue
                    raw_status = str(r[idx["查验状态"]]).strip() if "查验状态" in idx and r[idx["查验状态"]] else ""
                    out[fphm] = {
                        "status": status_map.get(raw_status, raw_status),
                        "screenshot": (str(r[idx["截图文件名"]]).strip() if "截图文件名" in idx else ""),
                        "note": (str(r[idx["备注"]]).strip() if "备注" in idx else ""),
                    }
            wb.close()
        except Exception:
            pass

    # 进度文件是断点续查的权威状态；重建 Excel 时优先合并它，避免旧表丢失状态。
    try:
        progress = utils.load_progress()
        for fphm, rec in progress.get("invoices", {}).items():
            fphm = str(fphm).strip()
            if not fphm:
                continue
            out[fphm] = {
                "status": status_map.get(str(rec.get("status", "")).strip(), rec.get("status", "")),
                "screenshot": str(rec.get("screenshot", "") or ""),
                "note": str(rec.get("note", "") or ""),
            }
    except Exception:
        pass
    return out


def build_excel(rows: list, output: str = EXCEL_PATH) -> str:
    """rows: 解析 dict 列表。生成 xlsx，返回路径。"""
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill

    prev_status = _load_prev_status(output)
    wb = Workbook()
    ws = wb.active
    ws.title = "发票信息"

    # 表头
    header_font = Font(bold=True, color="FFFFFF")
    header_fill = PatternFill("solid", fgColor="4472C4")
    ws.append(COLUMNS)
    for cell in ws[1]:
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center", vertical="center")

    fills = {
        "成功": PatternFill("solid", fgColor="C6EFCE"),
        "失败": PatternFill("solid", fgColor="FFC7CE"),
        "需人工": PatternFill("solid", fgColor="FFEB9C"),
        "解析失败": PatternFill("solid", fgColor="FFC7CE"),
    }

    for i, info in enumerate(rows, start=1):
        r = _row_from_info(info, i, prev_status)
        ws.append(r)
        status_cell = ws.cell(row=i + 1, column=COLUMNS.index("查验状态") + 1)
        status_cell.fill = fills.get(str(r[COLUMNS.index("查验状态")]), PatternFill())

    # 列宽
    widths = {
        "序号": 6, "发票类型": 20, "发票代码": 14, "发票号码": 22, "开票日期": 13,
        "开具金额(不含税)": 16, "开具金额(含税)": 16, "校验码后6位": 12,
        "购买方": 28, "销售方": 28, "查验用字段": 16, "查验状态": 10,
        "截图文件名": 30, "来源文件": 26, "备注": 24,
    }
    for col_name, w in widths.items():
        ws.column_dimensions[ws.cell(row=1, column=COLUMNS.index(col_name) + 1).column_letter].width = w

    # 冻结首行
    ws.freeze_panes = "A2"

    os.makedirs(os.path.dirname(output), exist_ok=True)
    wb.save(output)
    return output


def update_status(output: str, fphm: str, status: str, screenshot: str = "", note: str = "") -> None:
    """查验后回写某发票的状态/截图/备注。"""
    try:
        from openpyxl import load_workbook
        from openpyxl.styles import PatternFill
    except ImportError:
        return
    if not os.path.exists(output):
        return
    wb = load_workbook(output)
    ws = wb.active
    headers = [c.value for c in ws[1]]
    idx = {h: i for i, h in enumerate(headers)}
    for row in ws.iter_rows(min_row=2):
        cell = row[idx["发票号码"]]
        if cell.value and str(cell.value).strip() == str(fphm).strip():
            row[idx["查验状态"]].value = status
            row[idx["截图文件名"]].value = screenshot
            if note:
                old = row[idx["备注"]].value or ""
                row[idx["备注"]].value = (str(old) + ("；" if old else "") + note).strip("；")
            fills = {
                "成功": PatternFill("solid", fgColor="C6EFCE"),
                "失败": PatternFill("solid", fgColor="FFC7CE"),
                "需人工": PatternFill("solid", fgColor="FFEB9C"),
            }
            row[idx["查验状态"]].fill = fills.get(status, PatternFill())
            break
    wb.save(output)


def main():
    ap = argparse.ArgumentParser(description="生成发票信息.xlsx")
    ap.add_argument("--input", required=True, help="解析结果 JSON 文件")
    ap.add_argument("--output", default=EXCEL_PATH, help="输出 xlsx 路径")
    args = ap.parse_args()

    with open(args.input, "r", encoding="utf-8") as f:
        rows = json.load(f)
    path = build_excel(rows, args.output)
    print(f"已生成: {path}")


if __name__ == "__main__":
    main()
