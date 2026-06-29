# -*- coding: utf-8 -*-
"""Acceptance checks for invoice verification deliverables."""
from __future__ import annotations

import argparse
import json
import os
import sys
from typing import Any

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import utils  # noqa: E402


PARSED_PATH = os.path.join(utils.BATCHES_DIR, "parsed.json")


def load_json(path: str) -> Any:
    with open(path, "r", encoding="utf-8") as f:
        return json.load(f)


def workbook_checks() -> dict[str, int]:
    from openpyxl import load_workbook

    info_rows = info_success = 0
    record_rows = record_success = record_long = record_missing_size = record_missing_path = 0

    wb = load_workbook(utils.EXCEL_PATH, read_only=True)
    ws = wb.active
    headers = [cell.value for cell in next(ws.iter_rows(max_row=1))]
    idx = {h: i for i, h in enumerate(headers)}
    rows = list(ws.iter_rows(min_row=2, values_only=True))
    info_rows = len(rows)
    info_success = sum(1 for row in rows if row[idx["查验状态"]] == "成功")
    wb.close()

    wb = load_workbook(utils.VERIFY_RECORD_PATH, read_only=True)
    required_sheets = {"查验汇总", "查验明细"}
    if not required_sheets.issubset(set(wb.sheetnames)):
        missing = ",".join(sorted(required_sheets.difference(wb.sheetnames)))
        raise AssertionError(f"发票查验记录.xlsx 缺少 sheet: {missing}")
    ws = wb["查验明细"]
    headers = [cell.value for cell in next(ws.iter_rows(max_row=1))]
    idx = {h: i for i, h in enumerate(headers)}
    rows = list(ws.iter_rows(min_row=2, values_only=True))
    record_rows = len(rows)
    record_success = sum(1 for row in rows if row[idx["查验状态"]] == "成功")
    record_long = sum(1 for row in rows if row[idx["截图完整性"]] == "长截图")
    record_missing_size = sum(1 for row in rows if not row[idx["截图尺寸"]])
    record_missing_path = sum(
        1
        for row in rows
        if not row[idx["截图路径"]] or not os.path.exists(str(row[idx["截图路径"]]))
    )
    wb.close()

    return {
        "INFO_ROWS": info_rows,
        "INFO_SUCCESS": info_success,
        "RECORD_ROWS": record_rows,
        "RECORD_SUCCESS": record_success,
        "LONG_SCREENSHOTS": record_long,
        "RECORD_MISSING_SIZE": record_missing_size,
        "RECORD_MISSING_PATH": record_missing_path,
    }


def screenshot_checks() -> dict[str, int]:
    from PIL import Image

    success_files = [
        name
        for name in os.listdir(utils.SCREENSHOT_DIR)
        if name.lower().endswith(".jpg") and os.path.isfile(os.path.join(utils.SCREENSHOT_DIR, name))
    ]
    failed_files = []
    if os.path.isdir(utils.FAILED_DIR):
        failed_files = [name for name in os.listdir(utils.FAILED_DIR) if name.lower().endswith(".jpg")]

    small = 0
    for name in success_files:
        path = os.path.join(utils.SCREENSHOT_DIR, name)
        with Image.open(path) as img:
            width, height = img.size
        if utils.screenshot_completeness(width, height) != "长截图":
            small += 1

    return {
        "SCREENSHOT_JPG": len(success_files),
        "FAILED_JPG": len(failed_files),
        "SMALL_SCREENSHOTS": small,
    }


def main() -> int:
    parser = argparse.ArgumentParser(description="Check invoice verification outputs before handoff.")
    parser.add_argument(
        "--no-strict",
        dest="strict",
        action="store_false",
        default=True,
        help="Print failed checks but exit zero.",
    )
    args = parser.parse_args()

    parsed = load_json(PARSED_PATH)
    progress = utils.load_progress()
    records = progress.get("invoices", {})
    success = sum(1 for rec in records.values() if isinstance(rec, dict) and rec.get("status") == "success")
    failed = sum(1 for rec in records.values() if isinstance(rec, dict) and rec.get("status") == "failed")

    result = {
        "PARSED_ROWS": len(parsed),
        "PROGRESS_TOTAL": len(records),
        "SUCCESS": success,
        "FAILED": failed,
    }
    result.update(screenshot_checks())
    result.update(workbook_checks())

    for key, value in result.items():
        print(key, value)

    expected = len(parsed)
    failures = []
    for key in ("PROGRESS_TOTAL", "SUCCESS", "SCREENSHOT_JPG", "INFO_ROWS", "INFO_SUCCESS", "RECORD_ROWS", "RECORD_SUCCESS", "LONG_SCREENSHOTS"):
        if result[key] != expected:
            failures.append(f"{key}={result[key]} expected {expected}")
    for key in ("FAILED", "FAILED_JPG", "SMALL_SCREENSHOTS", "RECORD_MISSING_SIZE", "RECORD_MISSING_PATH"):
        if result[key] != 0:
            failures.append(f"{key}={result[key]} expected 0")

    if failures:
        print("CHECK_FAILED")
        for failure in failures:
            print(" -", failure)
        return 1 if args.strict else 0
    print("CHECK_OK")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
