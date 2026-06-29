# -*- coding: utf-8 -*-
"""
run_all.py — 全流程编排入口。

支持分步或一键执行：
  python run_all.py --all                    # 一键：解析→Excel→分批→查验→终检
  python run_all.py --step extract           # 仅解析
  python run_all.py --step excel             # 仅生成 Excel（需先 --step extract）
  python run_all.py --step verify            # 仅查验（用现有批次）
  python run_all.py --resume                 # 续查：跳过已成功，仅查待查

参数：
  --workers N        并发度（批次数），默认 2
  --headed           显示浏览器窗口
  --min-delay/--max-delay  张间随机延时(秒)，默认 3~6
  --debug            调试输出

合规声明：本工具仅供本人/本单位合法持有发票的自查核对，请勿用于规模化商业调用。
"""
from __future__ import annotations

import argparse
import json
import os
import sys
import time

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import utils  # noqa: E402
import extract_invoice  # noqa: E402
import build_excel  # noqa: E402
import verification_record  # noqa: E402
import split_batches  # noqa: E402
import verify  # noqa: E402
import screenshot as shot_mod  # noqa: E402
from utils import (  # noqa: E402
    INPUT_DIR,
    EXCEL_PATH,
    VERIFY_RECORD_PATH,
    BATCHES_DIR,
    load_progress,
)


PARSED_PATH = os.path.join(BATCHES_DIR, "parsed.json")


def do_extract() -> list:
    """解析 发票文件/ 下所有 PDF/OFD。"""
    print("== 步骤 1/4：解析发票 ==")
    utils.ensure_dirs()
    rows = extract_invoice.extract_dir(INPUT_DIR)
    os.makedirs(BATCHES_DIR, exist_ok=True)
    with open(PARSED_PATH, "w", encoding="utf-8") as f:
        json.dump(rows, f, ensure_ascii=False, indent=2)
    ok = sum(1 for r in rows if r.get("parse_status") == "ok")
    print(f"  解析完成 {len(rows)} 张（成功 {ok}，需人工/失败 {len(rows) - ok}）→ {PARSED_PATH}")
    return rows


def do_excel(rows=None) -> str:
    """生成 Excel。"""
    print("== 步骤 2/4：生成 Excel ==")
    if rows is None:
        if not os.path.exists(PARSED_PATH):
            rows = do_extract()
        else:
            with open(PARSED_PATH, "r", encoding="utf-8") as f:
                rows = json.load(f)
    path = build_excel.build_excel(rows, EXCEL_PATH)
    print(f"  Excel 已生成 → {path}")
    record_path = verification_record.build_record_workbook(rows, output=VERIFY_RECORD_PATH)
    print(f"  查验记录已生成 → {record_path}")
    return path


def do_split_and_verify(workers: int, resume: bool, headless: bool,
                        min_delay: float, max_delay: float, debug: bool) -> dict:
    """切分批次 + 派发查验（本进程内串行各批次；多 agent 场景下由主 agent 并发派发子agent）。"""
    print("== 步骤 3/4：分批 + 查验 ==")
    if not os.path.exists(PARSED_PATH):
        do_extract()
    with open(PARSED_PATH, "r", encoding="utf-8") as f:
        invoices = json.load(f)

    batch_paths = split_batches.split(invoices, workers, resume=resume)
    if not batch_paths:
        print("  无待查验发票，跳过。")
        return {"batches": [], "summary": {"success": 0, "failed": 0}}

    # 本进程内依次执行各批次（串行）
    # 注意：若要真正并行，应由主 agent 启动多个子agent 各跑一个批次文件。
    all_results = []
    for i, bp in enumerate(batch_paths):
        if i > 0:
            cooldown = 10
            print(f"  批次间冷却 {cooldown}s ...")
            time.sleep(cooldown)
        res = verify.run_batch(
            bp, headless=headless, min_delay=min_delay, max_delay=max_delay, debug=debug
        )
        all_results.append(res)
    verification_record.refresh_from_project()
    return {"batches": all_results}


def do_final_cleanup() -> int:
    """终检：清理所有最终已成功发票的残留失败截图。"""
    print("== 步骤 4/4：终检（清理失败截图）==")
    progress = load_progress()
    success_fphms = [
        fphm for fphm, rec in progress.get("invoices", {}).items()
        if rec.get("status") == "success"
    ]
    n = shot_mod.final_cleanup(success_fphms)
    print(f"  清理残留失败截图 {n} 张")
    return n


def print_summary():
    progress = load_progress()
    invs = progress.get("invoices", {})
    total = len(invs)
    success = sum(1 for r in invs.values() if r.get("status") == "success")
    failed = sum(1 for r in invs.values() if r.get("status") == "failed")
    print("\n========== 查验汇总 ==========")
    print(f"  总计: {total}")
    print(f"  成功: {success}")
    print(f"  失败: {failed}")
    print(f"  Excel: {EXCEL_PATH}")
    print(f"  查验记录: {VERIFY_RECORD_PATH}")
    print(f"  截图目录: {utils.SCREENSHOT_DIR}")
    if failed:
        print(f"  ⚠ {failed} 张失败，详见 Excel「备注」列；失败截图在 {utils.FAILED_DIR}")
    print("==============================\n")


def main():
    ap = argparse.ArgumentParser(description="发票批量查验全流程")
    ap.add_argument("--all", action="store_true", help="一键执行全部步骤")
    ap.add_argument("--step", choices=["extract", "excel", "verify", "cleanup"], help="仅执行某步")
    ap.add_argument("--resume", action="store_true", help="续查：跳过已成功")
    ap.add_argument("--workers", type=int, default=2, help="并发度(批次数)，默认 2")
    ap.add_argument("--headed", action="store_true", help="显示浏览器窗口")
    ap.add_argument("--min-delay", type=float, default=3.0)
    ap.add_argument("--max-delay", type=float, default=6.0)
    ap.add_argument("--debug", action="store_true")
    args = ap.parse_args()

    utils.ensure_dirs()

    if args.all or args.step == "extract":
        do_extract()
    if args.all or args.step == "excel":
        do_excel()
    if args.all or args.step == "verify":
        do_split_and_verify(
            workers=args.workers,
            resume=args.resume or args.all,  # 一键模式默认断点续查
            headless=not args.headed,
            min_delay=args.min_delay,
            max_delay=args.max_delay,
            debug=args.debug,
        )
    if args.all or args.step == "cleanup":
        do_final_cleanup()

    if args.all:
        print_summary()

    if not any([args.all, args.step]):
        ap.print_help()


if __name__ == "__main__":
    main()
