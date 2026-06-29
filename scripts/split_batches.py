# -*- coding: utf-8 -*-
"""
split_batches.py — 按并发度把待查验发票切分成多个批次文件。

主 agent 把待查列表交给本脚本，按 --workers 切分，每批写一个
_batches/batch_i.json，供子agent 调 verify.py --batch 执行。

用法：
  python split_batches.py --input parsed.json --workers 2 [--resume]
"""
from __future__ import annotations

import argparse
import json
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import utils  # noqa: E402
from utils import BATCHES_DIR, load_progress, is_done  # noqa: E402


def split(invoices, workers: int, resume: bool = False):
    """切分批次，返回批次文件路径列表。"""
    os.makedirs(BATCHES_DIR, exist_ok=True)
    progress = load_progress() if resume else {"invoices": {}}

    # 过滤：跳过已成功（断点续查）；保留失败/待查
    todo = []
    for inv in invoices:
        fphm = str(inv.get("发票号码", "")).strip()
        if not fphm:
            continue
        if resume and is_done(progress, fphm):
            continue
        # 跳过解析失败的（无法查验）
        if inv.get("parse_status") in ("error", "need_manual") and not fphm:
            continue
        todo.append(inv)

    if not todo:
        print("没有待查验的发票（全部已完成或无可查项）")
        return []

    workers = max(1, workers)
    # 轮询分配，使每批负载均衡
    batches = [[] for _ in range(workers)]
    for i, inv in enumerate(todo):
        batches[i % workers].append(inv)

    paths = []
    for i, batch in enumerate(batches):
        if not batch:
            continue
        path = os.path.join(BATCHES_DIR, f"batch_{i}.json")
        payload = {
            "batch_id": f"batch_{i}",
            "workers": workers,
            "count": len(batch),
            "invoices": batch,
        }
        with open(path, "w", encoding="utf-8") as f:
            json.dump(payload, f, ensure_ascii=False, indent=2)
        paths.append(path)
        print(f"批次 batch_{i}: {len(batch)} 张 → {path}")

    return paths


def main():
    ap = argparse.ArgumentParser(description="切分查验批次")
    ap.add_argument("--input", required=True, help="解析结果 JSON（发票列表）")
    ap.add_argument("--workers", type=int, default=2, help="并发度（批次数），默认 2")
    ap.add_argument("--resume", action="store_true", help="跳过进度文件中已成功的")
    args = ap.parse_args()

    with open(args.input, "r", encoding="utf-8") as f:
        invoices = json.load(f)
    paths = split(invoices, args.workers, resume=args.resume)
    print(json.dumps({"batches": paths}, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
