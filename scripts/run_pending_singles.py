# -*- coding: utf-8 -*-
"""Run every unfinished invoice through verify.py --single with a hard timeout.

Use this when a long Playwright batch hangs, CAPTCHA retries get sticky, or
large batches need the most conservative resume strategy. Each invoice gets a
fresh browser process, so failures and timeouts do not block the whole batch.
"""
from __future__ import annotations

import argparse
import json
import os
import random
import subprocess
import sys
import time
from datetime import datetime
from typing import Iterable

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import utils  # noqa: E402


SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
VERIFY_SCRIPT = os.path.join(SCRIPT_DIR, "verify.py")
RECORD_SCRIPT = os.path.join(SCRIPT_DIR, "verification_record.py")
PARSED_PATH = os.path.join(utils.BATCHES_DIR, "parsed.json")
LOG_DIR = os.path.join(utils.PROJECT_ROOT, "_run_logs")


def load_parsed() -> list[dict]:
    if not os.path.exists(PARSED_PATH):
        raise FileNotFoundError(f"Missing parsed invoice cache: {PARSED_PATH}")
    with open(PARSED_PATH, "r", encoding="utf-8") as f:
        data = json.load(f)
    if not isinstance(data, list):
        raise ValueError(f"Expected list in {PARSED_PATH}")
    return data


def success_numbers(progress: dict) -> set[str]:
    invoices = progress.get("invoices", {})
    return {
        str(fphm)
        for fphm, rec in invoices.items()
        if isinstance(rec, dict) and rec.get("status") == "success"
    }


def pending_numbers(rows: Iterable[dict], progress: dict) -> list[str]:
    done = success_numbers(progress)
    out: list[str] = []
    for row in rows:
        fphm = str(row.get("发票号码", "") or "").strip()
        if fphm and fphm not in done:
            out.append(fphm)
    return out


def kill_process_tree(proc: subprocess.Popen) -> None:
    if proc.poll() is not None:
        return
    if os.name == "nt":
        subprocess.run(
            ["taskkill", "/PID", str(proc.pid), "/T", "/F"],
            stdout=subprocess.DEVNULL,
            stderr=subprocess.DEVNULL,
            check=False,
        )
    else:
        proc.kill()


def status_for(fphm: str) -> str:
    return str(utils.load_progress().get("invoices", {}).get(str(fphm), {}).get("status", "") or "")


def run_one(fphm: str, attempt: int, timeout: int, debug: bool) -> str:
    os.makedirs(LOG_DIR, exist_ok=True)
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    out_log = os.path.join(LOG_DIR, f"single_loop_{stamp}_{fphm}_try{attempt}.out.log")
    err_log = os.path.join(LOG_DIR, f"single_loop_{stamp}_{fphm}_try{attempt}.err.log")
    cmd = [sys.executable, "-u", VERIFY_SCRIPT, "--single", fphm]
    if debug:
        cmd.append("--debug")

    env = os.environ.copy()
    env["INVOICE_VERIFY_PROJECT_ROOT"] = utils.PROJECT_ROOT
    env["PYTHONUTF8"] = "1"

    print(f"verify {fphm} try {attempt}")
    with open(out_log, "w", encoding="utf-8") as out, open(err_log, "w", encoding="utf-8") as err:
        proc = subprocess.Popen(
            cmd,
            cwd=utils.PROJECT_ROOT,
            env=env,
            stdout=out,
            stderr=err,
        )
        try:
            proc.wait(timeout=timeout)
        except subprocess.TimeoutExpired:
            print(f"timeout {fphm} try {attempt}; killing process tree")
            kill_process_tree(proc)
            try:
                proc.wait(timeout=10)
            except subprocess.TimeoutExpired:
                pass

    return status_for(fphm)


def refresh_record() -> None:
    subprocess.run(
        [sys.executable, RECORD_SCRIPT],
        cwd=utils.PROJECT_ROOT,
        env={**os.environ, "INVOICE_VERIFY_PROJECT_ROOT": utils.PROJECT_ROOT, "PYTHONUTF8": "1"},
        check=False,
    )


def main() -> int:
    parser = argparse.ArgumentParser(description="Resume pending invoices one-by-one with timeout retries.")
    parser.add_argument("--timeout", type=int, default=180, help="Seconds before killing one stuck invoice.")
    parser.add_argument("--max-attempts", type=int, default=2, help="Max attempts per invoice.")
    parser.add_argument("--min-delay", type=float, default=2.0, help="Minimum delay between invoices.")
    parser.add_argument("--max-delay", type=float, default=4.0, help="Maximum delay between invoices.")
    parser.add_argument(
        "--no-debug-on-retry",
        dest="debug_on_retry",
        action="store_false",
        default=True,
        help="Do not pass --debug after the first try.",
    )
    parser.add_argument("--debug", action="store_true", help="Pass --debug on every try.")
    parser.add_argument("--dry-run", action="store_true", help="Only print pending invoice numbers.")
    args = parser.parse_args()

    rows = load_parsed()
    progress = utils.load_progress()
    pending = pending_numbers(rows, progress)
    print(f"PROJECT_ROOT={utils.PROJECT_ROOT}")
    print(f"parsed={len(rows)} success={len(success_numbers(progress))} pending={len(pending)}")
    if args.dry_run:
        for fphm in pending[:20]:
            print(fphm)
        if len(pending) > 20:
            print(f"... {len(pending) - 20} more")
        return 0

    failures: list[str] = []
    for idx, fphm in enumerate(pending, start=1):
        if status_for(fphm) == "success":
            print(f"[{idx}/{len(pending)}] skip success {fphm}")
            continue
        for attempt in range(1, args.max_attempts + 1):
            debug = args.debug or (args.debug_on_retry and attempt > 1)
            status = run_one(fphm, attempt, args.timeout, debug)
            if status == "success":
                print(f"[{idx}/{len(pending)}] success {fphm}")
                break
            print(f"[{idx}/{len(pending)}] status after try {attempt}: {status or 'none'}")
            if attempt < args.max_attempts:
                time.sleep(5)
        else:
            failures.append(fphm)

        if idx < len(pending):
            delay = random.uniform(args.min_delay, args.max_delay)
            time.sleep(delay)

    refresh_record()
    print(f"done success={len(success_numbers(utils.load_progress()))} remaining_failed={len(failures)}")
    if failures:
        print("failed:", ", ".join(failures))
        return 1
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
