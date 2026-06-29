# -*- coding: utf-8 -*-
"""
verify.py — Playwright 查验 + 整页长截图 主流程（支持 --batch 批次）。

流程（每张发票）：
  1. 启动 Chromium，打开平台 URL
  2. 选择发票类型 → 填入 发票代码(如需)/发票号码/开票日期
  3. 填入「最后一位字段」（金额不含税 / 校验码后6位 / 价税合计含税，按类型）
  4. 自动过验证码（captcha.py：刷新+ddddocr+中文跳过）
  5. 点击「查验」→ 等待结果页
  6. 整页长截图（成功存主目录，失败存 _failed）
  7. 回写进度 + Excel 状态

防频控：单张内失败重试 ≤3 次；张间随机延时；支持 --batch 由子agent执行。
合规：仅供本人/本单位合法持有发票的自查核对。

用法：
  python verify.py --batch _batches/batch_0.json [--workers隐含为1] [--headless/--headed]
  python verify.py --single <发票号码>      # 查验单张（从 Excel 读取信息）
"""
from __future__ import annotations

import argparse
import json
import os
import re
import sys
import time
import traceback
from typing import Dict, List, Optional

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import utils  # noqa: E402
import captcha  # noqa: E402
import screenshot as shot_mod  # noqa: E402
import verification_record  # noqa: E402
from utils import (  # noqa: E402
    PLATFORM_URL,
    EXCEL_PATH,
    normalize_date,
    random_delay,
    load_progress,
    save_progress,
    mark_status,
    is_done,
    guess_invoice_type,
    get_verify_field,
    TYPE_FIELD_RULES,
)


# ──────────────────────────────────────────────────────────────
# DOM 选择器（平台结构会变动，提供候选，逐个尝试）
# ──────────────────────────────────────────────────────────────
# 发票类型选择（通常是 select 下拉 或 radio）
TYPE_RADIO_SELECTORS = [
    "input[type='radio'][value*='{}']",
    "input[type='radio'][onclick*='{}']",
    "label:has-text('{}') input",
]
TYPE_SELECT_SELECTORS = [
    "select#fplx",
    "select[name='fplx']",
    "select[name*='type']",
    "select",
]

# 发票代码
CODE_INPUT_SELECTORS = [
    ".t-form-item__fpdm input",
    "#fpdm", "input[name='fpdm']", "input[id*='fpdm']",
    "input[placeholder*='发票代码']", "input[placeholder*='代码']",
]
# 发票号码
NUM_INPUT_SELECTORS = [
    ".t-form-item__fphm input",
    "#fphm", "input[name='fphm']", "input[id*='fphm']",
    "input[placeholder*='发票号码']", "input[placeholder*='号码']",
]
# 开票日期
DATE_INPUT_SELECTORS = [
    ".t-form-item__kprq input",
    "#kprq", "input[name='kprq']", "input[id*='kprq']",
    "input[placeholder*='开票日期']", "input[placeholder*='日期']",
]
# 最后一位字段（金额/校验码）— 标签会随类型变化
LAST_FIELD_SELECTORS = [
    ".t-form-item__kpje input",
    "#kjje", "input[name='kjje']", "input[id*='kjje']",
    "input[id*='je']", "input[id*='jym']", "input[name*='jym']",
    "input[placeholder*='金额']", "input[placeholder*='校验码']",
    "input[placeholder*='不含税']", "input[placeholder*='价税']",
]
# 查验按钮
SUBMIT_SELECTORS = [
    "button:has-text('查 验')",
    "#check_btn", "button:has-text('查验')", "a:has-text('查验')",
    "input[value='查验']", "button[id*='check']", "button[id*='submit']",
    ".btn:has-text('查验')",
]

# 查验成功/失败的页面标志（结果区）
SUCCESS_HINTS = ["查验结果", "发票信息", "货物或应税劳务", "一致", "查验次数"]
FAILURE_HINTS = ["查无此票", "超过该张发票当天查验次数", "数据不一致", "请于次日", "验证码错误", "验证码"]
STRICT_FAILURE_HINTS = ["验证码错误", "验证码不正确", "验证码失效", "查无此票", "超过该张发票当天查验次数", "数据不一致", "请于次日"]
RISK_PROMPT_HINTS = ["风险事项", "当前正在查验", "是否继续查验"]


def _has_visible_invoice_result(page, fphm: str) -> bool:
    """Return True only when the actual invoice-detail result dialog is visible."""
    try:
        return bool(
            page.evaluate(
                """fphm => {
                    const needle = String(fphm || '').trim();
                    const visible = el => {
                        if (!el || !el.getBoundingClientRect) return false;
                        const style = window.getComputedStyle(el);
                        if (style.display === 'none' || style.visibility === 'hidden' || style.opacity === '0') return false;
                        const r = el.getBoundingClientRect();
                        return r.width > 320 && r.height > 120 && r.bottom > 0 && r.right > 0;
                    };
                    const textOf = el => (el.innerText || el.textContent || '').replace(/\\s+/g, '');
                    const candidates = Array.from(document.querySelectorAll(
                        '.t-dialog, .t-dialog__ctx, .t-dialog__position, .t-dialog__wrap, ' +
                        '.el-dialog, [role="dialog"], [class*="dialog"], [class*="modal"], [class*="popup"], body *'
                    ));
                    return candidates.some(el => {
                        if (!visible(el)) return false;
                        const text = textOf(el);
                        return text.includes('发票详情') &&
                            text.includes('发票号码') &&
                            (!needle || text.includes(needle));
                    });
                }""",
                str(fphm),
            )
        )
    except Exception:
        return False


def _failure_reason(body_text: str) -> str:
    for hint in STRICT_FAILURE_HINTS:
        if hint in body_text:
            return hint
    if "验证码" in body_text and "错误" in body_text:
        return "验证码错误"
    return "未知失败"


def _click_risk_confirmation(page) -> bool:
    """Click the platform's risk-warning confirmation if it appears."""
    try:
        body_text = page.inner_text("body", timeout=1000)
    except Exception:
        return False
    if not any(h in body_text for h in RISK_PROMPT_HINTS):
        return False
    for sel in [
        ".t-dialog button:has-text('确定')",
        ".t-dialog button:has-text('确认')",
        "button:has-text('确定')",
        "button:has-text('确认')",
    ]:
        try:
            el = page.wait_for_selector(sel, timeout=800, state="visible")
            if el:
                el.click()
                page.wait_for_timeout(800)
                return True
        except Exception:
            continue
    return False


def _wait_for_submit_result(page, fphm: str, timeout_ms: int = 20000) -> tuple[bool, str]:
    """Wait until either a real result dialog or a terminal failure is visible."""
    deadline = time.time() + timeout_ms / 1000
    last_text = ""
    while time.time() < deadline:
        if _has_visible_invoice_result(page, fphm):
            try:
                last_text = page.inner_text("body", timeout=1000)
            except Exception:
                pass
            return True, last_text
        if _click_risk_confirmation(page):
            continue
        try:
            last_text = page.inner_text("body", timeout=1000)
        except Exception:
            last_text = ""
        if any(h in last_text for h in STRICT_FAILURE_HINTS):
            return False, last_text
        page.wait_for_timeout(500)
    return _has_visible_invoice_result(page, fphm), last_text


def _fill_element(el, value: str) -> bool:
    """Fill an input, falling back to DOM events for readonly component inputs."""
    try:
        is_readonly = bool(el.evaluate("e => e.readOnly || e.hasAttribute('readonly')"))
    except Exception:
        is_readonly = False
    if not is_readonly:
        try:
            el.fill("")
            el.fill(str(value))
            return True
        except Exception:
            pass
    try:
        el.evaluate(
            """(e, value) => {
                e.removeAttribute('readonly');
                e.value = value;
                e.dispatchEvent(new Event('input', {bubbles: true}));
                e.dispatchEvent(new Event('change', {bubbles: true}));
                e.dispatchEvent(new Event('blur', {bubbles: true}));
            }""",
            str(value),
        )
        return True
    except Exception:
        return False


def _try_fill(page, selectors, value: str, timeout=3000) -> bool:
    """在候选选择器中找到第一个可见输入框并填值。"""
    for sel in selectors:
        try:
            el = page.wait_for_selector(sel, timeout=timeout, state="visible")
            if el and _fill_element(el, value):
                return True
        except Exception:
            continue
    return False


def _try_click(page, selectors, timeout=3000):
    for sel in selectors:
        try:
            el = page.wait_for_selector(sel, timeout=timeout, state="visible")
            if el:
                el.click()
                return True
        except Exception:
            continue
    return False


def _select_date(page, yyyymmdd: str, timeout: int = 5000) -> bool:
    """Select a date through the TDesign date picker so component state updates."""
    digits = re.sub(r"\D", "", str(yyyymmdd))
    if len(digits) != 8:
        return _try_fill(page, DATE_INPUT_SELECTORS, yyyymmdd, timeout=timeout)

    target_year = int(digits[:4])
    target_month = int(digits[4:6])
    target_day = int(digits[6:8])

    try:
        date_input = page.wait_for_selector(DATE_INPUT_SELECTORS[0], timeout=timeout, state="visible")
        date_input.click()
        page.wait_for_selector(".t-date-picker__panel-container", timeout=timeout, state="visible")
    except Exception:
        return _try_fill(page, DATE_INPUT_SELECTORS, digits, timeout=timeout)

    def current_year_month():
        year_raw = page.locator(".t-date-picker__header-controller-year input").first.input_value(timeout=2000)
        month_raw = page.locator(".t-date-picker__header-controller-month input").first.input_value(timeout=2000)
        year_match = re.search(r"\d{4}", year_raw or "")
        month_match = re.search(r"\d{1,2}", month_raw or "")
        if not year_match or not month_match:
            raise RuntimeError("无法读取日期面板年月")
        return int(year_match.group(0)), int(month_match.group(0))

    for _ in range(120):
        year, month = current_year_month()
        delta = (target_year - year) * 12 + (target_month - month)
        if delta == 0:
            break
        selector = ".t-pagination-mini__next" if delta > 0 else ".t-pagination-mini__prev"
        page.locator(selector).first.click()
        page.wait_for_timeout(120)
    else:
        return False

    clicked = page.evaluate(
        """day => {
            const cells = Array.from(document.querySelectorAll(
                '.t-date-picker__panel-container .t-date-picker__cell'
            ));
            for (const cell of cells) {
                const text = (cell.innerText || cell.textContent || '').trim();
                const cls = String(cell.className || '');
                if (text === String(day) && !cls.includes('additional')) {
                    const target = cell.querySelector('.t-date-picker__cell-inner') || cell;
                    target.click();
                    return true;
                }
            }
            return false;
        }""",
        target_day,
    )
    if not clicked:
        return False
    page.wait_for_timeout(500)
    return True


def _select_invoice_type(page, inv_type: str) -> bool:
    """根据发票类型名称选择平台上的发票类型单选/下拉。

    用类型名中的关键字（专票/普通/电子/全电/机动车/货运）匹配。
    """
    keywords = {
        utils.TYPE_SPECIAL: ["专用", "专票", "增值税专用"],
        utils.TYPE_GENERAL: ["普通", "增值税普通"],
        utils.TYPE_ELECTRONIC_GENERAL: ["电子普通", "电子"],
        utils.TYPE_FULL_ELECTRONIC: ["全电", "数电"],
        utils.TYPE_VEHICLE: ["机动车"],
        utils.TYPE_FREIGHT: ["货运", "货物运输"],
    }
    keys = keywords.get(inv_type, [])
    # 先尝试 radio
    for kw in keys:
        for tmpl in TYPE_RADIO_SELECTORS:
            try:
                el = page.query_selector(tmpl.format(kw))
                if el:
                    el.click()
                    return True
            except Exception:
                continue
        # 文本 label
        try:
            el = page.query_selector(f"label:has-text('{kw}')")
            if el:
                el.click()
                return True
        except Exception:
            pass
    # 再尝试 select（下拉框）
    for sel in TYPE_SELECT_SELECTORS:
        try:
            el = page.query_selector(sel)
            if el and el.evaluate("e => e.tagName") == "SELECT":
                # 读取所有 option 的文本，匹配关键词后用其 value 选中
                options = el.eval_on_selector_all(
                    "option",
                    "opts => opts.map(o => ({value: o.value, text: o.textContent || ''}))",
                )
                for kw in keys:
                    for opt in options:
                        if kw in opt.get("text", ""):
                            el.select_option(value=opt["value"])
                            return True
        except Exception:
            continue
    return False


# ──────────────────────────────────────────────────────────────
# 单张查验
# ──────────────────────────────────────────────────────────────
def verify_one(page, inv: Dict, debug: bool = False) -> Dict:
    """在已打开平台的 page 上查验一张发票。返回 {ok, screenshot, note}。"""
    fphm = str(inv.get("发票号码", "")).strip()
    fpdm = str(inv.get("发票代码", "")).strip()
    kprq = normalize_date(inv.get("开票日期", ""))
    kprq_form = re.sub(r"\D", "", kprq)
    inv_type = inv.get("发票类型") or guess_invoice_type(inv)
    rule = TYPE_FIELD_RULES.get(inv_type, TYPE_FIELD_RULES[utils.TYPE_UNKNOWN])
    last_value = get_verify_field(inv)

    if not fphm or not kprq_form:
        return {"ok": False, "screenshot": "", "note": "缺少发票号码或开票日期"}
    if not last_value:
        return {"ok": False, "screenshot": "", "note": f"缺少{rule['last_field_label']}"}

    max_retries = 3
    for attempt in range(1, max_retries + 1):
        try:
            if debug:
                print(f"[查验] {fphm} attempt {attempt}")
            # 0. 打开/刷新平台页面（每次重试都重新加载，确保干净状态）
            try:
                page.goto(PLATFORM_URL, wait_until="domcontentloaded", timeout=30000)
                page.wait_for_load_state("networkidle", timeout=15000)
            except Exception:
                pass

            # 1. 选择发票类型
            _select_invoice_type(page, inv_type)
            page.wait_for_timeout(800)

            # 2. 填发票代码（如需）
            if rule["need_code"] and fpdm:
                if not _try_fill(page, CODE_INPUT_SELECTORS, fpdm):
                    if debug:
                        print(f"[查验] {fphm} 未找到发票代码输入框（可能该类型无需代码）")

            # 3. 填发票号码
            if not _try_fill(page, NUM_INPUT_SELECTORS, fphm):
                raise RuntimeError("未找到发票号码输入框")

            # 4. 填开票日期
            if not _select_date(page, kprq_form):
                raise RuntimeError("未能选择开票日期")

            # 5. 填最后一位字段
            if not _try_fill(page, LAST_FIELD_SELECTORS, last_value):
                raise RuntimeError(f"未找到{rule['last_field_label']}输入框")

            # 6. 过验证码
            try:
                captcha.solve_captcha(page, max_attempts=30, debug=debug)
            except RuntimeError as e:
                # 验证码处理失败，记一次失败截图后重试
                try:
                    shot_mod.take_full_page_screenshot(page, fphm, kprq, success=False, fmt="jpg")
                except Exception:
                    pass
                if attempt == max_retries:
                    return {"ok": False, "screenshot": "", "note": f"验证码失败: {e}"}
                continue

            # 7. 点击查验
            if not _try_click(page, SUBMIT_SELECTORS):
                raise RuntimeError("未找到查验按钮")

            # 8. 等待结果页加载
            try:
                page.wait_for_load_state("networkidle", timeout=20000)
            except Exception:
                pass
            page.wait_for_timeout(1000)

            # 9. 判断结果
            is_success, body_text = _wait_for_submit_result(page, fphm)

            if is_success:
                # 成功 → 整页长截图（成功，自动清理历史失败图）
                path = shot_mod.take_full_page_screenshot(
                    page, fphm, kprq, success=True, fmt="jpg"
                )
                return {
                    "ok": True,
                    "screenshot": os.path.basename(path),
                    "note": "查验成功",
                }
            else:
                # 失败/查无此票 → 失败截图（存 _failed），尝试下一次重试
                try:
                    shot_mod.take_full_page_screenshot(page, fphm, kprq, success=False, fmt="jpg")
                except Exception:
                    pass
                # 提取失败原因
                reason = _failure_reason(body_text)
                if attempt == max_retries:
                    return {"ok": False, "screenshot": "", "note": f"查验失败: {reason}"}
                continue

        except Exception as e:
            if debug:
                print(f"[查验] {fphm} 异常: {e}")
                traceback.print_exc()
            try:
                shot_mod.take_full_page_screenshot(page, fphm, kprq, success=False, fmt="jpg")
            except Exception:
                pass
            if attempt == max_retries:
                return {"ok": False, "screenshot": "", "note": f"异常: {e}"}
            continue

    return {"ok": False, "screenshot": "", "note": "重试耗尽"}


# ──────────────────────────────────────────────────────────────
# 批次执行入口
# ──────────────────────────────────────────────────────────────
def run_batch(
    batch_path: str,
    headless: bool = True,
    min_delay: float = 3.0,
    max_delay: float = 6.0,
    debug: bool = False,
) -> Dict:
    """执行一个批次（一个 Playwright 进程，串行查验批次内发票）。"""
    with open(batch_path, "r", encoding="utf-8") as f:
        batch = json.load(f)
    invoices: List[Dict] = batch.get("invoices", [])
    batch_id = batch.get("batch_id", os.path.basename(batch_path))

    results = {"batch_id": batch_id, "total": len(invoices), "success": 0, "failed": 0, "items": []}
    if not invoices:
        print(f"[批次 {batch_id}] 空批次，跳过")
        return results

    from playwright.sync_api import sync_playwright

    progress = load_progress()

    with sync_playwright() as p:
        browser = p.chromium.launch(headless=headless)
        context = browser.new_context(
            viewport={"width": 1600, "height": 900},
            user_agent=(
                "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                "AppleWebKit/537.36 (KHTML, like Gecko) "
                "Chrome/120.0.0.0 Safari/537.36"
            ),
            locale="zh-CN",
        )
        # 反自动化检测：移除 webdriver 标志
        context.add_init_script(
            "Object.defineProperty(navigator, 'webdriver', {get: () => undefined})"
        )
        page = context.new_page()

        for i, inv in enumerate(invoices, 1):
            fphm = str(inv.get("发票号码", "")).strip()
            if not fphm:
                continue
            # 断点续查：已成功则跳过
            if is_done(progress, fphm):
                results["items"].append({"fphm": fphm, "ok": True, "skipped": True})
                results["success"] += 1
                try:
                    verification_record.refresh_from_project(extra_rows=[inv])
                except Exception:
                    pass
                print(f"[批次 {batch_id}] ({i}/{len(invoices)}) {fphm} 已查验，跳过")
                continue

            print(f"[批次 {batch_id}] ({i}/{len(invoices)}) 查验 {fphm} ...")
            res = verify_one(page, inv, debug=debug)

            if res["ok"]:
                mark_status(progress, fphm, "success", screenshot=res["screenshot"], note=res["note"])
                results["success"] += 1
                # 同步更新 Excel
                try:
                    import build_excel
                    build_excel.update_status(EXCEL_PATH, fphm, "成功", res["screenshot"], res["note"])
                except Exception:
                    pass
                try:
                    verification_record.refresh_from_project(extra_rows=[inv])
                except Exception:
                    pass
                print(f"    → 成功: {res['screenshot']}")
            else:
                mark_status(progress, fphm, "failed", note=res["note"])
                results["failed"] += 1
                try:
                    import build_excel
                    build_excel.update_status(EXCEL_PATH, fphm, "失败", "", res["note"])
                except Exception:
                    pass
                try:
                    verification_record.refresh_from_project(extra_rows=[inv])
                except Exception:
                    pass
                print(f"    → 失败: {res['note']}")

            results["items"].append({"fphm": fphm, "ok": res["ok"], "note": res.get("note", "")})

            # 张间随机延时（防频控），最后一张不延时
            if i < len(invoices):
                d = random_delay(min_delay, max_delay)
                if debug:
                    print(f"    延时 {d:.1f}s")

        context.close()
        browser.close()

    print(f"[批次 {batch_id}] 完成: 成功 {results['success']} / 失败 {results['failed']} / 共 {results['total']}")
    return results


def main():
    ap = argparse.ArgumentParser(description="Playwright 发票查验（支持批次）")
    ap.add_argument("--batch", help="批次 JSON 文件路径")
    ap.add_argument("--single", help="查验单张：发票号码（从 Excel 读取）")
    ap.add_argument("--headed", action="store_true", help="显示浏览器窗口（默认无头）")
    ap.add_argument("--min-delay", type=float, default=3.0, help="张间最小延时(秒)")
    ap.add_argument("--max-delay", type=float, default=6.0, help="张间最大延时(秒)")
    ap.add_argument("--debug", action="store_true", help="打印调试信息")
    args = ap.parse_args()

    if args.batch:
        run_batch(
            args.batch,
            headless=not args.headed,
            min_delay=args.min_delay,
            max_delay=args.max_delay,
            debug=args.debug,
        )
    elif args.single:
        # 从 Excel 读取单张信息
        from openpyxl import load_workbook

        if not os.path.exists(EXCEL_PATH):
            print(f"找不到 {EXCEL_PATH}，请先生成。")
            sys.exit(1)
        wb = load_workbook(EXCEL_PATH)
        ws = wb.active
        headers = [c.value for c in ws[1]]
        idx = {h: i for i, h in enumerate(headers)}
        inv = None
        for row in ws.iter_rows(min_row=2, values_only=True):
            if str(row[idx["发票号码"]]).strip() == args.single:
                inv = {
                    "发票类型": row[idx["发票类型"]],
                    "发票代码": row[idx["发票代码"]],
                    "发票号码": row[idx["发票号码"]],
                    "开票日期": row[idx["开票日期"]],
                    "金额不含税": row[idx["开具金额(不含税)"]],
                    "价税合计含税": row[idx["开具金额(含税)"]],
                    "校验码后6位": row[idx["校验码后6位"]],
                }
                break
        wb.close()
        if not inv:
            print(f"Excel 中未找到发票号码 {args.single}")
            sys.exit(1)
        from playwright.sync_api import sync_playwright

        with sync_playwright() as p:
            browser = p.chromium.launch(headless=not args.headed)
            ctx = browser.new_context(viewport={"width": 1600, "height": 900})
            page = ctx.new_page()
            res = verify_one(page, inv, debug=args.debug)
            progress = load_progress()
            fphm = str(inv.get("发票号码", "")).strip()
            if res.get("ok"):
                mark_status(progress, fphm, "success", screenshot=res.get("screenshot", ""), note=res.get("note", ""))
                try:
                    import build_excel
                    build_excel.update_status(EXCEL_PATH, fphm, "成功", res.get("screenshot", ""), res.get("note", ""))
                except Exception:
                    pass
            else:
                mark_status(progress, fphm, "failed", note=res.get("note", ""))
                try:
                    import build_excel
                    build_excel.update_status(EXCEL_PATH, fphm, "失败", "", res.get("note", ""))
                except Exception:
                    pass
            try:
                verification_record.refresh_from_project(extra_rows=[inv])
            except Exception:
                pass
            print(json.dumps(res, ensure_ascii=False, indent=2))
            ctx.close()
            browser.close()
    else:
        ap.print_help()


if __name__ == "__main__":
    main()
