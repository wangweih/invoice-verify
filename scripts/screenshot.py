# -*- coding: utf-8 -*-
"""
screenshot.py — 整页长截图 + 失败截图清理。

要点：
  - 宽度默认 1600（可 --width），初始视口高度 900 仅供首次渲染；
  - 使用 Playwright page.screenshot(full_page=True) 截取整个竖向完整内容，
    高度自适应（含发票全部明细行）；
  - 默认 jpg（可 --format png）；
  - 成功截图存 查验截图/发票号码_YYMMDD.ext；
  - 失败截图存 查验截图/_failed/发票号码_fail_时间戳.ext（不污染主目录）；
  - 成功前清理该发票号码的历史失败截图。
"""
from __future__ import annotations

import os
import sys
from typing import Optional

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import utils  # noqa: E402
from utils import (  # noqa: E402
    SCREENSHOT_DIR,
    FAILED_DIR,
    screenshot_filename,
    success_screenshot_path,
    failed_screenshot_path,
    clean_failed_screenshots,
)


def _prepare_invoice_modal_longshot(page, width: int) -> Optional[dict]:
    """Expand the visible invoice-result dialog before a full-page screenshot.

    The verification platform renders the invoice detail in a fixed-height modal
    with its own scroll container. Playwright's full_page screenshot only follows
    the document scroll, so the modal body must be temporarily expanded first.
    """
    try:
        return page.evaluate(
            """width => {
                const visible = el => {
                    if (!el || !el.getBoundingClientRect) return false;
                    const style = window.getComputedStyle(el);
                    if (style.display === 'none' || style.visibility === 'hidden' || style.opacity === '0') return false;
                    const r = el.getBoundingClientRect();
                    return r.width > 320 && r.height > 120 && r.bottom > 0 && r.right > 0;
                };
                const hasResultText = el => {
                    const text = (el.innerText || el.textContent || '').replace(/\\s+/g, '');
                    return text.includes('发票详情') &&
                        (text.includes('发票号码') || text.includes('查验次数') || text.includes('发票代码'));
                };
                const selectors = [
                    '.t-dialog', '.t-dialog__ctx', '.t-dialog__position', '.t-dialog__wrap',
                    '.el-dialog', '[role="dialog"]', '[class*="dialog"]', '[class*="modal"]',
                    '[class*="popup"]'
                ];
                const pool = [];
                for (const sel of selectors) {
                    document.querySelectorAll(sel).forEach(el => {
                        if (visible(el) && hasResultText(el)) pool.push(el);
                    });
                }
                if (!pool.length) {
                    document.querySelectorAll('body *').forEach(el => {
                        if (visible(el) && hasResultText(el)) pool.push(el);
                    });
                }
                if (!pool.length) return {ok: false, reason: 'invoice dialog not found'};

                pool.sort((a, b) => {
                    const ar = a.getBoundingClientRect();
                    const br = b.getBoundingClientRect();
                    const as = (a.className || '').toString();
                    const bs = (b.className || '').toString();
                    const aBonus = /dialog|modal|popup/i.test(as) ? 100000000 : 0;
                    const bBonus = /dialog|modal|popup/i.test(bs) ? 100000000 : 0;
                    return (bBonus + br.width * br.height) - (aBonus + ar.width * ar.height);
                });
                const root = pool[0];
                const rootRect = root.getBoundingClientRect();

                document.documentElement.style.overflow = 'visible';
                document.body.style.overflow = 'visible';
                document.body.style.minWidth = `${width}px`;

                const ancestors = [];
                let node = root;
                while (node && node !== document.body && node !== document.documentElement) {
                    ancestors.push(node);
                    node = node.parentElement;
                }
                ancestors.forEach(el => {
                    el.style.maxHeight = 'none';
                    el.style.overflow = 'visible';
                });

                root.style.position = 'absolute';
                root.style.left = `${Math.max(0, rootRect.left)}px`;
                root.style.top = `${Math.max(20, rootRect.top)}px`;
                root.style.width = `${rootRect.width}px`;
                root.style.height = 'auto';
                root.style.maxHeight = 'none';
                root.style.overflow = 'visible';
                root.style.transform = 'none';
                root.style.zIndex = '2147483647';

                let expanded = 0;
                root.querySelectorAll('*').forEach(el => {
                    if (!el.getBoundingClientRect) return;
                    const r = el.getBoundingClientRect();
                    const scrollHeight = el.scrollHeight || 0;
                    const clientHeight = el.clientHeight || 0;
                    if (scrollHeight > clientHeight + 12 && r.width > 250 && clientHeight > 80) {
                        el.scrollTop = 0;
                        el.style.height = `${scrollHeight}px`;
                        el.style.maxHeight = 'none';
                        el.style.overflow = 'visible';
                        expanded += 1;
                    }
                });

                root.querySelectorAll('[style*="position: sticky"], [style*="position:fixed"]').forEach(el => {
                    if (!root.contains(el)) return;
                    el.style.position = 'static';
                });

                window.scrollTo(0, 0);
                const finalRect = root.getBoundingClientRect();
                const pageHeight = Math.ceil(finalRect.top + finalRect.height + 80);
                document.documentElement.style.minHeight = `${pageHeight}px`;
                document.body.style.minHeight = `${pageHeight}px`;
                return {
                    ok: true,
                    dialogHeight: Math.ceil(finalRect.height),
                    pageHeight,
                    expandedScrollContainers: expanded,
                    className: (root.className || '').toString()
                };
            }""",
            int(width),
        )
    except Exception:
        return None


def take_full_page_screenshot(
    page,
    fphm: str,
    date_str: str,
    success: bool = True,
    fmt: str = "jpg",
    width: int = 1600,
) -> str:
    """截取整页长图。

    Args:
        page: Playwright Page。
        fphm: 发票号码。
        date_str: 开票日期（用于文件名）。
        success: True=成功截图(存主目录，先清理历史失败图)；False=失败截图(存 _failed)。
        fmt: 图片格式 jpg/png。
        width: 视口宽度（影响渲染，高度由 full_page 决定）。

    Returns:
        保存的文件绝对路径。
    """
    # 设置视口宽度，初始高度 900（实际截图高度由 full_page 决定）
    try:
        page.set_viewport_size({"width": int(width), "height": 900})
    except Exception:
        pass

    # 等待页面渲染稳定
    try:
        page.wait_for_load_state("networkidle", timeout=8000)
    except Exception:
        pass

    if success:
        _prepare_invoice_modal_longshot(page, width)
        try:
            page.wait_for_timeout(300)
        except Exception:
            pass

    if success:
        # 成功：先清理该发票号码历史失败截图，再保存主目录
        clean_failed_screenshots(fphm)
        path = success_screenshot_path(fphm, date_str, fmt)
    else:
        path = failed_screenshot_path(fphm, fmt)

    os.makedirs(os.path.dirname(path), exist_ok=True)

    # Playwright screenshot type uses "jpeg" while the common file extension is "jpg".
    screenshot_type = "jpeg" if fmt.lower().lstrip(".") in ("jpg", "jpeg") else "png"
    page.screenshot(path=path, full_page=True, type=screenshot_type)
    return path


def final_cleanup(success_fphms) -> int:
    """全流程终检：清除所有最终已成功发票号码的残留失败截图。

    若 _failed 为空则删除该目录。返回清除数量。
    """
    n = utils.purge_all_failed_for_successes(list(success_fphms))
    utils.remove_empty_failed_dir()
    return n


def main():
    import argparse

    ap = argparse.ArgumentParser(description="清理失败截图 / 终检")
    ap.add_argument("--clean-failed", metavar="FPHM", help="清理指定发票号码的失败截图")
    ap.add_argument("--final-cleanup", action="store_true", help="终检：清理所有 _failed 残留")
    args = ap.parse_args()

    if args.clean_failed:
        n = clean_failed_screenshots(args.clean_failed)
        print(f"已清理 {args.clean_failed} 的 {n} 张失败截图")
    elif args.final_cleanup:
        # 扫描进度文件中所有成功的发票号码
        progress = utils.load_progress()
        success = [
            fphm
            for fphm, rec in progress.get("invoices", {}).items()
            if rec.get("status") == "success"
        ]
        n = final_cleanup(success)
        print(f"终检完成，清理 {n} 张残留失败截图")


if __name__ == "__main__":
    main()
