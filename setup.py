# -*- coding: utf-8 -*-
"""
setup.py — 依赖检测与安装引导。

检测并安装本 skill 所需的全部 Python 依赖，以及 Playwright 的 Chromium 内核。
建议使用国内 pip 源加速。

用法：
  python setup.py            # 检测 + 自动安装缺失依赖
  python setup.py --check    # 仅检测，不安装
"""
from __future__ import annotations

import argparse
import subprocess
import sys

# 依赖清单： (import名, pip包名)
PIP_DEPS = [
    ("playwright", "playwright"),
    ("pdfplumber", "pdfplumber"),
    ("pikepdf", "pikepdf"),
    ("openpyxl", "openpyxl"),
    ("ddddocr", "ddddocr"),
    ("lxml", "lxml"),
]

OPTIONAL_DEPS = [
    ("pypdf", "pypdf"),   # PyPDF2 的后继，用于内嵌 XML 兜底
]


def _have(mod: str) -> bool:
    try:
        __import__(mod)
        return True
    except ImportError:
        return False


def _pip_install(pkgs, china_mirror: bool = True):
    cmd = [sys.executable, "-m", "pip", "install", "--upgrade"]
    if china_mirror:
        cmd += ["-i", "https://pypi.tuna.tsinghua.edu.cn/simple"]
    cmd += pkgs
    print("运行:", " ".join(cmd))
    subprocess.check_call(cmd)


def main():
    ap = argparse.ArgumentParser(description="invoice-verify 依赖安装")
    ap.add_argument("--check", action="store_true", help="仅检测不安装")
    ap.add_argument("--no-mirror", action="store_true", help="不使用国内镜像")
    args = ap.parse_args()

    print("== 依赖检测 ==")
    missing = []
    for mod, pkg in PIP_DEPS:
        ok = _have(mod)
        print(f"  [{'OK' if ok else 'MISSING'}] {mod}")
        if not ok:
            missing.append(pkg)

    print("\n== 可选依赖 ==")
    opt_missing = []
    for mod, pkg in OPTIONAL_DEPS:
        ok = _have(mod)
        print(f"  [{'OK' if ok else 'MISSING'}] {mod} (可选)")
        if not ok:
            opt_missing.append(pkg)

    if args.check:
        if missing:
            print("\n缺失依赖，请安装：")
            print(f"  pip install {' '.join(missing)}")
        else:
            print("\n核心依赖齐全。")
        return

    if missing:
        print("\n== 安装缺失核心依赖 ==")
        _pip_install(missing, china_mirror=not args.no_mirror)
    else:
        print("\n核心依赖齐全。")

    if opt_missing:
        print("\n== 安装可选依赖（建议）==")
        try:
            _pip_install(opt_missing, china_mirror=not args.no_mirror)
        except subprocess.CalledProcessError:
            print("  可选依赖安装失败，可忽略（仅影响数电票 PDF 内嵌 XML 兜底解析）")

    # Playwright Chromium
    print("\n== Playwright Chromium 浏览器内核 ==")
    try:
        from playwright.sync_api import sync_playwright  # noqa: F401

        print("  安装 Chromium（约 150MB）...")
        cmd = [sys.executable, "-m", "playwright", "install", "chromium"]
        subprocess.check_call(cmd)
    except subprocess.CalledProcessError:
        print("  WARN: Chromium 安装失败，请手动运行: python -m playwright install chromium")
    except ImportError:
        print("  WARN: playwright 未安装，无法装 Chromium")

    print("\n== 完成 ==")
    print("运行自检：")
    print("  python scripts/utils.py")


if __name__ == "__main__":
    main()
