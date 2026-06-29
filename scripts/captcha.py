# -*- coding: utf-8 -*-
"""
captcha.py — 验证码全自动处理（按用户策略）。

策略：
  循环（最多 max_attempts 次）：
    1. 截取页面验证码图片元素 → 字节流
    2. ddddocr 识别 → 字符串
    3. 判断：
       - 含中文 → 点击刷新换图，继续
       - 长度异常（非 4~5 位）→ 刷新换图，继续
       - 含非字母数字 → 刷新换图，继续
       - 通过 → 回填输入框并返回
  达到上限仍未通过 → 抛出异常由调用方决定是否重试整张发票。

设计要点：
  - 平台验证码约 90×35px、4 色（红/蓝/黑/黄）字母数字；
  - ddddocr 对纯字母数字验证码识别率高，对中文较差 → 故遇含中文的图主动刷新跳过；
  - 刷新通常通过点击验证码图片本身或旁边的刷新图标实现，本模块提供多个候选选择器。
"""
from __future__ import annotations

import io
import re
import time
from typing import Optional


# 验证码图片可能的选择器（平台 DOM 会变动，提供多个候选）
CAPTCHA_IMG_SELECTORS = [
    ".t-form__item:has-text('点击图片刷新') img",
    "form img[src^='data:image']",
    "#yzm_img",
    "img#imgCode",
    "img[src*='yzm']",
    "img[src*='code']",
    "img[src*='getCode']",
    ".captcha img",
    "#captchaImg",
    "img[class*='code']",
    "img[alt*='验证码']",
    "img[onclick*='changeCode']",
    "img[onclick*='change']",
]

# 验证码输入框
CAPTCHA_INPUT_SELECTORS = [
    ".t-form-item__yzm input",
    "#yzm",
    "input[name='yzm']",
    "input[name*='code']",
    "input[name*='Code']",
    "input[placeholder*='验证码']",
    "input[placeholder*='大小写']",
    "#checkCode",
    ".captcha input",
]

# 点击验证码图片自身可触发刷新（常见于该平台）
REFRESH_TRIGGER = "click_image"


def _find_first(page, selectors, timeout=2000):
    """在候选选择器中找到第一个可见元素。"""
    for sel in selectors:
        try:
            el = page.wait_for_selector(sel, timeout=timeout, state="visible")
            if el:
                return el, sel
        except Exception:
            continue
    return None, None


def _is_valid_captcha(text: str) -> bool:
    """合法验证码：4~5 位、纯字母数字、不含中文。"""
    if not text:
        return False
    t = text.strip()
    if len(t) < 4 or len(t) > 5:
        return False
    if re.search(r"[\u4e00-\u9fff]", t):  # 含中文
        return False
    if not re.fullmatch(r"[A-Za-z0-9]+", t):  # 含其它字符
        return False
    return True


def _ocr_bytes(img_bytes: bytes) -> str:
    """用 ddddocr 识别图片字节流。"""
    try:
        import ddddocr  # type: ignore
    except ImportError as e:
        raise RuntimeError("缺少 ddddocr，请运行: pip install ddddocr") from e

    if not hasattr(_ocr_bytes, "_ocr"):
        # beta=False 使用默认模型；show_ad=False 关闭广告日志
        try:
            _ocr_bytes._ocr = ddddocr.DdddOcr(show_ad=False)
        except TypeError:
            _ocr_bytes._ocr = ddddocr.DdddOcr()
    ocr = _ocr_bytes._ocr
    result = ocr.classification(img_bytes)
    return result or ""


def solve_captcha(page, max_attempts: int = 30, debug: bool = False) -> str:
    """自动处理当前页面的验证码，返回识别结果字符串。

    Args:
        page: Playwright Page 对象。
        max_attempts: 最多刷新/识别次数。
        debug: 是否打印调试信息。
    """
    img_el, img_sel = _find_first(page, CAPTCHA_IMG_SELECTORS, timeout=5000)
    if not img_el:
        raise RuntimeError("未找到验证码图片元素（DOM 结构可能已变化）")

    input_el, input_sel = _find_first(page, CAPTCHA_INPUT_SELECTORS, timeout=5000)
    if not input_el:
        raise RuntimeError("未找到验证码输入框元素")

    for attempt in range(1, max_attempts + 1):
        # 1) 取当前验证码图字节
        try:
            img_bytes = img_el.screenshot()
        except Exception as e:
            if debug:
                print(f"[验证码] 截取失败(attempt {attempt}): {e}")
            time.sleep(0.5)
            # 重新定位
            img_el, img_sel = _find_first(page, CAPTCHA_IMG_SELECTORS, timeout=3000)
            if not img_el:
                raise RuntimeError("验证码图片元素丢失")
            continue

        # 2) OCR 识别
        try:
            text = _ocr_bytes(img_bytes)
        except RuntimeError:
            raise
        except Exception as e:
            if debug:
                print(f"[验证码] OCR异常(attempt {attempt}): {e}")
            time.sleep(0.5)
            continue

        if debug:
            print(f"[验证码] attempt {attempt}: 识别='{text}'")

        # 3) 判断合法性
        if _is_valid_captcha(text):
            # 回填输入框
            try:
                input_el.fill("")
                input_el.fill(text)
            except Exception:
                input_el, input_sel = _find_first(page, CAPTCHA_INPUT_SELECTORS, timeout=3000)
                if input_el:
                    input_el.fill(text)
            return text

        # 4) 不合法（含中文/长度异常/含特殊字符）→ 刷新换图
        _refresh_captcha(page, img_el, debug=debug)
        time.sleep(0.6)
        # 刷新后重新定位元素（src 可能变化但元素句柄一般仍有效）
        img_el2, _ = _find_first(page, CAPTCHA_IMG_SELECTORS, timeout=3000)
        if img_el2:
            img_el = img_el2

    raise RuntimeError(f"验证码处理达到上限({max_attempts}次)仍未通过")


def _refresh_captcha(page, img_el, debug: bool = False) -> None:
    """刷新验证码图片。优先点击图片自身，失败则尝试刷新按钮。"""
    # 方式1：点击图片自身触发刷新（本平台常见）
    try:
        img_el.click()
        return
    except Exception:
        pass
    # 方式2：寻找刷新按钮/图标
    refresh_selectors = [
        "img[onclick*='changeCode']",
        "img[onclick*='change']",
        "a[onclick*='changeCode']",
        ".refresh",
        "#refresh",
        "button[onclick*='code']",
    ]
    for sel in refresh_selectors:
        try:
            el = page.query_selector(sel)
            if el:
                el.click()
                return
        except Exception:
            continue
    if debug:
        print("[验证码] 未找到刷新按钮，尝试重新加载验证码图")
    # 方式3：模拟鼠标点击图片中心（兜底）
    try:
        box = img_el.bounding_box()
        if box:
            page.mouse.click(box["x"] + box["width"] / 2, box["y"] + box["height"] / 2)
    except Exception:
        pass


if __name__ == "__main__":
    # 自检：测试 _is_valid_captcha
    assert _is_valid_captcha("a3Bc") is True
    assert _is_valid_captcha("中文") is False
    assert _is_valid_captcha("abc") is False  # 太短
    assert _is_valid_captcha("a3Bc中") is False
    assert _is_valid_captcha("a-bc") is False
    print("captcha.py self-check OK")
