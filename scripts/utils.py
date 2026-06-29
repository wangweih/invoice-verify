# -*- coding: utf-8 -*-
"""
utils.py — 发票查验通用工具集

提供：发票类型判定、日期/金额格式化、断点续查进度读写、
失败截图清理等被多个脚本复用的基础函数。

约定：本目录所有脚本均通过 sys.path.insert 引入本模块，禁止用相对导入。
"""
from __future__ import annotations

import glob
import json
import os
import re
import shutil
import time
from datetime import datetime
from typing import Dict, List, Optional


# ──────────────────────────────────────────────────────────────
# 项目根目录（scripts 的上三级：scripts → invoice-verify → skills → .agents → 项目根）
# 由于跨平台可能改变，采用向上查找策略定位项目根。
# ──────────────────────────────────────────────────────────────
def _walk_for_project_root(start: str) -> Optional[str]:
    """从 start 向上查找发票项目根目录。"""
    cur = os.path.abspath(start)
    for _ in range(8):
        if os.path.isdir(os.path.join(cur, "发票文件")) or os.path.isdir(
            os.path.join(cur, ".agents")
        ):
            return cur
        parent = os.path.dirname(cur)
        if parent == cur:
            break
        cur = parent
    return None


def find_project_root() -> str:
    """定位发票项目根目录。

    优先级：
    1. `INVOICE_VERIFY_PROJECT_ROOT` 环境变量；
    2. 当前工作目录及其父目录；
    3. skill 脚本目录及其父目录；
    4. 当前工作目录兜底。

    这样同一个全局安装的 Codex skill 可以复用于多个发票项目。
    """
    env_root = os.environ.get("INVOICE_VERIFY_PROJECT_ROOT", "").strip()
    if env_root:
        return os.path.abspath(env_root)

    cwd_root = _walk_for_project_root(os.getcwd())
    if cwd_root:
        return cwd_root

    here = os.path.dirname(os.path.abspath(__file__))
    script_root = _walk_for_project_root(here)
    if script_root:
        return script_root

    return os.getcwd()


PROJECT_ROOT = find_project_root()

INPUT_DIR = os.path.join(PROJECT_ROOT, "发票文件")
EXCEL_PATH = os.path.join(PROJECT_ROOT, "发票信息.xlsx")
VERIFY_RECORD_PATH = os.path.join(PROJECT_ROOT, "发票查验记录.xlsx")
SCREENSHOT_DIR = os.path.join(PROJECT_ROOT, "查验截图")
FAILED_DIR = os.path.join(SCREENSHOT_DIR, "_failed")
BATCHES_DIR = os.path.join(PROJECT_ROOT, "_batches")
PROGRESS_PATH = os.path.join(PROJECT_ROOT, "查验进度.json")

# 平台 URL
PLATFORM_URL = "https://inv-veri.chinatax.gov.cn/fpcygzfw/national-invoice-check"


def ensure_dirs() -> None:
    """确保运行所需的输出目录存在。"""
    for d in (INPUT_DIR, SCREENSHOT_DIR, FAILED_DIR, BATCHES_DIR):
        os.makedirs(d, exist_ok=True)


# ──────────────────────────────────────────────────────────────
# 发票类型判定
# ──────────────────────────────────────────────────────────────
# 类型常量
TYPE_FULL_ELECTRONIC = "全电发票(数电票)"      # 20 位号码，无发票代码，用价税合计(含税)
TYPE_SPECIAL = "增值税专用发票"                # 用金额(不含税)
TYPE_GENERAL = "增值税普通发票"                # 用校验码后6位
TYPE_ELECTRONIC_GENERAL = "增值税电子普通发票"  # 用校验码后6位
TYPE_ROLL = "增值税普通发票(卷式)"             # 用校验码后6位
TYPE_VEHICLE = "机动车销售统一发票"            # 用金额
TYPE_FREIGHT = "货物运输业增值税专用发票"      # 用金额
TYPE_UNKNOWN = "未知类型"


def guess_invoice_type(invoice: Dict) -> str:
    """根据发票号码位数、是否有发票代码、解析得到的票面线索判定类型。

    数电票：发票号码 20 位 且 无发票代码。
    其余优先采用解析阶段识别到的 type 提示。
    """
    fphm = str(invoice.get("发票号码", "")).strip()
    fpdm = str(invoice.get("发票代码", "")).strip()
    hint = str(invoice.get("类型提示", "")).strip()

    if len(fphm) == 20 and not fpdm:
        return TYPE_FULL_ELECTRONIC
    if hint:
        # 解析阶段可能给出更精确的类型名
        return hint
    if fpdm:
        # 有发票代码的非数电票：默认按专票处理（后续可人工在 Excel 修正）
        return TYPE_SPECIAL
    return TYPE_UNKNOWN


# 不同发票类型 → 查验所需「最后一位字段」及「是否需要发票代码」
# 参考 references/field_mapping.md
TYPE_FIELD_RULES: Dict[str, Dict] = {
    TYPE_FULL_ELECTRONIC: {
        "need_code": False,
        "last_field_key": "价税合计含税",
        "last_field_label": "开具金额(含税)",
    },
    TYPE_SPECIAL: {
        "need_code": True,
        "last_field_key": "金额不含税",
        "last_field_label": "开具金额(不含税)",
    },
    TYPE_VEHICLE: {
        "need_code": True,
        "last_field_key": "金额不含税",
        "last_field_label": "开具金额",
    },
    TYPE_FREIGHT: {
        "need_code": True,
        "last_field_key": "金额不含税",
        "last_field_label": "开具金额",
    },
    TYPE_GENERAL: {
        "need_code": True,
        "last_field_key": "校验码后6位",
        "last_field_label": "校验码",
    },
    TYPE_ELECTRONIC_GENERAL: {
        "need_code": True,
        "last_field_key": "校验码后6位",
        "last_field_label": "校验码",
    },
    TYPE_ROLL: {
        "need_code": True,
        "last_field_key": "校验码后6位",
        "last_field_label": "校验码",
    },
    TYPE_UNKNOWN: {
        "need_code": True,
        "last_field_key": "金额不含税",
        "last_field_label": "开具金额(不含税)",
    },
}


def get_verify_field(invoice: Dict) -> Optional[str]:
    """根据发票类型，返回该发票查验所需的「最后一位字段」值（字符串）。"""
    rule = TYPE_FIELD_RULES.get(invoice.get("发票类型", TYPE_UNKNOWN), TYPE_FIELD_RULES[TYPE_UNKNOWN])
    key = rule["last_field_key"]
    val = invoice.get(key)
    if val is None or str(val).strip() == "":
        return None
    return str(val).strip()


# ──────────────────────────────────────────────────────────────
# 日期 / 金额 格式化
# ──────────────────────────────────────────────────────────────
def normalize_date(raw: str) -> str:
    """把各种日期格式归一化为 YYYY-MM-DD（供平台填表）。

    支持：'2024年01月02日' / '20240102' / '2024/01/02' / '2024.01.02' / '2024-1-2'
    """
    if not raw:
        return ""
    s = str(raw).strip()
    digits = re.sub(r"\D", "", s)
    if len(digits) == 8:
        return f"{digits[0:4]}-{digits[4:6]}-{digits[6:8]}"
    if len(digits) >= 8:
        return f"{digits[0:4]}-{digits[4:6]}-{digits[6:8]}"
    # 兜底：尝试解析
    for fmt in ("%Y年%m月%d日", "%Y-%m-%d", "%Y/%m/%d", "%Y.%m.%d"):
        try:
            return datetime.strptime(s, fmt).strftime("%Y-%m-%d")
        except ValueError:
            continue
    return s


def date_to_yymmdd(date_str: str) -> str:
    """归一化日期 → YYMMDD（用于截图文件名）。"""
    norm = normalize_date(date_str)
    digits = re.sub(r"\D", "", norm)
    if len(digits) == 8:
        return digits[2:8]  # 取后 6 位 YYMMDD
    return digits[-6:] if len(digits) >= 6 else digits


def parse_amount(raw) -> Optional[str]:
    """从金额字符串中提取数字（含小数），保留两位小数。
    例：'￥1,234.56' → '1234.56'；'1234.5' → '1234.50'。
    """
    if raw is None:
        return None
    s = str(raw).strip()
    if not s:
        return None
    m = re.search(r"\d[\d,]*\.?\d*", s)
    if not m:
        return None
    num = m.group(0).replace(",", "")
    try:
        return f"{float(num):.2f}"
    except ValueError:
        return None


def take_checkcode_last6(raw: str) -> Optional[str]:
    """从完整校验码中取后 6 位（普票/电子普票查验用）。"""
    if not raw:
        return None
    digits = re.sub(r"\D", "", str(raw))
    if len(digits) >= 6:
        return digits[-6:]
    return None


# ──────────────────────────────────────────────────────────────
# 截图文件名 / 失败截图清理
# ──────────────────────────────────────────────────────────────
def screenshot_filename(fphm: str, date_str: str, ext: str = "jpg") -> str:
    """成功截图文件名：发票号码_YYMMDD.ext"""
    yymmdd = date_to_yymmdd(date_str) or "000000"
    safe_fphm = re.sub(r"[^\w\-]", "_", str(fphm)) or "unknown"
    return f"{safe_fphm}_{yymmdd}.{ext.lstrip('.')}"


def screenshot_completeness(width: int, height: int) -> str:
    """Return whether a result screenshot is complete enough for handoff.

    Some simple single-page invoice detail dialogs are complete at about
    1600x1348. Older viewport-only short captures were about 1600x1052.
    """
    if width >= 1200 and height >= 1300:
        return "长截图"
    return "需复核"


def success_screenshot_path(fphm: str, date_str: str, ext: str = "jpg") -> str:
    return os.path.join(SCREENSHOT_DIR, screenshot_filename(fphm, date_str, ext))


def failed_screenshot_path(fphm: str, ext: str = "jpg") -> str:
    """失败截图路径：_failed/发票号码_fail_时间戳.ext"""
    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    safe_fphm = re.sub(r"[^\w\-]", "_", str(fphm)) or "unknown"
    return os.path.join(FAILED_DIR, f"{safe_fphm}_fail_{ts}.{ext.lstrip('.')}")


def clean_failed_screenshots(fphm: str) -> int:
    """删除某发票号码在 _failed/ 下的全部历史失败截图，返回删除数量。"""
    if not os.path.isdir(FAILED_DIR):
        return 0
    safe_fphm = re.sub(r"[^\w\-]", "_", str(fphm)) or "unknown"
    pattern = os.path.join(FAILED_DIR, f"{safe_fphm}_fail_*")
    n = 0
    for f in glob.glob(pattern):
        try:
            os.remove(f)
            n += 1
        except OSError:
            pass
    return n


def purge_all_failed_for_successes(success_fphms: List[str]) -> int:
    """全流程终检：对最终已成功的发票号码，清除其残留失败截图。"""
    total = 0
    for fphm in success_fphms:
        total += clean_failed_screenshots(fphm)
    return total


def remove_empty_failed_dir() -> None:
    """若 _failed 目录为空则删除（保持输出整洁）。"""
    if os.path.isdir(FAILED_DIR) and not os.listdir(FAILED_DIR):
        try:
            os.rmdir(FAILED_DIR)
        except OSError:
            pass


# ──────────────────────────────────────────────────────────────
# 进度文件（断点续查）
# ──────────────────────────────────────────────────────────────
def load_progress() -> Dict:
    if os.path.exists(PROGRESS_PATH):
        try:
            with open(PROGRESS_PATH, "r", encoding="utf-8") as f:
                return json.load(f)
        except (json.JSONDecodeError, OSError):
            pass
    return {"invoices": {}}


def save_progress(progress: Dict) -> None:
    os.makedirs(os.path.dirname(PROGRESS_PATH), exist_ok=True)
    progress["_updated"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    tmp = PROGRESS_PATH + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(progress, f, ensure_ascii=False, indent=2)
    shutil.move(tmp, PROGRESS_PATH)


def mark_status(progress: Dict, fphm: str, status: str, **extra) -> None:
    """更新某发票的查验状态。status: success/failed/skipped/pending/need_manual。"""
    rec = progress.setdefault("invoices", {}).setdefault(str(fphm), {})
    rec["status"] = status
    rec["updated"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    rec["attempts"] = rec.get("attempts", 0) + (1 if status in ("success", "failed") else 0)
    rec.update(extra)
    save_progress(progress)


def is_done(progress: Dict, fphm: str) -> bool:
    """该发票是否已成功（断点续查时跳过）。"""
    return progress.get("invoices", {}).get(str(fphm), {}).get("status") == "success"


# ──────────────────────────────────────────────────────────────
# 杂项
# ──────────────────────────────────────────────────────────────
def has_chinese(text: str) -> bool:
    """判断字符串是否含中文字符（用于跳过含中文的验证码）。"""
    if not text:
        return False
    return bool(re.search(r"[\u4e00-\u9fff]", text))


def random_delay(lo: float = 3.0, hi: float = 6.0) -> float:
    """随机延时（防频控），返回实际延时秒数。"""
    import random

    secs = random.uniform(lo, hi)
    time.sleep(secs)
    return secs


if __name__ == "__main__":
    # 自检
    ensure_dirs()
    print("PROJECT_ROOT =", PROJECT_ROOT)
    print("normalize_date('2024年01月02日') =", normalize_date("2024年01月02日"))
    print("date_to_yymmdd('2024-01-02') =", date_to_yymmdd("2024-01-02"))
    print("parse_amount('￥1,234.56') =", parse_amount("￥1,234.56"))
    print("take_checkcode_last6('12345678901234567890') =", take_checkcode_last6("12345678901234567890"))
    print("has_chinese('abc中文') =", has_chinese("abc中文"))
    print("screenshot_filename('24112000000000012345','2024-11-20') =", screenshot_filename("24112000000000012345", "2024-11-20"))
    print("self-check OK")
