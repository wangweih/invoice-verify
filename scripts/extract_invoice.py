# -*- coding: utf-8 -*-
"""
extract_invoice.py — 解析单张 PDF / OFD 发票，输出结构化信息 dict。

解析策略（优先级）：
  1. PDF：
     a. 先尝试提取内嵌 XML 附件（数电票常见，pikepdf / PyPDF2）→ 字段最准；
     b. 无附件时用 pdfplumber 文本解析，按标签定位关键字段；
     c. 文本极少（疑似扫描件）→ 标记 need_manual。
  2. OFD：本质是 ZIP，解压取 Doc_*/Pages/Page_*/Content.xml，lxml 解析。

输出字段（统一）：
  发票类型 / 发票代码 / 发票号码 / 开票日期 / 金额不含税 / 价税合计含税 /
  校验码 / 购买方 / 销售方 / 来源文件 / 类型提示 / parse_status / parse_note

用法：
  python extract_invoice.py <file1> [file2 ...]            # 打印 JSON
  python extract_invoice.py --dir 发票文件                  # 解析整个目录
"""
from __future__ import annotations

import argparse
import json
import os
import re
import sys
import zipfile
from typing import Dict, List, Optional

# 引入同目录 utils
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import utils  # noqa: E402
from utils import (  # noqa: E402
    parse_amount,
    take_checkcode_last6,
    guess_invoice_type,
    TYPE_FULL_ELECTRONIC,
)


# ──────────────────────────────────────────────────────────────
# OFD 解析
# ──────────────────────────────────────────────────────────────
def _ofd_all_xml(zf: zipfile.ZipFile) -> str:
    """拼接 OFD 内所有 Content.xml 文本（发票文字以 TextObject 形式分布）。"""
    parts = []
    for name in zf.namelist():
        if name.lower().endswith(".xml") and ("content" in name.lower() or "page" in name.lower()):
            try:
                data = zf.read(name)
                # OFD 常为 UTF-8/GB18030
                try:
                    parts.append(data.decode("utf-8"))
                except UnicodeDecodeError:
                    parts.append(data.decode("gb18030", errors="ignore"))
            except (zipfile.BadZipFile, KeyError):
                pass
    return "\n".join(parts)


def _strip_tags(xml_text: str) -> str:
    """粗略去标签，把 TextObject 的文字拼成纯文本（用于正则提取）。"""
    # 先去掉 CDATA/注释
    text = re.sub(r"<!--.*?-->", "", xml_text, flags=re.S)
    # 提取所有 <TextObject>...</TextObject> 的文本，按文档顺序
    fragments = re.findall(r"<TextObject[^>]*>(.*?)</TextObject>", text, flags=re.S | re.I)
    if fragments:
        # 去嵌套标签
        cleaned = [re.sub(r"<[^>]+>", "", f) for f in fragments]
        return " ".join(cleaned)
    # 兜底：全部去标签
    return re.sub(r"<[^>]+>", " ", text)


def extract_ofd(path: str) -> Dict:
    info = _blank_info(path)
    try:
        with zipfile.ZipFile(path, "r") as zf:
            xml_text = _ofd_all_xml(zf)
    except (zipfile.BadZipFile, OSError) as e:
        info["parse_status"] = "error"
        info["parse_note"] = f"OFD 读取失败: {e}"
        return info

    text = _strip_tags(xml_text)
    _fill_from_text(text, info)
    if info["parse_status"] == "ok" and not info["发票号码"]:
        info["parse_status"] = "need_manual"
        info["parse_note"] = "OFD 解析后未能定位关键字段"
    return info


# ──────────────────────────────────────────────────────────────
# PDF 解析
# ──────────────────────────────────────────────────────────────
def _extract_embedded_xml_pdf(path: str) -> Optional[str]:
    """尝试提取 PDF 内嵌的发票 XML（数电票）。返回 XML 文本或 None。"""
    # 1) pikepdf（推荐，能拿到 embedded file 附件）
    try:
        import pikepdf  # type: ignore

        pdf = pikepdf.open(path)
        # 数电票常把 original.xml 作为附件嵌入
        root = pdf.Root
        names = root.get("/Names", {})
        ef = names.get("/EmbeddedFiles", {})
        if ef:
            names_tree = ef.get("/Names", [])
            # names_tree 形如 [name1, dict1, name2, dict2, ...]
            for i in range(0, len(names_tree) - 1, 2):
                spec = names_tree[i + 1]
                ef2 = spec.get("/EF", {})
                for stream_key in ("/F", "/UF"):
                    if stream_key in ef2:
                        try:
                            data = bytes(ef2[stream_key].read_bytes())
                            decoded = data.decode("utf-8", errors="ignore")
                            if "<" in decoded and "发票" in decoded or "FP_HM" in decoded or "Invoice" in decoded:
                                return decoded
                        except Exception:
                            pass
        pdf.close()
    except Exception:
        pass

    # 2) PyPDF2 / pypdf 附件
    try:
        try:
            from pypdf import PdfReader  # type: ignore
        except ImportError:
            from PyPDF2 import PdfReader  # type: ignore
        reader = PdfReader(path)
        for name in getattr(reader, "attachments", {}).keys():
            try:
                data = reader.attachments[name]
                if data:
                    decoded = data[0].decode("utf-8", errors="ignore") if isinstance(data[0], bytes) else str(data[0])
                    if "FP_HM" in decoded or "发票" in decoded:
                        return decoded
            except Exception:
                pass
    except Exception:
        pass
    return None


def extract_pdf(path: str) -> Dict:
    info = _blank_info(path)

    # 1) 优先内嵌 XML
    xml = _extract_embedded_xml_pdf(path)
    if xml:
        _fill_from_xml(xml, info)
        if info["发票号码"]:
            info["parse_status"] = "ok"
            info["parse_note"] = "via embedded XML"
            return info

    # 2) pdfplumber 文本解析
    try:
        import pdfplumber  # type: ignore

        text_parts: List[str] = []
        with pdfplumber.open(path) as pdf:
            for page in pdf.pages:
                t = page.extract_text() or ""
                text_parts.append(t)
                # 顺便尝试表格提取（金额常在表格中）
                for tbl in (page.extract_tables() or []):
                    for row in tbl:
                        text_parts.append(" ".join(str(c) if c else "" for c in row))
        text = "\n".join(text_parts)
    except ImportError:
        info["parse_status"] = "error"
        info["parse_note"] = "缺少 pdfplumber，无法解析 PDF"
        return info
    except Exception as e:
        info["parse_status"] = "error"
        info["parse_note"] = f"PDF 打开失败: {e}"
        return info

    # 疑似扫描件：文本过少
    if len(re.sub(r"\s", "", text)) < 30:
        info["parse_status"] = "need_manual"
        info["parse_note"] = "疑似扫描件/纯图片，无文本层，需人工或 OCR"
        return info

    _fill_from_text(text, info)
    if not info["发票号码"]:
        info["parse_status"] = "need_manual"
        info["parse_note"] = "文本解析未定位到发票号码"
    else:
        info["parse_status"] = "ok"
        info["parse_note"] = "via pdfplumber text"
    return info


# ──────────────────────────────────────────────────────────────
# 公共：从文本/标签抽取字段
# ──────────────────────────────────────────────────────────────
def _blank_info(path: str) -> Dict:
    return {
        "发票类型": "",
        "发票代码": "",
        "发票号码": "",
        "开票日期": "",
        "金额不含税": "",
        "价税合计含税": "",
        "校验码": "",
        "校验码后6位": "",
        "购买方": "",
        "销售方": "",
        "来源文件": os.path.basename(path),
        "类型提示": "",
        "parse_status": "ok",
        "parse_note": "",
    }


def _search(pattern: str, text: str, group: int = 1, default: str = "") -> str:
    m = re.search(pattern, text, flags=re.S | re.I)
    return m.group(group).strip() if m else default


def _fill_from_xml(xml: str, info: Dict) -> None:
    """从内嵌发票 XML（数电票）抽取字段。兼容多种 tag 命名。"""
    # 数电票常见 tag：FP_HM(发票号码) KPRQ(开票日期) JSHJ(价税合计=含税)
    # KPHJ(开票合计) HJSE(合计税额) GHF_MC(购买方名称) XHF_MC(销售方名称)
    # 也兼容中文 tag
    def pick(*keys) -> str:
        for k in keys:
            v = _search(rf"<{k}[^>]*>(.*?)</{k}>", xml)
            if v:
                return v
        return ""

    info["发票号码"] = pick("FP_HM", "fphm", "发票号码", "InvoiceNum")
    info["开票日期"] = pick("KPRQ", "kprq", "开票日期", "IssueDate")
    jshj = pick("JSHJ", "jshj", "价税合计", "TotalAmount")
    info["价税合计含税"] = parse_amount(jshj) or ""
    kphj = pick("KPHJ", "kphj", "开票合计", "Amount")
    hjse = pick("HJSE", "hjse", "合计税额", "Tax")
    # 金额不含税 = 价税合计 - 税额（若有），否则用 KPHJ
    try:
        if jshj and hjse:
            info["金额不含税"] = f"{float(parse_amount(jshj)) - float(parse_amount(hjse)):.2f}"
        elif kphj:
            info["金额不含税"] = parse_amount(kphj) or ""
    except (TypeError, ValueError):
        info["金额不含税"] = parse_amount(kphj) or ""
    info["购买方"] = pick("GHF_MC", "ghfmc", "购买方名称", "BuyerName")
    info["销售方"] = pick("XHF_MC", "xhfmc", "销售方名称", "SellerName")
    # 数电票无发票代码、无校验码
    if info["发票号码"] and len(info["发票号码"]) == 20:
        info["类型提示"] = TYPE_FULL_ELECTRONIC


def _fill_from_text(text: str, info: Dict) -> None:
    """从发票版面文本（pdfplumber/OFD纯文本）按标签抽取字段。"""
    # 发票号码 / 发票代码：形如 "发票号码 24112000000000012345" 或 "发票号码:xxx"
    fphm = _search(r"发票号码[:：\s]*([0-9]{8,20})", text)
    if not fphm:
        # 部分数电票 PDF 的标签行为空，号码被排版在“统一发票监制章”附近。
        fphm = (
            _search(r"统一发票监\s*制\s*([0-9]{20})", text)
            or _search(r"发票监\s*制\s*([0-9]{20})", text)
            or _search(r"制\s+([0-9]{20})\s+全\s*章", text)
        )
    fpdm = _search(r"发票代码[:：\s]*([0-9]{10,12})", text)
    info["发票号码"] = fphm
    info["发票代码"] = fpdm

    # 开票日期：多种格式
    kprq = (
        _search(r"开票日期[:：\s]*([0-9]{4}\s*年\s*[0-9]{1,2}\s*月\s*[0-9]{1,2}\s*日)", text)
        or _search(r"开票日期[:：\s]*([0-9]{4}[-/.][0-9]{1,2}[-/.][0-9]{1,2})", text)
        or _search(r"开票日期[:：\s]*([0-9]{8})", text)
    )
    if not kprq:
        # 同一类 PDF 会把日期放在税务局落款区域，而不是“开票日期”标签后。
        kprq = (
            _search(r"国家税务总局\s*([0-9]{4}\s*年\s*[0-9]{1,2}\s*月\s*[0-9]{1,2}\s*日)", text)
            or _search(r"([0-9]{4}\s*年\s*[0-9]{1,2}\s*月\s*[0-9]{1,2}\s*日)\s*[\u4e00-\u9fff\s]{0,12}税务局", text)
        )
    info["开票日期"] = kprq

    # 价税合计（小写）¥ 后金额 = 含税
    jshj = _search(r"价税合计[^\d￥¥]{0,12}[￥¥]?\s*([0-9][0-9,]*\.?[0-9]*)", text)
    info["价税合计含税"] = parse_amount(jshj) or ""
    if not info["价税合计含税"]:
        # 兜底：找 "(小写)¥"
        jshj2 = _search(r"[（(]\s*小写\s*[）)]\s*[￥¥]\s*([0-9][0-9,]*\.?[0-9]*)", text)
        info["价税合计含税"] = parse_amount(jshj2) or ""

    # 金额不含税：合计行 "金额 ¥xxx"，或 "合计" 后第一个数字
    # 注意要避开价税合计。优先找 "金额" 列
    amt = _search(r"[（(]?[小大]写[）)]?[^\d]{0,6}金额[^\d￥¥]{0,10}[￥¥]?\s*([0-9][0-9,]*\.?[0-9]*)", text)
    if not amt:
        # 常见版式：合 计 ¥15124.92 ¥1492.48（第一个金额为不含税金额）
        amt = _search(r"合\s*计[^\d￥¥]{0,10}[￥¥]?\s*([0-9][0-9,]*\.?[0-9]*)\s*[￥¥]?\s*[0-9][0-9,]*\.?[0-9]*", text)
    if not amt:
        # 找 "合计 ¥xxx" 但不是价税合计
        m = re.findall(r"合计[^\d￥¥]{0,10}[￥¥]?\s*([0-9][0-9,]*\.?[0-9]*)", text)
        if m:
            amt = m[0]
    info["金额不含税"] = parse_amount(amt) or ""

    # 校验码（普票/电子普票有 20 位校验码）
    jym = _search(r"校\s*验\s*码[:：\s]*((?:[0-9]\s*){16,20})", text)
    info["校验码"] = jym
    info["校验码后6位"] = take_checkcode_last6(jym) or ""

    # 购买方/销售方名称："名称:" 后非空白
    # 版面：购买方块在上，销售方块在下；先抓所有"名称"
    names = re.findall(r"名称[:：]\s*([^\s,，。；;\n（(<>]+)", text)
    if len(names) >= 1:
        info["购买方"] = names[0].strip()
    if len(names) >= 2:
        info["销售方"] = names[1].strip()
    bad_party_tokens = {"购", "买", "销", "售", "方", "信", "息"}
    buyer_bad = not info.get("购买方") or info.get("购买方") in bad_party_tokens
    seller_bad = not info.get("销售方") or info.get("销售方") in bad_party_tokens
    if buyer_bad or seller_bad:
        # 有些数电票表头标签被拆行，真实名称在“共N页 第1页”后的下一行，
        # 再下一行是购买方/销售方两组纳税人识别号。
        party_line = (
            _search(
                r"共\s*\d+\s*页\s*第\s*1\s*页\s*\n\s*([^\n]+?)\s*\n\s*[0-9A-Z]{15,20}\s+[0-9A-Z]{15,20}",
                text,
            )
            or _search(
                r"共\s*\d+\s*页\s*第\s*\d+\s*页\s*\n\s*([^\n]+?)\s*\n\s*[0-9A-Z]{15,20}\s+[0-9A-Z]{15,20}",
                text,
            )
        )
        if party_line:
            parts = [p.strip() for p in re.split(r"\s+", party_line.strip()) if p.strip()]
            if len(parts) >= 2:
                if buyer_bad:
                    info["购买方"] = parts[0]
                if seller_bad:
                    info["销售方"] = " ".join(parts[1:])

    # 类型提示：根据版面文字
    if "增值税电子普通发票" in text or "电子普通发票" in text:
        info["类型提示"] = utils.TYPE_ELECTRONIC_GENERAL
    elif "增值税普通发票" in text and "专用" not in text:
        info["类型提示"] = utils.TYPE_GENERAL
    elif "增值税专用发票" in text:
        info["类型提示"] = utils.TYPE_SPECIAL
    elif "机动车销售统一发票" in text:
        info["类型提示"] = utils.TYPE_VEHICLE
    elif "货物运输业增值税" in text:
        info["类型提示"] = utils.TYPE_FREIGHT
    elif info["发票号码"] and len(info["发票号码"]) == 20 and not fpdm:
        info["类型提示"] = TYPE_FULL_ELECTRONIC


# ──────────────────────────────────────────────────────────────
# 入口
# ──────────────────────────────────────────────────────────────
def extract_one(path: str) -> Dict:
    ext = os.path.splitext(path)[1].lower()
    if ext == ".pdf":
        info = extract_pdf(path)
    elif ext == ".ofd":
        info = extract_ofd(path)
    else:
        info = _blank_info(path)
        info["parse_status"] = "error"
        info["parse_note"] = f"不支持的文件类型: {ext}"
        return info

    # 统一补齐发票类型
    info["发票类型"] = guess_invoice_type(info)
    return info


def extract_dir(directory: str) -> List[Dict]:
    results = []
    for name in sorted(os.listdir(directory)):
        full = os.path.join(directory, name)
        if not os.path.isfile(full):
            continue
        if name.startswith("~$") or name.startswith("."):
            continue
        ext = os.path.splitext(name)[1].lower()
        if ext not in (".pdf", ".ofd"):
            continue
        print(f"[解析] {name} ...", file=sys.stderr)
        results.append(extract_one(full))
    return results


def main():
    ap = argparse.ArgumentParser(description="解析 PDF/OFD 发票")
    ap.add_argument("files", nargs="*", help="发票文件路径")
    ap.add_argument("--dir", default=None, help="解析整个目录")
    args = ap.parse_args()

    if args.dir:
        rows = extract_dir(args.dir)
    else:
        rows = [extract_one(f) for f in args.files]

    print(json.dumps(rows, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
