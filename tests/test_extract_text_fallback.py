# -*- coding: utf-8 -*-
import os
import sys
import unittest


SKILL_ROOT = os.path.dirname(os.path.dirname(__file__))
SCRIPTS_DIR = os.path.join(SKILL_ROOT, "scripts")
sys.path.insert(0, SCRIPTS_DIR)

import extract_invoice  # noqa: E402


class TextInvoiceFallbackTests(unittest.TestCase):
    def test_extracts_number_and_date_when_labels_are_empty(self):
        text = """
电⼦发票（普通发票）
发票号码：
开票日期：
下载次数：1
国
统一发票监
制 25142000000025668233
全 章
国家税务总局 2025年04月07日
山 西省税务局
共5页 第1页
芮城县七一示范小学 乐苗食品集团有限公司芮城分公司
121410234083812226 91140830MADXCX5M8A
合 计 ¥252012.73 ¥12017.89
"""
        info = extract_invoice._blank_info("sample.pdf")

        extract_invoice._fill_from_text(text, info)

        self.assertEqual(info["发票号码"], "25142000000025668233")
        self.assertEqual(info["开票日期"], "2025年04月07日")
        self.assertEqual(info["购买方"], "芮城县七一示范小学")
        self.assertEqual(info["销售方"], "乐苗食品集团有限公司芮城分公司")


if __name__ == "__main__":
    unittest.main()
