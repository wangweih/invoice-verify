# -*- coding: utf-8 -*-
import os
import sys
import unittest


SKILL_ROOT = os.path.dirname(os.path.dirname(__file__))
SCRIPTS_DIR = os.path.join(SKILL_ROOT, "scripts")
sys.path.insert(0, SCRIPTS_DIR)

import utils  # noqa: E402


class ScreenshotCompletenessTests(unittest.TestCase):
    def test_accepts_complete_single_page_invoice_detail(self):
        self.assertEqual(utils.screenshot_completeness(1600, 1348), "长截图")

    def test_rejects_old_viewport_short_capture(self):
        self.assertEqual(utils.screenshot_completeness(1600, 1052), "需复核")

    def test_rejects_too_narrow_capture(self):
        self.assertEqual(utils.screenshot_completeness(1199, 2000), "需复核")


if __name__ == "__main__":
    unittest.main()
