import unittest

import completion_threshold_rules
import excel_automation_lock
import excel_pivot_layout
from report_excel import automation_lock, completion_thresholds, pivot_layout


class ExcelCompatibilityTests(unittest.TestCase):
    def test_external_audit_imports_use_the_same_modules(self) -> None:
        self.assertIs(excel_automation_lock, automation_lock)
        self.assertIs(excel_pivot_layout, pivot_layout)
        self.assertIs(completion_threshold_rules, completion_thresholds)
