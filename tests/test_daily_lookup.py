import unittest
from pathlib import Path
from tempfile import TemporaryDirectory

from openpyxl import Workbook

import csv_to_excel
from reports.daily.lookup import LookupMappings, load_lookup_mappings
from reports.daily.schema import LOOKUP_REQUIRED_HEADERS
from reports.daily.targets import target_header_period


class DailyLookupTests(unittest.TestCase):
    def test_reference_keeps_first_values_for_normalized_quote(self) -> None:
        with TemporaryDirectory() as directory:
            path = Path(directory) / "Daily Tracking 30 October 2026.xlsx"
            book = Workbook()
            sheet = book.active
            sheet.title = "ALL ORDER"
            sheet.append([*LOOKUP_REQUIRED_HEADERS, "TARGET  Detemined as 1 Oct 26"])
            sheet.append(
                [
                    "First PM",
                    "East",
                    "Delivery",
                    "Q1  (2)",
                    "03-Allocation",
                    "New Reg",
                    "Mobile",
                    "First Sales",
                    "Target October",
                ]
            )
            sheet.append(
                [
                    "Second PM",
                    "West",
                    "Delivery",
                    "Q1 (2)",
                    "SO Complete",
                    "Non New Reg",
                    "Bulk",
                    "Second Sales",
                    "Target October",
                ]
            )
            book.save(path)
            book.close()
            mappings = load_lookup_mappings(path)

        self.assertEqual(mappings.quo_keys, {"Q1 (2)"})
        self.assertEqual(mappings.pm, {"Q1 (2)": "First PM"})
        self.assertEqual(mappings.phase, {"Q1 (2)": "03-Allocation"})
        self.assertEqual(mappings.process_adjustment, {"Q1 (2)": "New Reg"})
        self.assertFalse(mappings.group_sales_by_quo)
        self.assertEqual(mappings.reference_target_period, (2026, 10))

    def test_legacy_generator_exports_still_use_the_same_implementations(self) -> None:
        self.assertIs(csv_to_excel.LookupMappings, LookupMappings)
        self.assertIs(csv_to_excel.LOOKUP_REQUIRED_HEADERS, LOOKUP_REQUIRED_HEADERS)
        self.assertIs(csv_to_excel.load_lookup_mappings, load_lookup_mappings)
        self.assertIs(csv_to_excel.target_header_period, target_header_period)
