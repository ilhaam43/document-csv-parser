import unittest
from datetime import datetime

import pandas as pd
from openpyxl import Workbook

import csv_to_excel
from reports.daily.worksheet import (
    apply_target_so_complete_date_filter_format,
    apply_worksheet_presentation,
    hide_worksheet_columns,
)


class DailyWorksheetTests(unittest.TestCase):
    def test_all_order_presentation_preserves_typed_dates_and_table_format(self) -> None:
        workbook = Workbook()
        self.addCleanup(workbook.close)
        sheet = workbook.active
        sheet.title = "ALL ORDER"
        headers = ["FAB Upload", "RFS Commmit", "STATUS ORDER", "Process Adjustment"]
        values = ["2026-11-01", "2026-11-02 06:45", "In Progress", "New Reg"]
        sheet.append(headers)
        sheet.append(values)

        apply_target_so_complete_date_filter_format(sheet, pd.DataFrame([values], columns=headers))
        apply_worksheet_presentation(sheet)
        hide_worksheet_columns(sheet, {"Process Adjustment"})

        self.assertEqual(sheet["A2"].value, datetime(2026, 11, 1))
        self.assertEqual(sheet["A2"].number_format, "mm/dd/yyyy")
        self.assertEqual(sheet["B2"].value, datetime(2026, 11, 2, 6, 45))
        self.assertEqual(sheet["B2"].number_format, "mm/dd/yyyy hh:mm")
        self.assertEqual(sheet["C2"].value, "In Progress")
        self.assertEqual(sheet.column_dimensions["B"].width, 13)
        self.assertTrue(sheet.column_dimensions["D"].hidden)
        self.assertEqual(sheet.row_dimensions[1].height, 22.5)
        self.assertEqual(sheet["C1"].fill.fgColor.rgb[-6:], "FF0000")
        self.assertEqual(sheet["D1"].fill.fgColor.rgb[-6:], "FFFF00")
        table = sheet.tables["Table_ALL_ORDER"]
        self.assertEqual(table.ref, "A1:D2")
        self.assertEqual(table.tableStyleInfo.name, "TableStyleMedium2")

    def test_generator_still_exports_moved_helpers(self) -> None:
        self.assertIs(csv_to_excel.apply_worksheet_presentation, apply_worksheet_presentation)
        self.assertIs(csv_to_excel.hide_worksheet_columns, hide_worksheet_columns)
