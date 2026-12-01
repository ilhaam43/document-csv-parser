import unittest
from types import SimpleNamespace
from unittest.mock import Mock

import pandas as pd

from generate_ide_tracking import PivotPercentageBlock, percentage_pivot_range
from reports.ide.list_format import _restore_target_page_field, _select
from reports.ide.pivot_spacing import (
    PivotBand,
    ReservedRows,
    compact_refresh_rows,
    group_pivot_rows,
    is_vertical_overlap,
    remap_reference_rows,
    reserve_refresh_rows,
)


def region(top, bottom):
    return SimpleNamespace(Row=top, Rows=SimpleNamespace(Count=bottom - top + 1))


def pivot(top, bottom, body, *fields):
    return SimpleNamespace(
        TableRange2=region(top, bottom),
        DataBodyRange=SimpleNamespace(Row=body),
        RowFields=[SimpleNamespace(SourceName=field) for field in fields],
    )


class Pivots(dict):
    def __call__(self, name):
        return self[name]

    def __iter__(self):
        return iter(self.values())


class IdePivotSpacingTests(unittest.TestCase):
    def test_retry_only_for_a_collision_with_a_lower_band(self):
        bands = group_pivot_rows([(4, 34, "status"), (5, 34, "summary"), (37, 45, "lower")])
        self.assertEqual(
            bands, (PivotBand(4, 34, ("status", "summary")), PivotBand(37, 45, ("lower",)))
        )
        message = 'Action for PivotTable "status" failed because there is already a PivotTable "{}" there.'
        self.assertTrue(is_vertical_overlap(message.format("lower"), bands))
        self.assertFalse(is_vertical_overlap(message.format("summary"), bands))
        self.assertFalse(is_vertical_overlap(message.format("unknown"), bands))
        self.assertFalse(is_vertical_overlap("Cannot set the CurrentPage property.", bands))

    def test_reserve_uses_existing_gap_and_keeps_title_with_lower_pivot(self):
        sheet = Mock()
        sheet.Rows.Count = 100
        sheet.UsedRange = region(1, 40)
        sheet.UsedRange.Value2 = [(("Next title" if row == 11 else None),) for row in range(1, 41)]
        sheet.PivotTables.return_value = Pivots(
            first=pivot(4, 9, 9, "Dept", "PM"),
            second=pivot(12, 14, 14, "Dept"),
            third=pivot(35, 40, 37, "Dept"),
        )
        bands = group_pivot_rows([(4, 9, "first"), (12, 14, "second"), (35, 40, "third")])
        frame = pd.DataFrame({"Dept": ["A", "A", "B"], "PM": ["x", "y", "z"]})
        reservation = reserve_refresh_rows(sheet, bands, frame)
        self.assertEqual(reservation, (ReservedRows(11, 20, ("first",)),))
        sheet.Rows.assert_called_once_with("11:20")
        sheet.Rows.return_value.Insert.assert_called_once()

    def test_compaction_leaves_materialized_pivot_rows_and_nonempty_rows(self):
        for has_content in (False, True):
            with self.subTest(has_content=has_content):
                sheet = Mock()
                sheet.PivotTables.return_value = Pivots(
                    first=pivot(4, 15, 9, "Dept"), second=pivot(22, 30, 24, "Dept")
                )
                sheet.UsedRange = SimpleNamespace(Column=1, Columns=SimpleNamespace(Count=10))
                sheet.Application.WorksheetFunction.CountA.return_value = int(has_content)
                deleted = compact_refresh_rows(sheet, (ReservedRows(11, 20, ("first",)),))
                if has_content:
                    self.assertEqual(deleted, ())
                    sheet.Rows.assert_not_called()
                else:
                    self.assertEqual(deleted, ((16, 20),))
                    sheet.Rows.assert_called_once_with("16:20")
                    sheet.Rows.return_value.Delete.assert_called_once()

    def test_column_filter_does_not_use_page_only_properties(self):
        for orientation in (2, 3):
            with self.subTest(orientation=orientation):
                items = [
                    SimpleNamespace(Name=name, Visible=True) for name in ("Complete", "Cancel")
                ]
                field = SimpleNamespace(
                    Orientation=orientation,
                    Name="Status",
                    PivotItems=lambda: items,
                    ClearAllFilters=Mock(),
                )
                _select(field, {"Complete"})
                self.assertEqual([item.Visible for item in items], [True, False])
                if orientation == 3:
                    self.assertEqual(field.CurrentPage, "Complete")
                    self.assertFalse(field.EnableMultiplePageItems)
                else:
                    self.assertFalse(hasattr(field, "CurrentPage"))
                    self.assertFalse(hasattr(field, "EnableMultiplePageItems"))

    def test_row_geometry_moves_with_headings_even_after_compaction(self):
        rows = {9: (20, False), 11: (40, False), 12: (16, True), 30: (80, False)}
        reserved = (ReservedRows(11, 20, ("first",)), ReservedRows(40, 45, ("second",)))
        deleted = ((42, 45), (16, 20))
        self.assertEqual(
            remap_reference_rows(rows, reserved, deleted),
            {9: (20, False), 16: (40, False), 17: (16, True), 37: (80, False)},
        )

    def test_target_filter_returns_to_original_page_position_after_rename(self):
        field = SimpleNamespace(Name="Target December", Orientation=0, Position=3)
        pivot = SimpleNamespace(Name="ExamplePivot", PageFields=SimpleNamespace(Count=3))
        _restore_target_page_field(pivot, field, 1)
        self.assertEqual((field.Orientation, field.Position), (3, 1))

    def test_ide_list_percentage_header_does_not_move_when_a_page_field_changes(self):
        block = PivotPercentageBlock("status", 1, 9, 20, 1, "=1", 10, {}, main_table_anchor=True)
        phase = SimpleNamespace(TableRange1=region(8, 20), TableRange2=region(4, 20))
        self.assertEqual(percentage_pivot_range(phase, block).Row + block.header_row_offset, 9)
        phase.TableRange2 = region(5, 20)
        self.assertEqual(percentage_pivot_range(phase, block).Row + block.header_row_offset, 9)
