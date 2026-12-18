"""Apply Weekly pivot presentation without changing report data or filters."""

from __future__ import annotations

from .constants import MASTER_SHEET_NAME


def _hidden_pivot_tail_range(
    is_hidden, is_blank, first_row: int, last_row: int
) -> tuple[int, int] | None:
    if not is_hidden(last_row):
        return None
    start = last_row
    while start > first_row and is_hidden(start - 1):
        start -= 1
    end = last_row
    for row in (last_row + 1, last_row + 2):
        if not is_hidden(row) or not is_blank(row):
            break
        end = row
    return start, end


def reveal_hidden_pivot_tails(workbook) -> None:
    for sheet in workbook.Worksheets:
        used_range = sheet.UsedRange
        last_column = int(used_range.Column) + int(used_range.Columns.Count) - 1
        for index in range(1, sheet.PivotTables().Count + 1):
            pivot = sheet.PivotTables(index)
            data_range = pivot.TableRange1
            first_row = int(data_range.Row)
            last_row = first_row + int(data_range.Rows.Count) - 1

            def is_blank(row: int) -> bool:
                cells = sheet.Range(sheet.Cells(row, 1), sheet.Cells(row, last_column))
                return int(sheet.Application.WorksheetFunction.CountA(cells)) == 0

            reveal = _hidden_pivot_tail_range(
                lambda row: bool(sheet.Rows(row).Hidden), is_blank, first_row, last_row
            )
            if reveal is not None:
                sheet.Rows(f"{reveal[0]}:{reveal[1]}").Hidden = False


def fit_column_to_range(
    sheet, cell_range, *, padding: float = 0, limit: float | None = None
) -> bool:
    column = sheet.Columns(int(cell_range.Column))
    original_width = float(column.ColumnWidth)
    cell_range.Columns.AutoFit()
    fitted_width = float(column.ColumnWidth) + padding
    clipped = limit is not None and fitted_width > max(original_width, limit)
    if limit is not None:
        fitted_width = min(fitted_width, limit)
    column.ColumnWidth = max(original_width, fitted_width)
    return clipped


def _fit_pivot_headers(sheet, pivot) -> None:
    area = pivot.TableRange1
    body = pivot.DataBodyRange
    if body is None:
        return
    first_row = int(area.Row)
    last_header_row = int(body.Row) - 1
    if last_header_row < first_row:
        return
    first_column = int(area.Column)
    last_column = first_column + int(area.Columns.Count) - 1
    for column in range(first_column, last_column + 1):
        header = sheet.Range(sheet.Cells(first_row, column), sheet.Cells(last_header_row, column))
        if fit_column_to_range(sheet, header, padding=2.5, limit=40):
            header.WrapText = True
    # Row heights are shared by the tables placed alongside this one.
    _autofit_preserving_hidden_rows(
        sheet.Range(sheet.Cells(first_row, first_column), sheet.Cells(last_header_row, last_column))
    )


def _autofit_preserving_hidden_rows(cell_range) -> None:
    rows = cell_range.Rows
    hidden = [index for index in range(1, int(rows.Count) + 1) if bool(rows(index).Hidden)]
    rows.AutoFit()
    for index in hidden:
        rows(index).Hidden = True


def fit_summary_pivots(workbook) -> None:
    for sheet in workbook.Worksheets:
        if str(sheet.Name) == MASTER_SHEET_NAME:
            continue
        for index in range(1, sheet.PivotTables().Count + 1):
            pivot = sheet.PivotTables(index)
            body = pivot.DataBodyRange
            if body is not None:
                for column_index in range(1, int(body.Columns.Count) + 1):
                    fit_column_to_range(sheet, body.Columns(column_index))
            _fit_pivot_headers(sheet, pivot)

            page_range = pivot.TableRange2
            data_range = pivot.TableRange1
            first_row = int(page_range.Row)
            header_row = int(data_range.Row)
            first_column = int(page_range.Column)
            if header_row <= first_row:
                continue
            for offset, padding in ((0, 3.0), (1, 5.5)):
                column_number = first_column + offset
                page_column = sheet.Range(
                    sheet.Cells(first_row, column_number),
                    sheet.Cells(header_row, column_number),
                )
                if fit_column_to_range(sheet, page_column, padding=padding, limit=40):
                    page_column.WrapText = True
                    _autofit_preserving_hidden_rows(page_column)


def fit_slide_summary_values(slide) -> None:
    if slide is None:
        return
    for index in range(1, slide.PivotTables().Count + 1):
        pivot = slide.PivotTables(index)
        pivot_range = pivot.TableRange2
        if int(pivot_range.Row) > 5 or int(pivot_range.Column) != 1:
            continue
        data_range = pivot.TableRange1
        first_data_row = int(data_range.Row) + 1
        last_data_row = int(data_range.Row) + int(data_range.Rows.Count) - 1
        helper_column = int(pivot_range.Column) + int(pivot_range.Columns.Count)
        if first_data_row <= last_data_row:
            helper_values = slide.Range(
                slide.Cells(first_data_row, helper_column),
                slide.Cells(last_data_row, helper_column),
            )
            fit_column_to_range(slide, helper_values)
        break
