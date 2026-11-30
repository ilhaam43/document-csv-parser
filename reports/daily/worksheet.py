"""Report 1 worksheet tables, column visibility, and presentation."""

from __future__ import annotations

import re
from datetime import date, datetime

import pandas as pd
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo

from .schema import (
    AGING_OF_RFS_HEADER,
    DEPT_SD_HEADER,
    DIVISION_SALES_HEADER,
    FAB_UPLOAD_HEADER,
    GROUP_SALES_HEADER,
    PHASE_HEADER_PREFIX,
    PROCESS_ADJUSTMENT_HEADER,
    RFS_COMMMIT_HEADER,
    SALES_HEADER,
    SEGMENT_SALES_HEADER,
    SERVICE_DELIVERY_DIV_HEADER,
    STATUS_ORDER_HEADER,
    TARGET_SOURCE_HEADER,
    TARGET_SO_COMPLETE_DATE_HEADERS,
    YEAR_FAB_UPLOAD_HEADER,
    normalize_header_key,
)


EXCEL_DATE_SOURCE_HEADERS = (
    "BA Create",
    "BA Sign",
    FAB_UPLOAD_HEADER,
    "Link Ready",
    RFS_COMMMIT_HEADER,
    TARGET_SOURCE_HEADER,
    *TARGET_SO_COMPLETE_DATE_HEADERS,
)
EXCEL_DATE_DISPLAY_FORMAT = "mm/dd/yyyy"
EXCEL_DATETIME_DISPLAY_FORMAT = "mm/dd/yyyy hh:mm"
EXCEL_AGING_MONTH_ROLLOVER_FORMAT = "mm-dd-yy"
EXCEL_TABLE_STYLE_NAME = "TableStyleMedium2"
EXCEL_HEADER_FONT_COLOR = "FFFFFF"
EXCEL_RED_FONT_COLOR = "FF0000"
EXCEL_RED_HEADER_FILL = "FF0000"
EXCEL_YELLOW_HEADER_FILL = "FFFF00"
EXCEL_HEADER_ROW_HEIGHT_POINTS = 22.5


def hide_worksheet_columns(worksheet, hidden_columns: set[str]) -> None:
    if not hidden_columns:
        return

    for cell in worksheet[1]:
        if cell.value in hidden_columns:
            worksheet.column_dimensions[get_column_letter(cell.column)].hidden = True


def apply_target_so_complete_date_filter_format(worksheet, df: pd.DataFrame) -> None:
    header_positions = {
        str(cell.value).strip(): cell.column
        for cell in worksheet[1]
        if cell.value is not None and str(cell.value).strip()
    }
    for header in df.columns:
        header_text = str(header).strip()
        if header_text not in header_positions:
            continue

        source_values = df[header].dropna()
        if source_values.empty:
            continue

        if not is_excel_date_source_header(header_text) and not is_date_like_series(source_values):
            continue

        parsed_source_dates = pd.to_datetime(source_values, errors="coerce", format="mixed")
        if parsed_source_dates.notna().mean() < 0.8:
            continue

        target_dates = pd.to_datetime(df[header], errors="coerce", format="mixed")
        target_column = header_positions[header_text]
        has_time_component = (
            target_dates.dropna().dt.hour.ne(0)
            | target_dates.dropna().dt.minute.ne(0)
            | target_dates.dropna().dt.second.ne(0)
        ).any()
        number_format = (
            EXCEL_DATETIME_DISPLAY_FORMAT if has_time_component else EXCEL_DATE_DISPLAY_FORMAT
        )

        for row_index, target_date in enumerate(target_dates, start=2):
            if pd.isna(target_date):
                continue

            cell = worksheet.cell(row=row_index, column=target_column)
            cell.value = target_date.to_pydatetime()
            cell.number_format = number_format


def is_excel_date_source_header(header: str) -> bool:
    normalized = normalize_header_key(header)
    explicit_headers = {normalize_header_key(value) for value in EXCEL_DATE_SOURCE_HEADERS}
    return normalized in explicit_headers or "date" in normalized


def is_date_like_series(source_values: pd.Series) -> bool:
    if source_values.empty:
        return False

    as_text = source_values.astype("string").str.strip()
    as_text = as_text[as_text.ne("")]
    if as_text.empty:
        return False

    date_shaped = as_text.str.contains(
        r"\d{1,4}[-/]\d{1,2}[-/]\d{1,4}",
        regex=True,
        na=False,
    )
    datetime_values = source_values.map(
        lambda value: isinstance(value, (datetime, date)), na_action="ignore"
    )
    if (
        not (date_shaped | datetime_values.reindex(date_shaped.index, fill_value=False)).mean()
        >= 0.8
    ):
        return False

    parsed_dates = pd.to_datetime(source_values, errors="coerce", format="mixed")
    return parsed_dates.notna().mean() >= 0.8


def apply_worksheet_presentation(worksheet) -> None:
    add_excel_table(worksheet)
    autofit_worksheet_columns(worksheet)
    style_header_row(worksheet)


def add_excel_table(worksheet) -> None:
    table_name = re.sub(r"[^A-Za-z0-9_]", "_", f"Table_{worksheet.title}") or "Table_1"
    if table_name[0].isdigit():
        table_name = f"Table_{table_name}"

    table = Table(displayName=table_name, ref=worksheet.dimensions)
    table.tableStyleInfo = TableStyleInfo(
        name=EXCEL_TABLE_STYLE_NAME,
        showFirstColumn=False,
        showLastColumn=False,
        showRowStripes=True,
        showColumnStripes=False,
    )
    worksheet.add_table(table)


def autofit_worksheet_columns(worksheet) -> None:
    for column_cells in worksheet.iter_cols():
        max_length = 0
        column_letter = get_column_letter(column_cells[0].column)

        for cell in column_cells:
            value = cell.value
            if value is None:
                continue

            if isinstance(value, datetime):
                rendered = value.strftime("%Y-%m-%d")
            elif isinstance(value, date):
                rendered = value.strftime("%Y-%m-%d")
            else:
                rendered = str(value)

            max_length = max(max_length, len(rendered))

        worksheet.column_dimensions[column_letter].width = max_length + 2


def style_header_row(worksheet) -> None:
    worksheet.row_dimensions[1].height = EXCEL_HEADER_ROW_HEIGHT_POINTS
    for cell in worksheet[1]:
        fill_color = header_fill_color(cell.value)
        font_color = (
            EXCEL_RED_FONT_COLOR
            if fill_color == EXCEL_YELLOW_HEADER_FILL
            else EXCEL_HEADER_FONT_COLOR
        )
        cell.font = Font(color=font_color, bold=True)
        if fill_color is not None:
            cell.fill = PatternFill(fill_type="solid", fgColor=fill_color)


def header_fill_color(header_value: object) -> str | None:
    normalized = normalize_header_key(header_value)
    if not normalized:
        return None

    if (
        normalized
        in {
            normalize_header_key(DEPT_SD_HEADER),
            normalize_header_key(SERVICE_DELIVERY_DIV_HEADER),
            normalize_header_key(STATUS_ORDER_HEADER),
            normalize_header_key(GROUP_SALES_HEADER),
            normalize_header_key(DIVISION_SALES_HEADER),
            normalize_header_key(SEGMENT_SALES_HEADER),
            normalize_header_key(SALES_HEADER),
            normalize_header_key("Target SO Completion Date"),
            normalize_header_key("Target SO Complete Date"),
        }
        or normalized.startswith("targetdeterminedas")
        or normalized.startswith("targetdeteminedas")
    ):
        return EXCEL_RED_HEADER_FILL

    if (
        normalized
        in {
            normalize_header_key(PROCESS_ADJUSTMENT_HEADER),
            normalize_header_key(AGING_OF_RFS_HEADER),
            normalize_header_key(YEAR_FAB_UPLOAD_HEADER),
        }
        or normalized.startswith("phase")
        and normalized != normalize_header_key(PHASE_HEADER_PREFIX)
    ):
        return EXCEL_YELLOW_HEADER_FILL

    return None
