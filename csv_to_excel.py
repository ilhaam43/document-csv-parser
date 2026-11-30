#!/usr/bin/env python3
"""Parse and clean CSV files, then export them to Excel workbooks."""

from __future__ import annotations

import argparse
import csv
import os
import re
import shutil
import sys
import tempfile
from dataclasses import dataclass
from datetime import date, datetime
from difflib import SequenceMatcher
from pathlib import Path
from time import perf_counter
from typing import Iterable

import pandas as pd
from charset_normalizer import from_path
from report_excel.pivot_filters import (
    apply_month_target_filter,
    configure_pivot_cache_for_current_source,
    find_named_pivot_field,
    set_visible_items_exact,
)
from report_excel.pivot_layout import (
    align_completion_threshold_legends,
    align_pivot_row_order,
    align_table_body_columns,
    capture_pivot_alignments,
    completion_denominator_references,
    completion_percentage_formula,
    completion_percentage_headers,
    completion_summary_pivot,
    percentage_block_end_row,
    percentage_format_row_spans,
    pivot_row_identity,
    restore_dashboard_pivot_presentation,
    restore_pivot_alignments,
    update_dynamic_pivot_section_titles,
)
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo


COMMON_ENCODINGS = ("utf-8-sig", "utf-8", "cp1252", "latin1")
NULL_LIKE_VALUES = {"", "na", "n/a", "null", "none", "nan", "-"}
EXCEL_MAX_SHEET_NAME_LENGTH = 31
DEFAULT_INPUT_DIR = "input-today"
DEFAULT_OUTPUT_DIR = "output-today"
DEFAULT_VLOOKUP_DIR = "vlookup-yesterday"
TARGET_HEADER_INSERT_AFTER = "Quo"
TARGET_SOURCE_HEADER = "Target + On Hold Duration"
MIN_VALID_TARGET_DATE = date(2000, 1, 1)
MAX_REASONABLE_TARGET_YEARS_AHEAD = 5
UNKNOWN_YEAR_FAB_UPLOAD = "1900"
YEAR_FAB_UPLOAD_BLANK_LIKE_VALUES = {"", UNKNOWN_YEAR_FAB_UPLOAD, "nan", "none", "n/a", "(blank)", "null"}
QUO_EXCLUDE_TERM = "XBOT"
DEPT_SD_HEADER = "Dept SD"
PM_HEADER = "PM"
QUO_HEADER = "Quo"
STATUS_HEADER = "Status"
PROCESS_HEADER = "Process"
PROCESS_ADJUSTMENT_HEADER = "Process Adjustment"
PRODUCT_CATEGORY_HEADER = "Product Category"
GROUP_SALES_HEADER = "group_sales"
DIVISION_SALES_HEADER = "Division_sales"
SEGMENT_SALES_HEADER = "segment_sales"
SALES_HEADER = "Sales"
SERVICE_DELIVERY_DIV_HEADER = "Service Delivery Div"
LOOKUP_SERVICE_DELIVERY_DIV_HEADER = "Service Delivery Div."
LOOKUP_GROUP_SALES_HEADER = "Group Sales"
LOOKUP_DIVISION_SALES_HEADER = "Division Sales"
LOOKUP_SEGMENT_SALES_HEADER = "Segment Sales"
PIVOT_TEMPLATE_SERVICE_DELIVERY_DIV_HEADER = "Service Delivery Div. "
PHASE_HEADER_PREFIX = "Phase"
PIVOT_PHASE_ORDER = (
    "00-New",
    "01-Presales",
    "02-Survey",
    "03-Allocation",
    "04-Pre Installation",
    "05-Customer Preparation",
    "06-Installation",
    "07-UAT On Hold",
    "Cancel",
    "SO Complete",
)
REPORT_ONE_PIVOT_TARGET_FILTERS = {
    "PivotTable1": "target",
    "PivotTable2": "target",
    "PivotTable3": "target",
    "PivotTable16": "target",
    "PivotTable17": "target",
    "PivotTable8": "before",
    "PivotTable9": "before",
    "PivotTable10": "after",
    "PivotTable11": "after",
    "PivotTable12": "not_yet",
}
# The Non New Registration phase table keeps its native compact-row label alignment.
REPORT_ONE_NATIVE_ROW_HEADER_PIVOTS = {"PivotTable17"}
REPORT_ONE_ACTIVE_PHASES = PIVOT_PHASE_ORDER[:-2]
FAB_UPLOAD_HEADER = "FAB Upload"
YEAR_FAB_UPLOAD_HEADER = "YEAR FAB UPLOAD"
RFS_COMMMIT_HEADER = "RFS Commmit"
AGING_OF_RFS_HEADER = "Aging Of RFS"
STATUS_ORDER_HEADER = "STATUS ORDER"
TARGET_SO_COMPLETE_DATE_HEADERS = ("Target SO Complete Date", "Target SO Completion Date")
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
EXCEL_ON_PROGRESS_TAB_COLOR = "ADD8E6"
EXCEL_PIVOT_TAB_COLOR = "FFFF00"
MIN_PIVOT_PERCENTAGE_COLUMN_WIDTH = 22.0
VLOOKUP_SHEET_NAME = "ALL ORDER"
ON_PROGRESS_SHEET_PREFIX = "ALL ORDER ON PROGRESS"
PIVOT_SHEET_NAME = "PIVOT"
LOOKUP_REQUIRED_HEADERS = (
    PM_HEADER,
    DEPT_SD_HEADER,
    LOOKUP_SERVICE_DELIVERY_DIV_HEADER,
    QUO_HEADER,
    PHASE_HEADER_PREFIX,
    PROCESS_ADJUSTMENT_HEADER,
    PRODUCT_CATEGORY_HEADER,
    SALES_HEADER,
)
LOOKUP_OPTIONAL_HEADERS = (
    LOOKUP_GROUP_SALES_HEADER,
    LOOKUP_DIVISION_SALES_HEADER,
    LOOKUP_SEGMENT_SALES_HEADER,
)


def is_excluded_year_fab_upload_value(value: object) -> bool:
    normalized = str(value).strip()
    return normalized.lower() in YEAR_FAB_UPLOAD_BLANK_LIKE_VALUES


@dataclass(frozen=True)
class ConvertOptions:
    output: Path
    delimiter: str | None
    encoding: str | None
    normalize_headers: bool
    keep_empty: bool
    drop_empty_columns: bool
    dedupe: bool
    infer_types: bool
    combine: bool
    refresh_template: bool = True
    lookup_workbook: Path | None = None


@dataclass(frozen=True)
class LookupMappings:
    quo_keys: set[str]
    pm: dict[str, str]
    dept_sd: dict[str, str]
    dept_sd_by_quo: dict[str, str]
    service_delivery_div: dict[str, str]
    service_delivery_div_by_quo: dict[str, str]
    status: dict[str, str]
    phase: dict[str, str]
    process: dict[str, str]
    process_adjustment: dict[str, str]
    product_category: dict[str, str]
    sales: dict[str, str]
    canonical_sales: dict[str, str]
    group_sales: dict[str, str]
    group_sales_by_quo: dict[str, str]
    division_sales: dict[str, str]
    division_sales_by_quo: dict[str, str]
    segment_sales: dict[str, str]
    segment_sales_by_quo: dict[str, str]
    target_so_complete_date: dict[str, str]
    phase_header: str
    reference_target_period: tuple[int, int] | None = None


@dataclass(frozen=True)
class ProgressTemplateState:
    hidden_year_values: set[str]
    left_row_order: list[str]
    right_row_order: list[str]
    column_widths: dict[int, float]
    row_heights: dict[int, float]
    pivot_styles: dict[int, str]
    tab_color: object | None


def detect_encoding(path: Path) -> str:
    """Detect file encoding with a conservative fallback list."""
    result = from_path(path).best()
    if result and result.encoding:
        return result.encoding

    for encoding in COMMON_ENCODINGS:
        try:
            path.read_text(encoding=encoding)
            return encoding
        except UnicodeDecodeError:
            continue

    return "latin1"


def detect_delimiter(path: Path, encoding: str) -> str:
    with path.open(encoding=encoding, errors="replace") as handle:
        sample = handle.read(8192)
    try:
        dialect = csv.Sniffer().sniff(sample, delimiters=",;\t|")
        return dialect.delimiter
    except csv.Error:
        return ","


def normalize_column_name(value: object, index: int) -> str:
    raw = str(value).replace("\ufeff", "").replace("_", " ").strip()
    raw = re.sub(r"^#+", "", raw).strip()
    raw = re.sub(r"\s+", " ", raw)
    if not raw:
        return f"Column {index + 1}"

    words = []
    for word in raw.split(" "):
        if word.lower() == "otc":
            words.append("OTC")
        elif word.isupper() or re.fullmatch(r"[A-Z0-9#()/-]+", word):
            words.append(word)
        else:
            words.append(word[:1].upper() + word[1:])

    return " ".join(words)


def make_unique_columns(columns: Iterable[object], normalize: bool) -> list[str]:
    names: list[str] = []
    seen: dict[str, int] = {}

    for index, column in enumerate(columns):
        name = normalize_column_name(column, index) if normalize else str(column).strip()
        name = name or f"Column {index + 1}"

        count = seen.get(name, 0)
        seen[name] = count + 1
        names.append(name if count == 0 else f"{name} ({count + 1})")

    return names


def rename_output_headers(df: pd.DataFrame) -> pd.DataFrame:
    return df.rename(
        columns={
            "Group Sales": GROUP_SALES_HEADER,
            "Division Sales": DIVISION_SALES_HEADER,
            "Segment Sales": SEGMENT_SALES_HEADER,
        }
    )


def escape_excel_formula_text(value: object) -> object:
    if isinstance(value, str) and value.startswith("="):
        return f"'{value}"
    return value


def escape_excel_formulas(df: pd.DataFrame) -> pd.DataFrame:
    escaped = df.copy()
    escaped.columns = [escape_excel_formula_text(column) for column in escaped.columns]

    for column in escaped.columns:
        if pd.api.types.is_object_dtype(escaped[column]) or pd.api.types.is_string_dtype(escaped[column]):
            escaped[column] = escaped[column].map(escape_excel_formula_text, na_action="ignore")

    return escaped


def current_target_header(reference_date: date) -> str:
    return f"TARGET  Detemined as 1 {reference_date.strftime('%b')} {reference_date.strftime('%y')}"


def current_target_values(source: pd.Series, reference_date: date) -> pd.Series:
    month_name = reference_date.strftime("%B")
    target_month = pd.Period(reference_date, freq="M")
    source_dates = pd.to_datetime(source, errors="coerce", format="mixed")
    valid_source_dates = source_dates.where(source_dates.dt.date >= MIN_VALID_TARGET_DATE)
    source_months = valid_source_dates.dt.to_period("M")
    values = pd.Series("Target Not Yet Inputted", index=source.index, dtype="string")

    values[source_months < target_month] = f"Before {month_name}"
    values[source_months == target_month] = f"Target {month_name}"
    values[source_months > target_month] = f"After {month_name}"

    return values


def target_header_month_name(target_header: str) -> str:
    match = re.search(r"\b1\s+([A-Za-z]+)(?:\s+\d{2,4})?\s*$", target_header, flags=re.IGNORECASE)
    if not match:
        return ""

    month_text = match.group(1)
    for date_format in ("%B", "%b"):
        try:
            return datetime.strptime(month_text, date_format).strftime("%B")
        except ValueError:
            continue
    return ""


def target_header_period(target_header: str) -> tuple[int, int] | None:
    month_name = target_header_month_name(target_header)
    year_match = re.search(r"\b(\d{2}|\d{4})\s*$", target_header.strip())
    if not month_name or not year_match:
        return None

    year = int(year_match.group(1))
    if year < 100:
        year += 2000
    return year, datetime.strptime(month_name, "%B").month


def validated_pivot_report_date(report_date: date, target_header: str) -> date:
    """Keep the report day for weekly rules while validating the target month."""
    target_period = target_header_period(target_header)
    if target_period != (report_date.year, report_date.month):
        raise RuntimeError(
            "Report date does not match the dynamic target header period: "
            f"{report_date.isoformat()} vs {target_header!r}."
        )
    return report_date


def add_target_header(df: pd.DataFrame, reference_date: date) -> pd.DataFrame:
    if TARGET_HEADER_INSERT_AFTER not in df.columns or TARGET_SOURCE_HEADER not in df.columns:
        return df

    result = df.copy()
    target_header = current_target_header(reference_date)
    if target_header in result.columns:
        result[target_header] = current_target_values(result[TARGET_SOURCE_HEADER], reference_date)
        return result

    insert_at = result.columns.get_loc(TARGET_HEADER_INSERT_AFTER) + 1
    result.insert(insert_at, target_header, current_target_values(result[TARGET_SOURCE_HEADER], reference_date))
    return result


def drop_excluded_quo_rows(df: pd.DataFrame) -> pd.DataFrame:
    if TARGET_HEADER_INSERT_AFTER not in df.columns:
        return df

    quo_values = df[TARGET_HEADER_INSERT_AFTER].astype("string")
    return df.loc[~quo_values.str.contains(QUO_EXCLUDE_TERM, case=False, na=False)]


def add_year_fab_upload_column(df: pd.DataFrame) -> pd.DataFrame:
    if FAB_UPLOAD_HEADER not in df.columns:
        return df

    result = df.copy()
    fab_upload_dates = pd.to_datetime(result[FAB_UPLOAD_HEADER], errors="coerce", format="mixed")
    year_values = pd.Series(UNKNOWN_YEAR_FAB_UPLOAD, index=result.index, dtype="string")
    has_date = fab_upload_dates.notna()
    year_values.loc[has_date] = fab_upload_dates.loc[has_date].dt.strftime("%Y")

    if YEAR_FAB_UPLOAD_HEADER in result.columns:
        result[YEAR_FAB_UPLOAD_HEADER] = year_values
        return result

    insert_at = result.columns.get_loc(FAB_UPLOAD_HEADER) + 1
    result.insert(insert_at, YEAR_FAB_UPLOAD_HEADER, year_values)
    return result


def reference_date_from_csv_path(csv_path: Path) -> date:
    match = re.search(r"(\d{8})", csv_path.stem)
    if match:
        return pd.to_datetime(match.group(1), format="%Y%m%d").date()

    return date.today()


def output_filename_from_csv_path(csv_path: Path) -> str:
    reference_date = reference_date_from_csv_path(csv_path)
    return f"Daily Tracking {reference_date.day} {reference_date.strftime('%B %Y')}.xlsx"


def add_aging_of_rfs_column(df: pd.DataFrame, reference_date: date) -> pd.DataFrame:
    if RFS_COMMMIT_HEADER not in df.columns:
        return df

    result = df.copy()
    rfs_commit_dates = pd.to_datetime(result[RFS_COMMMIT_HEADER], errors="coerce", format="mixed")
    aging_values = pd.Series(pd.NA, index=result.index, dtype="Int64")
    has_date = rfs_commit_dates.notna() & (rfs_commit_dates.dt.date >= MIN_VALID_TARGET_DATE)
    aging_values.loc[has_date] = (pd.Timestamp(reference_date) - rfs_commit_dates.loc[has_date]).dt.days

    if AGING_OF_RFS_HEADER in result.columns:
        result[AGING_OF_RFS_HEADER] = aging_values
        return result

    insert_at = result.columns.get_loc(RFS_COMMMIT_HEADER) + 1
    result.insert(insert_at, AGING_OF_RFS_HEADER, aging_values)
    return result


def add_status_order_column(df: pd.DataFrame) -> pd.DataFrame:
    if AGING_OF_RFS_HEADER not in df.columns:
        return df

    result = df.copy()
    aging_values = pd.to_numeric(result[AGING_OF_RFS_HEADER], errors="coerce")
    status_order_values = pd.Series(pd.NA, index=result.index, dtype="string")
    has_aging = aging_values.notna()
    status_order_values.loc[has_aging] = "Delay"
    status_order_values.loc[aging_values < 0] = "Potential Delay"
    status_order_values.loc[aging_values < -5] = "On Track"

    if STATUS_ORDER_HEADER in result.columns:
        result[STATUS_ORDER_HEADER] = status_order_values
        return result

    insert_at = result.columns.get_loc(AGING_OF_RFS_HEADER) + 1
    result.insert(insert_at, STATUS_ORDER_HEADER, status_order_values)
    return result


def clean_dataframe(df: pd.DataFrame, options: ConvertOptions, csv_path: Path) -> pd.DataFrame:
    df = df.copy()
    df.columns = make_unique_columns(df.columns, options.normalize_headers)
    df = rename_output_headers(df)
    reference_date = reference_date_from_csv_path(csv_path)
    df = add_target_header(df, reference_date)

    for column in df.columns:
        if pd.api.types.is_object_dtype(df[column]) or pd.api.types.is_string_dtype(df[column]):
            cleaned = df[column].astype("string").str.replace("\ufeff", "", regex=False)
            if column not in {PM_HEADER, QUO_HEADER}:
                cleaned = cleaned.str.strip().str.replace(r"\s+", " ", regex=True)
            null_keys = cleaned.str.strip().str.lower()
            df[column] = cleaned.mask(null_keys.isin(NULL_LIKE_VALUES), pd.NA)

    df = drop_excluded_quo_rows(df)
    df = add_year_fab_upload_column(df)
    df = add_aging_of_rfs_column(df, reference_date)
    df = add_status_order_column(df)

    if not options.keep_empty:
        df = df.dropna(how="all")

    if options.drop_empty_columns:
        df = df.dropna(axis="columns", how="all")

    if options.dedupe:
        df = df.drop_duplicates()

    if options.infer_types:
        df = infer_column_types(df)

    return escape_excel_formulas(df).reset_index(drop=True)


def infer_column_types(df: pd.DataFrame) -> pd.DataFrame:
    converted = df.copy()

    for column in converted.columns:
        series = converted[column]
        non_empty = series.dropna()
        if non_empty.empty:
            continue

        numeric_candidate = (
            non_empty.astype("string")
            .str.replace(",", "", regex=False)
            .str.replace("%", "", regex=False)
        )
        numeric = pd.to_numeric(numeric_candidate, errors="coerce")
        if numeric.notna().mean() >= 0.9:
            converted[column] = pd.to_numeric(
                series.astype("string").str.replace(",", "", regex=False).str.replace("%", "", regex=False),
                errors="coerce",
            )
            continue

        parsed_dates = pd.to_datetime(non_empty, errors="coerce", format="mixed")
        if parsed_dates.notna().mean() >= 0.9:
            converted[column] = pd.to_datetime(series, errors="coerce", format="mixed")

    return converted


def read_csv(path: Path, options: ConvertOptions) -> pd.DataFrame:
    encoding = options.encoding or detect_encoding(path)
    delimiter = options.delimiter or detect_delimiter(path, encoding)

    with path.open("r", encoding=encoding, errors="replace", newline="") as handle:
        rows = list(csv.reader(handle, delimiter=delimiter, skipinitialspace=True))

    first_data_row = next((index for index, row in enumerate(rows) if any(cell.strip() for cell in row)), None)
    if first_data_row is None:
        raise ValueError(f"CSV file is empty: {path}")

    header = rows[first_data_row]
    data_rows = rows[first_data_row + 1 :]
    width = max([len(header), *(len(row) for row in data_rows)] or [len(header)])

    if len(header) < width:
        header = [*header, *(f"Extra Column {index + 1}" for index in range(len(header), width))]

    normalized_rows = [
        [*row, *([""] * (width - len(row)))] if len(row) < width else row[:width]
        for row in data_rows
    ]

    return pd.DataFrame(normalized_rows, columns=header, dtype="string")


def sanitize_sheet_name(path: Path, used: set[str]) -> str:
    base = re.sub(r"[\[\]\:\*\?\/\\]", "_", path.stem).strip() or "Sheet"
    base = base[:EXCEL_MAX_SHEET_NAME_LENGTH]
    return make_unique_sheet_name(base, used)


def make_unique_sheet_name(base: str, used: set[str]) -> str:
    sheet_name = base[:EXCEL_MAX_SHEET_NAME_LENGTH] or "Sheet"
    suffix = 2

    while sheet_name in used:
        suffix_text = f"_{suffix}"
        sheet_name = f"{base[: EXCEL_MAX_SHEET_NAME_LENGTH - len(suffix_text)]}{suffix_text}"
        suffix += 1

    used.add(sheet_name)
    return sheet_name


def on_progress_sheet_name(csv_path: Path, used: set[str] | None = None) -> str:
    reference_date = reference_date_from_csv_path(csv_path)
    preferred = f"{ON_PROGRESS_SHEET_PREFIX} {reference_date.day} {reference_date.strftime('%b')}"

    if used is None:
        return preferred[:EXCEL_MAX_SHEET_NAME_LENGTH]

    return make_unique_sheet_name(preferred, used)


def resolve_vlookup_workbook() -> Path:
    lookup_dir = Path(__file__).resolve().parent / DEFAULT_VLOOKUP_DIR
    candidates = sorted(
        path for path in lookup_dir.glob("*.xlsx") if path.is_file() and not path.name.startswith("~$")
    )
    if not candidates:
        raise FileNotFoundError(f"No lookup workbook found in: {lookup_dir}")

    return max(candidates, key=lambda path: path.stat().st_mtime)


def lookup_workbook_for_options(options: ConvertOptions) -> Path:
    return options.lookup_workbook or resolve_vlookup_workbook()


def phase_lookup_header(lookup_workbook: Path) -> str:
    match = re.search(r"Daily Tracking\s+(.+)$", lookup_workbook.stem, flags=re.IGNORECASE)
    if match:
        return f"{PHASE_HEADER_PREFIX} {match.group(1).strip()}"

    return PHASE_HEADER_PREFIX


def remember_first_mapping(mapping: dict[str, str], key: object, value: object) -> None:
    key_text = re.sub(r"\s+", " ", str(key).strip())
    if key_text and key_text not in mapping and not pd.isna(value):
        mapping[key_text] = str(value).strip()


def row_value(row: pd.Series, header: str) -> object:
    return row[header] if header in row.index else pd.NA


def normalize_sales_name_key(value: object) -> str:
    normalized = re.sub(r"[^a-z0-9]+", " ", str(value).lower()).strip()
    return re.sub(r"\s+", " ", normalized)


def sales_name_alias_keys(value: object) -> set[str]:
    normalized = normalize_sales_name_key(value)
    if not normalized:
        return set()

    keys = {normalized}
    tokens = normalized.split()
    if len(tokens) >= 2 and len(tokens[-1]) > 1:
        keys.add(" ".join([*tokens[:-1], tokens[-1][0]]))
    return keys


def remember_sales_alias_mapping(mapping: dict[str, str], sales_name: object, value: object) -> None:
    for key in sales_name_alias_keys(sales_name):
        remember_first_mapping(mapping, key, value)


def remember_canonical_sales_name(mapping: dict[str, str], sales_name: object) -> None:
    if pd.isna(sales_name):
        return

    display_name = str(sales_name).strip()
    if not display_name:
        return

    for key in sales_name_alias_keys(display_name):
        current = mapping.get(key)
        if (
            current is None
            or len(display_name) > len(current)
            or (current.isupper() and not display_name.isupper() and len(display_name) == len(current))
        ):
            mapping[key] = display_name


def sales_alias_match_score(alias: str, canonical: str) -> float:
    alias_key = normalize_sales_name_key(alias)
    canonical_key = normalize_sales_name_key(canonical)
    if not alias_key or not canonical_key or alias_key == "-":
        return 0.0

    if alias_key == canonical_key:
        return 1.0

    alias_tokens = alias_key.split()
    canonical_tokens = canonical_key.split()
    if len(alias_tokens) >= 2 and len(alias_tokens) <= len(canonical_tokens):
        token_match = True
        for index, token in enumerate(alias_tokens):
            canonical_token = canonical_tokens[index]
            if token == canonical_token:
                continue
            if index == len(alias_tokens) - 1 and len(token) == 1 and canonical_token.startswith(token):
                continue
            token_match = False
            break
        if token_match:
            return max(0.90, len(alias_tokens) / len(canonical_tokens))

    similarity = SequenceMatcher(None, alias_key, canonical_key).ratio()
    return similarity if similarity >= 0.92 else 0.0


def add_sales_alias_if_unique(
    alias_name: object,
    complete_sales: list[dict[str, str]],
    canonical_sales_mapping: dict[str, str],
    group_sales_mapping: dict[str, str],
    division_sales_mapping: dict[str, str],
    segment_sales_mapping: dict[str, str],
) -> None:
    alias_key = normalize_sales_name_key(alias_name)
    if not alias_key or alias_key in canonical_sales_mapping:
        return

    scored_by_sales: dict[str, tuple[float, dict[str, str]]] = {}
    for record in complete_sales:
        score = sales_alias_match_score(alias_name, record[SALES_HEADER])
        if score <= 0:
            continue

        sales_key = normalize_sales_name_key(record[SALES_HEADER])
        current = scored_by_sales.get(sales_key)
        if current is None or score > current[0]:
            scored_by_sales[sales_key] = (score, record)

    scored = sorted(scored_by_sales.values(), key=lambda item: item[0], reverse=True)
    if not scored:
        return

    best_score, best_record = scored[0]
    second_score = scored[1][0] if len(scored) > 1 else 0.0
    if best_score < 0.90 or best_score - second_score < 0.03:
        return

    for key in sales_name_alias_keys(alias_name):
        canonical_sales_mapping[key] = best_record[SALES_HEADER]
        group_sales_mapping[key] = best_record[LOOKUP_GROUP_SALES_HEADER]
        division_sales_mapping[key] = best_record[LOOKUP_DIVISION_SALES_HEADER]
        segment_sales_mapping[key] = best_record[LOOKUP_SEGMENT_SALES_HEADER]


def load_lookup_mappings(lookup_workbook: Path) -> LookupMappings:
    lookup_df = pd.read_excel(lookup_workbook, sheet_name=VLOOKUP_SHEET_NAME, dtype="string")
    lookup_df.columns = make_unique_columns(lookup_df.columns, normalize=True)

    missing_headers = [header for header in LOOKUP_REQUIRED_HEADERS if header not in lookup_df.columns]
    if missing_headers:
        raise ValueError(
            f"Lookup workbook sheet '{VLOOKUP_SHEET_NAME}' is missing required columns: "
            f"{', '.join(missing_headers)}"
        )
    for optional_header in LOOKUP_OPTIONAL_HEADERS:
        if optional_header not in lookup_df.columns:
            lookup_df[optional_header] = pd.NA

    pm_mapping: dict[str, str] = {}
    dept_sd_mapping: dict[str, str] = {}
    dept_sd_by_quo_mapping: dict[str, str] = {}
    service_delivery_div_mapping: dict[str, str] = {}
    service_delivery_div_by_quo_mapping: dict[str, str] = {}
    status_mapping: dict[str, str] = {}
    phase_mapping: dict[str, str] = {}
    process_mapping: dict[str, str] = {}
    process_adjustment_mapping: dict[str, str] = {}
    product_category_mapping: dict[str, str] = {}
    sales_mapping: dict[str, str] = {}
    canonical_sales_mapping: dict[str, str] = {}
    group_sales_mapping: dict[str, str] = {}
    group_sales_by_quo_mapping: dict[str, str] = {}
    division_sales_mapping: dict[str, str] = {}
    division_sales_by_quo_mapping: dict[str, str] = {}
    segment_sales_mapping: dict[str, str] = {}
    segment_sales_by_quo_mapping: dict[str, str] = {}
    target_so_complete_date_mapping: dict[str, str] = {}
    quo_keys: set[str] = set()
    complete_sales_records: list[dict[str, str]] = []
    complete_sales_record_keys: set[str] = set()
    sales_alias_candidates: set[str] = set()
    mapping_headers = list(LOOKUP_REQUIRED_HEADERS)
    mapping_headers.extend(header for header in LOOKUP_OPTIONAL_HEADERS if header in lookup_df.columns)
    if STATUS_HEADER in lookup_df.columns:
        mapping_headers.append(STATUS_HEADER)
    if PROCESS_HEADER in lookup_df.columns:
        mapping_headers.append(PROCESS_HEADER)
    lookup_target_date_header = next(
        (header for header in TARGET_SO_COMPLETE_DATE_HEADERS if header in lookup_df.columns),
        None,
    )
    if lookup_target_date_header is not None:
        mapping_headers.append(lookup_target_date_header)

    for _, row in lookup_df[mapping_headers].iterrows():
        pm_value = str(row[PM_HEADER]).strip()
        if pm_value and not pd.isna(row[PM_HEADER]):
            remember_first_mapping(dept_sd_mapping, pm_value, row[DEPT_SD_HEADER])
            remember_first_mapping(service_delivery_div_mapping, pm_value, row[LOOKUP_SERVICE_DELIVERY_DIV_HEADER])

        quo_value = re.sub(r"\s+", " ", str(row[QUO_HEADER]).strip())
        if quo_value and not pd.isna(row[QUO_HEADER]):
            quo_keys.add(quo_value)
        remember_first_mapping(pm_mapping, quo_value, row[PM_HEADER])
        remember_first_mapping(dept_sd_by_quo_mapping, quo_value, row[DEPT_SD_HEADER])
        remember_first_mapping(service_delivery_div_by_quo_mapping, quo_value, row[LOOKUP_SERVICE_DELIVERY_DIV_HEADER])
        if STATUS_HEADER in lookup_df.columns:
            remember_first_mapping(status_mapping, quo_value, row[STATUS_HEADER])
        remember_first_mapping(phase_mapping, quo_value, row[PHASE_HEADER_PREFIX])
        if PROCESS_HEADER in lookup_df.columns:
            remember_first_mapping(process_mapping, quo_value, row[PROCESS_HEADER])
        remember_first_mapping(process_adjustment_mapping, quo_value, row[PROCESS_ADJUSTMENT_HEADER])
        remember_first_mapping(product_category_mapping, quo_value, row[PRODUCT_CATEGORY_HEADER])
        remember_first_mapping(sales_mapping, quo_value, row[SALES_HEADER])
        remember_first_mapping(group_sales_by_quo_mapping, quo_value, row_value(row, LOOKUP_GROUP_SALES_HEADER))
        remember_first_mapping(division_sales_by_quo_mapping, quo_value, row_value(row, LOOKUP_DIVISION_SALES_HEADER))
        remember_first_mapping(segment_sales_by_quo_mapping, quo_value, row_value(row, LOOKUP_SEGMENT_SALES_HEADER))
        if lookup_target_date_header is not None:
            remember_first_mapping(
                target_so_complete_date_mapping,
                quo_value,
                row[lookup_target_date_header],
            )

        sales_value = str(row[SALES_HEADER]).strip()
        if sales_value and not pd.isna(row[SALES_HEADER]):
            group_sales_value = row_value(row, LOOKUP_GROUP_SALES_HEADER)
            division_sales_value = row_value(row, LOOKUP_DIVISION_SALES_HEADER)
            segment_sales_value = row_value(row, LOOKUP_SEGMENT_SALES_HEADER)
            has_complete_sales_hierarchy = (
                not pd.isna(group_sales_value)
                and not pd.isna(division_sales_value)
                and not pd.isna(segment_sales_value)
            )
            if has_complete_sales_hierarchy:
                sales_record_key = normalize_sales_name_key(sales_value)
                complete_record = {
                    SALES_HEADER: sales_value,
                    LOOKUP_GROUP_SALES_HEADER: str(group_sales_value).strip(),
                    LOOKUP_DIVISION_SALES_HEADER: str(division_sales_value).strip(),
                    LOOKUP_SEGMENT_SALES_HEADER: str(segment_sales_value).strip(),
                }
                if sales_record_key not in complete_sales_record_keys:
                    complete_sales_records.append(complete_record)
                    complete_sales_record_keys.add(sales_record_key)
                remember_canonical_sales_name(canonical_sales_mapping, sales_value)
                remember_sales_alias_mapping(group_sales_mapping, sales_value, group_sales_value)
                remember_sales_alias_mapping(division_sales_mapping, sales_value, division_sales_value)
                remember_sales_alias_mapping(segment_sales_mapping, sales_value, segment_sales_value)
            else:
                sales_alias_candidates.add(sales_value)

    for sales_alias in sales_alias_candidates:
        add_sales_alias_if_unique(
            sales_alias,
            complete_sales_records,
            canonical_sales_mapping,
            group_sales_mapping,
            division_sales_mapping,
            segment_sales_mapping,
        )

    return LookupMappings(
        quo_keys=quo_keys,
        pm=pm_mapping,
        dept_sd=dept_sd_mapping,
        dept_sd_by_quo=dept_sd_by_quo_mapping,
        service_delivery_div=service_delivery_div_mapping,
        service_delivery_div_by_quo=service_delivery_div_by_quo_mapping,
        status=status_mapping,
        phase=phase_mapping,
        process=process_mapping,
        process_adjustment=process_adjustment_mapping,
        product_category=product_category_mapping,
        sales=sales_mapping,
        canonical_sales=canonical_sales_mapping,
        group_sales=group_sales_mapping,
        group_sales_by_quo=group_sales_by_quo_mapping,
        division_sales=division_sales_mapping,
        division_sales_by_quo=division_sales_by_quo_mapping,
        segment_sales=segment_sales_mapping,
        segment_sales_by_quo=segment_sales_by_quo_mapping,
        target_so_complete_date=target_so_complete_date_mapping,
        phase_header=phase_lookup_header(lookup_workbook),
        reference_target_period=next(
            (period for column in lookup_df.columns for period in (target_header_period(str(column)),) if period is not None),
            None,
        ),
    )


def phase_from_status(status_values: pd.Series) -> pd.Series:
    normalized_status = status_values.astype("string").str.strip().map(normalize_header_key)
    phase_mapping = {
        "allocationiepcapacity": "03-Allocation",
        "cancel": "Cancel",
        "commercialissue": "04-Pre Installation",
        "depositbucket": "07-UAT On Hold",
        "installation": "06-Installation",
        "lastmileinstallation": "05-Customer Preparation",
        "new": "00-New",
        "onholdallocation": "03-Allocation",
        "onholdcustomerpreparation": "05-Customer Preparation",
        "onholdinstallation": "06-Installation",
        "onholdpreinstallation": "04-Pre Installation",
        "onholdsurvey": "02-Survey",
        "presalesverificationtechnical": "01-Presales",
        "proposetocancelquote": "Cancel",
        "proposetocancelso": "Cancel",
        "scheduledforsurvey": "02-Survey",
        "socomplete": "SO Complete",
        "survey": "02-Survey",
        "uatonhold": "07-UAT On Hold",
        "waitingso": "04-Pre Installation",
    }
    return pd.Series(normalized_status.map(phase_mapping), index=status_values.index, dtype="string")


def apply_current_status_phase_overrides(
    result: pd.DataFrame,
    phase_header: str,
    previous_status: pd.Series | None = None,
    *,
    source_phase: pd.Series | None = None,
) -> None:
    if STATUS_HEADER not in result.columns or phase_header not in result.columns:
        return

    derived_phase = phase_from_status(result[STATUS_HEADER])
    phase_names = {
        normalize_header_key(alias): phase
        for phase in PIVOT_PHASE_ORDER
        for alias in (phase, re.sub(r"^\d{2}-", "", phase))
    }
    current = result[phase_header] if source_phase is None else source_phase
    explicit_phase = current.fillna("").astype("string").map(normalize_header_key).map(phase_names)
    # Use an explicit current Phase; derive from Status only when Phase is unavailable.
    resolved = explicit_phase.where(explicit_phase.notna(), derived_phase)
    has_current_phase = resolved.notna()
    result.loc[has_current_phase, phase_header] = resolved.loc[has_current_phase]


def apply_current_month_process_adjustment_overrides(
    result: pd.DataFrame, reference_date: date, *, source_process: pd.Series | None = None,
    rebuild_period: bool = False,
) -> None:
    required_columns = {PROCESS_HEADER, PROCESS_ADJUSTMENT_HEADER}
    if not required_columns.issubset(result.columns):
        return

    # Classify the export before display-only history fills a blank Process.
    process_source = source_process if rebuild_period and source_process is not None else result[PROCESS_HEADER]
    process_values = process_source.fillna("")
    process_values = process_values.astype("string").str.strip().map(normalize_header_key)
    inferred_new_registration = process_values.eq("newregistration")
    classification = inferred_new_registration.map({True: "New Reg", False: "Non New Reg"})
    if rebuild_period:
        result[PROCESS_ADJUSTMENT_HEADER] = classification
    else:
        missing = result[PROCESS_ADJUSTMENT_HEADER].astype('string').fillna('').str.strip().eq('')
        has_process = process_values.ne('')
        result.loc[missing & has_process, PROCESS_ADJUSTMENT_HEADER] = classification.loc[missing & has_process]


def fill_missing_with_quo_lookup(
    current_values: pd.Series,
    quo_values: pd.Series,
    previous_mapping: dict[str, str],
) -> pd.Series:
    """Keep today's populated value and use yesterday only when it is blank."""
    current = current_values.astype("string")
    previous = pd.Series(quo_values.map(previous_mapping), index=current.index, dtype="string")
    has_current = current.notna() & current.str.strip().ne("")
    return current.where(has_current, previous)


def apply_lookup_values(df: pd.DataFrame, mappings: LookupMappings) -> pd.DataFrame:
    if PM_HEADER not in df.columns and QUO_HEADER not in df.columns:
        return df

    result = df.copy()
    quo_values = (
        result[QUO_HEADER].astype("string").str.strip().str.replace(r"\s+", " ", regex=True)
        if QUO_HEADER in result.columns
        else None
    )

    def overlay_lookup(existing: pd.Series, mapped: pd.Series) -> pd.Series:
        mapped_values = pd.Series(mapped, index=existing.index, dtype="string")
        has_mapping = mapped_values.notna()
        return existing.astype("string").where(~has_mapping, mapped_values)

    def prefer_quo_lookup(
        quo_mapping: dict[str, str],
        fallback: pd.Series | None = None,
        preserve_known_blank: bool = False,
    ) -> pd.Series:
        if quo_values is None:
            return pd.Series(pd.NA, index=result.index, dtype="string")

        mapped_by_quo = pd.Series(quo_values.map(quo_mapping), index=result.index, dtype="string")
        has_quo_value = mapped_by_quo.notna() & mapped_by_quo.astype("string").str.strip().ne("")
        if fallback is None:
            mapped = pd.Series(pd.NA, index=result.index, dtype="string")
        else:
            mapped = pd.Series(fallback, index=result.index, dtype="string")

        mapped.loc[has_quo_value] = mapped_by_quo.loc[has_quo_value]
        if preserve_known_blank:
            known_quo = quo_values.isin(mappings.quo_keys)
            mapped.loc[known_quo & ~has_quo_value] = ""
        return mapped

    if quo_values is not None and PM_HEADER in result.columns:
        result[PM_HEADER] = fill_missing_with_quo_lookup(
            result[PM_HEADER],
            quo_values,
            mappings.pm,
        )

    pm_values = result[PM_HEADER].astype("string").str.strip() if PM_HEADER in result.columns else None

    if DEPT_SD_HEADER in result.columns and pm_values is not None:
        looked_up_dept_sd = pd.Series(pm_values.map(mappings.dept_sd), index=result.index, dtype="string")
        if quo_values is not None:
            looked_up_dept_sd = prefer_quo_lookup(
                mappings.dept_sd_by_quo,
                looked_up_dept_sd,
                preserve_known_blank=True,
            )
        result[DEPT_SD_HEADER] = overlay_lookup(result[DEPT_SD_HEADER], looked_up_dept_sd)

    if pm_values is not None:
        looked_up_service_delivery_div = pd.Series(pm_values.map(mappings.service_delivery_div), index=result.index, dtype="string")
        if quo_values is not None:
            looked_up_service_delivery_div = prefer_quo_lookup(
                mappings.service_delivery_div_by_quo,
                looked_up_service_delivery_div,
                preserve_known_blank=True,
            )
        if SERVICE_DELIVERY_DIV_HEADER in result.columns:
            result[SERVICE_DELIVERY_DIV_HEADER] = overlay_lookup(
                result[SERVICE_DELIVERY_DIV_HEADER],
                looked_up_service_delivery_div,
            )
        else:
            insert_at = result.columns.get_loc(DEPT_SD_HEADER) + 1 if DEPT_SD_HEADER in result.columns else len(result.columns)
            result.insert(insert_at, SERVICE_DELIVERY_DIV_HEADER, looked_up_service_delivery_div)

    if quo_values is not None and PROCESS_HEADER in result.columns:
        process_values = result[PROCESS_HEADER].astype("string").str.strip()
        missing_process = process_values.isna() | process_values.eq("")
        looked_up_process = pd.Series(quo_values.map(mappings.process), index=result.index, dtype="string")
        has_lookup_process = looked_up_process.notna() & looked_up_process.astype("string").str.strip().ne("")
        result.loc[missing_process & has_lookup_process, PROCESS_HEADER] = looked_up_process.loc[
            missing_process & has_lookup_process
        ]

    if quo_values is not None and SALES_HEADER in result.columns:
        result[SALES_HEADER] = prefer_quo_lookup(mappings.sales, result[SALES_HEADER], preserve_known_blank=True)

    if SALES_HEADER in result.columns:
        sales_values = result[SALES_HEADER].astype("string").str.strip()
        sales_alias_keys = sales_values.map(normalize_sales_name_key)
        canonical_sales = pd.Series(sales_alias_keys.map(mappings.canonical_sales), index=result.index, dtype="string")
        result[SALES_HEADER] = overlay_lookup(result[SALES_HEADER], canonical_sales)
        sales_values = result[SALES_HEADER].astype("string").str.strip()
        sales_alias_keys = sales_values.map(normalize_sales_name_key)
        looked_up_group_sales = pd.Series(
            sales_alias_keys.map(mappings.group_sales),
            index=result.index,
            dtype="string",
        )
        sales_group_sales = looked_up_group_sales.copy()
        if quo_values is not None:
            looked_up_group_sales = prefer_quo_lookup(
                mappings.group_sales_by_quo,
                looked_up_group_sales,
                preserve_known_blank=True,
            )
            blank_group_sales = looked_up_group_sales.astype("string").str.strip().eq("")
            looked_up_group_sales.loc[blank_group_sales & sales_group_sales.notna()] = sales_group_sales.loc[
                blank_group_sales & sales_group_sales.notna()
            ]
        if GROUP_SALES_HEADER in result.columns:
            result[GROUP_SALES_HEADER] = overlay_lookup(result[GROUP_SALES_HEADER], looked_up_group_sales)

        looked_up_division_sales = pd.Series(
            sales_alias_keys.map(mappings.division_sales),
            index=result.index,
            dtype="string",
        )
        sales_division_sales = looked_up_division_sales.copy()
        if quo_values is not None:
            looked_up_division_sales = prefer_quo_lookup(
                mappings.division_sales_by_quo,
                looked_up_division_sales,
                preserve_known_blank=True,
            )
            blank_division_sales = looked_up_division_sales.astype("string").str.strip().eq("")
            looked_up_division_sales.loc[blank_division_sales & sales_division_sales.notna()] = sales_division_sales.loc[
                blank_division_sales & sales_division_sales.notna()
            ]
        if DIVISION_SALES_HEADER in result.columns:
            result[DIVISION_SALES_HEADER] = overlay_lookup(result[DIVISION_SALES_HEADER], looked_up_division_sales)
        else:
            insert_at = result.columns.get_loc(GROUP_SALES_HEADER) + 1 if GROUP_SALES_HEADER in result.columns else len(result.columns)
            result.insert(insert_at, DIVISION_SALES_HEADER, looked_up_division_sales)

        looked_up_segment_sales = pd.Series(
            sales_alias_keys.map(mappings.segment_sales),
            index=result.index,
            dtype="string",
        )
        sales_segment_sales = looked_up_segment_sales.copy()
        if quo_values is not None:
            looked_up_segment_sales = prefer_quo_lookup(
                mappings.segment_sales_by_quo,
                looked_up_segment_sales,
                preserve_known_blank=True,
            )
            blank_segment_sales = looked_up_segment_sales.astype("string").str.strip().eq("")
            looked_up_segment_sales.loc[blank_segment_sales & sales_segment_sales.notna()] = sales_segment_sales.loc[
                blank_segment_sales & sales_segment_sales.notna()
            ]
        if SEGMENT_SALES_HEADER in result.columns:
            result[SEGMENT_SALES_HEADER] = overlay_lookup(result[SEGMENT_SALES_HEADER], looked_up_segment_sales)

    if quo_values is not None:
        source_phase = result.get(PHASE_HEADER_PREFIX, result.get(mappings.phase_header))
        source_phase = None if source_phase is None else source_phase.copy()
        looked_up_phase = pd.Series(quo_values.map(mappings.phase), index=result.index, dtype="string")
        looked_up_status = pd.Series(quo_values.map(mappings.status), index=result.index, dtype="string")
        if mappings.phase_header in result.columns:
            result[mappings.phase_header] = overlay_lookup(result[mappings.phase_header], looked_up_phase)
        else:
            insert_at = result.columns.get_loc(STATUS_HEADER) + 1 if STATUS_HEADER in result.columns else len(result.columns)
            result.insert(insert_at, mappings.phase_header, looked_up_phase)

        process_adjustment_fallback = (
            result[PROCESS_ADJUSTMENT_HEADER]
            if PROCESS_ADJUSTMENT_HEADER in result.columns
            else pd.Series(pd.NA, index=result.index, dtype="string")
        )
        looked_up_process_adjustment = prefer_quo_lookup(
            mappings.process_adjustment,
            process_adjustment_fallback,
            preserve_known_blank=True,
        )
        if PROCESS_ADJUSTMENT_HEADER in result.columns:
            result[PROCESS_ADJUSTMENT_HEADER] = overlay_lookup(
                result[PROCESS_ADJUSTMENT_HEADER],
                looked_up_process_adjustment,
            )
        else:
            insert_at = result.columns.get_loc(PROCESS_HEADER) + 1 if PROCESS_HEADER in result.columns else len(result.columns)
            result.insert(insert_at, PROCESS_ADJUSTMENT_HEADER, looked_up_process_adjustment)

        apply_current_status_phase_overrides(
            result, mappings.phase_header, looked_up_status, source_phase=source_phase,
        )

        if PRODUCT_CATEGORY_HEADER in result.columns:
            result[PRODUCT_CATEGORY_HEADER] = overlay_lookup(
                result[PRODUCT_CATEGORY_HEADER],
                prefer_quo_lookup(
                    mappings.product_category,
                    result[PRODUCT_CATEGORY_HEADER],
                    preserve_known_blank=True,
                ),
            )

    return result


def apply_previous_target_date_fallback(
    df: pd.DataFrame,
    mappings: LookupMappings,
    reference_date: date,
) -> pd.DataFrame:
    """Replace implausible future target dates with a valid prior-day value."""
    if QUO_HEADER not in df.columns or not mappings.target_so_complete_date:
        return df

    target_date_header = next((header for header in TARGET_SO_COMPLETE_DATE_HEADERS if header in df.columns), None)
    if target_date_header is None:
        return df

    result = df.copy()
    quo_values = result[QUO_HEADER].astype("string").str.strip().str.replace(r"\s+", " ", regex=True)
    current_dates = pd.to_datetime(result[target_date_header], errors="coerce", format="mixed")
    previous_values = pd.Series(quo_values.map(mappings.target_so_complete_date), index=result.index, dtype="string")
    previous_dates = pd.to_datetime(previous_values, errors="coerce", format="mixed")
    maximum_year = reference_date.year + MAX_REASONABLE_TARGET_YEARS_AHEAD

    implausible_current = current_dates.notna() & current_dates.dt.year.gt(maximum_year)
    valid_previous = (
        previous_dates.notna()
        & previous_dates.dt.year.ge(MIN_VALID_TARGET_DATE.year)
        & previous_dates.dt.year.le(maximum_year)
    )
    fallback_rows = implausible_current & valid_previous
    if not fallback_rows.any():
        return result

    result.loc[fallback_rows, target_date_header] = previous_values.loc[fallback_rows]
    target_header = next((column for column in result.columns if str(column).startswith("TARGET")), None)
    if target_header is not None:
        fallback_buckets = current_target_values(previous_dates, reference_date)
        result.loc[fallback_rows, target_header] = fallback_buckets.loc[fallback_rows]

    return result


def write_excel_sheet(
    writer: pd.ExcelWriter,
    df: pd.DataFrame,
    sheet_name: str,
    mappings: LookupMappings,
) -> pd.DataFrame:
    df = apply_lookup_values(df, mappings)
    df.to_excel(writer, sheet_name=sheet_name, index=False)
    worksheet = writer.sheets[sheet_name]
    apply_target_so_complete_date_filter_format(worksheet, df)
    apply_worksheet_presentation(worksheet)
    return df


def pivot_template_target_header(csv_path: Path) -> str:
    reference_date = reference_date_from_csv_path(csv_path)
    return f"TARGET  Detemined as 1 {reference_date.strftime('%b')} {reference_date.strftime('%y')}"


def add_pivot_template_compatibility_columns(
    df: pd.DataFrame,
    csv_path: Path,
    target_header: str,
    phase_header: str,
) -> tuple[pd.DataFrame, set[str]]:
    """Add hidden source fields required by the copied PIVOT sheet."""
    result = df.copy()
    hidden_columns: set[str] = set()

    short_target_header = pivot_template_target_header(csv_path)
    if target_header and target_header in result.columns and short_target_header not in result.columns:
        result[short_target_header] = result[target_header]
        hidden_columns.add(short_target_header)

    if SERVICE_DELIVERY_DIV_HEADER in result.columns:
        if PIVOT_TEMPLATE_SERVICE_DELIVERY_DIV_HEADER in result.columns:
            existing_values = result[PIVOT_TEMPLATE_SERVICE_DELIVERY_DIV_HEADER]
            result[PIVOT_TEMPLATE_SERVICE_DELIVERY_DIV_HEADER] = existing_values.where(
                existing_values.notna(),
                result[SERVICE_DELIVERY_DIV_HEADER],
            )
            result = result.drop(columns=[SERVICE_DELIVERY_DIV_HEADER])
        else:
            result = result.rename(
                columns={SERVICE_DELIVERY_DIV_HEADER: PIVOT_TEMPLATE_SERVICE_DELIVERY_DIV_HEADER}
            )

    if phase_header in result.columns:
        if PHASE_HEADER_PREFIX not in result.columns:
            hidden_columns.add(PHASE_HEADER_PREFIX)
        result[PHASE_HEADER_PREFIX] = result[phase_header]

    return result, hidden_columns


def hide_worksheet_columns(worksheet, hidden_columns: set[str]) -> None:
    if not hidden_columns:
        return

    for cell in worksheet[1]:
        if cell.value in hidden_columns:
            worksheet.column_dimensions[get_column_letter(cell.column)].hidden = True


def coerce_numeric_columns_for_pivots(df: pd.DataFrame) -> pd.DataFrame:
    result = df.copy()
    for column in ("MRC",):
        if column not in result.columns:
            continue

        cleaned = (
            result[column]
            .astype("string")
            .str.strip()
            .str.replace(",", "", regex=False)
            .str.replace(" ", "", regex=False)
        )
        result[column] = pd.to_numeric(cleaned, errors="coerce")

    return result


def write_all_order_sheet_for_template(
    writer: pd.ExcelWriter,
    df: pd.DataFrame,
    csv_path: Path,
    mappings: LookupMappings,
) -> tuple[pd.DataFrame, set[str]]:
    output_df, hidden_columns = prepare_all_order_dataframe_for_template(df, csv_path, mappings)
    output_df.to_excel(writer, sheet_name=VLOOKUP_SHEET_NAME, index=False)
    worksheet = writer.sheets[VLOOKUP_SHEET_NAME]
    apply_target_so_complete_date_filter_format(worksheet, output_df)
    apply_worksheet_presentation(worksheet)
    hide_worksheet_columns(worksheet, hidden_columns)
    return output_df, hidden_columns


def prepare_all_order_dataframe_for_template(
    df: pd.DataFrame,
    csv_path: Path,
    mappings: LookupMappings,
) -> tuple[pd.DataFrame, set[str]]:
    output_df = apply_lookup_values(df, mappings)
    reference_date = reference_date_from_csv_path(csv_path)
    output_df = apply_previous_target_date_fallback(output_df, mappings, reference_date)
    current_period = next(
        (period for column in output_df.columns for period in (target_header_period(str(column)),) if period is not None),
        None,
    )
    previous_period = getattr(mappings, 'reference_target_period', None)
    apply_current_month_process_adjustment_overrides(
        output_df, reference_date, source_process=df.get(PROCESS_HEADER),
        rebuild_period=previous_period is not None and current_period is not None and previous_period != current_period,
    )
    output_df = coerce_numeric_columns_for_pivots(output_df)
    target_header = next((column for column in output_df.columns if str(column).startswith("TARGET")), "")
    return add_pivot_template_compatibility_columns(
        output_df,
        csv_path,
        target_header,
        mappings.phase_header,
    )


def write_on_progress_sheet(writer: pd.ExcelWriter, df: pd.DataFrame, csv_path: Path, sheet_name: str) -> None:
    target_header = next((column for column in df.columns if str(column).startswith("TARGET")), None)
    if target_header is None or QUO_HEADER not in df.columns or PHASE_HEADER_PREFIX not in df.columns:
        return

    reference_date = reference_date_from_csv_path(csv_path)
    month_name = reference_date.strftime("%B")
    target_month_label = f"Target {month_name}"
    source_month_label = f"This {month_name}"
    filtered_all = df.copy()
    if YEAR_FAB_UPLOAD_HEADER in filtered_all.columns:
        year_values = filtered_all[YEAR_FAB_UPLOAD_HEADER].astype("string").fillna("")
        filtered_all = filtered_all[~year_values.map(is_excluded_year_fab_upload_value)]

    filtered_table_2 = filtered_all.copy()
    if PHASE_HEADER_PREFIX in filtered_table_2.columns:
        phase_values = filtered_table_2[PHASE_HEADER_PREFIX].astype("string").str.strip().str.lower()
        filtered_table_2 = filtered_table_2[~phase_values.isin({"cancel", "so complete"})]

    pivot_all = pd.pivot_table(
        filtered_all,
        index=target_header,
        values=QUO_HEADER,
        aggfunc="count",
        fill_value=0,
    )
    counts_all = {str(index): int(row[QUO_HEADER]) for index, row in pivot_all.iterrows()}
    if source_month_label in counts_all:
        counts_all[target_month_label] = counts_all.pop(source_month_label)

    pivot_table_2 = pd.pivot_table(
        filtered_table_2,
        index=target_header,
        values=QUO_HEADER,
        aggfunc="count",
        fill_value=0,
    )
    counts_table_2 = {str(index): int(row[QUO_HEADER]) for index, row in pivot_table_2.iterrows()}
    if source_month_label in counts_table_2:
        counts_table_2[target_month_label] = counts_table_2.pop(source_month_label)

    left_labels = ordered_progress_labels(filtered_all[target_header], [target_month_label, f"After {month_name}"])
    right_labels = ordered_progress_labels(
        filtered_table_2[target_header],
        [f"Before {month_name}", "Target Not Yet Inputted"],
    )

    worksheet = writer.book.create_sheet(title=sheet_name)
    writer.sheets[sheet_name] = worksheet
    worksheet.sheet_properties.tabColor = EXCEL_ON_PROGRESS_TAB_COLOR
    write_on_progress_filters(worksheet, start_col=1, phase_value="(All)")
    write_on_progress_filters(worksheet, start_col=4, phase_value="(Multiple Items)")
    write_on_progress_table(
        worksheet,
        start_row=5,
        start_col=1,
        labels=left_labels,
        counts=counts_all,
    )
    write_on_progress_table(
        worksheet,
        start_row=5,
        start_col=4,
        labels=right_labels,
        counts=counts_table_2,
    )

    autofit_worksheet_columns(worksheet)


def ordered_progress_labels(source: pd.Series, allowed_labels: list[str]) -> list[str]:
    allowed_lookup = {label.lower(): label for label in allowed_labels}
    ordered: list[str] = []
    seen: set[str] = set()

    for value in source.dropna().astype("string").str.strip():
        label = allowed_lookup.get(str(value).lower())
        if label is not None and label not in seen:
            ordered.append(label)
            seen.add(label)

    return [*ordered, *(label for label in allowed_labels if label not in seen)]


def write_on_progress_filters(worksheet, start_col: int, phase_value: str) -> None:
    worksheet.cell(row=1, column=start_col, value=YEAR_FAB_UPLOAD_HEADER)
    worksheet.cell(row=1, column=start_col + 1, value="(Multiple Items)")
    worksheet.cell(row=2, column=start_col, value=PROCESS_ADJUSTMENT_HEADER)
    worksheet.cell(row=2, column=start_col + 1, value="(All)")
    worksheet.cell(row=3, column=start_col, value=PHASE_HEADER_PREFIX)
    worksheet.cell(row=3, column=start_col + 1, value=phase_value)


def write_on_progress_table(
    worksheet,
    start_row: int,
    start_col: int,
    labels: list[str],
    counts: dict[str, int],
) -> None:
    worksheet.cell(row=start_row, column=start_col, value="Row Labels")
    worksheet.cell(row=start_row, column=start_col + 1, value="Count of quo")
    for cell in worksheet[start_row]:
        if cell.column in {start_col, start_col + 1}:
            cell.font = Font(bold=True)

    row_index = start_row + 1
    subtotal = 0
    for label in labels:
        if label not in counts:
            continue

        worksheet.cell(row=row_index, column=start_col, value=label)
        worksheet.cell(row=row_index, column=start_col + 1, value=counts[label])
        subtotal += counts[label]
        row_index += 1

    worksheet.cell(row=row_index, column=start_col, value="Grand Total")
    worksheet.cell(row=row_index, column=start_col + 1, value=subtotal)


def add_pivot_tables_via_com(output_path: Path, on_progress_name: str, target_header: str) -> None:
    """Post-process the saved workbook via the Excel COM API to add real PivotTables."""
    try:
        import win32com.client  # type: ignore
    except ImportError:
        print("[warn] pywin32 not installed – skipping real PivotTable creation.", file=sys.stderr)
        return

    xl = None
    wb = None
    try:
        xl = win32com.client.DispatchEx("Excel.Application")
        xl.Visible = False
        xl.DisplayAlerts = False

        wb = xl.Workbooks.Open(str(output_path.resolve()))
        data_sheet = None
        progress_sheet = None
        for sheet in wb.Sheets:
            if sheet.Name == VLOOKUP_SHEET_NAME:
                data_sheet = sheet
            elif sheet.Name == on_progress_name:
                progress_sheet = sheet

        if data_sheet is None or progress_sheet is None:
            print("[warn] Could not find required sheets for PivotTable creation.", file=sys.stderr)
            return

        # Clear the existing static summary that openpyxl wrote
        progress_sheet.Cells.Clear()

        # Build the PivotCache from the ALL ORDER sheet data range
        data_range = data_sheet.UsedRange
        pivot_cache = wb.PivotCaches().Create(
            SourceType=1,  # xlDatabase
            SourceData=data_range,
        )

        # Constants
        xlRowField   = 1
        xlPageField  = 3
        xlCount      = -4112
        xlTabularRow = 0

        date_match = re.search(r"(\d{1,2}) ([A-Za-z]{3})$", on_progress_name)
        month_short = date_match.group(2) if date_match else ""
        month_full = datetime.strptime(month_short, "%b").strftime("%B") if month_short else ""
        source_month_label = f"This {month_full}" if month_full else ""
        target_month_label = f"Target {month_full}" if month_full else ""

        def _build_pivot(
            top_left_cell,
            table_name: str,
            visible_row_items: list[str] | None = None,
            exclude_phase_values: set[str] | None = None,
        ) -> None:
            table_range = progress_sheet.Range(top_left_cell)
            pt = pivot_cache.CreatePivotTable(
                TableDestination=table_range,
                TableName=table_name,
            )
            pt.ManualUpdate = True

            # --- Filter: YEAR FAB UPLOAD (all except out-of-reporting-scope values) ---
            try:
                year_field = pt.PivotFields(YEAR_FAB_UPLOAD_HEADER)
                year_field.Orientation = xlPageField
                year_field.Position = 1
                year_field.EnableMultiplePageItems = True
                for item in year_field.PivotItems():
                    if is_excluded_year_fab_upload_value(item.Value):
                        item.Visible = False
            except Exception:
                pass

            # --- Filter: Process Adjustment (All) ---
            try:
                process_field = pt.PivotFields(PROCESS_ADJUSTMENT_HEADER)
                process_field.Orientation = xlPageField
                process_field.Position = 2
            except Exception:
                pass

            # --- Filter: Phase (All or multiple items with exclusions) ---
            try:
                phase_field = pt.PivotFields(PHASE_HEADER_PREFIX)
                phase_field.Orientation = xlPageField
                phase_field.Position = 3
                if exclude_phase_values:
                    phase_field.EnableMultiplePageItems = True
                    excluded_lower = {value.lower() for value in exclude_phase_values}
                    for item in phase_field.PivotItems():
                        if str(item.Value).strip().lower() in excluded_lower:
                            item.Visible = False
            except Exception:
                pass

            # --- Row field: TARGET Determined as 1 <Month Year> ---
            try:
                rf = pt.PivotFields(target_header)
                rf.Orientation = xlRowField
                rf.LayoutForm = xlTabularRow
                if visible_row_items:
                    visible_lower = {value.lower() for value in visible_row_items}
                    for item in rf.PivotItems():
                        item_name = str(item.Name).strip()
                        compare_name = target_month_label if item_name == source_month_label else item_name
                        item.Visible = compare_name.lower() in visible_lower
            except Exception:
                pass

            # --- Value field: Count of quo ---
            try:
                df_field = pt.AddDataField(
                    pt.PivotFields(QUO_HEADER),
                    "Count of quo",
                    xlCount,
                )
                df_field.NumberFormat = "0"
            except Exception:
                pass

            try:
                pt.TableStyle2 = "PivotStyleMedium2"
            except Exception:
                pass

            pt.ManualUpdate = False
            pt.Update()

            if source_month_label and target_month_label:
                try:
                    rf = pt.PivotFields(target_header)
                    for item in rf.PivotItems():
                        if str(item.Name).strip() == source_month_label:
                            item.Caption = target_month_label
                except Exception:
                    pass

        _build_pivot(
            "A1",
            f"PivotTable_{on_progress_name}_1",
            visible_row_items=[target_month_label, f"After {month_full}"] if month_full else None,
        )
        _build_pivot(
            "D1",
            f"PivotTable_{on_progress_name}_2",
            visible_row_items=["Target Not Yet Inputted", f"Before {month_full}"] if month_full else None,
            exclude_phase_values={"cancel", "so complete"},
        )

        progress_sheet.Range("A1").Value = YEAR_FAB_UPLOAD_HEADER
        progress_sheet.Range("B1").Value = "(Multiple Items)"
        progress_sheet.Range("A2").Value = PROCESS_ADJUSTMENT_HEADER
        progress_sheet.Range("B2").Value = "(All)"
        progress_sheet.Range("A3").Value = PHASE_HEADER_PREFIX
        progress_sheet.Range("B3").Value = "(All)"
        progress_sheet.Range("D1").Value = YEAR_FAB_UPLOAD_HEADER
        progress_sheet.Range("E1").Value = "(Multiple Items)"
        progress_sheet.Range("D2").Value = PROCESS_ADJUSTMENT_HEADER
        progress_sheet.Range("E2").Value = "(All)"
        progress_sheet.Range("D3").Value = PHASE_HEADER_PREFIX
        progress_sheet.Range("E3").Value = "(Multiple Items)"

        wb.Save()
        print(f"[info] Added PivotTables to '{on_progress_name}' in {output_path.name}")
    except Exception as exc:
        print(f"[warn] Could not add PivotTables via COM: {exc}", file=sys.stderr)
    finally:
        if wb is not None:
            try:
                wb.Close(SaveChanges=False)
            except Exception:
                pass
        if xl is not None:
            try:
                xl.Quit()
            except Exception:
                pass


def resize_pivot_section_banners(pivot_sheet) -> None:
    """Resize each yellow PIVOT title band to its current table width."""
    title_markers = (
        "target complete",
        "status order with aging",
        "delay completion",
        "target after",
        "target not inputted",
    )
    percentage_marker = "percentage of completion"
    used_range = pivot_sheet.UsedRange
    used_values = used_range.Value
    if not used_values:
        return

    if not isinstance(used_values, tuple):
        used_values = ((used_values,),)

    titles: list[tuple[int, int]] = []
    percentage_columns_by_row: dict[int, list[int]] = {}
    for row_offset, row_values in enumerate(used_values, start=used_range.Row):
        if not isinstance(row_values, tuple):
            row_values = (row_values,)
        for column_offset, raw_value in enumerate(row_values, start=used_range.Column):
            normalized_value = str(raw_value or "").strip().lower()
            if any(marker in normalized_value for marker in title_markers):
                titles.append((row_offset, column_offset))
            if percentage_marker in normalized_value:
                percentage_columns_by_row.setdefault(row_offset, []).append(column_offset)

    if not titles:
        return

    pivot_ranges: list[tuple[int, int]] = []
    for pivot_index in range(1, pivot_sheet.PivotTables().Count + 1):
        try:
            table_range = pivot_sheet.PivotTables()(pivot_index).TableRange2
            pivot_ranges.append(
                (
                    int(table_range.Row),
                    int(table_range.Column + table_range.Columns.Count - 1),
                )
            )
        except Exception:
            pass

    titles.sort()
    for title_index, (title_row, title_column) in enumerate(titles):
        next_title_row = titles[title_index + 1][0] if title_index + 1 < len(titles) else 1_048_577
        section_end_columns = [
            end_column
            for pivot_row, end_column in pivot_ranges
            if title_row < pivot_row < next_title_row
        ]
        for percentage_row, percentage_columns in percentage_columns_by_row.items():
            if title_row < percentage_row < next_title_row:
                section_end_columns.extend(percentage_columns)
        if not section_end_columns:
            continue

        desired_end_column = max(section_end_columns)
        title_cell = pivot_sheet.Cells(title_row, title_column)
        title_text = title_cell.Value
        merge_area = title_cell.MergeArea if bool(title_cell.MergeCells) else title_cell
        merge_end_row = int(merge_area.Row + merge_area.Rows.Count - 1)
        old_end_column = int(merge_area.Column + merge_area.Columns.Count - 1)
        if old_end_column == desired_end_column:
            continue

        fill_pattern = merge_area.Interior.Pattern
        fill_color = merge_area.Interior.Color
        border_styles = {}
        for border_index in (7, 8, 9, 10):  # left, top, bottom, right
            border = merge_area.Borders(border_index)
            border_styles[border_index] = (
                border.LineStyle,
                border.Weight,
                border.Color,
            )

        if bool(title_cell.MergeCells):
            merge_area.UnMerge()

        if old_end_column > desired_end_column:
            trailing_range = pivot_sheet.Range(
                pivot_sheet.Cells(title_row, desired_end_column + 1),
                pivot_sheet.Cells(merge_end_row, old_end_column),
            )
            trailing_range.ClearContents()
            trailing_range.Interior.Pattern = -4142  # xlPatternNone
            trailing_range.Borders.LineStyle = -4142  # xlLineStyleNone

        new_merge_area = pivot_sheet.Range(
            pivot_sheet.Cells(title_row, title_column),
            pivot_sheet.Cells(merge_end_row, desired_end_column),
        )
        new_merge_area.Merge()
        new_merge_area.Value = title_text
        new_merge_area.Interior.Pattern = fill_pattern
        new_merge_area.Interior.Color = fill_color
        for border_index, (line_style, weight, color) in border_styles.items():
            border = new_merge_area.Borders(border_index)
            border.LineStyle = line_style
            if line_style != -4142:
                border.Weight = weight
                border.Color = color


def ensure_percentage_completion_column_widths(pivot_sheet) -> None:
    for _, column_index in completion_percentage_headers(pivot_sheet):
        column = pivot_sheet.Columns(column_index)
        if float(column.ColumnWidth) < MIN_PIVOT_PERCENTAGE_COLUMN_WIDTH:
            column.ColumnWidth = MIN_PIVOT_PERCENTAGE_COLUMN_WIDTH


def add_pivot_sheet_via_com(
    output_path: Path,
    source_workbook_path: Path,
    csv_path: Path,
    target_header: str,
    phase_header: str,
) -> None:
    """Build the PIVOT sheet via Excel COM using ALL ORDER as the live data source."""
    try:
        import win32com.client  # type: ignore
    except ImportError:
        print("[warn] pywin32 not installed – skipping PIVOT sheet creation.", file=sys.stderr)
        return

    xl = None
    target_wb = None
    source_wb = None
    try:
        xl = win32com.client.DispatchEx("Excel.Application")
        xl.Visible = False
        xl.DisplayAlerts = False

        target_wb = xl.Workbooks.Open(str(output_path.resolve()))
        source_wb = xl.Workbooks.Open(str(source_workbook_path.resolve()))

        data_sheet = None
        for sheet in target_wb.Sheets:
            if sheet.Name == VLOOKUP_SHEET_NAME:
                data_sheet = sheet
                break

        source_pivot_sheet = None
        for sheet in source_wb.Sheets:
            if sheet.Name == PIVOT_SHEET_NAME:
                source_pivot_sheet = sheet
                break

        if data_sheet is None or source_pivot_sheet is None:
            print("[warn] Could not find ALL ORDER or source PIVOT sheet.", file=sys.stderr)
            return

        pivot_sheet = None
        for sheet in target_wb.Sheets:
            if sheet.Name == PIVOT_SHEET_NAME:
                pivot_sheet = sheet
                break
        if pivot_sheet is None:
            pivot_sheet = target_wb.Worksheets.Add(After=target_wb.Sheets(target_wb.Sheets.Count))
            pivot_sheet.Name = PIVOT_SHEET_NAME
        try:
            pivot_sheet.Cells.Clear()
        except Exception:
            pass
        try:
            pivot_sheet.Tab.Color = int(EXCEL_PIVOT_TAB_COLOR, 16)
        except Exception:
            pass

        used_rows = source_pivot_sheet.UsedRange.Rows.Count
        used_columns = source_pivot_sheet.UsedRange.Columns.Count
        for row_index in range(1, used_rows + 1):
            try:
                pivot_sheet.Rows(row_index).RowHeight = source_pivot_sheet.Rows(row_index).RowHeight
            except Exception:
                pass
        for column_index in range(1, used_columns + 1):
            try:
                pivot_sheet.Columns(column_index).ColumnWidth = source_pivot_sheet.Columns(column_index).ColumnWidth
            except Exception:
                pass

        reference_date = reference_date_from_csv_path(csv_path)
        month_name = reference_date.strftime("%B")
        month_name_upper = month_name.upper()
        month_short = reference_date.strftime("%b")
        year_value = reference_date.year
        year_short = reference_date.strftime("%y")
        target_month_label = f"Target {month_name}"
        before_month_label = f"Before {month_name}"
        after_month_label = f"After {month_name}"
        not_inputted_label = "Target Not Yet Inputted"
        short_target_header = f"TARGET  Detemined as 1 {month_short} {year_short}"

        pivot_sheet.Range("A1").Value = (
            f" TARGET COMPLETE {month_name_upper} {year_value} "
            f"(Based on Dashboard 1 {month_name_upper} {year_value})"
        )
        pivot_sheet.Range("A3").Value = "New Registration "
        pivot_sheet.Range("A109").Value = "Non New Registration "
        pivot_sheet.Range("A178").Value = (
            f"STATUS ORDER WITH AGING FROM RFS COMMIT DATE {month_name_upper} {year_short}"
        )
        pivot_sheet.Range("A368").Value = f"TARGET AFTER {month_name_upper} {year_value}"
        pivot_sheet.Range("E439").Value = "TARGET NOT INPUTTED YET"

        pivot_ranges = [
            "A5:C22",
            "D4:L22",
            "A110:C124",
            "D109:K124",
            "A180:F202",
            "A279:C297",
            "D279:I297",
            "A374:C387",
            "D373:J387",
            "E441:L461",
        ]
        for cell_range in pivot_ranges:
            try:
                pivot_sheet.Range(cell_range).Clear()
            except Exception:
                pass

        headers = [data_sheet.Cells(1, column).Value for column in range(1, data_sheet.UsedRange.Columns.Count + 1)]
        try:
            mrc_column = headers.index("MRC") + 1
        except ValueError:
            mrc_column = None
        if mrc_column is not None:
            for row_index in range(2, data_sheet.UsedRange.Rows.Count + 1):
                cell = data_sheet.Cells(row_index, mrc_column)
                value = cell.Value
                if isinstance(value, str):
                    stripped = value.strip()
                    if re.fullmatch(r"-?\d+(?:\.\d+)?", stripped):
                        try:
                            cell.Value = float(stripped) if "." in stripped else int(stripped)
                        except Exception:
                            pass

        pivot_cache = target_wb.PivotCaches().Create(
            SourceType=1,  # xlDatabase
            SourceData=data_sheet.UsedRange,
        )

        xlRowField = 1
        xlColumnField = 2
        xlPageField = 3
        xlHidden = 0
        xlCount = -4112
        xlSum = -4157
        xlPercent = 2
        def _normalize_item(value) -> str:
            return str(value).strip().lower()

        def _configure_page_field(
            pt,
            field_name: str,
            position: int,
            include_values: set[str] | None = None,
            exclude_values: set[str] | None = None,
            caption: str | None = None,
        ) -> None:
            field = pt.PivotFields(field_name)
            field.Orientation = xlPageField
            field.Position = position
            if caption is not None:
                try:
                    field.Caption = caption
                except Exception:
                    pass
            if include_values is None and exclude_values is None:
                return

            include_normalized = {_normalize_item(value) for value in include_values or set()}
            exclude_normalized = {_normalize_item(value) for value in exclude_values or set()}
            field.EnableMultiplePageItems = True
            try:
                for item in field.PivotItems():
                    item.Visible = True
            except Exception:
                pass

            visible_count = 0
            for item in field.PivotItems():
                item_value = _normalize_item(getattr(item, "Value", item.Name))
                visible = True
                if include_normalized:
                    visible = item_value in include_normalized
                if exclude_normalized and item_value in exclude_normalized:
                    visible = False
                if field_name == YEAR_FAB_UPLOAD_HEADER and is_excluded_year_fab_upload_value(
                    getattr(item, "Value", item.Name)
                ):
                    visible = False
                try:
                    item.Visible = visible
                    if visible:
                        visible_count += 1
                except Exception:
                    pass

            if visible_count == 0:
                try:
                    field.ClearAllFilters()
                except Exception:
                    pass

        def _add_data_fields(pt, include_sum_mrc: bool) -> None:
            if include_sum_mrc:
                try:
                    sum_field = pt.AddDataField(pt.PivotFields("MRC"), "Sum of MRC", xlSum)
                    sum_field.NumberFormat = "0"
                except Exception:
                    pass
            try:
                count_field = pt.AddDataField(pt.PivotFields(QUO_HEADER), "Count of quo", xlCount)
                count_field.NumberFormat = "0"
            except Exception:
                pass
            if include_sum_mrc:
                try:
                    pt.DataPivotField.Orientation = xlColumnField
                    pt.DataPivotField.Position = 1
                except Exception:
                    pass

        def _add_completion_field(pt) -> None:
            try:
                formula = (
                    "=('SO Complete'+'Cancel')/"
                    f"'{QUO_HEADER}'"
                )
                target_name = "Percentage of Completion (SO Complete, Cancel & Change Target)"
                try:
                    pt.CalculatedFields(target_name).Delete()
                except Exception:
                    pass
                pt.CalculatedFields().Add(target_name, formula, True)
                percent_field = pt.AddDataField(
                    pt.PivotFields(target_name),
                    target_name,
                    xlSum,
                )
                percent_field.NumberFormat = "0.00%"
            except Exception:
                pass

        def _build_pivot(
            table_name: str,
            destination: str,
            row_fields: list[str],
            column_field: str | None,
            page_fields: list[tuple[str, int, set[str] | None, set[str] | None, str | None]],
            include_sum_mrc: bool = False,
            row_grand: bool = True,
        ) -> None:
            pt = pivot_cache.CreatePivotTable(
                TableDestination=pivot_sheet.Range(destination),
                TableName=table_name,
            )
            pt.ManualUpdate = True
            try:
                pt.CompactLayoutRowHeader = "Div./Dept."
                pt.CompactLayoutColumnHeader = "Column Labels"
                pt.RowGrand = row_grand
                pt.ColumnGrand = True
            except Exception:
                pass
            for field_name in row_fields:
                try:
                    rf = pt.PivotFields(field_name)
                    rf.Orientation = xlRowField
                    rf.Position = row_fields.index(field_name) + 1
                except Exception:
                    pass
            if column_field:
                try:
                    cf = pt.PivotFields(column_field)
                    cf.Orientation = xlColumnField
                    cf.Position = 1
                    if column_field == phase_header:
                        cf.Caption = PHASE_HEADER_PREFIX
                except Exception:
                    pass
            for field_name, position, include_values, exclude_values, caption in page_fields:
                try:
                    _configure_page_field(pt, field_name, position, include_values, exclude_values, caption)
                except Exception:
                    pass
            _add_data_fields(pt, include_sum_mrc)
            try:
                pt.TableStyle2 = "PivotStyleLight14"
            except Exception:
                pass
            pt.ManualUpdate = False
            pt.Update()
            return pt

        year_excludes = YEAR_FAB_UPLOAD_BLANK_LIKE_VALUES
        pt1 = _build_pivot(
            "PivotTable_PIVOT_1",
            "A185",
            [SERVICE_DELIVERY_DIV_HEADER, DEPT_SD_HEADER, PM_HEADER],
            STATUS_ORDER_HEADER,
            [
                (YEAR_FAB_UPLOAD_HEADER, 1, None, year_excludes, YEAR_FAB_UPLOAD_HEADER),
                (PROCESS_ADJUSTMENT_HEADER, 2, {"new reg"}, None, PROCESS_ADJUSTMENT_HEADER),
                (
                    phase_header,
                    3,
                    {"00-new", "01-presales", "02-survey", "03-allocation", "04-pre installation", "05-customer preparation", "06-installation"},
                    None,
                    PHASE_HEADER_PREFIX,
                ),
                (RFS_COMMMIT_HEADER, 4, None, None, RFS_COMMMIT_HEADER),
            ],
            row_grand=True,
        )
        pt2 = _build_pivot(
            "PivotTable_PIVOT_2",
            "D282",
            [SERVICE_DELIVERY_DIV_HEADER, DEPT_SD_HEADER],
            phase_header,
            [
                (YEAR_FAB_UPLOAD_HEADER, 1, None, year_excludes, YEAR_FAB_UPLOAD_HEADER),
                (target_header, 2, {before_month_label.lower()}, None, short_target_header),
            ],
            row_grand=False,
        )
        pt3 = _build_pivot(
            "PivotTable_PIVOT_3",
            "A9",
            [SERVICE_DELIVERY_DIV_HEADER, DEPT_SD_HEADER],
            None,
            [
                (YEAR_FAB_UPLOAD_HEADER, 1, None, year_excludes, YEAR_FAB_UPLOAD_HEADER),
                (PROCESS_ADJUSTMENT_HEADER, 2, {"new reg"}, None, PROCESS_ADJUSTMENT_HEADER),
                (target_header, 3, {target_month_label.lower()}, None, short_target_header),
            ],
            include_sum_mrc=True,
            row_grand=True,
        )
        pt4 = _build_pivot(
            "PivotTable_PIVOT_4",
            "D8",
            [SERVICE_DELIVERY_DIV_HEADER, DEPT_SD_HEADER],
            phase_header,
            [
                (YEAR_FAB_UPLOAD_HEADER, 1, None, year_excludes, " "),
                (PROCESS_ADJUSTMENT_HEADER, 2, {"new reg"}, None, PROCESS_ADJUSTMENT_HEADER),
                (target_header, 3, {target_month_label.lower()}, None, short_target_header),
            ],
            row_grand=False,
        )
        pt5 = _build_pivot(
            "PivotTable_PIVOT_5",
            "A377",
            [SERVICE_DELIVERY_DIV_HEADER, DEPT_SD_HEADER],
            None,
            [
                (YEAR_FAB_UPLOAD_HEADER, 1, None, year_excludes, YEAR_FAB_UPLOAD_HEADER),
                (target_header, 2, {after_month_label.lower()}, None, short_target_header),
            ],
            include_sum_mrc=True,
            row_grand=True,
        )
        pt6 = _build_pivot(
            "PivotTable_PIVOT_6",
            "E444",
            [SERVICE_DELIVERY_DIV_HEADER, DEPT_SD_HEADER],
            phase_header,
            [
                (YEAR_FAB_UPLOAD_HEADER, 1, None, year_excludes, YEAR_FAB_UPLOAD_HEADER),
                (target_header, 2, {not_inputted_label.lower()}, None, short_target_header),
            ],
            row_grand=True,
        )
        pt7 = _build_pivot(
            "PivotTable_PIVOT_7",
            "A114",
            [SERVICE_DELIVERY_DIV_HEADER, DEPT_SD_HEADER],
            None,
            [
                (YEAR_FAB_UPLOAD_HEADER, 1, None, year_excludes, YEAR_FAB_UPLOAD_HEADER),
                (PROCESS_ADJUSTMENT_HEADER, 2, {"non new reg"}, None, PROCESS_ADJUSTMENT_HEADER),
                (target_header, 3, {target_month_label.lower()}, None, short_target_header),
            ],
            include_sum_mrc=True,
            row_grand=True,
        )
        pt8 = _build_pivot(
            "PivotTable_PIVOT_8",
            "A283",
            [SERVICE_DELIVERY_DIV_HEADER, DEPT_SD_HEADER],
            None,
            [
                (
                    phase_header,
                    1,
                    {"00-new", "01-presales", "02-survey", "03-allocation", "04-pre installation", "05-customer preparation", "06-installation", "07-uat on hold"},
                    None,
                    PHASE_HEADER_PREFIX,
                ),
                (YEAR_FAB_UPLOAD_HEADER, 2, None, year_excludes, YEAR_FAB_UPLOAD_HEADER),
                (target_header, 3, {before_month_label.lower()}, None, short_target_header),
            ],
            include_sum_mrc=True,
            row_grand=True,
        )
        pt9 = _build_pivot(
            "PivotTable_PIVOT_9",
            "D113",
            [SERVICE_DELIVERY_DIV_HEADER, DEPT_SD_HEADER],
            phase_header,
            [
                (YEAR_FAB_UPLOAD_HEADER, 1, None, year_excludes, YEAR_FAB_UPLOAD_HEADER),
                (PROCESS_ADJUSTMENT_HEADER, 2, {"non new reg"}, None, PROCESS_ADJUSTMENT_HEADER),
                (target_header, 3, {target_month_label.lower()}, None, short_target_header),
            ],
            row_grand=False,
        )
        pt10 = _build_pivot(
            "PivotTable_PIVOT_10",
            "D376",
            [SERVICE_DELIVERY_DIV_HEADER, DEPT_SD_HEADER],
            phase_header,
            [
                (YEAR_FAB_UPLOAD_HEADER, 1, None, year_excludes, YEAR_FAB_UPLOAD_HEADER),
                (target_header, 2, {after_month_label.lower()}, None, short_target_header),
            ],
            row_grand=False,
        )

        pivot_sheet.Range("A1").Value = (
            f" TARGET COMPLETE {month_name_upper} {year_value} "
            f"(Based on Dashboard 1 {month_name_upper} {year_value})"
        )
        pivot_sheet.Range("A3").Value = "New Registration "
        pivot_sheet.Range("A109").Value = "Non New Registration "
        pivot_sheet.Range("A178").Value = (
            f"STATUS ORDER WITH AGING FROM RFS COMMIT DATE {month_name_upper} {year_short}"
        )
        pivot_sheet.Range("A368").Value = f"TARGET AFTER {month_name_upper} {year_value}"
        pivot_sheet.Range("E439").Value = "TARGET NOT INPUTTED YET"

        def _column_letter(column_number: int) -> str:
            result = ""
            while column_number:
                column_number, remainder = divmod(column_number - 1, 26)
                result = chr(65 + remainder) + result
            return result

        def _column_number(column_letter: str) -> int:
            result = 0
            for character in column_letter.upper():
                if character.isalpha():
                    result = result * 26 + ord(character) - ord("A") + 1
            return result

        def _header_column(pt, header_row: int, header_text: str) -> int | None:
            start_col = pt.TableRange2.Column
            end_col = start_col + pt.TableRange2.Columns.Count + 5
            target_normalized = str(header_text).strip().lower()
            for column_index in range(start_col, end_col + 1):
                value = pivot_sheet.Cells(header_row, column_index).Value
                if str(value).strip().lower() == target_normalized:
                    return column_index
            return None

        def _write_side_percentage(pt, page_field_count: int, left_count_column: str, mode: str) -> None:
            header_row = pt.TableRange2.Row + page_field_count + 2
            data_row_start = header_row + 1
            data_row_end = pt.TableRange2.Row + pt.TableRange2.Rows.Count - 1
            cancel_col = _header_column(pt, header_row, "Cancel")
            so_col = _header_column(pt, header_row, "SO Complete")
            if so_col is None:
                return

            formula_col = max(column for column in (cancel_col, so_col) if column is not None) + 1
            formula_letter = _column_letter(formula_col)
            left_count_col_num = _column_number(left_count_column)

            for scan_row in range(data_row_end + 1, header_row + 101):
                has_count = pivot_sheet.Cells(scan_row, left_count_col_num).Value is not None
                has_so = pivot_sheet.Cells(scan_row, so_col).Value is not None
                has_cancel = cancel_col is not None and pivot_sheet.Cells(scan_row, cancel_col).Value is not None
                if has_count or has_so or has_cancel:
                    data_row_end = scan_row
                    continue
                if scan_row > data_row_start:
                    break

            for column_index in range(formula_col, formula_col + 6):
                value = pivot_sheet.Cells(header_row, column_index).Value
                if str(value).strip().lower() == "percentage of completion (so complete, cancel & change target)":
                    pivot_sheet.Range(
                        pivot_sheet.Cells(header_row, column_index),
                        pivot_sheet.Cells(data_row_end, column_index),
                    ).Clear()

            pivot_sheet.Cells(header_row, formula_col).Value = "Percentage of Completion (SO Complete, Cancel & Change Target)"
            for row_index in range(data_row_start, data_row_end + 1):
                so_letter = _column_letter(so_col)
                cancel_letter = _column_letter(cancel_col) if cancel_col is not None else None
                if mode == "sum_cancel_so":
                    if cancel_letter is not None:
                        formula = f"=({cancel_letter}{row_index}+{so_letter}{row_index})/{left_count_column}{row_index}"
                    else:
                        formula = f"={so_letter}{row_index}/{left_count_column}{row_index}"
                elif mode == "source_non_new":
                    if cancel_letter is not None:
                        formula = f"=({cancel_letter}{row_index}+{so_letter}{row_index}/{left_count_column}{row_index})"
                    else:
                        formula = f"={so_letter}{row_index}/{left_count_column}{row_index}"
                elif mode == "target_after":
                    if cancel_letter is not None:
                        formula = f"=({so_letter}{row_index}+{cancel_letter}{row_index}/{left_count_column}{row_index})"
                    else:
                        formula = f"={so_letter}{row_index}/{left_count_column}{row_index}"
                else:
                    formula = f"={so_letter}{row_index}/{left_count_column}{row_index}"
                pivot_sheet.Range(f"{formula_letter}{row_index}").Formula = formula
                pivot_sheet.Range(f"{formula_letter}{row_index}").NumberFormat = "0.00%"

        def _format_percentage_completion_columns() -> None:
            normalized_header = "percentage of completion (so complete, cancel & change target)"
            for header_row in (9, 114, 377):
                for column_index in range(4, 20):
                    value = pivot_sheet.Cells(header_row, column_index).Value
                    if str(value).strip().lower() != normalized_header:
                        continue

                    last_row = header_row
                    for scan_row in range(header_row + 1, header_row + 101):
                        has_count = pivot_sheet.Cells(scan_row, 3).Value is not None
                        has_percentage = pivot_sheet.Cells(scan_row, column_index).Value is not None
                        if has_count or has_percentage:
                            last_row = scan_row
                            continue
                        if scan_row > header_row + 1:
                            break

                    if last_row > header_row:
                        pivot_sheet.Range(
                            pivot_sheet.Cells(header_row + 1, column_index),
                            pivot_sheet.Cells(last_row, column_index),
                        ).NumberFormat = "0.00%"
                    break

        _write_side_percentage(pt4, 3, "C", "sum_cancel_so")
        _write_side_percentage(pt9, 3, "C", "source_non_new")
        _write_side_percentage(pt10, 2, "C", "target_after")
        _format_percentage_completion_columns()
        ensure_percentage_completion_column_widths(pivot_sheet)
        resize_pivot_section_banners(pivot_sheet)

        target_wb.Save()
        print(f"[info] Added '{PIVOT_SHEET_NAME}' sheet to {output_path.name}")
    except Exception as exc:
        print(f"[warn] Could not add PIVOT sheet via COM: {exc}", file=sys.stderr)
    finally:
        if source_wb is not None:
            try:
                source_wb.Close(SaveChanges=False)
            except Exception:
                pass
        if target_wb is not None:
            try:
                target_wb.Close(SaveChanges=False)
            except Exception:
                pass
        if xl is not None:
            try:
                xl.Quit()
            except Exception:
                pass


def update_template_workbook_via_com(
    output_path: Path,
    generated_workbook_path: Path,
    progress_sheet_name: str,
    target_header: str,
    hidden_all_order_columns: set[str],
    report_date: date,
) -> None:
    """Replace data sheets in a copied template workbook and refresh its existing pivots."""
    try:
        import win32com.client  # type: ignore
    except ImportError:
        raise RuntimeError("pywin32 is required to update the template workbook and refresh pivots.")

    xl = None
    target_wb = None
    generated_wb = None
    try:
        profile_enabled = env_flag_enabled("CSV_TO_EXCEL_PROFILE")
        profile_start = perf_counter()
        profile_last = profile_start

        def _profile(stage: str) -> None:
            nonlocal profile_last
            if not profile_enabled:
                return
            now = perf_counter()
            print(
                f"[profile] {stage}: +{now - profile_last:.2f}s total={now - profile_start:.2f}s",
                file=sys.stderr,
            )
            profile_last = now

        xl = win32com.client.DispatchEx("Excel.Application")
        xl.Visible = False
        xl.DisplayAlerts = False

        target_wb = xl.Workbooks.Open(str(output_path.resolve()))
        generated_wb = xl.Workbooks.Open(str(generated_workbook_path.resolve()))
        _profile("open Excel workbooks")

        def _sheet_by_name(workbook, sheet_name: str):
            for sheet in workbook.Sheets:
                if sheet.Name == sheet_name:
                    return sheet
            return None

        def _copy_used_range(source_sheet, target_sheet, preserve_first_table: bool = False) -> tuple[int, int]:
            xl_paste_all = -4104
            xl_paste_column_widths = 8
            source_used = source_sheet.UsedRange
            row_count = source_used.Rows.Count
            column_count = source_used.Columns.Count
            preserved_table_name = None

            if preserve_first_table:
                try:
                    if target_sheet.ListObjects.Count:
                        table = target_sheet.ListObjects(1)
                        preserved_table_name = table.Name
                        table.Resize(target_sheet.Range(target_sheet.Cells(1, 1), target_sheet.Cells(row_count, column_count)))
                except Exception:
                    preserved_table_name = None

            if not preserved_table_name:
                try:
                    while target_sheet.ListObjects.Count:
                        target_sheet.ListObjects(1).Delete()
                except Exception:
                    pass

            target_sheet.Cells.Clear()
            source_used.Copy()
            target_sheet.Range("A1").PasteSpecial(Paste=xl_paste_all)
            target_sheet.Range("A1").PasteSpecial(Paste=xl_paste_column_widths)
            xl.CutCopyMode = False

            if preserved_table_name and target_sheet.ListObjects.Count:
                try:
                    table = target_sheet.ListObjects(1)
                    table.Name = preserved_table_name
                    table.TableStyle = EXCEL_TABLE_STYLE_NAME
                except Exception:
                    pass

            try:
                target_sheet.Rows(1).RowHeight = source_sheet.Rows(1).RowHeight
            except Exception:
                pass

            for column_index in range(1, column_count + 1):
                try:
                    target_sheet.Columns(column_index).Hidden = source_sheet.Columns(column_index).Hidden
                except Exception:
                    pass

            return row_count, column_count

        def _ensure_table(sheet, row_count: int, column_count: int) -> None:
            if row_count < 1 or column_count < 1:
                return

            data_range = sheet.Range(sheet.Cells(1, 1), sheet.Cells(row_count, column_count))
            if sheet.ListObjects.Count:
                try:
                    table = sheet.ListObjects(1)
                    table.Resize(data_range)
                    table.TableStyle = EXCEL_TABLE_STYLE_NAME
                    return
                except Exception:
                    pass

            try:
                table = sheet.ListObjects.Add(1, data_range, None, 1)
                table.Name = "Table_ALL_ORDER"
                table.TableStyle = EXCEL_TABLE_STYLE_NAME
            except Exception:
                try:
                    if sheet.ListObjects.Count:
                        sheet.ListObjects(1).TableStyle = EXCEL_TABLE_STYLE_NAME
                except Exception:
                    pass

        def _hide_columns_by_header(sheet, row_count: int, column_count: int) -> None:
            if not hidden_all_order_columns:
                return

            for column_index in range(1, column_count + 1):
                header_value = sheet.Cells(1, column_index).Value
                if header_value in hidden_all_order_columns:
                    try:
                        sheet.Columns(column_index).Hidden = True
                    except Exception:
                        pass

        def _capture_template_column_widths(sheet) -> dict[str, float]:
            widths: dict[str, float] = {}
            column_count = sheet.UsedRange.Columns.Count
            for column_index in range(1, column_count + 1):
                header_value = sheet.Cells(1, column_index).Value
                header_key = normalize_header_key(header_value)
                if not header_key:
                    continue

                try:
                    widths[header_key] = float(sheet.Columns(column_index).ColumnWidth)
                except Exception:
                    pass
            return widths

        def _apply_template_column_widths(
            sheet,
            column_count: int,
            column_widths: dict[str, float],
        ) -> None:
            if not column_widths:
                return

            for column_index in range(1, column_count + 1):
                header_value = sheet.Cells(1, column_index).Value
                header_key = normalize_header_key(header_value)
                width = column_widths.get(header_key)
                if width is None:
                    continue

                try:
                    sheet.Columns(column_index).ColumnWidth = width
                except Exception:
                    pass

        def _capture_sheet_header_model(sheet, column_count: int) -> dict[str, object]:
            model_sheet = target_wb.Worksheets.Add()
            model_sheet.Visible = 0
            try:
                sheet.Range(sheet.Cells(1, 1), sheet.Cells(1, column_count)).Copy()
                model_sheet.Range(model_sheet.Cells(1, 1), model_sheet.Cells(1, column_count)).PasteSpecial(
                    Paste=-4122
                )  # xlPasteFormats
                xl.CutCopyMode = False
                return {
                    "sheet": model_sheet,
                    "captions": {
                        column_index: sheet.Cells(1, column_index).Value
                        for column_index in range(1, column_count + 1)
                    },
                    "widths": {
                        column_index: sheet.Columns(column_index).ColumnWidth
                        for column_index in range(1, column_count + 1)
                    },
                    "hidden": {
                        column_index: sheet.Columns(column_index).Hidden
                        for column_index in range(1, column_count + 1)
                    },
                    "row_height": sheet.Rows(1).RowHeight,
                }
            except Exception:
                try:
                    model_sheet.Delete()
                except Exception:
                    pass
                raise

        def _generated_header_caption(header_value: object, template_caption: object | None) -> object:
            current = str(header_value or "").strip()
            normalized_current = normalize_header_key(current)
            if template_caption is not None:
                template = str(template_caption).strip()
                if normalize_header_key(template) == normalized_current:
                    return template_caption

            if normalized_current == normalize_header_key(QUO_HEADER):
                return "quo"
            if normalized_current == normalize_header_key(SERVICE_DELIVERY_DIV_HEADER):
                return LOOKUP_SERVICE_DELIVERY_DIV_HEADER + " "
            target_match = re.match(
                r"^(TARGET\s+Detemined as 1\s+)([A-Za-z]+)\s+(\d{2}|\d{4})$",
                current,
                flags=re.IGNORECASE,
            )
            if target_match:
                month_text = target_match.group(2)
                month_short = month_text[:3].title()
                for date_format in ("%B", "%b"):
                    try:
                        month_short = datetime.strptime(month_text, date_format).strftime("%b")
                        break
                    except ValueError:
                        pass
                return f"{target_match.group(1)}{month_short} {target_match.group(3)[-2:]}"
            return header_value

        def _apply_sheet_header_model(sheet, model: dict[str, object], column_count: int) -> None:
            model_sheet = model.get("sheet")
            if model_sheet is not None:
                try:
                    model_sheet.Range(
                        model_sheet.Cells(1, 1),
                        model_sheet.Cells(1, column_count),
                    ).Copy()
                    sheet.Range(sheet.Cells(1, 1), sheet.Cells(1, column_count)).PasteSpecial(Paste=-4122)
                    xl.CutCopyMode = False
                except Exception:
                    pass

            captions = model.get("captions", {})
            if isinstance(captions, dict):
                for column_index in range(1, column_count + 1):
                    sheet.Cells(1, column_index).Value = _generated_header_caption(
                        sheet.Cells(1, column_index).Value,
                        captions.get(column_index),
                    )

            widths = model.get("widths", {})
            if isinstance(widths, dict):
                for column_index in range(1, column_count + 1):
                    width = widths.get(column_index)
                    if width is None:
                        continue
                    try:
                        sheet.Columns(column_index).ColumnWidth = width
                    except Exception:
                        pass

            hidden = model.get("hidden", {})
            if isinstance(hidden, dict):
                for column_index in range(1, column_count + 1):
                    if column_index not in hidden:
                        continue
                    try:
                        sheet.Columns(column_index).Hidden = hidden[column_index]
                    except Exception:
                        pass

            row_height = model.get("row_height")
            if row_height is not None:
                try:
                    sheet.Rows(1).RowHeight = row_height
                except Exception:
                    pass

        def _delete_sheet_header_model(model: dict[str, object]) -> None:
            model_sheet = model.get("sheet")
            if model_sheet is None:
                return
            try:
                model_sheet.Delete()
            except Exception:
                pass

        def _normalized_excel_date_number_format(number_format: str) -> str:
            normalized = number_format.lower()
            has_time = "h" in normalized or "s" in normalized
            return EXCEL_DATETIME_DISPLAY_FORMAT if has_time else EXCEL_DATE_DISPLAY_FORMAT

        def _capture_template_date_number_formats(sheet) -> dict[str, str]:
            formats: dict[str, str] = {}
            used_range = sheet.UsedRange
            row_count = used_range.Rows.Count
            column_count = used_range.Columns.Count
            for column_index in range(1, column_count + 1):
                header_value = sheet.Cells(1, column_index).Value
                header_text = str(header_value).strip() if header_value is not None else ""
                if not header_text or not is_excel_date_source_header(header_text):
                    continue

                for row_index in range(2, min(row_count, 500) + 1):
                    cell = sheet.Cells(row_index, column_index)
                    if cell.Value is None:
                        continue

                    number_format = str(cell.NumberFormat)
                    if number_format and number_format.lower() != "general":
                        formats[normalize_header_key(header_text)] = _normalized_excel_date_number_format(
                            number_format
                        )
                    break
            return formats

        def _first_target_header_caption(sheet) -> str:
            column_count = sheet.UsedRange.Columns.Count
            for column_index in range(1, column_count + 1):
                value = sheet.Cells(1, column_index).Value
                normalized = normalize_header_key(value)
                if normalized.startswith("targetdeteminedas") or normalized.startswith("targetdeterminedas"):
                    return str(value or "").strip()
            return ""

        def _header_number_format(sheet, normalized_header: str) -> str:
            column_count = sheet.UsedRange.Columns.Count
            for column_index in range(1, column_count + 1):
                if normalize_header_key(sheet.Cells(1, column_index).Value) != normalized_header:
                    continue
                return str(sheet.Cells(2, column_index).NumberFormat or "General")
            return "General"

        def _apply_number_format_by_header(
            sheet,
            row_count: int,
            column_count: int,
            normalized_header: str,
            number_format: str,
        ) -> None:
            if row_count < 2 or not number_format:
                return
            for column_index in range(1, column_count + 1):
                if normalize_header_key(sheet.Cells(1, column_index).Value) != normalized_header:
                    continue
                sheet.Range(sheet.Cells(2, column_index), sheet.Cells(row_count, column_index)).NumberFormat = (
                    number_format
                )
                return

        def _apply_template_date_number_formats(
            sheet,
            row_count: int,
            column_count: int,
            number_formats: dict[str, str],
        ) -> None:
            if not number_formats or row_count < 2:
                return

            for column_index in range(1, column_count + 1):
                header_value = sheet.Cells(1, column_index).Value
                header_key = normalize_header_key(header_value)
                number_format = number_formats.get(header_key)
                if not number_format:
                    continue

                try:
                    sheet.Range(sheet.Cells(2, column_index), sheet.Cells(row_count, column_index)).NumberFormat = (
                        number_format
                    )
                except Exception:
                    pass

        def _ensure_date_column_widths(sheet, column_count: int) -> None:
            minimum_date_width = len("mm/dd/yyyy") + 2
            minimum_datetime_width = len("mm/dd/yyyy hh:mm") + 2
            for column_index in range(1, column_count + 1):
                header_value = sheet.Cells(1, column_index).Value
                header_text = str(header_value).strip() if header_value is not None else ""
                if not header_text:
                    continue

                number_format = str(sheet.Cells(2, column_index).NumberFormat).lower()
                is_date_format = "mm/dd/yyyy" in number_format
                if not is_date_format and not is_excel_date_source_header(header_text):
                    continue

                minimum_width = minimum_datetime_width if "h" in number_format else minimum_date_width
                try:
                    if float(sheet.Columns(column_index).ColumnWidth) < minimum_width:
                        sheet.Columns(column_index).ColumnWidth = minimum_width
                except Exception:
                    pass

        def _delete_on_progress_sheets() -> None:
            for sheet_index in range(target_wb.Sheets.Count, 0, -1):
                sheet = target_wb.Sheets(sheet_index)
                if str(sheet.Name).startswith(ON_PROGRESS_SHEET_PREFIX):
                    sheet.Delete()

        def _normalized_pivot_item_name(value: object) -> str:
            return str(value).strip().lower()

        def _capture_template_progress_state() -> ProgressTemplateState:
            hidden_year_values: set[str] = set()
            left_row_order: list[str] = []
            right_row_order: list[str] = []
            column_widths: dict[int, float] = {}
            row_heights: dict[int, float] = {}
            pivot_styles: dict[int, str] = {}
            tab_color: object | None = None

            def _remember_order(target: list[str], values: list[str]) -> None:
                for value in values:
                    if value not in target:
                        target.append(value)

            def _visible_labels_from_sheet(sheet, column: int) -> list[str]:
                labels: list[str] = []
                for row_index in range(6, min(sheet.UsedRange.Rows.Count + 1, 60)):
                    value = sheet.Cells(row_index, column).Value
                    text = str(value).strip() if value is not None else ""
                    if not text:
                        continue
                    if text.lower() == "grand total":
                        break
                    labels.append(text)
                return labels

            for sheet_index in range(1, target_wb.Sheets.Count + 1):
                sheet = target_wb.Sheets(sheet_index)
                if not str(sheet.Name).startswith(ON_PROGRESS_SHEET_PREFIX):
                    continue

                _remember_order(left_row_order, _visible_labels_from_sheet(sheet, 1))
                _remember_order(right_row_order, _visible_labels_from_sheet(sheet, 4))

                if not column_widths:
                    for column_index in range(1, 6):
                        try:
                            column_widths[column_index] = float(sheet.Columns(column_index).ColumnWidth)
                        except Exception:
                            pass
                    for row_index in range(1, 11):
                        try:
                            row_heights[row_index] = float(sheet.Rows(row_index).RowHeight)
                        except Exception:
                            pass
                    try:
                        captured_tab_color = sheet.Tab.Color
                        if captured_tab_color is not False:
                            tab_color = captured_tab_color
                    except Exception:
                        pass

                for pivot_index in range(1, sheet.PivotTables().Count + 1):
                    pivot_table = sheet.PivotTables()(pivot_index)
                    try:
                        destination_column = int(pivot_table.TableRange2.Column)
                        style_name = str(pivot_table.TableStyle2 or "").strip()
                        if style_name:
                            pivot_styles[destination_column] = style_name
                    except Exception:
                        pass
                    try:
                        year_field = pivot_table.PivotFields(YEAR_FAB_UPLOAD_HEADER)
                        for item in year_field.PivotItems():
                            if not bool(item.Visible):
                                hidden_year_values.add(str(item.Name).strip())
                    except Exception:
                        pass

            return ProgressTemplateState(
                hidden_year_values=hidden_year_values,
                left_row_order=left_row_order,
                right_row_order=right_row_order,
                column_widths=column_widths,
                row_heights=row_heights,
                pivot_styles=pivot_styles,
                tab_color=tab_color,
            )

        def _adapt_progress_row_order(
            template_order: list[str],
            default_order: list[str],
            target_month_label: str,
            after_month_label: str,
            before_month_label: str,
        ) -> list[str]:
            adapted: list[str] = []
            for value in template_order:
                normalized = _normalized_pivot_item_name(value)
                if normalized.startswith("target "):
                    label = target_month_label
                elif normalized.startswith("after "):
                    label = after_month_label
                elif normalized.startswith("before "):
                    label = before_month_label
                elif normalized == "target not yet inputted":
                    label = "Target Not Yet Inputted"
                else:
                    continue

                if label not in default_order:
                    continue
                if label not in adapted:
                    adapted.append(label)

            return [*adapted, *(label for label in default_order if label not in adapted)]

        def _hide_pivot_items(pivot_table, field_name: str, hidden_values: set[str]) -> bool:
            hidden_normalized = {_normalized_pivot_item_name(value) for value in hidden_values}
            changed = False
            try:
                field = pivot_table.PivotFields(field_name)
                for item in field.PivotItems():
                    if _normalized_pivot_item_name(item.Name) in hidden_normalized:
                        try:
                            if bool(item.Visible):
                                item.Visible = False
                                changed = True
                        except Exception:
                            pass
            except Exception:
                pass
            return changed

        def _show_pivot_items_except_excluded_years(pivot_table) -> bool:
            changed = False
            try:
                field = pivot_table.PivotFields(YEAR_FAB_UPLOAD_HEADER)
                field.EnableMultiplePageItems = True
                for item in field.PivotItems():
                    if is_excluded_year_fab_upload_value(getattr(item, "Value", item.Name)):
                        continue
                    try:
                        if not bool(item.Visible):
                            item.Visible = True
                            changed = True
                    except Exception:
                        pass
                for item in field.PivotItems():
                    if not is_excluded_year_fab_upload_value(getattr(item, "Value", item.Name)):
                        continue
                    try:
                        if bool(item.Visible):
                            item.Visible = False
                            changed = True
                    except Exception:
                        pass
            except Exception:
                pass
            return changed

        def _is_ongoing_target_summary(pivot_table) -> bool:
            try:
                target_field = pivot_table.PivotFields(target_header)
                visible_items = [
                    _normalized_pivot_item_name(item.Name)
                    for item in target_field.PivotItems()
                    if bool(item.Visible)
                ]
            except Exception:
                return False

            return len(visible_items) == 1 and (
                visible_items[0].startswith("before ")
                or visible_items[0] == "target not yet inputted"
            )

        def _restore_ongoing_phase_filter(pivot_table) -> bool:
            if not _is_ongoing_target_summary(pivot_table):
                return False

            active_phase_order = (
                "00-new",
                "01-presales",
                "02-survey",
                "03-allocation",
                "04-pre installation",
                "05-customer preparation",
                "06-installation",
                "07-uat on hold",
            )
            terminal_phases = {"cancel", "so complete"}
            changed = False
            try:
                field = pivot_table.PivotFields(PHASE_HEADER_PREFIX)
                field.EnableMultiplePageItems = True

                # Show active phases first so Excel never sees a field with no
                # visible item while the inherited template filter is repaired.
                for item in field.PivotItems():
                    if _normalized_pivot_item_name(item.Name) in terminal_phases:
                        continue
                    try:
                        if not bool(item.Visible):
                            item.Visible = True
                            changed = True
                    except Exception:
                        pass

                for item in field.PivotItems():
                    if _normalized_pivot_item_name(item.Name) not in terminal_phases:
                        continue
                    try:
                        if bool(item.Visible):
                            item.Visible = False
                            changed = True
                    except Exception:
                        pass

                items_by_name = {
                    _normalized_pivot_item_name(item.Name): item
                    for item in field.PivotItems()
                }
                for position, phase_name in enumerate(active_phase_order, start=1):
                    item = items_by_name.get(phase_name)
                    if item is None:
                        continue
                    try:
                        if int(item.Position) != position:
                            item.Position = position
                            changed = True
                    except Exception:
                        pass
            except Exception:
                pass
            return changed

        def _restore_template_specific_pivot_filters(pivot_table) -> bool:
            changed = _show_pivot_items_except_excluded_years(pivot_table)
            changed = _restore_ongoing_phase_filter(pivot_table) or changed
            if str(pivot_table.Name) == "PivotTable13":
                changed = (
                    _hide_pivot_items(
                        pivot_table,
                        PIVOT_TEMPLATE_SERVICE_DELIVERY_DIV_HEADER,
                        {"ICT Delivery Ops."},
                    )
                    or changed
                )
            return changed

        def _column_letter(column_number: int) -> str:
            result = ""
            while column_number:
                column_number, remainder = divmod(column_number - 1, 26)
                result = chr(65 + remainder) + result
            return result

        def _column_number(column_letter: str) -> int:
            result = 0
            for character in column_letter.upper():
                if character.isalpha():
                    result = result * 26 + ord(character) - ord("A") + 1
            return result

        def _pivot_header_column(pivot_table, header_row: int, header_text: str) -> int | None:
            start_col = pivot_table.TableRange1.Column
            end_col = start_col + pivot_table.TableRange1.Columns.Count - 1
            normalized_header = str(header_text).strip().lower()
            for column_index in range(start_col, end_col + 1):
                value = pivot_sheet.Cells(header_row, column_index).Value
                if str(value).strip().lower() == normalized_header:
                    return column_index
            return None

        percentage_completion_header = "Percentage of Completion (SO Complete, Cancel & Change Target)"
        percentage_format_sources = {}
        percentage_format_roles = {}
        percentage_column_widths = {}
        target_after_percentage_format_sheet = None
        completion_pivot_names = ("PivotTable3", "PivotTable17", "PivotTable11")

        def _capture_percentage_formats():
            nonlocal target_after_percentage_format_sheet
            if pivot_sheet is None:
                return

            maximum_row = int(pivot_sheet.UsedRange.Row + pivot_sheet.UsedRange.Rows.Count - 1)
            # Keep formats by pivot identity; template rows and phase columns can move.
            for format_key, (source_header_row, column_index) in zip(
                completion_pivot_names, completion_percentage_headers(pivot_sheet),
            ):
                last_row = percentage_block_end_row(
                    pivot_sheet, source_header_row, column_index, maximum_row,
                )
                if last_row <= source_header_row:
                    continue

                grand_total_row = None
                for row_index in range(source_header_row + 1, last_row + 1):
                    if str(pivot_sheet.Cells(row_index, 1).Value).strip().lower() == "grand total":
                        grand_total_row = row_index
                        break

                grand_total_relative_row = (
                    grand_total_row - source_header_row + 1
                    if grand_total_row is not None
                    else last_row - source_header_row + 1
                )
                percentage_format_roles[format_key] = {
                    "header": 1,
                    "first_detail": 2,
                    "middle_detail": 3 if grand_total_relative_row > 3 else 2,
                    "last_detail": max(2, grand_total_relative_row - 1),
                    "grand_total": grand_total_relative_row,
                }
                percentage_column_widths[format_key] = pivot_sheet.Columns(column_index).ColumnWidth
                source_range = pivot_sheet.Range(
                    pivot_sheet.Cells(source_header_row, column_index),
                    pivot_sheet.Cells(last_row, column_index),
                )
                try:
                    if target_after_percentage_format_sheet is None:
                        target_after_percentage_format_sheet = target_wb.Worksheets.Add()
                        target_after_percentage_format_sheet.Name = "__codex_pct_fmt"
                        target_after_percentage_format_sheet.Visible = 0

                    destination_column = len(percentage_format_sources) + 1
                    target_range = target_after_percentage_format_sheet.Range(
                        target_after_percentage_format_sheet.Cells(1, destination_column),
                        target_after_percentage_format_sheet.Cells(last_row - source_header_row + 1, destination_column),
                    )
                    source_range.Copy()
                    target_range.PasteSpecial(Paste=-4122)  # xlPasteFormats
                    xl.CutCopyMode = False
                    percentage_format_sources[format_key] = target_range
                except Exception:
                    raise RuntimeError(f"Could not preserve percentage formats for '{format_key}'.")
                # Clear the old standalone block before pivot refresh changes its size.
                source_range.Clear()

        def _repair_completion_formula(
            pivot_table,
        ) -> None:
            format_key = str(pivot_table.Name).split('_', 1)[0]
            if format_key not in completion_pivot_names:
                return

            summary = completion_summary_pivot(pivot_sheet, pivot_table)
            align_pivot_row_order(summary, pivot_table)
            body = pivot_table.DataBodyRange
            if body is None:
                return
            data_row_start = int(body.Row)
            header_row = data_row_start - 1
            data_row_end = data_row_start + int(body.Rows.Count) - 1
            cancel_col = _pivot_header_column(pivot_table, header_row, "Cancel")
            so_col = _pivot_header_column(pivot_table, header_row, "SO Complete")
            denominators = completion_denominator_references(summary)

            def _apply_percentage_presentation(format_source) -> None:
                def _copy_format(source_row: int, target_start_row: int, target_end_row: int | None = None) -> None:
                    if format_source is None or target_start_row > (target_end_row or target_start_row):
                        return

                    target_end_row = target_end_row or target_start_row
                    try:
                        format_source.Cells(source_row, 1).Copy()
                        pivot_sheet.Range(
                            pivot_sheet.Cells(target_start_row, formula_col),
                            pivot_sheet.Cells(target_end_row, formula_col),
                        ).PasteSpecial(Paste=-4122)  # xlPasteFormats
                        xl.CutCopyMode = False
                    except Exception:
                        pass

                try:
                    if format_source is not None:
                        roles = percentage_format_roles.get(format_key, {})
                        for role, first_row, last_row in percentage_format_row_spans(header_row, data_row_end):
                            default_row = format_source.Rows.Count if role == "grand_total" else 1 if role == "header" else 2
                            _copy_format(roles.get(role, default_row), first_row, last_row)
                except Exception:
                    pass

                try:
                    pivot_sheet.Range(
                        pivot_sheet.Cells(data_row_start, formula_col),
                        pivot_sheet.Cells(data_row_end, formula_col),
                    ).NumberFormat = "0.00%"
                except Exception:
                    pass

            formula_col = pivot_table.TableRange1.Column + pivot_table.TableRange1.Columns.Count
            formula_letter = _column_letter(formula_col)

            pivot_sheet.Cells(header_row, formula_col).Value = percentage_completion_header
            numerator_columns = [column for column in (cancel_col, so_col) if column is not None]
            for row_index in range(data_row_start, data_row_end + 1):
                key = pivot_row_identity(body.Cells(row_index - data_row_start + 1, 1))
                if key not in denominators:
                    raise RuntimeError(f"PivotTable '{pivot_table.Name}' has no summary count for {key!r}.")
                formula = completion_percentage_formula(
                    [f"{_column_letter(column)}{row_index}" for column in numerator_columns], denominators[key],
                )
                pivot_sheet.Range(f"{formula_letter}{row_index}").Formula = formula
                pivot_sheet.Range(f"{formula_letter}{row_index}").NumberFormat = "0.00%"

            format_source = percentage_format_sources.get(format_key)
            _apply_percentage_presentation(format_source)
            if format_key in percentage_column_widths:
                try:
                    pivot_sheet.Columns(formula_col).ColumnWidth = percentage_column_widths[format_key]
                except Exception:
                    pass

        def _format_percentage_completion_columns() -> None:
            maximum_row = int(pivot_sheet.UsedRange.Row + pivot_sheet.UsedRange.Rows.Count - 1)
            for header_row, column_index in completion_percentage_headers(pivot_sheet):
                last_row = percentage_block_end_row(pivot_sheet, header_row, column_index, maximum_row)
                if last_row > header_row:
                    percentage_range = pivot_sheet.Range(
                        pivot_sheet.Cells(header_row + 1, column_index),
                        pivot_sheet.Cells(last_row, column_index),
                    )
                    percentage_range.NumberFormat = "0.00%"
                    percentage_range.Calculate()
                    for cell in percentage_range:
                        if str(cell.Text).startswith(('#REF!', '#DIV/0!', '#VALUE!', '#NAME?', '#N/A', '#NUM!')):
                            raise RuntimeError(f"Invalid completion formula at {cell.Address}: {cell.Text}")

        data_sheet = _sheet_by_name(target_wb, VLOOKUP_SHEET_NAME)
        generated_data_sheet = _sheet_by_name(generated_wb, VLOOKUP_SHEET_NAME)
        generated_progress_sheet = _sheet_by_name(generated_wb, progress_sheet_name)
        pivot_sheet = _sheet_by_name(target_wb, PIVOT_SHEET_NAME)

        if data_sheet is None or generated_data_sheet is None or pivot_sheet is None:
            raise RuntimeError("Could not find required sheets for template update.")

        pivot_column_widths = {
            column: float(pivot_sheet.Columns(column).ColumnWidth)
            for column in range(1, int(pivot_sheet.UsedRange.Column + pivot_sheet.UsedRange.Columns.Count))
        }
        pivot_alignment_models = capture_pivot_alignments(pivot_sheet)
        for pivot in pivot_sheet.PivotTables():
            pivot.PreserveFormatting = True
            pivot.HasAutoFormat = False
        _capture_percentage_formats()
        _profile("capture PIVOT percentage formats")
        progress_template_state = _capture_template_progress_state()
        hidden_progress_year_values = progress_template_state.hidden_year_values
        template_left_order = progress_template_state.left_row_order
        template_right_order = progress_template_state.right_row_order
        _profile("capture progress state")
        template_header_model = _capture_sheet_header_model(data_sheet, generated_data_sheet.UsedRange.Columns.Count)
        _profile("capture ALL ORDER header model")
        template_column_widths = _capture_template_column_widths(data_sheet)
        template_date_number_formats = _capture_template_date_number_formats(data_sheet)
        template_target_header = _first_target_header_caption(data_sheet)
        template_aging_number_format = _header_number_format(
            data_sheet,
            normalize_header_key(AGING_OF_RFS_HEADER),
        )
        _profile("capture ALL ORDER formats")

        row_count, column_count = _copy_used_range(generated_data_sheet, data_sheet, preserve_first_table=True)
        _profile("copy generated ALL ORDER into template")
        _ensure_table(data_sheet, row_count, column_count)
        _apply_template_column_widths(data_sheet, column_count, template_column_widths)
        _hide_columns_by_header(data_sheet, row_count, column_count)
        _apply_template_date_number_formats(data_sheet, row_count, column_count, template_date_number_formats)
        aging_number_format = template_aging_number_format
        if target_header_period(template_target_header) != target_header_period(target_header):
            aging_number_format = EXCEL_AGING_MONTH_ROLLOVER_FORMAT
        _apply_number_format_by_header(
            data_sheet,
            row_count,
            column_count,
            normalize_header_key(AGING_OF_RFS_HEADER),
            aging_number_format,
        )
        _ensure_date_column_widths(data_sheet, column_count)
        _profile("apply ALL ORDER table/formats")

        _delete_on_progress_sheets()
        progress_sheet = None
        if generated_progress_sheet is not None:
            progress_sheet = target_wb.Worksheets.Add(None, data_sheet)
            progress_sheet.Name = progress_sheet_name
            _copy_used_range(generated_progress_sheet, progress_sheet)
        _profile("replace ALL ORDER ON PROGRESS sheet")

        def _add_on_progress_pivots(shared_pivot_cache) -> None:
            if progress_sheet is None or not target_header:
                return

            xl_count = -4112
            xl_page_field = 3
            xl_row_field = 1
            xl_tabular_row = 1
            progress_sheet.Cells.Clear()
            if progress_template_state.tab_color is not None:
                try:
                    progress_sheet.Tab.Color = progress_template_state.tab_color
                except Exception:
                    pass
            for column_index, width in progress_template_state.column_widths.items():
                try:
                    progress_sheet.Columns(column_index).ColumnWidth = width
                except Exception:
                    pass
            for row_index, height in progress_template_state.row_heights.items():
                try:
                    progress_sheet.Rows(row_index).RowHeight = height
                except Exception:
                    pass

            month_full = target_header_month_name(target_header)
            if not month_full:
                raise RuntimeError(f"Could not determine report month from target header: {target_header}")
            target_month_label = f"Target {month_full}" if month_full else ""
            source_month_label = f"This {month_full}" if month_full else ""
            after_month_label = f"After {month_full}" if month_full else ""
            before_month_label = f"Before {month_full}" if month_full else ""
            left_order = _adapt_progress_row_order(
                template_left_order,
                [target_month_label, after_month_label],
                target_month_label,
                after_month_label,
                before_month_label,
            )
            right_order = _adapt_progress_row_order(
                template_right_order,
                [before_month_label, "Target Not Yet Inputted"],
                target_month_label,
                after_month_label,
                before_month_label,
            )

            def _build_progress_pivot(
                top_left_cell,
                table_name: str,
                visible_row_items: list[str] | None = None,
                exclude_phase_values: set[str] | None = None,
            ) -> None:
                pt = shared_pivot_cache.CreatePivotTable(
                    TableDestination=progress_sheet.Range(top_left_cell),
                    TableName=table_name,
                )
                pt.ManualUpdate = True

                try:
                    year_field = pt.PivotFields(YEAR_FAB_UPLOAD_HEADER)
                    year_field.Orientation = xl_page_field
                    year_field.Position = 1
                    year_field.EnableMultiplePageItems = True
                    for item in year_field.PivotItems():
                        if (
                            str(item.Name).strip() in hidden_progress_year_values
                            or is_excluded_year_fab_upload_value(item.Value)
                        ):
                            item.Visible = False
                except Exception:
                    pass

                try:
                    process_field = pt.PivotFields(PROCESS_ADJUSTMENT_HEADER)
                    process_field.Orientation = xl_page_field
                    process_field.Position = 2
                    set_visible_items_exact(process_field, {"New Reg", "Non New Reg"})
                except Exception:
                    pass

                try:
                    phase_field = pt.PivotFields(PHASE_HEADER_PREFIX)
                    phase_field.Orientation = xl_page_field
                    phase_field.Position = 3
                    allowed_phases = PIVOT_PHASE_ORDER
                    if exclude_phase_values:
                        excluded_lower = {value.lower() for value in exclude_phase_values}
                        allowed_phases = tuple(
                            value for value in allowed_phases if value.lower() not in excluded_lower
                        )
                    set_visible_items_exact(phase_field, allowed_phases)
                except Exception:
                    pass

                try:
                    row_field = pt.PivotFields(target_header)
                    row_field.Orientation = xl_row_field
                    row_field.LayoutForm = xl_tabular_row
                except Exception:
                    pass

                def _apply_row_filter() -> None:
                    if not visible_row_items:
                        return

                    row_field = pt.PivotFields(target_header)
                    visible_lower = {value.lower() for value in visible_row_items}
                    for item in row_field.PivotItems():
                        item_name = str(item.Name).strip()
                        compare_name = target_month_label if item_name == source_month_label else item_name
                        if compare_name.lower() in visible_lower:
                            item.Visible = True
                    for item in row_field.PivotItems():
                        item_name = str(item.Name).strip()
                        compare_name = target_month_label if item_name == source_month_label else item_name
                        if compare_name.lower() not in visible_lower:
                            item.Visible = False
                    for position, label in enumerate(visible_row_items, start=1):
                        for item in row_field.PivotItems():
                            item_name = str(item.Name).strip()
                            compare_name = target_month_label if item_name == source_month_label else item_name
                            if compare_name.lower() == label.lower():
                                item.Position = position
                                break

                    unexpected_visible = []
                    for item in row_field.PivotItems():
                        item_name = str(item.Name).strip()
                        compare_name = target_month_label if item_name == source_month_label else item_name
                        if bool(item.Visible) and compare_name.lower() not in visible_lower:
                            unexpected_visible.append(item_name)
                    if unexpected_visible:
                        raise RuntimeError(
                            f"Pivot row filter '{target_header}' retained unexpected items: "
                            f"{', '.join(unexpected_visible)}"
                        )

                try:
                    count_field = pt.AddDataField(pt.PivotFields(QUO_HEADER), "Count of quo", xl_count)
                    count_field.NumberFormat = "0"
                except Exception:
                    pass

                try:
                    destination_column = int(progress_sheet.Range(top_left_cell).Column)
                    pt.TableStyle2 = progress_template_state.pivot_styles.get(
                        destination_column,
                        "PivotStyleLight16",
                    )
                except Exception:
                    pass

                pt.ManualUpdate = False
                pt.RefreshTable()

                if source_month_label and target_month_label:
                    try:
                        row_field = pt.PivotFields(target_header)
                        for item in row_field.PivotItems():
                            if str(item.Name).strip() == source_month_label:
                                item.Caption = target_month_label
                    except Exception:
                        pass

                _apply_row_filter()
                pt.Update()

            _build_progress_pivot(
                "A1",
                f"PivotTable_{progress_sheet_name}_1",
                visible_row_items=left_order if month_full else None,
            )
            _build_progress_pivot(
                "D1",
                f"PivotTable_{progress_sheet_name}_2",
                visible_row_items=right_order if month_full else None,
                exclude_phase_values={"cancel", "so complete"},
            )

            for cell_address, value in (
                ("A1", YEAR_FAB_UPLOAD_HEADER),
                ("B1", "(Multiple Items)"),
                ("A2", PROCESS_ADJUSTMENT_HEADER),
                ("B2", "(All)"),
                ("A3", PHASE_HEADER_PREFIX),
                ("B3", "(All)"),
                ("D1", YEAR_FAB_UPLOAD_HEADER),
                ("E1", "(Multiple Items)"),
                ("D2", PROCESS_ADJUSTMENT_HEADER),
                ("E2", "(All)"),
                ("D3", PHASE_HEADER_PREFIX),
                ("E3", "(Multiple Items)"),
            ):
                try:
                    progress_sheet.Range(cell_address).Value = value
                except Exception:
                    pass

            # Pivot creation can auto-fit the destination columns. Reapply the
            # captured template dimensions after both PivotTables are complete.
            for column_index, width in progress_template_state.column_widths.items():
                try:
                    progress_sheet.Columns(column_index).ColumnWidth = width
                except Exception:
                    pass
            for row_index, height in progress_template_state.row_heights.items():
                try:
                    progress_sheet.Rows(row_index).RowHeight = height
                except Exception:
                    pass

        generated_wb.Close(SaveChanges=False)
        generated_wb = None
        _profile("close generated workbook")

        data_range = data_sheet.Range(data_sheet.Cells(1, 1), data_sheet.Cells(row_count, column_count))
        source_data = f"'{VLOOKUP_SHEET_NAME}'!{data_range.Address}"
        pivot_report_date = validated_pivot_report_date(report_date, target_header)

        def _apply_dashboard_pivot_spec(pivot_table) -> bool:
            pivot_name = str(pivot_table.Name).split("_", 1)[0]
            changed = False
            target_mode = REPORT_ONE_PIVOT_TARGET_FILTERS.get(pivot_name)
            if target_mode:
                changed = apply_month_target_filter(
                    pivot_table,
                    pivot_report_date,
                    target_mode,
                    orientation=3,
                ) or changed

            phase_field = find_named_pivot_field(pivot_table, {PHASE_HEADER_PREFIX})
            if pivot_name in {"PivotTable8", "PivotTable9", "PivotTable12"}:
                changed = set_visible_items_exact(phase_field, REPORT_ONE_ACTIVE_PHASES) or changed
            elif pivot_name == "PivotTable13":
                changed = set_visible_items_exact(phase_field, PIVOT_PHASE_ORDER[:7]) or changed
            elif pivot_name in REPORT_ONE_PIVOT_TARGET_FILTERS:
                changed = set_visible_items_exact(phase_field, PIVOT_PHASE_ORDER) or changed
            return changed

        refreshed_count = 0
        rebuilt_pivot_names = set()
        pivot_tables = pivot_sheet.PivotTables()
        for pivot_index in range(1, pivot_tables.Count + 1):
            pivot_table = pivot_tables(pivot_index)
            pivot_profile_start = perf_counter()
            try:
                configure_pivot_cache_for_current_source(pivot_table.PivotCache())
                pivot_table.SaveData = True
                pivot_table.RefreshTable()
                if _restore_template_specific_pivot_filters(pivot_table):
                    pivot_table.RefreshTable()
                if str(pivot_table.Name) == "PivotTable17":
                    pivot_table_range = pivot_table.TableRange2
                    pivot_error_text = str(pivot_sheet.Range("D113").Text).strip().upper()
                    if (
                        pivot_table_range.Columns.Count <= 1
                        or pivot_table_range.Rows.Count <= 1
                        or pivot_error_text in {"#SPILL!", "#VALUE!"}
                    ):
                        try:
                            pivot_table.TableRange2.Clear()
                        except Exception:
                            pass
                        try:
                            pivot_sheet.Range("D109:L130").Clear()
                        except Exception:
                            pass

                        target_match = re.search(r"1\s+([A-Za-z]+)\s+(\d{4}|\d{2})", target_header)
                        target_month = target_match.group(1) if target_match else ""
                        target_year = target_match.group(2)[-2:] if target_match else ""
                        target_month_label = f"Target {target_month}" if target_month else ""
                        short_target_header = (
                            f"TARGET  Detemined as 1 {target_month[:3]} {target_year}"
                            if target_month and target_year
                            else target_header
                        )

                        pivot_cache = target_wb.PivotCaches().Create(SourceType=1, SourceData=source_data)
                        try:
                            pivot_table = pivot_cache.CreatePivotTable(
                                TableDestination=pivot_sheet.Range("D113"),
                                TableName="PivotTable17",
                            )
                        except Exception:
                            pivot_table = pivot_cache.CreatePivotTable(
                                TableDestination=pivot_sheet.Range("D113"),
                                TableName="PivotTable17_Rebuilt",
                            )

                        rebuilt_pivot_names.add(str(pivot_table.Name))
                        pivot_table.ManualUpdate = True
                        try:
                            pivot_table.CompactLayoutRowHeader = "Div./Dept."
                            pivot_table.CompactLayoutColumnHeader = "Column Labels"
                            pivot_table.RowGrand = False
                            pivot_table.ColumnGrand = True
                        except Exception:
                            pass

                        for position, field_name in enumerate(
                            (PIVOT_TEMPLATE_SERVICE_DELIVERY_DIV_HEADER, DEPT_SD_HEADER),
                            start=1,
                        ):
                            try:
                                row_field = pivot_table.PivotFields(field_name)
                                row_field.Orientation = 1
                                row_field.Position = position
                            except Exception:
                                pass

                        try:
                            column_field = pivot_table.PivotFields(PHASE_HEADER_PREFIX)
                            column_field.Orientation = 2
                            column_field.Position = 1
                            column_field.Caption = PHASE_HEADER_PREFIX
                            column_field.EnableMultiplePageItems = True
                            visible_phase_values = {
                                "02-survey",
                                "05-customer preparation",
                                "06-installation",
                                "07-uat on hold",
                                "cancel",
                                "so complete",
                            }
                            for item in column_field.PivotItems():
                                try:
                                    item.Visible = (
                                        _normalized_pivot_item_name(getattr(item, "Value", item.Name))
                                        in visible_phase_values
                                    )
                                except Exception:
                                    pass
                        except Exception:
                            pass

                        for field_name, position, visible_values in (
                            (YEAR_FAB_UPLOAD_HEADER, 1, None),
                            (PROCESS_ADJUSTMENT_HEADER, 2, {"non new reg"}),
                            (short_target_header, 3, {target_month_label.lower()} if target_month_label else None),
                        ):
                            try:
                                page_field = pivot_table.PivotFields(field_name)
                                page_field.Orientation = 3
                                page_field.Position = position
                                page_field.EnableMultiplePageItems = True
                                if visible_values is not None:
                                    for item in page_field.PivotItems():
                                        try:
                                            item.Visible = (
                                                _normalized_pivot_item_name(getattr(item, "Value", item.Name))
                                                in visible_values
                                            )
                                        except Exception:
                                            pass
                                elif field_name == YEAR_FAB_UPLOAD_HEADER:
                                    for item in page_field.PivotItems():
                                        try:
                                            item.Visible = not is_excluded_year_fab_upload_value(
                                                getattr(item, "Value", item.Name)
                                            )
                                        except Exception:
                                            pass
                            except Exception:
                                pass

                        try:
                            count_field = pivot_table.AddDataField(
                                pivot_table.PivotFields(QUO_HEADER),
                                "Count of quo",
                                -4112,
                            )
                            count_field.NumberFormat = "0"
                        except Exception:
                            pass
                        try:
                            pivot_table.TableStyle2 = "PivotStyleLight14"
                        except Exception:
                            pass
                        pivot_table.ManualUpdate = False
                        pivot_table.RefreshTable()

                if _apply_dashboard_pivot_spec(pivot_table):
                    pivot_table.RefreshTable()

                refreshed_count += 1
                if profile_enabled:
                    print(
                        f"[profile] refresh {pivot_table.Name}: {perf_counter() - pivot_profile_start:.2f}s",
                        file=sys.stderr,
                    )
            except Exception as exc:
                print(
                    f"[warn] Could not refresh PivotTable '{pivot_table.Name}' on '{pivot_sheet.Name}': {exc}",
                    file=sys.stderr,
                )

        if progress_sheet is not None:
            # Progress pivots must not share a cache with the dashboard pivots.
            # Excel can propagate field orientation and item visibility across
            # PivotTables that reuse the same cache during a month rollover.
            on_progress_cache = target_wb.PivotCaches().Create(
                SourceType=1,
                SourceData=source_data,
            )
            configure_pivot_cache_for_current_source(on_progress_cache)
            _add_on_progress_pivots(on_progress_cache)
        _profile("build ALL ORDER ON PROGRESS pivots")

        month_upper = pivot_report_date.strftime("%B").upper()
        update_dynamic_pivot_section_titles(
            pivot_sheet,
            {
                "target complete": (
                    f" TARGET COMPLETE {month_upper} {pivot_report_date.year} "
                    f"(Based on Dashboard 1 {month_upper} {pivot_report_date.year})"
                ),
                "status order with aging from rfs commit date": (
                    f"STATUS ORDER WITH AGING FROM RFS COMMIT DATE "
                    f"{month_upper} {pivot_report_date.strftime('%y')}"
                ),
                "delay completion": (
                    f"DELAY COMPLETION (SHOULD BE COMPLETE BEFORE "
                    f"{month_upper} {pivot_report_date.year})"
                ),
                "target after": f"TARGET AFTER {month_upper} {pivot_report_date.year}",
            },
        )

        # Refreshing another PivotTable from the shared cache can auto-fit
        # PIVOT columns again, so presentation must be the final pivot pass.
        restore_dashboard_pivot_presentation(pivot_sheet, pivot_column_widths)
        for pivot_index in range(1, pivot_tables.Count + 1):
            pivot_table = pivot_tables(pivot_index)
            _repair_completion_formula(pivot_table)
        _format_percentage_completion_columns()
        align_completion_threshold_legends(
            pivot_sheet,
            pivot_report_date,
            (
                (16, 1, "weekly"),
                (13, 1, "weekly"),
                (12, 1, "target_after"),
            ),
        )
        ensure_percentage_completion_column_widths(pivot_sheet)
        resize_pivot_section_banners(pivot_sheet)
        _profile("finalize PIVOT presentation")

        if target_after_percentage_format_sheet is not None:
            try:
                target_after_percentage_format_sheet.Delete()
            except Exception:
                pass

        _apply_sheet_header_model(data_sheet, template_header_model, column_count)
        _delete_sheet_header_model(template_header_model)
        _profile("restore ALL ORDER header model")

        restore_pivot_alignments(pivot_sheet, pivot_alignment_models, preserve_new_header_horizontal=True,
                                 native_row_headers=rebuilt_pivot_names | REPORT_ONE_NATIVE_ROW_HEADER_PIVOTS)
        align_table_body_columns(data_sheet)

        target_wb.Save()
        _profile("save workbook")
        print(f"[info] Refreshed {refreshed_count} template PivotTables in {output_path.name}")
    except Exception as exc:
        print(f"[warn] Could not update template workbook via COM: {exc}", file=sys.stderr)
        raise
    finally:
        if generated_wb is not None:
            try:
                generated_wb.Close(SaveChanges=False)
            except Exception:
                pass
        if target_wb is not None:
            try:
                target_wb.Close(SaveChanges=False)
            except Exception:
                pass
        if xl is not None:
            try:
                xl.Quit()
            except Exception:
                pass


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
        number_format = EXCEL_DATETIME_DISPLAY_FORMAT if has_time_component else EXCEL_DATE_DISPLAY_FORMAT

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
    datetime_values = source_values.map(lambda value: isinstance(value, (datetime, date)), na_action="ignore")
    if not (date_shaped | datetime_values.reindex(date_shaped.index, fill_value=False)).mean() >= 0.8:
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
        font_color = EXCEL_RED_FONT_COLOR if fill_color == EXCEL_YELLOW_HEADER_FILL else EXCEL_HEADER_FONT_COLOR
        cell.font = Font(color=font_color, bold=True)
        if fill_color is not None:
            cell.fill = PatternFill(fill_type="solid", fgColor=fill_color)


def header_fill_color(header_value: object) -> str | None:
    normalized = normalize_header_key(header_value)
    if not normalized:
        return None

    if (
        normalized in {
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
        normalized in {
            normalize_header_key(PROCESS_ADJUSTMENT_HEADER),
            normalize_header_key(AGING_OF_RFS_HEADER),
            normalize_header_key(YEAR_FAB_UPLOAD_HEADER),
        }
        or normalized.startswith("phase") and normalized != normalize_header_key(PHASE_HEADER_PREFIX)
    ):
        return EXCEL_YELLOW_HEADER_FILL

    return None


def normalize_header_key(header_value: object) -> str:
    return re.sub(r"[^a-z0-9]+", "", str(header_value).lower())


def first_target_header(df: pd.DataFrame) -> str:
    return next((column for column in df.columns if str(column).startswith("TARGET")), "")


def env_flag_enabled(name: str) -> bool:
    return os.getenv(name, "").strip().lower() in {"1", "true", "yes"}


def resolve_csv_files(input_path: Path) -> list[Path]:
    if input_path.is_file():
        return [input_path]

    if not input_path.is_dir():
        raise FileNotFoundError(f"Input path does not exist: {input_path}")

    files = sorted(input_path.glob("*.csv"))
    if not files:
        raise FileNotFoundError(f"No CSV files found in: {input_path}")

    return files


def default_output_path(input_path: Path, combine: bool) -> Path:
    if input_path.is_file():
        return input_path.parent / output_filename_from_csv_path(input_path)

    output_dir = input_path.parent / DEFAULT_OUTPUT_DIR

    if combine:
        return output_dir / "combined.xlsx"

    return output_dir


def resolve_output_path(input_path: Path, csv_files: list[Path], args: argparse.Namespace) -> Path:
    output = args.output or default_output_path(input_path, args.combine)

    if input_path.is_file() and (output.exists() and output.is_dir()):
        return output / output_filename_from_csv_path(input_path)

    if input_path.is_dir() and args.combine and output.suffix.lower() != ".xlsx":
        return output / "combined.xlsx"

    if input_path.is_dir() and not args.combine and output.suffix.lower() == ".xlsx":
        raise ValueError("Use --combine when writing multiple CSV files to one .xlsx output file.")

    if len(csv_files) == 1 and input_path.is_dir() and args.combine and output.suffix.lower() != ".xlsx":
        return output / "combined.xlsx"

    return output


def build_options(args: argparse.Namespace, output_path: Path) -> ConvertOptions:
    return ConvertOptions(
        output=output_path,
        delimiter=args.delimiter,
        encoding=args.encoding,
        normalize_headers=not args.no_normalize_headers,
        keep_empty=args.keep_empty,
        drop_empty_columns=args.drop_empty_columns,
        dedupe=args.dedupe,
        infer_types=args.infer_types,
        combine=args.combine,
        refresh_template=not args.skip_template_refresh,
        lookup_workbook=None,
    )


def convert_csv_files(input_path: Path, csv_files: list[Path], output_path: Path, options: ConvertOptions) -> None:
    if len(csv_files) == 1 and input_path.is_file():
        convert_one(csv_files[0], output_path, options)
        return

    convert_many(csv_files, options)


def convert_one(csv_path: Path, output_path: Path, options: ConvertOptions) -> None:
    profile_enabled = env_flag_enabled("CSV_TO_EXCEL_PROFILE")
    profile_start = perf_counter()
    profile_last = profile_start

    def _profile(stage: str) -> None:
        nonlocal profile_last
        if not profile_enabled:
            return
        now = perf_counter()
        print(
            f"[profile] {stage}: +{now - profile_last:.2f}s total={now - profile_start:.2f}s",
            file=sys.stderr,
        )
        profile_last = now

    output_path.parent.mkdir(parents=True, exist_ok=True)
    raw_df = read_csv(csv_path, options)
    _profile("read CSV")
    df = clean_dataframe(raw_df, options, csv_path)
    _profile("clean CSV dataframe")
    lookup_workbook = lookup_workbook_for_options(options)
    mappings = load_lookup_mappings(lookup_workbook)
    _profile("load lookup workbook mappings")
    progress_sheet_name = on_progress_sheet_name(csv_path)

    with tempfile.TemporaryDirectory(prefix="csv_to_excel_", dir=output_path.parent) as temp_dir:
        generated_workbook_path = Path(temp_dir) / "today-data.xlsx"
        with pd.ExcelWriter(generated_workbook_path, engine="openpyxl") as writer:
            output_df, hidden_columns = write_all_order_sheet_for_template(
                writer,
                df,
                csv_path,
                mappings,
            )
            write_on_progress_sheet(writer, output_df, csv_path, progress_sheet_name)
        _profile("write temporary workbook")

        target_header = first_target_header(output_df)
        if options.refresh_template:
            shutil.copy2(lookup_workbook, output_path)
            _profile("copy template workbook")
            update_template_workbook_via_com(
                output_path,
                generated_workbook_path,
                progress_sheet_name,
                target_header,
                hidden_columns,
                reference_date_from_csv_path(csv_path),
            )
            _profile("update template workbook via Excel COM")
        else:
            shutil.copy2(generated_workbook_path, output_path)
            _profile("copy generated workbook")

    print(f"Wrote {output_path}")


def convert_many(csv_files: list[Path], options: ConvertOptions) -> None:
    mappings = load_lookup_mappings(lookup_workbook_for_options(options))
    if options.combine:
        options.output.parent.mkdir(parents=True, exist_ok=True)
        used_sheet_names: set[str] = set()
        with pd.ExcelWriter(options.output, engine="openpyxl") as writer:
            for csv_path in csv_files:
                df = clean_dataframe(read_csv(csv_path, options), options, csv_path)
                sheet_name = sanitize_sheet_name(csv_path, used_sheet_names)
                output_df = write_excel_sheet(
                    writer,
                    df,
                    sheet_name,
                    mappings,
                )
                ps_name = on_progress_sheet_name(csv_path, used_sheet_names)
                target_hdr = first_target_header(output_df)
                write_on_progress_sheet(writer, output_df, csv_path, ps_name)
        print(f"Wrote {options.output}")
        if target_hdr:
            add_pivot_tables_via_com(options.output, ps_name, target_hdr)
        return

    options.output.mkdir(parents=True, exist_ok=True)
    for csv_path in csv_files:
        convert_one(csv_path, options.output / output_filename_from_csv_path(csv_path), options)


def parse_args(argv: list[str]) -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Clean CSV data and export it to Excel (.xlsx).",
    )
    parser.add_argument(
        "input",
        nargs="?",
        type=Path,
        default=Path(DEFAULT_INPUT_DIR),
        help=f"CSV file or directory containing CSV files. Defaults to .\\{DEFAULT_INPUT_DIR}.",
    )
    parser.add_argument(
        "-o",
        "--output",
        type=Path,
        help=f"Output .xlsx file or output directory. Defaults to .\\{DEFAULT_OUTPUT_DIR} for directory input.",
    )
    parser.add_argument("--delimiter", help="CSV delimiter. Auto-detected when omitted.")
    parser.add_argument("--encoding", help="CSV encoding. Auto-detected when omitted.")
    parser.add_argument(
        "--keep-empty",
        action="store_true",
        help="Keep fully empty rows. Empty columns are kept by default.",
    )
    parser.add_argument(
        "--drop-empty-columns",
        action="store_true",
        help="Drop columns where all values are empty.",
    )
    parser.add_argument(
        "--no-normalize-headers",
        action="store_true",
        help="Keep original column names instead of converting underscores to readable headers.",
    )
    parser.add_argument(
        "--dedupe",
        action="store_true",
        help="Remove duplicate rows after cleaning.",
    )
    parser.add_argument(
        "--infer-types",
        action="store_true",
        help="Infer numeric and date columns. By default, values are preserved as text.",
    )
    parser.add_argument(
        "--combine",
        action="store_true",
        help="When input is a directory, write all CSV files to one workbook with one sheet per file.",
    )
    parser.add_argument(
        "--skip-template-refresh",
        action="store_true",
        default=env_flag_enabled("CSV_TO_EXCEL_SKIP_TEMPLATE_REFRESH"),
        help="Skip Windows Excel COM template refresh and write the portable generated workbook.",
    )
    return parser.parse_args(argv)


def main(argv: list[str] | None = None) -> int:
    args = parse_args(argv or sys.argv[1:])
    input_path = args.input.resolve()

    try:
        csv_files = resolve_csv_files(input_path)
        output_path = resolve_output_path(input_path, csv_files, args).resolve()
        options = build_options(args, output_path)
        convert_csv_files(input_path, csv_files, output_path, options)
    except Exception as exc:
        print(f"Error: {exc}", file=sys.stderr)
        return 1

    return 0


if __name__ == "__main__":
    raise SystemExit(main())
