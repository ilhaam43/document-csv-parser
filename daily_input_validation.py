"""Read-only upload checks for Report 3 and the Daily Pipeline."""

import csv
from pathlib import Path
from xml.etree.ElementTree import ParseError
from zipfile import BadZipFile

from openpyxl import load_workbook
from openpyxl.utils.exceptions import InvalidFileException

import csv_to_excel as daily
import csv_to_excel_on_going as ongoing
import generate_iphone_tracking as iphone


class InputValidationError(ValueError):
    pass


def _invalid(path, role, reason):
    return InputValidationError(f"{role} ({path.name}): {reason}")


def _check_workbook(
    path: Path, role: str, *, headers: dict[str, tuple[str, ...]],
    extra_sheets: tuple[str, ...] = (), progress_prefix: str | None = None,
    normalize=iphone.normalize_header_key,
) -> None:
    try:
        book = load_workbook(path, read_only=True, data_only=True, keep_links=False)
        try:
            names = {sheet.title for sheet in book.worksheets}
            missing = set(headers).union(extra_sheets) - names
            if missing:
                raise _invalid(path, role, "Missing worksheet(s): " + ", ".join(sorted(missing)) + ".")
            if progress_prefix and not any(name.startswith(progress_prefix) for name in names):
                raise _invalid(path, role, f"Missing worksheet starting with '{progress_prefix}'.")
            for name, required in headers.items():
                row = next(book[name].iter_rows(min_row=1, max_row=1, values_only=True), ())
                found = {normalize(value) for value in row if value is not None}
                absent = [header for header in required if normalize(header) not in found]
                if absent:
                    raise _invalid(path, role, f"'{name}' is missing header(s): {', '.join(absent)}.")
        finally:
            book.close()
    except InputValidationError:
        raise
    except (BadZipFile, InvalidFileException, ParseError, OSError, KeyError, TypeError, ValueError) as exc:
        raise _invalid(path, role, "Cannot read this Excel workbook. Re-export it as .xlsx.") from exc


def _check_iphone_reference(path: Path) -> None:
    role = "Previous iPhone Excel"
    _check_workbook(
        path, role,
        headers={iphone.IPHONE_SHEET_NAME: (iphone.QUO_HEADER,)},
        extra_sheets=(iphone.ALL_ORDER_SHEET_NAME, iphone.PIVOT_SHEET_NAME),
        progress_prefix=iphone.ON_PROGRESS_PREFIX,
    )
    _check_iphone_date(path, role)


def _check_iphone_date(path: Path, role: str) -> None:
    try:
        iphone.reference_date_from_workbook_path(path)
    except ValueError as exc:
        raise _invalid(path, role, "The filename must include the report date, e.g. 25 November 2026.") from exc


def validate_report_3_inputs(tracking: Path, reference: Path) -> None:
    role = "Daily Tracking Excel"
    _check_workbook(tracking, role, headers={
        iphone.ALL_ORDER_SHEET_NAME: (iphone.QUO_HEADER, iphone.PRODUCT_CATEGORY_HEADER),
    })
    _check_iphone_date(tracking, role)
    _check_iphone_reference(reference)


def _check_csv(path: Path, role: str, required: dict[str, set[str]], *, require_data: bool = False) -> None:
    try:
        encoding = daily.detect_encoding(path)
        delimiter = daily.detect_delimiter(path, encoding)
        with path.open(encoding=encoding, errors="replace", newline="") as handle:
            rows = (row for row in csv.reader(handle, delimiter=delimiter, skipinitialspace=True)
                    if any(cell.strip() for cell in row))
            header = next(rows, None)
            if header is None:
                raise _invalid(path, role, "CSV is empty.")
            found = {ongoing.normalize_header_key(value) for value in header}
            missing = [label for label, aliases in required.items() if not found.intersection(aliases)]
            if missing:
                raise _invalid(path, role, f"Missing CSV header(s): {', '.join(missing)}.")
            if require_data and next(rows, None) is None:
                raise _invalid(path, role, "CSV has headers but no data rows.")
    except (OSError, UnicodeError, csv.Error) as exc:
        raise _invalid(path, role, "Cannot read this CSV. Re-export the source file.") from exc


def validate_pipeline_inputs(
    raw: Path, daily_reference: Path, log: Path, ongoing_reference: Path,
    iphone_reference: Path, refresh_template: bool,
) -> None:
    _check_csv(raw, "Raw DataOrder CSV", {
        "Quo": {"quo"}, ongoing.CATEGORY_MLD_HEADER: {"categorymld"},
        iphone.PRODUCT_CATEGORY_HEADER: {"productcategory"},
    }, require_data=True)
    _check_workbook(
        daily_reference, "Yesterday Daily Tracking Excel",
        headers={daily.VLOOKUP_SHEET_NAME: daily.LOOKUP_REQUIRED_HEADERS},
        extra_sheets=(daily.PIVOT_SHEET_NAME,) if refresh_template else (),
        normalize=lambda value: daily.normalize_column_name(value, 0),
    )
    _check_csv(log, "Log Update Status CSV", {"Quo / #Quo": {"quo", "#quo"},
                                            "Start Date": {"startdate", "preinstallationstartdate"}})
    _check_workbook(
        ongoing_reference, "Yesterday Ongoing Excel",
        headers={ongoing.SHEET_NAME: (ongoing.QUO_HEADER, ongoing.CATEGORY_MLD_HEADER)},
        extra_sheets=(ongoing.PIVOT_SHEET_NAME,), progress_prefix=ongoing.ON_PROGRESS_SHEET_PREFIX,
    )
    _check_iphone_reference(iphone_reference)
