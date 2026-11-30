"""Target bucket calculation and report-period detection for Daily Tracking."""

from __future__ import annotations

import re
from datetime import date, datetime

import pandas as pd

from .schema import MIN_VALID_TARGET_DATE, TARGET_HEADER_INSERT_AFTER, TARGET_SOURCE_HEADER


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
    result.insert(
        insert_at,
        target_header,
        current_target_values(result[TARGET_SOURCE_HEADER], reference_date),
    )
    return result
