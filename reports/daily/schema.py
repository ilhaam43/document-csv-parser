"""Report 1 column names and header normalization."""

from __future__ import annotations

import re
from collections.abc import Iterable
from datetime import date


TARGET_HEADER_INSERT_AFTER = "Quo"
TARGET_SOURCE_HEADER = "Target + On Hold Duration"
FAB_UPLOAD_HEADER = "FAB Upload"
YEAR_FAB_UPLOAD_HEADER = "YEAR FAB UPLOAD"
RFS_COMMMIT_HEADER = "RFS Commmit"
AGING_OF_RFS_HEADER = "Aging Of RFS"
STATUS_ORDER_HEADER = "STATUS ORDER"
MIN_VALID_TARGET_DATE = date(2000, 1, 1)
MAX_REASONABLE_TARGET_YEARS_AHEAD = 5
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
TARGET_SO_COMPLETE_DATE_HEADERS = ("Target SO Complete Date", "Target SO Completion Date")
VLOOKUP_SHEET_NAME = "ALL ORDER"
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


def normalize_header_key(header_value: object) -> str:
    return re.sub(r"[^a-z0-9]+", "", str(header_value).lower())
