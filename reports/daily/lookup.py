"""Daily Tracking lookups and historical reference rules."""

from __future__ import annotations

import re
from dataclasses import dataclass
from datetime import date
from difflib import SequenceMatcher
from pathlib import Path

import pandas as pd

from .schema import (
    DEPT_SD_HEADER,
    DIVISION_SALES_HEADER,
    GROUP_SALES_HEADER,
    LOOKUP_DIVISION_SALES_HEADER,
    LOOKUP_GROUP_SALES_HEADER,
    LOOKUP_OPTIONAL_HEADERS,
    LOOKUP_REQUIRED_HEADERS,
    LOOKUP_SEGMENT_SALES_HEADER,
    LOOKUP_SERVICE_DELIVERY_DIV_HEADER,
    MAX_REASONABLE_TARGET_YEARS_AHEAD,
    MIN_VALID_TARGET_DATE,
    PHASE_HEADER_PREFIX,
    PIVOT_PHASE_ORDER,
    PM_HEADER,
    PROCESS_ADJUSTMENT_HEADER,
    PROCESS_HEADER,
    PRODUCT_CATEGORY_HEADER,
    QUO_HEADER,
    SALES_HEADER,
    SEGMENT_SALES_HEADER,
    SERVICE_DELIVERY_DIV_HEADER,
    STATUS_HEADER,
    TARGET_SO_COMPLETE_DATE_HEADERS,
    VLOOKUP_SHEET_NAME,
    make_unique_columns,
    normalize_header_key,
)
from .targets import current_target_values, target_header_period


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


def remember_sales_alias_mapping(
    mapping: dict[str, str], sales_name: object, value: object
) -> None:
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
            or (
                current.isupper()
                and not display_name.isupper()
                and len(display_name) == len(current)
            )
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
            if (
                index == len(alias_tokens) - 1
                and len(token) == 1
                and canonical_token.startswith(token)
            ):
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

    missing_headers = [
        header for header in LOOKUP_REQUIRED_HEADERS if header not in lookup_df.columns
    ]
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
    mapping_headers.extend(
        header for header in LOOKUP_OPTIONAL_HEADERS if header in lookup_df.columns
    )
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
            remember_first_mapping(
                service_delivery_div_mapping, pm_value, row[LOOKUP_SERVICE_DELIVERY_DIV_HEADER]
            )

        quo_value = re.sub(r"\s+", " ", str(row[QUO_HEADER]).strip())
        if quo_value and not pd.isna(row[QUO_HEADER]):
            quo_keys.add(quo_value)
        remember_first_mapping(pm_mapping, quo_value, row[PM_HEADER])
        remember_first_mapping(dept_sd_by_quo_mapping, quo_value, row[DEPT_SD_HEADER])
        remember_first_mapping(
            service_delivery_div_by_quo_mapping, quo_value, row[LOOKUP_SERVICE_DELIVERY_DIV_HEADER]
        )
        if STATUS_HEADER in lookup_df.columns:
            remember_first_mapping(status_mapping, quo_value, row[STATUS_HEADER])
        remember_first_mapping(phase_mapping, quo_value, row[PHASE_HEADER_PREFIX])
        if PROCESS_HEADER in lookup_df.columns:
            remember_first_mapping(process_mapping, quo_value, row[PROCESS_HEADER])
        remember_first_mapping(
            process_adjustment_mapping, quo_value, row[PROCESS_ADJUSTMENT_HEADER]
        )
        remember_first_mapping(product_category_mapping, quo_value, row[PRODUCT_CATEGORY_HEADER])
        remember_first_mapping(sales_mapping, quo_value, row[SALES_HEADER])
        remember_first_mapping(
            group_sales_by_quo_mapping, quo_value, row_value(row, LOOKUP_GROUP_SALES_HEADER)
        )
        remember_first_mapping(
            division_sales_by_quo_mapping, quo_value, row_value(row, LOOKUP_DIVISION_SALES_HEADER)
        )
        remember_first_mapping(
            segment_sales_by_quo_mapping, quo_value, row_value(row, LOOKUP_SEGMENT_SALES_HEADER)
        )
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
                remember_sales_alias_mapping(
                    division_sales_mapping, sales_value, division_sales_value
                )
                remember_sales_alias_mapping(
                    segment_sales_mapping, sales_value, segment_sales_value
                )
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
            (
                period
                for column in lookup_df.columns
                for period in (target_header_period(str(column)),)
                if period is not None
            ),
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
    return pd.Series(
        normalized_status.map(phase_mapping), index=status_values.index, dtype="string"
    )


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
    result: pd.DataFrame,
    reference_date: date,
    *,
    source_process: pd.Series | None = None,
    rebuild_period: bool = False,
) -> None:
    required_columns = {PROCESS_HEADER, PROCESS_ADJUSTMENT_HEADER}
    if not required_columns.issubset(result.columns):
        return

    # Classify the export before display-only history fills a blank Process.
    process_source = (
        source_process if rebuild_period and source_process is not None else result[PROCESS_HEADER]
    )
    process_values = process_source.fillna("")
    process_values = process_values.astype("string").str.strip().map(normalize_header_key)
    inferred_new_registration = process_values.eq("newregistration")
    classification = inferred_new_registration.map({True: "New Reg", False: "Non New Reg"})
    if rebuild_period:
        result[PROCESS_ADJUSTMENT_HEADER] = classification
    else:
        missing = result[PROCESS_ADJUSTMENT_HEADER].astype("string").fillna("").str.strip().eq("")
        has_process = process_values.ne("")
        result.loc[missing & has_process, PROCESS_ADJUSTMENT_HEADER] = classification.loc[
            missing & has_process
        ]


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

    pm_values = (
        result[PM_HEADER].astype("string").str.strip() if PM_HEADER in result.columns else None
    )

    if DEPT_SD_HEADER in result.columns and pm_values is not None:
        looked_up_dept_sd = pd.Series(
            pm_values.map(mappings.dept_sd), index=result.index, dtype="string"
        )
        if quo_values is not None:
            looked_up_dept_sd = prefer_quo_lookup(
                mappings.dept_sd_by_quo,
                looked_up_dept_sd,
                preserve_known_blank=True,
            )
        result[DEPT_SD_HEADER] = overlay_lookup(result[DEPT_SD_HEADER], looked_up_dept_sd)

    if pm_values is not None:
        looked_up_service_delivery_div = pd.Series(
            pm_values.map(mappings.service_delivery_div), index=result.index, dtype="string"
        )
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
            insert_at = (
                result.columns.get_loc(DEPT_SD_HEADER) + 1
                if DEPT_SD_HEADER in result.columns
                else len(result.columns)
            )
            result.insert(insert_at, SERVICE_DELIVERY_DIV_HEADER, looked_up_service_delivery_div)

    if quo_values is not None and PROCESS_HEADER in result.columns:
        process_values = result[PROCESS_HEADER].astype("string").str.strip()
        missing_process = process_values.isna() | process_values.eq("")
        looked_up_process = pd.Series(
            quo_values.map(mappings.process), index=result.index, dtype="string"
        )
        has_lookup_process = looked_up_process.notna() & looked_up_process.astype(
            "string"
        ).str.strip().ne("")
        result.loc[missing_process & has_lookup_process, PROCESS_HEADER] = looked_up_process.loc[
            missing_process & has_lookup_process
        ]

    if quo_values is not None and SALES_HEADER in result.columns:
        result[SALES_HEADER] = prefer_quo_lookup(
            mappings.sales, result[SALES_HEADER], preserve_known_blank=True
        )

    if SALES_HEADER in result.columns:
        sales_values = result[SALES_HEADER].astype("string").str.strip()
        sales_alias_keys = sales_values.map(normalize_sales_name_key)
        canonical_sales = pd.Series(
            sales_alias_keys.map(mappings.canonical_sales), index=result.index, dtype="string"
        )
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
            looked_up_group_sales.loc[blank_group_sales & sales_group_sales.notna()] = (
                sales_group_sales.loc[blank_group_sales & sales_group_sales.notna()]
            )
        if GROUP_SALES_HEADER in result.columns:
            result[GROUP_SALES_HEADER] = overlay_lookup(
                result[GROUP_SALES_HEADER], looked_up_group_sales
            )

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
            looked_up_division_sales.loc[blank_division_sales & sales_division_sales.notna()] = (
                sales_division_sales.loc[blank_division_sales & sales_division_sales.notna()]
            )
        if DIVISION_SALES_HEADER in result.columns:
            result[DIVISION_SALES_HEADER] = overlay_lookup(
                result[DIVISION_SALES_HEADER], looked_up_division_sales
            )
        else:
            insert_at = (
                result.columns.get_loc(GROUP_SALES_HEADER) + 1
                if GROUP_SALES_HEADER in result.columns
                else len(result.columns)
            )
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
            looked_up_segment_sales.loc[blank_segment_sales & sales_segment_sales.notna()] = (
                sales_segment_sales.loc[blank_segment_sales & sales_segment_sales.notna()]
            )
        if SEGMENT_SALES_HEADER in result.columns:
            result[SEGMENT_SALES_HEADER] = overlay_lookup(
                result[SEGMENT_SALES_HEADER], looked_up_segment_sales
            )

    if quo_values is not None:
        source_phase = result.get(PHASE_HEADER_PREFIX, result.get(mappings.phase_header))
        source_phase = None if source_phase is None else source_phase.copy()
        looked_up_phase = pd.Series(
            quo_values.map(mappings.phase), index=result.index, dtype="string"
        )
        looked_up_status = pd.Series(
            quo_values.map(mappings.status), index=result.index, dtype="string"
        )
        if mappings.phase_header in result.columns:
            result[mappings.phase_header] = overlay_lookup(
                result[mappings.phase_header], looked_up_phase
            )
        else:
            insert_at = (
                result.columns.get_loc(STATUS_HEADER) + 1
                if STATUS_HEADER in result.columns
                else len(result.columns)
            )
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
            insert_at = (
                result.columns.get_loc(PROCESS_HEADER) + 1
                if PROCESS_HEADER in result.columns
                else len(result.columns)
            )
            result.insert(insert_at, PROCESS_ADJUSTMENT_HEADER, looked_up_process_adjustment)

        apply_current_status_phase_overrides(
            result,
            mappings.phase_header,
            looked_up_status,
            source_phase=source_phase,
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

    target_date_header = next(
        (header for header in TARGET_SO_COMPLETE_DATE_HEADERS if header in df.columns), None
    )
    if target_date_header is None:
        return df

    result = df.copy()
    quo_values = (
        result[QUO_HEADER].astype("string").str.strip().str.replace(r"\s+", " ", regex=True)
    )
    current_dates = pd.to_datetime(result[target_date_header], errors="coerce", format="mixed")
    previous_values = pd.Series(
        quo_values.map(mappings.target_so_complete_date), index=result.index, dtype="string"
    )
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
    target_header = next(
        (column for column in result.columns if str(column).startswith("TARGET")), None
    )
    if target_header is not None:
        fallback_buckets = current_target_values(previous_dates, reference_date)
        result.loc[fallback_rows, target_header] = fallback_buckets.loc[fallback_rows]

    return result
