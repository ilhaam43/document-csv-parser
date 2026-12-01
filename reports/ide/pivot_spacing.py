"""Temporary vertical spacing for tightly packed native IDE PivotTables."""

from __future__ import annotations

import re
from dataclasses import dataclass

import pandas as pd


@dataclass(frozen=True)
class PivotBand:
    top: int
    bottom: int
    names: tuple[str, ...]


@dataclass(frozen=True)
class ReservedRows:
    start: int
    end: int
    pivot_names: tuple[str, ...]


class VerticalPivotOverlap(RuntimeError):
    """Excel could not resize a pivot because a lower pivot occupied its rows."""


def _row_bounds(region) -> tuple[int, int]:
    top = int(region.Row)
    return top, top + int(region.Rows.Count) - 1


def group_pivot_rows(spans: list[tuple[int, int, str]]) -> tuple[PivotBand, ...]:
    bands: list[PivotBand] = []
    for top, bottom, name in sorted(spans):
        if bands and top <= bands[-1].bottom:
            prior = bands[-1]
            bands[-1] = PivotBand(prior.top, max(prior.bottom, bottom), (*prior.names, name))
        else:
            bands.append(PivotBand(top, bottom, (name,)))
    return tuple(bands)


def capture_pivot_bands(sheet) -> tuple[PivotBand, ...]:
    return group_pivot_rows(
        [(*_row_bounds(pivot.TableRange2), str(pivot.Name)) for pivot in sheet.PivotTables()]
    )


def is_vertical_overlap(message: str, bands: tuple[PivotBand, ...]) -> bool:
    if "already a PivotTable" not in message:
        return False
    names = re.findall(r'\bPivotTable\s+"([^"]+)"', message)
    if len(names) != 2:
        return False
    positions = {name: i for i, band in enumerate(bands) for name in band.names}
    return all(name in positions for name in names) and positions[names[0]] < positions[names[1]]


def _row_capacity(pivot, frame: pd.DataFrame) -> int:
    fields = [str(field.SourceName) for field in pivot.RowFields]
    region = pivot.TableRange2
    body = pivot.DataBodyRange
    header_rows = int(body.Row) - int(region.Row) if body is not None else 4
    prefixes = [
        len(frame[fields[:depth]].drop_duplicates())
        if all(name in frame for name in fields[:depth])
        else len(frame)
        for depth in range(1, len(fields) + 1)
    ]
    # Reserve for unfiltered row members, their subtotals/blank separators, and grand total.
    return header_rows + 2 * sum(prefixes) + 2


def reserve_refresh_rows(
    sheet, bands: tuple[PivotBand, ...], frame: pd.DataFrame
) -> tuple[ReservedRows, ...]:
    pivots = sheet.PivotTables()
    used = sheet.UsedRange
    content_rows = [
        row
        for row, values in enumerate(used.Value2, int(used.Row))
        if any(value not in (None, "") for value in values)
    ]
    inserts = []
    for current, following in zip(bands, bands[1:]):
        # Leave the original headings and separators attached to the following band.
        start = next(
            (row for row in content_rows if current.bottom < row < following.top), following.top
        )
        required_bottom = max(
            int(pivots(name).TableRange2.Row) + _row_capacity(pivots(name), frame) - 1
            for name in current.names
        )
        padding = required_bottom - start + 1
        if padding > 0:
            inserts.append((start, padding, current.names))

    if not inserts:
        return ()
    used_bottom = _row_bounds(used)[1]
    if used_bottom + sum(count for _, count, _ in inserts) > int(sheet.Rows.Count):
        raise RuntimeError("Not enough worksheet rows to refresh the IDE PivotTables safely.")

    for row, count, _ in reversed(inserts):
        sheet.Rows(f"{row}:{row + count - 1}").Insert()

    reservations = []
    offset = 0
    for row, count, names in inserts:
        start = row + offset
        reservations.append(ReservedRows(start, start + count - 1, names))
        offset += count
    return tuple(reservations)


def compact_refresh_rows(
    sheet, reservations: tuple[ReservedRows, ...]
) -> tuple[tuple[int, int], ...]:
    deleted = []
    for reservation in reversed(reservations):
        pivots = sheet.PivotTables()
        bottom = max(_row_bounds(pivots(name).TableRange2)[1] for name in reservation.pivot_names)
        start = max(reservation.start, bottom + 1)
        end = reservation.end
        if start > end:
            continue
        if any(
            top <= end and last >= start
            for top, last in (_row_bounds(pivot.TableRange2) for pivot in pivots)
        ):
            continue
        used = sheet.UsedRange
        left, right = int(used.Column), int(used.Column + used.Columns.Count - 1)
        cells = sheet.Range(sheet.Cells(start, left), sheet.Cells(end, right))
        if not sheet.Application.WorksheetFunction.CountA(cells):
            sheet.Rows(f"{start}:{end}").Delete()
            deleted.append((start, end))
    return tuple(deleted)


def remap_reference_rows(
    rows: dict, reservations: tuple[ReservedRows, ...], deleted: tuple
) -> dict:
    if not reservations:
        return rows
    # Each insertion is recorded in expanded coordinates. Deletions are
    # recorded in execution order, from the bottom of the sheet upward.
    result = {}
    for original, state in rows.items():
        row = original
        for reservation in reservations:
            if row >= reservation.start:
                row += reservation.end - reservation.start + 1
        for first, last in deleted:
            if row > last:
                row -= last - first + 1
        result[row] = state
    return result
