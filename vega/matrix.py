"""Helpers for normalizing xlwings range values into a 2-D list."""

from __future__ import annotations

from typing import Any


def _is_sequence(value: Any) -> bool:
    return isinstance(value, (list, tuple))


def normalize_matrix(raw: Any, row_count: int, column_count: int) -> list[list[Any]]:
    """Return exactly ``row_count`` rows with ``column_count`` cells each.

    xlwings returns a scalar for a single cell, a flat list for a single row or
    column (depending on xlwings/COM version) and nested lists for larger
    ranges. This function accepts all of those shapes and pads missing cells
    with None. It never pads beyond the requested dimensions.
    """
    if row_count < 0 or column_count < 0:
        raise ValueError("Matrix dimensions must not be negative.")
    if row_count == 0 or column_count == 0:
        return []

    if row_count == 1 and column_count == 1:
        if (
            _is_sequence(raw)
            and len(raw) == 1
            and _is_sequence(raw[0])
            and len(raw[0]) == 1
        ):
            return [[raw[0][0]]]
        return [[raw]]

    if row_count == 1:
        if _is_sequence(raw):
            if len(raw) == 1 and _is_sequence(raw[0]):
                values = list(raw[0])
            else:
                values = list(raw)
        else:
            values = [raw]
        values = values[:column_count]
        values.extend([None] * (column_count - len(values)))
        return [values]

    if not _is_sequence(raw):
        first = [raw] + [None] * (column_count - 1)
        return [first] + [[None] * column_count for _ in range(row_count - 1)]

    values = list(raw)
    if column_count == 1:
        # A single-column range can arrive as [v1, v2, ...] or [[v1], [v2], ...].
        if (
            len(values) == 1
            and _is_sequence(values[0])
            and len(values[0]) == row_count
            and all(not _is_sequence(item) for item in values[0])
        ):
            values = list(values[0])
        result: list[list[Any]] = []
        for index in range(row_count):
            item = values[index] if index < len(values) else None
            if _is_sequence(item):
                item = item[0] if len(item) > 0 else None
            result.append([item])
        return result

    if len(values) == row_count * column_count and all(
        not _is_sequence(item) for item in values
    ):
        return [
            values[index * column_count : (index + 1) * column_count]
            for index in range(row_count)
        ]

    result = []
    for index in range(row_count):
        item = values[index] if index < len(values) else None
        if _is_sequence(item):
            row = list(item[:column_count])
        else:
            row = [item]
        if len(row) < column_count:
            row.extend([None] * (column_count - len(row)))
        result.append(row[:column_count])
    return result
