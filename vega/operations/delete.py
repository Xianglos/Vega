"""Delete: remove database records matched by configured, parameterized conditions."""

from __future__ import annotations

from typing import TYPE_CHECKING, Any

from vega.config import DeleteCondition
from vega.errors import ConfigError, ValueConversionError, VegaError
from vega.filters import (
    SqlFilter,
    unique_values,
)
from vega.operations import OperationResult
from vega.operations.common import load_anchored_table

if TYPE_CHECKING:
    from vega.backends.base import DatabaseBackend
    from vega.context import OperationContext
    from vega.operations.common import AnchoredTable


def _sheet_condition_filter(
    anchored: "AnchoredTable",
    condition: DeleteCondition,
    backend: "DatabaseBackend",
) -> SqlFilter:
    """Build the IN filter from every non-empty data row's condition cell."""
    column_id = condition.column_id or ""
    bound = anchored.resolved.find_column(column_id)
    if bound is None:
        raise VegaError(
            f'Delete condition ColumnID "{column_id}" is not present in block '
            f"{anchored.block.anchor_address} for table ID \"{anchored.table.id}\" on "
            f"worksheet \"{anchored.sheet_name}\"."
        )
    if not anchored.block.data_rows:
        raise VegaError(
            f'Delete was not executed for table ID "{anchored.table.id}" on worksheet '
            f'"{anchored.sheet_name}": the block at {anchored.block.anchor_address} has no '
            "data rows, so the sheet-based delete condition is empty."
        )

    converted_values: list[Any] = []
    for raw_row in anchored.block.data_rows:
        raw_value = raw_row.values[bound.index]
        converted = backend.convert_column_value(
            raw_value, bound.column, raw_row.excel_row
        )
        if converted is None:
            raise ValueConversionError(
                f'Row {raw_row.excel_row}, column "{bound.column.column_id}": '
                "a value is required for the delete condition.",
                excel_row=raw_row.excel_row,
                column_id=bound.column.column_id,
                value=raw_value,
                expected_type=bound.column.data_type,
            )
        converted_values.append(converted)

    values = unique_values(converted_values)
    if not values:
        raise VegaError(
            f'Delete was refused for table ID "{anchored.table.id}": the sheet-based '
            "delete condition produced no values."
        )
    return SqlFilter(field=bound.column.field, operator="in", value=values)


def _fixed_condition_filter(
    anchored: "AnchoredTable",
    condition: DeleteCondition,
    backend: "DatabaseBackend",
) -> SqlFilter:
    """Build one fixed equality/IS NULL filter with a typed parameter value."""
    table = anchored.table
    field_name = condition.field or ""
    column = table.column_for_field(field_name)
    if column is None:
        raise ConfigError(
            f'Fixed delete condition field "{field_name}" is not mapped by any column '
            f'of table ID "{table.id}".'
        )
    data_type = condition.data_type or column.data_type
    uses_column_rules = data_type == column.data_type
    try:
        converted = backend.convert_value(
            condition.value,
            data_type=data_type,
            column_id=column.column_id,
            nullable=True,
            max_length=column.max_length if uses_column_rules else None,
            precision=column.precision if uses_column_rules else None,
            scale=column.scale if uses_column_rules else None,
            column=column if uses_column_rules else None,
        )
    except ValueConversionError as exc:
        raise ConfigError(
            f'Invalid fixed delete condition for table ID "{table.id}": {exc}'
        ) from exc
    if converted is None:
        return SqlFilter(field=column.field, operator="is_null", value=None)
    return SqlFilter(field=column.field, operator="=", value=converted)


def run_delete(context: "OperationContext") -> OperationResult | None:
    """Execute conditional Delete for the selected B-column table block."""
    anchored = load_anchored_table(context)
    table = anchored.table
    backend = context.backend_for(table)
    sheet_name = anchored.sheet_name

    if not table.delete_conditions:
        raise VegaError(
            f'Delete is not configured for table ID "{table.id}". Configure at least one '
            "delete_condition; an unconditional DELETE of the whole table is not allowed."
        )

    filters: list[SqlFilter] = []
    for condition in table.delete_conditions:
        if condition.source == "sheet":
            try:
                filters.append(_sheet_condition_filter(anchored, condition, backend))
            except ValueConversionError as exc:
                raise VegaError(
                    f'Delete condition evaluation failed for table ID "{table.id}" on '
                    f'worksheet "{sheet_name}": {exc}'
                ) from exc
        elif condition.source == "fixed":
            filters.append(_fixed_condition_filter(anchored, condition, backend))
        else:
            raise ConfigError(
                f'Unsupported delete condition source "{condition.source}" for table ID "{table.id}".'
            )
    if not filters:
        raise VegaError(
            f'Delete was refused for table ID "{table.id}": no delete condition could be resolved.'
        )

    # Reject non-transactional MySQL engines before deleting anything.
    backend.ensure_transactional_engine(table)
    expected_rows = backend.count_matching(table, filters)

    if expected_rows == 0:
        return OperationResult(
            "info",
            f'Delete for table ID "{table.id}" on worksheet "{sheet_name}": '
            "No matching records found. No database changes were made.",
        )

    # Delete runs directly without a confirmation dialog.
    deleted = backend.delete_matching(table, filters)
    if deleted == 0:
        return OperationResult(
            "info",
            f'Delete for table ID "{table.id}" on worksheet "{sheet_name}": '
            "No matching records found. No database changes were made.",
        )
    return OperationResult(
        "info",
        f'Delete completed for table ID "{table.id}" on worksheet "{sheet_name}": '
        f"deleted {deleted} row(s) from {table.qualified_name}. The worksheet was not modified.",
    )
