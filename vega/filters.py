"""Convert configured filter conditions into typed, parameter-ready values."""

from __future__ import annotations

from dataclasses import dataclass
from typing import Any, Iterable

from vega.config import FilterCondition, TableDefinition
from vega.errors import ConfigError, ValueConversionError
from vega.values import convert_value, format_value


@dataclass(frozen=True)
class SqlFilter:
    """A typed WHERE condition. Values are always bound as SQL parameters."""

    field: str
    operator: str
    value: Any = None


_COMPARISON_OPERATORS = {"=", "!=", "<", "<=", ">", ">="}
_NULL_OPERATORS = {"is_null", "is_not_null"}
_LIST_OPERATORS = {"in", "not_in"}
_LIKE_OPERATORS = {"like", "not_like"}


def _convert_filter_value(
    table: TableDefinition, condition: FilterCondition, column: Any, value: Any
) -> Any:
    data_type = condition.data_type or column.data_type
    uses_column_rules = data_type == column.data_type
    try:
        return convert_value(
            value,
            data_type=data_type,
            column_id=column.column_id,
            nullable=True,
            max_length=column.max_length if uses_column_rules else None,
            precision=column.precision if uses_column_rules else None,
            scale=column.scale if uses_column_rules else None,
        )
    except ValueConversionError as exc:
        raise ConfigError(
            f'Invalid filter value for database field "{condition.field}" '
            f'of table ID "{table.id}": {exc}'
        ) from exc


def prepare_filter(table: TableDefinition, condition: FilterCondition) -> SqlFilter:
    """Convert one raw FilterCondition according to its mapped column type."""
    column = table.column_for_field(condition.field)
    if column is None:
        raise ConfigError(
            f'Filter field "{condition.field}" is not mapped by any column of table ID "{table.id}".'
        )
    operator = condition.operator

    if operator in _NULL_OPERATORS:
        return SqlFilter(field=condition.field, operator=operator, value=None)

    if operator in _LIST_OPERATORS:
        raw_values = condition.value
        if not isinstance(raw_values, (list, tuple)) or not raw_values:
            raise ConfigError(
                f'Operator "{operator}" for field "{condition.field}" of table ID '
                f'"{table.id}" requires a non-empty list of values.'
            )
        values: list[Any] = []
        for raw_value in raw_values:
            converted = _convert_filter_value(table, condition, column, raw_value)
            if converted is None:
                raise ConfigError(
                    f'Operator "{operator}" for field "{condition.field}" of table ID '
                    f'"{table.id}" does not accept NULL values.'
                )
            values.append(converted)
        return SqlFilter(field=condition.field, operator=operator, value=tuple(values))

    if operator in _LIKE_OPERATORS:
        if column.data_type != "string":
            raise ConfigError(
                f'Operator "{operator}" is only valid for text columns; field '
                f'"{condition.field}" of table ID "{table.id}" has type "{column.data_type}".'
            )

    if operator in _COMPARISON_OPERATORS or operator in _LIKE_OPERATORS:
        converted = _convert_filter_value(table, condition, column, condition.value)
        if converted is None:
            raise ConfigError(
                f'Invalid filter value for database field "{condition.field}" of table ID '
                f'"{table.id}": NULL is not allowed with operator "{operator}"; use is_null.'
            )
        return SqlFilter(field=condition.field, operator=operator, value=converted)

    raise ConfigError(
        f'Unsupported filter operator "{operator}" for table ID "{table.id}".'
    )


def prepare_filters(
    table: TableDefinition, conditions: Iterable[FilterCondition]
) -> tuple[SqlFilter, ...]:
    """Convert a sequence of configured filters."""
    return tuple(prepare_filter(table, condition) for condition in conditions)


def _format_in_values(values: Iterable[Any]) -> str:
    value_list = list(values)
    if len(value_list) <= 12:
        return ", ".join(format_value(value) for value in value_list)
    preview = ", ".join(format_value(value) for value in value_list[:8])
    return f"{preview}, ... ({len(value_list)} values in total)"


def describe_filter(sql_filter: SqlFilter) -> str:
    """Return a human-readable, English condition description for confirmation dialogs."""
    field_name = f'"{sql_filter.field}"'
    operator = sql_filter.operator
    if operator == "is_null":
        return f"{field_name} IS NULL"
    if operator == "is_not_null":
        return f"{field_name} IS NOT NULL"
    if operator in _LIST_OPERATORS:
        keyword = "IN" if operator == "in" else "NOT IN"
        values = sql_filter.value if isinstance(sql_filter.value, (list, tuple)) else ()
        return f"{field_name} {keyword} ({_format_in_values(values)})"
    display_operator = {
        "=": "=",
        "!=": "<>",
        "<": "<",
        "<=": "<=",
        ">": ">",
        ">=": ">=",
        "like": "LIKE",
        "not_like": "NOT LIKE",
    }.get(operator, operator)
    return f"{field_name} {display_operator} {format_value(sql_filter.value)}"


def describe_filters(filters: Iterable[SqlFilter]) -> str:
    """Describe all filters as an AND expression."""
    parts = [describe_filter(item) for item in filters]
    return " AND ".join(parts) if parts else "(no conditions)"


def unique_values(values: Iterable[Any]) -> tuple[Any, ...]:
    """Deduplicate typed condition values while preserving their first-seen order."""
    result: list[Any] = []
    seen: set[tuple[type, Any]] = set()
    for value in values:
        try:
            key = (type(value), value)
            if key in seen:
                continue
            seen.add(key)
            result.append(value)
        except TypeError:
            # All converted domain values are hashable; keep a safe fallback
            # for unusual driver-returned objects.
            if value not in result:
                result.append(value)
    return tuple(result)
