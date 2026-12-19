"""Data conversion and validation for worksheet values.

Excel cells, configuration values and database values are converted to the
canonical Python types declared by a column definition. Messages are English
and include the Excel row and ColumnID whenever a row is available.
"""

from __future__ import annotations

import json
import math
from datetime import date, datetime, time, timedelta
from decimal import Decimal, InvalidOperation
from typing import Any

from vega.config import ColumnDefinition, normalize_data_type
from vega.errors import ValueConversionError

_TYPE_LABELS: dict[str, str] = {
    "string": "text",
    "integer": "an integer",
    "decimal": "a number",
    "float": "a number",
    "boolean": "a boolean",
    "date": "a date",
    "datetime": "a date and time",
    "time": "a time",
}

_TRUE_STRINGS = {"true", "1", "yes", "on", "t"}
_FALSE_STRINGS = {"false", "0", "no", "off", "f"}
_DATE_FORMATS = ("%Y/%m/%d", "%Y.%m.%d")
_DATETIME_FORMATS = (
    "%Y/%m/%d %H:%M:%S",
    "%Y/%m/%d %H:%M",
    "%Y.%m.%d %H:%M:%S",
    "%Y.%m.%d %H:%M",
    "%Y-%m-%d %H:%M",
    "%Y/%m/%d",
    "%Y.%m.%d",
)
_TIME_FORMATS = ("%H:%M:%S", "%H:%M")


class _BadValue(Exception):
    """Internal conversion failure whose text is already user-readable."""


def is_empty_cell(value: Any) -> bool:
    """Return True for an empty Excel cell or a formula that returned an empty string."""
    return value is None or (isinstance(value, str) and value == "")


def format_value(value: Any) -> str:
    """Format a value for an English error or condition message without losing Unicode."""
    if value is None:
        return "NULL"
    if isinstance(value, bool):
        return "true" if value else "false"
    if isinstance(value, str):
        return json.dumps(value, ensure_ascii=False)
    if isinstance(value, Decimal):
        return format(value, "f")
    if isinstance(value, float):
        if math.isnan(value) or math.isinf(value):
            return str(value)
        return repr(value)
    if isinstance(value, (datetime, date, time)):
        return json.dumps(value.isoformat(), ensure_ascii=False)
    if isinstance(value, timedelta):
        return json.dumps(str(value), ensure_ascii=False)
    if isinstance(value, (bytes, bytearray)):
        return json.dumps(bytes(value).decode("utf-8", errors="replace"), ensure_ascii=False)
    return json.dumps(str(value), ensure_ascii=False)


def type_label(data_type: str) -> str:
    """Return the English phrase used in conversion errors."""
    return _TYPE_LABELS.get(data_type, data_type)


def _plain_decimal(value: Decimal) -> str:
    """Render a finite Decimal in plain notation without redundant trailing zeros."""
    text = format(value, "f")
    if "." in text:
        text = text.rstrip("0").rstrip(".")
    if text in ("", "-0"):
        return "0"
    return text


def _bad_conversion(value: Any, data_type: str, detail: str | None = None) -> _BadValue:
    message = f"value {format_value(value)} cannot be converted to {type_label(data_type)}."
    if detail:
        message = f"{message} {detail}"
    return _BadValue(message)


def _to_string(value: Any) -> str:
    """Convert a non-empty Excel/configuration value to Unicode text."""
    if isinstance(value, str):
        return value
    if isinstance(value, (bytes, bytearray)):
        try:
            return bytes(value).decode("utf-8")
        except UnicodeDecodeError as exc:
            raise _BadValue(
                f"value {format_value(value)} is not valid UTF-8 text."
            ) from exc
    if isinstance(value, bool):
        return "true" if value else "false"
    if isinstance(value, int):
        return str(value)
    if isinstance(value, float):
        if not math.isfinite(value):
            raise _bad_conversion(value, "string")
        return _plain_decimal(Decimal(str(value)))
    if isinstance(value, Decimal):
        if not value.is_finite():
            raise _bad_conversion(value, "string")
        return _plain_decimal(value)
    if isinstance(value, datetime):
        return value.isoformat(sep=" ")
    if isinstance(value, (date, time)):
        return value.isoformat()
    raise _bad_conversion(value, "string")


def _to_integer(value: Any) -> int:
    """Convert a value to an int without truncating fractional numbers."""
    if isinstance(value, bool):
        raise _bad_conversion(value, "integer")
    if isinstance(value, int):
        return value
    if isinstance(value, float):
        if not math.isfinite(value) or not value.is_integer():
            raise _bad_conversion(value, "integer")
        return int(value)
    if isinstance(value, Decimal):
        if not value.is_finite() or value != value.to_integral_value():
            raise _bad_conversion(value, "integer")
        return int(value)
    if isinstance(value, str):
        text = value.strip()
        if not text:
            raise _bad_conversion(value, "integer")
        try:
            number = Decimal(text)
        except InvalidOperation as exc:
            raise _bad_conversion(value, "integer") from exc
        if not number.is_finite() or number != number.to_integral_value():
            raise _bad_conversion(value, "integer")
        return int(number)
    raise _bad_conversion(value, "integer")


def _to_decimal(
    value: Any, precision: int | None, scale: int | None
) -> Decimal:
    """Convert a value to Decimal and optionally enforce DECIMAL(precision, scale)."""
    if isinstance(value, bool):
        raise _bad_conversion(value, "decimal")
    if isinstance(value, Decimal):
        number = value
    elif isinstance(value, (int, float)):
        if isinstance(value, float) and not math.isfinite(value):
            raise _bad_conversion(value, "decimal")
        number = Decimal(str(value))
    elif isinstance(value, str):
        text = value.strip()
        if not text:
            raise _bad_conversion(value, "decimal")
        try:
            number = Decimal(text)
        except InvalidOperation as exc:
            raise _bad_conversion(value, "decimal") from exc
    else:
        raise _bad_conversion(value, "decimal")
    if not number.is_finite():
        raise _bad_conversion(value, "decimal")

    if precision is not None:
        scale_value = 0 if scale is None else scale
        normalized = Decimal(0) if number.is_zero() else number.normalize()
        exponent = normalized.as_tuple().exponent
        fractional_digits = max(0, -exponent) if isinstance(exponent, int) else 0
        if fractional_digits > scale_value:
            raise _bad_conversion(
                value,
                "decimal",
                f"The value has more than {scale_value} decimal place(s) for DECIMAL({precision}, {scale_value}).",
            )
        maximum = Decimal(10) ** (precision - scale_value) - Decimal(10) ** (-scale_value)
        if abs(number) > maximum:
            raise _bad_conversion(
                value,
                "decimal",
                f"The value does not fit in DECIMAL({precision}, {scale_value}).",
            )
    return number


def _to_float(value: Any) -> float:
    """Convert a value to a finite float."""
    if isinstance(value, bool):
        raise _bad_conversion(value, "float")
    if isinstance(value, str):
        text = value.strip()
        if not text:
            raise _bad_conversion(value, "float")
        try:
            number = float(text)
        except ValueError as exc:
            raise _bad_conversion(value, "float") from exc
    elif isinstance(value, (int, float, Decimal)):
        try:
            number = float(value)
        except (OverflowError, ValueError) as exc:
            raise _bad_conversion(value, "float") from exc
    else:
        raise _bad_conversion(value, "float")
    if not math.isfinite(number):
        raise _bad_conversion(value, "float")
    return number


def _to_boolean(value: Any) -> bool:
    """Convert common boolean spellings to bool."""
    if isinstance(value, bool):
        return value
    if isinstance(value, (int, float, Decimal)):
        if isinstance(value, float) and not math.isfinite(value):
            raise _bad_conversion(value, "boolean")
        if isinstance(value, Decimal) and not value.is_finite():
            raise _bad_conversion(value, "boolean")
        if value == 0:
            return False
        if value == 1:
            return True
        raise _bad_conversion(value, "boolean")
    if isinstance(value, str):
        text = value.strip().lower()
        if text in _TRUE_STRINGS:
            return True
        if text in _FALSE_STRINGS:
            return False
    raise _bad_conversion(value, "boolean")


def _parse_date_text(value: str) -> date:
    text = value.strip()
    if not text:
        raise ValueError("empty date")
    try:
        return date.fromisoformat(text)
    except ValueError:
        pass
    for date_format in _DATE_FORMATS:
        try:
            return datetime.strptime(text, date_format).date()
        except ValueError:
            continue
    raise ValueError("unrecognized date")


def _parse_datetime_text(value: str) -> datetime:
    text = value.strip()
    if not text:
        raise ValueError("empty date-time")
    iso_text = text[:-1] + "+00:00" if text.endswith(("Z", "z")) else text
    try:
        result = datetime.fromisoformat(iso_text)
    except ValueError:
        result = None
    if result is None:
        for datetime_format in _DATETIME_FORMATS:
            try:
                result = datetime.strptime(text, datetime_format)
                break
            except ValueError:
                continue
    if result is None:
        raise ValueError("unrecognized date-time")
    if result.tzinfo is not None:
        raise ValueError("timezone-aware date-time")
    return result


def _timedelta_to_time(value: timedelta) -> time:
    """Convert a MySQL TIME value returned as timedelta to a time of day."""
    total_seconds = value.total_seconds()
    if total_seconds < 0 or total_seconds >= 86400:
        raise ValueError("TIME is outside the range 00:00:00 through 23:59:59")
    whole_seconds = int(total_seconds)
    hours, remainder = divmod(whole_seconds, 3600)
    minutes, seconds = divmod(remainder, 60)
    microseconds = value.microseconds
    return time(hours, minutes, seconds, microseconds)


def _to_date(value: Any) -> date:
    """Convert a value to a date."""
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    if isinstance(value, str):
        try:
            return _parse_date_text(value)
        except ValueError as exc:
            raise _bad_conversion(value, "date") from exc
    raise _bad_conversion(value, "date")


def _to_datetime(value: Any) -> datetime:
    """Convert a value to a naive datetime."""
    if isinstance(value, datetime):
        if value.tzinfo is not None:
            raise _bad_conversion(
                value, "datetime", "Timezone-aware date-time values are not supported."
            )
        return value
    if isinstance(value, date):
        return datetime.combine(value, time.min)
    if isinstance(value, str):
        try:
            return _parse_datetime_text(value)
        except ValueError as exc:
            raise _bad_conversion(value, "datetime") from exc
    raise _bad_conversion(value, "datetime")


def _to_time(value: Any) -> time:
    """Convert a value to a naive time of day."""
    if isinstance(value, datetime):
        if value.tzinfo is not None:
            raise _bad_conversion(
                value, "time", "Timezone-aware time values are not supported."
            )
        return value.time()
    if isinstance(value, time):
        if value.tzinfo is not None:
            raise _bad_conversion(
                value, "time", "Timezone-aware time values are not supported."
            )
        return value
    if isinstance(value, timedelta):
        try:
            return _timedelta_to_time(value)
        except ValueError as exc:
            raise _bad_conversion(value, "time", str(exc)) from exc
    if isinstance(value, str):
        text = value.strip()
        try:
            result = time.fromisoformat(text)
        except ValueError:
            result = None
        if result is None:
            for time_format in _TIME_FORMATS:
                try:
                    result = datetime.strptime(text, time_format).time()
                    break
                except ValueError:
                    continue
        if result is None:
            raise _bad_conversion(value, "time")
        if result.tzinfo is not None:
            raise _bad_conversion(
                value, "time", "Timezone-aware time values are not supported."
            )
        return result
    raise _bad_conversion(value, "time")


def _location(excel_row: int | None, column_id: str) -> str:
    if excel_row is not None:
        return f'Row {excel_row}, column "{column_id}"'
    if column_id:
        return f'Column "{column_id}"'
    return "Value"


def convert_value(
    value: Any,
    *,
    data_type: str,
    excel_row: int | None = None,
    column_id: str = "",
    nullable: bool = True,
    max_length: int | None = None,
    precision: int | None = None,
    scale: int | None = None,
) -> Any:
    """Convert one value to the configured data type.

    Empty cells (None or an empty string from a formula) become None. A value
    is rejected when the column is not nullable.
    """
    canonical_type = normalize_data_type(data_type)
    location = _location(excel_row, column_id)

    if is_empty_cell(value):
        if not nullable:
            raise ValueConversionError(
                f"{location}: a value is required because the column is not nullable.",
                excel_row=excel_row,
                column_id=column_id or None,
                value=value,
                expected_type=canonical_type,
            )
        return None

    try:
        if canonical_type == "string":
            result: Any = _to_string(value)
            if max_length is not None and len(result) > max_length:
                raise _BadValue(
                    f"value {format_value(value)} is too long; the maximum length is "
                    f"{max_length} characters."
                )
        elif canonical_type == "integer":
            result = _to_integer(value)
        elif canonical_type == "decimal":
            result = _to_decimal(value, precision, scale)
        elif canonical_type == "float":
            result = _to_float(value)
        elif canonical_type == "boolean":
            result = _to_boolean(value)
        elif canonical_type == "date":
            result = _to_date(value)
        elif canonical_type == "datetime":
            result = _to_datetime(value)
        elif canonical_type == "time":
            result = _to_time(value)
        else:  # pragma: no cover - configuration validation prevents this branch
            raise _BadValue(f"Unsupported data type \"{canonical_type}\".")
    except _BadValue as exc:
        raise ValueConversionError(
            f"{location}: {exc}",
            excel_row=excel_row,
            column_id=column_id or None,
            value=value,
            expected_type=canonical_type,
        ) from exc

    return result


def convert_column_value(
    value: Any, column: ColumnDefinition, excel_row: int | None
) -> Any:
    """Convert a value using every rule declared by a column definition."""
    return convert_value(
        value,
        data_type=column.data_type,
        excel_row=excel_row,
        column_id=column.column_id,
        nullable=column.nullable,
        max_length=column.max_length,
        precision=column.precision,
        scale=column.scale,
    )


def value_for_excel(value: Any, column: ColumnDefinition) -> Any:
    """Normalize a database value so xlwings can write it to a worksheet cell.

    Decimal values are written as Excel numbers, dates/times stay native Excel
    values and UTF-8 text remains Unicode. An all-NULL row is still permitted;
    the caller reports it as a returned row even though Vega skips blank rows
    when reading data back.
    """
    if value is None:
        return None
    if isinstance(value, (bytes, bytearray)):
        return bytes(value).decode("utf-8", errors="replace")
    if column.data_type == "integer":
        if isinstance(value, Decimal) and value.is_finite() and value == value.to_integral_value():
            return int(value)
        return value
    if column.data_type == "decimal":
        if isinstance(value, Decimal):
            try:
                return float(value)
            except (OverflowError, ValueError) as exc:
                raise ValueConversionError(
                    f'Fetched column "{column.column_id}": value {format_value(value)} '
                    "cannot be represented as an Excel number.",
                    column_id=column.column_id,
                    value=value,
                    expected_type=column.data_type,
                ) from exc
        return value
    if column.data_type == "float":
        if isinstance(value, Decimal):
            return float(value)
        return value
    if column.data_type == "boolean":
        if isinstance(value, (bool, int, Decimal)) and value in (0, 1, False, True):
            return bool(value)
        return value
    if column.data_type == "time" and isinstance(value, timedelta):
        try:
            return _timedelta_to_time(value)
        except ValueError as exc:
            raise ValueConversionError(
                f'Fetched column "{column.column_id}": value {format_value(value)} '
                f"cannot be represented as an Excel time. {exc}",
                column_id=column.column_id,
                value=value,
                expected_type=column.data_type,
            ) from exc
    return value
