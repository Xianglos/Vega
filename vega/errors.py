"""Exceptions raised by Vega.

All exception messages are written for end users and are in English.
"""

from __future__ import annotations

from typing import Any


class VegaError(Exception):
    """Base class for an expected, user-readable Vega error."""


class ConfigError(VegaError):
    """The external configuration file is missing or invalid."""


class SelectionError(VegaError):
    """The active Excel selection is not a valid B-column Table ID cell."""


class TableIdError(VegaError):
    """The selected cell does not contain a usable table ID."""


class BlockFormatError(VegaError):
    """A worksheet table block does not follow the fixed Vega layout."""


class ColumnMappingError(VegaError):
    """Block ColumnIDs cannot be reconciled with a table definition."""


class ValueConversionError(VegaError):
    """A worksheet or configuration value cannot be converted to its target type."""

    def __init__(
        self,
        message: str,
        *,
        excel_row: int | None = None,
        column_id: str | None = None,
        value: Any = None,
        expected_type: str | None = None,
    ) -> None:
        super().__init__(message)
        self.excel_row = excel_row
        self.column_id = column_id
        self.value = value
        self.expected_type = expected_type


class DatabaseError(VegaError):
    """A database connection, query or transaction failed."""


class UnsafeStorageEngineError(DatabaseError):
    """A MySQL table uses a storage engine that cannot provide transactions."""


class ExcelInteractionError(VegaError):
    """Vega could not connect to or manipulate the running Excel instance."""
