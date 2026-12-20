"""Adapter exposing the existing MySQL-only implementation as a backend."""

from __future__ import annotations

from typing import Any, Iterable, Mapping, Sequence

from vega.backends.base import DatabaseBackend, TableMetadata
from vega.block_layout import RawDataRow, TableBlock
from vega.config import (
    ColumnDefinition,
    FilterCondition,
    OrderBy,
    TableDefinition,
    VegaConfig,
)
from vega.database import DatabaseService
from vega.filters import SqlFilter, prepare_filters
from vega.mapping import PreparedRow, ResolvedBlock, resolve_block_columns
from vega.values import convert_column_value, convert_value


class MySQLBackend(DatabaseBackend):
    """The existing MySQL service, kept behind the shared backend contract."""

    fetch_as_text = False

    def __init__(self, config: VegaConfig) -> None:
        self._service = DatabaseService(config)

    def load_table_schema(self, table: TableDefinition) -> TableDefinition:
        return self._service.load_table_schema(table)

    def fetch_rows(
        self,
        table: TableDefinition,
        columns: Sequence[ColumnDefinition],
        filters: Sequence[SqlFilter],
        order_by: Sequence[OrderBy],
    ) -> list[list[Any]]:
        return self._service.fetch_rows(table, columns, filters, order_by)

    def fetch_table_metadata(self, table: TableDefinition) -> TableMetadata:
        return self._service.fetch_table_metadata(table)

    def prepare_filters(
        self, table: TableDefinition, conditions: Iterable[FilterCondition]
    ) -> tuple[SqlFilter, ...]:
        return prepare_filters(table, conditions)

    def resolve_block_columns(
        self, block: TableBlock, table: TableDefinition
    ) -> ResolvedBlock:
        return resolve_block_columns(block, table)

    def prepare_row(self, resolved: ResolvedBlock, raw_row: RawDataRow) -> PreparedRow:
        return resolved.prepare_row(raw_row)

    def convert_column_value(
        self, value: Any, column: ColumnDefinition, excel_row: int | None
    ) -> Any:
        return convert_column_value(value, column, excel_row)

    def convert_value(
        self,
        value: Any,
        *,
        data_type: str,
        excel_row: int | None = None,
        column_id: str = "",
        nullable: bool = True,
        max_length: int | None = None,
        precision: int | None = None,
        scale: int | None = None,
        column: ColumnDefinition | None = None,
    ) -> Any:
        # The MySQL path deliberately keeps its original conversion function
        # and its original number/date display behavior.
        return convert_value(
            value,
            data_type=data_type,
            excel_row=excel_row,
            column_id=column_id,
            nullable=nullable,
            max_length=max_length,
            precision=precision,
            scale=scale,
        )

    def ensure_transactional_engine(self, table: TableDefinition) -> None:
        self._service.ensure_transactional_engine(table)

    def count_rows(self, table: TableDefinition) -> int:
        return self._service.count_rows(table)

    def count_matching(
        self, table: TableDefinition, filters: Sequence[SqlFilter]
    ) -> int:
        return self._service.count_matching(table, filters)

    def insert_row(
        self,
        table: TableDefinition,
        columns: Sequence[ColumnDefinition],
        values: Mapping[str, Any],
    ) -> None:
        self._service.insert_row(table, columns, values)

    def delete_all(self, table: TableDefinition) -> int:
        return self._service.delete_all(table)

    def delete_matching(
        self, table: TableDefinition, filters: Sequence[SqlFilter]
    ) -> int:
        return self._service.delete_matching(table, filters)

    def dispose(self) -> None:
        self._service.dispose()
