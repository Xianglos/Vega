"""The small interface shared by the MySQL and Oracle backend implementations."""

from __future__ import annotations

from dataclasses import dataclass
from typing import TYPE_CHECKING, Any, Iterable, Mapping, Sequence

if TYPE_CHECKING:
    from vega.block_layout import RawDataRow, TableBlock
    from vega.config import (
        ColumnDefinition,
        DeleteCondition,
        FilterCondition,
        OrderBy,
        TableDefinition,
    )
    from vega.filters import SqlFilter
    from vega.mapping import PreparedRow, ResolvedBlock


@dataclass(frozen=True)
class TableMetadata:
    """Database comments for one physical table."""

    table_comment: str | None
    column_comments: Mapping[str, str | None]


class DatabaseBackend:
    """Backend contract used by the shared command and Excel/UI layers.

    Backends own all dialect-specific reflection, conversion and SQL. The
    operation modules only orchestrate: they resolve the final table, ask the
    registry for its backend, and call these methods.
    """

    fetch_as_text: bool = False

    def load_table_schema(self, table: "TableDefinition") -> "TableDefinition":
        raise NotImplementedError

    def fetch_rows(
        self,
        table: "TableDefinition",
        columns: Sequence["ColumnDefinition"],
        filters: Sequence["SqlFilter"],
        order_by: Sequence["OrderBy"],
    ) -> list[list[Any]]:
        raise NotImplementedError

    def fetch_table_metadata(self, table: "TableDefinition") -> TableMetadata:
        raise NotImplementedError

    def prepare_filters(
        self, table: "TableDefinition", conditions: Iterable["FilterCondition"]
    ) -> tuple["SqlFilter", ...]:
        raise NotImplementedError

    def resolve_block_columns(
        self, block: "TableBlock", table: "TableDefinition"
    ) -> "ResolvedBlock":
        raise NotImplementedError

    def prepare_row(
        self, resolved: "ResolvedBlock", raw_row: "RawDataRow"
    ) -> "PreparedRow":
        raise NotImplementedError

    def convert_column_value(
        self,
        value: Any,
        column: "ColumnDefinition",
        excel_row: int | None,
    ) -> Any:
        raise NotImplementedError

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
        column: "ColumnDefinition | None" = None,
    ) -> Any:
        raise NotImplementedError

    def ensure_transactional_engine(self, table: "TableDefinition") -> None:
        raise NotImplementedError

    def count_rows(self, table: "TableDefinition") -> int:
        raise NotImplementedError

    def count_matching(
        self, table: "TableDefinition", filters: Sequence["SqlFilter"]
    ) -> int:
        raise NotImplementedError

    def insert_row(
        self,
        table: "TableDefinition",
        columns: Sequence["ColumnDefinition"],
        values: Mapping[str, Any],
    ) -> None:
        raise NotImplementedError

    def delete_all(self, table: "TableDefinition") -> int:
        raise NotImplementedError

    def delete_matching(
        self, table: "TableDefinition", filters: Sequence["SqlFilter"]
    ) -> int:
        raise NotImplementedError

    def dispose(self) -> None:
        raise NotImplementedError
