"""Resolve block ColumnIDs against table definitions and convert data rows."""

from __future__ import annotations

from dataclasses import dataclass, field
from typing import Any, Mapping

from vega.block_layout import RawDataRow, TableBlock, column_letter
from vega.config import ColumnDefinition, TableDefinition
from vega.errors import ColumnMappingError
from vega.values import convert_column_value


@dataclass(frozen=True)
class BoundColumn:
    """One field column of a block and the table-definition column it maps to."""

    index: int
    column: ColumnDefinition


@dataclass(frozen=True)
class PreparedRow:
    """A data row converted to database-field values, with its Excel row number."""

    excel_row: int
    values: dict[str, Any]


@dataclass(frozen=True)
class ResolvedBlock:
    """A parsed block whose ColumnIDs have been checked against its definition."""

    block: TableBlock
    table: TableDefinition
    bound_columns: tuple[BoundColumn, ...]
    _by_column_id: Mapping[str, BoundColumn] = field(
        init=False, repr=False, compare=False
    )

    def __post_init__(self) -> None:
        object.__setattr__(
            self,
            "_by_column_id",
            {bound.column.column_id: bound for bound in self.bound_columns},
        )

    @property
    def columns(self) -> tuple[ColumnDefinition, ...]:
        """Return mapped columns in worksheet left-to-right order."""
        return tuple(bound.column for bound in self.bound_columns)

    def find_column(self, column_id: str) -> BoundColumn | None:
        """Return the bound column for a ColumnID, if the block contains it."""
        exact = self._by_column_id.get(column_id)
        if exact is not None or not self.table.identifier_case_insensitive:
            return exact
        # Oracle reflected names are commonly uppercase while a hand-written
        # template or Delete rule may use lowercase. Look through the table's
        # validated, unambiguous case-insensitive mapping.
        column = self.table.column_for_id(column_id)
        if column is None:
            return None
        return self._by_column_id.get(column.column_id)

    def prepare_row(self, raw_row: RawDataRow) -> PreparedRow:
        """Convert one raw row against all mapped columns."""
        values: dict[str, Any] = {}
        for bound in self.bound_columns:
            raw_value = raw_row.values[bound.index]
            values[bound.column.field] = convert_column_value(
                raw_value, bound.column, raw_row.excel_row
            )
        return PreparedRow(excel_row=raw_row.excel_row, values=values)

    def prepare_rows(self) -> tuple[PreparedRow, ...]:
        """Convert every non-empty data row in worksheet order."""
        return tuple(self.prepare_row(raw_row) for raw_row in self.block.data_rows)


def resolve_block_columns(block: TableBlock, table: TableDefinition) -> ResolvedBlock:
    """Validate ColumnID mapping for a block and bind columns by ID, not position."""
    bound_columns: list[BoundColumn] = []
    present_ids: set[str] = set()
    for index, column_id in enumerate(block.column_ids):
        column = table.column_for_id(column_id)
        if column is None:
            cell_address = f"{column_letter(index + 2)}{block.field_id_row}"
            raise ColumnMappingError(
                f'Unknown ColumnID "{column_id}" at {cell_address}. '
                f'This ColumnID does not exist in the database table for table ID "{table.id}".'
            )
        bound_columns.append(BoundColumn(index=index, column=column))
        present_ids.add(column_id)

    for column in table.columns:
        if column.required and column.column_id not in present_ids:
            raise ColumnMappingError(
                f'Required ColumnID "{column.column_id}" is missing from the ColumnID row '
                f"of the block at B{block.anchor_row}."
            )

    return ResolvedBlock(
        block=block,
        table=table,
        bound_columns=tuple(bound_columns),
    )
