"""Shared entry validation for the B-column table-block operations."""

from __future__ import annotations

from dataclasses import dataclass
from typing import TYPE_CHECKING, Any

from vega.block_layout import (
    SheetSnapshot,
    TableBlock,
    build_fetch_block,
    cell_text,
    parse_block,
)
from vega.config import TableDefinition
from vega.errors import BlockFormatError, ColumnMappingError, TableIdError, VegaError
from vega.excel_gateway import CellSelection
from vega.mapping import ResolvedBlock

if TYPE_CHECKING:
    from vega.context import OperationContext


@dataclass(frozen=True)
class AnchoredTable:
    """A selected block that has passed entry and ColumnID validation."""

    sheet: Any
    sheet_name: str
    selection: CellSelection
    table: TableDefinition
    snapshot: SheetSnapshot
    block: TableBlock
    resolved: ResolvedBlock


@dataclass(frozen=True)
class FetchTarget:
    """The selected B-column Table ID and current worksheet snapshot for Fetch."""

    sheet: Any
    sheet_name: str
    selection: CellSelection
    table: TableDefinition
    snapshot: SheetSnapshot
    block: TableBlock


def _load_selected_table(
    context: "OperationContext",
) -> tuple[Any, str, CellSelection, TableDefinition, SheetSnapshot]:
    sheet = context.excel.active_sheet()
    selection = context.excel.validate_selection(sheet)
    sheet_name = context.excel.sheet_name(sheet)

    table_id = cell_text(selection.value)
    if not table_id:
        raise TableIdError(
            f'The Table ID cell {selection.address} on worksheet "{sheet_name}" is empty.'
        )
    table = context.config.get_table(
        table_id, connection_name=context.data_source
    )
    if table is None:
        raise TableIdError(
            f'Unknown table ID "{table_id}" in cell {selection.address} on worksheet '
            f'"{sheet_name}". No table definition is configured for this Table ID.'
        )

    try:
        snapshot = context.excel.read_snapshot(sheet)
    except VegaError as exc:
        raise type(exc)(
            f'Table ID "{table.id}" at {selection.address} on worksheet "{sheet_name}": {exc}'
        ) from exc
    return sheet, sheet_name, selection, table, snapshot


def _load_live_table_schema(
    context: "OperationContext",
    table: TableDefinition,
    selection: CellSelection,
    sheet_name: str,
) -> TableDefinition:
    """Read the physical table structure from the database for this operation."""
    try:
        return context.backend_for(table).load_table_schema(table)
    except VegaError as exc:
        raise type(exc)(
            f'Table ID "{table.id}" at {selection.address} on worksheet "{sheet_name}": {exc}'
        ) from exc


def load_anchored_table(context: "OperationContext") -> AnchoredTable:
    """Validate selection, table ID, block layout and live ColumnIDs for Insert/Delete."""
    sheet, sheet_name, selection, table, snapshot = _load_selected_table(context)

    try:
        block = parse_block(snapshot, selection.row)
    except BlockFormatError as exc:
        raise BlockFormatError(
            f'Worksheet "{sheet_name}", table ID "{table.id}", block at {selection.address}: {exc}'
        ) from exc

    # Column definitions are never read from the configuration file: every
    # operation reflects the current database structure through SQLAlchemy.
    table = _load_live_table_schema(context, table, selection, sheet_name)

    try:
        resolved = context.backend_for(table).resolve_block_columns(block, table)
    except ColumnMappingError as exc:
        raise ColumnMappingError(
            f'Worksheet "{sheet_name}", table ID "{table.id}", block at {selection.address}: {exc}'
        ) from exc

    return AnchoredTable(
        sheet=sheet,
        sheet_name=sheet_name,
        selection=selection,
        table=table,
        snapshot=snapshot,
        block=block,
        resolved=resolved,
    )


def load_fetch_target(context: "OperationContext") -> FetchTarget:
    """Load the Fetch anchor without requiring manually maintained header rows.

    Fetch gets its columns from the live database and writes the complete
    metadata block itself, so only the selected Table ID is needed as input.
    """
    sheet, sheet_name, selection, table, snapshot = _load_selected_table(context)
    table = _load_live_table_schema(context, table, selection, sheet_name)
    try:
        block = build_fetch_block(snapshot, selection.row, table.id)
    except BlockFormatError as exc:
        raise BlockFormatError(
            f'Worksheet "{sheet_name}", table ID "{table.id}", block at {selection.address}: {exc}'
        ) from exc
    return FetchTarget(
        sheet=sheet,
        sheet_name=sheet_name,
        selection=selection,
        table=table,
        snapshot=snapshot,
        block=block,
    )
