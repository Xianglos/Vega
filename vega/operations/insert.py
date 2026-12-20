"""Insert: append worksheet data row by row, one transaction per row."""

from __future__ import annotations

from typing import TYPE_CHECKING

from vega.errors import DatabaseError, ValueConversionError
from vega.operations import OperationResult
from vega.operations.common import load_anchored_table

if TYPE_CHECKING:
    from vega.context import OperationContext


def _insert_failure_message(
    table_id: str,
    sheet_name: str,
    excel_row: int,
    reason: str,
    inserted: int,
) -> str:
    return (
        f'Insert failed for table ID "{table_id}" on worksheet "{sheet_name}" at Excel row '
        f"{excel_row}: {reason} Successfully inserted rows before the failure: {inserted}."
    )


def run_insert(context: "OperationContext") -> OperationResult:
    """Execute Insert for the selected B-column table block."""
    anchored = load_anchored_table(context)
    table = anchored.table
    resolved = anchored.resolved
    block = anchored.block
    sheet_name = anchored.sheet_name

    if not block.data_rows:
        return OperationResult(
            "warning",
            f'Insert was not executed for table ID "{table.id}" on worksheet "{sheet_name}": '
            f"the block at {block.anchor_address} has no data rows.",
        )

    # Read-only verification happens before the first row transaction.
    backend = context.backend_for(table)
    backend.ensure_transactional_engine(table)
    columns = resolved.columns
    inserted = 0

    for raw_row in block.data_rows:
        try:
            prepared = backend.prepare_row(resolved, raw_row)
        except ValueConversionError as exc:
            return OperationResult(
                "error",
                _insert_failure_message(
                    table.id,
                    sheet_name,
                    raw_row.excel_row,
                    str(exc),
                    inserted,
                ),
            )

        try:
            # Each call opens, commits or rolls back its own transaction.
            backend.insert_row(table, columns, prepared.values)
        except DatabaseError as exc:
            return OperationResult(
                "error",
                _insert_failure_message(
                    table.id,
                    sheet_name,
                    raw_row.excel_row,
                    str(exc),
                    inserted,
                ),
            )
        inserted += 1

    return OperationResult(
        "info",
        f'Insert completed for table ID "{table.id}" on worksheet "{sheet_name}": '
        f"inserted {inserted} row(s) into {table.qualified_name}.",
    )
