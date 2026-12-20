"""Fetch: query the database and add rows below a worksheet block header."""

from __future__ import annotations

from typing import TYPE_CHECKING

from vega.errors import VegaError
from vega.operations import OperationResult
from vega.operations.common import load_fetch_target

if TYPE_CHECKING:
    from vega.backends.base import TableMetadata
    from vega.context import OperationContext


def run_fetch(context: "OperationContext") -> OperationResult:
    """Execute Fetch for the selected B-column table block."""
    target = load_fetch_target(context)
    table = target.table
    backend = context.backend_for(table)
    sheet_name = target.sheet_name
    output_columns = table.output_columns()

    metadata_needed = table.table_comment is None or any(
        column.comment is None for column in output_columns
    )
    filters = backend.prepare_filters(table, table.fetch.filters)

    # Both reads finish before apply_fetch performs its first worksheet write.
    rows = backend.fetch_rows(
        table,
        output_columns,
        filters,
        table.fetch.order_by,
    )
    metadata: "TableMetadata | None" = None
    if metadata_needed:
        metadata = backend.fetch_table_metadata(table)

    table_comment = table.table_comment
    if table_comment is None:
        table_comment = (metadata.table_comment if metadata is not None else None) or ""

    field_comments: list[str] = []
    for column in output_columns:
        if column.comment is not None:
            field_comments.append(column.comment)
        elif metadata is not None:
            field_comments.append(metadata.column_comments.get(column.field) or "")
        else:
            field_comments.append("")

    try:
        context.excel.apply_fetch(
            target.sheet,
            target.snapshot,
            target.block,
            output_columns,
            table_comment,
            field_comments,
            rows,
            context.config.app.style,
            all_text=backend.fetch_as_text,
        )
    except VegaError as exc:
        raise type(exc)(
            f'Fetch for table ID "{table.id}" on worksheet "{sheet_name}" could not '
            f"write the results: {exc}"
        ) from exc

    row_count = len(rows)
    skipped_note = ""
    if table.fetch_skipped_columns:
        skipped_note = (
            " Skipped unsupported column(s): "
            + ", ".join(table.fetch_skipped_columns)
            + "."
        )
    if row_count == 0:
        return OperationResult(
            "info",
            f'Fetch completed for table ID "{table.id}" on worksheet "{sheet_name}". '
            "The query returned no results. Metadata was refreshed; no data rows were inserted."
            + skipped_note,
        )
    return OperationResult(
        "info",
        f'Fetch completed for table ID "{table.id}" on worksheet "{sheet_name}": '
        f"inserted {row_count} row(s) and refreshed the table metadata."
        + skipped_note,
    )
