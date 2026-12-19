"""Fetch: query the database and add rows below a worksheet block header."""

from __future__ import annotations

from typing import TYPE_CHECKING

from vega.errors import VegaError
from vega.filters import prepare_filters
from vega.operations import OperationResult
from vega.operations.common import load_fetch_target

if TYPE_CHECKING:
    from vega.context import OperationContext
    from vega.database import TableMetadata


def run_fetch(context: "OperationContext") -> OperationResult:
    """Execute Fetch for the selected B-column table block."""
    target = load_fetch_target(context)
    table = target.table
    sheet_name = target.sheet_name
    output_columns = table.output_columns()

    metadata_needed = table.table_comment is None or any(
        column.comment is None for column in output_columns
    )
    filters = prepare_filters(table, table.fetch.filters)
    app_limit = context.config.app.max_fetch_rows
    limit = (
        min(app_limit, table.fetch.limit)
        if table.fetch.limit is not None
        else app_limit
    )

    # Both reads finish before apply_fetch performs its first worksheet write.
    rows = context.database.fetch_rows(
        table,
        output_columns,
        filters,
        table.fetch.order_by,
        limit,
    )
    metadata: "TableMetadata | None" = None
    if metadata_needed:
        metadata = context.database.fetch_table_metadata(table)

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
        )
    except VegaError as exc:
        raise type(exc)(
            f'Fetch for table ID "{table.id}" on worksheet "{sheet_name}" could not '
            f"write the results: {exc}"
        ) from exc

    row_count = len(rows)
    if row_count == 0:
        return OperationResult(
            "info",
            f'Fetch completed for table ID "{table.id}" on worksheet "{sheet_name}". '
            "The query returned no results. Metadata was refreshed; no data rows were inserted.",
        )
    return OperationResult(
        "info",
        f'Fetch completed for table ID "{table.id}" on worksheet "{sheet_name}": '
        f"inserted {row_count} row(s) and refreshed the table metadata.",
    )
