"""InsertAll: scan every block and run an explicit, confirmed Replace per table."""

from __future__ import annotations

from dataclasses import dataclass
from typing import TYPE_CHECKING

from vega.block_layout import TableBlock, scan_blocks
from vega.config import TableDefinition
from vega.errors import (
    BlockFormatError,
    ColumnMappingError,
    DatabaseError,
    ValueConversionError,
    VegaError,
)
from vega.mapping import PreparedRow, ResolvedBlock
from vega.operations import OperationResult

if TYPE_CHECKING:
    from vega.backends.base import DatabaseBackend
    from vega.context import OperationContext


@dataclass(frozen=True)
class _PrecheckedTable:
    table: TableDefinition
    block: TableBlock
    resolved: ResolvedBlock
    rows: tuple[PreparedRow, ...]
    existing_rows: int
    backend: "DatabaseBackend"


@dataclass(frozen=True)
class _ReplaceFailure:
    phase: str
    reason: str
    excel_row: int | None = None


@dataclass(frozen=True)
class _TableOutcome:
    table: TableDefinition
    deleted: int
    inserted: int
    failure: _ReplaceFailure | None = None


def _failure_text(exc: BaseException) -> str:
    text_value = str(exc).strip()
    return text_value or type(exc).__name__


def _confirmation_message(sheet_name: str, prechecked: list[_PrecheckedTable]) -> str:
    table_count = len(prechecked)
    lines = [
        "INSERTALL WARNING",
        "",
        f"This operation will process all {table_count} data table(s) found in worksheet "
        f'"{sheet_name}" and run REPLACE for each table.',
        "",
        "For EVERY table, Vega will first DELETE ALL existing rows, commit that deletion, "
        "and then INSERT the rows from this worksheet.",
        "",
        "IMPORTANT - NO CROSS-ROW OR CROSS-TABLE ROLLBACK:",
        "- The full-table DELETE runs in one transaction per table.",
        "- Each inserted row is committed in its own transaction.",
        "- If a later row or table fails, earlier deletions and inserted rows remain committed.",
        "- Deleted data cannot be restored by Vega.",
        "",
        "Tables in processing order:",
    ]
    for index, item in enumerate(prechecked, start=1):
        line = (
            f'{index}. Table ID: "{item.table.id}" | Target table: '
            f'"{item.table.qualified_name}" | Data source: '
            f'"{item.table.connection}" | Existing rows to delete: '
            f"{item.existing_rows} | Rows to insert: {len(item.rows)}"
        )
        if not item.rows:
            line += " | WARNING: No data rows - this table will be emptied"
        lines.append(line)
    lines.extend(
        [
            "",
            "Click Confirm to continue, or Cancel to abort without changing any data.",
        ]
    )
    return "\n".join(lines)


def _success_message(sheet_name: str, outcomes: list[_TableOutcome]) -> str:
    lines = [
        "InsertAll completed.",
        f'Worksheet: "{sheet_name}"',
        f"Processed tables: {len(outcomes)}",
    ]
    for outcome in outcomes:
        lines.append(
            f'- Table ID "{outcome.table.id}" (target "{outcome.table.qualified_name}"): '
            f"deleted {outcome.deleted} row(s), inserted {outcome.inserted} row(s)."
        )
    return "\n".join(lines)


def _failure_message(sheet_name: str, outcomes: list[_TableOutcome]) -> str:
    completed = sum(1 for outcome in outcomes if outcome.failure is None)
    lines = [
        "InsertAll stopped after a failure.",
        f'Worksheet: "{sheet_name}"',
        f"Tables attempted: {len(outcomes)}",
        f"Tables completed: {completed}",
        "",
    ]
    for outcome in outcomes:
        prefix = (
            f'- Table ID "{outcome.table.id}" (target "{outcome.table.qualified_name}"): '
        )
        if outcome.failure is None:
            lines.append(
                prefix
                + f"completed; deleted {outcome.deleted} row(s), inserted {outcome.inserted} row(s)."
            )
            continue
        failure = outcome.failure
        if failure.phase == "delete":
            lines.append(
                prefix
                + "full-table DELETE failed and was rolled back; inserted rows: 0. "
                + f"Reason: {failure.reason}"
            )
        else:
            lines.append(
                prefix
                + f"deleted {outcome.deleted} row(s); inserted {outcome.inserted} row(s) "
                + f"before the insert failed at Excel row {failure.excel_row}. "
                + f"Reason: {failure.reason}"
            )
    lines.extend(
        [
            "",
            "The committed full-table deletions and previously inserted rows remain committed. "
            "The failed row and all later rows and tables were not processed.",
        ]
    )
    return "\n".join(lines)


def _precheck_tables(
    context: "OperationContext",
    blocks: list[TableBlock],
    sheet_name: str,
) -> list[_PrecheckedTable]:
    """Read live schemas, convert every row and verify tables before the confirmation."""
    pending: list[
        tuple[
            TableDefinition,
            TableBlock,
            ResolvedBlock,
            tuple[PreparedRow, ...],
            "DatabaseBackend",
        ]
    ] = []
    for block in blocks:
        table = context.config.get_table(
            block.table_id, connection_name=context.data_source
        )
        if table is None:
            raise VegaError(
                f'InsertAll pre-check failed for table ID "{block.table_id}" '
                f'(block B{block.anchor_row} on worksheet "{sheet_name}"): no table '
                "definition is available for this ID. No database changes were made."
            )
        backend = context.backend_for(table)
        try:
            table = backend.load_table_schema(table)
        except DatabaseError as exc:
            raise DatabaseError(
                f'InsertAll pre-check failed for table ID "{table.id}" '
                f'(block {block.anchor_address} on worksheet "{sheet_name}"): {exc} '
                "No database changes were made."
            ) from exc
        try:
            resolved = backend.resolve_block_columns(block, table)
        except ColumnMappingError as exc:
            raise VegaError(
                f'InsertAll pre-check failed for table ID "{table.id}" '
                f'(block {block.anchor_address} on worksheet "{sheet_name}"): {exc} '
                "No database changes were made."
            ) from exc
        try:
            rows = tuple(
                backend.prepare_row(resolved, raw_row)
                for raw_row in block.data_rows
            )
        except ValueConversionError as exc:
            raise VegaError(
                f'InsertAll pre-check failed for table ID "{table.id}" '
                f'(block {block.anchor_address} on worksheet "{sheet_name}"): {exc} '
                "No database changes were made."
            ) from exc
        pending.append((table, block, resolved, rows, backend))

    # Read-only database checks and counts all happen before the confirmation
    # dialog and before any DELETE or INSERT.
    prechecked: list[_PrecheckedTable] = []
    for table, block, resolved, rows, backend in pending:
        try:
            backend.ensure_transactional_engine(table)
            existing_rows = backend.count_rows(table)
        except DatabaseError as exc:
            raise DatabaseError(
                f'InsertAll pre-check failed for table ID "{table.id}" '
                f'(block {block.anchor_address} on worksheet "{sheet_name}"): {exc} '
                "No database changes were made."
            ) from exc
        prechecked.append(
            _PrecheckedTable(
                table=table,
                block=block,
                resolved=resolved,
                rows=rows,
                existing_rows=existing_rows,
                backend=backend,
            )
        )
    return prechecked


def replace_table(
    context: "OperationContext", item: _PrecheckedTable
) -> _TableOutcome:
    """Internal single-table Replace: one full-table DELETE then per-row INSERTs."""
    try:
        deleted = item.backend.delete_all(item.table)
    except Exception as exc:
        return _TableOutcome(
            table=item.table,
            deleted=0,
            inserted=0,
            failure=_ReplaceFailure(phase="delete", reason=_failure_text(exc)),
        )

    inserted = 0
    failure: _ReplaceFailure | None = None
    for prepared in item.rows:
        try:
            item.backend.insert_row(
                item.table, item.resolved.columns, prepared.values
            )
        except Exception as exc:
            failure = _ReplaceFailure(
                phase="insert",
                reason=_failure_text(exc),
                excel_row=prepared.excel_row,
            )
            break
        inserted += 1
    return _TableOutcome(
        table=item.table,
        deleted=deleted,
        inserted=inserted,
        failure=failure,
    )


def run_insert_all(context: "OperationContext") -> OperationResult | None:
    """Scan all blocks, pre-check, confirm once, then Replace each table in order."""
    sheet = context.excel.active_sheet()
    sheet_name = context.excel.sheet_name(sheet)
    snapshot = context.excel.read_snapshot(sheet)

    # Scan and parse all blocks without touching a database.
    try:
        blocks = scan_blocks(snapshot)
    except VegaError as exc:
        raise BlockFormatError(f'Worksheet "{sheet_name}": {exc}') from exc
    if not blocks:
        raise VegaError("No data tables were found in the active worksheet.")

    seen_ids: dict[str, int] = {}
    for block in blocks:
        if block.table_id in seen_ids:
            raise VegaError(
                f'InsertAll was aborted before any database changes: duplicate table ID '
                f'"{block.table_id}" appears in worksheet "{sheet_name}" at '
                f"B{seen_ids[block.table_id]} and B{block.anchor_row}."
            )
        seen_ids[block.table_id] = block.anchor_row

    prechecked = _precheck_tables(context, blocks, sheet_name)

    # One confirmation dialog for the whole operation, before any DELETE/INSERT.
    confirmed = context.ui.confirm(
        "Vega - InsertAll Confirmation",
        _confirmation_message(sheet_name, prechecked),
        confirm_label="Confirm",
        cancel_label="Cancel",
    )
    if not confirmed:
        # Cancel and window close are intentionally silent: nothing changed.
        return None

    outcomes: list[_TableOutcome] = []
    for item in prechecked:
        outcome = replace_table(context, item)
        outcomes.append(outcome)
        if outcome.failure is not None:
            break

    if any(outcome.failure is not None for outcome in outcomes):
        return OperationResult("error", _failure_message(sheet_name, outcomes))
    return OperationResult("info", _success_message(sheet_name, outcomes))
