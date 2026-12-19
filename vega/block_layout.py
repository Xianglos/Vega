"""Reading the fixed Vega worksheet table-block layout.

The layout is anchored at the Table ID cell in column B:

* anchor row: A = "Table", B = Table ID, C = table comment
* anchor row + 1: A = "ColumnID", B.. = ColumnIDs
* anchor row + 2: A = "Comment", B.. = field comments
* anchor row + 3 onward: A = sequence number, B.. = data values

This module is deliberately pure Python: it operates on a snapshot of cell
values and never connects to Excel or a database.
"""

from __future__ import annotations

from dataclasses import dataclass
from decimal import Decimal, InvalidOperation
from typing import Any

from vega.errors import BlockFormatError
from vega.values import format_value, is_empty_cell

TABLE_LABEL = "Table"
COLUMN_ID_LABEL = "ColumnID"
COMMENT_LABEL = "Comment"
ANCHOR_COLUMN = 2
FIRST_DATA_ROW_OFFSET = 3


def column_letter(column: int) -> str:
    """Convert a 1-based column number to its Excel letter (1 -> A)."""
    if column < 1:
        raise ValueError("Column numbers are 1-based.")
    letters: list[str] = []
    value = column
    while value:
        value, remainder = divmod(value - 1, 26)
        letters.append(chr(ord("A") + remainder))
    return "".join(reversed(letters))


def cell_text(value: Any) -> str | None:
    """Convert a metadata cell to trimmed text, or None when it is empty."""
    if value is None:
        return None
    if isinstance(value, str):
        text = value.strip()
        return text or None
    if isinstance(value, bool):
        return "TRUE" if value else "FALSE"
    if isinstance(value, int):
        return str(value)
    if isinstance(value, float):
        if value.is_integer():
            return str(int(value))
        return str(value).strip() or None
    if isinstance(value, Decimal):
        if value.is_finite() and value == value.to_integral_value():
            return str(int(value))
        return format(value, "f").strip() or None
    text = str(value).strip()
    return text or None


def is_serial_number(value: Any) -> bool:
    """Return whether an A-column cell contains a numeric table row marker."""
    if value is None or isinstance(value, bool):
        return False
    if isinstance(value, (int, float, Decimal)):
        return not isinstance(value, Decimal) or value.is_finite()
    if isinstance(value, str):
        text = value.strip()
        if not text:
            return False
        try:
            return Decimal(text).is_finite()
        except InvalidOperation:
            return False
    return False


def _found_text(value: Any) -> str:
    if is_empty_cell(value):
        return "an empty cell"
    return format_value(value)


@dataclass
class SheetSnapshot:
    """A rectangular, row-major snapshot of worksheet values (zero-based lists)."""

    values: list[list[Any]]

    @property
    def max_row(self) -> int:
        return len(self.values)

    @property
    def max_column(self) -> int:
        return len(self.values[0]) if self.values else 0

    def get(self, row: int, column: int) -> Any:
        """Return a 1-based cell value, or None when outside the snapshot."""
        if row < 1 or column < 1 or row > len(self.values):
            return None
        current_row = self.values[row - 1]
        if column > len(current_row):
            return None
        return current_row[column - 1]


@dataclass(frozen=True)
class RawDataRow:
    """One non-empty data row, with its real Excel row number."""

    excel_row: int
    values: tuple[Any, ...]


@dataclass(frozen=True)
class TableBlock:
    """A parsed worksheet table block anchored at column B of anchor_row."""

    anchor_row: int
    table_id: str
    table_comment: Any
    column_ids: tuple[str, ...]
    data_rows: tuple[RawDataRow, ...]
    data_end_row: int | None
    next_header_row: int | None
    sheet_max_row: int
    # Fetch may need to create the ColumnID/Comment rows below a bare Table ID
    # cell by inserting two rows (pushing existing content down) instead of
    # overwriting it. This field is zero for normal parsed blocks.
    metadata_rows_inserted: int = 0

    @property
    def anchor_address(self) -> str:
        return f"B{self.anchor_row}"

    @property
    def column_width(self) -> int:
        return len(self.column_ids)

    @property
    def field_id_row(self) -> int:
        return self.anchor_row + 1

    @property
    def comment_row(self) -> int:
        return self.anchor_row + 2

    @property
    def data_start_row(self) -> int:
        return self.anchor_row + FIRST_DATA_ROW_OFFSET

    @property
    def last_column(self) -> int:
        return ANCHOR_COLUMN + self.column_width - 1


def _is_candidate_header(snapshot: SheetSnapshot, row: int) -> bool:
    """A candidate block header has "Table" in A and a non-empty Table ID in B."""
    return cell_text(snapshot.get(row, 1)) == TABLE_LABEL and (
        cell_text(snapshot.get(row, 2)) is not None
    )


def _next_candidate_row(snapshot: SheetSnapshot, start_row: int) -> int | None:
    for row in range(start_row, snapshot.max_row + 1):
        if _is_candidate_header(snapshot, row):
            return row
    return None


def parse_block(snapshot: SheetSnapshot, anchor_row: int) -> TableBlock:
    """Parse and validate the table block whose Table ID cell is B<anchor_row>."""
    if anchor_row < 1 or anchor_row > snapshot.max_row:
        raise BlockFormatError(
            f"Cell B{anchor_row} is outside the used worksheet range; no Table block exists there."
        )

    table_id = cell_text(snapshot.get(anchor_row, 2))
    block_description = f"Block at B{anchor_row}"
    if table_id is not None:
        block_description += f' (table ID "{table_id}")'

    table_label = snapshot.get(anchor_row, 1)
    if cell_text(table_label) != TABLE_LABEL:
        raise BlockFormatError(
            f'{block_description}: Cell A{anchor_row} must contain "{TABLE_LABEL}"; '
            f"found {_found_text(table_label)}."
        )
    column_label = snapshot.get(anchor_row + 1, 1)
    if cell_text(column_label) != COLUMN_ID_LABEL:
        raise BlockFormatError(
            f'{block_description}: Cell A{anchor_row + 1} must contain "{COLUMN_ID_LABEL}"; '
            f"found {_found_text(column_label)}."
        )
    comment_label = snapshot.get(anchor_row + 2, 1)
    if cell_text(comment_label) != COMMENT_LABEL:
        raise BlockFormatError(
            f'{block_description}: Cell A{anchor_row + 2} must contain "{COMMENT_LABEL}"; '
            f"found {_found_text(comment_label)}."
        )

    if table_id is None:
        raise BlockFormatError(
            f"{block_description}: The Table ID cell B{anchor_row} is empty."
        )
    table_comment = snapshot.get(anchor_row, 3)

    column_id_row = anchor_row + 1
    last_column_id_column: int | None = None
    for column in range(ANCHOR_COLUMN, snapshot.max_column + 1):
        if cell_text(snapshot.get(column_id_row, column)) is not None:
            last_column_id_column = column
    if last_column_id_column is None:
        raise BlockFormatError(
            f"{block_description}: The ColumnID row at A{column_id_row} has no ColumnID values in column B or to its right."
        )

    column_ids: list[str] = []
    seen_columns: dict[str, int] = {}
    for column in range(ANCHOR_COLUMN, last_column_id_column + 1):
        column_id = cell_text(snapshot.get(column_id_row, column))
        cell_address = f"{column_letter(column)}{column_id_row}"
        if column_id is None:
            raise BlockFormatError(
                f"{block_description}: ColumnID cell {cell_address} is empty inside the field columns."
            )
        if column_id in seen_columns:
            first_column = seen_columns[column_id]
            raise BlockFormatError(
                f'{block_description}: Duplicate ColumnID "{column_id}" at {column_letter(first_column)}{column_id_row} '
                f"and {cell_address}."
            )
        seen_columns[column_id] = column
        column_ids.append(column_id)

    width = len(column_ids)
    data_start_row = anchor_row + FIRST_DATA_ROW_OFFSET
    next_header_row = _next_candidate_row(snapshot, data_start_row)
    limit_row = (
        next_header_row - 1 if next_header_row is not None else snapshot.max_row
    )

    data_rows: list[RawDataRow] = []
    # A data row belongs to the table only while column A contains a number.
    # The value need not be sequential; the first empty/non-numeric A cell ends
    # the block's data area for Insert, Delete and InsertAll.
    for row in range(data_start_row, limit_row + 1):
        if not is_serial_number(snapshot.get(row, 1)):
            break
        values = tuple(
            snapshot.get(row, column)
            for column in range(ANCHOR_COLUMN, ANCHOR_COLUMN + width)
        )
        data_rows.append(RawDataRow(excel_row=row, values=values))

    data_end_row = data_rows[-1].excel_row if data_rows else None
    return TableBlock(
        anchor_row=anchor_row,
        table_id=table_id,
        table_comment=table_comment,
        column_ids=tuple(column_ids),
        data_rows=tuple(data_rows),
        data_end_row=data_end_row,
        next_header_row=next_header_row,
        sheet_max_row=snapshot.max_row,
    )


def build_fetch_block(
    snapshot: SheetSnapshot, anchor_row: int, table_id: str
) -> TableBlock:
    """Build the Fetch target from a selected Table ID cell.

    Fetch refreshes all metadata rows from the live database schema, so the
    existing ColumnID/Comment rows are not required to be present or valid.
    Only the selected Table ID anchor is needed. If the block has no valid
    metadata rows yet, Fetch inserts two new rows below the anchor first so
    existing content underneath is shifted down and never overwritten.
    """
    if anchor_row < 1 or anchor_row > snapshot.max_row:
        raise BlockFormatError(
            f"Cell B{anchor_row} is outside the used worksheet range; no Table block exists there."
        )
    anchor_label = cell_text(snapshot.get(anchor_row, 1))
    if anchor_label not in (None, TABLE_LABEL):
        raise BlockFormatError(
            f'Cell A{anchor_row} must be empty or contain "{TABLE_LABEL}" for a Fetch '
            f"anchor; found {_found_text(snapshot.get(anchor_row, 1))}. "
            "Select the actual Table ID cell in column B."
        )
    data_start_row = anchor_row + FIRST_DATA_ROW_OFFSET
    has_metadata = (
        anchor_label == TABLE_LABEL
        and cell_text(snapshot.get(anchor_row + 1, 1)) == COLUMN_ID_LABEL
        and cell_text(snapshot.get(anchor_row + 2, 1)) == COMMENT_LABEL
    )
    if has_metadata:
        old_last_column = 1
        for row in (anchor_row + 1, anchor_row + 2):
            for column in range(ANCHOR_COLUMN, snapshot.max_column + 1):
                if not is_empty_cell(snapshot.get(row, column)):
                    old_last_column = max(old_last_column, column)
        old_column_ids = tuple(
            cell_text(snapshot.get(anchor_row + 1, column)) or ""
            for column in range(ANCHOR_COLUMN, old_last_column + 1)
        )
        metadata_rows_inserted = 0
        next_header_row = _next_candidate_row(snapshot, data_start_row)
    else:
        # Bare Table ID or a block without its metadata rows: create two rows
        # for ColumnID and Comment below the anchor. Existing content (including
        # another table block) shifts down by two rows.
        old_column_ids = ()
        metadata_rows_inserted = 2
        original_next_header = _next_candidate_row(snapshot, anchor_row + 1)
        next_header_row = (
            original_next_header + 2
            if original_next_header is not None
            else None
        )
    return TableBlock(
        anchor_row=anchor_row,
        table_id=table_id,
        table_comment=snapshot.get(anchor_row, 3),
        column_ids=old_column_ids,
        data_rows=(),
        data_end_row=None,
        next_header_row=next_header_row,
        sheet_max_row=snapshot.max_row,
        metadata_rows_inserted=metadata_rows_inserted,
    )


def scan_blocks(snapshot: SheetSnapshot) -> list[TableBlock]:
    """Find and parse every table block in a worksheet, top to bottom."""
    blocks: list[TableBlock] = []
    row = 1
    while row <= snapshot.max_row:
        if _is_candidate_header(snapshot, row):
            block = parse_block(snapshot, row)
            blocks.append(block)
            row = (
                block.next_header_row
                if block.next_header_row is not None
                else snapshot.max_row + 1
            )
        else:
            row += 1
    return blocks
