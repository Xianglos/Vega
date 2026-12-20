"""xlwings gateway for the running Excel instance.

Reads always come from the active, unsaved workbook in memory. Only Fetch
writes to the worksheet: it inserts result rows below the Comment row, refreshes
metadata and renumbers column A. Insert, InsertAll and Delete never modify it.
"""

from __future__ import annotations

from dataclasses import dataclass
from typing import Any, Sequence

from vega.block_layout import (
    COLUMN_ID_LABEL,
    COMMENT_LABEL,
    TABLE_LABEL,
    SheetSnapshot,
    TableBlock,
)
from vega.config import ColumnDefinition, StyleSettings
from vega.errors import ExcelInteractionError, SelectionError
from vega.matrix import normalize_matrix
from vega.values import is_empty_cell, value_for_excel

MAX_EXCEL_ROWS = 1_048_576
MAX_EXCEL_COLUMNS = 16_384
_XL_SHIFT_DOWN = -4121
_XL_FORMAT_FROM_LEFT_OR_ABOVE = 0

_EXCEL_NUMBER_FORMATS: dict[str, str] = {
    "date": "yyyy-mm-dd",
    "datetime": "yyyy-mm-dd hh:mm:ss",
    "time": "hh:mm:ss",
}


@dataclass(frozen=True)
class CellSelection:
    """The validated single-cell selection in column B."""

    row: int
    column: int
    value: Any
    address: str


def _color_tuple(value: str) -> tuple[int, int, int]:
    text = value.lstrip("#")
    return int(text[0:2], 16), int(text[2:4], 16), int(text[4:6], 16)


class ExcelGateway:
    """Thin adapter around xlwings and the active Excel worksheet."""

    def __init__(self) -> None:
        try:
            import xlwings as xw
        except Exception as exc:
            raise ExcelInteractionError(
                "Vega could not import xlwings. Install Vega's Python dependencies "
                "and configure the xlwings add-in to use that Python environment. "
                f"Details: {exc}"
            ) from exc
        self._xw = xw
        self._app: Any | None = None

    def active_sheet(self) -> Any:
        """Return the active worksheet of the active workbook."""
        try:
            app = self._xw.apps.active
            if app is None:
                raise ExcelInteractionError(
                    "Vega could not find a running Microsoft Excel instance. "
                    "Open a workbook in Excel and try again."
                )
            self._app = app
            workbook = app.books.active
            if workbook is None:
                raise ExcelInteractionError(
                    "Vega could not find an active workbook in Microsoft Excel."
                )
            sheet = workbook.sheets.active
            if sheet is None:
                raise ExcelInteractionError(
                    "Vega could not find an active worksheet in the active workbook."
                )
            return sheet
        except ExcelInteractionError:
            raise
        except Exception as exc:
            raise ExcelInteractionError(
                "Vega could not connect to the active Microsoft Excel worksheet. "
                f"Details: {exc}"
            ) from exc

    def _status_bar_app(self) -> Any:
        """Return the Excel app used for the bottom-left status bar."""
        if self._app is not None:
            return self._app
        return self._xw.apps.active

    def clear_status(self) -> None:
        """Restore Excel's normal status bar at the start of a command (best effort)."""
        try:
            app = self._status_bar_app()
            if app is not None:
                app.status_bar = False
        except Exception:
            # Status-bar feedback must never turn a successful operation into
            # an error or block the requested work.
            pass

    def show_status(self, message: str) -> None:
        """Show a short success message at the bottom-left of Excel (best effort)."""
        try:
            app = self._status_bar_app()
            if app is not None:
                app.status_bar = str(message)
        except Exception:
            pass

    @staticmethod
    def sheet_name(sheet: Any) -> str:
        """Return a worksheet name for messages."""
        try:
            return str(sheet.name)
        except Exception:
            return "(unknown worksheet)"

    def validate_selection(self, sheet: Any) -> CellSelection:
        """Validate the single selected cell required by Fetch, Insert and Delete.

        The column check is deliberately performed before reading any cell
        value so a wrong-column selection stops all further work immediately.
        """
        sheet_label = self.sheet_name(sheet)
        try:
            # xlwings exposes selection on App and Book, not on Sheet.
            selection = sheet.book.selection
        except Exception as exc:
            raise ExcelInteractionError(
                f'Vega could not read the selection on worksheet "{sheet_label}": {exc}'
            ) from exc
        if selection is None:
            raise SelectionError(
                "Vega could not find a selected cell. "
                "Select the Table ID cell in column B and try again."
            )
        try:
            selection_sheet = selection.sheet.name
        except Exception as exc:
            raise ExcelInteractionError(
                f'Vega could not read the selected cell on worksheet "{sheet_label}": {exc}'
            ) from exc
        if selection_sheet != sheet_label:
            raise SelectionError(
                f'The current selection is on worksheet "{selection_sheet}", not on the '
                f'active worksheet "{sheet_label}". Activate worksheet "{sheet_label}" '
                "and select the Table ID cell in column B."
            )

        try:
            area_count = int(selection.api.Areas.Count)
        except Exception:
            area_count = 1
        if area_count != 1:
            raise SelectionError(
                "Please select a single Table ID cell in column B. "
                "Multiple selection areas are not supported."
            )

        try:
            row = int(selection.row)
            column = int(selection.column)
        except Exception as exc:
            raise ExcelInteractionError(
                f'Vega could not read the selected cell on worksheet "{sheet_label}": {exc}'
            ) from exc

        if column != 2:
            raise SelectionError("Please select the Table ID cell in column B.")

        try:
            row_count = int(selection.api.Rows.Count)
            column_count = int(selection.api.Columns.Count)
        except Exception as exc:
            raise ExcelInteractionError(
                f'Vega could not inspect the selection on worksheet "{sheet_label}": {exc}'
            ) from exc
        if row_count != 1 or column_count != 1:
            raise SelectionError(
                "Please select a single Table ID cell in column B. "
                "Multi-cell, whole-row and whole-column selections are not supported."
            )

        try:
            value = selection.value
        except Exception as exc:
            raise ExcelInteractionError(
                f'Vega could not read the selected Table ID on worksheet "{sheet_label}": {exc}'
            ) from exc
        return CellSelection(
            row=row,
            column=column,
            value=value,
            address=f"B{row}",
        )

    def read_snapshot(self, sheet: Any) -> SheetSnapshot:
        """Read the complete used range of the worksheet as one snapshot."""
        sheet_label = self.sheet_name(sheet)
        try:
            used = sheet.used_range
            last_cell = used.last_cell
            max_row = int(last_cell.row)
            max_column = int(last_cell.column)
            if max_row < 1 or max_column < 1:
                return SheetSnapshot([[None]])
            raw = sheet.range((1, 1), (max_row, max_column)).value
            values = normalize_matrix(raw, max_row, max_column)
            return SheetSnapshot(values)
        except Exception as exc:
            raise ExcelInteractionError(
                f'Vega could not read worksheet "{sheet_label}" from Excel: {exc}'
            ) from exc

    @staticmethod
    def _insert_blank_rows(sheet: Any, start_row: int, count: int) -> None:
        if count <= 0:
            return
        end_row = start_row + count - 1
        row_range = sheet.api.Range(f"{start_row}:{end_row}")
        row_range.EntireRow.Insert(_XL_SHIFT_DOWN, _XL_FORMAT_FROM_LEFT_OR_ABOVE)

    @staticmethod
    def _set_data_number_formats(
        sheet: Any,
        start_row: int,
        row_count: int,
        columns: Sequence[ColumnDefinition],
        *,
        all_text: bool = False,
    ) -> None:
        """Prepare text/date formats before values are written.

        Applying Excel's Text number format before a string assignment prevents
        database text such as "=1+1" or "+cmd" from being interpreted as a
        formula. Date/time columns receive a display format for their native
        Excel values.
        """
        if row_count <= 0:
            return
        end_row = start_row + row_count - 1
        for offset, column in enumerate(columns):
            if all_text or column.data_type == "string":
                number_format = "@"
            elif column.data_type in _EXCEL_NUMBER_FORMATS:
                number_format = _EXCEL_NUMBER_FORMATS[column.data_type]
            else:
                # Rows inserted below a text-formatted Comment row would
                # otherwise inherit Text and turn numbers into strings.
                number_format = "General"
            sheet.range(
                (start_row, 2 + offset), (end_row, 2 + offset)
            ).number_format = number_format

    @staticmethod
    def _reset_new_data_rows(
        sheet: Any,
        start_row: int,
        row_count: int,
        end_column: int,
    ) -> None:
        """Reset formatting copied by Excel's row insertion on the new rows only."""
        if row_count <= 0:
            return
        end_row = start_row + row_count - 1
        try:
            data_range = sheet.range((start_row, 2), (end_row, end_column))
        except Exception:
            return
        # Formatting is cosmetic: each step is best effort and never turns a
        # successful data write into a reported failure.
        try:
            data_range.color = None
        except Exception:
            pass
        try:
            data_range.font.bold = False
        except Exception:
            pass
        try:
            data_range.font.color = (0, 0, 0)
        except Exception:
            pass

    @staticmethod
    def _apply_block_style(
        sheet: Any,
        anchor_row: int,
        width: int,
        data_end_row: int | None,
        style: StyleSettings,
    ) -> None:
        """Apply the optional suggested Vega colours and borders (best effort)."""
        if not style.enabled:
            return
        end_column = 1 + width
        end_row = data_end_row if data_end_row is not None else anchor_row + 2
        try:
            label_color = _color_tuple(style.label_background)
            column_color = _color_tuple(style.column_id_background)
            comment_color = _color_tuple(style.comment_background)
            table_id_color = _color_tuple(style.table_id_font_color)
            table_comment_color = _color_tuple(style.table_comment_font_color)

            try:
                sheet.range((anchor_row, 1), (end_row, 1)).color = label_color
            except Exception:
                pass
            try:
                # A-column labels (Table / ColumnID / Comment and the serial
                # numbers) stay grey; only the field columns get the header tint.
                sheet.range((anchor_row + 1, 2), (anchor_row + 1, end_column)).color = column_color
            except Exception:
                pass
            try:
                sheet.range((anchor_row + 2, 2), (anchor_row + 2, end_column)).color = comment_color
            except Exception:
                pass
            try:
                sheet.range((anchor_row, 2), (anchor_row, end_column)).color = None
            except Exception:
                pass
            try:
                table_id = sheet.range((anchor_row, 2))
                table_id.font.color = table_id_color
                table_id.font.bold = True
            except Exception:
                pass
            try:
                table_comment = sheet.range((anchor_row, 3))
                table_comment.font.color = table_comment_color
                table_comment.font.bold = True
            except Exception:
                pass
            if style.border:
                try:
                    sheet.range((anchor_row, 1), (end_row, end_column)).api.Borders.LineStyle = 1
                except Exception:
                    pass
                try:
                    # The Table row only shows a border around its A-column
                    # label; Table ID and table comment cells stay borderless.
                    sheet.range(
                        (anchor_row, 2), (anchor_row, end_column)
                    ).api.Borders.LineStyle = -4142
                except Exception:
                    pass
        except Exception:
            # Styling is optional. Structure and values are already written.
            pass

    @staticmethod
    def _apply_primary_key_style(
        sheet: Any,
        field_row: int,
        comment_row: int,
        columns: Sequence[ColumnDefinition],
    ) -> None:
        """Show primary-key ColumnID/Comment cells in bold red text."""
        for offset, column in enumerate(columns):
            is_primary_key = bool(getattr(column, "primary_key", False))
            for row in (field_row, comment_row):
                try:
                    cell = sheet.range((row, 2 + offset))
                    cell.font.bold = is_primary_key
                    cell.font.color = (255, 0, 0) if is_primary_key else (0, 0, 0)
                except Exception:
                    # Formatting is best effort; do not fail successful data writes.
                    pass

    @staticmethod
    def _renumber_data_rows(
        sheet: Any,
        block: TableBlock,
        inserted_count: int,
        width: int,
        end_column: int,
        snapshot: SheetSnapshot,
    ) -> int | None:
        """Inserted rows are numbered first, then existing non-empty rows, 1..N."""
        data_start = block.data_start_row
        if block.next_header_row is not None:
            upper_bound = block.next_header_row + inserted_count - 1
        else:
            # Fetch may create the metadata rows for a previously minimal block
            # whose used range ended at the Table ID anchor row. Account for
            # those new header rows when scanning the data area.
            upper_bound = (
                max(
                    snapshot.max_row + block.metadata_rows_inserted,
                    block.data_start_row - 1,
                )
                + inserted_count
            )
        if upper_bound < data_start:
            return None

        raw = sheet.range((data_start, 2), (upper_bound, end_column)).value
        matrix = normalize_matrix(
            raw, upper_bound - data_start + 1, width
        )
        serial_values: list[list[int | None]] = []
        counter = 0
        last_nonempty_index = -1
        for index, row_values in enumerate(matrix):
            if any(not is_empty_cell(value) for value in row_values):
                counter += 1
                serial_values.append([counter])
                last_nonempty_index = index
            else:
                serial_values.append([None])

        if last_nonempty_index < 0:
            return None
        serial_end_row = data_start + last_nonempty_index
        sheet.range((data_start, 1), (serial_end_row, 1)).value = serial_values[
            : last_nonempty_index + 1
        ]
        return serial_end_row

    @staticmethod
    @staticmethod
    def _insert_plain_blank_rows(sheet: Any, start_row: int) -> None:
        """Insert two entirely plain, unstyled blank rows after the data."""
        ExcelGateway._insert_blank_rows(sheet, start_row, 2)
        ExcelGateway._clear_plain_rows(sheet, start_row)

    @staticmethod
    def _clear_plain_rows(sheet: Any, start_row: int) -> None:
        """Remove contents and all formatting from the two blank rows."""
        try:
            row_range = sheet.api.Range(f"{start_row}:{start_row + 1}")
            row_range.ClearContents()
            row_range.ClearFormats()
        except Exception:
            pass

    def apply_fetch(
        self,
        sheet: Any,
        snapshot: SheetSnapshot,
        block: TableBlock,
        output_columns: Sequence[ColumnDefinition],
        table_comment: str,
        field_comments: Sequence[str],
        rows: Sequence[Sequence[Any]],
        style: StyleSettings,
        *,
        all_text: bool = False,
    ) -> None:
        """Write one Fetch result: metadata refresh and new rows under the header."""
        width = len(output_columns)
        if width < 1:
            raise ExcelInteractionError(
                f'Vega cannot write Fetch results for block {block.anchor_address}: '
                "there are no output columns."
            )
        if len(field_comments) != width:
            raise ExcelInteractionError(
                f'Vega cannot write Fetch results for block {block.anchor_address}: '
                "field comments do not match the output columns."
            )
        extra_blank_rows = 2 if len(rows) > 0 else 0
        if (
            max(snapshot.max_row + block.metadata_rows_inserted, block.comment_row)
            + len(rows)
            + extra_blank_rows
            > MAX_EXCEL_ROWS
        ):
            raise ExcelInteractionError(
                f'Vega cannot insert {len(rows)} row(s) with the required header/blank rows: '
                "the worksheet would exceed "
                f"Excel's limit of {MAX_EXCEL_ROWS} rows."
            )
        end_column = 1 + width
        if end_column > MAX_EXCEL_COLUMNS:
            raise ExcelInteractionError(
                f'Vega cannot write {width} field columns: the worksheet would exceed '
                f"Excel's limit of {MAX_EXCEL_COLUMNS} columns."
            )

        # Convert every value and validate every row shape before touching Excel.
        excel_rows: list[list[Any]] = []
        for result_index, raw_row in enumerate(rows, start=1):
            if len(raw_row) != width:
                raise ExcelInteractionError(
                    f'Vega cannot write Fetch results for block {block.anchor_address}: '
                    "a result row does not match the configured output columns."
                )
            excel_row: list[Any] = []
            for value, column in zip(raw_row, output_columns):
                if all_text:
                    if value is not None and not isinstance(value, str):
                        raise ExcelInteractionError(
                            f'Vega cannot write Fetch results for block '
                            f"{block.anchor_address}: result row {result_index}, "
                            f'ColumnID "{column.column_id}" was not converted to text '
                            "by the database backend."
                        )
                    converted_value = value
                else:
                    converted_value = value_for_excel(value, column)
                if isinstance(converted_value, str) and len(converted_value) > 32767:
                    raise ExcelInteractionError(
                        f'Vega cannot write Fetch results for block '
                        f"{block.anchor_address}: result row {result_index}, "
                        f'ColumnID "{column.column_id}" contains '
                        f"{len(converted_value)} characters, exceeding Excel's "
                        "32,767-character cell limit. Nothing was written."
                    )
                excel_row.append(converted_value)
            excel_rows.append(excel_row)
        comment_cells = [
            comment if comment != "" else None for comment in field_comments
        ]
        table_comment_cell = table_comment if table_comment != "" else None
        ids_cell = [[column.column_id for column in output_columns]]
        filled_comment_cells = [comment_cells]

        anchor_row = block.anchor_row
        field_row = block.field_id_row
        comment_row = block.comment_row
        data_start = block.data_start_row
        old_width = block.column_width
        old_end_column = 1 + old_width
        row_count = len(excel_rows)
        sheet_label = self.sheet_name(sheet)

        try:
            if block.metadata_rows_inserted:
                # A bare Table ID has no ColumnID/Comment rows yet. Insert two
                # rows below the anchor so existing content (including another
                # table block) shifts down intact instead of being overwritten.
                self._insert_blank_rows(sheet, anchor_row + 1, block.metadata_rows_inserted)

            # 1. Insert the result rows directly after the Comment row. Entire
            # rows are shifted, so every existing block below moves down intact.
            self._insert_blank_rows(sheet, data_start, row_count)

            # 2. Refresh metadata; the Table ID cell itself is never written.
            # Text format makes comments and ColumnIDs literal text even when
            # they happen to begin with "=" or another formula-like character.
            sheet.range((anchor_row, 1)).value = TABLE_LABEL
            sheet.range((field_row, 1)).value = COLUMN_ID_LABEL
            sheet.range((comment_row, 1)).value = COMMENT_LABEL
            sheet.range((anchor_row, 3)).number_format = "@"
            sheet.range(
                (field_row, 2), (comment_row, end_column)
            ).number_format = "@"
            sheet.range((anchor_row, 3)).value = table_comment_cell
            sheet.range((field_row, 2), (field_row, end_column)).value = ids_cell
            sheet.range((comment_row, 2), (comment_row, end_column)).value = filled_comment_cells

            # Clear stale old field metadata when the refreshed width is smaller.
            if old_width > width:
                sheet.range(
                    (field_row, 2 + width), (comment_row, old_end_column)
                ).clear_contents()
                try:
                    stale = sheet.range(
                        (field_row, 2 + width), (comment_row, old_end_column)
                    )
                    stale.color = None
                    stale.api.Borders.LineStyle = -4142
                except Exception:
                    pass

            # 3. Write all new result rows as one rectangular assignment.
            if row_count > 0:
                self._set_data_number_formats(
                    sheet,
                    data_start,
                    row_count,
                    output_columns,
                    all_text=all_text,
                )
                sheet.range(
                    (data_start, 2),
                    (data_start + row_count - 1, end_column),
                ).value = [list(row) for row in excel_rows]

            # 4. Put two plain blank rows between the newly fetched rows and
            # any previously existing rows, then renumber the whole block.
            blank_start_row: int | None = None
            if row_count > 0:
                blank_start_row = data_start + row_count
                self._insert_plain_blank_rows(sheet, blank_start_row)
                shifted_row_count = row_count + 2
            else:
                shifted_row_count = 0
            new_data_end = self._renumber_data_rows(
                sheet, block, shifted_row_count, width, end_column, snapshot
            )

            # 5. New rows must not inherit the green Comment row formatting.
            self._reset_new_data_rows(
                sheet, data_start, row_count, end_column
            )
            self._apply_block_style(
                sheet, anchor_row, width, new_data_end, style
            )
            self._apply_primary_key_style(
                sheet, field_row, comment_row, output_columns
            )
            if blank_start_row is not None:
                # The block style spans across the separator rows too; clear
                # them again so the two gap rows stay completely plain.
                self._clear_plain_rows(sheet, blank_start_row)
        except ExcelInteractionError:
            raise
        except Exception as exc:
            raise ExcelInteractionError(
                f'Vega could not update block {block.anchor_address} on worksheet '
                f'"{sheet_label}": {exc}'
            ) from exc
