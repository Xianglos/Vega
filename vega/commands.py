"""Zero-argument Python entry points called by the Vega VBA triggers.

Each toolbar button ultimately executes one of these functions through
xlwings' RunPython. Successful operations write a message to Excel's
bottom-left status bar without a popup; warnings, failures and the explicit
InsertAll confirmation dialog are shown to the user.
"""

from __future__ import annotations

import importlib
import traceback

from vega.errors import VegaError
from vega.ui import ExcelUI


def _status_text(message: str) -> str:
    """Flatten a multi-line result into one line for Excel's status bar."""
    return " | ".join(part.strip() for part in str(message).splitlines() if part.strip())


def _execute(
    operation_name: str,
    module_name: str,
    function_name: str,
    source_index: int | None = None,
) -> None:
    ui = ExcelUI()
    backends = None
    try:
        # Imports are local so a missing dependency or configuration problem can
        # still be reported to the user through the UI instead of crashing the
        # VBA RunPython call without a readable English message.
        from vega.config import load_config
        from vega.context import OperationContext
        from vega.data_sources import select_connection
        from vega.backends.registry import BackendRegistry
        from vega.excel_gateway import ExcelGateway

        config = load_config()
        data_source = select_connection(config, source_index)
        backends = BackendRegistry(config)
        excel = ExcelGateway()
        excel.clear_status()
        context = OperationContext(
            config=config,
            backends=backends,
            excel=excel,
            ui=ui,
            data_source=data_source,
        )
        module = importlib.import_module(module_name)
        operation = getattr(module, function_name)
        result = operation(context)
        if result is not None:
            title = f"Vega - {operation_name}"
            if result.level == "info":
                # Success is reported in Excel's bottom-left status bar only.
                excel.show_status(_status_text(result.message))
            elif result.level == "warning":
                ui.warning(result.message, title=title)
            else:
                ui.error(result.message, title=title)
    except VegaError as exc:
        ui.error(
            f"{operation_name} failed: {exc}",
            title=f"Vega - {operation_name}",
        )
    except Exception as exc:
        # An unexpected bug must still be shown to the user. The traceback goes
        # to standard error for local diagnosis and contains no configuration.
        try:
            traceback.print_exc()
        except Exception:
            # Console encoding must never prevent the English error message
            # from reaching the user.
            pass
        ui.error(
            f"{operation_name} failed unexpectedly: {exc}",
            title=f"Vega - {operation_name}",
        )
    finally:
        if backends is not None:
            backends.dispose()


def refresh_data_sources() -> None:
    """Refresh the Ribbon's connection list from the current configuration.

    This is called by the Ribbon's onLoad callback. It intentionally writes no
    status or error message; button commands report configuration problems.
    """
    from vega.data_sources import refresh_ribbon_state

    refresh_ribbon_state()


def fetch(source_index: int | None = None) -> None:
    """Vega toolbar action: Fetch database rows into the selected worksheet block."""
    _execute("Fetch", "vega.operations.fetch", "run_fetch", source_index)


def insert(source_index: int | None = None) -> None:
    """Vega toolbar action: append the selected worksheet block's rows."""
    _execute("Insert", "vega.operations.insert", "run_insert", source_index)


def insert_all(source_index: int | None = None) -> None:
    """Vega toolbar action: confirm and Replace the blocks in the active worksheet."""
    _execute(
        "InsertAll", "vega.operations.insert_all", "run_insert_all", source_index
    )


def delete(source_index: int | None = None) -> None:
    """Vega toolbar action: delete rows matched by the selected table's conditions."""
    _execute("Delete", "vega.operations.delete", "run_delete", source_index)
