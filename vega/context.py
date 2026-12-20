"""Shared objects passed to each button's Python operation module."""

from __future__ import annotations

from dataclasses import dataclass
from typing import TYPE_CHECKING

if TYPE_CHECKING:
    from vega.backends.base import DatabaseBackend
    from vega.backends.registry import BackendRegistry
    from vega.config import VegaConfig
    from vega.excel_gateway import ExcelGateway
    from vega.ui import ExcelUI


@dataclass
class OperationContext:
    """Validated configuration and per-invocation service objects."""

    config: "VegaConfig"
    backends: "BackendRegistry"
    excel: "ExcelGateway"
    ui: "ExcelUI"
    data_source: str | None = None

    def backend_for(self, table: object) -> "DatabaseBackend":
        """Return the backend for a table's already-resolved final connection."""
        return self.backends.for_table(table)
