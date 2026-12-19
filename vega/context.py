"""Shared objects passed to each button's Python operation module."""

from __future__ import annotations

from dataclasses import dataclass
from typing import TYPE_CHECKING

if TYPE_CHECKING:
    from vega.config import VegaConfig
    from vega.database import DatabaseService
    from vega.excel_gateway import ExcelGateway
    from vega.ui import ExcelUI


@dataclass
class OperationContext:
    """Validated configuration and per-invocation service objects."""

    config: "VegaConfig"
    database: "DatabaseService"
    excel: "ExcelGateway"
    ui: "ExcelUI"
    data_source: str | None = None
