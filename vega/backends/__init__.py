"""Database backends and the registry that dispatches to them by connection.

The concrete backends are loaded lazily: ``vega.database`` imports the base
types from this package, while ``MySQLBackend`` itself imports
``vega.database``. Eager imports here would create a circular import when the
MySQL service is imported first (including the release runtime probe).
"""

from __future__ import annotations

from typing import Any

from vega.backends.base import DatabaseBackend, TableMetadata
from vega.backends.registry import BackendRegistry

__all__ = [
    "BackendRegistry",
    "DatabaseBackend",
    "MySQLBackend",
    "OracleBackend",
    "TableMetadata",
]


def __getattr__(name: str) -> Any:
    if name == "MySQLBackend":
        from vega.backends.mysql import MySQLBackend

        return MySQLBackend
    if name == "OracleBackend":
        from vega.backends.oracle import OracleBackend

        return OracleBackend
    raise AttributeError(f"module {__name__!r} has no attribute {name!r}")
