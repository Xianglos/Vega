"""Resolve the final connection and select its database backend."""

from __future__ import annotations

from typing import TYPE_CHECKING

from vega.backends.base import DatabaseBackend
from vega.config import MySQLConnectionDefinition, OracleConnectionDefinition
from vega.errors import DatabaseError

if TYPE_CHECKING:
    from vega.config import TableDefinition, VegaConfig


class BackendRegistry:
    """Lazily create one backend per database family for an operation."""

    def __init__(self, config: "VegaConfig") -> None:
        self._config = config
        self._mysql: DatabaseBackend | None = None
        self._oracle: DatabaseBackend | None = None

    def for_connection(self, connection_name: str) -> DatabaseBackend:
        definition = self._config.connections.get(connection_name)
        if definition is None:
            raise DatabaseError(
                f'Database connection "{connection_name}" is not configured.'
            )
        if isinstance(definition, OracleConnectionDefinition):
            if self._oracle is None:
                from vega.backends.oracle import OracleBackend

                self._oracle = OracleBackend(self._config)
            return self._oracle
        if isinstance(definition, MySQLConnectionDefinition):
            if self._mysql is None:
                from vega.backends.mysql import MySQLBackend

                self._mysql = MySQLBackend(self._config)
            return self._mysql
        raise DatabaseError(
            f'Database connection "{connection_name}" uses an unsupported connection type.'
        )

    def for_table(self, table: "TableDefinition") -> DatabaseBackend:
        """Dispatch using the table's final connection, never the toolbar alone."""
        return self.for_connection(table.connection)

    def dispose(self) -> None:
        for backend in (self._mysql, self._oracle):
            if backend is not None:
                backend.dispose()
        self._mysql = None
        self._oracle = None
