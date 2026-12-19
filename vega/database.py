"""SQLAlchemy database operations for Vega.

Every INSERT of one worksheet row runs in its own transaction. A full-table
DELETE for InsertAll runs in one transaction per table. Values (including all
DELETE and SELECT filter values) are bound through SQLAlchemy parameters and
are never concatenated into SQL text.
"""

from __future__ import annotations

from dataclasses import dataclass, replace
from typing import Any, Mapping, Sequence

from sqlalchemy import create_engine, inspect, text, types as sqltypes
from sqlalchemy.engine import Engine
from sqlalchemy.exc import SQLAlchemyError

from vega.config import (
    ColumnDefinition,
    DeleteCondition,
    OrderBy,
    TableDefinition,
    VegaConfig,
)
from vega.errors import DatabaseError, UnsafeStorageEngineError
from vega.filters import SqlFilter

_TRANSACTIONAL_MYSQL_ENGINES = frozenset({"innodb", "ndb", "ndbcluster"})


@dataclass(frozen=True)
class TableMetadata:
    """Database comments for one physical table."""

    table_comment: str | None
    column_comments: Mapping[str, str | None]


def _error_text(exc: BaseException) -> str:
    """Return a concise driver message without SQL parameters or credentials."""
    original = getattr(exc, "orig", None)
    text_value = str(original if original is not None else exc).strip()
    if not text_value:
        return type(exc).__name__
    return text_value.splitlines()[0].strip()


def _rowcount(result: Any) -> int:
    value = getattr(result, "rowcount", None)
    if value is None:
        return 0
    try:
        number = int(value)
    except (TypeError, ValueError):
        return 0
    return number if number >= 0 else 0


def _comment_text(value: Any) -> str | None:
    if value is None:
        return None
    if isinstance(value, (bytes, bytearray)):
        return bytes(value).decode("utf-8", errors="replace")
    if isinstance(value, str):
        return value
    return str(value)


def _database_column_type(raw_type: Any, table_id: str, field_name: str) -> tuple[str, dict[str, Any]]:
    """Map a reflected SQLAlchemy type to Vega's runtime column type model."""
    if isinstance(raw_type, sqltypes.Boolean):
        return "boolean", {}
    if isinstance(raw_type, sqltypes.Integer):
        return "integer", {}
    if isinstance(raw_type, sqltypes.Float):
        return "float", {}
    if isinstance(raw_type, sqltypes.Numeric):
        details: dict[str, Any] = {}
        precision = getattr(raw_type, "precision", None)
        scale = getattr(raw_type, "scale", None)
        if precision is not None:
            details["precision"] = int(precision)
            details["scale"] = int(scale) if scale is not None else 0
        return "decimal", details
    if isinstance(raw_type, sqltypes.DateTime):
        return "datetime", {}
    if isinstance(raw_type, sqltypes.Date):
        return "date", {}
    if isinstance(raw_type, sqltypes.Time):
        return "time", {}
    if isinstance(raw_type, sqltypes.String):
        details = {}
        length = getattr(raw_type, "length", None)
        if isinstance(length, int) and length > 0:
            details["max_length"] = length
        return "string", details
    if isinstance(raw_type, sqltypes.JSON):
        return "string", {}
    raise DatabaseError(
        f'Column "{field_name}" of table ID "{table_id}" uses unsupported database type '
        f'"{raw_type}".'
    )


def _column_from_database(
    raw_column: Mapping[str, Any],
    table_id: str,
    primary_key_names: frozenset[str] = frozenset(),
) -> ColumnDefinition:
    field_name = raw_column.get("name")
    if not isinstance(field_name, str) or not field_name:
        raise DatabaseError(
            f'Database schema for table ID "{table_id}" returned a column without a name.'
        )
    data_type, type_details = _database_column_type(
        raw_column.get("type"), table_id, field_name
    )
    comment = _comment_text(raw_column.get("comment"))
    return ColumnDefinition(
        column_id=field_name,
        field=field_name,
        data_type=data_type,
        comment=comment or field_name,
        # A worksheet block may include any subset of database columns. The
        # database itself enforces NOT NULL, defaults and auto-increment.
        required=False,
        nullable=bool(raw_column.get("nullable", True)),
        max_length=type_details.get("max_length"),
        precision=type_details.get("precision"),
        scale=type_details.get("scale"),
        primary_key=field_name in primary_key_names,
    )


class DatabaseService:
    """Owns lazily created SQLAlchemy engines and all database transactions."""

    def __init__(self, config: VegaConfig) -> None:
        self._config = config
        self._engines: dict[str, Engine] = {}

    # ------------------------------------------------------------------
    # Engine and SQL identifier helpers
    # ------------------------------------------------------------------

    def _get_engine(self, connection_name: str) -> Engine:
        cached = self._engines.get(connection_name)
        if cached is not None:
            return cached
        definition = self._config.connections.get(connection_name)
        if definition is None:
            raise DatabaseError(
                f'Database connection "{connection_name}" is not configured.'
            )
        try:
            engine = create_engine(
                definition.to_url(),
                pool_pre_ping=definition.pool_pre_ping,
                pool_recycle=definition.pool_recycle,
                echo=definition.echo,
            )
        except Exception as exc:
            raise DatabaseError(
                f'Could not create database connection "{connection_name}": {_error_text(exc)}'
            ) from exc
        self._engines[connection_name] = engine
        return engine

    def _engine_for(self, table: TableDefinition) -> Engine:
        return self._get_engine(table.connection)

    @staticmethod
    def _quote(engine: Engine, identifier: str) -> str:
        return engine.dialect.identifier_preparer.quote(identifier)

    def _qualified_table(self, engine: Engine, table: TableDefinition) -> str:
        table_name = self._quote(engine, table.name)
        if table.schema:
            return f"{self._quote(engine, table.schema)}.{table_name}"
        return table_name

    def load_table_schema(self, table: TableDefinition) -> TableDefinition:
        """Reflect the physical table and return a runtime table definition.

        This is called for every operation. Configuration only identifies a
        table (optionally with Fetch/Delete overrides); column names, types,
        nullability, lengths and comments always come from the live database.
        Table names are matched case-insensitively when no exact name exists.
        """
        engine = self._engine_for(table)
        try:
            with engine.connect() as connection:
                inspector = inspect(connection)
                schema = table.schema
                available_names = list(inspector.get_table_names(schema=schema))
                actual_name = table.name
                if actual_name not in available_names:
                    matches = [
                        name
                        for name in available_names
                        if name.casefold() == actual_name.casefold()
                    ]
                    if len(matches) == 1:
                        actual_name = matches[0]
                    elif not matches:
                        try:
                            view_names = list(inspector.get_view_names(schema=schema))
                        except (NotImplementedError, SQLAlchemyError):
                            view_names = []
                        view_matches = [
                            name
                            for name in view_names
                            if name.casefold() == actual_name.casefold()
                        ]
                        if len(view_matches) == 1:
                            actual_name = view_matches[0]
                        else:
                            location = (
                                f"{schema}.{table.name}" if schema else table.name
                            )
                            raise DatabaseError(
                                f'Table ID "{table.id}" targets database table "{location}" '
                                f'on connection "{table.connection}", but no such table was found.'
                            )
                    else:
                        raise DatabaseError(
                            f'Table ID "{table.id}" matches multiple database tables on '
                            f'connection "{table.connection}": {", ".join(sorted(matches))}.'
                        )

                raw_columns = inspector.get_columns(actual_name, schema=schema)
                try:
                    raw_comment = inspector.get_table_comment(actual_name, schema=schema)
                    table_comment = (
                        _comment_text(raw_comment.get("text"))
                        if isinstance(raw_comment, Mapping)
                        else None
                    )
                except (NotImplementedError, SQLAlchemyError):
                    table_comment = None
                try:
                    pk_info = inspector.get_pk_constraint(actual_name, schema=schema)
                    primary_key_names = [
                        str(name) for name in (pk_info.get("constrained_columns") or [])
                    ]
                except (NotImplementedError, SQLAlchemyError):
                    primary_key_names = []
        except DatabaseError:
            raise
        except SQLAlchemyError as exc:
            raise DatabaseError(
                f'Database schema could not be read for table ID "{table.id}" '
                f'(target "{table.qualified_name}"): {_error_text(exc)}'
            ) from exc

        primary_key_names_set = frozenset(primary_key_names)
        columns = tuple(
            _column_from_database(raw_column, table.id, primary_key_names_set)
            for raw_column in raw_columns
        )
        if not columns:
            raise DatabaseError(
                f'Database table "{actual_name}" for table ID "{table.id}" has no columns.'
            )

        columns_by_id = {column.column_id: column for column in columns}
        columns_by_field = {column.field: column for column in columns}
        fetch = table.fetch
        if fetch.column_ids:
            for column_id in fetch.column_ids:
                if column_id not in columns_by_id:
                    raise DatabaseError(
                        f'Fetch configuration for table ID "{table.id}" references '
                        f'unknown ColumnID "{column_id}". Available columns: '
                        f'{", ".join(columns_by_id)}.'
                    )
        else:
            fetch = replace(
                fetch, column_ids=tuple(column.column_id for column in columns)
            )
        for term in fetch.order_by:
            if term.field not in columns_by_field:
                raise DatabaseError(
                    f'Fetch order_by field "{term.field}" does not exist on table ID '
                    f'"{table.id}" (physical table "{actual_name}").'
                )
        if not fetch.order_by and primary_key_names:
            pk_order = tuple(
                OrderBy(field=columns_by_field[name].field)
                for name in primary_key_names
                if name in columns_by_field
            )
            if pk_order:
                fetch = replace(fetch, order_by=pk_order)

        delete_conditions = table.delete_conditions
        if not delete_conditions and len(primary_key_names) == 1:
            pk_column = columns_by_field.get(primary_key_names[0])
            if pk_column is not None:
                # Safe default: delete only rows whose primary key values are
                # listed in the worksheet block. Never issue an unconditional
                # DELETE by accident.
                delete_conditions = (
                    DeleteCondition(source="sheet", column_id=pk_column.column_id),
                )

        return replace(
            table,
            name=actual_name,
            columns=columns,
            fetch=fetch,
            table_comment=table_comment or actual_name,
            delete_conditions=delete_conditions,
        )

    def _where_sql(
        self,
        engine: Engine,
        filters: Sequence[SqlFilter],
        params: dict[str, Any],
        prefix: str,
    ) -> str:
        """Build an ANDed WHERE expression using only bound values."""
        if not filters:
            return ""
        parts: list[str] = []
        for index, item in enumerate(filters):
            field_sql = self._quote(engine, item.field)
            operator = item.operator
            if operator == "is_null":
                parts.append(f"{field_sql} IS NULL")
                continue
            if operator == "is_not_null":
                parts.append(f"{field_sql} IS NOT NULL")
                continue
            if operator in ("=", "!=", "<", "<=", ">", ">=", "like", "not_like"):
                sql_operator = {
                    "=": "=",
                    "!=": "!=",
                    "<": "<",
                    "<=": "<=",
                    ">": ">",
                    ">=": ">=",
                    "like": "LIKE",
                    "not_like": "NOT LIKE",
                }[operator]
                key = f"{prefix}_{index}"
                parts.append(f"{field_sql} {sql_operator} :{key}")
                params[key] = item.value
                continue
            if operator in ("in", "not_in"):
                values = tuple(item.value) if isinstance(item.value, (list, tuple)) else ()
                if not values:
                    raise DatabaseError(
                        f'Refusing to build operator "{operator}" for field "{item.field}" with an empty value list.'
                    )
                keys: list[str] = []
                for value_index, value in enumerate(values):
                    key = f"{prefix}_{index}_{value_index}"
                    params[key] = value
                    keys.append(f":{key}")
                keyword = "IN" if operator == "in" else "NOT IN"
                parts.append(f"{field_sql} {keyword} ({', '.join(keys)})")
                continue
            raise DatabaseError(
                f'Unsupported filter operator "{operator}" for field "{item.field}".'
            )
        return " AND ".join(parts)

    # ------------------------------------------------------------------
    # Read operations
    # ------------------------------------------------------------------

    def fetch_rows(
        self,
        table: TableDefinition,
        columns: Sequence[ColumnDefinition],
        filters: Sequence[SqlFilter],
        order_by: Sequence[OrderBy],
        limit: int,
    ) -> list[list[Any]]:
        """Run the configured SELECT and return rows as lists in output-column order."""
        engine = self._engine_for(table)
        if not columns:
            raise DatabaseError(
                f'Fetch for table ID "{table.id}" has no output columns.'
            )
        if isinstance(limit, bool) or not isinstance(limit, int) or limit < 0:
            raise DatabaseError(
                f'Fetch for table ID "{table.id}" has an invalid row limit.'
            )

        select_parts = [
            f"{self._quote(engine, column.field)} AS "
            f"{self._quote(engine, f'_vega_col_{index}')}"
            for index, column in enumerate(columns)
        ]
        params: dict[str, Any] = {}
        sql = (
            "SELECT "
            + ", ".join(select_parts)
            + " FROM "
            + self._qualified_table(engine, table)
        )
        where_sql = self._where_sql(engine, filters, params, "fetch")
        if where_sql:
            sql += " WHERE " + where_sql
        if order_by:
            order_parts = [
                f"{self._quote(engine, term.field)} {'DESC' if term.descending else 'ASC'}"
                for term in order_by
            ]
            sql += " ORDER BY " + ", ".join(order_parts)
        # limit has already been validated as a non-negative integer; no cell
        # value is ever interpolated as SQL text.
        sql += f" LIMIT {limit}"

        try:
            with engine.connect() as connection:
                result = connection.execute(text(sql), params)
                return [list(row) for row in result.all()]
        except SQLAlchemyError as exc:
            raise DatabaseError(
                f'Database query failed for table ID "{table.id}" '
                f'(target "{table.qualified_name}"): {_error_text(exc)}'
            ) from exc

    def fetch_table_metadata(self, table: TableDefinition) -> TableMetadata:
        """Read table and column comments from SQLAlchemy's inspector."""
        engine = self._engine_for(table)
        try:
            with engine.connect() as connection:
                inspector = inspect(connection)
                table_comment: str | None = None
                try:
                    raw_table_comment = inspector.get_table_comment(
                        table.name, schema=table.schema
                    )
                    if isinstance(raw_table_comment, Mapping):
                        table_comment = _comment_text(raw_table_comment.get("text"))
                except NotImplementedError:
                    table_comment = None
                raw_columns = inspector.get_columns(table.name, schema=table.schema)
        except SQLAlchemyError as exc:
            raise DatabaseError(
                f'Database metadata could not be read for table ID "{table.id}" '
                f'(target "{table.qualified_name}"): {_error_text(exc)}'
            ) from exc

        column_comments: dict[str, str | None] = {}
        for raw_column in raw_columns:
            name = raw_column.get("name")
            if isinstance(name, str):
                column_comments[name] = _comment_text(raw_column.get("comment"))
        return TableMetadata(
            table_comment=table_comment,
            column_comments=column_comments,
        )

    def ensure_transactional_engine(self, table: TableDefinition) -> None:
        """Refuse MySQL tables whose storage engine cannot honour transactions."""
        engine = self._engine_for(table)
        dialect = engine.dialect.name.lower()
        if dialect not in ("mysql", "mariadb"):
            # Other SQLAlchemy backends are assumed to provide transactions;
            # Vega's first-release transactional guarantee is MySQL-focused.
            return
        params: dict[str, Any] = {"table_name": table.name}
        if table.schema:
            sql = (
                "SELECT ENGINE FROM information_schema.TABLES "
                "WHERE TABLE_SCHEMA = :schema_name AND TABLE_NAME = :table_name"
            )
            params["schema_name"] = table.schema
        else:
            sql = (
                "SELECT ENGINE FROM information_schema.TABLES "
                "WHERE TABLE_SCHEMA = DATABASE() AND TABLE_NAME = :table_name"
            )
        try:
            with engine.connect() as connection:
                row = connection.execute(text(sql), params).first()
        except SQLAlchemyError as exc:
            raise DatabaseError(
                f'Could not verify the storage engine for table ID "{table.id}" '
                f'(target "{table.qualified_name}"): {_error_text(exc)}'
            ) from exc
        if row is None:
            raise DatabaseError(
                f'Table ID "{table.id}" targets "{table.qualified_name}", but that table was not found.'
            )
        storage_engine = _comment_text(row[0])
        if not storage_engine or storage_engine.lower() not in _TRANSACTIONAL_MYSQL_ENGINES:
            shown_engine = storage_engine or "unknown"
            raise UnsafeStorageEngineError(
                f'Table ID "{table.id}" targets "{table.qualified_name}", which uses the '
                f'non-transactional storage engine "{shown_engine}". Vega refuses this '
                "operation because DELETE and per-row INSERT must be transactional. "
                "Use a transactional engine such as InnoDB."
            )

    def count_rows(self, table: TableDefinition) -> int:
        """Return the total number of rows in a physical table."""
        engine = self._engine_for(table)
        sql = f"SELECT COUNT(*) AS _vega_count FROM {self._qualified_table(engine, table)}"
        try:
            with engine.connect() as connection:
                value = connection.execute(text(sql)).scalar_one()
                return int(value)
        except SQLAlchemyError as exc:
            raise DatabaseError(
                f'Could not count existing rows for table ID "{table.id}" '
                f'(target "{table.qualified_name}"): {_error_text(exc)}'
            ) from exc

    def count_matching(
        self, table: TableDefinition, filters: Sequence[SqlFilter]
    ) -> int:
        """Count rows matched by a conditional Delete."""
        if not filters:
            raise DatabaseError(
                f'Refusing to count matches for table ID "{table.id}" without a delete condition.'
            )
        engine = self._engine_for(table)
        params: dict[str, Any] = {}
        where_sql = self._where_sql(engine, filters, params, "count")
        sql = (
            f"SELECT COUNT(*) AS _vega_count FROM {self._qualified_table(engine, table)} "
            f"WHERE {where_sql}"
        )
        try:
            with engine.connect() as connection:
                value = connection.execute(text(sql), params).scalar_one()
                return int(value)
        except SQLAlchemyError as exc:
            raise DatabaseError(
                f'Could not count matching records for table ID "{table.id}" '
                f'(target "{table.qualified_name}"): {_error_text(exc)}'
            ) from exc

    # ------------------------------------------------------------------
    # Write operations
    # ------------------------------------------------------------------

    def insert_row(
        self,
        table: TableDefinition,
        columns: Sequence[ColumnDefinition],
        values: Mapping[str, Any],
    ) -> None:
        """INSERT one worksheet row in its own committed transaction."""
        if not columns:
            raise DatabaseError(
                f'Cannot insert into table ID "{table.id}" without any mapped columns.'
            )
        engine = self._engine_for(table)
        column_parts: list[str] = []
        value_parts: list[str] = []
        params: dict[str, Any] = {}
        for index, column in enumerate(columns):
            if column.field not in values:
                raise DatabaseError(
                    f'Internal value mapping error for table ID "{table.id}": '
                    f'field "{column.field}" is missing.'
                )
            column_parts.append(self._quote(engine, column.field))
            key = f"value_{index}"
            value_parts.append(f":{key}")
            params[key] = values[column.field]
        sql = (
            f"INSERT INTO {self._qualified_table(engine, table)} "
            f"({', '.join(column_parts)}) VALUES ({', '.join(value_parts)})"
        )
        try:
            with engine.begin() as connection:
                connection.execute(text(sql), params)
        except SQLAlchemyError as exc:
            raise DatabaseError(
                f'Database INSERT failed for table ID "{table.id}" '
                f'(target "{table.qualified_name}"): {_error_text(exc)}'
            ) from exc

    def delete_all(self, table: TableDefinition) -> int:
        """DELETE every row of one table in one committed transaction (no WHERE)."""
        engine = self._engine_for(table)
        sql = f"DELETE FROM {self._qualified_table(engine, table)}"
        try:
            with engine.begin() as connection:
                result = connection.execute(text(sql))
                return _rowcount(result)
        except SQLAlchemyError as exc:
            raise DatabaseError(
                f'Full-table DELETE failed and was rolled back for table ID "{table.id}" '
                f'(target "{table.qualified_name}"): {_error_text(exc)}'
            ) from exc

    def delete_matching(
        self, table: TableDefinition, filters: Sequence[SqlFilter]
    ) -> int:
        """DELETE condition-matched rows of one table in one committed transaction."""
        if not filters:
            raise DatabaseError(
                f'Refusing an unconditional DELETE for table ID "{table.id}". '
                "A delete condition is required."
            )
        engine = self._engine_for(table)
        params: dict[str, Any] = {}
        where_sql = self._where_sql(engine, filters, params, "delete")
        sql = (
            f"DELETE FROM {self._qualified_table(engine, table)} WHERE {where_sql}"
        )
        try:
            with engine.begin() as connection:
                result = connection.execute(text(sql), params)
                return _rowcount(result)
        except SQLAlchemyError as exc:
            raise DatabaseError(
                f'Conditional DELETE failed and was rolled back for table ID "{table.id}" '
                f'(target "{table.qualified_name}"): {_error_text(exc)}'
            ) from exc

    def dispose(self) -> None:
        """Close pooled database connections held by this service."""
        for engine in self._engines.values():
            try:
                engine.dispose()
            except Exception:
                # Disposal is best effort and must not hide the operation result.
                pass
        self._engines.clear()
