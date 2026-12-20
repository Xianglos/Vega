"""Oracle 19c+ backend for Vega.

This module is deliberately independent of the MySQL service in
``vega.database``. It owns Oracle connection creation, dictionary reflection,
type conversion, SQL generation and transactions. The shared operation modules
only provide Excel/UI orchestration and call this backend through the common
contract in ``vega.backends.base``.
"""

from __future__ import annotations

import json
import math
import re
from dataclasses import dataclass, replace
from datetime import date, datetime, time, timezone
from decimal import Decimal, InvalidOperation, localcontext
from typing import Any, Iterable, Mapping, Sequence

from sqlalchemy import create_engine, event, text
from sqlalchemy.engine import URL, Engine
from sqlalchemy.exc import SQLAlchemyError

from vega.backends.base import DatabaseBackend, TableMetadata
from vega.block_layout import RawDataRow, TableBlock
from vega.config import (
    ColumnDefinition,
    FilterCondition,
    OrderBy,
    OracleConnectionDefinition,
    TableDefinition,
    VegaConfig,
    normalize_data_type,
)
from vega.errors import (
    ColumnMappingError,
    ConfigError,
    DatabaseError,
    ValueConversionError,
)
from vega.filters import SqlFilter
from vega.mapping import BoundColumn, PreparedRow, ResolvedBlock
from vega.values import format_value, is_empty_cell, type_label


class _BadValue(Exception):
    """Internal Oracle conversion error whose text is user-readable."""


@dataclass(frozen=True)
class _OracleTZParameter:
    """An ISO timestamp with offset that must be bound with TO_TIMESTAMP_TZ.

    python-oracledb ignores a datetime object's tzinfo when binding and sends
    only its wall-clock fields. Binding TIMESTAMP WITH TIME ZONE through an
    explicit Oracle conversion keeps the original offset intact.
    """

    text: str

    def __str__(self) -> str:
        return self.text


_FIXED_DECIMAL_PATTERN = re.compile(r"^[+-]?(?:\d+(?:\.\d*)?|\.\d+)$")
_INTEGER_PATTERN = re.compile(r"^[+-]?\d+$")
_ORACLE_CHAR_TYPES = frozenset({"VARCHAR2", "NVARCHAR2", "CHAR", "NCHAR"})
_ORACLE_LOB_STRING_TYPES = frozenset({"CLOB", "NCLOB", "LONG"})
_ORACLE_UNSUPPORTED_TYPES = frozenset(
    {
        "BLOB",
        "RAW",
        "ROWID",
        "UROWID",
        "BFILE",
        "INTERVAL",
        "INTERVAL DAY TO SECOND",
        "INTERVAL YEAR TO MONTH",
        "VECTOR",
        "XMLTYPE",
    }
)
_ORACLE_IN_LIMIT = 1000
_TSTZ_BIND_FORMAT = "YYYY-MM-DD HH24:MI:SS.FF6TZH:TZM"


def _plain_decimal(value: Decimal) -> str:
    rendered = format(value, "f")
    if "." in rendered:
        rendered = rendered.rstrip("0").rstrip(".")
    if rendered in ("", "-0"):
        return "0"
    return rendered


def _bad_value(value: Any, data_type: str, detail: str | None = None) -> _BadValue:
    message = f"value {format_value(value)} cannot be converted to {type_label(data_type)}."
    if detail:
        message = f"{message} {detail}"
    return _BadValue(message)


def _maybe_int(value: Any) -> int | None:
    if value is None:
        return None
    if isinstance(value, bool):
        return int(value)
    if isinstance(value, float) and value.is_integer():
        return int(value)
    return int(value)


def _row_value(row: Mapping[str, Any], key: str) -> Any:
    """Read a dictionary-view label regardless of DBAPI key casing."""
    for candidate in (key, key.upper(), key.lower()):
        if candidate in row:
            return row[candidate]
    return None


def _error_text(exc: BaseException) -> str:
    original = getattr(exc, "orig", None)
    value = str(original if original is not None else exc).strip()
    if not value:
        return type(exc).__name__
    return value.splitlines()[0].strip()


def _rowcount(result: Any) -> int:
    value = getattr(result, "rowcount", None)
    try:
        number = int(value)
    except (TypeError, ValueError):
        return 0
    return number if number >= 0 else 0


def _initialize_oracle_session(dbapi_connection: Any, connection_record: Any) -> None:
    """Make time-zone and text comparisons deterministic for every pool member."""
    del connection_record
    cursor = dbapi_connection.cursor()
    try:
        # TIMESTAMP WITH LOCAL TIME ZONE is normalized by the session time zone.
        # Vega exposes/stores that type as UTC so a workbook never depends on the
        # Windows client's local zone.
        cursor.execute("ALTER SESSION SET TIME_ZONE = '+00:00'")
        cursor.execute("ALTER SESSION SET NLS_COMP = 'BINARY'")
        cursor.execute("ALTER SESSION SET NLS_SORT = 'BINARY'")
    finally:
        cursor.close()


def _oracle_type_info(row: Mapping[str, Any], table_id: str) -> dict[str, Any]:
    """Map one ALL_TAB_COLUMNS dictionary row to Vega's runtime type metadata."""
    raw_type = str(_row_value(row, "DATA_TYPE") or "").strip().upper()
    precision = _maybe_int(_row_value(row, "DATA_PRECISION"))
    scale = _maybe_int(_row_value(row, "DATA_SCALE"))
    char_length = _maybe_int(_row_value(row, "CHAR_LENGTH"))
    data_length = _maybe_int(_row_value(row, "DATA_LENGTH"))
    char_used = str(_row_value(row, "CHAR_USED") or "").strip().upper()
    common: dict[str, Any] = {"database_type": raw_type}

    if raw_type == "NUMBER":
        # NUMBER has no fixed maximum for either precision or scale unless the
        # dictionary row provides them. Do not use SQLAlchemy's inheritance
        # order here: Oracle NUMBER is both Numeric and Integer in SQLAlchemy.
        if precision is None and scale is None:
            return {**common, "data_type": "decimal"}
        if scale == 0 and precision is not None:
            return {
                **common,
                "data_type": "integer",
                "precision": precision,
                "scale": 0,
            }
        if scale is None:
            # NUMBER(p) is NUMBER(p, 0). Keep it integer as Oracle does.
            return {
                **common,
                "data_type": "integer",
                "precision": precision,
                "scale": 0,
            }
        return {
            **common,
            "data_type": "decimal",
            "precision": precision,
            "scale": scale,
        }
    if raw_type in ("FLOAT", "REAL", "DOUBLE PRECISION", "BINARY_FLOAT", "BINARY_DOUBLE"):
        return {**common, "data_type": "float"}
    if raw_type == "DATE":
        return {**common, "data_type": "datetime", "timestamp_precision": 0}
    if raw_type.startswith("TIMESTAMP"):
        timezone_mode = None
        if "WITH LOCAL TIME ZONE" in raw_type:
            timezone_mode = "local"
        elif "WITH TIME ZONE" in raw_type:
            timezone_mode = "aware"
        match = re.search(r"TIMESTAMP\s*\((\d+)\)", raw_type)
        timestamp_precision = int(match.group(1)) if match else None
        return {
            **common,
            "data_type": "datetime",
            "timezone_mode": timezone_mode,
            "timestamp_precision": timestamp_precision,
        }
    if raw_type in _ORACLE_CHAR_TYPES:
        if char_used == "B" and data_length is not None:
            length = data_length
            length_unit = "byte"
        else:
            length = char_length if char_length is not None else data_length
            length_unit = "char"
        return {
            **common,
            "data_type": "string",
            "max_length": length if length and length > 0 else None,
            "length_unit": length_unit,
        }
    if raw_type in _ORACLE_LOB_STRING_TYPES:
        return {**common, "data_type": "string"}
    if raw_type == "JSON":
        return {**common, "data_type": "string"}
    if raw_type == "BOOLEAN":
        return {**common, "data_type": "boolean"}

    shown_type = raw_type or "UNKNOWN"
    if raw_type in _ORACLE_UNSUPPORTED_TYPES or raw_type.startswith("INTERVAL"):
        reason = f'Oracle type "{shown_type}" is not supported by Vega'
    else:
        reason = f'Oracle type "{shown_type}" is not recognized by Vega'
    return {
        **common,
        "data_type": "unsupported",
        "database_type": shown_type,
        "writable": False,
        "write_restriction_reason": reason,
    }


class OracleBackend(DatabaseBackend):
    """All Oracle-specific database behavior, isolated from the MySQL backend."""

    fetch_as_text = True

    def __init__(self, config: VegaConfig) -> None:
        self._config = config
        self._engines: dict[str, Engine] = {}

    # ------------------------------------------------------------------
    # Engine and Oracle SQL identifier helpers
    # ------------------------------------------------------------------

    def _get_engine(self, connection_name: str) -> Engine:
        cached = self._engines.get(connection_name)
        if cached is not None:
            return cached
        definition = self._config.connections.get(connection_name)
        if not isinstance(definition, OracleConnectionDefinition):
            raise DatabaseError(
                f'Database connection "{connection_name}" is not an Oracle connection.'
            )
        # Keep credentials in connect_args rather than in the URL. Only the
        # service name and the plain host/port go into the URL object.
        url = URL.create(
            "oracle+oracledb",
            host=definition.host,
            port=definition.port,
            query={"service_name": definition.service_name},
        )
        connect_args: dict[str, Any] = {}
        if definition.user is not None:
            connect_args["user"] = definition.user
        if definition.password is not None:
            connect_args["password"] = definition.password
        try:
            engine = create_engine(
                url,
                connect_args=connect_args,
                pool_pre_ping=definition.pool_pre_ping,
                pool_recycle=definition.pool_recycle,
                echo=definition.echo,
            )
            event.listen(engine, "connect", _initialize_oracle_session)
        except Exception as exc:
            raise DatabaseError(
                f'Could not create Oracle connection "{connection_name}": '
                f"{_error_text(exc)}. Install Vega's oracledb dependency and verify "
                "host, port and service_name."
            ) from exc
        self._engines[connection_name] = engine
        return engine

    def _engine_for(self, table: TableDefinition) -> Engine:
        return self._get_engine(table.connection)

    @staticmethod
    def _quote(identifier: str) -> str:
        """Always quote Oracle identifiers so quoted lowercase names survive."""
        return '"' + identifier.replace('"', '""') + '"'

    def _qualified_table(self, table: TableDefinition) -> str:
        name = self._quote(table.name)
        if table.schema:
            return f"{self._quote(table.schema)}.{name}"
        return name

    # ------------------------------------------------------------------
    # Reflection (Oracle dictionary views, never the MySQL queries)
    # ------------------------------------------------------------------

    def _resolve_object(
        self, connection: Any, table: TableDefinition
    ) -> tuple[str, str, str]:
        if table.schema is None:
            sql = text(
                "SELECT OWNER, OBJECT_NAME, OBJECT_TYPE FROM ALL_OBJECTS "
                "WHERE OBJECT_TYPE IN ('TABLE', 'VIEW', 'MATERIALIZED VIEW') "
                "AND OWNER = SYS_CONTEXT('USERENV', 'CURRENT_SCHEMA') "
                "AND UPPER(OBJECT_NAME) = UPPER(:object_name)"
            )
            parameters: dict[str, Any] = {"object_name": table.name}
        else:
            sql = text(
                "SELECT OWNER, OBJECT_NAME, OBJECT_TYPE FROM ALL_OBJECTS "
                "WHERE OBJECT_TYPE IN ('TABLE', 'VIEW', 'MATERIALIZED VIEW') "
                "AND UPPER(OWNER) = UPPER(:owner_name) "
                "AND UPPER(OBJECT_NAME) = UPPER(:object_name)"
            )
            parameters = {"owner_name": table.schema, "object_name": table.name}
        rows = list(connection.execute(sql, parameters).mappings())
        exact = [
            row
            for row in rows
            if str(_row_value(row, "OBJECT_NAME")) == table.name
            and (table.schema is None or str(_row_value(row, "OWNER")) == table.schema)
        ]
        if len(exact) == 1:
            row = exact[0]
            return (
                str(_row_value(row, "OWNER")),
                str(_row_value(row, "OBJECT_NAME")),
                str(_row_value(row, "OBJECT_TYPE")),
            )
        if len(rows) == 1:
            row = rows[0]
            return (
                str(_row_value(row, "OWNER")),
                str(_row_value(row, "OBJECT_NAME")),
                str(_row_value(row, "OBJECT_TYPE")),
            )
        if len(rows) > 1:
            names = ", ".join(
                sorted(
                    f'{_row_value(row, "OWNER")}.{_row_value(row, "OBJECT_NAME")}'
                    for row in rows
                )
            )
            location = f"{table.schema}.{table.name}" if table.schema else table.name
            raise DatabaseError(
                f'Table ID "{table.id}" targets "{location}" on connection '
                f'"{table.connection}", but multiple case-sensitive Oracle objects '
                f"match that name: {names}. Use the exact object name or schema.table."
            )

        # A synonym can hide the real owner. The first release deliberately asks
        # for the real owner/name instead of silently reflecting a different
        # object type. Give a specific error instead of a generic "not found".
        if table.schema is None:
            synonym_sql = text(
                "SELECT SYNONYM_NAME FROM ALL_SYNONYMS "
                "WHERE (OWNER = SYS_CONTEXT('USERENV', 'CURRENT_SCHEMA') OR OWNER = 'PUBLIC') "
                "AND UPPER(SYNONYM_NAME) = UPPER(:object_name)"
            )
            synonym_params: dict[str, Any] = {"object_name": table.name}
        else:
            synonym_sql = text(
                "SELECT SYNONYM_NAME FROM ALL_SYNONYMS "
                "WHERE UPPER(OWNER) = UPPER(:owner_name) "
                "AND UPPER(SYNONYM_NAME) = UPPER(:object_name)"
            )
            synonym_params = {"owner_name": table.schema, "object_name": table.name}
        synonyms = list(connection.execute(synonym_sql, synonym_params).scalars())
        if synonyms:
            location = f"{table.schema}.{table.name}" if table.schema else table.name
            raise DatabaseError(
                f'Table ID "{table.id}" targets Oracle object "{location}" on '
                f'connection "{table.connection}", but only a synonym is visible. '
                "Vega does not reflect through synonyms; configure schema.table "
                "for the real owner and grant direct object privileges."
            )
        location = f"{table.schema}.{table.name}" if table.schema else table.name
        raise DatabaseError(
            f'Table ID "{table.id}" targets database table "{location}" on '
            f'connection "{table.connection}", but no such Oracle table or view was found.'
        )

    def _read_columns(
        self, connection: Any, owner: str, object_name: str
    ) -> list[Mapping[str, Any]]:
        # HIDDEN_COLUMN and VIRTUAL_COLUMN belong to ALL_TAB_COLS, not to the
        # reduced ALL_TAB_COLUMNS view. ALL_TAB_COLS includes hidden columns,
        # so keep the HIDDEN_COLUMN filter here.
        sql = text(
            "SELECT c.COLUMN_NAME, c.DATA_TYPE, c.DATA_LENGTH, c.CHAR_LENGTH, "
            "c.CHAR_USED, c.DATA_PRECISION, c.DATA_SCALE, c.NULLABLE, "
            "c.VIRTUAL_COLUMN, cc.COMMENTS, i.GENERATION_TYPE AS IDENTITY_GENERATION "
            "FROM ALL_TAB_COLS c "
            "LEFT JOIN ALL_COL_COMMENTS cc ON cc.OWNER = c.OWNER "
            "AND cc.TABLE_NAME = c.TABLE_NAME AND cc.COLUMN_NAME = c.COLUMN_NAME "
            "LEFT JOIN ALL_TAB_IDENTITY_COLS i ON i.OWNER = c.OWNER "
            "AND i.TABLE_NAME = c.TABLE_NAME AND i.COLUMN_NAME = c.COLUMN_NAME "
            "WHERE c.OWNER = :owner_name AND c.TABLE_NAME = :object_name "
            "AND c.HIDDEN_COLUMN = 'NO' ORDER BY c.COLUMN_ID"
        )
        return list(
            connection.execute(
                sql, {"owner_name": owner, "object_name": object_name}
            ).mappings()
        )

    def _read_table_comment(
        self, connection: Any, owner: str, object_name: str
    ) -> str | None:
        sql = text(
            "SELECT COMMENTS FROM ALL_TAB_COMMENTS "
            "WHERE OWNER = :owner_name AND TABLE_NAME = :object_name"
        )
        value = connection.execute(
            sql, {"owner_name": owner, "object_name": object_name}
        ).scalar_one_or_none()
        if value is None:
            return None
        if isinstance(value, (bytes, bytearray)):
            return bytes(value).decode("utf-8", errors="replace")
        return str(value)

    def _read_primary_key(
        self, connection: Any, owner: str, object_name: str
    ) -> list[str]:
        sql = text(
            "SELECT cc.COLUMN_NAME FROM ALL_CONSTRAINTS con "
            "JOIN ALL_CONS_COLUMNS cc ON cc.OWNER = con.OWNER "
            "AND cc.CONSTRAINT_NAME = con.CONSTRAINT_NAME "
            "AND cc.TABLE_NAME = con.TABLE_NAME "
            "WHERE con.OWNER = :owner_name AND con.TABLE_NAME = :object_name "
            "AND con.CONSTRAINT_TYPE = 'P' ORDER BY cc.POSITION"
        )
        return [
            str(name)
            for name in connection.execute(
                sql, {"owner_name": owner, "object_name": object_name}
            ).scalars()
        ]

    def _column_from_dictionary(
        self,
        raw_column: Mapping[str, Any],
        table_id: str,
        primary_key_names: frozenset[str],
    ) -> ColumnDefinition:
        field_name = _row_value(raw_column, "COLUMN_NAME")
        if not isinstance(field_name, str) or not field_name:
            raise DatabaseError(
                f'Database schema for table ID "{table_id}" returned a column without a name.'
            )
        details = _oracle_type_info(raw_column, table_id)
        computed = str(_row_value(raw_column, "VIRTUAL_COLUMN") or "").upper() == "YES"
        identity_generation_raw = _row_value(raw_column, "IDENTITY_GENERATION")
        identity_generation = (
            str(identity_generation_raw).strip().upper()
            if identity_generation_raw is not None
            else None
        )
        writable = bool(details.pop("writable", True))
        restriction = details.pop("write_restriction_reason", None)
        if computed:
            writable = False
            restriction = (
                "it is a virtual/computed column, and Oracle does not allow "
                "explicit INSERT into it"
            )
        elif identity_generation == "ALWAYS":
            writable = False
            restriction = (
                "it is GENERATED ALWAYS AS IDENTITY, and Oracle does not allow "
                "explicit INSERT into it"
            )
        elif identity_generation:
            # GENERATED BY DEFAULT (and BY DEFAULT ON NULL) allows explicit input.
            writable = True
            restriction = None

        comment_value = _row_value(raw_column, "COMMENTS")
        if isinstance(comment_value, (bytes, bytearray)):
            comment = bytes(comment_value).decode("utf-8", errors="replace")
        else:
            comment = str(comment_value) if comment_value is not None else ""
        return ColumnDefinition(
            column_id=field_name,
            field=field_name,
            data_type=details["data_type"],
            comment=comment or field_name,
            required=False,
            nullable=str(_row_value(raw_column, "NULLABLE") or "N").upper() == "Y",
            max_length=details.get("max_length"),
            precision=details.get("precision"),
            scale=details.get("scale"),
            primary_key=field_name in primary_key_names,
            database_type=details.get("database_type"),
            timezone_mode=details.get("timezone_mode"),
            length_unit=details.get("length_unit"),
            timestamp_precision=details.get("timestamp_precision"),
            computed=computed,
            identity_generation=identity_generation,
            writable=writable,
            write_restriction_reason=restriction,
        )

    def load_table_schema(self, table: TableDefinition) -> TableDefinition:
        engine = self._engine_for(table)
        try:
            with engine.connect() as connection:
                owner, object_name, _object_type = self._resolve_object(connection, table)
                raw_columns = self._read_columns(connection, owner, object_name)
                table_comment = self._read_table_comment(connection, owner, object_name)
                primary_key_names = self._read_primary_key(connection, owner, object_name)
        except DatabaseError:
            raise
        except SQLAlchemyError as exc:
            raise DatabaseError(
                f'Database schema could not be read for table ID "{table.id}" '
                f'(target "{table.qualified_name}"): {_error_text(exc)}'
            ) from exc

        pk_set = frozenset(primary_key_names)
        columns = tuple(
            self._column_from_dictionary(raw_column, table.id, pk_set)
            for raw_column in raw_columns
        )
        if not columns:
            raise DatabaseError(
                f'Database table "{object_name}" for table ID "{table.id}" has no visible columns.'
            )

        actual_schema = owner if table.schema is not None else None
        runtime_table = replace(
            table,
            name=object_name,
            schema=actual_schema,
            columns=columns,
            table_comment=table_comment or table.table_comment or object_name,
            identifier_case_insensitive=True,
        )
        columns_by_id = {column.column_id: column for column in columns}
        columns_by_field = {column.field: column for column in columns}

        fetch = table.fetch
        skipped_fetch_columns: tuple[str, ...] = ()
        if fetch.column_ids:
            actual_ids: list[str] = []
            try:
                for column_id in fetch.column_ids:
                    column = runtime_table.column_for_id(column_id)
                    if column is None:
                        raise DatabaseError(
                            f'Fetch configuration for table ID "{table.id}" references '
                            f'unknown ColumnID "{column_id}". Available columns: '
                            f'{", ".join(columns_by_id)}.'
                        )
                    actual_ids.append(column.column_id)
            except ConfigError as exc:
                raise DatabaseError(str(exc)) from exc
            fetch = replace(fetch, column_ids=tuple(actual_ids))
        else:
            supported_columns = tuple(
                column for column in columns if column.data_type != "unsupported"
            )
            skipped_fetch_columns = tuple(
                column.column_id
                for column in columns
                if column.data_type == "unsupported"
            )
            if not supported_columns:
                raise DatabaseError(
                    f'Table ID "{table.id}" has no Oracle columns with types supported '
                    "by Vega Fetch. Configure fetch.columns explicitly or use another table."
                )
            fetch = replace(
                fetch,
                column_ids=tuple(column.column_id for column in supported_columns),
            )

        normalized_order: list[OrderBy] = []
        try:
            for term in fetch.order_by:
                column = runtime_table.column_for_field(term.field)
                if column is None:
                    raise DatabaseError(
                        f'Fetch order_by field "{term.field}" does not exist on table ID '
                        f'"{table.id}" (physical table "{object_name}").'
                    )
                normalized_order.append(
                    OrderBy(field=column.field, descending=term.descending)
                )
        except ConfigError as exc:
            raise DatabaseError(str(exc)) from exc
        if normalized_order:
            fetch = replace(fetch, order_by=tuple(normalized_order))
        elif primary_key_names:
            pk_order: list[OrderBy] = []
            for name in primary_key_names:
                column = columns_by_field.get(name)
                if column is not None:
                    pk_order.append(OrderBy(field=column.field))
            if pk_order:
                fetch = replace(fetch, order_by=tuple(pk_order))

        delete_conditions = table.delete_conditions
        if not delete_conditions and len(primary_key_names) == 1:
            pk_column = columns_by_field.get(primary_key_names[0])
            if pk_column is not None:
                from vega.config import DeleteCondition

                delete_conditions = (
                    DeleteCondition(source="sheet", column_id=pk_column.column_id),
                )

        return replace(
            runtime_table,
            fetch=fetch,
            delete_conditions=delete_conditions,
            fetch_skipped_columns=skipped_fetch_columns,
        )

    # ------------------------------------------------------------------
    # Oracle-specific value conversion
    # ------------------------------------------------------------------

    @staticmethod
    def _to_decimal(value: Any) -> Decimal:
        if isinstance(value, bool):
            raise _bad_value(value, "decimal")
        if isinstance(value, Decimal):
            number = value
        elif isinstance(value, int):
            number = Decimal(value)
        elif isinstance(value, float):
            if not math.isfinite(value):
                raise _bad_value(value, "decimal")
            number = Decimal(str(value))
        elif isinstance(value, str):
            text_value = value.strip()
            if not text_value or not _FIXED_DECIMAL_PATTERN.fullmatch(text_value):
                raise _bad_value(
                    value,
                    "decimal",
                    "Use a plain decimal number without a thousands separator or exponent.",
                )
            try:
                number = Decimal(text_value)
            except InvalidOperation as exc:
                raise _bad_value(value, "decimal") from exc
        else:
            raise _bad_value(value, "decimal")
        if not number.is_finite():
            raise _bad_value(value, "decimal")
        return number

    @staticmethod
    def _validate_decimal(
        number: Decimal,
        precision: int | None,
        scale: int | None,
        original: Any,
    ) -> None:
        """Validate Oracle NUMBER(precision, scale), including negative scale."""
        if precision is None and scale is None:
            return
        effective_scale = 0 if scale is None else scale
        digits = len(number.as_tuple().digits)
        with localcontext() as context:
            context.prec = max(80, digits + abs(effective_scale) + 20, (precision or 0) + 20)
            scaled = number.scaleb(effective_scale)
            if scaled != scaled.to_integral_value():
                raise _bad_value(
                    original,
                    "decimal",
                    f"The value does not fit Oracle NUMBER({precision}, {scale}); "
                    f"it has digits beyond the allowed scale of {effective_scale}.",
                )
            if precision is not None and abs(scaled) >= Decimal(10) ** precision:
                raise _bad_value(
                    original,
                    "decimal",
                    f"The value does not fit Oracle NUMBER({precision}, {scale}); "
                    f"it has more than {precision} significant digits.",
                )

    def _to_integer(self, value: Any, precision: int | None) -> int:
        if isinstance(value, bool):
            raise _bad_value(value, "integer")
        if isinstance(value, int):
            number = value
        elif isinstance(value, Decimal):
            if not value.is_finite() or value != value.to_integral_value():
                raise _bad_value(value, "integer")
            number = int(value)
        elif isinstance(value, float):
            if not math.isfinite(value) or not value.is_integer():
                raise _bad_value(value, "integer")
            number = int(value)
        elif isinstance(value, str):
            text_value = value.strip()
            if not text_value or not _INTEGER_PATTERN.fullmatch(text_value):
                raise _bad_value(
                    value,
                    "integer",
                    "Use a plain integer without a thousands separator or exponent.",
                )
            number = int(text_value)
        else:
            raise _bad_value(value, "integer")
        if precision is not None and abs(number) >= 10**precision:
            raise _bad_value(
                value,
                "integer",
                f"The value does not fit Oracle NUMBER({precision}, 0).",
            )
        return number

    @staticmethod
    def _to_float(value: Any) -> float:
        if isinstance(value, bool):
            raise _bad_value(value, "float")
        if isinstance(value, str):
            text_value = value.strip()
            if not text_value:
                raise _bad_value(value, "float")
            try:
                number = float(text_value)
            except ValueError as exc:
                raise _bad_value(value, "float") from exc
        elif isinstance(value, (int, float, Decimal)):
            try:
                number = float(value)
            except (OverflowError, ValueError) as exc:
                raise _bad_value(value, "float") from exc
        else:
            raise _bad_value(value, "float")
        if not math.isfinite(number):
            raise _bad_value(value, "float", "NaN and infinity are not accepted.")
        return number

    @staticmethod
    def _to_boolean(value: Any) -> bool:
        if isinstance(value, bool):
            return value
        if isinstance(value, str):
            lowered = value.strip().lower()
            if lowered in ("true", "1"):
                return True
            if lowered in ("false", "0"):
                return False
        if isinstance(value, (int, Decimal, float)) and value in (0, 1):
            return bool(value)
        raise _bad_value(value, "boolean")

    @staticmethod
    def _to_string(value: Any) -> str:
        if isinstance(value, str):
            return value
        if isinstance(value, (bytes, bytearray)):
            try:
                return bytes(value).decode("utf-8")
            except UnicodeDecodeError as exc:
                raise _bad_value(value, "string", "The bytes are not valid UTF-8 text.") from exc
        if isinstance(value, bool):
            return "true" if value else "false"
        if isinstance(value, int):
            return str(value)
        if isinstance(value, Decimal):
            if not value.is_finite():
                raise _bad_value(value, "string")
            return _plain_decimal(value)
        if isinstance(value, float):
            if not math.isfinite(value):
                raise _bad_value(value, "string")
            return repr(value)
        if isinstance(value, datetime):
            return value.isoformat(sep=" ")
        if isinstance(value, (date, time)):
            return value.isoformat()
        raise _bad_value(value, "string")

    @staticmethod
    def _parse_datetime(value: Any, data_type: str) -> datetime:
        if isinstance(value, datetime):
            return value
        if isinstance(value, date):
            return datetime.combine(value, time.min)
        if isinstance(value, str):
            text_value = value.strip()
            if not text_value:
                raise _bad_value(value, data_type)
            if text_value.endswith(("Z", "z")):
                text_value = text_value[:-1] + "+00:00"
            # Oracle Fetch emits a canonical ISO date, but users often edit a
            # text-formatted date cell as 2026/12/20 or 2026.12.20. Accept
            # year-first slash/dot dates (with an optional time/offset) too;
            # fromisoformat handles the time and timezone part after the date
            # separators have been normalized.
            text_value = re.sub(
                r"^(\d{4})[/.](\d{1,2})[/.](\d{1,2})(?=$|[ T])",
                lambda match: (
                    f"{match.group(1)}-{int(match.group(2)):02d}-"
                    f"{int(match.group(3)):02d}"
                ),
                text_value,
            )
            try:
                return datetime.fromisoformat(text_value)
            except ValueError as exc:
                raise _bad_value(
                    value,
                    data_type,
                    "Use an ISO or year-first date/time such as 2026-12-20 11:55:20, "
                    "2026/12/20 or 2026.12.20.",
                ) from exc
        raise _bad_value(value, data_type)

    def _to_datetime(
        self, value: Any, column: ColumnDefinition | None, data_type: str
    ) -> datetime | _OracleTZParameter:
        if isinstance(value, str):
            fractional_match = re.search(r"\.(\d+)", value)
            if fractional_match and len(fractional_match.group(1)) > 6:
                raise _bad_value(
                    value,
                    data_type,
                    "python-oracledb returns Python datetime values with at most "
                    "microsecond (6 fractional digit) precision; this release does "
                    "not accept more than 6 fractional digits for input.",
                )
        result = self._parse_datetime(value, data_type)
        timezone_mode = (
            column.timezone_mode
            if column is not None and column.data_type == data_type
            else None
        )
        if timezone_mode in ("aware", "local"):
            if result.tzinfo is None:
                raise _bad_value(
                    value,
                    data_type,
                    "This Oracle timestamp column requires a timezone-aware value.",
                )
            if timezone_mode == "local":
                # The session is fixed to UTC. python-oracledb ignores tzinfo
                # on binds, so pass UTC wall-clock fields as a naive datetime.
                return result.astimezone(timezone.utc).replace(tzinfo=None)
            return _OracleTZParameter(
                result.isoformat(sep=" ", timespec="microseconds")
            )
        if result.tzinfo is not None:
            raise _bad_value(
                value,
                data_type,
                "Timezone-aware values are only accepted by TIMESTAMP WITH TIME ZONE "
                "and TIMESTAMP WITH LOCAL TIME ZONE columns.",
            )
        if column is not None and column.data_type == data_type:
            database_type = (column.database_type or "").upper()
            if database_type == "DATE":
                if result.microsecond:
                    raise _bad_value(
                        value,
                        data_type,
                        "Oracle DATE stores whole seconds only; remove the fractional seconds.",
                    )
            elif database_type.startswith("TIMESTAMP") and column.timestamp_precision is not None:
                fractional = f"{result.microsecond:06d}".rstrip("0")
                if len(fractional) > column.timestamp_precision:
                    raise _bad_value(
                        value,
                        data_type,
                        f"The value has more than {column.timestamp_precision} fractional "
                        "second digit(s) allowed by this TIMESTAMP column.",
                    )
        return result

    def convert_value(
        self,
        value: Any,
        *,
        data_type: str,
        excel_row: int | None = None,
        column_id: str = "",
        nullable: bool = True,
        max_length: int | None = None,
        precision: int | None = None,
        scale: int | None = None,
        column: ColumnDefinition | None = None,
    ) -> Any:
        """Strict Oracle-targeted conversion from worksheet/config values."""
        location = (
            f'Row {excel_row}, column "{column_id}"'
            if excel_row is not None
            else (f'Column "{column_id}"' if column_id else "Value")
        )
        if data_type == "unsupported":
            reason = (
                column.write_restriction_reason
                if column is not None and column.write_restriction_reason
                else "the reflected Oracle type is not supported"
            )
            raise ValueConversionError(
                f"{location}: {reason}.",
                excel_row=excel_row,
                column_id=column_id or None,
                value=value,
                expected_type="unsupported",
            )
        canonical_type = normalize_data_type(data_type)

        if is_empty_cell(value):
            if not nullable:
                raise ValueConversionError(
                    f"{location}: a value is required because the column is not nullable.",
                    excel_row=excel_row,
                    column_id=column_id or None,
                    value=value,
                    expected_type=canonical_type,
                )
            return None

        try:
            if canonical_type == "string":
                result: Any = self._to_string(value)
                if max_length is not None:
                    if column is not None and column.length_unit == "byte":
                        actual_length = len(result.encode("utf-8"))
                        unit = "bytes"
                    else:
                        actual_length = len(result)
                        unit = "characters"
                    if actual_length > max_length:
                        raise _bad_value(
                            value,
                            "string",
                            f"The value is too long for this Oracle column: "
                            f"{actual_length} {unit} exceeds the limit of {max_length}.",
                        )
            elif canonical_type == "integer":
                result = self._to_integer(value, precision)
            elif canonical_type == "decimal":
                result = self._to_decimal(value)
                self._validate_decimal(result, precision, scale, value)
            elif canonical_type == "float":
                result = self._to_float(value)
            elif canonical_type == "boolean":
                result = self._to_boolean(value)
            elif canonical_type == "datetime":
                result = self._to_datetime(value, column, canonical_type)
            elif canonical_type == "date":
                parsed = self._parse_datetime(value, "date")
                if parsed.tzinfo is not None:
                    raise _bad_value(value, "date", "Timezone-aware values are not accepted here.")
                result = parsed.date()
            elif canonical_type == "time":
                if isinstance(value, time):
                    result = value
                elif isinstance(value, datetime):
                    result = value.time()
                elif isinstance(value, str):
                    parsed_time = time.fromisoformat(value.strip())
                    result = parsed_time
                else:
                    raise _bad_value(value, "time")
                if result.tzinfo is not None:
                    raise _bad_value(value, "time", "Timezone-aware values are not accepted here.")
            else:  # pragma: no cover
                raise _BadValue(f'Unsupported data type "{canonical_type}".')
        except _BadValue as exc:
            raise ValueConversionError(
                f"{location}: {exc}",
                excel_row=excel_row,
                column_id=column_id or None,
                value=value,
                expected_type=canonical_type,
            ) from exc
        return result

    def convert_column_value(
        self, value: Any, column: ColumnDefinition, excel_row: int | None
    ) -> Any:
        return self.convert_value(
            value,
            data_type=column.data_type,
            excel_row=excel_row,
            column_id=column.column_id,
            nullable=column.nullable,
            max_length=column.max_length,
            precision=column.precision,
            scale=column.scale,
            column=column,
        )

    def prepare_row(self, resolved: ResolvedBlock, raw_row: RawDataRow) -> PreparedRow:
        values: dict[str, Any] = {}
        for bound in resolved.bound_columns:
            column = bound.column
            raw_value = raw_row.values[bound.index]
            if not column.writable:
                raise ValueConversionError(
                    f'Row {raw_row.excel_row}, column "{column.column_id}" cannot be '
                    f"written to Oracle: {column.write_restriction_reason or 'the column is not writable'}. "
                    "Remove this ColumnID from the worksheet block before Insert or InsertAll.",
                    excel_row=raw_row.excel_row,
                    column_id=column.column_id,
                    value=raw_value,
                    expected_type=column.data_type,
                )
            values[column.field] = self.convert_column_value(
                raw_value, column, raw_row.excel_row
            )
        return PreparedRow(excel_row=raw_row.excel_row, values=values)

    # ------------------------------------------------------------------
    # Filters and block resolution
    # ------------------------------------------------------------------

    def prepare_filters(
        self, table: TableDefinition, conditions: Iterable[FilterCondition]
    ) -> tuple[SqlFilter, ...]:
        prepared: list[SqlFilter] = []
        for condition in conditions:
            try:
                column = table.column_for_field(condition.field)
            except ConfigError as exc:
                raise ConfigError(
                    f'Invalid filter field for table ID "{table.id}": {exc}'
                ) from exc
            if column is None:
                raise ConfigError(
                    f'Filter field "{condition.field}" is not mapped by any column of '
                    f'table ID "{table.id}".'
                )
            operator = condition.operator
            field_name = column.field
            if operator in ("is_null", "is_not_null"):
                prepared.append(
                    SqlFilter(field=field_name, operator=operator, value=None)
                )
                continue
            if operator in ("in", "not_in"):
                raw_values = condition.value
                if not isinstance(raw_values, (list, tuple)) or not raw_values:
                    raise ConfigError(
                        f'Operator "{operator}" for field "{condition.field}" of table ID '
                        f'"{table.id}" requires a non-empty list of values.'
                    )
                values: list[Any] = []
                for raw_value in raw_values:
                    converted = self._convert_filter_value(
                        table, condition, column, raw_value
                    )
                    if converted is None:
                        raise ConfigError(
                            f'Operator "{operator}" for field "{condition.field}" of table ID '
                            f'"{table.id}" does not accept NULL values.'
                        )
                    values.append(converted)
                prepared.append(
                    SqlFilter(field=field_name, operator=operator, value=tuple(values))
                )
                continue
            if operator in ("like", "not_like") and column.data_type != "string":
                raise ConfigError(
                    f'Operator "{operator}" is only valid for text columns; field '
                    f'"{condition.field}" of table ID "{table.id}" has type '
                    f'"{column.data_type}".'
                )
            if operator in ("=", "!=", "<", "<=", ">", ">=", "like", "not_like"):
                converted = self._convert_filter_value(
                    table, condition, column, condition.value
                )
                if converted is None:
                    raise ConfigError(
                        f'Invalid filter value for database field "{condition.field}" of '
                        f'table ID "{table.id}": NULL is not allowed with operator '
                        f'"{operator}"; use is_null.'
                    )
                prepared.append(
                    SqlFilter(field=field_name, operator=operator, value=converted)
                )
                continue
            raise ConfigError(
                f'Unsupported filter operator "{operator}" for table ID "{table.id}".'
            )
        return tuple(prepared)

    def _convert_filter_value(
        self,
        table: TableDefinition,
        condition: FilterCondition,
        column: ColumnDefinition,
        raw_value: Any,
    ) -> Any:
        data_type = condition.data_type or column.data_type
        uses_column_rules = data_type == column.data_type
        try:
            return self.convert_value(
                raw_value,
                data_type=data_type,
                column_id=column.column_id,
                nullable=True,
                max_length=column.max_length if uses_column_rules else None,
                precision=column.precision if uses_column_rules else None,
                scale=column.scale if uses_column_rules else None,
                column=column if uses_column_rules else None,
            )
        except ValueConversionError as exc:
            raise ConfigError(
                f'Invalid filter value for database field "{condition.field}" '
                f'of table ID "{table.id}": {exc}'
            ) from exc

    def resolve_block_columns(
        self, block: TableBlock, table: TableDefinition
    ) -> ResolvedBlock:
        bound_columns: list[BoundColumn] = []
        present_fields: set[str] = set()
        present_ids: set[str] = set()
        for index, column_id in enumerate(block.column_ids):
            try:
                column = table.column_for_id(column_id)
            except ConfigError as exc:
                raise ColumnMappingError(str(exc)) from exc
            if column is None:
                available = ", ".join(item.column_id for item in table.columns)
                raise ColumnMappingError(
                    f'Unknown ColumnID "{column_id}". This ColumnID does not exist in '
                    f'the Oracle table for table ID "{table.id}". Available columns: {available}.'
                )
            if column.field in present_fields:
                raise ColumnMappingError(
                    f'ColumnID "{column_id}" and another ColumnID in the same block both '
                    f'map to Oracle column "{column.column_id}". Each database column '
                    "may appear only once in a worksheet block."
                )
            present_fields.add(column.field)
            present_ids.add(column.column_id)
            bound_columns.append(BoundColumn(index=index, column=column))
        for column in table.columns:
            if column.required and column.column_id not in present_ids:
                raise ColumnMappingError(
                    f'Required ColumnID "{column.column_id}" is missing from the ColumnID row.'
                )
        return ResolvedBlock(
            block=block,
            table=table,
            bound_columns=tuple(bound_columns),
        )

    # ------------------------------------------------------------------
    # Oracle SQL generation and read operations
    # ------------------------------------------------------------------

    @staticmethod
    def _bind_expression(key: str, value: Any) -> str:
        if isinstance(value, _OracleTZParameter):
            return f"TO_TIMESTAMP_TZ(:{key}, '{_TSTZ_BIND_FORMAT}')"
        return f":{key}"

    @staticmethod
    def _bind_value(value: Any) -> Any:
        if isinstance(value, _OracleTZParameter):
            return value.text
        return value

    def _where_sql(
        self,
        filters: Sequence[SqlFilter],
        params: dict[str, Any],
        prefix: str,
    ) -> str:
        if not filters:
            return ""
        parts: list[str] = []
        for index, item in enumerate(filters):
            field_sql = self._quote(item.field)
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
                bound = self._bind_expression(key, item.value)
                parts.append(f"{field_sql} {sql_operator} {bound}")
                params[key] = self._bind_value(item.value)
                continue
            if operator in ("in", "not_in"):
                values = tuple(item.value) if isinstance(item.value, (list, tuple)) else ()
                if not values:
                    raise DatabaseError(
                        f'Refusing to build operator "{operator}" for field "{item.field}" '
                        "with an empty value list."
                    )
                if len(values) > _ORACLE_IN_LIMIT:
                    raise DatabaseError(
                        f'Operator "{operator}" for field "{item.field}" has {len(values)} '
                        f"values, exceeding Oracle's 1000-item IN-list limit. Splitting "
                        "the condition into smaller lists is not implemented in this release."
                    )
                keys: list[str] = []
                for value_index, value in enumerate(values):
                    key = f"{prefix}_{index}_{value_index}"
                    params[key] = self._bind_value(value)
                    keys.append(self._bind_expression(key, value))
                keyword = "IN" if operator == "in" else "NOT IN"
                parts.append(f"{field_sql} {keyword} ({', '.join(keys)})")
                continue
            raise DatabaseError(
                f'Unsupported filter operator "{operator}" for field "{item.field}".'
            )
        return " AND ".join(parts)

    def _fetch_select_expression(
        self, column: ColumnDefinition, alias: str
    ) -> str:
        expression = self._quote(column.field)
        if column.data_type == "datetime" and column.timezone_mode == "aware":
            # python-oracledb returns naive datetime values for TIMESTAMP WITH
            # TIME ZONE, losing the stored offset. Ask Oracle for the offset as
            # ISO text in the SELECT itself; _fetch_text parses that aware text.
            expression = (
                f"TO_CHAR({expression}, "
                "'YYYY-MM-DD\"T\"HH24:MI:SS.FF6TZH:TZM')"
            )
        return f"{expression} AS {self._quote(alias)}"

    def fetch_rows(
        self,
        table: TableDefinition,
        columns: Sequence[ColumnDefinition],
        filters: Sequence[SqlFilter],
        order_by: Sequence[OrderBy],
    ) -> list[list[Any]]:
        engine = self._engine_for(table)
        if not columns:
            raise DatabaseError(f'Fetch for table ID "{table.id}" has no output columns.')
        for column in columns:
            if column.data_type == "unsupported":
                raise DatabaseError(
                    f'Fetch for table ID "{table.id}" cannot output ColumnID '
                    f'"{column.column_id}": {column.write_restriction_reason or "the Oracle type is unsupported"}. '
                    "Exclude this column with fetch.columns or use another query."
                )
        select_parts = [
            self._fetch_select_expression(column, f"VEGA_COL_{index}")
            for index, column in enumerate(columns)
        ]
        params: dict[str, Any] = {}
        sql = (
            "SELECT "
            + ", ".join(select_parts)
            + " FROM "
            + self._qualified_table(table)
        )
        where_sql = self._where_sql(filters, params, "fetch")
        if where_sql:
            sql += " WHERE " + where_sql
        if order_by:
            order_parts = [
                f"{self._quote(term.field)} {'DESC' if term.descending else 'ASC'}"
                for term in order_by
            ]
            sql += " ORDER BY " + ", ".join(order_parts)
        try:
            with engine.connect() as connection:
                raw_rows = [list(row) for row in connection.execute(text(sql), params).all()]
        except SQLAlchemyError as exc:
            raise DatabaseError(
                f'Database query failed for table ID "{table.id}" '
                f'(target "{table.qualified_name}"): {_error_text(exc)}'
            ) from exc

        rows: list[list[Any]] = []
        for row_index, raw_row in enumerate(raw_rows, start=1):
            formatted_row: list[Any] = []
            for column, raw_value in zip(columns, raw_row):
                try:
                    formatted_row.append(self._fetch_text(raw_value, column))
                except _BadValue as exc:
                    raise DatabaseError(
                        f'Fetch for table ID "{table.id}" could not format result row '
                        f'{row_index}, ColumnID "{column.column_id}" '
                        f'(Oracle type "{column.database_type}"): {exc}'
                    ) from exc
            rows.append(formatted_row)
        return rows

    def _fetch_text(self, value: Any, column: ColumnDefinition) -> str | None:
        """Render one fetched Oracle value as the canonical worksheet text."""
        if value is None:
            return None
        data_type = column.data_type
        if data_type == "unsupported":
            raise _bad_value(value, "unsupported", column.write_restriction_reason)
        if data_type == "string":
            if isinstance(value, str):
                return value
            if isinstance(value, (bytes, bytearray)):
                try:
                    return bytes(value).decode("utf-8")
                except UnicodeDecodeError as exc:
                    raise _bad_value(value, "string", "The bytes are not valid UTF-8 text.") from exc
            if (column.database_type or "").upper() == "JSON" and isinstance(value, (Mapping, list)):
                return json.dumps(value, ensure_ascii=False, separators=(",", ":"))
            raise _bad_value(value, "string")
        if data_type == "integer":
            if isinstance(value, bool):
                raise _bad_value(value, "integer")
            if isinstance(value, int):
                return str(value)
            if isinstance(value, Decimal):
                if not value.is_finite() or value != value.to_integral_value():
                    raise _bad_value(value, "integer")
                return str(int(value))
            if isinstance(value, float) and math.isfinite(value) and value.is_integer():
                return str(int(value))
            raise _bad_value(value, "integer")
        if data_type == "decimal":
            if isinstance(value, bool):
                raise _bad_value(value, "decimal")
            number = self._to_decimal(value)
            if column.scale is not None and column.scale > 0:
                with localcontext() as context:
                    context.prec = max(
                        80, len(number.as_tuple().digits) + column.scale + 20
                    )
                    quantum = Decimal(1).scaleb(-column.scale)
                    try:
                        return format(number.quantize(quantum), "f")
                    except InvalidOperation as exc:
                        raise _bad_value(value, "decimal") from exc
            return _plain_decimal(number)
        if data_type == "float":
            number = self._to_float(value)
            return repr(number)
        if data_type == "boolean":
            return "true" if self._to_boolean(value) else "false"
        if data_type == "datetime":
            if isinstance(value, str):
                parsed = self._parse_datetime(value, "datetime")
            elif isinstance(value, datetime):
                parsed = value
            elif isinstance(value, date):
                parsed = datetime.combine(value, time.min)
            else:
                raise _bad_value(value, "datetime")
            database_type = (column.database_type or "").upper()
            if column.timezone_mode in ("aware", "local"):
                if parsed.tzinfo is None:
                    if column.timezone_mode == "local":
                        parsed = parsed.replace(tzinfo=timezone.utc)
                    else:
                        raise _bad_value(
                            value,
                            "datetime",
                            "The driver returned a naive value for a timezone-aware timestamp.",
                        )
                if column.timezone_mode == "local":
                    parsed = parsed.astimezone(timezone.utc)
                return parsed.isoformat(sep=" ", timespec="microseconds")
            if parsed.tzinfo is not None:
                raise _bad_value(
                    value,
                    "datetime",
                    "A naive Oracle DATE/TIMESTAMP column returned a timezone-aware value.",
                )
            if database_type == "DATE":
                return parsed.strftime("%Y-%m-%d %H:%M:%S")
            return parsed.isoformat(sep=" ", timespec="microseconds")
        raise _bad_value(value, data_type)

    def fetch_table_metadata(self, table: TableDefinition) -> TableMetadata:
        return TableMetadata(
            table_comment=table.table_comment,
            column_comments={column.field: column.comment for column in table.columns},
        )

    def ensure_transactional_engine(self, table: TableDefinition) -> None:
        """Oracle tables are transactional; no MySQL storage-engine query is needed."""
        del table
        return None

    def count_rows(self, table: TableDefinition) -> int:
        engine = self._engine_for(table)
        sql = (
            f'SELECT COUNT(*) AS {self._quote("VEGA_COUNT")} FROM '
            f"{self._qualified_table(table)}"
        )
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
        if not filters:
            raise DatabaseError(
                f'Refusing to count matches for table ID "{table.id}" without a delete condition.'
            )
        engine = self._engine_for(table)
        params: dict[str, Any] = {}
        where_sql = self._where_sql(filters, params, "count")
        sql = (
            f'SELECT COUNT(*) AS {self._quote("VEGA_COUNT")} FROM '
            f"{self._qualified_table(table)} WHERE {where_sql}"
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
    # Oracle write operations and transaction boundaries
    # ------------------------------------------------------------------

    def insert_row(
        self,
        table: TableDefinition,
        columns: Sequence[ColumnDefinition],
        values: Mapping[str, Any],
    ) -> None:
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
            column_parts.append(self._quote(column.field))
            key = f"value_{index}"
            value = values[column.field]
            value_parts.append(self._bind_expression(key, value))
            params[key] = self._bind_value(value)
        sql = (
            f"INSERT INTO {self._qualified_table(table)} "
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
        engine = self._engine_for(table)
        sql = f"DELETE FROM {self._qualified_table(table)}"
        try:
            with engine.begin() as connection:
                return _rowcount(connection.execute(text(sql)))
        except SQLAlchemyError as exc:
            raise DatabaseError(
                f'Full-table DELETE failed and was rolled back for table ID "{table.id}" '
                f'(target "{table.qualified_name}"): {_error_text(exc)}'
            ) from exc

    def delete_matching(
        self, table: TableDefinition, filters: Sequence[SqlFilter]
    ) -> int:
        if not filters:
            raise DatabaseError(
                f'Refusing an unconditional DELETE for table ID "{table.id}". '
                "A delete condition is required."
            )
        engine = self._engine_for(table)
        params: dict[str, Any] = {}
        where_sql = self._where_sql(filters, params, "delete")
        sql = f"DELETE FROM {self._qualified_table(table)} WHERE {where_sql}"
        try:
            with engine.begin() as connection:
                return _rowcount(connection.execute(text(sql), params))
        except SQLAlchemyError as exc:
            raise DatabaseError(
                f'Conditional DELETE failed and was rolled back for table ID "{table.id}" '
                f'(target "{table.qualified_name}"): {_error_text(exc)}'
            ) from exc

    def dispose(self) -> None:
        for engine in self._engines.values():
            try:
                engine.dispose()
            except Exception:
                pass
        self._engines.clear()
