"""External JSON configuration for Vega.

The configuration is read as UTF-8, expanded with environment variables and
validated before an operation touches Excel or a database. Passwords belong in
environment variables such as ``${VEGA_DB_PASSWORD}`` and never in source code.
"""

from __future__ import annotations

import json
import os
import re
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, Mapping

from sqlalchemy.engine import URL, make_url

from vega.errors import ConfigError

DEFAULT_CONFIG_PATH = Path(__file__).resolve().parents[1] / "config" / "vega.json"

_MISSING = object()
_ENV_PATTERN = re.compile(r"\$\{([A-Za-z_][A-Za-z0-9_]*)(?::-([^}]*))?\}")
_HEX_COLOR_PATTERN = re.compile(r"^#[0-9A-Fa-f]{6}$")

DATA_TYPE_ALIASES: dict[str, str] = {
    "string": "string",
    "str": "string",
    "text": "string",
    "integer": "integer",
    "int": "integer",
    "decimal": "decimal",
    "number": "decimal",
    "numeric": "decimal",
    "float": "float",
    "double": "float",
    "real": "float",
    "boolean": "boolean",
    "bool": "boolean",
    "date": "date",
    "datetime": "datetime",
    "timestamp": "datetime",
    "time": "time",
}
SUPPORTED_DATA_TYPES = frozenset(DATA_TYPE_ALIASES.values())

OPERATOR_ALIASES: dict[str, str] = {
    "=": "=",
    "==": "=",
    "eq": "=",
    "!=": "!=",
    "<>": "!=",
    "ne": "!=",
    "<": "<",
    "<=": "<=",
    ">": ">",
    ">=": ">=",
    "like": "like",
    "not_like": "not_like",
    "in": "in",
    "not_in": "not_in",
    "is_null": "is_null",
    "is_not_null": "is_not_null",
}


def normalize_data_type(value: str, location: str = "type") -> str:
    """Return the canonical Vega data type name for a configuration value."""
    key = value.strip().lower()
    canonical = DATA_TYPE_ALIASES.get(key)
    if canonical is None:
        supported = ", ".join(sorted(SUPPORTED_DATA_TYPES))
        raise ConfigError(
            f'Unsupported data type "{value}" at {location}. Supported types: {supported}.'
        )
    return canonical


@dataclass(frozen=True)
class ColumnDefinition:
    """Mapping between one Excel ColumnID and one database field."""

    column_id: str
    field: str
    data_type: str
    comment: str | None = None
    required: bool = True
    nullable: bool = True
    max_length: int | None = None
    precision: int | None = None
    scale: int | None = None
    primary_key: bool = False
    # Optional runtime metadata used by dialect-specific backends. These are
    # never read from vega.json: reflection fills them for the live table.
    database_type: str | None = None
    timezone_mode: str | None = None
    length_unit: str | None = None
    timestamp_precision: int | None = None
    computed: bool = False
    identity_generation: str | None = None
    writable: bool = True
    write_restriction_reason: str | None = None


@dataclass(frozen=True)
class FilterCondition:
    """A raw, not-yet-converted WHERE condition from configuration."""

    field: str
    operator: str
    value: Any = None
    data_type: str | None = None


@dataclass(frozen=True)
class OrderBy:
    """One ORDER BY term."""

    field: str
    descending: bool = False


@dataclass(frozen=True)
class FetchDefinition:
    """Configuration of the SELECT used by Fetch."""

    column_ids: tuple[str, ...]
    filters: tuple[FilterCondition, ...] = ()
    order_by: tuple[OrderBy, ...] = ()


@dataclass(frozen=True)
class DeleteCondition:
    """One Delete condition clause.

    ``source == "sheet"`` uses the values of ``column_id`` from the block data
    area and maps to that column's configured database field. ``source ==
    "fixed"`` uses ``field``/``value`` as a fixed parameter value.
    """

    source: str
    column_id: str | None = None
    field: str | None = None
    value: Any = None
    data_type: str | None = None


@dataclass(frozen=True)
class TableDefinition:
    """Everything Vega needs to operate on one logical table ID."""

    id: str
    connection: str
    schema: str | None
    name: str
    # Columns are read from the live database schema on every operation. They
    # stay on this object so the rest of the code can use one runtime table
    # definition after DatabaseService.load_table_schema() fills them in.
    columns: tuple[ColumnDefinition, ...] = ()
    fetch: FetchDefinition = field(
        default_factory=lambda: FetchDefinition(column_ids=())
    )
    table_comment: str | None = None
    delete_conditions: tuple[DeleteCondition, ...] = ()
    confirm_delete: bool = True
    identifier_case_insensitive: bool = False
    # Runtime-only information for Oracle default Fetch: columns skipped
    # because their database types are not supported by Vega.
    fetch_skipped_columns: tuple[str, ...] = ()
    _columns_by_id: Mapping[str, ColumnDefinition] = field(
        init=False, repr=False, compare=False
    )
    _columns_by_field: Mapping[str, ColumnDefinition] = field(
        init=False, repr=False, compare=False
    )

    def __post_init__(self) -> None:
        object.__setattr__(
            self, "_columns_by_id", {column.column_id: column for column in self.columns}
        )
        object.__setattr__(
            self, "_columns_by_field", {column.field: column for column in self.columns}
        )

    @property
    def qualified_name(self) -> str:
        """Return the physical table name for display."""
        if self.schema:
            return f"{self.schema}.{self.name}"
        return self.name

    def column_for_id(self, column_id: str) -> ColumnDefinition | None:
        """Return the column definition for a ColumnID, if configured."""
        return self._lookup_column(column_id, self._columns_by_id, "ColumnID")

    def column_for_field(self, field_name: str) -> ColumnDefinition | None:
        """Return the column definition for a database field, if configured."""
        return self._lookup_column(field_name, self._columns_by_field, "field")

    def _lookup_column(
        self,
        value: str,
        mapping: Mapping[str, ColumnDefinition],
        label: str,
    ) -> ColumnDefinition | None:
        exact = mapping.get(value)
        if exact is not None or not self.identifier_case_insensitive:
            return exact
        matches = [
            column
            for key, column in mapping.items()
            if key.casefold() == value.casefold()
        ]
        if len(matches) == 1:
            return matches[0]
        if len(matches) > 1:
            names = ", ".join(sorted(column.column_id for column in matches))
            raise ConfigError(
                f'{label} "{value}" for table ID "{self.id}" is ambiguous in Oracle: '
                f"it matches multiple case-sensitive columns: {names}."
            )
        return None

    def output_columns(self) -> tuple[ColumnDefinition, ...]:
        """Return Fetch output columns; an empty selection means all live columns."""
        if not self.fetch.column_ids:
            return self.columns
        columns: list[ColumnDefinition] = []
        for column_id in self.fetch.column_ids:
            column = self._columns_by_id.get(column_id)
            if column is None:
                raise ConfigError(
                    f'Fetch for table ID "{self.id}" references unknown ColumnID "{column_id}".'
                )
            columns.append(column)
        return tuple(columns)


@dataclass(frozen=True)
class MySQLConnectionDefinition:
    """One named MySQL connection (the existing MySQL backend's config form)."""

    name: str
    url: URL
    pool_pre_ping: bool = True
    pool_recycle: int = 1800
    echo: bool = False

    @property
    def driver(self) -> str:
        return "mysql+pymysql"

    def to_url(self) -> URL:
        """Return the SQLAlchemy URL; secrets stay in this object, not in logs."""
        return self.url


@dataclass(frozen=True)
class OracleConnectionDefinition:
    """One named Oracle connection kept as structured fields.

    Keeping the password outside the URL avoids URL-encoding issues and avoids
    putting a secret in a string that might later be logged by an error.
    """

    name: str
    host: str
    port: int
    service_name: str
    user: str | None
    password: str | None
    pool_pre_ping: bool = True
    pool_recycle: int = 1800
    echo: bool = False

    @property
    def driver(self) -> str:
        return "oracle+oracledb"


# A type alias, not a third connection form. Use isinstance with one of the two
# concrete classes above when dispatch decisions are made.
ConnectionDefinition = MySQLConnectionDefinition | OracleConnectionDefinition


@dataclass(frozen=True)
class StyleSettings:
    """Optional colours and borders applied by Fetch."""

    enabled: bool = True
    label_background: str = "#D9D9D9"
    column_id_background: str = "#DDEBF7"
    comment_background: str = "#E2EFDA"
    table_id_font_color: str = "#0000FF"
    table_comment_font_color: str = "#0000FF"
    border: bool = True


@dataclass(frozen=True)
class AppSettings:
    """Application-wide Fetch styling."""

    style: StyleSettings = field(default_factory=StyleSettings)


@dataclass(frozen=True)
class VegaConfig:
    """Validated Vega configuration."""

    connections: Mapping[str, ConnectionDefinition]
    tables: Mapping[str, TableDefinition]
    app: AppSettings
    source_path: str | None = None

    def get_table(
        self, table_id: str, connection_name: str | None = None
    ) -> TableDefinition | None:
        """Return a table definition for an already-trimmed table ID.

        Config entries are optional overrides (for example a custom Fetch
        filter or an explicit physical table name). When no entry exists, the
        table ID is used as the physical table name on the selected connection.
        Without a selected connection, fall back to ``main`` if present,
        otherwise the only configured connection. Its columns are still read
        from the database by DatabaseService.
        """
        configured = self.tables.get(table_id)
        if configured is not None:
            return configured
        if connection_name is None:
            if "main" in self.connections:
                connection_name = "main"
            elif len(self.connections) == 1:
                connection_name = next(iter(self.connections))
            else:
                return None
        elif connection_name not in self.connections:
            raise ConfigError(
                f'Database connection "{connection_name}" is not configured.'
            )
        return TableDefinition(
            id=table_id,
            connection=connection_name,
            schema=None,
            name=table_id,
            columns=(),
            fetch=FetchDefinition(column_ids=()),
        )


# ---------------------------------------------------------------------------
# Small validation helpers
# ---------------------------------------------------------------------------


def _require_mapping(value: Any, location: str) -> Mapping[str, Any]:
    if not isinstance(value, Mapping):
        raise ConfigError(f'{location} must be a JSON object.')
    return value


def _require_list(value: Any, location: str) -> list[Any]:
    if not isinstance(value, list):
        raise ConfigError(f'{location} must be a JSON array.')
    return value


def _require_int(
    value: Any, location: str, *, minimum: int | None = None, maximum: int | None = None
) -> int:
    if isinstance(value, bool) or not isinstance(value, int):
        raise ConfigError(f'{location} must be an integer.')
    if minimum is not None and value < minimum:
        raise ConfigError(f'{location} must be at least {minimum}.')
    if maximum is not None and value > maximum:
        raise ConfigError(f'{location} must be at most {maximum}.')
    return value


def _require_string(value: Any, location: str, *, allow_empty: bool = False) -> str:
    if not isinstance(value, str):
        raise ConfigError(f'{location} must be a string.')
    if not allow_empty and not value.strip():
        raise ConfigError(f'{location} must not be empty.')
    return value


def _require_bool(value: Any, location: str) -> bool:
    if not isinstance(value, bool):
        raise ConfigError(f'{location} must be true or false.')
    return value


def _required_key(raw: Mapping[str, Any], key: str, location: str) -> Any:
    if key not in raw:
        raise ConfigError(f'Missing required configuration key "{location}.{key}".')
    return raw[key]


def _optional_bool(raw: Mapping[str, Any], key: str, location: str, default: bool) -> bool:
    if key not in raw or raw[key] is None:
        return default
    return _require_bool(raw[key], f"{location}.{key}")


def _optional_string(
    raw: Mapping[str, Any], key: str, location: str, default: str | None = None
) -> str | None:
    if key not in raw or raw[key] is None:
        return default
    return _require_string(raw[key], f"{location}.{key}", allow_empty=True)


def _validate_color(raw: Mapping[str, Any], key: str, location: str, default: str) -> str:
    value = raw.get(key, default)
    if not isinstance(value, str) or not _HEX_COLOR_PATTERN.fullmatch(value):
        raise ConfigError(f'{location}.{key} must be a colour in #RRGGBB format.')
    return value


# ---------------------------------------------------------------------------
# Environment expansion
# ---------------------------------------------------------------------------


def _expand_environment(value: Any) -> Any:
    if isinstance(value, str):

        def replace(match: re.Match[str]) -> str:
            variable = match.group(1)
            default = match.group(2)
            if variable in os.environ:
                return os.environ[variable]
            if default is not None:
                return default
            raise ConfigError(
                f'Environment variable "{variable}" is referenced by the Vega configuration but is not set.'
            )

        return _ENV_PATTERN.sub(replace, value)
    if isinstance(value, list):
        return [_expand_environment(item) for item in value]
    if isinstance(value, dict):
        return {key: _expand_environment(item) for key, item in value.items()}
    return value


# ---------------------------------------------------------------------------
# Connection loading
# ---------------------------------------------------------------------------


def _with_query(url: URL, updates: Mapping[str, str]) -> URL:
    query = {str(key): str(value) for key, value in url.query.items()}
    query.update(updates)
    return URL.create(
        drivername=url.drivername,
        username=url.username,
        password=url.password,
        host=url.host,
        port=url.port,
        database=url.database,
        query=query,
    )


def _ensure_mysql_charset(url: URL, location: str) -> URL:
    driver = url.drivername.lower()
    if not (driver.startswith("mysql") or driver.startswith("mariadb")):
        return url
    charset = url.query.get("charset")
    if isinstance(charset, (tuple, list)):
        charset = charset[0] if charset else None
    if charset is None:
        return _with_query(url, {"charset": "utf8mb4"})
    if str(charset).lower() != "utf8mb4":
        raise ConfigError(
            f'{location} must use charset=utf8mb4 so that Chinese, Japanese and other Unicode data is preserved.'
        )
    return url


_MYSQL_DRIVER = "mysql+pymysql"
_ORACLE_DRIVER = "oracle+oracledb"
_COMMON_CONNECTION_FIELDS = frozenset(
    {"driver", "pool_pre_ping", "pool_recycle", "echo"}
)


def _reject_unknown_fields(
    raw: Mapping[str, Any], allowed: frozenset[str], location: str, backend: str
) -> None:
    unknown = sorted(str(key) for key in raw if key not in allowed)
    if unknown:
        raise ConfigError(
            f'{location} contains field(s) not supported by the {backend} connection '
            f"form: {', '.join(unknown)}."
        )


def _load_connection(name: str, raw_value: Any) -> ConnectionDefinition:
    location = f"connections.{name}"
    if not isinstance(name, str) or not name.strip():
        raise ConfigError("Every connection name must be a non-empty string.")
    raw = _require_mapping(raw_value, location)

    pool_pre_ping = _optional_bool(raw, "pool_pre_ping", location, True)
    pool_recycle_raw = raw.get("pool_recycle", 1800)
    if pool_recycle_raw is None:
        pool_recycle_raw = 1800
    pool_recycle = _require_int(pool_recycle_raw, f"{location}.pool_recycle", minimum=-1)
    echo = _optional_bool(raw, "echo", location, False)

    raw_driver = raw.get("driver")
    if raw_driver is None:
        if "service_name" in raw:
            raise ConfigError(
                f'{location}.driver must be "{_ORACLE_DRIVER}" for an Oracle connection.'
            )
        # MySQL structured connections and URLs from older configs keep working
        # without an explicit driver. Oracle always requires its driver value.
        driver = _MYSQL_DRIVER
    else:
        driver = _require_string(raw_driver, f"{location}.driver").strip()
        if driver not in (_MYSQL_DRIVER, _ORACLE_DRIVER):
            raise ConfigError(
                f'{location}.driver must be "{_MYSQL_DRIVER}" or "{_ORACLE_DRIVER}", '
                f'not "{driver}".'
            )

    if driver == _ORACLE_DRIVER:
        allowed = _COMMON_CONNECTION_FIELDS | frozenset(
            {"host", "port", "service_name", "user", "username", "password"}
        )
        _reject_unknown_fields(raw, allowed, location, "Oracle")
        host = _require_string(
            _required_key(raw, "host", location), f"{location}.host"
        )
        service_name = _require_string(
            _required_key(raw, "service_name", location), f"{location}.service_name"
        )
        port_raw = raw.get("port")
        if port_raw is None:
            port_raw = 1521
        port = _require_int(
            port_raw, f"{location}.port", minimum=1, maximum=65535
        )
        username_raw = raw.get("user", raw.get("username"))
        user: str | None = None
        if username_raw is not None:
            user = _require_string(username_raw, f"{location}.user", allow_empty=True)
        password_raw = raw.get("password")
        password: str | None = None
        if password_raw is not None:
            password = _require_string(
                password_raw, f"{location}.password", allow_empty=True
            )
        return OracleConnectionDefinition(
            name=name,
            host=host,
            port=port,
            service_name=service_name,
            user=user,
            password=password,
            pool_pre_ping=pool_pre_ping,
            pool_recycle=pool_recycle,
            echo=echo,
        )

    allowed = _COMMON_CONNECTION_FIELDS | frozenset(
        {
            "url",
            "host",
            "port",
            "database",
            "user",
            "username",
            "password",
            "charset",
            "query",
        }
    )
    _reject_unknown_fields(raw, allowed, location, "MySQL")

    if raw.get("url") is not None:
        mixed = sorted(
            key
            for key in ("host", "port", "database", "user", "username", "password", "charset", "query")
            if key in raw
        )
        if mixed:
            raise ConfigError(
                f"{location} must not mix url with structured connection fields: "
                f"{', '.join(mixed)}."
            )
        url_text = _require_string(raw["url"], f"{location}.url")
        try:
            url = make_url(url_text)
        except Exception as exc:
            raise ConfigError(
                f'{location}.url is not a valid SQLAlchemy database URL: {exc}'
            ) from exc
        if url.drivername.lower() != _MYSQL_DRIVER:
            raise ConfigError(
                f'{location}.url must use driver "{_MYSQL_DRIVER}"; Oracle URLs belong '
                "to the Oracle connection form with driver oracle+oracledb."
            )
        url = _ensure_mysql_charset(url, f"{location}.url")
    else:
        host = _require_string(
            _required_key(raw, "host", location), f"{location}.host"
        )
        database = _require_string(
            _required_key(raw, "database", location), f"{location}.database"
        )
        port_raw = raw.get("port")
        if port_raw is None:
            port_raw = 3306
        port = _require_int(
            port_raw, f"{location}.port", minimum=1, maximum=65535
        )
        username_raw = raw.get("user", raw.get("username"))
        username: str | None = None
        if username_raw is not None:
            username = _require_string(
                username_raw, f"{location}.user", allow_empty=True
            )
        password_raw = raw.get("password")
        password: str | None = None
        if password_raw is not None:
            password = _require_string(
                password_raw, f"{location}.password", allow_empty=True
            )

        query: dict[str, str] = {}
        raw_query = raw.get("query")
        if raw_query is not None:
            query_mapping = _require_mapping(raw_query, f"{location}.query")
            for key, value in query_mapping.items():
                if not isinstance(value, str):
                    raise ConfigError(f'{location}.query.{key} must be a string.')
                query[str(key)] = value

        charset = raw.get("charset", "utf8mb4")
        if not isinstance(charset, str) or charset.lower() != "utf8mb4":
            raise ConfigError(
                f'{location}.charset must be "utf8mb4" so that Unicode text is preserved.'
            )
        query["charset"] = "utf8mb4"

        try:
            url = URL.create(
                drivername=_MYSQL_DRIVER,
                username=username,
                password=password,
                host=host,
                port=port,
                database=database,
                query=query,
            )
        except Exception as exc:
            raise ConfigError(
                f'{location} could not be converted to a database URL: {exc}'
            ) from exc

    return MySQLConnectionDefinition(
        name=name,
        url=url,
        pool_pre_ping=pool_pre_ping,
        pool_recycle=pool_recycle,
        echo=echo,
    )


# ---------------------------------------------------------------------------
# Column, filter and table loading
# ---------------------------------------------------------------------------


def _load_column(raw_value: Any, location: str) -> ColumnDefinition:
    raw = _require_mapping(raw_value, location)
    column_id = _require_string(
        _required_key(raw, "column_id", location), f"{location}.column_id"
    )
    field_name = _require_string(
        _required_key(raw, "field", location), f"{location}.field"
    )
    data_type = normalize_data_type(
        _require_string(_required_key(raw, "type", location), f"{location}.type"),
        f"{location}.type",
    )
    comment = _optional_string(raw, "comment", location, None)
    required = _optional_bool(raw, "required", location, True)
    nullable = _optional_bool(raw, "nullable", location, True)

    max_length: int | None = None
    if raw.get("max_length") is not None:
        max_length = _require_int(
            raw["max_length"], f"{location}.max_length", minimum=1
        )
        if data_type != "string":
            raise ConfigError(f'{location}.max_length is only valid for type "string".')

    precision: int | None = None
    scale: int | None = None
    if raw.get("precision") is not None:
        precision = _require_int(
            raw["precision"], f"{location}.precision", minimum=1
        )
        if data_type != "decimal":
            raise ConfigError(f'{location}.precision is only valid for type "decimal".')
        if raw.get("scale") is None:
            scale = 0
        else:
            scale = _require_int(
                raw["scale"], f"{location}.scale", minimum=0, maximum=precision
            )
    elif raw.get("scale") is not None:
        raise ConfigError(
            f'{location}.scale requires {location}.precision to be configured as well.'
        )

    return ColumnDefinition(
        column_id=column_id,
        field=field_name,
        data_type=data_type,
        comment=comment,
        required=required,
        nullable=nullable,
        max_length=max_length,
        precision=precision,
        scale=scale,
    )


def _load_filters(
    raw_value: Any,
    location: str,
    columns_by_field: Mapping[str, ColumnDefinition] | None = None,
) -> tuple[FilterCondition, ...]:
    if raw_value is None:
        return ()
    if isinstance(raw_value, Mapping):
        entries: list[Any] = [raw_value]
    else:
        entries = _require_list(raw_value, location)

    filters: list[FilterCondition] = []
    for index, raw_item in enumerate(entries):
        item_location = f"{location}[{index}]"
        item = _require_mapping(raw_item, item_location)
        field_name = _require_string(
            _required_key(item, "field", item_location), f"{item_location}.field"
        )
        if columns_by_field is not None and field_name not in columns_by_field:
            raise ConfigError(
                f'{item_location}.field "{field_name}" is not mapped by any configured column.'
            )
        raw_operator = item.get("op", "=")
        if not isinstance(raw_operator, str):
            raise ConfigError(f'{item_location}.op must be a string.')
        operator = OPERATOR_ALIASES.get(raw_operator.strip().lower())
        if operator is None:
            supported = ", ".join(sorted(OPERATOR_ALIASES))
            raise ConfigError(
                f'Unsupported operator "{raw_operator}" at {item_location}.op. Supported operators: {supported}.'
            )

        if operator in ("is_null", "is_not_null"):
            if item.get("value") is not None:
                raise ConfigError(
                    f'{item_location}.value must be omitted or null for operator "{operator}".'
                )
            filters.append(FilterCondition(field=field_name, operator=operator))
            continue

        if "value" not in item:
            raise ConfigError(f'Missing required configuration key "{item_location}.value".')
        value = item["value"]
        if operator in ("in", "not_in"):
            if not isinstance(value, list) or not value:
                raise ConfigError(
                    f'{item_location}.value must be a non-empty JSON array for operator "{operator}".'
                )
            if any(entry is None for entry in value):
                raise ConfigError(
                    f'{item_location}.value must not contain null for operator "{operator}".'
                )
        elif value is None:
            raise ConfigError(
                f'{item_location}.value must not be null for operator "{operator}"; use is_null instead.'
            )
        elif isinstance(value, (list, dict)):
            raise ConfigError(
                f'{item_location}.value must be a single scalar value for operator "{operator}".'
            )
        filters.append(
            FilterCondition(
                field=field_name,
                operator=operator,
                value=list(value) if isinstance(value, list) else value,
            )
        )
    return tuple(filters)


def _load_order_by(raw_value: Any, location: str) -> tuple[OrderBy, ...]:
    if raw_value is None:
        return ()
    if isinstance(raw_value, str):
        entries: list[Any] = [raw_value]
    elif isinstance(raw_value, Mapping):
        entries = [raw_value]
    else:
        entries = _require_list(raw_value, location)

    terms: list[OrderBy] = []
    for index, raw_item in enumerate(entries):
        item_location = f"{location}[{index}]"
        if isinstance(raw_item, str):
            parts = raw_item.split()
            if len(parts) not in (1, 2):
                raise ConfigError(
                    f'{item_location} must be "field" or "field asc|desc".'
                )
            field_name = parts[0]
            raw_direction = parts[1] if len(parts) == 2 else "asc"
        else:
            item = _require_mapping(raw_item, item_location)
            field_name = _require_string(
                _required_key(item, "field", item_location), f"{item_location}.field"
            )
            raw_direction = item.get("direction", "asc")
            if not isinstance(raw_direction, str):
                raise ConfigError(f'{item_location}.direction must be a string.')
        direction = raw_direction.strip().lower()
        if direction in ("asc", "ascending"):
            descending = False
        elif direction in ("desc", "descending"):
            descending = True
        else:
            raise ConfigError(
                f'{item_location} direction must be "asc" or "desc", not "{raw_direction}".'
            )
        terms.append(OrderBy(field=field_name, descending=descending))
    return tuple(terms)


def _validate_filter_fields(
    filters: tuple[FilterCondition, ...],
    order_by: tuple[OrderBy, ...],
    columns_by_field: Mapping[str, ColumnDefinition] | None,
    location: str,
) -> None:
    if columns_by_field is None:
        # Columns are not part of configuration anymore; validate names against
        # the live database schema at operation time.
        return
    for index, condition in enumerate(filters):
        if condition.field not in columns_by_field:
            raise ConfigError(
                f'{location}.where[{index}].field "{condition.field}" is not mapped by any configured column.'
            )
    for index, term in enumerate(order_by):
        if term.field not in columns_by_field:
            raise ConfigError(
                f'{location}.order_by[{index}].field "{term.field}" is not mapped by any configured column.'
            )


def _load_fetch(
    raw_value: Any,
    location: str,
    columns: tuple[ColumnDefinition, ...] | None = None,
) -> FetchDefinition:
    if raw_value is None:
        raw: Mapping[str, Any] = {}
    else:
        raw = _require_mapping(raw_value, location)

    columns_by_id = (
        {column.column_id: column for column in columns} if columns is not None else {}
    )
    columns_by_field = (
        {column.field: column for column in columns} if columns is not None else None
    )

    raw_columns = raw.get("columns")
    if raw_columns is None:
        output_ids = (
            tuple(column.column_id for column in columns) if columns is not None else ()
        )
    else:
        value_list = _require_list(raw_columns, f"{location}.columns")
        if not value_list:
            raise ConfigError(f'{location}.columns must contain at least one ColumnID.')
        selected: list[str] = []
        for index, raw_id in enumerate(value_list):
            column_id = _require_string(
                raw_id, f"{location}.columns[{index}]"
            )
            if columns is not None and column_id not in columns_by_id:
                raise ConfigError(
                    f'{location}.columns[{index}] references unknown ColumnID "{column_id}".'
                )
            if column_id in selected:
                raise ConfigError(
                    f'{location}.columns contains duplicate ColumnID "{column_id}".'
                )
            selected.append(column_id)
        output_ids = tuple(selected)

    if columns is not None:
        for column in columns:
            if column.required and column.column_id not in output_ids:
                raise ConfigError(
                    f'{location}.columns omits required ColumnID "{column.column_id}". '
                    "Include it in fetch.columns or set that column's required flag to false."
                )

    filters = _load_filters(raw.get("where"), f"{location}.where", columns_by_field)
    order_by = _load_order_by(raw.get("order_by"), f"{location}.order_by")
    _validate_filter_fields(filters, order_by, columns_by_field, location)

    return FetchDefinition(
        column_ids=output_ids,
        filters=filters,
        order_by=order_by,
    )


def _load_delete_conditions(
    raw_value: Any,
    location: str,
    columns_by_id: Mapping[str, ColumnDefinition] | None = None,
) -> tuple[DeleteCondition, ...]:
    if raw_value is None:
        return ()
    if isinstance(raw_value, Mapping):
        if "conditions" in raw_value:
            raw_entries = _require_list(raw_value["conditions"], f"{location}.conditions")
        else:
            raw_entries = [raw_value]
    else:
        raw_entries = _require_list(raw_value, location)
    if not raw_entries:
        raise ConfigError(f"{location} must contain at least one condition when configured.")

    columns_by_field = (
        {column.field: column for column in columns_by_id.values()}
        if columns_by_id is not None
        else {}
    )
    conditions: list[DeleteCondition] = []
    sheet_condition_count = 0
    for index, raw_item in enumerate(raw_entries):
        item_location = f"{location}[{index}]"
        item = _require_mapping(raw_item, item_location)
        source = _require_string(
            _required_key(item, "source", item_location), f"{item_location}.source"
        ).strip().lower()
        if source == "sheet":
            sheet_condition_count += 1
            column_id = _require_string(
                _required_key(item, "column_id", item_location),
                f"{item_location}.column_id",
            )
            if columns_by_id is not None and column_id not in columns_by_id:
                raise ConfigError(
                    f'{item_location}.column_id "{column_id}" is not a configured ColumnID.'
                )
            conditions.append(
                DeleteCondition(source="sheet", column_id=column_id)
            )
        elif source == "fixed":
            field_name = _require_string(
                _required_key(item, "field", item_location), f"{item_location}.field"
            )
            if columns_by_id is not None and field_name not in columns_by_field:
                raise ConfigError(
                    f'{item_location}.field "{field_name}" is not mapped by any configured column.'
                )
            if "value" not in item:
                raise ConfigError(
                    f'Missing required configuration key "{item_location}.value".'
                )
            value = item["value"]
            if isinstance(value, (list, dict)):
                raise ConfigError(
                    f'{item_location}.value must be a single scalar value or null.'
                )
            data_type: str | None = None
            if item.get("type") is not None:
                data_type = normalize_data_type(
                    _require_string(item["type"], f"{item_location}.type"),
                    f"{item_location}.type",
                )
            conditions.append(
                DeleteCondition(
                    source="fixed",
                    field=field_name,
                    value=value,
                    data_type=data_type,
                )
            )
        else:
            raise ConfigError(
                f'{item_location}.source must be "sheet" or "fixed", not "{source}".'
            )

    if sheet_condition_count > 1:
        raise ConfigError(
            f"{location} may contain at most one condition with source \"sheet\"."
        )
    return tuple(conditions)


def _load_table(
    table_id: str,
    raw_value: Any,
    *,
    connection_names: set[str],
    app: AppSettings,
) -> TableDefinition:
    location = f"tables.{table_id}"
    if not isinstance(table_id, str) or not table_id.strip() or table_id != table_id.strip():
        raise ConfigError("Every table ID must be a non-empty string without surrounding whitespace.")
    raw = _require_mapping(raw_value, location)

    explicit_id = raw.get("id")
    if explicit_id is not None and explicit_id != table_id:
        raise ConfigError(
            f'{location}.id "{explicit_id}" does not match its table ID key "{table_id}".'
        )

    connection_name = _require_string(
        _required_key(raw, "connection", location), f"{location}.connection"
    )
    if connection_name not in connection_names:
        raise ConfigError(
            f'{location}.connection references unknown connection "{connection_name}".'
        )

    table_value = _require_string(
        _required_key(raw, "table", location), f"{location}.table"
    )
    raw_schema = raw.get("schema")
    schema: str | None = None
    if raw_schema is not None:
        schema = _require_string(raw_schema, f"{location}.schema")

    if "." in table_value:
        if schema is not None:
            raise ConfigError(
                f'{location}.schema must not be supplied when {location}.table already includes a schema.'
            )
        parts = table_value.split(".")
        if len(parts) != 2 or not parts[0].strip() or not parts[1].strip():
            raise ConfigError(
                f'{location}.table must be "table" or "schema.table" with non-empty names.'
            )
        schema, table_name = parts[0], parts[1]
    else:
        table_name = table_value

    # Columns are intentionally NOT part of configuration. They are read from
    # the live database schema for every Fetch / Insert / InsertAll / Delete.
    fetch = _load_fetch(raw.get("fetch"), f"{location}.fetch")
    delete_conditions = _load_delete_conditions(
        raw.get("delete_condition"), f"{location}.delete_condition"
    )
    table_comment = _optional_string(raw, "table_comment", location, None)
    confirm_delete = _optional_bool(raw, "confirm", location, True)

    return TableDefinition(
        id=table_id,
        connection=connection_name,
        schema=schema,
        name=table_name,
        columns=(),
        fetch=fetch,
        table_comment=table_comment,
        delete_conditions=delete_conditions,
        confirm_delete=confirm_delete,
    )


def _load_style(raw_value: Any, location: str) -> StyleSettings:
    if raw_value is None:
        raw: Mapping[str, Any] = {}
    else:
        raw = _require_mapping(raw_value, location)
    defaults = StyleSettings()
    return StyleSettings(
        enabled=_optional_bool(raw, "enabled", location, defaults.enabled),
        label_background=_validate_color(
            raw, "label_background", location, defaults.label_background
        ),
        column_id_background=_validate_color(
            raw, "column_id_background", location, defaults.column_id_background
        ),
        comment_background=_validate_color(
            raw, "comment_background", location, defaults.comment_background
        ),
        table_id_font_color=_validate_color(
            raw, "table_id_font_color", location, defaults.table_id_font_color
        ),
        table_comment_font_color=_validate_color(
            raw, "table_comment_font_color", location, defaults.table_comment_font_color
        ),
        border=_optional_bool(raw, "border", location, defaults.border),
    )


def _load_app(raw_value: Any) -> AppSettings:
    if raw_value is None:
        raw: Mapping[str, Any] = {}
    else:
        raw = _require_mapping(raw_value, "app")
    style = _load_style(raw.get("style"), "app.style")
    return AppSettings(style=style)


def _parse_config(data: Any, source_path: str | None) -> VegaConfig:
    root = _require_mapping(data, "The top-level Vega configuration")
    if "connections" not in root:
        raise ConfigError('Missing required configuration key "connections".')
    raw_connections = _require_mapping(root["connections"], "connections")
    if not raw_connections:
        raise ConfigError("connections must contain at least one named connection.")
    connections: dict[str, ConnectionDefinition] = {}
    for name, raw_connection in raw_connections.items():
        if not isinstance(name, str) or not name.strip():
            raise ConfigError("Every connection name must be a non-empty string.")
        if "\r" in name or "\n" in name:
            raise ConfigError("Connection names must not contain line breaks.")
        connections[name] = _load_connection(name, raw_connection)

    app = _load_app(root.get("app"))
    raw_tables = _require_mapping(root.get("tables", {}), "tables")
    tables: dict[str, TableDefinition] = {}
    for table_id, raw_table in raw_tables.items():
        if not isinstance(table_id, str):
            raise ConfigError("Every table ID must be a string.")
        tables[table_id] = _load_table(
            table_id,
            raw_table,
            connection_names=set(connections),
            app=app,
        )
    return VegaConfig(
        connections=connections,
        tables=tables,
        app=app,
        source_path=source_path,
    )


def resolve_config_path(path: str | os.PathLike[str] | None = None) -> Path:
    """Resolve an explicit path, VEGA_CONFIG, or the default config path."""
    if path is not None:
        candidate = Path(path).expanduser()
    elif os.environ.get("VEGA_CONFIG"):
        candidate = Path(os.environ["VEGA_CONFIG"]).expanduser()
    else:
        candidate = DEFAULT_CONFIG_PATH
    if not candidate.is_absolute():
        candidate = (Path.cwd() / candidate).resolve()
    return candidate


def load_config(path: str | os.PathLike[str] | None = None) -> VegaConfig:
    """Read and validate Vega's external UTF-8 JSON configuration."""
    config_path = resolve_config_path(path)
    try:
        raw_text = config_path.read_text(encoding="utf-8-sig")
    except FileNotFoundError as exc:
        raise ConfigError(
            f'Vega configuration file was not found: "{config_path}". '
            "Set VEGA_CONFIG or create config/vega.json from config/vega.example.json."
        ) from exc
    except (OSError, UnicodeError) as exc:
        raise ConfigError(
            f'Vega could not read configuration file "{config_path}" as UTF-8: {exc}'
        ) from exc

    try:
        data = json.loads(raw_text)
    except json.JSONDecodeError as exc:
        raise ConfigError(
            f'Vega configuration file "{config_path}" is not valid JSON: '
            f"{exc.msg} at line {exc.lineno}, column {exc.colno}."
        ) from exc

    try:
        expanded = _expand_environment(data)
    except ConfigError:
        raise
    return _parse_config(expanded, str(config_path))
