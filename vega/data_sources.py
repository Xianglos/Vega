"""Data-source selection shared by the Excel Ribbon and Python operations.

The Ribbon is driven by VBA. VBA stores the selected connection name and reads
a small UTF-16 cache of connection names produced by Python. Operations receive
the Ribbon's current selection index explicitly, so each open Excel instance
keeps its own selection even though the preference file is shared per user.
"""

from __future__ import annotations

import os
from pathlib import Path
from typing import TYPE_CHECKING, Sequence

from vega.errors import ConfigError

if TYPE_CHECKING:
    from vega.config import VegaConfig

RIBBON_FORMAT_VERSION = "VEGA-DATA-SOURCES-1"
RIBBON_FILE_NAME = "ribbon_data_sources.txt"
SELECTED_SOURCE_FILE_NAME = "selected_data_source.txt"


def state_directory() -> Path:
    """Return the per-user directory holding Ribbon state files."""
    override = (os.environ.get("VEGA_STATE_DIR") or "").strip()
    if override:
        return Path(override)
    local_app_data = (os.environ.get("LOCALAPPDATA") or "").strip()
    if local_app_data:
        return Path(local_app_data) / "Vega"
    return Path.home() / "AppData" / "Local" / "Vega"


def ribbon_state_path() -> Path:
    """Return the file read by the VBA Ribbon callbacks."""
    return state_directory() / RIBBON_FILE_NAME


def selected_source_path() -> Path:
    """Return the file in which VBA stores the selected connection name."""
    return state_directory() / SELECTED_SOURCE_FILE_NAME


def read_selected_connection() -> str | None:
    """Return the saved connection name, ignoring missing or unreadable state."""
    try:
        value = selected_source_path().read_text(encoding="utf-16")
    except (OSError, UnicodeError):
        return None
    return value or None


def select_connection(
    config: "VegaConfig", source_index: int | None = None
) -> str:
    """Resolve the active connection name for an operation.

    A non-negative index is the Ribbon selection and refers to an entry in the
    configured ``connections`` mapping. Without one (including direct Python
    calls), the saved name is used when it still exists, followed by ``main``
    if present, and finally the first configured connection.
    """
    names = tuple(config.connections)
    if source_index is not None and source_index >= 0:
        if source_index >= len(names):
            raise ConfigError(
                f'Data source index {source_index} is not available: the configuration '
                f"defines {len(names)} connection(s). Restart Excel to reload the data sources."
            )
        return names[source_index]

    saved = read_selected_connection()
    if saved is not None and saved in config.connections:
        return saved
    if "main" in config.connections:
        return "main"
    return names[0]


def _write_text(path: Path, text: str, encoding: str) -> None:
    """Replace a small state file atomically, tolerating concurrent readers."""
    path.parent.mkdir(parents=True, exist_ok=True)
    temporary = path.with_name(f"{path.name}.{os.getpid()}.tmp")
    try:
        temporary.write_text(text, encoding=encoding)
        os.replace(temporary, path)
    finally:
        try:
            temporary.unlink()
        except OSError:
            pass


def _write_ribbon_state(names: Sequence[str], selected_index: int) -> None:
    """Write the UTF-16 file consumed by the VBA Ribbon callbacks.

    The first line identifies the format, followed by the item count and the
    zero-based selected index. One display label follows per item.
    """
    labels = [name.replace("\r", " ").replace("\n", " ") for name in names]
    lines = [RIBBON_FORMAT_VERSION, str(len(names)), str(selected_index), *labels]
    _write_text(ribbon_state_path(), "\n".join(lines) + "\n", "utf-16")


def refresh_ribbon_state() -> None:
    """Rebuild the Ribbon connection list from the current configuration.

    This runs while the Ribbon is loading. Configuration problems must not
    break Excel or show a popup there, so failures simply expose an empty list;
    a subsequent toolbar operation reports the configuration error normally.
    """
    try:
        from vega.config import load_config

        config = load_config()
        names = tuple(config.connections)
        selected = select_connection(config)
        selected_index = names.index(selected)
    except Exception:
        names = ()
        selected_index = -1
    try:
        _write_ribbon_state(names, selected_index)
    except OSError:
        # Ribbon state is a convenience. Operation commands resolve and report
        # configuration errors independently, and an unwritable state file must
        # not prevent Excel from loading the add-in.
        pass
