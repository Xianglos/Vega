"""One module per toolbar operation, plus shared helpers."""

from __future__ import annotations

from dataclasses import dataclass


@dataclass(frozen=True)
class OperationResult:
    """A message the command layer should show after an operation."""

    level: str
    message: str

    def __post_init__(self) -> None:
        if self.level not in ("info", "warning", "error"):
            raise ValueError(f"Unsupported operation result level: {self.level!r}")
