"""List or check the Python requirements declared in pyproject.toml.

Usage:
    python scripts/python/check_requirements.py --list PYPROJECT
    python scripts/python/check_requirements.py [PYPROJECT]

With --list, print a JSON object containing the ``project.dependencies`` and
``build-system.requires`` arrays from PYPROJECT. Without --list, compare every
applicable declaration against the packages installed in this Python
environment and exit with 0 (all satisfied), 1 (missing/unsatisfied), or 2
(the check itself could not run).
"""

from __future__ import annotations

import importlib.metadata as importlib_metadata
import json
import sys
from pathlib import Path
from typing import Any


def _load_toml_module():
    """Return a TOML parser: stdlib on 3.11+, then tomli, then pip's tomli."""
    try:
        import tomllib

        return tomllib
    except ImportError:
        pass

    try:
        import tomli

        return tomli
    except ImportError:
        pass

    try:
        from pip._vendor import tomli

        return tomli
    except ImportError:
        return None


def _load_requirement_class():
    """Use pip's vendored packaging when available, then a normal install."""
    try:
        from pip._vendor.packaging.requirements import Requirement

        return Requirement
    except Exception:
        try:
            from packaging.requirements import Requirement

            return Requirement
        except Exception:
            return None


def _read_declarations(path: Path) -> dict[str, Any]:
    """Read dependency declarations from pyproject.toml without pip running."""
    toml_module = _load_toml_module()
    if toml_module is None:
        raise RuntimeError(
            "No TOML parser is available. Use Python 3.11+, install tomli, "
            "or use a Python whose pip includes its vendored tomli module."
        )

    try:
        with path.open("rb") as stream:
            data = toml_module.load(stream)
    except OSError as exc:
        raise RuntimeError(f'Could not read pyproject file "{path}": {exc}') from exc
    except Exception as exc:
        raise RuntimeError(f'Invalid TOML in "{path}": {exc}') from exc

    build_system = data.get("build-system", {})
    project = data.get("project", {})
    if not isinstance(build_system, dict) or not isinstance(project, dict):
        raise RuntimeError(
            f'"{path}" must contain TOML tables named "build-system" and "project".'
        )

    dependencies = project.get("dependencies", [])
    build_requires = build_system.get("requires", [])
    for name, values in (
        ("project.dependencies", dependencies),
        ("build-system.requires", build_requires),
    ):
        if not isinstance(values, list) or any(
            not isinstance(value, str) or not value.strip() for value in values
        ):
            raise RuntimeError(
                f'"{path}" must declare {name} as an array of non-empty strings.'
            )

    return {"dependencies": dependencies, "buildRequires": build_requires}


def _check_declarations(path: Path) -> int:
    """Check every applicable declaration and print a human-readable report."""
    requirement_class = _load_requirement_class()
    if requirement_class is None:
        print(
            "ERROR: Neither pip's vendored packaging module nor the packaging "
            "package is available. Repair or reinstall pip in this Python environment."
        )
        return 2

    try:
        declarations = _read_declarations(path)
    except RuntimeError as exc:
        print(f"ERROR: {exc}")
        return 2

    missing: list[tuple[str, str | None]] = []
    groups = (
        ("project.dependencies", declarations["dependencies"]),
        ("build-system.requires", declarations["buildRequires"]),
    )
    for group_name, requirements in groups:
        for requirement_text in requirements:
            try:
                requirement = requirement_class(requirement_text)
            except Exception as exc:
                print(
                    f'ERROR: Invalid requirement in "{path}" ({group_name}): '
                    f"{requirement_text!r}. {exc}"
                )
                return 2

            if requirement.marker is not None and not requirement.marker.evaluate():
                continue

            try:
                installed_version = importlib_metadata.version(requirement.name)
            except importlib_metadata.PackageNotFoundError:
                missing.append((str(requirement), None))
                continue

            if not requirement.specifier.contains(installed_version, prereleases=True):
                missing.append((str(requirement), installed_version))

    if missing:
        print("Missing or unsatisfied Python requirements:")
        for requirement_text, installed_version in missing:
            if installed_version is None:
                print(f"  - {requirement_text}")
            else:
                print(f"  - {requirement_text} (installed: {installed_version})")
        return 1

    print("All declared Python requirements are satisfied.")
    return 0


def main(argv: list[str]) -> int:
    """Run the list or check mode for one pyproject.toml path."""
    if len(argv) == 2 and argv[0] == "--list":
        path = Path(argv[1])
        try:
            declarations = _read_declarations(path)
        except RuntimeError as exc:
            print(f"ERROR: {exc}", file=sys.stderr)
            return 2
        print(json.dumps(declarations))
        return 0

    if len(argv) == 1 and argv[0] != "--list":
        return _check_declarations(Path(argv[0]))

    print(
        "Usage: scripts/python/check_requirements.py --list PYPROJECT\n"
        "       scripts/python/check_requirements.py [PYPROJECT]",
        file=sys.stderr,
    )
    return 2


if __name__ == "__main__":
    raise SystemExit(main(sys.argv[1:]))
