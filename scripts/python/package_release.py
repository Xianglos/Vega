"""Assemble a self-contained, end-user Vega release ZIP from existing builds.

This script does not build ``Vega.xlam`` and does not compile Python packages.
It packages:

* the prebuilt ``addin/Vega.xlam``;
* a portable CPython runtime copied from the base interpreter behind the active
  virtual environment;
* only the installed distributions needed by Vega at runtime;
* Vega's Python source and a minimal user-facing installer.

Run it with the project's ``.venv`` Python (``package-release.ps1`` does this).
The local ``config/vega.json``, developer documentation, tests, pip/build
tooling and unused project dependencies are never placed in the release.
"""

from __future__ import annotations

import argparse
import hashlib
import importlib.metadata as importlib_metadata
import os
import platform
import re
import shutil
import struct
import subprocess
import sys
import zipfile
from collections import deque
from pathlib import Path
from typing import Iterable

try:
    import tomllib
except ImportError:  # Python 3.10
    try:
        from pip._vendor import tomli as tomllib
    except ImportError:  # pragma: no cover - only an unusual Python 3.10 env
        tomllib = None  # type: ignore[assignment]

try:
    from packaging.markers import default_environment
    from packaging.requirements import Requirement
    from packaging.utils import canonicalize_name
except ImportError as exc:  # pragma: no cover - packaging ships with pip
    raise SystemExit(
        "The packaging library is required. Run this script with the project's "
        ".venv Python (or install packaging) and try again."
    ) from exc


PROJECT_ROOT = Path(__file__).resolve().parents[2]
DEFAULT_XLAM = PROJECT_ROOT / "addin" / "Vega.xlam"
DEFAULT_OUTPUT_DIR = PROJECT_ROOT / "dist"

# These are the only project.dependencies that Vega actually imports at run
# time. pandas and openpyxl are deliberately not runtime roots: the current
# code uses neither for its Excel I/O. openpyxl is only a fallback used while
# building the add-in; pandas is currently unused.
RUNTIME_ROOT_DISTRIBUTIONS = ("SQLAlchemy", "PyMySQL", "oracledb", "xlwings", "pywin32")

_STDLIB_EXCLUDED_DIRS = {
    "site-packages",
    "test",
    "idlelib",
    "ensurepip",
    "pydoc_data",
    "turtledemo",
    "venv",
    "__pycache__",
}

_DISTRIBUTION_EXCLUDED_SUFFIXES = {".pyc", ".pyo", ".chm"}

_INSTALL_PS1 = r"""[CmdletBinding()]
param(
    [switch]$Yes,
    [switch]$CheckOnly
)

# Per-user Vega installer for the portable release.
#
# It copies the prebuilt add-ins into the Excel XLSTART directory, points the
# xlwings add-in at the bundled runtime, and creates the initial Vega config.
# It does not install Python, Excel, a database, pip packages, or build any files.

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

$script:Root = (Resolve-Path -LiteralPath $PSScriptRoot).Path
$script:RuntimePython = Join-Path $script:Root "runtime\python.exe"
$script:VegaAddin = Join-Path $script:Root "addin\Vega.xlam"
$script:XlwingsAddin = Join-Path $script:Root "addin\xlwings.xlam"
$script:ConfigExample = Join-Path $script:Root "config\vega.example.json"
$script:ConfigPath = Join-Path $script:Root "config\vega.json"
$script:VegaCommands = Join-Path $script:Root "vega\commands.py"

function Write-Section {
    param([string]$Title)
    Write-Host ""
    Write-Host ("=== " + $Title + " ===") -ForegroundColor Cyan
}

function Fail {
    param([string]$Message)
    throw $Message
}

try {
    Write-Section "Vega installer"
    Write-Host ("Release folder: " + $script:Root)

    foreach ($requiredFile in @(
        $script:RuntimePython,
        $script:VegaAddin,
        $script:XlwingsAddin,
        $script:ConfigExample,
        $script:VegaCommands
    )) {
        if (-not (Test-Path -LiteralPath $requiredFile -PathType Leaf)) {
            Fail ("The release is incomplete; required file was not found: " + $requiredFile)
        }
    }

    if ([string]::IsNullOrWhiteSpace($env:APPDATA)) {
        Fail "APPDATA is not available. Run this installer as a normal signed-in user."
    }
    $localAppData = $env:LOCALAPPDATA
    if ([string]::IsNullOrWhiteSpace($localAppData)) {
        $localAppData = Join-Path $env:USERPROFILE "AppData\Local"
    }

    $xlstart = Join-Path $env:APPDATA "Microsoft\Excel\XLSTART"
    $targetVega = Join-Path $xlstart "Vega.xlam"
    $targetXlwings = Join-Path $xlstart "xlwings.xlam"
    $targetConf = Join-Path $xlstart "xlwings.conf"
    $otherXlwings = Join-Path $env:APPDATA "Microsoft\AddIns\xlwings.xlam"
    $backupRoot = Join-Path $localAppData "Vega\backup"

    Write-Host "Checking the bundled Python runtime..."
    $probeCode = "import pathlib, sys; import sqlalchemy, pymysql, oracledb, cryptography, xlwings, win32com.client, tkinter; import vega, vega.commands, vega.database, vega.backends.oracle, vega.excel_gateway, vega.ui; from vega.operations import delete, fetch, insert, insert_all; from vega.config import DEFAULT_CONFIG_PATH; assert pathlib.Path(vega.__file__).resolve().parent == pathlib.Path.cwd().resolve() / 'vega'; assert DEFAULT_CONFIG_PATH.resolve() == pathlib.Path.cwd().resolve() / 'config' / 'vega.json'; assert (pathlib.Path(xlwings.__file__).resolve().parent / 'addin' / 'xlwings.xlam').is_file(); assert tkinter.Tcl().eval('info patchlevel'); print('Vega runtime check OK: ' + vega.__version__ + ' / Python ' + sys.version.split()[0])"
    $previousLocation = Get-Location
    try {
        Set-Location -LiteralPath $script:Root
        $ErrorActionPreference = "Continue"
        $probeOutput = & $script:RuntimePython -B -I -c $probeCode 2>&1
        $probeExit = $LASTEXITCODE
        $ErrorActionPreference = "Stop"
    } finally {
        Set-Location -LiteralPath $previousLocation
    }
    $probeText = (@($probeOutput) | ForEach-Object { [string]$_ }) -join [Environment]::NewLine
    if ($probeExit -ne 0 -or $probeText -notmatch "Vega runtime check OK") {
        Fail ("The bundled Python runtime could not be started. This release may be damaged, or Windows may have blocked a DLL. Details: " + $probeText)
    }
    Write-Host $probeText -ForegroundColor Green

    $xlProcesses = @(Get-Process -Name EXCEL -ErrorAction SilentlyContinue)
    Write-Host ""
    Write-Host "The installer will make these changes for the current user:"
    Write-Host ("  1. Copy Vega.xlam to " + $targetVega)
    Write-Host ("  2. Copy the bundled xlwings.xlam to " + $targetXlwings)
    Write-Host ("  3. Configure xlwings in " + $targetConf)
    Write-Host ("     INTERPRETER_WIN = " + $script:RuntimePython)
    Write-Host ("     PYTHONPATH      = " + $script:Root)
    if (Test-Path -LiteralPath $script:ConfigPath -PathType Leaf) {
        Write-Host ("  4. Keep your existing configuration: " + $script:ConfigPath)
    } else {
        Write-Host ("  4. Create the initial configuration from the example: " + $script:ConfigPath)
    }
    Write-Host "Existing xlwings.xlam and xlwings.conf in XLSTART will be backed up first."
    Write-Host "Administrator rights are not required. No Python, Excel, or database server installation is performed."

    if (Test-Path -LiteralPath $otherXlwings -PathType Leaf) {
        Write-Host ""
        Write-Host ("WARNING: Another xlwings.xlam exists at " + $otherXlwings) -ForegroundColor Yellow
        Write-Host "If Excel reports an xlwings conflict or Vega cannot start Python, disable the older xlwings add-in and restart Excel." -ForegroundColor Yellow
    }

    if ($CheckOnly) {
        Write-Host ""
        Write-Host "CheckOnly mode: no files were changed." -ForegroundColor Yellow
        exit 0
    }

    if ($xlProcesses.Count -gt 0) {
        Fail "Microsoft Excel is running. Save your work, close every Excel window, and run install.ps1 again."
    }

    if (-not $Yes) {
        Write-Host ""
        $confirmation = Read-Host "Proceed with installation? Type YES to continue"
        if ([string]::IsNullOrWhiteSpace($confirmation) -or $confirmation.Trim().ToLowerInvariant() -notin @("y", "yes")) {
            Write-Host "Installation cancelled. No changes were made." -ForegroundColor Yellow
            exit 0
        }
    }

    Write-Section "Installing"
    New-Item -ItemType Directory -Force -Path $xlstart | Out-Null

    $filesToBackup = @($targetVega, $targetXlwings, $targetConf)
    $existingFiles = @($filesToBackup | Where-Object { Test-Path -LiteralPath $_ -PathType Leaf })
    if ($existingFiles.Count -gt 0) {
        $backupDirectory = Join-Path $backupRoot (Get-Date -Format "yyyyMMdd-HHmmss-fff")
        New-Item -ItemType Directory -Force -Path $backupDirectory | Out-Null
        foreach ($existingFile in $existingFiles) {
            $backupName = Split-Path -Leaf $existingFile
            Copy-Item -LiteralPath $existingFile -Destination (Join-Path $backupDirectory $backupName) -Force
        }
        Write-Host ("Previous files backed up to: " + $backupDirectory)
    }

    Copy-Item -LiteralPath $script:VegaAddin -Destination $targetVega -Force
    Copy-Item -LiteralPath $script:XlwingsAddin -Destination $targetXlwings -Force
    foreach ($installedAddin in @($targetVega, $targetXlwings)) {
        try {
            Unblock-File -LiteralPath $installedAddin -ErrorAction Stop
        } catch {
            Write-Host ("Note: could not remove the download-block marker from " + $installedAddin + ": " + $_.Exception.Message) -ForegroundColor Yellow
        }
    }

    # xlwings reads a directory-level xlwings.conf from xlwings.xlam's own
    # folder before the per-user ~/.xlwings/xlwings.conf. Writing this file in
    # XLSTART therefore selects the portable runtime without overwriting the
    # user's global xlwings settings.
    $configLines = [string[]]@(
        ('"INTERPRETER_WIN","' + $script:RuntimePython + '"'),
        ('"PYTHONPATH","' + $script:Root + '"')
    )
    [System.IO.File]::WriteAllLines($targetConf, $configLines, [System.Text.Encoding]::Default)
    Write-Host ("Configured xlwings: " + $targetConf)

    if (-not (Test-Path -LiteralPath $script:ConfigPath -PathType Leaf)) {
        Copy-Item -LiteralPath $script:ConfigExample -Destination $script:ConfigPath -Force
        Write-Host ("Created initial configuration: " + $script:ConfigPath) -ForegroundColor Green
    } else {
        Write-Host ("Kept existing configuration: " + $script:ConfigPath)
    }

    Write-Section "Installed"
    Write-Host "Vega and its bundled xlwings add-in are installed in Excel's XLSTART folder." -ForegroundColor Green
    Write-Host ""
    Write-Host "Next steps:"
    Write-Host ("  1. Edit " + $script:ConfigPath + " for your MySQL or Oracle connection.")
    Write-Host '     If you use the ${VEGA_DB_PASSWORD} placeholder, set that environment variable.'
    Write-Host "  2. Start Excel. If Excel asks about macros or add-ins, allow Vega and xlwings."
    Write-Host "  3. The Vega tab should appear on the ribbon."
    Write-Host ""
    Write-Host "Do not move or rename this release folder after installation. If you do, run install.ps1 again."
    exit 0
} catch {
    Write-Host ""
    Write-Host ("[ERROR] " + $_.Exception.Message) -ForegroundColor Red
    exit 1
}
"""


class ReleaseError(RuntimeError):
    """A release input or validation failed."""


def _load_toml(path: Path) -> dict:
    if tomllib is None:
        raise ReleaseError(
            "No TOML parser is available. Run this script with Python 3.11+ "
            "or a Python whose pip bundles tomli."
        )
    try:
        with path.open("rb") as stream:
            return tomllib.load(stream)
    except OSError as exc:
        raise ReleaseError(f'Could not read "{path}": {exc}') from exc
    except Exception as exc:
        raise ReleaseError(f'Invalid TOML in "{path}": {exc}') from exc


def _read_project_metadata(project_root: Path) -> tuple[str, list[Requirement]]:
    pyproject_path = project_root / "pyproject.toml"
    data = _load_toml(pyproject_path)
    project = data.get("project", {})
    version = project.get("version")
    if not isinstance(version, str) or not version.strip():
        raise ReleaseError(f'"{pyproject_path}" does not define project.version.')
    raw_dependencies = project.get("dependencies", [])
    if not isinstance(raw_dependencies, list):
        raise ReleaseError(f'"{pyproject_path}" project.dependencies must be an array.')
    try:
        dependencies = [Requirement(value) for value in raw_dependencies]
    except Exception as exc:
        raise ReleaseError(
            f'Invalid project.dependencies entry in "{pyproject_path}": {exc}'
        ) from exc

    init_path = project_root / "vega" / "__init__.py"
    try:
        init_text = init_path.read_text(encoding="utf-8")
    except OSError as exc:
        raise ReleaseError(f'Could not read "{init_path}": {exc}') from exc
    match = re.search(
        r'^__version__\s*=\s*["\']([^"\']+)["\']', init_text, flags=re.MULTILINE
    )
    if match is None:
        raise ReleaseError(f'Could not find __version__ in "{init_path}".')
    if match.group(1) != version:
        raise ReleaseError(
            "Version mismatch: pyproject.toml declares "
            f'"{version}", but vega/__init__.py declares "{match.group(1)}".'
        )
    return version, dependencies


def _safe_component(value: str) -> str:
    cleaned = re.sub(r"[^0-9A-Za-z._-]+", "-", value.strip())
    cleaned = cleaned.strip(".-") or "0"
    return cleaned


def _runtime_architecture() -> str:
    machine = platform.machine().lower()
    pointer_bits = struct.calcsize("P") * 8
    if machine in {"arm64", "aarch64"}:
        return "arm64" if pointer_bits == 64 else "arm"
    if pointer_bits == 64:
        return "x64"
    if pointer_bits == 32:
        return "x86"
    return _safe_component(machine)


def _find_python_home() -> Path:
    home = Path(sys.base_prefix).resolve()
    if os.name != "nt":
        raise ReleaseError("This packager currently targets Windows portable releases.")
    if not (home / "python.exe").is_file():
        raise ReleaseError(f'Python home has no python.exe: "{home}"')
    if not (home / "Lib" / "os.py").is_file():
        raise ReleaseError(
            f'Python home does not contain a full standard library: "{home}"'
        )
    if not (home / "DLLs" / "_tkinter.pyd").is_file() or not (
        home / "tcl" / "tcl8.6"
    ).is_dir():
        raise ReleaseError(
            "The Python home used to assemble the release has no Tk/Tcl runtime. "
            "Vega needs tkinter for the InsertAll confirmation dialog. Use an "
            "official Windows Python installation with Tcl/Tk and retry."
        )
    return home


def _requirement_applies(requirement: Requirement, extras: Iterable[str]) -> bool:
    if requirement.marker is None:
        return True
    environment = default_environment()
    candidates = {""}
    candidates.update(extras)
    for extra in candidates:
        environment["extra"] = extra
        if requirement.marker.evaluate(environment):
            return True
    return False


def _collect_runtime_distributions(
    declared_dependencies: list[Requirement],
) -> dict[str, importlib_metadata.Distribution]:
    """Return the installed, platform-applicable dependency closure by name."""
    by_name = {
        canonicalize_name(requirement.name): requirement
        for requirement in declared_dependencies
    }
    root_requirements: list[Requirement] = []
    for distribution_name in RUNTIME_ROOT_DISTRIBUTIONS:
        canonical_name = canonicalize_name(distribution_name)
        requirement = by_name.get(canonical_name)
        if requirement is None:
            raise ReleaseError(
                f'Runtime dependency "{distribution_name}" is not declared in '
                "pyproject.toml project.dependencies."
            )
        # The marker of a direct dependency still has to apply to this host.
        if not _requirement_applies(requirement, ()):
            continue
        root_requirements.append(requirement)

    installed: dict[str, importlib_metadata.Distribution] = {}
    pending: deque[Requirement] = deque(root_requirements)
    needed_extras: dict[str, set[str]] = {}
    processed_extras: dict[str, set[str]] = {}

    while pending:
        requirement = pending.popleft()
        canonical_name = canonicalize_name(requirement.name)
        try:
            distribution = installed.get(canonical_name)
            if distribution is None:
                distribution = importlib_metadata.distribution(requirement.name)
                installed[canonical_name] = distribution
        except importlib_metadata.PackageNotFoundError as exc:
            raise ReleaseError(
                f'Runtime dependency "{requirement.name}" is not installed in the '
                "packaging Python environment. Prepare the project .venv first."
            ) from exc

        if not requirement.specifier.contains(distribution.version, prereleases=True):
            raise ReleaseError(
                f'Installed {requirement.name} {distribution.version} does not '
                f'satisfy "{requirement}".'
            )

        requested_extras = {
            canonicalize_name(extra) for extra in requirement.extras
        }
        first_visit = canonical_name not in needed_extras
        existing_extras = needed_extras.setdefault(canonical_name, set())
        changed = first_visit or not requested_extras.issubset(existing_extras)
        existing_extras.update(requested_extras)
        already_processed = processed_extras.get(canonical_name, set())
        if not changed and existing_extras.issubset(already_processed):
            continue
        processed_extras.setdefault(canonical_name, set()).update(existing_extras)

        for requirement_text in distribution.requires or []:
            dependency = Requirement(requirement_text)
            if _requirement_applies(dependency, processed_extras[canonical_name]):
                pending.append(dependency)

    return {name: installed[name] for name in sorted(needed_extras)}


def _copy_file(source: Path, destination: Path) -> None:
    destination.parent.mkdir(parents=True, exist_ok=True)
    shutil.copy2(source, destination)


def _copy_stdlib_tree(source: Path, destination: Path, excluded_top_level: set[str]) -> None:
    source_resolved = source.resolve()

    def ignore(directory: str, names: list[str]) -> set[str]:
        ignored = {
            name
            for name in names
            if name == "__pycache__" or name.endswith((".pyc", ".pyo"))
        }
        if Path(directory).resolve() == source_resolved:
            ignored.update(name for name in names if name in excluded_top_level)
        return ignored

    shutil.copytree(source, destination, ignore=ignore, dirs_exist_ok=True)


def _copy_python_runtime(python_home: Path, runtime_dir: Path) -> None:
    runtime_dir.mkdir(parents=True, exist_ok=True)
    for name in ("python.exe", "pythonw.exe", "LICENSE.txt"):
        source = python_home / name
        if source.is_file():
            _copy_file(source, runtime_dir / name)
    for source in sorted(python_home.glob("*.dll")):
        if source.is_file():
            _copy_file(source, runtime_dir / source.name)

    for directory in ("DLLs", "tcl"):
        source = python_home / directory
        if not source.is_dir():
            raise ReleaseError(f'Required Python runtime directory is missing: "{source}"')
        _copy_stdlib_tree(source, runtime_dir / directory, set())

    source_lib = python_home / "Lib"
    destination_lib = runtime_dir / "Lib"
    _copy_stdlib_tree(source_lib, destination_lib, _STDLIB_EXCLUDED_DIRS)
    (destination_lib / "site-packages").mkdir(parents=True, exist_ok=True)


def _copy_runtime_distributions(
    distributions: dict[str, importlib_metadata.Distribution],
    runtime_dir: Path,
) -> None:
    site_packages = runtime_dir / "Lib" / "site-packages"
    site_packages.mkdir(parents=True, exist_ok=True)
    copied_files: set[str] = set()
    for canonical_name, distribution in distributions.items():
        files = list(distribution.files or [])
        if not files:
            raise ReleaseError(
                f'Distribution "{canonical_name}" has no RECORD file, so its files '
                "cannot be copied safely."
            )
        for relative in files:
            parts = tuple(relative.parts)
            if any(part == ".." for part in parts):
                # Console scripts and similar files live outside site-packages
                # (for example .venv/Scripts). A portable runtime does not need
                # those entry-point wrappers.
                continue
            if relative.suffix.lower() in _DISTRIBUTION_EXCLUDED_SUFFIXES:
                continue
            if any(part == "__pycache__" for part in parts):
                continue
            source = Path(distribution.locate_file(relative))
            if not source.is_file():
                if relative.suffix.lower() in {".pyc", ".pyo"}:
                    continue
                raise ReleaseError(
                    f'File listed for "{canonical_name}" is missing: "{source}"'
                )
            destination_key = relative.as_posix().lower()
            if destination_key in copied_files:
                continue
            copied_files.add(destination_key)
            _copy_file(source, site_packages.joinpath(*parts))

    # The application stays at the release root, next to config/. This makes
    # Path(__file__).resolve().parents[1] / "config"/"vega.json" resolve to the
    # end-user config without depending on an editable pip install. A relative
    # .pth entry avoids baking the build machine's absolute path into the ZIP.
    (site_packages / "vega-runtime.pth").write_text(
        "..\\..\\..\\\n", encoding="ascii", newline="\n"
    )


def _copy_package_source(source: Path, destination: Path) -> None:
    def ignore(directory: str, names: list[str]) -> set[str]:
        return {
            name
            for name in names
            if name == "__pycache__" or name.endswith((".pyc", ".pyo"))
        }

    shutil.copytree(source, destination, ignore=ignore)


def _validate_addin(path: Path) -> None:
    if not path.is_file():
        raise ReleaseError(
            f'The built Vega add-in was not found: "{path}". Build addin/Vega.xlam '
            "first; this packaging script intentionally does not build it."
        )
    try:
        with zipfile.ZipFile(path, "r") as archive:
            names = set(archive.namelist())
            required = {"[Content_Types].xml", "_rels/.rels", "customUI14.xml"}
            missing = required - names
            if missing:
                raise ReleaseError(
                    f'"{path}" is not a Vega add-in; missing OOXML/ribbon parts: '
                    + ", ".join(sorted(missing))
                )
            if not any(name.endswith("vbaProject.bin") for name in names):
                raise ReleaseError(
                    f'"{path}" does not contain xl/vbaProject.bin; it has no VBA macros.'
                )
            ribbon = archive.read("customUI14.xml").decode("utf-8", errors="replace")
            if (
                "VegaFetch" not in ribbon
                or "VegaInsertAll" not in ribbon
                or "vegaDataSourceDropDown" not in ribbon
            ):
                raise ReleaseError(
                    f'"{path}" does not look like the current Vega ribbon '
                    "(VegaFetch, VegaInsertAll or the Data Source dropdown is missing)."
                )
    except zipfile.BadZipFile as exc:
        raise ReleaseError(f'"{path}" is not a valid .xlam/ZIP file.') from exc


def _find_xlwings_addin(distributions: dict[str, importlib_metadata.Distribution]) -> Path:
    xlwings_distribution = distributions.get("xlwings")
    if xlwings_distribution is None:
        raise ReleaseError("xlwings is missing from the resolved runtime dependencies.")
    candidate = Path(
        xlwings_distribution.locate_file(Path("xlwings") / "addin" / "xlwings.xlam")
    )
    if not candidate.is_file():
        raise ReleaseError(
            f'The official xlwings add-in is missing from the installed xlwings package: "{candidate}"'
        )
    return candidate


def _run_runtime_probe(package_root: Path) -> str:
    runtime_python = package_root / "runtime" / "python.exe"
    probe = "\n".join(
        [
            "import pathlib, sys",
            "import sqlalchemy, pymysql, oracledb, cryptography, xlwings, win32com.client, tkinter",
            "import vega, vega.commands, vega.data_sources, vega.database, vega.backends.oracle, vega.excel_gateway, vega.ui",
            "from vega.operations import delete, fetch, insert, insert_all",
            "from vega.config import DEFAULT_CONFIG_PATH",
            "root = pathlib.Path.cwd().resolve()",
            "assert pathlib.Path(vega.__file__).resolve().parent == root / 'vega', vega.__file__",
            "assert DEFAULT_CONFIG_PATH.resolve() == root / 'config' / 'vega.json', DEFAULT_CONFIG_PATH",
            "assert (pathlib.Path(xlwings.__file__).resolve().parent / 'addin' / 'xlwings.xlam').is_file()",
            "assert tkinter.Tcl().eval('info patchlevel')",
            "print('Vega runtime check OK:', vega.__version__, sys.version.split()[0])",
        ]
    )
    environment = os.environ.copy()
    for variable in ("PYTHONPATH", "PYTHONHOME", "PYTHONSTARTUP"):
        environment.pop(variable, None)
    environment["PYTHONDONTWRITEBYTECODE"] = "1"
    completed = subprocess.run(
        [str(runtime_python), "-B", "-I", "-c", probe],
        cwd=str(package_root),
        env=environment,
        stdout=subprocess.PIPE,
        stderr=subprocess.STDOUT,
        text=True,
        encoding="utf-8",
        errors="replace",
        check=False,
    )
    if completed.returncode != 0:
        raise ReleaseError(
            "The assembled portable runtime failed its isolated import check:\n"
            + completed.stdout.strip()
        )
    return completed.stdout.strip()


def _remove_bytecode_caches(package_root: Path) -> None:
    for directory in sorted(
        (path for path in package_root.rglob("__pycache__") if path.is_dir()),
        key=lambda path: len(path.parts),
        reverse=True,
    ):
        shutil.rmtree(directory)


def _assert_release_is_safe(package_root: Path) -> None:
    forbidden_exact = {
        "config/vega.json",
        "pyproject.toml",
        "addin/Vega.bas",
        "addin/customUI14.xml",
    }
    forbidden_dirs = {".venv", ".git", "tests", "docs", "scripts"}
    for path in package_root.rglob("*"):
        relative = path.relative_to(package_root).as_posix()
        if relative in forbidden_exact:
            raise ReleaseError(f'Unsafe/developer file ended up in release: "{relative}"')
        if path.name in {"__pycache__"} or path.suffix.lower() in {".pyc", ".pyo"}:
            raise ReleaseError(f'Compiled cache file ended up in release: "{relative}"')
        top_level = path.relative_to(package_root).parts[0]
        if top_level in forbidden_dirs:
            raise ReleaseError(f'Developer-only directory ended up in release: "{relative}"')
    for distribution_name in ("pandas", "numpy", "openpyxl", "pip", "setuptools", "wheel"):
        if (package_root / "runtime" / "Lib" / "site-packages" / distribution_name).exists():
            raise ReleaseError(
                f'Unneeded distribution "{distribution_name}" ended up in the portable runtime.'
            )


def _hash_file(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as stream:
        for block in iter(lambda: stream.read(1024 * 1024), b""):
            digest.update(block)
    return digest.hexdigest()


def _write_checksums(package_root: Path) -> None:
    lines: list[str] = []
    for path in sorted(
        (candidate for candidate in package_root.rglob("*") if candidate.is_file()),
        key=lambda candidate: candidate.relative_to(package_root).as_posix(),
    ):
        relative = path.relative_to(package_root).as_posix()
        if relative == "SHA256SUMS.txt":
            continue
        lines.append(f"{_hash_file(path)}  {relative}")
    (package_root / "SHA256SUMS.txt").write_text(
        "\n".join(lines) + "\n", encoding="utf-8", newline="\n"
    )


def _write_zip(package_root: Path, archive_path: Path) -> None:
    temporary = archive_path.with_name(archive_path.name + ".tmp")
    archive_prefix = package_root.name
    try:
        with zipfile.ZipFile(
            temporary, "w", compression=zipfile.ZIP_DEFLATED, compresslevel=9
        ) as archive:
            for path in sorted(
                (candidate for candidate in package_root.rglob("*") if candidate.is_file()),
                key=lambda candidate: candidate.relative_to(package_root).as_posix(),
            ):
                relative = path.relative_to(package_root).as_posix()
                archive.write(path, f"{archive_prefix}/{relative}")
        os.replace(temporary, archive_path)
    finally:
        try:
            temporary.unlink()
        except OSError:
            pass


def _write_sha256_sidecar(archive_path: Path, digest: str) -> Path:
    sidecar = archive_path.with_name(archive_path.name + ".sha256")
    sidecar.write_text(f"{digest}  {archive_path.name}\n", encoding="ascii", newline="\n")
    return sidecar


def _cleanup_staging(path: Path) -> None:
    def handle_error(function, failed_path, exc_info) -> None:  # pragma: no cover
        try:
            os.chmod(failed_path, 0o700)
            function(failed_path)
        except OSError:
            print(f"WARNING: Could not remove staging path: {failed_path}", file=sys.stderr)

    if path.exists():
        if sys.version_info >= (3, 12):
            shutil.rmtree(path, onexc=handle_error)
        else:  # pragma: no cover - Python 3.10/3.11
            shutil.rmtree(
                path,
                onerror=lambda function, failed_path, exc_info: handle_error(
                    function, failed_path, exc_info
                ),
            )


def package_release(
    *,
    project_root: Path,
    xlam_path: Path,
    output_dir: Path,
    force: bool = False,
    keep_staging: bool = False,
) -> tuple[Path, Path, str]:
    project_root = project_root.resolve()
    xlam_path = xlam_path.resolve()
    output_dir = output_dir.resolve()
    version, declared_dependencies = _read_project_metadata(project_root)
    _validate_addin(xlam_path)
    python_home = _find_python_home()
    distributions = _collect_runtime_distributions(declared_dependencies)
    xlwings_addin = _find_xlwings_addin(distributions)

    architecture = _runtime_architecture()
    package_name = f"vega-{_safe_component(version)}-win-{architecture}"
    archive_path = output_dir / f"{package_name}.zip"
    staging_base = output_dir / f".{package_name}-staging"
    package_root = staging_base / package_name
    if archive_path.exists() and not force:
        raise ReleaseError(
            f'Output already exists: "{archive_path}". Use --force to replace it.'
        )
    if staging_base.exists() and not force:
        raise ReleaseError(
            f'Staging directory already exists: "{staging_base}". Use --force to replace it.'
        )
    if force:
        for leftover in (
            archive_path,
            archive_path.with_name(archive_path.name + ".sha256"),
            staging_base,
        ):
            if leftover.is_dir():
                _cleanup_staging(leftover)
            elif leftover.exists():
                leftover.unlink()

    created_staging = False
    try:
        try:
            output_dir.mkdir(parents=True, exist_ok=True)
            package_root.mkdir(parents=True, exist_ok=False)
            created_staging = True
        except OSError as exc:
            raise ReleaseError(
                f'Could not create release staging under "{output_dir}": {exc}'
            ) from exc

        print(f"Using prebuilt add-in: {xlam_path}")
        print(f"Using Python runtime: {python_home}")
        print(
            "Runtime distributions: "
            + ", ".join(
                f"{name}=={distribution.version}"
                for name, distribution in distributions.items()
            )
        )

        runtime_dir = package_root / "runtime"
        _copy_python_runtime(python_home, runtime_dir)
        _copy_runtime_distributions(distributions, runtime_dir)
        _copy_package_source(project_root / "vega", package_root / "vega")

        addin_destination = package_root / "addin"
        addin_destination.mkdir(parents=True, exist_ok=True)
        _copy_file(xlam_path, addin_destination / "Vega.xlam")
        _copy_file(xlwings_addin, addin_destination / "xlwings.xlam")

        config_destination = package_root / "config"
        config_destination.mkdir(parents=True, exist_ok=True)
        _copy_file(
            project_root / "config" / "vega.example.json",
            config_destination / "vega.example.json",
        )

        (package_root / "install.ps1").write_text(
            _INSTALL_PS1, encoding="utf-8", newline="\r\n"
        )
        _copy_file(
            project_root / "docs" / "发行版使用说明.md", package_root / "README.md"
        )

        (package_root / "VERSION").write_text(
            "\n".join(
                [
                    f"Vega {version}",
                    f"Platform: win-{architecture}",
                    f"Runtime: CPython {platform.python_version()}",
                ]
            )
            + "\n",
            encoding="utf-8",
            newline="\n",
        )

        probe_result = _run_runtime_probe(package_root)
        print(probe_result)
        _remove_bytecode_caches(package_root)
        _assert_release_is_safe(package_root)
        _write_checksums(package_root)
        _write_zip(package_root, archive_path)
        digest = _hash_file(archive_path)
        sidecar = _write_sha256_sidecar(archive_path, digest)
    except ReleaseError:
        if created_staging and not keep_staging:
            _cleanup_staging(staging_base)
        raise
    except Exception as exc:
        if created_staging and not keep_staging:
            _cleanup_staging(staging_base)
        raise ReleaseError(f"Release packaging failed: {exc}") from exc
    finally:
        if created_staging and not keep_staging and staging_base.exists():
            _cleanup_staging(staging_base)

    if keep_staging:
        print(f"Staging kept at: {package_root}")
    return archive_path, sidecar, digest


def _build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description=(
            "Package an existing Vega.xlam plus a portable Python runtime into a "
            "ready-to-use end-user ZIP. This script never builds Vega.xlam."
        )
    )
    parser.add_argument(
        "--xlam",
        type=Path,
        default=DEFAULT_XLAM,
        help="Prebuilt Vega add-in (default: addin/Vega.xlam in the project).",
    )
    parser.add_argument(
        "--output-dir",
        type=Path,
        default=DEFAULT_OUTPUT_DIR,
        help="Directory for the ZIP and its .sha256 file (default: dist/).",
    )
    parser.add_argument(
        "--force",
        action="store_true",
        help="Replace an existing release ZIP/staging directory.",
    )
    parser.add_argument(
        "--keep-staging",
        action="store_true",
        help="Keep the assembled directory beside the ZIP for inspection.",
    )
    return parser


def main(argv: list[str] | None = None) -> int:
    parser = _build_parser()
    args = parser.parse_args(argv)
    try:
        archive_path, sidecar, digest = package_release(
            project_root=PROJECT_ROOT,
            xlam_path=args.xlam,
            output_dir=args.output_dir,
            force=args.force,
            keep_staging=args.keep_staging,
        )
    except ReleaseError as exc:
        print(f"ERROR: {exc}", file=sys.stderr)
        return 1
    print()
    print(f"Release ZIP: {archive_path}")
    print(f"Checksum file: {sidecar}")
    print(f"SHA-256: {digest}")
    print(f"Size: {archive_path.stat().st_size / (1024 * 1024):.1f} MiB")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
