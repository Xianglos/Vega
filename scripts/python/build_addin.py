"""Build addin/Vega.xlam from addin/Vega.bas and addin/customUI14.xml.

The build uses a separate Excel COM instance. It requires desktop Excel,
pywin32 and the Trust Center setting "Trust access to the VBA project object
model". It does not run any Vega worksheet/database operation.
"""

from __future__ import annotations

import argparse
import os
import tempfile
import zipfile
from datetime import datetime
from pathlib import Path
from xml.etree import ElementTree as ET

PROJECT_ROOT = Path(__file__).resolve().parents[2]
ADDIN_DIR = PROJECT_ROOT / "addin"
DEFAULT_VBA_SOURCE = ADDIN_DIR / "Vega.bas"
DEFAULT_RIBBON = ADDIN_DIR / "customUI14.xml"
DEFAULT_OUTPUT = ADDIN_DIR / "Vega.xlam"

_RIBBON_PART = "customUI14.xml"
_RELS_PART = "_rels/.rels"
_CONTENT_TYPES_PART = "[Content_Types].xml"
_RELATIONSHIPS_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
_CONTENT_TYPES_NS = "http://schemas.openxmlformats.org/package/2006/content-types"
_RIBBON_RELATIONSHIP_TYPES = {
    "http://schemas.microsoft.com/office/2006/relationships/ui/extensibility",
    "http://schemas.microsoft.com/office/2007/relationships/ui/extensibility",
}
_RIBBON_RELATIONSHIP_TYPE = (
    "http://schemas.microsoft.com/office/2007/relationships/ui/extensibility"
)
_XL_OPEN_XML_ADDIN = 55


def _use_isolated_temp_directory(temp_root: Path) -> None:
    """Point this process at a fresh temp dir, avoiding stale %TEMP%\\gen_py."""
    os.environ["TEMP"] = str(temp_root)
    os.environ["TMP"] = str(temp_root)
    # Clear a cached value in case another imported module already asked for it.
    tempfile.tempdir = None


def _build_raw_xlam(raw_path: Path, vba_source: Path) -> None:
    """Create a plain .xlam through Excel so it contains a valid vbaProject.bin."""
    try:
        import pythoncom
        import win32com.client
    except ImportError as exc:
        raise RuntimeError(
            "Building the add-in requires pywin32 in the Python environment. "
            "Install Vega's dependencies with that environment and retry."
        ) from exc

    pythoncom.CoInitialize()
    excel = None
    workbook = None
    try:
        try:
            excel = win32com.client.DispatchEx("Excel.Application")
        except Exception as exc:
            raise RuntimeError(
                "Microsoft Excel could not be started through COM. Confirm that "
                f"desktop Excel is installed and available. Original error: {exc}"
            ) from exc
        excel.Visible = False
        excel.DisplayAlerts = False

        add_error: Exception | None = None
        try:
            workbook = excel.Workbooks.Add()
        except Exception as exc:
            add_error = exc

        if workbook is None:
            # Fallback: try an explicit, freshly generated blank workbook
            # instead of relying on Excel's default template. This also covers
            # a missing/corrupted default template path.
            fallback_errors: list[str] = []
            try:
                excel.Visible = True
            except Exception:
                pass
            try:
                from openpyxl import Workbook as SeedWorkbook

                seed_path = raw_path.parent / "vega-blank.xlsx"
                seed_workbook = SeedWorkbook()
                seed_workbook.save(seed_path)
                seed_workbook.close()
                try:
                    workbook = excel.Workbooks.Add(str(seed_path))
                except Exception as template_exc:
                    fallback_errors.append(f"Workbooks.Add(template): {template_exc}")
                    workbook = excel.Workbooks.Open(str(seed_path))
            except Exception as fallback_exc:
                fallback_errors.append(f"blank-workbook fallback: {fallback_exc}")

            if workbook is None:
                fallback_text = "; ".join(fallback_errors) or "none"
                raise RuntimeError(
                    "Excel started, but it could not create or open a blank workbook. "
                    f"Original Workbooks.Add error: {add_error} "
                    f"Fallback errors: {fallback_text}. "
                    "Close ALL Excel windows and hidden EXCEL.EXE processes, check free "
                    "disk space on C: and %TEMP% permissions, try a normal "
                    "(non-administrator) PowerShell, or repair Office, then rerun."
                ) from add_error
            try:
                excel.Visible = False
            except Exception:
                pass
        try:
            # VBA's Import method is sensitive to Unix LF-only source files.
            # Always feed it a CRLF-normalized temporary copy with a final
            # newline so the checked-in source can keep any line endings.
            vba_bytes = vba_source.read_bytes()
            normalized_vba = (
                vba_bytes.replace(b"\r\n", b"\n")
                .replace(b"\r", b"\n")
                .replace(b"\n", b"\r\n")
            )
            if not normalized_vba.endswith(b"\r\n"):
                normalized_vba += b"\r\n"
            import_source = raw_path.parent / "Vega-import.bas"
            import_source.write_bytes(normalized_vba)
            workbook.VBProject.VBComponents.Import(str(import_source.resolve()))
        except Exception as exc:
            raise RuntimeError(
                "Excel could not import the Vega VBA module. In Excel, enable "
                '"Trust access to the VBA project object model" under Trust Center '
                "Macro Settings, confirm the Office VBA installation is healthy, then rerun. "
                f"Original Excel error: {exc}"
            ) from exc
        try:
            workbook.IsAddin = True
            workbook.SaveAs(str(raw_path.resolve()), _XL_OPEN_XML_ADDIN)
            workbook.Close(False)
            workbook = None
        except Exception as exc:
            raise RuntimeError(
                "Excel could not save the built-in add-in workbook to the project "
                "temporary directory. Check that the project path and disk are "
                "writable and that Excel is not showing a hidden dialog. "
                f"Original Excel error: {exc}"
            ) from exc
    finally:
        if workbook is not None:
            try:
                workbook.Close(False)
            except Exception:
                pass
        if excel is not None:
            try:
                excel.Quit()
            except Exception:
                pass
        pythoncom.CoUninitialize()


def _serialize_xml(root: ET.Element, default_namespace: str) -> bytes:
    ET.register_namespace("", default_namespace)
    return ET.tostring(root, encoding="UTF-8", xml_declaration=True)


def _inject_ribbon(raw_path: Path, ribbon_path: Path, output_path: Path) -> None:
    """Add customUI14.xml, its package relationship and content-type override."""
    ribbon_xml = ribbon_path.read_bytes()
    # Fail early if the Ribbon XML is not well formed.
    ET.fromstring(ribbon_xml)

    with zipfile.ZipFile(raw_path, "r") as archive:
        entries = {info.filename: (info, archive.read(info.filename)) for info in archive.infolist()}
    if _RELS_PART not in entries or _CONTENT_TYPES_PART not in entries:
        raise RuntimeError("The workbook generated by Excel is missing OOXML package metadata.")

    rels_info, rels_data = entries[_RELS_PART]
    rels_root = ET.fromstring(rels_data)
    existing_ids = {relationship.get("Id") for relationship in rels_root}
    for relationship in list(rels_root):
        rel_type = relationship.get("Type") or ""
        target = relationship.get("Target") or ""
        if rel_type in _RIBBON_RELATIONSHIP_TYPES or target.lstrip("/") in (
            "customUI14.xml",
            "customUI/customUI14.xml",
            "customUI.xml",
        ):
            rels_root.remove(relationship)

    counter = 1
    while f"rId{counter}" in existing_ids:
        counter += 1
    ET.SubElement(
        rels_root,
        f"{{{_RELATIONSHIPS_NS}}}Relationship",
        {
            "Id": f"rId{counter}",
            "Type": _RIBBON_RELATIONSHIP_TYPE,
            "Target": _RIBBON_PART,
        },
    )
    rels_bytes = _serialize_xml(rels_root, _RELATIONSHIPS_NS)

    _, content_types_data = entries[_CONTENT_TYPES_PART]
    content_types_root = ET.fromstring(content_types_data)
    for override in list(content_types_root):
        if (
            override.tag == f"{{{_CONTENT_TYPES_NS}}}Override"
            and override.get("PartName") in ("/customUI14.xml", "/customUI.xml")
        ):
            content_types_root.remove(override)
    ET.SubElement(
        content_types_root,
        f"{{{_CONTENT_TYPES_NS}}}Override",
        {"PartName": "/customUI14.xml", "ContentType": "application/xml"},
    )
    content_types_bytes = _serialize_xml(content_types_root, _CONTENT_TYPES_NS)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    temporary_output = output_path.with_name(output_path.name + ".tmp")
    try:
        with zipfile.ZipFile(temporary_output, "w", zipfile.ZIP_DEFLATED) as archive:
            for name, (info, data) in entries.items():
                if name in (
                    _RELS_PART,
                    _CONTENT_TYPES_PART,
                    "customUI14.xml",
                    "customUI/customUI14.xml",
                    "customUI.xml",
                ):
                    continue
                archive.writestr(info, data)
            ribbon_info = zipfile.ZipInfo(
                _RIBBON_PART, date_time=datetime.now().timetuple()[:6]
            )
            ribbon_info.compress_type = zipfile.ZIP_DEFLATED
            archive.writestr(ribbon_info, ribbon_xml)
            rels_info.compress_type = zipfile.ZIP_DEFLATED
            archive.writestr(rels_info, rels_bytes)
            content_types_info = zipfile.ZipInfo(
                _CONTENT_TYPES_PART, date_time=datetime.now().timetuple()[:6]
            )
            content_types_info.compress_type = zipfile.ZIP_DEFLATED
            archive.writestr(content_types_info, content_types_bytes)
        os.replace(temporary_output, output_path)
    except Exception:
        try:
            temporary_output.unlink()
        except OSError:
            pass
        raise


def main(argv: list[str] | None = None) -> int:
    """Parse arguments and build the add-in."""
    parser = argparse.ArgumentParser(
        description="Build the Vega Excel add-in (.xlam) from its VBA and Ribbon sources."
    )
    parser.add_argument("--source", type=Path, default=DEFAULT_VBA_SOURCE)
    parser.add_argument("--ribbon", type=Path, default=DEFAULT_RIBBON)
    parser.add_argument("--output", type=Path, default=DEFAULT_OUTPUT)
    args = parser.parse_args(argv)

    if not args.source.is_file():
        raise SystemExit(f"VBA source file was not found: {args.source}")
    if not args.ribbon.is_file():
        raise SystemExit(f"Ribbon XML file was not found: {args.ribbon}")

    try:
        # Create the outer directory under the normal user TEMP first. Then
        # isolate the builder (and COM-launched Excel when it inherits this
        # environment) in a fresh subdirectory so an existing or protected
        # %TEMP%\gen_py folder is never involved.
        with tempfile.TemporaryDirectory(prefix="vega-build-", ignore_cleanup_errors=True) as build_temp_dir:
            _use_isolated_temp_directory(Path(build_temp_dir))
            with tempfile.TemporaryDirectory(prefix="vega-addin-", ignore_cleanup_errors=True) as temp_dir:
                raw_path = Path(temp_dir) / "Vega-raw.xlam"
                _build_raw_xlam(raw_path, args.source)
                _inject_ribbon(raw_path, args.ribbon, args.output.resolve())
    except Exception as exc:
        raise SystemExit(f"Add-in build failed: {exc}") from exc

    print(f"Built {args.output.resolve()}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
