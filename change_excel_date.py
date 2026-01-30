#!/usr/bin/env python3
"""
Change the creation date (and optionally the modified date) stored in an
Excel (.xlsx) file's internal metadata.

Usage:
    python change_excel_date.py <file.xlsx> <new_date> [--modified] [--output <out.xlsx>]

Arguments:
    file.xlsx       Path to the Excel file.
    new_date        New creation date in ISO-8601 format, e.g. "2020-01-15T08:30:00Z".
    --modified      Also update the "modified" (last saved) date.
    --output, -o    Write to a new file instead of modifying in place.

Examples:
    python change_excel_date.py report.xlsx "2023-06-15T09:00:00Z"
    python change_excel_date.py report.xlsx "2023-06-15T09:00:00Z" --modified
    python change_excel_date.py report.xlsx "2023-06-15T09:00:00Z" -o report_new.xlsx
"""

import argparse
import os
import shutil
import sys
import tempfile
import zipfile
from xml.etree import ElementTree as ET

NAMESPACES = {
    "cp": "http://schemas.openxmlformats.org/package/2006/metadata/core-properties",
    "dc": "http://purl.org/dc/elements/1.1/",
    "dcterms": "http://purl.org/dc/terms/",
    "dcmitype": "http://purl.org/dc/dcmitype/",
    "xsi": "http://www.w3.org/2001/XMLSchema-instance",
}

CORE_XML_PATH = "docProps/core.xml"


def register_namespaces():
    for prefix, uri in NAMESPACES.items():
        ET.register_namespace(prefix, uri)


def parse_core_xml(xml_bytes: bytes) -> ET.Element:
    return ET.fromstring(xml_bytes)


def set_date(root: ET.Element, tag_local: str, new_date: str):
    """Set a dcterms date element (created or modified) to *new_date*."""
    ns = NAMESPACES["dcterms"]
    tag = f"{{{ns}}}{tag_local}"

    elem = root.find(tag)
    if elem is None:
        elem = ET.SubElement(root, tag)
        elem.set(f"{{{NAMESPACES['xsi']}}}type", "dcterms:W3CDTF")
    elem.text = new_date


def rewrite_xlsx(src: str, dst: str, new_date: str, update_modified: bool):
    """Copy *src* xlsx to *dst*, replacing the creation date in core.xml."""
    register_namespaces()

    with zipfile.ZipFile(src, "r") as zin, zipfile.ZipFile(dst, "w") as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)

            if item.filename == CORE_XML_PATH:
                root = parse_core_xml(data)
                set_date(root, "created", new_date)
                if update_modified:
                    set_date(root, "modified", new_date)
                data = ET.tostring(root, xml_declaration=True, encoding="UTF-8")

            zout.writestr(item, data)


def main():
    parser = argparse.ArgumentParser(
        description="Change the creation date inside an Excel (.xlsx) file."
    )
    parser.add_argument("file", help="Path to the .xlsx file")
    parser.add_argument(
        "date",
        help='New creation date in ISO-8601 format (e.g. "2020-01-15T08:30:00Z")',
    )
    parser.add_argument(
        "--modified",
        action="store_true",
        help="Also update the last-modified date",
    )
    parser.add_argument(
        "--output", "-o",
        default=None,
        help="Output file path (default: overwrite in place)",
    )
    args = parser.parse_args()

    if not os.path.isfile(args.file):
        sys.exit(f"Error: file not found: {args.file}")

    if not args.file.lower().endswith(".xlsx"):
        print("Warning: file does not have an .xlsx extension.", file=sys.stderr)

    output = args.output or args.file

    if output == args.file:
        # In-place: write to a temp file then replace the original.
        fd, tmp = tempfile.mkstemp(suffix=".xlsx")
        os.close(fd)
        try:
            rewrite_xlsx(args.file, tmp, args.date, args.modified)
            shutil.move(tmp, args.file)
        except Exception:
            os.unlink(tmp)
            raise
    else:
        rewrite_xlsx(args.file, output, args.date, args.modified)

    print(f"Updated creation date to {args.date} in {output}")
    if args.modified:
        print(f"Updated modified date to {args.date} as well.")


if __name__ == "__main__":
    main()
