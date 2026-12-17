"""What the file says about itself, before anything analyses it.

Only the headers of the package are read, never a formula or a value.
"""

from __future__ import annotations

import re
import zipfile
import zlib
from pathlib import Path, PureWindowsPath
from typing import TYPE_CHECKING, Any
from urllib.parse import unquote
from xml.etree import ElementTree as ET

from linexcel._deprecated import (
    inspect_workbook,  # noqa: F401  (deprecated, removed in 2.0)
)
from linexcel.refs import parse_ref

#: Names and relations of a workbook of thousands of sheets fit many times over.
MAX_WORKBOOK_PART = 16 * 1024 * 1024
_DECLARED_RE = re.compile(
    rb"""<(?:[\w.-]+:)?dimension\s[^>]*?\bref=["']([A-Z0-9:]+)["']"""
)

#: How much of a sheet part is read looking for it. ``<dimension>`` is the
#: first child of ``<worksheet>``, so it is within the first few hundred bytes
#: of any file Excel wrote.
_DIMENSION_WINDOW = 4096
_SHEET_PART_RE = re.compile(r"xl/worksheets/sheet\d+\.xml")


def declared_workbook(path: Path) -> dict[str, Any]:
    """The sheets and linked workbooks a package names, without its cells.

    ``declared`` is the rectangle a sheet claims to use, which one stray cell
    can stretch to millions; ``None`` when it claims none. An OLE add-in has
    neither sheets nor links to read here. Raises ``ValueError`` on a package
    that is not a workbook.
    """
    from linexcel.lazy_store import _part, _relationships, _rid
    from linexcel.macros import OLE_MAGIC

    with path.open("rb") as source:
        if source.read(8).startswith(OLE_MAGIC):
            return {"sheets": [], "externalWorkbooks": []}
    main = "xl/workbook.xml"
    try:
        with zipfile.ZipFile(path) as archive:
            members = {entry.filename: entry.file_size for entry in archive.infolist()}
            if main not in members:
                raise ValueError(f"the package has no {main}")
            if members[main] > MAX_WORKBOOK_PART:
                raise ValueError(f"its {main} unpacks to {members[main]} bytes")
            workbook = ET.fromstring(archive.read(main))
            parts = {
                key: (kind, _part(main, target))
                for key, (kind, target, _) in _relationships(archive, main).items()
            }
            sheets = []
            for element in workbook.findall("{*}sheets/{*}sheet"):
                _, part = parts.get(_rid(element), ("", ""))
                declared = None
                if part in members:
                    with archive.open(part) as sheet:
                        match = _DECLARED_RE.search(sheet.read(_DIMENSION_WINDOW))
                    rect = parse_ref(match[1].decode("ascii")) if match else None
                    if rect:
                        declared = {"range": rect.to_a1(), "cells": rect.ncells}
                sheets.append(
                    {
                        "name": element.get("name", ""),
                        "state": element.get("state", "visible"),
                        "declared": declared,
                    }
                )
            books = []
            for element in workbook.findall(
                "{*}externalReferences/{*}externalReference"
            ):
                _, part = parts.get(_rid(element), ("", ""))
                books += [
                    PureWindowsPath(unquote(target)).name
                    for kind, target, _ in _relationships(archive, part).values()
                    if kind.endswith("/externalLinkPath")
                ]
    # An encrypted part is a RuntimeError, and an unknown compression one of
    # its subclasses.
    except (
        zipfile.BadZipFile,
        zlib.error,
        RuntimeError,
        ET.ParseError,
        KeyError,
    ) as exc:
        raise ValueError(f"the package is damaged: {exc}") from None
    return {"sheets": sheets, "externalWorkbooks": books}


if not TYPE_CHECKING:  # A type checker still refuses the names that are gone.

    def __getattr__(name):
        from linexcel._removed import find

        return find(__name__, name)
