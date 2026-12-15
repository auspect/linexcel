"""What the file says about itself, before anything analyses it.

Extracted mechanically from analyzer.py: sheet dimensions, defined names and
the lightweight pre-analysis (``inspect_workbook``) that reads only package
headers, never formulas or values.
"""

from __future__ import annotations

import io
import re
import zipfile
import zlib
from dataclasses import dataclass
from pathlib import Path, PureWindowsPath
from typing import Any
from urllib.parse import unquote
from xml.etree import ElementTree as ET

from openpyxl import load_workbook

from linexcel.external import read_external_links
from linexcel.limits import limit_or_default
from linexcel.loader import (
    _DIMENSION_WINDOW,
    MAX_CELLS_PER_SHEET,
    MAX_DENSE_CELLS,
    declared_cells,
)
from linexcel.refs import parse_ref
from linexcel.tables import _collect_defined_names, _force_dimensions

MAX_NODES_PER_SHEET = 400
#: Names and relations of a workbook of thousands of sheets fit many times over.
MAX_WORKBOOK_PART = 16 * 1024 * 1024
_DECLARED_RE = re.compile(
    rb"""<(?:[\w.-]+:)?dimension\s[^>]*?\bref=["']([A-Z0-9:]+)["']"""
)

_SHEET_PART_RE = re.compile(r"xl/worksheets/sheet\d+\.xml")


@dataclass
class Structure:
    sheet_dims: dict[str, tuple[int, int]]
    defined_names: dict[str, list]


def read_structure(data: bytes) -> Structure:
    owb = load_workbook(io.BytesIO(data), read_only=True, data_only=False)
    try:
        sheet_dims: dict[str, tuple[int, int]] = {}
        for ws in owb.worksheets:
            max_row, max_col = ws.max_row, ws.max_column
            if not max_row or not max_col:
                max_row, max_col = _force_dimensions(ws)
            sheet_dims[ws.title] = (max_row or 1, max_col or 1)
        defined_names = _collect_defined_names(owb)
    finally:
        owb.close()
    return Structure(sheet_dims, defined_names)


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


def sheet_bytes(data: bytes) -> int:
    """Uncompressed weight of the sheet parts, without unpacking one.

    The zip central directory carries each entry's real size, so this costs a
    read of the index, taking microseconds on a file that takes minutes to
    analyse. That is the whole point: an estimate nobody waits for.
    """
    try:
        with zipfile.ZipFile(io.BytesIO(data)) as zf:
            return sum(
                entry.file_size
                for entry in zf.infolist()
                if _SHEET_PART_RE.fullmatch(entry.filename)
            )
    except Exception:
        return 0


def count_formulas(data: bytes) -> int:
    """Number of formula cells, counted in the sheet XML.

    Unlike :func:`sheet_bytes` this unpacks the sheet parts, so it is not the
    free read the zip index gives. ``<f`` opens a formula element and nothing
    else in sheet XML, and a shared-formula slave is a real formula cell, so
    the raw byte count is the count.
    """
    try:
        with zipfile.ZipFile(io.BytesIO(data)) as zf:
            return sum(
                zf.read(entry.filename).count(b"<f")
                for entry in zf.infolist()
                if _SHEET_PART_RE.fullmatch(entry.filename)
            )
    except Exception:
        return 0


def estimate_seconds(data: bytes) -> None:
    """Deprecated: workbook size does not establish execution duration."""
    import warnings

    warnings.warn(
        "estimate_seconds is deprecated; duration is unknown",
        DeprecationWarning,
        stacklevel=2,
    )
    return None


def inspect_workbook(
    data: bytes,
    *,
    max_cells_per_sheet: int | None = None,
    max_nodes_per_sheet: int | None = None,
    max_chain_depth: int | None = None,
    max_dense_cells: int | None = None,
) -> dict[str, Any]:
    """What the file says about itself, before anything analyses it.

    Everything here is read from the package headers, including sheet dimensions
    and external link declarations, so it costs milliseconds on a file that would
    take minutes to analyse. That is the point: it answers "is this going to
    be long, and will anything be left out?" *before* someone commits to
    finding out the slow way.

    Declared sizes, not real ones. A sheet claiming 17 billion cells holds
    nothing of the sort, and saying so is exactly the warning worth having.
    """
    from linexcel.resolver import MAX_CHAIN_DEPTH

    cell_limit = limit_or_default(
        "max_cells_per_sheet", max_cells_per_sheet, MAX_CELLS_PER_SHEET
    )
    node_limit = limit_or_default(
        "max_nodes_per_sheet", max_nodes_per_sheet, MAX_NODES_PER_SHEET
    )
    dense_limit = limit_or_default("max_dense_cells", max_dense_cells, MAX_DENSE_CELLS)
    chain_limit = limit_or_default("max_chain_depth", max_chain_depth, MAX_CHAIN_DEPTH)
    owb = load_workbook(io.BytesIO(data), read_only=True, data_only=False)
    try:
        sheets = []
        for ws in owb.worksheets:
            max_row, max_col = ws.max_row, ws.max_column
            if not max_row or not max_col:
                max_row, max_col = _force_dimensions(ws)
            rows, cols = max_row or 1, max_col or 1
            sheets.append(
                {
                    "name": ws.title,
                    "rows": rows,
                    "cols": cols,
                    "cells": rows * cols,
                    "state": ws.sheet_state,
                    "truncated": rows * cols > cell_limit,
                }
            )
    finally:
        owb.close()
    books = read_external_links(data)
    weight = sheet_bytes(data)
    return {
        "bytes": len(data),
        "sheetBytes": weight,
        "estimatedSeconds": None,
        "estimateStatus": "deprecated_unavailable",
        "sheets": sheets,
        "declaredCells": sum(s["cells"] for s in sheets),
        "externalWorkbooks": [b.name for b in books.values()],
        "densePathRefused": declared_cells(data) > dense_limit,
        "recoveryDepth": chain_limit,
        "ceilings": {
            "cellsPerSheet": cell_limit,
            "nodesPerSheet": node_limit,
            "denseCells": dense_limit,
        },
    }
