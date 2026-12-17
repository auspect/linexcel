"""Stored OOXML evidence, kept separate from formulas used for calculation.

``xmlText`` is the decoded character content of ``<f>``, preserving spelling,
whitespace and parentheses. It is not a byte-for-byte copy of XML markup.
Shared slaves have no stored formula text: a translated formula is never
labelled as their original XML source. Legacy graph enrichment retains only
the displayed cells and samples, with a second streamed pass for their masters.
"""

from __future__ import annotations

import posixpath
import re
import zipfile
from typing import TYPE_CHECKING, Any
from xml.etree import ElementTree as ET

_XSTRING_ESCAPE = re.compile(r"_x([0-9A-Fa-f]{4})_")


def decode_xstring(value: str) -> str:
    """Decode OOXML ST_Xstring once, preserving escaped literal spellings.

    For example ``_x005F_x0041_`` means the literal ``_x0041_``, not ``A``.
    UTF-16 surrogate pairs encode one Unicode character; an unpaired surrogate
    is invalid source data, not a replacement character or a readable value.
    """
    if "_x" not in value:
        return value
    decoded = _XSTRING_ESCAPE.sub(lambda match: chr(int(match[1], 16)), value)
    if any(0xD800 <= ord(character) <= 0xDFFF for character in decoded):
        decoded = decoded.encode("utf-16-le", "surrogatepass").decode("utf-16-le")
    return decoded


def cell_source_fields(
    element: ET.Element,
    *,
    workbook_sha256: str,
    worksheet_part: str | None,
    sheet: str,
    cell: str,
    canonical_formula: str | None,
    canonical_origin: str,
    shared_master: tuple[str, str] | None = None,
    translation_status: str | None = None,
    translated_formula: str | None = None,
    unreadable_value: bool = False,
) -> dict[str, Any]:
    """Describe stored formula/cache evidence without changing semantic data."""
    location = {
        "workbookSha256": workbook_sha256,
        "worksheetPart": worksheet_part,
        "sheet": sheet,
        "cell": cell,
        "xmlCellAddress": element.get("r"),
        "cellAddressOrigin": "stored_xml" if element.get("r") == cell else "inferred",
    }
    formula = element.find("{*}f")
    value = element.find("{*}v")
    storage_type = element.get("t", "n")
    present = value is not None and (value.text is not None or storage_type == "str")
    # An inline string is an input, not a formula result cached in <v>.
    if storage_type == "inlineStr" and formula is None:
        present = element.find("{*}is") is not None
    result: dict[str, Any] = {
        "sourceValueProvenance": {
            **location,
            "role": "formula_cache" if formula is not None else "input",
            "storageType": storage_type,
            "valueElementPresent": value is not None,
            "rawXmlValue": value.text if value is not None else None,
            "status": "unreadable"
            if unreadable_value
            else "present"
            if present
            else "missing",
        }
    }
    if formula is None and canonical_formula is None:
        return result
    xml_text = (formula.text or "") if formula is not None else None
    source_formula = "=" + xml_text if xml_text else None
    provenance: dict[str, Any] = {
        **location,
        "status": "stored_xml"
        if xml_text
        else "stored_empty"
        if formula is not None
        else "unavailable",
        "xmlText": xml_text,
        "xmlTextSemantics": "decoded_xml_character_data",
        "sourceFormulaPrefix": "=" if source_formula is not None else None,
        "sourceFormulaPrefixOrigin": "presentation_added"
        if source_formula is not None
        else "not_available",
        "xmlAttributes": dict(formula.attrib) if formula is not None else {},
        "canonicalOrigin": canonical_origin,
        "canonicalMatchesSource": canonical_formula == source_formula
        if source_formula is not None and canonical_formula is not None
        else None,
    }
    if formula is not None and formula.get("t") == "shared":
        master = bool(xml_text)
        provenance["shared"] = {
            "role": "master" if master else "slave",
            "index": formula.get("si"),
            "masterCell": cell
            if master
            else shared_master[0]
            if shared_master
            else None,
            "masterXmlText": xml_text
            if master
            else shared_master[1]
            if shared_master
            else None,
            "translationStatus": "master"
            if master
            else translation_status or "not_attempted",
            "translatedFormula": translated_formula if not master else None,
            "translationMethod": "openpyxl.Translator"
            if (not master and translated_formula is not None)
            else None,
        }
        if not master:
            provenance["status"] = (
                "shared_translation"
                if (translation_status == "translated")
                else "unavailable"
            )
    result.update(
        sourceFormula=source_formula,
        canonicalFormula=canonical_formula,
        formulaProvenance=provenance,
    )
    return result


def _worksheet_parts(archive: zipfile.ZipFile):
    workbook = ET.fromstring(archive.read("xl/workbook.xml"))
    relations = {
        element.get("Id"): element
        for element in ET.fromstring(archive.read("xl/_rels/workbook.xml.rels"))
    }
    for sheet in workbook.findall("{*}sheets/{*}sheet"):
        rid = next(
            (v for k, v in sheet.attrib.items() if k.rsplit("}", 1)[-1] == "id"), None
        )
        relation = relations.get(rid)
        if relation is None or relation.get("TargetMode") == "External":
            continue
        if not relation.get("Type", "").endswith("/worksheet"):
            continue
        target = relation.get("Target", "")
        part = posixpath.normpath(
            target.lstrip("/")
            if target.startswith("/")
            else posixpath.join("xl", target)
        )
        yield sheet.get("name"), part


if not TYPE_CHECKING:  # A type checker still refuses the names that are gone.

    def __getattr__(name):
        from linexcel._removed import find

        return find(__name__, name)
