"""Extraction and static lineage of embedded VBA code.

Extraction relies on oletools (olevba). Analysis is static and deliberately
heuristic: it identifies procedures, the internal call graph, and cell/range
access expressed literally (Range("A1"), Cells(2, 3), [A1:B4],
Worksheets("X").Range(...)).
"""

from __future__ import annotations

import hashlib
import re
from dataclasses import dataclass, field

_PROC_RE = re.compile(
    r"^[ \t]*(?:Public\s+|Private\s+|Friend\s+)?(?:Static\s+)?"
    r"(Sub|Function|Property\s+(?:Get|Let|Set))\s+([A-Za-z_]\w*)",
    re.IGNORECASE | re.MULTILINE,
)
_END_PROC_RE = re.compile(
    r"^[ \t]*End\s+(Sub|Function|Property)\b", re.IGNORECASE | re.MULTILINE
)

# Worksheets("Name").  /  Sheets("Name"). Captures the sheet name.
_SHEET_QUAL = (
    r"(?:(?P<workbook>ThisWorkbook|ActiveWorkbook|\w+)\.)?"
    r"(?:Worksheets|Sheets)\(\s*\"(?P<sheet>[^\"]+)\"\s*\)\s*\."
)
# Range("A1") / Range("A1:B2") / Range("A1", "B2")
_RANGE_CALL = r"Range\(\s*\"(?P<a1>[^\"]+)\"\s*(?:,\s*\"(?P<a2>[^\"]+)\"\s*)?\)"
# Cells(2, 3) with literal arguments only
_CELLS_CALL = (
    r"Cells\(\s*(?P<row>\d+)\s*,"
    r"\s*(?P<colq>\"?)(?P<col>[A-Za-z]{1,3}|\d+)(?P=colq)\s*\)"
)

_REF_RE = re.compile(
    rf"(?:{_SHEET_QUAL})?(?:(?P<range>{_RANGE_CALL})|(?P<cells>{_CELLS_CALL}))",
    re.IGNORECASE,
)
# Shortcut [A1] / [A1:B2]
_BRACKET_RE = re.compile(
    r"\[(?P<ref>\$?[A-Za-z]{1,3}\$?\d+(?::\$?[A-Za-z]{1,3}\$?\d+)?)\]"
)

# String literal, including the doubled-quote ("") escape used by VBA.
_STRING_LITERAL_RE = re.compile(r'"(?:""|[^"])*"')

# An identifier, plus the qualifier it is reached through, if any. The
# lookbehind keeps the qualifier out of a longer dotted chain, so
# Range("A1").Value yields ("Range", "Value") and never a bare "Value".
_CALL_TOKEN_RE = re.compile(
    r"(?<![.\w])(?:(?P<qualifier>[A-Za-z_]\w*)\s*\.\s*)?(?P<name>[A-Za-z_]\w*)"
)


@dataclass
class VbaRef:
    """A range access detected in a procedure."""

    sheet: str | None
    ref: str
    access: str  # "read" | "write"
    line: int
    workbook: str | None = None


@dataclass
class VbaProc:
    module: str
    name: str
    kind: str
    line_start: int
    line_end: int
    code: str
    refs: list[VbaRef] = field(default_factory=list)
    calls: list[str] = field(default_factory=list)


def extract_vba_modules(
    data: bytes,
    filename: str,
    warnings: list[str] | None = None,
    *,
    provenance: dict[str, dict] | None = None,
) -> dict[str, str]:
    """Extract ``{module_name: code}`` via olevba.

    A workbook holding no macro yields an empty mapping, and so did every
    failure below: an unreadable VBA project, a module stream olevba chokes on,
    oletools missing altogether. The report then showed a macro workbook as
    having no code at all and said nothing about it, so the one reading it
    cannot tell "no macros" from "we could not read them". Every such reason is
    therefore appended to ``warnings`` when a list is given.

    A failure part-way through keeps the modules already read. Their procedures
    and call graph are real, and the warning says the rest is missing; dropping
    them would trade a partial answer for none.

    olevba dispatches on the file's own header rather than on ``filename``, so
    a macro workbook is found whatever it is called, including the default name
    :func:`linexcel.analyze` gives a workbook handed to it as bytes.
    """
    try:
        from oletools.olevba import VBA_Parser
    except ImportError:  # pragma: no cover - dependency installed in prod
        _warn(warnings, "oletools is not installed; VBA code was not extracted")
        return {}
    try:
        parser = VBA_Parser(filename, data=data)
    except Exception as exc:
        _warn(warnings, f"the VBA project could not be opened: {exc}")
        return {}
    modules: dict[str, str] = {}
    source_hash = hashlib.sha256(data).hexdigest()
    try:
        if not parser.detect_vba_macros():
            return {}
        streams = 0
        for _f, _path, vba_filename, code in parser.extract_macros():
            streams += 1
            # oletools may yield bytes (undecodable module streams)
            if isinstance(vba_filename, bytes):
                vba_filename = vba_filename.decode("utf-8", "replace")
            if isinstance(code, bytes):
                code = code.decode("utf-8", "replace")
            name = (vba_filename or "Module").rsplit("/", 1)[-1]
            name = re.sub(r"\.(bas|cls|frm)$", "", name, flags=re.IGNORECASE)
            if code and code.strip() and not _is_attribute_only(code):
                existing = modules.get(name)
                modules[name] = (existing + "\n" + code) if existing else code
                if provenance is not None:
                    previous = provenance.get(name, {})
                    stream_origins = list(previous.get("streamOrigins", []))
                    start = len(existing) + 1 if existing else 0
                    stream_origins.append(
                        {
                            "streamPath": str(_path),
                            "startCharacter": start,
                            "endCharacter": start + len(code),
                            "decodedSha256": hashlib.sha256(code.encode()).hexdigest(),
                        }
                    )
                    provenance[name] = {
                        "sourceFile": filename,
                        "sourceSha256": source_hash,
                        "moduleSha256": hashlib.sha256(
                            modules[name].encode("utf-8")
                        ).hexdigest(),
                        "streamPath": str(_path) if not existing else None,
                        "streamOrigins": stream_origins,
                        "moduleMerged": bool(existing),
                        "extractor": "oletools.olevba",
                        "execution": "not_executed",
                        "textSemantics": (
                            "decoded VBA source, not original binary bytes"
                        ),
                        "lineSemantics": (
                            "line positions in concatenated decoded streams"
                            if existing
                            else "line positions in decoded module text"
                        ),
                    }
                if existing:
                    _warn(
                        warnings,
                        f"VBA module name collision: {name}; decoded streams were "
                        "concatenated, original module identity is ambiguous",
                    )
        # Only the case where olevba announces macros and then hands back no
        # stream at all. A macro-enabled workbook nobody wrote code in, such as
        # one saved from a template, yields the sheet shells and no module, and
        # that is not a defect to report.
        if not streams:
            _warn(
                warnings,
                "the workbook declares VBA macros but no module stream could be read",
            )
    except Exception as exc:
        _warn(
            warnings,
            f"VBA extraction stopped after {len(modules)} module(s) read: {exc}",
        )
    finally:
        try:
            parser.close()
        except Exception:
            pass
    return modules


def _warn(warnings: list[str] | None, message: str) -> None:
    if warnings is not None:
        warnings.append(message)


def _is_attribute_only(code: str) -> bool:
    """True for a module stream holding nothing but ``Attribute VB_*`` lines.

    Excel writes one class module per worksheet and one for ThisWorkbook,
    whether or not anybody put code in them. They come out of olevba as a
    handful of ``Attribute`` declarations and no statement, so counting them as
    modules reports a workbook with one macro module as having five.

    A sheet module that *does* hold code, such as a ``Worksheet_Change``
    handler, has lines beyond the attributes and is kept.
    """
    return all(
        line.strip().lower().startswith("attribute ")
        for line in code.splitlines()
        if line.strip()
    )


def _strip_comments(line: str) -> str:
    """Strip a trailing comment while respecting string literals."""
    in_str = False
    for i, ch in enumerate(line):
        if ch == '"':
            in_str = not in_str
        elif ch == "'" and not in_str:
            return line[:i]
    return line


def _split_procedures(module: str, code: str) -> list[VbaProc]:
    lines = code.splitlines()
    procs: list[VbaProc] = []
    current: VbaProc | None = None
    body: list[str] = []
    for idx, raw in enumerate(lines, start=1):
        line = _strip_comments(raw)
        m = _PROC_RE.match(line)
        if m and current is None:
            kind = re.sub(r"\s+", " ", m.group(1)).title()
            current = VbaProc(module, m.group(2), kind, idx, idx, "")
            body = [raw]
            continue
        if current is not None:
            body.append(raw)
            if _END_PROC_RE.match(line):
                current.line_end = idx
                current.code = "\n".join(body)
                procs.append(current)
                current = None
                body = []
    if current is not None:
        current.line_end = len(lines)
        current.code = "\n".join(body)
        procs.append(current)
    return procs


def _detect_access(line: str, match_start: int, match_end: int) -> str:
    """Write if the reference is followed by an assignment at statement level."""
    rest = line[match_end:]
    # skip members (.Value, .Formula, .Offset(...)) after the reference
    rest = re.sub(r"^(?:\.\w+(?:\([^()]*\))?)*", "", rest).lstrip()
    prefix = line[:match_start].rsplit(":", 1)[-1].strip()
    prefix = re.split(r"\b(?:Then|Else)\s*$", prefix, flags=re.I)[-1].strip()
    if prefix.lower() not in {"", "let", "set", "."}:
        return "read"
    if rest.startswith("=") and not rest.startswith("=="):
        return "write"
    return "read"


def _find_refs(proc: VbaProc) -> list[VbaRef]:
    refs: list[VbaRef] = []
    for offset, raw in enumerate(proc.code.splitlines()):
        line = _strip_comments(raw)
        literal_spans = [
            (m.start(), m.end()) for m in _STRING_LITERAL_RE.finditer(line)
        ]

        def in_string(position):
            return any(start <= position < end for start, end in literal_spans)

        for m in _REF_RE.finditer(line):
            if in_string(m.start()):
                continue
            sheet = m.group("sheet")
            if m.group("range"):
                a1, a2 = m.group("a1"), m.group("a2")
                ref = f"{a1}:{a2}" if a2 else a1
            else:
                col = m.group("col")
                col_txt = col if col.isalpha() else _num_col(int(col))
                ref = f"{col_txt}{m.group('row')}"
            access = _detect_access(line, m.start(), m.end())
            refs.append(
                VbaRef(
                    sheet, ref, access, proc.line_start + offset, m.group("workbook")
                )
            )
        for m in _BRACKET_RE.finditer(line):
            if in_string(m.start()):
                continue
            access = _detect_access(line, m.start(), m.end())
            refs.append(VbaRef(None, m.group("ref"), access, proc.line_start + offset))
    return refs


def _num_col(n: int) -> str:
    out = ""
    while n > 0:
        n, rem = divmod(n - 1, 26)
        out = chr(65 + rem) + out
    return out


def _find_calls(
    proc: VbaProc, known: dict[str, str], modules: dict[str, str]
) -> list[str]:
    """Known procedures referenced in the body.

    ``known`` maps a lowercased procedure name to its declared spelling, and
    ``modules`` does the same for module names: VBA is case-insensitive, so
    ``Call taux`` reaches the ``Taux`` function.

    A name reached through a dot counts as a call only when the qualifier is a
    module (``Module1.Taux``, returned qualified); otherwise it is member
    access on an object (``.Value``, ``.Range``) and is ignored, which matters
    because helper procedures are routinely named ``Value``, ``Add`` or
    ``Count``.
    """
    calls: set[str] = set()
    body = "\n".join(_strip_comments(line) for line in proc.code.splitlines()[1:])
    body = _STRING_LITERAL_RE.sub('""', body)
    for m in _CALL_TOKEN_RE.finditer(body):
        qualifier, name = m.group("qualifier"), m.group("name")
        declared = known.get(name.lower())
        if declared is None:
            continue
        if qualifier is not None:
            module = modules.get(qualifier.lower())
            if module is not None:
                calls.add(f"{module}.{name}")
        elif declared.lower() != proc.name.lower():
            calls.add(declared)
    return sorted(calls)


def analyze_vba(modules: dict[str, str]) -> list[VbaProc]:
    """Full static analysis: procedures, range access, call graph."""
    procs: list[VbaProc] = []
    for module, code in modules.items():
        procs.extend(_split_procedures(module, code))
    known = {p.name.lower(): p.name for p in procs}
    modules_by_name = {module.lower(): module for module in modules}
    for proc in procs:
        proc.refs = _find_refs(proc)
        proc.calls = _find_calls(proc, known, modules_by_name)
    return procs


def resolve_call(
    callee: str,
    caller_module: str,
    proc_ids: dict[str, str | None],
    procs_by_name: dict[str, list[str]],
) -> str | None:
    """Resolve a VBA call to a procedure node id.

    A callee already qualified with its module (``Module1.Taux``) resolves
    directly. VBA looks an unqualified name up in the calling module first,
    then in the other modules; a name declared by several other modules stays
    unresolved rather than pointing at an arbitrary one. All lookups are
    case-insensitive, as the language is.
    """
    if "." in callee:
        return proc_ids.get(callee.lower())
    same_module = f"{caller_module}.{callee}".lower()
    if same_module in proc_ids:
        return proc_ids[same_module]
    candidates = procs_by_name.get(callee.lower(), [])
    if len(candidates) == 1:
        return proc_ids[candidates[0]]
    return None
