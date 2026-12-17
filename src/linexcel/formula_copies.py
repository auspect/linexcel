"""Copies of one formula, recognized and written without analyzing each again.

A large workbook is mostly one formula copied down or across. The import
analyzes the first copies in full; from two records that agree it makes a
``CopyTemplate``, which writes the record of any other copy by filling in rows
and columns. Nothing is guessed: a template is kept only when it writes, byte
for byte, the two records the full analysis wrote at two different cells, and
it is used only for a cell whose formula it spells exactly.

A formula with anything that depends on the cell in another way (a diagnostic,
a table, an external or unresolved source, an array) gets no template, so each
of its copies is analyzed in full.
"""

from __future__ import annotations

import json
import re
from json.encoder import encode_basestring
from operator import itemgetter
from typing import Any, NamedTuple

from openpyxl.formula.translate import Translator

from linexcel.refs import (
    MAX_COL,
    MAX_ROW,
    a1,
    col_to_num,
    num_to_col,
    split_sheet_prefix,
)

_CELL = re.compile(r"(\$?)([A-Z]{1,3})(\$?)([1-9][0-9]{0,6})")
_COLUMN = re.compile(r"(\$?)([A-Z]{1,3})")
#: Where a template has a row, a column or a value. Private characters, which a
#: record that holds one itself cannot use: it gets no template.
_OPEN, _CLOSE, _BARE = "\ue000", "\ue001", "\ue002"
_SLOT = re.compile(f'{_OPEN}(-?[0-9]+){_CLOSE}|"{_BARE}(-?[0-9]+){_BARE}"')
#: The last slots of every cell, after its rows and columns.
_COL, _RAW, _VALUE, _COMPARISON = -4, -3, -2, -1

#: The fields of a record whose content a template knows how to write.
_FIELDS = frozenset("ABCDEFGHIJKMNOPQRSTUVWX")


class _Letters(dict):
    """The letters of each column asked for."""

    def __missing__(self, col: int) -> str:
        self[col] = found = num_to_col(col)
        return found


LETTERS = _Letters()


class _End(NamedTuple):
    """A cell, or a whole column (no row), as one end of a reference."""

    col_fixed: bool
    col: int
    row_fixed: bool
    row: int | None


def _ends(body: str) -> list[_End] | None:
    ends = []
    written = body.split(":")
    if len(written) > 2:
        return None
    for part in written:
        if match := _CELL.fullmatch(part):
            end = _End(
                bool(match[1]), col_to_num(match[2]), bool(match[3]), int(match[4])
            )
            if end.row is None or end.row > MAX_ROW:
                return None
        elif len(written) == 2 and (match := _COLUMN.fullmatch(part)):
            end = _End(bool(match[1]), col_to_num(match[2]), True, None)
        else:
            return None
        if end.col > MAX_COL:
            return None
        ends.append(end)
    if len({end.row is None for end in ends}) > 1:
        return None
    return ends


class _Layout:
    """The slots of a template, and the cells where its references stay valid."""

    def __init__(self, row: int, col: int):
        self.row, self.col = row, col
        self.rows: dict[int, int] = {0: 0}
        self.cols: dict[int, int] = {0: 0}
        self.low, self.high = 1, MAX_ROW
        self.left, self.right = 1, MAX_COL

    def end(self, end: _End) -> tuple[Any, Any]:
        """``(column, row)``: an offset from the cell, or what is fixed."""
        col: Any = LETTERS[end.col]
        row: Any = None if end.row is None else str(end.row)
        if not end.col_fixed:
            col = end.col - self.col
            self.cols.setdefault(col, len(self.cols))
            self.left = max(self.left, 1 - col)
            self.right = min(self.right, MAX_COL - col)
        if end.row is not None and not end.row_fixed:
            row = end.row - self.row
            self.rows.setdefault(row, len(self.rows))
            self.low = max(self.low, 1 - row)
            self.high = min(self.high, MAX_ROW - row)
        return col, row

    def keep_order(self, first: _End, last: _End) -> bool:
        """Keep the two ends of a range apart, in the order they are in here.

        Copied far enough, ``A$1:A5`` is one cell, then a range read backwards.
        """
        if first.row is not None and last.row is not None:
            if first.row > last.row:
                return False
            if first.row_fixed != last.row_fixed:
                if first.row == last.row:
                    return False
                if first.row_fixed:
                    self.low = max(self.low, first.row - (last.row - self.row) + 1)
                else:
                    self.high = min(self.high, last.row - (first.row - self.row) - 1)
        if first.col > last.col:
            return False
        if first.col_fixed != last.col_fixed:
            if first.col == last.col:
                return False
            if first.col_fixed:
                self.left = max(self.left, first.col - (last.col - self.col) + 1)
            else:
                self.right = min(self.right, last.col - (first.col - self.col) - 1)
        return first[1::2] != last[1::2] or first.row is None

    def slot(self, value: Any, *, col: bool) -> str:
        if isinstance(value, str):
            return value
        at = len(self.rows) + self.cols[value] if col else self.rows[value]
        return f"{_OPEN}{at}{_CLOSE}"

    def write(self, parts) -> str:
        """Parts are texts, and ``(column, row)`` pairs with their ``$``."""
        written = []
        for part in parts:
            if isinstance(part, str):
                written.append(part)
                continue
            (col, row), col_mark, row_mark = part
            written.append(col_mark + self.slot(col, col=True))
            if row is not None:
                written.append(row_mark + self.slot(row, col=False))
        return "".join(written)

    def values(self, row: int, col: int) -> list[str]:
        letters = LETTERS
        return [str(row + o) for o in self.rows] + [letters[col + o] for o in self.cols]


class _Text:
    """A text with slots, filled in from the values of one cell."""

    __slots__ = ("pattern", "pick")

    def __init__(self, marked: str):
        order: list[int] = []
        pieces, at = [], 0
        for match in _SLOT.finditer(marked):
            pieces.append(marked[at : match.start()].replace("%", "%%"))
            pieces.append("%s")
            order.append(int(match[1] or match[2]))
            at = match.end()
        pieces.append(marked[at:].replace("%", "%%"))
        self.pattern = "".join(pieces)
        self.pick = itemgetter(*order) if order else None

    def fill(self, values: list[str]) -> str:
        pick = self.pick
        return self.pattern % (() if pick is None else pick(values))


def _spelt(layout: _Layout, prefix: str, ends: list[_End]) -> list:
    parts: list = [prefix]
    for index, end in enumerate(ends):
        if index:
            parts.append(":")
        marks = "$" if end.col_fixed else "", "$" if end.row_fixed else ""
        parts.append((layout.end(end), *marks))
    return parts


class SharedFormula:
    """One shared formula of the file, translated to each cell that uses it.

    openpyxl translates the first one, and any this class cannot. The text it
    gives is the reference: a formula whose first translation differs is left
    to openpyxl for good.
    """

    def __init__(self, shared_id: str, formula: str, origin: str, row: int, col: int):
        self.id, self.formula, self.origin = shared_id, formula, origin
        self.at = row, col
        #: Its number among the staged ones, once a formula uses it.
        self.number: int | None = None
        self._text: _Text | None = None
        self._layout: _Layout | None = None
        self._tried = False

    def translate(self, address: str, row: int, col: int) -> str:
        layout, text = self._layout, self._text
        if (
            layout is not None
            and text is not None
            and layout.low <= row <= layout.high
            and layout.left <= col <= layout.right
        ):
            return text.fill(layout.values(row, col))
        expected = Translator(self.formula, origin=self.origin).translate_formula(
            address
        )
        if not self._tried:
            self._tried = True
            self._learn(expected, row, col)
        return expected

    def _learn(self, expected: str, row: int, col: int) -> None:
        tokens = Translator(self.formula, origin=self.origin).get_tokens()
        if _OPEN in self.formula or not tokens or tokens[0].type == "LITERAL":
            return
        layout = _Layout(*self.at)
        parts: list = ["="]
        for token in tokens:
            if token.type != "OPERAND" or token.subtype != "RANGE":
                parts.append(token.value)
                continue
            prefix, mark, body = token.value.rpartition("!")
            ends = _ends(body)
            if ends is not None:
                parts.extend(_spelt(layout, prefix + mark, ends))
            elif Translator.translate_range(token.value, 1, 1) == token.value:
                parts.append(token.value)
            else:
                return
        text = _Text(layout.write(parts))
        if (
            layout.low <= row <= layout.high
            and layout.left <= col <= layout.right
            and text.fill(layout.values(row, col)) == expected
        ):
            self._layout, self._text = layout, text


class _Source(NamedTuple):
    """A cell or a range that a copy reads, and how to write its id."""

    text: _Text  # as the formula spells it
    node: _Text  # its node id
    sheet: str
    cell: tuple[Any, Any] | None  # offset or fixed (column, row) of one cell


class CopyTemplate:
    """Writes the records of the copies of one formula on one sheet."""

    __slots__ = (
        "key",
        "form",
        "shared",
        "layout",
        "address",
        "formula",
        "record",
        "sources",
        "edges",
        "apart",
        "no_value",
        "has_comparison",
    )

    def __init__(self, key, form, shared, layout, formula, record, sources, edges):
        self.key, self.form, self.shared = key, form, shared
        self.layout: _Layout = layout
        self.address = _Text(layout.slot(0, col=True) + layout.slot(0, col=False))
        self.formula: _Text = formula
        self.record: _Text = record
        #: What must exist before the copy is written.
        self.sources: list[_Source] = sources
        #: The ids of everything it reads, names included, in reading order.
        self.edges: list[_Text] = edges
        #: Two references copied differently can meet on one cell.
        self.apart = False
        self.no_value = self.has_comparison = False

    def spells(self, formula: str, row: int, col: int) -> list[str] | None:
        """The values of the slots, when the cell holds a copy; or ``None``."""
        layout = self.layout
        if (
            not layout.low <= row <= layout.high
            or not layout.left <= col <= layout.right
        ):
            return None
        values = layout.values(row, col)
        return values if self.formula.fill(values) == formula else None


def scalar(value: Any) -> str:
    """``dump`` of a text, a number, a boolean or ``None``, without its setup."""
    kind = type(value)
    if kind is str:
        return encode_basestring(value)
    if kind is int or kind is float:
        return repr(value)
    return "null" if value is None else "true" if value else "false"


def value_texts(col: int, raw: str | None, value: Any, comparison: Any) -> list[str]:
    """The last slots of a cell, as JSON."""
    return [str(col), scalar(raw), scalar(value), scalar(comparison)]


def _marked_cell(record: dict, cell: str, formula: str) -> dict | None:
    """The record with slots for all that its cell, formula and value change.

    ``cell`` and ``formula`` are written with their own slots; the row is slot 0.
    """
    row, col = record["E"], record["F"]
    home, _, address = record["A"].rpartition("!")
    if address != a1(row, col) or record["D"] != address:
        return None
    marked = dict(record)
    marked.update(A=f"{home}!{cell}", D=cell, G=formula, V=formula)
    marked.update(E=f"{_BARE}0{_BARE}", F=f"{_BARE}{_COL}{_BARE}")
    marked["K"] = f"{_BARE}{_VALUE}{_BARE}"
    if "N" in record:
        marked["N"] = f"{_BARE}{_COMPARISON}{_BARE}"
    if record.get("U") is not None:
        marked["U"] = formula
    marked["X"] = {
        **record["X"],
        "cell": cell,
        "xmlCellAddress": cell,
        "rawXmlValue": f"{_BARE}{_RAW}{_BARE}",
    }
    source = {**record["W"], "cell": cell, "xmlCellAddress": cell}
    if source["xmlText"]:
        source["xmlText"] = formula[1:]
    if "shared" in source:
        source["shared"] = {**source["shared"], "translatedFormula": formula}
    marked["W"] = source
    return marked


class AnyFormula:
    """Writes the record of a formula that is not analyzed, whatever it says.

    Learnt from the record of one such cell, for all those of the same form.
    """

    def __init__(self, record: dict, written: str):
        row, letters, text = (f"{_OPEN}{n}{_CLOSE}" for n in range(3))
        self._text: _Text | None = None
        if _OPEN in written or _BARE in written or not record.keys() <= _FIELDS:
            return
        marked = _marked_cell(record, letters + row, "=" + text)
        if marked is not None:
            self._text = _Text(dump(marked))

    def write(self, row: int, col: int, formula: str, texts: list[str]) -> str | None:
        """The record; ``texts`` are the ``value_texts`` of the cell."""
        if self._text is None:
            return None
        escaped = encode_basestring(formula[1:])[1:-1]
        return self._text.fill([str(row), LETTERS[col], escaped, *texts])


def make_template(
    record: dict, tokens, local, key: str, form: int, shared: int | None
) -> CopyTemplate | None:
    """A template from one packed record, or ``None`` when it needs analysis.

    ``record`` has the short field names of the stored records. The caller
    checks what the template writes against real records before using it.
    """
    if not record.keys() <= _FIELDS or record["R"]:
        return None
    row, col, formula = record["E"], record["F"], record["G"]
    bindings = record.get("S", {})
    if record["Q"] != list(bindings.values()):
        return None
    layout = _Layout(row, col)
    spelt: dict[str, list] = {}
    parts: list = ["="]
    sources: list[tuple[str, str, Any]] = []
    anchors = set()
    for token in tokens:
        text = token.value
        if token.type != "OPERAND" or token.subtype != "RANGE" or token in local:
            parts.append(text)
            continue
        node = bindings.get(text)
        if node is None:
            return None
        if node.startswith("name:"):
            parts.append(text)
            spelt.setdefault(text, [node])
            continue
        if text in spelt:
            parts.extend(spelt[text][1])
            continue
        prefix, mark, body = text.rpartition("!")
        ends = _ends(body)
        if ends is None or "[" in prefix:
            return None
        if len(ends) == 2 and not layout.keep_order(*ends):
            return None
        written = _spelt(layout, prefix + mark, ends)
        parts.extend(written)
        spelt[text] = [node, written]
        anchors.add(tuple((end.col_fixed, end.row_fixed) for end in ends))
        sources.append((text, node, ends))
    if formula != "=" + "".join(token.value for token in tokens):
        return None

    marked_formula = layout.write(parts)
    marked_nodes: dict[str, str] = {}
    kept = []
    for text, node, ends in sources:
        sheet, mark, _ = node.rpartition("!")
        places = [layout.end(end) for end in ends]
        if ends[0].row is None:  # whole columns
            places = [(places[0][0], "1"), (places[1][0], str(MAX_ROW))]
        marked = layout.write(
            [
                sheet + mark,
                (places[0], "", ""),
                *([":", (places[1], "", "")] if len(places) == 2 else []),
            ]
        )
        marked_nodes[text] = marked
        kept.append(
            _Source(
                _Text(layout.write(spelt[text][1])),
                _Text(marked),
                split_sheet_prefix(node)[0] or "",
                places[0] if len(places) == 1 else None,
            )
        )
    for text, found in spelt.items():
        marked_nodes.setdefault(text, found[0])
    if len(set(marked_nodes.values())) != len(bindings):
        return None

    marked = _marked_cell(
        record, layout.slot(0, col=True) + layout.slot(0, col=False), marked_formula
    )
    if marked is None:
        return None
    if "S" in record:
        marked["Q"] = [marked_nodes[text] for text in bindings]
        marked["S"] = {
            (layout.write(spelt[text][1]) if len(spelt[text]) > 1 else text): (
                marked_nodes[text]
            )
            for text in bindings
        }

    template = CopyTemplate(
        key,
        form,
        shared,
        layout,
        _Text(marked_formula),
        _Text(dump(marked)),
        kept,
        [_Text(marked_nodes[text]) for text in bindings],
    )
    template.apart = len(anchors) > 1
    template.no_value = record["K"] is None
    template.has_comparison = "N" in record
    return template


def dump(value: Any) -> str:
    return json.dumps(value, ensure_ascii=False, separators=(",", ":"), allow_nan=False)


class _Seen(NamedTuple):
    """The record written for the first copy of a formula."""

    row: int
    col: int
    values: list[str]
    record: str


class Copies:
    """The templates in use, and the first record of each formula seen once.

    Both are kept for the sheet being analyzed and emptied when full, so a
    sheet of formulas that all differ costs no more memory than another.
    """

    TEMPLATES = 1024
    SEEN = 512
    #: Templates tried for a cell before it is analyzed: those of the cells
    #: above it, latest first, then that of the cell read before it.
    ABOVE = 3

    def __init__(self) -> None:
        self.sheet: int | None = None
        self._clear()

    def _clear(self) -> None:
        self.templates: dict[tuple, CopyTemplate] = {}
        self.above: dict[int, list[CopyTemplate]] = {}
        self.seen: dict[tuple, _Seen] = {}
        self.before: CopyTemplate | None = None

    def _enter(self, sheet: int) -> None:
        if sheet != self.sheet:
            self.sheet = sheet
            self._clear()

    def find(
        self, sheet: int, row: int, col: int, form: int, shared: int | None, text: str
    ) -> tuple[CopyTemplate, list[str]] | None:
        """The template of the copy this cell holds, and the values it takes."""
        self._enter(sheet)
        above = self.above.get(col, [])
        for template in above:
            if template.form == form and template.shared == shared:
                values = template.spells(text, row, col)
                if values is not None:
                    if template is not above[0]:
                        self._latest(col, template)
                    self.before = template
                    return template, values
        template = self.before
        if template is not None and template.form == form and template.shared == shared:
            values = template.spells(text, row, col)
            if values is not None:
                self._latest(col, template)
                return template, values
        return None

    def _latest(self, col: int, template: CopyTemplate) -> None:
        others = [t for t in self.above.get(col, ()) if t is not template]
        self.above[col] = [template, *others[: self.ABOVE - 1]]

    def learn(
        self,
        sheet: int,
        record: dict,
        written: str,
        raw: str | None,
        key: str,
        form: int,
        shared: int | None,
        tokens,
        local,
    ) -> None:
        """What the full analysis wrote for a formula it had no template for."""
        self._enter(sheet)
        self.before = None
        row, col = record["E"], record["F"]
        name = (key, form, shared)
        template = self.templates.get(name)
        if template is not None:
            self._use(col, template)
            return
        values = value_texts(col, raw, record["K"], record.get("N"))
        first = self.seen.get(name)
        if len(self.seen) >= self.SEEN:
            self.seen.clear()
        self.seen[name] = _Seen(row, col, values, written)
        if first is None or _OPEN in written or _BARE in written:
            return
        template = make_template(record, tokens, local, key, form, shared)
        if template is None:
            return
        for at in (first, self.seen[name]):
            filled = [*template.layout.values(at.row, at.col), *at.values]
            if template.record.fill(filled) != at.record:
                return
        if len(self.templates) >= self.TEMPLATES:
            self._clear()
        self.templates[name] = template
        self._use(col, template)

    def _use(self, col: int, template: CopyTemplate) -> None:
        self._latest(col, template)
        self.before = template
