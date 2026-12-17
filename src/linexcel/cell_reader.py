"""The cells of a worksheet, from their XML to the index.

``SourceCells.node`` describes any cell in full, with its problems and where
each fact was read. ``SourceCells.take`` is the short way for the cells that
make up nearly all of a large sheet: a saved value that the grid rebuilds
exactly, and a formula with nothing unusual about it. It takes a cell only when
the full description would hold nothing more, and leaves every other one.

A formula taken this way waits in ``FormulaStage`` as a few columns. Its node
is written once, when its sources are known, instead of being written without
them, read back and written again.
"""

from __future__ import annotations

import datetime as dt
import math
import sqlite3
import zlib
from typing import Any, NamedTuple
from xml.etree import ElementTree as ET

from openpyxl.utils.datetime import (
    CALENDAR_MAC_1904,
    CALENDAR_WINDOWS_1900,
    from_excel,
    from_ISO8601,
    to_excel,
)

from linexcel.cell_grid import DATE, NOT_DATE
from linexcel.formula_copies import (
    AnyFormula,
    Copies,
    SharedFormula,
    dump,
    value_texts,
)
from linexcel.formula_source import cell_source_fields, decode_xstring
from linexcel.refs import MAX_COL, MAX_ROW, a1, col_to_num, parse_ref, quote_sheet

_TYPES = frozenset({"n", "s", "str", "inlineStr", "b", "d", "e"})
_FORMULA_TYPES = frozenset({"n", "str", "b", "e"})
_INT_LIMIT = 1 << 63


def raise_storage_failure(error: Exception) -> None:
    """Raise again what is no fault of the workbook.

    SQLite gives up the rows of the open transaction when it has no room or no
    memory left: an import that went on would publish an index without them. A
    broken constraint loses nothing, and says something of the file read.
    """
    if isinstance(error, MemoryError) or (
        isinstance(error, sqlite3.Error)
        and not isinstance(error, sqlite3.IntegrityError)
    ):
        raise error


class SheetCells:
    """What the cells of one worksheet share."""

    def __init__(self, no: int, name: str, part: str | None, state: str):
        self.no, self.name, self.part, self.state = no, name, part, state
        self.prefix = quote_sheet(name) + "!"
        self._hidden: list[tuple[int, int]] = []
        self._hidden_at: dict[int, bool] = {}

    def hide_columns(self, first: int, last: int) -> None:
        self._hidden.append((first, last))
        self._hidden_at.clear()

    def hides(self, col: int) -> bool:
        hidden = self._hidden_at.get(col)
        if hidden is None:
            hidden = any(first <= col <= last for first, last in self._hidden)
            self._hidden_at[col] = hidden
        return hidden


class Form(NamedTuple):
    """All that a formula cell holds beside its formula and its saved value."""

    cell_type: str
    style: str | None
    has_value: bool
    row_hidden: bool
    column_hidden: bool


class SourceCells:
    """Reads the cells of one workbook."""

    def __init__(
        self, store, *, sha256, epoch1904, formats, format_kinds, strings_present
    ):
        self.store, self.db = store, store.db
        self.sha256 = sha256
        self.epoch1904 = epoch1904
        self.epoch = CALENDAR_MAC_1904 if epoch1904 else CALENDAR_WINDOWS_1900
        self.formats, self.format_kinds = formats, format_kinds
        self.strings_present = strings_present
        #: Text cells that name a string of a part the workbook lacks.
        self.missing_strings = 0
        self.sheet: SheetCells | None = None
        self._columns: dict[str, int] = {}
        self._styles: dict[str | None, int | None] = {}
        self._shared: dict[str, SharedFormula] = {}
        self._row, self._suffix = -1, ""

    def enter(self, sheet: SheetCells) -> None:
        """Read the cells of ``sheet`` from here on."""
        self.sheet = sheet
        self._shared.clear()

    def new_master(self, shared_id: str) -> None:
        """A shared formula was defined: forget the one that had its number."""
        self._shared.pop(shared_id, None)

    # Any cell -------------------------------------------------------------

    def value(self, element, raw, cell_type, style, is_formula) -> tuple[Any, Any]:
        """``(value, comparison value)`` of a cell; raises when unreadable."""
        value: Any = None
        comparison = None
        if cell_type == "inlineStr":
            text_element = element.find("{*}is")
            value = (
                ""
                if text_element is None
                else "".join(
                    e.text or ""
                    for e in text_element.findall("{*}t")
                    + text_element.findall("{*}r/{*}t")
                )
            )
            value = decode_xstring(value)
        elif cell_type == "s":
            if raw is None:
                raise ValueError("Shared-string index is missing")
            hit = self._string(raw)
            if hit is None:
                if not self.strings_present:
                    self.missing_strings += 1
                raise ValueError(f"Missing shared string {raw}")
            value = hit[0]
        elif cell_type in {"str", "e"}:
            value = (
                raw
                if raw is not None
                else ""
                if cell_type == "str" and not is_formula
                else None
            )
            if cell_type == "str" and value is not None:
                value = decode_xstring(value)
        elif cell_type == "b" and raw is not None:
            if raw not in {"0", "1"}:
                raise ValueError("Boolean cell value must be 0 or 1")
            value = raw == "1"
        elif cell_type == "d" and raw is not None:
            value = from_ISO8601(raw)
            comparison = to_excel(value, self.epoch)
        elif raw is not None:
            value = comparison = self._number(raw)
            if style < len(self.format_kinds) and self.format_kinds[style][0]:
                value = self._date(value, self.format_kinds[style][1])
        return value, comparison

    def _string(self, raw):
        return self.db.execute(
            "SELECT value FROM strings WHERE id=?", (int(raw),)
        ).fetchone()

    @staticmethod
    def _number(raw: str) -> int | float:
        if "." not in raw and "e" not in raw and "E" not in raw:
            return int(raw)
        value = float(raw)
        if not math.isfinite(value):
            raise ValueError("Non-finite stored numeric value")
        return value

    def _date(self, value: int | float, elapsed: bool) -> Any:
        if not self.epoch1904 and 60 <= value < 61:
            return value  # 29 February 1900, which no calendar has.
        return from_excel(value, self.epoch, timedelta=elapsed)

    def node(
        self,
        element: ET.Element,
        address: str,
        row: int,
        col: int,
        formula: str | None,
        problems: list[str],
        *,
        row_hidden: bool,
        canonical_origin: str = "xml",
        shared_master: tuple[str, str] | None = None,
        translation_status: str | None = None,
        translated_formula: str | None = None,
    ) -> dict[str, Any] | None:
        """The node of a cell, or ``None`` when it holds nothing."""
        from linexcel.lazy import _INPUT_ERROR_KINDS, _json

        sheet = self.sheet
        assert sheet is not None
        cell_type = element.get("t", "n")
        if cell_type not in _TYPES:
            problems.append(f"Unsupported stored cell type: {cell_type}")
        raw = element.findtext("{*}v")
        if raw == "" and cell_type not in {"str", "inlineStr"}:
            raw = None
        style = int(element.get("s", "0"))
        unreadable = False
        try:
            value, comparison = self.value(
                element, raw, cell_type, style, formula is not None
            )
            if cell_type == "e" and formula is None and value not in _INPUT_ERROR_KINDS:
                problems.append(
                    "Unknown Excel error input is not supported for recalculation."
                )
        except Exception as exc:
            raise_storage_failure(exc)
            unreadable = True
            problems.append(
                f"Stored cell value is unreadable: {type(exc).__name__}: {exc}"
            )
            value = comparison = None
        if not (
            formula is not None
            or value is not None
            or cell_type in {"inlineStr", "s", "str"}
            or problems
        ):
            return None
        shown = _json(value)
        return {
            "id": sheet.prefix + address,
            "kind": "cell" if formula is not None else "input",
            "sheet": sheet.name,
            "cell": address,
            "row": row,
            "column": col,
            "formula": formula,
            **cell_source_fields(
                element,
                workbook_sha256=self.sha256,
                worksheet_part=sheet.part,
                sheet=sheet.name,
                cell=address,
                canonical_formula=formula,
                canonical_origin=canonical_origin,
                shared_master=shared_master,
                translation_status=translation_status,
                translated_formula=translated_formula,
                unreadable_value=unreadable,
            ),
            "numberFormat": self.formats[style]
            if 0 <= style < len(self.formats)
            else "General",
            "sourceDataType": "f" if formula is not None else cell_type,
            "context": {
                "sheetState": sheet.state,
                "rowHidden": row_hidden,
                "columnHidden": sheet.hides(col),
            },
            "value": shown,
            "cached_value": shown,
            "cachedValueKind": "error" if cell_type == "e" else "scalar",
            "cached_comparison_value": comparison if comparison is not None else shown,
            "cache_status": "unknown"
            if formula is not None and value is None
            else "saved",
            "provenance": "saved_cache" if formula is not None else "saved_input",
            "dependencies": [],
            "diagnostics": problems,
        }

    # The short way --------------------------------------------------------

    def take(self, element: ET.Element, row: int, row_hidden: bool) -> str | None:
        """Keep a plain cell; say whether it counts in ``formulas`` or ``inputs``.

        ``None`` leaves the cell, untouched, to ``node``.
        """
        address = element.get("r")
        if row != self._row:
            self._row = row
            self._suffix = str(row) if 1 <= row <= MAX_ROW else "\0"
        suffix = self._suffix
        if address is None or not address.endswith(suffix):
            return None
        col = self._columns.get(address[: -len(suffix)])
        if col is None:
            letters = address[: -len(suffix)]
            if not (letters.isascii() and letters.isalpha() and letters.isupper()):
                return None
            col = col_to_num(letters) if len(letters) <= 3 else MAX_COL + 1
            if col > MAX_COL:
                return None
            self._columns[letters] = col
        style = element.get("s")
        if style not in self._styles:
            try:
                number = int("0" if style is None else style)
            except ValueError:
                number = -1
            self._styles[style] = number if 0 <= number < len(self.formats) else None
        number = self._styles[style]
        if number is None:
            return None
        children = len(element)
        if not 1 <= children <= 2:
            return None
        first = element[0]
        if len(first):
            return self._inline(element, first, row, col, number, row_hidden)
        name = element.tag[:-1]
        if first.tag == name + "f":
            last = None
            if children == 2:
                last = element[1]
                if last.tag != name + "v" or len(last):
                    return None
            return self._formula(element, first, last, address, row, col, row_hidden)
        if children != 1 or first.tag != name + "v" or not first.text:
            return None
        return self._literal(
            element.get("t", "n"), first.text, row, col, number, row_hidden
        )

    def _inline(self, element, holder, row, col, style, row_hidden):
        """A text written in the cell itself, in one piece."""
        name = element.tag[:-1]
        if (
            element.get("t") != "inlineStr"
            or len(element) != 1
            or holder.tag != name + "is"
            or len(holder) != 1
            or holder[0].tag != name + "t"
        ):
            return None
        text = holder[0].text or ""
        if "_x" in text:
            return None
        return self._place("inlineStr", text, NOT_DATE, row, col, style, row_hidden)

    def _literal(self, kind, raw, row, col, style, row_hidden):
        value: Any
        date_kind = NOT_DATE
        if kind == "n":
            try:
                value = self._number(raw)
                if self.format_kinds[style][0]:
                    shown = self._date(value, self.format_kinds[style][1])
                    if shown is not value:
                        if not isinstance(shown, (dt.datetime, dt.date, dt.time)):
                            return None
                        date_kind = DATE
            except (ValueError, OverflowError, TypeError):
                return None
            if type(value) is int:
                if not -_INT_LIMIT <= value < _INT_LIMIT:
                    return None
            elif value == 0 and math.copysign(1.0, value) < 0:
                return None
        elif kind == "s":
            try:
                hit = self._string(raw)
            except (ValueError, OverflowError):
                return None
            if hit is None:
                return None
            value = hit[0]
        elif kind == "str":
            if "_x" in raw:
                return None
            value = raw
        elif kind == "b":
            if raw not in {"0", "1"}:
                return None
            value = int(raw)
        elif kind == "e":
            from linexcel.lazy import _INPUT_ERROR_KINDS

            if raw not in _INPUT_ERROR_KINDS:
                return None
            value = raw
        else:
            return None
        return self._place(kind, value, date_kind, row, col, style, row_hidden)

    def _place(self, kind, value, date_kind, row, col, style, row_hidden):
        sheet = self.sheet
        assert sheet is not None
        if self.store.grid_writer.place(
            sheet.name,
            row,
            col,
            value,
            (kind, self.formats[style], date_kind, 1),
            row_hidden,
            sheet.hides(col),
            (self.sha256, sheet.part, sheet.state),
        ):
            return "inputs"
        return None

    def _formula(self, element, formula, value, address, row, col, row_hidden):
        kind = element.get("t", "n")
        if kind not in _FORMULA_TYPES:
            return None
        sheet = self.sheet
        assert sheet is not None
        text, master = formula.text, None
        attributes = formula.attrib
        if attributes:
            if text or len(attributes) != 2 or attributes.get("t") != "shared":
                return None
            master = self._master(attributes.get("si"))
            if master is None:
                return None
            try:
                text = master.translate(address, row, col)
            except Exception:
                return None  # ``node`` says why.
        elif text:
            text = "=" + text
        else:
            return None
        if not self.store.grid_writer.advance(sheet.name, row, col):
            return None
        self.store.stage.add(
            sheet,
            row,
            col,
            (kind, element.get("s"), value is not None, row_hidden, sheet.hides(col)),
            master,
            None if value is None else value.text,
            text,
        )
        return "formulas"

    def _master(self, shared_id: str | None) -> SharedFormula | None:
        if shared_id is None:
            return None
        master = self._shared.get(shared_id)
        if master is None:
            assert self.sheet is not None
            hit = self.db.execute(
                "SELECT origin,formula FROM shared WHERE sheet=? AND id=?",
                (self.sheet.name, shared_id),
            ).fetchone()
            rect = parse_ref(hit[0]) if hit else None
            if rect is None:
                return None
            if len(self._shared) >= 256:
                self._shared.clear()
            master = self._shared[shared_id] = SharedFormula(
                shared_id, hit[1], hit[0], rect.r1, rect.c1
            )
        return master


class Staged(NamedTuple):
    """A formula waiting for its analysis, as ``staged_formulas`` holds it."""

    seq: int
    sheet: int
    row: int
    col: int
    form: int
    shared: int | None
    raw: str | None
    formula: str


class FormulaStage:
    """The formulas between their reading and their analysis.

    A temporary table of the index file holds them, so memory does not grow
    with them; ``close`` drops it, and the indexes built next reuse its pages.
    """

    BATCH = 512
    #: Cells of the rows kept to tell a cell that exists from a blank one.
    _CELLS_KEPT = 8_192

    def __init__(self, store, cells: SourceCells):
        self.store, self.db, self.cells = store, store.db, cells
        self.sheets: list[SheetCells] = []
        self._numbers: dict[str, int] = {}
        self.forms: list[Form] = []
        self._form_numbers: dict[tuple, int] = {}
        self._masters = 0
        self._read: list[tuple] = []
        self._last: tuple[int, int, int] | None = None
        self._sealed = False
        #: Formulas staged and not yet written as nodes.
        self.waiting = 0
        self.copies = Copies()
        self._unanalyzed: dict[tuple, AnyFormula] = {}
        self._nodes: list[tuple] = []
        #: The ids of the nodes written and not yet sent to the index.
        self.unsent: set[str] = set()
        self._edges: list[tuple[str, str]] = []
        self._patterns: dict[str, list] = {}
        self._rows: dict[tuple[str, int], set[int]] = {}
        self._cells_kept = 0
        self._ranges: set[str] = set()
        self.db.execute(
            "CREATE TABLE staged_formulas(seq INTEGER PRIMARY KEY,"
            "sheet INTEGER NOT NULL,row INTEGER NOT NULL,col INTEGER NOT NULL,"
            "form INTEGER NOT NULL,shared INTEGER,raw TEXT,formula TEXT NOT NULL)"
        )
        self.db.execute(
            "CREATE TABLE staged_masters(no INTEGER PRIMARY KEY,id TEXT NOT NULL,"
            "cell TEXT NOT NULL,formula TEXT NOT NULL)"
        )

    # Reading --------------------------------------------------------------

    def open_sheet(self, name: str, part: str | None, state: str) -> SheetCells:
        sheet = SheetCells(len(self.sheets), name, part, state)
        self.sheets.append(sheet)
        self._numbers.setdefault(name, sheet.no)
        self._last = None
        return sheet

    def add(
        self,
        sheet: SheetCells,
        row: int,
        col: int,
        form: tuple[str, str | None, bool, bool, bool],
        master: SharedFormula | None,
        raw: str | None,
        formula: str,
    ) -> None:
        number = self._form_numbers.get(form)
        if number is None:
            number = self._form_numbers[form] = len(self.forms)
            self.forms.append(Form(*form))
        shared = None
        if master is not None:
            shared = master.number
            if shared is None:
                self._masters += 1
                shared = master.number = self._masters
                self.db.execute(
                    "INSERT INTO staged_masters VALUES (?,?,?,?)",
                    (shared, master.id, master.origin, master.formula[1:]),
                )
        self._read.append(
            (self.store.take_seq(), sheet.no, row, col, number, shared, raw, formula)
        )
        self._last = sheet.no, row, col
        self.waiting += 1
        if len(self._read) >= self.BATCH:
            self.flush_read()

    def flush_read(self) -> None:
        if self._read:
            self.db.executemany(
                "INSERT INTO staged_formulas VALUES (?,?,?,?,?,?,?,?)", self._read
            )
            self._read = []

    def discard(self, after: int) -> None:
        """Forget the formulas of the sheet whose reading stopped."""
        self.flush_read()
        self.waiting -= self.db.execute(
            "DELETE FROM staged_formulas WHERE seq>?", (after,)
        ).rowcount

    def release(self, node: dict) -> None:
        """Write the staged formula that ``node`` is about to replace.

        Only a worksheet that repeats a cell has one, or two worksheets of one
        name; the later cell then replaces the node of the first, as it does for
        any other cell.
        """
        number = self._numbers.get(node["sheet"])
        if number is None:
            return
        at = number, node["row"], node["column"]
        being_read = number == self.sheets[-1].no
        if being_read and (self._last is None or at > self._last):
            return
        self.flush_read()
        self._index()
        for hit in self.db.execute(
            "SELECT * FROM staged_formulas WHERE sheet=? AND row=? AND col=?", at
        ).fetchall():
            staged = Staged(*hit)
            self.db.execute("DELETE FROM staged_formulas WHERE seq=?", (staged.seq,))
            self.waiting -= 1
            self.write(staged, self.node(staged))
            self.flush()

    def _index(self) -> None:
        self.db.execute(
            "CREATE INDEX IF NOT EXISTS staged_position "
            "ON staged_formulas(sheet,row,col)"
        )

    def seal(self) -> None:
        """Every sheet is read: positions can be asked for from here on."""
        self.flush_read()
        self._index()
        self._sealed = True

    # Analysis -------------------------------------------------------------

    def after(self, seq: int) -> list[Staged]:
        """The next formulas, in reading order."""
        rows = self.db.execute(
            "SELECT * FROM staged_formulas WHERE seq>? ORDER BY seq LIMIT ?",
            (seq, self.BATCH),
        )
        return list(map(Staged._make, rows))

    def node(self, staged: Staged) -> dict[str, Any]:
        """The node ``SourceCells.node`` describes for this formula."""
        from linexcel.lazy_store import NOT_ANALYZED

        form = self.forms[staged.form]
        address = a1(staged.row, staged.col)
        element = ET.Element("c", {"r": address, "t": form.cell_type})
        if form.style is not None:
            element.set("s", form.style)
        formula = ET.SubElement(element, "f")
        extra: dict[str, Any] = {}
        if staged.shared is None:
            formula.text = staged.formula[1:]
        else:
            shared_id, cell, text = self.db.execute(
                "SELECT id,cell,formula FROM staged_masters WHERE no=?",
                (staged.shared,),
            ).fetchone()
            formula.attrib.update(t="shared", si=shared_id)
            extra = {
                "canonical_origin": "shared_translation",
                "shared_master": (cell, text),
                "translation_status": "translated",
                "translated_formula": staged.formula,
            }
        if form.has_value:
            ET.SubElement(element, "v").text = staged.raw
        reading, self.cells.sheet = self.cells.sheet, self.sheets[staged.sheet]
        try:
            node = self.cells.node(
                element,
                address,
                staged.row,
                staged.col,
                staged.formula,
                [],
                row_hidden=form.row_hidden,
                **extra,
            )
        finally:
            self.cells.sheet = reading
        assert node is not None  # A formula always has one.
        node["diagnostics"].append(NOT_ANALYZED)
        return node

    def get(self, node_id: str) -> dict[str, Any] | None:
        """The node of a formula not yet analyzed, by its id."""
        rect = parse_ref(node_id) if self._sealed else None
        if rect is None or rect.sheet is None or rect.ncells != 1:
            return None
        number = self._numbers.get(rect.sheet)
        if (
            number is None
            or self.sheets[number].prefix + a1(rect.r1, rect.c1) != node_id
        ):
            return None
        hit = self.db.execute(
            "SELECT * FROM staged_formulas WHERE sheet=? AND row=? AND col=?",
            (number, rect.r1, rect.c1),
        ).fetchone()
        return None if hit is None else self.node(Staged(*hit))

    def holds(self, sheet: str, row: int, col: int) -> bool:
        """Whether the index has a cell there, read or added since."""
        known = self._rows.get((sheet, row))
        if known is None:
            known = self._stored_columns(sheet, row)
            self._cells_kept += len(known) + 1
            if self._cells_kept > self._CELLS_KEPT:
                self._rows.clear()
                self._cells_kept = len(known) + 1
            self._rows[sheet, row] = known
        if col in known:
            return True
        if self.store.has_node(f"{quote_sheet(sheet)}!{a1(row, col)}"):
            known.add(col)
            return True
        return False

    def _stored_columns(self, sheet: str, row: int) -> set[int]:
        found = self.store.grid.columns_at(sheet, row)
        number = self._numbers.get(sheet)
        if number is not None:
            found.update(
                col
                for (col,) in self.db.execute(
                    "SELECT col FROM staged_formulas WHERE sheet=? AND row=?",
                    (number, row),
                )
            )
        return found

    def _value(self, staged: Staged) -> tuple[Any, Any, bool]:
        """A formula's saved value as its node shows it, the value it compares
        by, and whether the record holds both; raises when unreadable."""
        form = self.forms[staged.form]
        raw = staged.raw
        if raw is None and form.has_value and form.cell_type == "str":
            raw = ""
        value, comparison = self.cells.value(
            None, raw, form.cell_type, int(form.style or 0), True
        )
        if type(value) not in (int, float, str, bool, type(None)):
            from linexcel.lazy import _json

            value = _json(value)
        compared = comparison is not None and (
            comparison != value or type(comparison) is not type(value)
        )
        return value, comparison if compared else None, compared

    def write_unanalyzed(self, staged: Staged) -> None:
        """Write a formula with its saved value, and that its sources are unknown."""
        key = None
        try:
            value, comparison, compared = self._value(staged)
        except Exception:
            pass  # ``node`` records why the value is unreadable.
        else:
            key = staged.sheet, staged.form, staged.shared, value is None, compared
            template = self._unanalyzed.get(key)
            if template is not None:
                record = template.write(
                    staged.row,
                    staged.col,
                    staged.formula,
                    value_texts(staged.col, staged.raw, value, comparison),
                )
                if record is not None:
                    self._queue(
                        staged,
                        self.sheets[staged.sheet].prefix + a1(staged.row, staged.col),
                        record,
                        None,
                        None if value is None else str(value),
                    )
                    return
        record, text = self.write(staged, self.node(staged))
        if key is not None and key not in self._unanalyzed:
            if len(self._unanalyzed) >= Copies.TEMPLATES:
                self._unanalyzed.clear()
            self._unanalyzed[key] = AnyFormula(record, text)

    def write_copy(self, staged: Staged, bind) -> bool:
        """Write the node of a copy of a formula already analyzed.

        ``bind(text, sheet)`` resolves a reference as the full analysis does:
        it adds the blank cell or the range that the copy is first to read.
        """
        found = self.copies.find(
            staged.sheet,
            staged.row,
            staged.col,
            staged.form,
            staged.shared,
            staged.formula,
        )
        if found is None:
            return False
        template, slots = found
        try:
            value, comparison, compared = self._value(staged)
        except Exception:
            return False  # ``node`` records why the value is unreadable.
        if (value is None) != template.no_value or compared != template.has_comparison:
            return False
        sources = [edge.fill(slots) for edge in template.edges]
        if template.apart and len(set(sources)) != len(sources):
            return False
        row, col = staged.row, staged.col
        for source in template.sources:
            cell = source.cell
            if cell is not None:
                at_row = int(cell[1]) if type(cell[1]) is str else row + cell[1]
                at_col = col_to_num(cell[0]) if type(cell[0]) is str else col + cell[0]
                if self.holds(source.sheet, at_row, at_col):
                    continue
            else:
                node_id = source.node.fill(slots)
                if node_id in self._ranges or self.store.has_node(node_id):
                    continue
                if len(self._ranges) >= 4096:
                    self._ranges.clear()
                self._ranges.add(node_id)
            bind(source.text.fill(slots), self.sheets[staged.sheet].name)
        sheet = self.sheets[staged.sheet]
        node_id = sheet.prefix + template.address.fill(slots)
        slots += value_texts(col, staged.raw, value, comparison)
        self._queue(
            staged,
            node_id,
            template.record.fill(slots),
            template.key,
            None if value is None else str(value),
        )
        self._count(template.key, sheet.name, None)
        edges = self._edges
        for source_id in sources:
            edges.append((source_id, node_id))
        return True

    def write(
        self, staged: Staged, node: dict, group=None, tokens=None, local=None
    ) -> tuple[dict, str]:
        """Write a node described in full, and learn from it how to copy it."""
        from linexcel.lazy_store import packed_fields

        key = group["id"] if group else None
        record = packed_fields(node)
        text = dump(record)
        value = node.get("value")
        self._queue(
            staged, node["id"], text, key, None if value is None else str(value)
        )
        if group is not None and local is not None and group["status"] == "canonical":
            self.copies.learn(
                staged.sheet,
                record,
                text,
                staged.raw,
                group["id"],
                staged.form,
                staged.shared,
                tokens,
                local,
            )
        return record, text

    def _queue(self, staged, node_id, text, key, value) -> None:
        self.unsent.add(node_id)
        self._nodes.append(
            (
                staged.seq,
                node_id,
                "cell",
                self.sheets[staged.sheet].name,
                staged.row,
                staged.col,
                zlib.compress(text.encode(), 1),
                key,
                staged.formula,
                value,
            )
        )

    def edge(self, source: str, target: str) -> None:
        self._edges.append((source, target))

    def _count(self, key: str, sheet: str, group: dict | None) -> None:
        found = self._patterns.get(key)
        if found is not None:
            found[1] += 1
        else:
            # Without a group the pattern is already stored, and only counted.
            self._patterns[key] = [sheet, 1, "" if group is None else dump(group)]

    def count_member(self, group: dict) -> None:
        """One more member of a pattern, stored with its first one."""
        self._count(group["id"], group["sheet"], group)

    def flush(self) -> None:
        """Send what was written since the last call to the index."""
        if self._nodes:
            self.store.add_formulas(self._nodes)
            self._nodes = []
            self.unsent.clear()
        if self._patterns:
            self.db.executemany(
                "INSERT INTO patterns VALUES (?,?,?,?) ON CONFLICT(id) DO UPDATE SET "
                "member_count=member_count+excluded.member_count",
                [(key, *found) for key, found in self._patterns.items()],
            )
            self._patterns = {}
        if self._edges:
            self.db.executemany("INSERT OR IGNORE INTO edges VALUES (?,?)", self._edges)
            self._edges = []

    def close(self) -> None:
        self.flush()
        self.db.execute("DROP TABLE staged_formulas")
        self.db.execute("DROP TABLE staged_masters")
