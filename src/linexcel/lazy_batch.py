"""The results of many cells, each one the result that ``calc`` gives.

``lazy._evaluate_index`` answers for one cell and loads all that it depends on.
A report needs thousands of results, and their closures overlap. ``Results``
goes through what they depend on once, sources first, and calculates ordinary
formulas a few thousand at a time: what is already known enters the engine as a
value.

Formulas and engines are prepared by the functions that ``_evaluate_index``
itself uses. Whatever takes more than that to judge (array formulas, circular
references, hidden rows, implicit intersection, a function the engine lacks) is
given to ``_evaluate_index``: it decides, here as for ``calc``.
"""

from __future__ import annotations

from collections.abc import Callable, Iterable, Iterator
from functools import lru_cache
from typing import Any, NamedTuple

from linexcel import lazy
from linexcel.calculation_context import evaluation_context
from linexcel.formula_scope import local_tokens
from linexcel.lazy_store import WorkbookIndex, _subtract
from linexcel.structured_refs import formula_tokens

#: Formulas one engine holds. More would gain little time and take memory.
_CHUNK = 5_000
#: What one cell may depend on when ``_evaluate_index`` decides, as for ``calc``.
MAX_CLOSURE = 20_000
_SCRATCH = "linexcel scratch"

Bounds = tuple[int, int, int, int]


class Reading(NamedTuple):
    """A calculated cell, as ``_evaluate_index`` describes it."""

    raw: Any
    value: Any
    kind: str
    comparison: str


class _View:
    """The index with its last nodes kept decoded: a source has many readers."""

    def __init__(self, store: WorkbookIndex):
        self.meta, self.db = store.meta, store.db

        @lru_cache(maxsize=4 * _CHUNK)
        def read(node_id: str) -> dict[str, Any] | None:
            return store.get(node_id)

        self._read = read

    def __getitem__(self, node_id: str) -> dict[str, Any]:
        node = self._read(node_id)
        if node is None:
            raise KeyError(node_id)
        return node

    def get(self, node_id: str | None, default: Any = None) -> Any:
        node = self._read(node_id) if node_id is not None else None
        return default if node is None else node


class _Cover:
    """Rectangles already looked at, so that nested ranges are read once."""

    def __init__(self) -> None:
        self.sheets: dict[str, list[Bounds]] = {}

    def missing(self, sheet: str, bounds: Bounds) -> list[Bounds]:
        pieces = [bounds]
        for known in self.sheets.get(sheet, ()):
            if known[0] > bounds[2] or known[2] < bounds[0]:
                continue
            pieces = [part for piece in pieces for part in _subtract(piece, known)]
            if not pieces:
                break
        return pieces

    def add(self, sheet: str, bounds: Bounds) -> None:
        r1, c1, r2, c2 = bounds
        known = self.sheets.setdefault(sheet, [])
        # A running total extends the range before it.
        known[:] = [
            k
            for k in known
            if not (r1 <= k[0] and c1 <= k[1] and k[2] <= r2 and k[3] <= c2)
        ]
        known.append(bounds)


class Results:
    """What cells calculate to, found on demand and kept."""

    def __init__(self, store: WorkbookIndex, out_of_time: Callable[[], bool]):
        self.store, self.out_of_time = store, out_of_time
        self.nodes = _View(store)
        self.context = evaluation_context(None)
        self.readings: dict[str, Reading] = {}
        #: Why a cell has no result.
        self.refused: dict[str, str] = {}
        #: Those whose readers may still have one: see ``_judge``.
        self._undecided: set[str] = set()
        #: Cells that read the clock or draw a number, and their readers.
        self.volatile: set[str] = set()
        #: The workbooks not supplied of which the kept values count in a
        #: cell, however far: the ``linkCache`` of ``_evaluate_index``.
        self.kept: dict[str, frozenset[str]] = {}
        self._bad_inputs: dict[str, list[tuple[int, int, str, str]]] | None = None
        self._ranges = _Cover()
        #: Array formulas, with the ranges they fill in part and the names of
        #: both. The file need not hold their cells, and ``A1#`` needs the
        #: formula: only an engine that spills it can answer their readers.
        self._spilled: set[str] = set()
        self._arrays = bool(
            store.db.execute("SELECT 1 FROM array_definitions LIMIT 1").fetchone()
        )
        self._chunk: list[str] = []
        self._queued: set[str] = set()

    # Finding results --------------------------------------------------------

    def settle(self, targets: Iterable[str]) -> bool:
        """Calculate ``targets`` and their sources; ``False`` when time ran out."""
        for target in targets:
            if not self._reach(target):
                return False
        return self._flush()

    def _settled(self, node_id: str) -> bool:
        return (
            node_id in self.readings
            or node_id in self.refused
            or node_id in self._queued
        )

    def _reach(self, target: str) -> bool:
        """Queue a cell after all that it reads, which makes any cut sound."""
        path: dict[str, Iterator[str]] = {}
        trail = [target]
        if self._settled(target):
            return True
        path[target] = self._sources(target)
        while trail:
            current = trail[-1]
            for source in path[current]:
                if source in path:
                    # A circular reference: one cell of it settles the others.
                    loop = trail[trail.index(source) :]
                    if not self._judge(self._cell_in(loop), loop):
                        return False
                    continue
                if self._settled(source):
                    continue
                trail.append(source)
                path[source] = self._sources(source)
                break
            else:
                trail.pop()
                del path[current]
                if not self._finish(current):
                    return False
        return True

    def _cell_in(self, loop: list[str]) -> str:
        return next(n for n in loop if self.nodes[n]["kind"] in _CALCULATED)

    def _sources(self, node_id: str) -> Iterator[str]:
        """The nodes to settle first; a literal has no result to wait for."""
        node = self.nodes[node_id]
        if node["kind"] in _CALCULATED and node_id not in self.refused:
            if why := self._refusal(node):
                self.refused[node_id] = why
                return
        for source in node["dependencies"]:
            found = self.nodes.get(source)
            if found is None or found["kind"] != "input":
                yield source
        if node["kind"] == "range":
            bounds = tuple(node["bounds"])
            for piece in self._ranges.missing(node["sheet"], bounds):
                yield from self.store.range_members(
                    node["sheet"], piece, kind="calculated"
                )
            self._ranges.add(node["sheet"], bounds)

    def _refusal(self, node: dict[str, Any]) -> str | None:
        """What ``_evaluate_index`` refuses before it calculates anything."""
        from linexcel.engine import is_too_deep

        if node["diagnostics"]:
            return f"{node['id']}: {node['diagnostics'][0]}"
        if node.get("formula") and is_too_deep(node["formula"]):
            return (
                f"{node['id']}: Formula exceeds the native engine's safe "
                "complexity limit."
            )
        return None

    def _finish(self, node_id: str) -> bool:
        """Every source of a node is settled: so is the node, or it is queued."""
        node = self.nodes[node_id]
        if node_id in self.readings or node_id in self.refused:
            return True
        blocked = next(self._blocked(node), None)
        if blocked and blocked not in self._undecided:
            self.refused[node_id] = self.refused[blocked]
            return True
        if node.get("linkCache"):
            self.kept[node_id] = frozenset({node["sourceFile"]})
        elif self.kept:
            found = {self.kept[s] for s in self._parts(node) if s in self.kept}
            if found:
                self.kept[node_id] = frozenset().union(*found)
        if node["kind"] not in _CALCULATED:
            # Structural: only whether it can be read matters to its readers.
            if why := self._unreadable(node):
                self.refused[node_id] = why
            elif blocked:
                self.refused[node_id] = self.refused[blocked]
                self._undecided.add(node_id)
            else:
                if any(source in self.volatile for source in self._parts(node)):
                    self.volatile.add(node_id)
                if self._fills_itself(node):
                    self._spilled.add(node_id)
                self._queued.add(node_id)
            return True
        for source in node["dependencies"]:
            found = self.nodes.get(source, {})
            if found.get("kind") == "input" and found.get("diagnostics"):
                self.refused[node_id] = f"{source}: {found['diagnostics'][0]}"
                return True
        if _reads_clock(node) or any(s in self.volatile for s in self._parts(node)):
            self.volatile.add(node_id)
        if node.get("arrayBounds"):
            self._spilled.add(node_id)
        if blocked or self._needs_judge(node):
            return self._judge(node_id)
        self._chunk.append(node_id)
        self._queued.add(node_id)
        return len(self._chunk) < _CHUNK or self._flush()

    def _blocked(self, node: dict[str, Any]) -> Iterator[str]:
        refused = [s for s in self._parts(node) if s in self.refused]
        # One that settles the question comes before one that leaves it open.
        yield from sorted(refused, key=self._undecided.__contains__)

    def _parts(self, node: dict[str, Any]) -> Iterator[str]:
        """What a node reads directly, the results of a range included."""
        yield from node["dependencies"]
        if node["kind"] == "range" and (self.refused or self.volatile or self.kept):
            yield from self.store.range_members(
                node["sheet"], node["bounds"], kind="calculated"
            )

    def _unreadable(self, node: dict[str, Any]) -> str | None:
        if refusals := lazy._refusals(node):
            return f"{node['id']}: {refusals[0]}"
        if node["kind"] == "name" and lazy._name_expression(node, self.nodes) is None:
            return f"{node['id']}: This defined name cannot be calculated."
        if node["kind"] == "range":
            if self._bad_inputs is None:
                self._bad_inputs = {}
                for found in self.store.stored_inputs():
                    if found["diagnostics"]:
                        self._bad_inputs.setdefault(found["sheet"], []).append(
                            (
                                found["row"],
                                found["column"],
                                found["id"],
                                found["diagnostics"][0],
                            )
                        )
            r1, c1, r2, c2 = node["bounds"]
            for row, column, node_id, why in self._bad_inputs.get(node["sheet"], ()):
                if r1 <= row <= r2 and c1 <= column <= c2:
                    return f"{node_id}: {why}"
        return None

    def _fills_itself(self, node: dict[str, Any]) -> bool:
        if not self._arrays:
            return False
        if node["kind"] == "range":
            return bool(
                self.store.array_anchors(node["sheet"], node["bounds"], limit=1)
            )
        return any(source in self._spilled for source in node["dependencies"])

    def _needs_judge(self, node: dict[str, Any]) -> bool:
        if node["kind"] == "array_result" or node.get("arrayBounds"):
            return True
        if any(source in self._spilled for source in node["dependencies"]):
            return True
        formula = node["formula"].upper()
        return any(f"{function}(" in formula for function in _LOOK_AT_CELLS)

    def _judge(self, node_id: str, loop: Iterable[str] = ()) -> bool:
        """Ask ``_evaluate_index``, and keep all that it went through.

        ``loop`` is the circular reference that the cell is part of.
        """
        if self.out_of_time():
            return False
        found: dict[str, Reading] = {}
        result = lazy._evaluate_index(
            self.store, node_id, MAX_CLOSURE, self.context, readings=found
        )
        if result["status"] == "completed":
            self.refused.pop(node_id, None)
            self._undecided.discard(node_id)
            if result.get("volatile"):
                # Which of the others read the clock is not known from here.
                found = {node_id: found[node_id]} if node_id in found else {}
            elif kept := result.get("linkCache"):
                # Nor which rest on kept values, but for those that read each other.
                members = {node_id, *loop}
                found = {name: found[name] for name in found if name in members}
                self.kept.update(dict.fromkeys(members, frozenset(kept)))
            for name, reading in found.items():
                self.readings.setdefault(name, reading)
            if node_id not in self.readings:
                self.refused[node_id] = f"{node_id}: The engine gave no value."
                self._undecided.add(node_id)
            return True
        self.refused[node_id] = str(result["diagnostics"][0])
        codes = {d.get("code") for d in result.get("capabilityDiagnostics", ())}
        limited = result.get("coverage", {}).get("engineLimitationObserved")
        if limited or "function_unavailable" in codes:
            # Seen while calculating: a reader that does not take the branch
            # where it stands can have a result.
            self._undecided.add(node_id)
        return True

    # Calculating ------------------------------------------------------------

    def _flush(self) -> bool:
        """Calculate the queued formulas in one engine."""
        chunk, self._chunk = self._chunk, []
        if not chunk:
            return True
        if self.out_of_time():
            return False
        doubtful = set(chunk) - self._calculate(chunk)
        self._queued.difference_update(chunk)
        for node_id in chunk:
            # A reader of a doubtful cell is doubtful itself.
            if node_id in doubtful and node_id not in self.readings:
                blocked = next(self._blocked(self.nodes[node_id]), None)
                if blocked and blocked not in self._undecided:
                    self.refused[node_id] = self.refused[blocked]
                elif not self._judge(node_id):
                    return False
        return True

    def _calculate(self, chunk: list[str]) -> set[str]:
        """The cells of the chunk that this engine can answer for."""
        from linexcel.implicit_intersection import implicit_intersection_reference

        engine, epoch, aliases, missing = self._loaded(chunk)
        if engine is None:
            return set()
        members = set(chunk)
        concerned, functions = set(), {}
        for node_id in chunk:
            node = self.nodes[node_id]
            formula, tokens = lazy._native_formula(node, self.nodes, aliases, missing)
            functions[node_id] = {
                t.value for t in tokens if t.type == "FUNC" and t.subtype == "OPEN"
            }
            if lazy._may_read_ranges(node) and implicit_intersection_reference(formula):
                concerned.add(node_id)
            engine.set_formula(
                aliases.get(node["sheet"], node["sheet"]),
                node["row"],
                node["column"],
                formula,
            )
        raws = engine.evaluate_cells(
            [
                (aliases.get(n["sheet"], n["sheet"]), n["row"], n["column"])
                for n in map(self.nodes.__getitem__, chunk)
            ]
        )
        absent = {
            f"{stand_in}("
            for name, stand_in in missing.names.items()
            if stand_in and name.removeprefix("_XLFN.") in missing.called
        }
        doubtful: set[str] = set()
        for node_id, raw in zip(chunk, raws, strict=True):
            node = self.nodes[node_id]
            if (
                raw is None
                or functions[node_id] & absent
                or doubtful
                and any(d in doubtful for d in self._reads(node, members))
            ):
                doubtful.add(node_id)
                continue
            try:
                value = lazy._engine_value(raw)
            except ValueError:
                doubtful.add(node_id)
                continue
            comparison = lazy._cache_comparison(node, raw, value, epoch)["comparison"]
            if node_id in concerned and comparison != "equal":
                doubtful.add(node_id)
                continue
            kind = (
                "error"
                if lazy._excel_error_text(raw) is not None
                else "array"
                if isinstance(value, list)
                else "scalar"
            )
            self.readings[node_id] = Reading(raw, value, kind, comparison)
        return members - doubtful

    def _reads(self, node: dict[str, Any], members: set[str]) -> Iterator[str]:
        """The cells of a chunk that one of them reads, through names and ranges."""
        pending, seen = list(node["dependencies"]), set()
        while pending:
            name = pending.pop()
            if name in seen:
                continue
            seen.add(name)
            if name in members:
                yield name
                continue
            found = self.nodes.get(name, {})
            if found.get("kind") in _CALCULATED:
                continue
            pending.extend(found.get("dependencies", ()))
            if found.get("kind") == "range":
                pending.extend(
                    self.store.range_members(
                        found["sheet"], found["bounds"], kind="calculated"
                    )
                )

    def _loaded(
        self, chunk: list[str], *, known_too: bool = False
    ) -> tuple[Any, Any, dict[str, str], Any]:
        """An engine with all that some formulas read, but not the formulas.

        They often read each other. ``known_too`` gives those their results, for
        a caller that does not set their formulas: they would be blank.
        """
        engine, epoch = lazy._open_engine(self.nodes, self.context)
        members = set(chunk)
        seen = set() if known_too else set(chunk)
        known: dict[str, list[tuple[int, int, Any]]] = {}
        ranges: list[tuple[str, Bounds]] = []
        self.store.prepare_input_selection()
        pending = [d for node_id in chunk for d in self.nodes[node_id]["dependencies"]]
        while pending:
            name = pending.pop()
            if name in seen:
                continue
            seen.add(name)
            node = self.nodes.get(name)
            if node is None:
                continue
            if node["kind"] in _CALCULATED:
                self._know(known, node)
                continue
            pending.extend(node["dependencies"])
            if node["kind"] == "range":
                ranges.append((node["sheet"], tuple(node["bounds"])))
            elif node["kind"] == "input":
                self.store.select_input(name)
        aliases = lazy._add_external_sheets(engine, self.nodes, seen)
        cover = _Cover()
        # The largest first, so that those inside it have nothing left to add.
        ranges.sort(key=lambda r: -(r[1][2] - r[1][0] + 1) * (r[1][3] - r[1][1] + 1))
        for sheet, bounds in ranges:
            pieces = cover.missing(sheet, bounds)
            cover.add(sheet, bounds)
            for piece in pieces:
                self.store.select_range_inputs(sheet, piece)
                for name in self.store.range_members(sheet, piece, kind="calculated"):
                    if name not in seen:
                        seen.add(name)
                        self._know(known, self.nodes[name])
        if lazy._add_tables(engine, self.nodes, members):
            return None, epoch, aliases, None
        for sheet, cells in known.items():
            engine.set_cells(aliases.get(sheet, sheet), sorted(cells, key=_position))
        lazy._load_inputs(engine, self.store.selected_input_cells(), aliases)
        if self.kept:
            lazy._load_kept(engine, self.nodes, self.store, sorted(seen), aliases)
        return engine, epoch, aliases, lazy._MissingFunctions(engine)

    def _know(self, known: dict[str, list], node: dict[str, Any]) -> None:
        reading = self.readings.get(node["id"])
        if reading is not None and reading.raw is not None:
            raw = reading.raw
            while isinstance(raw, (list, tuple)) and raw:
                raw = raw[0]  # A cell reads the first value of an array.
            known.setdefault(node["sheet"], []).append(
                (node["row"], node["column"], raw)
            )

    # Parts of a formula -----------------------------------------------------

    def parts(
        self, formulas: dict[str, list[str]]
    ) -> Iterator[tuple[str, dict[str, Any]]]:
        """``(cell, {expression: engine value})`` for expressions of its formula.

        Each is calculated with the sources of the cell at their known values,
        at the same row and column. One without a value is left out. Stops
        when time is out, between two cells.
        """
        pending = [n for n in formulas if n in self.readings]
        for start in range(0, len(pending), 200):
            chunk = pending[start : start + 200]
            if self.out_of_time():
                return
            engine, _, aliases, missing = self._loaded(chunk, known_too=True)
            if engine is None:
                continue
            engine.add_sheet(_SCRATCH)
            for node_id in chunk:
                if self.out_of_time():
                    return
                node, values = self.nodes[node_id], {}
                for expression in formulas[node_id]:
                    found = self._part(engine, node, expression, aliases, missing)
                    if found is not None:
                        values[expression] = found[0]
                yield node_id, values

    def _part(self, engine, node, expression, aliases, missing) -> tuple[Any] | None:
        marker = f"linexcel: no value of {node['id']}"
        place = (_SCRATCH, node["row"], node["column"])
        try:
            if unbound_references(node, expression):
                return None
            formula, tokens = lazy._native_formula(
                node, self.nodes, aliases, missing, "=" + expression
            )
            if lazy._reads_visibility(tokens):
                return None
            missing.called.clear()
            # An engine that cannot take a formula keeps what the cell held.
            engine.set_value(*place, marker)
            engine.set_formula(*place, formula)
            raw = engine.evaluate_cell(*place)
            engine.set_value(*place, None)
            if raw is None or raw == marker or missing.called:
                return None
            return (lazy._engine_value(raw),)
        except (ValueError, RuntimeError, AssertionError):
            return None


_CALCULATED = frozenset({"cell", "array_result"})
#: Functions that ask more of a cell than its value: whether it holds a formula,
#: or whether its row is hidden. What is known here of a source is its value.
_LOOK_AT_CELLS = ("AGGREGATE", "ISFORMULA", "SUBTOTAL")


def _reads_clock(node: dict[str, Any]) -> bool:
    """Whether a result is another one each time. ``OFFSET``'s is not."""
    if not node.get("volatile"):
        return False
    return any(
        token.type == "FUNC"
        and token.subtype == "OPEN"
        and token.value[:-1].upper().removeprefix("_XLFN.") in lazy.VOLATILE_FUNCTIONS
        for token in formula_tokens(node["formula"])
    )


def _position(cell: tuple[int, int, Any]) -> tuple[int, int]:
    return cell[:2]


def unbound_references(
    node: dict[str, Any], expression: str | None = None
) -> list[str]:
    """The references of a formula, or of a part of it, that the index left open."""
    try:
        tokens = formula_tokens(f"={expression}" if expression else node["formula"])
        local = local_tokens(tokens)
    except Exception:
        return []
    known = node.get("reference_bindings", {}), node.get("resolvedReferences", {})
    return [
        token.value
        for token in tokens
        if token.type == "OPERAND"
        and token.subtype == "RANGE"
        and token not in local
        and not any(token.value in names for names in known)
    ]
