"""The nodes of an analysis, as the report of ``linexcel analyze`` shows them.

``Cells`` reads the graph once, gives each formula its verdict, and writes the
rows of the table of discrepancies and the record of every node. Nothing is
calculated here: a value that the graph does not hold is said to be missing.
"""

from __future__ import annotations

import html
import json
import re
from collections import defaultdict, deque
from collections.abc import Iterator
from typing import Any

from openpyxl.utils.cell import coordinate_to_tuple

from linexcel.discrepancies import (
    MAX_STARTS,
    VERDICTS,
    compare,
    difference_origins,
    shown,
)
from linexcel.excel_presentation import plain_text
from linexcel.i18n import Translator
from linexcel.refs import quote_sheet
from linexcel.report_prose import ai_text
from linexcel.report_table import (
    calculated_text,
    escape,
    formula_block,
    reason,
    refusal,
    saved_text,
    value_tiles,
    verdict_pill,
)
from linexcel.values import _excel_error_text, serial_to_date_text

FORMULAS = ("cell", "group", "array_result")
#: Cells of one trace of the table, and how deep it goes: the record of a cell
#: gives the rest.
MAX_TRACE, MAX_TRACE_DEPTH, MAX_TRACE_CHILDREN = 12, 3, 6
MAX_CODE_CHARS = 6_000
#: Work to follow cells to where a difference starts, in nodes and links passed.
#: Each cell may take as many as the graph has; this many cells are followed all
#: the same. The records of the others say that they were not, and so does the
#: coverage.
MAX_PASSED, MIN_FOLLOWED = 5_000_000, 300
#: A date and a time to the millisecond, which no format of a workbook is.
_MOMENT = "yyyy-mm-dd hh:mm:ss.000"


class Cells:
    def __init__(self, graph: dict[str, Any], tr: Translator):
        self.tr = tr
        self.meta: dict[str, Any] = graph.get("meta") or {}
        self.nodes: dict[str, dict] = {n["id"]: n for n in graph.get("nodes", [])}
        self.sources: dict[str, list[str]] = defaultdict(list)
        for edge in graph.get("edges", []):
            if edge["source"] in self.nodes and edge["target"] in self.nodes:
                self.sources[edge["target"]].append(edge["source"])
        sheets = [
            *graph.get("sheets", []),
            *(n.get("sheet") for n in self.nodes.values()),
        ]
        self.sheets = list(dict.fromkeys(filter(None, sheets)))
        #: What each formula shows, by node: one fact for each of its cells.
        self.facts = {
            node_id: [self._fact(node, cell) for cell in node.get("samples") or [node]]
            for node_id, node in self.nodes.items()
            if node["kind"] in FORMULAS
            # Several results of an array have no one value: they are listed.
            and not (node["kind"] == "array_result" and (node.get("count") or 1) > 1)
        }
        self.states = {
            node_id: min((f["verdict"] for f in facts), key=VERDICTS.index)
            for node_id, facts in self.facts.items()
        }
        self.follow_limit = max(
            MIN_FOLLOWED,
            MAX_PASSED // (len(self.nodes) + len(graph.get("edges", [])) + 1),
        )
        #: Nodes past that limit.
        self.unfollowed: set[str] = set()
        self._reasons = self._follow()

    # One cell ---------------------------------------------------------------

    def _fact(self, node: dict, cell: dict) -> dict[str, Any]:
        """Both results of a cell as text, what separates them, and a verdict."""
        # A sample of a range says source and date; a node says the long names.
        source = cell.get("valueSource") or cell.get("source")
        date = cell.get("valueDate") or cell.get("date")
        value, saved = cell.get("value"), cell.get("cachedValue")
        code = _verdict(cell, source, value, saved, date)
        if saved is None and source in {"file", "volatile"}:
            saved = value  # The value shown is the one of the file.
        result = {
            "value": value,
            "comparison": "different" if code == "different" else "equal",
        }
        written = cell.get("numberFormat")
        kept = {
            "value": saved,
            "cached_value": cell.get("cachedSerial", saved),
            "numberFormat": written or (_MOMENT if date else None),
        }
        fact = {
            "verdict": code,
            "addr": cell.get("addr") or node.get("addr") or "",
            "trace": {},
            "reason": {"refusals": [cell["notCalculated"]], "refusalTotal": 1}
            if code == "refused"
            else {"sampled": True},
            **compare(kept, result, self._epoch1904(value, date), self.tr.language),
        }
        if date and not written and not re.match(r"\d{4}-", date):
            fact["calculated"] = date  # A time, which no day goes with.
        if code not in {"different", "equal", "missing"}:
            del fact["calculated"]
        if cell.get("cachedAgreement") == "format":
            fact["separators"] = True
        if cell.get("linkCache"):
            fact["linkCache"] = cell["linkCache"]
        if cell is not node and cell.get("label"):
            fact["label"] = cell["label"]
        return fact

    def _epoch1904(self, value: Any, date: str | None) -> bool:
        if "dateSystem" in self.meta:
            return self.meta["dateSystem"] == "1904"
        # A graph of an older version: its dates tell the calendar.
        return bool(date) and serial_to_date_text(value, True) == date

    def _compared(self, node_id: str) -> str:
        """``unknown`` unless every cell that a node stands for was compared."""
        state = self.states[node_id]
        if state == "different":
            return state
        whole = self.nodes[node_id].get("count", 1) <= len(self.facts[node_id])
        return "equal" if state == "equal" and whole else "unknown"

    def name(self, node: dict) -> str:
        """How Excel spells the place of a node, or what it is called."""
        place = node.get("bbox") or node.get("addr")
        if node["kind"] in FORMULAS and node.get("sheet") and place:
            return f"{quote_sheet(node['sheet'])}!{place}"
        return str(node.get("label") or node["id"])

    def label(self, node: dict) -> str:
        """The text a person reads beside a cell: its row, else its column."""
        labels = node.get("cellLabels") or ()
        for role in ("row", "column"):
            for found in labels:
                if found["role"] == role:
                    return found["text"].strip()
        return ""

    def value(self, node: dict) -> str:
        """The value that a card of the graph shows: the first one of several."""
        if node["id"] in self.facts:
            fact = self.facts[node["id"]][0]
            text = fact.get("calculated") or fact.get("saved") or ""
        else:
            cell = node["values"][0] if node.get("values") else node
            text = "" if cell.get("value") is None else self._plain(cell)
        return f"{text} …" if text and (node.get("count") or 1) > 1 else text

    def _plain(self, cell: dict) -> str:
        """The value of a cell that nothing calculates."""
        value, date = cell["value"], cell.get("valueDate") or cell.get("date")
        written = cell.get("numberFormat")
        if date and not written and not re.match(r"\d{4}-", date):
            return date
        serial = cell.get("cachedSerial", value)
        number_format = written or (_MOMENT if date else None)
        text = shown(value, serial, number_format, self._epoch1904(serial, date))
        return _excel_error_text(value) or text

    # The table --------------------------------------------------------------

    def rows(self, limit: int) -> tuple[list[dict], dict[str, int]]:
        """The cells to look at, worst first, and how many have each verdict."""
        listed, totals = [], dict.fromkeys(VERDICTS, 0)
        for node_id, facts in self.facts.items():
            for place, fact in enumerate(facts):
                totals[fact["verdict"]] += 1
                if fact["verdict"] in {"different", "refused", "missing"}:
                    listed.append((VERDICTS.index(fact["verdict"]), node_id, place))
        listed.sort(key=lambda found: found[0])
        return [self._row(n, p) for _, n, p in listed[:limit]], totals

    def _row(self, node_id: str, place: int) -> dict[str, Any]:
        node, fact = self.nodes[node_id], self.facts[node_id][place]
        sheet, address = node.get("sheet") or "", fact["addr"]
        try:
            position = coordinate_to_tuple(address)
        except ValueError:
            position = (0, 0)
        tree = self._trace(node_id)
        tree["name"] = f"{quote_sheet(sheet)}!{address}" if address else tree["name"]
        rank = self.sheets.index(sheet) if sheet in self.sheets else len(self.sheets)
        return {
            **fact,
            "id": node_id,
            "label": fact.get("label") or self.label(node),
            "position": [rank, *position],
            "trace": tree,
            "reason": self._why(node_id, fact),
        }

    def _follow(self) -> dict[str, dict[str, Any]]:
        """Where the difference of each node starts, or the one it depends on.

        Those that differ come first, in the order of the table, then those that
        have nothing to be compared with.
        """
        compared = {node_id: self._compared(node_id) for node_id in self.states}
        starts, origin = difference_origins(compared, self.sources, list(self.nodes))
        differing = [n for n, state in compared.items() if state == "different"]
        unsaved = [
            node_id
            for node_id, facts in self.facts.items()
            if compared[node_id] != "different"
            and any(fact["verdict"] == "missing" for fact in facts)
        ]

        def ends_here(node_id: str) -> bool:
            """Whether nothing stands behind what a node reads."""
            return all(
                compared.get(source) == "equal"
                or (
                    compared.get(source) != "different" and not self.sources.get(source)
                )
                for source in self.sources.get(node_id, ())
            )

        reasons, followed = {}, 0
        for node_id in [*differing, *(unsaved if starts else ())]:
            why: dict[str, Any] = {
                "startsHere": node_id in starts,
                "starts": [],
                "startTotal": 0,
            }
            far = not ends_here(node_id)
            if far and followed >= self.follow_limit:
                self.unfollowed.add(node_id)
                why["limit"] = self.follow_limit
            else:
                followed += far
                why = origin(node_id)
                why["starts"] = [
                    self.name(self.nodes[found]) for found in why["starts"][:MAX_STARTS]
                ]
            reasons[node_id] = why | {"sampled": True}
        return reasons

    def _why(self, node_id: str, fact: dict) -> dict[str, Any]:
        """Where the difference of a cell starts, for ``report_table.reason``."""
        if fact["verdict"] not in {"different", "missing"}:
            return fact["reason"]
        return self._reasons.get(node_id, fact["reason"])

    def _trace(self, node_id: str) -> dict[str, Any]:
        """What a cell reads, nearest first, for ``report_table.trace_list``."""

        def entry(nid: str) -> dict[str, Any]:
            node, facts = self.nodes[nid], self.facts.get(nid, [])
            item = {"id": nid, "name": self.name(node), "label": self.label(node)}
            if formula := _source_formula(node):
                item["formula"] = formula
            if len(facts) == 1:
                item |= {
                    k: facts[0][k] for k in ("saved", "calculated") if k in facts[0]
                }
            elif not facts and node["kind"] != "group" and not node.get("values"):
                item["saved"] = self.value(node)
            item["differs"] = self.states.get(nid) == "different"
            return item

        root = entry(node_id)
        seen = {node_id}
        queue = deque([(root, 1)])
        while queue:
            item, depth = queue.popleft()
            sources = list(dict.fromkeys(self.sources.get(item["id"], ())))
            if not sources:
                continue
            if depth > MAX_TRACE_DEPTH or len(seen) >= MAX_TRACE:
                item["cut"] = True
                continue
            item["children"], more = [], max(0, len(sources) - MAX_TRACE_CHILDREN)
            for nid in sources[:MAX_TRACE_CHILDREN]:
                if nid in seen:
                    name = self.name(self.nodes[nid])
                    item["children"].append({"id": nid, "name": name, "repeated": True})
                elif len(seen) < MAX_TRACE:
                    seen.add(nid)
                    child = entry(nid)
                    item["children"].append(child)
                    queue.append((child, depth + 1))
                else:
                    more += 1
            if more:
                item["more"] = more
        return root

    # The record of a node ---------------------------------------------------

    def record(self, node: dict, docs: dict[str, str]) -> str:
        """Everything the analysis knows of a node, but the nodes it is linked to."""
        return "".join(
            (
                self._semantics(node),
                self._formula(node),
                self._results(node),
                self._input(node),
                self._targets(node),
                self._steps(node),
                self._books(node),
                self._code(node),
                '<div class="relations"></div>',
                self._documentation(docs.get(node["id"]) or node.get("doc")),
                self._copies(node),
            )
        )

    def _semantics(self, node: dict) -> str:
        if node.get("verification") != "unverified_engine_semantics":
            return ""
        risks = "".join(
            f"<li>{escape(risk.get('feature', ''))} · "
            + self.tr.ui(
                "semantic_dependency"
                if risk.get("origin") == "dependency"
                else "formula"
            )
            + "</li>"
            for risk in node.get("semanticRisks") or ()
        )
        said = self.tr.ui("semantic_unverified")
        return f'<div class="notice" role="note"><p>{said}</p><ul>{risks}</ul></div>'

    def _formula(self, node: dict) -> str:
        if not node.get("formula"):
            return ""
        out = [formula_block(node, self.tr)]
        if node["kind"] == "group":
            said = self.tr.ui(
                "stretched_pattern",
                count=self.tr.number(node.get("count") or 0),
                bbox=escape(node.get("bbox") or ""),
            )
            out.append(f'<p class="muted">{said}</p>')
            if node.get("r1c1"):
                out.append(f"<pre>{escape(node['r1c1'])}</pre>")
        if node.get("formulaProvenance"):
            out.append(
                _evidence(
                    self.tr.ui("formula_provenance"),
                    {
                        "formula": node["formulaProvenance"],
                        "savedValue": node.get("sourceValueProvenance"),
                    },
                )
            )
        return "".join(out)

    def _results(self, node: dict) -> str:
        """Both results side by side; one line for each cell shown of a group."""
        tr = self.tr
        facts = self.facts.get(node["id"])
        if not facts:
            return ""
        out = []
        if node.get("samples"):
            compared = sum(f["verdict"] in {"different", "equal"} for f in facts)
            scope = tr.ui("value_sample_scope", compared=compared, shown=len(facts))
            out.append(f"<h3>{tr.ui('value_heading')}</h3><p>{scope}</p>")
            heads = (tr.ui("value_col_cell"), *_column_names(tr))
            out.append(
                '<table class="samples"><thead><tr>'
                + "".join(f'<th scope="col">{head}</th>' for head in heads)
                + "</tr></thead><tbody>"
            )
            for fact in facts:
                calculated = (
                    verdict_pill(fact["verdict"], tr)
                    if fact["verdict"] not in {"different", "equal", "missing"}
                    else calculated_text(fact, tr)
                )
                if fact["verdict"] == "different":
                    calculated += " " + verdict_pill("different", tr)
                out.append(
                    f'<tr data-verdict="{fact["verdict"]}">'
                    f'<th scope="row">{escape(fact["addr"])}</th>'
                    f"<td>{saved_text(fact, tr)}</td><td>{calculated}</td></tr>"
                )
            out.append("</tbody></table>")
            count = tr.number(node.get("count") or len(facts))
            said = tr.ui("sampled_cells", shown=len(facts), count=count)
            out.append(f'<p class="muted">{said}</p>')
            notes = [
                f for f in facts if f["verdict"] == "refused" or f.get("linkCache")
            ]
            said = (
                refusal(f["reason"]["refusals"][0], tr)
                if f["verdict"] == "refused"
                else reason({**f, "reason": {}}, tr)
                for f in notes
            )
            out += [f"<p>{text}</p>" for text in dict.fromkeys(said)]
        else:
            fact = facts[0] | {"reason": self._why(node["id"], facts[0])}
            names = _column_names(tr)
            out.append(
                value_tiles(
                    (names[0], saved_text(fact, tr)),
                    (names[1], calculated_text(fact, tr)),
                    fact,
                    tr,
                )
            )
            out.append(f"<p>{reason(fact, tr)}</p>")
        if any(f.get("separators") for f in facts):
            out.append(f"<p>{tr.ui('value_match_format')}</p>")
        if node.get("valueSource") == "external":
            out.append(f'<p class="muted">{tr.ui("value_external_desc")}</p>')
        return "".join(out)

    def _input(self, node: dict) -> str:
        """What the file holds in cells that nothing calculates, or a name's value."""
        tr = self.tr
        if node["id"] in self.facts:
            return ""
        single = node["kind"] in {"input", "name", "opaque"} and not (
            node.get("values") and (node.get("count") or 1) > 1
        )
        if single:
            if (
                node.get("value") is None
                or node.get("formula")
                and node["kind"] != "name"
            ):
                return ""
            # The engine reads a place or a name: no formula was calculated here.
            read = node.get("valueSource") == "engine"
            title = tr.ui("value_col_read") if read else tr.ui("value_col_file")
            text = escape(self._plain(node))
            note = ""
            if read:
                note = f'<p class="muted">{tr.ui("value_engine_read_desc")}</p>'
            elif node["kind"] == "opaque":
                title = tr.ui("value_heading")
            out = f'<h3>{title}</h3><div class="number">{text}</div>{note}'
            saved = node.get("cachedValue")
            if read and saved is not None and node.get("cachedAgreement") == "differ":
                out += (
                    f"<p>{tr.ui('value_col_file')}{tr.ui('label_separator')}"
                    f"<code>{escape(plain_text(saved))}</code> "
                    + verdict_pill("different", tr)
                    + "</p>"
                )
            return out
        if not node.get("values"):
            return ""
        lines = "".join(
            f"<li><code>{escape(cell['addr'])}</code> = "
            + (escape(self._plain(cell)) if cell.get("value") is not None else "—")
            + "</li>"
            for cell in node["values"]
        )
        left = (node.get("count") or 0) - len(node["values"])
        if left > 0:
            more = tr.count(
                left,
                "et {n} autre cellule",
                "et {n} autres cellules",
                "and {n} more cell",
                "and {n} more cells",
            )
            lines += f'<li class="muted">{more}</li>'
        return f'<h3>{tr.ui("value_samples")}</h3><ul class="plain">{lines}</ul>'

    def _targets(self, node: dict) -> str:
        if node["kind"] != "name":
            return ""
        places = node.get("targets") or [node.get("expression") or ""]
        said = escape(" ; ".join(filter(None, places)))
        return f"<h3>{self.tr.ui('target')}</h3><pre>{said}</pre>" if said else ""

    def _steps(self, node: dict) -> str:
        steps = node.get("steps")
        if not steps or not (steps.get("children") or steps.get("inputs")):
            return ""
        tr = self.tr

        def step(part: dict, root: bool = False) -> str:
            if not part.get("evaluated"):
                value = f'<span class="muted">{tr.ui("not_evaluated")}</span>'
            else:
                text = escape(self._read(part.get("value")))
                value = f'<span class="trace-value">{text}</span>'
                if text.startswith("#"):
                    value = f'<span class="is-error">{value}</span>'
            title = f"<strong>{tr.ui('final_result')}</strong> " if root else ""
            inputs = "".join(
                "<li><code>"
                + (
                    f"{escape(found['ref'])}</code> = "
                    + escape(found.get("date") or self._read(found.get("value")))
                    if "ref" in found
                    else f"{escape(self._literal(found.get('literal')))}</code>"
                )
                + "</li>"
                for found in part.get("inputs") or ()
            )
            children = "".join(step(child) for child in part.get("children") or ())
            below = f'<ul class="trace">{inputs}{children}</ul>' * bool(
                inputs + children
            )
            code = f"<code>{escape(part.get('expr', ''))}</code>"
            return f"<li>{title}{code} {value}{below}</li>"

        hint = tr.ui("step_hint")
        if node.get("canonicalFormula") not in {None, _source_formula(node)}:
            hint += " " + tr.ui("decomposition_basis")
        return (
            f"<h3>{tr.ui('step_decomp')}</h3>"
            f'<p class="muted">{hint}</p>'
            f'<ul class="trace steps">{step(steps, True)}</ul>'
        )

    def _literal(self, value: Any) -> str:
        return (
            json.dumps(value, ensure_ascii=False)
            if isinstance(value, str)
            else (self._read(value))
        )

    def _read(self, value: Any) -> str:
        """A value read by a part of a formula."""
        if value is None:
            return "—"
        if isinstance(value, dict) and value.get("range"):
            cells = self.tr.number(value.get("n") or 0)
            return f"{value['range']} ({cells} {self.tr.ui('cells')})"
        if isinstance(value, (dict, list)):
            return _excel_error_text(value) or json.dumps(value, ensure_ascii=False)
        return _excel_error_text(value) or plain_text(value)

    def _books(self, node: dict) -> str:
        books = node.get("externalBooks")
        if not books:
            return ""
        said = "".join(
            f"<li><strong>{escape(book['name'])}</strong> · {book_state(book, self.tr)}"
            + "".join(f"<br><code>{escape(p)}</code>" for p in book_places(book))
            + "</li>"
            for book in books
        )
        out = f'<h3>{self.tr.ui("external_books")}</h3><ul class="plain">{said}</ul>'
        if any(book.get("read") != "folder" for book in books):
            out += f'<p class="muted">{self.tr.ui("external_hint")}</p>'
        return out

    def _code(self, node: dict) -> str:
        tr = self.tr
        if node["kind"] == "vba":
            code = str(node.get("code") or "")
            made = node.get("vbaProvenance") or {}
            out = [
                f"<h3>{escape(node.get('procKind') or '')} · "
                f"{escape(node.get('module') or '')}</h3>"
                f'<p class="muted">{tr.ui("vba_static_source")}</p>'
                f"<pre>{escape(code[:MAX_CODE_CHARS])}</pre>"
            ]
            if made.get("codeTruncated") or len(code) > MAX_CODE_CHARS:
                out.append(f"<p>{tr.ui('vba_source_truncated')}</p>")
            if made:
                out.append(_evidence(tr.ui("vba_source_provenance"), made))
            return "".join(out)
        if node["kind"] != "query":
            return ""
        places = " ; ".join(
            (f"{quote_sheet(place['sheet'])}!" if place.get("sheet") else "")
            + (place.get("ref") or "")
            for place in node.get("loadedTo") or ()
        )
        loaded = (
            f"{tr.ui('query_loaded')} <code>{escape(places)}</code>"
            if places
            else tr.ui("query_not_loaded")
        )
        out = (
            f"<h3>{tr.ui('query_source')}</h3><p>{loaded}</p>"
            f"<pre>{escape(node.get('code') or '')}</pre>"
        )
        sources = node.get("sources") or ()
        if sources:
            said = "".join(
                f"<li><strong>{escape(source['target'])}</strong> · "
                f"<code>{escape(source['function'])}</code></li>"
                for source in sources
            )
            out += f'<h3>{tr.ui("query_reads")}</h3><ul class="plain">{said}</ul>'
            if any(source["kind"] not in {"table", "query"} for source in sources):
                out += f'<p class="muted">{tr.ui("query_reads_hint")}</p>'
        return out

    def _documentation(self, markdown: str | None) -> str:
        return ai_text(markdown, self.tr.ui("ai_doc")) if markdown else ""

    def _copies(self, node: dict) -> str:
        """What can be taken elsewhere, as it is written and not as it is shown."""
        found = [("copy_reference", self.name(node))]
        if formula := _source_formula(node):
            found.append(("copy_formula", formula))
        if node.get("value") is not None:
            value = node["value"]
            text = json.dumps(value) if isinstance(value, (dict, list)) else str(value)
            found.append(("copy_value", text))
        buttons = "".join(
            f'<button type="button" data-copy="{_exact(text)}">'
            f"{self.tr.ui(key)}</button>"
            for key, text in found
        )
        link = (
            f'<button type="button" data-copy-link>{self.tr.ui("copy_link")}</button>'
        )
        return (
            f"<details><summary>{self.tr.ui('copy_share')}</summary>"
            f'<div class="copies">{buttons}{link}</div></details>'
        )

    # The workbooks ----------------------------------------------------------

    def books(self) -> list[tuple[dict, int]]:
        """Each other workbook, and how many nodes read it."""
        found: dict[str, dict] = {}
        readers: dict[str, int] = defaultdict(int)
        for node in self.nodes.values():
            for book in node.get("externalBooks") or ():
                found.setdefault(book["name"], book)
                readers[book["name"]] += node["kind"] in FORMULAS
        return [(book, readers[name]) for name, book in found.items()]


def _verdict(cell: dict, source: Any, value: Any, saved: Any, date: Any) -> str:
    if cell.get("notCalculated"):
        return "refused"
    if source == "volatile":
        return "volatile"
    if source in {None, "file"} or value is None:
        return "pending"
    if saved is None:
        return "missing"
    agreement = cell.get("cachedAgreement")
    if agreement is None:  # A graph of an older version, without its verdict.
        agreement = "same" if _same(value, saved, date) else "differ"
    return "different" if agreement == "differ" else "equal"


def _same(value: Any, saved: Any, date: str | None) -> bool:
    if value == saved:
        return True
    if not date or not isinstance(saved, str):
        return False
    written = re.sub(r"(\.\d*?)0+$", r"\1", saved.replace("T", " ")).rstrip(".")
    epoch1904 = serial_to_date_text(value, True) == date
    return written.removesuffix(" 00:00:00") == shown(value, value, _MOMENT, epoch1904)


def _exact(text: str) -> str:
    """Escaped for an attribute that gives it back character for character."""
    # A carriage return is read in a page as a line feed, unless it is spelt.
    return escape(text).replace("\r", "&#13;")


def _source_formula(node: dict) -> str | None:
    return node.get("sourceFormula") or node.get("formula")


def _column_names(tr: Translator) -> tuple[str, str]:
    return tr.ui("value_col_file"), tr.ui("value_col_calc")


def _evidence(title: str, facts: dict) -> str:
    # Quotes are kept: spelt as entities, they would double this text.
    written = json.dumps(facts, ensure_ascii=False, indent=1)
    text = html.escape(written, quote=False)
    return f"<details><summary>{title}</summary><pre>{text}</pre></details>"


def book_state(book: dict, tr: Translator) -> str:
    read = book.get("read")
    known = read if read in {"folder", "cache"} else "none"
    return tr.ui(f"external_read_{known}")


def book_places(book: dict) -> Iterator[str]:
    """The path written in the workbook, and the file that was read."""
    yield from dict.fromkeys(filter(None, (book.get("path"), book.get("file"))))
