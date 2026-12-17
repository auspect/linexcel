"""The report of ``linexcel analyze``: one HTML file about the whole workbook.

It opens on the table of discrepancies that the reports of ``linexcel serve``
open on, then shows the lineage of every node, the sheets, and what was covered.
The file is complete and offline. All of it reads without JavaScript but the
lineage, drawn by the graph of the application (``frontend/src/report.js``).

``result.save_html()`` writes it, and ``result._repr_html_()`` shows it inside a
notebook, in an isolated ``<iframe>``.
"""

from __future__ import annotations

import base64
import hashlib
import json
import re
import shlex
from functools import lru_cache
from pathlib import Path
from typing import Any
from urllib.parse import urlencode

from openpyxl.utils.cell import get_column_letter, range_boundaries

from linexcel.discrepancies import VERDICTS
from linexcel.excel_presentation import plain_text
from linexcel.i18n import LANGUAGES, Translator
from linexcel.report_cells import Cells, book_places, book_state
from linexcel.report_prose import ai_text
from linexcel.report_table import (
    differing_cells,
    discrepancy_table,
    escape,
    image,
    not_comparable,
    verdict_pill,
    verdict_words,
)

_ASSETS = Path(__file__).parent / "assets"

#: Languages of the report. Alias of :data:`linexcel.i18n.LANGUAGES`.
SUPPORTED_LANGUAGES = LANGUAGES

#: Cells listed in the table; the lineage shows the others.
MAX_ROWS = 50
#: Merged ranges named in the line of a sheet.
MAX_MERGED = 6
KINDS = (
    "cell",
    "array_result",
    "group",
    "input",
    "name",
    "vba",
    "query",
    "misc",
    "opaque",
)


@lru_cache(maxsize=1)
def _style() -> str:
    names = ("report.css", "report-graph.css")
    return "\n".join((_ASSETS / name).read_text("utf-8") for name in names)


@lru_cache(maxsize=1)
def _script() -> tuple[str, str]:
    """The script of the lineage, and what a security policy calls it."""
    code = (_ASSETS / "report-graph.js").read_text("utf-8")
    code = code.replace("</script", "<\\/script")
    digest = base64.b64encode(hashlib.sha256(code.encode()).digest()).decode()
    return code, f"'sha256-{digest}'"


def _safe_json(value: Any) -> str:
    """JSON for a ``<script>`` element: no ``<`` can close it."""
    blob = json.dumps(value, ensure_ascii=False, default=str, separators=(",", ":"))
    return blob.replace("<", "\\u003c")


def wrap_iframe(document_html: str, height: int = 640) -> str:
    """Wrap an HTML document in an isolated iframe (for notebooks).

    The document is base64-encoded in a ``data:`` URI: no costly attribute
    escaping, and the iframe has an origin of its own, which ``allow-scripts``
    does not change.
    """
    b64 = base64.b64encode(document_html.encode("utf-8")).decode("ascii")
    return (
        f'<iframe src="data:text/html;base64,{b64}" '
        f'style="width:100%;height:{height}px;border:1px solid #dfe5e2;'
        f'border-radius:8px;background:#f3f5f4" '
        f'sandbox="allow-scripts"></iframe>'
    )


def render_html(
    graph: dict[str, Any],
    title: str = "Lineage Excel",
    full_document: bool = True,
    language: str = "en",
) -> str:
    """The report of a graph, in one of :data:`SUPPORTED_LANGUAGES`.

    ``full_document=False`` leaves out the ``<html>`` and ``<head>`` elements,
    for a page that has its own.
    """
    tr = Translator(language)
    page = _Page(graph, title, tr)
    code, digest = _script()
    data = page.data()
    # Elements from the start, inert until the script shows one: HTML that the
    # script would read as text and write as HTML could hide an injection.
    records = "".join(
        f"<template>{node.pop('record')}</template>" for node in data["nodes"]
    )
    body = (
        f"<style>{_style()}</style>{page.html()}"
        f'<div id="records" hidden>{records}</div>'
        f'<script type="application/json" id="lineage-data">'
        f"{_safe_json(data)}</script><script>{code}</script>"
    )
    if not full_document:
        return body
    # Nothing is fetched; a caller may name images by their address.
    images = "data:" if page.embedded else "data: file: https: http:"
    policy = (
        f"default-src 'none'; img-src {images}; style-src 'unsafe-inline'; "
        f"script-src {digest}"
    )
    return (
        f'<!doctype html><html lang="{language}"><head><meta charset="utf-8">'
        '<meta name="viewport" content="width=device-width,initial-scale=1">'
        f'<meta http-equiv="Content-Security-Policy" content="{policy}">'
        f"<title>{escape(title)}</title></head><body>{body}</body></html>"
    )


class _Page:
    def __init__(self, graph: dict[str, Any], title: str, tr: Translator):
        self.graph, self.title, self.tr = graph, title, tr
        self.meta: dict[str, Any] = graph.get("meta") or {}
        self.cells = Cells(graph, tr)
        self.context: dict[str, Any] = self.meta.get("workbookContext") or {}
        self.anchors = {
            sheet["name"]: f"sheet-{place}"
            for place, sheet in enumerate(self.context.get("sheets") or ())
        }
        self.shots, self.pages = self._images()
        images = [src for shown in self.shots.values() for src in shown]
        images += [src for _, src, _ in self.pages if src]
        self.embedded = all(src.startswith("data:") for src in images)
        self.rows, self.totals = self.cells.rows(MAX_ROWS)

    # Images -----------------------------------------------------------------

    def _images(self) -> tuple[dict[str, list[str]], list[tuple[str, str | None, str]]]:
        """Images by sheet; then the others as a title, an image and what a model
        read there. One without an image keeps its name: none is guessed."""
        given = self.meta.get("screenshots")
        docs: dict[str, str] = dict(self.meta.get("screenshotDocs") or {})
        shots: dict[str, list[str]] = {}
        pages: list[tuple[str, str | None, str]] = []
        if isinstance(given, dict):
            for name, images in given.items():
                if name in self.anchors:
                    shots[name] = list(images)
                    continue
                for place, src in enumerate(images, 1):
                    many = f" — {self.tr.ui('page', n=place)}" * (len(images) > 1)
                    pages.append((name + many, src, docs.get(name, "")))
                docs.pop(name, None)
        else:
            names = self.meta.get("screenshotNames") or []
            for place, src in enumerate(given or (), 1):
                name = names[place - 1] if place <= len(names) else None
                if not name and not src.startswith("data:"):
                    name = Path(src.replace("\\", "/")).stem
                said = docs.pop(name, "") if name else ""
                pages.append((self.tr.ui("page", n=place), src, said))
        pages += [(n, None, said) for n, said in docs.items() if n not in shots]
        return shots, pages

    # The page ---------------------------------------------------------------

    def html(self) -> str:
        tr = self.tr
        parts = [
            ("discrepancies", tr("Écarts", "Discrepancies"), self._table()),
            ("explorer", tr("Lignage", "Lineage"), self._explorer()),
            ("overview", tr.ui("overview"), self._overview()),
            ("sheets", tr.ui("sheets_tab"), self._sheets()),
            ("pages", tr.ui("visual"), self._gallery()),
            ("workbooks", tr.ui("external_books"), self._workbooks()),
            ("coverage", tr.ui("coverage_title"), self._coverage()),
        ]
        links = "".join(
            f'<a href="#{anchor}">{name}</a>' for anchor, name, text in parts if text
        )
        return (
            f'<main class="whole">{self._header(links)}{self._notice()}'
            + "".join(text for _, _, text in parts)
            + "</main>"
        )

    def _section(self, anchor: str, title: str, body: str) -> str:
        return (
            f'<section id="{anchor}"><h2>{title}</h2>{body}</section>' if body else ""
        )

    def _header(self, links: str) -> str:
        tr, stats = self.tr, self.meta.get("stats") or {}

        def said(key: str) -> str:
            n = stats.get(key)
            return "—" if n is None else tr.number(n)

        extra = "".join(
            f" · {tr.number(stats[key])} {name}"
            for key, name in (("vbaProcs", "VBA"), ("queries", "Power Query"))
            if stats.get(key)
        )
        figures = tr.ui(
            "stats",
            formulas="—" if self.meta.get("macroOnly") else said("totalFormulas"),
            nodes=said("totalNodes"),
            edges=said("totalEdges"),
            vba=extra,
        )
        when = str(self.meta.get("analyzedAt") or "")[:16].replace("T", " ")
        facts = [
            escape(self.meta.get("filename") or ""),
            f"{escape(when)} UTC" if when else "",
            figures,
        ]
        return (
            '<header><p class="label">Linexcel · '
            + tr("Rapport de lignage", "Lineage report")
            + f"</p><h1>{escape(self.title)}</h1><p>"
            + " · ".join(filter(None, facts))
            + f"</p><nav>{links}</nav></header>"
        )

    def _notice(self) -> str:
        """What an analysis that did not finish has to say before anything else."""
        execution = self.meta.get("execution") or {}
        status = execution.get("status", "completed")
        if status == "completed":
            return ""
        tr = self.tr
        known = {"timed_out", "memory_limit", "crashed", "cancelled"}
        other = {
            "storage_limit": tr("Limite de stockage", "Storage limit"),
            "busy": tr("Index occupé", "Index busy"),
        }
        why = other.get(status) or escape(status)
        if status in known:
            why = tr.ui(f"execution_{status}")
        out = [
            "<p><strong>"
            + tr(
                "Analyse interrompue : {why}. Les résultats sont incomplets.",
                "Analysis interrupted: {why}. Results are incomplete.",
                why=why,
            )
            + "</strong></p>"
        ]
        error = execution.get("error") or {}
        if error.get("message"):
            out.append(f'<p lang="en">{escape(error["message"])}</p>')
        if error.get("retry"):
            command = escape(shlex.join(map(str, error["retry"])))
            out.append(f"<pre>{command}</pre>")
        return f'<div class="notice" role="note">{"".join(out)}</div>'

    def _table(self) -> str:
        tr, totals = self.tr, self.totals
        if not self.cells.facts:
            return ""
        compared = totals["different"] + totals["equal"]
        title = (
            differing_cells(totals["different"], compared, tr)
            if compared
            else tr("Aucune cellule comparée", "No cell was compared")
        )
        notes = []
        if blind := sum(
            totals[c] for c in ("refused", "missing", "pending", "volatile")
        ):
            notes.append(not_comparable(blind, tr))
        left = sum(totals[c] for c in ("different", "refused", "missing"))
        if (left := left - len(self.rows)) > 0:
            notes.append(
                tr.count(
                    left,
                    "{n} cellule de plus n’est pas listée ici ; la partie Lignage la "
                    "montre.",
                    "{n} cellules de plus ne sont pas listées ici ; la partie Lignage "
                    "les montre.",
                    "{n} more cell is not listed here; Lineage shows it.",
                    "{n} more cells are not listed here; Lineage shows them.",
                )
            )
        if any(
            (self.cells.nodes[node_id].get("count") or 1) > len(facts)
            for node_id, facts in self.cells.facts.items()
        ):
            notes.append(
                tr(
                    "D’une formule copiée, cinq cellules au plus sont comparées ; "
                    "{command} les compare toutes.",
                    "Of a copied formula, five cells at most are compared; {command} "
                    "compares them all.",
                    command="<code>linexcel risks --kind stale</code>",
                )
            )
        anchors = {row["id"]: urlencode({"node": row["id"]}) for row in self.rows}
        return discrepancy_table(self.rows, 0, anchors, tr, headline=(title, notes))

    # The lineage ------------------------------------------------------------

    def _state(self, node: dict) -> str:
        return self.cells.states.get(node["id"], "")

    def _explorer(self) -> str:
        tr, nodes = self.tr, list(self.cells.nodes.values())
        if not nodes:
            said = f"<p>{tr.ui('graph_empty')}</p>"
            return self._section("explorer", tr("Lignage", "Lineage"), said)

        def options(name: str, title: str, found: list[tuple[str, str, int]]) -> str:
            choices = "".join(
                f'<option value="{escape(value)}">{text} ({tr.number(n)})</option>'
                for value, text, n in found
                if n
            )
            return (
                f'<select id="filter-{name}" aria-label="{title}">'
                f'<option value="">{title}</option>{choices}</select>'
            )

        def count(key: str, value: str) -> int:
            return sum((node.get(key) or "") == value for node in nodes)

        states = [self._state(node) for node in nodes]
        filters = (
            options(
                "sheet",
                tr.ui("all_sheets"),
                [
                    *((s, escape(s), count("sheet", s)) for s in self.cells.sheets),
                    # No sheet can be named with a colon.
                    (":none", self._no_sheet(), count("sheet", "")),
                ],
            )
            + options(
                "kind",
                tr("Tous les types", "All kinds"),
                [(k, tr.ui(f"kind_{k}"), count("kind", k)) for k in KINDS],
            )
            + options(
                "state",
                tr("Tous les verdicts", "All verdicts"),
                [(s, verdict_words(s, tr), states.count(s)) for s in VERDICTS],
            )
        )
        depths = "".join(
            f'<button type="button" data-depth="{n}">{n}</button>' for n in (1, 2, 3)
        )
        search = tr("Cellule, libellé ou formule", "Cell, label or formula")
        depth = tr("Profondeur", "Depth")
        needs = tr("Cette partie demande JavaScript.", "This part needs JavaScript.")
        hint = tr(
            "Choisissez un nœud dans la liste ou dans le graphe : sa formule, ses deux "
            "résultats, ses étapes de calcul et ses liens s’affichent ici.",
            "Choose a node in the list or in the graph: its formula, both results, its "
            "calculation steps and its links are shown here.",
        )
        body = (
            f"<noscript><p>{needs}</p></noscript>"
            # The tools.
            '<div class="tools"><input id="search" type="search" autocomplete="off" '
            f'spellcheck="false" placeholder="{search}" aria-label="{search}">{filters}'
            f'<span class="depth" role="group" aria-label="{depth}">'
            f"<span>{depth}</span>{depths}</span>"
            f'<a href="#explorer">{tr("Vue d’ensemble", "Overview")}</a>'
            '<button type="button" id="save-picture">'
            f"{tr.ui('export_view')}</button></div>"
            # The list, the graph and the record.
            '<div class="workbench"><div class="node-index">'
            '<p id="shown" role="status"></p>'
            '<button type="button" id="clear-filters" hidden></button>'
            '<ul id="node-list"></ul>'
            '<button type="button" id="more-nodes" hidden>'
            f"{tr.ui('show_more')}</button></div>"
            '<div class="stage"><div id="graph"></div>'
            '<p id="graph-notice" role="status" hidden><span></span> '
            f'<button type="button">{tr("En dessiner plus", "Draw more")}</button></p>'
            '</div><aside id="record" tabindex="-1" '
            f'aria-label="{tr.ui("details_panel")}"></aside></div>'
            f'<template id="placeholder"><h3>{tr.ui("placeholder_title")}</h3>'
            f"<p>{hint}</p></template>"
        )
        return self._section("explorer", tr("Lignage", "Lineage"), body)

    def _no_sheet(self) -> str:
        return self.tr("Hors des feuilles", "On no sheet")

    def data(self) -> dict[str, Any]:
        """What the script of the lineage reads, and the ``record`` of each node."""
        nodes = [self._node(node) for node in self.cells.nodes.values()]
        # As one reads the workbook; what is on no sheet comes last.
        ranks = {sheet: rank for rank, sheet in enumerate(self.cells.sheets)}
        nodes.sort(
            key=lambda n: (ranks.get(n["sheet"], len(ranks)), (n["box"] or [0, 0])[:2])
        )
        edges = [
            [e["source"], e["target"], e.get("kind", "dep"), bool(e.get("approx"))]
            for e in self.graph.get("edges", [])
            if e["source"] in self.cells.nodes and e["target"] in self.cells.nodes
        ]
        return {
            "language": self.tr.language,
            "nodes": nodes,
            "edges": edges,
            "words": self._words(),
        }

    def _words(self) -> dict[str, str]:
        tr = self.tr
        return {
            "nodes": tr("Nœuds : {n}", "Nodes: {n}"),
            "none": tr.ui("search_none"),
            "outside": tr(
                "{n} de plus hors des filtres : les effacer",
                "{n} more outside the filters: clear them",
            ),
            "show_more": tr.ui("show_more"),
            "sources": tr.ui("precedents"),
            "uses": tr.ui("dependents"),
            "sheet": tr.ui("sheet_scope"),
            "no_sheet": self._no_sheet(),
            "outside_cut": tr(
                "Nœuds liés, hors de cette feuille, non dessinés : {n}.",
                "Linked nodes outside this sheet not drawn: {n}.",
            ),
            "sheet_map": tr(
                "Une carte par feuille. Choisissez-en une, ou un nœud de la liste.",
                "One card for each sheet. Choose one, or a node of the list.",
            ),
            "most_linked": tr(
                "{n} nœuds dessinés sur {total} : ceux qui ont le plus de liens.",
                "{n} of {total} nodes drawn: those with the most links.",
            ),
            "cut": tr(
                "{n} nœuds dessinés, une partie des plus proches ; la fiche liste "
                "tous les liens.",
                "{n} nodes drawn, some of the nearest ones; the record lists every "
                "link.",
            ),
            "no_graph": tr(
                "Le graphe n’a pas pu être dessiné. La liste et les fiches donnent les "
                "mêmes liens.",
                "The graph could not be drawn. The list and the records give the same "
                "links.",
            ),
            "copied": tr.ui("copy_done"),
            "copy_failed": tr.ui("copy_failed"),
            "different": verdict_words("different", tr),
            "refused": verdict_words("refused", tr),
        }

    def _node(self, node: dict) -> dict[str, Any]:
        cells, name = self.cells, self.cells.name(node)
        place = node.get("bbox") or node.get("addr") or ""
        box = None
        if node.get("sheet") and re.fullmatch(r"[A-Z]+\d+(:[A-Z]+\d+)?", place):
            left, top, right, bottom = range_boundaries(place)
            box = [top, left, bottom, right]
        outside = node["kind"] == "opaque" and not node.get("valueSource")
        kind = node["kind"]
        return {
            "id": node["id"],
            "kind": kind,
            "kindLabel": self._kind_words(node, outside),
            "sheet": node.get("sheet") or "",
            "name": name,
            "label": cells.label(node),
            "formula": node.get("sourceFormula") or node.get("formula") or "",
            "value": cells.value(node),
            "state": self._state(node),
            "count": node.get("count") or 1,
            "box": box,
            "outside": outside,
            "record": self._record_head(node, name) + cells.record(node, {}),
        }

    def _kind_words(self, node: dict, outside: bool) -> str:
        if outside and node.get("externalBooks"):
            return self.tr.ui("external_unresolved")
        key = f"kind_{node['kind']}"
        return self.tr.ui(key) if node["kind"] in KINDS else str(node["kind"])

    def _record_head(self, node: dict, name: str) -> str:
        tr, label, state = self.tr, self.cells.label(node), self._state(node)
        sheet = ""
        if anchor := self.anchors.get(node.get("sheet") or ""):
            sheet = f' · <a href="#{anchor}">{tr.ui("see_sheet")}</a>'
        return (
            f'<p class="label">{self._kind_words(node, False)}{sheet}</p>'
            + '<h3 tabindex="-1">'
            + (f"{escape(label)} " if label else "")
            + f"<code>{escape(name)}</code></h3>"
            + (f"<p>{verdict_pill(state, tr)}</p>" if state else "")
        )

    # The workbook -----------------------------------------------------------

    def _overview(self) -> str:
        text = self.meta.get("workbookDoc")
        if not text:
            return ""
        note = f'<p class="muted">{self.tr.ui("ai_overview_desc")}</p>'
        body = note + ai_text(text, self.tr.ui("ai_overview"))
        return self._section("overview", self.tr.ui("overview"), body)

    def _sheets(self) -> str:
        sheets = self.context.get("sheets") or ()
        # One is opened: what a sheet holds is seen without a click.
        body = "".join(
            f'<details id="{self.anchors[sheet["name"]]}" class="sheet"'
            f"{' open' if place == 0 else ''}><summary>{escape(sheet['name'])} "
            f"{self._sheet_facts(sheet)}</summary>{self._sheet(sheet)}</details>"
            for place, sheet in enumerate(sheets)
        )
        return self._section("sheets", self.tr.ui("sheets_tab"), body)

    def _sheet_facts(self, sheet: dict) -> str:
        tr, size = self.tr, sheet.get("dimensions") or {}
        facts = [
            tr.ui(
                "sheet_dims",
                rows=size.get("rows") or "—",
                cols=size.get("columns") or "—",
            )
        ]
        state = sheet.get("visibility") or "visible"
        if state != "visible":
            words = {
                "hidden": "visibility_hidden",
                "veryHidden": "visibility_very_hidden",
            }
            said = tr.ui(words[state]) if state in words else escape(state)
            facts.append(tr.ui("visibility") + tr.ui("label_separator") + said)
        merged = sheet.get("merged_ranges") or []
        for key, value in (
            ("freeze_panes", sheet.get("freeze_panes")),
            ("hidden_columns", ", ".join(sheet.get("hidden_columns") or ())),
            (
                "merged_ranges",
                ", ".join(merged[:MAX_MERGED]) + " …" * (len(merged) > MAX_MERGED),
            ),
        ):
            if value:
                facts.append(tr.ui(key) + tr.ui("label_separator") + escape(value))
        return f"<small>{' · '.join(facts)}</small>"

    def _sheet(self, sheet: dict) -> str:
        tr, name, out = self.tr, sheet["name"], []
        others = [s["name"] for s in self.context.get("sheets") or () if s is not sheet]
        warnings = [
            said
            for said in self.context.get("warnings") or ()
            if not any(f"'{other}'" in said for other in others)
        ]
        if said := dict.fromkeys([*warnings, *(sheet.get("warnings") or ())]):
            lines = "".join(f"<p>{escape(text)}</p>" for text in said)
            out.append(f'<div class="notice" role="note">{lines}</div>')
        if comments := sheet.get("comments"):
            lines = "".join(
                f"<li><code>{escape(c['cell'])}</code> "
                f'<span class="muted">{escape(c.get("author") or "")}</span>'
                f"<br>{escape(c['text'])}</li>"
                for c in comments
            )
            title = f"{tr.ui('comments')} ({len(comments)})"
            out.append(f'<h3>{title}</h3><ul class="plain comments">{lines}</ul>')
        if shots := self.shots.get(name):
            title = tr.ui("sheet_render")
            out.append(f"<h3>{title}</h3>")
            out += [image(src, f"{title} — {name}", tr) for src in shots]
            if said := (self.meta.get("screenshotDocs") or {}).get(name):
                out.append(ai_text(said, tr.ui("ai_vision")))
        if grid := self._preview(sheet):
            reach = escape(sheet.get("preview_range") or "")
            out.append(f"<h3>{tr.ui('sheet_preview')} — {reach}</h3>{grid}")
        return "".join(out)

    def _preview(self, sheet: dict) -> str:
        """The first cells, as they sit in the sheet: no row is called a heading."""
        rows = sheet.get("preview") or ()
        width = max((len(row.get("values") or ()) for row in rows), default=0)
        if not width:
            return ""
        hidden = set(sheet.get("hidden_columns") or ())
        heads = ""
        for column in range(1, width + 1):
            letter = get_column_letter(column)
            note = f' class="is-hidden" title="{self.tr.ui("hidden_columns")}"'
            heads += f'<th scope="col"{note * (letter in hidden)}>{letter}</th>'
        lines = ""
        for row in rows:
            values = [*(row.get("values") or ())]
            values += [None] * (width - len(values))
            lines += f'<tr><th scope="row">{row["row"]}</th>' + "".join(
                f'<td{self._cell_class(v)} title="{escape(plain_text(v))}">'
                f"{escape(plain_text(v))}</td>"
                for v in values
            )
            lines += "</tr>"
        return (
            '<div class="table-scroll" tabindex="0"><table class="grid"><thead><tr>'
            f"<th></th>{heads}</tr></thead><tbody>{lines}</tbody></table></div>"
        )

    def _cell_class(self, value: Any) -> str:
        number = isinstance(value, (int, float)) and not isinstance(value, bool)
        return ' class="number-cell"' if number else ""

    def _gallery(self) -> str:
        out = []
        for title, src, said in self.pages:
            out.append(f"<h3>{escape(title)}</h3>")
            if src:
                out.append(image(src, title, self.tr))
            if said:
                out.append(ai_text(said, self.tr.ui("ai_vision")))
        return self._section("pages", self.tr.ui("visual"), "".join(out))

    def _workbooks(self) -> str:
        tr, books = self.tr, self.cells.books()
        if not books:
            return ""
        heads = (
            tr("Classeur", "Workbook"),
            tr("Lecture", "Reading"),
            tr("Chemin", "Path"),
            tr("Formules qui le lisent", "Formulas that read it"),
        )
        rows = "".join(
            f"<tr><td>{escape(book['name'])}</td><td>{book_state(book, tr)}</td><td>"
            + ("<br>".join(map(escape, book_places(book))) or "—")
            + f"</td><td>{tr.number(readers)}</td></tr>"
            for book, readers in books
        )
        body = (
            "<table><thead><tr>"
            + "".join(f'<th scope="col">{head}</th>' for head in heads)
            + f"</tr></thead><tbody>{rows}</tbody></table>"
        )
        if any(book.get("read") != "folder" for book, _ in books):
            body += f"<p>{tr.ui('external_hint')}</p>"
        return self._section("workbooks", tr.ui("external_books"), body)

    def _coverage(self) -> str:
        tr = self.tr
        stats = self.meta.get("stats") or {}
        lines = [
            (verdict_pill(code, tr), n)
            for code, n in self.totals.items()
            if n and code not in {"input", "group"}
        ]
        out = []
        if lines:
            rows = "".join(
                f"<tr><td>{words}</td><td>{tr.number(n)}</td></tr>"
                for words, n in lines
            )
            head = tr("Verdict", "Verdict"), tr("Cellules montrées", "Cells shown")
            out.append(
                '<table class="totals"><thead><tr>'
                + "".join(f'<th scope="col">{text}</th>' for text in head)
                + f"</tr></thead><tbody>{rows}</tbody></table>"
            )
        formulas = stats.get("totalFormulas")
        if formulas and not self.meta.get("macroOnly"):
            out.append(
                "<p>"
                + tr(
                    "Le classeur contient {n} formules. Les cellules copiées d’une "
                    "même formule partagent un nœud, qui en montre cinq au plus.",
                    "The workbook has {n} formulas. The copies of a formula share one "
                    "node, which shows five of them at most.",
                    n=tr.number(formulas),
                )
                + "</p>"
            )
        out.append(
            "<p>"
            + tr(
                "Un résultat de Linexcel n’est pas une certification d’Excel. "
                "Ces comptes ne disent pas que l’analyse est complète.",
                "A Linexcel result is not an Excel certification. "
                "These counts do not say that the analysis is complete.",
            )
            + "</p>"
        )
        if left := len(self.cells.unfollowed):
            out.append(
                "<p>"
                + tr(
                    "Nœuds dont les sources n’ont pas été suivies jusqu’à l’origine "
                    "d’un écart : {n}. Le rapport en suit {limit} au plus.",
                    "Nodes whose sources were not followed to where a difference "
                    "starts: {n}. The report follows {limit} at most.",
                    n=tr.number(left),
                    limit=tr.number(self.cells.follow_limit),
                )
                + "</p>"
            )
        if warnings := self.meta.get("warnings"):
            said = "".join(f"<li>{escape(text)}</li>" for text in warnings)
            out.append(
                f"<details open><summary>{tr.ui('coverage_omissions')} "
                f'({len(warnings)})</summary><ul class="plain" lang="en">{said}</ul>'
                "</details>"
            )
        if sha := self.meta.get("sourceSha256"):
            out.append(f"<p>SHA-256: <code>{escape(sha)}</code></p>")
        return self._section("coverage", tr.ui("coverage_title"), "".join(out))
