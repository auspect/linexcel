"""The parts that both reports are made of, the table of discrepancies first.

It is sorted by the style sheet alone: each row carries its rank in every order,
and the chosen radio button says which one applies. No script is needed.
"""

from __future__ import annotations

import html
import math
from collections.abc import Callable
from typing import TYPE_CHECKING, Any

from linexcel.discrepancies import VERDICTS
from linexcel.i18n import Translator
from linexcel.refusals import in_french
from linexcel.structured_refs import formula_tokens


def escape(value: Any) -> str:
    return html.escape(str(value), quote=True)


def verdict_words(code: str, tr: Translator) -> str:
    words = {
        "different": ("Différent du cache", "Differs from the cache"),
        "refused": ("Calcul impossible", "Cannot be calculated"),
        "missing": ("Sans valeur enregistrée", "No saved value"),
        "pending": ("Non calculé", "Not calculated"),
        "volatile": (
            "Formule volatile · non comparée",
            "Volatile formula · not compared",
        ),
        "equal": ("Identique au cache", "Matches the cache"),
        "input": ("Valeur saisie", "Typed value"),
        "group": ("Plage ou nom", "Range or name"),
    }
    return tr(*words[code])


def verdict_pill(code: str, tr: Translator) -> str:
    words = verdict_words(code, tr)
    return f'<span class="verdict" data-verdict="{code}">{words}</span>'


def saved_text(row: dict, tr: Translator) -> str:
    if row.get("saved"):
        return escape(row["saved"])
    if row.get("unreadable"):
        return tr("Illisible", "Unreadable")
    return "—" if row["verdict"] == "group" else tr("Non enregistré", "Not saved")


def calculated_text(row: dict, tr: Translator) -> str:
    if row.get("calculated"):
        return escape(row["calculated"])
    return tr("Indisponible", "Unavailable") if row["verdict"] == "refused" else "—"


def formula_html(formula: str) -> str:
    """A formula with its functions, references and texts told apart."""
    try:
        tokens = formula_tokens(formula)
    except Exception:
        tokens = []
    if "=" + "".join(token.value for token in tokens) != formula:
        return escape(formula)  # Not one that the tokenizer gives back whole.
    out = ["="]
    for token in tokens:
        text = escape(token.value)
        kind = "fn" if token.type == "FUNC" and token.subtype == "OPEN" else ""
        if token.type == "OPERAND":
            kind = {"RANGE": "ref", "TEXT": "str"}.get(token.subtype, "")
        if kind == "fn":
            out.append(f'<b class="tok-fn">{text[:-1]}</b>(')
        else:
            out.append(f'<span class="tok-{kind}">{text}</span>' if kind else text)
    return "".join(out)


def formula_block(node: dict, tr: Translator) -> str:
    """The formula as the file holds it, and the canonical one when it differs."""
    source = node.get("sourceFormula")
    derived = node.get("canonicalFormula") or node.get("formula")
    out = []
    if source:
        out.append(
            f"<h3>{tr.ui('source_formula')}</h3><pre>{formula_html(source)}</pre>"
        )
    elif "sourceFormula" in node:
        out.append(f"<p>{tr.ui('source_formula_missing')}</p>")
    if derived and derived != source:
        out.append(
            f"<h3>{tr.ui('canonical_formula')}</h3><pre>{formula_html(derived)}</pre>"
        )
    return "".join(out)


def image(src: str, title: str, tr: Translator) -> str:
    """An image fitted to the page, with a box that shows it at its own size."""
    return (
        '<div class="shot"><label><input type="checkbox"> '
        + tr("Taille réelle", "Actual size")
        + f'</label><div class="frame" tabindex="0"><img loading="lazy" '
        f'alt="{escape(title)}" src="{escape(src)}"></div></div>'
    )


def value_tiles(
    saved: tuple[str, str], calculated: tuple[str, str], row: dict, tr: Translator
) -> str:
    """Both results side by side, and what separates them."""
    tiles = "".join(
        f'<div class="value"><h3>{title}</h3><div class="number">{text}</div></div>'
        for title, text in (saved, calculated)
    )
    difference = ""
    if row.get("difference"):
        share = (
            f" <small>{escape(row['relative'])}</small>" if row.get("relative") else ""
        )
        difference = (
            f'<p class="difference">{tr("Écart", "Difference")} '
            f"<strong>{escape(row['difference'])}</strong>{share}</p>"
        )
    return f'<div class="values">{tiles}</div>{difference}'


def _names(names: list[str], total: int, tr: Translator) -> str:
    text = ", ".join(escape(name) for name in names)
    if total > len(names):
        text = tr(
            "{names} et {n} de plus",
            "{names} and {n} more",
            names=text,
            n=total - len(names),
        )
    return text


def refusals(row: dict, tr: Translator) -> list[str]:
    """What stopped the calculation of a cell, in the language of the report."""
    return [refusal(note, tr) for note in row["reason"].get("refusals", [])]


def refusal(note: str, tr: Translator) -> str:
    """One remark of the evaluator. Only French translates them."""
    return escape(in_french(note) if tr.language == "fr" else note)


def reason(row: dict, tr: Translator) -> str:
    """One sentence a person can act on. It never claims which side is right."""
    why, code = row["reason"], row["verdict"]
    starts = _names(why.get("starts") or [], why.get("startTotal", 0), tr)
    if code == "different":
        if not why:
            text = tr(
                "Recalculez cette cellule pour savoir où l’écart commence.",
                "Recalculate this cell to know where the difference starts.",
            )
        elif why["startsHere"] and "limit" in why:
            text = tr(
                "Aucune cellule comparée qu’elle lit ne diffère.",
                "No compared cell it reads differs.",
            )
        elif why["startsHere"]:
            blind = why["uncompared"]
            if blind and why.get("sampled"):
                text = tr.count(
                    blind,
                    "Aucune cellule comparée qu’elle lit ne diffère, mais {n} de "
                    "ses sources n’a pas été comparée en entier : l’écart peut en "
                    "venir.",
                    "Aucune cellule comparée qu’elle lit ne diffère, mais {n} de "
                    "ses sources n’ont pas été comparées en entier : l’écart peut en "
                    "venir.",
                    "No compared cell it reads differs, but {n} of its sources was "
                    "not compared in full: the difference may come from there.",
                    "No compared cell it reads differs, but {n} of its sources were "
                    "not compared in full: the difference may come from there.",
                )
            elif blind:
                text = tr.count(
                    blind,
                    "Aucune cellule comparée qu’elle lit ne diffère, mais {n} n’a pas "
                    "de résultat enregistré : l’écart peut en venir.",
                    "Aucune cellule comparée qu’elle lit ne diffère, mais {n} n’ont "
                    "pas de résultat enregistré : l’écart peut en venir.",
                    "No compared cell it reads differs, but {n} has no saved result: "
                    "the difference may come from there.",
                    "No compared cell it reads differs, but {n} have no saved result: "
                    "the difference may come from there.",
                )
            else:
                text = tr(
                    "Rien de ce qu’elle lit ne diffère : son résultat enregistré est "
                    "périmé, ou Excel calcule cette formule autrement.",
                    "Nothing it reads differs: its saved result is out of date, or "
                    "Excel calculates this formula differently.",
                )
        elif starts:
            text = tr(
                "L’écart commence en {starts}.", "Starts at {starts}.", starts=starts
            )
        else:
            text = tr(
                "Elle lit une autre cellule qui diffère.",
                "It reads another cell that differs.",
            )
    elif code == "refused":
        notes = refusals(row, tr)
        text = notes[0] if notes else tr("Aucun détail.", "No detail.")
        if why["refusalTotal"] > 1:
            text += " " + tr.count(
                why["refusalTotal"] - 1,
                "(et {n} autre cause)",
                "(et {n} autres causes)",
                "(and {n} more cause)",
                "(and {n} more causes)",
            )
    elif code == "missing":
        text = (
            tr(
                "Son résultat enregistré est illisible dans le fichier.",
                "Its saved result cannot be read in the file.",
            )
            if row.get("unreadable")
            else tr(
                "Le fichier ne contient aucun résultat pour cette cellule.",
                "The file holds no result for this cell.",
            )
        )
    elif code == "pending":
        text = tr(
            "Aucun calcul enregistré pour cette révision.",
            "No calculation recorded for this revision.",
        )
        if why.get("sampled"):
            text = tr(
                "Elle n’a pas été calculée : sa valeur est celle du fichier.",
                "It was not calculated: its value is the one in the file.",
            )
    elif code == "volatile":
        text = tr(
            "Son résultat change avec la date ou à chaque calcul.",
            "Its result changes with the date or at each calculation.",
        )
    elif code == "equal":
        text = tr(
            "Le calcul redonne le résultat enregistré.",
            "The calculation gives the saved result again.",
        )
    elif code == "input":
        text = tr(
            "Saisie dans le classeur : rien à calculer.",
            "Typed in the workbook: nothing to calculate.",
        )
    else:
        text = tr("Aucun résultat propre.", "No result of its own.")
    if starts and code in {"equal", "missing"}:
        text += " " + tr(
            "Elle dépend de {starts}, dont le résultat enregistré diffère.",
            "It depends on {starts}, whose saved result differs.",
            starts=starts,
        )
    if code in {"different", "missing"} and "limit" in why:
        text += " " + tr(
            "Ce dont elle dépend n’a pas été suivi jusqu’au bout : le rapport ne le "
            "fait que pour {n} nœuds.",
            "What it depends on was not followed to the end: the report does so for "
            "{n} nodes only.",
            n=tr.number(why["limit"]),
        )
    if kept := row.get("linkCache"):
        text += " " + link_cache(kept, tr)
    if row.get("foundIn"):
        text += " " + tr(
            "Trouvée en calculant {cell}.",
            "Found while calculating {cell}.",
            cell=escape(row["foundIn"]),
        )
    return text


def link_cache(books: list[str], tr: Translator) -> str:
    """That a result rests on values kept of workbooks nobody supplied."""
    return tr(
        "Calculée avec les valeurs qu’Excel a gardées de {books}, non fourni.",
        "Calculated from the values Excel kept of {books}, not supplied.",
        books=_names(books[:3], len(books), tr),
    )


def _trace_line(item: dict, tr: Translator) -> str:
    value = item.get("calculated") or item.get("saved")
    parts = []
    if item.get("label"):
        parts.append(f'<span class="trace-label">{escape(item["label"])}</span>')
    parts.append(f"<code>{escape(item['name'])}</code>")
    if item.get("differs"):
        if value:  # A copied formula has no single one.
            parts.append(
                f'<span class="trace-value">{escape(item.get("saved", ""))} → '
                f"{escape(value)}</span>"
            )
        parts.append(verdict_pill("different", tr))
    elif value:
        parts.append(f'<span class="trace-value">{escape(value)}</span>')
    return " ".join(parts)


def trace_list(item: dict, tr: Translator) -> str:
    """The sources of a cell, each one opening on its own."""
    lines = []
    for child in item.get("children", ()):
        line = _trace_line(child, tr)
        if child.get("repeated"):
            again = tr("déjà détaillée plus haut", "already detailed above")
            lines.append(f'<li>{line} <span class="muted">{again}</span></li>')
        elif child.get("children") or child.get("formula") or child.get("cut"):
            lines.append(
                f"<li><details><summary>{line}</summary>"
                f"{trace_body(child, tr)}</details></li>"
            )
        else:
            lines.append(f"<li>{line}</li>")
    if more := item.get("more"):
        rest = tr.count(
            more,
            "et {n} autre cellule lue",
            "et {n} autres cellules lues",
            "and {n} more cell read",
            "and {n} more cells read",
        )
        lines.append(f'<li class="muted">{rest}</li>')
    return f'<ul class="trace">{"".join(lines)}</ul>' if lines else ""


def trace_body(item: dict, tr: Translator) -> str:
    body = f"<pre>{escape(item['formula'])}</pre>" if item.get("formula") else ""
    if item.get("cut"):
        body += (
            '<p class="muted">'
            + tr(
                "La trace s’arrête ici ; cette cellule en lit d’autres.",
                "The trace stops here; this cell reads others.",
            )
            + "</p>"
        )
    return body + trace_list(item, tr)


def _ranks(rows: list[dict]) -> dict[str, list[int]]:
    """The rank of each row in every order the reader can choose."""
    # Amounts, then dates in days, then rates in points: sizes of different units
    # do not compare. A row without a difference in numbers comes after.
    units = (None, "days", "points")

    def largest(key: str) -> Callable[[dict], tuple]:
        def order(row: dict) -> tuple:
            size = row.get("amount")
            unit = len(units) if size is None else units.index(row.get("unit"))
            if key == "share" and unit == 0:  # Any change is a great one from zero.
                size = row.get("share", math.inf)
            return (unit, -(size or 0), VERDICTS.index(row["verdict"]), row["position"])

        return order

    orders: dict[str, Callable[[dict], tuple]] = {
        "verdict": lambda row: (
            VERDICTS.index(row["verdict"]),
            not row["reason"].get("startsHere"),  # The causes, then what follows.
            largest("share")(row),
        ),
        "amount": largest("amount"),
        "share": largest("share"),
        "cell": lambda row: tuple(row["position"]),
    }
    ranks = {}
    for name, order in orders.items():
        ranked = sorted(range(len(rows)), key=lambda place: order(rows[place]))
        ranks[name] = [0] * len(rows)
        for rank, place in enumerate(ranked):
            ranks[name][place] = rank
    return ranks


def _headline(rows: list[dict], omitted: int, tr: Translator) -> tuple[str, list[str]]:
    codes = [row["verdict"] for row in rows]
    differing, total = codes.count("different"), len(rows)
    blind = sum(code in {"refused", "missing", "pending", "volatile"} for code in codes)
    notes = []
    if omitted:
        notes.append(
            tr(
                "Écarts connus non listés ici : au moins {n}.",
                "Known discrepancies not listed here: at least {n}.",
                n=omitted,
            )
        )
    if blind:
        notes.append(not_comparable(blind, tr))
    notes.append(
        tr(
            "Seules les cellules calculées dans Linexcel sont comparées ; "
            "le reste du classeur n’a pas été contrôlé.",
            "Only the cells calculated in Linexcel are compared; "
            "the rest of the workbook was not checked.",
        )
    )
    return differing_cells(differing, total, tr), notes


def differing_cells(differing: int, total: int, tr: Translator) -> str:
    if not differing:
        return tr("Aucun écart trouvé", "No discrepancy found")
    return tr.count(
        differing,
        "{n} cellule sur {total} diffère du résultat enregistré",
        "{n} cellules sur {total} diffèrent du résultat enregistré",
        "{n} of {total} cells differs from the saved result",
        "{n} of {total} cells differ from the saved result",
        total=total,
    )


def not_comparable(cells: int, tr: Translator) -> str:
    return tr(
        "Sans comparaison possible : {n}, le verdict dit pourquoi.",
        "Not comparable: {n}, the verdict says why.",
        n=cells,
    )


def discrepancy_table(
    rows: list[dict],
    omitted: int,
    anchors: dict[str, str],
    tr: Translator,
    *,
    headline: tuple[str, list[str]] | None = None,
) -> str:
    """The rows under a title and its notes: ``headline``, or what the rows say."""
    ranks = _ranks(rows)
    title, notes = headline or _headline(rows, omitted, tr)
    columns = (
        ("cell", tr("Cellule", "Cell")),
        ("label", tr("Libellé", "Label")),
        ("saved", tr("Attendu (enregistré)", "Expected (saved)")),
        ("calculated", tr("Calculé (Linexcel)", "Computed (Linexcel)")),
        ("difference", tr("Écart", "Difference")),
        ("result", tr("Verdict", "Verdict")),
    )
    out = [
        '<section id="discrepancies">',
        f'<h2 id="table-title">{title}</h2><p>{" ".join(notes)}</p>',
    ]
    if not rows:
        return "".join([*out, "</section>"])
    if len(rows) > 1:
        orders = (
            ("verdict", tr("Verdict", "Verdict")),
            ("amount", tr("Montant de l’écart", "Amount of the difference")),
            ("share", tr("Écart en %", "Difference in %")),
            ("cell", tr("Ordre du classeur", "Workbook order")),
        )
        out.append(
            f'<fieldset class="sort"><legend>{tr("Trier par", "Sort by")}</legend>'
        )
        for name, words in orders:
            checked = " checked" if name == "verdict" else ""
            out.append(
                f'<label><input type="radio" name="sort" id="sort-{name}"{checked}>'
                f"<span>{words}</span></label>"
            )
        out.append("</fieldset>")
    # The roles say what the layout of the style sheet would otherwise take away.
    out.append(
        '<table role="table" class="discrepancies" aria-labelledby="table-title">'
        '<thead role="rowgroup"><tr role="row">'
    )
    for name, words in columns:
        out.append(f'<th role="columnheader" scope="col" class="{name}">{words}</th>')
    out.append('</tr></thead><tbody role="rowgroup">')
    names = dict(columns)

    def cell(name: str, content: str) -> str:
        return (
            f'<td role="cell" class="{name}">'
            f'<span class="name">{names[name]}</span><span>{content}</span></td>'
        )

    for place in sorted(range(len(rows)), key=ranks["verdict"].__getitem__):
        row = rows[place]
        name = escape(row["trace"]["name"])
        if row["id"] in anchors:
            name = f'<a href="#{anchors[row["id"]]}">{name}</a>'
        difference = escape(row.get("difference", "—"))
        if row.get("relative"):
            difference += f' <small class="muted">{escape(row["relative"])}</small>'
        style = ";".join(f"--{key}:{ranks[key][place]}" for key in ranks)
        out.append(f'<tr role="row" style="{style}">')
        out.append(cell("cell", name))
        out.append(cell("label", escape(row["label"]) or "—"))
        out.append(cell("saved", saved_text(row, tr)))
        out.append(cell("calculated", calculated_text(row, tr)))
        out.append(cell("difference", difference))
        out.append(cell("result", verdict_pill(row["verdict"], tr)))
        out.append('<td role="cell" class="why">')
        if body := trace_body(row["trace"], tr):
            out.append(f"<details><summary>{reason(row, tr)}</summary>{body}</details>")
        else:
            out.append(f"<p>{reason(row, tr)}</p>")
        out.append("</td></tr>")
    out.append("</tbody></table></section>")
    return "".join(out)


if not TYPE_CHECKING:  # A type checker still refuses the names that are gone.

    def __getattr__(name):
        from linexcel._removed import find

        return find(__name__, name)
