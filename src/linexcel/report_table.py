"""The table that opens the investigation report, as static HTML.

It is sorted by the style sheet alone: each row carries its rank in every order,
and the chosen radio button says which one applies. No script is needed.
"""

from __future__ import annotations

import html
import math
from collections.abc import Callable
from typing import Any

from linexcel.discrepancies import VERDICTS
from linexcel.refusals import in_french

Translate = Callable[[str, str], str]


def escape(value: Any) -> str:
    return html.escape(str(value), quote=True)


def count(number: int, one: str, many: str) -> str:
    return f"{number} {one if number == 1 else many}"


def verdict_pill(code: str, tr: Translate) -> str:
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
    return f'<span class="verdict" data-verdict="{code}">{tr(*words[code])}</span>'


def saved_text(row: dict, tr: Translate) -> str:
    if row.get("saved"):
        return escape(row["saved"])
    if row.get("unreadable"):
        return tr("Illisible", "Unreadable")
    return "—" if row["verdict"] == "group" else tr("Non enregistré", "Not saved")


def calculated_text(row: dict, tr: Translate) -> str:
    if row.get("calculated"):
        return escape(row["calculated"])
    return tr("Indisponible", "Unavailable") if row["verdict"] == "refused" else "—"


def _names(names: list[str], total: int, tr: Translate) -> str:
    text = ", ".join(escape(name) for name in names)
    if total > len(names):
        rest = total - len(names)
        text += tr(f" et {count(rest, 'autre', 'autres')}", f" and {rest} more")
    return text


def refusals(row: dict, tr: Translate) -> list[str]:
    """What stopped the calculation of a cell, in the language of the report."""
    return [
        escape(tr(in_french(note), note)) for note in row["reason"].get("refusals", [])
    ]


def reason(row: dict, tr: Translate) -> str:
    """One sentence a person can act on. It never claims which side is right."""
    why, code = row["reason"], row["verdict"]
    starts = _names(why.get("starts") or [], why.get("startTotal", 0), tr)
    if code == "different":
        if not why:
            text = tr(
                "Recalculez cette cellule pour savoir où l’écart commence.",
                "Recalculate this cell to know where the difference starts.",
            )
        elif why["startsHere"]:
            blind = why["uncompared"]
            text = (
                tr(
                    "Aucune cellule comparée qu’elle lit ne diffère, mais "
                    + count(blind, "n’a pas", "n’ont pas")
                    + " de résultat enregistré : l’écart peut en venir.",
                    "No compared cell it reads differs, but "
                    + count(blind, "has", "have")
                    + " no saved result: the difference may come from there.",
                )
                if blind
                else tr(
                    "Rien de ce qu’elle lit ne diffère : son résultat enregistré est "
                    "périmé, ou Excel calcule cette formule autrement.",
                    "Nothing it reads differs: its saved result is out of date, or "
                    "Excel calculates this formula differently.",
                )
            )
        elif starts:
            text = tr(f"L’écart commence en {starts}.", f"Starts at {starts}.")
        else:
            text = tr(
                "Elle lit une autre cellule qui diffère.",
                "It reads another cell that differs.",
            )
    elif code == "refused":
        notes = refusals(row, tr)
        text = notes[0] if notes else tr("Aucun détail.", "No detail.")
        if why["refusalTotal"] > 1:
            rest = why["refusalTotal"] - 1
            text += tr(
                f" (et {count(rest, 'autre cause', 'autres causes')})",
                f" (and {count(rest, 'more cause', 'more causes')})",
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
            f"Elle dépend de {starts}, dont le résultat enregistré diffère.",
            f"It depends on {starts}, whose saved result differs.",
        )
    if kept := row.get("linkCache"):
        books = _names(kept[:3], len(kept), tr)
        text += " " + tr(
            f"Calculée avec les valeurs qu’Excel a gardées de {books}, non fourni.",
            f"Calculated from the values Excel kept of {books}, not supplied.",
        )
    if row.get("foundIn"):
        text += " " + tr(
            f"Trouvée en calculant {escape(row['foundIn'])}.",
            f"Found while calculating {escape(row['foundIn'])}.",
        )
    return text


def _trace_line(item: dict, tr: Translate) -> str:
    value = item.get("calculated") or item.get("saved")
    parts = []
    if item.get("label"):
        parts.append(f'<span class="trace-label">{escape(item["label"])}</span>')
    parts.append(f"<code>{escape(item['name'])}</code>")
    if item.get("differs"):
        parts.append(
            f'<span class="trace-value">{escape(item.get("saved", ""))} → '
            f"{escape(value)}</span>" + verdict_pill("different", tr)
        )
    elif value:
        parts.append(f'<span class="trace-value">{escape(value)}</span>')
    return " ".join(parts)


def trace_list(item: dict, tr: Translate) -> str:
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
        rest = tr(
            f"et {count(more, 'autre cellule lue', 'autres cellules lues')}",
            f"and {count(more, 'more cell read', 'more cells read')}",
        )
        lines.append(f'<li class="muted">{rest}</li>')
    return f'<ul class="trace">{"".join(lines)}</ul>' if lines else ""


def trace_body(item: dict, tr: Translate) -> str:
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


def _headline(rows: list[dict], omitted: int, tr: Translate) -> str:
    codes = [row["verdict"] for row in rows]
    differing, total = codes.count("different"), len(rows)
    blind = sum(code in {"refused", "missing", "pending", "volatile"} for code in codes)
    plural = "" if differing == 1 else "s"
    if differing:
        title = tr(
            f"{differing} cellule{plural} sur {total} "
            f"{'diffèrent' if plural else 'diffère'} du résultat enregistré",
            f"{differing} of {total} cells {'differ' if plural else 'differs'} "
            "from the saved result",
        )
    else:
        title = tr("Aucun écart trouvé", "No discrepancy found")
    notes = []
    if omitted:
        notes.append(
            tr(
                f"Écarts connus non listés ici : au moins {omitted}.",
                f"Known discrepancies not listed here: at least {omitted}.",
            )
        )
    if blind:
        notes.append(
            tr(
                f"Sans comparaison possible : {blind}, le verdict dit pourquoi.",
                f"Not comparable: {blind}, the verdict says why.",
            )
        )
    notes.append(
        tr(
            "Seules les cellules calculées dans Linexcel sont comparées ; "
            "le reste du classeur n’a pas été contrôlé.",
            "Only the cells calculated in Linexcel are compared; "
            "the rest of the workbook was not checked.",
        )
    )
    return f'<h2 id="table-title">{title}</h2><p>{" ".join(notes)}</p>'


def discrepancy_table(
    rows: list[dict], omitted: int, anchors: dict[str, str], tr: Translate
) -> str:
    ranks = _ranks(rows)
    columns = (
        ("cell", tr("Cellule", "Cell")),
        ("label", tr("Libellé", "Label")),
        ("saved", tr("Attendu (enregistré)", "Expected (saved)")),
        ("calculated", tr("Calculé (Linexcel)", "Computed (Linexcel)")),
        ("difference", tr("Écart", "Difference")),
        ("result", tr("Verdict", "Verdict")),
    )
    out = ['<section id="discrepancies">', _headline(rows, omitted, tr)]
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
