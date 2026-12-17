"""Why a calculation was refused, in French.

The import and the evaluator word their remarks in English, and scripts read
them. The French report translates the ones a workbook commonly meets; any other
is quoted under a French introduction, never passed off as translated.
"""

from __future__ import annotations

import re

# What starts the remark, then its French. ``{0}`` is the rest of the remark.
_FRENCH = (
    (
        "Unresolved external reference: External workbook was not supplied: ",
        "Référence externe non résolue : le classeur {0} n’a pas été fourni.",
    ),
    ("External workbook was not supplied: ", "Le classeur {0} n’a pas été fourni."),
    ("Unresolved external reference: ", "Référence externe non résolue : {0}"),
    (
        "Unresolved external source dependency: ",
        "Dépendance externe non résolue : {0}",
    ),
    ("External source sheet", "La feuille du classeur externe n’a pas pu être lue."),
    (
        "External array result",
        "Une matrice d’un classeur externe ne se calcule pas.",
    ),
    (
        "External formula/date uses a different workbook calendar",
        "Le classeur externe utilise un autre calendrier de dates.",
    ),
    ("Unresolved dependency: ", "Dépendance non résolue : {0}"),
    (
        "Reads all between two references, one of which is computed: ",
        "Elle lit tout ce qui sépare deux références, dont une est calculée : {0}",
    ),
    ("Unresolved dynamic source reference: ", "Référence dynamique non résolue : {0}"),
    ("Dynamic/workbook-sensitive dependency: ", "Dépendance dynamique : {0}"),
    ("Dynamic references in external", "Référence dynamique dans un classeur externe."),
    (
        "Unresolved structured reference",
        "Référence structurée non résolue : aucun tableau unique ne correspond.",
    ),
    ("Formula tokenization failed", "La formule n’a pas pu être lue."),
    (
        "Formula not analyzed within the import's time budget",
        "L’import s’est arrêté avant d’analyser cette formule. Réimportez le "
        "classeur avec un budget de temps plus grand.",
    ),
    (
        "Source worksheet was not imported",
        "Elle lit une feuille que l’import n’a pas lue.",
    ),
    (
        "Source worksheet is incomplete",
        "Elle lit une feuille que l’import n’a lue qu’en partie.",
    ),
    ("Stored cell value is unreadable", "Une valeur du fichier est illisible."),
    ("Boolean cell value must be 0 or 1", "Une valeur du fichier est illisible."),
    ("Non-finite stored numeric value", "Une valeur du fichier est illisible."),
    ("Shared-string", "Un texte du fichier est illisible."),
    ("Shared formula", "La formule copiée n’a pas pu être reconstituée."),
    (
        "Cell belongs to an unsupported array/data-table",
        "Elle appartient à une matrice ou à une table de données non prise en charge.",
    ),
    (
        "Array result extent differs",
        "La matrice calculée n’a pas la taille déclarée dans le fichier.",
    ),
    ("Overlapping declared arrays", "Des matrices déclarées se chevauchent."),
    (
        "Circular dependencies require",
        "Référence circulaire, sans calcul itératif activé dans le classeur.",
    ),
    (
        "Circular external dependencies",
        "Référence circulaire entre classeurs aux réglages d’itération différents.",
    ),
    ("Cyclic declared array", "Référence circulaire dans une matrice."),
    ("Iterative calculation did not", "Le calcul itératif n’a pas convergé."),
    (
        "Exact dependency closure exceeds",
        "Elle dépend de trop de cellules pour un calcul ciblé.",
    ),
    ("Range ", "Une plage qu’elle lit contient trop de formules."),
    ("Formula exceeds the native engine's", "La formule est trop complexe."),
    (
        "Only absolute reference, scalar literal",
        "Un nom défini utilise une référence relative ou une formule non prise en "
        "charge.",
    ),
    (
        "Ordinary formula reads",
        "Elle lit une plage là où Excel n’en retient qu’une cellule "
        "(intersection implicite) ; ce calcul reste à confirmer avec Excel.",
    ),
    (
        "A dependency or aggregate reported an engine limitation",
        "Le moteur ne sait pas calculer une cellule dont elle dépend.",
    ),
    ("Engine could not calculate", "Le moteur ne sait pas calculer cette valeur."),
    ("Table metadata", "La définition d’un tableau est absente ou illisible."),
    ("Native table metadata", "Le moteur refuse la définition d’un tableau."),
)
_NOT_KEPT = re.compile(r"\. This file keeps no value of its (\w+)$")
_FUNCTION = re.compile(r"The calculation engine has no function (\S+?):")


def in_french(note: str) -> str:
    """``note`` in French, with the cell it starts with, if any."""
    if found := _FUNCTION.match(note):
        return f"Le moteur de calcul n’a pas la fonction {found[1]}."
    if found := _NOT_KEPT.search(note):
        said = in_french(note[: found.start()])
        return f"{said} Ce fichier ne garde aucune valeur de sa cellule {found[1]}."
    # A remark starts with its cell, as in ``S!A1: …``: no sheet name holds a colon.
    head, colon, rest = note.partition(": ")
    for place, text in (("", note), (f"{head} : ", rest)):
        for start, french in _FRENCH:
            if text.startswith(start) and (colon or not place):
                return place + french.format(text[len(start) :])
    return f"Calcul refusé. Détail du moteur, en anglais : « {note} »"
