"""Supported languages for the report of ``analyze`` and the AI documentation.

The set is deliberately **closed**. ``language`` selects a stored system prompt
and is written into the generated report, so it is validated against this
allowlist rather than escaped or passed through: an arbitrary string would let a
caller steer the model's instructions or reach the markup.

Adding a language means adding an entry here *and* in :mod:`linexcel.aidoc`'s
three prompt registries (node, workbook, screenshot) and in
:mod:`linexcel.report_strings`. ``tests/test_lineage.py`` and
``tests/test_report_languages.py`` assert they all stay in sync, so a partial
addition fails the suite instead of
surfacing as raw keys in the report or a ``KeyError`` at generation time.

Provenance: ``en`` and ``fr`` were written by hand. The other seven languages,
here and in the prompt registries, were produced with AI assistance and have not
been reviewed by native speakers. Corrections are welcome.
"""

from __future__ import annotations

from typing import Any

from linexcel.report_strings import REPORT_LANGUAGES, REPORT_STRINGS

#: Languages accepted by ``language=`` across the public API.
LANGUAGES = ("en", "fr", "es", "de", "it", "pt", "nl", "ja", "zh")

DEFAULT_LANGUAGE = "en"

# Server-rendered notices for the bounded documentation quotation check.
AI_VALIDATION_OMITTED = {
    "en": "Quotation {number}: excerpt omitted (Markdown delimiters).",
    "fr": "Citation {number} : extrait omis (délimiteurs Markdown).",
    "es": "Cita {number}: extracto omitido (delimitadores Markdown).",
    "de": "Zitat {number}: Auszug ausgelassen (Markdown-Begrenzer).",
    "it": "Citazione {number}: estratto omesso (delimitatori Markdown).",
    "pt": "Citação {number}: trecho omitido (delimitadores Markdown).",
    "nl": "Citaat {number}: fragment weggelaten (Markdown-scheidingstekens).",
    "ja": "引用 {number}：抜粋を省略（Markdown区切り文字）。",
    "zh": "引用 {number}：摘录已省略（Markdown 分隔符）。",
}

AI_VALIDATION_NOTICES = {
    "en": (
        "AI formula quotations need review: some are not supported by the "
        "supplied source formulas or cannot be checked completely. "
        "Examples using cell references may also trigger this "
        "notice. The generated text below is retained; general prose has "
        "not been fact-checked."
    ),
    "fr": (
        "Citations de formules IA à vérifier : certaines ne sont pas "
        "étayées par les formules source fournies ou ne peuvent pas être "
        "vérifiées intégralement. Les exemples avec références de cellules "
        "peuvent aussi déclencher cet avis. Le texte généré ci-dessous "
        "est conservé ; la prose générale n'a pas été vérifiée "
        "factuellement."
    ),
    "es": (
        "Revise las fórmulas citadas por la IA: algunas no están "
        "respaldadas por las fórmulas fuente proporcionadas o no pueden "
        "comprobarse por completo. Los ejemplos con referencias de celdas "
        "también pueden activar este aviso. El texto generado "
        "se conserva; no se ha verificado la prosa general."
    ),
    "de": (
        "KI-Formelzitate prüfen: Einige sind nicht durch die "
        "bereitgestellten Quellformeln belegt oder nicht vollständig "
        "prüfbar. Auch Beispiele mit Zellbezügen können diesen "
        "Hinweis auslösen. Der generierte Text bleibt erhalten; "
        "allgemeine Aussagen wurden nicht auf Fakten geprüft."
    ),
    "it": (
        "Verificare le formule citate dall'IA: alcune non sono supportate "
        "dalle formule sorgente fornite o non sono verificabili "
        "integralmente. Anche esempi con riferimenti a celle possono "
        "attivare questo avviso. Il testo generato è conservato; la prosa "
        "generale non è stata verificata."
    ),
    "pt": (
        "Reveja as fórmulas citadas pela IA: algumas não são sustentadas "
        "pelas fórmulas de origem fornecidas ou não podem ser verificadas "
        "integralmente. Exemplos com referências a células também podem "
        "gerar este aviso. O texto gerado foi preservado; o texto geral "
        "não foi verificado factualmente."
    ),
    "nl": (
        "Controleer de formulecitaten van de AI: sommige worden niet "
        "ondersteund door de aangeleverde bronformules of zijn niet "
        "volledig te controleren. Ook voorbeelden met celverwijzingen "
        "kunnen deze melding veroorzaken. De gegenereerde "
        "tekst blijft behouden; algemene beweringen zijn niet op feiten "
        "gecontroleerd."
    ),
    "ja": (
        "AIが引用した数式を確認してください。一部は提供された元の数式で裏付けられないか、完全には確認できません。"
        "セル参照を含む例でもこの注意が表示されます。生成された本文は保持されています。一般的な文章の事実確認は行っていません。"
    ),
    "zh": (
        "请核查 AI "
        "引用的公式：部分引用未获所提供源公式的支持，或无法完整核查。含单元格引用的示例也可能触发此提示。下方生成文本已保留；一般性"
        "文字尚未进行事实核查。"
    ),
}

#: Strings of the report of ``analyze``. Every language carries the same key set;
#: ``{name}`` placeholders must be preserved verbatim.
UI_STRINGS: dict[str, dict[str, str]] = {
    "en": {
        "execution_timed_out": "Time limit",
        "execution_memory_limit": "Memory limit",
        "execution_crashed": "Worker stopped",
        "execution_cancelled": "Cancelled",
        "semantic_unverified": (
            "Potentially affected by known engine limitations. "
            "These values are not independently verified."
        ),
        "semantic_dependency": "Dependency",
        "show_more": "Show more",
        "export_view": "Export visible view (PNG)",
        "copy_done": "Copied",
        "copy_failed": "Copy failed",
        "see_sheet": "See sheet",
        "copy_share": "Copy and share",
        "copy_reference": "Copy reference",
        "copy_formula": "Copy formula",
        "copy_value": "Copy value",
        "copy_link": "Copy selection link",
        "coverage_title": "Analysis coverage",
        "coverage_omissions": "Reported limitations",
        "sheet_scope": "Sheet",
        "overview": "Workbook overview",
        "visual": "Visual preview",
        "search_none": "No matches",
        "formula": "Formula",
        "stretched_pattern": "Stretched pattern over {count} cells ({bbox}).",
        "value_heading": "Value",
        "value_samples": "Value samples",
        "value_engine_read_desc": (
            "linexcel read or resolved this value through the engine; no "
            "formula recalculation is recorded for this node."
        ),
        "value_col_read": "linexcel engine reading",
        "external_books": "External workbooks",
        "external_read_folder": "read from the folder provided",
        "external_read_cache": "not read — value cached in this file",
        "external_read_none": "not read",
        "value_external_desc": (
            "This value comes from a workbook linexcel was pointed at, not from "
            "the analyzed file: the reference was replaced by the value before "
            "the formula was evaluated."
        ),
        "external_hint": (
            "Pass the folder holding these files (--refs-dir) so linexcel can "
            "read them."
        ),
        "query_source": "M source",
        "query_loaded": "Loaded into",
        "query_not_loaded": "Not loaded onto a sheet (connection only)",
        "query_reads": "Reads",
        "query_reads_hint": (
            "A source outside this workbook is named by the query, not read by "
            "linexcel: what it holds is not in the file."
        ),
        "value_col_file": "Excel file",
        "value_col_calc": "linexcel recalc",
        "value_col_cell": "Cell",
        "sampled_cells": "{shown} cells sampled out of {count}.",
        "value_match_format": "Different strings; possible number separator difference",
        "value_sample_scope": "Compared sample cells: {compared} / {shown}",
        "target": "Target",
        "step_decomp": "Step-by-step decomposition",
        "step_hint": "Each function/operator is evaluated individually.",
        "final_result": "Final result",
        "not_evaluated": "not evaluated",
        "precedents": "Precedents",
        "dependents": "Dependents",
        "cells": "cells",
        "ai_doc": "🤖 AI Documentation (Generated)",
        "ai_vision": "🤖 AI description — check against the screenshot",
        "ai_overview": "🤖 AI Generated Overview",
        "ai_overview_desc": (
            "This AI overview is based on extracted workbook information. "
            "Check its claims against the formulas, values and source workbook; "
            "it is not independent evidence."
        ),
        "stats": "{formulas} formulas · {nodes} nodes · {edges} edges{vba}",
        "kind_cell": "Formula",
        "kind_array_result": "Array result",
        "kind_group": "Stretched formulas",
        "kind_input": "Source data",
        "kind_name": "Named cell/range",
        "kind_vba": "VBA",
        "kind_query": "Power Query",
        "kind_misc": "Other (aggregated)",
        "kind_opaque": "External reference",
        "external_unresolved": "external · unresolved",
        "placeholder_title": "Select a node",
        "graph_empty": "No lineage nodes are available in this report.",
        "sheets_tab": "Sheets",
        "all_sheets": "All sheets",
        "sheet_dims": "{rows} rows × {cols} columns",
        "visibility": "Visibility",
        "visibility_hidden": "hidden",
        "visibility_very_hidden": "very hidden",
        "label_separator": ": ",
        "freeze_panes": "Freeze panes",
        "hidden_columns": "Hidden columns",
        "merged_ranges": "Merged ranges",
        "comments": "Comments",
        "sheet_preview": "Cell preview",
        "sheet_render": "Rendered sheet",
        "details_panel": "Node details",
        "page": "Page {n}",
    },
    "fr": {
        "execution_timed_out": "Limite de temps",
        "execution_memory_limit": "Limite de mémoire",
        "execution_crashed": "Processus arrêté",
        "execution_cancelled": "Annulée",
        "semantic_unverified": (
            "Ces valeurs sont potentiellement affectées par des limites "
            "connues du moteur. Elles ne sont pas vérifiées indépendamment."
        ),
        "semantic_dependency": "Dépendance",
        "show_more": "Afficher plus",
        "export_view": "Exporter la vue visible (PNG)",
        "copy_done": "Copié",
        "copy_failed": "Échec de copie",
        "see_sheet": "Voir la feuille",
        "copy_share": "Copier et partager",
        "copy_reference": "Copier la référence",
        "copy_formula": "Copier la formule",
        "copy_value": "Copier la valeur",
        "copy_link": "Copier le lien de sélection",
        "coverage_title": "Couverture de l’analyse",
        "coverage_omissions": "Limites signalées",
        "sheet_scope": "Feuille",
        "overview": "Synthèse générale",
        "visual": "Aperçu visuel",
        "search_none": "Aucun résultat",
        "formula": "Formule",
        "stretched_pattern": "Formule étirée sur {count} cellules ({bbox}).",
        "value_heading": "Valeur",
        "value_samples": "Échantillons de valeurs",
        "value_engine_read_desc": (
            "linexcel a lu ou résolu cette valeur via le moteur ; aucun "
            "recalcul de formule n’est enregistré pour ce nœud."
        ),
        "value_col_read": "Lecture du moteur linexcel",
        "external_books": "Classeurs externes",
        "external_read_folder": "lu depuis le dossier fourni",
        "external_read_cache": ("non lu — valeur mise en cache dans ce fichier"),
        "external_read_none": "non lu",
        "value_external_desc": (
            "Cette valeur provient d'un classeur vers lequel linexcel a été "
            "pointé, pas du fichier analysé : la référence a été remplacée par "
            "la valeur avant l'évaluation de la formule."
        ),
        "external_hint": (
            "Indiquez le dossier contenant ces fichiers (--refs-dir) pour que "
            "linexcel puisse les lire."
        ),
        "query_source": "Source M",
        "query_loaded": "Chargée dans",
        "query_not_loaded": "Non chargée dans une feuille (connexion seule)",
        "query_reads": "Lit",
        "query_reads_hint": (
            "Une source hors de ce classeur est nommée par la requête, pas lue "
            "par linexcel : son contenu n'est pas dans le fichier."
        ),
        "value_col_file": "Fichier Excel",
        "value_col_calc": "Recalcul linexcel",
        "value_col_cell": "Cellule",
        "sampled_cells": "{shown} cellules échantillonnées sur {count}.",
        "value_match_format": (
            "Chaînes différentes ; possible différence de séparateurs"
        ),
        "value_sample_scope": (
            "Cellules comparées de l’échantillon : {compared} / {shown}"
        ),
        "target": "Cible",
        "step_decomp": "Décomposition pas-à-pas",
        "step_hint": "Chaque fonction et opérateur est évalué individuellement.",
        "final_result": "Résultat final",
        "not_evaluated": "non évalué",
        "precedents": "Précédents",
        "dependents": "Dépendants",
        "cells": "cellules",
        "ai_doc": "🤖 Documentation IA (Générée)",
        "ai_vision": "🤖 Description IA — à vérifier sur la capture",
        "ai_overview": "🤖 Synthèse Générée par IA",
        "ai_overview_desc": (
            "Cette synthèse IA s'appuie sur les informations extraites du classeur. "
            "Vérifiez ses affirmations avec les formules, les valeurs et le classeur "
            "source ; elle ne constitue pas une preuve indépendante."
        ),
        "stats": "{formulas} formules · {nodes} nœuds · {edges} liens{vba}",
        "kind_cell": "Formule",
        "kind_array_result": "Résultat matriciel",
        "kind_group": "Formules étirées",
        "kind_input": "Source de données",
        "kind_name": "Cellule/plage nommée",
        "kind_vba": "VBA",
        "kind_query": "Power Query",
        "kind_misc": "Autre (agrégé)",
        "kind_opaque": "Référence externe",
        "external_unresolved": "externe · non résolu",
        "placeholder_title": "Sélectionner un nœud",
        "graph_empty": "Aucun nœud de lignage disponible dans ce rapport.",
        "sheets_tab": "Feuilles",
        "all_sheets": "Toutes les feuilles",
        "sheet_dims": "{rows} lignes × {cols} colonnes",
        "visibility": "Visibilité",
        "visibility_hidden": "masquée",
        "visibility_very_hidden": "très masquée",
        "label_separator": "\u00a0: ",
        "freeze_panes": "Volets figés",
        "hidden_columns": "Colonnes masquées",
        "merged_ranges": "Plages fusionnées",
        "comments": "Commentaires",
        "sheet_preview": "Aperçu des cellules",
        "sheet_render": "Rendu de la feuille",
        "details_panel": "Détails du nœud",
        "page": "Page {n}",
    },
    "es": {
        "execution_timed_out": "Límite de tiempo",
        "execution_memory_limit": "Límite de memoria",
        "execution_crashed": "Proceso detenido",
        "execution_cancelled": "Cancelado",
        "semantic_unverified": (
            "Estos valores pueden verse afectados por limitaciones "
            "conocidas del motor. No están verificados de forma independiente."
        ),
        "semantic_dependency": "Dependencia",
        "show_more": "Mostrar más",
        "export_view": "Exportar vista visible (PNG)",
        "copy_done": "Copiado",
        "copy_failed": "Error al copiar",
        "see_sheet": "Ver hoja",
        "copy_share": "Copiar y compartir",
        "copy_reference": "Copiar referencia",
        "copy_formula": "Copiar fórmula",
        "copy_value": "Copiar valor",
        "copy_link": "Copiar enlace de selección",
        "coverage_title": "Cobertura del análisis",
        "coverage_omissions": "Limitaciones indicadas",
        "sheet_scope": "Hoja",
        "overview": "Resumen del libro",
        "visual": "Vista previa visual",
        "search_none": "Sin resultados",
        "formula": "Fórmula",
        "stretched_pattern": "Patrón extendido sobre {count} celdas ({bbox}).",
        "value_heading": "Valor",
        "value_samples": "Muestras de valores",
        "value_engine_read_desc": (
            "linexcel leyó o resolvió este valor mediante el motor; no se "
            "registra un recálculo de fórmula para este nodo."
        ),
        "value_col_read": "Lectura del motor linexcel",
        "external_books": "Libros externos",
        "external_read_folder": "leído de la carpeta indicada",
        "external_read_cache": "no leído — valor en caché en este archivo",
        "external_read_none": "no leído",
        "value_external_desc": (
            "Este valor procede de un libro al que se apuntó a linexcel, no del "
            "archivo analizado: la referencia se sustituyó por el valor antes "
            "de evaluar la fórmula."
        ),
        "external_hint": (
            "Indique la carpeta que contiene estos archivos (--refs-dir) para "
            "que linexcel pueda leerlos."
        ),
        "query_source": "Origen M",
        "query_loaded": "Cargada en",
        "query_not_loaded": "No cargada en una hoja (solo conexión)",
        "query_reads": "Lee",
        "query_reads_hint": (
            "La consulta nombra un origen externo a este libro, pero linexcel "
            "no lo lee: su contenido no está en el archivo."
        ),
        "value_col_file": "Archivo Excel",
        "value_col_calc": "Recálculo linexcel",
        "value_col_cell": "Celda",
        "sampled_cells": "{shown} celdas muestreadas de {count}.",
        "value_match_format": "Textos distintos; posible diferencia de separadores",
        "value_sample_scope": "Celdas comparadas de la muestra: {compared} / {shown}",
        "target": "Destino",
        "step_decomp": "Descomposición paso a paso",
        "step_hint": "Cada función y operador se evalúa individualmente.",
        "final_result": "Resultado final",
        "not_evaluated": "no evaluado",
        "precedents": "Precedentes",
        "dependents": "Dependientes",
        "cells": "celdas",
        "ai_doc": "🤖 Documentación IA (generada)",
        "ai_vision": "🤖 Descripción IA — verificar en la captura",
        "ai_overview": "🤖 Resumen generado por IA",
        "ai_overview_desc": (
            "Este resumen de IA se basa en la información extraída del libro. "
            "Compruebe sus afirmaciones con las fórmulas, los valores y el libro "
            "original; no constituye una prueba independiente."
        ),
        "stats": "{formulas} fórmulas · {nodes} nodos · {edges} enlaces{vba}",
        "kind_cell": "Fórmula",
        "kind_array_result": "Resultado matricial",
        "kind_group": "Fórmulas extendidas",
        "kind_input": "Datos de origen",
        "kind_name": "Celda/rango con nombre",
        "kind_vba": "VBA",
        "kind_query": "Power Query",
        "kind_misc": "Otros (agregados)",
        "kind_opaque": "Referencia externa",
        "external_unresolved": "externo · sin resolver",
        "placeholder_title": "Seleccione un nodo",
        "graph_empty": "No hay nodos de linaje disponibles en este informe.",
        "sheets_tab": "Hojas",
        "all_sheets": "Todas las hojas",
        "sheet_dims": "{rows} filas × {cols} columnas",
        "visibility": "Visibilidad",
        "visibility_hidden": "oculta",
        "visibility_very_hidden": "muy oculta",
        "label_separator": ": ",
        "freeze_panes": "Paneles inmovilizados",
        "hidden_columns": "Columnas ocultas",
        "merged_ranges": "Rangos combinados",
        "comments": "Comentarios",
        "sheet_preview": "Vista previa de celdas",
        "sheet_render": "Hoja renderizada",
        "details_panel": "Detalles del nodo",
        "page": "Página {n}",
    },
    "de": {
        "execution_timed_out": "Zeitlimit",
        "execution_memory_limit": "Speicherlimit",
        "execution_crashed": "Prozess beendet",
        "execution_cancelled": "Abgebrochen",
        "semantic_unverified": (
            "Diese Werte können von bekannten Engine-Einschränkungen "
            "betroffen sein. Sie wurden nicht unabhängig geprüft."
        ),
        "semantic_dependency": "Abhängigkeit",
        "show_more": "Mehr anzeigen",
        "export_view": "Sichtbare Ansicht exportieren (PNG)",
        "copy_done": "Kopiert",
        "copy_failed": "Kopieren fehlgeschlagen",
        "see_sheet": "Blatt anzeigen",
        "copy_share": "Kopieren und teilen",
        "copy_reference": "Referenz kopieren",
        "copy_formula": "Formel kopieren",
        "copy_value": "Wert kopieren",
        "copy_link": "Auswahllink kopieren",
        "coverage_title": "Analyseabdeckung",
        "coverage_omissions": "Gemeldete Einschränkungen",
        "sheet_scope": "Blatt",
        "overview": "Arbeitsmappen-Überblick",
        "visual": "Visuelle Vorschau",
        "search_none": "Keine Treffer",
        "formula": "Formel",
        "stretched_pattern": "Gezogenes Muster über {count} Zellen ({bbox}).",
        "value_heading": "Wert",
        "value_samples": "Wertebeispiele",
        "value_engine_read_desc": (
            "linexcel hat diesen Wert über die Engine gelesen oder aufgelöst; "
            "für diesen Knoten ist keine Formelneuberechnung erfasst."
        ),
        "value_col_read": "linexcel-Engine-Lesewert",
        "external_books": "Externe Arbeitsmappen",
        "external_read_folder": "aus dem angegebenen Ordner gelesen",
        "external_read_cache": ("nicht gelesen — Wert in dieser Datei gespeichert"),
        "external_read_none": "nicht gelesen",
        "value_external_desc": (
            "Dieser Wert stammt aus einer Arbeitsmappe, auf die linexcel "
            "verwiesen wurde, nicht aus der analysierten Datei: der Bezug wurde "
            "vor der Auswertung durch den Wert ersetzt."
        ),
        "external_hint": (
            "Geben Sie den Ordner mit diesen Dateien an (--refs-dir), damit "
            "linexcel sie lesen kann."
        ),
        "query_source": "M-Quelltext",
        "query_loaded": "Geladen in",
        "query_not_loaded": "Nicht in ein Blatt geladen (nur Verbindung)",
        "query_reads": "Liest",
        "query_reads_hint": (
            "Eine Quelle außerhalb dieser Arbeitsmappe wird von der Abfrage "
            "genannt, aber nicht von linexcel gelesen: ihr Inhalt steht nicht "
            "in der Datei."
        ),
        "value_col_file": "Excel-Datei",
        "value_col_calc": "linexcel-Neuberechnung",
        "value_col_cell": "Zelle",
        "sampled_cells": "{shown} von {count} Zellen als Stichprobe.",
        "value_match_format": "Andere Zeichenfolgen; mögliche Zahlentrennzeichen",
        "value_sample_scope": "Verglichene Stichprobenzellen: {compared} / {shown}",
        "target": "Ziel",
        "step_decomp": "Schrittweise Zerlegung",
        "step_hint": "Jede Funktion und jeder Operator wird einzeln ausgewertet.",
        "final_result": "Endergebnis",
        "not_evaluated": "nicht ausgewertet",
        "precedents": "Vorgänger",
        "dependents": "Nachfolger",
        "cells": "Zellen",
        "ai_doc": "🤖 KI-Dokumentation (generiert)",
        "ai_vision": "🤖 KI-Beschreibung — am Screenshot prüfen",
        "ai_overview": "🤖 KI-generierter Überblick",
        "ai_overview_desc": (
            "Dieser KI-Überblick basiert auf extrahierten Informationen aus der "
            "Arbeitsmappe. Prüfen Sie die Aussagen anhand der Formeln, Werte und "
            "Originalarbeitsmappe; er ist kein unabhängiger Nachweis."
        ),
        "stats": "{formulas} Formeln · {nodes} Knoten · {edges} Kanten{vba}",
        "kind_cell": "Formel",
        "kind_array_result": "Matrixergebnis",
        "kind_group": "Gezogene Formeln",
        "kind_input": "Quelldaten",
        "kind_name": "Benannte Zelle/Bereich",
        "kind_vba": "VBA",
        "kind_query": "Power Query",
        "kind_misc": "Sonstige (aggregiert)",
        "kind_opaque": "Externer Bezug",
        "external_unresolved": "extern · nicht aufgelöst",
        "placeholder_title": "Knoten auswählen",
        "graph_empty": "In diesem Bericht sind keine Herkunftsknoten verfügbar.",
        "sheets_tab": "Blätter",
        "all_sheets": "Alle Blätter",
        "sheet_dims": "{rows} Zeilen × {cols} Spalten",
        "visibility": "Sichtbarkeit",
        "visibility_hidden": "ausgeblendet",
        "visibility_very_hidden": "sehr ausgeblendet",
        "label_separator": ": ",
        "freeze_panes": "Fixierte Fenster",
        "hidden_columns": "Ausgeblendete Spalten",
        "merged_ranges": "Verbundene Bereiche",
        "comments": "Kommentare",
        "sheet_preview": "Zellvorschau",
        "sheet_render": "Gerendertes Blatt",
        "details_panel": "Knotendetails",
        "page": "Seite {n}",
    },
    "it": {
        "execution_timed_out": "Limite di tempo",
        "execution_memory_limit": "Limite di memoria",
        "execution_crashed": "Processo arrestato",
        "execution_cancelled": "Annullata",
        "semantic_unverified": (
            "Questi valori possono essere influenzati da limiti noti "
            "del motore. Non sono verificati in modo indipendente."
        ),
        "semantic_dependency": "Dipendenza",
        "show_more": "Mostra altro",
        "export_view": "Esporta vista visibile (PNG)",
        "copy_done": "Copiato",
        "copy_failed": "Copia non riuscita",
        "see_sheet": "Vedi foglio",
        "copy_share": "Copia e condividi",
        "copy_reference": "Copia riferimento",
        "copy_formula": "Copia formula",
        "copy_value": "Copia valore",
        "copy_link": "Copia link della selezione",
        "coverage_title": "Copertura dell’analisi",
        "coverage_omissions": "Limitazioni segnalate",
        "sheet_scope": "Foglio",
        "overview": "Panoramica della cartella",
        "visual": "Anteprima visiva",
        "search_none": "Nessun risultato",
        "formula": "Formula",
        "stretched_pattern": "Motivo esteso su {count} celle ({bbox}).",
        "value_heading": "Valore",
        "value_samples": "Campioni di valori",
        "value_engine_read_desc": (
            "linexcel ha letto o risolto questo valore tramite il motore; non "
            "è registrato un ricalcolo di formula per questo nodo."
        ),
        "value_col_read": "Lettura del motore linexcel",
        "external_books": "Cartelle di lavoro esterne",
        "external_read_folder": "letta dalla cartella indicata",
        "external_read_cache": ("non letta — valore memorizzato in questo file"),
        "external_read_none": "non letta",
        "value_external_desc": (
            "Questo valore proviene da una cartella di lavoro indicata a "
            "linexcel, non dal file analizzato: il riferimento è stato "
            "sostituito dal valore prima di valutare la formula."
        ),
        "external_hint": (
            "Indica la cartella che contiene questi file (--refs-dir) perché "
            "linexcel possa leggerli."
        ),
        "query_source": "Sorgente M",
        "query_loaded": "Caricata in",
        "query_not_loaded": "Non caricata in un foglio (solo connessione)",
        "query_reads": "Legge",
        "query_reads_hint": (
            "Una sorgente esterna a questa cartella di lavoro è nominata dalla "
            "query, non letta da linexcel: il suo contenuto non è nel file."
        ),
        "value_col_file": "File Excel",
        "value_col_calc": "Ricalcolo linexcel",
        "value_col_cell": "Cella",
        "sampled_cells": "{shown} celle campionate su {count}.",
        "value_match_format": "Stringhe diverse; possibile differenza nei separatori",
        "value_sample_scope": "Celle confrontate del campione: {compared} / {shown}",
        "target": "Destinazione",
        "step_decomp": "Scomposizione passo passo",
        "step_hint": "Ogni funzione e operatore viene valutato singolarmente.",
        "final_result": "Risultato finale",
        "not_evaluated": "non valutato",
        "precedents": "Precedenti",
        "dependents": "Dipendenti",
        "cells": "celle",
        "ai_doc": "🤖 Documentazione IA (generata)",
        "ai_vision": "🤖 Descrizione IA — verificare sulla schermata",
        "ai_overview": "🤖 Panoramica generata dall'IA",
        "ai_overview_desc": (
            "Questa panoramica IA si basa sulle informazioni estratte dalla "
            "cartella di lavoro. Verificate le affermazioni con le formule, i valori "
            "e la cartella originale; non costituisce una prova indipendente."
        ),
        "stats": "{formulas} formule · {nodes} nodi · {edges} archi{vba}",
        "kind_cell": "Formula",
        "kind_array_result": "Risultato matriciale",
        "kind_group": "Formule estese",
        "kind_input": "Dati di origine",
        "kind_name": "Cella/intervallo denominato",
        "kind_vba": "VBA",
        "kind_query": "Power Query",
        "kind_misc": "Altro (aggregato)",
        "kind_opaque": "Riferimento esterno",
        "external_unresolved": "esterno · non risolto",
        "placeholder_title": "Seleziona un nodo",
        "graph_empty": "Nessun nodo di derivazione disponibile in questo rapporto.",
        "sheets_tab": "Fogli",
        "all_sheets": "Tutti i fogli",
        "sheet_dims": "{rows} righe × {cols} colonne",
        "visibility": "Visibilità",
        "visibility_hidden": "nascosto",
        "visibility_very_hidden": "molto nascosto",
        "label_separator": ": ",
        "freeze_panes": "Riquadri bloccati",
        "hidden_columns": "Colonne nascoste",
        "merged_ranges": "Intervalli uniti",
        "comments": "Commenti",
        "sheet_preview": "Anteprima celle",
        "sheet_render": "Foglio renderizzato",
        "details_panel": "Dettagli del nodo",
        "page": "Pagina {n}",
    },
    "pt": {
        "execution_timed_out": "Limite de tempo",
        "execution_memory_limit": "Limite de memória",
        "execution_crashed": "Processo parado",
        "execution_cancelled": "Cancelada",
        "semantic_unverified": (
            "Estes valores podem ser afetados por limitações conhecidas "
            "do motor. Não foram verificados de forma independente."
        ),
        "semantic_dependency": "Dependência",
        "show_more": "Mostrar mais",
        "export_view": "Exportar vista visível (PNG)",
        "copy_done": "Copiado",
        "copy_failed": "Falha ao copiar",
        "see_sheet": "Ver folha",
        "copy_share": "Copiar e partilhar",
        "copy_reference": "Copiar referência",
        "copy_formula": "Copiar fórmula",
        "copy_value": "Copiar valor",
        "copy_link": "Copiar ligação da seleção",
        "coverage_title": "Cobertura da análise",
        "coverage_omissions": "Limitações comunicadas",
        "sheet_scope": "Planilha",
        "overview": "Visão geral da pasta",
        "visual": "Pré-visualização",
        "search_none": "Sem resultados",
        "formula": "Fórmula",
        "stretched_pattern": "Padrão estendido por {count} células ({bbox}).",
        "value_heading": "Valor",
        "value_samples": "Amostras de valores",
        "value_engine_read_desc": (
            "O linexcel leu ou resolveu este valor pelo motor; não há "
            "recálculo de fórmula registado para este nó."
        ),
        "value_col_read": "Leitura do motor linexcel",
        "external_books": "Livros externos",
        "external_read_folder": "lido da pasta indicada",
        "external_read_cache": "não lido — valor em cache neste ficheiro",
        "external_read_none": "não lido",
        "value_external_desc": (
            "Este valor vem de um livro para o qual o linexcel foi apontado, "
            "não do ficheiro analisado: a referência foi substituída pelo valor "
            "antes de a fórmula ser avaliada."
        ),
        "external_hint": (
            "Indique a pasta com estes ficheiros (--refs-dir) para que o "
            "linexcel os possa ler."
        ),
        "query_source": "Origem M",
        "query_loaded": "Carregada em",
        "query_not_loaded": "Não carregada numa folha (apenas ligação)",
        "query_reads": "Lê",
        "query_reads_hint": (
            "Uma origem fora deste livro é nomeada pela consulta, não lida "
            "pelo linexcel: o seu conteúdo não está no ficheiro."
        ),
        "value_col_file": "Ficheiro Excel",
        "value_col_calc": "Recálculo linexcel",
        "value_col_cell": "Célula",
        "sampled_cells": "{shown} células amostradas em {count}.",
        "value_match_format": "Textos diferentes; possível diferença nos separadores",
        "value_sample_scope": "Células comparadas da amostra: {compared} / {shown}",
        "target": "Destino",
        "step_decomp": "Decomposição passo a passo",
        "step_hint": "Cada função e operador é avaliado individualmente.",
        "final_result": "Resultado final",
        "not_evaluated": "não avaliado",
        "precedents": "Precedentes",
        "dependents": "Dependentes",
        "cells": "células",
        "ai_doc": "🤖 Documentação de IA (gerada)",
        "ai_vision": "🤖 Descrição IA — verificar na captura",
        "ai_overview": "🤖 Visão geral gerada por IA",
        "ai_overview_desc": (
            "Esta visão geral de IA baseia-se nas informações extraídas da pasta "
            "de trabalho. Verifique as afirmações nas fórmulas, nos valores e na "
            "pasta original; não constitui uma prova independente."
        ),
        "stats": "{formulas} fórmulas · {nodes} nós · {edges} ligações{vba}",
        "kind_cell": "Fórmula",
        "kind_array_result": "Resultado matricial",
        "kind_group": "Fórmulas estendidas",
        "kind_input": "Dados de origem",
        "kind_name": "Célula/intervalo nomeado",
        "kind_vba": "VBA",
        "kind_query": "Power Query",
        "kind_misc": "Outros (agregados)",
        "kind_opaque": "Referência externa",
        "external_unresolved": "externo · não resolvido",
        "placeholder_title": "Selecione um nó",
        "graph_empty": "Não há nós de linhagem disponíveis neste relatório.",
        "sheets_tab": "Folhas",
        "all_sheets": "Todas as folhas",
        "sheet_dims": "{rows} linhas × {cols} colunas",
        "visibility": "Visibilidade",
        "visibility_hidden": "oculta",
        "visibility_very_hidden": "muito oculta",
        "label_separator": ": ",
        "freeze_panes": "Painéis fixos",
        "hidden_columns": "Colunas ocultas",
        "merged_ranges": "Intervalos unidos",
        "comments": "Comentários",
        "sheet_preview": "Pré-visualização de células",
        "sheet_render": "Folha renderizada",
        "details_panel": "Detalhes do nó",
        "page": "Página {n}",
    },
    "nl": {
        "execution_timed_out": "Tijdslimiet",
        "execution_memory_limit": "Geheugenlimiet",
        "execution_crashed": "Proces gestopt",
        "execution_cancelled": "Geannuleerd",
        "semantic_unverified": (
            "Deze waarden kunnen worden beïnvloed door bekende "
            "enginebeperkingen. Ze zijn niet onafhankelijk geverifieerd."
        ),
        "semantic_dependency": "Afhankelijkheid",
        "show_more": "Meer tonen",
        "export_view": "Zichtbare weergave exporteren (PNG)",
        "copy_done": "Gekopieerd",
        "copy_failed": "Kopiëren mislukt",
        "see_sheet": "Blad bekijken",
        "copy_share": "Kopiëren en delen",
        "copy_reference": "Verwijzing kopiëren",
        "copy_formula": "Formule kopiëren",
        "copy_value": "Waarde kopiëren",
        "copy_link": "Selectielink kopiëren",
        "coverage_title": "Analysedekking",
        "coverage_omissions": "Gemelde beperkingen",
        "sheet_scope": "Blad",
        "overview": "Werkmapoverzicht",
        "visual": "Visuele weergave",
        "search_none": "Geen resultaten",
        "formula": "Formule",
        "stretched_pattern": "Doorgetrokken patroon over {count} cellen ({bbox}).",
        "value_heading": "Waarde",
        "value_samples": "Voorbeeldwaarden",
        "value_engine_read_desc": (
            "linexcel heeft deze waarde via de engine gelezen of opgezocht; "
            "voor deze knoop is geen formuleherberekening vastgelegd."
        ),
        "value_col_read": "Lezing van de linexcel-engine",
        "external_books": "Externe werkmappen",
        "external_read_folder": "gelezen uit de opgegeven map",
        "external_read_cache": ("niet gelezen — waarde in dit bestand bewaard"),
        "external_read_none": "niet gelezen",
        "value_external_desc": (
            "Deze waarde komt uit een werkmap die linexcel kreeg aangewezen, "
            "niet uit het geanalyseerde bestand: de verwijzing werd door de "
            "waarde vervangen voordat de formule werd berekend."
        ),
        "external_hint": (
            "Geef de map met deze bestanden op (--refs-dir) zodat linexcel ze "
            "kan lezen."
        ),
        "query_source": "M-bron",
        "query_loaded": "Geladen in",
        "query_not_loaded": "Niet in een blad geladen (alleen verbinding)",
        "query_reads": "Leest",
        "query_reads_hint": (
            "Een bron buiten deze werkmap wordt door de query genoemd, niet "
            "door linexcel gelezen: de inhoud staat niet in het bestand."
        ),
        "value_col_file": "Excel-bestand",
        "value_col_calc": "Herberekening linexcel",
        "value_col_cell": "Cel",
        "sampled_cells": "{shown} van {count} cellen bemonsterd.",
        "value_match_format": "Teksten verschillen; mogelijk andere scheidingstekens",
        "value_sample_scope": "Vergeleken steekproefcellen: {compared} / {shown}",
        "target": "Doel",
        "step_decomp": "Stapsgewijze ontleding",
        "step_hint": "Elke functie en operator wordt afzonderlijk geëvalueerd.",
        "final_result": "Eindresultaat",
        "not_evaluated": "niet geëvalueerd",
        "precedents": "Voorgangers",
        "dependents": "Afhankelijken",
        "cells": "cellen",
        "ai_doc": "🤖 AI-documentatie (gegenereerd)",
        "ai_vision": "🤖 AI-beschrijving — controleer op de schermafbeelding",
        "ai_overview": "🤖 Door AI gegenereerd overzicht",
        "ai_overview_desc": (
            "Dit AI-overzicht is gebaseerd op informatie uit de werkmap. "
            "Controleer de beweringen aan de hand van de formules, waarden en "
            "oorspronkelijke werkmap; het is geen onafhankelijk bewijs."
        ),
        "stats": "{formulas} formules · {nodes} knopen · {edges} verbindingen{vba}",
        "kind_cell": "Formule",
        "kind_array_result": "Matrixresultaat",
        "kind_group": "Doorgetrokken formules",
        "kind_input": "Brongegevens",
        "kind_name": "Benoemde cel/bereik",
        "kind_vba": "VBA",
        "kind_query": "Power Query",
        "kind_misc": "Overig (samengevoegd)",
        "kind_opaque": "Externe verwijzing",
        "external_unresolved": "extern · onopgelost",
        "placeholder_title": "Selecteer een knoop",
        "graph_empty": "Er zijn geen herkomstknopen beschikbaar in dit rapport.",
        "sheets_tab": "Bladen",
        "all_sheets": "Alle bladen",
        "sheet_dims": "{rows} rijen × {cols} kolommen",
        "visibility": "Zichtbaarheid",
        "visibility_hidden": "verborgen",
        "visibility_very_hidden": "zeer verborgen",
        "label_separator": ": ",
        "freeze_panes": "Geblokkeerde titels",
        "hidden_columns": "Verborgen kolommen",
        "merged_ranges": "Samengevoegde bereiken",
        "comments": "Opmerkingen",
        "sheet_preview": "Celvoorbeeld",
        "sheet_render": "Weergegeven blad",
        "details_panel": "Knoopdetails",
        "page": "Pagina {n}",
    },
    "ja": {
        "execution_timed_out": "制限時間",
        "execution_memory_limit": "メモリ制限",
        "execution_crashed": "プロセス停止",
        "execution_cancelled": "キャンセル",
        "semantic_unverified": (
            "既知のエンジン制限の影響を受ける可能性があります。"
            "これらの値は独立に検証されていません。"
        ),
        "semantic_dependency": "依存関係",
        "show_more": "さらに表示",
        "export_view": "表示中のビューを出力 (PNG)",
        "copy_done": "コピーしました",
        "copy_failed": "コピー失敗",
        "see_sheet": "シートを見る",
        "copy_share": "コピーと共有",
        "copy_reference": "参照をコピー",
        "copy_formula": "数式をコピー",
        "copy_value": "値をコピー",
        "copy_link": "選択リンクをコピー",
        "coverage_title": "分析範囲",
        "coverage_omissions": "報告された制限",
        "sheet_scope": "シート",
        "overview": "ブック概要",
        "visual": "ビジュアルプレビュー",
        "search_none": "該当なし",
        "formula": "数式",
        "stretched_pattern": "{count} セル（{bbox}）にコピーされた数式パターンです。",
        "value_heading": "値",
        "value_samples": "値のサンプル",
        "value_engine_read_desc": (
            "linexcel はエンジンを通じてこの値を読み取り、または名前を解決しました。"
            "このノードの数式の再計算は記録されていません。"
        ),
        "value_col_read": "linexcel エンジンの読み取り値",
        "external_books": "外部ブック",
        "external_read_folder": "指定フォルダーから読み取り",
        "external_read_cache": "未読み取り — このファイル内のキャッシュ値",
        "external_read_none": "未読み取り",
        "value_external_desc": (
            "この値は linexcel に指定された別のブックのものであり、解析対象の"
            "ファイルのものではありません。数式の評価前に、参照そのものが値に"
            "置き換えられています。"
        ),
        "external_hint": (
            "これらのファイルを含むフォルダーを --refs-dir で指定すると、"
            "linexcel が読み取れます。"
        ),
        "query_source": "M ソース",
        "query_loaded": "読み込み先",
        "query_not_loaded": "シートに読み込まれていません（接続のみ）",
        "query_reads": "参照元",
        "query_reads_hint": (
            "このブックの外にあるソースは、クエリが名前を挙げているだけで、"
            "linexcel は読み取っていません。その内容はファイルにありません。"
        ),
        "value_col_file": "Excel ファイル",
        "value_col_calc": "linexcel 再計算",
        "value_col_cell": "セル",
        "sampled_cells": "{count} セル中 {shown} セルを抽出。",
        "value_match_format": "文字列が異なります（数値区切りの違いの可能性）",
        "value_sample_scope": "比較したサンプルセル：{compared} / {shown}",
        "target": "対象範囲",
        "step_decomp": "ステップごとの分解",
        "step_hint": "各関数・演算子を個別に評価しています。",
        "final_result": "最終結果",
        "not_evaluated": "未評価",
        "precedents": "参照元",
        "dependents": "参照先",
        "cells": "セル",
        "ai_doc": "🤖 AI ドキュメント（生成）",
        "ai_vision": "🤖 AIの説明 — スクリーンショットで確認してください",
        "ai_overview": "🤖 AI が生成した概要",
        "ai_overview_desc": (
            "この AI 概要は、ブックから抽出した情報に基づいています。"
            "記載内容を数式、値、元のブックと照合してください。"
            "この概要は独立した証拠にはなりません。"
        ),
        "stats": "数式 {formulas} 件 · ノード {nodes} 件 · エッジ {edges} 件{vba}",
        "kind_cell": "数式",
        "kind_array_result": "配列の結果",
        "kind_group": "コピーされた数式",
        "kind_input": "ソースデータ",
        "kind_name": "名前付きセル/範囲",
        "kind_vba": "VBA",
        "kind_query": "Power Query",
        "kind_misc": "その他（集約）",
        "kind_opaque": "外部参照",
        "external_unresolved": "外部 · 未解決",
        "placeholder_title": "ノードを選択してください",
        "graph_empty": "このレポートに表示できるリネージノードはありません。",
        "sheets_tab": "シート",
        "all_sheets": "すべてのシート",
        "sheet_dims": "{rows} 行 × {cols} 列",
        "visibility": "表示状態",
        "visibility_hidden": "非表示",
        "visibility_very_hidden": "完全に非表示",
        "label_separator": "：",
        "freeze_panes": "ウィンドウ枠の固定",
        "hidden_columns": "非表示の列",
        "merged_ranges": "結合されたセル範囲",
        "comments": "コメント",
        "sheet_preview": "セルのプレビュー",
        "sheet_render": "シートの描画",
        "details_panel": "ノードの詳細",
        "page": "ページ {n}",
    },
    "zh": {
        "execution_timed_out": "时间限制",
        "execution_memory_limit": "内存限制",
        "execution_crashed": "进程停止",
        "execution_cancelled": "已取消",
        "semantic_unverified": "这些值可能受到已知引擎限制的影响，尚未经过独立验证。",
        "semantic_dependency": "依赖项",
        "show_more": "显示更多",
        "export_view": "导出可见视图 (PNG)",
        "copy_done": "已复制",
        "copy_failed": "复制失败",
        "see_sheet": "查看工作表",
        "copy_share": "复制与分享",
        "copy_reference": "复制引用",
        "copy_formula": "复制公式",
        "copy_value": "复制值",
        "copy_link": "复制选择链接",
        "coverage_title": "分析覆盖范围",
        "coverage_omissions": "已报告的限制",
        "sheet_scope": "工作表",
        "overview": "工作簿概览",
        "visual": "可视化预览",
        "search_none": "无匹配结果",
        "formula": "公式",
        "stretched_pattern": "填充公式模式，覆盖 {count} 个单元格（{bbox}）。",
        "value_heading": "值",
        "value_samples": "取值示例",
        "value_engine_read_desc": (
            "linexcel 通过引擎读取或解析了此值；没有记录此节点的公式重算。"
        ),
        "value_col_read": "linexcel 引擎读取值",
        "external_books": "外部工作簿",
        "external_read_folder": "已从所提供的文件夹读取",
        "external_read_cache": "未读取 — 使用本文件中缓存的值",
        "external_read_none": "未读取",
        "value_external_desc": (
            "该值来自指定给 linexcel 的另一个工作簿，而非被分析的文件："
            "公式求值前，引用本身已被替换为该值。"
        ),
        "external_hint": (
            "使用 --refs-dir 指定包含这些文件的文件夹，linexcel 即可读取。"
        ),
        "query_source": "M 源代码",
        "query_loaded": "加载到",
        "query_not_loaded": "未加载到工作表（仅连接）",
        "query_reads": "读取",
        "query_reads_hint": (
            "查询指明了本工作簿之外的数据源，但 linexcel 并未读取：其内容不在本文件中。"
        ),
        "value_col_file": "Excel 文件",
        "value_col_calc": "linexcel 重算",
        "value_col_cell": "单元格",
        "sampled_cells": "已抽样 {count} 个单元格中的 {shown} 个。",
        "value_match_format": "字符串不同；可能存在数字分隔符差异",
        "value_sample_scope": "已比较的样本单元格：{compared} / {shown}",
        "target": "目标区域",
        "step_decomp": "逐步分解",
        "step_hint": "每个函数和运算符均单独求值。",
        "final_result": "最终结果",
        "not_evaluated": "未求值",
        "precedents": "引用单元格",
        "dependents": "从属单元格",
        "cells": "个单元格",
        "ai_doc": "🤖 AI 文档（自动生成）",
        "ai_vision": "🤖 AI 描述 — 请对照截图核实",
        "ai_overview": "🤖 AI 生成的概览",
        "ai_overview_desc": (
            "本 AI 概览基于从工作簿中提取的信息。"
            "请对照公式、数值和源工作簿核实其中的说法；"
            "本概览不构成独立证据。"
        ),
        "stats": "{formulas} 个公式 · {nodes} 个节点 · {edges} 条边{vba}",
        "kind_cell": "公式",
        "kind_array_result": "数组结果",
        "kind_group": "填充公式",
        "kind_input": "源数据",
        "kind_name": "命名单元格/区域",
        "kind_vba": "VBA",
        "kind_query": "Power Query",
        "kind_misc": "其他（已聚合）",
        "kind_opaque": "外部引用",
        "external_unresolved": "外部 · 未解析",
        "placeholder_title": "请选择一个节点",
        "graph_empty": "此报告中没有可用的血缘节点。",
        "sheets_tab": "工作表",
        "all_sheets": "所有工作表",
        "sheet_dims": "{rows} 行 × {cols} 列",
        "visibility": "可见性",
        "visibility_hidden": "隐藏",
        "visibility_very_hidden": "深度隐藏",
        "label_separator": "：",
        "freeze_panes": "冻结窗格",
        "hidden_columns": "隐藏列",
        "merged_ranges": "合并区域",
        "comments": "批注",
        "sheet_preview": "单元格预览",
        "sheet_render": "工作表渲染图",
        "details_panel": "节点详情",
        "page": "第 {n} 页",
    },
}


_FORMULA_SOURCE_KEYS = (
    "source_formula",
    "canonical_formula",
    "source_formula_missing",
    "formula_provenance",
    "decomposition_basis",
)
_FORMULA_SOURCE_TEXT = {
    "en": (
        "Source formula (displayed with =)",
        "Canonical calculation formula",
        (
            "No formula text is stored in this cell. Shared formulas are "
            "translated from their master."
        ),
        "Formula and saved-value provenance",
        "Decomposition uses the canonical calculation formula.",
    ),
    "fr": (
        "Formule source (affichage avec =)",
        "Formule canonique de calcul",
        (
            "Aucun texte de formule n’est stocké dans cette cellule. Les "
            "formules partagées sont traduites depuis leur maître."
        ),
        "Traçabilité de la formule et de la valeur enregistrée",
        "La décomposition utilise la formule canonique de calcul.",
    ),
    "es": (
        "Fórmula fuente (mostrada con =)",
        "Fórmula canónica de cálculo",
        (
            "Esta celda no almacena texto de fórmula. Las fórmulas "
            "compartidas se traducen desde su celda maestra."
        ),
        "Procedencia de la fórmula y del valor guardado",
        "La descomposición utiliza la fórmula canónica de cálculo.",
    ),
    "de": (
        "Quellformel (Anzeige mit =)",
        "Kanonische Berechnungsformel",
        (
            "Diese Zelle enthält keinen gespeicherten Formeltext. Geteilte "
            "Formeln werden aus ihrer Masterzelle übersetzt."
        ),
        "Herkunft der Formel und des gespeicherten Werts",
        "Die Zerlegung verwendet die kanonische Berechnungsformel.",
    ),
    "it": (
        "Formula sorgente (visualizzata con =)",
        "Formula canonica di calcolo",
        (
            "Questa cella non contiene testo di formula memorizzato. Le "
            "formule condivise sono tradotte dalla cella principale."
        ),
        "Provenienza della formula e del valore salvato",
        "La scomposizione usa la formula canonica di calcolo.",
    ),
    "pt": (
        "Fórmula de origem (exibida com =)",
        "Fórmula canónica de cálculo",
        (
            "Esta célula não armazena texto de fórmula. As fórmulas "
            "partilhadas são traduzidas a partir da célula principal."
        ),
        "Proveniência da fórmula e do valor guardado",
        "A decomposição usa a fórmula canónica de cálculo.",
    ),
    "nl": (
        "Bronformule (weergave met =)",
        "Canonieke berekeningsformule",
        (
            "Deze cel bevat geen opgeslagen formuletekst. Gedeelde formules "
            "worden vanuit hun hoofdcel vertaald."
        ),
        "Herkomst van de formule en de opgeslagen waarde",
        "De opsplitsing gebruikt de canonieke berekeningsformule.",
    ),
    "ja": (
        "元の数式（表示には = を追加）",
        "計算用の正規化された数式",
        "このセルには数式のテキストが保存されていません。共有数式は親セルから変換されます。",
        "数式と保存値の出所",
        "分解には計算用の正規化された数式を使用します。",
    ),
    "zh": (
        "源公式（显示时添加 =）",
        "用于计算的规范公式",
        "此单元格没有保存公式文本。共享公式由主单元格的公式转换而来。",
        "公式和保存值的来源",
        "分解使用规范计算公式。",
    ),
}
for _language, _strings in _FORMULA_SOURCE_TEXT.items():
    UI_STRINGS[_language].update(zip(_FORMULA_SOURCE_KEYS, _strings, strict=True))

_VBA_SOURCE_KEYS = (
    "vba_static_source",
    "vba_source_provenance",
    "vba_source_truncated",
)
_VBA_SOURCE_TEXT = {
    "en": (
        "Static reading of decoded VBA source; no macro executed.",
        "VBA source provenance",
        "Code preview truncated.",
    ),
    "fr": (
        "Lecture statique du code VBA décodé ; aucune macro exécutée.",
        "Traçabilité du code VBA",
        "Aperçu du code tronqué.",
    ),
    "es": (
        "Lectura estática del código VBA decodificado; ninguna macro ejecutada.",
        "Procedencia del código VBA",
        "Vista previa del código truncada.",
    ),
    "de": (
        "Statische Ansicht des dekodierten VBA-Codes; keine Makros ausgeführt.",
        "Herkunft des VBA-Codes",
        "Code-Vorschau gekürzt.",
    ),
    "it": (
        "Lettura statica del codice VBA decodificato; nessuna macro eseguita.",
        "Provenienza del codice VBA",
        "Anteprima del codice troncata.",
    ),
    "pt": (
        "Leitura estática do código VBA descodificado; nenhuma macro executada.",
        "Proveniência do código VBA",
        "Pré-visualização do código truncada.",
    ),
    "nl": (
        "Statische weergave van gedecodeerde VBA-code; geen macro uitgevoerd.",
        "Herkomst van de VBA-code",
        "Codevoorbeeld afgekapt.",
    ),
    "ja": (
        "デコードされた VBA ソースの静的表示。マクロは実行されません。",
        "VBA ソースの出所",
        "コードのプレビューは省略されています。",
    ),
    "zh": (
        "静态显示解码后的 VBA 源代码；未执行宏。",
        "VBA 源代码来源",
        "代码预览已截断。",
    ),
}
_OPAQUE_LABELS = {
    "en": "Unresolved reference",
    "fr": "Référence non résolue",
    "es": "Referencia no resuelta",
    "de": "Nicht aufgelöster Verweis",
    "it": "Riferimento non risolto",
    "pt": "Referência não resolvida",
    "nl": "Niet-opgeloste verwijzing",
    "ja": "未解決の参照",
    "zh": "未解析的引用",
}
for _language, _strings in _VBA_SOURCE_TEXT.items():
    UI_STRINGS[_language].update(zip(_VBA_SOURCE_KEYS, _strings, strict=True))
    UI_STRINGS[_language]["kind_opaque"] = _OPAQUE_LABELS[_language]


def validate_language(language: str) -> str:
    """Return ``language`` if it is supported, else raise ``ValueError``.

    >>> validate_language("ja")
    'ja'
    >>> validate_language("klingon")
    Traceback (most recent call last):
        ...
    ValueError: Unsupported language: 'klingon'. Use one of
    ('en', 'fr', 'es', 'de', 'it', 'pt', 'nl', 'ja', 'zh')
    """
    if language not in LANGUAGES:
        raise ValueError(f"Unsupported language: {language!r}. Use one of {LANGUAGES}")
    return language


class Translator:
    """The words of a report, in its language.

    A sentence is written where it is used, in French and in English. The other
    languages take theirs from :data:`REPORT_STRINGS`, by the English one.
    ``{name}`` stands for a value, given already escaped.
    """

    def __init__(self, language: str):
        self.language = validate_language(language)

    def __call__(self, french: str, english: str, **values: Any) -> str:
        if self.language == "fr":
            text = french
        elif self.language == "en":
            text = english
        else:
            place = REPORT_LANGUAGES.index(self.language)
            text = REPORT_STRINGS[english][place]
        return text.format(**values) if values else text

    def count(
        self,
        n: int,
        french_one: str,
        french_many: str,
        english_one: str,
        english_many: str,
        **values: Any,
    ) -> str:
        """The sentence for one or for several, where ``{n}`` is the number."""
        if n == 1:
            return self(french_one, english_one, n=n, **values)
        return self(french_many, english_many, n=self.number(n), **values)

    def number(self, n: int) -> str:
        """A whole number, its thousands told apart as the language does."""
        mark = {"fr": "\u202f", "en": ",", "ja": ",", "zh": ","}
        return f"{n:,}".replace(",", mark.get(self.language, "."))

    def ui(self, key: str, **values: Any) -> str:
        """A string of :data:`UI_STRINGS`."""
        text = UI_STRINGS[self.language][key]
        return text.format(**values) if values else text


def ui_payload(language: str) -> dict[str, Any]:
    """:data:`UI_STRINGS` in ``language`` and in English.

    Deprecated, removed in linexcel 2.0: use :class:`Translator`.
    """
    from linexcel._deprecated import warn

    warn("ui_payload", "use linexcel.i18n.Translator(language).ui(key)")
    validate_language(language)
    return {name: UI_STRINGS[name] for name in (DEFAULT_LANGUAGE, language)}
