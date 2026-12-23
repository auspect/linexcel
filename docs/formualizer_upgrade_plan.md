# Formualizer : audit et amélioration continue

> Dated engine evidence and candidate-version integration gates. Historical
> test totals, branch instructions and validation exceptions below apply only
> to their recorded intervention. Current work follows
> [local acceptance](manual_validation.md) and the
> [continuous improvement plan](continuous_improvement_plan.md).

## Addendum du 23 décembre 2026 : verrou sur formualizer 0.18.0

La PR Dependabot #222 propose **0.18.0**, publiée le 17 décembre 2026.
`inventory.py --compare 0.18.0` ne trouve aucun nom public Python ajouté ni
retiré. **Le verrou passe à 0.18.0 ; le plancher reste à 0.17.0**, car linexcel
n'appelle aucune API nouvelle.

Sonde sur le moteur natif (classeur écrit par openpyxl, `evaluate_all`), avec
`F1:F3` = `a1`, `a_1`, `b`, `A1:A4` = 1 à 4, `B1:B4` = 10 à 40 et `H1:H4` =
-100, vide, 60, 60. Les renvois sont ceux des
[notes de version amont](https://github.com/PSU3D0/formualizer/releases/tag/v0.18.0) :

| Formule | 0.17.1 | 0.18.0 |
| --- | --- | --- |
| `=LEN("😀")` | `2` | `1` (#783) |
| `=REGEXEXTRACT("ab12","[0-9]+")` | `#NAME?` | `12` (#704) |
| `=TEXT(5,"_(0_)")` | `5` sans espaces | `5` entre deux espaces (#858) |
| `=TEXT(-1234.5,"_(#,##0.00_);(#,##0.00)")` | `-1,234.50` | `(1,234.50)` (#858) |
| `="a_1"<"a1"` | `FALSE` | `TRUE` (#837) |
| `=COUNTIF(F1:F3,">a1")` | `2` | `1` (#837) |
| `=MATCH("a1",F1:F3,1)` | `1` | `#N/A` (#837) |
| `=MATCH("10",A1:A4,1)` | `4` | `#N/A` (#837) |
| `=IRR(H1:H4)` | `0.0759` | `0.1307` (#793) |
| `=EOMONTH(1,-1)` | `0` | `#NUM!` |
| `=ROWS(1/0)` | `1` | `#DIV/0!` (#832) |
| `=UNICHAR(55296)` | `#VALUE!` | `#N/A` (#847) |
| `=DAYS360(59,61)` | `1` | `3` |
| `=SUM(XLOOKUP(2,A1:A4,B1:B4):XLOOKUP(3,A1:A4,B1:B4))` | `#REF!` | `50` (#834) |

`MATCH("a1",F1:F3,1)` vaut `#N/A` parce que la colonne, triée par point de
code, ne l'est pas dans l'ordre d'Excel. L'amont présente ces résultats comme
ceux d'Excel ; ils n'ont pas été vérifiés dans Excel ici. Les valeurs
enregistrées dans un classeur ne changent pas : seules les valeurs calculées
changent. Les onze premières lignes sont fixées par
`test_excel_parity_corrections_of_0_18_0`, en mode natif et par linexcel,
ignoré avant 0.18.0 pour que le canal plancher de `formualizer-compat.yml`
reste vert. Les gains de performance annoncés n'ont pas été mesurés.

## Addendum du 10 décembre 2026 : verrou sur formualizer 0.17.1

`inventory.py --online` donnait **0.17.0** installée et verrouillée, et
**0.17.1** publiée le matin même (05:08 UTC). `inventory.py --compare 0.17.1`
ne trouve aucun nom public ajouté ni retiré. D'après le
[changelog amont](https://github.com/PSU3D0/formualizer/releases/tag/v0.17.1),
c'est une version de durcissement, de performance et de parité Excel, sans
changement d'API publique.

**Le verrou passe à 0.17.1 ; le plancher reste à 0.17.0**, car linexcel
n'appelle aucune API nouvelle.

Sonde sur le moteur natif (classeur écrit par openpyxl, `evaluate_all`) :

| Formule | 0.17.0 | 0.17.1 |
| --- | --- | --- |
| `=TEXTJOIN(",",,"a","","b")` | `a,,b` | `a,b` (#764) |
| `=TEXTJOIN(",",A9,"a","","b")`, `A9` vide | `a,,b` | `a,,b` |
| `=EDATE(DATE(9999,12,1),1)` | `2958466` | `#NUM!` (#731) |
| `=EOMONTH(DATE(9999,12,1),1)` | `2958496` | `#NUM!` (#731) |
| `=EDATE(DATE(1900,1,15),-1)` | `-16` | `#NUM!` (#731) |
| `="x"&1E-19` | `x0.0000000000000000001` | `x1E-19` (#732) |
| `="x"&1E-18` | `x0.000000000000000001` | `x0.000000000000000001` |
| `=ROWS(C:C&REPT("x",300))` | `1048576` | `1` (#679, #767) |

La dernière ligne suit le budget `materialized_array_text_bytes` (256 Mio par
défaut) : la copie dense d'un résultat texte de colonne entière qui le dépasse
vaut `#NUM!`, et `ROWS` de cette erreur vaut 1. La relecture indépendante a
reproduit deux autres changements annoncés : les noms définis importés de la
forme `S!$A$1:S!$A$3`, ou appelant `COUNTIF` ou `TRANSPOSE`, donnaient `#NAME?`
et s'évaluent (#692) ; `LEN(REPT("😀",16384))` valait 32768 et vaut `#VALUE!`,
la limite de 32 767 caractères comptant les unités UTF-16 (#735). Aucun contrat
ne les fixe. L'amont présente ces résultats comme ceux d'Excel ; ils n'ont pas
été vérifiés dans Excel ici. Les sept premières lignes sont fixées par
`test_excel_parity_corrections_of_0_17_1`, ignoré avant 0.17.1 pour que le canal
plancher de `formualizer-compat.yml` reste vert. Les gains de performance
annoncés (chargement des formules matricielles, références `[#This Row]` de
tableaux) n'ont pas été mesurés sur les classeurs de linexcel.

Validation sur 0.17.1 (Windows, Python 3.14) : contrats et
`test_batch_source_regions.py`, 87 réussis ; suite complète hors IA, tests
navigateur compris, **6399 réussis, 19 ignorés, 0 échec**, lancée avant
l'ajout de ce contrat ; contrats seuls ensuite, 0.17.1 et plancher 0.17.0.

Constat de la relecture, présent sur 0.17.0 comme sur 0.17.1, non traité ici :
la trace des dépendants depuis une entrée d'un tableau ne rejoint ni une colonne
calculée `Data[[#This Row],[Key]]*2+1` ni `SUM(Data[Calc])`, alors que la trace
des antécédents depuis la colonne calculée rejoint l'entrée.

## Addendum du 8 décembre 2026 : plancher et verrou sur formualizer 0.17.0

La PR Dependabot #182 (`deps: bump formualizer from 0.14.0 to 0.17.0`) a
échoué en CI sur **28 tests** (reproduits localement par sonde sur 0.10.1,
0.14.0 et 0.17.0). L'analyse des changelogs amont (`0.15.0` à `0.17.0`) et des
bindings publics (`inventory.py --compare 0.17.0`) montre qu'aucune API utilisée
par linexcel n'a été retirée (seul `set_values_batch` est déprécié au profit de
`set_values` / `set_cells`) et que les 28 échecs reflètent tous des **gains de
parité Excel** :

1. **Plages inversées (`#599`, `#650`)** : `=SUM(A7:$A$5)`, `=SUM(B5:A7)`,
   `=SUM(B:A)` et `=SUM(7:5)` s'évaluent nativement et leurs bornes sont
   normalisées par axe (`A7:$A$5` → `A$5:$A7`).
2. **Intersection de plages (` `, `#655`)** : `=SUM(A1:A3 A2:A3)` s'évalue
   nativement (`5.0` ; plages disjointes → `#NULL!`) au lieu de renvoyer `NImpl`.
3. **Calcul itératif initialisé sur les caches (`#653`)** : le moteur démarre
   les cycles à partir des valeurs `<v>` enregistrées dans le classeur (et non
   toujours à `0`), ce qui permet la convergence dans la limite déclarée lorsque
   le cache est déjà proche du point fixe.
4. **Tableaux CSE historiques vs tableaux dynamiques (`#597`)** : les formules
   `<f t="array" ref="...">` sans métadonnées `XLDAPR` (`cm` / `xl/metadata.xml`)
   s'évaluent désormais dans leur emprise fixe (sans débordement dynamique ni
   `ANCHORARRAY`), tandis que les vrais tableaux dynamiques Excel (`XLDAPR`)
   débordent nativement même avec leurs enfants en cache.
5. **Critères texte dans les familles `COUNTIF` copiées** : le défaut `0.14.0`
   consigné ci-dessous (`_` et `%` traités comme jokers) est corrigé ; les 4
   cas passent sans exception de version.

### Relèvement du plancher et simplifications livrées

Le plancher déclaré dans `pyproject.toml` passe de `>=0.10.1` à **`>=0.17.0`**,
aligné sur le verrou `0.17.0`. Ce plancher permet d'utiliser `Workbook.set_cells`
et de retirer les contournements Python devenus obsolètes (vérifiés par sondes
différentielles sur 0.17.0) :

- **`src/linexcel/excel_compat.py`** (réduit de 549 à ~220 lignes) : retrait des
  7 callbacks Python (`DATE`, `DAY`, `MONTH`, `YEAR`, `SUMPRODUCT`,
  `LINEXCEL.COMPAT.CONCAT`, `LINEXCEL.COMPAT.COMPARE`) et de la réécriture AST
  globale (`rewrite_formula`), désormais natifs avec `set_temporal_egress("serial")`.
  Seules subsistent la qualification des noms à portée feuille pour la feuille
  scratch (`qualify_sheet_scoped_names`, y compris opérateur `#`, appels `Call`
  et fonctions `LAMBDA` locales) et la façade `CompatibleWorkbook`.
- **`src/linexcel/lazy.py`** : remplacement du chargement par colonnes
  `set_values_batch` (`INPUT_CHUNK_ROWS = 10_000`, contournement de F19) par des
  lots creux `Workbook.set_cells` (`INPUT_BATCH_CELLS = 50_000`, mesuré linéaire
  à ~0,12 µs/cellule à 250 000 lignes) et coercition `float` des entiers hors
  `±2^53` (rejetés par `formualizer 0.16+` avec `ValueError`).
- **`src/linexcel/engine.py`** :
  - correction d'un défaut latent de configuration : ne régler
    `iterate_max_iterations` / `iterate_max_change` que lorsque `iterate` est
    actif, car leur affectation rebascule silencieusement `cycle_policy` de
    `"error"` à `"iterate"` ;
  - suppression des deux réécritures ZIP complètes (`_without_array_result_caches`
    et `_without_chartsheets`), remplacées par des lectures XML directes
    (`_read_array_regions` distinguant `XLDAPR` des CSE historiques selon la
    relation `sheetMetadata` et la valeur par défaut `fDynamic="0"`, et
    `_chartsheet_names`) ;
  - retrait du pont `NORMDIST` (natif 4 arguments) et du bloc numérique serial-60
    dans `_restore_empty_text_inputs` (restreint aux chaînes vides/blancs avec
    décodage ST_Xstring `_x000A_` et exclusion des enfants de tableaux) ;
  - expansion en point fixe dans `_evaluate_targets` des noms définis par
    formule (`NameResolutionKind.Formula`) et des ancres de tableaux dynamiques,
    avec propagation explicite de `trace_incomplete` pour les plages ouvertes ou
    hors budget.

### Limites de formualizer 0.17.0 conservées explicitement

Les sondes sur 0.17.0 confirment la nécessité de conserver les garde-fous
suivants :

- **`NORMSDIST`** : accepte encore un argument surnuméraire (`=NORMSDIST(1,2)`
  renvoie `0,8413...`) ; la surcharge d'arité unique est conservée.
- **Chaînes vides/blancs `inlineStr`** sans `xml:space="preserve"` (émises par
  `openpyxl`) : encore tronquées au chargement natif ; `_restore_empty_text_inputs`
  est conservé pour les textes vides ou à blancs en bordure.
- **Références structurées de tableaux (`structured_refs.py`)** :
  `INDEX(Table[#Headers],1,1)`, `INDEX(Table[#All],1,1)` (`#REF!`) et le nom de
  table nu `SUM(Table)` (`#NAME?`) restent non pris en charge nativement.
- **Plages 3D (`_expand_3d_aggregates`)** : évaluées nativement, mais `trace()`
  et `precedents()` renvoient `Unsupported` sans nœuds sources, ce qui casserait
  `--target`.
- **Visibilité `SUBTOTAL`/`AGGREGATE` (`visibility.py`)** : `AutoFilter` n'est
  pas distingué sur `SUBTOTAL(9)` et aucune API Python `set_row_hidden`
  n'existe pour la voie indexée `lazy.py`.
- **Intersection implicite (`implicit_intersection.py`)** : corrigée sur
  `from_bytes`, encore requise sur la construction en mémoire `set_formula`
  (`linexcel serve`).
- **Références de position (F01)** : `ROWS(D1:D10)` en `D1` et `COLUMNS(A1:G1)`
  en `G1` renvoient encore `#CIRC!` (alors que `ROW(A1)` et
  `ADDRESS(ROW(E1),COLUMN(E1))` fonctionnent).
- **Noms définis omis à l'import (`name_import_diagnostics`)** : les noms
  enveloppant une référence de table, un `SUBTOTAL`, `FORMULATEXT` ou une plage
  3D restent ignorés par l'importeur natif.

### Vérification locale (8 décembre 2026)

- **Gates CI (`uv run python scripts/check.py`)** : 8/8 verts (`ruff`, `format`,
  `ty`, `viewer-captures`, `app-captures`, `frontend`, `lineage` avec 663 089
  vérifications / 0 violation, `lineage-mutants` avec 6/6 mutants détectés).
- **Suite déterministe (`pytest -m "not ai"` avec dépréciations `formualizer`
  et `linexcel` en erreur)** : 5 783 réussis, 68 ignorés, 0 échec ; puis 73/73
  sur les régressions ajoutées après revue de code indépendante.
- **Suite navigateur (`test_viewer*.py`, `test_app*.py`,
  `test_ui_navigation_polish.py`)** : 715 réussis, 1 ignoré, 0 échec.
- **Acceptation manuelle (`validate_manual.py --workbook both --no-ai`)** :
  `sales` et `stress` verts sur les 9 langues et les captures de feuilles
  (4/4 `sales`, 9/10 `stress` + `Empty Sheet` exemptée) ; étapes IA
  (`documentation`, `vision`) explicitement ignorées (`--no-ai`, aucune
  couverture IA revendiquée). Audit visuel indépendant validé (`PASS`) en
  bureau (`1440×900`) et mobile (`390×844`).

## Addendum du 13 novembre 2026 : revue des dépendances et critères copiés

L'inventaire en ligne confirme que la version installée, le verrou et la
dernière version stable PyPI sont tous **0.14.0**. La comparaison des bindings
0.14.0 avec cette même version ne révèle aucun ajout ni retrait. Aucune API
nouvelle n'est appelée pendant cette maintenance des dépendances : le
plancher déclaré reste `>=0.10.1`.

Avant l'ajout du cas ci-dessous, les deux fichiers de contrats du moteur
passent leurs **47 tests** avec 0.14.0. Sur le plancher 0.10.1, ils donnent
**9 succès et 38 tests ignorés** par leurs gardes de version explicites.
Ce dernier résultat couvre les contrats applicables au plancher, pas les
corrections des versions suivantes.

La section `Unreleased` du
[changelog amont](https://github.com/PSU3D0/formualizer/blob/main/CHANGELOG.md)
annonce cependant une correction des critères texte dans les familles de
formules copiées. Une sonde synthétique reproduit le défaut sous **0.14.0**,
avec le chargement natif comme avec `_open_workbook` de linexcel :

- A1:A40 répète dix fois les quatre textes `a_c`, `abc`, `50%` et `50x`.
- C1:C40 alterne les critères littéraux `a_c` et `50%`.
- D1:D40 contient `=COUNTIF($A$1:$A$40,C1)` recopiée vers le bas.

Chaque résultat attendu est **10**. Dans cette famille copiée, les quarante
résultats observés sont **20** : `_` et `%` sont interprétés comme des
jokers par ce chemin de calcul. Les contrats existants sur les critères
littéraux isolés passent ; ils ne couvrent donc pas ce défaut de famille.
Cette sonde a **échoué**, elle n'a pas été ignorée. La sonde de débordement
enregistré (`SEQUENCE(3)` puis `SUM(A1#)`) donne toujours 1, 2, 3 et 6 dans
les deux modes.

Le contrat `test_copied_countif_families_keep_sql_like_characters_literal`
vérifie maintenant les deux critères dans les deux modes. Ses quatre cas
ont une attente d'échec stricte pour la version **0.14.0 uniquement**, dont
le défaut a été observé. Les versions antérieures à 0.11.1 sont ignorées,
comme dans le contrat des critères isolés. Une nouvelle version publiée
devra satisfaire l'attente correcte de 10 sans cette exception ; le défaut
n'est pas présumé pour les versions non sondées.

La maintenance conserve la release publiée 0.14.0 et consigne ce défaut
amont ; elle n'installe pas la branche non publiée et n'ajoute pas de
correction sémantique Python.

## Addendum du 10 novembre 2026 : verrou sur formualizer 0.14.0

Le skill `.agents/skills/formualizer/` a comparé le verrou (0.13.0) à la
dernière version publiée (0.14.0). Avec `inventory.py --compare 0.14.0`, la
0.14.0 n'enlève aucune API publique. Elle ajoute les familles `Recalc*`
(recalcul par étapes, annulable), `Source*` (preuves de dépendance et
politique de calcul des sources) ainsi que `Workbook.recalc`,
`evaluate_async` et `pending_cells_in_rect`. linexcel n'en utilise encore
aucune.

Une sonde sur un classeur enregistré avec un tableau dynamique
(`SEQUENCE(3)` en A1:A3, `SUM(A1#)` en C1) a réfuté un commentaire de
`values.py`. En 0.13.0, `evaluate_all` relit `#SPILL!` en A1 et `#REF!` en C1,
car les membres mis en cache bloquent l'ancre. En 0.14.0, le recalcul donne
1, 2, 3 et 6. Le test `test_saved_dynamic_spill_recalculates`, ignoré
avant 0.14.0, fixe ce comportement. `Spill` reste parmi les erreurs non
calculées : un `#SPILL!` restant conserve la valeur du fichier.

Avant la mise à jour du verrou, les contrats de la CI de compatibilité
passaient sous 0.14.0 en environnement superposé (2 359 tests). Le plancher
déclaré reste `>=0.10.1`, car aucune API nouvelle n'est appelée. Les
résultats de la suite complète sur le verrou 0.14.0 figurent dans la PR qui
le met à jour.

## Addendum du 7 octobre 2026 : CI sur formualizer 0.11.0

Le workflow de veille a résolu formualizer 0.11.0, publié sous le tag amont
[`v0.11.0`](https://github.com/PSU3D0/formualizer/blob/v0.11.0/CHANGELOG.md).
L'index de recherche ne montrait pas encore cette version. Le changelog tagué,
les stubs Python du même tag et son guide CLI servent de sources :
[stubs Python 0.11.0](https://github.com/PSU3D0/formualizer/blob/v0.11.0/bindings/python/formualizer/formualizer_py.pyi),
[guide CLI 0.11.0](https://github.com/PSU3D0/formualizer/blob/v0.11.0/docs/cli.md).

### État de la CI de PR #113

Le [run 37619156812](https://github.com/auspect/linexcel/actions/runs/37619156812)
a réussi tous les jobs, dont les tests Linux/Windows et navigateur, après le
rebase sur linexcel 1.13.0. Le premier run
[plancher/verrou 37619156894](https://github.com/auspect/linexcel/actions/runs/37619156894)
a passé les 236 tests sur chacun de ces deux canaux. Son job « dernière version »
sur 0.11.0 a révélé
116 échecs et 120 succès, en raison de collisions entre les nouveaux noms
statistiques natifs et les alias linexcel.

Le correctif conserve `NORMDIST` natif après vérification de ses contrats.
`NORMSDIST` garde son bridge : le natif 0.11.0 accepte à tort un argument
supplémentaire. L'enregistrement autorise explicitement cette surcharge ;
les erreurs inattendues restent visibles. Les contrats couvrent les arités,
coercitions, tableaux, erreurs, gardes et recalculs après modification d'entrée.

Les probes ont aussi confirmé les limites du parseur au chargement. Les
formules rejetées pour leur hauteur, imbrication ou budget de taille sont
isolées avant l'import. Les autres cellules restent calculables et les
formules isolées conservent leur cache lorsqu'il existe. Cette admission
dépend du refus réel du parseur : une chaîne de 700 termes continue donc
à être calculée avec 0.10.1. La matrice hebdomadaire couvre désormais les
contrats des alias et les limites natives dans des sous-processus.

La garde vérifie nativement les formules de plus de 64 caractères avant
l'import, en plus du contrôle lexical contre les conversions dangereuses.
Cette protection ajoute du travail de parsing. Son coût sur les grandes
familles de formules reste à mesurer dans le lot de performances ; aucun
gain de vitesse de linexcel n'est revendiqué dans cette release.

Les résultats de 1 453 tests locaux et 99 tests navigateur consignés plus bas
datent de l'arbre avant le rebase sur linexcel 1.13.0. Ils restent un relevé
historique, pas une validation de 0.11.0. Après correction, le
[run de compatibilité 37622130087](https://github.com/auspect/linexcel/actions/runs/37622130087)
passe **295 tests sur chacun des trois canaux**. La suite complète isolée
sans navigateur avec 0.11.0 passe **1 369 tests**, avec **13 ignorés**.

### Capacités 0.11.0 et priorités d'intégration

| Capacité amont | Situation linexcel | Prochaine action |
| --- | --- | --- |
| Parseur borné : hauteur AST par défaut de 256, source de 65 536 octets, 16 384 tokens, 8 192 nœuds et 72 cadres Pratt | La garde reconnaît les refus de complexité natifs avant import et conserve son plafond contre les conversions profondes. Les stubs Python 0.11.0 n'exposent pas `ParserLimits`. | **P0 livré.** Couvrir les limites dans la veille ; ne pas augmenter les budgets sans API publiée et preuves de sûreté. |
| Fonctions natives Excel 2007, dont `NORMSDIST`, `NORMDIST`, `NORMSINV`, `TDIST` et les fonctions historiques de lois | Le natif `NORMDIST` remplace son bridge ; `NORMSDIST` garde la validation d'arité linexcel. | **P0 livré.** Étendre les oracles statistiques indépendants avant de retirer d'autres adaptations. |
| Opérateur `^` désormais associatif à gauche; `AND`, `OR` et `XOR` évaluent tous leurs arguments et propagent la première erreur selon l'ordre source | Ce sont des changements sémantiques visibles. `2^3^2` vaut maintenant 64; `AND(FALSE,1/0)` renvoie `#DIV/0!`. | **P1.** Ajouter ces cas aux contrats versionnés et comparer les résultats à Excel avant de traiter un écart comme une régression ou une adaptation linexcel. |
| `IF` applique les conditions tableaux élément par élément; tableaux CSE historiques, références de débordement `A1#` et `_xlfn.ANCHORARRAY(A1)` | L'analyse sait lire les formules et les cellules de dépendance, mais ces nouveaux résultats de tableaux et références de débordement n'ont pas encore de contrat linexcel dédié. | **P1.** Ajouter de petites fixtures pour la valeur de l'ancre, les enfants de débordement, la trace ciblée et les gardes d'erreurs. Vérifier séparément le calcul mutable et le recalcul XLSX source. |
| API Python `recalculate_xlsx_file`/`recalculate_xlsx_bytes`, avec conservation des parties XLSX, contrôle des caches, horloge et graine déterministes | Linexcel analyse les classeurs sans publier un fichier recalculé. Le recalcul amont refuse le classeur complet hors de son sous-ensemble pris en charge. | **P2.** Évaluer un export séparé sur une copie, avec les refus testés et des options de temps/graine explicites. Ne pas l'insérer dans le chemin d'analyse. |
| Rapports de recalcul avec raisons d'erreur, liste complète des fonctions inconnues et tolérance de cache d'une unité au 15e chiffre significatif | Ces règles concernent la nouvelle API de recalcul XLSX; elles ne changent pas automatiquement `Workbook.evaluate_cell` ni la comparaison de cache linexcel. | **P2.** Comparer les reçus Python au rapport de provenance linexcel sur un corpus synthétique avant d'aligner les statuts de cache ou les diagnostics. |

Audit du 6 octobre 2026. Périmètre : passage de 0.9.3 à 0.10.1,
analyse complète, calcul ciblé et exploration des grands classeurs.

## Décision

Adopter les résultats natifs corrects de 0.10.1 et conserver les secours pour
les pannes effectivement rencontrées. Un `#REF!` calculé est une erreur Excel
avec une provenance moteur. Il ne doit pas être transformé en valeur inconnue
ou remplacé par un ancien cache uniquement pour satisfaire un ancien test.

L'intégration possède déjà plusieurs fonctions utiles : évaluation ciblée,
trace bornée des dépendances, import parcimonieux pour les grands fichiers,
écritures groupées des entrées, sorties temporelles en nombres sériels,
probes sémantiques et isolation du moteur. Les prochaines améliorations
doivent prolonger ces mécanismes.

## Échec Dependabot vérifié

La [PR #112](https://github.com/auspect/linexcel/pull/112) met à jour uniquement
le verrou de 0.9.3 vers 0.10.1. La branche locale `codex/formualizer-0.10`
déclare aussi le minimum `formualizer>=0.10.1`.

Le [run CI 37340805701](https://github.com/auspect/linexcel/actions/runs/37340805701)
échoue dans les quatre jobs de tests Linux/Windows. Lint, typage et navigateur
réussissent. Le job Linux/Python 3.13 rapporte 13 échecs, 1335 succès et 18
tests ignorés. La reproduction locale initiale sous Python 3.14 rapporte les
mêmes 13 échecs, 1329 succès et 18 tests ignorés.

Les échecs se répartissent en trois catégories :

| Cause | Conséquence | Correction attendue |
| --- | --- | --- |
| Références de feuille manquante traitées par le moteur | Les tests attendent encore une quarantaine, un secours ou une absence de valeur | Vérifier `#REF!`, le résultat des gardes et la provenance moteur ; injecter une panne pour tester les vrais chemins de secours |
| Formules rendues avec des espaces | Un test de récupération confond le texte rendu et la formule équivalente | Comparer la formule des fixtures sans perdre ses références ; conserver un test effectif de récupération |
| Plans de calcul compressés | Le nombre de couches ne détecte plus certaines longues chaînes | Mesurer les dépendances de la trace avec un parcours borné |

Le test de garde imbriquée est particulièrement utile :
`IFERROR(SUM(IFERROR(NOSHEET!A1,0)),1)` doit produire **0**. Son ancienne
attente, **1**, documentait une limite du secours de linexcel. La nouvelle
valeur native corrige cette limite.

## Nouveautés utiles et décisions d'intégration

Le [changelog amont](https://github.com/PSU3D0/formualizer/blob/main/CHANGELOG.md)
et les [releases](https://github.com/PSU3D0/formualizer/releases) décrivent la
nouvelle autorité de dépendances par régions et les familles de formules.
Cela change la façon d'interpréter les plans, même lorsque les méthodes Python
gardent leurs noms. Les gains publiés par l'amont ne mesurent pas linexcel.

| Possibilité | Situation de linexcel | Prochaine preuve nécessaire |
| --- | --- | --- |
| Familles natives et calcul par blocs | Le moteur est utilisé ; les callbacks et réécritures Python peuvent réduire les chemins natifs disponibles | Profiler un classeur à formules copiées, avec et sans adaptations, après vérification des valeurs et types |
| Gardes d'erreurs et tableaux | Les anciens tests privilégient parfois le secours | Contrats natifs et intégration sur erreurs, tableaux et dépendants |
| Recalcul incrémental | Les tâches interactives reconstruisent leur moteur pour une fermeture choisie | Prototype de session persistante par projet/révision, borné en mémoire, avec isolation et invalidation explicites |
| Écritures groupées | Les entrées littérales sont groupées ; la préparation des étapes écrit encore cellule par cellule | Comparer préparation, calcul et lecture des étapes ; conserver marqueurs, erreurs et règles sur les volatiles |
| Fonctions financières et critères | Des corrections amont peuvent modifier des valeurs auparavant acceptées | Ajouter des fixtures oraculées pour amortissement, tests statistiques et critères échappés selon les usages réels |
| Horloge et hasard contrôlables | La provenance signale déjà les snapshots volatiles | Exposer un contexte de calcul reproductible seulement avec une sémantique claire et le même contexte pour les étapes |
| SheetPort | L'application explore la lignée plutôt qu'un contrat d'entrées/sorties | Tester un cas métier de scénarios typés avant d'ajouter une API publique |

Les stubs Python installés exposent les setters groupés, `trace`,
`inspect_cell`, `evaluate_cells` et les contrôles temporels. Ils n'exposent pas
un itérateur public de formules clairsemées. Une migration vers une telle API
ne peut donc pas être promise sur la seule base des régions internes Rust.

Le wrapper `CompatibleWorkbook.set_formulas_batch` n'a actuellement aucun
appelant. Le setter natif rejette `None`, alors que le wrapper l'utilise pour
préserver les trous. Remplacer ce wrapper seul ne procure donc pas de gain
mesuré et ne constitue pas une optimisation livrée.

Une comparaison locale supplémentaire utilise des entrées numériques sérielles
explicites et une sortie native `serial`, sans les callbacks ni les réécritures
de linexcel. Elle passe 26 des 40 cas, contre 40/40 avec l'intégration. Ce sont
deux configurations de diagnostic, pas deux versions du moteur. Les écarts
concernent des références à du texte contenant un espace, des noms constants
importés et les anciens noms des lois normales. Le chargement peut transformer
le texte en blanc ; ces écarts ne prouvent donc pas seuls une erreur de
comparaison. La suppression d'une adaptation doit tester séparément le
chargement, l'opérateur et la sortie.

Les probes posant directement `10` et `" "` confirment cette différence
d'import : le natif calcule correctement la comparaison et sa garde.
Les 15 formules de comparaison déjà couvertes dans `test_typed_operators`
produisent aussi les mêmes résultats en natif et avec la réécriture. Réduire
`LINEXCEL.COMPAT.COMPARE` devient donc le premier candidat d'optimisation,
après extension de l'oracle aux plages, tableaux, dates et textes Unicode.
Les sorties des tableaux doivent être lues dans leurs cellules de débordement,
car `evaluate_cell` renvoie seulement leur premier élément.

Les adaptations de dates restent nécessaires dans les cas testés :
`DATE(1900,2,29)` produit nativement 61 dans le système 1900 au lieu de 60,
`DAY(60)` produit 28 au lieu de 29, et une date au-delà de l'an 9999 est
acceptée au lieu de rendre `#NUM!`. Les cas de dates sous forme de texte et
de tableaux exigent aussi une validation séparée. Aucun callback de dates
ni d'opérateurs n'a été supprimé dans cette intervention.

## Lots prioritaires

| Priorité | Lot | Critère de livraison |
| --- | --- | --- |
| P0 | Migration 0.10.1 | Suite existante verte ; secours testés par panne injectée ; résultats natifs corrects conservés ; longues chaînes ciblées encore signalées |
| P0 | Contrats et veille CI | Tester version minimale, version verrouillée et dernière stable ; publier version et JUnit ; toute erreur échoue explicitement |
| P1 | Réduire les adaptations Python devenues inutiles | Oracle indépendant pour chaque opérateur/fonction, pour les deux époques, avec erreurs, blancs, textes, tableaux et noms ; ne retirer que l'adaptation prouvée inutile |
| P1 | Préparer les étapes par lots | Mesure avant/après sur petits et grands lots ; mêmes valeurs, types, provenance et échecs ; aucune valeur d'une tentative précédente réutilisée |
| P1 | Comparer les performances de linexcel | Même corpus généré, mêmes budgets et environnement ; temps import/calcul/trace/étapes/export, pic mémoire, couverture et valeurs |
| P2 | Sessions incrémentales interactives | Invalidations après modification d'entrée, formule, structure ou référence externe ; isolation entre projets ; eviction et annulation testées |
| P2 | Contexte reproductible et scénarios SheetPort | Cas utilisateur explicite ; horloge/seed enregistrées ; contrat de types et provenance visible |

Les garde-fous sur la profondeur des formules restent nécessaires. Les
changements du parseur ne suffisent pas à prouver que tous les chemins de
conversion, d'évaluation ou de destruction d'AST sont sûrs.

## À chaque release

1. Lire les notes de la version publiée et les différences depuis la version
   verrouillée. Distinguer les capacités Python publiées des API Rust ou de la
   branche amont non publiée.
2. Exécuter les contrats sur la borne minimale, le verrou et la dernière
   stable. Pour une erreur, produire une petite fixture sans données privées.
3. Comparer les résultats natifs aux oracles et aux adaptations. Une
   correction amont doit pouvoir retirer un secours devenu inutile.
4. Profiler les familles copiées, chaînes, lookups, agrégats conditionnels,
   tableaux dynamiques et classeurs clairsemés. Vérifier les valeurs avant de
   comparer les temps ; exclure un résultat incorrect des gains revendiqués.
5. Choisir un lot utile, avec preuve et borne de coût. Mettre à jour le
   changelog, les limitations et cette matrice, puis lancer les contrôles de
   livraison applicables.

Le workflow récurrent proposé s'active après publication sur la branche par
défaut. Il détecte les incompatibilités ; l'examen des nouveautés et le choix
des améliorations restent une tâche explicite. Il ne fusionne pas les mises
à jour et ne crée pas de messages externes.

Sa sélection exerce les valeurs, dates, calculs ciblés, compatibilités Excel et
calculs sur grands fichiers, ainsi que des contrats financiers/statistiques,
les gardes sur tableaux, les critères échappés et les lecteurs de débordement.
Le rapport d'API capture aussi les membres publics de `Workbook`, `Sheet`,
`EvaluationConfig` et `TraceGraph`, pour repérer les capacités à étudier après
une release. Ces listes ne certifient pas leur sémantique.

## Validation de cette intervention

L'utilisateur a demandé de sauter les contrôles IA pour cette intervention.
La documentation IA, les descriptions d'images et la revue visuelle par IA
sont donc exclues. Les tests de calcul, lint, typage, navigateur et les
captures locales restent dans le périmètre. `validate_manual.py --no-ai
--no-vision` marque volontairement son manifeste `incomplete` et retourne 1 ;
ce statut ne doit pas être présenté comme une acceptation IA complète.

Les preuves locales restent dans `validation_screenshots/`, ignoré par Git.
Les classeurs privés et leurs rapports ne doivent pas être ajoutés au dépôt.

Les deux classeurs générés ont été analysés et recalculés via LibreOffice,
avec 3 captures pour `sales` et 9 pour `stress`. Le manifeste final conserve
le statut `incomplete` attendu sans IA. Le classeur de stress conserve ses
limites explicites : liens externes absents, références non résolues,
itération non convergente et divergences entre moteur et caches LibreOffice.
Les fonctions modernes que LibreOffice conserve en `#NAME?` ne constituent
pas un oracle indépendant utilisable dans ce run.

Le relevé local complet de **1 453 succès et 12 tests ignorés**, les **99 tests
navigateur**, les 37 tests ciblés et les deux distributions construites
proviennent de l'arbre avant le rebase sur linexcel 1.13.0. Le manifeste local
de ce run garde le statut `incomplete` demandé, puisqu'il omet les contrôles IA.
Ces nombres et artefacts décrivent cet arbre; ils ne valident pas 0.11.0.

Depuis, le workflow a tourné dans GitHub : le job navigateur passe dans le
[run PR #113](https://github.com/auspect/linexcel/actions/runs/37619156812),
et les versions plancher/verrou passent **236 tests** dans le
[run 37619156894](https://github.com/auspect/linexcel/actions/runs/37619156894).
Le premier job latest sur formualizer 0.11.0 a rapporté **116 échecs et 120 succès** à
cause des collisions entre fonctions statistiques natives et alias linexcel.
Les correctifs décrits dans l'addendum répondent à ces collisions et aux
limites de complexité du parseur. La sélection finale de **27 tests** de garde
et de robustesse passe sur **0.10.1 et 0.11.0**. Ruff, formatage et typage
passent aussi. Le run de compatibilité post-correctif passe **295 tests par
canal** ; la suite complète isolée 0.11.0 sans navigateur passe **1 369 tests**,
avec **13 ignorés**. La validation manuelle finale du 7 octobre termine les
deux analyses, sans erreur technique, avec **12 captures** et le statut
`incomplete` attendu sans IA. La revue indépendante confirme la fermeture
des contournements du parseur et signale le coût de préflight à mesurer.
Les résultats GitHub de la branche publiée sont consultables
dans les [contrôles de la PR #113](https://github.com/auspect/linexcel/pull/113/checks).
Le tag de release reste conditionné à leur réussite.
