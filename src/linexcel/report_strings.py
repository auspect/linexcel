"""Sentences of the report in the languages that its code does not write them in.

Each is found by its English, as ``report_table``, ``report_cells`` and
``viewer`` spell it: ``tests/test_report_languages.py`` fails when one of them
has no line here, or when a line is no longer asked for. Like the strings of
``linexcel.i18n``, they were produced with AI assistance and have not been
reviewed by native speakers. Corrections are welcome.
"""

from __future__ import annotations

REPORT_LANGUAGES = ("es", "de", "it", "pt", "nl", "ja", "zh")

_LINES = """
Differs from the cache
Difiere de la caché
Weicht vom Cache ab
Diverso dalla cache
Difere da cache
Wijkt af van de cache
キャッシュと異なる
与缓存不同

Cannot be calculated
No se puede calcular
Nicht berechenbar
Non calcolabile
Não pode ser calculado
Niet te berekenen
計算不可
无法计算

No saved value
Sin valor guardado
Kein gespeicherter Wert
Nessun valore salvato
Sem valor guardado
Geen opgeslagen waarde
保存値なし
无保存值

Not calculated
No calculado
Nicht berechnet
Non calcolato
Não calculado
Niet berekend
未計算
未计算

Volatile formula · not compared
Fórmula volátil · no comparada
Volatile Formel · nicht verglichen
Formula volatile · non confrontata
Fórmula volátil · não comparada
Volatiele formule · niet vergeleken
揮発性の数式・比較なし
易失性公式 · 未比较

Matches the cache
Coincide con la caché
Stimmt mit dem Cache überein
Uguale alla cache
Igual à cache
Komt overeen met de cache
キャッシュと一致
与缓存一致

Typed value
Valor introducido
Eingegebener Wert
Valore immesso
Valor introduzido
Ingevoerde waarde
入力値
输入的值

Range or name
Rango o nombre
Bereich oder Name
Intervallo o nome
Intervalo ou nome
Bereik of naam
範囲または名前
区域或名称

Calculated from the values Excel kept of {books}, not supplied.
Calculada con los valores que Excel conservó de {books}, no proporcionado.
Berechnet aus den Werten, die Excel von {books} behalten hat; nicht bereitgestellt.
Calcolata con i valori che Excel ha conservato di {books}, non fornito.
Calculada com os valores que o Excel guardou de {books}, não fornecido.
Berekend met de waarden die Excel van {books} heeft bewaard; niet meegeleverd.
Excel が保持していた {books} の値から計算（ファイルは未提供）。
根据 Excel 保留的 {books} 的值计算，该文件未提供。

{n} of {total} cells differs from the saved result
{n} de {total} celdas difiere del resultado guardado
{n} von {total} Zellen weicht vom gespeicherten Ergebnis ab
{n} cella su {total} differisce dal risultato salvato
{n} de {total} células difere do resultado guardado
{n} van {total} cellen wijkt af van het opgeslagen resultaat
{total} セル中 {n} セルが保存済みの結果と異なります
{total} 个单元格中有 {n} 个与保存的结果不同

{n} of {total} cells differ from the saved result
{n} de {total} celdas difieren del resultado guardado
{n} von {total} Zellen weichen vom gespeicherten Ergebnis ab
{n} celle su {total} differiscono dal risultato salvato
{n} de {total} células diferem do resultado guardado
{n} van {total} cellen wijken af van het opgeslagen resultaat
{total} セル中 {n} セルが保存済みの結果と異なります
{total} 个单元格中有 {n} 个与保存的结果不同

Not comparable: {n}, the verdict says why.
Sin comparación posible: {n}; el veredicto dice por qué.
Nicht vergleichbar: {n}; das Ergebnis der Prüfung sagt, warum.
Non confrontabili: {n}; il verdetto dice perché.
Sem comparação possível: {n}; o veredito diz porquê.
Niet te vergelijken: {n}; het oordeel zegt waarom.
比較できないセル：{n}。理由は判定に示します。
无法比较：{n}，原因见判定。

Unreadable
Ilegible
Nicht lesbar
Illeggibile
Ilegível
Onleesbaar
読み取り不可
无法读取

Not saved
No guardado
Nicht gespeichert
Non salvato
Não guardado
Niet opgeslagen
未保存
未保存

Unavailable
No disponible
Nicht verfügbar
Non disponibile
Indisponível
Niet beschikbaar
利用不可
不可用

{names} and {n} more
{names} y {n} más
{names} und {n} weitere
{names} e altri {n}
{names} e mais {n}
{names} en nog {n}
{names} ほか {n} 件
{names} 等另外 {n} 个

and {n} more cell read
y {n} celda leída más
und {n} weitere gelesene Zelle
e un’altra cella letta ({n})
e mais {n} célula lida
en nog {n} gelezen cel
ほかに {n} セルを参照
另外读取 {n} 个单元格

and {n} more cells read
y {n} celdas leídas más
und {n} weitere gelesene Zellen
e altre {n} celle lette
e mais {n} células lidas
en nog {n} gelezen cellen
ほかに {n} セルを参照
另外读取 {n} 个单元格

Only the cells calculated in Linexcel are compared; the rest of the workbook was not checked.
Solo se comparan las celdas calculadas en Linexcel; el resto del libro no se ha comprobado.
Nur die in Linexcel berechneten Zellen werden verglichen; der Rest der Mappe wurde nicht geprüft.
Sono confrontate solo le celle calcolate in Linexcel; il resto della cartella non è stato controllato.
Só são comparadas as células calculadas no Linexcel; o resto do livro não foi verificado.
Alleen de in Linexcel berekende cellen worden vergeleken; de rest van de werkmap is niet gecontroleerd.
Linexcel で計算したセルだけを比較しています。ブックの残りは確認していません。
仅比较在 Linexcel 中计算过的单元格；工作簿的其余部分未检查。

No discrepancy found
No se encontró ninguna diferencia
Keine Abweichung gefunden
Nessuna discrepanza trovata
Nenhuma diferença encontrada
Geen afwijking gevonden
差異は見つかりませんでした
未发现差异

Actual size
Tamaño real
Originalgröße
Dimensioni reali
Tamanho real
Ware grootte
実際のサイズ
实际大小

Recalculate this cell to know where the difference starts.
Recalcule esta celda para saber dónde empieza la diferencia.
Berechnen Sie diese Zelle neu, um zu erfahren, wo die Abweichung beginnt.
Ricalcolare questa cella per sapere dove inizia la differenza.
Recalcule esta célula para saber onde começa a diferença.
Herbereken deze cel om te weten waar het verschil begint.
差異の始まりを知るには、このセルを再計算してください。
请重新计算此单元格，以了解差异从何处开始。

It depends on {starts}, whose saved result differs.
Depende de {starts}, cuyo resultado guardado difiere.
Sie hängt von {starts} ab, deren gespeichertes Ergebnis abweicht.
Dipende da {starts}, il cui risultato salvato differisce.
Depende de {starts}, cujo resultado guardado difere.
Ze hangt af van {starts}, waarvan het opgeslagen resultaat afwijkt.
保存済みの結果が異なる {starts} に依存しています。
它依赖于 {starts}，其保存的结果不同。

Found while calculating {cell}.
Encontrada al calcular {cell}.
Gefunden bei der Berechnung von {cell}.
Trovata calcolando {cell}.
Encontrada ao calcular {cell}.
Gevonden bij het berekenen van {cell}.
{cell} の計算中に見つかりました。
在计算 {cell} 时发现。

already detailed above
ya detallada más arriba
bereits oben ausgeführt
già dettagliata sopra
já detalhada acima
hierboven al uitgewerkt
上に詳細あり
上文已详述

Known discrepancies not listed here: at least {n}.
Diferencias conocidas que no figuran aquí: al menos {n}.
Bekannte, hier nicht aufgeführte Abweichungen: mindestens {n}.
Discrepanze note non elencate qui: almeno {n}.
Diferenças conhecidas não listadas aqui: pelo menos {n}.
Bekende afwijkingen die hier niet staan: ten minste {n}.
ここに記載のない既知の差異：少なくとも {n} 件。
此处未列出的已知差异：至少 {n} 个。

Cell
Celda
Zelle
Cella
Célula
Cel
セル
单元格

Label
Etiqueta
Beschriftung
Etichetta
Rótulo
Label
ラベル
标签

Expected (saved)
Esperado (guardado)
Erwartet (gespeichert)
Atteso (salvato)
Esperado (guardado)
Verwacht (opgeslagen)
期待値（保存済み）
预期（已保存）

Computed (Linexcel)
Calculado (Linexcel)
Berechnet (Linexcel)
Calcolato (Linexcel)
Calculado (Linexcel)
Berekend (Linexcel)
計算値（Linexcel）
计算值（Linexcel）

Difference
Diferencia
Abweichung
Differenza
Diferença
Verschil
差
差异

Verdict
Veredicto
Prüfergebnis
Verdetto
Veredito
Oordeel
判定
判定

No detail.
Sin detalles.
Keine Einzelheiten.
Nessun dettaglio.
Sem detalhes.
Geen details.
詳細なし。
无详情。

The trace stops here; this cell reads others.
El rastro se detiene aquí; esta celda lee otras.
Die Spur endet hier; diese Zelle liest weitere.
La traccia si ferma qui; questa cella ne legge altre.
O rasto para aqui; esta célula lê outras.
Het spoor stopt hier; deze cel leest andere.
追跡はここまでです。このセルはほかのセルも参照しています。
追踪到此为止；此单元格还读取其他单元格。

Amount of the difference
Importe de la diferencia
Höhe der Abweichung
Importo della differenza
Montante da diferença
Grootte van het verschil
差の大きさ
差异金额

Difference in %
Diferencia en %
Abweichung in %
Differenza in %
Diferença em %
Verschil in %
差（%）
差异百分比

Workbook order
Orden del libro
Reihenfolge der Mappe
Ordine della cartella
Ordem do livro
Volgorde van de werkmap
ブックの順
工作簿顺序

No compared cell it reads differs, but {n} of its sources was not compared in full: the difference may come from there.
Ninguna celda comparada que lee difiere, pero {n} de sus fuentes no se comparó por completo: la diferencia puede venir de ahí.
Keine verglichene Zelle, die sie liest, weicht ab, aber {n} ihrer Quellen wurde nicht vollständig verglichen: Die Abweichung kann dort entstehen.
Nessuna cella confrontata che legge differisce, ma {n} delle sue fonti non è stata confrontata per intero: la differenza può venire da lì.
Nenhuma célula comparada que ela lê difere, mas {n} das suas fontes não foi comparada por inteiro: a diferença pode vir daí.
Geen vergeleken cel die ze leest wijkt af, maar {n} van haar bronnen is niet volledig vergeleken: het verschil kan daar ontstaan.
参照する比較済みセルに差異はありませんが、{n} 件の参照元は全体を比較していません。差異はそこから生じている可能性があります。
它读取的已比较单元格均无差异，但有 {n} 个来源未完全比较：差异可能来自那里。

No compared cell it reads differs, but {n} of its sources were not compared in full: the difference may come from there.
Ninguna celda comparada que lee difiere, pero {n} de sus fuentes no se compararon por completo: la diferencia puede venir de ahí.
Keine verglichene Zelle, die sie liest, weicht ab, aber {n} ihrer Quellen wurden nicht vollständig verglichen: Die Abweichung kann dort entstehen.
Nessuna cella confrontata che legge differisce, ma {n} delle sue fonti non sono state confrontate per intero: la differenza può venire da lì.
Nenhuma célula comparada que ela lê difere, mas {n} das suas fontes não foram comparadas por inteiro: a diferença pode vir daí.
Geen vergeleken cel die ze leest wijkt af, maar {n} van haar bronnen zijn niet volledig vergeleken: het verschil kan daar ontstaan.
参照する比較済みセルに差異はありませんが、{n} 件の参照元は全体を比較していません。差異はそこから生じている可能性があります。
它读取的已比较单元格均无差异，但有 {n} 个来源未完全比较：差异可能来自那里。

Starts at {starts}.
Empieza en {starts}.
Beginnt bei {starts}.
Inizia in {starts}.
Começa em {starts}.
Begint bij {starts}.
{starts} から始まっています。
始于 {starts}。

It reads another cell that differs.
Lee otra celda que difiere.
Sie liest eine andere Zelle, die abweicht.
Legge un’altra cella che differisce.
Lê outra célula que difere.
Ze leest een andere cel die afwijkt.
差異のある別のセルを参照しています。
它读取了另一个有差异的单元格。

(and {n} more cause)
(y {n} causa más)
(und {n} weitere Ursache)
(e un’altra causa: {n})
(e mais {n} causa)
(en nog {n} oorzaak)
（ほか {n} 件の原因）
（另有 {n} 个原因）

(and {n} more causes)
(y {n} causas más)
(und {n} weitere Ursachen)
(e altre {n} cause)
(e mais {n} causas)
(en nog {n} oorzaken)
（ほか {n} 件の原因）
（另有 {n} 个原因）

Its saved result cannot be read in the file.
Su resultado guardado no se puede leer en el archivo.
Ihr gespeichertes Ergebnis ist in der Datei nicht lesbar.
Il suo risultato salvato non è leggibile nel file.
O seu resultado guardado não pode ser lido no ficheiro.
Haar opgeslagen resultaat is niet leesbaar in het bestand.
保存済みの結果をファイルから読み取れません。
无法从文件中读取其保存的结果。

The file holds no result for this cell.
El archivo no contiene ningún resultado para esta celda.
Die Datei enthält kein Ergebnis für diese Zelle.
Il file non contiene alcun risultato per questa cella.
O ficheiro não contém nenhum resultado para esta célula.
Het bestand bevat geen resultaat voor deze cel.
このセルの結果はファイルに保存されていません。
文件中没有此单元格的结果。

No calculation recorded for this revision.
Ningún cálculo registrado para esta revisión.
Für diese Fassung ist keine Berechnung aufgezeichnet.
Nessun calcolo registrato per questa revisione.
Nenhum cálculo registado para esta revisão.
Geen berekening vastgelegd voor deze versie.
この版の計算は記録されていません。
此版本没有计算记录。

Sort by
Ordenar por
Sortieren nach
Ordina per
Ordenar por
Sorteren op
並べ替え
排序方式

No compared cell it reads differs, but {n} has no saved result: the difference may come from there.
Ninguna celda comparada que lee difiere, pero {n} no tiene resultado guardado: la diferencia puede venir de ahí.
Keine verglichene Zelle, die sie liest, weicht ab, aber {n} hat kein gespeichertes Ergebnis: Die Abweichung kann dort entstehen.
Nessuna cella confrontata che legge differisce, ma {n} non ha un risultato salvato: la differenza può venire da lì.
Nenhuma célula comparada que ela lê difere, mas {n} não tem resultado guardado: a diferença pode vir daí.
Geen vergeleken cel die ze leest wijkt af, maar {n} heeft geen opgeslagen resultaat: het verschil kan daar ontstaan.
参照する比較済みセルに差異はありませんが、{n} セルには保存済みの結果がありません。差異はそこから生じている可能性があります。
它读取的已比较单元格均无差异，但有 {n} 个没有保存的结果：差异可能来自那里。

No compared cell it reads differs, but {n} have no saved result: the difference may come from there.
Ninguna celda comparada que lee difiere, pero {n} no tienen resultado guardado: la diferencia puede venir de ahí.
Keine verglichene Zelle, die sie liest, weicht ab, aber {n} haben kein gespeichertes Ergebnis: Die Abweichung kann dort entstehen.
Nessuna cella confrontata che legge differisce, ma {n} non hanno un risultato salvato: la differenza può venire da lì.
Nenhuma célula comparada que ela lê difere, mas {n} não têm resultado guardado: a diferença pode vir daí.
Geen vergeleken cel die ze leest wijkt af, maar {n} hebben geen opgeslagen resultaat: het verschil kan daar ontstaan.
参照する比較済みセルに差異はありませんが、{n} セルには保存済みの結果がありません。差異はそこから生じている可能性があります。
它读取的已比较单元格均无差异，但有 {n} 个没有保存的结果：差异可能来自那里。

Nothing it reads differs: its saved result is out of date, or Excel calculates this formula differently.
Nada de lo que lee difiere: su resultado guardado está desactualizado, o Excel calcula esta fórmula de otro modo.
Nichts, was sie liest, weicht ab: Ihr gespeichertes Ergebnis ist veraltet, oder Excel berechnet diese Formel anders.
Nulla di ciò che legge differisce: il suo risultato salvato non è aggiornato, oppure Excel calcola questa formula in altro modo.
Nada do que ela lê difere: o seu resultado guardado está desatualizado, ou o Excel calcula esta fórmula de outro modo.
Niets wat ze leest wijkt af: haar opgeslagen resultaat is verouderd, of Excel berekent deze formule anders.
参照先に差異はありません。保存済みの結果が古いか、Excel がこの数式を別の方法で計算しています。
它读取的内容均无差异：保存的结果已过时，或 Excel 以不同方式计算此公式。

It was not calculated: its value is the one in the file.
No se calculó: su valor es el del archivo.
Sie wurde nicht berechnet: Ihr Wert ist der aus der Datei.
Non è stata calcolata: il suo valore è quello del file.
Não foi calculada: o seu valor é o do ficheiro.
Ze is niet berekend: haar waarde is die uit het bestand.
計算されていません。値はファイルのものです。
未计算：其值来自文件。

Its result changes with the date or at each calculation.
Su resultado cambia con la fecha o en cada cálculo.
Ihr Ergebnis ändert sich mit dem Datum oder bei jeder Berechnung.
Il suo risultato cambia con la data o a ogni calcolo.
O seu resultado muda com a data ou a cada cálculo.
Haar resultaat verandert met de datum of bij elke berekening.
結果は日付や計算のたびに変わります。
其结果随日期或每次计算而变化。

The calculation gives the saved result again.
El cálculo vuelve a dar el resultado guardado.
Die Berechnung ergibt wieder das gespeicherte Ergebnis.
Il calcolo restituisce di nuovo il risultato salvato.
O cálculo volta a dar o resultado guardado.
De berekening geeft het opgeslagen resultaat opnieuw.
計算結果は保存済みの結果と同じです。
计算再次得出保存的结果。

Typed in the workbook: nothing to calculate.
Introducida en el libro: nada que calcular.
In der Mappe eingegeben: nichts zu berechnen.
Immessa nella cartella: nulla da calcolare.
Introduzida no livro: nada a calcular.
In de werkmap ingevoerd: niets te berekenen.
ブックに入力された値です。計算はありません。
在工作簿中输入：无需计算。

No result of its own.
Sin resultado propio.
Kein eigenes Ergebnis.
Nessun risultato proprio.
Sem resultado próprio.
Geen eigen resultaat.
固有の結果はありません。
没有自己的结果。

and {n} more cell
y {n} celda más
und {n} weitere Zelle
e un’altra cella ({n})
e mais {n} célula
en nog {n} cel
ほか {n} セル
另有 {n} 个单元格

and {n} more cells
y {n} celdas más
und {n} weitere Zellen
e altre {n} celle
e mais {n} células
en nog {n} cellen
ほか {n} セル
另有 {n} 个单元格

Cell, label or formula
Celda, etiqueta o fórmula
Zelle, Beschriftung oder Formel
Cella, etichetta o formula
Célula, rótulo ou fórmula
Cel, label of formule
セル、ラベル、数式
单元格、标签或公式

Depth
Profundidad
Tiefe
Profondità
Profundidade
Diepte
深さ
深度

This part needs JavaScript.
Esta parte necesita JavaScript.
Dieser Teil benötigt JavaScript.
Questa parte richiede JavaScript.
Esta parte precisa de JavaScript.
Voor dit deel is JavaScript nodig.
この部分には JavaScript が必要です。
此部分需要 JavaScript。

Choose a node in the list or in the graph: its formula, both results, its calculation steps and its links are shown here.
Elija un nodo en la lista o en el grafo: aquí se muestran su fórmula, sus dos resultados, sus pasos de cálculo y sus enlaces.
Wählen Sie einen Knoten in der Liste oder im Graphen: Hier erscheinen seine Formel, beide Ergebnisse, seine Rechenschritte und seine Verknüpfungen.
Scegliere un nodo nell’elenco o nel grafo: qui compaiono la formula, i due risultati, i passaggi di calcolo e i collegamenti.
Escolha um nó na lista ou no grafo: a sua fórmula, os dois resultados, os passos de cálculo e as ligações aparecem aqui.
Kies een knooppunt in de lijst of in de grafiek: hier verschijnen de formule, beide resultaten, de berekeningsstappen en de koppelingen.
一覧またはグラフでノードを選ぶと、数式、二つの結果、計算手順、リンクがここに表示されます。
在列表或图中选择一个节点：其公式、两个结果、计算步骤和关联将显示在此处。

No cell was compared
No se comparó ninguna celda
Keine Zelle wurde verglichen
Nessuna cella confrontata
Nenhuma célula foi comparada
Er is geen cel vergeleken
比較したセルはありません
未比较任何单元格

Lineage
Linaje
Herkunft
Lineage
Linhagem
Herkomst
系統
血缘

Nodes: {n}
Nodos: {n}
Knoten: {n}
Nodi: {n}
Nós: {n}
Knooppunten: {n}
ノード：{n}
节点：{n}

{n} more outside the filters: clear them
{n} más fuera de los filtros: quitarlos
{n} weitere außerhalb der Filter: Filter aufheben
Altri {n} fuori dai filtri: rimuoverli
Mais {n} fora dos filtros: limpá-los
Nog {n} buiten de filters: filters wissen
フィルター外に {n} 件：フィルターを解除
筛选之外还有 {n} 个：清除筛选

On no sheet
En ninguna hoja
Auf keinem Blatt
Su nessun foglio
Em nenhuma folha
Op geen blad
シート外
不在任何工作表上

One card for each sheet. Choose one, or a node of the list.
Una tarjeta por hoja. Elija una, o un nodo de la lista.
Eine Karte je Blatt. Wählen Sie eine davon oder einen Knoten der Liste.
Una scheda per ogni foglio. Sceglierne una, o un nodo dell’elenco.
Um cartão por folha. Escolha um, ou um nó da lista.
Eén kaart per blad. Kies er een, of een knooppunt uit de lijst.
シートごとに 1 枚のカードです。カードか一覧のノードを選んでください。
每个工作表一张卡片。请选择一张，或选择列表中的节点。

{n} of {total} nodes drawn: those with the most links.
{n} de {total} nodos dibujados: los que tienen más enlaces.
{n} von {total} Knoten gezeichnet: die mit den meisten Verknüpfungen.
{n} nodi disegnati su {total}: quelli con più collegamenti.
{n} de {total} nós desenhados: os que têm mais ligações.
{n} van {total} knooppunten getekend: die met de meeste koppelingen.
{total} 個中 {n} 個のノードを表示：リンクの多いものです。
已绘制 {total} 个节点中的 {n} 个：关联最多的节点。

{n} nodes drawn, some of the nearest ones; the record lists every link.
{n} nodos dibujados, parte de los más cercanos; la ficha enumera todos los enlaces.
{n} Knoten gezeichnet, ein Teil der nächsten; das Datenblatt nennt alle Verknüpfungen.
{n} nodi disegnati, una parte dei più vicini; la scheda elenca tutti i collegamenti.
{n} nós desenhados, parte dos mais próximos; a ficha lista todas as ligações.
{n} knooppunten getekend, een deel van de dichtstbijzijnde; de fiche noemt alle koppelingen.
近いノードの一部、{n} 個を表示しています。すべてのリンクは詳細欄にあります。
已绘制 {n} 个节点，为最近节点的一部分；详情栏列出所有关联。

The graph could not be drawn. The list and the records give the same links.
No se pudo dibujar el grafo. La lista y las fichas dan los mismos enlaces.
Der Graph konnte nicht gezeichnet werden. Liste und Datenblätter nennen dieselben Verknüpfungen.
Impossibile disegnare il grafo. L’elenco e le schede danno gli stessi collegamenti.
Não foi possível desenhar o grafo. A lista e as fichas dão as mesmas ligações.
De grafiek kon niet worden getekend. De lijst en de fiches geven dezelfde koppelingen.
グラフを描画できませんでした。一覧と詳細欄に同じリンクがあります。
无法绘制图。列表和详情栏提供相同的关联。

Workbook
Libro
Mappe
Cartella
Livro
Werkmap
ブック
工作簿

Reading
Lectura
Einlesen
Lettura
Leitura
Inlezen
読み取り
读取

Path
Ruta
Pfad
Percorso
Caminho
Pad
パス
路径

Formulas that read it
Fórmulas que lo leen
Formeln, die sie lesen
Formule che la leggono
Fórmulas que o leem
Formules die ze lezen
参照する数式
读取它的公式

Discrepancies
Diferencias
Abweichungen
Discrepanze
Diferenças
Afwijkingen
差異
差异

{n} more cell is not listed here; Lineage shows it.
{n} celda más no figura aquí; la parte Linaje la muestra.
{n} weitere Zelle ist hier nicht aufgeführt; der Teil Herkunft zeigt sie.
Un’altra cella ({n}) non è elencata qui; la parte Lineage la mostra.
Mais {n} célula não está listada aqui; a parte Linhagem mostra-a.
Nog {n} cel staat hier niet; het deel Herkomst toont ze.
ほか {n} セルはここにありません。「系統」に表示されます。
另有 {n} 个单元格未在此列出；“血缘”部分会显示。

{n} more cells are not listed here; Lineage shows them.
{n} celdas más no figuran aquí; la parte Linaje las muestra.
{n} weitere Zellen sind hier nicht aufgeführt; der Teil Herkunft zeigt sie.
Altre {n} celle non sono elencate qui; la parte Lineage le mostra.
Mais {n} células não estão listadas aqui; a parte Linhagem mostra-as.
Nog {n} cellen staan hier niet; het deel Herkomst toont ze.
ほか {n} セルはここにありません。「系統」に表示されます。
另有 {n} 个单元格未在此列出；“血缘”部分会显示。

Of a copied formula, five cells at most are compared; {command} compares them all.
De una fórmula copiada se comparan cinco celdas como máximo; {command} las compara todas.
Von einer kopierten Formel werden höchstens fünf Zellen verglichen; {command} vergleicht alle.
Di una formula copiata sono confrontate al massimo cinque celle; {command} le confronta tutte.
De uma fórmula copiada comparam-se cinco células no máximo; {command} compara-as todas.
Van een gekopieerde formule worden hoogstens vijf cellen vergeleken; {command} vergelijkt ze allemaal.
コピーされた数式は最大 5 セルだけを比較します。{command} はすべてを比較します。
对于复制的公式，最多比较五个单元格；{command} 会比较全部。

All verdicts
Todos los veredictos
Alle Prüfergebnisse
Tutti i verdetti
Todos os vereditos
Alle oordelen
すべての判定
所有判定

Overview
Vista general
Übersicht
Panoramica
Vista geral
Overzicht
全体表示
概览

Draw more
Dibujar más
Mehr zeichnen
Disegnarne altri
Desenhar mais
Meer tekenen
さらに表示
绘制更多

Cells shown
Celdas mostradas
Gezeigte Zellen
Celle mostrate
Células mostradas
Getoonde cellen
表示セル数
显示的单元格

Analysis interrupted: {why}. Results are incomplete.
Análisis interrumpido: {why}. Los resultados están incompletos.
Analyse unterbrochen: {why}. Die Ergebnisse sind unvollständig.
Analisi interrotta: {why}. I risultati sono incompleti.
Análise interrompida: {why}. Os resultados estão incompletos.
Analyse onderbroken: {why}. De resultaten zijn onvolledig.
分析は中断されました：{why}。結果は不完全です。
分析已中断：{why}。结果不完整。

No compared cell it reads differs.
Ninguna celda comparada que lee difiere.
Keine verglichene Zelle, die sie liest, weicht ab.
Nessuna cella confrontata che legge differisce.
Nenhuma célula comparada que ela lê difere.
Geen vergeleken cel die ze leest wijkt af.
参照する比較済みセルに差異はありません。
它读取的已比较单元格均无差异。

What it depends on was not followed to the end: the report does so for {n} nodes only.
Lo que la alimenta no se siguió hasta el final: el informe solo lo hace con {n} nodos.
Ihre Quellen wurden nicht bis zum Ende verfolgt: Der Bericht tut dies nur für {n} Knoten.
Ciò da cui dipende non è stato seguito fino in fondo: il rapporto lo fa solo per {n} nodi.
Aquilo de que depende não foi seguido até ao fim: o relatório só o faz para {n} nós.
Waarvan ze afhangt is niet tot het einde gevolgd: het rapport doet dat slechts voor {n} knooppunten.
依存先は最後まで追跡していません。レポートが追跡するのは {n} ノードまでです。
未追踪其依赖到底：报告仅对 {n} 个节点这样做。

Nodes whose sources were not followed to where a difference starts: {n}. The report follows {limit} at most.
Nodos cuyas fuentes no se siguieron hasta el origen de una diferencia: {n}. El informe sigue {limit} como máximo.
Knoten, deren Quellen nicht bis zum Beginn einer Abweichung verfolgt wurden: {n}. Der Bericht verfolgt höchstens {limit}.
Nodi le cui fonti non sono state seguite fino all’origine di una differenza: {n}. Il rapporto ne segue al massimo {limit}.
Nós cujas fontes não foram seguidas até à origem de uma diferença: {n}. O relatório segue {limit} no máximo.
Knooppunten waarvan de bronnen niet tot het begin van een verschil zijn gevolgd: {n}. Het rapport volgt er hoogstens {limit}.
差異の始まりまで参照元を追跡していないノード：{n}。レポートが追跡するのは最大 {limit} ノードです。
来源未追踪到差异起点的节点：{n}。报告最多追踪 {limit} 个。

Linked nodes outside this sheet not drawn: {n}.
Nodos enlazados fuera de esta hoja no dibujados: {n}.
Nicht gezeichnete verknüpfte Knoten außerhalb dieses Blatts: {n}.
Nodi collegati fuori da questo foglio non disegnati: {n}.
Nós ligados fora desta folha não desenhados: {n}.
Gekoppelde knooppunten buiten dit blad die niet zijn getekend: {n}.
このシートの外にあり、表示していないリンク先ノード：{n}。
未绘制的此工作表之外的关联节点：{n}。

Storage limit
Límite de almacenamiento
Speicherplatzgrenze
Limite di archiviazione
Limite de armazenamento
Opslaglimiet
ストレージの上限
存储上限

Index busy
Índice ocupado
Index belegt
Indice occupato
Índice ocupado
Index bezet
インデックス使用中
索引正忙

All kinds
Todos los tipos
Alle Arten
Tutti i tipi
Todos os tipos
Alle soorten
すべての種類
所有类型

A Linexcel result is not an Excel certification. These counts do not say that the analysis is complete.
Un resultado de Linexcel no es una certificación de Excel. Estos recuentos no dicen que el análisis sea completo.
Ein Ergebnis von Linexcel ist keine Bestätigung durch Excel. Diese Zahlen sagen nicht, dass die Analyse vollständig ist.
Un risultato di Linexcel non è una certificazione di Excel. Questi conteggi non dicono che l’analisi sia completa.
Um resultado do Linexcel não é uma certificação do Excel. Estas contagens não dizem que a análise está completa.
Een resultaat van Linexcel is geen bevestiging door Excel. Deze aantallen zeggen niet dat de analyse volledig is.
Linexcel の結果は Excel による保証ではありません。これらの件数は分析が完全であることを意味しません。
Linexcel 的结果不是 Excel 的认证。这些计数并不表示分析是完整的。

Lineage report
Informe de linaje
Herkunftsbericht
Rapporto di lineage
Relatório de linhagem
Herkomstrapport
系統レポート
血缘报告

The workbook has {n} formulas. The copies of a formula share one node, which shows five of them at most.
El libro contiene {n} fórmulas. Las copias de una fórmula comparten un nodo, que muestra cinco como máximo.
Die Mappe enthält {n} Formeln. Die Kopien einer Formel teilen sich einen Knoten, der höchstens fünf davon zeigt.
La cartella contiene {n} formule. Le copie di una formula condividono un nodo, che ne mostra al massimo cinque.
O livro tem {n} fórmulas. As cópias de uma fórmula partilham um nó, que mostra cinco no máximo.
De werkmap bevat {n} formules. De kopieën van een formule delen één knooppunt, dat er hoogstens vijf toont.
このブックには {n} 個の数式があります。コピーされた数式は 1 つのノードにまとめ、最大 5 セルを表示します。
工作簿有 {n} 个公式。同一公式的副本共用一个节点，最多显示其中五个。
"""  # noqa: E501

#: By its English, a sentence in each of :data:`REPORT_LANGUAGES`.
REPORT_STRINGS: dict[str, tuple[str, ...]] = {
    english: tuple(others)
    for english, *others in (
        block.split("\n") for block in _LINES.strip("\n").split("\n\n")
    )
}
