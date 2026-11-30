# Prüfbericht (Thread 06-qs)

Stand: 30.11.2026 · Referenz: `model/kennzahlen.json` (main) · geprüft: PR #5 Excel, PR #4 Dashboard, PR #3 Präsentation, PR #2 One-Pager. Nur prüfen und melden, nichts geändert.

## Gesamtergebnis

- Alle Zahlen in allen vier Deliverables stimmen mit kennzahlen.json überein (Umsatz 390.364,24 €, +4,48 %, Marge −86.183,07 € / −22,1 %, Top-3-Produkte). Keine kritischen oder hohen Befunde.
- Mittlere Befunde: Excel 3 (E-01 Cache-Werte 0, E-02 wirkungslose Prüfung in build.py, E-04 Begriff „Fertigungskosten“ doppelt belegt), Dashboard 2 (D-01 Mobil-Layout, D-03 Plan/Ist), Präsentation 3 (P-01 Begriff Fertigung, P-02 „Treiber“ ohne Wachstumsbeitrag, P-03 Plan/Ist-Hinweis), One-Pager 2 (OP-01 Stile unter 11 pt, OP-03 unbelegte Empfehlung).
- Übergreifend: (1) „Fertigungskosten“ meint gesamt und eine Kostenart, Wurzel in kennzahlen.json, Thread 01 sollte die Kostenart umbenennen; (2) Plan/Ist-Hinweis zu 2027/2028 nur teilweise und uneinheitlich vorhanden, einheitlichen Satz festlegen; (3) uneinheitliche Rundung (ganze Euro vs. Cent, +4,5 % vs. +4,48 %), Regel festlegen; (4) Dateipfade als Quellenangabe in mehreren Deliverables.

---

# QS-Befunde Excel (PR #5) – output/excel/analyse.xlsx

Geprüft: /home/user/wt_02-excel (Commit be317fd), nur lesend; build.py in Scratch-Kopie ausgeführt.

## Befunde

**E-01 | mittel | Datenblätter umsatz (I:P) und fertigung (L), Datei-Cache**
Ist: Die berechneten Spalten (jahr, jahr_quartal, jahr_monat, land_id, bereich_id, kundenklasse, fertigungskosten_gesamt, marge; fertigung.kosten_gesamt) haben im gespeicherten Zustand den Cache-Wert 0 (z. B. umsatz!P2 = 0 statt -135,59 €). Nur die Kennzahlen-Zellen tragen den Cache aus kennzahlen.json. Excel rechnet beim Öffnen neu (fullCalcOnLoad=1), Vorschau-Tools, pandas/openpyxl(data_only) und Viewer ohne Neuberechnung zeigen aber 0 bzw. falsche Werte.
Soll: Alle Formelzellen mit korrektem Cache (z. B. Datei nach dem Bauen per LibreOffice-UNO mit calculateAll() neu speichern oder Werte in xlsxwriter als value= mitgeben).

**E-02 | mittel | build.py, Funktion pruefe() (Zeilen ca. 375–400)**
Ist: Die Prüfung "1954 Zellen, 0 Abweichungen" ist keine echte Neuberechnung. `soffice --convert-to xlsx` rechnet Excel-Dateien standardmäßig nicht neu, es werden nur die Cache-Werte (aus kennzahlen.json) zurückgelesen. Die Prüfung vergleicht also json mit json. (Meine eigene Prüfung mit erzwungener Neuberechnung bestätigt die Werte, siehe unten, aber die Absicherung im Build ist wirkungslos.)
Soll: Neuberechnung erzwingen (UNO `calculateAll()` oder Config "Recalculation on File Load = Always") und erst dann vergleichen.

**E-03 | niedrig | Kennzahlen A391:A396 und Kopf Z. 331 (Abschnitt 15/16)**
Ist: Beschriftungen mit hartem Bindestrich als Umbruchhilfe: "Fertigungs-kosten", "Energie-kosten", "Gemein-kosten", "Material-kosten", "Qualitaets-kosten", "Instandhaltungs-kosten". "Qualitaets-" ist zudem ae statt ä.
Soll: "Fertigungskosten", "Energiekosten", "Gemeinkosten", "Materialkosten", "Qualitätskosten", "Instandhaltungskosten" (Umbruch über Zeilenumbruch/Spaltenbreite lösen).

**E-04 | mittel | Terminologie: Kennzahlen A16 vs. A391 vs. Info "Fertigungskosten"**
Ist: "Fertigungskosten" bezeichnet gleichzeitig die Gesamtkosten (A16: 476.547,31 €, Info: "Gesamtkosten je Buchung") und eine von sechs Kostenarten (A391/Spalte D in Abschnitt 15: 250.004,26 €). Die Spaltennamen fertigungskosten / fertigungskosten_gesamt / kosten_gesamt sind uneinheitlich (umsatz vs. fertigung).
Soll: Die Einzelposition als "Fertigungskosten (Kostenart)" bzw. "Direkte Fertigungskosten" kennzeichnen, Summe durchgängig "Fertigungskosten gesamt"; Hinweis dazu in Info. Abgleich mit den anderen Deliverables nötig (kennzahlen.json nutzt dieselbe Doppelbedeutung, daher dort ebenfalls prüfen).

**E-05 | niedrig | Kennzahlen A23 und Info "Auffälligkeit"**
Ist: Die Auffälligkeits-Texte enthalten fest eingetippte Zahlen (-86.183,07 €, -22,1 %, 746 von 1000) als Text, nicht als Formel. Widerspricht "Kennzahlen = Formeln, keine festen Werte"; bei Datenänderung veralten sie.
Soll: Text per Formel zusammensetzen (="… Marge "&TEXT(C17;"#.##0,00")&" € …") oder Zahlen nur in C17/C18/C20 führen.

**E-06 | niedrig | Kennzeichnung der Auffälligkeiten**
Ist: Im Blatt umsatz ist die Spalte marge (746 negative Werte) ohne bedingte Formatierung (keine Regeln vorhanden); auch Kennzahlen C17/C18 (negative Marge) sind nicht rot. Der Hinweis in A23 (rot hinterlegt) und B17 "AUFFÄLLIGKEIT: negativ" sind vorhanden.
Soll: Bedingte Formatierung negativ = Farbe "negativ" (#C0392B) in umsatz!P, Kennzahlen C17:C18, ggf. Zulieferer mit Kosten gesamt > Umsatz.

**E-07 | niedrig | Zahlenformat Prozent**
Ist: Anteile/Veränderungen mit Format 0.0% (Anzeige "30,3%" ohne Leerzeichen), Ø Auslastung/Ausschuss mit 0.0" %" ("84,9 %"). Projektstil: "1,2 %" mit Leerzeichen; stil.XL_PROZENT liefert 0.0% (Quelle der Abweichung ist stil.py).
Soll: Einheitlich `0.0" %"` mit Prozentwert/100 nicht möglich; besser Format `0.0\ %` (Leerzeichen) für alle Prozentzellen und Anpassung in stil.py. Hinweis: Anzeige hängt von der Excel-Sprache ab (unsicher, nicht in Excel selbst gesehen).

**E-08 | niedrig | Kennzahlen Abschnitt 2–4 (Hinweis Plan/Ist)**
Ist: Die Frage Plan/Ist steht nur im Blatt Info ("möglicherweise Planzahlen"). Im Blatt Kennzahlen (Veränderung zum Vorjahr, Jahr/Quartal/Monat) fehlt ein Hinweis.
Soll: Eine Zeile unter Abschnitt 2 "2027/2028: Plan oder Ist noch zu klären". (Keine Fehlerwertung, nur Hinweis.)

**E-09 | niedrig | Kennzahlen: Spaltenköpfe der Tabellen 5–9**
Ist: Erste Spalte zeigt technische Spaltennamen "bereich_id", "land_id", "stadt_id", "produkt_id", "kunde_id", "zulieferer_id" (snake_case) neben deutschen Köpfen; Zulieferer-Köpfe "Bewertung Vormaterial" ohne Hinweis auf Skala.
Soll: "ID" bzw. "Nr." statt snake_case.

**E-10 | niedrig | Info "Fertigungskosten"-Zeile**
Ist: Enthält Entwickler-Text "marge = umsatz - fertigungskosten_gesamt" und "Fabio"-Bestätigungstext aus json. 
Soll: "Marge = Umsatz − Fertigungskosten gesamt".

## Erfolgreich geprüft

- Neuberechnung mit LibreOffice (UNO, calculateAll(), nicht nur --convert-to): 1.434 Zahlen im Blatt Kennzahlen gegen model/kennzahlen.json verglichen (Gesamt, Jahr, Quartal, Monat, Bereich, Land, Stadt, Produkt, Kunde, Kundenklasse, Top/Flop 10 Produkte/Kunden, Zulieferer inkl. 6 Kostenarten und Bewertungen, Kostenarten-Block, Veränderungen in %): 0 Abweichungen (Toleranz 0,006 € bzw. 0,06 Prozentpunkte).
- Eckwerte stimmen: Umsatz 390.364,24 €, 2027 190.908,16 € / 2028 199.456,09 €, +4,48 %, Fertigungskosten 476.547,31 € (122,1 %), Marge -86.183,07 € (-22,1 %), 746 negative Buchungen, 80 Kunden, 15 Produkte, 71 Städte, 55 Zulieferer.
- Keine Fehlerwerte (#REF!, #NAME?, #DIV/0!, Err:) in keinem Blatt nach Neuberechnung.
- Kennzahlen: 1.985 Formeln, 0 feste Zahlenwerte außerhalb Beschriftungen/Jahreszahlen.
- Struktur: Blätter Info, Datenmodell, Kennzahlen + je ein Blatt pro Tabelle (9) als Excel-Tabelle (tbl_*, Filter, Fixierung, korrekte Bereiche, Zeilenzahlen 7/534/1000/80/8/15/71/1000/55 passend zu Datenmodell-Blatt).
- Datenmodell-Blatt: Tabellen, Schlüssel, 9 Beziehungen mit 0 Waisen, Hierarchien-Hinweise vorhanden.
- Format: Calibri, Farben aus src/stil.py (Primär #1F4E79, Sekundär #2E86AB, Negativ #C0392B), Währung `#,##0.00 "€"`, Datum DD.MM.YYYY, Stand 30.11.2026; deutsche Texte; "Bereich" (nicht Sparte), "Umsatz netto in EUR" benannt.
- Auffälligkeit (negative Marge, Fertigungskosten > Umsatz) in Kennzahlen B17/A23 und Info benannt; Plan/Ist-Frage in Info neutral als Hinweis.
- build.py läuft in Scratch-Kopie fehlerfrei (ca. 3 s, erzeugt Datei neu); Worktree unverändert (git status sauber).


---

# Befunde Dashboard (output/dashboard/dashboard.html, PR #4)

Geprüft mit Playwright/Chromium (1440 und 390 px), Screenshots: scratchpad/dash_1440_roh.png, dash_1440_land.png, dash_390.png. Keine Konsolenfehler, keine externen Requests.

## Befunde

**D-01 | mittel | Mobil (390 px), Karte "Umsatzverlauf je Monat"**
Ist: Die breite Karte ragt über den Viewport hinaus (scrollWidth 473 px bei 390 px), also horizontales Scrollen der Seite. Das Monatsdiagramm ist zudem sehr klein, die Achsenbeschriftung ist kaum lesbar.
Soll: Kein horizontaler Seitenscroll. Mutmaßlich hat `.card.breit` im 1-Spalten-Grid eine Mindestbreite (min-width:auto der Grid-Zelle durch das SVG) – Ursache nicht abschließend verifiziert.
Fix: `.card{min-width:0}` und `svg{max-width:100%;height:auto}`. Auf Mobil ein höheres viewBox-Verhältnis oder weniger/gekürzte X-Beschriftungen (Quartale) verwenden.

**D-02 | niedrig | Mobil, Balkenlisten (Städte, Produkte, Bereich, Zulieferer-Kosten)**
Ist: Namen werden abgeschnitten ("Hannover (Deu…", "Prozess-Filtrati…", "Vereinigtes Kö…"), da die Beschriftungsspalte nur 90 px breit ist.
Soll: Namen lesbar.
Fix: Auf Mobil Beschriftung über dem Balken (gestapelt) oder Umbruch zulassen.

**D-03 | mittel | Kopfzeile / Untertitel, Zeitraum**
Ist: Zeitraum "Jan 2027 – Dez 2028" ohne Hinweis. Heute ist der 30.11.2026, die Daten liegen komplett in der Zukunft (Plan oder Ist ist ungeklärt; das Wort "Plan" kommt nirgends vor).
Soll: Die offene Frage Plan/Ist sollte sichtbar sein, ohne als Fehler zu gelten.
Fix: Fußnote "Zeitraum 2027–2028: Status Plan/Ist noch zu bestätigen". Die Formulierung muss in allen Deliverables gleich sein.

**D-04 | niedrig | Balkenlisten Land/Stadt/Produkt/Bereich und Kostenvergleich**
Ist: Beträge ohne Cent ("108.598 €", "56.496 €", "390.364 €", "476.547 €"). KPI-Kacheln und Zulieferertabelle zeigen dagegen "1.234,56 €".
Soll: Vorgabe 1.234,56 €.
Fix: Cent anzeigen oder die Rundung kennzeichnen. Die Zahlen sind korrekt gerundet: Summe Länder entspricht 390.364 € gerundet.

**D-05 | niedrig | Fußzeile**
Ist: "Quelle: model/kennzahlen.json und data/clean (Sternschema …)". Das sind interne Repo-Pfade, für Leser unverständlich.
Fix: "Quelle: Vertriebsdaten (bereinigtes Datenmodell), Stand 30.11.2026".

**D-06 | niedrig | Filter Von/Bis**
Ist: Ist Von später als Bis (Von = Sep 2028, Bis = Apr 2027), werden die Werte stillschweigend getauscht (Ergebnis Apr 2027–Sep 2028, 751 Buchungen). Kein Hinweis.
Fix: Kurzhinweis oder Bis automatisch nachziehen. Das Verhalten ist plausibel, nur nicht kommuniziert.

**D-07 | niedrig | Schrift**
Ist: Calibri laut stil.py korrekt als erste Schrift gesetzt. Im Testsystem war Calibri nicht installiert (Fallback), daher dort nicht prüfbar. Zeilen mit Fallback-Schrift könnten in den Screenshots anders umbrechen.

## Erfolgreich geprüft
- Eine Datei, keine http(s)-Ressourcen (grep und Netzwerk-Log leer), keine Konsolenfehler/-warnungen.
- Ungefilterte KPIs entsprechen kennzahlen.json exakt: Umsatz 390.364,24 €, +4,48 % (2028 vs. 2027), 80 Kunden, 15 Produkte, Ø je Kunde 4.879,55 €, Marge −86.183,07 € / −22,1 %, Fertigungskosten 476.547,31 € (122,1 %), 746 von 1.000 Buchungen negativ. Menge 28.812 Stück, 1.000 Buchungen. Top-3-Produkte und Reihenfolge stimmen (Prozess-Filtration-Systeme 56.496 €, Werkzeugfolie 28.353 €, Frontscheibenklebstoff 26.353 €). Bereichs-, Länder- und Zuliefererwerte (z. B. Klebstoffe 118.217 €, Südkorea 108.598 €, Magyar Ipari 12.322,00 €) entsprechen der JSON.
- Filter ändern die Werte plausibel: Bereich Batteriesysteme 22.620,70 € (= JSON), Filtration 82.250,79 € (= JSON), Land Deutschland 43.932,48 € (hinweis: Option Index 1 = Deutschland, plausibel), Von Jan 2028 = 199.456,09 € (= Jahr 2028 laut JSON). Produktliste folgt dem Bereich. Zurücksetzen führt zu den Ausgangswerten (mehrfach getestet, auch nach Kombinationen).
- Die Vorjahresveränderung passt sich dem Filter an und zeigt die Teilperiode, z. B. "(Jan–Sep)".
- Auffälligkeit negative Marge/Fertigungskosten > Umsatz wird als rotes Banner und rote Marge-Kachel gekennzeichnet. Bei einem Filter mit positiver Marge (Filtration, +13.634,90 € / 16,6 %) verschwindet das Banner korrekt.
- Terminologie: "Umsatz (netto)", "Marge", "Fertigungskosten gesamt", "Bereich" einheitlich. Deutsch, Zahlenformat 1.234,56 €, Minuszeichen "−". Farben aus stil.py. Datum 30.11.2026 im Format TT.MM.JJJJ.
- Desktop (1440 px): Layout lesbar, nichts abgeschnitten.
- Nicht ausgeführt: build.py (nicht gefordert, nur Dashboard-HTML geprüft).


---

# QS-Befunde Präsentation (output/praesentation/praesentation.pptx, Worktree /home/user/wt_pptx, PR #3)

Geprüft: 10 Folien, 8 Diagramme (Chart-XML-Cache und eingebettete Arbeitsmappen), Notizen, LibreOffice-Rendering (PDF/PNG), build.py in Scratch-Kopie. Im Worktree nichts geändert.

Gesamturteil: Alle Zahlen stimmen mit kennzahlen.json überein. Keine kritischen oder hohen Befunde. Es gibt Befunde zu Wortwahl, Formatierung und Kennzeichnung.

## Befunde

**P-01 | mittel | Folie 9, Balkendiagramm Kostenarten und Textpunkt 1 | Begriff "Fertigung"/"Fertigungskosten" doppelt belegt**
- Ist: Die Kostenart "Fertigung" (250.004 €, JSON-Feld `fertigungskosten`) steht neben der Gesamtgröße "Fertigungskosten gesamt" (476.547 €). Der Text "Fertigung im engeren Sinn" erklärt das nur knapp. Die Definition "Fertigungskosten = Gesamtkosten der Buchung, alle sechs Kostenarten" steht nur in den Notizen, nicht auf der Folie. Das obere Diagramm nennt die Gesamtgröße "Kosten gesamt".
- Soll: Eine Bezeichnung für die Gesamtgröße, auf der Folie einmal definiert (z. B. "Fertigungskosten gesamt (alle sechs Kostenarten)"). Die Teilart heißt "Kostenart Fertigung" oder "Direkte Fertigungskosten".
- Fix: build.py Z. 236 Kategorie "Kosten gesamt" ersetzen durch "Fertigungskosten gesamt". Z. 232 Label "Fertigung" ersetzen. Definitionszeile als Fußnote auf Folie 9 ergänzen.

**P-02 | mittel | Folie 2, Textpunkt "Treiber" | Aussage nicht durch Daten belegt**
- Ist: "Treiber: Klebstoffe (30,3 %) und Filtration (21,1 %); Südkorea ... größter Markt". Gezeigt werden Anteile am Gesamtumsatz. Die Bullet steht unter der Kachel "Wachstum" und klingt wie Wachstumstreiber. Ein Wachstumsbeitrag je Bereich oder Land 2027 gegen 2028 ist in kennzahlen.json nicht enthalten und wird nicht gezeigt.
- Soll: Formulierung, die zur Datenlage passt.
- Fix: "Größte Bereiche: ..." statt "Treiber:", oder Wachstumsbeitrag je Bereich in kennzahlen.json ergänzen (Rückfrage an Thread 01). Die Projektfrage "welche Regionen/Produkte treiben den Umsatz" bleibt sonst nur über Anteile beantwortet.

**P-03 | mittel | Folien 2–9 | Plan/Ist-Hinweis nur auf Folie 10**
- Ist: Der Zeitraum 2027/2028 liegt nach dem Stand 30.11.2026 (Folie 1). Die Folien 1–9 behandeln die Werte als Ist ("wächst", "liegt über Vorjahr"). Die offene Frage steht nur auf Folie 10 und in den Notizen von Folie 10. Kein Fehler laut Auftrag, aber eine Kennzeichnung in der Fußzeile wäre sinnvoll.
- Fix: Fußzeile oder Folie 1 ergänzen: "Datenstand: Zeitraum 2027–2028, Plan/Ist noch zu klären".

**P-04 | niedrig | Folie 9, Textpunkt 1 | Ungenaue Angabe**
- Ist: "die fünf übrigen Kostenarten je ca. 45.277 €". Die Werte sind 45.277 / 45.289 / 45.248 / 45.371 / 45.358 €. 45.277 € ist nur der Wert für Energie. Der Mittelwert ist 45.308 €.
- Fix: "je rund 45.300 €" oder "zwischen 45.248 € und 45.371 €".

**P-05 | niedrig | Folie 8, Diagramm Top-10-Kunden | Kundenname abgeschnitten**
- Ist: "Essen Construction Materials GmbH & Co". Der Name lautet laut JSON "... GmbH & Co. KG". Ursache: build.py Z. 219 `k['kunde'][:38]`.
- Fix: Name vollständig lassen oder mit "…" abkürzen. Alternativ die Schriftgröße der Achse verringern.

**P-06 | niedrig | Folie 9, beide Diagramme | Falscher Serienname**
- Ist: Beide Diagramme haben die Serie "Umsatz" (build.py Z. 79). Im oberen Diagramm ist der zweite Balken die Kosten, im unteren sind es nur Kostenarten. In PowerPoint ("Daten bearbeiten", Tooltip) steht dann "Umsatz" bei Kosten-Werten.
- Fix: `balken()` einen Serienname-Parameter geben ("Betrag in €", "Kosten in €").

**P-07 | niedrig | Folien 2 und 6, Überschrift | Umbruch "22,1" / "%" und "63,0" / "%"**
- Ist: Das Prozentzeichen steht allein in der zweiten Zeile (LibreOffice-Rendering).
- Fix: Geschütztes Leerzeichen (U+00A0) zwischen Zahl und "%" in stil.prozent oder in den Überschriften verwenden, oder die Überschrift kürzen.

**P-08 | niedrig | Folien 3 und 4, Diagramme | Einheit fehlt**
- Ist: Zahlenformat `#,##0` ohne "€". Die Wertachse (Folie 4) und Datenlabels (Folie 3) haben keine Einheit. Folie 3 erwähnt "netto in EUR" nur in der Fußzeile. Auf den anderen Folien haben die Labels "€".
- Fix: Formatcode `#,##0 "€"` setzen oder eine Achsenbeschriftung "Umsatz in €" ergänzen.

**P-09 | niedrig | Folien 2–9 | Uneinheitliche Genauigkeit**
- Ist: Folientext und Diagramme zeigen ganze Euro (390.364 €). Der Standard im Auftrag ist 1.234,56 €. Notizen haben Cent (390.364,24 €). Folie 3 zeigt +4,5 % im Titel und "+4,48 %" in der Kachel. Folie 2 zeigt 4,5 %, die Notizen zeigen 4,48 %. Rundung ist korrekt, aber uneinheitlich. Das ist eine Wahl, die zu den anderen Deliverables passen muss.
- Fix: Einheitliche Regel dokumentieren (Folien ganze Euro und 1 Nachkommastelle, Notizen exakt). Oder in den KPI-Kacheln 390.364,24 € zeigen. Mit den Threads Excel/One-Pager abgleichen.

**P-10 | niedrig | Notizen Folie 1 und 8 | Interne Dateiverweise**
- Ist: "Alle Zahlen stammen aus model/kennzahlen.json", "(Flop-10 siehe kennzahlen.json)". Das ist für einen Vortragenden unpassend. Die Flop-10-Kunden werden in der Präsentation gar nicht gezeigt.
- Fix: Quelle als "Datenmodell Vertriebsdaten (freigegeben)" nennen. Flop-10-Kunden auf Folie 8 oder in den Notizen nennen. Alternativ den Bezug entfernen.

**P-11 | niedrig | Folien 2, 5, 10 | Layout**
- Ist: Die untere Hälfte der Folien ist leer (Folie 2: Text endet bei etwa 45 % der Höhe, Folie 10: bei etwa 55 %). Kein Überlauf und keine Überlappung. Reine Gestaltungsfrage.

**P-12 | niedrig | Folie 10, Empfehlung 2 | Nicht belegte Empfehlung**
- Ist: "Preise und Kosten der Zulieferer mit der schlechtesten Marge neu verhandeln". Die Folien nennen keinen Zulieferer. Die Datenbasis (je_zulieferer, Kosten je Zulieferer) wird nicht gezeigt. Die einzige Aussage zu Zulieferern ist "54 von 55" auf Folie 9, und American Manufacturing Technologies Inc. ist der einzige Zulieferer mit Kosten ≤ Umsatz.
- Fix: Top-3 der Zulieferer mit der größten Marge-Lücke auf Folie 9 oder 10 ergänzen, oder die Empfehlung allgemeiner formulieren ("Kosten je Zulieferer prüfen").

## Hinweis (nicht als Fehler gewertet)
- Datenlabels in Diagrammen erscheinen im LibreOffice-Rendering mit US-Tausendertrenner (118,217 €). Das liegt am Zahlenformat `#,##0`. PowerPoint zeigt es in einer deutschen Spracheinstellung als 118.217 €. Unsicher, da nur LibreOffice verfügbar war.
- Schriftart: Calibri ist gesetzt (Rendering mit Ersatzschrift Carlito).
- Das Thema "Plan/Ist" ist laut Auftrag offen und nicht als Fehler gewertet.

## Erfolgreich geprüft
- 10 Folien (Vorgabe 8–10). Alle Überschriften sind Aussagen (Folie 10 als Handlungsaussage). Sprechernotizen auf jeder Folie vorhanden.
- Alle Zahlen in Folientext und Notizen stimmen mit kennzahlen.json überein: Umsatz 390.364 €/390.364,24 €, 2027 190.908,16 €, 2028 199.456,09 €, +4,48 %/+4,5 %, Differenz 8.548 €, Quartalswerte und -Veränderungen (+3,1/+10,7/+2,2/+2,2 %), Monatsminimum 11.442 € (2028-01) und -maximum 21.644 € (2028-03), YoY-Extreme 2028-04 +53,2 % und 2028-01 -18,3 %.
- Bereiche: Klebstoffe 30,3 %, Filtration 21,1 %, Summe 51,4 %. Länder: Südkorea 27,8 %, Summe der Top 3 63,0 %. 71 Städte, Hannover 15.421 €, Städtetabelle (5 Zeilen) korrekt. Top-10-Produkte, Prozess-Filtration-Systeme 14,5 %, schwächste Produkte (3 Werte), Spanne 5,2–14,5 %.
- Kunden: Top-10-Anteil 29,2 %, Ø 4.880 € (4.879,55 €), Klassen A/B/C (127.599/144.941/117.824 €; 32,7/37,1/30,2 %), 80 Kunden, 15 Produkte.
- Marge -86.183 € (-22,1 %), Fertigungskosten 476.547 € (122,1 %), 746 von 1.000 Buchungen, 54 von 55 Zulieferer (gegen je_zulieferer nachgerechnet), Auslastung 84,9 %, Ausschuss 10,4 %, Kostenarten korrekt.
- Chart-XML: Alle 8 Diagramme haben identische Werte im Cache und in der eingebetteten Arbeitsmappe. Die Werte entsprechen kennzahlen.json (ungerundet).
- Formate: Datum TT.MM.JJJJ (01.01.2027 – 31.12.2028, Stand 30.11.2026), Prozent mit Leerzeichen, Dezimalkomma, Tausenderpunkt im Folientext. Schrift Calibri. Farben aus stil.py (primär, sekundär, negativ rot für Marge/Kosten, Akzent für Spitzenprodukt).
- Auffälligkeiten gekennzeichnet: Negative Marge rot und im Titel von Folie 9, Kosten > Umsatz im Diagramm und als Titel, Offene Punkte (Plan/Ist, Kostenvollständigkeit) auf Folie 10. Begriffe "Umsatz (netto)", "Bereich" einheitlich verwendet.
- Rendering über LibreOffice: Kein Textüberlauf, keine Überlappungen sichtbar (außer Gestaltungsbefunde oben).
- build.py läuft in Scratch-Kopie fehlerfrei und erzeugt die Datei neu (Binärvergleich weicht nur durch Zeitstempel ab). Datei lässt sich mit python-pptx einlesen.


---

# QS-Befunde One-Pager (output/onepager/onepager.docx, PR #2)

## Befunde

**OP-01 | mittel | styles.xml (ungenutzte Stile)**
Ist: Stile Heading8/9 (10 pt), BodyText3 (8 pt), MacroText (10 pt), Caption (9 pt) sind in styles.xml mit weniger als 11 pt definiert. Im Dokument werden sie nicht verwendet (document.xml: keine pStyle/tblStyle). Sichtbare Runs und Normal sind alle >= 11 pt (22/26/34/44 half-points).
Soll: Auch formal keine Stildefinition < 11 pt (Maschinenprüfung wäre sonst rot).
Fix: In build.py nach dem Aufbau alle Stile mit Größe < 11 pt auf Pt(11) setzen (for s in doc.styles: if s.font.size and s.font.size < Pt(11): s.font.size = Pt(11)).

**OP-02 | niedrig | Tabelle "Wer treibt den Umsatz?"**
Ist: Spaltenbreiten (4,6/2,6/6,0/2,6 cm) werden nicht angewendet (autofit/Tabellengitter). "Prozess-Filtration-Systeme" und "Seoul Electronics Corporation Ltd" brechen um (zweizeilig), obwohl die Tabelle nur 5 Zeilen hat.
Soll: einzeilige Zellen, saubere Spalten.
Fix: tblLayout fixed setzen und tblGrid/gridCol-Breiten anpassen, z. B. Land 3,6 / Umsatz 2,6 / Produkt 7,0 / Umsatz 2,6 cm (Summe 15,8 cm).

**OP-03 | mittel | Abschnitt "Empfehlung"**
Ist: "Zuerst die Zulieferer mit dem höchsten Kostenanteil und die Klebstoffe-Produkte analysieren." Im One-Pager steht kein Beleg dafür (weder Zulieferer-Kostenanteile noch Klebstoffe-Marge). Klebstoffe ist zugleich der umsatzstärkste Bereich. Ob kennzahlen.json das trägt, wurde nicht geprüft (nicht abgeglichen mit je_zulieferer/je_bereich-Marge) und bleibt unsicher.
Soll: Aussage durch Zahl belegen oder neutral formulieren.
Fix: Entweder Zahl aus kennzahlen.json ergänzen oder kürzen auf "Fertigungskosten und Preise prüfen, zuerst bei den Zulieferern und Produkten mit der größten Unterdeckung."

**OP-04 | niedrig | Kopfzeile / Entwicklung (Plan/Ist)**
Ist: 2027/2028 werden ohne Hinweis dargestellt; die Frage Plan/Ist ist offen. (Kein Fehler laut Auftrag.)
Soll: Optional Fußnote "Plan/Ist-Status der Jahre 2027–2028 offen".
Fix: Hinweis in der Quelle-Zeile ergänzen, falls Seite noch Platz hat (ca. 1/4 Seite frei).

**OP-05 | niedrig | Dokumentsprache (styles.xml docDefaults)**
Ist: w:lang = en-US.
Soll: Deutsch (Rechtschreibprüfung, Silbentrennung).
Fix: In build.py Normal-Stil w:lang w:val="de-DE" setzen (rPr/lang) bzw. docDefaults anpassen.

**OP-06 | niedrig | Quelle-Zeile**
Ist: Verweis auf Dateipfad "model/kennzahlen.json" im Fließtext; für Leser des One-Pagers technisch.
Soll: Lesbare Quellenangabe, z. B. "Quelle: Vertriebsdaten 2027–2028 (zentrale Kennzahlen, Stand 30.11.2026)".
Fix: Text ersetzen.

**OP-07 | niedrig | Rundung / Konsistenz (Hinweis, unsicher)**
Ist: Beträge auf volle Euro, Prozent auf 1 Dezimalstelle (+4,5 %, −22,1 %). Referenz nennt +4,48 % und 1.234,56 €-Format mit zwei Nachkommastellen.
Soll: Konsistenz mit Excel/Dashboard/PPT. Da der One-Pager den Rundungshinweis ausweist, ist das vertretbar; ob die anderen Deliverables +4,5 % oder +4,48 % zeigen, wurde hier nicht geprüft.
Fix: Beim Deliverable-Abgleich entscheiden; falls zwei Nachkommastellen gewünscht, prozent(..., 2) und eur(..., 2) nutzen (Platz reicht).

## Erfolgreich geprüft
- Genau 1 Seite (LibreOffice-PDF: Pages 1), Seitenformat A4 (11906 x 16838 twips), PNG angesehen: sauberes Layout, ca. 25 % Restplatz unten.
- Schrift: sichtbare Runs 11/13/17/22 pt, Normal 11 pt, keine Tabelle mit kleineren Größen; Schriftart durchgängig Calibri; Farben aus src/stil.py.
- Alle Zahlen gegen kennzahlen.json: Umsatz 390.364 € (390.364,24), 2027 190.908 €, 2028 199.456 €, +4,5 % (4,4775), 1.000 Buchungen, Ø 390 €/Buchung, 80/15, Ø je Kunde 4.880 € (4.879,55), Länder 108.598/79.897/57.521 € (27,8/20,5/14,7 %, Summe 63,0 %), Bereich Klebstoffe 30,3 %, Filtration 21,1 %, Top-3-Produkte inkl. 56.496/28.353/26.353 €, Prozess-Filtration-Systeme 14,5 %, schwächstes Produkt Konstruktionsklebstoff 20.118 €, Kunde Seoul Electronics 15.145 € (3,9 %), Fertigungskosten 476.547 € = 122,1 %, Marge −86.183 € / −22,1 %, 746 negative Buchungen, Auslastung 84,9 %, Ausschuss 10,4 %, 55 Zulieferer, 71 Städte. Keine Abweichung.
- Format: deutsche Tausender-/Dezimaltrennung, Datum TT.MM.JJJJ (01.01.2027 bis 31.12.2028, Stand 30.11.2026), Währung "€", "netto in EUR" im Untertitel.
- Terminologie: Umsatz netto, Fertigungskosten (Gesamtkosten je Buchung), Marge, "Bereich" durchgängig.
- Auffälligkeiten klar benannt: negative Marge, Fertigungskosten > Umsatz, 746 defizitäre Buchungen.
- build.py läuft in Scratch-Kopie fehlerfrei und erzeugt die Datei; Worktree unverändert (git status sauber).


---



# Nachprüfung (zweiter Durchlauf)

Geprüfte Stände: Excel ae816f6, Dashboard d5facc4, Präsentation 0721722, One-Pager 7d49adf. Keine Regressionen bei Zahlen; Restbefunde je Deliverable:

## excel

# Nachprüfung Excel, Commit ae816f6

Zahlen: Neuberechnung mit LibreOffice-UNO calculateAll(): 1.434 Kennzahlen-Werte gegen kennzahlen.json, 0 Abweichungen. Keine Fehlerwerte. Cache der Datei stimmt jetzt mit der Neuberechnung überein (0 Abweichungen über alle Blätter). Keine Regression bei Zahlen.

| ID | Status | Anmerkung |
|---|---|---|
| E-01 | behoben | Berechnete Spalten haben korrekten Cache (umsatz!P2 = -135,59 €). |
| E-02 | behoben (Annahme) | Commit-Text nennt Selbstprüfung gegen Neuberechnung; build.py nicht erneut ausgeführt, Prüfung der Wirksamkeit offen. Ergebnis (Cache = Neuberechnung) ist korrekt. |
| E-03 | offen | Kennzahlen E331:I331 und A392:A396 weiterhin "Energie-kosten", "Gemein-kosten", "Material-kosten", "Qualitaets-kosten" (ae statt ä), "Instandhaltungs-kosten". Fix: ohne Bindestrich, "Qualitätskosten". |
| E-04 | behoben | Summe heißt "Fertigungskosten gesamt" (A16, J331, A397, Info A14). Einzelposition heißt hier "Kostenart Fertigungsprozess" (D331, A391). Info B14 erklärt die Doppelbedeutung. Rest siehe N-01. |
| E-05 | offen | A23 und Info B16 enthalten die Zahlen weiter als festen Text. |
| E-06 | offen | Keine bedingte Formatierung in umsatz und Kennzahlen (negative Marge nicht rot). |
| E-07 | teilweise | Prozent jetzt mit 2 Nachkommastellen, aber Formate uneinheitlich: 0.00% (Anteile, ohne Leerzeichen) und 0.00" %" (Auslastung/Ausschuss). Fix: ein Format mit Leerzeichen. |
| E-08 | behoben | Satz wörtlich in Kennzahlen A2 und Info B13: "Datenzeitraum 2027–2028; ob es sich um Plan- oder Istwerte handelt, ist noch offen." |
| E-09 | offen | A72 "bereich_id" usw. weiterhin technische Köpfe. |
| E-10 | offen | Info B9 enthält weiter "marge = umsatz - fertigungskosten_gesamt". |

## Neue Befunde
- N-01 (niedrig): Benennung der Einzelposition nicht ganz einheitlich: Info B14 sagt "Kosten Fertigungsprozess" und "Spalte fertigungskosten", Kennzahlen "Kostenart Fertigungsprozess". Datenblatt-Spalte fertigung.fertigungskosten und kennzahlen.json-Schlüssel "fertigungskosten" tragen den alten Namen (technisch, ggf. akzeptabel). Präsentation nutzt "Kostenart Fertigung": Abgleich nötig (Soll: ein gemeinsamer Name).
- N-02 (niedrig): Info B8/B9 nennen weiter "bestätigt von Fabio" (aus json übernommen); prüfen, ob in ein Deliverable gehört.


## dashboard

# Nachprüfung Dashboard (Worktree d5facc4)

Playwright/Chromium, 1440 und 390 px. Screenshots: scratchpad/n_1440.png, n_land.png, n_390.png.

## Status D-01 bis D-07
- D-01 behoben: kein horizontaler Seitenscroll mehr (scrollWidth 390 bei 390). Das Monatsdiagramm ist auf Mobil aber weiterhin klein (Achsenbeschriftung kaum lesbar); nur Restpunkt, niedrig.
- D-02 behoben: Beschriftung steht auf Mobil über dem Balken, nichts abgeschnitten.
- D-03 behoben: Satz steht wörtlich im Kopf und in der Fußzeile: "Datenzeitraum 2027–2028; ob es sich um Plan- oder Istwerte handelt, ist noch offen."
- D-04 behoben, mit neuer Regel: KPIs und Balkenlisten in ganzen Euro, % mit einer Nachkommastelle.
- D-05 behoben: Fußzeile "Quelle: Vertriebsdaten (bereinigtes Datenmodell), Stand 30.11.2026".
- D-06 behoben: Von später als Bis wird automatisch angepasst (Von folgt Bis, im Test Apr 2027, 29 Buchungen, 11.980 €). Kein Hinweis an den Nutzer, aber nachvollziehbar.
- D-07 unverändert: Calibri laut stil.py gesetzt, im Testsystem nicht installiert (nicht prüfbar).

## Neue Befunde
- **N-01 (mittel), Tabelle Zulieferer:** Beträge weiterhin mit Cent (12.322,00 €, 14.780,84 €, −2.458,84 €), während KPIs und Balken ganze Euro zeigen. Fix: auch hier ganze Euro (Rundung dann ggf. Summenabweichung beachten).
- **N-02 (mittel), Tabelle Zulieferer auf Mobil (390 px):** Die Spalten "Fertigungskosten gesamt" und "Marge" sind abgeschnitten (nur innerhalb der Tabelle scrollbar, kein Hinweis darauf). Fix: kompaktere Spalten, Spaltenkopf "Fert.-kosten gesamt", oder gestapelte Darstellung.
- **N-03 (niedrig), Kachel Menge:** nicht betroffen von der Rundung (Stück), in Ordnung.
- Anmerkung zu Rundung: Die Summe der gerundeten Balken kann um 1 € von der Kachel abweichen (nicht geprüft).

## Neue Regeln
- "Fertigungskosten gesamt" wird einheitlich verwendet: Banner, Legende, Tabellenkopf, Kostenvergleich. Eine Ausnahme: Untertitel des Monatsdiagramms und Tooltip nennen nur "Fertigungskosten" (Tooltip: "Fertigungskosten"), niedrig, besser "Fertigungskosten gesamt".
- Einzelkostenart: Das Dashboard zeigt keine einzelne Kostenart, nur die "Summe der sechs Kostenarten je Buchung". Der Begriff "Kostenart" ist hier neutral und weder "Kostenart Fertigungsprozess" noch "Kostenart Fertigung". Einzelne Kostenarten kommen nicht vor, also kein Konflikt.

## Regressionen
Keine. Ungefiltert (nun gerundet) exakt zu kennzahlen.json: Umsatz 390.364 € (390.364,24), +4,5 % (4,4775), 80 Kunden, 15 Produkte, Ø je Kunde 4.880 € (4.879,55), Marge −86.183 € / −22,1 %, Fertigungskosten gesamt 476.547 €, 746 von 1.000 Buchungen. Filter plausibel (Batteriesysteme 22.621 €, Filtration 82.251 € mit 16,6 % positiver Marge und ausgeblendetem Banner, ab Jan 2028 199.456 €, Deutschland 43.932 €). Zurücksetzen führt zu den Ausgangswerten. Keine Konsolenfehler, keine externen Requests.


## praesentation

# Nachprüfung Präsentation (Commit 0721722, nur lesen)

Benennung bei mir: Summe "Fertigungskosten gesamt"; Einzelkostenart "Kostenart Fertigung" (Folie 9, Diagramm und Text). Passt zur Regel.

## Status P-01 bis P-12
- P-01 behoben: Diagramm "Fertigungskosten gesamt", "Kostenart Fertigung", Definition als Fußnote auf Folie 9.
- P-02 behoben: "Größte Anteile ... (Anteile am Gesamtumsatz)".
- P-03 behoben: Plan/Ist-Satz steht wörtlich auf Folie 1, Folie 2 und in den Notizen von Folie 1. Auf Folien 3–9 steht er nicht, das ist nicht gefordert.
- P-04 behoben: "je zwischen 45.248 € und 45.371 €" (stimmt mit JSON).
- P-05 behoben: "… GmbH & Co. KG" vollständig.
- P-06 behoben: Serien "Betrag in €" und "Kosten in €".
- P-07 behoben: Titel Folien 2 und 6 brechen nicht mehr vor "%".
- P-08 behoben: Alle 8 Diagramme haben das Format `#,##0 "€"`.
- P-09 behoben: Ganze Euro, 1 Nachkommastelle, auch in Notizen (4,5 %, 190.908 €). Alle Rundungen gegen JSON stimmen.
- P-10 behoben: Dateiverweise raus. Notiz Folie 8 nennt den kleinsten Kunden (250 €, stimmt mit JSON).
- P-11 offen (niedrig, bewusst nicht umgesetzt): Untere Foliehälfte auf Folie 2, 5 und 10 bleibt leer.
- P-12 behoben: "Kosten je Zulieferer prüfen und Abweichungen klären".

## Regressionsprüfung
- Zahlen: Alle Folientexte und Notizen stimmen mit kennzahlen.json. 8 Diagramme: Chart-Cache entspricht den eingebetteten Arbeitsmappen und dem JSON.
- Rendering (LibreOffice): Kein Textüberlauf und keine Überlappung von Shapes.
- Notizen: Auf allen 10 Folien vorhanden.

## Neue kleine Befunde (niedrig)
- N-01 Folie 3: Datenlabels mit "€" werden breiter und berühren im Rendering den benachbarten Balken (z. B. "47,676 €"). Fix: Labelschrift verkleinern, Balkenabstand erhöhen oder auf Labels ohne Einheit mit Achsentitel umstellen.
- N-02 Folie 2: Der Plan/Ist-Satz steht in kleiner, orangefarbener Schrift (12–13 pt). Auf weißem Grund ist der Kontrast schwach (F18F01). Fix: Textfarbe dunkel setzen oder etwas größer machen.
- N-03 Folie 10, Offene Punkte: Die Frage lautet "Sind die Daten 2027/2028 Plan- oder Istwerte?". Das ist eine andere Formulierung als der Standardsatz. Fix: Standardsatz wörtlich übernehmen (falls einheitliche Formulierung gewünscht).
- Hinweis: Im LibreOffice-Rendering erscheinen Labels mit US-Tausendertrenner. In PowerPoint mit deutscher Spracheinstellung sollte es 1.234 € sein (nicht geprüft).


## onepager

# Nachprüfung One-Pager (Worktree 7d49adf)

## Status OP-01 bis OP-07
- OP-01 behoben: keine Stildefinition < 11 pt mehr; Runs 11/13/17/22 pt.
- OP-02 NICHT behoben (niedrig): Tabelle hat tblLayout fixed, aber "Prozess-Filtration-Systeme" und "Seoul Electronics Corporation Ltd" brechen weiterhin um (Rendering LibreOffice). Fix: gridCol/Zellbreiten anpassen (Produktspalte ca. 7,0 cm, Land ca. 3,6 cm).
- OP-03 behoben: Empfehlung belegt (Magyar Ipari Megoldások Kft.: 14.781 € Fertigungskosten gesamt bei 12.322 € Umsatz; stimmt mit je_zulieferer kosten_gesamt 14.780,84 / umsatz 12.322,00 überein und ist der Zulieferer mit den höchsten Kosten).
- OP-04 behoben: Satz wörtlich "Datenzeitraum 2027–2028; ob es sich um Plan- oder Istwerte handelt, ist noch offen." vorhanden.
- OP-05 NICHT behoben (niedrig): Dokumentsprache weiterhin en-US (styles.xml). Fix: w:lang de-DE.
- OP-06 NICHT behoben (niedrig): Quelle-Zeile nennt weiter "model/kennzahlen.json". Fix: lesbare Quellenangabe.
- OP-07 erledigt: ganze Euro, 1 Nachkommastelle bei %, Hinweis "Beträge auf ganze Euro gerundet".

## Neue Regeln
- "Fertigungskosten gesamt" für die Summe: umgesetzt (Auffälligkeiten, Empfehlung, Quelle). Kleinigkeit (niedrig): im Fließtext der Empfehlung steht zweimal nur "Fertigungskosten" für die Summe ("Fertigungskosten und Preise prüfen", "solange die Fertigungskosten den Umsatz übersteigen"); streng nach Regel "Fertigungskosten gesamt".
- Einzelkostenart: im One-Pager nicht vorhanden (keine Kostenart "Fertigungsprozess"/"Fertigung" genannt), nichts anzugleichen.

## Regressionen
Keine: genau 1 A4-Seite (PDF 1 Seite, 595x842 pt, PNG gesichtet), Calibri, alle Zahlen weiterhin identisch zu kennzahlen.json (geprüft: Umsatz, Jahre, Länder, Produkte, Marge −86.183 € / −22,1 %, 122,1 %, 746, neu 14.781 €/12.322 €).




# Abschlussprüfung (dritter Durchlauf)

Geprüfte Stände: Excel f417e69, Dashboard 53c9fd0, Präsentation b48d779, One-Pager 3fad4ca. Gemeldet werden nur Befunde ab mittel und Inkonsistenzen: keine.

| Deliverable | PR | Freigabereif | Anmerkung |
|---|---|---|---|
| Excel | #5 | ja | 1.434 Kennzahlwerte nach Neuberechnung ohne Abweichung, keine Fehlerwerte, build.py und pruefe() laufen. Auffälligkeits-Text nutzt FIXED() und hängt von der Excel-Sprache ab (deutsches Excel zeigt korrekt). |
| Dashboard | #4 | ja | KPIs, Filter, Konsole, 1440/390 px in Ordnung. Zulieferertabelle bewusst in Cent. |
| Präsentation | #3 | ja | 8 Diagramme und Notizen stimmen; „Kostenart Fertigungsprozess“ einheitlich mit Excel. Untere Hälfte Folie 2/5/10 leer (Gestaltung, niedrig). |
| One-Pager | #2 | ja | 1 A4-Seite, ≥ 11 pt, Zahlen stimmen. |

Offen bleibt nur die fachliche Frage, ob 2027/2028 Plan- oder Istwerte sind (in allen Deliverables mit dem Standardsatz gekennzeichnet).
