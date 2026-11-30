# Datenqualität und Modellprüfung

Stand: 30.11.2026 · Quelle: 9 Rohdateien in `/data/raw` (Projektordner)

## 1. Rohdateien

| Datei | Format | Zeilen | Hinweis |
|---|---|---|---|
| Bereich | txt | 7 | Tab-getrennt, CRLF |
| Datum | xlsx | 1000 | Excel-Seriennummern, Schlüssel = Umsatz-ID |
| Fertigung | accdb | 1000 | Access (.accdb), Tabelle `Fertigung`; mit eigenem Reader gelesen (`src/accdb.py`) |
| Kunde | json | 80 | JSON, Wurzelschlüssel `Kunde` |
| Land | pdf | 8 | PDF, 1 Seite, Tabelle mit pdfplumber extrahiert (keine Scan-Datei, kein OCR nötig) |
| Produkt | xlsx | 15 | Excel, Kopfzeile in Zeile 2 (Zeile 1 = `spalte1..5`) |
| Stadt | csv | 71 | CSV `;`, UTF-8-BOM |
| Umsatz | xlsx | 1000 | Excel |
| Zulieferer | csv | 55 | CSV `;`, UTF-8-BOM |

## 2. Ergebnis der Prüfungen

- **Fremdschlüssel:** 0 nicht zuordenbare Zeilen. Es wurden **keine Zeilen verworfen**.

| Beziehung | Zeilen | ohne Treffer |
|---|---|---|
| umsatz.datum_id -> datum.datum_id | 1000 | 0 |
| umsatz.stadt_id -> stadt.stadt_id | 1000 | 0 |
| umsatz.produkt_id -> produkt.produkt_id | 1000 | 0 |
| umsatz.kunde_id -> kunde.kunde_id | 1000 | 0 |
| umsatz.zulieferer_id -> zulieferer.zulieferer_id | 1000 | 0 |
| fertigung.umsatz_id -> umsatz.umsatz_id | 1000 | 0 |
| fertigung.zulieferer_id -> zulieferer.zulieferer_id | 1000 | 0 |
| stadt.land_id -> land.land_id | 71 | 0 |
| produkt.bereich_id -> bereich.bereich_id | 15 | 0 |

- Leere Werte je Tabelle (nach Bereinigung): {'bereich': 0, 'land': 0, 'stadt': 0, 'kunde': 0, 'produkt': 0, 'zulieferer': 0, 'fertigung': 0, 'umsatz': 0, 'datum': 0}
- Doppelte Zeilen je Tabelle: {'bereich': 0, 'land': 0, 'stadt': 0, 'kunde': 0, 'produkt': 0, 'zulieferer': 0, 'fertigung': 0, 'umsatz': 0, 'datum': 0}
- Primärschlüssel eindeutig in allen Tabellen: True
- Dimensionselemente ohne Umsatz (verwaist): {'stadt': 0, 'produkt': 0, 'kunde': 0, 'zulieferer': 0}
- Datumsbereich: 20270101 bis 20281231 (2027 und 2028 – liegt vom Prüfdatum aus in der Zukunft, ggf. Planzahlen)
- Fertigungskosten (Summe aller sechs Kostenarten) betragen 122 % des Umsatzes – höher als der Umsatz. Marge = Umsatz − Fertigungskosten ist damit negativ (Auffälligkeit, siehe Annahme 6).
- `Land.pdf` vollständig gegen den PDF-Text abgeglichen (8 Länder, ID/Name identisch). `Fertigung.accdb`: Zeilenzahl (1.000) = Umsatz; alle 1.000 Werte von `fertigungskosten` und `energiekosten` stimmen bitgenau mit den Rohbytes der Datei überein (Reader-Kontrolle); alle Zulieferer-IDs gültig.

## 3. Hierarchien (geprüft, nicht vorausgesetzt)

- **Stadt → Land: gilt.** Jede Stadt hat genau ein Land (max. 1); 71 Städte, 8 Länder.
- **Land → Bereich: gilt NICHT.** Es gibt keine Verbindung zwischen Land und Bereich. Bereich hängt nur am Produkt (`produkt.bereich_id`). Jedes Land verkauft Produkte aus allen 7 Bereichen. Konsequenz: Geografie (Stadt→Land) und Sortiment (Produkt→Bereich) sind zwei getrennte Hierarchien.
- **Produkt → Zulieferer / Fertigung: gilt NICHT.** Zulieferer und Fertigungskosten hängen an der Umsatzbuchung (`fertigung.umsatz_id`, 1:1), nicht am Produkt. Je Produkt kommen 34–43 verschiedene Zulieferer vor.
- Kunde → Stadt: keine Hierarchie. Ein Kunde kauft in bis zu 18 Städten (Ø 6.5); der Ort im Kundennamen ist kein Schlüssel. Kunde hat nur die Klasse A/B/C.

## 4. Annahmen und offene Fragen

1. **Umsatz = Spalte `Gesamt-Investitionen`** (Umsatz.xlsx). Die Spalte heißt anders als die Tabelle; es gibt keinen Hinweis auf Netto/Brutto oder Währung. Annahme: **Nettoumsatz in EUR – von Fabio bestätigt (30.11.2026)**. Der Wert liegt zwischen 40% und 90% von Menge × Listenpreis (Rabatt/Konditionen angenommen).
2. Datum liegt in `Datum.xlsx` je Umsatz-ID vor (1:1). Daraus wird `datum` als Dimension (Schlüssel `datum_id` = JJJJMMTT) gebildet; die Umsatz-ID bleibt als Fakten-Schlüssel erhalten.
3. Nur zwei Jahre (2027, 2028): Veränderung zum Vorjahr existiert nur für 2028 bzw. dessen Quartale/Monate.
4. Zuliefererbewertungen (1–10) und Fertigungskennzahlen (Auslastung, Ausschuss in %) sind unveränderte Rohwerte; Auslastung/Ausschuss sind ganzzahlig.
5. Zulieferernamen enthalten Sonderzeichen (z. B. Bhāratīya …); in CSV/Excel als UTF-8 erhalten.
6. Fertigungskosten sind Gesamtkosten je Buchung in EUR (von Fabio bestätigt). **Marge = Umsatz − Fertigungskosten.** Sie ist gesamt negativ (Kosten 122 % des Umsatzes) und bei vielen Einzelbuchungen negativ – Auffälligkeit, die in allen Deliverables benannt wird, nicht als Datenfehler behandelt. Zahlen: `kennzahlen.json` → `marge`.

## 5. Verworfene / nicht zuordenbare Zeilen

Keine.
