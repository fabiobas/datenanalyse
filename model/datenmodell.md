# Datenmodell (Vorschlag zur Freigabe)

Sternschema mit Fakt **umsatz** (1.000 Zeilen, Granularität: eine Umsatzbuchung). Alle Schlüssel heißen `<tabelle>_id`, Spalten in snake_case, keine Umlaute. Bereinigte Tabellen: `data/clean/<tabelle>.csv`.

```
                    datum ──┐
                            │ datum_id
 bereich ── produkt ────────┤
      bereich_id  produkt_id│
                            ├── umsatz (Fakt) ──── zulieferer
 land ──── stadt ───────────┤      │ zulieferer_id
      land_id   stadt_id    │      │ umsatz_id (1:1)
                            │      └── fertigung (Kosten je Buchung)
 kunde ─────────────────────┘ kunde_id
```

## Tabellen

| Tabelle | Rolle | Schlüssel | Fremdschlüssel | Zeilen |
|---|---|---|---|---|
| umsatz | Fakt | umsatz_id | datum_id, stadt_id, produkt_id, kunde_id, zulieferer_id | 1.000 |
| datum | Dimension | datum_id (JJJJMMTT) | – | 534 |
| produkt | Dimension | produkt_id | bereich_id | 15 |
| kunde | Dimension | kunde_id | – | 80 |
| stadt | Dimension | stadt_id | land_id | 71 |
| bereich | Hierarchiestufe zu produkt | bereich_id | – | 7 |
| land | Hierarchiestufe zu stadt | land_id | – | 8 |
| zulieferer | zusätzliche Dimension | zulieferer_id | – | 55 |
| fertigung | Kosten, 1:1 zu umsatz | fertigung_id | umsatz_id, zulieferer_id | 1.000 |

Messgrößen in `umsatz`: `umsatz` (= Rohspalte „Gesamt-Investitionen“, **netto, EUR – bestätigt**), `menge`.
`datum` enthält zusätzlich jahr, quartal, monat, monatsname, jahr_quartal, jahr_monat, kalenderwoche, wochentag.

## Abweichungen von den Erwartungen (Details: datenqualitaet.md)

1. **Land → Bereich existiert nicht.** Bereich hängt nur am Produkt. Es gibt zwei getrennte Hierarchien: Geografie Stadt → Land und Sortiment Produkt → Bereich.
2. **Produkt → Zulieferer/Fertigung existiert nicht.** Beide hängen an der einzelnen Umsatzbuchung. Deshalb steht `zulieferer_id` im Fakt und `fertigung` ist 1:1 mit `umsatz` verbunden. Auswertungen „je Zulieferer“ und „je Fertigung“ laufen über die Buchung, nicht über das Produkt.
3. **Datum** liegt als Zuordnung Umsatz-ID → Datum vor; daraus ist die Dimension `datum` abgeleitet.
4. Alle Fremdschlüssel finden ihre Dimension, keine Zeile wurde verworfen.

## Kennzahlen
`model/kennzahlen.json` (Erzeugung: `python model/build.py`). Gesamtumsatz 390.364,24 €, 2028 gegenüber 2027 +4,48 %, Top 3 Produkte: Prozess-Filtration-Systeme, Werkzeugfolie, Frontscheibenklebstoff.

## Festgelegte Definitionen (bestätigt von Fabio, 30.11.2026)
- Umsatz ist netto und in EUR.
- Fertigungskosten sind Gesamtkosten je Buchung in EUR.
- Marge = Umsatz − Fertigungskosten (gesamt). Sie ist negativ und wird als Auffälligkeit ausgewiesen (`kennzahlen.json` → `marge`).
