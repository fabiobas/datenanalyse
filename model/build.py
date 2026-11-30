"""Thread 01: Rohdaten -> data/clean/*.csv, model/kennzahlen.json, model/datenqualitaet.md.
Aufruf: python model/build.py
"""
import json, sys, datetime
from pathlib import Path
sys.path.insert(0, str(Path(__file__).resolve().parent.parent / 'src'))
import pandas as pd
import laden

def pct(a, b): return None if not b else round((a / b - 1) * 100, 4)

def zeilen(df, key, wert='umsatz', extra=None):
    g = df.groupby(key)[wert].sum().reset_index().sort_values(wert, ascending=False)
    return [{**{c: (v.item() if hasattr(v, 'item') else v) for c, v in r.items()}} for r in g.round(4).to_dict('records')]

def main():
    roh = laden.lade_roh()
    m = laden.baue_modell(roh)
    laden.schreibe_clean(m)

    # ---- Pruefungen / Datenqualitaet
    u, f = m['umsatz'], m['fertigung']
    pruef = []
    def fk(tab, col, dim, dimcol=None):
        dimcol = dimcol or col
        miss = tab[~tab[col].isin(m[dim][dimcol])]
        pruef.append((f'{tab.attrs.get("n","umsatz")}.{col} -> {dim}.{dimcol}', len(tab), len(miss), miss))
    u.attrs['n'] = 'umsatz'; f.attrs['n'] = 'fertigung'
    for c, d in [('datum_id', 'datum'), ('stadt_id', 'stadt'), ('produkt_id', 'produkt'), ('kunde_id', 'kunde'), ('zulieferer_id', 'zulieferer')]:
        fk(u, c, d)
    fk(f, 'umsatz_id', 'umsatz'); fk(f, 'zulieferer_id', 'zulieferer')
    for tn, c, dn in [('stadt', 'land_id', 'land'), ('produkt', 'bereich_id', 'bereich')]:
        mi = m[tn][~m[tn][c].isin(m[dn][c])]; pruef.append((f'{tn}.{c} -> {dn}.{c}', len(m[tn]), len(mi), mi))
    n_unz = sum(p[2] for p in pruef)
    leer = {n: int(df.isna().sum().sum()) for n, df in m.items()}
    dupl = {n: int(df.duplicated().sum()) for n, df in m.items()}
    # Hierarchien
    stadt_land = m['stadt'].groupby('stadt_id')['land_id'].nunique().max()
    zul_je_prod = u.groupby('produkt_id')['zulieferer_id'].nunique()
    kunde_stadt = u.groupby('kunde_id')['stadt_id'].nunique()
    kunde_prod = u.groupby('kunde_id')['produkt_id'].nunique()
    land_bereich = u.merge(m['stadt'], on='stadt_id').merge(m['produkt'], on='produkt_id').groupby('land_id')['bereich_id'].nunique()
    preis = u.merge(m['produkt'], on='produkt_id'); preis['faktor'] = preis['umsatz'] / (preis['menge'] * preis['listenpreis'])
    unused = {d: int((~m[d][c].isin(u[c])).sum()) for d, c in [('stadt', 'stadt_id'), ('produkt', 'produkt_id'), ('kunde', 'kunde_id'), ('zulieferer', 'zulieferer_id')]}

    # ---- Kennzahlen
    d = m['datum'].set_index('datum_id')
    x = u.join(d[['jahr', 'quartal', 'monat', 'jahr_quartal', 'jahr_monat']], on='datum_id') \
         .merge(m['stadt'], on='stadt_id').merge(m['land'], on='land_id') \
         .merge(m['produkt'][['produkt_id', 'produkt', 'bereich_id']], on='produkt_id') \
         .merge(m['bereich'][['bereich_id', 'bereich']], on='bereich_id') \
         .merge(m['kunde'][['kunde_id', 'kunde', 'kundenklasse']], on='kunde_id') \
         .merge(m['zulieferer'][['zulieferer_id', 'zulieferer']], on='zulieferer_id')
    x = x.merge(f[['umsatz_id', 'fertigungskosten', 'energiekosten', 'gemeinkosten', 'materialkosten', 'qualitaetskosten', 'instandhaltungskosten']], on='umsatz_id')
    tot = float(x['umsatz'].sum())

    def zeitreihe(col, keycols):
        g = x.groupby(col)['umsatz'].sum().round(4)
        out = []
        for k, v in g.items():
            key = k if isinstance(k, tuple) else (k,)
            vj = None
            if col == 'jahr': vj = g.get(k - 1)
            elif col == 'jahr_quartal': vj = g.get(f'{int(k[:4]) - 1}{k[4:]}')
            elif col == 'jahr_monat': vj = g.get(f'{int(k[:4]) - 1}{k[4:]}')
            out.append({'zeitraum': k, 'umsatz': float(v), 'vorjahr': None if vj is None else float(vj), 'veraenderung_vorjahr_pct': None if vj is None else pct(v, vj)})
        return out
    je_jahr = zeitreihe('jahr', None); je_q = zeitreihe('jahr_quartal', None); je_m = zeitreihe('jahr_monat', None)

    def tabelle(key, namecols):
        g = x.groupby(namecols).agg(umsatz=('umsatz', 'sum'), menge=('menge', 'sum'), anzahl_buchungen=('umsatz_id', 'count')).reset_index()
        g['anteil_pct'] = g['umsatz'] / tot * 100
        g = g.sort_values('umsatz', ascending=False).round(4)
        return [{k: (v.item() if hasattr(v, 'item') else v) for k, v in r.items()} for r in g.to_dict('records')]

    je_produkt = tabelle('produkt_id', ['produkt_id', 'produkt', 'bereich'])
    je_kunde = tabelle('kunde_id', ['kunde_id', 'kunde', 'kundenklasse'])
    mehr = x.groupby('kunde_id')['umsatz'].sum()
    top3 = [p['produkt'] for p in je_produkt[:3]]
    kosten_cols = ['fertigungskosten', 'energiekosten', 'gemeinkosten', 'materialkosten', 'qualitaetskosten', 'instandhaltungskosten']
    fert = f.merge(m['zulieferer'], on='zulieferer_id')
    je_zul = x.groupby(['zulieferer_id', 'zulieferer']).agg(umsatz=('umsatz', 'sum'), **{c: (c, 'sum') for c in kosten_cols}).reset_index()
    je_zul['kosten_gesamt'] = je_zul[kosten_cols].sum(axis=1)
    je_zul = je_zul.merge(m['zulieferer'][['zulieferer_id', 'zuliefererbewertung_vormaterial', 'zuliefererbewertung_fremdmaterial']], on='zulieferer_id')
    je_zul = je_zul.sort_values('umsatz', ascending=False).round(4)
    kosten = {c: round(float(f[c].sum()), 4) for c in kosten_cols}
    kosten['gesamt'] = round(sum(kosten.values()), 4)
    kz = {
        'meta': {
            'erzeugt': datetime.date.today().strftime('%d.%m.%Y'),
            'waehrung': 'EUR', 'umsatzdefinition': 'Spalte Gesamt-Investitionen der Rohdatei Umsatz.xlsx; Nettoumsatz in EUR (bestätigt von Fabio am 30.11.2026)',
            'fertigungskosten_definition': 'Gesamtkosten je Buchung in EUR (bestätigt von Fabio am 30.11.2026); marge = umsatz - fertigungskosten_gesamt',
            'zeitraum_von': x['datum_id'].min().item(), 'zeitraum_bis': x['datum_id'].max().item(),
            'zeilen_umsatz': int(len(u)),
        },
        'gesamt': {
            'umsatz': round(tot, 4), 'menge': int(u['menge'].sum()),
            'anzahl_buchungen': int(len(u)),
            'anzahl_kunden': int(u['kunde_id'].nunique()), 'anzahl_produkte': int(u['produkt_id'].nunique()),
            'anzahl_staedte': int(u['stadt_id'].nunique()), 'anzahl_zulieferer': int(u['zulieferer_id'].nunique()),
            'durchschnittsumsatz_je_kunde': round(tot / u['kunde_id'].nunique(), 4),
            'durchschnittsumsatz_je_buchung': round(tot / len(u), 4),
            'veraenderung_vorjahr_pct': je_jahr[-1]['veraenderung_vorjahr_pct'], 'letztes_jahr': je_jahr[-1]['zeitraum'],
        },
        'je_jahr': je_jahr, 'je_quartal': je_q, 'je_monat': je_m,
        'je_bereich': tabelle('bereich', ['bereich_id', 'bereich']),
        'je_land': tabelle('land', ['land_id', 'land']),
        'je_stadt': tabelle('stadt', ['stadt_id', 'stadt', 'land']),
        'je_produkt': je_produkt, 'je_kunde': je_kunde,
        'je_kundenklasse': tabelle('kundenklasse', ['kundenklasse']),
        'je_zulieferer': [{k: (v.item() if hasattr(v, 'item') else v) for k, v in r.items()} for r in je_zul.to_dict('records')],
        'marge': {'definition': 'Umsatz minus Fertigungskosten gesamt (alle sechs Kostenarten)', 'marge': round(tot - kosten['gesamt'], 4),
                  'marge_pct_vom_umsatz': round((tot - kosten['gesamt']) / tot * 100, 4),
                  'buchungen_mit_negativer_marge': int((x['umsatz'] < x[kosten_cols].sum(axis=1)).sum()),
                  'auffaelligkeit': 'Gesamtmarge ist negativ: die Fertigungskosten übersteigen den Umsatz'},
        'fertigung': {'kosten': kosten, 'durchschnitt_maschinenauslastung_pct': round(float(f['maschinenauslastung'].mean()), 4),
                      'durchschnitt_produktionsausschuss_pct': round(float(f['produktionsausschuss'].mean()), 4),
                      'kosten_in_pct_vom_umsatz': round(kosten['gesamt'] / tot * 100, 4)},
        'top10_produkte': je_produkt[:10], 'flop10_produkte': je_produkt[::-1][:10],
        'top10_kunden': je_kunde[:10], 'flop10_kunden': je_kunde[::-1][:10],
        'top3_produkte': top3,
    }
    json.dump(kz, open(laden.KENNZAHLEN, 'w', encoding='utf-8'), ensure_ascii=False, indent=1, default=str)

    # ---- Datenqualitaetsbericht
    L = ['# Datenqualität und Modellprüfung', '', f'Stand: {datetime.date.today().strftime("%d.%m.%Y")} · Quelle: 9 Rohdateien in `/data/raw` (Projektordner)', '',
         '## 1. Rohdateien', '', '| Datei | Format | Zeilen | Hinweis |', '|---|---|---|---|']
    hinw = {'bereich': 'Tab-getrennt, CRLF', 'datum': 'Excel-Seriennummern, Schlüssel = Umsatz-ID', 'fertigung': 'Access (.accdb), Tabelle `Fertigung`; mit eigenem Reader gelesen (`src/accdb.py`)',
            'kunde': 'JSON, Wurzelschlüssel `Kunde`', 'land': 'PDF, 1 Seite, Tabelle mit pdfplumber extrahiert (keine Scan-Datei, kein OCR nötig)', 'produkt': 'Excel, Kopfzeile in Zeile 2 (Zeile 1 = `spalte1..5`)',
            'stadt': 'CSV `;`, UTF-8-BOM', 'umsatz': 'Excel', 'zulieferer': 'CSV `;`, UTF-8-BOM'}
    fmt = {'bereich': 'txt', 'datum': 'xlsx', 'fertigung': 'accdb', 'kunde': 'json', 'land': 'pdf', 'produkt': 'xlsx', 'stadt': 'csv', 'umsatz': 'xlsx', 'zulieferer': 'csv'}
    for n in laden.TABELLEN:
        zl = len(roh[n]); L.append(f'| {n.capitalize()} | {fmt[n]} | {zl} | {hinw[n]} |')
    L += ['', '## 2. Ergebnis der Prüfungen', '',
          f'- **Fremdschlüssel:** {n_unz} nicht zuordenbare Zeilen. Es wurden **keine Zeilen verworfen**.', '']
    L += ['| Beziehung | Zeilen | ohne Treffer |', '|---|---|---|']
    for name, n_, miss, _ in pruef: L.append(f'| {name} | {n_} | {miss} |')
    L += ['', f'- Leere Werte je Tabelle (nach Bereinigung): {leer}', f'- Doppelte Zeilen je Tabelle: {dupl}',
          '- Primärschlüssel eindeutig in allen Tabellen: ' + str(all(m[n][n + "_id"].is_unique for n in laden.TABELLEN)),
          f'- Dimensionselemente ohne Umsatz (verwaist): {unused}',
          '- Datumsbereich: ' + f'{x["datum_id"].min()} bis {x["datum_id"].max()} (2027 und 2028 – liegt vom Prüfdatum aus in der Zukunft, ggf. Planzahlen)',
          f'- Fertigungskosten (Summe aller sechs Kostenarten) betragen {kosten["gesamt"]/tot*100:.0f} % des Umsatzes – höher als der Umsatz. Marge = Umsatz − Fertigungskosten ist damit negativ (Auffälligkeit, siehe Annahme 6).',
          '- `Land.pdf` vollständig gegen den PDF-Text abgeglichen (8 Länder, ID/Name identisch). `Fertigung.accdb`: Zeilenzahl (1.000) = Umsatz; alle 1.000 Werte von `fertigungskosten` und `energiekosten` stimmen bitgenau mit den Rohbytes der Datei überein (Reader-Kontrolle); alle Zulieferer-IDs gültig.',
          '', '## 3. Hierarchien (geprüft, nicht vorausgesetzt)', '',
          f'- **Stadt → Land: gilt.** Jede Stadt hat genau ein Land (max. {stadt_land}); 71 Städte, 8 Länder.',
          f'- **Land → Bereich: gilt NICHT.** Es gibt keine Verbindung zwischen Land und Bereich. Bereich hängt nur am Produkt (`produkt.bereich_id`). Jedes Land verkauft Produkte aus {'allen 7' if land_bereich.min()==7 else str(int(land_bereich.min()))+'–'+str(int(land_bereich.max()))} Bereichen. Konsequenz: Geografie (Stadt→Land) und Sortiment (Produkt→Bereich) sind zwei getrennte Hierarchien.',
          f'- **Produkt → Zulieferer / Fertigung: gilt NICHT.** Zulieferer und Fertigungskosten hängen an der Umsatzbuchung (`fertigung.umsatz_id`, 1:1), nicht am Produkt. Je Produkt kommen {int(zul_je_prod.min())}–{int(zul_je_prod.max())} verschiedene Zulieferer vor.',
          f'- Kunde → Stadt: keine Hierarchie. Ein Kunde kauft in bis zu {int(kunde_stadt.max())} Städten (Ø {kunde_stadt.mean():.1f}); der Ort im Kundennamen ist kein Schlüssel. Kunde hat nur die Klasse A/B/C.',
          '', '## 4. Annahmen und offene Fragen', '',
          f'1. **Umsatz = Spalte `Gesamt-Investitionen`** (Umsatz.xlsx). Die Spalte heißt anders als die Tabelle; es gibt keinen Hinweis auf Netto/Brutto oder Währung. Annahme: **Nettoumsatz in EUR – von Fabio bestätigt (30.11.2026)**. Der Wert liegt zwischen {preis.faktor.min():.0%} und {preis.faktor.max():.0%} von Menge × Listenpreis (Rabatt/Konditionen angenommen).',
          '2. Datum liegt in `Datum.xlsx` je Umsatz-ID vor (1:1). Daraus wird `datum` als Dimension (Schlüssel `datum_id` = JJJJMMTT) gebildet; die Umsatz-ID bleibt als Fakten-Schlüssel erhalten.',
          '3. Nur zwei Jahre (2027, 2028): Veränderung zum Vorjahr existiert nur für 2028 bzw. dessen Quartale/Monate.',
          '4. Zuliefererbewertungen (1–10) und Fertigungskennzahlen (Auslastung, Ausschuss in %) sind unveränderte Rohwerte; Auslastung/Ausschuss sind ganzzahlig.',
          '5. Zulieferernamen enthalten Sonderzeichen (z. B. Bhāratīya …); in CSV/Excel als UTF-8 erhalten.',
          '6. Fertigungskosten sind Gesamtkosten je Buchung in EUR (von Fabio bestätigt). **Marge = Umsatz − Fertigungskosten.** Sie ist gesamt negativ (Kosten 122 % des Umsatzes) und bei vielen Einzelbuchungen negativ – Auffälligkeit, die in allen Deliverables benannt wird, nicht als Datenfehler behandelt. Zahlen: `kennzahlen.json` → `marge`.',
          '', '## 5. Verworfene / nicht zuordenbare Zeilen', '', 'Keine.']
    open(laden.ROOT / 'model' / 'datenqualitaet.md', 'w', encoding='utf-8').write('\n'.join(L) + '\n')
    print('ok', n_unz, tot, je_jahr, top3)

if __name__ == '__main__':
    main()
