"""Erzeugt output/dashboard/dashboard.html (eine Datei, keine externen Abhaengigkeiten).

Zahlen: Faktentabelle aus src/laden.py (data/clean); Referenzwerte (Gesamt, Top 3) aus model/kennzahlen.json.
Die Kennzahlen im Browser werden aus den Fakten berechnet; build.py bricht ab, wenn der
ungefilterte Zustand von kennzahlen.json abweicht.
"""
import json, sys
from pathlib import Path

HIER = Path(__file__).resolve().parent
ROOT = HIER.parent.parent
sys.path.insert(0, str(ROOT))
sys.path.insert(0, str(ROOT / 'src'))
from src.laden import lade_clean, lade_kennzahlen
from src import stil

KOSTEN = ['fertigungskosten', 'energiekosten', 'gemeinkosten', 'materialkosten', 'qualitaetskosten', 'instandhaltungskosten']


def daten():
    m = lade_clean()
    kz = lade_kennzahlen()
    u = (m['umsatz']
         .merge(m['datum'][['datum_id', 'jahr', 'monat']], on='datum_id')
         .merge(m['stadt'], on='stadt_id').merge(m['land'], on='land_id')
         .merge(m['produkt'][['produkt_id', 'produkt', 'bereich_id']], on='produkt_id')
         .merge(m['bereich'][['bereich_id', 'bereich']], on='bereich_id')
         .merge(m['kunde'][['kunde_id', 'kunde']], on='kunde_id')
         .merge(m['zulieferer'][['zulieferer_id', 'zulieferer']], on='zulieferer_id')
         .merge(m['fertigung'][['umsatz_id'] + KOSTEN], on='umsatz_id'))
    u['kosten'] = u[KOSTEN].sum(axis=1)
    u['mi'] = (u['jahr'] - 2027) * 12 + u['monat'] - 1  # Monatsindex ab Jan 2027
    assert len(u) == kz['meta']['zeilen_umsatz'], 'Zeilenzahl weicht ab'

    def codes(spalte):
        namen = sorted(u[spalte].unique(), key=lambda s: str(s).lower())
        return namen, u[spalte].map({n: i for i, n in enumerate(namen)}).tolist()

    dims, spalten = {}, {}
    for s in ['bereich', 'land', 'stadt', 'produkt', 'kunde', 'zulieferer']:
        dims[s], spalten[s] = codes(s)
    zeilen = [[spalten['bereich'][i], spalten['land'][i], spalten['stadt'][i], spalten['produkt'][i],
               spalten['kunde'][i], spalten['zulieferer'][i], int(r.mi), int(r.menge),
               float(r.umsatz), float(r.kosten)] for i, r in enumerate(u.itertuples())]
    # Produkt -> Bereich fuer abhaengige Filter
    prod_bereich = [int(spalten['bereich'][u.index[u['produkt'] == p][0]]) for p in dims['produkt']]
    stadt_land = [int(spalten['land'][u.index[u['stadt'] == s][0]]) for s in dims['stadt']]
    ref = {'umsatz': kz['gesamt']['umsatz'], 'vorjahr_pct': kz['gesamt']['veraenderung_vorjahr_pct'],
           'kunden': kz['gesamt']['anzahl_kunden'], 'produkte': kz['gesamt']['anzahl_produkte'],
           'avg_kunde': kz['gesamt']['durchschnittsumsatz_je_kunde'], 'marge': kz['marge']['marge'],
           'marge_pct': kz['marge']['marge_pct_vom_umsatz'], 'top3': kz['top3_produkte'],
           'kosten': kz['fertigung']['kosten']['gesamt'], 'neg_buchungen': kz['marge']['buchungen_mit_negativer_marge'],
           'ausschuss': kz['fertigung']['durchschnitt_produktionsausschuss_pct'],
           'auslastung': kz['fertigung']['durchschnitt_maschinenauslastung_pct'],
           'erzeugt': kz['meta']['erzeugt']}
    return {'dims': dims, 'prodBereich': prod_bereich, 'stadtLand': stadt_land, 'rows': zeilen, 'ref': ref,
            'monate': ['%04d-%02d' % (2027 + i // 12, i % 12 + 1) for i in range(24)]}, kz


def main():
    d, kz = daten()
    # Selbstpruefung ungefiltert
    um = sum(r[8] for r in d['rows'])
    assert abs(um - kz['gesamt']['umsatz']) < 1e-3, (um, kz['gesamt']['umsatz'])
    css = ':root{' + ''.join(f'--{k}:{v};' for k, v in stil.FARBEN.items()) + '}'
    palette = json.dumps(stil.PALETTE)
    html = (HIER / 'vorlage.html').read_text(encoding='utf-8')
    html = (html.replace('/*FARBEN*/', css).replace('/*SCHRIFT*/', stil.SCHRIFT)
            .replace('__PALETTE__', palette)
            .replace('__DATEN__', json.dumps(d, ensure_ascii=False, separators=(',', ':'))))
    out = HIER / 'dashboard.html'
    out.write_text(html, encoding='utf-8')
    print(f'{out} geschrieben ({out.stat().st_size/1024:.0f} KB), Umsatz gesamt {stil.eur(um)}')


if __name__ == '__main__':
    main()
