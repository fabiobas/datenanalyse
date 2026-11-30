"""Einlesen, Bereinigen und Laden der Vertriebsdaten (Thread 01).

Rohdaten: Verzeichnis RAW (Standard /mnt/project-files, per Umgebungsvariable DATA_RAW aenderbar).
Bereinigte Tabellen: data/clean/<tabelle>.csv (UTF-8, ',' getrennt, '.' Dezimal).

    from src.laden import lade_clean, lade_kennzahlen
"""
import json, os, re, sys
from pathlib import Path
import pandas as pd

ROOT = Path(__file__).resolve().parent.parent
RAW = Path(os.environ.get('DATA_RAW', '/mnt/project-files'))
CLEAN = ROOT / 'data' / 'clean'
KENNZAHLEN = ROOT / 'model' / 'kennzahlen.json'
sys.path.insert(0, str(Path(__file__).resolve().parent))

TABELLEN = ['bereich', 'datum', 'fertigung', 'kunde', 'land', 'produkt', 'stadt', 'umsatz', 'zulieferer']
_UML = str.maketrans({'ä': 'ae', 'ö': 'oe', 'ü': 'ue', 'Ä': 'Ae', 'Ö': 'Oe', 'Ü': 'Ue', 'ß': 'ss'})


def snake(name):
    s = str(name).translate(_UML)
    s = re.sub(r'[^0-9A-Za-z]+', '_', s).strip('_')
    return s.lower()


def _norm(df):
    df = df.copy()
    df.columns = [snake(c) for c in df.columns]
    return df


def lade_roh():
    """Liest alle neun Rohdateien; liefert Dict name -> DataFrame (Spalten bereits snake_case)."""
    from accdb import Accdb
    import pdfplumber
    r = {}
    r['bereich'] = _norm(pd.read_csv(RAW / 'Bereich.txt', sep='\t', encoding='utf-8-sig'))
    r['datum'] = _norm(pd.read_excel(RAW / 'Datum.xlsx'))
    r['fertigung'] = _norm(Accdb(RAW / 'Fertigung.accdb').read('Fertigung'))
    r['kunde'] = _norm(pd.DataFrame(json.load(open(RAW / 'Kunde.json', encoding='utf-8'))['Kunde']))
    with pdfplumber.open(RAW / 'Land.pdf') as pdf:
        t = [row for pg in pdf.pages for tb in pg.extract_tables() for row in tb]
    r['land'] = _norm(pd.DataFrame(t[1:], columns=t[0]))
    p = pd.read_excel(RAW / 'Produkt.xlsx')  # Zeile 1 = spalte1..5, echte Kopfzeile = erste Datenzeile
    p.columns = p.iloc[0]; p = p.iloc[1:].reset_index(drop=True)
    r['produkt'] = _norm(p)
    r['stadt'] = _norm(pd.read_csv(RAW / 'Stadt.csv', sep=';', encoding='utf-8-sig'))
    r['umsatz'] = _norm(pd.read_excel(RAW / 'Umsatz.xlsx'))
    r['zulieferer'] = _norm(pd.read_csv(RAW / 'Zulieferer.csv', sep=';', encoding='utf-8-sig'))
    return r


def baue_modell(r):
    """Bereinigt und verknuepft die Rohtabellen zum Sternschema. Liefert Dict tabelle -> DataFrame."""
    m = {}
    m['bereich'] = r['bereich'].set_axis(['bereich_id', 'bereichscode', 'bereich', 'beschreibung'], axis=1)
    m['land'] = r['land'].astype({'land_id': int}).rename(columns={'land': 'land'})
    st = r['stadt'].astype({'stadt_id': int, 'land_id': int})
    m['stadt'] = st
    k = r['kunde'].rename(columns={'kunde_id': 'kunde_id'}); m['kunde'] = k.astype({'kunde_id': int})
    pr = r['produkt'].astype({'produkt_id': int, 'bereich_id': int, 'preis': float}).rename(
        columns={'preis': 'listenpreis', 'produktbeschreibung': 'beschreibung'})
    m['produkt'] = pr
    m['zulieferer'] = r['zulieferer'].astype({'zulieferer_id': int})
    f = r['fertigung'].copy()
    for c in ['umsatz_id', 'zulieferer_id']: f[c] = f[c].astype(int)
    m['fertigung'] = f
    d = r['datum'].copy()
    d['datum'] = pd.to_datetime(d['datum'], unit='D', origin='1899-12-30')
    u = r['umsatz'].rename(columns={'gesamt_investitionen': 'umsatz'}).merge(d, on='umsatz_id', how='left')
    u = u.merge(f[['umsatz_id', 'zulieferer_id']], on='umsatz_id', how='left')
    u['datum_id'] = u['datum'].dt.strftime('%Y%m%d').astype(int)
    m['umsatz'] = u[['umsatz_id', 'datum_id', 'stadt_id', 'produkt_id', 'kunde_id', 'zulieferer_id', 'menge', 'umsatz']]
    dd = pd.DataFrame({'datum': sorted(u['datum'].unique())})
    dd['datum_id'] = dd['datum'].dt.strftime('%Y%m%d').astype(int)
    dd['jahr'] = dd['datum'].dt.year
    dd['quartal'] = dd['datum'].dt.quarter
    dd['monat'] = dd['datum'].dt.month
    dd['monatsname'] = dd['monat'].map(dict(enumerate(
        ['Januar', 'Februar', 'Maerz', 'April', 'Mai', 'Juni', 'Juli', 'August', 'September', 'Oktober', 'November', 'Dezember'], 1)))
    dd['jahr_quartal'] = dd['jahr'].astype(str) + '-Q' + dd['quartal'].astype(str)
    dd['jahr_monat'] = dd['datum'].dt.strftime('%Y-%m')
    dd['kalenderwoche'] = dd['datum'].dt.isocalendar().week.astype(int)
    dd['wochentag'] = dd['datum'].dt.dayofweek.map(dict(enumerate(['Montag', 'Dienstag', 'Mittwoch', 'Donnerstag', 'Freitag', 'Samstag', 'Sonntag'])))
    m['datum'] = dd[['datum_id', 'datum', 'jahr', 'quartal', 'monat', 'monatsname', 'jahr_quartal', 'jahr_monat', 'kalenderwoche', 'wochentag']]
    return m


def schreibe_clean(m):
    CLEAN.mkdir(parents=True, exist_ok=True)
    for n, df in m.items():
        out = df.copy()
        if n == 'datum': out['datum'] = out['datum'].dt.strftime('%Y-%m-%d')
        out.to_csv(CLEAN / f'{n}.csv', index=False, encoding='utf-8')


def lade_clean():
    """Liest die bereinigten Tabellen aus data/clean (Dict tabelle -> DataFrame)."""
    m = {n: pd.read_csv(CLEAN / f'{n}.csv', float_precision='round_trip') for n in TABELLEN}
    m['datum']['datum'] = pd.to_datetime(m['datum']['datum'])
    return m


def lade_kennzahlen():
    """Liest model/kennzahlen.json - die einzige Zahlenquelle fuer alle Deliverables."""
    return json.load(open(KENNZAHLEN, encoding='utf-8'))
