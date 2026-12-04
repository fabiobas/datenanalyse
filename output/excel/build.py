"""Erzeugt output/excel/analyse.xlsx.

Datenblaetter = bereinigte Tabellen (data/clean), Blatt "Kennzahlen" besteht aus Excel-Formeln.
Die in kennzahlen.json berechneten Werte dienen nur als zwischengespeichertes Ergebnis
(Anzeige ohne Neuberechnung) und werden mit pruefe() gegen die Neuberechnung abgeglichen.
Aufruf: python output/excel/build.py
"""
import sys
from pathlib import Path
ROOT = Path(__file__).resolve().parent.parent.parent
sys.path.insert(0, str(ROOT)); sys.path.insert(0, str(ROOT / 'src'))
import xlsxwriter
from src.laden import lade_clean, lade_kennzahlen, TABELLEN
from src import stil

AUS = Path(__file__).resolve().parent / 'analyse.xlsx'
K = lade_kennzahlen()
T = lade_clean()
C = {k: stil.hex_ohne_raute(v) for k, v in stil.FARBEN.items()}
col = lambda i: xlsxwriter.utility.xl_col_to_name(i)

# Spaltenreihenfolge je Datenblatt (nur berechnete Spalten kommen dazu)
BERECHNET = {
    'umsatz': ['jahr', 'jahr_quartal', 'jahr_monat', 'land_id', 'bereich_id', 'kundenklasse', 'fertigungskosten_gesamt', 'marge'],
    'fertigung': ['kosten_gesamt'],
}
SPALTEN = {n: list(T[n].columns) for n in TABELLEN}
ALLE = {n: SPALTEN[n] + BERECHNET.get(n, []) for n in TABELLEN}
N = {n: len(T[n]) for n in TABELLEN}


def R(tab, spalte):
    """Absoluter Bereich der Datenzeilen einer Spalte, z. B. umsatz!$H$2:$H$1001"""
    c = col(ALLE[tab].index(spalte))
    return f"{tab}!${c}$2:${c}${N[tab] + 1}"


wb = xlsxwriter.Workbook(str(AUS), {'default_date_format': stil.XL_DATUM})
wb.set_properties({'title': 'Vertriebsdaten-Analyse', 'subject': 'Datenmodell und Kennzahlen', 'comments': 'Alle Zahlen aus model/kennzahlen.json / data/clean'})
base = {'font_name': stil.SCHRIFT, 'font_size': 11, 'font_color': C['text']}
F = lambda **kw: wb.add_format({**base, **kw})
f_text = F(); f_wrap = F(text_wrap=True, valign='top')
f_titel = F(font_size=20, bold=True, font_color=C['primaer'], font_name=stil.SCHRIFT_UEBERSCHRIFT)
f_h2 = F(font_size=14, bold=True, font_color=C['primaer'], font_name=stil.SCHRIFT_UEBERSCHRIFT, bottom=2, bottom_color=C['primaer'])
f_kopf = F(bold=True, font_color='#FFFFFF', bg_color=C['primaer'], border=1, border_color=C['linie'], text_wrap=True, valign='vcenter')
f_kopf_calc = F(bold=True, font_color='#FFFFFF', bg_color=C['sekundaer'], border=1, border_color=C['linie'], text_wrap=True, valign='vcenter')
f_grau = F(font_color=C['text_hell'], italic=True)
f_warn = F(bold=True, font_color=C['negativ'], bg_color='#FBEAE8', text_wrap=True, valign='top', border=1, border_color=C['negativ'])
f_hinweis = F(bg_color=C['flaeche'], text_wrap=True, valign='top', border=1, border_color=C['linie'])
FMT = {'eur': stil.XL_EUR, 'zahl': stil.XL_ZAHL, 'pct': '0.00%', 'datum': stil.XL_DATUM, 'dez': '#,##0.0',
       'id': '0', 'text': None}
_fc = {}
def fmt(kind, **kw):
    key = (kind, tuple(sorted(kw.items())))
    if key not in _fc:
        d = dict(kw)
        if FMT.get(kind): d['num_format'] = FMT[kind]
        _fc[key] = F(**d)
    return _fc[key]

# Blattreihenfolge: Info, Datenmodell, Kennzahlen, dann Datenblaetter
ws_info = wb.add_worksheet('Info'); ws_dm = wb.add_worksheet('Datenmodell'); ws_k = wb.add_worksheet('Kennzahlen')
WS = {n: wb.add_worksheet(n) for n in TABELLEN}
for w, c in ((ws_info, C['primaer']), (ws_dm, C['primaer']), (ws_k, C['akzent'])): w.set_tab_color('#' + c)
for w in WS.values(): w.set_tab_color('#' + C['sekundaer'])

# ---------------------------------------------------------------- Datenblaetter
KIND = {'datum': 'datum', 'umsatz': 'eur', 'menge': 'zahl', 'listenpreis': 'eur', 'marge': 'eur', 'fertigungskosten_gesamt': 'eur',
        'kosten_gesamt': 'eur', 'fertigungskosten': 'eur', 'energiekosten': 'eur', 'gemeinkosten': 'eur', 'materialkosten': 'eur',
        'qualitaetskosten': 'eur', 'instandhaltungskosten': 'eur', 'maschinenauslastung': 'zahl', 'produktionsausschuss': 'zahl'}
BREIT = {'beschreibung': 60, 'bereichscode': 16, 'kunde': 46, 'zulieferer': 44, 'produkt': 30, 'stadt': 22, 'land': 16}

def calc_formel(tab, spalte, r):
    """Formel (A1-Notation, Zeile r) fuer berechnete Spalten."""
    z = r + 1
    if tab == 'umsatz':
        a = lambda c: f"{col(ALLE['umsatz'].index(c))}{z}"
        return {
            'jahr': f"=INT({a('datum_id')}/10000)",
            'jahr_quartal': f'=INT({a("datum_id")}/10000)&"-Q"&ROUNDUP(MOD(INT({a("datum_id")}/100),100)/3,0)',
            'jahr_monat': f'=INT({a("datum_id")}/10000)&"-"&TEXT(MOD(INT({a("datum_id")}/100),100),"00")',
            'land_id': f"=INDEX({R('stadt','land_id')},MATCH({a('stadt_id')},{R('stadt','stadt_id')},0))",
            'bereich_id': f"=INDEX({R('produkt','bereich_id')},MATCH({a('produkt_id')},{R('produkt','produkt_id')},0))",
            'kundenklasse': f"=INDEX({R('kunde','kundenklasse')},MATCH({a('kunde_id')},{R('kunde','kunde_id')},0))",
            'fertigungskosten_gesamt': f"=INDEX({R('fertigung','kosten_gesamt')},MATCH({a('umsatz_id')},{R('fertigung','umsatz_id')},0))",
            'marge': f"={a('umsatz')}-{a('fertigungskosten_gesamt')}",
        }[spalte]
    if tab == 'fertigung':
        c0, c1 = col(ALLE['fertigung'].index('fertigungskosten')), col(ALLE['fertigung'].index('instandhaltungskosten'))
        return f"=SUM({c0}{z}:{c1}{z})"

def berechne_cache():
    """Erwartete Werte der berechneten Spalten (pandas), als gespeicherter Formelwert in der Datei."""
    u, f, st, pr, ku = T['umsatz'], T['fertigung'], T['stadt'], T['produkt'], T['kunde']
    f['kosten_gesamt'] = f[['fertigungskosten', 'energiekosten', 'gemeinkosten', 'materialkosten', 'qualitaetskosten', 'instandhaltungskosten']].sum(axis=1)
    u['jahr'] = u['datum_id'] // 10000
    mon = (u['datum_id'] // 100) % 100
    u['jahr_quartal'] = u['jahr'].astype(str) + '-Q' + ((mon + 2) // 3).astype(str)
    u['jahr_monat'] = u['jahr'].astype(str) + '-' + mon.astype(str).str.zfill(2)
    u['land_id'] = u['stadt_id'].map(st.set_index('stadt_id')['land_id'])
    u['bereich_id'] = u['produkt_id'].map(pr.set_index('produkt_id')['bereich_id'])
    u['kundenklasse'] = u['kunde_id'].map(ku.set_index('kunde_id')['kundenklasse'])
    u['fertigungskosten_gesamt'] = u['umsatz_id'].map(f.set_index('umsatz_id')['kosten_gesamt'])
    u['marge'] = u['umsatz'] - u['fertigungskosten_gesamt']
berechne_cache()

for n in TABELLEN:
    ws, df = WS[n], T[n]
    cols = []
    for c in ALLE[n]:
        calc = c in BERECHNET.get(n, [])
        k = 'id' if c.endswith('_id') else KIND.get(c, 'text')
        if c in ('jahr', 'land_id', 'bereich_id'): k = 'id'
        cols.append({'header': c, 'header_format': f_kopf_calc if calc else f_kopf, 'format': fmt(k, **({'text_wrap': False})),
                     'total_function': None})
    ws.add_table(0, 0, N[n], len(cols) - 1, {'name': 'tbl_' + n, 'style': 'Table Style Light 1', 'columns': cols, 'autofilter': True})
    for j, c in enumerate(SPALTEN[n]):
        k = 'id' if c.endswith('_id') else KIND.get(c, 'text')
        for i, v in enumerate(df[c].tolist()):
            if k == 'datum': ws.write_datetime(i + 1, j, v.to_pydatetime(), fmt('datum'))
            else: ws.write(i + 1, j, v, fmt(k))
    for c in BERECHNET.get(n, []):
        j = ALLE[n].index(c); k = KIND.get(c, 'text')
        if c in ('jahr', 'land_id', 'bereich_id'): k = 'id'
        for i, v in enumerate(df[c].tolist()):
            ws.write_formula(i + 1, j, calc_formel(n, c, i + 1), fmt(k), v)
    for j, c in enumerate(ALLE[n]):
        w = BREIT.get(c) or max(12, min(30, len(c) + 4))
        ws.set_column(j, j, w)
    if n == 'fertigung': ws.write_comment('D1', 'Kostenart Fertigungsprozess, nicht die Gesamtsumme. Gesamtsumme: Spalte kosten_gesamt.')
    if n == 'umsatz':
        j = ALLE[n].index('marge'); ws.conditional_format(1, j, N[n], j, {'type': 'cell', 'criteria': '<', 'value': 0, 'format': wb.add_format({'font_color': C['negativ']})})
    ws.set_row(0, 32); ws.freeze_panes(1, 1)

# ---------------------------------------------------------------- Kennzahlen
ws = ws_k
ws.set_column('A:A', 44); ws.set_column('B:B', 34); ws.set_column('C:N', 17)
ws.hide_gridlines(2)
ws.write('A1', 'Kennzahlen', f_titel)
ws.write('A2', 'Alle Werte werden per Formel aus den Datenblättern berechnet. Umsatz = netto in EUR. Datenzeitraum 2027–2028; ob es sich um Plan- oder Istwerte handelt, ist noch offen.', f_grau)
CHECK = []   # (Zelle, Sollwert aus kennzahlen.json, Beschreibung)
row = 3

def h2(text):
    global row
    ws.merge_range(row, 0, row, 9, text, f_h2); row += 1

def kopf(namen):
    global row
    for j, t in enumerate(namen): ws.write(row, j, t, f_kopf)
    ws.set_row(row, 32); row += 1

def cell(r, c): return f"{col(c)}{r + 1}"

def wf(r, c, formel, soll, kind, **kw):
    """Formel + Zwischenspeicher-Wert (soll aus kennzahlen.json); merkt sich den Soll-Wert zur Pruefung."""
    ws.write_formula(r, c, formel, fmt(kind, **kw), soll if soll is not None else '')
    if soll is not None: CHECK.append((cell(r, c), soll))

UMS = R('umsatz', 'umsatz'); G = K['gesamt']; M = K['marge']; FE = K['fertigung']

def auff_formel():
    """Auffaelligkeitstext als Formel (Zahlen aus Zellen, FIXED = Zahlenformat der Excel-Sprache)."""
    return ('=IF(' + pos['marge'] + '<0,"Auffälligkeit: Die Fertigungskosten übersteigen den Umsatz. Marge "&FIXED(' + pos['marge'] + ',2)&" € ("&FIXED(' + pos['margep'] + '*100,2)&" % vom Umsatz), bei "&'
            + pos['neg'] + '&" von "&' + pos['buch'] + '&" Buchungen negativ.","Keine negative Gesamtmarge.")')

def auff_text():
    return (f"Auffälligkeit: Die Fertigungskosten übersteigen den Umsatz. Marge {stil.zahl(M['marge'], 2)} € ({stil.zahl(M['marge_pct_vom_umsatz'], 2)} % vom Umsatz), bei "
            f"{M['buchungen_mit_negativer_marge']} von {G['anzahl_buchungen']} Buchungen negativ.")

# 1 Gesamt
h2('1  Gesamtkennzahlen'); kopf(['Kennzahl', 'Hinweis', 'Wert'])
pos = {}
def gz(key, label, hinweis, formel, soll, kind):
    global row
    ws.write(row, 0, label, f_text); ws.write(row, 1, hinweis, f_grau)
    wf(row, 2, formel, soll, kind, bold=True); pos[key] = cell(row, 2); row += 1
gz('umsatz', 'Umsatz gesamt', 'netto, EUR', f"=SUM({UMS})", G['umsatz'], 'eur')
gz('menge', 'Menge gesamt', 'Stück', f"=SUM({R('umsatz','menge')})", G['menge'], 'zahl')
gz('buch', 'Anzahl Buchungen', '', f"=COUNTA({R('umsatz','umsatz_id')})", G['anzahl_buchungen'], 'zahl')
gz('kunden', 'Anzahl Kunden', '', f"=COUNTA({R('kunde','kunde_id')})", G['anzahl_kunden'], 'zahl')
gz('prod', 'Anzahl Produkte', '', f"=COUNTA({R('produkt','produkt_id')})", G['anzahl_produkte'], 'zahl')
gz('stadt', 'Anzahl Städte', '', f"=COUNTA({R('stadt','stadt_id')})", G['anzahl_staedte'], 'zahl')
gz('zul', 'Anzahl Zulieferer', '', f"=COUNTA({R('zulieferer','zulieferer_id')})", G['anzahl_zulieferer'], 'zahl')
gz('dkunde', 'Durchschnittsumsatz je Kunde', 'Umsatz gesamt / Anzahl Kunden', f"={pos['umsatz']}/{pos['kunden']}", G['durchschnittsumsatz_je_kunde'], 'eur')
gz('dbuch', 'Durchschnittsumsatz je Buchung', '', f"={pos['umsatz']}/{pos['buch']}", G['durchschnittsumsatz_je_buchung'], 'eur')
vj_row = row
gz('vj', f"Veränderung zum Vorjahr ({G['letztes_jahr']} ggü. {G['letztes_jahr'] - 1})", 'aus Abschnitt 2', '=0', G['veraenderung_vorjahr_pct'] / 100, 'pct')
gz('fk', 'Fertigungskosten gesamt', 'Summe aller sechs Kostenarten, EUR', f"=SUM({R('fertigung','kosten_gesamt')})", FE['kosten']['gesamt'], 'eur')
gz('marge', 'Marge (Umsatz − Fertigungskosten)', 'AUFFÄLLIGKEIT: negativ', f"={pos['umsatz']}-{pos['fk']}", M['marge'], 'eur')
gz('margep', 'Marge in % vom Umsatz', '', f"={pos['marge']}/{pos['umsatz']}", M['marge_pct_vom_umsatz'] / 100, 'pct')
gz('kostp', 'Fertigungskosten in % vom Umsatz', '', f"={pos['fk']}/{pos['umsatz']}", FE['kosten_in_pct_vom_umsatz'] / 100, 'pct')
gz('neg', 'Buchungen mit negativer Marge', '', f'=COUNTIF({R("umsatz","marge")},"<0")', M['buchungen_mit_negativer_marge'], 'zahl')
gz('auslast', 'Ø Maschinenauslastung', 'Mittelwert aller Buchungen', f"=AVERAGE({R('fertigung','maschinenauslastung')})/100", FE['durchschnitt_maschinenauslastung_pct'] / 100, 'pct')
gz('ausschuss', 'Ø Produktionsausschuss', 'Mittelwert aller Buchungen', f"=AVERAGE({R('fertigung','produktionsausschuss')})/100", FE['durchschnitt_produktionsausschuss_pct'] / 100, 'pct')
ws.merge_range(row, 0, row, 5, '', f_warn)
ws.write_formula(row, 0, auff_formel(), f_warn, auff_text())
auff_ref = '$A$' + str(row + 1)
ws.set_row(row, 34); row += 2

# 2 Zeitverlauf
def zeit_abschnitt(titel, daten, spalte, vj_key):
    """spalte: Spalte in umsatz; vj_key(z) liefert den Vorjahres-Schluessel oder None."""
    global row
    h2(titel); kopf(['Zeitraum', 'Umsatz', 'Vorjahr', 'Veränderung zum Vorjahr'])
    first = row
    for d in daten:
        ws.write(row, 0, d['zeitraum'], fmt('text', align='left'))
        crit = cell(row, 0)
        wf(row, 1, f"=SUMIFS({UMS},{R('umsatz', spalte)},{crit})", d['umsatz'], 'eur')
        if d['vorjahr'] is None:
            ws.write(row, 2, '–', fmt('text', align='right')); ws.write(row, 3, '–', fmt('text', align='right'))
        else:
            vk = vj_key(d['zeitraum'])
            wf(row, 2, f"=SUMIFS({UMS},{R('umsatz', spalte)},{vk})", d['vorjahr'], 'eur')
            wf(row, 3, f"={cell(row,1)}/{cell(row,2)}-1", d['veraenderung_vorjahr_pct'] / 100, 'pct')
        row += 1
    ws.write(row, 0, 'Summe', F(bold=True, top=1)); 
    ws.write_formula(row, 1, f"=SUM({cell(first,1)}:{cell(row-1,1)})", fmt('eur', bold=True, top=1), G['umsatz'])
    row += 2
    return first

jahr_first = zeit_abschnitt('2  Umsatz je Jahr', K['je_jahr'], 'jahr', lambda z: z - 1)
# Vorjahresveraenderung der Gesamtkennzahlen auf die letzte Jahreszeile verweisen
ws.write_formula(vj_row, 2, f"={cell(jahr_first + len(K['je_jahr']) - 1, 3)}", fmt('pct', bold=True), G['veraenderung_vorjahr_pct'] / 100)
zeit_abschnitt('3  Umsatz je Quartal', K['je_quartal'], 'jahr_quartal', lambda z: f'"{int(z[:4]) - 1}{z[4:]}"')
zeit_abschnitt('4  Umsatz je Monat', K['je_monat'], 'jahr_monat', lambda z: f'"{int(z[:4]) - 1}{z[4:]}"')

ID_LBL = lambda k: k.replace('_id', '').capitalize() + '-ID'

# 5ff Dimensionen
def dim_abschnitt(nr, titel, daten, id_key, dim_tab, name_spalte, name_key, umsatz_fk, extras=(), anteil=True):
    """extras: Liste (Ueberschrift, json-key, formel(idzelle)->str, kind)."""
    global row
    h2(f'{nr}  {titel}')
    kopf([ID_LBL(id_key), name_key.capitalize()] + [e[0] for e in extras] + ['Umsatz', 'Menge', 'Buchungen', 'Anteil am Umsatz'])
    first = row; n = len(extras)
    for d in daten:
        ws.write(row, 0, d[id_key], fmt('id', align='left'))
        idz = cell(row, 0)
        wf(row, 1, f"=INDEX({R(dim_tab, name_spalte)},MATCH({idz},{R(dim_tab, id_key)},0))", d[name_key], 'text')
        for j, (_, k, fm, kind) in enumerate(extras): wf(row, 2 + j, fm(idz), d[k], kind)
        c0 = 2 + n; fk = R('umsatz', umsatz_fk)
        wf(row, c0, f"=SUMIFS({UMS},{fk},{idz})", d['umsatz'], 'eur')
        wf(row, c0 + 1, f"=SUMIFS({R('umsatz','menge')},{fk},{idz})", d['menge'], 'zahl')
        wf(row, c0 + 2, f"=COUNTIFS({fk},{idz})", d['anzahl_buchungen'], 'zahl')
        wf(row, c0 + 3, f"={cell(row, c0)}/{pos['umsatz']}", d['anteil_pct'] / 100, 'pct')
        row += 1
    last = row - 1; c0 = 2 + n
    ws.write(row, 0, 'Summe', F(bold=True, top=1)); ws.write(row, 1, '', F(top=1))
    for j in range(n): ws.write(row, 2 + j, '', F(top=1))
    ws.write_formula(row, c0, f"=SUM({cell(first,c0)}:{cell(last,c0)})", fmt('eur', bold=True, top=1), G['umsatz'])
    ws.write_formula(row, c0 + 1, f"=SUM({cell(first,c0+1)}:{cell(last,c0+1)})", fmt('zahl', bold=True, top=1), G['menge'])
    ws.write_formula(row, c0 + 2, f"=SUM({cell(first,c0+2)}:{cell(last,c0+2)})", fmt('zahl', bold=True, top=1), G['anzahl_buchungen'])
    ws.write_formula(row, c0 + 3, f"=SUM({cell(first,c0+3)}:{cell(last,c0+3)})", fmt('pct', bold=True, top=1), 1)
    row += 2
    return first, last, c0

dim_abschnitt(5, 'Umsatz je Bereich', K['je_bereich'], 'bereich_id', 'bereich', 'bereich', 'bereich', 'bereich_id')
dim_abschnitt(6, 'Umsatz je Land', K['je_land'], 'land_id', 'land', 'land', 'land', 'land_id')
dim_abschnitt(7, 'Umsatz je Stadt', K['je_stadt'], 'stadt_id', 'stadt', 'stadt', 'stadt', 'stadt_id',
              extras=[('Land', 'land', lambda z: f"=INDEX({R('land','land')},MATCH(INDEX({R('stadt','land_id')},MATCH({z},{R('stadt','stadt_id')},0)),{R('land','land_id')},0))", 'text')])
pf, pl, pc = dim_abschnitt(8, 'Umsatz je Produkt', K['je_produkt'], 'produkt_id', 'produkt', 'produkt', 'produkt', 'produkt_id',
              extras=[('Bereich', 'bereich', lambda z: f"=INDEX({R('bereich','bereich')},MATCH(INDEX({R('produkt','bereich_id')},MATCH({z},{R('produkt','produkt_id')},0)),{R('bereich','bereich_id')},0))", 'text')])
kf, kl, kc = dim_abschnitt(9, 'Umsatz je Kunde', K['je_kunde'], 'kunde_id', 'kunde', 'kunde', 'kunde', 'kunde_id',
              extras=[('Kundenklasse', 'kundenklasse', lambda z: f"=INDEX({R('kunde','kundenklasse')},MATCH({z},{R('kunde','kunde_id')},0))", 'text')])

# Kundenklasse
h2('10  Umsatz je Kundenklasse'); kopf(['Kundenklasse', '', 'Umsatz', 'Menge', 'Buchungen', 'Anteil am Umsatz'])
for d in K['je_kundenklasse']:
    ws.write(row, 0, d['kundenklasse'], fmt('text', align='left')); z = cell(row, 0); fk = R('umsatz', 'kundenklasse')
    wf(row, 2, f"=SUMIFS({UMS},{fk},{z})", d['umsatz'], 'eur')
    wf(row, 3, f"=SUMIFS({R('umsatz','menge')},{fk},{z})", d['menge'], 'zahl')
    wf(row, 4, f"=COUNTIFS({fk},{z})", d['anzahl_buchungen'], 'zahl')
    wf(row, 5, f"={cell(row,2)}/{pos['umsatz']}", d['anteil_pct'] / 100, 'pct'); row += 1
row += 1

# Top / Flop 10
def rang(nr, titel, daten, f, l, c, name_col, extra_col, extra_key, name_key, groesste):
    global row
    h2(f'{nr}  {titel}'); kopf(['Rang', name_key.capitalize(), 'Bereich' if extra_key == 'bereich' else 'Kundenklasse', 'Umsatz', 'Anteil am Umsatz'])
    rngU = f"${col(c)}${f+1}:${col(c)}${l+1}"
    rngN = f"${col(name_col)}${f+1}:${col(name_col)}${l+1}"
    rngE = f"${col(extra_col)}${f+1}:${col(extra_col)}${l+1}"
    fn = 'LARGE' if groesste else 'SMALL'
    for i, d in enumerate(daten, 1):
        ws.write(row, 0, i, fmt('id', align='left'))
        wf(row, 3, f"={fn}({rngU},{cell(row,0)})", d['umsatz'], 'eur')
        wf(row, 1, f"=INDEX({rngN},MATCH({cell(row,3)},{rngU},0))", d[name_key], 'text')
        wf(row, 2, f"=INDEX({rngE},MATCH({cell(row,3)},{rngU},0))", d[extra_key], 'text')
        wf(row, 4, f"={cell(row,3)}/{pos['umsatz']}", d['anteil_pct'] / 100, 'pct'); row += 1
    row += 1
rang(11, 'Top 10 Produkte', K['top10_produkte'], pf, pl, pc, 1, 2, 'bereich', 'produkt', True)
rang(12, 'Flop 10 Produkte (niedrigster Umsatz)', K['flop10_produkte'], pf, pl, pc, 1, 2, 'bereich', 'produkt', False)
rang(13, 'Top 10 Kunden', K['top10_kunden'], kf, kl, kc, 1, 2, 'kundenklasse', 'kunde', True)
rang(14, 'Flop 10 Kunden (niedrigster Umsatz)', K['flop10_kunden'], kf, kl, kc, 1, 2, 'kundenklasse', 'kunde', False)

# Zulieferer und Fertigung
h2('15  Umsatz und Fertigungskosten je Zulieferer')
KO = ['fertigungskosten', 'energiekosten', 'gemeinkosten', 'materialkosten', 'qualitaetskosten', 'instandhaltungskosten']
KOLBL = {'fertigungskosten': 'Kostenart Fertigungsprozess', 'energiekosten': 'Energiekosten', 'gemeinkosten': 'Gemeinkosten',
         'materialkosten': 'Materialkosten', 'qualitaetskosten': 'Qualitätskosten', 'instandhaltungskosten': 'Instandhaltungskosten'}
lbl = lambda k: KOLBL[k]
kopf(['Zulieferer-ID', 'Zulieferer', 'Umsatz'] + [lbl(k) for k in KO] + ['Fertigungskosten gesamt', 'Bewertung Vormaterial', 'Bewertung Fremdmaterial'])
zf = row
for d in K['je_zulieferer']:
    ws.write(row, 0, d['zulieferer_id'], fmt('id', align='left')); z = cell(row, 0)
    wf(row, 1, f"=INDEX({R('zulieferer','zulieferer')},MATCH({z},{R('zulieferer','zulieferer_id')},0))", d['zulieferer'], 'text')
    wf(row, 2, f"=SUMIFS({UMS},{R('umsatz','zulieferer_id')},{z})", d['umsatz'], 'eur')
    for j, k in enumerate(KO):
        wf(row, 3 + j, f"=SUMIFS({R('fertigung',k)},{R('fertigung','zulieferer_id')},{z})", d[k], 'eur')
    wf(row, 9, f"=SUM({cell(row,3)}:{cell(row,8)})", d['kosten_gesamt'], 'eur')
    wf(row, 10, f"=INDEX({R('zulieferer','zuliefererbewertung_vormaterial')},MATCH({z},{R('zulieferer','zulieferer_id')},0))", d['zuliefererbewertung_vormaterial'], 'zahl')
    wf(row, 11, f"=INDEX({R('zulieferer','zuliefererbewertung_fremdmaterial')},MATCH({z},{R('zulieferer','zulieferer_id')},0))", d['zuliefererbewertung_fremdmaterial'], 'zahl')
    row += 1
zl = row - 1
ws.write(row, 0, 'Summe', F(bold=True, top=1)); ws.write(row, 1, '', F(top=1))
sums = [G['umsatz']] + [FE['kosten'][k] for k in KO] + [FE['kosten']['gesamt']]
for j, s in enumerate(sums):
    c = 2 + j
    ws.write_formula(row, c, f"=SUM({cell(zf,c)}:{cell(zl,c)})", fmt('eur', bold=True, top=1), s)
row += 2

h2('16  Fertigungskosten gesamt nach Kostenart'); kopf(['Kostenart', '', 'Betrag', 'Anteil an Fertigungskosten gesamt', 'in % vom Umsatz'])
kz = row
for k in KO + ['gesamt']:
    ws.write(row, 0, (lbl(k) if k != 'gesamt' else 'Fertigungskosten gesamt'), F(bold=(k == 'gesamt')))
    fml = f"=SUM({R('fertigung','kosten_gesamt')})" if k == 'gesamt' else f"=SUM({R('fertigung',k)})"
    wf(row, 2, fml, FE['kosten'][k], 'eur', bold=(k == 'gesamt'))
    wf(row, 3, f"={cell(row,2)}/{pos['fk']}", FE['kosten'][k] / FE['kosten']['gesamt'], 'pct')
    wf(row, 4, f"={cell(row,2)}/{pos['umsatz']}", FE['kosten'][k] / G['umsatz'], 'pct'); row += 1
ws.freeze_panes(3, 0)
f_rot = wb.add_format({'font_color': C['negativ'], 'bold': True})
for z in (pos['marge'], pos['margep']): ws.conditional_format(z, {'type': 'cell', 'criteria': '<', 'value': 0, 'format': f_rot})

# ---------------------------------------------------------------- Datenmodell
ws = ws_dm; ws.hide_gridlines(2)
ws.set_column('A:A', 16); ws.set_column('B:B', 26); ws.set_column('C:C', 22); ws.set_column('D:D', 52); ws.set_column('E:E', 12); ws.set_column('F:F', 40)
ws.write('A1', 'Datenmodell', f_titel)
ws.merge_range('A2:F2', 'Sternschema: Fakt umsatz, Dimensionen datum, produkt, kunde, stadt (plus zulieferer und fertigung). Schlüssel <tabelle>_id, Spalten in snake_case.', f_grau)
r = 3
ws.merge_range(r, 0, r, 5, 'Tabellen', f_h2); r += 1
for j, t in enumerate(['Tabelle (Blatt)', 'Rolle', 'Primärschlüssel', 'Fremdschlüssel', 'Zeilen', 'Spalten']): ws.write(r, j, t, f_kopf)
r += 1
META = {
 'umsatz': ('Fakt', 'umsatz_id', 'datum_id, stadt_id, produkt_id, kunde_id, zulieferer_id'),
 'datum': ('Dimension', 'datum_id (JJJJMMTT)', '–'),
 'produkt': ('Dimension', 'produkt_id', 'bereich_id'),
 'kunde': ('Dimension', 'kunde_id', '–'),
 'stadt': ('Dimension', 'stadt_id', 'land_id'),
 'bereich': ('Hierarchiestufe zu produkt', 'bereich_id', '–'),
 'land': ('Hierarchiestufe zu stadt', 'land_id', '–'),
 'zulieferer': ('zusätzliche Dimension', 'zulieferer_id', '–'),
 'fertigung': ('Kosten, 1:1 zu umsatz', 'fertigung_id', 'umsatz_id, zulieferer_id'),
}
for n in ['umsatz', 'datum', 'produkt', 'kunde', 'stadt', 'bereich', 'land', 'zulieferer', 'fertigung']:
    a, b, c = META[n]
    ws.write_url(r, 0, f"internal:'{n}'!A1", F(font_color=C['sekundaer'], underline=1), n)
    ws.write(r, 1, a, f_text); ws.write(r, 2, b, f_text); ws.write(r, 3, c, f_text)
    ws.write_formula(r, 4, f"=COUNTA({R(n, ALLE[n][0])})", fmt('zahl'), N[n])
    ws.write(r, 5, ', '.join(SPALTEN[n]) + (' | berechnet: ' + ', '.join(BERECHNET[n]) if n in BERECHNET else ''), F(text_wrap=True, valign='top', font_color=C['text_hell']))
    ws.set_row(r, 32 if n in BERECHNET or len(SPALTEN[n]) > 8 else 18); r += 1
r += 1
ws.merge_range(r, 0, r, 5, 'Beziehungen (n : 1)', f_h2); r += 1
for j, t in enumerate(['Von', 'Spalte', 'Nach', 'Spalte', 'Ohne Treffer']): ws.write(r, j, t, f_kopf)
r += 1
for a, ac, b, bc in [('umsatz', 'datum_id', 'datum', 'datum_id'), ('umsatz', 'stadt_id', 'stadt', 'stadt_id'), ('umsatz', 'produkt_id', 'produkt', 'produkt_id'),
                     ('umsatz', 'kunde_id', 'kunde', 'kunde_id'), ('umsatz', 'zulieferer_id', 'zulieferer', 'zulieferer_id'),
                     ('fertigung', 'umsatz_id', 'umsatz', 'umsatz_id'), ('fertigung', 'zulieferer_id', 'zulieferer', 'zulieferer_id'),
                     ('stadt', 'land_id', 'land', 'land_id'), ('produkt', 'bereich_id', 'bereich', 'bereich_id')]:
    ws.write(r, 0, a, f_text); ws.write(r, 1, ac, f_text); ws.write(r, 2, b, f_text); ws.write(r, 3, bc, f_text)
    ws.write_formula(r, 4, f"=SUMPRODUCT(--(COUNTIF({R(b, bc)},{R(a, ac)})=0))", fmt('zahl'), 0); r += 1
r += 1
ws.merge_range(r, 0, r, 5, 'Hierarchien (geprüft)', f_h2); r += 1
for t in ['Geografie: Stadt → Land (gilt). Jede Stadt hat genau ein Land.',
          'Sortiment: Produkt → Bereich (gilt). Bereich hängt nur am Produkt.',
          'Land → Bereich gilt NICHT: jedes Land verkauft Produkte aus allen Bereichen.',
          'Produkt → Zulieferer/Fertigung gilt NICHT: Zulieferer und Fertigungskosten hängen an der einzelnen Buchung (fertigung.umsatz_id, 1:1).']:
    ws.merge_range(r, 0, r, 5, t, f_text); r += 1
ws.write(r + 1, 0, 'Berechnete Spalten (blaue Kopfzeile in den Datenblättern) sind Formeln und nicht Teil der Rohdaten.', f_grau)

# ---------------------------------------------------------------- Info
ws = ws_info; ws.hide_gridlines(2)
ws.set_column('A:A', 26); ws.set_column('B:B', 100)
ws.write('A1', 'Vertriebsdaten-Analyse', f_titel)
ws.write('A2', 'Excel-Arbeitsmappe zum Datenmodell', f_grau)
rows = [
 ('Stand', K['meta']['erzeugt']),
 ('Zeitraum', f"{stil.datum(__import__('datetime').datetime.strptime(str(K['meta']['zeitraum_von']), '%Y%m%d'))} bis {stil.datum(__import__('datetime').datetime.strptime(str(K['meta']['zeitraum_bis']), '%Y%m%d'))} (nur 2027 und 2028)"),
 ('Quelle', 'Neun Rohdateien (Bereich, Datum, Fertigung, Kunde, Land, Produkt, Stadt, Umsatz, Zulieferer), bereinigt und zu einem Datenmodell verknüpft. Alle Kennzahlen stimmen mit der zentralen Kennzahlen-Quelle des Projekts überein.'),
 ('Währung', f"{K['meta']['waehrung']}"),
 ('Umsatzdefinition', 'Nettoumsatz in EUR. Definition bestätigt (30.11.2026).'),
 ('Fertigungskosten', 'Gesamtkosten je Buchung in EUR (alle sechs Kostenarten). Marge = Umsatz − Fertigungskosten gesamt. Definition bestätigt (30.11.2026).'),
 ('Aufbau', 'Info → Datenmodell → Kennzahlen (Formeln) → je ein Blatt pro Tabelle (formatierte Excel-Tabelle, Filter in der Kopfzeile).'),
 ('Berechnete Spalten', 'In den Blättern umsatz und fertigung sind Spalten mit hellblauer Kopfzeile Formeln (Jahr, Quartal, Monat, Land, Bereich, Kundenklasse, Fertigungskosten gesamt, Marge). Sie ermöglichen die Auswertung im Blatt Kennzahlen.'),
 ('Datenqualität', 'Alle Schlüsselbeziehungen sind vollständig: 0 nicht zuordenbare Zeilen, keine Zeile verworfen (Prüfung im Blatt Datenmodell).'),
 ('Plan/Ist', 'Datenzeitraum 2027–2028; ob es sich um Plan- oder Istwerte handelt, ist noch offen. Veränderung zum Vorjahr existiert nur für 2028.'),
 ('Begriff Fertigungskosten', 'Fertigungskosten gesamt = Summe aller sechs Kostenarten je Buchung (Spalte kosten_gesamt). Die Spalte fertigungskosten im Blatt fertigung ist nur eine Kostenart (Kostenart Fertigungsprozess) und nicht die Gesamtsumme.'),
]
r = 3
for a, b in rows:
    ws.write(r, 0, a, F(bold=True, valign='top')); ws.write(r, 1, b, f_wrap)
    ws.set_row(r, 18 * (1 + len(b) // 95)); r += 1
r += 1
ws.write(r, 0, 'Auffälligkeit', F(bold=True, font_color=C['negativ'], valign='top'))
ws.write_formula(r, 1, '=Kennzahlen!' + auff_ref + '&" Kein Datenfehler, sondern ein Befund."', f_warn, auff_text() + ' Kein Datenfehler, sondern ein Befund.')
ws.set_row(r, 52)
ws.activate()

wb.close()

def pruefe():
    """Neuberechnung mit LibreOffice. Verglichen werden (a) die in der Datei gespeicherten Werte aller Formelzellen mit der
    Neuberechnung (Cache stimmt) und (b) die neu berechneten Excel-Werte mit kennzahlen.json bzw. den Datenblaettern."""
    import subprocess, tempfile, openpyxl
    wbk = openpyxl.load_workbook(AUS); roh = openpyxl.load_workbook(AUS, data_only=True)
    assert wbk.sheetnames[:3] == ['Info', 'Datenmodell', 'Kennzahlen'] and all(n in wbk.sheetnames for n in TABELLEN)
    for n in TABELLEN: assert len(wbk[n].tables) == 1 and wbk[n].max_row == N[n] + 1, n
    with tempfile.TemporaryDirectory() as d:
        subprocess.run(['soffice', '--headless', '--convert-to', 'xlsx', '--outdir', d, str(AUS)], check=True, capture_output=True)
        rc = openpyxl.load_workbook(Path(d) / AUS.name, data_only=True)
    gleich = lambda a, b: a == b if isinstance(b, str) or isinstance(a, str) else (a is not None and b is not None and abs(a - b) <= 1e-6 * max(1, abs(b)))
    fehler = []; nform = 0
    for ws in wbk:                       # (a) gespeicherter Wert == Neuberechnung, keine Fehlerwerte
        for rw in ws.iter_rows():
            for c in rw:
                v = rc[ws.title][c.coordinate].value
                if isinstance(v, str) and v.startswith('#'): fehler.append((ws.title, c.coordinate, 'Fehlerwert', v))
                if isinstance(c.value, str) and c.value.startswith('='):
                    nform += 1
                    a = roh[ws.title][c.coordinate].value
                    if a is None: a = ''
                    if v is None: v = ''
                    if not gleich(a, v): fehler.append((ws.title, c.coordinate, 'Cache', a, v))
    sk = rc['Kennzahlen']                # (b) Neuberechnung == kennzahlen.json
    for z, soll in CHECK:
        if not gleich(sk[z].value, soll): fehler.append(('Kennzahlen', z, 'JSON', soll, sk[z].value))
    for n, spalten in BERECHNET.items():  # (b) berechnete Spalten == pandas
        for c in spalten:
            j = ALLE[n].index(c) + 1
            for i, w in enumerate(T[n][c].tolist()):
                v = rc[n].cell(i + 2, j).value
                if not gleich(v, w): fehler.append((n, c, i + 2, w, v)); break
    print(f'Pruefung: {nform} Formelzellen, {len(CHECK)} Kennzahlzellen, {len(fehler)} Abweichungen', fehler[:10])
    assert not fehler


if __name__ == '__main__':
    print('geschrieben:', AUS)
    pruefe()
