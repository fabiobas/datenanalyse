"""Erzeugt output/onepager/onepager.docx (eine A4-Seite, mind. 11 pt). Zahlen nur aus model/kennzahlen.json."""
import sys
from pathlib import Path
ROOT = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(ROOT))
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from src.laden import lade_kennzahlen
from src.stil import FARBEN, SCHRIFT, eur, zahl, prozent

K = lade_kennzahlen()
OUT = Path(__file__).resolve().parent / 'onepager.docx'
rgb = lambda h: RGBColor.from_string(h.lstrip('#').upper())
MIN_PT = 11

doc = Document()
s = doc.sections[0]
s.page_width, s.page_height = Cm(21), Cm(29.7)
s.left_margin = s.right_margin = Cm(1.8)
s.top_margin = s.bottom_margin = Cm(1.5)
st = doc.styles['Normal']
st.font.name = SCHRIFT; st.font.size = Pt(MIN_PT); st.font.color.rgb = rgb(FARBEN['text'])
st.element.rPr.rFonts.set(qn('w:eastAsia'), SCHRIFT)
st.paragraph_format.space_after = Pt(0); st.paragraph_format.space_before = Pt(0)


def shade(cell, hexcol):
    tcPr = cell._tc.get_or_add_tcPr()
    sh = OxmlElement('w:shd'); sh.set(qn('w:val'), 'clear'); sh.set(qn('w:color'), 'auto'); sh.set(qn('w:fill'), hexcol.lstrip('#'))
    tcPr.append(sh)


def borders(table, color, sz=4, inside=True):
    tblPr = table._tbl.tblPr
    b = OxmlElement('w:tblBorders')
    for e in ['top', 'bottom'] + (['insideH'] if inside else []):
        x = OxmlElement(f'w:{e}'); x.set(qn('w:val'), 'single'); x.set(qn('w:sz'), str(sz)); x.set(qn('w:color'), color.lstrip('#')); b.append(x)
    tblPr.append(b)


def run(p, text, size=MIN_PT, bold=False, color=None):
    r = p.add_run(text); r.font.size = Pt(max(size, MIN_PT)); r.bold = bold
    r.font.color.rgb = rgb(color or FARBEN['text']); r.font.name = SCHRIFT
    return r


def para(text='', size=MIN_PT, bold=False, color=None, before=0, after=0, align=None):
    p = doc.add_paragraph(); p.paragraph_format.space_before = Pt(before); p.paragraph_format.space_after = Pt(after)
    if align: p.alignment = align
    if text: run(p, text, size, bold, color)
    return p


def heading(text):
    p = para(text, 13, True, FARBEN['primaer'], before=9, after=3)
    pPr = p._p.get_or_add_pPr(); pb = OxmlElement('w:pBdr'); bt = OxmlElement('w:bottom')
    bt.set(qn('w:val'), 'single'); bt.set(qn('w:sz'), '6'); bt.set(qn('w:color'), FARBEN['akzent'].lstrip('#')); bt.set(qn('w:space'), '1')
    pb.append(bt); pPr.append(pb)


def cell_text(cell, text, size=MIN_PT, bold=False, color=None, align=None):
    p = cell.paragraphs[0]
    if align: p.alignment = align
    run(p, text, size, bold, color)


g, m = K['gesamt'], K['marge']
j27, j28 = K['je_jahr'][0], K['je_jahr'][1]
land, bereich = K['je_land'], K['je_bereich']
tp, fp = K['top10_produkte'], K['flop10_produkte']
tk = K['top10_kunden']
t3 = [x for x in tp[:3]]
assert [x['produkt'] for x in t3] == K['top3_produkte']
meta = K['meta']
von = f"{meta['zeitraum_von']}"; bis = f"{meta['zeitraum_bis']}"
fd = lambda s: f'{s[6:8]}.{s[4:6]}.{s[0:4]}'

# Titel
para('Vertriebsanalyse 2027–2028', 22, True, FARBEN['primaer'])
para(f'Umsatz netto in EUR · Zeitraum {fd(von)} bis {fd(bis)} · {zahl(g["anzahl_buchungen"])} Buchungen · Stand {meta["erzeugt"]}',
     MIN_PT, False, FARBEN['text_hell'], after=6)

# KPI-Kacheln
kpis = [('Umsatz gesamt', eur(g['umsatz'], 0)),
        (f'zu {g["letztes_jahr"]-1}', '+' + prozent(g['veraenderung_vorjahr_pct'])),
        ('Kunden / Produkte', f'{zahl(g["anzahl_kunden"])} / {zahl(g["anzahl_produkte"])}'),
        ('Ø Umsatz je Kunde', eur(g['durchschnittsumsatz_je_kunde'], 0))]
t = doc.add_table(rows=2, cols=4); t.alignment = WD_TABLE_ALIGNMENT.CENTER
for i, (lab, val) in enumerate(kpis):
    c1, c2 = t.cell(0, i), t.cell(1, i)
    for c in (c1, c2): shade(c, FARBEN['flaeche'])
    cell_text(c1, val, 17, True, FARBEN['primaer'], WD_ALIGN_PARAGRAPH.CENTER)
    cell_text(c2, lab, MIN_PT, False, FARBEN['text_hell'], WD_ALIGN_PARAGRAPH.CENTER)

# Entwicklung
heading('Entwicklung')
p = para(after=2)
run(p, f'Der Umsatz stieg von {eur(j27["umsatz"], 0)} (2027) auf {eur(j28["umsatz"], 0)} (2028), '
       f'ein Plus von {prozent(j28["veraenderung_vorjahr_pct"])}. ')
run(p, f'Die {zahl(g["anzahl_buchungen"])} Buchungen bringen im Schnitt {eur(g["durchschnittsumsatz_je_buchung"], 0)} je Buchung.')

# Treiber: zwei Tabellen
heading('Wer treibt den Umsatz?')
t = doc.add_table(rows=5, cols=4); borders(t, FARBEN['linie'])
t.autofit = False
widths = [Cm(4.0), Cm(2.7), Cm(8.0), Cm(2.7)]
hdr = ['Land', 'Umsatz', 'Produkt', 'Umsatz']
for i, h in enumerate(hdr):
    shade(t.cell(0, i), FARBEN['primaer'])
    cell_text(t.cell(0, i), h, MIN_PT, True, '#FFFFFF', WD_ALIGN_PARAGRAPH.RIGHT if i % 2 else None)
for r in range(3):
    l, pr = land[r], tp[r]
    cell_text(t.cell(r + 1, 0), l['land'])
    cell_text(t.cell(r + 1, 1), f"{eur(l['umsatz'], 0)}", align=WD_ALIGN_PARAGRAPH.RIGHT)
    cell_text(t.cell(r + 1, 2), pr['produkt'])
    cell_text(t.cell(r + 1, 3), f"{eur(pr['umsatz'], 0)}", align=WD_ALIGN_PARAGRAPH.RIGHT)
cell_text(t.cell(4, 0), f"Bereich: {bereich[0]['bereich']}", bold=True)
cell_text(t.cell(4, 1), prozent(bereich[0]['anteil_pct']), align=WD_ALIGN_PARAGRAPH.RIGHT, bold=True)
cell_text(t.cell(4, 2), f"Kunde: {tk[0]['kunde']}", bold=True)
cell_text(t.cell(4, 3), eur(tk[0]['umsatz'], 0), align=WD_ALIGN_PARAGRAPH.RIGHT, bold=True)
for i, w in enumerate(widths): t.columns[i].width = w
for row in t.rows:
    for i, w in enumerate(widths): row.cells[i].width = w

p = para(before=4, after=2)
run(p, f'{land[0]["land"]} ({prozent(land[0]["anteil_pct"])}), {land[1]["land"]} ({prozent(land[1]["anteil_pct"])}) und {land[2]["land"]} '
       f'({prozent(land[2]["anteil_pct"])}) erbringen zusammen {prozent(sum(x["anteil_pct"] for x in land[:3]))} des Umsatzes. ')
run(p, f'{bereich[0]["bereich"]} ({prozent(bereich[0]["anteil_pct"])}) und {bereich[1]["bereich"]} ({prozent(bereich[1]["anteil_pct"])}) '
       f'sind die größten Bereiche; {tp[0]["produkt"]} allein liefert {prozent(tp[0]["anteil_pct"])}. '
       f'Das schwächste Produkt ist {fp[0]["produkt"]} mit {eur(fp[0]["umsatz"], 0)}.')

# Auffälligkeiten
heading('Auffälligkeiten')
f = K['fertigung']
items = [
    (f'Negative Marge: ', f'Die Fertigungskosten gesamt ({eur(f["kosten"]["gesamt"], 0)}) liegen bei {prozent(f["kosten_in_pct_vom_umsatz"])} des Umsatzes. '
                          f'Die Marge beträgt\u00a0{eur(m["marge"], 0).replace('-', '\u2212')} ({prozent(m["marge_pct_vom_umsatz"]).replace('-', '\u2212')}); '
                          f'{zahl(m["buchungen_mit_negativer_marge"])} von {zahl(g["anzahl_buchungen"])} Buchungen sind defizitär.'),
    ('Fertigungsqualität: ', f'Ø Maschinenauslastung {prozent(f["durchschnitt_maschinenauslastung_pct"])}, '
                              f'Ø Produktionsausschuss {prozent(f["durchschnitt_produktionsausschuss_pct"])}.'),
    ('Breite Streuung: ', f'{zahl(g["anzahl_zulieferer"])} Zulieferer und {zahl(g["anzahl_staedte"])} Städte; '
                           f'kein einzelner Kunde über {prozent(tk[0]["anteil_pct"])} Umsatzanteil.'),
]
for b, txt in items:
    p = para(after=2); p.paragraph_format.left_indent = Cm(0.5); p.paragraph_format.first_line_indent = Cm(-0.5)
    run(p, '•  ', bold=True, color=FARBEN['akzent']); run(p, b, bold=True); run(p, txt)

# Empfehlung
zt = max(K['je_zulieferer'], key=lambda x: x['kosten_gesamt'])
heading('Empfehlung')
p = para(after=2)
run(p, 'Fertigungskosten gesamt und Preise prüfen, bevor weiter gewachsen wird: ', bold=True)
run(p, f'Das Umsatzwachstum von {prozent(g["veraenderung_vorjahr_pct"])} hilft nicht, solange die Fertigungskosten gesamt den Umsatz übersteigen '
       f'und {zahl(m["buchungen_mit_negativer_marge"])} Buchungen defizitär sind. Zuerst den Zulieferer mit den höchsten Kosten prüfen: {zt["zulieferer"]} verursacht {eur(zt["kosten_gesamt"], 0)} Fertigungskosten gesamt bei {eur(zt["umsatz"], 0)} Umsatz.')

# Fußzeile
p = para(before=8)
run(p, 'Datenzeitraum 2027–2028; ob es sich um Plan- oder Istwerte handelt, ist noch offen. '
       'Quelle: zentrale Kennzahlen-Quelle des Datenmodells (Umsatz netto in EUR; Fertigungskosten gesamt = Gesamtkosten je Buchung). Beträge auf ganze Euro gerundet.', MIN_PT, False, FARBEN['text_hell'])

from docx.shared import Pt as _Pt
for _st in doc.styles.element.iter(qn('w:style')):
    for _tag in ('w:sz', 'w:szCs'):
        for _e in _st.iter(qn(_tag)):
            if int(_e.get(qn('w:val'))) < MIN_PT * 2: _e.set(qn('w:val'), str(MIN_PT * 2))
_dd = doc.styles.element.find(qn('w:docDefaults'))
if _dd is not None:
    for _tag in ('w:sz', 'w:szCs'):
        for _e in _dd.iter(qn(_tag)):
            if int(_e.get(qn('w:val'))) < MIN_PT * 2: _e.set(qn('w:val'), str(MIN_PT * 2))
for _rpr in list(doc.styles.element.iter(qn('w:rPr'))):
    if _rpr.getparent().tag in (qn('w:rPrDefault'), qn('w:style')) and _rpr.getparent().get(qn('w:styleId')) in (None, 'Normal'):
        for _l in _rpr.findall(qn('w:lang')): _rpr.remove(_l)
        _l = OxmlElement('w:lang'); _l.set(qn('w:val'), 'de-DE'); _l.set(qn('w:eastAsia'), 'de-DE'); _l.set(qn('w:bidi'), 'ar-SA'); _rpr.append(_l)
for _r in doc.element.body.iter(qn('w:r')):
    _rp = _r.get_or_add_rPr(); _l = OxmlElement('w:lang'); _l.set(qn('w:val'), 'de-DE'); _rp.append(_l)
doc.save(OUT)
print('geschrieben:', OUT)
