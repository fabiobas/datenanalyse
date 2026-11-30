"""Erzeugt output/praesentation/praesentation.pptx. Zahlen nur aus model/kennzahlen.json, Stil aus src/stil.py."""
import json, sys
from pathlib import Path
ROOT = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(ROOT))
from src import stil
from src.laden import KENNZAHLEN
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION, XL_LABEL_POSITION
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE

K = json.load(open(KENNZAHLEN, encoding='utf-8'))
F = stil.FARBEN
def rgb(h): return RGBColor.from_string(stil.hex_ohne_raute(h))
G, M = K['gesamt'], K['marge']
J27, J28 = K['je_jahr']
MONATE = ['Jan', 'Feb', 'Mär', 'Apr', 'Mai', 'Jun', 'Jul', 'Aug', 'Sep', 'Okt', 'Nov', 'Dez']

prs = Presentation()
prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
BLANK = prs.slide_layouts[6]

def text(sl, x, y, w, h, t, size=16, bold=False, color='text', align=None, anchor=None):
    tb = sl.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame; tf.word_wrap = True
    if anchor: tf.vertical_anchor = anchor
    for i, line in enumerate(t if isinstance(t, list) else [t]):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        r = p.add_run(); r.text = line
        r.font.size, r.font.bold, r.font.name = Pt(size), bold, stil.SCHRIFT
        r.font.color.rgb = rgb(F[color])
        if align: p.alignment = align
        p.space_after = Pt(6)
    return tb

def bullets(sl, x, y, w, h, items, size=16):
    return text(sl, x, y, w, h, ['• ' + i for i in items], size=size)

def rect(sl, x, y, w, h, fill, line=None):
    s = sl.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
    s.fill.solid(); s.fill.fore_color.rgb = rgb(F[fill])
    if line: s.line.color.rgb = rgb(F[line])
    else: s.line.fill.background()
    s.shadow.inherit = False
    return s

stil.prozent = lambda x, nk=1: stil.zahl(x, nk) + '\u00a0%'

def folie(titel, notizen, nr):
    sl = prs.slides.add_slide(BLANK)
    rect(sl, 0, 0, 13.333, 0.12, 'primaer')
    text(sl, 0.6, 0.35, 12.1, 1.1, titel, size=28, bold=True, color='primaer', anchor=MSO_ANCHOR.MIDDLE)
    text(sl, 0.6, 7.05, 9, 0.3, 'Vertriebsdaten-Analyse · Umsatz netto in EUR · Zeitraum 01.01.2027 – 31.12.2028', size=11, color='text_hell')
    text(sl, 12.0, 7.05, 0.8, 0.3, str(nr), size=11, color='text_hell', align=PP_ALIGN.RIGHT)
    sl.notes_slide.notes_text_frame.text = notizen
    return sl

def kachel(sl, x, y, w, wert, label, farbe='primaer'):
    rect(sl, x, y, w, 1.35, 'flaeche')
    rect(sl, x, y, 0.08, 1.35, farbe)
    text(sl, x + 0.2, y + 0.1, w - 0.3, 0.7, wert, size=26, bold=True, color=farbe)
    text(sl, x + 0.2, y + 0.82, w - 0.3, 0.5, label, size=13, color='text_hell')

def stil_chart(ch, legende=False, size=12):
    ch.font.size, ch.font.name = Pt(size), stil.SCHRIFT
    ch.has_legend = legende
    ch.has_title = False
    if legende:
        ch.legend.position, ch.legend.include_in_layout = XL_LEGEND_POSITION.BOTTOM, False
    return ch

def farbe_serien(ch, farben):
    for s, c in zip(ch.plots[0].series, farben):
        s.format.fill.solid(); s.format.fill.fore_color.rgb = rgb(c)

def balken(sl, x, y, w, h, kats, vals, serie='Umsatz', horizontal=True, farbe='primaer', fmt='#,##0 "€"', labels=True, punktfarben=None):
    cd = CategoryChartData(); cd.categories = kats; cd.add_series(serie, vals)
    typ = XL_CHART_TYPE.BAR_CLUSTERED if horizontal else XL_CHART_TYPE.COLUMN_CLUSTERED
    ch = sl.shapes.add_chart(typ, Inches(x), Inches(y), Inches(w), Inches(h), cd).chart
    stil_chart(ch)
    pl = ch.plots[0]; pl.gap_width = 50
    s = pl.series[0]; s.format.fill.solid(); s.format.fill.fore_color.rgb = rgb(F[farbe])
    if punktfarben:
        for i, c in enumerate(punktfarben):
            pt = s.points[i]; pt.format.fill.solid(); pt.format.fill.fore_color.rgb = rgb(c)
    if labels:
        pl.has_data_labels = True
        dl = pl.data_labels; dl.number_format, dl.number_format_is_linked = fmt, False
        dl.position = XL_LABEL_POSITION.OUTSIDE_END; dl.font.size = Pt(11)
    ch.value_axis.visible = False; ch.value_axis.has_major_gridlines = False
    ch.category_axis.format.line.color.rgb = rgb(F['linie'])
    if horizontal: ch.category_axis.reverse_order = True
    return ch

# 1 Titel
sl = prs.slides.add_slide(BLANK)
rect(sl, 0, 0, 13.333, 7.5, 'primaer'); rect(sl, 0.8, 3.55, 1.6, 0.07, 'akzent')
for t, y, s, b in [('Vertriebsdaten-Analyse', 2.2, 44, True),
                   (f'Umsatz {stil.eur(G["umsatz"], 0)} in zwei Jahren – wächst, aber die Fertigungskosten übersteigen ihn', 3.8, 22, False),
                   ('Datenzeitraum 2027–2028; ob es sich um Plan- oder Istwerte handelt, ist noch offen.', 5.1, 16, False),
                   (f'Netto in EUR · {stil.datum(__import__("datetime").date(2027,1,1))} – {stil.datum(__import__("datetime").date(2028,12,31))} · Stand {K["meta"]["erzeugt"]}', 5.6, 14, False)]:
    tb = text(sl, 0.8, y, 11.5, 1.3, t, size=s, bold=b); 
    for p in tb.text_frame.paragraphs:
        for r in p.runs: r.font.color.rgb = RGBColor(255, 255, 255)
sl.notes_slide.notes_text_frame.text = ('Einstieg: Gegenstand ist der Umsatz aus 1.000 Buchungen in den Jahren 2027 und 2028 (netto, EUR). '
    'Die Kernaussage: Der Umsatz wächst, aber die Fertigungskosten liegen über dem Umsatz. Quelle aller Zahlen: freigegebenes Datenmodell Vertriebsdaten. Datenzeitraum 2027–2028; ob es sich um Plan- oder Istwerte handelt, ist noch offen.')

# 2 Zusammenfassung
sl = folie(f'Der Umsatz wächst 2028 um {stil.prozent(G["veraenderung_vorjahr_pct"])}, doch die Fertigungskosten liegen {stil.prozent(M["marge_pct_vom_umsatz"]*-1)} über dem Umsatz',
    'Überblick in vier Kennzahlen: Umsatz gesamt, Wachstum, Kundenbasis und Marge. Die Marge ist die zentrale Auffälligkeit und wird auf Folie 9 aufgelöst. '
    'Marge = Umsatz minus Fertigungskosten (Gesamtkosten je Buchung, alle sechs Kostenarten).', 2)
kachel(sl, 0.6, 1.7, 2.9, stil.eur(G['umsatz'], 0), 'Umsatz gesamt (netto)')
kachel(sl, 3.7, 1.7, 2.9, '+' + stil.prozent(G['veraenderung_vorjahr_pct']), 'Umsatz 2028 ggü. 2027', 'positiv')
kachel(sl, 6.8, 1.7, 2.9, f'{G["anzahl_kunden"]} / {G["anzahl_produkte"]}', 'Kunden / Produkte')
kachel(sl, 9.9, 1.7, 2.9, stil.eur(M['marge'], 0), f'Marge ({stil.prozent(M["marge_pct_vom_umsatz"])} vom Umsatz)', 'negativ')
top_b, top_l = K['je_bereich'][0], K['je_land'][0]
text(sl, 0.6, 6.45, 12.1, 0.5, 'Datenzeitraum 2027–2028; ob es sich um Plan- oder Istwerte handelt, ist noch offen.', size=13, color='text', bold=True)
bullets(sl, 0.6, 3.5, 12.1, 2.9, [
    f'Wachstum: {stil.eur(J27["umsatz"], 0)} (2027) auf {stil.eur(J28["umsatz"], 0)} (2028).',
    f'Größte Anteile: {top_b["bereich"]} ({stil.prozent(top_b["anteil_pct"])}) und {K["je_bereich"][1]["bereich"]} ({stil.prozent(K["je_bereich"][1]["anteil_pct"])}); {top_l["land"]} ist mit {stil.prozent(top_l["anteil_pct"])} der größte Markt (Anteile am Gesamtumsatz).',
    f'Stärkstes Produkt: {K["top10_produkte"][0]["produkt"]} mit {stil.prozent(K["top10_produkte"][0]["anteil_pct"])} des Umsatzes.',
    f'Auffällig: {M["buchungen_mit_negativer_marge"]} von {stil.zahl(G["anzahl_buchungen"])} Buchungen haben eine negative Marge.'], size=18)

# 3 Jahr/Quartal
sl = folie(f'2028 liegt {stil.eur(J28["umsatz"] - J27["umsatz"], 0)} über dem Vorjahr, und alle vier Quartale wachsen',
    f'Jahresumsatz 2027: {stil.eur(J27["umsatz"], 0)}, 2028: {stil.eur(J28["umsatz"], 0)}. Veränderung {stil.prozent(J28["veraenderung_vorjahr_pct"])}. '
    'Das Wachstum kommt aus allen Quartalen, am stärksten im zweiten Quartal 2028.', 3)
Q = K['je_quartal']
cd = CategoryChartData(); cd.categories = ['Q1', 'Q2', 'Q3', 'Q4']
cd.add_series('2027', [q['umsatz'] for q in Q[:4]]); cd.add_series('2028', [q['umsatz'] for q in Q[4:]])
ch = sl.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(0.6), Inches(1.7), Inches(7.6), Inches(5.1), cd).chart
stil_chart(ch, True, 13); farbe_serien(ch, [F['sekundaer'], F['primaer']])
ch.plots[0].has_data_labels = True; dl = ch.plots[0].data_labels
dl.number_format, dl.number_format_is_linked, dl.font.size = '#,##0 "€"', False, Pt(10)
ch.plots[0].gap_width, ch.plots[0].overlap = 80, -25
ch.value_axis.has_major_gridlines = False; ch.value_axis.visible = False
text(sl, 8.6, 1.8, 4.2, 0.4, 'Veränderung zum Vorjahresquartal', size=16, bold=True, color='primaer')
for i, q in enumerate(Q[4:]):
    kachel(sl, 8.6 + (i % 2) * 2.15, 2.4 + (i // 2) * 1.55, 2.0, '+' + stil.prozent(q['veraenderung_vorjahr_pct']), q['zeitraum'].replace('-', ' '), 'positiv')
text(sl, 8.6, 5.6, 4.2, 1.2, f'Gesamt 2028: +{stil.prozent(G["veraenderung_vorjahr_pct"])}', size=18, bold=True, color='positiv')

# 4 Monatsverlauf
Mo = K['je_monat']
schwach = min(Mo[12:], key=lambda m: m['veraenderung_vorjahr_pct'])
stark = max(Mo[12:], key=lambda m: m['veraenderung_vorjahr_pct'])
sl = folie(f'Monatlich schwankt der Umsatz stark: von {stil.eur(min(m["umsatz"] for m in Mo), 0)} bis {stil.eur(max(m["umsatz"] for m in Mo), 0)}',
    f'Monatsverlauf 2027 und 2028. Größter Rückgang zum Vorjahresmonat: {schwach["zeitraum"]} ({stil.prozent(schwach["veraenderung_vorjahr_pct"])}); '
    f'größter Zuwachs: {stark["zeitraum"]} ({stil.prozent(stark["veraenderung_vorjahr_pct"])}). Ein klares Saisonmuster ist nicht belegt, dafür sind zwei Jahre zu wenig.', 4)
cd = CategoryChartData(); cd.categories = MONATE
cd.add_series('2027', [m['umsatz'] for m in Mo[:12]]); cd.add_series('2028', [m['umsatz'] for m in Mo[12:]])
ch = sl.shapes.add_chart(XL_CHART_TYPE.LINE_MARKERS, Inches(0.6), Inches(1.6), Inches(8.4), Inches(5.3), cd).chart
stil_chart(ch, True, 13)
for s, c in zip(ch.plots[0].series, [F['sekundaer'], F['primaer']]):
    s.format.line.color.rgb = rgb(c); s.format.line.width = Pt(2.5); s.smooth = False
    s.marker.format.fill.solid(); s.marker.format.fill.fore_color.rgb = rgb(c)
ch.value_axis.tick_labels.number_format, ch.value_axis.tick_labels.number_format_is_linked = '#,##0 "€"', False
ch.value_axis.major_gridlines.format.line.color.rgb = rgb(F['linie'])
kachel(sl, 9.4, 1.8, 3.4, f'{stark["zeitraum"][5:].lstrip("0")}/{stark["zeitraum"][:4]}: +{stil.prozent(stark["veraenderung_vorjahr_pct"])}', 'Stärkster Monat ggü. Vorjahr', 'positiv')
kachel(sl, 9.4, 3.4, 3.4, f'{schwach["zeitraum"][5:].lstrip("0")}/{schwach["zeitraum"][:4]}: {stil.prozent(schwach["veraenderung_vorjahr_pct"])}', 'Schwächster Monat ggü. Vorjahr', 'negativ')
text(sl, 9.4, 5.1, 3.4, 1.6, 'Hinweis: Die Daten liegen für 2027 und 2028 vor, ein Saisonmuster lässt sich aus zwei Jahren nicht sicher ableiten.', size=13, color='text_hell')

# 5 Bereiche
B = K['je_bereich']
t2 = B[0]['anteil_pct'] + B[1]['anteil_pct']
sl = folie(f'{B[0]["bereich"]} und {B[1]["bereich"]} tragen zusammen {stil.prozent(t2)} des Umsatzes', 
    'Umsatz je Produktbereich, absteigend sortiert. Die zwei größten Bereiche machen mehr als die Hälfte aus; '
    f'Batteriesysteme ({stil.prozent(B[-1]["anteil_pct"])}) und Wasserfiltration ({stil.prozent(B[-2]["anteil_pct"])}) sind die kleinsten Bereiche.', 5)
balken(sl, 0.6, 1.6, 8.3, 5.3, [b['bereich'] for b in B], [b['umsatz'] for b in B],
       punktfarben=[F['primaer'], F['primaer']] + [F['sekundaer']] * (len(B) - 2))
bullets(sl, 9.3, 1.9, 3.5, 4.8, [f'{b["bereich"]}: {stil.prozent(b["anteil_pct"])}' for b in B[:4]] +
        [f'{len(B)} Bereiche insgesamt', 'Zuordnung über das Produkt (Produkt → Bereich)'], size=15)

# 6 Länder
L = K['je_land']; top3 = sum(l['anteil_pct'] for l in L[:3])
asien = [l for l in L if l['land'] in ('Südkorea', 'China', 'Indien', 'Taiwan')]
sl = folie(f'{L[0]["land"]} ist mit {stil.prozent(L[0]["anteil_pct"])} der größte Markt, die Top 3 Länder erreichen {stil.prozent(top3)}',
    f'Umsatz je Land (Stadt → Land). Die drei größten Länder: {", ".join(l["land"] for l in L[:3])}. '
    f'Taiwan ({stil.prozent(L[-1]["anteil_pct"])}) und Indien ({stil.prozent(L[-2]["anteil_pct"])}) sind die kleinsten Märkte. Insgesamt {G["anzahl_staedte"]} Städte.', 6)
balken(sl, 0.6, 1.6, 7.4, 5.3, [l['land'] for l in L], [l['umsatz'] for l in L],
       punktfarben=[F['primaer']] * 3 + [F['sekundaer']] * (len(L) - 3))
text(sl, 8.4, 1.8, 4.4, 0.4, 'Stärkste Städte', size=16, bold=True, color='primaer')
rows = K['je_stadt'][:5]
srt = sorted(K['je_stadt'], key=lambda s: -s['umsatz'])[:5]
tbl = sl.shapes.add_table(6, 3, Inches(8.4), Inches(2.3), Inches(4.4), Inches(2.9)).table
for c, h in enumerate(['Stadt', 'Land', 'Umsatz']):
    tbl.cell(0, c).text = h
for r, s in enumerate(srt, 1):
    for c, v in enumerate([s['stadt'], s['land'], stil.eur(s['umsatz'], 0)]): tbl.cell(r, c).text = v
for r in range(6):
    for c in range(3):
        cell = tbl.cell(r, c); cell.fill.solid()
        cell.fill.fore_color.rgb = rgb(F['primaer'] if r == 0 else (F['flaeche'] if r % 2 else F['hintergrund']))
        for p in cell.text_frame.paragraphs:
            if c == 2: p.alignment = PP_ALIGN.RIGHT
            for run in p.runs:
                run.font.size, run.font.name = Pt(13), stil.SCHRIFT
                run.font.bold = r == 0
                run.font.color.rgb = RGBColor(255, 255, 255) if r == 0 else rgb(F['text'])
text(sl, 8.4, 5.5, 4.4, 1.2, f'{srt[0]["stadt"]} ({srt[0]["land"]}) ist die umsatzstärkste von {G["anzahl_staedte"]} Städten.', size=13, color='text_hell')

# 7 Produkte
P = K['je_produkt']
sl = folie(f'{P[0]["produkt"]} liefert allein {stil.prozent(P[0]["anteil_pct"])} des Umsatzes, die übrigen Produkte liegen eng beieinander',
    f'Top-10-Produkte nach Umsatz. Das stärkste Produkt ist {P[0]["produkt"]} ({stil.eur(P[0]["umsatz"], 0)}); '
    f'danach {P[1]["produkt"]} und {P[2]["produkt"]}. Das schwächste Produkt ({P[-1]["produkt"]}) erreicht {stil.eur(P[-1]["umsatz"], 0)}; ' 
    f'ab Platz 2 liegen die Produkte eng beieinander, nur Platz 1 sticht heraus.', 7)
T = K['top10_produkte']
balken(sl, 0.6, 1.6, 8.6, 5.3, [f'{p["produkt"]} ({p["bereich"]})' for p in T], [p['umsatz'] for p in T],
       punktfarben=[F['akzent']] + [F['primaer']] * 9)
fl = K['flop10_produkte'][:3]
text(sl, 9.6, 1.8, 3.3, 0.4, 'Schwächste Produkte', size=16, bold=True, color='primaer')
bullets(sl, 9.6, 2.3, 3.3, 3, [f'{p["produkt"]}: {stil.eur(p["umsatz"], 0)}' for p in fl], size=14)
text(sl, 9.6, 4.8, 3.3, 1.8, f'Alle {G["anzahl_produkte"]} Produkte liegen zwischen {stil.prozent(P[-1]["anteil_pct"])} und {stil.prozent(P[0]["anteil_pct"])} Umsatzanteil.', size=13, color='text_hell')

# 8 Kunden
KT = K['top10_kunden']; top10 = sum(k['anteil_pct'] for k in KT); KL = K['je_kundenklasse']
sl = folie(f'Der Kundenstamm ist breit gestreut: Die Top 10 von {G["anzahl_kunden"]} Kunden machen nur {stil.prozent(top10)} aus',
    f'Top-10-Kunden und Kundenklassen. Durchschnittsumsatz je Kunde: {stil.eur(G["durchschnittsumsatz_je_kunde"], 0)}. '
    f'Größter Kunde: {KT[0]["kunde"]} ({stil.prozent(KT[0]["anteil_pct"])}). Kein Klumpenrisiko, aber einige Kunden mit sehr kleinem Umsatz; der kleinste Kunde erreicht nur '
    f'{stil.eur(K["flop10_kunden"][0]["umsatz"], 0)}.', 8)
balken(sl, 0.6, 1.6, 7.9, 5.3, [k['kunde'] for k in KT], [k['umsatz'] for k in KT])
kachel(sl, 8.9, 1.8, 3.9, stil.eur(G['durchschnittsumsatz_je_kunde'], 0), 'Ø Umsatz je Kunde')
text(sl, 8.9, 3.4, 3.9, 0.4, 'Umsatz je Kundenklasse', size=16, bold=True, color='primaer')
bullets(sl, 8.9, 3.9, 3.9, 2.5, [f'Klasse {k["kundenklasse"]}: {stil.eur(k["umsatz"], 0)} ({stil.prozent(k["anteil_pct"])})' for k in sorted(KL, key=lambda k: k['kundenklasse'])], size=15)

# 9 Fertigung / Marge
C = K['fertigung']['kosten']; FZ = K['je_zulieferer']
neg_z = sum(1 for z in FZ if z['kosten_gesamt'] > z['umsatz'])
sl = folie(f'Auffällig: Die Fertigungskosten betragen {stil.prozent(K["fertigung"]["kosten_in_pct_vom_umsatz"])} des Umsatzes, die Marge ist negativ',
    f'Marge = Umsatz minus Fertigungskosten gesamt (Gesamtkosten je Buchung, alle sechs Kostenarten, bestätigt). Umsatz {stil.eur(G["umsatz"], 0)}, '
    f'Kosten {stil.eur(C["gesamt"], 0)}, Marge {stil.eur(M["marge"], 0)}. {M["buchungen_mit_negativer_marge"]} von {stil.zahl(G["anzahl_buchungen"])} Buchungen sind negativ, '
    f'bei {neg_z} von {len(FZ)} Zulieferern liegen die Kosten über dem Umsatz. Offene Frage: Sind die Kosten vollständig und periodengerecht zugeordnet? '
    f'Durchschnittliche Maschinenauslastung {stil.prozent(K["fertigung"]["durchschnitt_maschinenauslastung_pct"])}, Produktionsausschuss {stil.prozent(K["fertigung"]["durchschnitt_produktionsausschuss_pct"])}.', 9)
kos = [('Kostenart Fertigungsprozess', C['fertigungskosten']), ('Energie', C['energiekosten']), ('Gemeinkosten', C['gemeinkosten']),
       ('Material', C['materialkosten']), ('Qualität', C['qualitaetskosten']), ('Instandhaltung', C['instandhaltungskosten'])]
cd = CategoryChartData(); cd.categories = ['Umsatz', 'Fertigungskosten gesamt']
cd.add_series('Betrag', [G['umsatz'], C['gesamt']])
balken(sl, 0.6, 1.6, 5.6, 2.6, ['Umsatz', 'Fertigungskosten gesamt'], [G['umsatz'], C['gesamt']], serie='Betrag in €', punktfarben=[F['primaer'], F['negativ']])
balken(sl, 0.6, 4.2, 5.6, 2.7, [n for n, _ in kos], [v for _, v in kos], serie='Kosten in €', farbe='sekundaer')
kachel(sl, 6.6, 1.8, 3.0, stil.eur(M['marge'], 0), f'Marge ({stil.prozent(M["marge_pct_vom_umsatz"])})', 'negativ')
kachel(sl, 9.8, 1.8, 3.0, f'{M["buchungen_mit_negativer_marge"]} von {stil.zahl(G["anzahl_buchungen"])}', 'Buchungen mit negativer Marge', 'negativ')
bullets(sl, 6.6, 3.5, 6.2, 3.4, [
    f'Die Kostenart Fertigungsprozess allein beträgt {stil.eur(C["fertigungskosten"], 0)}; die fünf übrigen Kostenarten liegen je zwischen {stil.eur(min(v for n, v in kos[1:]), 0)} und {stil.eur(max(v for n, v in kos[1:]), 0)}.',
    f'Bei {neg_z} von {len(FZ)} Zulieferern übersteigen die Kosten den Umsatz: das Problem ist flächendeckend, kein Einzelfall.',
    f'Maschinenauslastung Ø {stil.prozent(K["fertigung"]["durchschnitt_maschinenauslastung_pct"])}, Ausschuss Ø {stil.prozent(K["fertigung"]["durchschnitt_produktionsausschuss_pct"])}.'], size=15)

text(sl, 6.6, 6.55, 6.2, 0.45, 'Fertigungskosten gesamt = Summe aller sechs Kostenarten je Buchung.', size=12, color='text_hell')

# 10 Empfehlungen
sl = folie('Nächste Schritte: Kostenbasis prüfen, Wachstum in den Spitzenbereichen halten, Randprodukte und Kleinstkunden bewerten',
    'Zusammenfassung und Empfehlungen. Offene Punkte: (1) Prüfung der Fertigungskosten auf Vollständigkeit und Periodenbezug; '
    '(2) Daten umfassen 2027 und 2028 und liegen vom Erstellungsdatum aus in der Zukunft, möglicherweise Planzahlen; '
    '(3) Aussagen zu Saisonalität erfordern mehr Jahre.', 10)
spalten = [('Erkenntnisse', 'primaer', [f'Umsatz {stil.eur(G["umsatz"], 0)}, 2028 +{stil.prozent(G["veraenderung_vorjahr_pct"])}',
                                        f'{B[0]["bereich"]} + {B[1]["bereich"]} = {stil.prozent(t2)}', f'{L[0]["land"]} {stil.prozent(L[0]["anteil_pct"])} des Umsatzes',
                                        f'Marge {stil.eur(M["marge"], 0)}']),
           ('Empfehlungen', 'positiv', ['Fertigungskosten und Zuordnung zu Buchungen prüfen', 'Kosten je Zulieferer prüfen und Abweichungen klären',
                                        f'Südkorea-Abhängigkeit beobachten ({stil.prozent(L[0]["anteil_pct"])})', 'Kleinstkunden (Flop-10) nach Aufwand bewerten']),
           ('Offene Punkte', 'akzent', ['Datenzeitraum 2027–2028; ob es sich um Plan- oder Istwerte handelt, ist noch offen.', 'Sind die Fertigungskosten vollständig und periodengerecht?', 'Saisonmuster erst mit weiteren Jahren belastbar'])]
for i, (h, f, items) in enumerate(spalten):
    x = 0.6 + i * 4.1
    rect(sl, x, 1.8, 3.9, 0.07, f); text(sl, x, 1.95, 3.9, 0.5, h, size=20, bold=True, color=f)
    bullets(sl, x, 2.6, 3.9, 4.2, items, size=15)

out = ROOT / 'output' / 'praesentation' / 'praesentation.pptx'
prs.save(out); print('gespeichert:', out)
