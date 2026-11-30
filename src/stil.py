"""Gemeinsame Farben, Schriften und Formate fuer Excel, Dashboard, PPTX und DOCX."""
FARBEN = {
    'primaer': '#1F4E79', 'sekundaer': '#2E86AB', 'akzent': '#F18F01',
    'positiv': '#3B8E5A', 'negativ': '#C0392B', 'text': '#222222',
    'text_hell': '#666666', 'hintergrund': '#FFFFFF', 'flaeche': '#F3F6F9', 'linie': '#D0D7DE',
}
# Kategoriale Reihenfolge fuer Diagramme (Bereiche, Laender ...)
PALETTE = ['#1F4E79', '#2E86AB', '#F18F01', '#3B8E5A', '#8E5EA2', '#C0392B', '#7F8C8D', '#17A589']
SCHRIFT = 'Calibri'
SCHRIFT_UEBERSCHRIFT = 'Calibri'
WAEHRUNG = 'EUR'
WAEHRUNG_SYMBOL = '€'


def hex_ohne_raute(c): return c.lstrip('#')


def eur(x, nachkomma=2):
    """1234.5 -> '1.234,50 €'"""
    s = f'{x:,.{nachkomma}f}'.replace(',', 'X').replace('.', ',').replace('X', '.')
    return f'{s} €'


def zahl(x, nachkomma=0):
    return f'{x:,.{nachkomma}f}'.replace(',', 'X').replace('.', ',').replace('X', '.')


def prozent(x, nachkomma=1):
    return zahl(x, nachkomma) + ' %'


def datum(ts):
    """Timestamp/date -> 'TT.MM.JJJJ'"""
    return ts.strftime('%d.%m.%Y')


# Excel-Zahlenformate (deutsche Anzeige ergibt sich aus der Excel-Sprache)
XL_EUR = '#,##0.00 "€"'
XL_ZAHL = '#,##0'
XL_PROZENT = '0.0%'
XL_DATUM = 'DD.MM.YYYY'
