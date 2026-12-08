"""Mapowanie krajów z aplikacji na nagłówki kolumn w arkuszach STATYSTYKI (N..BK).

Nagłówki w Excelu to nazwy narodowości lub krajów (np. „Niemcy”, „Francuzi”, „USA”).
Użytkownik wpisuje w polu „Inny kraj” cokolwiek (Francja, FR, francuzi…) – tutaj
sprowadzamy to do nagłówka kolumny; nieznane trafia do kolumny „INNE”.
"""
from __future__ import annotations

import unicodedata

OTHER_HEADER = "INNE"

# nagłówek kolumny w Excelu -> (nazwa kraju do podpowiedzi, [kody i inne nazwy])
_TABLE: dict[str, tuple[str, list[str]]] = {
    "Argentyna": ("Argentyna", ["AR"]),
    "Australijczycy": ("Australia", ["AU"]),
    "Austriacy": ("Austria", ["AT"]),
    "Belgowie": ("Belgia", ["BE"]),
    "Białoruś": ("Białoruś", ["BY"]),
    "Brazylia": ("Brazylia", ["BR"]),
    "Brytyjczycy": ("Wielka Brytania", ["GB", "UK", "EN", "Anglia", "Szkocja", "Walia", "Anglicy"]),
    "Bułgarzy": ("Bułgaria", ["BG"]),
    "Chińczycy": ("Chiny", ["CN"]),
    "Chorwaci": ("Chorwacja", ["HR"]),
    "Czesi": ("Czechy", ["CZ"]),
    "Dania": ("Dania", ["DK", "Duńczycy"]),
    "Egipcjanie": ("Egipt", ["EG"]),
    "Estonia": ("Estonia", ["EE", "Estończycy"]),
    "Finowie": ("Finlandia", ["FI"]),
    "Francuzi": ("Francja", ["FR"]),
    "Grecy": ("Grecja", ["GR"]),
    "Gruzini": ("Gruzja", ["GE"]),
    "Hiszpanie": ("Hiszpania", ["ES"]),
    "Holendrzy": ("Holandia", ["NL", "Niderlandy"]),
    "Indie": ("Indie", ["IN", "Hindusi"]),
    "Indonezja": ("Indonezja", ["ID"]),
    "Irlandczycy": ("Irlandia", ["IE"]),
    "Izrael": ("Izrael", ["IL", "Izraelczycy"]),
    "Japonia": ("Japonia", ["JP", "Japończycy"]),
    "Kanada": ("Kanada", ["CA", "Kanadyjczycy"]),
    "Kazachstan": ("Kazachstan", ["KZ"]),
    "Kolumbia": ("Kolumbia", ["CO"]),
    "Litwini": ("Litwa", ["LT"]),
    "Malezja": ("Malezja", ["MY"]),
    "Meksykanie": ("Meksyk", ["MX"]),
    "Mongolia": ("Mongolia", ["MN"]),
    "Niemcy": ("Niemcy", ["DE"]),
    "Norwegowie": ("Norwegia", ["NO"]),
    "Nowa Zelandia": ("Nowa Zelandia", ["NZ"]),
    "Peru": ("Peru", ["PE"]),
    "Portugalczycy": ("Portugalia", ["PT"]),
    "Rosjanie": ("Rosja", ["RU"]),
    "Serbia": ("Serbia", ["RS", "Serbowie"]),
    "Słowacy": ("Słowacja", ["SK"]),
    "Słowenia": ("Słowenia", ["SI", "Słoweńcy"]),
    "Szwedzi": ("Szwecja", ["SE"]),
    "Tajwan": ("Tajwan", ["TW"]),
    "Turcy": ("Turcja", ["TR"]),
    "Ukraińcy": ("Ukraina", ["UA"]),
    "USA": ("USA", ["US", "Stany Zjednoczone", "Amerykanie"]),
    "Wenezuela": ("Wenezuela", ["VE"]),
    "Węgrzy": ("Węgry", ["HU"]),
    "Włosi": ("Włochy", ["IT"]),
}

# Kafelki z widoku Ruch (kod -> nagłówek w Excelu)
TILE_HEADERS = {
    "EN": "Brytyjczycy",
    "DE": "Niemcy",
    "ES": "Hiszpanie",
    "CZ": "Czesi",
    "UA": "Ukraińcy",
}

# nazwy krajów do podpowiedzi w polu „Inny kraj”
SUGGESTIONS = sorted(name for name, _ in _TABLE.values())


def _norm(text: str) -> str:
    text = text.strip().casefold().replace("ł", "l")
    text = unicodedata.normalize("NFKD", text)
    return "".join(ch for ch in text if not unicodedata.combining(ch)).strip()


_LOOKUP: dict[str, str] = {}
for _header, (_name, _aliases) in _TABLE.items():
    for _key in [_header, _name, *_aliases]:
        _LOOKUP[_norm(_key)] = _header


def resolve_header(code: str | None, label: str | None, available: set[str]) -> str:
    """Zwraca nagłówek kolumny dla wpisu; gdy kolumny brak w arkuszu lub kraj nieznany – „INNE”."""
    header = None
    if code in TILE_HEADERS:
        header = TILE_HEADERS[code]
    elif label:
        header = _LOOKUP.get(_norm(label))
    return header if header in available else OTHER_HEADER
