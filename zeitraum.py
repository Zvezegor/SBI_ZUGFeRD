"""Leistungsmonat (z. B. 'Oktober 2026') in einen Leistungszeitraum umrechnen."""
from __future__ import annotations

import calendar
import datetime as dt
import re

MONATE = {
    "januar": 1, "jan": 1, "februar": 2, "feb": 2, "märz": 3, "maerz": 3, "mär": 3, "mrz": 3,
    "april": 4, "apr": 4, "mai": 5, "juni": 6, "jun": 6, "juli": 7, "jul": 7,
    "august": 8, "aug": 8, "september": 9, "sep": 9, "sept": 9, "oktober": 10, "okt": 10,
    "november": 11, "nov": 11, "dezember": 12, "dez": 12,
}


def _jahr(text: str) -> int:
    j = int(text)
    return 2000 + j if j < 100 else j


def parse_leistungsmonat(wert) -> tuple[dt.date, dt.date]:
    """Akzeptiert Datum, 'Oktober 2026', 'Okt 26', '10/2026', '10.2026'. Liefert (Start, Ende)."""
    if isinstance(wert, dt.date):  # dt.datetime ist eine Unterklasse von dt.date
        jahr, monat = wert.year, wert.month
    else:
        s = str(wert or "").strip().lower().rstrip(":").strip()
        m1 = re.fullmatch(r"([a-zäöü]+)\.?\s*(\d{2}|\d{4})", s)
        m2 = re.fullmatch(r"(\d{1,2})\s*[./\-]\s*(\d{2}|\d{4})", s)
        if m1 and m1.group(1) in MONATE:
            monat, jahr = MONATE[m1.group(1)], _jahr(m1.group(2))
        elif m2 and 1 <= int(m2.group(1)) <= 12:
            monat, jahr = int(m2.group(1)), _jahr(m2.group(2))
        else:
            raise ValueError(f"Leistungsmonat nicht lesbar: {wert!r}")
    letzter = calendar.monthrange(jahr, monat)[1]
    return dt.date(jahr, monat, 1), dt.date(jahr, monat, letzter)
