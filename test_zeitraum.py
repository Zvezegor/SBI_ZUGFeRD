import datetime as dt

import pytest

from rechnung_zugferd.zeitraum import parse_leistungsmonat


@pytest.mark.parametrize("wert, start, ende", [
    ("Oktober 2026", dt.date(2026, 10, 1), dt.date(2026, 10, 31)),
    ("oktober 2026:", dt.date(2026, 10, 1), dt.date(2026, 10, 31)),
    ("Okt 26", dt.date(2026, 10, 1), dt.date(2026, 10, 31)),
    ("Februar 2028", dt.date(2028, 2, 1), dt.date(2028, 2, 29)),   # Schaltjahr
    ("März 2027", dt.date(2027, 3, 1), dt.date(2027, 3, 31)),
    ("10/2026", dt.date(2026, 10, 1), dt.date(2026, 10, 31)),
    ("10.2026", dt.date(2026, 10, 1), dt.date(2026, 10, 31)),
    (dt.datetime(2026, 9, 15), dt.date(2026, 9, 1), dt.date(2026, 9, 30)),
])
def test_gueltige_werte(wert, start, ende):
    assert parse_leistungsmonat(wert) == (start, ende)


@pytest.mark.parametrize("wert", [None, "", "Herbst 2026", "13/2026", "Oktober"])
def test_ungueltige_werte(wert):
    with pytest.raises(ValueError):
        parse_leistungsmonat(wert)
