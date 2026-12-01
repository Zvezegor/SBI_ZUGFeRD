"""Rechnungsnummern aus dem Excel-Register (G:) reservieren und bei Fehlern freigeben."""
from __future__ import annotations

import datetime as dt
import glob
import os

from . import config


def schuljahr_pfad(heute: dt.date) -> str:
    start = heute.year if heute.month >= 8 else heute.year - 1
    ordner = os.path.join(config.NUMMERN_ROOT, f"{start}-{start + 1}")
    datei = os.path.join(ordner, f"Rechnungsnummer GJ{start % 100:02d}_{(start + 1) % 100:02d}.xlsx")
    if not os.path.exists(datei):
        t = [x for x in glob.glob(os.path.join(ordner, "Rechnungsnummer*.xlsx"))
             if not os.path.basename(x).startswith("~$")]
        if not t:
            raise FileNotFoundError(f"Keine Rechnungsnummern-Datei in {ordner}")
        datei = t[0]
    return datei


def nummer_reservieren(xl, kz: str, los: str, heute: dt.date):
    wb = xl.Workbooks.Open(schuljahr_pfad(heute), UpdateLinks=0)
    if wb.ReadOnly:
        wb.Close(SaveChanges=False)
        raise PermissionError("Rechnungsnummern-Datei ist von jemand anderem geöffnet. Bitte später erneut versuchen.")
    ws = wb.Worksheets(config.KST_BLATT)
    for first in range(1, 60, 6):
        for r in range(2, 102):
            nr = ws.Cells(r, first).Value
            if nr and not ws.Cells(r, first + 1).Value and not ws.Cells(r, first + 2).Value:
                ws.Cells(r, first + 1).Value = kz
                ws.Cells(r, first + 2).Value = dt.datetime(heute.year, heute.month, heute.day)
                ws.Cells(r, first + 3).Value = los
                wb.Save()
                return wb, ws, (r, first), str(nr).strip()
    wb.Close(SaveChanges=False)
    raise RuntimeError("Keine freie Rechnungsnummer mehr im Blatt " + config.KST_BLATT)


def nummer_freigeben(wb, ws, pos) -> None:
    r, c = pos
    for k in (1, 2, 3):
        ws.Cells(r, c + k).Value = None
    wb.Save()
