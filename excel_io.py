"""Lesen der Preise-Datei / des Rechnungsblatts über Excel (COM)."""
from __future__ import annotations

import re

from . import config
from .zeitraum import parse_leistungsmonat


def preisliste_zeile(xl, preise_datei: str, los: str) -> dict:
    wb = xl.Workbooks.Open(preise_datei, ReadOnly=True, UpdateLinks=0)
    try:
        ws = wb.Worksheets(config.PREISLISTE)
        for r in range(2, ws.UsedRange.Rows.Count + 1):
            if str(ws.Cells(r, 2).Value).strip().lower() == los.lower():
                return dict(los=str(ws.Cells(r, 2).Value).strip(), mail=(ws.Cells(r, 6).Value or "").strip(),
                            debitor=ws.Cells(r, 7).Value, re_blatt=ws.Cells(r, 8).Value)
    finally:
        wb.Close(SaveChanges=False)
    raise LookupError(f"Los '{los}' nicht in der Preisliste gefunden.")


def finde(ws, text: str, exakt: bool = False):
    return ws.UsedRange.Find(What=text, LookIn=-4163, LookAt=1 if exakt else 2, MatchCase=False)


def wert_unter(ws, beschriftung: str):
    z = finde(ws, beschriftung, exakt=True)
    return z, ws.Cells(z.Row + 1, z.Column)


def _leistungsmonat_wert(ws, lm):
    """Wert rechts neben der Beschriftung 'Leistungsmonat' (oder Text hinter dem Doppelpunkt)."""
    text = str(lm.Value or "")
    if ":" in text and text.split(":", 1)[1].strip():
        return text.split(":", 1)[1].strip()
    for c in range(lm.Column + 1, lm.Column + 20):
        v = ws.Cells(lm.Row, c).Value
        if v not in (None, ""):
            return v
    return None


def rechnungsdaten(ws) -> dict:
    kopf = finde(ws, "Menge", exakt=True)
    netto_zeile = finde(ws, "Nettosumme").Row
    sp = {str(ws.Cells(kopf.Row, c).Value).strip(): c for c in range(1, 60) if ws.Cells(kopf.Row, c).Value}
    cm, ct, cp, cg = sp["Menge"], sp["Bezeichnung / Leistung"], sp["Einzelpreis"], sp["Gesamtpreis"]
    pos = []
    for r in range(kopf.Row + 1, netto_zeile):
        m, p, t = ws.Cells(r, cm).Value, ws.Cells(r, cp).Value, ws.Cells(r, ct).Value
        if isinstance(m, (int, float)) and m and isinstance(p, (int, float)):
            pos.append(dict(menge=float(m), preis=float(p), text=str(t or "Leistung").strip(),
                            excel_gesamt=ws.Cells(r, cg).Value))
    if not pos:
        raise ValueError("Keine Rechnungspositionen gefunden (Menge/Einzelpreis leer?). Bitte Los-Blatt ausfüllen.")
    ab = finde(ws, "Stadtbus Ingolstadt GmbH, Hindenburg")
    lm = finde(ws, "Leistungsmonat")
    adr = [str(ws.Cells(r, 1).Value).replace("\n", ", ").strip()
           for r in range(ab.Row + 1, lm.Row) if ws.Cells(r, 1).Value]
    zeitraum = None
    try:
        zeitraum = parse_leistungsmonat(_leistungsmonat_wert(ws, lm))
    except ValueError:
        if config.LEISTUNGSZEITRAUM_PFLICHT:
            raise
    return dict(positionen=pos, empfaenger=adr, zeitraum=zeitraum)


def pdf_export(blatt, pfad: str) -> None:
    blatt.ExportAsFixedFormat(0, pfad, 0, True, False)


def los_blaetter(ws_re) -> list[str]:
    refs: list[str] = []
    for c in ws_re.UsedRange.Cells:
        f = c.Formula if isinstance(c.Formula, str) else ""
        for m in re.finditer(r"'(Los [^']+)'!", f):
            if m.group(1) not in refs:
                refs.append(m.group(1))
    return refs
