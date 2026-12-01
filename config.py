"""Zentrale Einstellungen. Hier (und nur hier) anpassen."""
from __future__ import annotations

import glob
import os

NUMMERN_ROOT = r"G:\Rechnungsnummern"   # Ablage der Rechnungsnummern-Register je Geschäftsjahr
KST_BLATT = "KSt -19-"                  # Blatt der Kostenstelle im Register
PREISLISTE = "Preisliste"               # Spalten: B Los, F E-Mail, G Debitor, H Rechnungsblatt
SENDEN = False                          # True = E-Mail sofort senden, False = nur Entwurf anzeigen
MWST_SATZ = 7.0                         # Steuersatz in % (gilt für alle Positionen, Kategorie "S")
GS_PFAD = ""                            # optional: voller Pfad zu gswin64c.exe
LEISTUNGSZEITRAUM_PFLICHT = True        # True = Abbruch, wenn der Leistungsmonat nicht gelesen werden kann

VERKAEUFER = dict(
    name="Stadtbus Ingolstadt GmbH", strasse="Hindenburgstraße 1", plz="85057", ort="Ingolstadt",
    land="DE", ust_id="DE234419807", steuernr="124/116/40793",
    iban="DE06721500000000005660", bic="BYLADEM1ING",
)
ZAHLUNGSBEDINGUNG = "Zahlbar innerhalb von 30 Tagen ohne Abzug"


def preise_datei(ordner: str) -> str:
    """Neueste Datei '*Preise*.xlsx/.xlsm' im Ordner (ohne Excel-Sperrdateien), sonst ''."""
    treffer = [
        f for ext in (".xlsx", ".xlsm")
        for f in glob.glob(os.path.join(ordner, "*Preise*" + ext))
        if not os.path.basename(f).startswith("~$")
    ]
    return max(treffer, key=os.path.getmtime) if treffer else ""
