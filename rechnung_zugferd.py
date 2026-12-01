# -*- coding: utf-8 -*-
"""Startdatei: python rechnung_zugferd.py [KZ LOS [PREISE_DATEI]]
Legt die Preise-Datei (*Preise*.xlsx/.xlsm) in denselben Ordner wie diese Datei."""
import os
import sys

HIER = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(HIER, "src"))

from rechnung_zugferd.app import main  # noqa: E402

if __name__ == "__main__":
    main(ordner=HIER)
