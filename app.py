"""Ablaufsteuerung: Nummer vergeben → PDF/A-3 + XML → Dateien → Outlook-Entwurf."""
from __future__ import annotations

import datetime as dt
import getpass
import logging
import os
import shutil
import sys
import tempfile

from . import config, excel_io, mail, numbering, pdfa, ui
from .xml_builder import xml_bauen

log = logging.getLogger("rechnung_zugferd")


def _logging_einrichten(ausgabe_root: str) -> None:
    os.makedirs(ausgabe_root, exist_ok=True)
    h = logging.FileHandler(os.path.join(ausgabe_root, "rechnung_zugferd.log"), encoding="utf-8")
    h.setFormatter(logging.Formatter("%(asctime)s | %(levelname)s | %(message)s"))
    log.addHandler(h)
    log.setLevel(logging.INFO)


def main(argv=None, ordner=None) -> None:
    import win32com.client as win32
    from facturx import generate_from_binary

    argv = sys.argv[1:] if argv is None else argv
    ordner = ordner or os.getcwd()
    ausgabe_root = os.path.join(ordner, "Rechnungen_PDF")
    _logging_einrichten(ausgabe_root)
    heute = dt.date.today()
    preise = config.preise_datei(ordner)
    if len(argv) >= 2:
        kz, los = argv[0].strip(), argv[1].strip()
        if len(argv) >= 3:
            preise = argv[2]
    else:
        kz, los = ui.eingabe_dialog()
    if not preise:
        sys.exit("Keine Datei '*Preise*.xlsx/.xlsm' im Skript-Ordner: " + ordner)

    xl = win32.DispatchEx("Excel.Application")
    xl.Visible = False
    xl.DisplayAlerts = False
    kst_wb = kst_ws = pos = None
    nummer = "-"
    try:
        zeile = excel_io.preisliste_zeile(xl, preise, los)
        if not zeile["re_blatt"]:
            raise LookupError(f"Für Los {los} ist in der Preisliste kein Rechnungsblatt (Spalte H) hinterlegt.")
        if not zeile["mail"] and not ui.ja_nein(
                "E-Mail fehlt", f"Für Los {los} ist keine E-Mail hinterlegt. Trotzdem fortfahren?"):
            sys.exit("Abgebrochen.")
        if not pdfa.finde_ghostscript(ordner):
            raise RuntimeError("Ghostscript nicht gefunden.")
        kst_wb, kst_ws, pos, nummer = numbering.nummer_reservieren(xl, kz, zeile["los"], heute)
        log.info("Start | Benutzer=%s | KZ=%s | Los=%s | Nummer=%s", getpass.getuser(), kz, zeile["los"], nummer)

        wb = xl.Workbooks.Open(preise, ReadOnly=True, UpdateLinks=0)
        ws_re = wb.Worksheets(zeile["re_blatt"])
        excel_io.wert_unter(ws_re, "Rechnungsnummer")[1].Value = nummer
        excel_io.wert_unter(ws_re, "Datum")[1].Value = dt.datetime(heute.year, heute.month, heute.day)
        xl.Calculate()
        daten = excel_io.rechnungsdaten(ws_re)
        kd_nr = str(excel_io.wert_unter(ws_re, "Kundennummer")[1].Value or zeile["debitor"] or "").strip()

        tmp = tempfile.mkdtemp(prefix="rechnung_")
        pdf_re, pdf_los = os.path.join(tmp, "re.pdf"), os.path.join(tmp, "los.pdf")
        excel_io.pdf_export(ws_re, pdf_re)
        teile = []
        for i, n in enumerate(excel_io.los_blaetter(ws_re)):
            p = os.path.join(tmp, f"los{i}.pdf")
            excel_io.pdf_export(wb.Worksheets(n), p)
            teile.append(p)
        if teile:
            pdfa.pdfs_zusammen(teile, pdf_los)
        wb.Close(SaveChanges=False)

        xml, netto, steuer, brutto = xml_bauen(nummer, heute, kd_nr, daten["empfaenger"],
                                               daten["positionen"], zeitraum=daten["zeitraum"])
        for p in daten["positionen"]:
            soll = round(p["menge"] * p["preis"], 2)
            if isinstance(p["excel_gesamt"], (int, float)) and abs(soll - p["excel_gesamt"]) > 0.02:
                ui.warnung("Abweichung", f"Position '{p['text']}': Excel {p['excel_gesamt']:.2f} ≠ XML {soll:.2f}")
                log.warning("Abweichung Position %r: Excel %.2f / XML %.2f", p["text"], p["excel_gesamt"], soll)

        pdfa_pfad = os.path.join(tmp, "re_pdfa.pdf")
        pdfa.pdfa3_erzeugen(pdf_re, pdfa_pfad, ordner)
        with open(pdfa_pfad, "rb") as f:
            pdf_bytes = f.read()
        zug = generate_from_binary(pdf_bytes, xml, flavor="factur-x", level="en16931", check_xsd=True,
                                   pdf_metadata={"author": config.VERKAEUFER["name"], "title": f"Rechnung {nummer}",
                                                 "subject": f"Rechnung {nummer}"})
        ziel = os.path.join(ausgabe_root, str(heute.year))
        os.makedirs(ziel, exist_ok=True)
        dn = nummer.replace("/", "-")
        out_re = os.path.join(ziel, f"Rechnung_{dn}_Los{zeile['los']}.pdf")
        with open(out_re, "wb") as f:
            f.write(zug)
        geprueft, ok, info = pdfa.verapdf_pruefen(out_re)
        if geprueft and not ok:
            raise RuntimeError("PDF/A-3-Prüfung (veraPDF) nicht bestanden:\n" + info)
        out_los = None
        if teile:
            out_los = os.path.join(ziel, f"Los_{dn}_Los{zeile['los']}.pdf")
            shutil.copy(pdf_los, out_los)

        mail.entwurf_erstellen(zeile["mail"], nummer, zeile["los"], [p for p in (out_re, out_los) if p],
                               senden=config.SENDEN)
        log.info("Fertig | Nummer=%s | Netto=%.2f | MwSt=%.2f | Brutto=%.2f | Datei=%s | veraPDF=%s",
                 nummer, netto, steuer, brutto, out_re, "ok" if ok else ("nicht geprüft" if not geprueft else "FEHLER"))
        ui.info("Fertig", f"Rechnung {nummer} erstellt.\n{out_re}\n\n"
                          f"Netto {netto:.2f} €, MwSt {steuer:.2f} €, Brutto {brutto:.2f} €")
    except SystemExit:
        log.info("Abgebrochen | Nummer=%s", nummer)
        raise
    except Exception as e:
        log.exception("Fehler | Nummer=%s", nummer)
        if kst_wb is not None and pos is not None:
            try:
                numbering.nummer_freigeben(kst_wb, kst_ws, pos)
                log.info("Nummer %s freigegeben", nummer)
            except Exception:
                log.exception("Nummer %s konnte NICHT freigegeben werden", nummer)
        ui.fehler("Fehler", f"{type(e).__name__}: {e}\n\nDie reservierte Rechnungsnummer wurde wieder freigegeben.")
        raise
    finally:
        try:
            if kst_wb is not None:
                kst_wb.Close(SaveChanges=False)
        except Exception:
            pass
        xl.Quit()
