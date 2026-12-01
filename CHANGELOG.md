# Changelog

Format nach [Keep a Changelog](https://keepachangelog.com/de/1.1.0/).

## [Unreleased] – 0.2.0.dev0

### Hinzugefügt
- Leistungszeitraum (Feld „Leistungsmonat“) wird als `BillingSpecifiedPeriod` ins XML übernommen
  (Pflichtangabe nach § 14 Abs. 4 UStG). Abbruch mit Fehlermeldung, wenn der Monat nicht lesbar ist
  (`LEISTUNGSZEITRAUM_PFLICHT`).
- Protokolldatei `Rechnungen_PDF/rechnung_zugferd.log` (Benutzer, Kurzzeichen, Los, Nummer, Beträge, Ergebnis).
- Automatisierte Tests (XML-Aufbau, Summen, Leistungszeitraum, XSD) und CI-Workflow.
- Projektstruktur als Python-Paket, README, Dokumentation.

### Geändert
- Skript in Module aufgeteilt; Verhalten und Einstellungen unverändert. Startdatei `rechnung_zugferd.py` bleibt.

### Bekannt / offen
- Noch nicht in der Zielumgebung (Windows, Excel, Outlook, Ghostscript) getestet.
- Steuersatz fest 7 %, nur Kategorie „S“; keine XRechnung/Leitweg-ID; Prüfung nur gegen XSD.
- GoBD-konforme Archivierung nicht Teil des Skripts.

## [0.1.0] – Ausgangsstand
- Einzeldatei-Skript: Nummernvergabe, ZUGFeRD (PDF/A-3b + XML EN 16931), Los-PDF, Outlook-Entwurf.
