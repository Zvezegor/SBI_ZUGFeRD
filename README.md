# rechnung-zugferd

Erzeugt aus dem Excel-Rechnungsblatt einer Schulbus-Los-Abrechnung eine **ZUGFeRD-Rechnung**
(PDF/A-3 mit eingebettetem XML nach EN 16931), vergibt die Rechnungsnummer aus dem Excel-Register
und legt einen Outlook-Entwurf an.

> **Status: Entwurf / Übergangslösung.** Interne Eigenentwicklung der Stadtbus Ingolstadt GmbH.
> Noch nicht in der Zielumgebung getestet und noch nicht von der IT freigegeben (siehe [Status und Grenzen](#status-und-grenzen)).

## Inhalt

- [Warum](#warum)
- [Ablauf](#ablauf)
- [Voraussetzungen](#voraussetzungen)
- [Installation](#installation)
- [Benutzung](#benutzung)
- [Konfiguration](#konfiguration)
- [Projektstruktur](#projektstruktur)
- [Tests](#tests)
- [Status und Grenzen](#status-und-grenzen)
- [Datenschutz und Sicherheit](#datenschutz-und-sicherheit)
- [Dokumentation](#dokumentation)

## Warum

Ab 01.01.2027 müssen inländische B2B-Rechnungen grundsätzlich als E-Rechnung (strukturiertes Format nach
EN 16931) ausgestellt werden; für 2027 gilt eine Ausnahme nur bis 800.000 € Vorjahresumsatz
(§ 14 UStG, § 27 Abs. 38 UStG). Die Schulbus-Rechnungen entstehen bisher als PDF aus Excel.
Das Skript erzeugt daraus ZUGFeRD, ohne den gewohnten Ablauf zu ändern.

## Ablauf

```mermaid
flowchart TD
    A[Kurzzeichen und Los eingeben] --> B[Preisliste lesen: E-Mail, Debitor, Rechnungsblatt]
    B --> C[Rechnungsnummer im Register G: reservieren]
    C --> D[Nummer und Datum ins Rechnungsblatt einsetzen<br/>Preise-Datei nur lesend]
    D --> E[Positionen, Empfänger, Leistungsmonat lesen]
    E --> F[Rechnungsblatt und Los-Blätter als PDF exportieren]
    F --> G[PDF/A-3 mit Ghostscript erzeugen]
    E --> H[XML EN 16931 bauen]
    G --> I[XML einbetten, XSD-Prüfung]
    H --> I
    I --> J[Optional: veraPDF-Prüfung]
    J --> K[Dateien ablegen und Outlook-Entwurf anzeigen]
    C -. Fehler .-> L[Nummer wieder freigeben]
```

Kontrollen: Nummer wird bei Fehlern freigegeben, Beträge im Excel werden gegen das XML abgeglichen
(Toleranz 0,02 €), das XML wird gegen das XSD geprüft, die E-Mail wird standardmäßig **nicht** gesendet.
Jeder Lauf wird in `Rechnungen_PDF/rechnung_zugferd.log` protokolliert.

## Voraussetzungen

- Windows mit Microsoft Excel und Outlook (Zugriff per COM)
- Python 3.9 oder neuer
- Python-Pakete: `pywin32`, `factur-x`, `pypdf` (siehe `requirements.txt`)
- [Ghostscript](https://www.ghostscript.com/) (64 bit) – für PDF/A-3 erforderlich
- optional: [veraPDF](https://verapdf.org/) für die PDF/A-Prüfung
- Schreibzugriff auf das Rechnungsnummern-Register (`G:\Rechnungsnummern`)

## Installation

```bat
git clone <repository-url> rechnung-zugferd
cd rechnung-zugferd
python -m venv .venv
.venv\Scripts\activate
pip install -r requirements.txt
```

Die Preise-Datei (`*Preise*.xlsx` bzw. `.xlsm`) liegt im selben Ordner wie `rechnung_zugferd.py`.

## Benutzung

```bat
python rechnung_zugferd.py                 :: Dialog fragt Kurzzeichen und Los
python rechnung_zugferd.py KZ 7g           :: ohne Dialog
python rechnung_zugferd.py KZ 7g C:\pfad\Preise.xlsx
```

Ergebnis in `Rechnungen_PDF\<Jahr>\`:

| Datei | Inhalt |
|---|---|
| `Rechnung_<Nr>_Los<Los>.pdf` | ZUGFeRD-Rechnung (PDF/A-3 + `factur-x.xml`) |
| `Los_<Nr>_Los<Los>.pdf` | Aufstellung der Fahrten (falls Los-Blätter verknüpft) |
| `rechnung_zugferd.log` | Protokoll der Läufe |

Danach öffnet sich ein Outlook-Entwurf. Vor dem Senden prüfen; `SENDEN = True` in der Konfiguration sendet sofort.

## Konfiguration

Alle Einstellungen stehen in `src/rechnung_zugferd/config.py`:

| Einstellung | Bedeutung | Standard |
|---|---|---|
| `NUMMERN_ROOT` | Ablage der Nummernregister | `G:\Rechnungsnummern` |
| `KST_BLATT` | Blatt der Kostenstelle im Register | `KSt -19-` |
| `PREISLISTE` | Blatt mit Los, E-Mail, Debitor, Rechnungsblatt | `Preisliste` |
| `MWST_SATZ` | Steuersatz in % für alle Positionen | `7.0` |
| `SENDEN` | E-Mail sofort senden | `False` |
| `GS_PFAD` | Pfad zu `gswin64c.exe` (sonst automatische Suche) | leer |
| `LEISTUNGSZEITRAUM_PFLICHT` | Abbruch, wenn „Leistungsmonat“ nicht lesbar | `True` |
| `VERKAEUFER`, `ZAHLUNGSBEDINGUNG` | Stammdaten der Rechnung | siehe Datei |

## Projektstruktur

```
rechnung-zugferd/
├── rechnung_zugferd.py          Startdatei (kompatibel zum bisherigen Aufruf)
├── src/rechnung_zugferd/
│   ├── app.py                   Ablaufsteuerung und Protokoll
│   ├── config.py                Einstellungen
│   ├── excel_io.py              Lesen von Preisliste und Rechnungsblatt (Excel/COM)
│   ├── numbering.py             Rechnungsnummern reservieren/freigeben
│   ├── xml_builder.py           CII-XML (EN 16931), reine Funktionen
│   ├── zeitraum.py              Leistungsmonat → Zeitraum
│   ├── pdfa.py                  PDF/A-3 (Ghostscript), veraPDF, PDF-Merge
│   ├── mail.py                  Outlook-Entwurf
│   └── ui.py                    Dialoge (Tkinter)
├── tests/                       pytest
├── docs/                        Dokumentation für die IT (Word)
└── .github/workflows/ci.yml     Tests bei jedem Push
```

## Tests

```bat
pip install -r requirements-dev.txt
pytest
```

Die Tests decken XML-Aufbau, Summen, Sonderzeichen, Leistungszeitraum und die XSD-Gültigkeit ab.
Excel-, Outlook- und Ghostscript-Teile werden **nicht** automatisch getestet; dafür gibt es den
Testplan in `docs/`.

## Status und Grenzen

- Steuersatz fest (7 %, Kategorie „S“); andere Steuerfälle (z. B. 19 %, Befreiung) sind nicht abgebildet.
- Nur ZUGFeRD (Profil EN 16931); keine XRechnung/Leitweg-ID für öffentliche Auftraggeber.
- Empfängername und -adresse werden aus Textzeilen des Rechnungsblatts abgeleitet; Stichproben nötig.
- Prüfung des XML nur gegen das XSD, nicht gegen die Geschäftsregeln der EN 16931.
  Zusätzlich einen Validator einsetzen (z. B. KoSIT-Prüftool) und das XML sichtprüfen (z. B. Quba-Viewer).
- GoBD-konforme Archivierung und Verfahrensdokumentation sind nicht Teil des Skripts.
- Vor dem Produktivbetrieb mit einer Kopie der Preise-Datei und einem Test-Register prüfen.

## Datenschutz und Sicherheit

- Alle Daten bleiben lokal bzw. auf den Firmenlaufwerken; zur Laufzeit keine Internetverbindung und keine Übertragung an Dritte.
- Die Preise-Datei wird nur lesend geöffnet und nicht gespeichert; geändert wird ausschließlich das Nummernregister.
- Keine Zugangsdaten im Code. Echte Excel-Dateien und Ausgaben gehören nicht ins Repository (`.gitignore`).
- Verwendete Bibliotheken und Ghostscript haben eigene Lizenzen; Prüfung durch die IT vor Freigabe.

## Dokumentation

- `docs/Dokumentation_Eigenentwicklung_ZUGFeRD.docx` – Beschreibung, Risiken, Alternativen, Test- und Freigabeplan für das IT-Ticket
- `CHANGELOG.md` – Änderungen

## Lizenz

Interne Eigenentwicklung, alle Rechte vorbehalten (siehe `LICENSE`).
