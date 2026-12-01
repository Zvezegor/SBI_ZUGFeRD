"""Outlook-Entwurf mit Rechnung und Los-Aufstellung."""
from __future__ import annotations

from . import config


def entwurf_erstellen(an: str, nummer: str, los: str, anhaenge: list[str], senden: bool = False) -> None:
    import win32com.client as win32
    mail = win32.Dispatch("Outlook.Application").CreateItem(0)
    mail.To = an
    mail.Subject = f"Rechnung {nummer} – Schülerbeförderung Los {los}"
    mail.Body = (f"Sehr geehrte Damen und Herren,\n\nanbei erhalten Sie die Rechnung Nr. {nummer} (ZUGFeRD) "
                 f"mit der zugehörigen Aufstellung der Fahrten.\n\nMit freundlichen Grüßen\n{config.VERKAEUFER['name']}")
    for a in anhaenge:
        mail.Attachments.Add(a)
    if senden:
        mail.Send()
    else:
        mail.Display()
