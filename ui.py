"""Einfache Dialoge (Tkinter). Import erst bei Verwendung, damit Tests ohne GUI laufen."""
from __future__ import annotations

import sys


def _root():
    import tkinter as tk
    root = tk.Tk()
    root.withdraw()
    root.attributes("-topmost", True)
    return root


def eingabe_dialog():
    from tkinter import simpledialog
    root = _root()
    kz = simpledialog.askstring("Kurzzeichen", "Kurzzeichen des Bearbeiters:", parent=root)
    if not kz or not kz.strip():
        sys.exit("Abgebrochen (kein Kurzzeichen).")
    los = simpledialog.askstring("Los", "Los (z. B. 7g):", parent=root)
    if not los or not los.strip():
        sys.exit("Abgebrochen (kein Los).")
    root.destroy()
    return kz.strip(), los.strip()


def ja_nein(titel: str, text: str) -> bool:
    from tkinter import messagebox
    return messagebox.askyesno(titel, text)


def warnung(titel: str, text: str) -> None:
    from tkinter import messagebox
    messagebox.showwarning(titel, text)


def info(titel: str, text: str) -> None:
    from tkinter import messagebox
    messagebox.showinfo(titel, text)


def fehler(titel: str, text: str) -> None:
    from tkinter import messagebox
    messagebox.showerror(titel, text)
