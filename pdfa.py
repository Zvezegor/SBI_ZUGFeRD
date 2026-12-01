"""PDF/A-3-Erzeugung (Ghostscript), optionale veraPDF-Prüfung, PDF-Zusammenführung."""
from __future__ import annotations

import glob
import os
import shutil
import subprocess

from . import config


def finde_ghostscript(ordner: str = ""):
    if config.GS_PFAD and os.path.exists(config.GS_PFAD):
        return config.GS_PFAD
    gs = shutil.which("gswin64c") or shutil.which("gswin32c")
    if gs:
        return gs
    for muster in (os.path.join(ordner, "gs", "**", "bin", "gswin64c.exe"),
                   r"C:\Program Files\gs\gs*\bin\gswin64c.exe",
                   r"C:\Program Files (x86)\gs\gs*\bin\gswin32c.exe"):
        t = sorted(glob.glob(muster, recursive=True))
        if t:
            return t[-1]
    return None


def pdfa3_erzeugen(pdf_in: str, pdf_out: str, ordner: str = "") -> None:
    gs = finde_ghostscript(ordner)
    if not gs:
        raise RuntimeError("Ghostscript nicht gefunden. Ohne Ghostscript ist kein PDF/A-3 möglich.")
    root = os.path.dirname(os.path.dirname(gs))
    icc = None
    for muster in (os.path.join(root, "iccprofiles", "default_rgb.icc"),
                   os.path.join(root, "*", "iccprofiles", "default_rgb.icc")):
        t = glob.glob(muster)
        if t:
            icc = os.path.abspath(t[0])
            break
    if not icc:
        raise RuntimeError("ICC-Profil default_rgb.icc der Ghostscript-Installation nicht gefunden.")
    defps = os.path.join(os.path.dirname(pdf_out), "PDFA_def.ps")
    with open(defps, "w", encoding="ascii") as f:
        f.write("%!\n/ICCProfile (" + icc.replace("\\", "/") + ") def\n"
                "[/_objdef {icc_PDFA} /type /stream /OBJ pdfmark\n[{icc_PDFA} <</N 3>> /PUT pdfmark\n"
                "[{icc_PDFA} ICCProfile (r) file /PUT pdfmark\n[/_objdef {OutputIntent_PDFA} /type /dict /OBJ pdfmark\n"
                "[{OutputIntent_PDFA} <</Type /OutputIntent /S /GTS_PDFA1 /DestOutputProfile {icc_PDFA} "
                "/OutputConditionIdentifier (sRGB) /Info (sRGB) /RegistryName (http://www.color.org)>> /PUT pdfmark\n"
                "[{Catalog} <</OutputIntents [ {OutputIntent_PDFA} ]>> /PUT pdfmark\n")
    r = subprocess.run([gs, "-dPDFA=3", "-dBATCH", "-dNOPAUSE", "-dQUIET", "-dNOOUTERSAVE",
                        "-dPDFACompatibilityPolicy=1", "-sColorConversionStrategy=RGB",
                        "-sProcessColorModel=DeviceRGB", "-sDEVICE=pdfwrite",
                        "-sOutputFile=" + pdf_out, defps, pdf_in], capture_output=True, text=True)
    if r.returncode != 0 or not os.path.exists(pdf_out):
        raise RuntimeError("Ghostscript-Konvertierung fehlgeschlagen:\n" + (r.stderr or r.stdout)[:800])


def verapdf_pruefen(pdf: str):
    """(geprüft?, bestanden?, Auszug). Ohne veraPDF: (False, None, '')."""
    v = shutil.which("verapdf") or shutil.which("verapdf.bat")
    if not v:
        return False, None, ""
    r = subprocess.run([v, "--flavour", "3b", pdf], capture_output=True, text=True)
    return True, 'isCompliant="true"' in r.stdout, r.stdout[:500]


def pdfs_zusammen(liste, ziel: str) -> None:
    from pypdf import PdfReader, PdfWriter
    w = PdfWriter()
    for p in liste:
        for s in PdfReader(p).pages:
            w.add_page(s)
    with open(ziel, "wb") as f:
        w.write(f)
