"""Fonctions communes aux lecteurs par bailleur (extraction déterministe, sans modèle)."""
import re
import unicodedata
from datetime import date

IMMAT_RE = re.compile(r"\b([A-HJ-NP-TV-Z]{2})[\s\-]?(\d{3})[\s\-]?([A-HJ-NP-TV-Z]{2})\b")
MONTANT = r"(\d{1,3}(?:[ .\u00a0\u202f]?\d{3})*,\d{2}|\d+\.\d{2})"
DATE = r"(\d{1,2})[/.\-](\d{1,2})[/.\-](\d{2,4})"


def norm(s):
    s = unicodedata.normalize("NFD", str(s).lower())
    return "".join(c for c in s if unicodedata.category(c) != "Mn")


def montant(s):
    s = s.replace("\u00a0", "").replace("\u202f", "").replace(" ", "")
    if "," in s:
        s = s.replace(".", "").replace(",", ".")
    return float(s)


def montant_apres(texte, libelle, fenetre=80):
    """Premier montant (format 1 234,56) situé après un libellé (regex, insensible à la casse)."""
    m = re.search(libelle + r"[^\n]{0,%d}?" % fenetre + MONTANT, texte, re.I)
    return montant(m.group(m.lastindex)) if m else None


def date_apres(texte, libelle, fenetre=80):
    m = re.search(libelle + r"[^\n]{0,%d}?" % fenetre + DATE, texte, re.I)
    if not m:
        return None
    d, mo, y = (int(x) for x in m.groups()[-3:])
    y += 2000 if y < 100 else 0
    try:
        return date(y, mo, d).isoformat()
    except ValueError:
        return None


def entier_apres(texte, libelle, fenetre=40):
    m = re.search(libelle + r"[^\n\d]{0,%d}(\d{1,3})" % fenetre, texte, re.I)
    return int(m.group(m.lastindex)) if m else None


def immat_nom_fichier(fichier):
    m = IMMAT_RE.search(fichier.upper())
    return "-".join(m.groups()) if m else None
