"""Outils communs : normalisation de texte, lecture de fichiers tabulaires, dates."""
import datetime as dt, json, os, re, unicodedata
from pathlib import Path

HERE = Path(__file__).resolve().parent
DICO = json.loads((HERE.parent / "references" / "dictionnaire.json").read_text(encoding="utf-8"))

def norm(s):
    """Majuscules, sans accents, ponctuation -> espace, espaces simples."""
    if s is None:
        return ""
    s = unicodedata.normalize("NFKD", str(s)).encode("ascii", "ignore").decode()
    s = s.upper().replace("\n", " ")
    s = re.sub(r"[^A-Z0-9%]+", " ", s)
    return re.sub(r"\s+", " ", s).strip()

VIDES = {norm(v) for v in DICO["valeurs_vides"]}

def est_vide(v):
    return v is None or (isinstance(v, str) and norm(v) in VIDES and norm(v) != "0") or (isinstance(v, str) and v.strip() == "")

def to_date(v):
    """Convertit en date (datetime) ; renvoie None si vide/illisible. Ne devine jamais."""
    if v is None:
        return None
    if isinstance(v, dt.datetime):
        return v
    if isinstance(v, dt.date):
        return dt.datetime(v.year, v.month, v.day)
    if isinstance(v, (int, float)):
        if v == 0:
            return None
        if 20000 < v < 80000:  # numéro de série Excel
            return dt.datetime(1899, 12, 30) + dt.timedelta(days=float(v))
        return None
    s = str(v).strip()
    if norm(s) in VIDES:
        return None
    for f in ("%d/%m/%Y", "%d/%m/%y", "%Y-%m-%d", "%Y-%m-%d %H:%M:%S", "%d-%m-%Y", "%d.%m.%Y"):
        try:
            return dt.datetime.strptime(s, f)
        except ValueError:
            pass
    return None

def to_num(v):
    """Nombre ou None. Accepte '1 234,56'. Ne transforme pas un texte en 0."""
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip().replace("\u00a0", "").replace(" ", "")
    if s == "":
        return None
    if re.fullmatch(r"-?\d{1,3}(\.\d{3})*(,\d+)?", s):
        s = s.replace(".", "").replace(",", ".")
    else:
        s = s.replace(",", ".")
    try:
        return float(s)
    except ValueError:
        return None

def lire_tableau(chemin, feuille=None):
    """Renvoie la liste des lignes (listes de valeurs) d'une feuille Excel ou d'un CSV."""
    p = Path(chemin)
    ext = p.suffix.lower()
    if ext in (".xlsx", ".xlsm", ".xltx"):
        import openpyxl
        wb = openpyxl.load_workbook(p, data_only=True, read_only=True)
        ws = wb[feuille] if feuille else wb.worksheets[0]
        rows = [list(r) for r in ws.iter_rows(values_only=True)]
        wb.close()
        return rows
    if ext == ".xls":
        import pandas as pd
        df = pd.read_excel(p, sheet_name=feuille or 0, header=None)
        return df.where(df.notna(), None).values.tolist()
    if ext in (".csv", ".txt"):
        import csv
        raw = p.read_bytes()
        for enc in ("utf-8-sig", "cp1252", "latin-1"):
            try:
                txt = raw.decode(enc); break
            except UnicodeDecodeError:
                continue
        dialect = csv.Sniffer().sniff(txt[:5000], delimiters=";,\t|")
        return [r for r in csv.reader(txt.splitlines(), dialect)]
    raise ValueError(f"Format non géré par le lecteur tabulaire : {ext}")

def lire_tableau_independant(chemin, feuille=None):
    """Seconde lecture indépendante (pandas) pour la double lecture des fichiers Excel."""
    import pandas as pd
    p = Path(chemin)
    if p.suffix.lower() in (".csv", ".txt"):
        return None
    df = pd.read_excel(p, sheet_name=feuille or 0, header=None, keep_default_na=False, na_values=[])
    return [[None if (isinstance(v, str) and v == "") else v for v in row] for row in df.astype(object).values.tolist()]

def feuilles(chemin):
    p = Path(chemin)
    if p.suffix.lower() in (".xlsx", ".xlsm", ".xltx"):
        import openpyxl
        wb = openpyxl.load_workbook(p, read_only=True)
        n = wb.sheetnames; wb.close(); return n
    if p.suffix.lower() == ".xls":
        import pandas as pd
        return list(pd.ExcelFile(p).sheet_names)
    return [None]

def classer(libelle, table):
    """Cherche un libellé dans une table du dictionnaire {categorie: [libellés]}."""
    n = norm(libelle)
    for cat, libs in table.items():
        if n in {norm(x) for x in libs}:
            return cat
    return None
