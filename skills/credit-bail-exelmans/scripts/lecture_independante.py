#!/usr/bin/env python3
"""
Seconde lecture, indépendante de l'assistant et valable pour tout format de contrat de financement.

Pour chaque PDF (texte issu de scan_pdfs.py), produit les valeurs CANDIDATES de chaque champ,
avec leur source :
  - « libellé »    : valeur placée juste après un libellé usuel (Durée, Valeur résiduelle…)
  - « échéancier » : valeur tirée du tableau des échéances (loyer le plus fréquent dont le TTC
                     = HT × 1,2, nombre d'échéances, 1re date, écart entre dates, ligne finale d'option)
Un champ peut avoir 0, 1 ou plusieurs candidats. verifier_contrats.py confronte ensuite la lecture
de l'assistant à ces candidats : accord → valeur certaine ; désaccord, candidats multiples ou absence → à confirmer.

Usage : python lecture_independante.py <dossier_travail>   → <dossier_travail>/lecture_independante.json
"""
import json
import re
import sys
import unicodedata
from collections import Counter
from datetime import date
from pathlib import Path

MT = r"(?<![\d,.])(\d{1,3}(?:[ .\u00a0\u202f]\d{3})*,\d{2}|\d+,\d{2})(?![\d%])"
DT = r"(\d{1,2})[/.](\d{1,2})[/.](\d{4}|\d{2})\b"
MOIS = {"janvier": 1, "fevrier": 2, "mars": 3, "avril": 4, "mai": 5, "juin": 6, "juillet": 7,
        "aout": 8, "septembre": 9, "octobre": 10, "novembre": 11, "decembre": 12}
PERIODES = {"mensuel": ("Mensuel", 1), "trimestriel": ("Trimestriel", 3),
            "semestriel": ("Semestriel", 6), "annuel": ("Annuel", 12)}
BAILLEURS = [  # (motif sans accents, libellé canonique)
    ("credit mutuel leasing", "Crédit Mutuel Leasing (CIC Leasing)"), ("cic leasing", "Crédit Mutuel Leasing (CIC Leasing)"),
    ("natiocredimurs", "Natiocrédimurs"), ("bnp paribas lease group", "BNP Paribas Lease Group"),
    ("bpce lease", "BPCE Lease"), ("societe generale equipment finance", "Société Générale Equipment Finance"),
    ("temsys", "Temsys"), ("ald automotive", "ALD Automotive (Ayvens)"), ("ayvens", "ALD Automotive (Ayvens)"),
    ("arval", "Arval"), ("credit agricole leasing", "Crédit Agricole Leasing & Factoring"), ("franfinance", "Franfinance"),
    ("diac", "DIAC (Mobilize Financial Services)"), ("mobilize financial services", "DIAC (Mobilize Financial Services)"),
    ("rci banque", "RCI Banque"), ("stellantis financial services", "Stellantis Financial Services"),
    ("psa banque", "PSA Banque"), ("credipar", "Crédipar"), ("leasecom", "Leasecom"), ("grenke", "Grenke"),
    ("locam", "Locam"), ("bmw finance", "BMW Finance"), ("mercedes-benz financial", "Mercedes-Benz Financial Services"),
    ("volkswagen bank", "Volkswagen Bank"), ("toyota france financement", "Toyota France Financement"),
    ("lixxbail", "Lixxbail"), ("sofinco", "Sofinco"), ("cofica bail", "Cofica Bail"), ("oseo", "Bpifrance"),
    ("bpifrance", "Bpifrance"), ("hsbc leasing", "HSBC Leasing"), ("cmcic leasing solutions", "CM-CIC Leasing Solutions"),
]


def norm(s):
    s = unicodedata.normalize("NFD", str(s).lower())
    return "".join(c for c in s if unicodedata.category(c) != "Mn")


def mt(s):
    return float(re.sub(r"[ .\u00a0\u202f]", "", s).replace(",", "."))


def mk_date(d, m, y):
    y = int(y)
    y += 2000 if y < 100 else 0
    try:
        return date(y, int(m), int(d))
    except ValueError:
        return None


def ajoute(c, champ, valeur, source):
    if valeur is None:
        return
    c.setdefault(champ, [])
    if not any(v == valeur and s == source for v, s in c[champ]):
        c[champ].append((valeur, source))


def apres_libelle(texte, motif, quoi, portee=90, lignes_suivantes=0):
    """Valeurs (montant / date / entier) situées après un libellé, sur la même ligne
    (ou les N lignes suivantes si rien sur la ligne)."""
    out = []
    lignes = texte.splitlines()
    for i, l in enumerate(lignes):
        m = re.search(motif, norm(l))
        if not m:
            continue
        zones = [l[m.end():m.end() + portee]] + lignes[i + 1:i + 1 + lignes_suivantes]
        for z in zones:
            if quoi == "montant":
                v = [mt(x) for x in re.findall(MT, z)]
            elif quoi == "date":
                v = [x for x in (mk_date(*g) for g in re.findall(DT, z)) if x]
            else:
                v = [int(x) for x in re.findall(r"(?<![\d,.])(\d{1,3})(?![\d,.])", z)]
            if v:
                out.append(v[0])
                break
    return out


def plus_longue_suite(dates):
    """Plus longue sous-suite strictement croissante (ordre d'apparition conservé)."""
    if not dates:
        return []
    n = len(dates)
    lg, prec = [1] * n, [-1] * n
    for i in range(n):
        for j in range(i):
            if dates[j] < dates[i] and lg[j] + 1 > lg[i]:
                lg[i], prec[i] = lg[j] + 1, j
    i = max(range(n), key=lambda k: lg[k])
    out = []
    while i != -1:
        out.append(dates[i])
        i = prec[i]
    return out[::-1]


def echeancier(texte):
    """Analyse le tableau d'échéances : lignes datées portant un loyer HT dont le TTC = HT × 1,2."""
    lignes = []
    for l in texte.splitlines():
        dts = [x for x in (mk_date(*g) for g in re.findall(DT, l)) if x]
        if not dts:
            continue
        sans_pct = re.sub(r"\d{1,2},\d{2}\s*%", " ", l)
        sans_pct = re.sub(r"\d{1,2}[/.]\d{1,2}[/.]\d{2,4}", "  ", sans_pct)   # retirer les dates avant de lire les montants
        mts = [mt(x) for x in re.findall(MT, sans_pct)]
        if not mts:
            continue
        ht = mts[0]
        ttc_ok = any(abs(ht * 1.2 - x) <= 0.02 for x in mts[1:])
        lignes.append({"date": dts[0], "ht": ht, "ttc_ok": ttc_ok, "txt": norm(l),
                       "num1": bool(re.match(r"^\W{0,3}0{0,2}1\s+\d{1,2}[/.]", l.strip()))})
    valides = [x for x in lignes if x["ttc_ok"] and x["ht"] > 0]
    if len(valides) < 3:
        return {}
    mode, n_mode = Counter(x["ht"] for x in valides).most_common(1)[0]
    res = {"loyer": mode, "part_mode": n_mode / len(valides)}
    # lignes appartenant à la série courante (tolérance ±3 % pour absorber les erreurs d'OCR sur les chiffres)
    # dates de la série, dans l'ordre d'apparition ; on garde la plus longue suite croissante
    # (écarte les dates mal lues par l'OCR, ex. « 06/1/2023 » au milieu de 2023)
    brut = [x["date"] for x in lignes if abs(x["ht"] - mode) <= 0.03 * mode]
    serie = sorted(set(plus_longue_suite(brut)))
    premiere = min(valides, key=lambda x: x["date"])
    if premiere["ht"] > 1.5 * mode and premiere["date"] <= serie[0]:
        res["premier_loyer_majore"] = premiere["ht"]
        dates = sorted({premiere["date"], *serie})
    else:
        dates = serie
    res["premiere_date"] = dates[0]
    # la 1re date est fiable si l'échéancier est complet ou si la ligne n° 1 est lue
    res["premiere_date_sure"] = any(x["num1"] and x["date"] == dates[0] for x in lignes)
    ecarts = [(b.year - a.year) * 12 + b.month - a.month for a, b in zip(dates, dates[1:])]
    if ecarts:
        pas = Counter(ecarts).most_common(1)[0][0]
        res["pas_mois"] = pas
        res["complet"] = all(e == pas for e in ecarts)
        res["nb_echeances"] = len(dates)
    # ligne finale d'option d'achat : après la série, montant cohérent en TVA, libellé VR / option
    for x in lignes:
        if x["date"] > dates[-1] or re.match(r"^\W*(vr|ur|v\.r|option)", x["txt"].strip()):
            if x["ttc_ok"] and 0 < x["ht"] < mode:
                res.setdefault("vr_ligne", []).append(x["ht"])
    return res


def lire(texte, fichier=""):
    c = {}
    nt = norm(texte)
    p1 = norm(texte.split("===== PAGE 2 =====")[0])

    # --- bailleur
    trouves = sorted({can for mot, can in BAILLEURS if mot in nt})
    for b in trouves:
        ajoute(c, "bailleur", b, "libellé")

    # --- type de contrat (1re page ou libellé « Produit »)
    types = set()
    for motif, t in ((r"cr[e]dit[\s-]*bail", "Crédit-bail"), (r"location avec option d.achat", "LOA"),
                     (r"location longue duree", "LLD"), (r"location financiere", "Location financière")):
        if re.search(motif, p1):
            types.add(t)
    for t in sorted(types):
        ajoute(c, "type_contrat", t, "libellé")

    # --- durée
    for v in apres_libelle(texte, r"duree(?: de (?:la )?(?:location|financement|contrat))?\s*:?", "entier", 40):
        if 6 <= v <= 120:
            ajoute(c, "duree_mois", v, "libellé")
    for m in re.finditer(r"(?m)^\s*(\d{2,3})\s+(mensuel|trimestriel|semestriel|annuel)", nt):
        ajoute(c, "duree_mois", int(m.group(1)), "libellé")
        ajoute(c, "periodicite", PERIODES[m.group(2)][0], "libellé")

    # --- périodicité
    for m in re.finditer(r"periodicite\s*:?\s*(mensuel|trimestriel|semestriel|annuel)", nt):
        ajoute(c, "periodicite", PERIODES[m.group(1)][0], "libellé")

    # --- dates
    for v in apres_libelle(texte, r"date de debut(?: de (?:la )?(?:location|contrat))?|mise a disposition|prise d.effet|periode de facturation du", "date", 60):
        ajoute(c, "date_debut", v.isoformat(), "libellé")
    for v in apres_libelle(texte, r"date de fin(?: de (?:la )?(?:location|contrat))?", "date", 60):
        ajoute(c, "date_fin_contractuelle", v.isoformat(), "libellé")

    # durée = écart entre une date de début et une date de fin toutes deux écrites
    for d1 in [x for x, s in c.get("date_debut", []) if s == "libellé"]:
        for d2 in [x for x, s in c.get("date_fin_contractuelle", []) if s == "libellé"]:
            a_, b_ = date.fromisoformat(d1), date.fromisoformat(d2)
            n = (b_.year - a_.year) * 12 + b_.month - a_.month
            if 6 <= n <= 120 and a_.day == b_.day:
                ajoute(c, "duree_mois", n, "dates début/fin écrites")

    # --- valeur résiduelle / option d'achat
    for v in apres_libelle(texte, r"valeur residuelle|option d.achat|prix de levee", "montant", 60):
        ajoute(c, "valeur_residuelle_ht", v, "libellé")

    # --- montant initial (bonus)
    for v in apres_libelle(texte, r"montant (?:du )?financ\w*(?: ht)?|financement ht|prix d.achat ht|prix de revient ht", "montant", 200, 1):
        ajoute(c, "valeur_initiale_ht", v, "libellé")
    for m in re.finditer(r"(?m)^\s*\d{2,3}\s+(?:mensuel|trimestriel|semestriel|annuel)\w*\s+" + MT, texte, re.I):
        ajoute(c, "valeur_initiale_ht", mt(m.group(1)), "libellé")

    # --- échéancier
    e = echeancier(texte)
    if e:
        ajoute(c, "loyer_ht", e["loyer"], "échéancier")
        if "premier_loyer_majore" in e:
            ajoute(c, "premier_loyer_majore_ht", e["premier_loyer_majore"], "échéancier")
        if e.get("complet") or e.get("premiere_date_sure"):
            ajoute(c, "date_debut", e["premiere_date"].isoformat(), "échéancier")
        per = {1: "Mensuel", 3: "Trimestriel", 6: "Semestriel", 12: "Annuel"}.get(e.get("pas_mois"))
        if per:
            ajoute(c, "periodicite", per, "échéancier")
        if e.get("complet") and e.get("pas_mois"):
            ajoute(c, "duree_mois", e["nb_echeances"] * e["pas_mois"], "échéancier")
        for v in e.get("vr_ligne", []):
            ajoute(c, "valeur_residuelle_ht", v, "échéancier")
        c["_echeancier"] = {k: (v.isoformat() if isinstance(v, date) else v) for k, v in e.items()}

    # --- immatriculation (bonus)
    for m in re.finditer(r"\b([A-HJ-NP-TV-Z]{2})-(\d{3})-([A-HJ-NP-TV-Z]{2})\b", texte):
        ajoute(c, "immatriculation", "-".join(m.groups()), "libellé")
    return c


def main():
    work = Path(sys.argv[1])
    out = {}
    for t in sorted((work / "texte").glob("*.txt")):
        out[t.stem] = lire(t.read_text(encoding="utf-8"), t.stem)
    (work / "lecture_independante.json").write_text(json.dumps(out, ensure_ascii=False, indent=1, default=str),
                                                    encoding="utf-8")
    print(f"{len(out)} PDF relus par la lecture indépendante.")


if __name__ == "__main__":
    main()
