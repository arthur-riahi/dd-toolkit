"""Étape 2 — Inventaire des documents d'un dossier.

Usage : python scan_inputs.py <dossier_ou_fichiers...> [--json sortie.json]

Pour chaque feuille : ligne d'en-tête probable, en-têtes reconnus, premières lignes,
lignes de total probables, et un diagnostic de rôle (paie en colonnes / paie par
rubrique / registre / inconnu). Ne modifie rien. Sert à rédiger config.json.
"""
import json, sys
from pathlib import Path
from common import DICO, norm, lire_tableau, feuilles, classer, to_num

EXT = {".xlsx", ".xlsm", ".xls", ".csv", ".txt", ".pdf"}

def score_entete(row):
    txt = [c for c in row if isinstance(c, str) and c.strip()]
    return len(txt)

def reconnaitre(entetes, table):
    out = {}
    for i, h in enumerate(entetes):
        if h is None:
            continue
        for champ, libs in table.items():
            if norm(h) in {norm(x) for x in libs} and champ not in out:
                out[champ] = h
    return out

def diagnostiquer(rows):
    best, best_i = -1, 0
    for i, r in enumerate(rows[:25]):
        s = score_entete(r)
        if s > best:
            best, best_i = s, i
    ent = rows[best_i] if rows else []
    paie_cols = reconnaitre(ent, DICO["colonnes_paie"])
    reg_cols = reconnaitre(ent, DICO["colonnes_registre"])
    rub = [h for h in ent if h is not None and classer(h, DICO["rubriques"])]
    roles = []
    if {"code_rubrique", "montant"} <= set(paie_cols) or {"libelle_rubrique", "montant"} <= set(paie_cols):
        roles.append("paie_rubriques")
    if any(classer(h, {"b": DICO["rubriques"]["Brut"]}) for h in ent if h):
        roles.append("paie_colonnes")
    if {"date_entree", "emploi"} <= set(reg_cols) or {"date_naissance"} <= set(reg_cols):
        roles.append("registre")
    data = rows[best_i + 1:]
    totaux = []
    for j, r in enumerate(data):
        texte = " ".join(norm(c) for c in r if isinstance(c, str))
        nums = sum(1 for c in r if to_num(c) is not None and not isinstance(c, str))
        ident = [c for c in r[:3] if c not in (None, "")]
        if ("TOTAL" in texte) or (nums >= 2 and not ident):
            totaux.append(best_i + 2 + j)
    return {
        "ligne_entete": best_i + 1,
        "entetes": [h for h in ent],
        "colonnes_paie_reconnues": paie_cols,
        "colonnes_registre_reconnues": reg_cols,
        "rubriques_reconnues": {h: classer(h, DICO["rubriques"]) for h in rub},
        "role_probable": roles or ["inconnu"],
        "nb_lignes_donnees": len([r for r in data if any(c not in (None, "") for c in r)]),
        "lignes_total_probables": totaux[-5:],
        "titre": [c for r in rows[:best_i] for c in r if c not in (None, "")][:6],
        "apercu": [r for r in data[:4]],
    }

def main(args):
    out_json = None
    if "--json" in args:
        k = args.index("--json"); out_json = args[k + 1]; args = args[:k] + args[k + 2:]
    fichiers = []
    for a in args:
        p = Path(a)
        fichiers += sorted(x for x in p.rglob("*") if x.suffix.lower() in EXT) if p.is_dir() else [p]
    res = []
    for f in fichiers:
        if f.suffix.lower() == ".pdf":
            res.append({"fichier": f.name, "chemin": str(f), "feuille": None, "role_probable": ["pdf"],
                        "note": "PDF : lire avec scripts/pdf_vers_tableau.py puis rescanner le résultat."})
            continue
        for sh in feuilles(f):
            try:
                rows = lire_tableau(f, sh)
            except Exception as e:
                res.append({"fichier": f.name, "feuille": sh, "erreur": str(e)}); continue
            d = diagnostiquer(rows)
            d.update({"fichier": f.name, "chemin": str(f), "feuille": sh, "dimensions": [len(rows), max((len(r) for r in rows), default=0)]})
            res.append(d)
    txt = json.dumps(res, ensure_ascii=False, indent=1, default=str)
    if out_json:
        Path(out_json).write_text(txt, encoding="utf-8")
    for d in res:
        print(f"\n=== {d['fichier']} | feuille={d.get('feuille')} | rôle probable={d.get('role_probable')}")
        if "entetes" in d:
            print("  en-tête ligne", d["ligne_entete"], ":", [str(h).replace(chr(10), ' ') for h in d["entetes"] if h is not None])
            print("  titre :", d["titre"], "| lignes de données :", d["nb_lignes_donnees"], "| totaux probables :", d["lignes_total_probables"])
            if d["rubriques_reconnues"]:
                print("  rubriques reconnues :", d["rubriques_reconnues"])
            print("  paie :", d["colonnes_paie_reconnues"], "\n  registre :", d["colonnes_registre_reconnues"])
        else:
            print(" ", d.get("note") or d.get("erreur"))

if __name__ == "__main__":
    main(sys.argv[1:])
