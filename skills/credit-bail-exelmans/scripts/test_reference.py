#!/usr/bin/env python3
"""
Test de non-régression sur un dossier de référence (valeurs validées par un analyste).

Usage : python test_reference.py <dossier_travail> <reference.json> [contrats.json]
  <dossier_travail> : dossier issu de scan_pdfs.py (contient texte/)
  <reference.json>  : valeurs justes, même format que contrats.json
  [contrats.json]   : (optionnel) un résultat du skill à comparer champ par champ

Critère bloquant : la seconde lecture ne doit JAMAIS proposer un candidat unique faux
(sinon une erreur de l'assistant identique pourrait passer pour certaine). Une nouvelle version
du skill n'est livrée que si ce test affiche 0 candidat unique faux et 0 écart sur le résultat.
"""
import json
import subprocess
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
CHAMPS = ["bailleur", "type_contrat", "date_debut", "duree_mois", "loyer_ht", "periodicite",
          "valeur_residuelle_ht", "valeur_initiale_ht", "premier_loyer_majore_ht", "immatriculation"]
NUM = {"loyer_ht", "valeur_residuelle_ht", "valeur_initiale_ht", "premier_loyer_majore_ht"}


def egal(f, a, b):
    if a is None or b is None:
        return a is None and b is None
    if f in NUM:
        return abs(float(a) - float(b)) <= 0.011
    return str(a)[:10] == str(b)[:10] if f == "date_debut" else str(a) == str(b)


def main():
    work, ref = Path(sys.argv[1]), json.loads(Path(sys.argv[2]).read_text(encoding="utf-8"))
    subprocess.run([sys.executable, str(HERE / "lecture_independante.py"), str(work)], check=True, capture_output=True)
    li = json.loads((work / "lecture_independante.json").read_text(encoding="utf-8"))
    faux = justes = tot = 0
    for r in ref:
        c = li.get(Path(r["fichier_source"]).stem, {})
        for f in CHAMPS:
            tot += 1
            d = []
            for v, _s in c.get(f, []):
                if not any(egal(f, v, x) for x in d):
                    d.append(v)
            if len(d) == 1:
                if egal(f, d[0], r.get(f)):
                    justes += 1
                else:
                    faux += 1
                    print(f"CANDIDAT UNIQUE FAUX : {r['fichier_source']} — {f} : lu {d[0]}, attendu {r.get(f)}")
    print(f"Seconde lecture : {tot} champs · {justes} confirmables · {faux} candidat(s) unique(s) faux")
    ecarts = 0
    if len(sys.argv) > 3:
        res = {x["fichier_source"]: x for x in json.loads(Path(sys.argv[3]).read_text(encoding="utf-8"))}
        for r in ref:
            x = res.get(r["fichier_source"])
            if x is None:
                print(f"CONTRAT ABSENT : {r['fichier_source']}")
                ecarts += 1
                continue
            for f in CHAMPS:
                v = x.get(f)
                if v is not None and not egal(f, v, r.get(f)):     # une case vide n'est pas une erreur, une valeur fausse l'est
                    ecarts += 1
                    print(f"VALEUR FAUSSE : {r['fichier_source']} — {f} : {v} au lieu de {r.get(f)}")
        print(f"Résultat comparé : {ecarts} valeur(s) fausse(s)")
    sys.exit(1 if faux or ecarts else 0)


if __name__ == "__main__":
    main()
