#!/usr/bin/env python3
"""
Pré-extraction déterministe : applique les lecteurs par bailleur (scripts/lecteurs/*.py et,
optionnellement, des lecteurs écrits pendant la mission) au texte des PDF scannés.

Usage : python pre_extraire.py <dossier_travail> [--lecteurs-extra <dossier>]
Écrit <dossier_travail>/pre_contrats.json : une entrée par PDF avec les champs déjà lus,
le lecteur utilisé, et la liste des champs indispensables « a_completer » par l'assistant.
"""
import argparse
import importlib.util
import json
import sys
import time
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
from lecteurs._outils import norm  # noqa: E402

INDISPENSABLES = ["bailleur", "entite_preneuse", "type_contrat", "date_debut", "duree_mois",
                  "loyer_ht", "periodicite", "valeur_residuelle_ht"]


def charger(dossiers):
    lecteurs = []
    for d in dossiers:
        for f in sorted(Path(d).glob("*.py")):
            if f.name.startswith("_"):
                continue
            spec = importlib.util.spec_from_file_location(f"lecteur_{f.stem}", f)
            mod = importlib.util.module_from_spec(spec)
            try:
                spec.loader.exec_module(mod)
                lecteurs.append(mod)
            except Exception as e:
                print(f"Lecteur ignoré ({f.name}) : {e}")
    return lecteurs


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("dossier_travail")
    ap.add_argument("--lecteurs-extra")
    a = ap.parse_args()
    t0 = time.time()
    work = Path(a.dossier_travail)
    dossiers = [HERE / "lecteurs"] + ([a.lecteurs_extra] if a.lecteurs_extra else [])
    lecteurs = charger(dossiers)
    inv = {}
    inv_path = work / "inventaire.csv"
    if inv_path.exists():
        lignes = inv_path.read_text(encoding="utf-8-sig").splitlines()
        for l in lignes[1:]:
            parts = l.split(";")
            inv[Path(parts[0]).stem] = parts[0]
    out, stats = [], {}
    for t in sorted((work / "texte").glob("*.txt")):
        texte = t.read_text(encoding="utf-8")
        nt = norm(texte)
        fichier = inv.get(t.stem, t.stem + ".pdf")
        entree = {"fichier_source": fichier, "lecteur": None}
        for lec in lecteurs:
            if all(s in nt for s in lec.SIGNATURES):
                try:
                    champs, deduits = lec.extraire(texte, fichier)
                except Exception as e:
                    entree["erreur_lecteur"] = f"{lec.NOM} : {e}"
                    continue
                entree.update(champs)
                entree["lecteur"] = lec.NOM
                if deduits:
                    entree["deduits"] = deduits
                break
        entree["a_completer"] = [c for c in INDISPENSABLES if entree.get(c) in (None, "")]
        stats[entree["lecteur"] or "aucun"] = stats.get(entree["lecteur"] or "aucun", 0) + 1
        out.append(entree)
    (work / "pre_contrats.json").write_text(json.dumps(out, ensure_ascii=False, indent=1), encoding="utf-8")
    complets = sum(1 for e in out if not e["a_completer"])
    print(f"{len(out)} PDF · lecteurs : {stats} · {complets} complets sans intervention · {time.time() - t0:.1f} s")


if __name__ == "__main__":
    main()
