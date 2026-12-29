"""Étape mapping (2/2) — Écrit la proposition de mapping (validée avec l'analyste) dans l'onglet Mapping fonction.

Usage : python appliquer_mapping.py classeur.xlsx mapping_propose.json
mapping_propose.json : {"Intitulé de poste": ["EA Map. 1", "EA Map. 2"], ...}

- EA Map. 1 doit appartenir à la liste fixe : Management, Service administratif, Productif, Stagiaire / Apprenti, Non renseigné ;
- chaque proposition est écrite en colonnes C / D (fond orange) et gardée en mémoire en colonnes E / F (masquées) : la Base people
  affiche en orange les lignes dont le mapping est encore la proposition du skill ; une valeur modifiée par l'analyste n'est
  jamais écrasée (case C / D différente de la proposition mémorisée) ;
- recalculer le classeur ensuite. Ne lance aucun tableau (rémunération, effectifs) : ce sont des skills indépendants.
Code retour 2 : catégorie hors liste ou intitulé inconnu.
"""
import sys, json, unicodedata
import openpyxl
from openpyxl.styles import Font, PatternFill

CATS = ["Management", "Service administratif", "Productif", "Stagiaire / Apprenti", "Non renseigné"]
ORANGE = PatternFill("solid", fgColor="FCE4D6")
F_IN = Font(name="Segoe UI", size=9, color="0000FF")

def norm(s):
    return unicodedata.normalize("NFKD", str(s or "")).encode("ascii", "ignore").decode().casefold().strip()

def main(xlsx, js):
    prop = json.load(open(js, encoding="utf-8"))
    canon = {norm(c): c for c in CATS}
    canon.update({"service admin": "Service administratif", "stagiaire": "Stagiaire / Apprenti", "apprenti": "Stagiaire / Apprenti",
                  "stagiaire ou apprenti": "Stagiaire / Apprenti", "stagiaires / apprentis": "Stagiaire / Apprenti"})
    erreurs = [f"{k} → « {v[0]} »" for k, v in prop.items() if norm(v[0]) not in canon]
    if erreurs:
        print("⛔ EA Map. 1 hors liste (" + " / ".join(CATS) + ") :")
        for e in erreurs: print("   -", e)
        sys.exit(2)
    wb = openpyxl.load_workbook(xlsx)
    M = wb["Mapping fonction"]
    lignes = {str(M.cell(r, 1).value).casefold(): r for r in range(4, M.max_row + 1) if M.cell(r, 1).value}
    inconnus, gardes, ecrits = [], [], 0
    for intit, (m1, m2) in prop.items():
        r = lignes.get(str(intit).casefold())
        if r is None:
            inconnus.append(intit); continue
        m1 = canon[norm(m1)]; m2 = str(m2).strip()
        for c_val, c_mem, v in ((3, 5, m1), (4, 6, m2)):
            cur, mem = M.cell(r, c_val).value, M.cell(r, c_mem).value
            if cur not in (None, "") and cur != mem:      # saisi ou modifié par l'analyste : on n'y touche pas
                gardes.append(f"{M.cell(r, 1).value} ({'EA Map. 1' if c_val == 3 else 'EA Map. 2'} = {cur})"); continue
            x = M.cell(r, c_val, v); x.fill = ORANGE; x.font = F_IN
            M.cell(r, c_mem, v).font = Font(name="Segoe UI", size=9, color="808080")
            ecrits += 1
    wb.save(xlsx)
    print(f"Mapping proposé écrit : {ecrits} case(s) en orange dans Mapping fonction. Recalculer le classeur.")
    if gardes:
        print(f"ℹ️ {len(gardes)} case(s) déjà renseignée(s) par l'analyste, conservée(s) : " + " ; ".join(gardes[:10]))
    non_couverts = [M.cell(r, 1).value for r in lignes.values() if M.cell(r, 3).value in (None, "") or M.cell(r, 4).value in (None, "")]
    if non_couverts:
        print(f"⚠ {len(non_couverts)} intitulé(s) encore sans mapping : " + " ; ".join(map(str, non_couverts[:15])))
    if inconnus:
        print(f"⛔ Intitulés absents de l'onglet Mapping fonction : {inconnus}"); sys.exit(2)

if __name__ == "__main__":
    main(sys.argv[1], sys.argv[2])
