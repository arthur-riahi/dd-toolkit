"""PDF de paie / registre -> classeur Excel « tel quel », avec double lecture.

Usage : python pdf_vers_tableau.py document.pdf sortie.xlsx

Deux lectures indépendantes des tableaux (stratégie « lignes » et stratégie « texte »
de pdfplumber). Chaque page devient un bloc de lignes dans une feuille unique, avec
en colonne A la référence « p.N ». Les cellules où les deux lectures diffèrent sont
listées dans sortie_ecarts.json ET surlignées en rouge : elles doivent être tranchées
par l'analyste (vérification visuelle de la page) avant toute extraction.
Le fichier produit se traite ensuite comme un Excel (scan_inputs.py puis config).
Limite connue : les livres de paie « en blocs » (rubriques en lignes, un bloc par
salarié) ne sont pas des tableaux : les lire page par page et décrire la structure
dans le config (format « rubriques »), en s'appuyant sur le texte extrait.
"""
import sys, json
import pdfplumber
from openpyxl import Workbook
from openpyxl.styles import PatternFill

def lire(pdf, strat):
    out = []
    for i, page in enumerate(pdf.pages, 1):
        ts = {"vertical_strategy": strat, "horizontal_strategy": strat}
        for t in page.extract_tables(ts) or []:
            for row in t:
                out.append([f"p.{i}"] + [(c or "").replace("\n", " ").strip() for c in row])
    return out

def main(src, dst):
    with pdfplumber.open(src) as pdf:
        a = lire(pdf, "lines"); b = lire(pdf, "text")
    base = a if a else b
    wb = Workbook(); ws = wb.active; ws.title = "PDF"
    from openpyxl.utils.indexed_list import IndexedList
    from openpyxl.styles import Font as _F
    wb._fonts = IndexedList([_F(name="Segoe UI", size=9)])   # police par défaut Exelmans : Segoe UI 9
    rouge = PatternFill("solid", fgColor="F8CBAD")
    ecarts = []
    # comparaison sur les valeurs numériques : chaque nombre lu en stratégie A doit exister dans la même page en stratégie B
    from collections import Counter
    def nums(rows):
        c = Counter()
        for r in rows:
            for v in r[1:]:
                s = v.replace(" ", "").replace("\u00a0", "")
                if s and any(ch.isdigit() for ch in s):
                    c[(r[0], s)] += 1
        return c
    na, nb = nums(a), nums(b)
    manquants = {k for k in na if nb.get(k, 0) < na[k]}
    for r_i, row in enumerate(base, 1):
        for c_i, v in enumerate(row, 1):
            cell = ws.cell(r_i, c_i, v)
            if (row[0], v.replace(" ", "").replace("\u00a0", "")) in manquants:
                cell.fill = rouge; ecarts.append({"ligne": r_i, "colonne": c_i, "valeur": v})
    wb.save(dst)
    json.dump({"lecture_lignes": len(a), "lecture_texte": len(b), "ecarts": ecarts}, open(dst.rsplit(".", 1)[0] + "_ecarts.json", "w"), ensure_ascii=False, indent=1)
    print(f"{dst} : {len(base)} lignes ; {len(ecarts)} valeur(s) non confirmée(s) par la seconde lecture (en rouge).")
    if not a and not b:
        print("⚠ Aucun tableau détecté : PDF scanné (image) ou mise en page en blocs. Voir le skill pdf-reading / OCR.")

if __name__ == "__main__":
    main(sys.argv[1], sys.argv[2])
