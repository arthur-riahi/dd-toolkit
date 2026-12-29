"""Dernière étape — Lit l'onglet Vérifications d'un classeur RECALCULÉ, affiche les contrôles et la liste des points à poser au management.

Usage : python lire_verifications.py classeur.xlsx
(Recalculer d'abord : python /mnt/skills/public/xlsx/scripts/recalc.py classeur.xlsx 1200)
"""
import sys, openpyxl

wb = openpyxl.load_workbook(sys.argv[1], data_only=True)
V = wb["Vérifications"]
print("BASE VALIDÉE :", V["D3"].value, "|", V["D4"].value)
if V["D3"].value is None:
    print("⚠ Valeurs absentes : le classeur n'a pas été recalculé."); sys.exit(1)
for r in range(6, 200):
    num = V.cell(r, 2).value
    if not num or not str(num).startswith("V"):
        break
    st = V.cell(r, 8).value; res = V.cell(r, 6).value
    flag = {"KO": "❌", "OK": "✅", "Info": "ℹ️"}.get(st, "?")
    res_s = f"{res:,.4g}" if isinstance(res, (int, float)) else str(res)
    print(f"{flag} {num:4} [{str(V.cell(r, 5).value):8}] {str(V.cell(r, 4).value)[:95]:95} → {res_s}")

# ---- personnes concernées par les alertes de la Base people (questions au management)
if "Base people" in wb.sheetnames:
    B = wb["Base people"]
    h1 = [c.value for c in B[1]]; h3 = [c.value for c in B[3]]
    col = {}
    for i, v in enumerate(h3):
        if isinstance(v, str) and v not in col:
            col[v] = i + 1
    def bloc(prefixe):
        for i, t in enumerate(h1):
            if isinstance(t, str) and t.startswith(prefixe):
                c, out = i + 1, []
                while c <= len(h3) and h3[c - 1] not in (None, "") and not str(h3[c - 1]).startswith("Check"):
                    out.append((c, h3[c - 1])); c += 1
                return out
        return []
    ratio = bloc("Rém. brute / ETP")
    P = {}
    for n in ("P_coh_min", "P_coh_max"):
        try:
            sh, ref = wb.defined_names[n].attr_text.split("!")
            P[n] = wb[sh.strip("'")][ref.replace("$", "")].value
        except KeyError:
            pass
    lmin, lmax = P.get("P_coh_min", 15000), P.get("P_coh_max", 200000)
    listes = {"Brut / ETP hors seuils (cohérence)": [], "Sans date d'entrée dans le livre de paie": [],
              "Plus payés sans date de sortie dans le livre de paie": [], "Payés sur un exercice qui commence après leur date de sortie": [], "Changement de poste en pleine année (poste de la clôture retenu)": [],
              "Type de contrat non fiable (gardé dans le turnover)": []}
    for r in range(4, B.max_row + 1):
        if B.cell(r, col.get("Société", 2)).value in (None, ""):
            continue
        g = lambda t: B.cell(r, col[t]).value if t in col else None
        qui = f'{g("Société")} {g("Nom")} {g("Prénom") or ""} ({g("Intitulé de poste")})'
        hors = [f"{ex} {-v * 1000:,.0f}" for c, ex in ratio for v in [B.cell(r, c).value] if isinstance(v, (int, float)) and (-v * 1000 > lmax or -v * 1000 < lmin)]
        if hors: listes["Brut / ETP hors seuils (cohérence)"].append(f"{qui} : {', '.join(hors)}")
        if g("Ligne turnover") == "Retenue":
            if g("Date d'entrée") in (None, ""):
                listes["Sans date d'entrée dans le livre de paie"].append(qui)
            if g("Type de contrat") in (None, "", "À classer"):
                listes["Type de contrat non fiable (gardé dans le turnover)"].append(qui)
    # ---- depuis Données compilées : dernier exercice du salarié sans date de sortie alors que sa société continue ; changements de poste
    if "Données compilées" in wb.sheetnames:
        D = wb["Données compilées"]; hd = [c.value for c in D[1]]; ic = {h: i for i, h in enumerate(hd)}
        rows = [x for x in D.iter_rows(min_row=2, values_only=True) if x[0]]
        if "N° exercice" in ic:
            npers, nsoc = {}, {}
            for x in rows:
                npers[x[ic["Clé personne"]]] = max(npers.get(x[ic["Clé personne"]], 0), x[ic["N° exercice"]] or 0)
                nsoc[x[ic["Société"]]] = max(nsoc.get(x[ic["Société"]], 0), x[ic["N° exercice"]] or 0)
            for x in rows:
                n_ = x[ic["N° exercice"]] or 0
                if x[ic["Date de sortie (paie)"]] in (None, "") and n_ == npers[x[ic["Clé personne"]]] and n_ < nsoc[x[ic["Société"]]]:
                    listes["Plus payés sans date de sortie dans le livre de paie"].append(f'{x[ic["Société"]]} {x[ic["Salarié"]]} (dernière paie : {x[ic["Exercice"]]})')
                if x[ic.get("Changement de poste dans l'exercice", -1)] == "Oui" if "Changement de poste dans l'exercice" in ic else False:
                    listes["Changement de poste en pleine année (poste de la clôture retenu)"].append(f'{x[ic["Société"]]} {x[ic["Salarié"]]} — {x[ic["Exercice"]]} : {x[ic["Poste (registre)"]]}')
        # exercices payés après la date de sortie retenue dans la Base people
        try:
            def cells(n):
                sh, ref = wb.defined_names[n].attr_text.split("!")
                return [c[0].value for c in wb[sh.strip("'")][ref.replace("$", "")]]
            ex_deb = {k: v for k, v in zip(cells("P_ex_lib"), cells("P_ex_deb")) if k}
        except KeyError:
            ex_deb = {}
        sorties = {}
        for r in range(4, B.max_row + 1):
            if B.cell(r, col["Ligne turnover"]).value == "Retenue" and B.cell(r, col["Date de sortie"]).value not in (None, ""):
                sorties[B.cell(r, col["Clé personne"]).value] = (B.cell(r, col["Date de sortie"]).value, f'{B.cell(r, col["Société"]).value} {B.cell(r, col["Nom"]).value} {B.cell(r, col["Prénom"]).value or ""}')
        apres = {}
        for x in rows:
            s_ = sorties.get(x[ic["Clé personne"]]); d0 = ex_deb.get(x[ic["Exercice"]])
            if s_ and d0 and d0 > s_[0] and (x[ic["Rémunération brute"]] or 0) != 0:
                apres.setdefault(s_[1] + f" (sortie {s_[0]:%d/%m/%Y})", []).append(f'{x[ic["Exercice"]]} {x[ic["Rémunération brute"]]:,.0f}')
        for k, v in apres.items():
            listes["Payés sur un exercice qui commence après leur date de sortie"].append(f"{k} : payé en {', '.join(v)}")
    for titre, l in listes.items():
        if l:
            print(f"\n{titre} : {len(l)}")
            for x in l[:40]:
                print("  -", x)
            if len(l) > 40:
                print(f"  … et {len(l) - 40} autres")
