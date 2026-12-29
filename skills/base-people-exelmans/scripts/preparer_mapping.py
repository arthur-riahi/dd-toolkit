"""Étape mapping (1/2) — Prépare la proposition de mapping : un récapitulatif par intitulé de poste pour le dialogue avec l'analyste.

Usage : python preparer_mapping.py classeur.xlsx [postes.json]
(le classeur doit avoir été RECALCULÉ après ajouter_base_people.py)

Affiche, pour chaque intitulé de l'onglet Mapping fonction : nombre de lignes, sociétés, départements, types de contrat,
brut / ETP annualisé moyen (dernier exercice) et le mapping déjà présent. Écrit le même contenu en JSON (par défaut postes_mapping.json)
pour rédiger mapping_propose.json, appliqué ensuite par appliquer_mapping.py.
"""
import sys, json, collections, statistics
import openpyxl

def main(xlsx, out_json="postes_mapping.json"):
    wb = openpyxl.load_workbook(xlsx, data_only=True)
    if "Mapping fonction" not in wb.sheetnames or "Base people" not in wb.sheetnames:
        sys.exit("⛔ Onglets Mapping fonction / Base people absents : lancer d'abord ajouter_base_people.py puis recalculer.")
    B = wb["Base people"]
    h1 = [B.cell(1, c).value for c in range(1, B.max_column + 1)]
    h3 = [B.cell(3, c).value for c in range(1, B.max_column + 1)]
    col = {}
    for i, v in enumerate(h3):
        if isinstance(v, str) and v not in col:
            col[v] = i + 1
    def bloc(prefixe):
        for i, t in enumerate(h1):
            if isinstance(t, str) and t.startswith(prefixe):
                c, cols = i + 1, []
                while c <= len(h3) and h3[c - 1] not in (None, "") and not str(h3[c - 1]).startswith("Check"):
                    cols.append(c); c += 1
                return cols
        return []
    c_ratios = bloc("Rém. brute / ETP")
    if B["A4"].value is None and B.cell(4, col["Société"]).value is None:
        sys.exit("⛔ Base people vide.")
    if B.cell(4, col["EA Map. 1"]).value is None:
        sys.exit("⛔ Le classeur n'a pas été recalculé (valeurs absentes) : lancer recalc.py.")
    agg = collections.OrderedDict()
    for r in range(4, B.max_row + 1):
        soc = B.cell(r, col["Société"]).value
        if soc in (None, ""):
            continue
        g = lambda t: B.cell(r, col[t]).value if t in col else None
        p = str(g("Intitulé de poste") or "")
        a = agg.setdefault(p.casefold(), dict(intitule=p, lignes=0, societes=collections.Counter(), departements=collections.Counter(),
                                              contrats=collections.Counter(), ratios=[]))
        a["lignes"] += 1
        a["societes"][soc] += 1
        for k, t in (("departements", "Département"), ("contrats", "Type de contrat")):
            v = g(t)
            if v not in (None, ""):
                a[k][str(v)] += 1
        for c in reversed(c_ratios):            # dernier exercice où la ligne a un brut / ETP
            v = B.cell(r, c).value
            if isinstance(v, (int, float)) and v != 0:
                a["ratios"].append(-v); break
    M = wb["Mapping fonction"]
    actuel = {}
    for r in range(4, M.max_row + 1):
        v = M.cell(r, 1).value
        if v:
            actuel[str(v).casefold()] = dict(map1=M.cell(r, 3).value, map2=M.cell(r, 4).value,
                                             proposition=(M.cell(r, 5).value not in (None, "") and M.cell(r, 3).value == M.cell(r, 5).value))
    P = wb["Paramètres"]
    societes = {}
    def cells(n):
        sh, ref = wb.defined_names[n].attr_text.split("!")
        return [c[0].value for c in wb[sh.strip("'")][ref.replace("$", "")]]
    for k, v in zip(cells("Ent_Code"), cells("Ent_Nom")):
        if k: societes[k] = v or k
    res = []
    for k, a in sorted(agg.items(), key=lambda kv: -kv[1]["lignes"]):
        res.append(dict(intitule=a["intitule"], lignes=a["lignes"], societes=dict(a["societes"]),
                        departements=dict(a["departements"].most_common(3)), contrats=dict(a["contrats"]),
                        brut_etp_k=round(statistics.mean(a["ratios"]), 1) if a["ratios"] else None,
                        mapping_actuel=actuel.get(k, {})))
    json.dump(dict(dossier=str(B["A1"].value or "").split("—", 1)[-1].strip(), societes=societes, postes=res),
              open(out_json, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
    print(f"Dossier : {B['A1'].value} — sociétés : {', '.join(f'{k} ({v})' for k, v in societes.items())}")
    print(f"{len(res)} intitulés de poste ; brut / ETP annualisé en k€ (dernier exercice de chaque ligne)\n")
    print(f"{'Intitulé':45} {'Lig':>4} {'Brut/ETP':>8}  {'Contrats':22} {'Départements':30} Mapping actuel")
    for x in res:
        m = x["mapping_actuel"]
        mm = f"{m.get('map1') or ''} / {m.get('map2') or ''}" + (" (proposé)" if m.get("proposition") else "") if m.get("map1") or m.get("map2") else "—"
        print(f"{x['intitule'][:45]:45} {x['lignes']:>4} {str(x['brut_etp_k'] or '-'):>8}  "
              f"{', '.join(x['contrats'])[:22]:22} {', '.join(x['departements'])[:30]:30} {mm}")
    print(f"\nDétail écrit dans {out_json}.")

if __name__ == "__main__":
    main(*sys.argv[1:3])
