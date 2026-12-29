"""Lit un classeur de balance âgée RECALCULÉ : contrôles, puis tiers concernés par les alertes et synthèse des tranches.

Usage : python lire_verifications.py classeur.xlsx
"""
import sys, openpyxl

wb = openpyxl.load_workbook(sys.argv[1], data_only=True)
V = wb["Vérifications"]
if V["H6"].value is None:
    print("⚠ Valeurs absentes : le classeur n'a pas été recalculé."); sys.exit(1)
ko = [V.cell(r, 2).value for r in range(6, 100) if V.cell(r, 5).value == "Bloquant" and V.cell(r, 8).value == "KO"]
print("Contrôles bloquants KO :", ", ".join(ko) if ko else "aucun", "|", V["D4"].value)
for r in range(6, 100):
    num = V.cell(r, 2).value
    if not num or not str(num).startswith("V"):
        break
    st, res = V.cell(r, 8).value, V.cell(r, 6).value
    flag = {"KO": "❌", "OK": "✅", "Info": "ℹ️"}.get(st, "?")
    res_s = f"{res:,.3f}" if isinstance(res, (int, float)) else str(res)
    print(f"{flag} {num} [{str(V.cell(r, 5).value):8}] {str(V.cell(r, 4).value)[:110]:110} → {res_s}")

for B in [ws for ws in wb.worksheets if ws.title.startswith("BAG ")]:
    h6 = [c.value for c in B[6]]; h7 = [c.value for c in B[7]]
    tr = [i for i, x in enumerate(h6) if isinstance(x, str) and (x.startswith("< ") or x.startswith("> ") or " - " in x)]
    i_s = h6.index("Solde")
    rows = [r for r in B.iter_rows(min_row=8, values_only=True) if r[3] and r[2] != "Total"]
    tot = [sum((r[i] or 0) for r in rows) for i in tr]
    print(f"\n{B.title} — solde {sum((r[i_s] or 0) for r in rows):,.1f} k€ ; tranches (k€) : "
          + " | ".join(f"{h6[i]} {t:,.1f}" for i, t in zip(tr, tot)))
    vieux = [(r[0], r[2], r[tr[-1]]) for r in rows if abs(r[tr[-1]] or 0) > 0.0005]
    if vieux:
        print(f"  Plus de {h6[tr[-1]][2:]} — à analyser en profondeur : {len(vieux)}")
        for e, n, v in sorted(vieux, key=lambda x: -abs(x[2]))[:40]:
            print(f"   - {e} {n} : {v:,.1f} k€")
    sens = 1 if "CLT" in B.title else -1
    inv = [(r[0], r[2], r[i_s]) for r in rows if (r[i_s] or 0) * sens < -0.0005]
    if inv:
        print(f"  Soldes inverses ({'clients créditeurs' if sens == 1 else 'fournisseurs débiteurs'}, placés en 1re tranche) : {len(inv)}")
        for e, n, v in inv[:20]:
            print(f"   - {e} {n} : {v:,.1f} k€")

# ---- balance âgée par lettrage : lettrage incomplet et vieilles factures que l'apurement ne montre pas
for nom in ("Créances clients", "Dettes fournisseurs"):
    if nom not in wb.sheetnames:
        continue
    A = wb[nom]; sg = 1 if nom == "Créances clients" else -1
    rt = next((r for r in range(10, A.max_row + 1) if A.cell(r, 4).value == nom), None)
    h7 = {str(A.cell(7, c).value): c for c in range(1, A.max_column + 1) if A.cell(7, c).value}
    cb = next((c for t, c in h7.items() if "par lettrage" in t), None)
    ca = next((c for t, c in h7.items() if "par apur" in t), None)
    if not rt or not cb:
        continue
    ce = cb - 2
    inc = [(A.cell(r, 4).value, A.cell(r, ce).value) for r in range(10, rt) if abs(A.cell(r, ce).value or 0) > 0.0005]
    old = [(A.cell(r, 4).value, (A.cell(r, cb + 3).value or 0) + (A.cell(r, cb + 4).value or 0)) for r in range(10, rt)
           if sg * ((A.cell(r, cb + 3).value or 0) + (A.cell(r, cb + 4).value or 0)) > 0.5
           and sg * ((A.cell(r, ca + 3).value or 0) + (A.cell(r, ca + 4).value or 0)) < 0.5]
    print(f"\n{nom} — par lettrage : total non lettré {A.cell(rt, ce - 1).value:,.1f} k€ ; tranches : "
          + " | ".join(f"{A.cell(9, c).value} {A.cell(rt, c).value:,.1f}" for c in range(cb, cb + 5)))
    if old:
        print(f"  Plus de 90 jours par lettrage, invisibles par apurement : {len(old)}")
        for n, v in old: print(f"   - {n} : {v:,.1f} k€")
    if inc:
        print(f"  Lettrage incomplet (total non lettré ≠ solde) : {len(inc)}")
        for n, v in inc[:20]: print(f"   - {n} : écart {v:,.1f} k€")

# ---- lettrage du skill (onglet FEC retraité) : nombre d'écritures et montant des factures par règle
if "FEC retraité" in wb.sheetnames:
    import collections
    R = openpyxl.load_workbook(sys.argv[1], read_only=True, data_only=True)["FEC retraité"]; R.reset_dimensions()
    it = R.iter_rows(values_only=True); h = list(next(it)); ix = {}
    for i, x in enumerate(h): ix.setdefault(x, i)
    st = collections.defaultdict(lambda: [0, 0.0, set()])
    for r in it:
        r = list(r) + [None] * (len(h) - len(r))
        src = r[ix["Source du lettrage"]]
        if src is None or src == "FEC": continue
        if r[ix["Confiance"]] is None:                       # lettrage du FEC délettré (groupe ≠ 0), resté ouvert
            src = src + " → resté ouvert"
        cpt = str(r[ix["CompteNum"]])[:3]; s = r[ix["Solde"]] or 0
        x = st[(cpt, src, r[ix["Confiance"]])]; x[0] += 1; x[2].add(r[ix["Lettrage retraité"]])
        if (s > 0) == (cpt == "411"): x[1] += s
    print("\nLettrage retraité (FEC retraité) — montants dans l'unité du FEC :")
    for cpt in ("411", "401"):
        tot = sum(v[0] for (c, _, cf), v in st.items() if c == cpt and cf)
        print(f"  {cpt} : {tot} écritures lettrées par le skill")
        for (c, src, conf), (n, m, g_) in sorted(st.items(), key=lambda kv: (kv[0][0], kv[0][1])):
            if c != cpt: continue
            if conf: print(f"   - {src} (confiance {conf}) : {len(g_)} groupes, {n} écritures, factures {m:,.2f}")
            else: print(f"   - {src} : {n} écritures, factures {m:,.2f}")
