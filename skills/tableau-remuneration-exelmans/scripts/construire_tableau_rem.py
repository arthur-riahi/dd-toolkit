"""Construit l'onglet « Rém. par fonction » à partir d'un classeur produit par le skill base-people-exelmans
(mapping EA Map. 1 / EA Map. 2 rempli par l'analyste).

Usage : python construire_tableau_rem.py base_people.xlsx sortie.xlsx [--recalc chemin/recalc.py]

- un tableau par société puis un tableau global (« Comb. ») si plusieurs sociétés, sinon un seul tableau ;
- lignes : EA Map. 1 (catégorie, sous-total) > EA Map. 2 (fonction), dans l'ordre de l'onglet Mapping fonction,
  « Stagiaire » et « Non renseigné » en dernier ;
- blocs : Rémunération brute (k€) | # ETP | Rém. brute / ETP (k€, annualisé) | Charges patronales (k€) ;
- tout en SOMME.SI.ENS sur la Base people ; contrôle Base people − tableau = 0 sous chaque tableau.
Code retour 2 : postes non mappés (« À mapper ») ou contrôle KO.
"""
import sys, shutil, subprocess, unicodedata
from copy import copy
from pathlib import Path
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter as L

RECALC = "/mnt/skills/public/xlsx/scripts/recalc.py"
VERT, GRIS, ROUGE = "68A77C", "F2F2F2", "C00000"
F = lambda **k: Font(name="Segoe UI", size=9, **k)
FILL = lambda c: PatternFill("solid", fgColor=c)
NF = '_(* #,##0_);_(* \\(#,##0\\);_(* "-"_);_(@_)'
NF1 = '_(* #,##0.0_);_(* \\(#,##0.0\\);_(* "-"_);_(@_)'
NFM = '0" mois"'
DERNIERS = ("stagiaire / apprenti", "stagiaire ou apprenti", "stagiaires / apprentis", "stagiaire", "stagiaires", "apprenti", "apprentis", "non renseigne", "non renseignee", "a mapper")   # dans cet ordre, en fin de tableau, sans sous-total
CLE = "E2E8EC"   # fond des colonnes clés B:C (EA Map. 1 / EA Map. 2)

def cle(s):
    """Clé de regroupement : SOMME.SI.ENS ignore la casse mais pas les accents -> regroupement sur la casse seulement."""
    return str(s or "").strip().casefold()

def norm(s):
    return unicodedata.normalize("NFKD", str(s or "")).encode("ascii", "ignore").decode().casefold().strip()

def recalc(path):
    r = subprocess.run([sys.executable, RECALC, str(path), "300"], capture_output=True, text=True)
    if '"total_errors": 0' not in r.stdout:
        print(r.stdout[-1500:]); print("⚠ Le recalcul signale des erreurs (voir ci-dessus).")

def main(src, out):
    out = Path(out); shutil.copyfile(src, out)
    recalc(out)                                     # valeurs à jour du mapping (formules de la Base people)
    wv = openpyxl.load_workbook(out, data_only=True)
    B = wv["Base people"]
    h1 = [B.cell(1, c).value for c in range(1, B.max_column + 1)]
    h3 = [B.cell(3, c).value for c in range(1, B.max_column + 1)]
    col = {v: i + 1 for i, v in enumerate(h3) if isinstance(v, str) and v not in ("",)}
    def bloc(prefixe):
        for i, t in enumerate(h1):
            if isinstance(t, str) and t.startswith(prefixe):
                c, ex = i + 1, []
                while c <= len(h3) and h3[c - 1] not in (None, "") and not str(h3[c - 1]).startswith("Check"):
                    ex.append((c, h3[c - 1])); c += 1
                return ex
        sys.exit(f"⛔ Bloc « {prefixe} » introuvable dans la Base people (classeur produit par le skill base-people-exelmans ?)")
    brut, etp, charges = bloc("Rém. brute (k€"), bloc("ETP"), bloc("Charges patronales")
    exos = [e for _, e in brut]
    c_soc, c_m1, c_m2 = col["Société"], col["EA Map. 1"], col["EA Map. 2"]
    # lignes de données : de la ligne 4 jusqu'à la dernière ligne qui a une société (une ligne Total ajoutée à la main est ignorée)
    last, rows = 3, []
    for r in range(4, B.max_row + 1):
        soc = B.cell(r, c_soc).value
        if soc in (None, ""):
            continue
        last = r; rows.append((soc, B.cell(r, c_m1).value, B.cell(r, c_m2).value, B.cell(r, col["Intitulé de poste"]).value))
    nonmap = sorted({p for s, a, b, p in rows if norm(a) in ("", "a mapper") or norm(b) in ("", "a mapper")})
    if nonmap:
        print("⛔ Postes non mappés (EA Map. 1 / 2 « À mapper ») — compléter l'onglet Mapping fonction puis relancer :")
        for p in nonmap: print("   -", p)
        sys.exit(2)
    # ordre : onglet Mapping fonction, puis paires rencontrées seulement dans la base (lignes forcées)
    ordre = []
    if "Mapping fonction" in wv.sheetnames:
        M = wv["Mapping fonction"]
        for r in range(4, M.max_row + 1):
            a, b = M.cell(r, 3).value, M.cell(r, 4).value
            if a not in (None, "") and b not in (None, ""):
                ordre.append((str(a).strip(), str(b).strip()))
    ordre += [(str(a).strip(), str(b).strip()) for _, a, b, _ in rows]
    groupes = {}
    for a, b in ordre:
        ka = cle(a)
        g = groupes.setdefault(ka, [a, []])
        if cle(b) not in [cle(x) for x in g[1]]:
            g[1].append(b)
    cles = [k for k in groupes if norm(k) not in DERNIERS] + [k for d in DERNIERS for k in groupes if norm(k) == d]
    # sociétés, raisons sociales, nom du dossier
    socs = []
    for s, *_ in rows:
        if s not in socs: socs.append(s)
    P = wv["Paramètres"]; rs = {}
    for r in range(6, 60):
        if P.cell(r, 8).value: rs[P.cell(r, 8).value] = P.cell(r, 9).value or P.cell(r, 8).value
    dossier = str(B["A1"].value or "").split("—", 1)[-1].strip() or "Dossier"
    wv.close()

    wb = openpyxl.load_workbook(out)
    if "Rém. par fonction" in wb.sheetnames: del wb["Rém. par fonction"]
    T = wb.create_sheet("Rém. par fonction", wb.sheetnames.index("Mapping fonction") + 1 if "Mapping fonction" in wb.sheetnames else 2)
    T.sheet_view.showGridLines = False
    rg = lambda c: f"'Base people'!${L(c)}$4:${L(c)}${last}"
    nx = len(exos)
    # colonnes : B = EA Map. 1, C = EA Map. 2 (clés, gris), E = libellé, puis 4 blocs séparés par une colonne étroite
    blocs = [("Rémunération brute (k€)", "brut"), ("# ETP", "etp"), ("Rém. brute / ETP (k€)", "ratio"), ("Charges patronales (k€)", "charges")]
    c0, c = {}, 6
    for _, k in blocs:
        c0[k] = c; c += nx + 1
    lastc = c - 2
    for k, w in (("A", 1.6), ("B", 14), ("C", 24), ("D", 1.6), ("E", 34)): T.column_dimensions[k].width = w
    for _, k in blocs:
        for i in range(nx): T.column_dimensions[L(c0[k] + i)].width = 8.4
        T.column_dimensions[L(c0[k] + nx)].width = 1.6
    src = {"brut": brut, "etp": etp, "charges": charges}
    T["B1"] = f"Rémunération par fonction — {dossier}"; T["B1"].font = F(bold=True, color=VERT)
    controles = []

    def tableau(r0, soc):
        """Écrit un tableau (soc = code société, ou None pour le global) à partir de la ligne r0 ; renvoie la ligne suivante."""
        crit = f',{rg(c_soc)},"{soc}"' if soc else ""
        for titre, k in blocs:
            for i in range(nx):
                x = T.cell(r0, c0[k] + i, titre if i == 0 else None); x.fill = FILL(VERT); x.font = F(bold=True, color="FFFFFF")
        T.row_dimensions[r0].height = 12; T.row_dimensions[r0 + 1].height = 4.5
        hr = r0 + 2
        for rr in range(hr, hr + 3):
            for cc in range(5, lastc + 1): T.cell(rr, cc).fill = FILL(GRIS)
        T.cell(hr, 5, rs.get(soc, soc) if soc else dossier); T.cell(hr + 1, 5, "Paie"); T.cell(hr + 2, 5, "En k€")
        for _, k in blocs:
            for i, (cb, ex) in enumerate(brut):
                cc = c0[k] + i
                T.cell(hr, cc, f"='Base people'!{L(cb)}$3")
                T.cell(hr + 1, cc, soc if soc else "Comb.")
                if soc:
                    m = f'IFERROR(INDEX(Paramètres!$AS$6:$AS$306,MATCH("{soc}|"&{L(cc)}${hr},Paramètres!$AN$6:$AN$306,0)),12)'
                else:
                    m = (f'IFERROR(_xlfn.MAXIFS(Paramètres!$AS$6:$AS$306,Paramètres!$AP$6:$AP$306,{L(cc)}${hr},'
                         f'Paramètres!$AT$6:$AT$306,"Oui"),12)')
                x = T.cell(hr + 2, cc, "=" + m); x.number_format = NFM
        for rr in range(hr, hr + 3):
            for cc in range(5, lastc + 1):
                x = T.cell(rr, cc); x.font = F(bold=True, color=VERT)
                x.alignment = Alignment(horizontal="left" if cc == 5 else "right")
        r = hr + 3; sous_totaux = []; vus = []
        for kg in cles:
            nom1, fonctions = groupes[kg]
            # une fonction n'apparaît dans le tableau d'une société que si elle y existe
            if soc:
                fonctions = [f_ for f_ in fonctions if any(s == soc and cle(a) == kg and cle(b) == cle(f_) for s, a, b, _ in rows)]
            else:
                fonctions = [f_ for f_ in fonctions if any(cle(a) == kg and cle(b) == cle(f_) for _, a, b, _ in rows)]
            if not fonctions:
                continue
            r_deb = r
            simple = norm(kg) in DERNIERS          # Stagiaire / Non renseigné : lignes simples, sans sous-total
            for f_ in fonctions:
                T.cell(r, 2, nom1).font = F(); T.cell(r, 3, f_).font = F()
                T.cell(r, 2).fill = FILL(CLE); T.cell(r, 3).fill = FILL(CLE)
                T.cell(r, 5, f"=C{r}").font = F()
                for k in ("brut", "etp", "charges"):
                    for i, (cb, _) in enumerate(src[k]):
                        x = T.cell(r, c0[k] + i, f"=SUMIFS({rg(cb)},{rg(c_m1)},$B{r},{rg(c_m2)},$C{r}{crit})")
                        x.number_format = NF1 if k == "etp" else NF; x.font = F()
                T.row_dimensions[r].height = 12
                if simple: sous_totaux.append(r)
                r += 1
            vus.append(kg)
            if simple:
                continue
            T.cell(r, 5, nom1)
            for k in ("brut", "etp", "charges"):
                for i in range(nx):
                    cl = L(c0[k] + i)
                    T.cell(r, c0[k] + i, f"=SUM({cl}{r_deb}:{cl}{r - 1})").number_format = NF1 if k == "etp" else NF
            for cc in range(5, lastc + 1):
                T.cell(r, cc).fill = FILL(GRIS); T.cell(r, cc).font = F(bold=True, color=VERT)
            T.row_dimensions[r].height = 12
            sous_totaux.append(r); r += 1
            T.row_dimensions[r].height = 4.5; r += 1
        rt = r
        T.cell(rt, 5, "Total")
        for k in ("brut", "etp", "charges"):
            for i in range(nx):
                cl = L(c0[k] + i)
                T.cell(rt, c0[k] + i, "=SUM(" + ",".join(f"{cl}{x}" for x in sous_totaux) + ")").number_format = NF1 if k == "etp" else NF
        for cc in range(5, lastc + 1):
            T.cell(rt, cc).fill = FILL(VERT); T.cell(rt, cc).font = F(bold=True, color="FFFFFF")
        T.row_dimensions[rt].height = 12
        # ratio brut / ETP annualisé (mois réellement couverts, ligne d'en-tête) sur toutes les lignes chiffrées
        for rr in range(hr + 3, rt + 1):
            if T.cell(rr, c0["brut"]).value is None:
                continue
            for i in range(nx):
                b_, e_, m_ = L(c0["brut"] + i), L(c0["etp"] + i), L(c0["ratio"] + i)
                x = T.cell(rr, c0["ratio"] + i, f"=IFERROR({b_}{rr}/{e_}{rr}*12/{m_}${hr + 2},0)")
                x.number_format = NF; x.font = copy(T.cell(rr, c0["brut"]).font)
        # contrôle : Base people − tableau
        rb, rc = rt + 3, rt + 4
        T.cell(rb, 5, "Base people").font = F(color=ROUGE); T.cell(rc, 5, "Check").font = F(color=ROUGE)
        for cc in range(5, lastc + 1): T.cell(rb, cc).fill = FILL(GRIS)
        for k in ("brut", "etp", "charges"):
            for i, (cb, _) in enumerate(src[k]):
                cc = c0[k] + i; cl = L(cc)
                f_bp = f'=SUMIFS({rg(cb)},{rg(c_soc)},"{soc}")' if soc else f"=SUM({rg(cb)})"
                T.cell(rb, cc, f_bp).number_format = NF1 if k == "etp" else NF; T.cell(rb, cc).font = F(color=ROUGE)
                x = T.cell(rc, cc, f"=ROUND({cl}{rb}-{cl}{rt},6)"); x.number_format = NF1 if k == "etp" else NF; x.font = F(color=ROUGE)
                controles.append(f"{cl}{rc}")
        return rc + 3

    r = 3
    if len(socs) > 1:
        for s in socs:
            r = tableau(r, s)
    r = tableau(r, None)
    T.cell(r, 5, "Source : Livres de paie, base people, travaux Exelmans").font = F(italic=True)
    T.freeze_panes = "F3"
    wb.save(out)
    recalc(out)
    wv = openpyxl.load_workbook(out, data_only=True); Tv = wv["Rém. par fonction"]
    ko = [a for a in controles if not isinstance(Tv[a].value, (int, float)) or abs(Tv[a].value) > 0.001]
    print(f"Onglet « Rém. par fonction » écrit : {len(socs)} société(s), {len(cles)} catégorie(s), {sum(len(groupes[k][1]) for k in cles)} fonction(s), {nx} exercice(s).")
    if ko:
        print(f"⛔ Contrôle Base people − tableau non nul en {len(ko)} cellule(s) : {', '.join(ko[:10])}"); sys.exit(2)
    print("✅ Contrôles Base people − tableau : tous à 0.")

if __name__ == "__main__":
    a = [x for x in sys.argv[1:] if not x.startswith("--")]
    if "--recalc" in sys.argv: RECALC = sys.argv[sys.argv.index("--recalc") + 1]
    main(a[0], a[1])
