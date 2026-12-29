"""Construit l'onglet « Évolution effectifs » (entrées, sorties, net, effectifs cumulés, churn, turnover) à partir de
le bloc Turnover de la Base people d'un classeur produit par le skill base-people-exelmans (v11 ou plus), mapping rempli.

Usage : python construire_tableau_effectifs.py base_people.xlsx sortie.xlsx [--recalc chemin/recalc.py]

Logique (équipe TS, dossier de référence) : une ligne par personne, une entrée (la plus récente, « Open. » si avant le début des
données) et une sortie (la dernière) ; flux intermédiaires ignorés ; CDD / apprentis / stagiaires / extras / intérim exclus
quand le type de contrat est lu au registre (Entrée = Sortie = 0 dans le bloc Turnover).
- colonnes : Open. puis un mois par colonne (du premier au dernier mois des données), puis vision annuelle (Open., années civiles) ;
- lignes : EA Map. 1 (sous-total) > EA Map. 2, ordre de l'onglet Mapping fonction, Stagiaire / Non renseigné en dernier ;
- sections : Entrées | Sorties | Net | Effectifs cumulés | Churn | Turnover ;
- un tableau par société (société retenue = dernière société de la personne) puis un tableau global ;
- tout en SOMME.SI.ENS sur la Base people ; contrôles Base people − tableau = 0 sous chaque tableau.
Code retour 2 : fonctions non mappées (« À mapper ») sur des personnes suivies, ou contrôle KO.
"""
import sys, shutil, subprocess, unicodedata, datetime as dt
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
NP = '_(* 0%_);_(* \\(0%\\);_(* "-"_);_(@_)'
DERNIERS = ("stagiaire / apprenti", "stagiaire ou apprenti", "stagiaires / apprentis", "stagiaire", "stagiaires", "apprenti", "apprentis", "non renseigne", "non renseignee", "a mapper")
CLE = "E2E8EC"
ONGLET = "Évolution effectifs"
SECTIONS = [("Entrées", "ent"), ("Sorties", "sor"), ("Net", "net"), ("Effectifs cumulés", "cum"),
            ("Churn (sorties / effectif de début de période)", "churn"),
            ("Turnover ((entrées − sorties) / 2 / effectif de début de période)", "to")]

def cle(s):
    """Clé de regroupement : SOMME.SI.ENS ignore la casse mais pas les accents -> on regroupe sur la casse seulement."""
    return str(s or "").strip().casefold()

def norm(s):
    return unicodedata.normalize("NFKD", str(s or "")).encode("ascii", "ignore").decode().casefold().strip()

def recalc(path):
    r = subprocess.run([sys.executable, RECALC, str(path), "600"], capture_output=True, text=True)
    if '"total_errors": 0' not in r.stdout:
        print(r.stdout[-1500:]); print("⚠ Le recalcul signale des erreurs (voir ci-dessus).")

def main(src, out):
    out = Path(out)
    if Path(src).resolve() != out.resolve():
        shutil.copyfile(src, out)
    recalc(out)
    wv = openpyxl.load_workbook(out, data_only=True)
    T = wv["Base people"]
    HT = 3                                   # en-têtes de la Base people ; données dès la ligne 4
    hh = [T.cell(HT, c).value for c in range(1, T.max_column + 1)]
    col = {}
    for i, v in enumerate(hh):
        if isinstance(v, str) and v and v not in col:
            col[v] = i + 1
    if "Ligne turnover" not in col:
        sys.exit("⛔ Bloc Turnover absent de la Base people : classeur produit par base-people-exelmans v11 ou plus requis "
                 "(relancer ajouter_base_people.py avec la v11).")
    for need in ("Société", "EA Map. 1", "EA Map. 2", "Entrée", "Sortie", "Mois d'entrée", "Année d'entrée", "Mois de sortie",
                 "Année de sortie", "Présent à la fin des données", "Date d'entrée", "Date de sortie"):
        if need not in col:
            sys.exit(f"⛔ Colonne « {need} » introuvable dans la Base people.")
    deb, fin = T.cell(2, col["Date d'entrée"]).value, T.cell(2, col["Date de sortie"]).value   # début / fin des données (ligne 2 du bloc)
    if not isinstance(deb, dt.datetime) or not isinstance(fin, dt.datetime):
        sys.exit("⛔ Début / fin des données (ligne 2 du bloc Turnover) illisibles : recalculer le classeur.")
    D0 = HT + 1
    last, rows = HT, []
    for r in range(D0, T.max_row + 1):
        if T.cell(r, col["Société"]).value in (None, ""):
            continue
        last = r
        g = lambda t: T.cell(r, col[t]).value
        rows.append(dict(soc=g("Société"), m1=g("EA Map. 1"), m2=g("EA Map. 2"), suivi=(g("Entrée") == 1),
                         poste=g("Intitulé de poste") if "Intitulé de poste" in col else "", nom=g("Nom")))
    suivis = [x for x in rows if x["suivi"]]
    nonmap = sorted({str(x["poste"]) for x in suivis if norm(x["m1"]) in ("", "a mapper") or norm(x["m2"]) in ("", "a mapper")})
    if nonmap:
        print("⛔ Fonctions non mappées (EA Map. 1 / 2 « À mapper ») sur des personnes suivies dans le turnover — compléter l'onglet Mapping fonction puis relancer :")
        for p in nonmap: print("   -", p)
        sys.exit(2)
    ordre = []
    if "Mapping fonction" in wv.sheetnames:
        M = wv["Mapping fonction"]
        for r in range(4, M.max_row + 1):
            a, b = M.cell(r, 3).value, M.cell(r, 4).value
            if a not in (None, "") and b not in (None, ""):
                ordre.append((str(a).strip(), str(b).strip()))
    ordre += [(str(x["m1"]).strip(), str(x["m2"]).strip()) for x in suivis]
    groupes = {}
    for a, b in ordre:
        g_ = groupes.setdefault(cle(a), [a, []])
        if cle(b) not in [cle(x) for x in g_[1]]:
            g_[1].append(b)
    cles = [k for k in groupes if norm(k) not in DERNIERS] + [k for d in DERNIERS for k in groupes if norm(k) == d]
    socs = []
    for x in suivis:
        if x["soc"] not in socs: socs.append(x["soc"])
    socs.sort(key=str)
    P = wv["Paramètres"]; rs = {}
    for r in range(6, 60):
        if P.cell(r, 8).value: rs[P.cell(r, 8).value] = P.cell(r, 9).value or P.cell(r, 8).value
    dossier = str(T["A1"].value or "").split("—", 1)[-1].strip() or "Dossier"
    wv.close()

    mois = []
    y, m = deb.year, deb.month
    while (y, m) <= (fin.year, fin.month):
        mois.append(dt.datetime(y, m, 1)); m += 1
        if m == 13: y, m = y + 1, 1
    annees = list(range(deb.year, fin.year + 1))

    wb = openpyxl.load_workbook(out)
    if ONGLET in wb.sheetnames: del wb[ONGLET]
    apres = "Rém. par fonction" if "Rém. par fonction" in wb.sheetnames else "Mapping fonction"
    W = wb.create_sheet(ONGLET, wb.sheetnames.index(apres) + 1)
    W.sheet_view.showGridLines = False
    rg = lambda t: f"'Base people'!${L(col[t])}${D0}:${L(col[t])}${last}"
    # colonnes : B, C clés ; E libellé ; F Open. ; G.. mois ; (vide) ; Open. ; années
    c_open = 6; c_m0 = 7; c_mn = c_m0 + len(mois) - 1
    c_aopen = c_mn + 2; c_a0 = c_aopen + 1; c_an = c_a0 + len(annees) - 1
    lastc = c_an
    for k, w in (("A", 1.6), ("B", 14), ("C", 24), ("D", 1.6), ("E", 34)): W.column_dimensions[k].width = w
    for c in range(c_open, lastc + 1): W.column_dimensions[L(c)].width = 6.8
    W.column_dimensions[L(c_mn + 1)].width = 1.6
    for c in (c_aopen,) + tuple(range(c_a0, c_an + 1)): W.column_dimensions[L(c)].width = 8
    W["B1"] = f"Évolution des effectifs — {dossier}"; W["B1"].font = F(bold=True, color=VERT)
    W["B2"] = ("Une ligne retenue par personne (bloc Turnover de la Base people, dernier poste ; doublons à 0) : entrée la plus ancienne (« Open. » = présent avant le début des données), "
               "dernière sortie ; flux intermédiaires ignorés ; hors CDD, apprentis, stagiaires, extras et intérim quand le type de contrat est connu.")
    W["B2"].font = F(italic=True)
    controles = []

    def tableau(r0, soc):
        crit = f',{rg("Société")},"{soc}"' if soc else ""
        # bandeau + en-têtes
        for c in range(c_open, c_mn + 1):
            x = W.cell(r0, c, "Mensuel" if c == c_open else None); x.fill = FILL(VERT); x.font = F(bold=True, color="FFFFFF")
        for c in range(c_aopen, c_an + 1):
            x = W.cell(r0, c, "Annuel (années civiles)" if c == c_aopen else None); x.fill = FILL(VERT); x.font = F(bold=True, color="FFFFFF")
        W.row_dimensions[r0 + 1].height = 4.5
        hr = r0 + 2
        for cc in range(5, lastc + 1):
            if cc == c_mn + 1: continue
            W.cell(hr, cc).fill = FILL(GRIS); W.cell(hr, cc).font = F(bold=True, color=VERT)
            W.cell(hr, cc).alignment = Alignment(horizontal="left" if cc == 5 else "right")
        W.cell(hr, 5, (rs.get(soc, soc) if soc else f"{dossier} (toutes sociétés)"))
        W.cell(hr, c_open, "Open."); W.cell(hr, c_aopen, "Open.")
        for i, d in enumerate(mois):
            x = W.cell(hr, c_m0 + i, d); x.number_format = "mmm-yy"
        for i, a in enumerate(annees):
            x = W.cell(hr, c_a0 + i, a); x.number_format = "0"
        r = hr + 1
        # structure des lignes (identique dans chaque section)
        struct = []           # (type, libellé, m1, m2) ; type : f = fonction, st = sous-total, sp = espace, tot = total
        for kg in cles:
            nom1, fonctions = groupes[kg]
            fonctions = [f_ for f_ in fonctions if any((not soc or x["soc"] == soc) and cle(x["m1"]) == kg and cle(x["m2"]) == cle(f_) for x in suivis)]
            if not fonctions:
                continue
            for f_ in fonctions:
                struct.append(("f", f_, nom1, f_))
            if norm(kg) not in DERNIERS:
                struct.append(("st", nom1, None, None)); struct.append(("sp", None, None, None))
        struct.append(("tot", "Total", None, None))
        rows_of = {}
        for titre, sk in SECTIONS:
            W.row_dimensions[r].height = 4.5; r += 1
            W.cell(r, 5, titre).font = F(bold=True, color=VERT); r += 1
            rows_of[sk] = []
            for t in struct:
                rows_of[sk].append(r); r += 1
        cols_m = [c_open] + list(range(c_m0, c_mn + 1))
        cols_a = [c_aopen] + list(range(c_a0, c_an + 1))
        for sk_i, (titre, sk) in enumerate(SECTIONS):
            pct = sk in ("churn", "to")
            for j, (typ, lib, m1, m2) in enumerate(struct):
                rr = rows_of[sk][j]
                if typ == "sp":
                    W.row_dimensions[rr].height = 4.5; continue
                W.cell(rr, 5, lib if typ != "f" else f"=C{rr}")
                if typ == "f":
                    W.cell(rr, 2, m1).fill = FILL(CLE); W.cell(rr, 3, m2).fill = FILL(CLE)
                    W.cell(rr, 2).font = F(); W.cell(rr, 3).font = F()
                for groupe in (cols_m, cols_a):
                    for ci, cc in enumerate(groupe):
                        cl = L(cc); prev = L(groupe[ci - 1]) if ci else None
                        h = f"{cl}${hr}"
                        if sk in ("ent", "sor") and typ == "f":
                            v, mo, an = ("Entrée", "Mois d'entrée", "Année d'entrée") if sk == "ent" else ("Sortie", "Mois de sortie", "Année de sortie")
                            if ci == 0:
                                per = f',{rg(an)},"Open."'
                            elif groupe is cols_m:
                                per = f",{rg(mo)},MONTH({h}),{rg(an)},YEAR({h})"
                            else:
                                per = f",{rg(an)},{h}"
                            fm = f"=SUMIFS({rg(v)},{rg('EA Map. 1')},$B{rr},{rg('EA Map. 2')},$C{rr}{per}{crit})"
                        elif sk in ("ent", "sor") and typ == "st":
                            i0 = j
                            while i0 > 0 and struct[i0 - 1][0] == "f":
                                i0 -= 1
                            fm = f"=SUM({cl}{rows_of[sk][i0]}:{cl}{rr - 1})"
                        elif sk in ("ent", "sor") and typ == "tot":
                            st = [rows_of[sk][i] for i, t in enumerate(struct) if t[0] == "st" or (t[0] == "f" and norm(t[2]) in DERNIERS)]
                            fm = "=" + ("+".join(f"{cl}{x}" for x in st) if st else "0")
                        else:
                            e_, s_ = f"{cl}{rows_of['ent'][j]}", f"{cl}{rows_of['sor'][j]}"
                            cum_prev = f"{prev}{rows_of['cum'][j]}" if prev else None
                            if sk == "net":
                                fm = f"={e_}+{s_}"
                            elif sk == "cum":
                                fm = f"={cl}{rows_of['net'][j]}" + (f"+{cum_prev}" if prev else "")
                            elif sk == "churn":
                                fm = f"=IFERROR({s_}/{cum_prev},0)" if prev else None
                            else:
                                fm = f"=IFERROR(({e_}-{s_})/2/{cum_prev},0)" if prev else None
                        if fm is None:
                            continue
                        x = W.cell(rr, cc, fm); x.number_format = NP if pct else NF
                for cc in [5] + cols_m + cols_a:
                    x = W.cell(rr, cc)
                    if typ == "st":
                        x.fill = FILL(GRIS); x.font = F(bold=True, color=VERT)
                    elif typ == "tot":
                        x.fill = FILL(VERT); x.font = F(bold=True, color="FFFFFF")
                    else:
                        x.font = F()
        for rr in range(hr, r): W.row_dimensions[rr].height = W.row_dimensions[rr].height or 12
        # contrôles : Base people − tableau (entrées, sorties, effectif final ; mensuel et annuel)
        r += 1
        tot = {sk: rows_of[sk][-1] for _, sk in SECTIONS}
        base = lambda t: (f'SUMIFS({rg(t)},{rg("Société")},"{soc}")' if soc else f"SUM({rg(t)})")
        mens = lambda sk: f"SUM({L(c_open)}{tot[sk]}:{L(c_mn)}{tot[sk]})"
        ann = lambda sk: f"SUM({L(c_aopen)}{tot[sk]}:{L(c_an)}{tot[sk]})"
        for lib, t, sk in (("Entrées", "Entrée", "ent"), ("Sorties", "Sortie", "sor"), ("Effectif fin de période", "Présent à la fin des données", "cum")):
            W.cell(r, 5, f"Check {lib.lower()} : Base people − tableau").font = F(color=ROUGE)
            if sk == "cum":
                fm_m, fm_a = f"={base(t)}-{L(c_mn)}{tot[sk]}", f"={base(t)}-{L(c_an)}{tot[sk]}"
            else:
                fm_m, fm_a = f"={base(t)}-{mens(sk)}", f"={base(t)}-{ann(sk)}"
            for cc, fm in ((c_open, fm_m), (c_aopen, fm_a)):
                x = W.cell(r, cc, fm); x.font = F(color=ROUGE); x.number_format = NF
                controles.append(f"{L(cc)}{r}")
            r += 1
        return r + 2

    r = 4
    if len(socs) > 1:
        for s in socs:
            r = tableau(r, s)
    r = tableau(r, None)
    W.cell(r, 5, "Source : Livres de paie, registre du personnel, base people, travaux Exelmans").font = F(italic=True)
    W.freeze_panes = "F4"
    wb.save(out)
    recalc(out)
    wv = openpyxl.load_workbook(out, data_only=True); Wv = wv[ONGLET]
    ko = [a for a in controles if not isinstance(Wv[a].value, (int, float)) or abs(Wv[a].value) > 0.001]
    print(f"Onglet « {ONGLET} » écrit : {len(socs)} société(s), {len(suivis)} personnes suivies ({len(rows) - len(suivis)} exclues), "
          f"{len(mois)} mois ({mois[0]:%m/%Y} → {mois[-1]:%m/%Y}), années {annees[0]}–{annees[-1]}.")
    if ko:
        print(f"⛔ Contrôles Base people − tableau non nuls : {', '.join(ko[:10])}"); sys.exit(2)
    print("✅ Contrôles Base people − tableau : tous à 0.")

if __name__ == "__main__":
    a = [x for x in sys.argv[1:] if not x.startswith("--")]
    if "--recalc" in sys.argv: RECALC = sys.argv[sys.argv.index("--recalc") + 1]
    main(a[0], a[1])
