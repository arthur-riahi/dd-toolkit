"""Étape 6 — Ajoute la « Base people » (v13) : une ligne par personne × société × poste, tous les calculs ici, sans prorata.

Usage : python ajouter_base_people.py config.json classeur.xlsx
(le classeur doit avoir été RECALCULÉ juste avant : les lignes sont lues dans « Données compilées »)

Chaque ligne = une Clé Base people (personne | société | poste) de Données compilées, le poste étant celui de la clôture de
chaque exercice. Calculs, colonne par colonne :
- Rém. brute (k€) = − SOMME.SI.ENS(brut ; Clé BP ; ma clé ; Exercice ; exo) ÷ taux de change ÷ 1 000 ; Charges idem ;
- Heures (ou jours, selon l'Unité de temps) = même SOMME.SI.ENS ;
- ETP = MIN(1 ; temps / (base ETP × mois couverts / 12)) ; Brut / ETP annualisé ; check ;
- bloc Turnover : une ligne « Retenue » par personne (son poste le plus récent), entrée la plus ancienne, sortie la plus
  récente lues dans la paie, aucune solution de repli.
Les contrôles vont dans l'onglet Vérifications.
"""
import json, sys, unicodedata, re, datetime as dt
from pathlib import Path
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter as L
from openpyxl.formatting.rule import FormulaRule
from openpyxl.worksheet.datavalidation import DataValidation

VERT = "5E9E6A"; BLEU = "0000FF"
F_STD = Font(name="Segoe UI", size=9); F_IN = Font(name="Segoe UI", size=9, color=BLEU)
F_HDR = Font(name="Segoe UI", size=9, bold=True, color="FFFFFF"); FILL_HDR = PatternFill("solid", fgColor=VERT)
F_SEC = Font(name="Segoe UI", size=9, bold=True, color=VERT)
ORANGE = PatternFill("solid", fgColor="FCE4D6"); ROUGE_F = PatternFill("solid", fgColor="F8CBAD")
F_ROUGE = Font(name="Segoe UI", size=9, bold=True, color="C00000")
DATE = "DD/MM/YYYY"; K = '#,##0.0;(#,##0.0);"-"'; E2 = '0.00;(0.00);"-"'; P0 = '0%;-0%;"-"'
NP = "(poste non renseigné)"
CATS = ["Management", "Service administratif", "Productif", "Stagiaire / Apprenti", "Non renseigné"]   # EA Map. 1 : liste fixe Exelmans
EXCL = ("CDD", "Apprentissage", "Stage", "Extra", "Intérim")                                              # hors turnover
DE, DS, AE, AS_ = "Date d'entrée", "Date de sortie", "Année d'entrée", "Année de sortie"

def sans_accents(s):
    return unicodedata.normalize("NFKD", str(s)).encode("ascii", "ignore").decode()

def nom_prenom(sal):
    """« NOM Prénom » -> (NOM, Prénom) : les mots tout en majuscules forment le nom."""
    mots = str(sal or "").split()
    nom = [m for m in mots if m.upper() == m and any(c.isalpha() for c in m)]
    pre = [m for m in mots if m not in nom]
    if not nom:
        return " ".join(mots), ""
    return " ".join(nom), " ".join(pre)

def as_date(v):
    if isinstance(v, dt.datetime): return v.date()
    if isinstance(v, dt.date): return v
    if isinstance(v, (int, float)) and v > 20000: return (dt.datetime(1899, 12, 30) + dt.timedelta(days=float(v))).date()
    return None

def nom(wb, n):
    return wb.defined_names[n].attr_text

def main(cfg_path, xlsx):
    cfg = json.loads(Path(cfg_path).read_text(encoding="utf-8")); P = cfg["parametres"]
    exos = [e["libelle"] for e in P["exercices"]]; nx = len(exos)
    # ------------------------------------------------------------ lecture des valeurs (classeur recalculé)
    wv = openpyxl.load_workbook(xlsx, data_only=True)
    D = wv["Données compilées"]; hd = [c.value for c in D[1]]; col = {h: i for i, h in enumerate(hd)}
    if D.max_row > 1 and D.cell(2, col["Clé personne"] + 1).value is None:
        sys.exit("⛔ Le classeur n'a pas été recalculé : lancer recalc.py avant ajouter_base_people.py")
    a_heures = a_jours = False
    lignes = {}
    for row in D.iter_rows(min_row=2, values_only=True):
        if not row[0]:
            continue
        g = lambda t: row[col[t]]
        if isinstance(g("Heures"), (int, float)) and g("Heures") != 0: a_heures = True
        if isinstance(g("Jours"), (int, float)) and g("Jours") != 0: a_jours = True
        k = g("Clé Base people")
        ln = lignes.setdefault(k, dict(cle=k, pers=g("Clé personne"), soc=g("Société"), poste=g("Poste (registre)"), sal=g("Salarié"),
                                       mats=set(), n1=g("N° exercice") or 0, n_der=-1, type=None))
        ln["mats"].add(str(g("Matricule") or ""))
        ln["n1"] = min(ln["n1"], g("N° exercice") or 0)
        if (g("N° exercice") or 0) > ln["n_der"]:          # comme EQUIV : première ligne du dernier exercice
            ln["n_der"] = g("N° exercice") or 0; ln["type"] = g("Type de contrat")
    NB = D.max_row
    wv.close()
    mixte = a_heures and a_jours

    wb = openpyxl.load_workbook(xlsx)
    for s in ("Base people", "Mapping fonction", "Base turnover"):
        if s in wb.sheetnames: del wb[s]
    B = wb.create_sheet("Base people", 1); B.sheet_view.showGridLines = False
    MF = wb.create_sheet("Mapping fonction", 2); MF.sheet_view.showGridLines = False
    dc = lambda c: f"'Données compilées'!${c}$2:${c}${NB}"
    PN = {k: nom(wb, "P_" + k) for k in ("base_h", "base_j", "dev_rep", "coh_min", "coh_max", "ent_tab", "ent_dev", "tc_taux", "tc_cle")}
    cv_cle, cv_mois = nom(wb, "Couv_Cle"), nom(wb, "Couv_Mois")

    # ------------------------------------------------------------ onglet Mapping fonction
    _pv = {}
    for g in lignes.values():
        _pv.setdefault(g["poste"].casefold(), g["poste"])
    postes = sorted(_pv.values(), key=lambda x: sans_accents(x).upper())
    mp = {sans_accents(k).upper().strip(): v for k, v in (cfg.get("mapping_postes") or P.get("mapping_postes") or {}).items()}
    MF["A1"] = f"Mapping fonction — {cfg.get('dossier', '')}"; MF["A1"].font = F_SEC
    MF["A2"] = ("EA Map. 1 = catégorie (" + " / ".join(CATS) + ") ; EA Map. 2 = fonction harmonisée. Fond orange = proposition du skill ou case vide, "
                "à revoir par l'analyste : il suffit de remplacer la valeur. La Base people se met à jour toute seule ; ses propositions non modifiées "
                "y apparaissent en orange.")
    MF["A2"].font = Font(name="Segoe UI", size=9, italic=True)
    for j, t in enumerate(["Intitulé de poste", "Nb lignes Base people", "EA Map. 1", "EA Map. 2", "Proposition skill EA Map. 1", "Proposition skill EA Map. 2"]):
        c = MF.cell(3, 1 + j, t); c.font = F_HDR; c.fill = FILL_HDR; c.alignment = Alignment(wrap_text=True, horizontal="center", vertical="center")
    n_bp = len(lignes)
    for i, pst in enumerate(postes):
        r = 4 + i
        MF.cell(r, 1, pst).font = F_STD
        MF.cell(r, 2, f"=COUNTIF('Base people'!$G$4:$G${3 + n_bp},A{r})").font = F_STD
        m = mp.get(sans_accents(pst).upper().strip(), [None, None])
        for j in (0, 1):
            v = m[j] if j < len(m) else None
            c = MF.cell(r, 3 + j, v); c.font = F_IN; c.fill = ORANGE
            if v not in (None, ""):
                MF.cell(r, 5 + j, v).font = Font(name="Segoe UI", size=9, color="808080")
    for c_, w in zip("ABCDEF", (45, 10, 24, 32, 14, 14)):
        MF.column_dimensions[c_].width = w
    MF.column_dimensions.group("E", "F", hidden=True, outline_level=1)
    MF.freeze_panes = "A4"; MF.auto_filter.ref = f"A3:D{3 + max(len(postes), 1)}"
    dvm = DataValidation(type="list", formula1='"' + ",".join(CATS) + '"', allow_blank=True, showErrorMessage=False)
    MF.add_data_validation(dvm); dvm.add(f"C4:C{3 + max(len(postes), 1) + 200}")
    tp = f"'Mapping fonction'!$A$4:$F${4 + max(len(postes), 1) + 200}"

    # ------------------------------------------------------------ disposition de la Base people
    ident = ["People Code", "Société", "Nom", "Prénom", "Date de naissance", "Genre", "Intitulé de poste", "Département", "EA Map. 1", "EA Map. 2",
             "Type de contrat", "Exclu du turnover", "Unité de temps", "Devise"]
    larg = [10, 8, 18, 16, 11, 7, 30, 18, 18, 24, 12, 9, 9, 7]
    ci = {t: j + 1 for j, t in enumerate(ident)}; n_id = len(ident)
    t_temps = ("Temps de travail (heures ou jours, livre de paie)" if mixte else ("Jours (livre de paie)" if a_jours else "Heures (livre de paie)"))
    blocs = [("Rém. brute (k€, négatif)", "brut"), (t_temps, "temps"), ("ETP (#)", "etp"), ("Rém. brute / ETP (k€, annualisé)", "ratio")]
    c0 = {}; c = n_id + 2
    for _, k in blocs:
        c0[k] = c; c += nx + (0 if k == "ratio" else 1)
    c_chk = c; c += 2
    c0["charges"] = c; c += nx + 1
    TURN = ["Ligne turnover", DE, "Mois d'entrée", AE, "Entrée", DS, "Mois de sortie", AS_, "Sortie", "Présent à la fin des données"]
    c0["turn"] = c; ctu = {t: c + i for i, t in enumerate(TURN)}; c += len(TURN) + 1
    tech = ["Matricule(s)", "Ligne Données compilées", "Dernier N° exercice", "Clé personne", "Clé Base people"]
    ct = {t: c + i for i, t in enumerate(tech)}
    c_cle, c_pers, c_lg, c_nd = ct["Clé Base people"], ct["Clé personne"], ct["Ligne Données compilées"], ct["Dernier N° exercice"]
    def hdr(cc, t):
        x = B.cell(3, cc, t); x.font = F_HDR; x.fill = FILL_HDR; x.alignment = Alignment(wrap_text=True, horizontal="center", vertical="center")
    for j, t in enumerate(ident):
        hdr(j + 1, t); B.column_dimensions[L(j + 1)].width = larg[j]
    titres = blocs + [("Charges patronales (k€, négatif)", "charges")]
    for titre, k in titres:
        B.cell(1, c0[k], titre).font = F_SEC
        for i, ex in enumerate(exos):
            hdr(c0[k] + i, ex); B.column_dimensions[L(c0[k] + i)].width = 9
    for cc in (n_id + 1, c0["temps"] - 1, c0["etp"] - 1, c0["ratio"] - 1, c_chk + 1, c0["charges"] - 1, c0["turn"] - 1, ct["Matricule(s)"] - 1):
        B.column_dimensions[L(cc)].width = 2
    hdr(c_chk, "Check brut vs ETP"); B.column_dimensions[L(c_chk)].width = 11
    B.cell(1, c0["turn"], "Turnover (une ligne retenue par personne ; ligne 2 : début / fin des données et totaux)").font = F_SEC
    for t, cc in ctu.items():
        hdr(cc, t); B.column_dimensions[L(cc)].width = {"Ligne turnover": 9, DE: 11, DS: 11, "Présent à la fin des données": 10}.get(t, 8)
    B.cell(1, ct["Matricule(s)"], "Colonnes techniques").font = F_SEC
    for t, cc in ct.items():
        hdr(cc, t); B.column_dimensions[L(cc)].width = {"Matricule(s)": 14, "Ligne Données compilées": 9, "Dernier N° exercice": 9,
                                                         "Clé personne": 28, "Clé Base people": 40}[t]
    B.cell(1, 1, f"Base people — {cfg.get('dossier', '')}").font = F_SEC
    B.cell(2, 1, "Une ligne par personne × société × poste (poste à la clôture de chaque exercice). Tous les calculs sont ici ; "
                 "« Données compilées » ne contient que les montants lus dans la paie et le registre.").font = Font(name="Segoe UI", size=9, italic=True)
    B.row_dimensions[3].height = 30
    # ------------------------------------------------------------ lignes : société, nom, puis postes dans l'ordre chronologique
    ordre = sorted(lignes.values(), key=lambda g: (str(g["soc"]), sans_accents(g["sal"] or "").upper(), str(g["pers"]), g["n1"], str(g["poste"])))
    first, last = 4, 3 + max(len(ordre), 1)
    own = lambda cc: f"${L(cc)}${first}:${L(cc)}${last}"
    T_ = lambda t: L(ctu[t])
    deb = f"${T_(DE)}$2"
    codes = {}
    for i, g in enumerate(ordre):
        r = first + i
        nom_, pre = nom_prenom(g["sal"])
        base = (sans_accents(pre)[:1] + re.sub(r"[^A-Z]", "", sans_accents(nom_).upper())[:3]).upper() or "XXXX"
        pc = codes.get(g["pers"])
        if pc is None:
            pc = base; n_ = 2
            while pc in codes.values():
                pc = f"{base}{n_}"; n_ += 1
            codes[g["pers"]] = pc
        V_ = {ci["People Code"]: pc, ci["Société"]: g["soc"], ci["Nom"]: nom_, ci["Prénom"]: pre, ci["Intitulé de poste"]: g["poste"],
              ci["Exclu du turnover"]: "Oui" if g["type"] in EXCL else "Non",
              ct["Matricule(s)"]: ", ".join(sorted(g["mats"])), c_pers: g["pers"], c_cle: g["cle"]}
        for j, v in V_.items():
            B.cell(r, j, v).font = F_STD
        S_, PR, PO, CB = f"$B{r}", f"${L(c_pers)}{r}", f"$G{r}", f"${L(c_cle)}{r}"
        ND, LG = f"${L(c_nd)}{r}", f"${L(c_lg)}{r}"
        idx = lambda colx: f'IFERROR(INDEX({dc(colx)},{LG}),"")'
        F = {
            # ligne de Données compilées du dernier exercice de la ligne (identité, contrat, devise…)
            c_nd: f'=_xlfn.MAXIFS({dc("D")},{dc("Y")},{CB})',
            c_lg: f'=IFERROR(MATCH(1,INDEX(({dc("Y")}={CB})*({dc("D")}={ND}),0),0),"")',
            ci["Date de naissance"]: "=" + idx("V"), ci["Genre"]: "=" + idx("U"), ci["Département"]: "=" + idx("X"),
            ci["Type de contrat"]: "=" + idx("S"), ci["Devise"]: "=" + idx("H"),
            ci["EA Map. 1"]: f'=IF(TRIM(IFERROR(VLOOKUP({PO},{tp},3,FALSE),""))="","À mapper",TRIM(VLOOKUP({PO},{tp},3,FALSE)))',
            ci["EA Map. 2"]: f'=IF(TRIM(IFERROR(VLOOKUP({PO},{tp},4,FALSE),""))="","À mapper",TRIM(VLOOKUP({PO},{tp},4,FALSE)))',
            # unité du livre de paie : jours s'il y a des jours payés, sinon heures, sinon vide (sert au calcul de l'ETP)
            ci["Unité de temps"]: f'=IF(SUMIFS({dc("L")},{dc("Y")},{CB})<>0,"Jours",IF(SUMIFS({dc("K")},{dc("Y")},{CB})<>0,"Heures",""))',
        }
        for j, fm in F.items():
            x = B.cell(r, j, fm); x.font = F_STD
            if j == ci["Date de naissance"]:
                x.number_format = DATE
        chk = []
        for i2, ex in enumerate(exos):
            h = lambda k: f"{L(c0[k] + i2)}$3"
            ce = lambda k: f"{L(c0[k] + i2)}{r}"
            crx = lambda k: f'{dc("Y")},{CB},{dc("C")},{h(k)}'
            mois = f'IFERROR(INDEX({cv_mois},MATCH({S_}&"|"&{h("etp")},{cv_cle},0)),12)'
            dv = f"${L(ci['Devise'])}{r}"
            taux = f'IF({dv}={PN["dev_rep"]},1,INDEX({PN["tc_taux"]},MATCH({dv}&"|"&{h("brut")},{PN["tc_cle"]},0)))'
            uc = f"${L(ci['Unité de temps'])}{r}"
            Fx = {
                "brut": f'=IF(SUMIFS({dc("I")},{crx("brut")})=0,0,-SUMIFS({dc("I")},{crx("brut")})/{taux}/1000)',
                "charges": f'=IF(SUMIFS({dc("J")},{crx("charges")})=0,0,-SUMIFS({dc("J")},{crx("charges")})/{taux}/1000)',
                "temps": f'=IF({uc}="Jours",SUMIFS({dc("L")},{crx("temps")}),SUMIFS({dc("K")},{crx("temps")}))',
                "etp": f'=IFERROR(MIN(1,{ce("temps")}/(IF({uc}="Jours",{PN["base_j"]},{PN["base_h"]})*{mois}/12)),0)',
                "ratio": f'=IFERROR({ce("brut")}/{ce("etp")}*12/{mois},"na")',
            }
            fmt = {"brut": K, "charges": K, "temps": '#,##0;-#,##0;"-"', "etp": E2, "ratio": K}
            for k, fm in Fx.items():
                x = B.cell(r, c0[k] + i2, fm); x.font = F_STD; x.number_format = fmt[k]
            chk.append(f'({ce("brut")}=0)<>({ce("etp")}=0)')
        B.cell(r, c_chk, f'=IF(OR({",".join(chk)}),"FAUX","OK")').font = F_STD
        # ---- bloc Turnover : la ligne du poste le plus récent porte l'entrée (la plus ancienne) et la sortie (la plus récente) de la personne
        c_ = lambda t: f"${T_(t)}{r}"
        ret = f'{c_("Ligne turnover")}="Retenue"'
        excl = f'${L(ci["Exclu du turnover"])}{r}="Non"'
        apres = f'COUNTIFS(${L(c_pers)}{r + 1}:${L(c_pers)}{last + 1},{PR},${L(c_nd)}{r + 1}:${L(c_nd)}{last + 1},{ND})=0'
        der_s = f'_xlfn.MAXIFS({dc("N")},{dc("G")},{PR})'
        der_e = f'_xlfn.MAXIFS({dc("M")},{dc("G")},{PR})'
        de, ds = c_(DE), c_(DS)
        TF = {
            # Retenue = la ligne du dernier exercice de la personne (à égalité, la dernière ligne du tableau)
            "Ligne turnover": f'=IF(AND({ND}=_xlfn.MAXIFS({dc("D")},{dc("G")},{PR}),{apres}),"Retenue","Doublon")',
            DE: f'=IF({ret},IF(COUNTIFS({dc("G")},{PR},{dc("M")},">0")>0,_xlfn.MINIFS({dc("M")},{dc("G")},{PR}),""),"")',
            "Mois d'entrée": f'=IF({de}="","",IF({de}<{deb},"Open.",MONTH({de})))',
            AE: f'=IF({de}="","",IF({de}<{deb},"Open.",YEAR({de})))',
            "Entrée": f'=IF(AND({ret},{excl}),1,0)',
            # sortie la plus récente de la paie ; vide si aucune, ou si la personne est revenue après (entrée plus récente)
            DS: f'=IF(NOT({ret}),"",IF({der_s}=0,"",IF({der_e}>{der_s},"",{der_s})))',
            "Mois de sortie": f'=IF({ds}="","",MONTH({ds}))',
            AS_: f'=IF({ds}="","",YEAR({ds}))',
            "Sortie": f'=IF(AND({ret},{excl},{ds}<>""),-1,0)',
            "Présent à la fin des données": f'=IF(AND({c_("Entrée")}=1,{c_("Sortie")}=0),1,0)',
        }
        for t, v in TF.items():
            x = B.cell(r, ctu[t], v); x.font = F_STD; x.alignment = Alignment(horizontal="center")
            if t in (DE, DS): x.number_format = DATE
            if t in ("Entrée", "Sortie", "Présent à la fin des données"): x.number_format = '0;-0;"-"'
    # ------------------------------------------------------------ ligne 2 : totaux, début / fin des données
    B.cell(2, n_id, "Total").font = F_SEC
    for k in ("brut",) + (() if mixte else ("temps",)) + ("etp", "charges"):
        for i2 in range(nx):
            cc = c0[k] + i2
            x = B.cell(2, cc, f"=SUBTOTAL(9,{L(cc)}{first}:{L(cc)}{last})"); x.font = F_SEC
            x.number_format = K if k in ("brut", "charges") else (E2 if k == "etp" else '#,##0;-#,##0;"-"')
    B[f"{T_('Ligne turnover')}2"] = "Données :"; B[f"{T_('Ligne turnover')}2"].alignment = Alignment(horizontal="right")
    B[f"{T_(DE)}2"] = f'=_xlfn.MINIFS({nom(wb, "Couv_Debut")},{nom(wb, "Couv_Attendu")},"Oui")'
    B[f"{T_(DS)}2"] = f'=_xlfn.MAXIFS({nom(wb, "Couv_Fin")},{nom(wb, "Couv_Attendu")},"Oui")'
    for t in ("Ligne turnover", DE, DS):
        B[f"{T_(t)}2"].font = F_SEC; B[f"{T_(t)}2"].number_format = DATE
    for t in ("Entrée", "Sortie", "Présent à la fin des données"):
        x = B.cell(2, ctu[t], f"=SUBTOTAL(9,{T_(t)}{first}:{T_(t)}{last})"); x.font = F_SEC; x.alignment = Alignment(horizontal="center")
    B.column_dimensions.group(L(c_lg), L(c_cle), hidden=True, outline_level=1)
    B.freeze_panes = "E4"
    B.auto_filter.ref = f"A3:{L(c_cle)}{last}"
    # ------------------------------------------------------------ mise en forme conditionnelle
    B.conditional_formatting.add(f"{L(c_chk)}{first}:{L(c_chk)}{last}", FormulaRule(formula=[f'{L(c_chk)}{first}<>"OK"'], fill=ROUGE_F))
    cr0, cr1 = L(c0["ratio"]), L(c0["ratio"] + nx - 1)
    B.conditional_formatting.add(f"{cr0}{first}:{cr1}{last}", FormulaRule(
        formula=[f'AND(ISNUMBER({cr0}{first}),OR(-{cr0}{first}*1000>{PN["coh_max"]},-{cr0}{first}*1000<{PN["coh_min"]}))'], fill=ROUGE_F, font=F_ROUGE))
    for j_, k_ in ((ci["EA Map. 1"], 5), (ci["EA Map. 2"], 6)):
        cm = L(j_)
        B.conditional_formatting.add(f"{cm}{first}:{cm}{last}", FormulaRule(
            formula=[f'AND(IFERROR(VLOOKUP($G{first},{tp},{k_},FALSE),"")<>"",{cm}{first}=IFERROR(VLOOKUP($G{first},{tp},{k_},FALSE),""))'], fill=ORANGE))
    t0_, t1_ = T_("Ligne turnover"), T_("Présent à la fin des données")
    B.conditional_formatting.add(f"{t0_}{first}:{t1_}{last}", FormulaRule(formula=[f'${t0_}{first}="Doublon"'], fill=PatternFill("solid", fgColor="EDEDED"),
                                                                       font=Font(name="Segoe UI", size=9, color="A6A6A6")))
    tyc, exc = L(ci["Type de contrat"]), L(ci["Exclu du turnover"])
    B.conditional_formatting.add(f"{T_('Entrée')}{first}:{T_('Entrée')}{last} {T_('Sortie')}{first}:{T_('Sortie')}{last} {exc}{first}:{exc}{last}",
                                 FormulaRule(formula=[f'AND(${t0_}{first}="Retenue",${exc}{first}="Oui")'], fill=ROUGE_F, font=F_ROUGE))
    B.conditional_formatting.add(f"{tyc}{first}:{tyc}{last}", FormulaRule(formula=[f'AND(${t0_}{first}="Retenue",OR(${tyc}{first}="",${tyc}{first}="À classer"))'],
                                                                     fill=ROUGE_F, font=F_ROUGE))
    B.conditional_formatting.add(f"{T_(DE)}{first}:{T_(AE)}{last}",
                                 FormulaRule(formula=[f'AND(${t0_}{first}="Retenue",${T_(DE)}{first}="")'], fill=ROUGE_F, font=F_ROUGE))

    # ------------------------------------------------------------ Réconciliation comptabilité : ligne Livre de paie = total de la Base people
    RCs = wb["Réconciliation comptabilité"]
    for k in ("brut", "charges"):
        ref = nom(wb, f"RC_LDP_{k}").split("!")[1].replace("$", "")
        rr_ = int(re.sub(r"[A-Z]", "", ref.split(":")[0]))
        for i2 in range(nx):
            cc = c0[k] + i2
            x = RCs.cell(rr_, 3 + i2, f"=SUM('Base people'!{L(cc)}{first}:{L(cc)}{last})"); x.font = F_STD

    # ------------------------------------------------------------ contrôles (Vérifications)
    V = wb["Vérifications"]
    r = 6
    while V.cell(r, 2).value and str(V.cell(r, 2).value).startswith("V"):
        r += 1
    n0 = r - 6
    bpr = lambda cc: f"'Base people'!${L(cc)}${first}:${L(cc)}${last}"
    tbr = lambda t: bpr(ctu[t])
    socs = sorted({g["soc"] for g in ordre}, key=str)
    def conv(colx, ex):   # total compilé de l'exercice converti en devise de reporting
        return "+".join(f'SUMIFS({dc(colx)},{dc("B")},"{s}",{dc("C")},"{ex}")/IF(IFERROR(VLOOKUP("{s}",{PN["ent_tab"]},3,FALSE),{PN["dev_rep"]})={PN["dev_rep"]},1,'
                        f'IFERROR(INDEX({PN["tc_taux"]},MATCH(VLOOKUP("{s}",{PN["ent_tab"]},3,FALSE)&"|{ex}",{PN["tc_cle"]},0)),1))' for s in socs)
    ecart = lambda k, colx: "+".join(f'ABS(SUM({bpr(c0[k] + i2)})+({conv(colx, ex)})/1000)' for i2, ex in enumerate(exos))
    temps_dc = (f"SUM({dc('K')})+SUM({dc('L')})" if mixte else f"SUM({dc('L' if a_jours else 'K')})")
    ratios = "+".join(f'(ISNUMBER({bpr(c0["ratio"] + i2)}))*((-N(+{bpr(c0["ratio"] + i2)})*1000>{PN["coh_max"]})+(-N(+{bpr(c0["ratio"] + i2)})*1000<{PN["coh_min"]}))' for i2 in range(nx))
    nmf = 3 + max(len(postes), 1)
    new = [
        ("Base people", "Cellules en erreur dans les blocs Brut et Charges (taux de change manquant dans Paramètres pour une société en devise)", "Bloquant",
         "=" + "+".join(f"SUMPRODUCT(ISERROR({bpr(c0[k] + i2)})*1)" for k in ("brut", "charges") for i2 in range(nx)), 0, "Paramètres, Taux de change"),
        ("Base people", "Rémunération brute : Base people − Données compilées (converties en devise de reporting, k€)", "Bloquant", "=IFERROR(" + ecart("brut", "I") + ',"erreur")', 0.5,
         "Base people, ligne 2 (totaux)"),
        ("Base people", "Charges patronales : Base people − Données compilées (k€)", "Bloquant", "=IFERROR(" + ecart("charges", "J") + ',"erreur")', 0.5, "Idem"),
        ("Base people", f"{t_temps} : Base people − Données compilées", "Bloquant",
         "=ABS((" + "+".join(f"SUM({bpr(c0['temps'] + i2)})" for i2 in range(nx)) + f")-({temps_dc}))", 0.01, "Base people, bloc temps"),
        ("Base people", "Lignes de Données compilées sans ligne dans la Base people", "Bloquant",
         f'=SUMPRODUCT((COUNTIF({bpr(c_cle)},{dc("Y")})=0)*({dc("A")}<>""))', 0, "Relancer ajouter_base_people.py après recalcul"),
        ("Base people", "Lignes en double dans la Base people (même personne, même société, même poste)", "Bloquant",
         f"=SUMPRODUCT((COUNTIF({bpr(c_cle)},{bpr(c_cle)})>1)*1)", 0, "Base people, colonne Clé Base people (masquée)"),
        ("Base people", "Lignes avec du brut sans ETP (ou l'inverse) sur au moins un exercice", "Info", f'=COUNTIF({bpr(c_chk)},"FAUX")', None, "Base people, colonne Check"),
        ("Cohérence", "Cellules dont le brut / ETP annualisé sort des seuils (Paramètres) : prime, indemnité de départ, temps partiel… à vérifier", "Alerte",
         f"=SUMPRODUCT({ratios})", 0, "Base people, bloc Brut / ETP : cellules en rouge"),
        ("Mapping", "Postes non mappés (EA Map. 1 « À mapper »)", "Info", f'=COUNTIF({bpr(ci["EA Map. 1"])},"À mapper")', None, "Onglet Mapping fonction"),
        ("Mapping", "Postes dont le mapping est une proposition du skill non modifiée (orange) — à revoir par l'analyste", "Info",
         f"=SUMPRODUCT(('Mapping fonction'!$E$4:$E${nmf}<>\"\")*('Mapping fonction'!$C$4:$C${nmf}='Mapping fonction'!$E$4:$E${nmf})*('Mapping fonction'!$D$4:$D${nmf}='Mapping fonction'!$F$4:$F${nmf}))",
         None, "Onglet Mapping fonction"),
        ("Turnover", "Personnes sans ligne « Retenue » ou avec plusieurs lignes « Retenue »", "Bloquant",
         f'=SUMPRODUCT((COUNTIFS({bpr(c_pers)},{bpr(c_pers)},{tbr("Ligne turnover")},"Retenue")<>1)*1)', 0, "Base people, bloc Turnover"),
        ("Turnover", "Bridge : entrées + sorties − présents à la fin des données", "Bloquant",
         f'=ABS(SUM({tbr("Entrée")})+SUM({tbr("Sortie")})-SUM({tbr("Présent à la fin des données")}))', 0, "Base people, bloc Turnover, ligne 2"),
        ("Turnover", "Salariés payés sur un exercice qui commence après leur date de sortie (date de sortie de la paie à vérifier : sortie comptée)", "Alerte",
         f'=SUMPRODUCT(({dc("I")}<>0)*(SUMIFS({tbr(DS)},{bpr(c_pers)},{dc("G")},{tbr("Ligne turnover")},"Retenue")>0)'
         f'*(SUMIFS({nom(wb, "P_ex_deb")},{nom(wb, "P_ex_lib")},{dc("C")})>SUMIFS({tbr(DS)},{bpr(c_pers)},{dc("G")},{tbr("Ligne turnover")},"Retenue")))', 0,
         "Base people, Date de sortie ; Données compilées, exercices payés après cette date"),
        ("Turnover", "Personnes sans type de contrat fiable dans les documents : gardées dans le turnover", "Alerte",
         f'=COUNTIFS({tbr("Ligne turnover")},"Retenue",{bpr(ci["Type de contrat"])},"")+COUNTIFS({tbr("Ligne turnover")},"Retenue",{bpr(ci["Type de contrat"])},"À classer")',
         0, "Base people : Type de contrat en rouge"),
        ("Turnover", "Personnes exclues du turnover (CDD, apprentis, stagiaires, extras, intérim — type lu dans les documents)", "Alerte",
         f'=COUNTIFS({tbr("Ligne turnover")},"Retenue",{bpr(ci["Exclu du turnover"])},"Oui")', 0, "Base people : Exclu du turnover, Entrée et Sortie en rouge"),
    ]
    for i, (bloc, crit, niv, res, seuil, ou) in enumerate(new):
        rr_ = r + i
        for cc, v in zip(range(2, 10), [f"V{n0 + i + 1:02d}", bloc, crit, niv, res, seuil, '="Info"' if niv == "Info" else f'=IF(F{rr_}<=G{rr_},"OK","KO")', ou]):
            x = V.cell(rr_, cc, v); x.font = F_STD
        V.cell(rr_, 4).alignment = Alignment(wrap_text=True, vertical="center")
        V.cell(rr_, 6).number_format = '#,##0.##'
    lastv = r + len(new) - 1
    V["D3"] = f'=IF(COUNTIFS($E$6:$E${lastv},"Bloquant",$H$6:$H${lastv},"KO")=0,"OUI","NON — "&COUNTIFS($E$6:$E${lastv},"Bloquant",$H$6:$H${lastv},"KO")&" contrôle(s) bloquant(s) KO")'
    V["D4"] = f'=COUNTIFS($E$6:$E${lastv},"Alerte",$H$6:$H${lastv},"KO")&" alerte(s) à examiner"'
    sh = [x for x in wb._sheets if x.title not in ("Base people", "Mapping fonction")]
    i_ = [x.title for x in sh].index("Vérifications") + 1
    sh[i_:i_] = [wb["Base people"], wb["Mapping fonction"]]; wb._sheets = sh
    wb.save(xlsx)
    print(f"Base people ajoutée : {len(ordre)} lignes (personne × société × poste), {len({g['pers'] for g in ordre})} personnes, "
          f"{len(postes)} postes. Recalculer à nouveau le classeur.")

if __name__ == "__main__":
    main(sys.argv[1], sys.argv[2])
