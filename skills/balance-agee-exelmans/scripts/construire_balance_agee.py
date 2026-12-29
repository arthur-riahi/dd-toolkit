"""Construit la balance âgée clients (411) / fournisseurs (401) à partir du FEC enrichi (v5).

Usage :
  python construire_balance_agee.py <fec.xlsx|fec.csv> <date_analyse AAAA-MM-JJ> <sortie.xlsx> [--feuille FECs] [--exercice 8m26] [--fec-en-keur]

Le FEC reçu est un input, déjà enrichi (colonnes Entité, Exercice, Année, Mois, Jour, Solde…) : le skill le recopie tel quel
(onglet FECs, et dans FEC retraité avec 4 colonnes ajoutées), dans son unité d'origine, et ne le modifie jamais. Tous les autres onglets sont en k€ (--fec-en-keur si le FEC
est déjà en k€). Classeur produit :
- Vérifications : contrôles OK / KO et alertes ;
- Créances clients / Dettes fournisseurs (format de l'exemple Exelmans) : solde de chaque tiers à chaque fin de mois ÉCRIT EN DUR
  (mouvements du mois cumulés, remis à zéro à chaque exercice : les à-nouveaux reconstituent l'ouverture), ranking et Top 10 aux
  clôtures, balance âgée à la date d'analyse reprise du BAG ; lignes Target / Check : solde du FEC à chaque clôture ;
- BAG CLT / BAG FRS <exercice> : débits et crédits du tiers jour par jour sur l'exercice analysé, ÉCRITS EN DUR (comme le TCD),
  détail repliable (+ / −) ; à droite, en formules : âge de chaque jour, solde, répartition du solde en tranches par apurement
  (le solde est imputé aux factures les plus récentes : un règlement solde toujours la facture la plus ancienne), retard estimé, check ;
- FEC retraité : copie intégrale du FEC + lettrage retraité (lettrage du FEC dont les groupes qui ne font pas 0 sont délettrés,
  complété par le lettrage automatique du skill :
  référence, montant identique, 2 ou 3 factures, solde nul) ; toutes les formules du classeur lisent cet onglet ;
- FECs : copie exacte du FEC reçu (input, pour les contrôles rapides) ;
- Paramètres : date d'analyse et bornes des tranches (modifiables : tout se recalcule).
"""
import sys, csv, argparse, datetime as dt, collections
from pathlib import Path
import openpyxl
from openpyxl import Workbook
from openpyxl.cell import WriteOnlyCell
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.formatting.rule import CellIsRule, ColorScaleRule
from openpyxl.utils import get_column_letter as L

VERSION = "Skill balance-agee-exelmans v5.1 (04/11/2026)"
VERT = "68A77C"; GRIS = "F2F2F2"; VERT_CLAIR = "C3DCCB"; ROSE = "CE5F8A"
SEG = "Segoe UI"
F_STD = Font(name=SEG, size=9); F_B = Font(name=SEG, size=9, bold=True)
F_V = Font(name=SEG, size=9, bold=True, color=VERT); F_W = Font(name=SEG, size=9, bold=True, color="FFFFFF")
F_IN = Font(name=SEG, size=9, color="0000FF"); F_IT = Font(name=SEG, size=9, italic=True, color="595959")
F_NOIR = Font(name=SEG, size=9, color="000000"); F_ITN = Font(name=SEG, size=9, italic=True, color="000000")
F_BIN = Font(name=SEG, size=9, bold=True, italic=True, color="000000"); F_VIT = Font(name=SEG, size=9, italic=True, color=VERT)
F_RANG = Font(name=SEG, size=9, bold=True, color="FFFFFF"); F_TOTV = Font(name=SEG, size=9, bold=True, color=VERT)
FILL_G = PatternFill("solid", fgColor=GRIS); FILL_V = PatternFill("solid", fgColor=VERT); FILL_IN = PatternFill("solid", fgColor="FFF2CC")
FILL_B = PatternFill("solid", fgColor="FFFFFF"); FILL_KEY = PatternFill("solid", fgColor="EDEDED")
BORD_RANG = Border(*(Side(style="medium", color="FFFFFF"),) * 4)
KF = '_(* #,##0_);_(* \\(#,##0\\);_(* "-"_);_(@_)'          # k€, format Exelmans
KF1 = '#,##0.0;(#,##0.0);"-"'                                # k€ à une décimale (BAG, contrôles)
PCT = '0.0%'; DATE = "DD/MM/YYYY"; MOIS = '[$-409]mmm\\-yy;@'
A_G = Alignment(horizontal="left", vertical="center"); A_D = Alignment(horizontal="right", vertical="center")
A_C = Alignment(horizontal="centerContinuous", vertical="center")
REQUIS = ["EcritureDate", "CompteNum", "CompAuxNum", "CompAuxLib", "Debit", "Credit", "EcritureLet", "Entité", "Exercice", "Année", "Mois", "Jour", "Solde"]
NA = "Non affecté"
COTES = {
    "CLT": dict(compte="411", feuille="Créances clients", titre="Créances clients", bag="BAG CLT", tiers="Clients",
                factures="Débit", autres="Autres clients", desc=True, bal_titre="Balance âgée des créances clients par apur."),
    "FRS": dict(compte="401", feuille="Dettes fournisseurs", titre="Dettes fournisseurs", bag="BAG FRS", tiers="Fournisseurs",
                factures="Crédit", autres="Autres fournisseurs", desc=False, bal_titre="Balance âgée des dettes fournisseurs par apur."),
}

def cell(ws, v, font=F_STD, fmt=None, fill=None, align=None, border=None):
    c = WriteOnlyCell(ws, value=v); c.font = font
    if fmt: c.number_format = fmt
    if fill: c.fill = fill
    if align: c.alignment = align
    if border: c.border = border
    return c

def num(v):
    if v in (None, ""): return 0.0
    if isinstance(v, (int, float)): return float(v)
    s = str(v).strip().replace(" ", "").replace(" ", "").replace(",", ".")
    try: return float(s)
    except ValueError: return 0.0

def fin_mois(y, m):
    return dt.datetime(y + (m == 12), m % 12 + 1, 1) - dt.timedelta(days=1)

def lire_fec(path, feuille):
    p = Path(path)
    if p.suffix.lower() in (".csv", ".txt"):
        raw = p.read_text(encoding="utf-8-sig", errors="replace")
        sep = max(["\t", ";", "|", ","], key=lambda s: raw.splitlines()[0].count(s))
        rows = list(csv.reader(raw.splitlines(), delimiter=sep))
        return rows[0], [r for r in rows[1:] if any(x not in ("", None) for x in r)], p.name
    wb = openpyxl.load_workbook(p, read_only=True, data_only=True)
    noms = [feuille] if feuille else wb.sheetnames
    for n in noms:
        ws = wb[n]
        it = ws.iter_rows(values_only=True)
        h = list(next(it, []))
        if "CompteNum" in h:
            rows = [list(r) for r in it if r and any(x not in (None, "") for x in r)]
            return h, rows, n
    sys.exit("⛔ Aucun onglet avec un en-tête « CompteNum » : indiquer l'onglet du FEC avec --feuille.")

import re, itertools
SRC_FEC = "FEC"
SRC_APRES = "FEC – réglé après la date d'analyse"; SRC_DESEQ = "FEC – groupe déséquilibré"; SRC_INC = "FEC – groupe incomplet"
REGLES = ["Référence", "Montant identique", "2 ou 3 factures", "Solde nul"]
CONF = {"Référence": "Haute", "Montant identique": "Haute", "2 ou 3 factures": "Moyenne", "Solde nul": "Moyenne"}

def jetons_ref(*txts):
    """Numéros de pièce d'une facture : mots d'au moins 4 chiffres (hors années seules 1990-2039)."""
    out = set()
    for t in txts:
        for w in re.split(r"[\s/;,()]+", str(t or "").casefold()):
            w = w.strip(".:-_#°º?")
            parts = w.split("-")             # « 202606-7-c1b06d » → 202606-7-c1b06d, 202606-7, 202606 (suffixe ajouté par le logiciel)
            for k in range(len(parts), 0, -1):
                x = "-".join(parts[:k]).strip("-")
                nd = sum(ch.isdigit() for ch in x)
                if nd >= 4 and not (x.isdigit() and len(x) == 4 and 1990 <= int(x) <= 2039):
                    out.add(x)
    return out

def cite(jeton, texte):
    """Le jeton apparaît dans le texte sans être collé à un autre chiffre (202606-1 ne cite pas 202606-11)."""
    i = texte.find(jeton)
    while i >= 0:
        av = texte[i - 1] if i else " "; ap = texte[i + len(jeton)] if i + len(jeton) < len(texte) else " "
        if not av.isdigit() and not ap.isdigit(): return True
        i = texte.find(jeton, i + 1)
    return False

def lettrage_auto(rows, g, cle, date_l, exo, t, rouverts=frozenset()):
    """Lettrage du skill sur les écritures 411 / 401 de l'exercice analysé, datées au plus tard de la date d'analyse et non lettrées
    dans le FEC (ou rouvertes : groupe du FEC qui ne fait pas 0). Par tiers : factures (débits clients / crédits fournisseurs) contre règlements et avoirs (sens opposé), règles dans
    l'ordre, chaque ligne utilisée une seule fois. Renvoie {indice de ligne: (code, règle, confiance)}."""
    res, n = {}, 0
    for cpt, sg in (("411", 1), ("401", -1)):
        par_tiers = collections.defaultdict(list)
        for i, r in enumerate(rows):
            if not str(g(r, "CompteNum") or "").startswith(cpt) or g(r, "Exercice") != exo: continue
            if g(r, "EcritureLet") not in (None, "") and i not in rouverts: continue
            d = date_l(r); c = round(num(g(r, "Solde")) * 100)
            if d is None or d > t or c == 0: continue
            par_tiers[cle(r)].append(dict(i=i, d=d, c=c * sg, txt=f'{g(r, "EcritureLib") or ""} {g(r, "PieceRef") or ""}'.casefold(),
                                          lib=" ".join(str(g(r, "EcritureLib") or "").split()).casefold(),
                                          ref=jetons_ref(g(r, "PieceRef"), g(r, "EcritureLib"))))
        for lig in par_tiers.values():
            lig.sort(key=lambda x: (x["d"], x["i"]))
            pris = set()
            def grouper(lst, regle):
                nonlocal n
                n += 1; code = f"SK-{n:04d}"
                for x in lst:
                    pris.add(x["i"]); res[x["i"]] = (code, regle, CONF[regle])
            fac = lambda: [x for x in lig if x["c"] > 0 and x["i"] not in pris]
            reg = lambda: [x for x in lig if x["c"] < 0 and x["i"] not in pris]
            # a) Référence : le n° de la facture figure dans le libellé du règlement, montants égaux (une facture ou la somme des citées)
            for p in reg():
                sc = {f["i"]: max((len(j) for j in f["ref"] if cite(j, p["txt"])), default=0) for f in fac()}
                cites = [f for f in fac() if sc[f["i"]]]
                une = sorted((f for f in cites if f["c"] == -p["c"]), key=lambda f: (-sc[f["i"]], f["d"]))   # référence la plus précise
                if une: grouper([p, une[0]], "Référence")
                elif len(cites) > 1 and sum(f["c"] for f in cites) == -p["c"]: grouper([p] + cites, "Référence")
            # b) Montant identique : la facture ouverte la plus ancienne du même montant, datée au plus tard du règlement
            for p in reg():
                une = sorted((f for f in fac() if f["c"] == -p["c"] and f["d"] <= p["d"]), key=lambda f: (f["d"], f["lib"] != p["lib"]))
                if une: grouper([p, une[0]], "Montant identique")     # à date égale : même libellé d'abord
            # c) 2 ou 3 factures : somme exacte parmi les 15 factures ouvertes les plus récentes antérieures au règlement (la plus ancienne combinaison)
            for p in reg():
                cand = [f for f in fac() if f["d"] <= p["d"]][-15:]
                best = None
                for k in (2, 3):
                    for combo in itertools.combinations(cand, k):
                        if sum(f["c"] for f in combo) == -p["c"]:
                            key = sorted((f["d"], f["i"]) for f in combo)
                            if best is None or key < best[0]: best = (key, combo)
                    if best: break
                if best: grouper([p] + list(best[1]), "2 ou 3 factures")
            # d) Solde nul : les écritures restantes du tiers s'annulent
            reste = [x for x in lig if x["i"] not in pris]
            if len(reste) >= 2 and sum(x["c"] for x in reste) == 0: grouper(reste, "Solde nul")
    return res

def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("fec"); ap.add_argument("date"); ap.add_argument("sortie")
    ap.add_argument("--feuille"); ap.add_argument("--exercice")
    ap.add_argument("--fec-en-keur", action="store_true", help="les montants du FEC sont déjà en k€")
    a = ap.parse_args()
    t = dt.datetime.fromisoformat(a.date)
    DIV = 1.0 if a.fec_en_keur else 1000.0
    h, rows, src = lire_fec(a.fec, a.feuille)
    ix = {}
    for i, x in enumerate(h):
        if isinstance(x, str) and x.strip() not in ix: ix[x.strip()] = i
    manq = [c for c in REQUIS if c not in ix]
    if manq:
        sys.exit(f"⛔ Colonnes absentes du FEC enrichi : {', '.join(manq)}. Le skill ne retravaille pas le FEC : demander le FEC enrichi.")
    g = lambda r, c: r[ix[c]] if ix[c] < len(r) else None
    def date_l(r):
        try: return dt.datetime(int(g(r, "Année")), int(g(r, "Mois")), int(g(r, "Jour")))
        except (TypeError, ValueError): return None
    def mois_l(r):
        try: return (int(g(r, "Année")), int(g(r, "Mois")))
        except (TypeError, ValueError): return None
    # ---- exercice analysé : celui des écritures du mois de la date d'analyse (sinon --exercice)
    if a.exercice:
        exo = a.exercice
    else:
        c = collections.Counter(g(r, "Exercice") for r in rows if mois_l(r) == (t.year, t.month))
        if not c: sys.exit("⛔ Aucune écriture dans le mois de la date d'analyse : préciser l'exercice avec --exercice.")
        exo = c.most_common(1)[0][0]
    dates_exo = [d for r in rows if g(r, "Exercice") == exo and (d := date_l(r))]
    if not dates_exo: sys.exit(f"⛔ Aucune écriture pour l'exercice {exo}.")
    debut = min(dates_exo)
    apres = sum(1 for r in rows if g(r, "Exercice") == exo and (d := date_l(r)) and d > t)
    numerique = any(isinstance(g(r, "CompteNum"), (int, float)) for r in rows[:2000])
    mois_exo = collections.defaultdict(collections.Counter)
    for r in rows:
        m = mois_l(r)
        if m: mois_exo[m][g(r, "Exercice")] += 1
    # tiers = Entité | nom du compte auxiliaire, comparé sans tenir compte des majuscules ni des espaces en trop
    # (« CLIENT EXEMPLE » = « Client exemple » : un même client renuméroté ; c'est ainsi que SOMME.SI.ENS les rapproche)
    cle = lambda r: (str(g(r, "Entité") or ""), " ".join(str(g(r, "CompAuxLib") or "").split()).casefold() or NA.casefold())

    # ---- lettrage retraité : lettrage du FEC, complété par le lettrage automatique du skill (onglet « FEC retraité »)
    # 1) groupes du FEC : par côté, tiers et lettre, sur les écritures de l'exercice analysé datées au plus tard de t. Un groupe qui ne
    #    fait pas 0 a sa contrepartie hors du FEC (en général un règlement postérieur à t, lettré après) : il était ouvert à t → délettré.
    grp = collections.defaultdict(list)
    for i, r in enumerate(rows):
        cpt = str(g(r, "CompteNum") or "")[:3]
        if cpt in ("411", "401") and g(r, "Exercice") == exo and g(r, "EcritureLet") not in (None, "") and (d := date_l(r)) and d <= t:
            grp[(cpt, cle(r), str(g(r, "EcritureLet")))].append(i)
    def dlet(i):
        if "DateLet" not in ix: return None
        v = g(rows[i], "DateLet")
        if isinstance(v, (dt.datetime, dt.date)): return dt.datetime(v.year, v.month, v.day)
        s_ = "".join(ch for ch in str(v or "") if ch.isdigit())[:8]
        try: return dt.datetime(int(s_[:4]), int(s_[4:6]), int(s_[6:8]))
        except ValueError: return None
    rouv = {}
    for (cpt, _, _), lst in grp.items():
        if sum(round(num(g(rows[i], "Solde")) * 100) for i in lst) != 0:
            dl = [x for i in lst if (x := dlet(i))]
            lab = (SRC_APRES if any(x > t for x in dl) else SRC_DESEQ) if dl else SRC_INC
            for i in lst: rouv[i] = lab
    # 2) lettrage du skill sur les écritures non lettrées, y compris celles qu'on vient de rouvrir
    sk = lettrage_auto(rows, g, cle, date_l, exo, t, frozenset(rouv))
    if any(str(g(r, "EcritureLet") or "").startswith("SK-") for r in rows):
        print("  ⚠ Le FEC contient déjà des codes de lettrage « SK-… » : les groupes du skill se distinguent par la colonne Source du lettrage.")
    let_rt = [sk[i] if i in sk else ("", rouv[i], None) if i in rouv else
              (str(g(r, "EcritureLet")), SRC_FEC, None) if g(r, "EcritureLet") not in (None, "") else ("", None, None)
              for i, r in enumerate(rows)]

    wb = Workbook(write_only=True)
    NF = len(rows) + 1
    FR = "FEC retraité"
    nh = len(h)                                                      # colonnes ajoutées après celles du FEC
    COL_RT = {"Lettrage retraité": nh + 1, "Source du lettrage": nh + 2, "Confiance": nh + 3, "Solde du groupe": nh + 4}
    fcol = {c: L(ix[c] + 1) for c in REQUIS + (["DateLet"] if "DateLet" in ix else [])}
    fcol.update({c: L(x) for c, x in COL_RT.items()})
    fe = lambda c: f"'{FR}'!${fcol[c]}$2:${fcol[c]}${NF}"
    sheets = {}

    # ================================================================ Paramètres
    P = wb.create_sheet("Paramètres"); sheets["Paramètres"] = P
    P.sheet_view.showGridLines = False
    for col, w in (("A", 2), ("B", 40), ("C", 14), ("D", 90)): P.column_dimensions[col].width = w
    P.append([None, cell(P, "Paramètres — balance âgée", F_V)])
    P.append([None, cell(P, "Cellules bleues sur fond jaune : valeurs modifiables par l'analyste ; tout le classeur se recalcule.", F_IT)])
    P.append([])
    P.append([None, cell(P, "Paramètre", F_W, fill=FILL_V), cell(P, "Valeur", F_W, fill=FILL_V), cell(P, "À quoi il sert", F_W, fill=FILL_V)])
    par = [("Date d'analyse", t, DATE, True, "Date à laquelle on regarde les créances et les dettes. Âge d'un jour du BAG = date d'analyse − ce jour. "
            "Pour analyser à une autre date (autre exercice, autres jours dans le BAG), relancer le skill."),
           ("Borne de la tranche 1 (jours)", 30, "0", True, "Factures de moins de cette ancienneté : 1re tranche (non échu)."),
           ("Borne de la tranche 2 (jours)", 60, "0", True, "2e tranche : au-delà de la borne 1 jusqu'à celle-ci."),
           ("Borne de la tranche 3 (jours)", 90, "0", True, "3e tranche."),
           ("Borne de la tranche 4 (jours)", 120, "0", True, "4e tranche ; au-delà : dernière tranche (sans limite, alerte)."),
           ]
    R = {}
    for i, (lib, v, fmt, inp, exp) in enumerate(par):
        r = 5 + i
        P.append([None, cell(P, lib), cell(P, v, F_IN if inp else F_STD, fmt, FILL_IN if inp else None), cell(P, exp, F_IT)])
        R[lib] = f"Paramètres!$C${r}"
    T_ = R["Date d'analyse"]
    # valeurs fixées au lancement (non modifiables dans le classeur : relancer le skill pour les changer), écrites dans les formules
    DV = f"{DIV:g}"                                                  # FEC en € → /1000 ; FEC en k€ → /1
    EPS = "0.005" if DIV == 1000 else "0.000005"                     # un demi-centime, dans l'unité du FEC
    EXO_ = f'"{exo}"'
    DEB = f"DATE({debut.year},{debut.month},{debut.day})"
    BORNES = [R[f"Borne de la tranche {i} (jours)"] for i in (1, 2, 3, 4)]

    # ================================================================ données par côté (calculées une fois en lisant le FEC)
    mois_all = sorted(m for m in mois_exo if m <= (t.year, t.month))
    prep = {}
    for k, C in COTES.items():
        idx = [i for i, r in enumerate(rows) if str(g(r, "CompteNum") or "").startswith(C["compte"])]
        lig = [rows[i] for i in idx]
        ecr, nums = collections.defaultdict(collections.Counter), collections.defaultdict(set)
        for r in lig:
            kk = cle(r)
            ecr[kk][" ".join(str(g(r, "CompAuxLib") or "").split())] += 1
            if g(r, "CompAuxNum") not in (None, ""): nums[kk].add(str(g(r, "CompAuxNum")).strip())
        noms = {kk: (c.most_common(1)[0][0] or NA) for kk, c in ecr.items()}     # écritures sans nom : « Non affecté »
        # écritures exactes du nom dans le FEC (SOMME.SI.ENS ignore la casse mais pas les espaces) : une SOMME.SI.ENS par écriture
        brut = collections.defaultdict(dict)
        for r in lig:
            x = "" if g(r, "CompAuxLib") in (None, "") else str(g(r, "CompAuxLib"))
            brut[cle(r)].setdefault(x.casefold(), x)
        nonlet = collections.defaultdict(float)          # tiers ayant au moins une écriture non lettrée (lettrage retraité) sur l'exercice analysé
        for i in idx:
            r = rows[i]
            if g(r, "Exercice") == exo and let_rt[i][0] == "" and (m := mois_l(r)) and m <= (t.year, t.month):
                nonlet[cle(r)] += num(g(r, "Solde")) / DIV
        variantes = {kk: sorted(c) for kk, c in ecr.items() if len(c) > 1}
        # détail jour par jour de l'exercice analysé jusqu'à t (k€) ; mouvements mensuels (k€)
        det = collections.defaultdict(lambda: collections.defaultdict(lambda: [0.0, 0.0]))
        sol = collections.defaultdict(float)
        mvt = collections.defaultdict(float)
        for r in lig:
            kk = cle(r); m = mois_l(r)
            if m and m <= (t.year, t.month): mvt[(kk, m)] += num(g(r, "Solde")) / DIV
            d = date_l(r)
            if g(r, "Exercice") != exo or d is None or d > t: continue
            x = det[kk][d]; x[0] += num(g(r, "Debit")) / DIV; x[1] += num(g(r, "Credit")) / DIV
            sol[kk] += (num(g(r, "Debit")) - num(g(r, "Credit"))) / DIV
        jours = sorted({d for v in det.values() for d in v})
        # mois affichés : du premier mois du côté jusqu'au mois de t ; exercice de chaque mois
        m0 = min((m for (_, m) in mvt), default=(t.year, t.month))
        mois = [m for m in mois_all if m >= m0] or [(t.year, t.month)]
        exo_m = [mois_exo[m].most_common(1)[0][0] if mois_exo[m] else exo for m in mois]
        # soldes de fin de mois (k€) : cumul des mouvements, remis à zéro à chaque nouvel exercice (les à-nouveaux font l'ouverture)
        bal = {}
        for kk in noms:
            run = 0.0
            for i, m in enumerate(mois):
                if i and exo_m[i] != exo_m[i - 1]: run = 0.0
                run += mvt.get((kk, m), 0.0)
                bal[(kk, i)] = run
        sgn = 1 if C["desc"] else -1
        it_ = len(mois) - 1
        tri = lambda kk: (-sgn * round(bal[(kk, it_)], 6), kk[0], noms[kk].upper())
        prep[k] = dict(lig=lig, noms=noms, nums=nums, variantes=variantes, brut=brut, nonlet=nonlet, det=det, sol=sol, jours=jours, mois=mois, exo_m=exo_m, bal=bal,
                       cles_bag=sorted(det, key=tri), cles_all=sorted(noms, key=tri))

    # ================================================================ BAG CLT / BAG FRS : détail jour par jour en dur (k€) + formules
    bagref = {}
    for k, C in COTES.items():
        D = prep[k]; nom = f'{C["bag"]} {exo}'
        W = wb.create_sheet(nom); sheets[nom] = W
        W.sheet_view.showGridLines = False
        nj = len(D["jours"]); c0 = 6; cN = c0 + 2 * nj - 1           # matrice F.. ; 2 colonnes par jour
        cTD, cTC, cS = cN + 2, cN + 3, cN + 4
        cT = [cS + 2 + i for i in range(5)]; cR = cT[-1] + 1; cK = cR + 2
        last_c = cK
        for col, w in (("A", 8), ("B", 14), ("C", 34), ("D", 24), ("E", 2)): W.column_dimensions[col].width = w
        for c in range(c0, cN + 1): W.column_dimensions[L(c)].width = 10.5
        for c in (cTD, cTC, cS) + tuple(cT) + (cK,): W.column_dimensions[L(c)].width = 11
        W.column_dimensions[L(cR)].width = 19
        W.column_dimensions[L(cN + 1)].width = 2
        # un seul regroupement (+ / −) : tout le détail jour par jour, replié par défaut
        W.column_dimensions.group(L(c0), L(cN + 1), hidden=True, outline_level=1)
        W.freeze_panes = "E8"
        lF, lN = L(c0), L(cN)
        n_data = len(D["cles_bag"]); r0, r1 = 8, 7 + max(n_data, 1)
        W.append([cell(W, f'{C["bal_titre"].replace("par apur.", "par apurement")} — détail jour par jour, exercice {exo} (k€)', F_V)])
        W.append([cell(W, f"Débits et crédits {C['compte']} du FEC par tiers et par jour (en dur, k€) ; âge = date d'analyse − jour ; le solde est "
                          f"imputé aux factures ({C['factures'].lower()}s) les plus récentes : un règlement solde toujours la facture la plus ancienne. "
                          f"Détail jour par jour : bouton + au-dessus des colonnes.", F_IT)])
        W.append([])
        r4 = [None] * last_c; r5 = [None] * last_c; r6 = [None] * last_c; r7 = [None] * last_c
        r4[3] = cell(W, "Date", F_B); r5[3] = cell(W, "Âge (jours)", F_B); r6[3] = cell(W, "Sens", F_B)
        for i, d in enumerate(D["jours"]):
            for j in (0, 1):
                cc = c0 + 2 * i + j
                r4[cc - 1] = cell(W, d, F_B, DATE, FILL_G, A_D)
                r5[cc - 1] = cell(W, f"={T_}-{L(cc)}$4", F_STD, "0", FILL_G, A_D)
                r6[cc - 1] = cell(W, ["Débit", "Crédit"][j], F_B, None, FILL_G, A_D)
        for cc, lab in ((cTD, "Total débit"), (cTC, "Total crédit"), (cS, "Solde")):
            r6[cc - 1] = cell(W, lab, F_W, None, FILL_V, A_D)
        for i, cc in enumerate(cT):
            if i < 4: r4[cc - 1] = cell(W, f"={BORNES[i]}", F_B, "0", FILL_G, A_D)
            lb = {0: f'="< "&{L(cT[0])}$4&" j"', 4: f'="> "&{L(cT[3])}$4&" j"'}.get(i, f'={L(cT[i-1])}$4+1&" - "&{L(cc)}$4&" j"')
            r6[cc - 1] = cell(W, lb, F_W, None, FILL_V, A_D)
        r5[cT[0] - 1] = cell(W, "Âge des factures (bornes : Paramètres)", F_IT)
        r6[cR - 1] = cell(W, f'="Retard estimé (> "&{L(cT[1])}$4&" j)"', F_W, None, FILL_V, A_D)
        r6[cK - 1] = cell(W, "Check", F_W, None, FILL_V, A_D)
        for i, lab in enumerate(["Entité", "N° tiers (info)", C["tiers"], "Clé (entité|tiers)"]):
            r7[i] = cell(W, lab, F_W, None, FILL_V)
        for rr in (r4, r5, r6, r7): W.append(rr)
        AG, SE = f"${lF}$5:${lN}$5", f"${lF}$6:${lN}$6"
        for n, kk in enumerate(D["cles_bag"]):
            r = r0 + n
            vals = [None] * last_c
            vals[0] = cell(W, kk[0]); vals[1] = cell(W, ", ".join(sorted(D["nums"][kk])) or None, fmt="@"); vals[2] = cell(W, D["noms"][kk])
            vals[3] = cell(W, f"{kk[0]}|{kk[1]}", fill=FILL_KEY)
            for i, d in enumerate(D["jours"]):
                x = D["det"][kk].get(d)
                for j in (0, 1):
                    vals[c0 + 2 * i + j - 1] = cell(W, round(x[j], 6) if x else 0, fmt=KF1)
            M = f"${lF}{r}:${lN}{r}"; s_ = f"${L(cS)}{r}"
            vals[cTD - 1] = cell(W, f'=SUMIFS({M},{SE},"Débit")', fmt=KF1)
            vals[cTC - 1] = cell(W, f'=SUMIFS({M},{SE},"Crédit")', fmt=KF1)
            vals[cS - 1] = cell(W, f"={L(cTD)}{r}-{L(cTC)}{r}", F_B, KF1)
            fac = f'{SE},"{C["factures"]}"'
            for i, cc in enumerate(cT):
                deja = "" if i == 0 else f"-SUM(${L(cT[0])}{r}:{L(cT[i-1])}{r})"
                if i == 0: crit = f'{AG},"<="&{L(cc)}$4'
                elif i < 4: crit = f'{AG},"<="&{L(cc)}$4,{AG},">"&{L(cT[i-1])}$4'
                else: crit = f'{AG},">"&{L(cT[3])}$4'
                fm = (f"=MIN({s_}{deja},SUMIFS({M},{crit},{fac}))" if C["desc"] else f"=MAX({s_}{deja},-SUMIFS({M},{crit},{fac}))")
                vals[cc - 1] = cell(W, fm, fmt=KF1)
            vals[cR - 1] = cell(W, f"=SUM({L(cT[2])}{r}:{L(cT[4])}{r})", fmt=KF1)
            vals[cK - 1] = cell(W, f"={s_}-SUM({L(cT[0])}{r}:{L(cT[4])}{r})", fmt=KF1)
            W.append(vals)
        tot = [None] * last_c; tot[2] = cell(W, "Total", F_W, fill=FILL_V)
        for cc in [cTD, cTC, cS] + cT + [cR, cK]:
            tot[cc - 1] = cell(W, f"=SUM({L(cc)}{r0}:{L(cc)}{r1})", F_W, KF1, FILL_V)
        W.append(tot)
        bagref[k] = dict(nom=nom, key=f"'{nom}'!$D${r0}:$D${r1}", T=[f"'{nom}'!${L(cc)}${r0}:${L(cc)}${r1}" for cc in cT],
                         lab=[f"'{nom}'!${L(cc)}$6" for cc in cT], S=f"'{nom}'!${L(cS)}${r0}:${L(cS)}${r1}",
                         K=f"'{nom}'!${L(cK)}${r0}:${L(cK)}${r1}", last=f"'{nom}'!${L(cT[4])}${r0}:${L(cT[4])}${r1}")

    # ================================================================ Créances clients / Dettes fournisseurs (format de l'exemple)
    out = {}
    for k, C in COTES.items():
        D = prep[k]; B_ = bagref[k]; mois, exo_m = D["mois"], D["exo_m"]
        W = wb.create_sheet(C["feuille"]); sheets[C["feuille"]] = W
        W.sheet_view.showGridLines = False; W.sheet_view.zoomScale = 116; W.sheet_properties.tabColor = ROSE
        nm = len(mois)
        cE = 5; cM0 = 6; cMN = cM0 + nm - 1                 # E = mois précédant le premier mois (vide), comme l'exemple
        fins = [i for i in range(nm) if i == nm - 1 or exo_m[i + 1] != exo_m[i]]
        cRk = [cMN + 2 + j for j in range(len(fins))]
        rk_of_exo = {exo_m[i]: cRk[j] for j, i in enumerate(fins)}
        cA0 = cRk[-1] + 2; cA = [cA0 + i for i in range(5)]; cAT = cA0 + 5
        # blocs lettrage : écritures non lettrées par mois de l'exercice analysé (Conso = total), écart avec le solde, balance âgée
        lmois = [i for i in range(nm) if exo_m[i] == exo]
        cL = [cAT + 2 + j for j in range(len(lmois))]; cLN = cL[-1] + 1; cLE = cLN + 1        # cLN = Conso (somme des mois)
        cB = [cLE + 2 + i for i in range(5)]; cBT = cB[-1] + 1
        last_c = cBT
        # largeurs et regroupements de colonnes (exemple : seuls les mois de clôture « Conso » restent visibles)
        for col, w in (("A", 7.71), ("C", 1.71), ("D", 33.71)): W.column_dimensions[col].width = w
        W.column_dimensions.group("B", "B", hidden=True, outline_level=1); W.column_dimensions["B"].width = 28.29
        debut_g = cE
        for i in fins:
            cf_ = cM0 + i
            for c in range(debut_g, cf_ + 1): W.column_dimensions[L(c)].width = 7.71
            if cf_ - 1 >= debut_g: W.column_dimensions.group(L(debut_g), L(cf_ - 1), hidden=True, outline_level=1)
            debut_g = cf_ + 1
        W.column_dimensions[L(cMN + 1)].width = 1.71
        for j, c in enumerate(cRk): W.column_dimensions[L(c)].width = 7.0 if j == len(cRk) - 1 else 6.71
        W.column_dimensions[L(cRk[-1] + 1)].width = 1.71
        for c in cA + [cAT]: W.column_dimensions[L(c)].width = 7.71
        W.column_dimensions[L(cAT + 1)].width = 1.71
        for c in cL + [cLN, cLE] + cB + [cBT]: W.column_dimensions[L(c)].width = 7.71
        W.column_dimensions.group(L(cL[0]), L(cL[-1]), hidden=True, outline_level=1)
        W.column_dimensions[L(cLE)].width = 10
        W.column_dimensions[L(cLE + 1)].width = 1.71
        n_t = len(D["cles_all"]); r0 = 10; r1 = 9 + max(n_t, 1)
        # lignes de tiers visibles : Top 10 à l'une des clôtures (rang calculé comme RANG.EQ) ; les autres sont regroupées (+)
        visibles = set()
        for i in fins:
            vals_ = [D["bal"][(kk, i)] for kk in D["cles_all"]]
            for kk, v in zip(D["cles_all"], vals_):
                if abs(v) > 1e-9:
                    rang = 1 + sum(1 for x in vals_ if (x > v if C["desc"] else x < v))
                    if rang <= 10: visibles.add(kk)
        visibles |= {kk for kk, v in D["nonlet"].items() if abs(v) > 0.0005}      # tiers avec des écritures non lettrées
        for n, kk in enumerate(D["cles_all"]):
            if kk not in visibles:
                W.row_dimensions[r0 + n].hidden = True; W.row_dimensions[r0 + n].outlineLevel = 1
        for r in (2, 3, 4, 5):
            W.row_dimensions[r].hidden = True; W.row_dimensions[r].outlineLevel = 1
        for r in range(1, r1 + 12): W.row_dimensions[r].height = 12

        def ligne(vals): W.append([vals.get(c) for c in range(1, last_c + 1)])
        mcols = list(range(cE, cMN + 1))
        dates_m = {cE: fin_mois(*((mois[0][0] - (mois[0][1] == 1), (mois[0][1] - 2) % 12 + 1)))}
        for i, m in enumerate(mois): dates_m[cM0 + i] = fin_mois(*m)
        ligne({})
        F_HID = Font(name=SEG, size=9, italic=True, color="000000")
        for lab, f_ in (("Mois", lambda c: f"=MONTH({L(c)}9)"), ("Année", lambda c: f"=YEAR({L(c)}9)"),
                        ("FY", lambda c: exo_m[c - cM0] if c >= cM0 else ""), ("Rub#Client - Fournisseurs", lambda c: int(C["compte"]))):
            v = {4: cell(W, lab, F_HID, KF, FILL_G, A_G)}
            for c in mcols: v[c] = cell(W, f_(c), F_HID, KF, FILL_G, A_G)
            for j, c in enumerate(cL): v[c] = cell(W, f_(cM0 + lmois[j]) if lab in ("FY", "Rub#Client - Fournisseurs") else f_(c), F_HID, KF, FILL_G, A_G)
            ligne(v)
        ligne({})
        # ligne 7 : Groupe / titre balance âgée ; ligne 8 : titre, Conso, Ranking, date ; ligne 9 : en-têtes
        v = {4: cell(W, "Groupe", F_V, KF, FILL_G, A_G)}
        for c in mcols: v[c] = cell(W, None, F_V, MOIS, FILL_G, A_D)
        v[cA0] = cell(W, C["bal_titre"], F_V, KF, FILL_G, A_C)
        for c in cA[1:] + [cAT]: v[c] = cell(W, None, F_V, KF, FILL_G, A_C)
        v[cL[0]] = cell(W, "Non lettré", F_V, KF, FILL_G, A_C)
        for c in cL[1:] + [cLN, cLE]: v[c] = cell(W, None, F_V, KF, FILL_G, A_C)
        v[cB[0]] = cell(W, C["bal_titre"].replace("par apur.", "par lettrage"), F_V, KF, FILL_G, A_C)
        for c in cB[1:] + [cBT]: v[c] = cell(W, None, F_V, KF, FILL_G, A_C)
        ligne(v)
        v = {4: cell(W, C["titre"], F_V, KF, FILL_G, A_G)}
        for c in mcols: v[c] = cell(W, "Conso" if (c - cM0) in fins else None, F_V, MOIS, FILL_G, A_D)
        v[cRk[0]] = cell(W, "Ranking", F_V, MOIS, FILL_G, A_C)
        for c in cRk[1:]: v[c] = cell(W, None, F_V, MOIS, FILL_G, A_C)
        v[cA0] = cell(W, f"={T_}", F_V, '[$-40C]mmm\\-yy;@', FILL_G, A_C)
        for c in cA[1:] + [cAT]: v[c] = cell(W, None, F_V, KF, FILL_G, A_C)
        for c in cL: v[c] = cell(W, None, F_V, MOIS, FILL_G, A_D)
        v[cLN] = cell(W, "Conso", F_V, MOIS, FILL_G, A_D)
        v[cLE] = cell(W, None, F_V, KF, FILL_G, A_D)
        v[cB[0]] = cell(W, f"={T_}", F_V, '[$-40C]mmm\\-yy;@', FILL_G, A_C)
        for c in cB[1:] + [cBT]: v[c] = cell(W, None, F_V, KF, FILL_G, A_C)
        ligne(v)
        v = {2: cell(W, C["tiers"], F_BIN, MOIS, FILL_B, A_G), 4: cell(W, "En K€", F_V, KF, FILL_G, A_G)}
        for c in mcols: v[c] = cell(W, dates_m[c], F_V, MOIS, FILL_G, A_D)
        for j, i in enumerate(fins): v[cRk[j]] = cell(W, f"={L(cM0 + i)}9", F_V, MOIS, FILL_G, A_D)
        for i, cc in enumerate(cA): v[cc] = cell(W, f"={B_['lab'][i]}", F_V, KF, FILL_G, A_G)
        v[cAT] = cell(W, "Total", F_V, KF, FILL_G, A_G)
        for j, c in enumerate(cL): v[c] = cell(W, dates_m[cM0 + lmois[j]], F_V, MOIS, FILL_G, A_D)
        v[cLN] = cell(W, f"={T_}", F_V, MOIS, FILL_G, A_D)
        v[cLE] = cell(W, "Écart / solde", F_V, KF, FILL_G, A_D)
        for i, cc in enumerate(cB): v[cc] = cell(W, f"={B_['lab'][i]}", F_V, KF, FILL_G, A_G)
        v[cBT] = cell(W, "Total", F_V, KF, FILL_G, A_G)
        ligne(v)
        ordre = 0 if C["desc"] else 1
        for n, kk in enumerate(D["cles_all"]):
            r = r0 + n
            v = {1: cell(W, kk[0], F_NOIR, None, None, A_G), 2: cell(W, D["noms"][kk], F_ITN, KF, FILL_B, A_G),
                 4: cell(W, f"=PROPER(B{r})", F_NOIR, KF, FILL_B, A_G), cE: cell(W, None, F_NOIR, KF, None, A_D)}
            for i in range(nm):                                   # solde de fin de mois (k€), en dur
                v[cM0 + i] = cell(W, round(D["bal"][(kk, i)], 6), F_NOIR, KF, None, A_D)
            for j, i in enumerate(fins):
                cs = L(cM0 + i)
                v[cRk[j]] = cell(W, f'=IF({cs}{r}=0,"n.a.",_xlfn.RANK.EQ({cs}{r},{cs}${r0}:{cs}${r1},{ordre}))', F_RANG, KF, FILL_B, A_D, BORD_RANG)
            for i, cc in enumerate(cA):
                v[cc] = cell(W, f'=SUMIFS({B_["T"][i]},{B_["key"]},$A{r}&"|"&LOWER(TRIM($B{r})))', F_NOIR, KF, FILL_B, A_G)
            v[cAT] = cell(W, f"=SUM({L(cA[0])}{r}:{L(cA[4])}{r})", F_TOTV, KF, FILL_B, A_G)
            # écritures non lettrées du tiers, par mois de l'exercice analysé (SOMME.SI.ENS sur le FEC, une par écriture du nom)
            for j, c in enumerate(cL):
                if kk not in D["nonlet"]: break           # aucune écriture non lettrée sur l'exercice : pas de formule (cellules vides)
                cl_ = L(c)
                parts = []
                for x in D["brut"][kk].values():
                    crit = '"="' if x == "" else '"' + x.replace("~", "~~").replace("*", "~*").replace("?", "~?").replace('"', '""') + '"'
                    parts.append(f'SUMIFS({fe("Solde")},{fe("Entité")},$A{r},{fe("CompteNum")},{cl_}$5&"*",{fe("CompAuxLib")},{crit},'
                                 f'{fe("Lettrage retraité")},"",{fe("Exercice")},{cl_}$4,{fe("Année")},{cl_}$3,{fe("Mois")},{cl_}$2)')
                v[c] = cell(W, f"=({'+'.join(parts)})/{DV}", F_NOIR, KF, None, A_D)
            v[cLN] = cell(W, f"=SUM({L(cL[0])}{r}:{L(cL[-1])}{r})", F_NOIR, KF, None, A_D)
            v[cLE] = cell(W, f"={L(cLN)}{r}-{L(cMN)}{r}", F_ITN, KF, None, A_D)
            # balance âgée par lettrage : chaque mois va dans la tranche de son nombre de mois d'écart avec la date d'analyse
            # (borne ÷ 30 = nombre de mois) : mois de t → 1re tranche, mois précédent → 2e, etc., quelle que soit la date d'analyse
            Lr, Ld = f"${L(cL[0])}{r}:${L(cL[-1])}{r}", f"${L(cL[0])}$9:${L(cL[-1])}$9"
            fm = lambda j: f"EOMONTH({T_},-ROUND({BORNES[j]}/30,0))"
            for i, cc in enumerate(cB):
                if i == 0: crit = f'{Ld},">"&{fm(0)}'
                elif i < 4: crit = f'{Ld},">"&{fm(i)},{Ld},"<="&{fm(i - 1)}'
                else: crit = f'{Ld},"<="&{fm(3)}'
                v[cc] = cell(W, f"=SUMIFS({Lr},{crit})", F_NOIR, KF, FILL_B, A_G)
            v[cBT] = cell(W, f"=SUM({L(cB[0])}{r}:{L(cB[4])}{r})", F_TOTV, KF, FILL_B, A_G)
            ligne(v)
        # total, source (pas de Top 10 : seuls les totaux sont présentés ; le ranking reste dans ses colonnes)
        rS = r1 + 1
        cols = mcols + cA + [cAT] + cL + [cLN, cLE] + cB + [cBT]
        v = {4: cell(W, "=D8", F_W, KF, FILL_V, A_G)}
        for cc in cols: v[cc] = cell(W, f"=SUM({L(cc)}{r0}:{L(cc)}{r1})", F_W, KF, FILL_V, A_G)
        ligne(v)
        ligne({4: cell(W, "Source: FEC, travaux Exelmans", F_ITN, KF, FILL_B, A_G)})
        # Target / Check (comme l'exemple) : à chaque clôture, solde du FEC sur l'exercice (SOMME.SI.ENS) ; Check = total − Target
        ligne({}); rTg, rCk = rS + 3, rS + 4
        F_RG = Font(name=SEG, size=9, color="FF0000")
        v = {4: cell(W, "Target", F_NOIR, KF, FILL_G, A_G)}
        for i in fins:
            cl_ = L(cM0 + i)
            v[cM0 + i] = cell(W, f'=SUMIFS({fe("Solde")},{fe("CompteNum")},{cl_}$5&"*",{fe("Exercice")},{cl_}$4)/{DV}', F_NOIR, KF, FILL_G, A_D)
        v[cAT] = cell(W, f"={L(cMN)}{rTg}", F_NOIR, KF, FILL_G, A_D)
        v[cLN] = cell(W, f"={L(cMN)}{rTg}", F_NOIR, KF, FILL_G, A_D)
        v[cBT] = cell(W, f"={L(cLN)}{rS}", F_NOIR, KF, FILL_G, A_D)
        ligne(v)
        v = {4: cell(W, "Check", F_RG, KF, FILL_G, A_G)}
        for i in fins:
            cl_ = L(cM0 + i); v[cM0 + i] = cell(W, f"={cl_}{rS}-{cl_}{rTg}", F_RG, KF, FILL_G, A_D)
        v[cAT] = cell(W, f"={L(cAT)}{rTg}-{L(cAT)}{rS}", F_RG, KF, FILL_G, A_D)
        v[cLN] = cell(W, f"={L(cLN)}{rS}-{L(cLN)}{rTg}", F_RG, KF, FILL_G, A_D)      # ≠ 0 : lettrage incomplet
        v[cBT] = cell(W, f"={L(cBT)}{rTg}-{L(cBT)}{rS}", F_RG, KF, FILL_G, A_D)
        ligne(v)
        W.conditional_formatting.add(f"{L(cRk[0])}{r0}:{L(cRk[-1])}{r1}",
                                     CellIsRule(operator="greaterThan", formula=["10"], font=Font(color="808080")))
        W.conditional_formatting.add(f"{L(cRk[0])}{r0}:{L(cRk[-1])}{r1}",
                                     ColorScaleRule(start_type="num", start_value=1, start_color=VERT, end_type="num", end_value=10, end_color=VERT_CLAIR))
        out[k] = dict(tot_t=f"'{C['feuille']}'!${L(cMN)}${rS}", tot_age=f"'{C['feuille']}'!${L(cAT)}${rS}",
                      ecart=f"'{C['feuille']}'!${L(cM0)}${rCk}:${L(cAT)}${rCk}",
                      let_ecart=f"'{C['feuille']}'!${L(cLE)}${r0}:${L(cLE)}${r1}",
                      let_old=[f"'{C['feuille']}'!${L(cB[i])}${r0}:${L(cB[i])}${r1}" for i in (3, 4)],
                      apur_old=[f"'{C['feuille']}'!${L(cA[i])}${r0}:${L(cA[i])}${r1}" for i in (3, 4)],
                      let_bal=f"'{C['feuille']}'!${L(cBT)}${rCk}", n=n_t)

    # ================================================================ Vérifications (montants en k€)
    V = wb.create_sheet("Vérifications"); sheets["Vérifications"] = V
    V.sheet_view.showGridLines = False
    for col, w in (("A", 2), ("B", 6), ("C", 14), ("D", 90), ("E", 9), ("F", 12), ("G", 8), ("H", 8), ("I", 60)): V.column_dimensions[col].width = w
    cl, fr = bagref["CLT"], bagref["FRS"]
    soldefec = lambda cpt: f'SUMIFS({fe("Solde")},{fe("Exercice")},{EXO_},{fe("CompteNum")},"{cpt}*")/{DV}'
    chk = [
        ("Clients", "Créances clients (soldes en dur) : total à chaque clôture − solde 411 du FEC de l'exercice (ligne Check, k€)", "Bloquant",
         f"=MAX(MAX({out['CLT']['ecart']}),-MIN({out['CLT']['ecart']}))", 0.001, "Créances clients, lignes Target / Check sous le tableau"),
        ("Fournisseurs", "Dettes fournisseurs (soldes en dur) : total à chaque clôture − solde 401 du FEC de l'exercice (ligne Check, k€)", "Bloquant",
         f"=MAX(MAX({out['FRS']['ecart']}),-MIN({out['FRS']['ecart']}))", 0.001, "Dettes fournisseurs, lignes Target / Check sous le tableau"),
        ("Période", "Date d'analyse à moins de 120 jours (borne 4) du début de l'exercice : les créances et dettes d'ouverture (à-nouveaux) sont datées du "
                    "premier jour de l'exercice, leur âge réel est plus élevé que celui calculé — à analyser", "Alerte",
         f"=IF({T_}-{DEB}<{BORNES[3]},1,0)", 0, f"Paramètres : date d'analyse ; début de l'exercice {exo} : {debut:%d/%m/%Y}"),
        ("Clients", "Solde du BAG CLT = solde 411 du FEC sur l'exercice analysé, k€ (KO si le FEC contient des écritures après la date d'analyse)", "Bloquant",
         f"=ABS(SUM({cl['S']})-{soldefec('411')})", 0.001, f"{cl['nom']}, colonne Solde"),
        ("Fournisseurs", "Solde du BAG FRS = solde 401 du FEC sur l'exercice analysé, k€ (idem)", "Bloquant",
         f"=ABS(SUM({fr['S']})-{soldefec('401')})", 0.001, f"{fr['nom']}, colonne Solde"),
        ("Clients / Fournisseurs", "Tiers dont la somme des tranches ≠ solde (BAG, colonne Check)", "Bloquant",
         f'=COUNTIF({cl["K"]},">0.00001")+COUNTIF({cl["K"]},"<-0.00001")+COUNTIF({fr["K"]},">0.00001")+COUNTIF({fr["K"]},"<-0.00001")', 0,
         "BAG CLT / BAG FRS, colonne Check"),
        ("Clients", "Créances clients : solde à la date d'analyse − solde du BAG CLT (k€)", "Bloquant",
         f"=ABS({out['CLT']['tot_t']}-SUM({cl['S']}))", 0.001, "Créances clients, dernière colonne de soldes, ligne total"),
        ("Fournisseurs", "Dettes fournisseurs : solde à la date d'analyse − solde du BAG FRS (k€)", "Bloquant",
         f"=ABS({out['FRS']['tot_t']}-SUM({fr['S']}))", 0.001, "Dettes fournisseurs, idem"),
        ("Clients", "Créances clients : total de la balance âgée − solde à la date d'analyse (k€)", "Bloquant",
         f"=ABS({out['CLT']['tot_age']}-{out['CLT']['tot_t']})", 0.001, "Créances clients, colonne Total de la balance âgée"),
        ("Fournisseurs", "Dettes fournisseurs : total de la balance âgée − solde à la date d'analyse (k€)", "Bloquant",
         f"=ABS({out['FRS']['tot_age']}-{out['FRS']['tot_t']})", 0.001, "Dettes fournisseurs, colonne Total de la balance âgée"),
        ("Clients", "Clients avec un montant de plus de 120 jours (dernière tranche) — à analyser en profondeur", "Alerte",
         f'=COUNTIF({cl["last"]},">0.0005")+COUNTIF({cl["last"]},"<-0.0005")', 0, f"{cl['nom']}, dernière tranche ; liste : lire_verifications.py"),
        ("Fournisseurs", "Fournisseurs avec un montant de plus de 120 jours (dernière tranche) — à analyser en profondeur", "Alerte",
         f'=COUNTIF({fr["last"]},">0.0005")+COUNTIF({fr["last"]},"<-0.0005")', 0, f"{fr['nom']}, dernière tranche ; liste : lire_verifications.py"),
        ("Clients", "Clients créditeurs (solde négatif : placé en entier dans la 1re tranche)", "Info",
         f'=COUNTIF({cl["S"]},"<-0.0005")', None, f"{cl['nom']}, colonne Solde"),
        ("Fournisseurs", "Fournisseurs débiteurs (solde positif : placé en entier dans la 1re tranche)", "Info",
         f'=COUNTIF({fr["S"]},">0.0005")', None, f"{fr['nom']}, colonne Solde"),
        ("FEC", "Dernière écriture du FEC ≤ date d'analyse (Résultat = dernière écriture, Seuil = date d'analyse). Sinon, la balance âgée par lettrage "
                "ne voit pas les factures payées après la date d'analyse : elle est fausse", "Alerte",
         f'=SUMPRODUCT(MAX(DATE({fe("Année")},{fe("Mois")},{fe("Jour")})))', f"={T_}", "Paramètres : date d'analyse ; FEC retraité, colonnes Année / Mois / Jour", DATE),
        ("Clients", "Clients dont le total non lettré ≠ solde (impossible après le contrôle des groupes du FEC : erreur du script)", "Bloquant",
         f'=COUNTIF({out["CLT"]["let_ecart"]},">0.0005")+COUNTIF({out["CLT"]["let_ecart"]},"<-0.0005")', 0, "Créances clients, colonne Écart / solde du bloc non lettrées"),
        ("Fournisseurs", "Fournisseurs dont le total non lettré ≠ solde (impossible après le contrôle des groupes du FEC : erreur du script)", "Bloquant",
         f'=COUNTIF({out["FRS"]["let_ecart"]},">0.0005")+COUNTIF({out["FRS"]["let_ecart"]},"<-0.0005")', 0, "Dettes fournisseurs, colonne Écart / solde du bloc non lettrées"),
    ] + ([
        ("FEC", "Dernier lettrage du FEC au moins 15 jours après la date d'analyse (Résultat = dernière date de lettrage, Seuil = date d'analyse + 15 j). "
                "Sinon, les règlements de fin de période ne sont probablement pas encore lettrés", "Alerte",
         "=IF(" + (x := f'SUMPRODUCT(MAX(IFERROR(--{fe("DateLet")},0)))') + f">19000000,DATE(INT({x}/10000),MOD(INT({x}/100),100),MOD({x},100)),{x})",
         f"={T_}+15", "FEC retraité, colonne DateLet", DATE, '=IF(F{r}>=G{r},"OK","KO")'),
    ] if "DateLet" in ix else []) + [
        ("Clients", "Clients avec des factures de plus de 90 jours (tranches 4 et 5) par lettrage que l'apurement ne montre pas — vieilles factures impayées", "Alerte",
         f"=SUMPRODUCT((({out['CLT']['let_old'][0]}+{out['CLT']['let_old'][1]})>0.5)*(({out['CLT']['apur_old'][0]}+{out['CLT']['apur_old'][1]})<0.5))", 0,
         "Créances clients : balance âgée par lettrage contre par apurement"),
        ("Fournisseurs", "Fournisseurs avec des dettes de plus de 90 jours (tranches 4 et 5) par lettrage que l'apurement ne montre pas", "Alerte",
         f"=SUMPRODUCT((({out['FRS']['let_old'][0]}+{out['FRS']['let_old'][1]})<-0.5)*(({out['FRS']['apur_old'][0]}+{out['FRS']['apur_old'][1]})>-0.5))", 0,
         "Dettes fournisseurs : balance âgée par lettrage contre par apurement"),
        ("Clients / Fournisseurs", "Solde des écritures 411 / 401 sans tiers (ligne « Non affecté », k€)", "Info",
         f'=SUMIFS({cl["S"]},{cl["key"]},"*|{NA.casefold()}")-SUMIFS({fr["S"]},{fr["key"]},"*|{NA.casefold()}")', None, "BAG, ligne Non affecté"),
        ("Lettrage", "Groupes lettrés par le skill dont le solde ≠ 0 (nombre d'écritures concernées ; un groupe doit toujours s'annuler)", "Bloquant",
         f'=COUNTIFS({fe("Solde du groupe")},">{EPS}")+COUNTIFS({fe("Solde du groupe")},"<-{EPS}")', 0, f"{FR}, colonne Solde du groupe"),
    ]
    for k, C in COTES.items():
        fac_ = '">0"' if C["desc"] else '"<0"'
        chk += [
            ("Lettrage", f"{C['titre']} : écritures {C['compte']} lettrées par le skill (nombre ; détail par règle : lire_verifications.py)", "Info",
             f'=COUNTIFS({fe("CompteNum")},"{C["compte"]}*",{fe("Confiance")},"<>")', None,
             f"{FR}, colonnes Lettrage retraité / Source du lettrage"),
            ("Lettrage", f"{C['titre']} : montant des factures ({C['factures'].lower()}s {C['compte']}) lettrées par le skill (k€)", "Info",
             f'=SUMIFS({fe("Solde")},{fe("CompteNum")},"{C["compte"]}*",{fe("Confiance")},"<>",'
             f'{fe("Solde")},{fac_})/{DV}', None, f"{FR}, colonne Source du lettrage"),
            ("Lettrage", f"{C['titre']} : écritures {C['compte']} lettrées dans le FEC mais dont le groupe ne fait pas 0 (contrepartie hors du FEC, "
                         f"en général réglées après la date d'analyse) : délettrées et restées ouvertes (montant net, k€)", "Info",
             f'=SUMIFS({fe("Solde")},{fe("CompteNum")},"{C["compte"]}*",{fe("Source du lettrage")},"FEC – *")/{DV}', None,
             f"{FR}, colonne Source du lettrage (« FEC – … ») ; lettrage d'origine : FECs"),
        ]
    V.append([None, cell(V, "Vérifications — balance âgée", F_V), None, None, None, None, None, None, cell(V, VERSION, F_IT)])
    V.append([])
    nlast = 5 + len(chk)
    V.append([])
    V.append([None, None, None, cell(V, f'=COUNTIFS($E$6:$E${nlast},"Alerte",$H$6:$H${nlast},"KO")&" alerte(s) à examiner"', F_B)])
    V.append([None] + [cell(V, x, F_W, fill=FILL_V) for x in ["N°", "Bloc", "Contrôle", "Niveau", "Résultat", "Seuil", "Statut", "Où regarder"]])
    for i, ck in enumerate(chk):
        bloc, crit, niv, res, seuil, ou = ck[:6]
        fmt = ck[6] if len(ck) > 6 else '#,##0.###'
        r = 6 + i
        stat = '="Info"' if niv == "Info" else (ck[7].format(r=r) if len(ck) > 7 else f'=IF(F{r}<=G{r},"OK","KO")')
        V.append([None, cell(V, f"V{i + 1:02d}"), cell(V, bloc), cell(V, crit, align=Alignment(wrap_text=True, vertical="center")), cell(V, niv),
                  cell(V, res, fmt=fmt), cell(V, seuil, fmt=fmt if fmt == DATE else None), cell(V, stat, F_B, align=Alignment(horizontal="center")), cell(V, ou)])
    # statut en couleur : KO rouge, OK vert (Info sans couleur)
    V.conditional_formatting.add(f"H6:H{nlast}", CellIsRule(operator="equal", formula=['"KO"'], fill=PatternFill("solid", fgColor="F8CBAD", bgColor="F8CBAD"),
                                                            font=Font(color="9C0006", bold=True)))
    V.conditional_formatting.add(f"H6:H{nlast}", CellIsRule(operator="equal", formula=['"OK"'], fill=PatternFill("solid", fgColor="C6EFCE", bgColor="C6EFCE"),
                                                            font=Font(color="006100", bold=True)))

    # ================================================================ FEC retraité : copie du FEC + lettrage retraité (seule source des formules)
    Fr = wb.create_sheet(FR); sheets[FR] = Fr
    Fr.freeze_panes = "A2"
    F_ADD = Font(name=SEG, size=9, bold=True, color="FFFFFF")
    Fr.append([cell(Fr, x, F_B) for x in h] + [cell(Fr, x, F_ADD, fill=FILL_V) for x in COL_RT])
    cS_, cLR = fcol["Solde"], fcol["Lettrage retraité"]
    for i, r in enumerate(rows):
        out_r = []
        for v in list(r) + [None] * (nh - len(r)):
            if isinstance(v, str) and v.startswith("="):
                c = WriteOnlyCell(Fr, value=v); c.data_type = "s"; out_r.append(c)
            else:
                out_r.append(v)
        code, src_, conf = let_rt[i]
        if code.startswith("="):
            c = WriteOnlyCell(Fr, value=code); c.data_type = "s"; code = c
        rr = i + 2
        out_r += [code or None, src_, conf,
                  cell(Fr, f'=SUMIFS(${cS_}$2:${cS_}${NF},${cLR}$2:${cLR}${NF},{cLR}{rr})', fmt="#,##0.00") if conf else None]
        Fr.append(out_r)

    # ================================================================ FECs : copie exacte de l'input
    Fs = wb.create_sheet("FECs"); sheets["FECs"] = Fs
    Fs.freeze_panes = "A2"
    Fs.append([cell(Fs, x, F_B) for x in h])
    for r in rows:                       # une valeur texte qui commence par « = » reste du texte (pas une formule)
        out_r = []
        for v in r:
            if isinstance(v, str) and v.startswith("="):
                c = WriteOnlyCell(Fs, value=v); c.data_type = "s"; out_r.append(c)
            else:
                out_r.append(v)
        Fs.append(out_r)

    order = ["Vérifications", COTES["CLT"]["feuille"], COTES["FRS"]["feuille"], bagref["CLT"]["nom"], bagref["FRS"]["nom"], FR, "FECs", "Paramètres"]
    wb._sheets = [sheets[s] for s in order]
    verrou = Path(a.sortie).with_name(f".~lock.{Path(a.sortie).name}#")   # verrou laissé par un recalcul interrompu : bloque LibreOffice
    if verrou.exists(): verrou.unlink()
    wb.save(a.sortie)
    print(f"Classeur écrit : {a.sortie}")
    print(f"  FEC : {src}, {len(rows)} lignes ({'k€' if a.fec_en_keur else '€'}) ; exercice analysé {exo} (début {debut:%d/%m/%Y}) ; date d'analyse {t:%d/%m/%Y}")
    for k, C in COTES.items():
        D = prep[k]
        if D["variantes"]:
            print(f"  {C['feuille']} : {len(D['variantes'])} tiers écrits de plusieurs façons, regroupés (ex. "
                  + " ; ".join(" / ".join(v) for v in list(D["variantes"].values())[:3]) + ")")
        print(f"  {C['bag']} : {len(D['cles_bag'])} tiers, {len(D['jours'])} jours ; {C['feuille']} : {len(D['cles_all'])} tiers ; "
              f"solde à la date d'analyse {sum(D['sol'].values()):,.1f} k€")
    for cpt in ("411", "401"):
        lr = [i for i in rouv if str(g(rows[i], "CompteNum")).startswith(cpt)]
        if lr:
            print(f"  Lettrage du FEC {cpt} : {len({(cle(rows[i]), g(rows[i], 'EcritureLet')) for i in lr})} groupes ne font pas 0 → {len(lr)} écritures délettrées "
                  f"({sum(num(g(rows[i], 'Solde')) for i in lr) / DIV:,.1f} k€ net), dont {sum(1 for i in lr if i in sk)} relettrées par le skill")
    for k, C in COTES.items():
        sg = 1 if C["desc"] else -1
        st = collections.defaultdict(lambda: [0, 0.0])
        for i, (code, src_, conf) in sk.items():
            if str(g(rows[i], "CompteNum")).startswith(C["compte"]):
                x = st[src_]; x[0] += 1
                if num(g(rows[i], "Solde")) * sg > 0: x[1] += num(g(rows[i], "Solde")) / DIV
        print(f"  Lettrage du skill {C['compte']} : {sum(x[0] for x in st.values())} écritures"
              + "".join(f" ; {r} {st[r][0]} ({st[r][1]:,.1f} k€ de factures)" for r in REGLES if r in st))
    if apres:
        print(f"  ⚠ {apres} écritures de l'exercice {exo} sont postérieures à la date d'analyse : exclues du BAG (contrôles V04 / V05 KO).")
    if numerique:
        print("  ⚠ CompteNum est numérique dans le FEC : le critère « 411* » des contrôles ne fonctionne que sur du texte — vérifier V01 / V02.")
    print("Recalculer : python /mnt/skills/public/xlsx/scripts/recalc.py <sortie.xlsx> 600")

if __name__ == "__main__":
    main()
