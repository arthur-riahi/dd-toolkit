#!/usr/bin/env python3
"""
Construit le classeur de dette de crédit-bail (format Exelmans) à partir de contrats.json
(vérifié au préalable par verifier_contrats.py).

Usage :
  python build_excel.py contrats.json sortie.xlsx [--cible "Projet X"] [--dates AAAA-MM-JJ ...]

Dates par défaut : 31/12 des 3 années passées et des 3 années à venir (année en cours comprise).
Formules écrites en syntaxe anglaise (format interne) ; Excel FR les affiche en français.
"""
import argparse
import json
from datetime import date, datetime

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter as L
from openpyxl.worksheet.datavalidation import DataValidation

TYPES = ["Crédit-bail", "LOA", "LLD", "Location financière", "Autre"]
PERIODICITES = ["Mensuel", "Trimestriel", "Semestriel", "Annuel"]

# ---- charte Exelmans : Segoe UI 9, texte noir, bandeau gris clair à titres verts, total vert
VERT, GRIS = "68A77C", "F2F2F2"
FT = "Segoe UI"
F_TXT = Font(name=FT, size=9, color="000000")
F_HEAD = Font(name=FT, size=9, bold=True, color=VERT)
F_TOT = Font(name=FT, size=9, bold=True, color="FFFFFF")
F_NOTE = Font(name=FT, size=8, italic=True, color="000000")
FILL_HEAD = PatternFill("solid", fgColor=GRIS)
FILL_TOT = PatternFill("solid", fgColor=VERT)
NUM = '_(* #,##0_);_(* \\(#,##0\\);_(* "-"_);_(@_)'
NUM1 = '_(* #,##0.0_);_(* \\(#,##0.0\\);_(* "-"_);_(@_)'
MOIS = '[$-40C]mmm\\-yy;@'
JOUR = 'dd/mm/yyyy'


def d(v):
    if v in (None, ""):
        return None
    if isinstance(v, (date, datetime)):
        return v
    for f in ("%Y-%m-%d", "%d/%m/%Y"):
        try:
            return datetime.strptime(str(v)[:10], f).date()
        except ValueError:
            pass
    return str(v)


def put(ws, r, c, v, font=F_TXT, fmt=None, fill=None, align=None):
    cell = ws.cell(r, c, v)
    cell.font = font
    if fmt:
        cell.number_format = fmt
    if fill:
        cell.fill = fill
    if align:
        cell.alignment = align
    return cell


def bandeau(ws, r, c1, c2, sauf=()):
    for c in range(c1, c2 + 1):
        if c not in sauf:
            ws.cell(r, c).fill = FILL_HEAD
            ws.cell(r, c).font = F_HEAD


def build(contrats, out, dates, cible, decisions=()):
    wb = Workbook()
    ws = wb.active
    ws.title = "Dette de crédit-bail"
    ws.sheet_view.showGridLines = False

    # ---------------- plan des colonnes (A = marge)
    cols = [  # clé, en-tête, format, largeur
        ("entite_preneuse", "Entité preneuse", None, 24),
        ("immatriculation", "Immatriculation", None, 12),
        ("marque", "Marque", None, 11),
        ("modele", "Modèle", None, 20),
        ("type_contrat", "Type de contrat", None, 11),
        ("bailleur", "Bailleur", None, 22),
        ("numero_contrat", "N° de contrat", None, 13),
        ("valeur_initiale_ht", "Montant initial HT (hors assurance et intérêts)", NUM, 12),
        ("loyer_ht", "Loyer HT (par échéance)", NUM, 10),
        ("periodicite", "Périodicité", None, 10),
        ("_lm", "Loyer mensuel HT", NUM, 10),
        ("_lt", "Loyer total HT (mensuel × durée)", NUM, 11),
        ("valeur_residuelle_ht", "Valeur résiduelle / option d'achat HT (0 si LLD)", NUM, 12),
        ("duree_mois", "Durée (mois)", NUM, 8),
        ("date_debut", "Date de début", JOUR, 10),
        ("_fin", "Date de fin", JOUR, 10),
    ]
    col = {}
    c = 2
    for k, *_ in cols:
        col[k] = c
        c += 1
    sp1 = c; c += 1
    crd = list(range(c, c + len(dates))); c += len(dates)
    sp2 = c; c += 1
    annexes = [
        ("fichier_source", "Fichier source", None, 34),
        ("premier_loyer_majore_ht", "1er loyer majoré HT", NUM, 10),
        ("date_fin_contractuelle", "Date de fin contractuelle", JOUR, 11),
        ("loyer_ttc", "Loyer TTC", NUM, 9),
        ("prestations_incluses", "Prestations incluses", None, 18),
        ("avenant", "Avenant", None, 16),
        ("siren", "SIREN preneur", None, 11),
        ("statut_verification", "Vérification (double lecture)", None, 12),
        ("_ctrl", "Contrôles automatiques", None, 40),
        ("_notes", "Points d'attention", None, 60),
    ]
    for k, *_ in annexes:
        col[k] = c
        c += 1
    last = c - 1
    Lc = {k: L(v) for k, v in col.items()}

    n = len(contrats)
    RH = 4                       # ligne d'en-tête (dates de clôture en clair : utilisées par les formules)
    r0, r1 = RH + 1, RH + max(n, 1)
    rt = r1 + 1

    # ---------------- titres et en-têtes
    for r in (2, 3, RH):
        bandeau(ws, r, 2, sp2 - 1, sauf=(sp1,))
        bandeau(ws, r, sp2 + 1, last)
    put(ws, 2, 2, cible or "Projet", F_HEAD, fill=FILL_HEAD)
    put(ws, 3, 2, "Dette de crédit-bail", F_HEAD, fill=FILL_HEAD)
    put(ws, 3, crd[0], "Capital restant dû, incluant option d'achat (en K€)", F_HEAD, fill=FILL_HEAD,
        align=Alignment(horizontal="centerContinuous"))
    for j in crd[1:]:
        ws.cell(3, j).alignment = Alignment(horizontal="centerContinuous")
    put(ws, 3, sp2 + 1, "Traçabilité et contrôles", F_HEAD, fill=FILL_HEAD)
    wrap_c = Alignment(horizontal="center", vertical="bottom", wrap_text=True)
    wrap_l = Alignment(horizontal="left", vertical="bottom", wrap_text=True)
    for k, h, *_ in cols + annexes:
        put(ws, RH, col[k], h, F_HEAD, fill=FILL_HEAD,
            align=wrap_l if k in ("entite_preneuse", "fichier_source", "_ctrl", "_notes") else wrap_c)
    for j, dt in zip(crd, dates):
        put(ws, RH, j, dt, F_HEAD, MOIS, FILL_HEAD, Alignment(horizontal="center", vertical="bottom"))
    ws.row_dimensions[RH].height = 48

    # ---------------- données
    right = Alignment(horizontal="right")
    for i, ct in enumerate(contrats):
        r = r0 + i
        for k, _, fmt, _w in cols + annexes:
            if k.startswith("_") or k == "statut_verification":
                continue
            v = ct.get(k)
            if k in ("date_debut", "date_fin_contractuelle"):
                v = d(v)
            put(ws, r, col[k], v, fmt=fmt)
        put(ws, r, col["statut_verification"], ct.get("statut_verification", "Non vérifié"))
        notes = [f"{k} à confirmer : {d.get('motif')}" + (f" (lu : {d['valeur_lue']})" if d.get("valeur_lue") not in (None, "") else "")
                 for k, d in (ct.get("a_confirmer") or {}).items()]
        notes += list(ct.get("alertes") or [])
        notes += list(ct.get("decisions") or [])
        put(ws, r, col["_notes"], " ; ".join(notes) or None)

        E, F, G, H, I = (f"${Lc[k]}{r}" for k in ("date_debut", "duree_mois", "loyer_ht", "periodicite",
                                                    "valeur_residuelle_ht"))
        LM, LT, FIN = f"${Lc['_lm']}{r}", f"${Lc['_lt']}{r}", f"${Lc['_fin']}{r}"
        put(ws, r, col["_lm"], f'=IF({H}="Mensuel",{G},IF({H}="Trimestriel",{G}/3,IF({H}="Semestriel",{G}/6,'
                               f'IF({H}="Annuel",{G}/12,"n.d."))))', fmt=NUM)
        put(ws, r, col["_lt"], f'=IFERROR({LM}*{F},"n.d.")', fmt=NUM)
        put(ws, r, col["_fin"], f'=IF(COUNT({E},{F})<2,"n.d.",EDATE({E},{F}))', fmt=JOUR, align=right)
        for j in crd:
            D = f"{L(j)}${RH}"
            payes = f'(DATEDIF({E},{D},"m")+1)'
            put(ws, r, j,
                f'=IF(COUNT({E},{F},{G},{I})<4,"n.d.",IFERROR(IF({D}<{E},0,IF({payes}>{F},0,'
                f'-({LT}-{LM}*{payes}+{I})/1000)),"n.d."))', fmt=NUM, align=right)
        IM, VI, DFC = (f"${Lc[k]}{r}" for k in ("immatriculation", "valeur_initiale_ht", "date_fin_contractuelle"))
        PLM = f"${Lc['premier_loyer_majore_ht']}{r}"
        rng_im = f"${Lc['immatriculation']}${r0}:${Lc['immatriculation']}${r1}"
        indis = ",".join(f"${Lc[k]}{r}" for k in ("entite_preneuse", "type_contrat", "bailleur", "loyer_ht",
                                                  "periodicite", "valeur_residuelle_ht", "duree_mois", "date_debut",
                                                  "fichier_source"))
        put(ws, r, col["_ctrl"],
            f'=TRIM(IF(COUNTA({indis})<9,"Champ indispensable manquant. ","")'
            f'&IF(AND({IM}<>"",COUNTIF({rng_im},{IM})>1),"Immatriculation en doublon. ","")'
            f'&IF(AND(ISNUMBER({VI}),ISNUMBER({LT})),IF({VI}>{LT}+N({PLM})+{I}+1,"Montant initial > loyers + VR. ",""),"")'
            f'&IF(AND(ISNUMBER({DFC}),ISNUMBER({FIN})),IF(ABS({DFC}-{FIN})>45,"Date de fin contractuelle ≠ début + durée. ",""),""))')

    # ---------------- total et source
    for cc in list(range(2, sp1)) + crd:
        ws.cell(rt, cc).fill = FILL_TOT
        ws.cell(rt, cc).font = F_TOT
    put(ws, rt, 2, "Total dette de crédit-bail (capital restant dû, incluant option d'achat)", F_TOT, fill=FILL_TOT)
    for j in crd:
        put(ws, rt, j, f"=SUM({L(j)}{r0}:{L(j)}{r1})", F_TOT, NUM, FILL_TOT, right)
    put(ws, rt + 1, 2, "Source : contrats de financement transmis par le management ; analyse Exelmans.", F_TXT)
    if decisions:
        rd = rt + 3
        bandeau(ws, rd, 2, sp1 - 1)
        put(ws, rd, 2, "Décisions de l'analyse (valables pour tout le dossier)", F_HEAD, fill=FILL_HEAD)
        for k, x in enumerate(decisions, start=1):
            put(ws, rd + k, 2, f"• {x}")

    dv_t = DataValidation(type="list", formula1='"' + ",".join(TYPES) + '"', allow_blank=True)
    dv_p = DataValidation(type="list", formula1='"' + ",".join(PERIODICITES) + '"', allow_blank=True)
    ws.add_data_validation(dv_t)
    ws.add_data_validation(dv_p)
    dv_t.add(f"{Lc['type_contrat']}{r0}:{Lc['type_contrat']}{r1}")
    dv_p.add(f"{Lc['periodicite']}{r0}:{Lc['periodicite']}{r1}")

    ws.column_dimensions["A"].width = 2
    for k, _, _, w in cols + annexes:
        ws.column_dimensions[Lc[k]].width = w
    for j in crd:
        ws.column_dimensions[L(j)].width = 9
    ws.column_dimensions[L(sp1)].width = 1.7
    ws.column_dimensions[L(sp2)].width = 1.7
    ws.freeze_panes = ws.cell(r0, 3)

    # ---------------- Synthèse
    sy = wb.create_sheet("Synthèse")
    sy.sheet_view.showGridLines = False
    nb = len(dates)
    for r in (2, 3, 4):
        bandeau(sy, r, 2, 3 + nb)
    put(sy, 2, 2, cible or "Projet", F_HEAD, fill=FILL_HEAD)
    put(sy, 3, 2, "Capital restant dû, incluant option d'achat (en K€), par type de contrat", F_HEAD, fill=FILL_HEAD)
    put(sy, 4, 2, "Type de contrat", F_HEAD, fill=FILL_HEAD)
    put(sy, 4, 3, "Nb contrats", F_HEAD, fill=FILL_HEAD, align=Alignment(horizontal="center"))
    src = "'Dette de crédit-bail'!"
    for k, j in enumerate(crd):
        put(sy, 4, 4 + k, f"={src}{L(j)}${RH}", F_HEAD, MOIS, FILL_HEAD, Alignment(horizontal="center"))
    tcol = f"{src}${Lc['type_contrat']}${r0}:${Lc['type_contrat']}${r1}"
    lignes_types = [(t, "$B{r}") for t in TYPES] + [("Type à confirmer", '""')]
    for i, (t, crit) in enumerate(lignes_types):
        r = 5 + i
        cr = crit.format(r=r)
        put(sy, r, 2, t)
        put(sy, r, 3, f"=COUNTIF({tcol},{cr})", fmt=NUM, align=right)
        for k, j in enumerate(crd):
            put(sy, r, 4 + k, f"=SUMIF({tcol},{cr},{src}{L(j)}${r0}:{L(j)}${r1})", fmt=NUM, align=right)
    rs = 5 + len(lignes_types)
    for cc in range(2, 4 + nb):
        sy.cell(rs, cc).fill, sy.cell(rs, cc).font = FILL_TOT, F_TOT
    put(sy, rs, 2, "Total", F_TOT, fill=FILL_TOT)
    for k in range(nb + 1):
        cl = L(3 + k)
        put(sy, rs, 3 + k, f"=SUM({cl}5:{cl}{rs - 1})", F_TOT, NUM, FILL_TOT, right)
    put(sy, rs + 1, 2, "Écart avec l'onglet principal (doit être nul)", F_NOTE)
    for k, j in enumerate(crd):
        put(sy, rs + 1, 4 + k, f"={L(4 + k)}{rs}-{src}{L(j)}{rt}", F_NOTE, NUM1, align=right)
    sy.column_dimensions["A"].width = 2
    sy.column_dimensions["B"].width = 44
    for k in range(nb + 1):
        sy.column_dimensions[L(3 + k)].width = 10

    # ---------------- Méthode
    me = wb.create_sheet("Méthode")
    me.sheet_view.showGridLines = False
    bandeau(me, 2, 2, 2)
    put(me, 2, 2, "Méthode", F_HEAD, fill=FILL_HEAD)
    lignes = [
        "Une ligne = un contrat = un PDF transmis par le management.",
        "Loyer mensuel HT = loyer par échéance / 1, 3, 6 ou 12 selon la périodicité.",
        "Loyer total HT = loyer mensuel HT × durée (mois). Date de fin = date de début + durée.",
        "Capital restant dû, incluant option d'achat = −(loyer total − loyer mensuel × loyers payés + valeur résiduelle) / 1 000.",
        "Loyers payés = nombre de mois entiers entre la date de début et la date de clôture + 1 (loyers terme à échoir).",
        "Le restant dû est nul avant la date de début et une fois tous les loyers payés (option d'achat levée).",
        "Montants nominaux, non actualisés, HT, en K€ ; la dette est présentée en négatif.",
        "Le montant initial (hors assurance et intérêts) est une information : il n'entre pas dans le calcul.",
        "Dates de clôture : 31/12 des 3 années passées et des 3 années à venir. Pour ajouter une date (ex. 30/06),",
        "insérer une colonne dans le bloc restant dû, saisir la date dans l'en-tête et recopier la formule voisine.",
        "« n.d. » : un champ indispensable manque ; voir les colonnes « Vérification » et « Points d'attention ».",
        "Chaque valeur est lue deux fois de façon indépendante (l'assistant, et un script qui lit libellés et échéancier).",
        "« Certain » : les deux lectures concordent, ou l'utilisateur a validé. Sinon la case reste vide (« À confirmer »)",
        "  et le motif figure en « Points d'attention » : aucune valeur non certaine n'est reprise dans le calcul.",
    ]
    for i, t in enumerate(lignes, start=4):
        put(me, i, 2, t)
    me.column_dimensions["A"].width = 2
    me.column_dimensions["B"].width = 120

    wb.save(out)
    return {"contrats": n, "dates": [str(x) for x in dates]}


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("contrats_json")
    ap.add_argument("sortie_xlsx")
    ap.add_argument("--cible", default="")
    ap.add_argument("--dates", nargs="+")
    a = ap.parse_args()
    contrats = json.load(open(a.contrats_json, encoding="utf-8"))
    from pathlib import Path
    dp = Path(a.contrats_json).with_name("decisions.json")
    decisions = json.loads(dp.read_text(encoding="utf-8")) if dp.exists() else []
    if isinstance(contrats, dict):
        contrats = [contrats]
    if a.dates:
        dates = sorted(datetime.strptime(x, "%Y-%m-%d").date() for x in a.dates)
    else:
        y = date.today().year
        dates = [date(k, 12, 31) for k in range(y - 3, y + 3)]
    print(json.dumps(build(contrats, a.sortie_xlsx, dates, a.cible, decisions), ensure_ascii=False))


if __name__ == "__main__":
    main()
