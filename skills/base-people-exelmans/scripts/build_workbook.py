"""Étape 5 — Génère le classeur (v13).

Usage : python build_workbook.py config.json <dossier_extraction> <sortie.xlsx>

Architecture v13 (classeur allégé) :
- Paie brute / Registre brut / [Contrats brut] : copie exacte des documents reçus ; à droite, les colonnes que le skill
  ÉCRIT EN VALEURS (exercice, indicateur, signe, nom normalisé, clés, type de contrat, clé poste) — plus de recherche
  dans Paramètres ;
- Données compilées : une ligne par société × matricule × exercice. Le skill écrit en valeurs la clé, le N° d'exercice, le
  poste à la clôture (date d'entrée du registre la plus récente ≤ fin de l'exercice) et la Clé Base people ; les montants sont
  des SOMME.SI.ENS sur la paie, les dates sont celles de la paie (vides sinon : alerte), les infos du registre des INDEX ;
- Base people (ajouter_base_people.py) : tous les calculs, sans prorata ;
- Paramètres : Réglages, Sociétés, Exercices, Période couverte, Taux de change ;
- Vérifications : la liste des contrôles OK / KO (un seul tableau de détail, replié : les totaux imprimés).
"""
import json, sys, unicodedata, datetime as dt
from pathlib import Path
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter as L
from openpyxl.formatting.rule import FormulaRule
from openpyxl.workbook.defined_name import DefinedName
from common import DICO, norm, classer

VERSION = "Skill base-people-exelmans v13 (29/10/2026)"
VERT = "5E9E6A"; BLEU = "0000FF"
F_HDR = Font(name="Segoe UI", size=9, bold=True, color="FFFFFF"); FILL_HDR = PatternFill("solid", fgColor=VERT)
F_STD = Font(name="Segoe UI", size=9); F_IN = Font(name="Segoe UI", size=9, color=BLEU)
F_TIT = Font(name="Segoe UI", size=9, bold=True, color=VERT); F_SEC = F_TIT
F_EXP = Font(name="Segoe UI", size=9, italic=True, color="595959")
FILL_IN = PatternFill("solid", fgColor="FFF2CC"); FILL_KEY = PatternFill("solid", fgColor="EDEDED")
DATE = "DD/MM/YYYY"; NUM = '#,##0.00;-#,##0.00;"-"'; PCT = "0%"
NP_ = "(poste non renseigné)"

def d(x):
    if x in (None, ""):
        return None
    return dt.datetime.fromisoformat(x) if isinstance(x, str) else x

def entete(ws, row, col, titres, largeurs=None, fill=FILL_HDR):
    for j, t in enumerate(titres):
        c = ws.cell(row, col + j, t); c.font = F_HDR; c.fill = fill
        c.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
        if largeurs:
            ws.column_dimensions[L(col + j)].width = largeurs[j]
    ws.row_dimensions[row].height = 30

def SMAX(*a): return "_xlfn.MAXIFS(" + ",".join(a) + ")"
def SMIN(*a): return "_xlfn.MINIFS(" + ",".join(a) + ")"

ACCENTS = [("É","E"),("È","E"),("Ê","E"),("Ë","E"),("À","A"),("Â","A"),("Ä","A"),("Ç","C"),("Î","I"),("Ï","I"),("Ô","O"),("Ö","O"),
           ("Ù","U"),("Û","U"),("Ü","U"),("Ÿ","Y"),("Œ","OE"),("Æ","AE"),("-"," "),("'"," "),("’"," "),("."," "),(","," ")]

def nom_norm(s):
    """Nom normalisé : majuscules, sans accents ni ponctuation, mention « NÉE … » retirée (clé de rapprochement paie / registre)."""
    s = str(s or "").upper()
    for a, b in ACCENTS:
        s = s.replace(a, b)
    s = unicodedata.normalize("NFKD", s).encode("ascii", "ignore").decode()
    s = " ".join(s.split())
    i = (s + " ").find(" NEE ")
    return s[:i].strip() if i >= 0 else s

def serie(x):
    """Date -> numéro de série Excel (clé personne = nom normalisé | date de naissance)."""
    return (x.date() - dt.date(1899, 12, 30)).days if isinstance(x, dt.datetime) else (x - dt.date(1899, 12, 30)).days

def nom_def(wb, nom, ref):
    wb.defined_names[nom] = DefinedName(nom, attr_text=ref)

def main(cfg_path, ext_dir, out):
    cfg = json.loads(Path(cfg_path).read_text(encoding="utf-8")); P = cfg["parametres"]
    ext = Path(ext_dir)
    paie = json.loads((ext / "paie_brute.json").read_text(encoding="utf-8"))
    reg = json.loads((ext / "registre_brut.json").read_text(encoding="utf-8"))
    tot = json.loads((ext / "totaux_documents.json").read_text(encoding="utf-8"))
    cb_path = ext / "contrats_brut.json"
    ctrs = json.loads(cb_path.read_text(encoding="utf-8")) if cb_path.exists() else []
    cpt = json.loads((ext / "comptages_registres.json").read_text(encoding="utf-8"))
    wb = Workbook(); wb.remove(wb.active)
    from openpyxl.utils.indexed_list import IndexedList
    wb._fonts = IndexedList([Font(name="Segoe UI", size=9)])   # police par défaut Exelmans : Segoe UI 9
    S = P.get("seuils", {})
    exos = P["exercices"]; nx = len(exos)

    # ================================================================ PARAMÈTRES (tables les unes sous les autres, chacune expliquée)
    W = wb.create_sheet("Paramètres"); W.sheet_view.showGridLines = False
    W["B1"] = f"Paramètres — {cfg.get('dossier','')}"; W["B1"].font = F_TIT
    W["B2"] = ("Cellules bleues sur fond jaune : valeurs à vérifier ou corriger par l'analyste. Une modification ici se répercute toute seule "
               "dans tout le classeur. Chaque tableau dit à quoi il sert et où il est utilisé.")
    W["B2"].font = F_EXP; W["B2"].alignment = Alignment(wrap_text=True, vertical="top"); W.merge_cells("B2:H2"); W.row_dimensions[2].height = 24
    for col, w in zip("ABCDEFGH", (2, 34, 16, 14, 14, 12, 10, 12)):
        W.column_dimensions[col].width = w
    R = {}
    pos = [4]
    def table(titre, explication, entetes, lignes, spare=30, larg=None):
        """Écrit un tableau à partir de la ligne courante ; renvoie (première ligne de données, dernière ligne réservée)."""
        r = pos[0]
        W.cell(r, 2, titre).font = F_TIT
        x = W.cell(r + 1, 2, explication); x.font = F_EXP; x.alignment = Alignment(wrap_text=True, vertical="top")
        W.merge_cells(start_row=r + 1, start_column=2, end_row=r + 1, end_column=8)
        W.row_dimensions[r + 1].height = 12 * (1 + len(explication) // 140)
        entete(W, r + 2, 2, entetes)
        r0 = r + 3
        for i, ln in enumerate(lignes):
            for j, v in enumerate(ln):
                c = W.cell(r0 + i, 2 + j, v); c.font = F_STD
                if isinstance(v, str) and v.startswith("="):
                    continue
                c.font = F_IN; c.fill = FILL_IN
                if isinstance(v, dt.datetime): c.number_format = DATE
        r1 = r0 + len(lignes) - 1 + spare
        pos[0] = r1 + 3
        return r0, r1
    rg = lambda col, r0, r1: f"Paramètres!${col}${r0}:${col}${r1}"
    # 1. Réglages
    reglages = [
        ("Base ETP en heures (par an)", P.get("base_horaire_annuelle", 1820), "base_h",
         "Nombre d'heures d'un temps plein sur un an. Base people, bloc ETP : ETP = heures de la ligne / (cette base × mois couverts / 12), quand le livre de paie est en heures."),
        ("Base ETP en jours (par an)", P.get("base_jours_annuelle", 220), "base_j",
         "Nombre de jours d'un temps plein sur un an. Base people, bloc ETP : ETP = jours de la ligne / (cette base × mois couverts / 12), quand le livre de paie est en jours."),
        ("Devise de reporting", P.get("devise_reporting", "EUR"), "dev_rep",
         "Devise de présentation. Base people : les montants d'une société payée dans une autre devise sont divisés par le taux du tableau Taux de change."),
        ("Brut / ETP annualisé minimum (devise)", S.get("brut_etp_min", 15000), "coh_min",
         "Vérifications (cohérence) et Base people (cellule rouge) : un brut / ETP annualisé sous ce seuil est signalé (temps partiel mal saisi, prime seule…)."),
        ("Brut / ETP annualisé maximum (devise)", S.get("brut_etp_max", 200000), "coh_max",
         "Vérifications (cohérence) et Base people (cellule rouge) : un brut / ETP annualisé au-dessus de ce seuil est signalé (indemnité de départ, prime exceptionnelle…)."),
        ("Taux de charges minimum", S.get("taux_charges_min", 0.10), "tx_min",
         "Vérifications : signale les salariés dont charges patronales / brut est sous ce taux (hors stagiaires et apprentis)."),
        ("Taux de charges maximum", S.get("taux_charges_max", 0.50), "tx_max",
         "Vérifications : signale les salariés dont charges patronales / brut dépasse ce taux."),
        ("Part maximum de salariés non trouvés au registre", S.get("non_trouves_max", 0.05), "nt_max",
         "Vérifications : alerte si une part plus grande des lignes de paie ne retrouve pas le salarié dans le registre du personnel."),
        ("Tolérance sur les totaux imprimés (devise)", S.get("tolerance_totaux", 0.01), "tol",
         "Vérifications : écart toléré entre le total imprimé sur un document de paie et la somme des lignes extraites."),
    ]
    r0, r1 = table("Réglages", "Une ligne par réglage : valeur à droite, puis à quoi il sert et dans quel onglet.",
                   ["Réglage", "Valeur", "À quoi il sert"], [[a, b] for a, b, _, _ in reglages], spare=0)
    for i, (a, b, k, e) in enumerate(reglages):
        R[k] = f"Paramètres!$C${r0 + i}"
        x = W.cell(r0 + i, 4, e); x.font = F_STD; x.alignment = Alignment(wrap_text=True, vertical="center")
        W.merge_cells(start_row=r0 + i, start_column=4, end_row=r0 + i, end_column=8)
        W.row_dimensions[r0 + i].height = 12 * (1 + len(e) // 70)
        W.cell(r0 + i, 2).alignment = W.cell(r0 + i, 3).alignment = Alignment(vertical="center")
        if k in ("tx_min", "tx_max", "nt_max"): W.cell(r0 + i, 3).number_format = PCT
    W.merge_cells(start_row=r0 - 1, start_column=4, end_row=r0 - 1, end_column=8)
    # 2. Entités
    r0, r1 = table("Sociétés", "Code de chaque société du périmètre, sa raison sociale (titres des tableaux) et la devise de sa paie "
                   "(Base people : conversion en devise de reporting).",
                   ["Code", "Raison sociale", "Devise"], [[e["code"], e.get("raison_sociale"), e.get("devise", "EUR")] for e in P["entites"]], spare=3)
    R.update(ent_code=rg("B", r0, r1), ent_nom=rg("C", r0, r1), ent_dev=rg("D", r0, r1), ent_tab=f"Paramètres!$B${r0}:$D${r1}")
    nom_def(wb, "Ent_Code", R["ent_code"]); nom_def(wb, "Ent_Nom", R["ent_nom"])
    # 3. Exercices
    smic = {int(s["annee"]): s["taux"] for s in P.get("smic_horaire", [])}
    lex = []
    for i, e in enumerate(exos):
        an = int(e["fin"][:4]); lex.append([e["libelle"], d(e["debut"]), d(e["fin"]), smic.get(an, smic.get(an - 1))])
    r0, r1 = table("Exercices (périodes financières)", "Libellé, début et fin de chaque exercice ; chaque ligne de paie est rattachée à l'exercice "
                   "qui contient sa période (Paie brute, colonne Exercice). SMIC horaire : Vérifications, contrôle des salaires sous le SMIC.",
                   ["Exercice", "Début", "Fin", "SMIC horaire brut"], lex, spare=2)
    R.update(ex_lib=rg("B", r0, r1), ex_deb=rg("C", r0, r1), ex_fin=rg("D", r0, r1), ex_smic=rg("E", r0, r1))
    ex_row = {e["libelle"]: r0 + i for i, e in enumerate(exos)}
    # 4. Couverture par société × exercice
    cv_cfg = P.get("couverture", {}); perim = P.get("perimetre")
    lc = []
    for e in P["entites"]:
        for x in exos:
            k = f'{e["code"]}|{x["libelle"]}'; c = cv_cfg.get(k, {})
            att = c.get("attendu", (k in perim) if perim is not None else True)
            lc.append([e["code"], x["libelle"], d(c.get("debut", x["debut"])), d(c.get("fin", x["fin"])), None, "Oui" if att else "Non", None])
    r0, r1 = table("Période couverte par société et par exercice",
                   "Mois réellement couverts par les données (ex. 6 mois sur 12). Base people : annualisation du brut / ETP et calcul de l'ETP "
                   "(× mois / 12) ; bloc Turnover : début et fin des données. Attendu = Non : société × exercice hors périmètre (pas d'alerte).",
                   ["Société", "Exercice", "Début couvert", "Fin couverte", "Mois", "Attendu", "Clé"], lc, spare=0)
    for i in range(r0, r1 + 1):
        W.cell(i, 6, f'=IF(B{i}="","",ROUND((E{i}-D{i}+1)/365.25*12,0))').font = F_STD
        W.cell(i, 8, f'=IF(B{i}="","",B{i}&"|"&C{i})').font = F_STD; W.cell(i, 8).fill = FILL_KEY
        for c in (4, 5): W.cell(i, c).number_format = DATE
    R.update(cv_ent=rg("B", r0, r1), cv_ex=rg("C", r0, r1), cv_deb=rg("D", r0, r1), cv_fin=rg("E", r0, r1), cv_mois=rg("F", r0, r1),
             cv_att=rg("G", r0, r1), cv_cle=rg("H", r0, r1))
    for k, nm in (("cv_cle", "Couv_Cle"), ("cv_ex", "Couv_Exercice"), ("cv_mois", "Couv_Mois"), ("cv_att", "Couv_Attendu"),
                  ("cv_deb", "Couv_Debut"), ("cv_fin", "Couv_Fin")):
        nom_def(wb, nm, R[k])
    # 5. Taux de change
    tc = [[t["devise"], t["exercice"], t["taux"], t.get("nature", "À préciser"), None] for t in P.get("taux_change", [])]
    r0, r1 = table("Taux de change (1 unité de devise de reporting = x devise)",
                   "Base people : brut et charges d'une société dont la devise n'est pas la devise de reporting sont divisés par le taux de son exercice. "
                   "Nature : Moyen (recommandé), Spot ou Clôture.",
                   ["Devise", "Exercice", "Taux", "Nature", "Clé"], tc, spare=5)
    for i in range(r0, r1 + 1):
        W.cell(i, 6, f'=IF(B{i}="","",B{i}&"|"&C{i})').font = F_STD; W.cell(i, 6).fill = FILL_KEY
    R.update(tc_taux=rg("D", r0, r1), tc_cle=rg("F", r0, r1), tc_nat=rg("E", r0, r1))
    # ---------------------------------------------------------------- classements faits par le skill (écrits en valeurs, plus de table dans Paramètres)
    forc = {norm(k): v for k, v in P.get("classement_rubriques", {}).items()}
    forc_ent = {(k.split("|", 1)[0], norm(k.split("|", 1)[1])): v for k, v in P.get("classement_rubriques_par_entite", {}).items()}
    signes = {norm(k): v for k, v in P.get("signes_rubriques", {}).items()}
    def indicateur(ent_, rub):
        return (forc_ent.get((ent_, norm(rub))) or forc.get(norm(rub)) or classer(rub, DICO["rubriques"])
                or P.get("classement_par_defaut") or "À classer")
    fc = {norm(k): v for k, v in P.get("classement_contrats", {}).items()}
    def cl_contrat(s):
        if s in (None, ""): return ""
        if norm(s) in fc: return fc[norm(s)]
        n = " " + norm(s) + " "
        for cat, libs in [("Stage", DICO["contrats"]["Stage"]), ("Apprentissage", DICO["contrats"]["Apprentissage"]), ("Extra", DICO["contrats"]["Extra"]),
                          ("CDD", DICO["contrats"]["CDD"] + ["CONTRAT A DUREE DETERMINEE"]), ("CDI", DICO["contrats"]["CDI"])]:
            if any(" " + norm(x) + " " in n for x in libs): return cat
        return "À classer"
    # société de chaque registre (ou établissement) : lue dans config.json (fichiers → entite / etablissements)
    fich = {f["fichier"]: f for f in cfg["fichiers"]}
    def societe(fichier, etab=None):
        f = fich.get(fichier, {})
        if f.get("etablissements") and etab not in (None, "") and etab in f["etablissements"]:
            return f["etablissements"][etab]
        return f.get("entite") or "À affecter"
    W.column_dimensions["B"].width = 40
    W.freeze_panes = "A4"
    exo_ord = sorted(exos, key=lambda e: e["debut"])
    n_exo = {e["libelle"]: i + 1 for i, e in enumerate(exo_ord)}
    def exercice_de(deb_, fin_):
        return next((e["libelle"] for e in exos if e["debut"][:10] <= str(deb_)[:10] and str(fin_)[:10] <= e["fin"][:10]), "À vérifier")
    def debut_exercice(soc, exl):
        e = next((x for x in exos if x["libelle"] == exl), None)
        if e is None: return None
        return d(cv_cfg.get(f"{soc}|{exl}", {}).get("debut", e["debut"]))
    def fin_exercice(soc, exl):
        e = next((x for x in exos if x["libelle"] == exl), None)
        if e is None: return None
        return d(cv_cfg.get(f"{soc}|{exl}", {}).get("fin", e["fin"]))

    # ================================================================ PAIE BRUTE : copie du document + colonnes écrites par le skill (valeurs)
    PB = wb.create_sheet("Paie brute")
    praw = ["Fichier source", "Emplacement", "Type de document", "Société", "Période début", "Période fin", "Matricule", "Salarié",
            "Date début contrat", "Date fin contrat", "Code rubrique", "Libellé rubrique", "Montant", "Devise", "Statut extraction"]
    pkey = ["Exercice", "Rubrique (clé)", "Indicateur", "Signe", "Clé salarié × exercice", "Nom normalisé", "Clé matricule", "Clé nom"]
    entete(PB, 1, 1, praw, [30, 10, 14, 7, 11, 11, 12, 28, 11, 11, 9, 28, 12, 6, 12])
    entete(PB, 1, len(praw) + 1, pkey, [9, 24, 16, 6, 24, 24, 18, 30], fill=PatternFill("solid", fgColor="808080"))
    n = len(paie); NP = max(n + 1, 2)
    pb_info = {}                      # clé salarié × exercice → (nom normalisé, clé nom) de la PREMIÈRE ligne de paie (comme EQUIV)
    for i, p in enumerate(paie):
        r = i + 2
        mat = str(p["matricule"]).strip() if p["matricule"] not in (None, "") else ""
        rub = p["code_rubrique"] if p["code_rubrique"] not in (None, "") else p["libelle_rubrique"]
        exl = exercice_de(p["periode_debut"], p["periode_fin"])
        nn_ = nom_norm(p["salarie"])
        cle = f'{p["entite"]}|{mat}|{exl}'
        pb_info.setdefault(cle, (nn_, f'{p["entite"]}|{nn_}'))
        vals = [p["fichier"], p["emplacement"], p["type_document"], p["entite"], d(p["periode_debut"]), d(p["periode_fin"]), p["matricule"], p["salarie"],
                d(p["date_debut_contrat"]), d(p["date_fin_contrat"]), p["code_rubrique"], p["libelle_rubrique"], p["montant"], p["devise"], p.get("statut_extraction"),
                exl, rub, indicateur(p["entite"], rub), signes.get(norm(rub), 1), cle, nn_, f'{p["entite"]}|{mat}' if mat else None, f'{p["entite"]}|{nn_}']
        for j, v in enumerate(vals, 1):
            if v is not None: PB.cell(r, j, v)
        for c in (5, 6, 9, 10): PB.cell(r, c).number_format = DATE
        PB.cell(r, 7).number_format = "@"
    PB.freeze_panes = "A2"; PB.auto_filter.ref = f"A1:W{NP}"
    pb = lambda c: f"'Paie brute'!${c}$2:${c}${NP}"

    # ================================================================ REGISTRE BRUT : copie du document + colonnes écrites par le skill (valeurs)
    RB = wb.create_sheet("Registre brut")
    clients = []
    for x in reg:
        for k in x["clients"]:
            if k not in clients: clients.append(k)
    rraw = ["Fichier source", "Emplacement", "Type de registre", "Établissement", "Matricule", "Salarié", "Date entrée", "Date sortie", "Emploi",
            "Contrat (libellé)", "Statut (libellé)", "Temps de travail", "Sexe", "Date de naissance", "Date d'ancienneté", "Département",
            "Salaire de base", "Date de la liste (registre à date)", "Statut extraction"] + [f"Client – {c}" for c in clients]
    rkey = ["Société", "Nom normalisé", "Clé matricule", "Clé nom", "Clé personne", "Type de contrat", "Clé poste", "Clé poste (nom)"]
    entete(RB, 1, 1, rraw, [30, 9, 14, 12, 11, 28, 11, 11, 28, 26, 18, 14, 5, 11, 11, 20, 11, 11, 11] + [14] * len(clients))
    k0 = len(rraw) + 1
    entete(RB, 1, k0, rkey, [8, 26, 18, 30, 34, 12, 40, 48], fill=PatternFill("solid", fgColor="808080"))
    RK = {t: L(k0 + i) for i, t in enumerate(rkey)}
    NR = max(len(reg) + 1, 2)
    # type de contrat tiré du fichier des contrats (s'il existe) quand le registre ne le donne pas : contrat le plus récent du matricule
    ctr_type = {}
    for x in sorted(ctrs, key=lambda x: str(x.get("date_debut") or "")):
        if x.get("matricule") not in (None, ""):
            ctr_type[f'{societe(x["fichier"])}|{str(x["matricule"]).strip()}'] = cl_contrat(x.get("contrat"))
    reg_rows = []                     # (ligne, société, clé matricule, clé nom, date entrée, date liste, poste, clé personne)
    for i, x in enumerate(reg):
        r = i + 2
        soc = societe(x["fichier"], x.get("etablissement"))
        mat = str(x["matricule"]).strip() if x["matricule"] not in (None, "") else ""
        nn_ = nom_norm(x["salarie"])
        nais = d(x["date_naissance"])
        cp = nn_ + (f"|{serie(nais)}" if nais else "")
        poste = str(x["emploi"]).strip() if x.get("emploi") not in (None, "") else NP_
        km = f"{soc}|{mat}" if mat else ""
        typ = cl_contrat(x["contrat"])
        if typ in ("", "À classer") and ctr_type.get(km) not in (None, "", "À classer"):
            typ = ctr_type[km]
        vals = [x["fichier"], x["emplacement"], x["type_registre"], x["etablissement"], x["matricule"], x["salarie"], d(x["date_entree"]), d(x["date_sortie"]),
                x["emploi"], x["contrat"], x["statut"], x["temps_travail"], x["sexe"], nais, d(x["date_anciennete"]), x.get("departement"),
                x.get("salaire_base"), d(x.get("date_liste")), x.get("statut_extraction")] + [x["clients"].get(k) for k in clients] + \
               [soc, nn_, km or None, f"{soc}|{nn_}", cp, typ or None,
                f"{km}|{poste}" if km else None, f"{soc}|{nn_}|{poste}"]
        for j, v in enumerate(vals, 1):
            if v is not None: RB.cell(r, j, v)
        for c in (7, 8, 14, 15, 18): RB.cell(r, c).number_format = DATE
        RB.cell(r, 5).number_format = "@"
        reg_rows.append(dict(r=r, soc=soc, km=km, kn=f"{soc}|{nn_}", de=d(x["date_entree"]), dl=d(x.get("date_liste")), poste=poste, cp=cp))
    RB.freeze_panes = "A2"; RB.auto_filter.ref = f"A1:{L(k0 + len(rkey) - 1)}{NR}"
    rb = lambda c: f"'Registre brut'!${c}$2:${c}${NR}"
    rk = lambda t: rb(RK[t])

    # ================================================================ CONTRATS (optionnel) : copie du document
    if ctrs:
        CBs = wb.create_sheet("Contrats brut")
        entete(CBs, 1, 1, ["Fichier source", "Emplacement", "Société", "Matricule", "Salarié", "Contrat (libellé)", "Date début", "Date fin", "Motif",
                            "Statut extraction", "Type de contrat"], [30, 9, 7, 12, 28, 26, 11, 11, 24, 11, 14])
        for i, x in enumerate(ctrs):
            r = i + 2
            for j, v in enumerate([x["fichier"], x["emplacement"], societe(x["fichier"]), x["matricule"], x["salarie"], x["contrat"], d(x["date_debut"]),
                                   d(x["date_fin"]), x["motif"], x.get("statut_extraction"), cl_contrat(x.get("contrat")) or None], 1):
                if v is not None: CBs.cell(r, j, v)
            for c in (7, 8): CBs.cell(r, c).number_format = DATE
            CBs.cell(r, 4).number_format = "@"
        CBs.freeze_panes = "A2"

    # ================================================================ DONNÉES COMPILÉES : une ligne par société × matricule × exercice
    B = wb.create_sheet("Données compilées")
    keys, seen = [], set()
    for p in paie:
        rub = p["code_rubrique"] if p["code_rubrique"] not in (None, "") else p["libelle_rubrique"]
        if indicateur(p["entite"], rub) not in ("Brut", "Charges patronales", "Heures", "Jours"):
            continue
        mat = str(p["matricule"]).strip() if p["matricule"] not in (None, "") else ""
        k = (p["entite"], exercice_de(p["periode_debut"], p["periode_fin"]), mat)
        if k not in seen:
            seen.add(k); keys.append((k, p["salarie"]))
    keys.sort(key=lambda t: (str(t[0][0]), n_exo.get(t[0][1], 99), str(t[0][2])))
    # registre indexé par clé matricule et par clé nom (lignes dans l'ordre du registre)
    par_km, par_kn, par_cle_poste = {}, {}, {}
    for x in reg_rows:
        if x["km"]:
            par_km.setdefault(x["km"], []).append(x)
            par_cle_poste.setdefault(("m", f'{x["km"]}|{x["poste"]}'.casefold()), x)
        par_kn.setdefault(x["kn"], []).append(x)
        par_cle_poste.setdefault(("n", f'{x["kn"]}|{x["poste"]}'.casefold()), x)
    canon = {}                        # même intitulé écrit avec une casse différente → une seule écriture (SOMME.SI.ENS ignore la casse)
    def poste_cloture(lignes_reg, fin_):
        """Poste à la clôture : la ligne du registre dont la date d'entrée est la plus récente ≤ fin de l'exercice
        (registre à date : liste la plus récente ≤ fin) ; si aucune, la plus ancienne."""
        bas = dt.datetime(1900, 1, 1)
        ok = [x for x in lignes_reg if (x["de"] or bas) <= fin_ and (x["dl"] is None or x["dl"] <= fin_)]
        if ok:
            m = max(((x["de"] or bas), (x["dl"] or bas)) for x in ok)
            return next(x for x in ok if ((x["de"] or bas), (x["dl"] or bas)) == m)
        return min(lignes_reg, key=lambda x: (x["de"] or bas, x["r"]))
    C = ["Clé ligne", "Société", "Exercice", "N° exercice", "Matricule", "Salarié", "Clé personne", "Devise",              # A-H
         "Rémunération brute", "Charges patronales", "Heures", "Jours",                                                    # I-L
         "Date d'entrée (paie)", "Date de sortie (paie)",                                                                  # M-N
         "Rapprochement registre", "Ligne registre", "Poste (registre)", "Contrat (libellé)", "Type de contrat",           # O-S
         "Statut (libellé)", "Sexe", "Date de naissance", "Date d'ancienneté", "Département", "Clé Base people",          # T-Y
         "Changement de poste dans l'exercice"]                                                                            # Z
    larg = [26, 7, 8, 7, 11, 26, 30, 6, 12, 12, 10, 8, 11, 11, 11, 7, 26, 24, 12, 16, 5, 11, 11, 18, 44, 12]
    entete(B, 1, 1, C, larg)
    NB = max(len(keys) + 1, 2)
    info_dc = []
    for i, ((ent_, exl, mat), sal) in enumerate(keys):
        r = i + 2
        cle = f"{ent_}|{mat}|{exl}"
        nn_, kn = pb_info.get(cle, (nom_norm(sal), f"{ent_}|{nom_norm(sal)}"))
        km = f"{ent_}|{mat}" if mat else ""
        rap = "Matricule" if km in par_km else ("Nom" if kn in par_kn else "Non trouvé")
        if rap != "Non trouvé":
            fin_ = fin_exercice(ent_, exl) or dt.datetime(2999, 1, 1)
            ch = poste_cloture(par_km[km] if rap == "Matricule" else par_kn[kn], fin_)
            poste = canon.setdefault(ch["poste"].casefold(), ch["poste"])
            lr_ = par_cle_poste[("m", f"{km}|{ch['poste']}".casefold())] if rap == "Matricule" else par_cle_poste[("n", f"{kn}|{ch['poste']}".casefold())]
            pers = lr_["cp"]
            # changement de poste en pleine année : poste en vigueur à l'ouverture + postes pris pendant l'exercice
            lst = par_km[km] if rap == "Matricule" else par_kn[kn]
            deb_ = debut_exercice(ent_, exl); bas = dt.datetime(1900, 1, 1)
            vus = set()
            if deb_ and any((x["de"] or bas) <= deb_ and (x["dl"] is None or x["dl"] <= deb_) for x in lst):
                vus.add(poste_cloture(lst, deb_)["poste"].casefold())
            for x in lst:
                dx = x["dl"] or x["de"]
                if deb_ and dx and deb_ < dx <= fin_:
                    vus.add(x["poste"].casefold())
            if len(vus) > 1:
                B.cell(r, 26, "Oui")
        else:
            poste, pers = canon.setdefault(NP_.casefold(), NP_), nn_
        for j, v in ((1, cle), (2, ent_), (3, exl), (4, n_exo.get(exl)), (5, mat), (6, sal), (17, poste), (25, f"{pers}|{ent_}|{poste}")):
            if v is not None: B.cell(r, j, v)
        B.cell(r, 5).number_format = "@"
        f = {}
        cle_nom = f'INDEX({pb("W")},MATCH(A{r},{pb("T")},0))'
        f["G"] = f'=IF(P{r}="",INDEX({pb("U")},MATCH(A{r},{pb("T")},0)),INDEX({rk("Clé personne")},P{r}))'
        f["H"] = f'=IFERROR(INDEX({pb("N")},MATCH(A{r},{pb("T")},0)),"")'
        som = lambda ind: (f'=SUMIFS({pb("M")},{pb("T")},A{r},{pb("R")},"{ind}",{pb("S")},1)'
                           f'-SUMIFS({pb("M")},{pb("T")},A{r},{pb("R")},"{ind}",{pb("S")},-1)')
        f["I"] = som("Brut"); f["J"] = som("Charges patronales"); f["K"] = som("Heures"); f["L"] = som("Jours")
        # dates lues dans la paie, rien d'autre : vide si la paie ne les donne pas (alerte en tête de Vérifications)
        f["M"] = f'=IF(COUNTIFS({pb("T")},A{r},{pb("I")},"<>")>0,{SMIN(pb("I"),pb("T"),f"A{r}",pb("I"),chr(34)+"<>"+chr(34))},"")'
        f["N"] = (f'=IF(COUNTIFS({pb("T")},A{r},{pb("I")},"<>")=0,"",IF(COUNTIFS({pb("T")},A{r},{pb("I")},"<>",{pb("J")},"")>0,"",'
                  f'{SMAX(pb("J"),pb("T"),f"A{r}")}))')
        f["O"] = (f'=IF(AND(E{r}<>"",COUNTIF({rk("Clé matricule")},B{r}&"|"&E{r})>0),"Matricule",'
                  f'IF(COUNTIF({rk("Clé nom")},{cle_nom})>0,"Nom","Non trouvé"))')
        f["P"] = (f'=IF(O{r}="Non trouvé","",IFERROR(IF(O{r}="Matricule",MATCH(B{r}&"|"&E{r}&"|"&Q{r},{rk("Clé poste")},0),'
                  f'MATCH({cle_nom}&"|"&Q{r},{rk("Clé poste (nom)")},0)),""))')
        RG = lambda col: f'=IF(P{r}="","",IF(INDEX({col},P{r})="","",INDEX({col},P{r})))'
        f["R"] = RG(rb("J")); f["S"] = RG(rk("Type de contrat")); f["T"] = RG(rb("K"))
        f["U"] = RG(rb("M")); f["V"] = RG(rb("N")); f["W"] = RG(rb("O")); f["X"] = RG(rb("P"))
        for col, v in f.items():
            B[f"{col}{r}"] = v
        for col in ("M", "N", "V", "W"): B[f"{col}{r}"].number_format = DATE
        for col in ("I", "J"): B[f"{col}{r}"].number_format = NUM
        for col in ("K", "L"): B[f"{col}{r}"].number_format = '#,##0.00;-#,##0.00;"-"'
    B.freeze_panes = "G2"; B.auto_filter.ref = f"A1:Z{NB}"
    dc = lambda c: f"'Données compilées'!${c}$2:${c}${NB}"

    # ================================================================ VÉRIFICATIONS : la liste des contrôles, rien d'autre
    V = wb.create_sheet("Vérifications"); V.sheet_view.showGridLines = False
    V["B1"] = f"Vérifications — {cfg.get('dossier','')}"; V["B1"].font = F_TIT
    V["I1"] = VERSION; V["I1"].font = Font(name="Segoe UI", size=9, italic=True, color="808080")
    V["B3"] = "BASE VALIDÉE"; V["B3"].font = Font(name="Segoe UI", size=9, bold=True)
    entete(V, 5, 2, ["N°", "Bloc", "Contrôle", "Niveau", "Résultat", "Seuil", "Statut", "Où regarder"], [6, 14, 80, 9, 10, 8, 8, 46])
    # seul tableau de détail : totaux imprimés des documents (valeurs lues), à droite, replié
    X0 = 12
    V.cell(4, X0, "Totaux imprimés des documents de paie (lus) — utilisés par le contrôle des totaux").font = F_SEC
    entete(V, 5, X0, ["Société", "Fichier", "Rubrique", "Période fin", "Total imprimé", "Somme extraite", "Écart"], [8, 30, 24, 11, 12, 12, 10])
    t0 = 6; t1 = t0 + max(len(tot), 1) - 1
    for i, t in enumerate(tot):
        r = t0 + i
        for j, v in enumerate([t["entite"], t["fichier"], t["rubrique"], d(t.get("periode_fin")), t["total_imprime"]]):
            c = V.cell(r, X0 + j, v); c.font = F_IN if j == 4 else F_STD
        V.cell(r, X0 + 3).number_format = DATE
        a_, b_, c_, d_ = (f"{L(X0 + j)}{r}" for j in range(4))
        V.cell(r, X0 + 5, f'=SUMIFS({pb("M")},{pb("A")},{b_},{pb("Q")},{c_},{pb("F")},{d_},{pb("D")},{a_})').font = F_STD
        V.cell(r, X0 + 6, f'=ROUND({L(X0 + 5)}{r}-{L(X0 + 4)}{r},2)').font = F_STD
        for j in (4, 5, 6): V.cell(r, X0 + j).number_format = '#,##0.00'
    V.column_dimensions.group(L(X0), L(X0 + 6), hidden=True, outline_level=1)
    ecart_tot = f"${L(X0 + 6)}${t0}:${L(X0 + 6)}${t1}"
    checks = []
    def chk(bloc, crit, niveau, resultat, seuil, ou):
        checks.append([bloc, crit, niveau, resultat, seuil, ou])
    # ---- en tête : les dates que la paie ne donne pas (aucune solution de repli : question au management)
    chk("Dates", "Salariés sans aucune date d'entrée dans le livre de paie (entrée non datée dans le turnover)", "Alerte",
        f'=ROUND(SUMPRODUCT((COUNTIFS({dc("G")},{dc("G")},{dc("M")},">0")=0)/COUNTIFS({dc("G")},{dc("G")})),0)', 0,
        "Données compilées, colonne Date d'entrée (paie) vide ; Base people, Date d'entrée en rouge")
    chk("Dates", "Salariés qui ne sont plus payés (absents des exercices suivants de leur société) sans date de sortie dans le livre de paie", "Alerte",
        f'=SUMPRODUCT(({dc("N")}="")*(COUNTIFS({dc("G")},{dc("G")},{dc("D")},">"&{dc("D")})=0)*(COUNTIFS({dc("B")},{dc("B")},{dc("D")},">"&{dc("D")})>0))', 0,
        "Données compilées : dernier exercice du salarié, Date de sortie (paie) vide")
    chk("Extraction", "Totaux imprimés sur les documents de paie qui ne sont pas retrouvés par la somme des lignes extraites", "Bloquant",
        f'=SUMPRODUCT((ABS({ecart_tot})>{R["tol"]})*1)' if tot else "=0", 0, "Colonnes repliées à droite (bouton +) : tableau des totaux imprimés")
    nreg = "+".join(f'ABS(COUNTIF({rb("A")},"{c["fichier"]}"){" + COUNTIF(" + chr(39) + "Contrats brut" + chr(39) + "!$A$2:$A$" + str(len(ctrs) + 1) + "," + chr(34) + c["fichier"] + chr(34) + ")" if ctrs else ""}-{c["lignes_document"]})' for c in cpt) or "0"
    chk("Extraction", "Écart entre le nombre de lignes des registres (document) et le nombre de lignes extraites", "Bloquant", "=" + nreg, 0, "Registre brut")
    chk("Extraction", "Lignes extraites non validées (statut différent de « Concordant » ou « Validé analyste »)", "Bloquant",
        f'=COUNTA({pb("A")})-COUNTIF({pb("O")},"Concordant")-COUNTIF({pb("O")},"Validé analyste")+COUNTA({rb("A")})-COUNTIF({rb("S")},"Concordant")-COUNTIF({rb("S")},"Validé analyste")',
        0, "Paie brute / Registre brut, colonne Statut extraction")
    chk("Extraction", "Périodes de paie rattachées à aucun exercice", "Bloquant", f'=COUNTIF({pb("P")},"À vérifier")', 0, "Paie brute, colonne Exercice ; Paramètres, Exercices")
    chk("Extraction", "Rubriques de paie non classées (« À classer »)", "Bloquant", f'=COUNTIF({pb("R")},"À classer")', 0,
        "Paie brute, colonne Indicateur ; corriger classement_rubriques dans config.json puis relancer")
    chk("Extraction", "Registres sans société (« À affecter »)", "Bloquant", f'=COUNTIF({rk("Société")},"À affecter")', 0,
        "Registre brut, colonne Société ; config.json, fichiers → entite / etablissements")
    chk("Extraction", "Sociétés × exercices attendus sans aucune paie", "Alerte",
        f'=SUMPRODUCT(({R["cv_att"]}="Oui")*(COUNTIFS({dc("B")},{R["cv_ent"]},{dc("C")},{R["cv_ex"]})=0))', 0, "Paramètres, Période couverte (Attendu)")
    chk("Compilation", "Brut, charges, heures et jours : Données compilées − Paie brute", "Bloquant",
        "=" + "+".join(f'ABS(SUM({dc(c)})-SUMIFS({pb("M")},{pb("R")},"{ind}",{pb("S")},1)+SUMIFS({pb("M")},{pb("R")},"{ind}",{pb("S")},-1))'
                       for c, ind in (("I", "Brut"), ("J", "Charges patronales"), ("K", "Heures"), ("L", "Jours"))), 0.01, "Données compilées")
    chk("Compilation", "Lignes de paie (brut, charges, heures, jours) sans ligne dans Données compilées", "Bloquant",
        f'=SUMPRODUCT((COUNTIF({dc("A")},{pb("T")})=0)*(({pb("R")}="Brut")+({pb("R")}="Charges patronales")+({pb("R")}="Heures")+({pb("R")}="Jours")))', 0,
        "Relancer build_workbook.py")
    chk("Registre", "Part des lignes de paie dont le salarié n'est pas trouvé au registre", "Alerte",
        f'=IFERROR(COUNTIF({dc("O")},"Non trouvé")/COUNTA({dc("B")}),0)', f'={R["nt_max"]}', "Données compilées, filtre Rapprochement registre = Non trouvé")
    chk("Registre", "Salariés trouvés au registre sans ligne de registre retenue", "Bloquant",
        f'=COUNTIFS({dc("O")},"<>Non trouvé",{dc("P")},"")', 0, "Données compilées, colonne Ligne registre")
    chk("Registre", "Salariés rapprochés sur le nom seul, sans date de naissance, avec un autre matricule (homonymie possible)", "Alerte",
        f'=SUMPRODUCT(({dc("V")}="")*(COUNTIFS({dc("G")},{dc("G")},{dc("B")},{dc("B")},{dc("E")},"<>"&{dc("E")})>0))', 0, "Données compilées, colonne Clé personne")
    chk("Registre", "Salariés × exercices avec changement de poste en pleine année (le poste retenu est celui de la clôture, sans prorata)", "Alerte",
        f'=COUNTIF({dc("Z")},"Oui")', 0, "Données compilées, colonne Changement de poste dans l'exercice ; Registre brut, Date entrée / Emploi")
    chk("Registre", "Lignes de registre ambiguës : même salarié, même date d'entrée, postes différents (le skill retient la première ligne)", "Alerte",
        f'=SUMPRODUCT(({rk("Clé nom")}<>"")*({rb("G")}<>"")*({rb("R")}="")*(COUNTIFS({rk("Clé nom")},{rk("Clé nom")},{rb("G")},{rb("G")})'
        f'>COUNTIFS({rk("Clé nom")},{rk("Clé nom")},{rb("G")},{rb("G")},{rk("Clé poste (nom)")},{rk("Clé poste (nom)")})))', 0, "Registre brut : colonnes Date entrée / Emploi")
    chk("Registre", "Contrats du registre non classés (« À classer »)", "Alerte",
        f'=COUNTIF({rk("Type de contrat")},"À classer")', 0,
        "Registre brut, colonne Type de contrat ; corriger classement_contrats dans config.json")
    smic_part = "+".join(
        f'SUMPRODUCT(({dc("C")}="{e["libelle"]}")*({dc("H")}="EUR")*({dc("K")}>0)*({dc("S")}<>"Apprentissage")*({dc("S")}<>"Stage")'
        f'*({dc("I")}<Paramètres!$E${ex_row[e["libelle"]]}*0.98*{dc("K")}))' for e in exos)
    chk("Salaires", "Salaires horaires sous le SMIC (brut / heures, hors apprentis et stagiaires)", "Alerte", "=" + smic_part, 0,
        "Données compilées : brut / heures ; Paramètres, SMIC horaire")
    chk("Salaires", "Taux de charges patronales hors fourchette (charges / brut, hors apprentis et stagiaires)", "Alerte",
        f'=SUMPRODUCT(({dc("I")}>0)*({dc("S")}<>"Apprentissage")*({dc("S")}<>"Stage")*((({dc("J")}<{R["tx_min"]}*{dc("I")})+({dc("J")}>{R["tx_max"]}*{dc("I")}))>0))', 0,
        "Données compilées : charges / brut ; Paramètres, taux de charges")
    chk("Salaires", "Charges patronales sans brut", "Alerte", f'=SUMPRODUCT(({dc("J")}>0)*({dc("I")}<=0))', 0, "Données compilées")
    for i, (bloc, crit, niv, res, seuil, ou) in enumerate(checks):
        r = 6 + i
        for c, v in zip(range(2, 10), [f"V{i + 1:02d}", bloc, crit, niv, res, seuil, f'=IF(F{r}<=G{r},"OK","KO")' if niv != "Info" else '="Info"', ou]):
            x = V.cell(r, c, v); x.font = F_STD
        V.cell(r, 4).alignment = Alignment(wrap_text=True, vertical="center")
        V.cell(r, 6).number_format = PCT if "Part" in crit else '#,##0.##'
        if "Part" in crit: V.cell(r, 7).number_format = PCT
    last = 6 + len(checks) - 1
    V["D3"] = f'=IF(COUNTIFS($E$6:$E${last},"Bloquant",$H$6:$H${last},"KO")=0,"OUI","NON — "&COUNTIFS($E$6:$E${last},"Bloquant",$H$6:$H${last},"KO")&" contrôle(s) bloquant(s) KO")'
    V["D3"].font = Font(name="Segoe UI", size=9, bold=True, color=VERT)
    V["D4"] = f'=COUNTIFS($E$6:$E${last},"Alerte",$H$6:$H${last},"KO")&" alerte(s) à examiner"'
    rouge = PatternFill("solid", fgColor="F8CBAD"); vert = PatternFill("solid", fgColor="C6EFCE")
    V.conditional_formatting.add("H6:H120", FormulaRule(formula=['H6="KO"'], fill=rouge))
    V.conditional_formatting.add("H6:H120", FormulaRule(formula=['H6="OK"'], fill=vert))
    V.freeze_panes = "A6"

    # ================================================================ RÉCONCILIATION COMPTABILITÉ (ligne Livre de paie écrite par ajouter_base_people.py)
    RC = wb.create_sheet("Réconciliation comptabilité"); RC.sheet_view.showGridLines = False
    G_BG = PatternFill("solid", fgColor="F2F2F2"); G_BAR = PatternFill("solid", fgColor="6AA87B")
    fv = lambda **k: Font(name="Segoe UI", size=9, **k)
    KF = '#,##0;(#,##0);"-"'; PF = '0.0%;(0.0%);"-"'
    fin_ = Side(style="thin", color="808080"); epais = Side(style="medium", color="808080")
    RC.column_dimensions["A"].width = 2; RC.column_dimensions["B"].width = 34
    for j in range(nx): RC.column_dimensions[L(3 + j)].width = 10
    RC["B1"] = "Réconciliation comptabilité — livres de paie (base people) vs comptabilité"; RC["B1"].font = fv(bold=True, color=VERT)
    mx_c1 = 6 + nx
    mx_ex = f"Matrice!$F$4:${L(5 + nx)}$1003"; mx_hd = f"Matrice!$F$2:${L(5 + nx)}$2"; mx_3 = f"Matrice!${L(mx_c1 + 2)}$4:${L(mx_c1 + 2)}$1003"
    def entete_tab(r0, titre):
        for rr in range(r0, r0 + 3):
            for cc in range(2, 3 + nx): RC.cell(rr, cc).fill = G_BG
        c = RC.cell(r0, 2, cfg.get("dossier", "")); c.font = fv(bold=True, color=VERT); c.border = Border(fin_, fin_, fin_, fin_)
        RC.cell(r0 + 1, 2, titre).font = fv(bold=True, color=VERT); RC.cell(r0 + 2, 2, "En k€").font = fv(bold=True, color=VERT)
        for j, x in enumerate(exos):
            cc = 3 + j
            RC.cell(r0, cc, x["libelle"]); RC.cell(r0 + 1, cc, "Comb.")
            RC.cell(r0 + 2, cc, f'=IFERROR({SMAX(R["cv_mois"], R["cv_ex"], f"{L(cc)}${r0}", R["cv_att"], chr(34) + "Oui" + chr(34))},12)&" mois"')
            for rr in range(r0, r0 + 3):
                RC.cell(rr, cc).font = fv(bold=True, color=VERT); RC.cell(rr, cc).alignment = Alignment(horizontal="right")
        return r0 + 3
    rc_ldp = {}
    def section(r, titre, comptes=None, somme=None, cle=None):
        r = entete_tab(r, titre)
        RC.cell(r, 2, "Comptabilité").font = F_STD; RC.cell(r + 1, 2, "Livre de paie").font = F_STD
        x = RC.cell(r + 2, 2, "Écart"); x.font = fv(bold=True, color="FFFFFF")
        for j, ex in enumerate(exos):
            cc = 3 + j; col = L(cc); h = f"{col}${r - 3}"
            if comptes:
                s_ = "+".join(f'SUMIFS(INDEX({mx_ex},0,MATCH({h},{mx_hd},0)),{mx_3},"{c}")' for c in comptes)
                fm = f'=IF(COUNTA(Matrice!$D$4:$D$1003)=0,"",IFERROR(-({s_})/1000,""))'
            else:
                fm = somme(col)
            c = RC.cell(r, cc, fm); c.number_format = KF; c.font = F_STD
            RC.cell(r + 1, cc).number_format = KF; RC.cell(r + 1, cc).font = F_STD
            e = RC.cell(r + 2, cc, f'=IF({col}{r}="","",{col}{r}-{col}{r + 1})'); e.number_format = KF; e.font = fv(bold=True, color="FFFFFF")
            k = RC.cell(r + 5, cc, f'=IF(OR({col}{r}="",N({col}{r})=0),"",{col}{r + 2}/{col}{r})'); k.number_format = PF; k.font = F_STD
        for cc in range(2, 3 + nx):
            RC.cell(r + 2, cc).fill = G_BAR; RC.cell(r + 3, cc).border = Border(bottom=epais)
            RC.cell(r + 4, cc).fill = G_BG; RC.cell(r + 5, cc).border = Border(bottom=epais)
        RC.cell(r + 4, 2, "KPIs").font = fv(bold=True, italic=True, color="5B6770")
        RC.cell(r + 5, 2, "Écart (%)").font = F_STD
        RC.cell(r + 6, 2, "Source : Comptabilité & LDP, travaux Exelmans").font = fv(italic=True)
        if cle:
            nom_def(wb, f"RC_LDP_{cle}", f"'Réconciliation comptabilité'!$C${r + 1}:${L(2 + nx)}${r + 1}")
            nom_def(wb, f"RC_EXO_{cle}", f"'Réconciliation comptabilité'!$C${r - 3}:${L(2 + nx)}${r - 3}")
        return r, r + 1, r + 8
    RC.cell(2, 2, "Comptabilité : SOMME.SI.ENS sur l'onglet Matrice (colonne #3) — 641 pour les salaires, 645 + 647 pour les charges, toutes sociétés ; "
                  "vide tant que la Matrice n'est pas collée. Livre de paie : total de la Base people.").font = fv(italic=True, color="808080")
    rb1, lb1, r_ = section(4, "Salaires bruts", comptes=["641"], cle="brut")
    rb2, lb2, r_ = section(r_, "Charges patronales", comptes=["645", "647"], cle="charges")
    rb3, lb3, _ = section(r_, "Coût total people (brut + charges)", somme=lambda col: f'=IF(OR({col}{rb1}="",{col}{rb2}=""),"",{col}{rb1}+{col}{rb2})')
    for j in range(nx):
        col = L(3 + j); RC.cell(lb3, 3 + j, f"={col}{lb1}+{col}{lb2}")
    RC.freeze_panes = "C4"

    # ================================================================ MATRICE (FEC), à coller par l'analyste
    MX = wb.create_sheet("Matrice"); MX.sheet_view.showGridLines = False
    F_SLATE = PatternFill("solid", fgColor="5B6770"); F_OLIVE = PatternFill("solid", fgColor="7F8C6E")
    F_MAP = PatternFill("solid", fgColor="6AA87B"); F_CODE = PatternFill("solid", fgColor="A6192E")
    mcols = (["Nature", "Entité", "Compte EAC", "Compte BG", "Libellé"] + [x["libelle"] for x in exos] + ["#1", "#2", "#3", "Mapping 1", "Mapping 2", "Mapping 3",
             "Code Batisa", "Contrepartie"])
    fills = [F_SLATE] * (5 + nx) + [F_OLIVE] * 3 + [F_MAP] * 3 + [F_CODE, F_MAP]
    MX["A1"] = ("Matrice des FEC : coller ici l'extraction (une ligne par compte), montants de chaque exercice dans sa colonne (charges en positif). "
                "#1 à #3 = premiers chiffres du Compte BG. Les lignes Comptabilité de l'onglet Réconciliation comptabilité se remplissent alors toutes seules (641 ; 645 + 647).")
    MX["A1"].font = fv(italic=True, color="808080")
    for j, (t, fl) in enumerate(zip(mcols, fills), 1):
        c = MX.cell(2, j, t); c.font = F_HDR; c.fill = fl; c.alignment = Alignment(horizontal="center", vertical="center")
        MX.column_dimensions[L(j)].width = {"Libellé": 30, "Nature": 10, "Entité": 14}.get(t, 11)
    for j, x in enumerate(exos):
        c = MX.cell(3, 6 + j, d(x["fin"])); c.number_format = "yyyy.mm"; c.font = fv(italic=True, color="808080")
    for rr in range(4, 1004):
        for k in range(3):
            MX.cell(rr, mx_c1 + k, f'=IF($D{rr}="","",LEFT($D{rr},{k + 1}))').font = F_STD
        for j in range(5 + nx):
            MX.cell(rr, j + 1).font = F_IN
            MX.cell(rr, j + 1).number_format = '#,##0;(#,##0);"-"' if 5 <= j < 5 + nx else "@"
    MX.freeze_panes = "F4"; MX.auto_filter.ref = f"A2:{L(len(mcols))}1003"

    order = ["Vérifications", "Réconciliation comptabilité", "Matrice", "Données compilées", "Paie brute", "Registre brut"] + \
            (["Contrats brut"] if ctrs else []) + ["Paramètres"]
    wb._sheets = [wb[s] for s in order]
    wb.active = 0
    # références utiles à ajouter_base_people.py : noms définis (Formules > Gestionnaire de noms)
    for k in ("base_h", "base_j", "dev_rep", "coh_min", "coh_max", "ent_tab", "ent_dev", "tc_taux", "tc_cle", "ex_lib", "ex_deb", "ex_fin"):
        nom_def(wb, "P_" + k, R[k])
    wb.save(out)
    print(f"Classeur écrit : {out} — {len(paie)} lignes de paie, {len(reg)} lignes de registre, {len(keys)} lignes de données compilées, {len(checks)} contrôles.")

if __name__ == "__main__":
    main(*sys.argv[1:4])
