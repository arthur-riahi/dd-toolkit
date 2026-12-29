"""Étape 4 — Extraction déterministe des documents vers le format pivot.

Usage : python extract.py config.json <dossier_sortie>

Lit chaque document décrit dans config.json, SANS rien deviner : toutes les
décisions (ligne d'en-tête, colonnes, période, entité, devise) viennent du config,
validé par l'analyste. Produit :
  paie_brute.json, registre_brut.json, affectations_brut.json,
  totaux_documents.json, comptages_registres.json, extraction_log.md
Code retour 0 = OK ; 2 = anomalie bloquante (écart de lecture, total non retrouvé...).
"""
import json, re, sys, datetime as dt
from pathlib import Path
from common import DICO, norm, to_date, to_num, est_vide, lire_tableau, lire_tableau_independant

BLOQUANT = []
LOG = []

def log(msg, bloquant=False):
    LOG.append(("⛔ " if bloquant else "• ") + msg)
    if bloquant:
        BLOQUANT.append(msg)

def idx(entetes, nom):
    """Index d'une colonne par son en-tête exact (ou normalisé)."""
    if nom is None:
        return None
    for i, h in enumerate(entetes):
        if h is not None and (h == nom or norm(h) == norm(nom)):
            return i
    raise KeyError(f"colonne introuvable : {nom!r} parmi {[h for h in entetes if h]}")

def cell(row, i):
    return row[i] if i is not None and i < len(row) else None

def double_lecture(fdesc, rows, cellules):
    """Compare les cellules utilisées avec une seconde lecture indépendante."""
    try:
        rows2 = lire_tableau_independant(fdesc["chemin"], fdesc.get("feuille"))
    except Exception as e:
        log(f"{fdesc['fichier']} : seconde lecture impossible ({e}) — statut 'À valider'")
        return "À valider"
    if rows2 is None:
        return "Lecture unique (CSV)"
    ecarts = 0
    for (r, c) in cellules:
        a = cell(rows[r], c) if r < len(rows) else None
        b = cell(rows2[r], c) if r < len(rows2) else None
        na, nb = to_num(a) if not isinstance(a, str) else None, to_num(b) if not isinstance(b, str) else None
        if na is not None or nb is not None:
            if na is None or nb is None or abs(na - nb) > 0.005:
                ecarts += 1
        elif to_date(a) or to_date(b):
            if to_date(a) != to_date(b):
                ecarts += 1
        elif (str(a or "").strip()) != (str(b or "").strip()):
            ecarts += 1
    if ecarts:
        log(f"{fdesc['fichier']} : {ecarts} cellule(s) diffèrent entre les deux lectures", bloquant=True)
        return "Écart de lecture"
    return "Concordant"

def periode_exercice(params, libelle):
    for e in params["exercices"]:
        if norm(e["libelle"]) == norm(libelle):
            return e["debut"], e["fin"]
    raise KeyError(f"exercice {libelle!r} absent des paramètres")

def salarie_de(row, cols, ent):
    if cols.get("salarie"):
        v = cell(row, idx(ent, cols["salarie"]))
        return None if est_vide(v) else " ".join(str(v).split())
    nom = cell(row, idx(ent, cols.get("nom"))) if cols.get("nom") else None
    pre = cell(row, idx(ent, cols.get("prenom"))) if cols.get("prenom") else None
    s = " ".join(str(x).strip() for x in (nom, pre) if not est_vide(x))
    return s or None

def matricule_de(row, cols, ent):
    if not cols.get("matricule"):
        sal = salarie_de(row, cols, ent)
        return ("NOM:" + norm(sal)) if sal else None
    v = cell(row, idx(ent, cols["matricule"]))
    if est_vide(v) and v != 0:
        return None
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return str(v).strip()

def est_ligne_total(mat, sal):
    for v in (mat, sal):
        n = norm(v)
        if n.startswith("TOTAL") or n.startswith("SOUS TOTAL") or n in ("CUMUL", "CUMULS", "ENSEMBLE", "TOTAUX"):
            return True
    return False

# ---------------------------------------------------------------- PAIE
def periode_couverte(params, entite, exercice):
    """Période réellement couverte par les données d'une entité pour un exercice (Paramètres « couverture »), sinon l'exercice."""
    c = params.get("couverture", {}).get(f"{entite}|{exercice}")
    if c:
        return c["debut"], c["fin"]
    return periode_exercice(params, exercice)

def formules_sans_valeur(f, cellules):
    """Cellules utilisées qui sont des formules sans valeur enregistrée (classeur jamais recalculé) : lues vides à tort."""
    if Path(f["chemin"]).suffix.lower() not in (".xlsx", ".xlsm"):
        return 0
    import openpyxl
    wf = openpyxl.load_workbook(f["chemin"], read_only=True)
    wsf = wf[f["feuille"]] if f.get("feuille") else wf.worksheets[0]
    formules = {(i, j) for i, row in enumerate(wsf.iter_rows(values_only=True)) for j, v in enumerate(row) if isinstance(v, str) and v.startswith("=")}
    wf.close()
    return len(formules & set(cellules))

def paie_colonnes(f, params, out, totaux):
    rows = lire_tableau(f["chemin"], f.get("feuille"))
    h = f["ligne_entete"] - 1
    ent = rows[h]
    cols = f["colonnes"]
    i_ex = idx(ent, f.get("colonne_exercice")) if f.get("colonne_exercice") else None
    i_en = idx(ent, f.get("colonne_entite")) if f.get("colonne_entite") else None
    i_ref = idx(ent, f.get("colonne_reference")) if f.get("colonne_reference") else None
    map_ent = {norm(k): v for k, v in f.get("entites", {}).items()}
    exclus = {norm(x) for x in f.get("exercices_exclus", [])}
    declares = {norm(e["libelle"]): e["libelle"] for e in params["exercices"]}
    dev_ent = {e["code"]: e.get("devise", "EUR") for e in params["entites"]}   # fichier multi-entités : devise de chaque entité
    id_cols = {idx(ent, v) for k, v in cols.items() if v and k in ("matricule", "salarie", "nom", "prenom", "date_debut_contrat", "date_fin_contrat")}
    id_cols |= {i for i in (i_ex, i_en, i_ref) if i is not None}
    ign = {idx(ent, c) for c in f.get("colonnes_ignorees", [])}
    data_rows = list(range(h + 1, len(rows)))
    if f.get("montants", "auto") == "auto":
        mcols = [i for i, x in enumerate(ent) if x is not None and i not in id_cols and i not in ign
                 and any(to_num(cell(rows[r], i)) is not None and not isinstance(cell(rows[r], i), (dt.date, dt.datetime)) for r in data_rows)]
    else:
        mcols = [idx(ent, c) for c in f["montants"]]
    multi = i_ex is not None or i_en is not None
    ligne_total = f.get("ligne_total", "auto") if not multi else None
    total_r = None
    cellules, n, start = [], 0, len(out)
    ecartes = {}   # (entité, exercice) -> [lignes, {rubrique: montant}]
    for r in data_rows:
        row = rows[r]
        mat, sal = matricule_de(row, cols, ent), salarie_de(row, cols, ent)
        if (mat is None and sal is None) or est_ligne_total(mat, sal):
            if any(to_num(cell(row, i)) is not None for i in mcols):
                total_r = r  # ligne de total / sous-total : jamais recopiée dans Paie brute
            continue
        # --- entité et exercice de la ligne
        if i_en is not None:
            lib_e = cell(row, i_en)
            entite = map_ent.get(norm(lib_e))
            if entite is None:
                k = (str(lib_e), "?")
                e_ = ecartes.setdefault(k, [0, {}]); e_[0] += 1
                for i in mcols:
                    v = to_num(cell(row, i)) if not isinstance(cell(row, i), str) else None
                    if v: e_[1][" ".join(str(ent[i]).split())] = e_[1].get(" ".join(str(ent[i]).split()), 0) + v
                continue
        else:
            entite = f["entite"]
        devise = dev_ent.get(entite, f.get("devise", "EUR")) if i_en is not None else f.get("devise", dev_ent.get(entite, "EUR"))
        if i_ex is not None:
            lib_x = cell(row, i_ex)
            exo = declares.get(norm(lib_x))
            if exo is None:
                k = (entite, str(lib_x))
                e_ = ecartes.setdefault(k, [0, {}]); e_[0] += 1
                for i in mcols:
                    v = to_num(cell(row, i)) if not isinstance(cell(row, i), str) else None
                    if v: e_[1][" ".join(str(ent[i]).split())] = e_[1].get(" ".join(str(ent[i]).split()), 0) + v
                continue
            deb, fin = periode_couverte(params, entite, exo)
        else:
            deb, fin = f["periode"]["debut"], f["periode"]["fin"]
        if mat is None:
            log(f"{f['fichier']} ligne {r+1} : matricule absent pour {sal}")
            mat = "NOM:" + norm(sal)
        dd = to_date(cell(row, idx(ent, cols.get("date_debut_contrat")))) if cols.get("date_debut_contrat") else None
        df_ = to_date(cell(row, idx(ent, cols.get("date_fin_contrat")))) if cols.get("date_fin_contrat") else None
        for k in ("date_debut_contrat", "date_fin_contrat"):
            if cols.get(k):
                raw = cell(row, idx(ent, cols[k]))
                if raw not in (None, "") and to_date(raw) is None and to_num(raw) is not None:
                    log(f"{f['fichier']} ligne {r+1} ({sal}) : la colonne {cols[k]!r} contient un nombre ({raw}) — ligne probablement décalée "
                        f"(conversion PDF ?). Vérifier la ligne dans le document source.", bloquant=True)
        ref = f" | {cell(row, i_ref)}" if i_ref is not None and not est_vide(cell(row, i_ref)) else ""
        for i in mcols:
            raw = cell(row, i)
            v = to_num(raw) if not isinstance(raw, str) or raw.strip() else None
            if v is None:
                if isinstance(raw, str) and raw.strip():
                    log(f"{f['fichier']} ligne {r+1} col. {ent[i]!r} : valeur non numérique {raw!r} ignorée")
                continue
            cellules.append((r, i))
            if v == 0:
                continue
            out.append(dict(fichier=f["fichier"], emplacement=f"{f.get('feuille') or ''} L{r+1}{ref}".strip(), type_document=f.get("type_document", "Journal de paie"),
                            entite=entite, periode_debut=deb, periode_fin=fin, matricule=mat, salarie=sal,
                            date_debut_contrat=dd, date_fin_contrat=df_, code_rubrique=None,
                            libelle_rubrique=" ".join(str(ent[i]).split()), montant=round(v, 4), devise=devise))
            n += 1
        cellules += [(r, c) for c in id_cols if c is not None]
    # --- lignes écartées : jamais en silence
    for (e_, x_), (nl, mt) in sorted(ecartes.items()):
        txt = ", ".join(f"{k} {v:,.2f}" for k, v in mt.items() if k in f.get("rubriques_a_signaler", mt.keys()))[:400]
        if x_ == "?":
            log(f"{f['fichier']} : {nl} ligne(s) d'entité « {e_} » absente de la table des entités — NON reprises ({txt})", bloquant=True)
        elif norm(x_) in exclus:
            log(f"{f['fichier']} : {nl} ligne(s) {e_} / {x_} exclues sur décision de l'analyste (exercices_exclus) — montants : {txt}")
        else:
            log(f"{f['fichier']} : {nl} ligne(s) {e_} / {x_} : exercice non déclaré — NON reprises ({txt}). "
                f"Déclarer l'exercice ou l'exclure explicitement (exercices_exclus).", bloquant=True)
    if isinstance(ligne_total, int):
        total_r = ligne_total - 1
    if ligne_total is None:
        total_r = None
    nf = formules_sans_valeur(f, cellules)
    if nf:
        log(f"{f['fichier']} : {nf} cellule(s) utilisée(s) sont des formules sans valeur enregistrée (classeur jamais recalculé) — "
            f"ouvrir et enregistrer le fichier dans Excel avant extraction.", bloquant=True)
    statut = double_lecture(f, rows, cellules)
    for o in out[start:]:
        o["statut_extraction"] = statut
    for t in f.get("totaux_imprimes", []):   # totaux lus ailleurs (synthèse, état récapitulatif), déclarés dans le config
        e_t = t.get("entite", f.get("entite"))
        pf = t.get("periode_fin") or (periode_couverte(params, e_t, t["exercice"])[1] if t.get("exercice") else f.get("periode", {}).get("fin"))
        totaux.append(dict(fichier=f["fichier"], entite=e_t, rubrique=t["rubrique"], total_imprime=t["total"], periode_fin=pf, emplacement=t.get("emplacement", "")))
    if total_r is None:
        if not f.get("totaux_imprimes"):
            log(f"{f['fichier']} : aucune ligne de total trouvée — contrôle V01-V03 impossible pour ce document")
    else:
        for i in mcols:
            t = to_num(cell(rows[total_r], i))
            if t is not None:
                totaux.append(dict(fichier=f["fichier"], entite=f["entite"], rubrique=" ".join(str(ent[i]).split()), total_imprime=round(t, 4),
                                   periode_fin=f["periode"]["fin"], emplacement=f"L{total_r+1}"))
                s = sum(to_num(cell(rows[r], i)) or 0 for r in data_rows if r != total_r and (matricule_de(rows[r], cols, ent) or salarie_de(rows[r], cols, ent))
                        and not est_ligne_total(matricule_de(rows[r], cols, ent), salarie_de(rows[r], cols, ent)))
                if abs(s - t) > 0.01:
                    log(f"{f['fichier']} : rubrique {ent[i]!r} somme lignes {s:,.2f} ≠ total imprimé {t:,.2f}", bloquant=True)
    log(f"{f['fichier']} : {n} lignes Paie brute, {len(mcols)} rubriques, total ligne {total_r+1 if total_r is not None else '—'}, lecture {statut}")

def paie_rubriques(f, params, out, totaux):
    rows = lire_tableau(f["chemin"], f.get("feuille"))
    h = f["ligne_entete"] - 1
    ent = rows[h]
    cols = f["colonnes"]
    im = idx(ent, cols["montant"]); ic = idx(ent, cols.get("code_rubrique")) if cols.get("code_rubrique") else None
    il = idx(ent, cols.get("libelle_rubrique")) if cols.get("libelle_rubrique") else None
    ie = idx(ent, cols.get("exercice")) if cols.get("exercice") else None
    filtre = {norm(x) for x in f.get("rubriques_retenues", [])}
    cellules, n, start = [], 0, len(out)
    tot_lus = {}
    for r in range(h + 1, len(rows)):
        row = rows[r]
        mat, sal = matricule_de(row, cols, ent), salarie_de(row, cols, ent)
        if mat is None and sal is None:
            continue
        code = cell(row, ic); lib = cell(row, il)
        if est_ligne_total(mat, sal):
            v = to_num(cell(row, im))
            if v is not None:
                pf = periode_exercice(params, cell(row, ie))[1] if ie is not None else f["periode"]["fin"]
                k = (pf, str(code).strip() if not est_vide(code) else str(lib).strip())
                tot_lus[k] = tot_lus.get(k, 0) + v
            continue
        if filtre and norm(code) not in filtre and norm(lib) not in filtre:
            continue
        v = to_num(cell(row, im))
        if v is None or v == 0:
            continue
        if ie is not None:
            deb, fin = periode_exercice(params, cell(row, ie))
        else:
            deb, fin = f["periode"]["debut"], f["periode"]["fin"]
        cellules += [(r, im)] + [(r, c) for c in (ic, il, ie) if c is not None]
        out.append(dict(fichier=f["fichier"], emplacement=f"{f.get('feuille') or ''} L{r+1}".strip(), type_document=f.get("type_document", "Export paie par rubrique"),
                        entite=f["entite"], periode_debut=deb, periode_fin=fin, matricule=mat, salarie=sal,
                        date_debut_contrat=None, date_fin_contrat=None,
                        code_rubrique=None if est_vide(code) else str(code).strip(), libelle_rubrique=None if est_vide(lib) else str(lib).strip(),
                        montant=round(v, 4), devise=f.get("devise", "EUR")))
        n += 1
    statut = double_lecture(f, rows, cellules)
    for o in out[start:]:
        o["statut_extraction"] = statut
    for (pf, rub), v in sorted(tot_lus.items()):
        totaux.append(dict(fichier=f["fichier"], entite=f["entite"], rubrique=rub, total_imprime=round(v, 4), periode_fin=pf, emplacement="ligne(s) Total"))
    if tot_lus:
        log(f"{f['fichier']} : {len(tot_lus)} total(aux) lus sur des lignes « Total » (exclues de Paie brute)")
    for t in f.get("totaux_imprimes", []):  # totaux lus ailleurs dans le document, déclarés dans le config
        totaux.append(dict(fichier=f["fichier"], entite=f["entite"], rubrique=t["rubrique"], total_imprime=t["total"], periode_fin=t.get("periode_fin"), emplacement=t.get("emplacement", "")))
    if not f.get("totaux_imprimes") and not tot_lus:
        log(f"{f['fichier']} : pas de total imprimé déclaré — contrôle V01-V03 impossible pour ce document")
    log(f"{f['fichier']} : {n} lignes Paie brute (format rubriques), lecture {statut}")

MOIS_FR = {"JANV": 1, "JANVIER": 1, "FEVR": 2, "FEVRIER": 2, "MARS": 3, "AVR": 4, "AVRIL": 4, "MAI": 5, "JUIN": 6, "JUIL": 7, "JUILLET": 7,
           "AOUT": 8, "SEPT": 9, "SEPTEMBRE": 9, "OCT": 10, "OCTOBRE": 10, "NOV": 11, "NOVEMBRE": 11, "DEC": 12, "DECEMBRE": 12}

def periode_de_libelle(v):
    """Libellé de bloc -> (début, fin). Année (2024, '2024'), mois (date, 'mars 23', '03/2024'). None si illisible."""
    import calendar
    if v is None or (isinstance(v, str) and not v.strip()):
        return None
    if isinstance(v, (int, float)) and 1990 <= v <= 2100:
        y = int(v); return (f"{y}-01-01", f"{y}-12-31")
    if isinstance(v, (dt.date, dt.datetime)):
        y, m = v.year, v.month
        return (f"{y}-{m:02d}-01", f"{y}-{m:02d}-{calendar.monthrange(y, m)[1]:02d}")
    n = norm(v)
    if n.isdigit() and len(n) == 4:
        y = int(n); return (f"{y}-01-01", f"{y}-12-31")
    parts = n.split()
    if len(parts) == 2 and parts[0] in MOIS_FR and parts[1].isdigit():
        y = int(parts[1]); y = y + 2000 if y < 100 else y; m = MOIS_FR[parts[0]]
        return (f"{y}-{m:02d}-01", f"{y}-{m:02d}-{calendar.monthrange(y, m)[1]:02d}")
    mm = re.match(r"^(\d{1,2})[ /.-](\d{2,4})$", str(v).strip())
    if mm:
        m, y = int(mm.group(1)), int(mm.group(2)); y = y + 2000 if y < 100 else y
        return (f"{y}-{m:02d}-01", f"{y}-{m:02d}-{calendar.monthrange(y, m)[1]:02d}")
    return None

def lire_blocs(f):
    """Format « blocs » : identité en colonnes fixes, puis un bloc de colonnes par période (année ou mois),
    la ligne `ligne_periodes` portant le libellé de période (cellules fusionnées ou répétées).
    Renvoie rows, entête, liste des (ligne, période, {en-tête: index colonne}) ."""
    rows = lire_tableau(f["chemin"], f.get("feuille"))
    h = f["ligne_entete"] - 1; ent = rows[h]; per = rows[f["ligne_periodes"] - 1]
    fixes = {idx(ent, v) for k, v in f["colonnes"].items() if v and k in ("matricule", "salarie", "nom", "prenom", "etablissement")}
    blocs, cur, lab = [], None, None
    for j in range(len(ent)):
        if j in fixes or ent[j] is None:
            continue
        pv = per[j] if j < len(per) else None
        if pv not in (None, "") and pv != lab:
            p = periode_de_libelle(pv)
            if p is None:
                log(f"{f['fichier']} : libellé de période illisible {pv!r} (colonne {j+1})", bloquant=True); continue
            lab = pv; cur = dict(periode=p, libelle=pv, cols={}); blocs.append(cur)
        if cur is not None:
            cur["cols"].setdefault(" ".join(str(ent[j]).split()), j)
    return rows, ent, blocs

def paie_blocs(f, params, out, totaux):
    rows, ent, blocs = lire_blocs(f)
    h = f["ligne_entete"] - 1; cols = f["colonnes"]
    rub = [" ".join(x.split()) for x in f.get("rubriques_bloc", [])]
    db = {k: " ".join(v.split()) for k, v in f.get("dates_bloc", {}).items()}
    cellules, start, n = [], len(out), 0
    dans_exo = lambda b: any(e["debut"] <= b["periode"][0] and b["periode"][1] <= e["fin"] for e in params["exercices"])
    hors = [b for b in blocs if not dans_exo(b)]
    if hors:
        tot_h = sum(to_num(cell(rows[r], j)) or 0 for b in hors for k, j in b["cols"].items() if k in rub for r in range(h + 1, len(rows)) if not isinstance(cell(rows[r], j), str))
        log(f"{f['fichier']} : {len(hors)} bloc(s) hors des exercices déclarés ({', '.join(str(b['libelle']) for b in hors)}) — non repris ; montants concernés (rubriques retenues) : {tot_h:,.2f}")
        blocs = [b for b in blocs if dans_exo(b)]
    for r in range(h + 1, len(rows)):
        row = rows[r]
        mat, sal = matricule_de(row, cols, ent), salarie_de(row, cols, ent)
        if (mat is None and sal is None) or est_ligne_total(mat, sal):
            continue
        for b in blocs:
            noms = rub or [k for k, j in b["cols"].items() if to_num(cell(row, j)) is not None and not isinstance(cell(row, j), (dt.date, dt.datetime))]
            dd = to_date(cell(row, b["cols"].get(db.get("date_debut_contrat")))) if db.get("date_debut_contrat") in b["cols"] else None
            df_ = to_date(cell(row, b["cols"].get(db.get("date_fin_contrat")))) if db.get("date_fin_contrat") in b["cols"] else None
            for k in noms:
                j = b["cols"].get(k)
                if j is None:
                    continue
                v = to_num(cell(row, j)) if not isinstance(cell(row, j), str) or cell(row, j).strip() else None
                if v is None or v == 0:
                    continue
                cellules.append((r, j))
                out.append(dict(fichier=f["fichier"], emplacement=f"{f.get('feuille') or ''} L{r+1} C{j+1}".strip(), type_document=f.get("type_document", "Export par période (blocs)"),
                                entite=f["entite"], periode_debut=b["periode"][0], periode_fin=b["periode"][1], matricule=mat, salarie=sal,
                                date_debut_contrat=dd, date_fin_contrat=df_, code_rubrique=None, libelle_rubrique=k, montant=round(v, 4), devise=f.get("devise", "EUR")))
                n += 1
    statut = double_lecture(f, rows, cellules)
    for o in out[start:]:
        o["statut_extraction"] = statut
    log(f"{f['fichier']} : {n} lignes Paie brute (format blocs, {len(blocs)} périodes : {blocs[0]['libelle'] if blocs else '—'} → {blocs[-1]['libelle'] if blocs else '—'}), lecture {statut}")
    if not f.get("totaux_imprimes"):
        log(f"{f['fichier']} : pas de total imprimé — contrôle V01-V03 impossible pour ce document")

def registre_blocs(f, params, out, comptages):
    """Même fichier « blocs » lu comme registre : un contrat par ligne × période où un champ contrat est renseigné."""
    rows, ent, blocs = lire_blocs(f)
    h = f["ligne_entete"] - 1; cols = f["colonnes"]; cb = {k: (" ".join(v.split()) if isinstance(v, str) else [" ".join(x.split()) for x in v]) for k, v in f.get("champs_bloc", {}).items()}
    start, vus = len(out), set()
    for r in range(h + 1, len(rows)):
        row = rows[r]
        mat, sal = matricule_de(row, cols, ent), salarie_de(row, cols, ent)
        if (mat is None and sal is None) or est_ligne_total(mat, sal):
            continue
        for b in blocs:
            g = lambda k: cell(row, b["cols"][cb[k]]) if isinstance(cb.get(k), str) and cb[k] in b["cols"] else None
            de, ds = to_date(g("date_entree")), to_date(g("date_sortie"))
            emploi, contrat = g("emploi"), g("contrat")
            if all(est_vide(x) for x in (emploi, contrat)) and de is None:
                continue
            key = (mat, de, None if est_vide(emploi) else str(emploi).strip())
            if key in vus:   # même contrat répété d'un bloc à l'autre : une seule ligne
                continue
            vus.add(key)
            out.append(dict(fichier=f["fichier"], emplacement=f"{f.get('feuille') or ''} L{r+1} ({b['libelle']})".strip(), type_registre=f.get("type_registre", "Historique des contrats"),
                            etablissement=None, entite_defaut=f.get("entite"), matricule=mat, salarie=sal, date_entree=de, date_sortie=ds,
                            emploi=None if est_vide(emploi) else " ".join(str(emploi).split()), departement=None, salaire_base=None, contrat=None if est_vide(contrat) else " ".join(str(contrat).split()),
                            statut=None, temps_travail=None, sexe=None, date_naissance=None, date_anciennete=None, clients={}, statut_extraction="Concordant"))
    comptages.append(dict(fichier=f["fichier"], lignes_document=len(out) - start))
    log(f"{f['fichier']} : {len(out)-start} contrats lus dans les blocs (registre)")

# ---------------------------------------------------------------- REGISTRE
def registre(f, params, out, comptages):
    rows = lire_tableau(f["chemin"], f.get("feuille"))
    h = f["ligne_entete"] - 1
    ent = rows[h]
    cols = f["colonnes"]
    contrat_cols = cols.get("contrat") or []
    if isinstance(contrat_cols, str):
        contrat_cols = [contrat_cols]
    utilisees = set()
    for k, v in cols.items():
        for x in (v if isinstance(v, list) else [v]):
            if x:
                utilisees.add(idx(ent, x))
    exclues = {norm(x) for x in DICO["colonnes_registre_exclues_par_defaut"]} | {norm(x) for x in f.get("colonnes_exclues", [])}
    clients = [i for i, x in enumerate(ent) if x is not None and i not in utilisees and norm(x) not in exclues]
    cellules, n, start = [], 0, len(out)
    # registre « Liste au jj/mm/aaaa » : date de la photo (le poste lu est celui à cette date)
    m_ = re.search(r"(\d{1,2})/(\d{1,2})/(\d{4})", f.get("type_registre", "")) if str(f.get("type_registre", "")).startswith("Liste") else None
    date_liste = dt.date(int(m_.group(3)), int(m_.group(2)), int(m_.group(1))) if m_ else (to_date(f.get("date_liste")) if f.get("date_liste") else None)
    def txt(row, k):
        if not cols.get(k):
            return None
        v = cell(row, idx(ent, cols[k]))
        return None if est_vide(v) else " ".join(str(v).split())
    for r in range(h + 1, len(rows)):
        row = rows[r]
        mat, sal = matricule_de(row, cols, ent), salarie_de(row, cols, ent)
        if mat is None and sal is None:
            continue
        if sum(1 for c in row if not est_vide(c)) <= 1:
            log(f"{f['fichier']} ligne {r+1} : ligne de titre/section ignorée ({sal or mat!r})")
            continue
        contrat = " / ".join(" ".join(str(cell(row, idx(ent, c))).split()) for c in contrat_cols if not est_vide(cell(row, idx(ent, c)))) or None
        sexe = txt(row, "sexe")
        if sexe:
            s = norm(sexe)
            sexe = "F" if s[:1] == "F" or s.startswith("MME") or s.startswith("MADAME") else ("H" if s[:1] in ("M", "H") else sexe)
        d = dict(fichier=f["fichier"], emplacement=f"{f.get('feuille') or ''} L{r+1}".strip(), type_registre=f.get("type_registre", "Historique des contrats"),
                 date_liste=date_liste,
                 etablissement=txt(row, "etablissement"), entite_defaut=f.get("entite"), matricule=mat, salarie=sal,
                 date_entree=to_date(cell(row, idx(ent, cols["date_entree"]))) if cols.get("date_entree") else None,
                 date_sortie=to_date(cell(row, idx(ent, cols["date_sortie"]))) if cols.get("date_sortie") else None,
                 emploi=txt(row, "emploi"), departement=txt(row, "departement"), salaire_base=(to_num(cell(row, idx(ent, cols["salaire_base"]))) if cols.get("salaire_base") else None), contrat=contrat, statut=txt(row, "statut"), temps_travail=txt(row, "temps_travail"), sexe=sexe,
                 date_naissance=to_date(cell(row, idx(ent, cols["date_naissance"]))) if cols.get("date_naissance") else None,
                 date_anciennete=to_date(cell(row, idx(ent, cols["date_anciennete"]))) if cols.get("date_anciennete") else None,
                 clients={" ".join(str(ent[i]).split()): (cell(row, i) if not est_vide(cell(row, i)) else None) for i in clients})
        if d["date_entree"] is None:
            log(f"{f['fichier']} ligne {r+1} : date d'entrée absente ({sal})")
        for k in ("date_entree", "date_sortie", "date_naissance", "date_anciennete"):
            if cols.get(k):
                raw = cell(row, idx(ent, cols[k]))
                if raw not in (None, "") and to_date(raw) is None and to_num(raw) is not None:
                    log(f"{f['fichier']} ligne {r+1} ({sal}) : {cols[k]!r} contient un nombre ({raw}) — ligne décalée ?", bloquant=True)
        cellules += [(r, c) for c in utilisees if c is not None]
        out.append(d); n += 1
    statut = double_lecture(f, rows, cellules)
    for o in out[start:]:
        o["statut_extraction"] = statut
    # comptage indépendant des lignes du document (seconde lecture)
    try:
        rows2 = lire_tableau_independant(f["chemin"], f.get("feuille")) or rows
    except Exception:
        rows2 = rows
    ent2 = rows2[h]
    im = idx(ent2, cols["matricule"]) if cols.get("matricule") else None
    isal = idx(ent2, cols["salarie"]) if cols.get("salarie") else (idx(ent2, cols["nom"]) if cols.get("nom") else None)
    nb_doc = sum(1 for r in rows2[h + 1:] if (not est_vide(cell(r, im)) or not est_vide(cell(r, isal))) and sum(1 for c in r if not est_vide(c)) > 1)
    comptages.append(dict(fichier=f["fichier"], lignes_document=nb_doc))
    log(f"{f['fichier']} : {n} lignes Registre brut ({len(clients)} colonnes client conservées), lecture {statut}")

def contrats(f, params, out, comptages):
    """Fichier des contrats de travail (une ligne par contrat) : nature du contrat, dates, motif."""
    rows = lire_tableau(f["chemin"], f.get("feuille"))
    h = f["ligne_entete"] - 1; ent = rows[h]; cols = f["colonnes"]
    utilisees = {idx(ent, v) for v in cols.values() if v}
    exclues = {norm(x) for x in DICO["colonnes_registre_exclues_par_defaut"]} | {norm(x) for x in f.get("colonnes_exclues", [])}
    clients = [i for i, x in enumerate(ent) if x is not None and i not in utilisees and norm(x) not in exclues]
    cellules, start = [], len(out)
    for r in range(h + 1, len(rows)):
        row = rows[r]
        mat, sal = matricule_de(row, cols, ent), salarie_de(row, cols, ent)
        if mat is None and sal is None:
            continue
        if sum(1 for c in row if not est_vide(c)) <= 1:
            log(f"{f['fichier']} ligne {r+1} : ligne de titre/section ignorée"); continue
        g = lambda k: cell(row, idx(ent, cols[k])) if cols.get(k) else None
        out.append(dict(fichier=f["fichier"], emplacement=f"{f.get('feuille') or ''} L{r+1}".strip(), entite_defaut=f.get("entite"),
                        matricule=mat, salarie=sal, contrat=None if est_vide(g("contrat")) else " ".join(str(g("contrat")).split()),
                        date_debut=to_date(g("date_debut")), date_fin=to_date(g("date_fin")),
                        motif=None if est_vide(g("motif")) else str(g("motif")).strip(),
                        clients={" ".join(str(ent[i]).split()): (cell(row, i) if not est_vide(cell(row, i)) else None) for i in clients}))
        cellules += [(r, c) for c in utilisees if c is not None]
    statut = double_lecture(f, rows, cellules)
    for o in out[start:]:
        o["statut_extraction"] = statut
    try:
        rows2 = lire_tableau_independant(f["chemin"], f.get("feuille")) or rows
    except Exception:
        rows2 = rows
    ent2 = rows2[h]
    im = idx(ent2, cols["matricule"]) if cols.get("matricule") else None
    isal = idx(ent2, cols["salarie"]) if cols.get("salarie") else (idx(ent2, cols["nom"]) if cols.get("nom") else None)
    nb_doc = sum(1 for r in rows2[h + 1:] if (not est_vide(cell(r, im)) or not est_vide(cell(r, isal))) and sum(1 for c in r if not est_vide(c)) > 1)
    comptages.append(dict(fichier=f["fichier"], lignes_document=nb_doc))
    log(f"{f['fichier']} : {len(out)-start} lignes Contrats brut, lecture {statut}")

def affectations(f, params, out):
    rows = lire_tableau(f["chemin"], f.get("feuille"))
    h = f["ligne_entete"] - 1; ent = rows[h]; cols = f["colonnes"]
    ia = idx(ent, cols["affectation"]); ie = idx(ent, cols["exercice"]) if cols.get("exercice") else None
    n = 0
    for r in range(h + 1, len(rows)):
        row = rows[r]
        mat, sal = matricule_de(row, cols, ent), salarie_de(row, cols, ent)
        if mat is None and sal is None:
            continue
        a = cell(row, ia)
        if est_vide(a):
            continue
        out.append(dict(fichier=f["fichier"], emplacement=f"{f.get('feuille') or ''} L{r+1}".strip(), entite_defaut=f.get("entite"), etablissement=None,
                        exercice=str(cell(row, ie)).strip() if ie is not None else f["exercice"], matricule=mat, salarie=sal, affectation=str(a).strip()))
        n += 1
    log(f"{f['fichier']} : {n} lignes d'affectation")

def main(cfg_path, out_dir):
    cfg = json.loads(Path(cfg_path).read_text(encoding="utf-8"))
    base = Path(cfg_path).parent
    out_dir = Path(out_dir); out_dir.mkdir(parents=True, exist_ok=True)
    params = cfg["parametres"]
    paie, reg, aff, totaux, comptages, ctr = [], [], [], [], [], []
    for f in cfg["fichiers"]:
        f["chemin"] = str((base / f["chemin"]).resolve()) if not Path(f["chemin"]).is_absolute() else f["chemin"]
        role = f["role"]
        try:
            if role == "paie" and f.get("format", "colonnes") == "colonnes":
                paie_colonnes(f, params, paie, totaux)
            elif role == "paie" and f.get("format") == "blocs":
                paie_blocs(f, params, paie, totaux)
            elif role == "registre" and f.get("format") == "blocs":
                registre_blocs(f, params, reg, comptages)
            elif role == "paie":
                paie_rubriques(f, params, paie, totaux)
            elif role == "registre":
                registre(f, params, reg, comptages)
            elif role == "affectations":
                affectations(f, params, aff)
            elif role == "contrats":
                contrats(f, params, ctr, comptages)
            else:
                log(f"{f['fichier']} : rôle inconnu {role!r}", bloquant=True)
        except KeyError as e:
            log(f"{f['fichier']} : {e}", bloquant=True)
    ser = lambda o: o.isoformat() if isinstance(o, (dt.date, dt.datetime)) else str(o)
    for nom, data in (("paie_brute", paie), ("registre_brut", reg), ("affectations_brut", aff), ("contrats_brut", ctr), ("totaux_documents", totaux), ("comptages_registres", comptages)):
        (out_dir / f"{nom}.json").write_text(json.dumps(data, ensure_ascii=False, default=ser), encoding="utf-8")
    # rubriques rencontrées (pour la table de classement)
    rubs = sorted({(p["entite"], p["code_rubrique"] or p["libelle_rubrique"]) for p in paie})
    (out_dir / "rubriques_rencontrees.json").write_text(json.dumps(rubs, ensure_ascii=False), encoding="utf-8")
    (out_dir / "extraction_log.md").write_text("# Journal d'extraction\n\n" + "\n".join(LOG) + "\n", encoding="utf-8")
    print("\n".join(LOG))
    print(f"\nPaie brute : {len(paie)} lignes | Registre brut : {len(reg)} | Contrats : {len(ctr)} | Affectations : {len(aff)} | Totaux lus : {len(totaux)}")
    if BLOQUANT:
        print(f"\n⛔ {len(BLOQUANT)} anomalie(s) bloquante(s) — ne pas générer le classeur avant résolution.")
        sys.exit(2)

if __name__ == "__main__":
    main(sys.argv[1], sys.argv[2])
