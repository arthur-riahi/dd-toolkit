#!/usr/bin/env python3
"""
Vérifie contrats.json contre le texte des PDF et détecte les anomalies.

1. Double lecture : la valeur lue par l'assistant est confrontée à une seconde lecture
   indépendante (lecture_independante.py : libellés + échéancier). Une valeur n'est
   « certaine » que si les deux lectures concordent sans ambiguïté, ou si l'utilisateur
   l'a validée. Sinon elle est RETIRÉE du tableau et placée dans « a_confirmer ».
2. Normalisation : marque / modèle, décisions communes à tout le dossier.
3. Anomalies : incohérences internes à un contrat et entre contrats.

Usage : python verifier_contrats.py <dossier_travail>
  lit    <dossier_travail>/contrats.json et <dossier_travail>/texte/*.txt
  écrit  <dossier_travail>/contrats.json (enrichi : verif, statut_verification)
         <dossier_travail>/decisions.json (décisions valables pour tout le dossier)
         <dossier_travail>/anomalies.md  (à présenter à l'utilisateur AVANT la génération)
"""
import json
import re
import sys
import unicodedata
from collections import defaultdict
from datetime import date, datetime
from pathlib import Path

INDISPENSABLES = ["bailleur", "entite_preneuse", "type_contrat", "date_debut", "duree_mois",
                  "loyer_ht", "periodicite", "valeur_residuelle_ht"]
A_PROUVER = INDISPENSABLES + ["immatriculation", "valeur_initiale_ht"]
NUMERIQUES = {"loyer_ht", "valeur_residuelle_ht", "valeur_initiale_ht", "duree_mois", "date_debut"}
MOIS = {"janvier": 1, "fevrier": 2, "mars": 3, "avril": 4, "mai": 5, "juin": 6, "juillet": 7,
        "aout": 8, "septembre": 9, "octobre": 10, "novembre": 11, "decembre": 12}
IMMAT_RE = re.compile(r"([A-HJ-NP-TV-Z]{2})[\s\-]?(\d{3})[\s\-]?([A-HJ-NP-TV-Z]{2})")


def norm(s):
    s = unicodedata.normalize("NFD", str(s).lower())
    s = "".join(c for c in s if unicodedata.category(c) != "Mn")
    return re.sub(r"\s+", " ", s).strip()


def nombres(txt):
    """Tous les nombres d'un texte, formats FR et EN (19 562,00 / 19562.00 / 19.562,00)."""
    out = set()
    for m in re.finditer(r"\d[\d \u00a0\u202f.,]*", txt):
        t = m.group(0).strip(" .,").replace("\u00a0", " ").replace("\u202f", " ")
        cands = {t.replace(" ", "")}
        for c in list(cands):
            if "," in c:
                cands.add(c.replace(".", "").replace(",", "."))
            if re.fullmatch(r"\d{1,3}(\.\d{3})+", c):
                cands.add(c.replace(".", ""))
        for c in cands:
            try:
                out.add(float(c))
            except ValueError:
                pass
        for part in re.split(r"\s+", t):            # nombres isolés collés par des espaces
            try:
                out.add(float(part.replace(",", ".")))
            except ValueError:
                pass
    return out


def dates(txt):
    out = set()
    for d, m, y in re.findall(r"\b(\d{1,2})[/.\-](\d{1,2})[/.\-](\d{2,4})\b", txt):
        y = int(y) + (2000 if len(y) == 2 else 0)
        try:
            out.add(date(y, int(m), int(d)))
        except ValueError:
            pass
    for d, mo, y in re.findall(r"\b(\d{1,2})(?:er)?\s+([a-z]+)\s+(\d{4})", norm(txt)):
        if mo in MOIS:
            try:
                out.add(date(int(y), MOIS[mo], int(d)))
            except ValueError:
                pass
    return out


def to_date(v):
    if isinstance(v, date):
        return v
    try:
        return datetime.strptime(str(v)[:10], "%Y-%m-%d").date()
    except ValueError:
        return None


def valeur_dans_extrait(champ, valeur, extrait):
    if valeur is None:
        return True
    if champ in ("loyer_ht", "valeur_residuelle_ht", "valeur_initiale_ht", "duree_mois"):
        v = float(valeur)
        return any(abs(v - x) <= 0.011 for x in nombres(extrait)) or (v == 0 and champ == "valeur_residuelle_ht")
    if champ == "date_debut":
        return to_date(valeur) in dates(extrait)
    if champ == "immatriculation":
        return "-".join(IMMAT_RE.search(norm(valeur).upper()).groups()) in \
            {"-".join(m) for m in IMMAT_RE.findall(extrait.upper())} if IMMAT_RE.search(str(valeur).upper()) else False
    if champ == "periodicite":
        racine = {"Mensuel": "mensu", "Trimestriel": "trimest", "Semestriel": "semest", "Annuel": "annu"}.get(valeur, "")
        return racine in norm(extrait) or "par mois" in norm(extrait) and valeur == "Mensuel"
    if champ == "type_contrat":
        cles = {"Crédit-bail": ["credit-bail", "credit bail", "leasing", "credit-preneur"],
                "LOA": ["option d'achat", "loa"], "LLD": ["longue duree", "lld"],
                "Location financière": ["location financiere", "location"], "Autre": [""]}.get(valeur, [])
        return any(k in norm(extrait) for k in cles)
    # texte libre (bailleur, entité) : au moins un mot significatif présent
    mots = [w for w in re.findall(r"[a-z0-9]{3,}", norm(valeur)) if w not in {"sas", "sarl", "groupe", "les", "des"}]
    return any(w in norm(extrait) for w in mots) if mots else True


NUM_TOL = {"loyer_ht": 0.011, "valeur_residuelle_ht": 0.011, "valeur_initiale_ht": 0.011,
           "premier_loyer_majore_ht": 0.011}
BONUS_CONTROLES = ["valeur_initiale_ht", "premier_loyer_majore_ht", "immatriculation"]


def egal(champ, a, b):
    if a is None or b is None:
        return False
    if champ in NUM_TOL:
        return abs(float(a) - float(b)) <= NUM_TOL[champ]
    if champ == "duree_mois":
        return int(a) == int(b)
    if champ == "date_debut":
        return str(a)[:10] == str(b)[:10]
    if champ == "bailleur":
        return norm(a) == norm(b) or norm(a) in norm(b) or norm(b) in norm(a)
    return norm(a) == norm(b)


def valide_utilisateur(ct, champ):
    return "utilisateur" in norm((ct.get("deduits") or {}).get(champ, ""))


def confronter(ct, cands, texte_brut):
    """Confronte chaque champ à la seconde lecture. Renvoie {champ: statut} et met à jour
    ct (valeur retirée si non certaine, détail dans ct['a_confirmer'])."""
    verif, a_conf = {}, dict(ct.get("a_confirmer") or {})
    for champ in INDISPENSABLES + BONUS_CONTROLES:
        val = ct.get(champ)
        if val in (None, "") and champ in a_conf:          # valeur déjà retirée lors d'un passage précédent
            continue
        if valide_utilisateur(ct, champ):
            verif[champ] = "Certain (validé par l'utilisateur)"
            a_conf.pop(champ, None)
            continue
        c = cands.get(champ, [])
        distincts = []
        for v, _src in c:
            if not any(egal(champ, v, d) for d in distincts):
                distincts.append(v)
        sources = sorted({src for _v, src in c})
        motif = None
        if champ == "entite_preneuse":
            # pas de seconde lecture structurée : le libellé doit figurer dans le texte, ou avoir été harmonisé par l'utilisateur
            if val in (None, ""):
                motif = "non trouvée"
            elif not valeur_dans_extrait(champ, val, texte_brut):
                motif = "libellé absent du PDF"
        elif val in (None, ""):
            if champ in INDISPENSABLES:
                motif = "non trouvé par l'assistant" + (f" ; la seconde lecture propose {distincts}" if distincts else "")
            elif distincts:
                motif = f"non renseigné par l'assistant ; la seconde lecture propose {distincts}"
        elif not distincts:
            motif = "une seule lecture (la seconde lecture ne retrouve pas ce champ dans le PDF)"
            if champ == "immatriculation" and "fichier" in norm((ct.get("deduits") or {}).get(champ, "")):
                motif = "reprise du nom de fichier, à valider"
        elif len(distincts) > 1:
            motif = f"le PDF contient plusieurs valeurs possibles : {distincts} ({', '.join(sources)})"
        elif not egal(champ, val, distincts[0]):
            motif = f"les deux lectures divergent : l'assistant {val} / seconde lecture {distincts[0]} ({', '.join(sources)})"
        if motif is None:
            verif[champ] = "Certain" if val not in (None, "") else "Absent"
            a_conf.pop(champ, None)
        else:
            if val in (None, "") and champ not in INDISPENSABLES and not distincts:
                continue                                      # bonus absent partout : rien à signaler
            verif[champ] = "À confirmer"
            a_conf[champ] = {"valeur_lue": val, "candidats": distincts, "motif": motif}
            ct[champ] = None                                  # jamais de valeur non certaine dans le tableau
    ct["a_confirmer"] = a_conf
    return verif


# ---------------------------------------------------------------- marque / modèle
MODELE_MARQUE = {
    "PEUGEOT": ["PARTNER", "EXPERT", "BOXER", "RIFTER", "TRAVELLER", "108", "208", "2008", "308", "3008", "408", "508", "5008"],
    "RENAULT": ["CLIO", "CAPTUR", "MEGANE", "ZOE", "KANGOO", "EXPRESS", "TRAFIC", "TRAFFIC", "MASTER", "TWINGO", "ARKANA", "AUSTRAL", "SCENIC", "KADJAR"],
    "CITROEN": ["BERLINGO", "JUMPY", "JUMPER", "C3", "E-C3", "C4", "C5"],
    "FORD": ["PUMA", "TRANSIT", "FIESTA", "FOCUS", "KUGA", "RANGER"],
    "OPEL": ["COMBO", "CORSA", "VIVARO", "MOVANO", "ASTRA", "MOKKA"],
    "TOYOTA": ["PROACE", "YARIS", "COROLLA", "RAV4", "HILUX", "C-HR"],
    "VOLKSWAGEN": ["CRAFTER", "TRANSPORTER", "CADDY", "GOLF", "POLO", "T-ROC", "TIGUAN", "ID.3", "ID.4"],
    "DACIA": ["SANDERO", "DUSTER", "JOGGER", "SPRING", "DOKKER"],
    "FIAT": ["DOBLO", "DUCATO", "500", "PANDA", "TIPO"],
    "AUDI": ["A1", "A3", "A4", "A6", "Q2", "Q3", "Q5", "Q7", "Q8"],
    "BMW": ["X1", "X2", "X3", "X5", "IX1", "IX2", "IX3"],
    "TESLA": ["MODEL 3", "MODEL Y", "MODEL S", "MODEL X"],
    "HONDA": ["NT1100", "CIVIC", "JAZZ", "HR-V"],
}
MARQUES = sorted(MODELE_MARQUE, key=len, reverse=True) + ["MERCEDES", "NISSAN", "KIA", "HYUNDAI", "SKODA", "SEAT",
                                                          "IVECO", "PIAGGIO", "YAMAHA", "LAND ROVER", "VOLVO", "MG"]


def normaliser_vehicule(ct):
    brut = ct.get("marque") or ""
    mod = ct.get("modele") or ""
    if not brut and ct.get("marque_modele"):
        mm = re.sub(r"[/]+", " ", str(ct["marque_modele"]).upper())
        mm = re.sub(r"\s+", " ", mm).strip()
        brut = next((m for m in MARQUES if mm.startswith(m)), mm.split(" ")[0])
        mod = mm[len(brut):].strip(" -")
    mod = re.sub(r"\s+", " ", str(mod).upper()).strip(" -/")
    if brut:
        mod = re.sub(r"^" + re.escape(brut.upper()) + r"\s*", "", mod)
        mod = re.sub(r"\b" + re.escape(brut.upper()) + r"\b", "", mod).strip()
    moitie = len(mod) // 2
    if len(mod) > 6 and mod[:moitie].strip() == mod[moitie:].strip():   # « NT1100 DR-ED NT1100 DR-ED »
        mod = mod[:moitie].strip()
    ct["marque"] = brut.upper().strip() or None
    ct["modele"] = mod or None
    ct.pop("marque_modele", None)
    if ct["marque"] and ct["modele"]:
        for marque, modeles in MODELE_MARQUE.items():
            if marque != ct["marque"] and any(re.search(r"\b" + re.escape(m) + r"\b", ct["modele"]) for m in modeles):
                return f"marque {ct['marque']} incompatible avec le modèle {ct['modele']} (modèle {marque})"
    return None




def fmt(x):
    return f"{x:,.0f}".replace(",", " ") if isinstance(x, (int, float)) else str(x)


def main():
    work = Path(sys.argv[1])
    contrats = json.loads((work / "contrats.json").read_text(encoding="utf-8"))
    import subprocess
    subprocess.run([sys.executable, str(Path(__file__).with_name("lecture_independante.py")), str(work)],
                   check=True, capture_output=True)
    lecture = json.loads((work / "lecture_independante.json").read_text(encoding="utf-8"))
    bloquant, confirmer, info = [], [], []

    for ct in contrats:
        f = ct.get("fichier_source", "?")
        tfile = work / "texte" / (Path(f).stem + ".txt")
        texte_brut = tfile.read_text(encoding="utf-8") if tfile.exists() else ""
        cands = lecture.get(Path(f).stem, {})
        verif = confronter(ct, cands, texte_brut)
        pb_vehicule = normaliser_vehicule(ct)
        if pb_vehicule:
            confirmer.append(f"`{f}` — {pb_vehicule}.")
        ct["verif"] = verif
        ct["verif"] = verif
        pb = ct["a_confirmer"]
        ct["statut_verification"] = "Certain" if not any(k in INDISPENSABLES for k in pb) else "À confirmer"
        for champ, d in pb.items():
            (bloquant if champ in INDISPENSABLES else confirmer).append(
                f"`{f}` — {champ} : {d['motif']} (valeur lue par l'assistant : {d['valeur_lue']}) → case laissée vide")

        # cohérences internes
        L, D, VR, VI = ct.get("loyer_ht"), ct.get("duree_mois"), ct.get("valeur_residuelle_ht"), ct.get("valeur_initiale_ht")
        per = {"Mensuel": 1, "Trimestriel": 3, "Semestriel": 6, "Annuel": 12}.get(ct.get("periodicite"))
        lm = L / per if L and per else None
        if lm and D and VI and "premier_loyer_majore_ht" not in ct.get("a_confirmer", {}):
            eng = lm * D + (VR or 0) + (ct.get("premier_loyer_majore_ht") or 0)
            if VI > eng * 1.001:
                confirmer.append(f"`{f}` — montant initial ({fmt(VI)}) > loyers + 1er loyer majoré + VR ({fmt(eng)}) : un chiffre est probablement mal lu.")
            elif eng > VI * 1.6:
                confirmer.append(f"`{f}` — loyers + VR ({fmt(eng)}) > 1,6 × montant initial ({fmt(VI)}) : loyer TTC pris pour HT, ou périodicité erronée ?")
            ratio = lm / VI
            if not (0.012 <= ratio <= 0.045):
                confirmer.append(f"`{f}` — loyer mensuel = {ratio:.1%} du montant initial (usuel 1,5–3 %) : vérifier la périodicité et le HT/TTC.")
        if L and ct.get("loyer_ttc"):
            r = ct["loyer_ttc"] / L
            if abs(r - 1.2) > 0.03 and abs(r - 1.0) > 0.01:
                confirmer.append(f"`{f}` — loyer TTC / HT = {r:.2f} (attendu 1,20) : vérifier que le loyer retenu est bien HT et hors prestations.")
            if abs(r - 1.0) <= 0.01:
                confirmer.append(f"`{f}` — loyer HT = loyer TTC : l'un des deux est mal lu.")
        dd, dfc = to_date(ct.get("date_debut")), to_date(ct.get("date_fin_contractuelle"))
        if dd and D and dfc:
            m = dd.month - 1 + int(D)
            fin = date(dd.year + m // 12, m % 12 + 1, 1)
            if abs((dfc - fin).days) > 45:
                confirmer.append(f"`{f}` — date de fin du contrat ({dfc:%d/%m/%Y}) ≠ début + durée ({fin:%m/%Y}).")
        if dd and dd > date.today():
            info.append(f"`{f}` — contrat non démarré (début {dd:%d/%m/%Y}).")
        if D and (D > 84 or D < 12):
            confirmer.append(f"`{f}` — durée inhabituelle : {D} mois.")
        if ct.get("type_contrat") == "LLD" and (VR or 0) != 0:
            confirmer.append(f"`{f}` — LLD avec une valeur résiduelle de {fmt(VR)} : une LLD n'a normalement pas d'option d'achat.")
        m_nom = IMMAT_RE.search(f.upper())
        imm = ct.get("immatriculation")
        if m_nom and imm and "-".join(m_nom.groups()) != str(imm).upper().replace(" ", ""):
            confirmer.append(f"`{f}` — immatriculation lue dans le contrat ({imm}) ≠ nom du fichier ({'-'.join(m_nom.groups())}).")

    # cohérences entre contrats
    ent = defaultdict(set)
    for ct in contrats:
        ent[ct.get("siren") or "?"].add(ct.get("entite_preneuse"))
    libelles = sorted({ct.get("entite_preneuse") for ct in contrats if ct.get("entite_preneuse")})
    if len(libelles) > 1:
        confirmer.append("Libellés d'entité preneuse différents : " + " / ".join(f"« {x} »" for x in libelles)
                         + ". S'agit-il de la même entité ? Si oui, quel libellé retenir ?")
    for cle in ("immatriculation", "numero_contrat"):
        vus = defaultdict(list)
        for ct in contrats:
            if ct.get(cle):
                vus[str(ct[cle]).upper().replace(" ", "")].append(ct.get("fichier_source"))
        for v, fs in vus.items():
            if len(fs) > 1:
                confirmer.append(f"{cle} {v} présent dans plusieurs PDF : {', '.join(fs)} (doublon ou avenant ?).")
    # véhicules identiques = même bailleur, même modèle, même durée ET même montant financé (±2 %)
    groupes = defaultdict(list)
    for ct in contrats:
        if ct.get("modele") and ct.get("duree_mois") and ct.get("loyer_ht") and ct.get("valeur_initiale_ht"):
            groupes[(ct.get("marque"), norm(ct["modele"])[:12], ct["duree_mois"], ct.get("bailleur"),
                     round(ct["valeur_initiale_ht"] / 500))].append(ct)
    for g in groupes.values():
        if len(g) >= 3:
            loyers = sorted(c["loyer_ht"] for c in g)
            med = loyers[len(loyers) // 2]
            for c in g:
                if abs(c["loyer_ht"] - med) / med > 0.02:
                    confirmer.append(f"`{c['fichier_source']}` — loyer {fmt(c['loyer_ht'])} très différent des véhicules identiques du même bailleur (médiane {fmt(med)}).")

    # décisions / alertes répétées sur de nombreux contrats → une seule fois, au niveau du dossier
    dec_path = work / "decisions.json"
    globales = json.loads(dec_path.read_text(encoding="utf-8")) if dec_path.exists() else []
    compte = defaultdict(int)
    for ct in contrats:
        for x in set((ct.get("alertes") or []) + (ct.get("decisions") or [])):
            compte[x] += 1
    seuil = max(3, len(contrats) // 3)
    repetees = {x for x, k in compte.items() if k >= seuil}
    for x in sorted(repetees):
        if x not in globales:
            globales.append(f"{x} ({compte[x]} contrats)")
    for ct in contrats:
        ct["alertes"] = [x for x in ct.get("alertes") or [] if x not in repetees]
        ct["decisions"] = [x for x in ct.get("decisions") or [] if x not in repetees]
        for a in ct["alertes"]:
            info.append(f"`{ct.get('fichier_source')}` — {a}")
    dec_path.write_text(json.dumps(globales, ensure_ascii=False, indent=1), encoding="utf-8")

    (work / "contrats.json").write_text(json.dumps(contrats, ensure_ascii=False, indent=1), encoding="utf-8")
    md = ["# Anomalies et points à confirmer", "",
          f"{len(contrats)} contrats · {sum(c['statut_verification'] == 'Certain' for c in contrats)} entièrement certains (double lecture concordante)", ""]
    if globales:
        md.append("## Décisions communes à tout le dossier")
        md += [f"- {x}" for x in globales]
        md.append("")
    for titre, lst in (("À confirmer — champ indispensable non certain (case laissée vide)", bloquant),
                       ("À confirmer — incohérences détectées", confirmer),
                       ("Information", info)):
        md.append(f"## {titre} ({len(lst)})")
        md += [f"- {x}" for x in lst] or ["- Aucun"]
        md.append("")
    (work / "anomalies.md").write_text("\n".join(md), encoding="utf-8")
    print("\n".join(md))


if __name__ == "__main__":
    main()
