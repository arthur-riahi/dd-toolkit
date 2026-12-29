"""
MODÈLE DE LECTEUR PAR BAILLEUR — copier ce fichier en lecteurs/<bailleur>.py (sans « _ » au début).

Un lecteur extrait les champs d'un format de contrat connu, sans passer par le modèle :
rapide, gratuit, et vérifié ensuite par verifier_contrats.py comme toute autre extraction.

Règles :
- SIGNATURES : expressions (sans accents, minuscules) qui identifient le format ; toutes doivent
  être présentes dans le texte pour que le lecteur s'applique.
- extraire() ne renvoie QUE ce qu'il lit avec certitude ; un champ non trouvé est omis
  (l'assistant le complétera ou posera la question). Ne jamais mettre de valeur par défaut,
  sauf règle métier explicite (ex. valeur_residuelle_ht = 0 pour une LLD), à déclarer dans « deduits ».
- Tester le lecteur sur au moins 3 PDF du bailleur avant de le conserver.
"""
from lecteurs._outils import montant_apres, date_apres, entier_apres, immat_nom_fichier  # noqa: F401

NOM = "Modèle (exemple, inactif)"
SIGNATURES = ["__ce_modele_ne_s_applique_jamais__"]


def extraire(texte, fichier):
    champs = {
        "bailleur": None,            # ex. "Crédit Mutuel Leasing (CIC Leasing)"
        "type_contrat": None,        # ex. "Crédit-bail"
        "loyer_ht": montant_apres(texte, r"loyer\s+mensuel\s+HT"),
        "duree_mois": entier_apres(texte, r"dur[ée]e"),
        "date_debut": date_apres(texte, r"mise [àa] disposition"),
        "periodicite": None,
        "valeur_residuelle_ht": montant_apres(texte, r"option d.achat"),
    }
    deduits = {}  # ex. {"periodicite": "48 échéances mensuelles"}
    return {k: v for k, v in champs.items() if v is not None}, deduits
