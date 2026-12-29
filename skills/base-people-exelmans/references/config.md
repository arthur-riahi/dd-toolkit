# config.json — schéma et règles

Le config décrit **tout ce que l'outil ne doit pas deviner**. Il est rédigé par l'assistant après le scan, puis validé par l'analyste.

## Structure

```json
{
  "dossier": "Projet X",
  "parametres": {
    "exercices": [{"libelle": "FY24", "debut": "2024-01-01", "fin": "2024-12-31"},
                  {"libelle": "9m25", "debut": "2025-01-01", "fin": "2025-09-30"}],
    "entites": [{"code": "FR", "raison_sociale": "X France SAS", "devise": "EUR"},
                {"code": "CH", "raison_sociale": "X Suisse SA", "devise": "CHF"}],
    "base_horaire_annuelle": 1820,
    "base_jours_annuelle": 220,
    "devise_reporting": "EUR",
    "taux_change": [{"devise": "TND", "exercice": "FY24", "taux": 3.3676}],
    "smic_horaire": [{"annee": 2024, "taux": 11.65}],
    "seuils": {"taux_charges_min": 0.10, "taux_charges_max": 0.50, "non_trouves_max": 0.05,
               "brut_etp_min": 15000, "brut_etp_max": 200000, "tolerance_totaux": 0.01},
    "classement_rubriques": {"BRUT": "Brut", "COTIPAT": "Charges patronales", "PRESENCE": "Heures"},
    "classement_rubriques_par_entite": {"TN|10120": "Ignoré"},
    "classement_par_defaut": "Ignoré",
    "signes_rubriques": {"Brut": -1},
    "classement_contrats": {"Temps partiel / CDI": "CDI"},
    "classement_statuts": {"Pas de statut professionnel": "Employé"},
    "couverture": {"CH|FY24": {"debut": "2024-01-01", "fin": "2024-03-31"}},
    "perimetre": ["FR|FY24", "FR|9m25", "CH|FY24", "CH|9m25"]
  },
  "mapping_postes": {"Responsable Back Office": ["Personnel support", "Finance"]},
  "fichiers": [ ... ]
}
```

- `taux_change` : **1 unité de devise de reporting = taux × devise** (ex. 1 EUR = 3,3676 TND). Taux moyen de l'exercice, fourni par l'analyste ou la data room. Ajouter `"nature": "Moyen" | "Spot" | "Clôture"` (affichée dans Paramètres). Un taux manquant pour une société en devise = contrôle bloquant (cellules en erreur dans la Base people).
- `couverture` (optionnel) : période réellement couverte par les données d'une entité pour un exercice (« ENT|EXO »), quand elle est plus courte que l'exercice (3 mois disponibles sur 12, exercice en cours). Sert aux mois de l'ETP et à l'annualisation du brut / ETP. `attendu: false` possible.
- `perimetre` (optionnel) : liste des « ENT|EXO » attendus ; les autres combinaisons sont « Attendu = Non » (pas d'alerte « société × exercice attendu sans paie »). Sans `perimetre`, tout est attendu.
- `mapping_postes` (optionnel, niveau racine) : intitulé de poste → [EA Map. 1, EA Map. 2]. Pré-remplit l'onglet Mapping fonction comme une proposition (orange). En pratique, le mapping est proposé à l'étape 7 (dialogue avec l'analyste, `appliquer_mapping.py`).
- `base_jours_annuelle` (optionnel, 220 par défaut) : base d'un ETP pour les salariés dont le livre de paie donne des jours (rubrique classée « Jours », ex. forfait jours). Jamais de conversion heures ↔ jours.
- Sans colonne matricule (`colonnes` sans `matricule`), l'identifiant est `NOM:<nom normalisé>`.
- `smic_horaire` : reporté sur chaque exercice (année de clôture) dans Paramètres ; sert au contrôle des salaires sous le SMIC (EUR uniquement). Valeurs à vérifier ; laisser `null` si inconnue.
- `brut_etp_min` / `brut_etp_max` (15 000 / 200 000 par défaut) : seuils de cohérence du brut / ETP annualisé (cellules rouges de la Base people et contrôle).
- `classement_rubriques` : clé = code de rubrique s'il existe, sinon libellé. Ce qui n'est ni dans le config ni dans `dictionnaire.json` prend `classement_par_defaut` (absent → « À classer », contrôle bloquant). Ne mettre `classement_par_defaut: "Ignoré"` que si les rubriques Brut / Charges / Heures ont toutes été identifiées explicitement.
- `signes_rubriques` : clé = rubrique (code ou libellé), valeur -1 si le document présente ce montant en négatif.
- `tolerance_totaux` : écart toléré entre total imprimé et somme des lignes, en devise. 0,01 par défaut ; monter à ~1 seulement pour des arrondis de devise documentés (ex. dinars à 3 décimales), jamais pour masquer un écart.

## Fichiers de paie

### Fichier multi-entités / multi-exercices (compilation, export groupe)

```json
{"fichier": "Livres compilés [Compilation LDP]", "chemin": "...", "feuille": "Compilation LDP", "role": "paie", "format": "colonnes",
 "type_document": "Livres de paie compilés (source secondaire)", "ligne_entete": 1,
 "colonne_entite": "Entité", "entites": {"Société A": "A", "Société B": "B", "Société C": "C", "Société D": "D"},
 "colonne_exercice": "FY", "exercices_exclus": [], "colonne_reference": "Source",
 "colonnes": {"matricule": "Matricule Exelmans", "nom": "Nom", "prenom": "Prénom", "date_debut_contrat": "Date entrée", "date_fin_contrat": "Date sortie"},
 "montants": ["Heures", "Heures supplémentaires", "Salaire brut", "Cotisations patronales"],
 "totaux_imprimes": [{"rubrique": "Salaire brut", "total": 100000.00, "entite": "A", "exercice": "FY24", "emplacement": "Synthèse B21"}]}
```
- `colonne_entite` + `entites` : libellé du fichier → code entité ; un libellé absent de la table est **bloquant**. La devise de chaque ligne est celle de son entité (table des entités).
- `colonne_exercice` : libellé d'exercice de chaque ligne ; il doit être déclaré dans `parametres.exercices`, sinon **bloquant**, sauf s'il figure dans `exercices_exclus` (journalisé avec ses montants). La période de chaque ligne = couverture de l'entité pour l'exercice.
- `colonne_reference` : texte ajouté à l'emplacement (« L5 | journaux de paie.xlsx / 2023-2024 ») pour remonter au document d'origine.
- `montants` explicites : ne jamais laisser `auto` sur une compilation (colonnes en formule, colonnes converties en EUR qui doubleraient le brut).
- `totaux_imprimes` : totaux de contrôle lus dans l'onglet de synthèse, par entité × exercice.
- `rubriques_a_signaler` (optionnel) : rubriques dont les montants sont cités dans le journal pour les lignes écartées.
- Une cellule utilisée qui est une **formule sans valeur enregistrée** arrête l'extraction (classeur jamais recalculé) : ouvrir et enregistrer le fichier dans Excel.

### Fichier mono-entité

```json
{"fichier": "journal_paye.xlsx", "chemin": "documents/journal_paye.xlsx",
 "feuille": null, "role": "paie", "format": "colonnes", "type_document": "Journal de paie",
 "entite": "A", "devise": "EUR", "ligne_entete": 3,
 "periode": {"debut": "2026-01-01", "fin": "2026-08-31"},
 "colonnes": {"matricule": "Matricule", "salarie": "Salarié",
              "date_debut_contrat": "Date début\ncontrat", "date_fin_contrat": "Date Sortie"},
 "montants": "auto", "colonnes_ignorees": [], "ligne_total": "auto"}
```
- `fichier` : identifiant unique de la source (ajouter `[Feuille]` quand plusieurs feuilles d'un même classeur sont lues).
- `format: "colonnes"` : chaque colonne numérique hors identifiants devient une rubrique (`montants: "auto"`) ou seulement celles listées. La ligne de total est détectée (ligne sans matricule ni nom, ou libellée « Total… ») et **jamais recopiée** dans Paie brute ; ses montants vont dans le contrôle des totaux.
- `periode` : lue dans le titre ou l'en-tête du document. Si une colonne donne le mois de chaque ligne (livre mensuel), il faut un fichier par période ou le format `rubriques` avec `exercice`.
- `format: "rubriques"` : `colonnes` = `matricule`, `salarie` (ou `nom` + `prenom`), `code_rubrique` et/ou `libelle_rubrique`, `montant`, et `exercice` (libellé présent dans le document, doit exister dans `parametres.exercices`) ou `periode`. Les lignes « Total » sont lues comme totaux imprimés. `rubriques_retenues` (optionnel) limite l'extraction à une liste de codes. `totaux_imprimes` (optionnel) : totaux lus ailleurs dans le document `[{"rubrique": "BRUT", "total": 123.45, "periode_fin": "2024-12-31"}]`.

### Format `blocs` (une ligne par salarié / contrat, un bloc de colonnes par période)

```json
{"fichier": "reporting_2023_2025.xlsx", "chemin": "...", "role": "paie", "format": "blocs",
 "entite": "A", "devise": "EUR", "ligne_periodes": 1, "ligne_entete": 2,
 "colonnes": {"salarie": "Collaborateurs"},
 "rubriques_bloc": ["Rémunération - Rémunération brute mensuelle totale",
                    "Temps de travail - Temps réellement travaillé, régularisations incluses"],
 "dates_bloc": {"date_debut_contrat": "Contrat - Date de début du contrat", "date_fin_contrat": "Contrat - Date de fin de contrat"}}
```
- `ligne_periodes` : ligne portant le libellé de chaque bloc — année (2024), mois (date, « mars 23 », « 03/2024 »). Libellé illisible = arrêt.
- Les blocs hors des exercices déclarés sont écartés **et journalisés avec leur montant**.
- Pas de ligne de total dans ce format en général → V03c ; contrôler avec la compta (641) ou un état récapitulatif.
- Le même fichier lu comme registre : `"role": "registre", "format": "blocs", "champs_bloc": {"contrat": "...Nature du contrat", "emploi": "...Intitulé du poste", "date_entree": "...Date de début", "date_sortie": "...Date de fin"}` → un contrat par (salarié, date de début, poste), dédoublonné d'un bloc à l'autre.

## Registres

```json
{"fichier": "registre_personnel.xlsx", "chemin": "...", "role": "registre",
 "type_registre": "Historique des contrats", "entite": "A", "ligne_entete": 3,
 "colonnes": {"matricule": "Matricule", "salarie": "Salarié", "sexe": "Sexe",
              "date_naissance": "Date de naissance", "date_entree": "Date entrée", "date_sortie": "Date sortie",
              "date_anciennete": "Date ancienneté", "etablissement": "Établissement", "emploi": "Emploi",
              "statut": "Statut professionnel", "contrat": ["Particularités", "CODE ANALYTIQUE"],
              "temps_travail": null},
 "colonnes_exclues": []}
```
- `type_registre` : `Historique des contrats` (une ligne par contrat), `Une ligne par personne` (état actuel), ou `Liste au jj/mm/aaaa` (salariés présents à une date). Conditionne la lecture de la fonction par exercice et les alertes. Pour une liste à date, la date est lue dans le libellé : le poste d'un exercice est celui de la liste la plus récente à sa clôture (plusieurs listes successives = un poste par exercice, alerte V15 quand il change).
- `departement` (optionnel) : colonne service / département du registre, reprise dans la Base people.
- `salaire_base` (optionnel) : salaire de base de chaque contrat, repris tel quel dans Registre brut (information ; v13 : aucun prorata entre postes).
- `entite` : entité de tout le fichier. **Si un même fichier couvre plusieurs entités**, donner à la place `etablissements: {"Établissement A": "FR", ...}` (valeur de la colonne établissement → code entité). Écrit en valeur dans Registre brut, colonne Société (« À affecter » sinon, bloquant).
- `contrat` : une ou plusieurs colonnes, assemblées avec « / ».
- Toutes les autres colonnes sont conservées en « Client – … », sauf les données sensibles exclues par défaut (`dictionnaire.json`) et `colonnes_exclues`.
- Les lignes de titre de section (une seule cellule remplie, ex. « Stagiaires ») sont ignorées et journalisées.

## Contrats de travail (optionnel)

```json
{"fichier": "contrats de travail.xlsx", "chemin": "...", "role": "contrats", "entite": "A", "ligne_entete": 3,
 "colonnes": {"matricule": "Matricule", "salarie": "Salarié", "contrat": "Contrat",
              "date_debut": "Début contrat", "date_fin": "Fin contrat", "motif": "Motif CDD"}}
```
Une ligne par contrat. Les autres colonnes (période d'essai, ancienneté en mois…) sont conservées en « Client – … ». Les libellés sont classés par le skill (`classement_contrats`) ; le type sert quand le registre ne permet pas de classer le contrat.

## Affectations (optionnel)

Plus utilisées depuis la v13 (onglet Affectations brut supprimé) : le département vient du registre. Un fichier `affectations` dans le config est extrait mais n'apparaît pas dans le classeur.
