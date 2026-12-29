# Spécification des feuilles (v13)

Règle : **ce qui est lu ou classé par le skill est écrit en valeur ; les montants, les dates de la paie et les infos du registre sont des formules simples (SOMME.SI.ENS, EQUIV, INDEX) ; tous les calculs sont dans la Base people.** Plus aucune recherche dans Paramètres pour les classements, plus aucun prorata, plus aucune solution de repli : une date absente de la paie reste vide et donne une alerte. MAX.SI.ENS / MIN.SI.ENS exigent Excel 2019 ou 365.

## Paie brute — copie du document, 1 ligne = salarié × période × rubrique

| Col. | Colonne | Origine |
|---|---|---|
| A-O | Fichier source, Emplacement, Type de document, Société, Période début / fin, Matricule, Salarié, Date début / fin contrat, Code / libellé rubrique, Montant (signe conservé), Devise, Statut extraction | **Lues** (copie exacte) |
| P | Exercice | **Valeur** : exercice qui contient la période (« À vérifier » sinon) |
| Q | Rubrique (clé) | **Valeur** : code s'il existe, sinon libellé |
| R-S | Indicateur, Signe | **Valeurs** classées par le skill (config : `classement_rubriques`, `signes_rubriques`) : Brut, Charges patronales, Heures, Jours, Bonus, Ignoré |
| T | Clé salarié × exercice | **Valeur** : Société\|Matricule\|Exercice |
| U | Nom normalisé | **Valeur** : majuscules, sans accents ni ponctuation, « NÉE … » retiré |
| V-W | Clé matricule, Clé nom | **Valeurs** : Société\|Matricule ; Société\|Nom normalisé |

## Registre brut — copie du document, 1 ligne = 1 ligne du registre

| Colonnes | Origine |
|---|---|
| Fichier, Emplacement, Type de registre, Établissement, Matricule, Salarié, Date entrée, Date sortie, Emploi, Contrat, Statut, Temps de travail, Sexe, Date de naissance, Date d'ancienneté, Département, Salaire de base, Date de la liste, Statut extraction, Client – … | **Lues** (copie exacte) |
| Société | **Valeur** (config : `fichiers` → `entite` / `etablissements`) ; « À affecter » sinon (bloquant) |
| Nom normalisé, Clé matricule, Clé nom, Clé personne (nom\|date de naissance en numéro de série) | **Valeurs** |
| Type de contrat | **Valeur** classée par le skill (config : `classement_contrats`) ; à défaut dans le registre, type du contrat le plus récent du fichier des contrats |
| Clé poste, Clé poste (nom) | **Valeurs** : Société\|Matricule\|Poste ; Société\|Nom normalisé\|Poste (poste vide = « (poste non renseigné) ») |

## Données compilées — 1 ligne = société × matricule × exercice

| Col. | Colonne | Origine |
|---|---|---|
| A | Clé ligne | **Valeur** : Société\|Matricule\|Exercice |
| B-F | Société, Exercice, N° exercice (1, 2, 3… chronologique), Matricule, Salarié | **Valeurs** |
| G | Clé personne | INDEX(Registre brut, Clé personne ; Ligne registre) ; nom normalisé de la paie si non trouvé |
| H | Devise | INDEX de la paie |
| I-L | Rémunération brute, Charges patronales, Heures, Jours | SOMME.SI.ENS(Paie brute ; clé ; indicateur ; signe 1) − idem signe −1 |
| M-N | Date d'entrée / de sortie (paie) | Dates de contrat de la paie uniquement (MIN.SI.ENS / MAX.SI.ENS, sortie vide si un contrat est ouvert) ; **vides si la paie ne les donne pas** (alertes V01 / V02) |
| O | Rapprochement registre | « Matricule » si la Clé matricule est au registre, sinon « Nom » si la Clé nom y est, sinon « Non trouvé » |
| P | Ligne registre | EQUIV(Société\|Matricule\|Poste ; Clé poste) (ou la variante nom) |
| Q | Poste (registre) | **Valeur** écrite par le skill : **poste à la clôture** = ligne du registre dont la date d'entrée est la plus récente ≤ fin de l'exercice (liste à date : liste la plus récente ≤ fin) ; si aucune, la plus ancienne |
| R-X | Contrat, Type de contrat, Statut, Sexe, Date de naissance, Date d'ancienneté, Département | INDEX du registre sur la Ligne registre |
| Y | Clé Base people | **Valeur** : Clé personne\|Société\|Poste |
| Z | Changement de poste dans l'exercice | **Valeur** « Oui » si le registre montre un autre poste en vigueur pendant l'exercice (alerte V15 ; aucun prorata) |

## Base people — tous les calculs, 1 ligne = personne × société × intitulé de poste (= une Clé Base people)

Ligne 1 : titres de blocs ; ligne 2 : totaux (SOUS.TOTAL) ; ligne 3 : en-têtes (libellés d'exercice lus par les formules) ; données dès la ligne 4.

| Colonne / bloc | Règle |
|---|---|
| People Code, Société, Nom, Prénom, Intitulé de poste | **Valeurs** |
| Date de naissance, Genre, Département, Type de contrat, Devise | INDEX de Données compilées, ligne du dernier exercice de la Clé Base people (colonnes techniques « Dernier N° exercice », « Ligne Données compilées ») |
| Exclu du turnover | **Valeur** Oui / Non : Oui si le Type de contrat est CDD, Apprentissage, Stage, Extra ou Intérim |
| Unité de temps | SI(SOMME.SI.ENS(jours ; Clé BP)<>0 ; « Jours » ; SI(SOMME.SI.ENS(heures ; Clé BP)<>0 ; « Heures » ; « »)) |
| EA Map. 1, EA Map. 2 | RECHERCHEV de l'intitulé dans Mapping fonction ; « À mapper » si vide ; **orange** tant que c'est la proposition du skill |
| Rém. brute (k€) | −SOMME.SI.ENS(DC brut ; DC Clé BP ; ma clé ; DC Exercice ; exercice) ÷ taux de change ÷ 1 000 (0 si rien) |
| Heures / Jours | SOMME.SI.ENS(heures ou jours selon l'Unité de temps ; mêmes critères) — unité du livre, jamais de conversion |
| ETP | MIN(1 ; temps ÷ (base × mois couverts ÷ 12)), base = 220 j si Unité de temps = « Jours », sinon 1 820 h |
| Brut / ETP (k€, annualisé) | Brut ÷ ETP × 12 ÷ mois couverts ; rouge hors seuils de cohérence |
| Check brut vs ETP | « FAUX » si brut sans ETP ou l'inverse |
| Charges (k€) | Comme le brut |
| Colonnes techniques (masquées) | Ligne Données compilées, Dernier N° exercice, Clé personne, Clé Base people ; Matricule(s) visible |

## Bloc Turnover de la Base people

Ligne 2 : début / fin des données (table Période couverte, périmètre attendu) sous Date d'entrée / Date de sortie ; totaux Entrée, Sortie, Présent (SOUS.TOTAL).

| Colonne | Contenu |
|---|---|
| Ligne turnover | « Retenue » si le dernier N° d'exercice de la ligne = le dernier N° d'exercice de la personne (son poste le plus récent ; à égalité, la dernière ligne du tableau), sinon « Doublon » (grisé, tout à 0) |
| Date d'entrée | Ligne retenue : MIN.SI.ENS(DC date d'entrée ; personne) — la plus ancienne ; **vide** si la paie n'en donne aucune (rouge, alerte V01) |
| Mois / Année d'entrée | SI(date vide ; « » ; SI(date < début des données ; « Open. » ; MOIS / ANNEE)) |
| Entrée | SI(ET(Retenue ; Exclu du turnover = « Non ») ; 1 ; 0) |
| Date de sortie | Ligne retenue : sortie la plus récente de la paie (MAX.SI.ENS) ; vide si aucune, ou si la personne est revenue après (entrée la plus récente > sortie la plus récente). Une sortie après la fin des données est gardée |
| Mois / Année de sortie | SI(date vide ; « » ; MOIS / ANNEE) |
| Sortie | SI(ET(Retenue ; Exclu du turnover = « Non » ; Date de sortie <> « ») ; −1 ; 0) |
| Présent à la fin des données | SI(ET(Entrée = 1 ; Sortie = 0) ; 1 ; 0) |

Alerte associée : salarié payé (brut ≠ 0) sur un exercice qui commence après sa Date de sortie — date de sortie de la paie à vérifier (la sortie reste comptée).

## Mapping fonction

| Colonne | Contenu |
|---|---|
| A Intitulé de poste | Valeur (un par ligne, sans doublon de majuscules) |
| B Nb lignes Base people | NB.SI |
| C EA Map. 1 | Liste déroulante : Management, Service administratif, Productif, Stagiaire / Apprenti, Non renseigné — proposition du skill (`appliquer_mapping.py`) ou saisie analyste, fond orange |
| D EA Map. 2 | Fonction harmonisée, idem |
| E / F (masquées) | Proposition du skill mémorisée : sert à l'orange de la Base people et à ne jamais écraser une correction de l'analyste |

## Paramètres

Réglages (bases ETP, devise, seuils), Sociétés (code, raison sociale, devise), Exercices (+ SMIC), Période couverte par société × exercice, Taux de change. Chaque tableau est suivi d'une phrase qui dit à quoi il sert. Les classements (rubriques, contrats, registres → société) ne sont plus dans Paramètres : ils sont dans `config.json` et écrits en valeurs.

## Réconciliation comptabilité — lignes Comptabilité

`=SI(NBVAL(Matrice!D:D)=0;"";SIERREUR(-(SOMME.SI.ENS(INDEX(<montants Matrice>;0;EQUIV(<exercice>;<en-têtes Matrice>;0));<#3>;"641"))/1000;""))` — charges : 645 + 647 ; toutes entités ; k€ négatif comme le livre de paie.
