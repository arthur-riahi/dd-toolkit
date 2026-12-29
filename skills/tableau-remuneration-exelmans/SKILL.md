---
name: "tableau-remuneration-exelmans"
description: Construit le tableau « Rémunération par fonction » d'une due diligence Exelmans (Transaction Services) — rémunération brute, ETP, brut / ETP annualisé et charges patronales par catégorie (EA Map. 1) et fonction (EA Map. 2), un tableau par société puis un tableau global — à partir d'un classeur produit par le skill base-people-exelmans dont le mapping des fonctions a été rempli par l'analyste. À utiliser dès qu'un utilisateur a une base people mappée et veut le tableau de rémunération, la masse salariale ou les ETP par fonction / département / catégorie, ou « le tableau rém » d'une DD.
---

# Tableau de rémunération par fonction (Exelmans – Transaction Services)

> **Règles communes Exelmans** : lire `references/regles-exelmans.md` avant de commencer. Ce fichier rassemble les règles partagées par tous les outils du plugin exelmans-dd (ne jamais inventer, formules visibles, contrôles, charte, recalcul, enchaînement des outils). Une règle propre à ce skill, plus précise, prime.

**Version : v1.1 (03/12/2026)** — v1 (14/10/2026) ; v1.1 : documentation alignée sur base-people-exelmans v13, script inchangé. Format repris du tableau « Rém. par fonction » des analystes ; mêmes conventions que la base people : k€ négatifs, Segoe UI 9, vert 68A77C, gris F2F2F2.

## Entrée
Un classeur produit par **base-people-exelmans (v9 ou plus ; testé avec la v13)**, dans lequel l'analyste a revu :
- l'onglet **Mapping fonction** : pour chaque intitulé de poste, EA Map. 1 (catégorie : Productif, Service administratif, Stagiaire…) et EA Map. 2 (fonction : Technicien, Ingénieur d'affaires…) ;
- au besoin, pour une personne dont la fonction diffère de son intitulé (ex. un « Ingénieur » qui est en réalité responsable de service), directement ses cases EA Map. 1 / 2 dans la **Base people**. Depuis la base people v12, les colonnes « EA Map. 1 / 2 (forcé) » n'existent plus.

Aucune autre information n'est nécessaire : exercices, mois couverts, sociétés et montants sont lus dans le classeur.

## Déroulé
1. Vérifier qu'il s'agit bien d'un classeur base-people-exelmans (onglets Base people, Mapping fonction, Paramètres). Travailler sur une copie.
2. Lancer :
   ```bash
   python scripts/construire_tableau_rem.py "<base people mappée>.xlsx" "<Dossier> - Base people et tableau rém - <jjmmaaaa>.xlsx"
   ```
   Le script recalcule le classeur (LibreOffice), lit le mapping, écrit l'onglet **Rém. par fonction** juste après Mapping fonction, recalcule et vérifie les contrôles.
3. **Code retour 2** :
   - postes « À mapper » : le script liste les intitulés. Les faire mapper par l'analyste (ne jamais inventer un mapping), puis relancer ;
   - contrôle Base people − tableau non nul : chercher la ligne de la Base people non rattachée (catégorie ou fonction vide, société absente).
4. Restituer : le fichier (SendUserFile), le total par catégorie du dernier exercice complet, et les points d'attention (fonctions sans ETP → brut / ETP à « - », Stagiaire / Non renseigné à faire préciser).

## Ce que contient l'onglet
- **Un tableau par société, puis un tableau global « Comb. »** (toutes sociétés). Une seule société → un seul tableau.
- Colonnes : B = EA Map. 1, C = EA Map. 2 (clés des SOMME.SI.ENS, fond gris-bleu), E = libellé ; puis 4 blocs, une colonne par exercice, séparés par une colonne étroite :
  **Rémunération brute (k€) | # ETP | Rém. brute / ETP (k€) | Charges patronales (k€)**.
- En-tête (gris, texte vert gras) : nom de la société / du dossier et exercices (liés à la Base people), « Paie » / code société ou « Comb. », « En k€ » / nombre de mois couverts (Paramètres, table Couverture ; global = maximum des sociétés attendues).
- Lignes : une par fonction, groupées par catégorie avec **sous-total** (gris, vert gras) ; catégories dans l'ordre de l'onglet Mapping fonction ; **Stagiaire / Apprenti** et **Non renseigné** en dernier, en lignes simples sans sous-total ; **Total** (fond vert, blanc gras).
- Sous chaque tableau, en rouge : **Base people** (total de la base pour la société) et **Check** = Base people − Total, qui doit valoir 0 partout.
- Formules : `SOMME.SI.ENS('Base people'!<colonne de l'exercice> ; EA Map. 1 ; $B ; EA Map. 2 ; $C [; Société ; code])` sur des plages bornées ; sous-totaux et total en SOMME ; **brut / ETP = brut / ETP × 12 / mois couverts** (pas de « ×12/6 » tapé en dur) ; SIERREUR → « - » si pas d'ETP.
- Nombres au format comptable : négatifs entre parenthèses, « - » pour zéro ; ETP à une décimale.

## Ce qui n'est pas dans ce tableau
- Effectif à la clôture, entrées / sorties : relèvent du tableau de **turnover** : skill **tableau-effectifs-exelmans**, construit sur le bloc Turnover de la Base people.
- Réconciliation avec la comptabilité : onglet Réconciliation comptabilité du skill base people.
