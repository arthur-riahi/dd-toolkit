---
name: tableau-effectifs-exelmans
description: Construit le tableau « Évolution des effectifs » d'une due diligence Exelmans (Transaction Services) — entrées, sorties, net, effectifs cumulés, churn et turnover, mois par mois et par année civile, par catégorie (EA Map. 1) et fonction (EA Map. 2), un tableau par société puis un tableau global — à partir du bloc Turnover de la Base people d'un classeur produit par le skill base-people-exelmans (v11 ou plus) dont le mapping des fonctions a été revu. À utiliser dès qu'un utilisateur veut le turnover, le churn, les entrées / sorties, la rotation du personnel, l'évolution ou le bridge des effectifs d'une DD, même s'il ne dit pas « tableau ».
---

# Tableau d'évolution des effectifs / turnover (Exelmans – Transaction Services)

> **Règles communes Exelmans** : lire `references/regles-exelmans.md` avant de commencer. Ce fichier rassemble les règles partagées par tous les outils du plugin exelmans-dd (ne jamais inventer, formules visibles, contrôles, charte, recalcul, enchaînement des outils). Une règle propre à ce skill, plus précise, prime.

**Version : v1.1 (03/12/2026)** — v1 (20/10/2026) ; v1.1 : documentation alignée sur base-people-exelmans v13 (numéros de contrôles, entrées non datées), script inchangé. Logique reprise du tableau « Evolution Effectifs » de l'équipe ; mêmes conventions de format que le tableau de rémunération (Segoe UI 9, vert 68A77C, gris F2F2F2, format comptable).

## La logique (à rappeler dans la restitution)
- **Une ligne par personne** (bloc Turnover de la Base people, lignes « Retenue ») : les personnes qui ont changé de poste ou de société n'ont qu'une ligne qui compte, celle de leur **dernier poste** (dernière société) ; leurs autres lignes sont des « Doublon » à 0.
- **Une entrée, une sortie par personne** : date d'entrée = la **plus ancienne** de la personne, même après un départ et un retour ; date de sortie = la **plus récente** (règle confirmée par l'équipe). Les flux intermédiaires sont ignorés.
- **« Open. »** : personne entrée avant le début des données → effectif d'ouverture.
- **Exclusions** : CDD, apprentis, stagiaires, extras, intérim — **seulement si le type de contrat sort proprement du registre ou des documents** (consigne de l'équipe : ne pas le deviner). Sinon la personne reste dans le turnover. Les exclus et les types non fiables sont en rouge dans la Base people et en alerte dans Vérifications (contrôles « Personnes exclues du turnover » et « Personnes sans type de contrat fiable » ; leurs numéros changent selon la version de la base people, les chercher par libellé).
- **Churn** = sorties / effectif de début de période ; **Turnover** = ((entrées − sorties) / 2) / effectif de début de période (sorties négatives, donc moyenne des entrées et des départs). Effectif de début = effectif cumulé de la colonne précédente (Open. pour le premier mois / la première année).

## Entrée
Un classeur **base-people-exelmans v11 ou plus** (testé avec la v13 ; bloc **Turnover** dans la Base people), avec l'onglet **Mapping fonction** revu par l'analyste. Un classeur plus ancien : régénérer la base avec la v11.

## Déroulé
1. Travailler sur une copie. Lancer :
   ```bash
   python scripts/construire_tableau_effectifs.py "<base people mappée>.xlsx" "<Dossier> - Base people et effectifs - <jjmmaaaa>.xlsx"
   ```
   Le script recalcule, lit la Base people, écrit l'onglet **Évolution effectifs** (après Rém. par fonction s'il existe, sinon après Mapping fonction), recalcule et vérifie les contrôles. Il peut s'enchaîner après le tableau de rémunération sur le même fichier.
2. **Code retour 2** :
   - fonctions « À mapper » sur des personnes suivies : les faire mapper par l'analyste (ne jamais inventer), relancer ;
   - contrôle non nul : une ligne « Retenue » de la Base people n'est pas rattachée à une ligne (mapping vide, société absente) ;
   - **limite connue de la v1 — entrées non datées** : une base people v13 laisse vide la date d'entrée que la paie ne donne pas (contrôle « Salariés sans aucune date d'entrée dans le livre de paie »). Ces personnes comptent une entrée dans la Base people mais ne tombent dans aucune colonne du tableau : les contrôles « Check entrées » et « Check effectif fin de période » valent alors leur nombre et le script sort en code 2. Vérifier que l'écart est exactement égal au nombre de personnes sans date d'entrée. Si c'est le cas, l'expliquer à l'analyste avec leurs noms (questions au management) et ne livrer le tableau qu'avec son accord, en le disant en tête de restitution. Ne jamais inventer de date d'entrée et ne jamais modifier la Base people pour faire passer le contrôle. La colonne « Non daté » qui réglera ce cas est une évolution à faire.
3. Restituer : le fichier (SendUserFile) ; par année : entrées, sorties, effectif de fin, churn, turnover (tableau global) ; le nombre de personnes exclues et la règle appliquée ; les alertes de la base people sur les personnes exclues, les types de contrat non fiables et les entrées / sorties sans date, à reprendre en questions au management.

## Ce que contient l'onglet
- **Un tableau par société** (personnes rattachées à leur dernière société), **puis un tableau global**. Une seule société → un seul tableau.
- Colonnes : B = EA Map. 1, C = EA Map. 2 (clés, fond gris-bleu), E = libellé ; **Open.** puis **un mois par colonne** (du premier au dernier mois des données) ; colonne étroite ; **vision annuelle** : Open. puis une colonne par **année civile** (la première et la dernière année peuvent être partielles selon les données).
- 6 sections, mêmes lignes dans chacune : **Entrées | Sorties | Net | Effectifs cumulés | Churn | Turnover**. Lignes = fonctions groupées par catégorie avec sous-total (ordre de l'onglet Mapping fonction ; Stagiaire / Non renseigné en dernier, sans sous-total) ; Total.
- Formules : Entrées / Sorties = `SOMME.SI.ENS('Base people'!Entrée ; EA Map. 1 ; $B ; EA Map. 2 ; $C ; Mois d'entrée ; MOIS(en-tête) ; Année d'entrée ; ANNEE(en-tête) [; Société ; code])` (Année = « Open. » pour la colonne Open.) ; Net = Entrées + Sorties ; Effectifs cumulés = colonne précédente + Net ; Churn et Turnover en SIERREUR(… ; 0).
- Sous chaque tableau, en rouge : **contrôles Base people − tableau** (entrées, sorties, effectif de fin), en mensuel et en annuel : tous doivent valoir 0.
