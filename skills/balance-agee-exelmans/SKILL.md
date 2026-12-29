---
name: "balance-agee-exelmans"
description: Construit la balance âgée des créances clients (411) et des dettes fournisseurs (401) d'une due diligence Exelmans (Transaction Services) à partir du FEC enrichi de la cible — soldes par tiers à chaque fin de mois, ranking aux clôtures, âge des créances / dettes à la date d'analyse par apurement (moins de 30 j, 31-60, 61-90, 91-120, plus de 120 j), détail jour par jour (BAG), lettrage automatique du FEC (onglet FEC retraité) et balance âgée par lettrage, contrôles et alertes. À utiliser dès qu'un utilisateur fournit un FEC et veut une balance âgée, l'âge des créances clients ou des dettes fournisseurs, le retard de paiement, le DSO / DPO par tiers ou le Top 10 clients / fournisseurs, même sans dire « balance âgée ».
---

# Balance âgée clients / fournisseurs (Exelmans – Transaction Services)

> **Règles communes Exelmans** : lire `references/regles-exelmans.md` avant de commencer. Ce fichier rassemble les règles partagées par tous les outils du plugin exelmans-dd (ne jamais inventer, formules visibles, contrôles, charte, recalcul, enchaînement des outils). Une règle propre à ce skill, plus précise, prime.

**Version du skill : v5.1 (04/11/2026)** — inscrite dans l'onglet Vérifications. La mentionner dans la restitution.

## Ce que produit le skill

Un classeur Excel, **tout en k€ sauf les onglets FEC retraité et FECs** (le FEC est un input, recopié tel quel dans son unité). Créances clients et Dettes fournisseurs reprennent **à l'identique le format de l'exemple Exelmans** (Segoe UI 9, en-têtes gris / vert 68A77C, mois regroupés par exercice avec seules les colonnes « Conso » visibles, ranking en échelle de vert, tiers hors des 10 premiers du ranking regroupés, lignes Target / Check, onglet rose, zoom 116 %) :

| Onglet | Contenu | Nature |
|---|---|---|
| **Vérifications** | Liste des contrôles bloquants, alertes et infos ; statut **KO en rouge, OK en vert** ; nombre d'alertes à examiner | Formules |
| **Créances clients** / **Dettes fournisseurs** | Le livrable : une ligne par tiers (Entité, nom) ; **solde à chaque fin de mois écrit en dur** (k€) ; « Conso » aux clôtures ; ranking à chaque clôture ; **ligne Total uniquement** (pas de Top 10, de % ni d'Autres) ; **Target** (solde du FEC à chaque clôture) et **Check** ; à droite, **balance âgée par apurement à la date d'analyse** (tranches + Total) ; puis **Non lettré** (écritures non lettrées par mois de l'exercice, dépliables, Conso, écart avec le solde) et **balance âgée par lettrage** | Soldes en dur, le reste en formules |
| **BAG CLT / BAG FRS <exercice>** | Moteur : débits et crédits du tiers **jour par jour** sur l'exercice analysé (**en dur**, k€, comme un TCD), **détail repliable par un seul bouton + / −** ; en formules : âge de chaque jour, solde, tranches par apurement, retard estimé, check | Dur + formules |
| **Paramètres** (dernier onglet) | Uniquement ce qui est relié aux formules : **date d'analyse** et **bornes des tranches (30 / 60 / 90 / 120, modifiables : tout se recalcule)**. L'exercice analysé, son début et l'unité du FEC sont fixés au lancement et écrits dans les formules : pour les changer, relancer le skill | Saisie |
| **FEC retraité** | **Copie intégrale du FEC + 4 colonnes** : Lettrage retraité, Source du lettrage, Confiance, Solde du groupe (voir « Lettrage du skill »). **Seule source de toutes les formules du classeur** | Valeurs + formule Solde du groupe |
| **FECs** | Copie exacte du FEC reçu, **non utilisée par les formules** : input conservé pour les contrôles rapides | Valeurs |

## Principes non négociables

1. **Le FEC reçu est déjà enrichi** (colonnes Entité, Exercice, Année, Mois, Jour, Solde, en plus des colonnes FEC). Le skill **ne le retravaille jamais** : il le lit et le recopie. Colonne manquante → arrêt, demander le FEC enrichi.
2. **Le premier travail du skill est de lettrer le FEC au maximum** (lettrage automatique, onglet FEC retraité), avant toute balance âgée par lettrage.
3. **Les données compilées sont écrites en dur** par le script (soldes mensuels de Créances clients / Dettes fournisseurs, détail jour par jour du BAG) : Python lit le FEC une seule fois, ce qu'aucune SOMME.SI.ENS ne peut faire aussi vite. **Tous les calculs sont des formules** (tranches, ranking, totaux, contrôles). Les données en dur sont contrôlées contre le FEC par formule : Target / Check à chaque clôture (V01, V02), solde du BAG (V04, V05).
4. **Ne jamais modifier à la main une formule ou une valeur générée.** Une anomalie se signale dans la restitution, elle ne se corrige pas dans le classeur. Une règle mal adaptée se propose comme évolution du skill.
5. **Ne jamais livrer un classeur dont un contrôle bloquant est KO** sans l'avoir expliqué à l'analyste.

## Déroulé

1. **Demander la date d'analyse** (date t) si elle n'est pas donnée — en général la dernière date du FEC (ex. 31/08/2026). Vérifier que le FEC contient les colonnes : EcritureDate, CompteNum, CompAuxNum, CompAuxLib, Debit, Credit, Entité, Exercice, Année, Mois, Jour, Solde, et **dans quelle unité sont ses montants** (en général €, sinon `--fec-en-keur`).
2. **Construire** :
   ```bash
   python scripts/construire_balance_agee.py <FEC.xlsx|FEC.csv> <AAAA-MM-JJ> "<Dossier> - Balance âgée - <jjmmaaaa>.xlsx" [--feuille FECs] [--exercice 8m26] [--fec-en-keur]
   ```
   L'exercice analysé est celui du FEC qui contient la date t (sinon `--exercice`). Le script affiche les tiers dont le nom est écrit de plusieurs façons (regroupés).
3. **Recalculer** (≈ 1 à 2 min pour 50 000 lignes de FEC) :
   ```bash
   python /mnt/skills/public/xlsx/scripts/recalc.py "<fichier>.xlsx" 600
   ```
   Si un recalcul a été interrompu, supprimer le fichier verrou `.~lock.<fichier>#` du dossier (le script le fait pour son fichier de sortie) ; sinon LibreOffice reste bloqué.
4. **Lire les vérifications** :
   ```bash
   python scripts/lire_verifications.py "<fichier>.xlsx"
   ```
   Contrôles bloquants KO, puis chaque contrôle, la liste des tiers à plus de 120 jours, des soldes inverses, des vieilles factures révélées par le lettrage, des tiers au lettrage incomplet, et le **lettrage du skill par règle** (groupes, écritures, montant des factures). Le script de construction affiche aussi ce résumé.
5. **Restituer** (SendUserFile) : statut ; groupes du FEC délettrés (montant réglé après la date d'analyse, à confirmer par le client) ; lettrage du skill (écritures et montants par règle, part de confiance Moyenne à faire revoir) ; balance âgée clients et fournisseurs par tranche (k€) ; principaux tiers (ranking) ; tiers à plus de 120 jours (noms, montants) **à analyser en profondeur** ; soldes inverses ; alerte période courte le cas échéant ; tiers regroupés (écritures de nom différentes) ; questions au client.

## Règles de calcul

- **Périmètre** : comptes **411** (clients) et **401** (fournisseurs) uniquement (CompteNum commençant par 411 / 401).
- **Formules** : toutes lisent l'onglet **FEC retraité** (Target, contrôles, Non lettré).
- **Tiers** = Entité | nom du compte auxiliaire (CompAuxLib), comparé **sans tenir compte des majuscules ni des espaces en trop** (« CLIENT EXEMPLE » = « Client exemple » : un même client renuméroté). Le nom affiché est l'écriture la plus fréquente ; les numéros de compte sont affichés pour information. Écritures sans nom : ligne « Non affecté ».
- **Solde mensuel** (Créances clients, en dur, k€) = cumul des mouvements (colonne Solde du FEC, colonnes Année / Mois) depuis le début de l'exercice : on repart de zéro à chaque nouvel exercice, les à-nouveaux du FEC reconstituent l'ouverture. C'est exactement le calcul de l'ancienne formule « SOMME.SI.ENS du mois + solde du mois précédent si même exercice ».
- **Target** (à chaque clôture « Conso ») = SOMME.SI.ENS(Solde du FEC ; compte 411* ; Exercice) / 1000 (/ 1 si `--fec-en-keur`) ; **Check** = total − Target (doit être 0).
- **Lignes visibles** : les tiers classés dans les 10 premiers du ranking à au moins une clôture, ou ayant des écritures non lettrées ; les autres sont regroupés (bouton +). Sous les tiers : Total, Source, puis Target / Check — aucune ligne Top 10, % ou Autres (avec des soldes inverses, le Top 10 peut dépasser le total net et les % n'ont pas de sens).
- **BAG** : une ligne par tiers ayant des écritures sur l'exercice analysé jusqu'à t ; deux colonnes par jour (Débit, Crédit), uniquement les jours avec écritures ; dates = colonnes Année / Mois / Jour du FEC enrichi (**à-nouveaux au premier jour de l'exercice**) ; âge = date d'analyse − date du jour.
- **Apurement** : on suppose qu'un règlement solde toujours la facture la plus ancienne ; le solde est donc imputé aux factures les plus récentes :
  - clients : tranche 1 = MIN(solde ; débits d'âge ≤ borne 1) ; tranche k = MIN(solde − tranches déjà remplies ; débits d'âge dans ]borne k−1 ; borne k]) ; dernière tranche : débits d'âge > borne 4, **sans limite** ;
  - fournisseurs : miroir avec MAX et les crédits (soldes négatifs) ;
  - solde inverse (client créditeur, fournisseur débiteur) : placé en entier dans la 1re tranche (info V13 / V14).
- **Retard estimé** (BAG) = tranches au-delà de la borne 2 (> 60 j par défaut).
- **Ranking** à chaque clôture d'exercice et à la date t : décroissant pour les clients, croissant pour les fournisseurs (soldes négatifs).
- **Balance âgée de Créances clients** = tranches du BAG (déjà en k€) reprises par tiers, Total = somme des tranches.

## Lettrage retraité (onglet FEC retraité)

Deux étapes, **dans cet ordre** :

**1. Contrôle du lettrage du FEC.** Pour chaque côté (411 / 401), chaque tiers et chaque lettre (une même lettre existe chez des dizaines de tiers), le script additionne le groupe sur les écritures de l'exercice analysé datées au plus tard de t. Un groupe qui fait 0 reste lettré, **quelle que soit sa date de lettrage**. Un groupe qui ne fait pas 0 a sa contrepartie hors du FEC : typiquement un FEC arrêté au 31/08 mais extrait après un lettrage du 16/09, qui relie une facture d'août au règlement de septembre. La facture était donc **impayée à t** : le groupe est **délettré** (Lettrage retraité vide), Source = « FEC – réglé après la date d'analyse » si sa DateLet est postérieure à t, « FEC – groupe déséquilibré » si elle est antérieure (vraie anomalie de lettrage, à remonter), « FEC – groupe incomplet » sans DateLet. Ne PAS délettrer sur la seule date de lettrage : on jetterait des centaines de lettrages justes (facture et règlement tous deux avant t) et des groupes lettrés en deux fois resteraient déséquilibrés. Le délettrage n'est qu'une lecture : l'onglet FECs garde le lettrage d'origine. Les paiements de septembre ne sont pas dans le FEC : demander au client le FEC prolongé ou le relevé bancaire pour prouver le paiement subséquent.

**2. Lettrage du skill** sur les écritures non lettrées, y compris celles rouvertes à l'étape 1.

- **Périmètre** : par côté (411 / 401) et par tiers (même clé que ci-dessus), uniquement les écritures **de l'exercice analysé, datées au plus tard de t, non lettrées après l'étape 1**.
- **Deux piles** : les factures (débits clients / crédits fournisseurs) et les règlements / avoirs (sens opposé). Montants comparés **au centime**. Règles appliquées dans l'ordre, **chaque écriture n'est utilisée qu'une fois** :

| Règle | Rapprochement | Confiance |
|---|---|---|
| Référence | Le n° de la facture (PieceRef ou mot d'au moins 4 chiffres du libellé ; « 202606-7-c1b06d » donne aussi 202606-7 et 202606) figure dans le libellé ou la pièce du règlement, non collé à un autre chiffre, et le montant est égal (une facture, ou la somme des factures citées). Si plusieurs factures conviennent : la référence la plus précise, puis la plus ancienne | Haute |
| Montant identique | La facture ouverte la plus ancienne du même montant, datée au plus tard du règlement (à date égale : même libellé d'abord) | Haute |
| 2 ou 3 factures | Somme exacte de 2 puis 3 factures parmi les 15 factures ouvertes les plus récentes antérieures au règlement (la combinaison la plus ancienne) | Moyenne |
| Solde nul | Les écritures restantes du tiers (au moins 2) s'annulent | Moyenne |

- Ce qui ne se rapproche pas **reste ouvert** (pas de lettrage partiel, pas de règlement avant facture).
- **Colonnes ajoutées** : **Lettrage retraité** = EcritureLet du FEC (groupe à 0), sinon code du skill « SK-0001… », sinon vide ; **Source du lettrage** = « FEC », le nom de la règle, ou « FEC – … » pour un groupe délettré resté ouvert ; **Confiance** = Haute / Moyenne (lettrage du skill seulement : c'est elle qui compte les écritures du skill) ; **Solde du groupe** = `SOMME.SI.ENS(Solde ; Lettrage retraité ; code)`, sur les lignes du skill (doit faire 0, contrôle V22).
- La Confiance Moyenne est à faire revoir par l'analyste (filtre sur la colonne Source du lettrage de FEC retraité).

## Balance âgée par lettrage (en complément de l'apurement)

- **Principe** : une facture est impayée à la date d'analyse si elle n'est pas lettrée **dans le lettrage retraité**. Tous les groupes restants font 0 (étape 1 pour le FEC, V22 pour le skill) : **le total par lettrage est donc toujours égal au solde, donc au total par apurement** (V16 / V17 bloquants). Le lettrage relie, dans le compte d'un même tiers, les factures et le règlement qui les solde par **le même code** (EcritureLet) ; un groupe lettré fait 0. Le code n'a de sens que dans le compte d'un tiers (la lettre « A » existe chez des dizaines de clients).
- **Lettrage final** : un lettrage fait **après** la date d'analyse (DateLet en septembre pour une analyse au 31/08) est valable s'il relie des écritures toutes présentes dans le FEC (le groupe fait 0) : la facture était payée à t. S'il relie une écriture postérieure, absente du FEC, le groupe ne fait pas 0 et il est délettré (étape 1 ci-dessus).
- **Condition** : la dernière écriture du FEC doit être ≤ date d'analyse (contrôle V15). Sinon, un règlement postérieur à la date d'analyse lettrerait des factures alors impayées et le bloc serait faux.
- **Non lettré** (Créances clients / Dettes fournisseurs, à droite) : une colonne par mois de l'exercice analysé (dépliables, + / −) = `SOMME.SI.ENS(Solde ; Entité ; compte 411* ; CompAuxLib ; Lettrage retraité "" ; Exercice ; Année ; Mois) / 1000` sur FEC retraité (une SOMME.SI.ENS par écriture exacte du nom du tiers) ; **Conso** = somme des mois ; **Écart / solde** = Conso − solde à la date d'analyse (0 si le lettrage du tiers est complet). Formules écrites seulement pour les tiers ayant des écritures non lettrées sur l'exercice (temps de recalcul) ; les autres restent vides.
- **Balance âgée par lettrage** : chaque mois va dans la tranche de son **nombre de mois d'écart** avec la date d'analyse (borne ÷ 30 = nombre de mois) : mois de t → moins de 30 j, mois précédent → 31-60 j, etc. Critère : fin du mois > FIN.MOIS(date d'analyse ; −ARRONDI(borne/30 ; 0)). Ne PAS classer en jours depuis la fin du mois : avec t au 30/09, août (30 j) tomberait en moins de 30 j et juillet (61 j) en 61-90, laissant 31-60 vide. Classement **au mois** ; les à-nouveaux, datés de janvier, partent en > 120 j. Les **crédits non lettrés** (règlements non rapprochés, avoirs) restent dans leur mois, en négatif, et viennent en déduction de leur tranche.
- **Lecture** : là où les clients paient dans l'ordre, lettrage = apurement. Le lettrage montre en plus les **vieilles factures laissées impayées** que l'apurement masque (V19 / V20) — à remonter dans la DD.

## Contrôles (onglet Vérifications)

| N° | Contrôle | Niveau |
|---|---|---|
| V01 / V02 | Soldes en dur : total à chaque clôture = solde 411 / 401 du FEC de l'exercice (lignes Target / Check) | Bloquant |
| V03 | Date d'analyse à moins de 120 jours du début de l'exercice : l'âge des à-nouveaux est sous-estimé | Alerte |
| V04 / V05 | Solde du BAG = solde 411 / 401 du FEC sur l'exercice analysé (KO si le FEC contient des écritures après t) | Bloquant |
| V06 | Somme des tranches = solde, pour chaque tiers | Bloquant |
| V07 / V08 | Solde à t de Créances clients / Dettes fournisseurs = solde du BAG | Bloquant |
| V09 / V10 | Total de la balance âgée = solde à t | Bloquant |
| V11 / V12 | Tiers avec un montant de plus de 120 jours — à analyser en profondeur | Alerte |
| V13 / V14 | Soldes inverses (clients créditeurs, fournisseurs débiteurs) | Info |
| V15 | Dernière écriture du FEC ≤ date d'analyse (sinon la balance âgée par lettrage est fausse) | Alerte |
| V16 / V17 | Tiers dont le total non lettré ≠ solde (impossible après l'étape 1 : erreur du script) | Bloquant |
| V18 | Dernier lettrage du FEC au moins 15 jours après la date d'analyse (sinon règlements de fin de période probablement pas lettrés) | Alerte |
| V19 / V20 | Tiers avec plus de 90 jours par lettrage que l'apurement ne montre pas (vieilles factures impayées) | Alerte |
| V21 | Écritures 411 / 401 sans tiers (« Non affecté ») | Info |
| V22 | Groupes lettrés par le skill dont le solde ≠ 0 (colonne Solde du groupe) | Bloquant |
| V23 / V26 | Écritures 411 / 401 lettrées par le skill (nombre) | Info |
| V24 / V27 | Montant des factures 411 / 401 lettrées par le skill (k€) | Info |
| V25 / V28 | Écritures 411 / 401 lettrées dans le FEC, groupe ≠ 0, délettrées et restées ouvertes (montant net, k€ : en général réglées après t) | Info |

## Hors périmètre

Comptes 418 / 419 / 408 / 409. Balance âgée aux clôtures antérieures (seule la date d'analyse est âgée).
