---
name: "base-people-exelmans"
description: Construit la « base people » d'une due diligence (Exelmans – Transaction Services) à partir des documents RH de la cible — livres / journaux de paie, exports par rubrique, registres et listes du personnel — pour toute société, entité, pays, devise, exercice ou logiciel de paie. Produit un classeur Excel tracé et contrôlé (Base people une ligne par personne × société × poste avec bloc Turnover, Mapping fonction proposé avec l'analyste, Réconciliation comptabilité, Données compilées, Paie brute, Registre brut, Vérifications), montants et calculs en formules visibles. À utiliser dès qu'un utilisateur fournit des documents de paie ou des registres et veut une base people, une base salariés, une compilation des salaires / effectifs / ETP, ou « ajouter une année / une entité à la base people », même sans dire « base people » (ex. « compile les livres de paie du client »).
---

# Base people (Exelmans – Transaction Services)

> **Règles communes Exelmans** : lire `references/regles-exelmans.md` avant de commencer. Ce fichier rassemble les règles partagées par tous les outils du plugin exelmans-dd (ne jamais inventer, formules visibles, contrôles, charte, recalcul, enchaînement des outils). Une règle propre à ce skill, plus précise, prime.

**Version du skill : v13 (29/10/2026)** — inscrite dans la feuille Vérifications de chaque classeur produit. La mentionner dans la restitution.

## Ce que produit le skill

Un classeur Excel unique, léger, construit sur une règle simple : **les onglets sources recopient les documents (et les classements faits par le skill y sont écrits en valeurs), Données compilées ne fait que compiler, tous les calculs sont dans la Base people, sans prorata ni solution de repli.** Un analyste qui doute d'un ETP ou d'un brut refait le calcul dans la ligne même.

| Feuille | Contenu | Valeurs / formules |
|---|---|---|
| **Vérifications** | « BASE VALIDÉE : OUI / NON » et **une seule liste de contrôles** (≈ 34, bloquant / alerte / info, statut OK / KO) ; en tête, les dates que la paie ne donne pas. Seul tableau annexe, replié à droite : les totaux imprimés des documents de paie | Formules |
| **Base people** | **Livrable, format Exelmans, où se font TOUS les calculs** : 1 ligne = 1 personne × 1 société × 1 intitulé de poste (poste à la clôture de chaque exercice). Identité, poste, département, EA Map. 1 / 2, type de contrat, exclu du turnover, unité de temps (jours / heures), devise ; puis, un exercice par colonne : **Rém. brute (k€)**, **Heures ou jours**, **ETP**, **Brut / ETP annualisé**, Check, **Charges (k€)** ; **bloc Turnover** ; colonnes techniques (matricules, clés masquées) | Formules visibles dans la ligne (People Code, Société, Nom, Prénom, Intitulé de poste, Exclu du turnover et les clés sont des valeurs) |
| **Mapping fonction** | Un intitulé de poste par ligne → EA Map. 1 (liste fixe : Management, Service administratif, Productif, Stagiaire / Apprenti, Non renseigné) / EA Map. 2 (fonction harmonisée). **Proposé par le skill après dialogue avec l'analyste** (étape 7), fond orange ; l'analyste corrige directement ces cases | Proposition skill, corrigée par l'analyste |
| **Réconciliation comptabilité** | Tableau combiné, une colonne par exercice : Salaires bruts, Charges patronales, Coût total people. Livre de paie = total de la Base people ; Comptabilité = SOMME.SI.ENS sur l'onglet Matrice (**641** ; **645 + 647**), vide tant que la Matrice n'est pas collée | Formules |
| **Matrice** | Onglet vide où l'analyste colle l'extraction de la matrice des FEC | Saisie analyste (#1-#3 en formule) |
| **Données compilées** | **Uniquement de la compilation** : 1 ligne = 1 société × 1 matricule × 1 exercice ; clé, N° d'exercice, **poste à la clôture** et Clé Base people écrits par le skill ; brut, charges, heures, jours (SOMME.SI.ENS sur la paie) ; dates d'entrée / sortie **de la paie seulement** ; contrat, type, statut, sexe, naissance, ancienneté, département (INDEX du registre). **Aucun calcul** | Valeurs, SOMME.SI.ENS, EQUIV, INDEX |
| **Paie brute** | **Copie exacte des documents de paie**, 1 ligne = salarié × période × rubrique ; à droite, en valeurs : exercice, indicateur, signe, clé, nom normalisé, clés matricule / nom | Valeurs |
| **Registre brut** | **Copie exacte des registres**, 1 ligne = 1 contrat (ou 1 personne) ; à droite, en valeurs : société, nom normalisé, clés, type de contrat, clé poste | Valeurs |
| **Contrats brut** | (optionnel) copie du fichier des contrats | Valeurs |
| **Paramètres** | Les seuls réglages utiles, **chacun suivi d'une phrase qui dit à quoi il sert et où** : bases ETP (1 820 h / 220 j), devise, seuils de cohérence et de charges ; sociétés ; exercices (et SMIC) ; période couverte par société ; taux de change | Saisis / validés par l'analyste |

La spécification complète des colonnes est dans `references/colonnes.md`. Lire ce fichier avant de répondre à une question sur le contenu d'une colonne.

**Mise en forme** : police Segoe UI taille 9 partout (norme Exelmans), y compris la police par défaut du classeur.

## Principes non négociables

Une base people fausse part dans la masse salariale normative, les ETP et le prix : **une case vide signalée vaut mieux qu'une valeur inventée.**

1. **L'assistant ne tape jamais un montant.** Les montants sont extraits par `scripts/extract.py` à partir du config. Le rôle de l'assistant : comprendre la structure des documents, rédiger `config.json`, poser les questions, juger les anomalies.
2. **Rien n'est deviné.** Ligne d'en-tête, colonnes, période, entité, devise, type de registre : tout est écrit dans le config et **validé par l'analyste**. Si une information n'est pas dans le document, on la demande.
3. **Séparer extraction et transformation.** Les feuilles brutes recopient fidèlement (aucun calcul, signe et libellés conservés) ; toute transformation est une formule Excel visible et modifiable.
4. **Tout se contrôle contre une source indépendante** : totaux imprimés des documents (écart 0), double lecture des fichiers, comptage des lignes de registre, puis comptes 641 / 645 + 647 (onglet Réconciliation comptabilité) quand la matrice des FEC est collée.
5. **Ne jamais livrer un classeur dont un critère bloquant est KO** sans l'avoir expliqué à l'analyste et obtenu sa décision.
6. **Ne jamais modifier à la main une formule, une valeur ou une mise en forme générée par les scripts.** Les règles du classeur ont été validées par l'équipe et les contrôles de Vérifications sont construits sur elles : changer une formule sans son contrôle le rend faux. **Une anomalie se signale, elle ne se corrige pas dans le classeur** : la laisser apparaître telle que les règles la produisent, la décrire dans la restitution (noms, montants, question au client). Si une règle semble mal adaptée au dossier, le dire à l'analyste et la proposer comme évolution du skill ; tant qu'elle n'est pas validée et intégrée aux scripts (avec son contrôle), on applique la règle existante à la lettre. Seuls changements permis : le config (puis relancer les étapes 5-7) et les cases prévues pour l'analyste (Paramètres en bleu, Mapping fonction, Matrice).

## Déroulé (9 étapes, dans l'ordre)

### 1. Recueillir le dossier
Lister les fichiers reçus et dresser **le tableau entité × exercice des documents disponibles** (paie, registre, contrats). Le montrer à l'analyste : une entité ou une année absente du config disparaît de la base sans que rien ne le signale. Chaque case vide doit être expliquée (entité créée en cours de période, document manquant à demander…). Demander (une seule fois, regroupé) ce qui ne se lit pas dans les documents : nom du dossier, **exercices** (libellé, dates de début et de fin — exercices décalés et partiels acceptés), **code court de chaque entité**, devise de chaque entité et taux de change moyens si plusieurs devises, **base horaire annuelle d'un ETP** (1 820 h en HCR / 39 h, 1 607 h en droit commun — demander la convention collective si inconnue).

### 2. Scanner
```bash
python scripts/scan_inputs.py <dossier_ou_fichiers> --json scan.json
```
Pour chaque feuille : ligne d'en-tête probable, titre (souvent la période : « Journal de janvier à août 2026 »), colonnes reconnues, rubriques reconnues, lignes de total probables, rôle probable. Ouvrir les fichiers douteux pour comprendre leur structure. **PDF** : voir « Cas particuliers ».

### 3. Rédiger `config.json`
Schéma, extraits et règles de choix : `references/config.md`. Points d'attention :
- **format** de paie : `colonnes` (une colonne par rubrique, ex. journal), `rubriques` (une ligne par rubrique, ex. export Silae / cumuls) ou `blocs` (une ligne par salarié/contrat et **un bloc de colonnes par période** — année ou mois —, ex. reporting Payfit / SIRH). Un fichier `blocs` sert souvent aussi de registre (rôle `registre`, même format) : nature du contrat, poste et dates sont dans chaque bloc.
- **pas de matricule** dans la source : l'identifiant devient `NOM:<nom normalisé>` (paie et registre de la même façon). Le dire à l'analyste : deux homonymes dans une même entité seraient fusionnés, et un nom écrit différemment d'un fichier à l'autre sépare une personne.
- **unités de temps** : vérifier que la colonne « heures » est bien en heures. Les cadres au forfait jours ont souvent leur temps en **jours** (alerte TAUX_HORAIRE_ELEVE) ; ne pas convertir sans l'accord de l'analyste (et documenter le coefficient).
- **base horaire par entité** quand une entité relève d'un autre régime (ex. Suisse 42 h × 52 = 2 184 h) : `base_horaire` dans la table des entités.
- **classement des rubriques** : proposer pour chaque rubrique rencontrée Brut / Charges patronales / Heures / Bonus / Ignoré. Ne jamais classer deux rubriques qui se recoupent en Brut (ex. un « Brut » de synthèse ET un code détaillé « Brut cotisable »).
- **type de registre** : Historique des contrats / Une ligne par personne / Liste au jj/mm/aaaa.
- **colonnes du registre** : le type de contrat est souvent éclaté (Nature du contrat, Particularités, colonne Extras…) → lister toutes les colonnes concernées.
- **un fichier qui couvre plusieurs entités et/ou exercices** (compilation, export groupe) : `colonne_entite` + table `entites` (libellé → code) et `colonne_exercice` ; la devise de chaque ligne est celle de son entité. Tout exercice présent dans le fichier doit être déclaré ou exclu explicitement (`exercices_exclus`) : rien n'est écarté en silence.
- **couverture partielle** (une entité n'a que 3 mois sur 12, exercice en cours) : `couverture` {"ENT|EXO": {"debut", "fin"}} ; les ETP et le brut / ETP annualisé utilisent la période réellement couverte. `perimetre` liste les entité × exercice attendus (les autres ne déclenchent pas V07).
- **taux de change** : préciser `nature` (Moyen / Spot / Clôture) ; un taux non moyen déclenche V33b. Calculer le taux moyen à partir d'une série fournie plutôt que de reprendre un spot.
- **totaux de contrôle** lus ailleurs (onglet de synthèse, état récapitulatif) : `totaux_imprimes` avec `entite` et `exercice`.
- **fichier des contrats de travail** (s'il est fourni) : rôle `contrats`. Le type de contrat vient du registre quand il y est classable, sinon du contrat le plus récent du matricule dans ce fichier.
- **classements** (rubriques, contrats, registre → société) : ils sont dans le config (`classement_rubriques`, `classement_contrats`, `fichiers` → `entite` / `etablissements`) et écrits **en valeurs** dans Paie brute / Registre brut. Pour corriger un classement : corriger le config et relancer les étapes 5-6, jamais une table du classeur.

### 4. Faire valider par l'analyste — puis extraire
Présenter, de façon courte : pour chaque document, son rôle, son entité, sa période, ses colonnes retenues ; le classement proposé des rubriques (surtout ce qui va en Brut et en Charges) ; les hypothèses. **Attendre la validation.** Puis :
```bash
python scripts/extract.py config.json extraction/
```
Code retour 2 = anomalie bloquante (écart entre les deux lectures, somme des lignes ≠ total imprimé…) : **ne pas continuer**, lire `extraction/extraction_log.md`, comprendre, corriger le config ou remonter la question.

### 5. Générer le classeur
```bash
python scripts/build_workbook.py config.json extraction/ "<Dossier> - Base people - <jjmmaaaa>.xlsx"
```

### 6. Recalculer, ajouter la Base people, recalculer
```bash
python /mnt/skills/public/xlsx/scripts/recalc.py "<fichier>.xlsx" 1200
python scripts/ajouter_base_people.py config.json "<fichier>.xlsx"
python /mnt/skills/public/xlsx/scripts/recalc.py "<fichier>.xlsx" 1200
```
`ajouter_base_people.py` lit « Données compilées » (d'où le premier recalcul) et crée la **Base people** et l'onglet **Mapping fonction** :
- une ligne par **Clé Base people = personne × société × intitulé de poste**, le poste étant celui de la clôture de chaque exercice : un salarié qui change de poste d'un exercice à l'autre a une ligne par poste ; un changement en cours d'exercice n'est pas proratisé (tout l'exercice va sur le poste de la clôture, alerte V15) ; un salarié payé par deux sociétés a une ligne par société. Jamais de doublon (contrôle bloquant) ;
- ligne 1 : titres de blocs ; ligne 2 : totaux (SOUS.TOTAL, suivent les filtres) ; ligne 3 : en-têtes — les libellés d'exercice sont lus par les formules ; données dès la ligne 4 ;
- tous les calculs y sont, visibles dans la ligne (voir Conventions) ; la ligne Livre de paie de la Réconciliation comptabilité est reliée aux totaux de la Base people ;
- EA Map. 1 / 2 = RECHERCHEV de l'intitulé dans l'onglet **Mapping fonction** (« À mapper » tant que vide ; le mapping est proposé à l'étape 7). Pour un cas particulier, l'analyste modifie directement la case dans Mapping fonction (ou dans la Base people) ;
- Nationalité et n° de sécurité sociale **ne sont pas repris** (RGPD) ; les ajouter seulement sur demande explicite.
Le relancer après toute régénération du classeur (étape 5).

### 7. Proposer le mapping des fonctions (dialogue avec l'analyste)
Le skill propose lui-même EA Map. 1 et EA Map. 2, **après une courte discussion avec l'analyste** — jamais en silence.
1. Préparer le récapitulatif des postes (classeur recalculé) :
   ```bash
   python scripts/preparer_mapping.py "<fichier>.xlsx" postes_mapping.json
   ```
   Pour chaque intitulé : nombre de lignes, sociétés, départements, types de contrat, brut / ETP annualisé moyen, mapping déjà présent.
2. **Questions de contexte** (AskUserQuestion, une seule fois, 3-4 questions) : activité de la société et de chaque entité ; qui produit le chiffre d'affaires (techniciens, consultants, vendeurs, ouvriers…) ; les commerciaux sont-ils productifs ou en service administratif ; organisation (siège / sites, métiers) ; tout ce que l'analyste sait déjà de la cible.
3. **Questions ciblées** sur les seuls postes ambigus, par lots de 4 au plus, en choix multiple (ex. « Chef de chantier : Productif ou Management ? », « Assistante d'agence : Service administratif ou Productif ? », « Ces 3 intitulés sont-ils la même fonction ? »). Les postes évidents ne font pas l'objet de questions.
4. Rédiger `mapping_propose.json` (`{"Intitulé": ["EA Map. 1", "EA Map. 2"]}`, **tous** les intitulés) :
   - **EA Map. 1** — liste fixe, toujours la même : **Management** (direction, dirigeants, responsables de BU / de site, encadrement supérieur) ; **Service administratif** (fonctions support : finance, comptabilité, RH, juridique, ADV, achats, IT, marketing, assistanat, services généraux) ; **Productif** (ceux qui produisent le chiffre d'affaires : techniciens, ingénieurs, consultants, ouvriers, personnel de vente / en magasin, chefs d'équipe ou de chantier) ; **Stagiaire / Apprenti** (stagiaires, alternants, apprentis) ; **Non renseigné** (« (poste non renseigné) »). Les réponses de l'analyste priment.
   - **EA Map. 2** — fonction harmonisée : regrouper les variantes d'un même métier (majuscules, genre, abréviations, séniorité, ville : « Démonstratrice Lyon », « Démonstrateur GL » → « Vente / démonstration ») ; viser une dizaine de fonctions, lisibles dans un tableau de rémunération ; jamais un nom de personne.
5. Écrire la proposition puis recalculer :
   ```bash
   python scripts/appliquer_mapping.py "<fichier>.xlsx" mapping_propose.json
   python /mnt/skills/public/xlsx/scripts/recalc.py "<fichier>.xlsx" 1200
   ```
   Propositions en **orange** dans Mapping fonction (fond) et dans la Base people (EA Map. 1 / 2 tant qu'elles reprennent la proposition). Une case modifiée par l'analyste n'est jamais écrasée si on relance. Contrôles Mapping (Vérifications) : postes « À mapper », postes dont le mapping est encore la proposition du skill.
6. **Ne lancer aucun tableau** (rémunération, effectifs) : ce sont des skills indépendants, lancés à part quand l'analyste le demande.
Si l'analyste n'est pas disponible (session sans réponse), proposer quand même et le dire en tête de restitution : tout le mapping est en orange, à revoir.

### 8. Lire les vérifications
```bash
python scripts/lire_verifications.py "<fichier>.xlsx"
```
Tous les contrôles bloquants doivent être OK (totaux imprimés retrouvés, Données compilées = Paie brute, Base people = Données compilées, aucune ligne oubliée, aucun doublon, une ligne « Retenue » par personne, bridge du turnover). Le script liste ensuite les personnes concernées par les alertes (brut / ETP hors seuils, sans date d'entrée dans la paie, plus payés sans date de sortie, payés après leur date de sortie, changement de poste en pleine année, type de contrat non fiable). Pour chaque alerte, **juger comme un analyste TS** : anomalie de la source, classement à revoir, ou phénomène réel à signaler (solde de tout compte, poste vacant, salarié multi-sociétés…).
Si un réglage doit changer (classement d'une rubrique, tolérance, base horaire, mapping des postes), le modifier dans le config et relancer les étapes 5-7 plutôt que de retoucher le classeur à la main.

### 9. Restituer
(Une fois le mapping revu par l'analyste, le tableau de rémunération par fonction se construit avec le skill **tableau-remuneration-exelmans**, et le tableau d'évolution des effectifs / turnover avec le skill **tableau-effectifs-exelmans**.)

Livrer le fichier (SendUserFile). Message court :
- statut de la base (validée ou non, critères bloquants restants) ;
- les personnes dont le **brut / ETP sort des seuils** (cohérence), avec leur valeur ;
- rappel : la Réconciliation comptabilité se remplit dès que la matrice des FEC est collée dans l'onglet Matrice ;
- le mapping proposé (orange) à revoir, avec les choix faits à partir des réponses de l'analyste ;
- turnover : nombre d'exclus ; dates d'entrée / de sortie absentes de la paie et changements de poste en pleine année = **questions au management**, avec les noms ;
- chiffres clés par entité × exercice (lignes, personnes, brut, ETP) tirés de la synthèse ;
- anomalies à remonter à l'associé, regroupées, avec les noms concernés ;
- questions à poser au client.

## Conventions de calcul à connaître (et à rappeler dans la restitution)

Tout est calculé dans la **Base people**, colonne par colonne, à partir des valeurs compilées :
- **Poste d'un exercice** = poste à la **clôture** (date d'entrée du registre la plus récente ≤ fin de l'exercice). **Aucun prorata** : un changement de poste en cours d'année est signalé (V15), pas réparti.
- **Rém. brute / Charges (k€, négatif)** = −SOMME.SI.ENS(Données compilées ; Clé Base people ; exercice) ÷ taux de change ÷ 1 000 (conversion toujours présente, taux = 1 en devise de reporting).
- **Unité de temps** (colonne d'identité, tous dossiers) : « Jours » si le livre de paie de la personne contient des jours payés, sinon « Heures », sinon vide. Le registre n'intervient pas.
- **Temps de travail** = heures ou jours compilés (selon l'Unité de temps), **dans l'unité du livre de paie, sans jamais convertir** ; dossier mixte : pas de total du bloc temps.
- **ETP** = MIN(1 ; temps de la ligne ÷ (base × mois couverts ÷ 12)), base = **220 j** si Unité de temps = « Jours », sinon **1 820 h** (Paramètres). **Plafond à 1 par ligne**, rien d'autre. L'ETP vient uniquement du livre de paie.
- **Brut / ETP annualisé** = brut ÷ ETP × 12 ÷ mois couverts. **Cohérence** : en dehors des seuils de Paramètres (15 000 / 200 000 par défaut) → cellule en rouge et contrôle en alerte.
- **Réconciliation comptable** : Livre de paie = total de la Base people ; Comptabilité = SOMME.SI.ENS sur la Matrice des FEC (641 ; 645 + 647).
- **Bloc Turnover (logique validée par l'équipe)** : **une seule ligne par personne** porte l'entrée et la sortie ; on ne suit pas les flux intermédiaires.
  - **Ligne turnover** : « Retenue » = la ligne du **poste le plus récent** de la personne (plus grand N° d'exercice) ; « Doublon » = ses autres lignes, grisées, à 0. Filtrer sur « Retenue » donne une ligne par personne.
  - **Date d'entrée** = la **plus ancienne** de la paie (tous contrats, postes, sociétés) ; **date de sortie** = la **plus récente** de la paie, vide si la personne est revenue après (entrée plus récente que la sortie) ; une sortie datée après la fin des données est gardée.
  - **Aucune solution de repli** : une date que la paie ne donne pas reste vide (Mois / Année vides, cellules en rouge) ; alertes en tête de Vérifications (V01 sans date d'entrée, V02 plus payés sans date de sortie) = questions au management. Une personne plus payée sans date de sortie reste comptée présente.
  - **« Open. »** = date d'entrée avant le début des données (ligne 2 du bloc) : effectif d'ouverture.
  - **Exclusions** : colonne **Exclu du turnover** (Oui si CDD, Apprentissage, Stage, Extra, Intérim) → Entrée = Sortie = 0, **seulement si le type de contrat est lu dans un document** ; sinon la personne reste dans le turnover (alerte). Pour corriger : `classement_contrats` dans le config.
  - Formules : Entrée = SI(ET(Retenue ; Exclu = « Non ») ; 1 ; 0) ; Sortie = SI(ET(Retenue ; Exclu = « Non » ; Date de sortie <> « ») ; −1 ; 0) ; Présent = SI(ET(Entrée = 1 ; Sortie = 0) ; 1 ; 0).
- **Identité d'une personne** : même nom normalisé + date de naissance (nom seul à défaut → contrôle d'homonymie).
- **Aucun retraitement pro forma** : un livre de paie incomplet donne le montant réel ; les heures ne sont jamais estimées (pas d'heures → ETP nul, Check « FAUX »).

## Cas particuliers

- **Lignes décalées** (conversion PDF → Excel mal faite : un nombre dans une colonne de date, un total décalé) : l'extraction s'arrête. Retrouver la vraie ligne dans le PDF d'origine ; ne jamais « réaligner » à la main sans la source.
- **PDF** : `python scripts/pdf_vers_tableau.py doc.pdf doc.xlsx` (deux lectures pdfplumber, valeurs non confirmées en rouge), puis traiter comme un Excel. La lecture des PDF est encore rudimentaire : si le résultat est désordonné (colonnes fusionnées, livre de paie « en blocs », scan), **demander au client un export Excel/CSV du logiciel de paie** — presque tous en proposent — plutôt que de transcrire. Ne jamais recopier à la main des montants lus sur une image.
- **Source déjà compilée** (fichier « livres de paie compilés » préparé par l'équipe ou le client, au lieu des livres bruts) : c'est une **source secondaire**. La traiter en format `colonnes` multi-entités / multi-exercices, `type_document` = « … (source secondaire) », contrôler contre ses propres totaux (onglet Synthèse) et le dire dans la restitution ; demander les livres d'origine si possible. Ses colonnes en formule ne sont pas reprises (`montants` explicites) ; si une cellule **utilisée** est une formule jamais recalculée (pas de valeur enregistrée), l'extraction s'arrête : ouvrir et enregistrer le fichier dans Excel.
- **Documents sans total** (exports par rubrique, tableaux management) : V03c le signale ; demander un état récapitulatif au client pour contrôler, ou le noter comme limite.
- **Tableaux de management** (pays sans vraie paie : nom + montant annuel) : les traiter en format `rubriques` avec `type_document` = « Tableau management » et le signaler comme moins fiable.
- **Ajout d'un exercice ou d'une entité à une base existante** : régénérer tout le classeur avec le config complété (les documents des années précédentes inclus) plutôt que d'ajouter des lignes à la main.
- **Données sensibles** : nationalité, titre de séjour, n° de sécurité sociale, adresse et IBAN sont exclus par défaut (RGPD, inutiles à l'analyse) ; ne les inclure que sur demande explicite.

## Faire évoluer le skill

Chaque nouveau dossier enrichit l'outil : nouveaux libellés de rubriques / colonnes / contrats → `references/dictionnaire.json` ; nouvelle anomalie vérifiable → un critère dans `build_workbook.py`.
