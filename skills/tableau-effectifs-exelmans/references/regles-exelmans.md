<!-- Copie générée depuis commun/regles-exelmans.md par outils/construire_plugin.py. Ne pas modifier ici : modifier la source, puis reconstruire le plugin. -->

# Règles communes aux outils Exelmans (Transaction Services)

Ces règles s'appliquent à tous les skills du plugin exelmans-dd. Elles reprennent ce que les skills avaient chacun de leur côté. Si un skill donne une règle plus précise sur le même point, celle du skill prime.

## 1. Une case vide signalée vaut mieux qu'une valeur inventée

Une valeur fausse part dans la dette nette, la masse salariale normative ou le BFR, donc dans le prix.

- Ne jamais inventer, deviner ni déduire une valeur (montant, date, type de contrat, mapping de fonction…). Ce qui n'est pas écrit dans un document reste vide et devient une question.
- Ne jamais taper un montant soi-même : les montants sont lus par les scripts du skill.
- Ne jamais choisir seul entre deux valeurs possibles : laisser le champ vide, présenter les candidats lus dans le document, et laisser l'analyste trancher.
- Aucune solution de repli et aucun retraitement pro forma dans les livrables : on garde le réel et on signale l'anomalie.

## 2. Valeurs lues en dur, calculs en formules visibles

- Recopier tel quel ce qui est lu dans les documents (signes et libellés conservés). Écrire chaque calcul en formule Excel visible, qu'un analyste peut refaire dans la ligne.
- Ne jamais modifier à la main une formule, une valeur ou une mise en forme générée par les scripts. Une anomalie se signale dans la restitution, elle ne se corrige pas dans le classeur.
- Une règle qui semble mal adaptée au dossier se signale à l'analyste et se propose comme évolution du skill. Tant qu'elle n'est pas intégrée aux scripts, appliquer la règle existante à la lettre.
- Pour changer un réglage, modifier l'entrée prévue (config, réponses de l'analyste, cases de saisie), puis relancer le script.

## 3. Contrôles

- Chaque classeur contient un onglet Vérifications : contrôles Bloquant / Alerte / Info, statut OK / KO et version du skill.
- Après chaque recalcul, lire les vérifications avec le script du skill (`lire_verifications.py` ou contrôles affichés par le script).
- Ne jamais livrer un classeur dont un contrôle bloquant est KO sans l'avoir expliqué à l'analyste et obtenu sa décision.
- Contrôler contre une source indépendante dès que possible : totaux imprimés, double lecture, FEC, comptabilité.

## 4. Dialogue avec l'analyste

- Poser les questions avant de générer, regroupées, en choix multiples (AskUserQuestion), les plus lourdes en impact d'abord. Ne proposer comme réponses que des valeurs lues dans les documents.
- Si l'analyste ne répond pas (session sans réponse), proposer quand même et le dire en tête de restitution : tout ce qui est proposé reste à revoir.
- Ne lancer l'outil suivant d'une chaîne que sur demande de l'analyste.

## 5. Charte des classeurs Exelmans

- Police Segoe UI 9 partout, y compris la police par défaut du classeur.
- Couleurs : vert 68A77C (en-têtes, titres, totaux), gris F2F2F2 (bandeaux), rouge C00000 (contrôles, valeurs hors seuils), fond orange FCE4D6 (propositions du skill à revoir), texte bleu (cases de saisie de l'analyste).
- Montants des livrables en k€, au format comptable (négatifs entre parenthèses, « - » pour zéro). Le signe suit les conventions de chaque skill (charges et dettes en négatif).
- Les classeurs utilisent des fonctions d'Excel 2019 / 365 (MAX.SI.ENS, MIN.SI.ENS).
- Nom des fichiers : « <Dossier> - <Livrable> - <jjmmaaaa>.xlsx ». Toujours travailler sur une copie du classeur d'entrée.

## 6. Recalcul des classeurs

- Recalculer avec le script du skill xlsx : `python /mnt/skills/public/xlsx/scripts/recalc.py "<fichier>.xlsx" <délai en secondes>`.
- Si ce chemin n'existe pas, trouver le script avec `find / -name recalc.py -path "*xlsx*" 2>/dev/null | head -1` et l'utiliser à la place. Les scripts des tableaux de rémunération et d'effectifs acceptent `--recalc <chemin>`.
- Si un recalcul a été interrompu, supprimer le fichier verrou `.~lock.<fichier>#` du dossier, sinon LibreOffice reste bloqué.

## 7. Données personnelles et confidentialité

- Nationalité, titre de séjour, n° de sécurité sociale, adresse et IBAN sont exclus par défaut (RGPD). Les inclure seulement sur demande explicite de l'analyste.
- Ne jamais recopier de données d'un dossier client hors du dossier de travail (dans un skill, un exemple, un dépôt de code). Les cas de test des skills sont anonymisés.

## 8. Restitution

Envoyer le fichier, puis un message court :
- statut du classeur (contrôles bloquants) et version du skill ;
- chiffres clés ;
- anomalies regroupées, avec les noms et les montants concernés ;
- questions à poser au client ou au management.

## 9. Enchaînement des outils du plugin

- **Chaîne paie** : base-people-exelmans, puis revue du mapping des fonctions par l'analyste, puis tableau-remuneration-exelmans et tableau-effectifs-exelmans. Les deux tableaux peuvent s'écrire dans le même classeur, rémunération d'abord.
- **balance-agee-exelmans** part du FEC enrichi de la cible. **credit-bail-exelmans** part des contrats PDF. Ces deux outils sont indépendants.

## 10. Faire évoluer les outils

- Un nouveau cas rencontré enrichit les références du skill concerné (dictionnaires, enseignements, mots-clés).
- Une règle commune se modifie dans `commun/regles-exelmans.md` du plugin, jamais dans la copie d'un skill, puis on reconstruit le plugin (`python outils/construire_plugin.py`).
- Avant de diffuser une nouvelle version, la tester sur un dossier de référence anonymisé (crédit-bail : `scripts/test_reference.py`).
