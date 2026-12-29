# Historique des versions — exelmans-dd

## 0.1.2 — 03/12/2026

- credit-bail-exelmans revient à la v1 (décision d'Arthur) : les lecteurs de bailleurs restent temporaires, créés pour le dossier en cours puis abandonnés. L'option de conservation de la 0.1.1 est retirée (script `tester_lecteur.py`, étape de conservation, vérification des lecteurs dans `construire_plugin.py`).

## 0.1.1 — 03/12/2026

- credit-bail-exelmans : numéro de version ajouté (v1 = version d'origine), puis v1.1 : conservation des lecteurs de bailleurs.
  - Nouveau script `tester_lecteur.py` : un lecteur écrit pendant une mission est appliqué aux PDF du dossier et comparé aux valeurs finales (seconde lecture concordante ou validées par l'utilisateur). Il est déclaré prêt s'il reconnaît au moins 3 PDF d'un seul bailleur, ne contredit aucune valeur, a chaque champ confirmé sur au moins 3 PDF et ne contient aucune donnée du dossier. Il est alors envoyé à l'utilisateur pour être ajouté au plugin.
  - SKILL.md : règles d'écriture d'un lecteur (signatures tirées du modèle du bailleur, aucune donnée client) et étape de conservation à la restitution.
  - Testé sur des contrats fictifs : un lecteur juste est accepté ; un lecteur contenant le nom du preneur, ou lisant la valeur résiduelle au mauvais endroit, est refusé. Une fois ajouté au plugin, le lecteur est utilisé automatiquement au dossier suivant.
- `outils/construire_plugin.py` : vérifie chaque lecteur du plugin (structure, signatures en minuscules sans accents, aucune immatriculation dans le code).

## 0.1.0 — 03/12/2026 (première version du plugin, pilote)

Regroupement des 5 skills existants en un seul plugin. Aucun script n'a été modifié : les calculs et les livrables sont identiques aux skills d'origine.

**Ajouts**
- `commun/regles-exelmans.md` : règles communes à tous les outils, reprises des 5 skills (ne jamais inventer, formules visibles, contrôles, dialogue avec l'analyste, charte, recalcul, RGPD, restitution, enchaînement, évolution). Une seule règle nouvelle : ne jamais recopier de données client hors du dossier de travail.
- Chaque SKILL.md renvoie vers ces règles (`references/regles-exelmans.md`, copie générée).
- `outils/construire_plugin.py` : recopie les règles communes dans les skills, vérifie le plugin, fabrique le `.plugin`.

**Corrections de documentation (scripts inchangés)**
- tableau-remuneration-exelmans v1 → v1.1 : retrait des colonnes « EA Map. (forcé) », supprimées de la base people depuis la v12 ; compatibilité v13 indiquée.
- tableau-effectifs-exelmans v1 → v1.1 : numéros de contrôles V58-V61 remplacés par leurs libellés (renumérotés depuis la base people v12) ; limite des entrées non datées documentée (voir ci-dessous).

**Tests de bout en bout (données fictives)**
- Chaîne paie : base people v13 → tableau de rémunération → tableau d'effectifs. Base validée, tableau de rémunération OK.
- **Problème trouvé** : dès qu'un salarié n'a pas de date d'entrée dans la paie (cas courant, alerte de la base people v13), le tableau d'effectifs sort en code 2 (contrôles entrées et effectif de fin KO de 1 par personne non datée). Cause : la base people v13 ne date plus les entrées par repli, et le tableau d'effectifs v1 n'a pas de colonne « Non daté ». Évolution à faire avec validation de l'équipe.
- Balance âgée : FEC fictif, aucun contrôle bloquant KO.
- Crédit-bail : génération du classeur à partir de contrats.json fictif, aucune erreur de formule.

**Points ouverts**
- ~~credit-bail-exelmans n'a pas de numéro de version~~ : réglé en 0.1.1 (v1).
- credit-bail-exelmans : les lecteurs de bailleurs sont temporaires (un par dossier, non conservés) : choix assumé en 0.1.2.
