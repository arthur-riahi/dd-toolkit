---
name: "credit-bail-exelmans"
description: Construit le tableau Excel de dette de crédit-bail (capital restant dû par contrat et par date de clôture) à partir des contrats PDF envoyés par une cible en VDD/DD (crédit-bail, LOA, LLD, leasing, location financière). À utiliser dès qu'un utilisateur Exelmans / Transaction Services fournit des contrats de crédit-bail, de leasing, de LOA ou de LLD (un ou plusieurs PDF, un dossier ou un ZIP) et veut les recenser, en extraire les loyers, durées et valeurs résiduelles, ou calculer la dette de crédit-bail / le restant dû, même s'il ne dit pas explicitement « tableau » ou « crédit-bail » (ex. « peux-tu traiter les contrats de leasing véhicules du client », « recense les contrats de financement de la flotte »).
---

# Tableau de dette de crédit-bail (Exelmans – Transaction Services)

**Version du skill : v1 (03/12/2026).** La mentionner dans la restitution.

> **Règles communes Exelmans** : lire `references/regles-exelmans.md` avant de commencer. Ce fichier rassemble les règles partagées par tous les outils du plugin exelmans-dd (ne jamais inventer, formules visibles, contrôles, charte, recalcul, enchaînement des outils). Une règle propre à ce skill, plus précise, prime.

## Objectif et principes

Transformer un lot de contrats PDF en **un classeur Excel au format Exelmans où chaque ligne = un contrat = un PDF**, avec le capital restant dû, incluant l'option d'achat, au 31/12 des 3 années passées et des 3 années à venir.

Principes non négociables — **une valeur fausse est bien plus grave qu'une case vide** (elle part dans la dette nette et dans le prix, et personne ne relancera l'outil pour comparer) :

1. **Ne jamais inventer, ne jamais supposer.** N'extraire que ce qui est **écrit** dans le document. Aucune déduction d'interprétation : un type de contrat non écrit n'est pas « déduit de la structure », il reste vide et fait l'objet d'une question. Seules deux conversions purement mécaniques sont admises, et signalées dans `deduits` : trimestres → mois, et TTC → HT (÷ 1,2) **uniquement** si le HT n'est écrit nulle part.
2. **Ne jamais choisir entre deux valeurs.** Si le document contient plusieurs valeurs possibles pour un champ (ex. « 1er loyer » 3 000,00 et « Total 1er loyer » 3 060,00 incluant des frais), laisser le champ vide et le signaler : c'est l'utilisateur qui tranche.
3. **Double lecture obligatoire.** Toute valeur lue par l'assistant est confrontée par script à une seconde lecture indépendante du PDF. Seules les valeurs concordantes (ou validées par l'utilisateur) entrent dans le tableau ; les autres sont retirées et deviennent des questions.
4. **Juger ce qu'on lit** comme un analyste TS, et **poser les questions avant de générer** le fichier.
5. **Aller vite** : pas de rédaction de justification ; lire les fiches regroupées ; écrire `contrats.json` en une ou deux fois.

## Déroulé (7 étapes, dans l'ordre)

1. **Scanner** les PDF
2. **Pré-extraire** avec les lecteurs par bailleur (sans modèle)
3. **Compléter** ce que les lecteurs n'ont pas trouvé → `contrats.json`
4. **Vérifier** par double lecture et contrôles de cohérence → `anomalies.md`
5. **Revue critique et questions** à l'utilisateur — attendre ses réponses
6. **Générer** le classeur
7. **Restituer**

## Les colonnes du livrable

### Indispensables (9)

| Champ JSON | Règle |
|---|---|
| `fichier_source` | Nom exact du PDF |
| `bailleur` | Société qui finance / loue (pas le fournisseur ni le concessionnaire) |
| `entite_preneuse` | Raison sociale du preneur **telle qu'écrite** (harmonisation décidée par l'utilisateur à l'étape 5) |
| `type_contrat` | `Crédit-bail`, `LOA`, `LLD`, `Location financière` ou `Autre` — **uniquement s'il est écrit** dans le document, sinon `null` |
| `date_debut` | `AAAA-MM-JJ`. Priorité : mise à disposition / PV de livraison > 1re échéance > signature |
| `duree_mois` | Entier, en mois |
| `loyer_ht` | Échéance **courante HT**, hors 1er loyer majoré ; loyer financier hors prestations si elles sont isolées |
| `periodicite` | `Mensuel`, `Trimestriel`, `Semestriel` ou `Annuel` |
| `valeur_residuelle_ht` | Montant HT ; **0 écrit explicitement** en LLD ou sans option |

### Bonus (si trouvés, sinon `null`)

`immatriculation` (format `AA-123-AA`), `marque` et `modele` (séparés, en majuscules, sans répétition), `numero_contrat`, `siren` (du preneur), `valeur_initiale_ht` (**montant initial** : somme des loyers hors assurance et hors intérêts, c.-à-d. le montant financé ; information distincte, **n'entre pas dans le calcul**), `premier_loyer_majore_ht`, `date_fin_contractuelle`, `loyer_ttc`, `prestations_incluses`, `avenant`.

### Suivi (courts)

- `deduits` : uniquement les conversions mécaniques admises (`"TTC ÷ 1,2"`, `"trimestres → mois"`) et, après l'étape 5, `"validé par l'utilisateur"` (valeur tranchée ou confirmée par l'utilisateur, ex. immatriculation reprise du nom de fichier, libellé d'entité harmonisé, type de contrat non écrit).
- `alertes` : vrais problèmes propres au contrat (scan illisible, avenant, deux valeurs possibles…). Pas d'alerte pour un comportement normal.
- `decisions` : réponses de l'utilisateur propres à ce contrat.
- `a_confirmer` : rempli par le script de vérification (ne pas l'écrire soi-même).

### Calculées par le classeur (toujours en formules)

Loyer mensuel HT, loyer total HT (= loyer mensuel × durée), date de fin, et **« Capital restant dû, incluant option d'achat (en K€) »** :

> Restant dû = −(loyer total − loyer mensuel × loyers payés + valeur résiduelle) / 1 000
> Loyers payés = mois entiers entre la date de début et la date de clôture + 1 (terme à échoir, convention Exelmans)
> 0 avant la date de début et une fois tous les loyers payés.

**Dates de clôture : toujours au 31/12**, déduites de la date du jour : 3 années passées et 3 années à venir, année en cours comprise. Ne pas poser de question sur les dates. Elles sont écrites dans l'en-tête du bloc restant dû et lues par les formules : un TS peut insérer une colonne (ex. 30/06), y taper la date et recopier la formule voisine.

## Étape 1 — Scanner

```bash
python scripts/scan_pdfs.py <dossier_pdf> <dossier_travail>
```

Texte intégral (`texte/`), fiches de repérage, **`fiches_toutes.md`** (toutes les fiches dans un seul fichier) et `inventaire.csv` (PDF à risque). OCR automatique à 200 dpi avec redressement des pages de travers ou à l'envers, PDF traités en parallèle. Ne pas refaire l'OCR à la main.

## Étape 2 — Pré-extraire (lecteurs par bailleur)

```bash
python scripts/pre_extraire.py <dossier_travail> [--lecteurs-extra <dossier_travail>/lecteurs]
```

Les formats de bailleurs connus (`scripts/lecteurs/*.py`) sont lus par script. Résultat : `pre_contrats.json` (champs déjà lus + liste `a_completer`). Si au moins 5 PDF partagent un format sans lecteur, écrire un lecteur temporaire dans `<dossier_travail>/lecteurs/` en suivant `scripts/lecteurs/_modele.py` (règle : il ne renvoie que ce qu'il lit avec certitude), relancer avec `--lecteurs-extra`, le signaler à la restitution.

## Étape 3 — Compléter

Partir de `pre_contrats.json`. Pour les champs manquants, lire **`fiches_toutes.md`**, puis `texte/<pdf>.txt` seulement si nécessaire. **PDF scannés** (méthode `ocr` ou `mixte` dans `inventaire.csv`) : lire les montants et dates indispensables sur **l'image de la page** (`pdftoppm -r 150 -png -f <page> -l <page>`), pas dans le texte OCR — sinon l'assistant et la seconde lecture partiraient de la même erreur d'OCR et ne seraient plus indépendants. Voir `references/mots_cles.md` (synonymes et pièges : « Total 1er loyer » incluant des frais ≠ 1er loyer majoré, TTC/HT, trimestriel, prestations en LLD…).

Écrire `<dossier_travail>/contrats.json` (liste, une entrée par contrat) :

```json
{"fichier_source": "AB-123-CD CONTRAT NCM A0000001.pdf", "bailleur": "Natiocrédimurs", "entite_preneuse": "Société Exemple SARL",
 "type_contrat": null, "date_debut": "2024-01-15", "duree_mois": 48, "loyer_ht": 450.00,
 "periodicite": "Mensuel", "valeur_residuelle_ht": 200.00, "immatriculation": null,
 "marque": "PEUGEOT", "modele": "PARTNER", "numero_contrat": "A0000001",
 "deduits": {}, "alertes": ["Type de contrat non écrit sur le calendrier des loyers"]}
```

Montants en décimaux, **au centime près tels qu'écrits**. Entité preneuse : libellé tel qu'écrit (l'harmonisation se décide à l'étape 5). Immatriculation absente du document : `null` (la reprise du nom de fichier se décide à l'étape 5). PDF multi-contrats → une ligne par contrat. Document non contractuel → `type_contrat` = `Autre` + alerte.

## Étape 4 — Vérifier (double lecture)

```bash
python scripts/verifier_contrats.py <dossier_travail>
```

Le script lance la seconde lecture (`lecture_independante.py` : valeurs placées après les libellés usuels, et analyse de l'échéancier — loyer le plus fréquent dont le TTC = HT × 1,2, nombre d'échéances, 1re date, pas entre dates, ligne finale d'option) puis confronte chaque champ :

- **Certain** : les deux lectures concordent sans ambiguïté, ou l'utilisateur a validé ;
- **À confirmer** : lectures divergentes, plusieurs valeurs possibles dans le PDF, ou une seule lecture. La valeur est **retirée du champ** et consignée dans `a_confirmer` (valeur lue, candidats, motif).

Il contrôle aussi les cohérences (montant initial vs loyers, HT/TTC, date de fin vs début + durée, durée inhabituelle, LLD avec VR, marque/modèle, libellés d'entité, doublons, loyers différents pour des véhicules identiques), normalise marque/modèle, regroupe dans `decisions.json` ce qui se répète, et écrit `anomalies.md`.

Ne pas « corriger » une divergence en recopiant la valeur de la seconde lecture : relire le PDF. Si la relecture lève le doute (erreur de l'assistant évidente), corriger `contrats.json` et relancer ; sinon, laisser la question à l'utilisateur.

## Étape 5 — Revue critique et questions (obligatoire, avant toute génération)

Relire `anomalies.md`, y ajouter son jugement d'analyste, puis **s'arrêter** et présenter :

1. **Le bilan** : PDF, contrats, contrats entièrement certains.
2. **Les questions**, regroupées par nature, 8 au maximum, les plus lourdes en impact d'abord. Pour chacune : contrats concernés, ce qui est écrit dans le PDF (les candidats), pourquoi il y a doute, et la réponse proposée **uniquement parmi les valeurs lues dans le document** (jamais une valeur supposée). Exemples :
   - « 13 documents n'indiquent pas l'immatriculation. Je reprends celle du nom de fichier ? »
   - « 7 calendriers Natiocrédimurs ne mentionnent pas le type de contrat (les 6 plus anciens du même bailleur indiquent "Crédit Bail"). Confirmez-vous crédit-bail ? »
   - « EF-456-GH : 1er loyer 3 000,00 € HT ; la ligne "Total 1er loyer" (3 060,00 €) inclut 60,00 € de frais. Je retiens 3 000,00 € ? »
3. **Les décisions communes** proposées et les points d'information, en liste courte.

Ne pas générer avant la réponse. « OK » = réponses proposées. Pour chaque réponse : écrire la valeur dans `contrats.json` avec `deduits[champ] = "validé par l'utilisateur"`, et les décisions valant pour tout le dossier dans `decisions.json`. Relancer `verifier_contrats.py`. Un champ sans réponse reste vide.

## Étape 6 — Générer

```bash
python scripts/build_excel.py <dossier_travail>/contrats.json <sortie.xlsx> --cible "Nom du projet ou de la cible"
```

Recalculer et vérifier l'absence d'erreur de formule (skill xlsx, `recalc.py`). Format Exelmans (ne pas le modifier) : Segoe UI 9, texte noir, pas de quadrillage, bandeau gris clair à titres verts, ligne de total verte, aucune autre couleur. Onglets : **Dette de crédit-bail** (contrats, restant dû, traçabilité et contrôles, « Décisions de l'analyse » sous le tableau), **Synthèse**, **Méthode**. Une case vide affiche « n.d. » dans le restant dû : c'est voulu.

## Étape 7 — Restituer

Réponse courte : contrats par type, dette totale à chaque 31/12, décisions prises, **champs restés à confirmer** (et leur effet : « n.d. » dans la dette), lecteur(s) créé(s), puis le classeur.

## Maintenance du skill (développeurs)

Avant de livrer une nouvelle version, lancer `scripts/test_reference.py` sur un dossier de référence validé par un analyste : **0 candidat unique faux** dans la seconde lecture et **0 valeur fausse** dans le résultat sont exigés.
