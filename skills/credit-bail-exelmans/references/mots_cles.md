# Mots-clés et pièges de lecture

Les mots-clés utilisés par le scanner sont dans `mots_cles.json` (une liste par champ). Pour enrichir le repérage quand un nouveau bailleur utilise un vocabulaire différent, ajouter le terme dans ce fichier : le scanner le prendra en compte au prochain passage.

Ce document décrit **comment interpréter** ce que le scanner remonte.

## Bailleur
- C'est l'organisme qui finance (ex. filiales « Lease », « Leasing », « Financement » des banques et constructeurs). Ne pas confondre avec le **fournisseur / concessionnaire** qui vend le bien, souvent cité juste à côté.
- Indice fiable : la société qui signe « en qualité de bailleur / loueur », avec son RCS.

## Entité preneuse
- Extraire aussi le SIREN du preneur quand il figure (champ `siren`) : il sert à harmoniser les libellés d'une même entité.
- Le locataire / crédit-preneur. Reprendre la raison sociale telle qu'écrite ; si un SIREN est présent, il permet de départager des entités au nom proche.

## Type de contrat
- **Jamais de type déduit** : certains bailleurs (ex. Natiocrédimurs) n'envoient qu'un « calendrier des loyers » sans mention du type. Laisser `type_contrat` à `null` : la question est posée à l'utilisateur à l'étape 5.
- `Crédit-bail` : « crédit-bail », « leasing » avec option d'achat, régime des art. L313-7 CMF.
- `LOA` : « location avec option d'achat » (souvent particuliers/véhicules légers).
- `LLD` : « location longue durée », pas d'option d'achat, loyers incluant souvent des prestations.
- `Location financière` : location sans option d'achat, sans prestations, souvent matériel informatique ou industriel.
- En cas de doute, retenir le titre du document et mettre une alerte.

## Date de début
- Priorité : **date de début de location / mise à disposition / PV de livraison** écrite comme telle > date de la 1re échéance (première période de facturation). Ne jamais prendre la date de signature ou d'édition du document. Si seule la 1re échéance est disponible, le signaler : la convention est validée une fois par l'utilisateur à l'étape 5.
- Le contrat est souvent signé avant la livraison : la date de signature seule sous-estime la durée restante.

## Durée
- Peut être exprimée en mois, en nombre de loyers ou en trimestres. Toujours convertir en **mois** (nb de loyers × 3 si trimestriel).
- Si un 1er loyer majoré est compté dans le nombre de loyers, la durée en mois ne change pas.

## Loyer HT
- **« Total 1er loyer » n'est pas le 1er loyer** : chez plusieurs bailleurs, cette ligne additionne le 1er loyer et des frais (frais de montage, de greffe…). Le 1er loyer majoré est le montant de la **première échéance** elle-même ; s'il est égal aux loyers suivants, il n'y a pas de 1er loyer majoré (`null`).
- Prendre l'échéance **courante**, pas le 1er loyer majoré (qui est un apport).
- Si le loyer contient des prestations séparables (entretien, assurance, en LLD surtout), retenir le **loyer financier** s'il est isolé, et noter le montant des prestations dans `prestations_incluses`.
- Si seul le TTC figure : HT = TTC / 1,2 et alerte « Loyer converti TTC → HT ».
- Loyers progressifs / dégressifs : retenir le loyer en vigueur à la date de situation et mettre une alerte.

## Périodicité
- Mots : « mensuel », « trimestriel », « terme à échoir », « par mois »… Si rien n'est écrit mais que le nombre de loyers = durée en mois, c'est `Mensuel`.

## Valeur résiduelle / option d'achat
- « Valeur résiduelle », « option d'achat », « prix de levée d'option ». Montant HT.
- LLD / location financière sans option : **0**.
- Option d'achat exprimée en % du prix : calculer le montant si le prix HT du bien est connu, sinon alerte.

## Montant initial (bonus, champ `valeur_initiale_ht`)
- Définition équipe : somme des loyers **hors assurance et hors intérêts**, soit le capital financé (souvent le prix d'achat HT du bien, ou le « montant financé »). Information distincte : elle n'entre pas dans le calcul du restant dû.
- Si le contrat donne le prix du bien et un 1er loyer majoré / apport, extraire les deux séparément et le signaler en alerte.

## Contrôles de vraisemblance à faire avant d'écrire la ligne
- Loyer × durée (+ 1er loyer majoré + VR) ≥ valeur initiale : sinon un chiffre est mal lu.
- Date de fin écrite dans le contrat ≈ date de début + durée.
- Mensuel : loyer de l'ordre de 1,5 % à 3 % de la valeur du bien pour un véhicule sur 36–60 mois ; un écart d'un facteur 3 suggère un loyer trimestriel pris pour mensuel.
