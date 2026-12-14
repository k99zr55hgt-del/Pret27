# Contrôle de l'annuaire de la facturation électronique

## Pourquoi

Depuis le 1er septembre 2026, chaque entreprise doit pouvoir recevoir ses factures électroniques
via une **plateforme agréée**. L'annuaire officiel indique, pour chaque SIREN, à quelle plateforme
l'entreprise est rattachée et à quelle(s) adresse(s) lui envoyer ses factures.
Prêt27 vérifie ça pour tous les clients de la base, en une fois.

## Comment ça marche (3 étapes, environ 2 minutes)

1. Ouvrez un onglet **déjà analysé** par Prêt27, puis **Prêt27 › Annuaire › 1. Préparer la liste pour l'annuaire**.
   Prêt27 fabrique le fichier de SIREN (un par ligne, 5 000 au maximum par fichier) et vous donne le lien.
2. Sur l'[annuaire officiel](https://facturation.chorus-pro.gouv.fr/annuaire/), partie « plusieurs structures (SIREN) » :
   **Déposer** › choisir le fichier › **Soumettre** › **Télécharger** le résultat (CSV).
   Cette étape est manuelle parce que l'annuaire demande une vérification « je ne suis pas un robot ».
3. De retour dans la feuille, sur le même onglet : **Prêt27 › Annuaire › 2. Lire le résultat de l'annuaire**,
   choisissez le CSV téléchargé.

## Ce que vous obtenez

Cinq colonnes vert pétrole, à droite des colonnes bleues du moteur :

| Colonne | Exemple |
|---|---|
| Annuaire : statut | ✅ Rattaché à une plateforme / ⚠️ Pas de plateforme / ⚠️ Plateforme hors liste officielle / ⛔ SIREN refusé |
| Plateforme agréée | le nom de sa plateforme |
| Adresse(s) de facturation électronique | la ou les adresses où envoyer ses factures |
| Annuaire : ce que vous devez faire | une action simple, comme dans le reste de Prêt27 |
| Annuaire consulté le | la date |

Et un bloc « Annuaire » en bas de l'onglet **Résumé** (donc dans l'e-mail envoyé au client).

## Plateforme radiée (facultatif)

**Prêt27 › Annuaire › Créer l'onglet « Plateformes agréées »**, puis collez en colonne A la liste officielle
des plateformes immatriculées (impots.gouv.fr). Prêt27 signale alors les clients rattachés à une plateforme
qui n'est pas dans la liste.

## À savoir

- Le format exact du fichier rendu par l'annuaire n'est pas publié : Prêt27 reconnaît les colonnes par mots-clés,
  et affiche à la fin les colonnes qu'il a reconnues. Le premier essai réel permettra d'ajuster si besoin.
- Les colonnes du client et les colonnes bleues du moteur ne sont jamais modifiées.
- Pas encore branché : la surveillance mensuelle (changement de plateforme) et le dépôt en ligne automatique.
