# Prêt27 — le logiciel

Prêt27 prépare la base clients d'une entreprise pour la facture électronique :
il retrouve chaque client dans le répertoire officiel (INSEE), complète SIREN, SIRET, adresse et TVA,
repère les doublons, donne une consigne claire par ligne, puis surveille la base chaque mois.

Aujourd'hui, le logiciel tourne dans **Google Sheets + Apps Script** (version prototype).
Ce dépôt garde la copie officielle du code, avec l'historique de chaque version.

## Ce qu'il y a dans le dépôt

| Fichier | Rôle | Dans Apps Script |
|---|---|---|
| `apps-script/Code.gs` | Le moteur : analyse, fichiers, choix en un clic (V1.10) | fichier `Code` |
| `apps-script/Suivi.gs` | Surveillance mensuelle et e-mails (V1.5) | fichier `Suivi` |
| `apps-script/Depot.gs` | Page de dépôt en ligne, prototype privé (V1.1) | fichier `Depot` |
| `apps-script/Annuaire.gs` | Contrôle de l'annuaire de la facturation électronique (V1.0) | fichier `Annuaire` |
| `apps-script/Controles.gs` | BODACC, gel des avoirs, adresse, IBAN, rapport PDF, surveillance TVA/BODACC (V1.0) | fichier `Controles` |
| `outils/test/` | Base de test de 50 clients piégés + tests automatiques | — |
| `docs/` | Modes d'emploi | — |

## Installer ou mettre à jour

Voir [docs/INSTALLER.md](docs/INSTALLER.md). Modes d'emploi : [annuaire](docs/ANNUAIRE.md), [contrôles complémentaires et rapport PDF](docs/CONTROLES.md).

## Tests

`node outils/test/tests.js` vérifie, sans Google, les règles de l'annuaire, du BODACC, du gel des avoirs et de l'IBAN.
