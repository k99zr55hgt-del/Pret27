# Contrôles complémentaires et rapport PDF

Ces contrôles reprennent tout ce que propose TierSafe (sauf l'API pour les logiciels, qui viendra avec la version en ligne),
avec notre façon de faire : **un niveau simple et une seule consigne par ligne**.

## Lancer les contrôles

Sur un onglet déjà analysé : **Prêt27 › Contrôles complémentaires et rapport › Lancer les contrôles**.
Compter environ 1 minute pour 50 clients. Les grosses bases continuent toutes seules en arrière-plan.

Pour un **dépôt en ligne**, rien à faire : les contrôles tournent tout seuls avant l'e-mail au client,
et le rapport PDF est joint à l'e-mail.

## Ce qui est vérifié (sources officielles et gratuites)

| Contrôle | Source | Ce que voit votre client |
|---|---|---|
| Procédure collective (sauvegarde, redressement, liquidation) | BODACC | 🔴 « déclarez vos créances », ou 🟠 « surveillez ses paiements » |
| Entreprise radiée | BODACC | 🔴 « ne la facturez plus » |
| Changement de dirigeant (12 derniers mois) | BODACC | 🟠 « méfiez-vous d'un changement de RIB » |
| Transfert de siège (12 derniers mois) | BODACC | 🟠 « vérifiez l'adresse de facturation » |
| Comptes annuels non déposés depuis plus d'un an | BODACC | 🟠 signal de fragilité |
| Gel des avoirs / sanctions | Registre national des gels (DG Trésor) | 🔴 « suspendez tout paiement et vérifiez » |
| Adresse au format postal officiel | Base Adresse Nationale | l'adresse normalisée, ou 🟠 si introuvable |
| IBAN (si le fichier a une colonne IBAN ou RIB) | calcul de la clé | 🟠 clé fausse, ou même IBAN pour deux entreprises (fraude au faux RIB) |

Colonnes ajoutées (en violet, après celles de l'annuaire) : Risque · Procédure collective · Radiation / modifications ·
Comptes annuels · Gel des avoirs · Adresse normalisée · IBAN · Ce que vous devez faire · Date.
Un bloc « Contrôles complémentaires » s'ajoute à l'onglet Résumé.

## Rapport PDF daté

**Prêt27 › Contrôles complémentaires et rapport › Créer le rapport PDF daté** : synthèse, lignes qui demandent une action,
sources consultées, date et heure. Il sert de preuve du contrôle (audit). Il est aussi joint automatiquement
aux e-mails de résultat (menu 4.1 et dépôt en ligne).

## Surveillance mensuelle

En plus de l'INSEE (fermeture, déménagement, adresse, nom), le contrôle du 1er du mois vérifie maintenant :
- **TVA devenue invalide** (VIES) ;
- **nouvelles annonces BODACC** : procédure collective, radiation, changement de dirigeant, transfert de siège.

Le premier contrôle enregistre la référence ; les alertes arrivent à partir du contrôle suivant.

## Si une source ne répond pas

**Prêt27 › Contrôles complémentaires et rapport › Diagnostic : sources des contrôles** affiche la réponse de chaque source.
Envoyez une capture à Claude : c'est ce qui permet de corriger vite (comme pour le diagnostic des fautes de frappe).
Une source indisponible ne bloque jamais l'analyse : la colonne indique « non vérifié ».
