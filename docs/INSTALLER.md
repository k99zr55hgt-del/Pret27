# Installer ou mettre à jour le logiciel dans Google Sheets

Tout se fait dans **la feuille Prêt27** (celle qui a les menus « Prêt27 » et « Prêt27 · Suivi & messages »),
puis **Extensions › Apps Script**. À gauche, vous devez voir `Code.gs`, `Suivi.gs` et `Depot.gs`.
S'il n'y a que `Code.gs`, vous êtes dans le mauvais projet.

## Remplacer un fichier qui existe déjà (ex. Code.gs)

1. Sur GitHub, ouvrez le fichier (ex. `apps-script/Code.gs`), cliquez sur l'icône **Copier** (deux carrés) en haut à droite du code.
2. Dans Apps Script, cliquez sur `Code.gs`, puis **Cmd + A** et **Supprimer** : le fichier doit être vide.
3. **Cmd + V**, puis la **disquette**. La ligne 1 doit commencer par `/**`.

## Ajouter un nouveau fichier (ex. Annuaire)

1. À côté de **Fichiers**, cliquez sur **+ › Script** et nommez-le `Annuaire`.
2. **Effacez tout le contenu pré-rempli** (`function myFunction() {}`), sinon le code se retrouve à l'intérieur.
3. Collez le fichier, puis cliquez sur la **disquette**.

## Après chaque mise à jour

Rechargez la feuille (**Cmd + R**). Google peut redemander une autorisation :
« Paramètres avancés › Accéder au projet › Autoriser », en cochant toutes les cases.
