// Tests hors Google des fonctions de lecture de l'annuaire (node outils/test/test_annuaire.js)
const fs = require('fs'), path = require('path'), vm = require('vm'), assert = require('assert');
const dir = path.join(__dirname, '..', '..', 'apps-script');
const ctx = { console };
vm.createContext(ctx);
for (const f of ['Code.gs', 'Suivi.gs', 'Depot.gs', 'Annuaire.gs']) vm.runInContext(fs.readFileSync(path.join(dir, f), 'utf8'), ctx, { filename: f });
const run = code => vm.runInContext(code, ctx);

let ok = 0;
const test = (nom, fn) => { fn(); ok++; console.log('ok -', nom); };

// 1. CSV avec en-têtes, séparateur ;, plusieurs lignes par SIREN
const csv1 = '﻿SIREN;SIRET;Raison sociale;Nom de la plateforme agréée;Adresse de facturation électronique;Statut\n' +
  '552032534;;DANONE;Plateforme Alpha;552032534_SUPPLIERS;Actif\n' +
  '552032534;;DANONE;Plateforme Alpha;552032534_HOTEL;Actif\n' +
  '542107651;;ENGIE;;;Non rattaché\n' +
  '123456789;;;;;SIREN invalide\n' +
  '652014051;65201405100033;CARREFOUR;Plateforme Beta;652014051_MASSY;Actif\n' +
  '652014051;65201405199999;CARREFOUR;Plateforme Beta;652014051_AUTRE;Actif\n';
ctx.__csv = csv1;
const lu = run('lireCsvAnnuaire_(__csv)');
test('colonnes reconnues', () => {
  assert.strictEqual(lu.erreur, undefined);
  assert.deepStrictEqual([lu.colonnes.siren, lu.colonnes.siret, lu.colonnes.pa, lu.colonnes.adresse, lu.colonnes.statut], [0, 1, 3, 4, 5]);
});
ctx.__lu = lu;
const r = (ligne, liste) => { ctx.__l = ligne; ctx.__liste = liste || null; return run('resultatAnnuaire_(__l, __lu.parSiren, __liste, "14/12/2026")'); };
const E = 'Entreprise (France)';
test('rattaché avec 2 adresses → demander laquelle', () => {
  const x = r({ type: E, siren: '552032534', siret: '' });
  assert.strictEqual(x.valeurs[0], '✅ Rattaché à une plateforme');
  assert.strictEqual(x.valeurs[1], 'Plateforme Alpha');
  assert.ok(/plusieurs adresses/.test(x.valeurs[3]));
});
test('SIRET du client → son adresse propre', () => {
  const x = r({ type: E, siren: '652014051', siret: '65201405100033' });
  assert.strictEqual(x.valeurs[2], '652014051_MASSY');
  assert.ok(/^Rien à faire/.test(x.valeurs[3]));
});
test('non rattaché', () => assert.strictEqual(r({ type: E, siren: '542107651' }).valeurs[0], '⚠️ Pas de plateforme'));
test('SIREN invalide', () => assert.strictEqual(r({ type: E, siren: '123456789' }).valeurs[0], "⛔ SIREN refusé par l'annuaire"));
test('absent du résultat', () => assert.strictEqual(r({ type: E, siren: '000000000' }).valeurs[0], '⚠️ Absent du résultat'));
test('particulier non concerné', () => assert.strictEqual(r({ type: 'Particulier', siren: '' }).valeurs[0], 'Non concerné'));
test('sans SIREN', () => assert.strictEqual(r({ type: E, siren: '' }).valeurs[0], 'SIREN inconnu'));
test('ligne vide', () => assert.strictEqual(r({ type: '', siren: '' }).valeurs[0], ''));
test('plateforme hors liste officielle', () => {
  assert.strictEqual(r({ type: E, siren: '552032534' }, ['Plateforme Beta SAS']).valeurs[0], '⚠️ Plateforme hors liste officielle');
  assert.strictEqual(r({ type: E, siren: '652014051', siret: '65201405100033' }, ['PLATEFORME BETA SAS']).valeurs[0], '✅ Rattaché à une plateforme');
});

// 2. CSV sans en-tête, virgules, guillemets
ctx.__csv = '"552 032 534","Plateforme, Alpha","x@y"\n"542107651","",""\n"652014051","B","z"\n';
test('sans en-tête : colonne SIREN devinée', () => {
  const l2 = run('lireCsvAnnuaire_(__csv)');
  assert.strictEqual(l2.colonnes.siren, 0);
  assert.ok(l2.parSiren['552032534']);
});
// 3. fichier sans SIREN → message clair
ctx.__csv = 'Nom;Ville\nA;B\n';
test('pas de colonne SIREN → erreur lisible', () => assert.ok(/colonne des SIREN/.test(run('lireCsvAnnuaire_(__csv)').erreur)));
// 4. liste des SIREN : uniques, valides
test('liste des SIREN', () => {
  ctx.__lignes = [{ siren: '552032534' }, { siren: '552032534' }, { siren: '' }, { siren: '12' }, { siren: '652014051' }];
  assert.deepStrictEqual(Array.from(run('listeSirens_(__lignes)')), ['552032534', '652014051']);
});
console.log('\n' + ok + ' tests réussis');
