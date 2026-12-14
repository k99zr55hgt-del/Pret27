// Tests hors Google des fonctions de lecture de l'annuaire (node outils/test/test_annuaire.js)
const fs = require('fs'), path = require('path'), vm = require('vm'), assert = require('assert');
const dir = path.join(__dirname, '..', '..', 'apps-script');
const ctx = { console, Utilities: { formatDate: (d) => d.toISOString().slice(0, 10) } };
vm.createContext(ctx);
for (const f of ['Code.gs', 'Suivi.gs', 'Depot.gs', 'Annuaire.gs', 'Controles.gs']) vm.runInContext(fs.readFileSync(path.join(dir, f), 'utf8'), ctx, { filename: f });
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

// ===================== Contrôles complémentaires =====================
const auj = 'new Date("2026-12-14")';
const ann = (famille, date, extra) => Object.assign({ familleavis: famille, dateparution: date, registre: ['552 032 534', '552032534'] }, extra || {});
ctx.__a = [
  ann('collective', '2025-03-01', { jugement: JSON.stringify({ nature: "Jugement d'ouverture d'une procédure de redressement judiciaire" }) }),
  ann('modification', '2026-09-10', { modificationsgenerales: JSON.stringify({ descriptif: 'Modification survenue sur l\'administration : nouveau président' }) }),
  ann('modification', '2026-10-01', { modificationsgenerales: { descriptif: 'Transfert du siège social' } }),
  ann('dpc', '2024-07-01', { depot: JSON.stringify({ dateCloture: '2023-12-31', typeDepot: 'Comptes annuels' }) }),
  ann('dpc', '2023-07-01', { depot: JSON.stringify({ dateCloture: '2022-12-31' }) }),
];
const b = run('analyserBodacc_(__a, ' + auj + ')');
test('BODACC : redressement = rouge', () => assert.strictEqual(b.procedure.gravite, 'ROUGE'));
test('BODACC : dirigeant et siège récents', () => assert.strictEqual(b.modifs.map(m => m.type).sort().join(','), 'dirigeant,siege'));
test('BODACC : comptes en retard (clos 31/12/2023)', () => { assert.strictEqual(b.comptes.cloture, '2023-12-31'); assert.ok(b.comptes.retard); });
ctx.__a2 = [ann('collective', '2026-01-01', { jugement: { nature: "Jugement de clôture pour extinction du passif" } }), ann('collective', '2024-01-01', { jugement: { nature: 'Jugement d\'ouverture de sauvegarde' } })];
test('BODACC : clôture pour extinction = vert', () => assert.strictEqual(run('analyserBodacc_(__a2, ' + auj + ')').procedure.gravite, 'VERT'));
ctx.__a3 = [ann('radiation', '2025-01-01'), ann('immatriculation', '2020-01-01')];
test('BODACC : radiation', () => assert.ok(run('analyserBodacc_(__a3, ' + auj + ')').radiation));
ctx.__a4 = [ann('radiation', '2020-01-01'), ann('immatriculation', '2022-01-01')];
test('BODACC : réimmatriculée après radiation', () => assert.strictEqual(run('analyserBodacc_(__a4, ' + auj + ')').radiation, null));
test('BODACC : filtre par SIREN', () => {
  ctx.__r = [{ registre: ['552 032 534'] }, { registre: ['123456789'] }];
  assert.strictEqual(run('annoncesDuSiren_(__r, "552032534")').length, 1);
});

ctx.__gels = { Publications: { PublicationDetail: [
  { Nature: 'Personne morale', Nom: 'SOCIETE EXEMPLE SANCTIONNEE SA', RegistreDetail: [{ TypeChamp: 'ALIAS', Valeur: [{ Alias: 'EXEMPLE SANCT' }] }] },
  { Nature: 'Personne physique', Nom: 'DUPONT' }] } };
const g = run('indexGels_(__gels)');
test('gels : personnes morales + alias, pas les personnes physiques', () => {
  assert.ok(g.noms['EXEMPLE SANCTIONNEE']); assert.ok(g.noms['EXEMPLE SANCT']); assert.ok(!g.noms['DUPONT']);
});

test('IBAN : clé', () => {
  assert.ok(run('ibanValide_("FR76 3000 6000 0112 3456 7890 189")'));
  assert.ok(!run('ibanValide_("FR76 3000 6000 0112 3456 7890 188")'));
  assert.ok(run('ibanValide_("DE89370400440532013000")'));
});

ctx.__g = g;
const rc = (x) => { ctx.__x = x; return run('resultatControles_(__x, ' + auj + ')'); };
const base = { type: E, siren: '552032534', nom: 'DANONE', gels: g, ban: { label: '17 Boulevard Haussmann 75009 Paris', score: 0.9 }, iban: '', ibanAutres: [] };
test('contrôles : aucun signal = vert', () => {
  const r0 = rc(Object.assign({}, base, { annonces: [] }));
  assert.strictEqual(r0.valeurs[0], '🟢 Aucun signal'); assert.strictEqual(r0.valeurs[7], 'Rien à faire.'); assert.strictEqual(r0.valeurs.length, 9);
});
test('contrôles : redressement = rouge, consigne créances', () => {
  const r1 = rc(Object.assign({}, base, { annonces: ctx.__a }));
  assert.strictEqual(r1.valeurs[0], '🔴 Risque élevé'); assert.ok(/créances/.test(r1.valeurs[7]));
});
test('contrôles : gel des avoirs prioritaire', () => {
  const r2 = rc(Object.assign({}, base, { nom: 'Société Exemple Sanctionnée', annonces: ctx.__a }));
  assert.ok(/gels des avoirs/.test(r2.valeurs[7]));
});
test('contrôles : IBAN partagé = orange', () => {
  const r3 = rc(Object.assign({}, base, { annonces: [], iban: 'FR7630006000011234567890189', ibanAutres: [{ ligne: 12, siren: '111111118' }] }));
  assert.strictEqual(r3.valeurs[0], '🟠 À surveiller'); assert.ok(/faux RIB/.test(r3.valeurs[7]));
});
test('contrôles : BODACC indisponible ne bloque pas', () => assert.ok(/non vérifié/.test(rc(Object.assign({}, base, { annonces: null })).valeurs[1])));
test('contrôles : particulier non concerné', () => assert.strictEqual(rc({ type: 'Particulier', siren: '' }).valeurs[0], '— Non concerné'));

console.log('\n' + ok + ' tests réussis au total');
