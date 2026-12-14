/**
 * Prêt27 — ANNUAIRE DE LA FACTURATION ÉLECTRONIQUE — V1.0 du 14/12/2026
 * ---------------------------------------------------------------------
 * À AJOUTER comme QUATRIÈME fichier « Annuaire » dans le même projet Apps Script
 * que Code.gs (moteur V1.10 ou plus), Suivi.gs et Depot.gs.
 *
 * Ce que ça fait, pour un onglet déjà analysé par le moteur :
 *  1. « Préparer la liste pour l'annuaire » : fabrique le fichier de SIREN au format demandé
 *     par l'annuaire officiel (un SIREN par ligne, sans en-tête, 5 000 au maximum par fichier).
 *  2. Vous déposez ce fichier sur l'annuaire (https://facturation.chorus-pro.gouv.fr/annuaire/,
 *     « recherche par liste ») et vous téléchargez le résultat (CSV).
 *     Cette étape reste manuelle : l'annuaire demande une vérification « je ne suis pas un robot ».
 *  3. « Lire le résultat de l'annuaire » : vous choisissez le CSV téléchargé, et Prêt27 ajoute
 *     à droite de chaque client : est-il rattaché à une plateforme agréée, laquelle, ses adresses
 *     de facturation électronique, et ce que vous devez faire.
 *  4. (Facultatif) Onglet « Plateformes agréées » : collez-y la liste officielle des plateformes
 *     immatriculées. Prêt27 signale alors les clients rattachés à une plateforme absente de la liste.
 *
 * Rien n'est modifié dans les colonnes du client, ni dans les colonnes bleues du moteur :
 * l'annuaire a ses propres colonnes (en vert pétrole), juste après.
 */

const ANNUAIRE = {
  URL: 'https://facturation.chorus-pro.gouv.fr/annuaire/',
  MAX_PAR_FICHIER: 5000,
  ONGLET_PA: 'Plateformes agréées',
  COLS: ['Annuaire : statut', 'Plateforme agréée', 'Adresse(s) de facturation électronique',
    'Annuaire : ce que vous devez faire', 'Annuaire consulté le'],
};

const STATUT = {
  OK: '✅ Rattaché à une plateforme',
  SANS_PA: '⚠️ Pas de plateforme',
  ABSENT: '⚠️ Absent du résultat',
  INVALIDE: '⛔ SIREN refusé par l\'annuaire',
  PA_INCONNUE: '⚠️ Plateforme hors liste officielle',
  NON_CONCERNE: 'Non concerné',
  SANS_SIREN: 'SIREN inconnu',
};

// ---------------------------------------------------------------- menu (appelé depuis onOpen de Code.gs)

function ajouterMenuAnnuaire_(menu) {
  return menu.addSubMenu(SpreadsheetApp.getUi().createMenu('Annuaire de la facturation électronique')
    .addItem('1. Préparer la liste pour l\'annuaire (onglet ouvert)', 'annuairePreparerListe')
    .addItem('2. Lire le résultat de l\'annuaire (onglet ouvert)', 'annuaireLireResultat')
    .addSeparator()
    .addItem('Créer l\'onglet « Plateformes agréées »', 'annuaireOngletPA'));
}

// ---------------------------------------------------------------- où sont les colonnes du moteur ?

/** Pour l'onglet Base ou un fichier importé : ligne d'en-têtes et première colonne des résultats du moteur. */
function confAnnuaire_(sh) {
  if (sh.getName() === CONFIG.BASE) return { entete: 1, col0: N_IN + 1, base: true };
  return JSON.parse(PropertiesService.getDocumentProperties().getProperty('fichier:' + sh.getSheetId()) || 'null');
}

function lignesAnalysees_(sh, conf) {
  const premiere = conf.entete + 1, last = sh.getLastRow();
  if (last < premiere) return [];
  const out = sh.getRange(premiere, conf.col0, last - premiere + 1, N_OUT).getDisplayValues();
  return out.map((o, i) => ({ ligne: premiere + i, type: o[0], niveau: o[COL_NIVEAU], siren: txt_(o[COL_SIREN]), siret: txt_(o[COL_SIRET]) }));
}

// ---------------------------------------------------------------- étape 1 : la liste de SIREN

function annuairePreparerListe() {
  const ui = SpreadsheetApp.getUi();
  const sh = SpreadsheetApp.getActiveSheet();
  const conf = confAnnuaire_(sh);
  if (!conf) { ui.alert('Ouvrez d\'abord un onglet déjà analysé par Prêt27 (menu Prêt27 › Analyser…), puis relancez.'); return; }
  const sirens = listeSirens_(lignesAnalysees_(sh, conf));
  if (!sirens.length) { ui.alert('Aucun SIREN dans cet onglet : l\'analyse n\'a retrouvé aucune entreprise française.'); return; }

  const paquets = [];
  for (let i = 0; i < sirens.length; i += ANNUAIRE.MAX_PAR_FICHIER) paquets.push(sirens.slice(i, i + ANNUAIRE.MAX_PAR_FICHIER));
  const date = Utilities.formatDate(new Date(), 'Europe/Paris', 'dd-MM HH-mm');
  const liens = paquets.map((p, k) => {
    const nom = 'Prêt27 — SIREN pour l\'annuaire — ' + sh.getName() + ' — ' + date + (paquets.length > 1 ? ' (' + (k + 1) + ')' : '') + '.txt';
    const f = DriveApp.createFile(nom, p.join('\n') + '\n', MimeType.PLAIN_TEXT);
    return '<a href="https://drive.google.com/uc?export=download&id=' + f.getId() + '" target="_blank">Télécharger le fichier' +
      (paquets.length > 1 ? ' ' + (k + 1) : '') + '</a> (' + p.length + ' SIREN)';
  });

  const html = HtmlService.createHtmlOutput(
    '<div style="font-family:Arial,sans-serif;font-size:14px;line-height:1.6">' +
    '<p><b>' + sirens.length + ' entreprises</b> à vérifier dans l\'annuaire.</p>' +
    '<p>' + liens.join('<br>') + '</p>' +
    '<ol style="padding-left:18px">' +
    '<li>Téléchargez le fichier ci-dessus.</li>' +
    '<li>Ouvrez <a href="' + ANNUAIRE.URL + '" target="_blank">l\'annuaire de la facturation électronique</a>, partie ' +
    '« rechercher les adresses de plusieurs structures (SIREN) ».</li>' +
    '<li>Cliquez sur <b>Déposer</b>, choisissez le fichier, puis <b>Soumettre</b>.</li>' +
    '<li>Cliquez sur <b>Télécharger</b> pour récupérer le résultat (CSV).</li>' +
    '<li>Revenez ici : Prêt27 › Annuaire › <b>2. Lire le résultat de l\'annuaire</b>.</li></ol>' +
    '<p style="color:#666;font-size:12px">Une copie du fichier est dans votre Google Drive. Elle ne contient que des SIREN, ' +
    'qui sont des informations publiques.</p></div>'
  ).setWidth(480).setHeight(380);
  ui.showModalDialog(html, 'Annuaire — étape 1');
}

/** SIREN uniques des entreprises françaises retrouvées par le moteur, dans l'ordre du fichier. */
/** Ajoute des colonnes à l'onglet si besoin (Sheets refuse d'écrire au-delà de la dernière colonne). */
function assezDeColonnes_(sh, n) {
  const max = sh.getMaxColumns();
  if (max < n) sh.insertColumnsAfter(max, n - max);
}

function listeSirens_(lignes) {
  const vus = {};
  return lignes.filter(l => /^\d{9}$/.test(l.siren) && !vus[l.siren] && (vus[l.siren] = true)).map(l => l.siren);
}

// ---------------------------------------------------------------- étape 2 : lecture du résultat

function annuaireLireResultat() {
  const ui = SpreadsheetApp.getUi();
  const sh = SpreadsheetApp.getActiveSheet();
  if (!confAnnuaire_(sh)) { ui.alert('Ouvrez d\'abord l\'onglet analysé dont vous avez envoyé les SIREN à l\'annuaire, puis relancez.'); return; }
  const html = HtmlService.createHtmlOutput(
    '<div style="font-family:Arial,sans-serif;font-size:14px;line-height:1.6">' +
    '<p>Choisissez le fichier CSV téléchargé depuis l\'annuaire. Il sera rapproché de l\'onglet <b>« ' + sh.getName().replace(/</g, '') + ' »</b>.</p>' +
    '<input type="file" id="f" accept=".csv,.txt"><br><br>' +
    '<button id="b" onclick="envoyer()" style="background:#1F5F6B;color:#fff;border:0;border-radius:6px;padding:8px 16px;font-size:14px">Lire le résultat</button>' +
    '<p id="m" style="color:#1F5F6B"></p></div>' +
    '<script>' +
    'function envoyer(){var f=document.getElementById("f").files[0];if(!f){m("Choisissez d\'abord le fichier.");return;}' +
    'document.getElementById("b").disabled=true;m("Lecture en cours…");' +
    'lire(f,"utf-8",function(t){if(t.indexOf("\\uFFFD")!==-1){lire(f,"windows-1252",go);}else{go(t);}});}' +
    'function lire(f,enc,cb){var r=new FileReader();r.onload=function(){cb(r.result);};r.readAsText(f,enc);}' +
    'function go(t){google.script.run.withSuccessHandler(function(x){m(x);document.getElementById("b").disabled=false;})' +
    '.withFailureHandler(function(e){m("Erreur : "+e.message);document.getElementById("b").disabled=false;})' +
    '.annuaireAppliquer(' + sh.getSheetId() + ',t);}' +
    'function m(x){document.getElementById("m").innerText=x;}' +
    '</script>'
  ).setWidth(460).setHeight(330);
  ui.showModalDialog(html, 'Annuaire — étape 2');
}

/** Appelée par la fenêtre de l'étape 2 avec le contenu du CSV. Renvoie le message affiché à l'utilisateur. */
function annuaireAppliquer(sheetId, texte) {
  const ss = SpreadsheetApp.getActive();
  const sh = ss.getSheets().filter(f => f.getSheetId() === Number(sheetId))[0];
  if (!sh) throw new Error('onglet introuvable (a-t-il été supprimé ?)');
  const conf = confAnnuaire_(sh);
  const lu = lireCsvAnnuaire_(texte);
  if (lu.erreur) throw new Error(lu.erreur);
  const listePA = lireListePA_(ss);
  const quand = Utilities.formatDate(new Date(), 'Europe/Paris', 'dd/MM/yyyy');
  const lignes = lignesAnalysees_(sh, conf);
  const res = lignes.map(l => resultatAnnuaire_(l, lu.parSiren, listePA, quand));

  // Colonnes de l'annuaire : juste après les colonnes bleues du moteur
  const c = conf.col0 + N_OUT;
  assezDeColonnes_(sh, c - 1 + ANNUAIRE.COLS.length);
  sh.getRange(conf.entete, c, 1, ANNUAIRE.COLS.length).setValues([ANNUAIRE.COLS])
    .setFontWeight('bold').setBackground('#1F5F6B').setFontColor('#FFFFFF').setWrap(true);
  if (res.length) {
    sh.getRange(conf.entete + 1, c, res.length, ANNUAIRE.COLS.length).setValues(res.map(r => r.valeurs));
    sh.getRange(conf.entete + 1, c, res.length, 1).setBackgrounds(res.map(r => [r.couleur]));
  }
  sh.setColumnWidth(c + 2, 300);
  sh.setColumnWidth(c + 3, 340);

  const bilan = bilanAnnuaire_(res);
  ecrireBilanResume_(ss, bilan, quand);
  return 'C\'est fait. Sur ' + bilan.concernes + ' entreprises françaises : ' + bilan.ok + ' rattachées à une plateforme, ' +
    bilan.sansPA + ' sans plateforme, ' + bilan.absents + ' absentes du résultat' +
    (bilan.paInconnue ? ', ' + bilan.paInconnue + ' avec une plateforme hors liste officielle' : '') +
    (bilan.invalides ? ', ' + bilan.invalides + ' SIREN refusés' : '') + '.\n\nColonnes reconnues dans le fichier : ' + lu.reconnues +
    '\n\nVous pouvez fermer cette fenêtre.';
}

// ---------------------------------------------------------------- lecture du CSV (fonctions pures, testées hors Google)

/**
 * Lit le CSV rendu par l'annuaire. Les noms exacts des colonnes ne sont pas publiés :
 * on les reconnaît par mots-clés, et on se rabat sur « la colonne qui contient des SIREN ».
 * Renvoie { parSiren: {siren: {lignes:[...]}}, reconnues: 'texte', erreur? }.
 */
function lireCsvAnnuaire_(texte) {
  const t = String(texte || '').replace(/^﻿/, '').replace(/\r\n?/g, '\n').trim();
  if (!t) return { erreur: 'le fichier est vide' };
  const premiere = t.split('\n')[0];
  const sep = [';', ',', '\t'].sort((a, b) => premiere.split(b).length - premiere.split(a).length)[0];
  const tab = parserCsv_(t, sep).filter(l => l.some(v => txt_(v)));
  if (!tab.length) return { erreur: 'le fichier est vide' };

  const norm = h => sansAccents_(h).replace(/[^A-Z0-9]+/g, ' ').trim();
  let entetes = tab[0].map(norm);
  const aDesEntetes = !entetes.some(h => /^\d{9}$/.test(h.replace(/ /g, '')));
  if (!aDesEntetes) entetes = entetes.map(() => '');
  const donnees = aDesEntetes ? tab.slice(1) : tab;

  const trouver = (test) => entetes.findIndex(test);
  const col = {};
  col.siren = trouver(h => /\bSIREN\b/.test(h) && !/SIRET/.test(h) && !/PLATEFORME|\bPA\b|PDP|OPERATEUR/.test(h));
  if (col.siren < 0) {   // pas d'en-tête reconnu : la première colonne remplie de numéros à 9 chiffres
    col.siren = (donnees[0] || []).findIndex((v, k) => donnees.slice(0, 20).filter(l => /^\d{9}$/.test(String(l[k] || '').replace(/[\s.]/g, ''))).length >= Math.min(3, donnees.length));
  }
  if (col.siren < 0) return { erreur: 'je ne trouve pas la colonne des SIREN dans ce fichier (en-têtes : ' + tab[0].join(' | ') + ')' };
  col.siret = trouver(h => /\bSIRET\b/.test(h) && !/PLATEFORME|\bPA\b|PDP/.test(h));
  col.pa = trouver(h => /(PLATEFORME|\bPA\b|PDP|OPERATEUR)/.test(h) && !/SIREN|SIRET|IDENTIFIANT|MATRICULE|NUMERO|DATE/.test(h));
  if (col.pa < 0) col.pa = trouver(h => /(PLATEFORME|\bPA\b|PDP)/.test(h) && /(NOM|RAISON|DENOMINATION)/.test(h));
  col.adresse = trouver(h => /ADRESSE/.test(h) && /(FACTURATION|ELECTRONIQUE|ADRESSAGE)/.test(h));
  if (col.adresse < 0) col.adresse = trouver(h => /(IDENTIFIANT|ADRESSAGE|ROUTAGE)/.test(h) && !/PLATEFORME|\bPA\b|PDP/.test(h));
  col.routage = trouver((h, k) => /ROUTAGE/.test(h) && k !== col.adresse);
  col.statut = trouver(h => /(STATUT|RATTACH|ETAT|ACTIF|ACTIVE)/.test(h));
  col.fin = trouver(h => /DATE/.test(h) && /FIN/.test(h));

  const parSiren = {};
  donnees.forEach(l => {
    const siren = String(l[col.siren] || '').replace(/[\s.]/g, '');
    if (!/^\d{9}$/.test(siren)) return;
    const val = k => k >= 0 ? txt_(l[k]) : '';
    const ligneTxt = sansAccents_(l.join(' '));
    (parSiren[siren] = parSiren[siren] || { lignes: [] }).lignes.push({
      siret: val(col.siret).replace(/\s/g, ''),
      pa: val(col.pa),
      adresse: [val(col.adresse), val(col.routage)].filter(Boolean).join(' / '),
      statut: val(col.statut),
      fin: val(col.fin),
      invalide: /INVALIDE|INCONNU|ERREUR/.test(ligneTxt),
    });
  });

  const noms = { siren: 'SIREN', siret: 'SIRET', pa: 'plateforme', adresse: 'adresse de facturation', routage: 'code routage', statut: 'statut', fin: 'date de fin' };
  const reconnues = Object.keys(noms).filter(k => col[k] >= 0)
    .map(k => noms[k] + ' = « ' + (aDesEntetes ? txt_(tab[0][col[k]]) : 'colonne ' + (col[k] + 1)) + ' »').join(', ');
  return { parSiren: parSiren, reconnues: reconnues, colonnes: col };
}

/** Petit lecteur CSV (guillemets, séparateur au choix). */
function parserCsv_(texte, sep) {
  const lignes = [];
  let ligne = [], champ = '', guil = false;
  for (let i = 0; i < texte.length; i++) {
    const ch = texte[i];
    if (guil) {
      if (ch === '"' && texte[i + 1] === '"') { champ += '"'; i++; }
      else if (ch === '"') guil = false;
      else champ += ch;
    } else if (ch === '"') guil = true;
    else if (ch === sep) { ligne.push(champ); champ = ''; }
    else if (ch === '\n') { ligne.push(champ); lignes.push(ligne); ligne = []; champ = ''; }
    else champ += ch;
  }
  ligne.push(champ); lignes.push(ligne);
  return lignes;
}

/** Résultat de l'annuaire pour une ligne de la base : valeurs des 5 colonnes + couleur du statut. */
function resultatAnnuaire_(l, parSiren, listePA, quand) {
  const R = (statut, pa, adr, consigne) => ({
    statut: statut,
    valeurs: [statut, pa || '', adr || '', consigne, quand],
    couleur: statut.indexOf('✅') === 0 ? '#E7F5EE' : statut.indexOf('⛔') === 0 ? '#FDE8E7' : statut.indexOf('⚠️') === 0 ? '#FDF0E4' : null,
  });
  if (!l.type && !l.siren) return { statut: '', valeurs: ['', '', '', '', ''], couleur: null };
  if (l.type && l.type !== 'Entreprise (France)') {
    return R(STATUT.NON_CONCERNE, '', '', l.type === 'Particulier'
      ? 'Rien à faire (particulier : pas dans l\'annuaire).'
      : 'Rien à faire (client étranger : pas dans l\'annuaire français).');
  }
  if (!/^\d{9}$/.test(l.siren)) return R(STATUT.SANS_SIREN, '', '', 'Retrouvez d\'abord son SIREN (voir « Ce que vous devez faire »), puis refaites la vérification de l\'annuaire.');

  const trouve = parSiren[l.siren];
  if (!trouve) return R(STATUT.ABSENT, '', '', 'Ce SIREN n\'apparaît pas dans le résultat : vérifiez que vous avez bien déposé le dernier fichier, ou consultez sa fiche sur l\'annuaire.');
  const lignes = trouve.lignes;
  if (lignes.every(x => x.invalide && !x.pa && !x.adresse)) return R(STATUT.INVALIDE, '', '', 'L\'annuaire ne reconnaît pas ce SIREN : vérifiez-le auprès de votre client.');

  // Rattachements actifs : on ignore les lignes dont le statut dit clairement « inactif / fermé / non rattaché »
  const inactif = s => /\b(NON|INACTIF|INACTIVE|FERME|CLOS|AUCUN|SANS|FALSE|FAUX)\b/.test(sansAccents_(s));
  const actives = lignes.filter(x => (x.pa || x.adresse) && !inactif(x.statut));
  if (!actives.length) {
    return R(STATUT.SANS_PA, '', '', 'Votre client n\'a pas encore choisi de plateforme agréée dans l\'annuaire : demandez-lui laquelle il utilise (e-mail type prêt).');
  }
  // Si le SIRET du client a sa propre adresse, c'est elle qu'on retient
  const propres = l.siret ? actives.filter(x => x.siret === l.siret) : [];
  const retenues = propres.length ? propres : actives;
  const uniques = arr => arr.filter((v, i) => v && arr.indexOf(v) === i);
  const pas = uniques(retenues.map(x => x.pa));
  const adresses = uniques(retenues.map(x => x.adresse));
  const adrTxt = adresses.slice(0, 3).join('  |  ') + (adresses.length > 3 ? '  |  … (' + adresses.length + ' adresses)' : '');

  if (listePA && pas.length) {
    const horsListe = pas.filter(p => !paConnue_(p, listePA));
    if (horsListe.length) {
      return R(STATUT.PA_INCONNUE, pas.join(', '), adrTxt, 'La plateforme « ' + horsListe[0] + ' » n\'est pas dans la liste officielle des plateformes agréées : ' +
        'prévenez votre client et demandez-lui s\'il en a changé.');
    }
  }
  if (adresses.length > 1) {
    return R(STATUT.OK, pas.join(', '), adrTxt, 'Votre client a plusieurs adresses de facturation électronique : demandez-lui laquelle utiliser pour vos factures (service ou établissement).');
  }
  return R(STATUT.OK, pas.join(', '), adrTxt, 'Rien à faire : vos factures pourront lui être envoyées' + (pas.length ? ' via sa plateforme' : '') + '.');
}

function paConnue_(nom, listePA) {
  const n = x => sansAccents_(x).replace(/\b(SAS|SASU|SA|SARL|SE|EURL)\b/g, '').replace(/[^A-Z0-9]/g, '');
  const cible = n(nom);
  if (!cible) return true;
  return listePA.some(p => { const q = n(p); return q && (q === cible || q.indexOf(cible) !== -1 || cible.indexOf(q) !== -1); });
}

function bilanAnnuaire_(res) {
  const compte = s => res.filter(r => r.statut === s).length;
  const concernes = res.filter(r => r.statut && r.statut !== STATUT.NON_CONCERNE).length;
  return {
    concernes: concernes, ok: compte(STATUT.OK), sansPA: compte(STATUT.SANS_PA), absents: compte(STATUT.ABSENT),
    invalides: compte(STATUT.INVALIDE), paInconnue: compte(STATUT.PA_INCONNUE), sansSiren: compte(STATUT.SANS_SIREN),
    plusieurs: res.filter(r => r.statut === STATUT.OK && String(r.valeurs[3]).indexOf('plusieurs adresses') !== -1).length,
  };
}

// ---------------------------------------------------------------- résumé et liste des plateformes

/** Ajoute (ou remplace) le bloc « Annuaire » en bas de l'onglet Résumé. */
function ecrireBilanResume_(ss, b, quand) {
  const sh = ss.getSheetByName(CONFIG.RESUME);
  if (!sh) return;
  const valeurs = sh.getRange(1, 1, Math.max(sh.getLastRow(), 1), 1).getDisplayValues().map(l => l[0]);
  const debut = valeurs.indexOf('Annuaire de la facturation électronique');
  if (debut !== -1) sh.getRange(debut + 1, 1, sh.getLastRow() - debut, 2).clearContent().setBackground(null).setFontWeight('normal');
  const ligne0 = (debut !== -1 ? debut : sh.getLastRow() + 1) + 1;
  const bloc = [
    ['Annuaire de la facturation électronique', 'Clients'],
    ['Entreprises françaises vérifiées', b.concernes],
    [STATUT.OK, b.ok],
    ['   dont avec plusieurs adresses (à préciser avec le client)', b.plusieurs],
    [STATUT.SANS_PA, b.sansPA],
    [STATUT.PA_INCONNUE, b.paInconnue],
    [STATUT.ABSENT, b.absents],
    [STATUT.INVALIDE, b.invalides],
    [STATUT.SANS_SIREN + ' (à retrouver d\'abord)', b.sansSiren],
    ['Annuaire consulté le', quand],
  ];
  sh.getRange(ligne0, 1, bloc.length, 2).setValues(bloc);
  sh.getRange(ligne0, 1, 1, 2).setFontWeight('bold');
  sh.getRange(ligne0 + 2, 1, 1, 2).setBackground('#E7F5EE');
}

/** Liste des plateformes agréées collée par l'utilisateur dans l'onglet dédié (colonne A), ou null. */
function lireListePA_(ss) {
  const sh = ss.getSheetByName(ANNUAIRE.ONGLET_PA);
  if (!sh || sh.getLastRow() < 2) return null;
  const noms = sh.getRange(2, 1, sh.getLastRow() - 1, 1).getDisplayValues().map(l => txt_(l[0])).filter(Boolean);
  return noms.length ? noms : null;
}

function annuaireOngletPA() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(ANNUAIRE.ONGLET_PA);
  if (!sh) sh = ss.insertSheet(ANNUAIRE.ONGLET_PA);
  if (!txt_(sh.getRange('A1').getValue())) {
    sh.getRange('A1:B1').setValues([['Nom de la plateforme agréée', 'SIREN (facultatif)']]).setFontWeight('bold')
      .setBackground('#1F5F6B').setFontColor('#FFFFFF');
    sh.setColumnWidth(1, 320);
  }
  SpreadsheetApp.getUi().alert('Onglet « ' + ANNUAIRE.ONGLET_PA + ' » prêt.\n\nCollez dans la colonne A, à partir de la ligne 2, les noms des plateformes ' +
    'de la liste officielle des plateformes immatriculées (site impots.gouv.fr, rubrique facturation électronique).\n\n' +
    'Ensuite, à chaque lecture du résultat de l\'annuaire, Prêt27 signalera les clients rattachés à une plateforme absente de cette liste.');
}
