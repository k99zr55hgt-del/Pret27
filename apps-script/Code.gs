/**
 * Prêt27 — moteur V1.10 (analyse + fichiers) — 14/12 : menus « Annuaire » (Annuaire.gs) et « Contrôles complémentaires » (Controles.gs).
 * V1.9 — 11/12 : branché sur le dépôt en ligne (Depot.gs).
 * V1.8 — 11/12 : choix en un clic (colonne « Votre choix »).
 * V1.7 : colonne « Ce que vous devez faire » + résumé par action.
 * V1.6.4 — 11/12 : fautes de frappe, moins de bruit, noms trop courants, grosses bases en continu.
 * V1.5.2 — 11/12 soir : bonne société d'un groupe choisie par le nom exact, puis par l'adresse
 *   (adresse prise en compte seulement si le code postal correspond).
 * V1.4 — 11/12 : recherche plus prudente (jamais de « OK » hors du code postal du client),
 *   vrai siège quand le SIREN est donné, doublons par SIREN, Monaco à part
 * Google Sheets + Apps Script
 *
 * Ce script ajoute un menu « Prêt27 » au tableau.
 * 1. « Préparer la feuille » crée l'onglet Base avec les bonnes colonnes.
 * 2. Collez votre base clients dans les colonnes A à G.
 * 3. « Analyser la base » cherche chaque client dans le répertoire officiel
 *    des entreprises (API Recherche d'entreprises, data.gouv.fr), complète
 *    les informations et donne un niveau : OK / À corriger / Bloquant.
 * Si la base est longue, l'analyse s'arrête au bout de 5 minutes :
 * relancez « Analyser la base », elle reprend où elle s'était arrêtée.
 */

const CONFIG = {
  API: 'https://recherche-entreprises.api.gouv.fr/search',
  PAUSE_MS: 400,
  PAUSE_INSEE_MS: 2100, // l'INSEE autorise 30 appels par minute
  MAX_MS: 5 * 60 * 1000,  // Google coupe un script à 6 minutes : on s'arrête avant
  BASE: 'Base',
  RESUME: 'Résumé',
};

// Colonnes à remplir par l'utilisateur (A à G)
const IN = ['Nom du client', 'Code postal', 'Ville', 'Pays', 'SIREN ou SIRET (si connu)', 'N° TVA (si connu)', 'Adresse (si connue)'];

// Colonnes remplies par l'outil (à partir de H)
const OUT = ['Type de client', 'Niveau', 'Ce que vous devez faire', 'Votre choix', 'Ce qui a été fait / à faire', 'SIREN', 'SIRET', 'Raison sociale officielle',
  'Adresse officielle', 'Code postal officiel', 'Ville officielle', 'N° TVA intracom (calculé)', 'Entreprise active',
  'Code NAF', 'Candidats possibles', 'Fiche entreprise', 'TVA vérifiée (VIES)', 'Déjà prête avant Prêt27'];

const N_IN = IN.length;
const N_OUT = OUT.length;
const COL_NIVEAU = 1;   // index dans OUT
const COL_A_FAIRE = 2;  // consigne pour le client (calculée à l'écriture de la ligne)
const COL_CHOIX = 3;    // liste déroulante : le client choisit l'entreprise proposée
const COL_ACTION = 4;
const COL_SIREN = 5;
const COL_SIRET = 6;
const COL_RS = 7, COL_ADR = 8, COL_CP = 9, COL_VILLE = 10, COL_TVA = 11, COL_ACTIF = 12, COL_NAF = 13, COL_CAND = 14, COL_FICHE = 15;
const COL_VIES = 16;
const COL_AVANT = 17;
const AUCUNE = 'Aucune ne correspond';

const NIV = { OK: '✅ OK', CORR: '⚠️ À corriger', BLOQ: '⛔ Bloquant' };
const COULEUR = { '✅ OK': '#E7F5EE', '⚠️ À corriger': '#FDF0E4', '⛔ Bloquant': '#FDE8E7' };

const UE = ['ALLEMAGNE', 'AUTRICHE', 'BELGIQUE', 'BULGARIE', 'CHYPRE', 'CROATIE', 'DANEMARK', 'ESPAGNE', 'ESTONIE',
  'FINLANDE', 'GRECE', 'HONGRIE', 'IRLANDE', 'ITALIE', 'LETTONIE', 'LITUANIE', 'LUXEMBOURG', 'MALTE', 'PAYS-BAS',
  'PAYS BAS', 'POLOGNE', 'PORTUGAL', 'ROUMANIE', 'SLOVAQUIE', 'SLOVENIE', 'SUEDE', 'TCHEQUIE', 'REPUBLIQUE TCHEQUE',
  'DE', 'AT', 'BE', 'BG', 'CY', 'HR', 'DK', 'ES', 'EE', 'FI', 'GR', 'EL', 'HU', 'IE', 'IT', 'LV', 'LT', 'LU', 'MT',
  'NL', 'PL', 'PT', 'RO', 'SK', 'SI', 'SE', 'CZ',
  'GERMANY', 'AUSTRIA', 'BELGIUM', 'BULGARIA', 'CYPRUS', 'CROATIA', 'DENMARK', 'SPAIN', 'ESTONIA', 'FINLAND', 'GREECE',
  'HUNGARY', 'IRELAND', 'ITALY', 'LATVIA', 'LITHUANIA', 'MALTA', 'NETHERLANDS', 'POLAND', 'ROMANIA', 'SLOVAKIA',
  'SLOVENIA', 'SWEDEN', 'CZECH REPUBLIC', 'CZECHIA'];
// Territoires traités comme la France (répertoire Sirene)
const FRANCE = ['FRANCE', 'FR', 'FRA', 'FRANCE METROPOLITAINE', 'GUADELOUPE', 'MARTINIQUE', 'GUYANE', 'LA REUNION', 'REUNION', 'MAYOTTE'];

const FORMES = ['SE', 'SCA', 'SAS', 'SASU', 'SARL', 'EURL', 'SA', 'SCI', 'SNC', 'SCOP', 'SELARL', 'SELAS', 'EI', 'EIRL', 'SC',
  'SCM', 'SCP', 'GIE', 'ETS', 'ETABLISSEMENTS', 'STE', 'SOCIETE', 'CIE', 'ET', 'LA', 'LE', 'LES', 'DE', 'DU', 'DES', 'L', 'D'];

// ---------------------------------------------------------------- menu

function onOpen() {
  const menu = SpreadsheetApp.getUi().createMenu('Prêt27')
    .addItem('1. Préparer la feuille', 'preparer')
    .addItem('2. Analyser la base', 'analyser')
    .addSeparator()
    .addItem('Analyser le fichier importé (onglet ouvert)', 'analyserFichier')
    .addItem('Exporter le fichier corrigé', 'exporterFichier')
    .addSeparator()
    .addItem('Effacer les résultats', 'effacerResultats')
    .addItem('Tester la connexion', 'testerConnexion')
    .addItem('Diagnostic : fautes de frappe', 'diagnosticFautes')
    .addSeparator()
    .addItem('Activer le dépôt en ligne (prototype)', 'activerDepotEnLigne')
    .addItem('Clé INSEE', 'enregistrerCleInsee');
  // Fichier Annuaire.gs (s'il est installé) : contrôle de l'annuaire de la facturation électronique
  if (typeof ajouterMenuAnnuaire_ === 'function') { menu.addSeparator(); ajouterMenuAnnuaire_(menu); }
  // Fichier Controles.gs (s'il est installé) : BODACC, gel des avoirs, adresse, IBAN, rapport PDF
  if (typeof ajouterMenuControles_ === 'function') ajouterMenuControles_(menu);
  menu.addToUi();
}

function preparer() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(CONFIG.BASE);
  if (!sh) sh = ss.insertSheet(CONFIG.BASE, 0);
  ecrireEntetes_(sh);
  // Les numéros doivent rester du texte (sinon Sheets supprime les zéros de tête)
  sh.getRange('B:B').setNumberFormat('@');
  sh.getRange('E:E').setNumberFormat('@');
  sh.getRange(1, N_IN + COL_SIREN + 1, sh.getMaxRows(), 2).setNumberFormat('@');
  sh.getRange(1, N_IN + 1 + COL_CP, sh.getMaxRows(), 1).setNumberFormat('@'); // code postal officiel
  sh.setColumnWidths(1, N_IN + N_OUT, 150);
  sh.setColumnWidth(N_IN + COL_ACTION + 1, 320);
  sh.setColumnWidth(N_IN + 1 + COL_CAND, 360);
  sh.setColumnWidth(N_IN + 1 + COL_A_FAIRE, 320);
  SpreadsheetApp.getUi().alert('La feuille « Base » est prête.\n\nCollez votre base clients dans les colonnes noires (A à G), ' +
    'une ligne par client. Seul le nom est indispensable ; le code postal améliore beaucoup les résultats.\n\n' +
    'Ensuite : menu Prêt27 › 2. Analyser la base.');
}

function ecrireEntetes_(sh) {
  sh.getRange(1, 1, 1, N_IN + N_OUT).setValues([IN.concat(OUT)]).setFontWeight('bold').setWrap(true);
  sh.getRange(1, 1, 1, N_IN).setBackground('#0F1115').setFontColor('#FFFFFF');
  sh.getRange(1, N_IN + 1, 1, N_OUT).setBackground('#2440E6').setFontColor('#FFFFFF');
  sh.setFrozenRows(1);
}

function effacerResultats() {
  const sh = SpreadsheetApp.getActive().getSheetByName(CONFIG.BASE);
  if (!sh || sh.getLastRow() < 2) return;
  sh.getRange(2, N_IN + 1, sh.getLastRow() - 1, N_OUT).clearContent().setBackground(null);
}

// ---------------------------------------------------------------- analyse

function analyser() {
  const start = Date.now();
  const ss = SpreadsheetApp.getActive();
  const sh = ss.getSheetByName(CONFIG.BASE);
  if (!sh) { SpreadsheetApp.getUi().alert('Lancez d\'abord « 1. Préparer la feuille ».'); return; }
  const last = sh.getLastRow();
  if (last < 2) { SpreadsheetApp.getUi().alert('La feuille Base est vide.'); return; }
  if (sh.getRange(1, N_IN + 1, 1, N_OUT).getDisplayValues()[0].join('|') !== OUT.join('|')) ecrireEntetes_(sh); // feuille d'une ancienne version

  const rows = sh.getRange(2, 1, last - 1, N_IN + N_OUT).getDisplayValues();
  let traitees = 0, enPause = false;

  for (let i = 0; i < rows.length; i++) {
    const r = rows[i];
    if (r[N_IN + COL_NIVEAU]) continue;                 // déjà analysée
    if (!String(r[0]).trim() && !String(r[4]).trim()) continue; // ligne vide
    if (Date.now() - start > CONFIG.MAX_MS) { enPause = true; break; }

    let out;
    try {
      out = analyserLigne(r.slice(0, N_IN));
    } catch (e) {
      out = vide_();               // niveau laissé vide : la ligne sera retentée au prochain lancement
      out[COL_ACTION] = 'Erreur technique, ligne à relancer : ' + e.message;
    }
    ecrireLigne_(sh, i + 2, out);
    rows[i] = r.slice(0, N_IN).concat(out);
    traitees++;
  }

  marquerDoublons_(sh, rows);
  const score = ecrireResume_(ss, rows).apres;
  try { activerChoix_(); } catch (e) { /* autorisation manquante : le choix en un clic sera activé au prochain lancement */ }

  if (enPause) {
    SpreadsheetApp.getUi().alert(traitees + ' lignes analysées. La base est longue : relancez « 2. Analyser la base » pour continuer.');
  } else {
    SpreadsheetApp.getUi().alert('Analyse terminée.\n\nVotre base est maintenant prête à ' + score + ' %.\nAvant / après et détail : onglet « Résumé ».');
  }
}

/**
 * Analyse une ligne. Entrée : [nom, cp, ville, pays, id, tva, adresse]
 * Sortie : tableau de N_OUT valeurs (voir OUT).
 */
function analyserLigne(entree, opts) {
  const choix = !!(opts && opts.choix);
  const nom = txt_(entree[0]);
  let cp = txt_(entree[1]).replace(/\s/g, '');
  const ville = txt_(entree[2]);
  const pays = txt_(entree[3]);
  let cpTrouve = false;
  if (!/^\d{5}$/.test(cp)) {                      // code postal absent : on le cherche dans l'adresse ou la ville
    const m = (txt_(entree[6]) + ' ' + ville).match(/\b(\d{5})\b/);
    if (m) { cp = m[1]; cpTrouve = true; }
    else if (/^\d{4}$/.test(cp)) { cp = '0' + cp; cpTrouve = true; } // « 6000 » au lieu de « 06000 » (zéro perdu par Excel)
  }
  const id = txt_(entree[4]).replace(/\D/g, '');
  const adrClient = txt_(entree[6]);
  const tvaIn = txt_(entree[5]).replace(/[\s.\-]/g, '').toUpperCase();
  const out = vide_();
  const notes = [];

  // 1. Pays : le client est-il concerné par la facture électronique française ?
  let zone = zonePays_(pays);
  if (zone === 'FR' && /^980\d\d$/.test(cp)) zone = 'MONACO';
  if (zone === 'MONACO') {
    out[0] = 'Monaco';
    out[COL_ACTION] = 'Société monégasque : absente du répertoire Sirene. Monaco fait partie du territoire TVA français : ' +
      'demander son n° de TVA intracom (FR…) et vérifier comment la facturer.';
    out[COL_NIVEAU] = NIV.CORR;
    out[COL_AVANT] = 'Non';
    if (tvaIn) {
      const v = vies_(tvaIn);
      out[COL_VIES] = v;
      if (v === 'Oui') { out[COL_NIVEAU] = NIV.OK; out[COL_AVANT] = 'Oui'; out[COL_ACTION] = 'Société monégasque, n° TVA vérifié (VIES).'; }
    }
    return out;
  }
  if (zone === 'UE') {
    out[0] = 'Étranger (UE)';
    out[COL_ACTION] = 'Client établi dans l\'UE : hors facture électronique française, relève de l\'e-reporting.';
    if (!tvaIn) {
      out[COL_NIVEAU] = NIV.CORR;
      out[COL_ACTION] += ' Ajouter son n° de TVA intracommunautaire.';
      out[COL_AVANT] = 'Non';
      return out;
    }
    const v = vies_(tvaIn);
    out[COL_VIES] = v;
    out[COL_NIVEAU] = v === 'Non' ? NIV.CORR : NIV.OK;
    out[COL_ACTION] += v === 'Oui' ? ' N° TVA vérifié (VIES).' : v === 'Non' ? ' N° TVA invalide ou inactif (VIES) : le redemander au client.' : ' N° TVA non vérifié (service VIES indisponible).';
    out[COL_AVANT] = v === 'Non' ? 'Non' : 'Oui';
    return out;
  }
  if (zone === 'HORS_UE') {
    out[0] = 'Étranger (hors UE)';
    out[COL_NIVEAU] = NIV.OK;
    out[COL_ACTION] = 'Client hors UE : hors facture électronique française, relève de l\'e-reporting.';
    out[COL_AVANT] = 'Oui';
    return out;
  }

  // 2. Particulier reconnaissable à sa civilité : pas besoin d'interroger l'INSEE
  if (!id && /^(M|MR|MME|MLLE|MONSIEUR|MADAME|MADEMOISELLE|M\.|MR\.|MME\.)\s/i.test(nom + ' ')) {
    out[0] = 'Particulier';
    out[COL_NIVEAU] = NIV.OK;
    out[COL_ACTION] = 'Particulier (civilité dans le nom) : pas de SIREN, relève de l\'e-reporting.';
    out[COL_AVANT] = 'Oui';
    return out;
  }

  // 3. Recherche de l'entreprise
  let ent = null, parId = false;
  if (id) {
    if ((id.length === 9 || id.length === 14) && luhn_(id)) {
      const res = chercher_({ q: id.slice(0, 9), siret: id.length === 14 ? id : '', code_postal: /^\d{5}$/.test(cp) ? cp : '' });
      if (res.length) { ent = res[0]; parId = true; }
      else notes.push('Le n° fourni n\'existe pas dans le répertoire.');
    } else {
      notes.push('Le n° fourni est invalide (erreur de saisie probable).');
    }
  }

  let candidats = [], horsZone = false, viaAdresse = false, groupeMemeAdresse = false, fauteFrappe = false, tropCourant = false;
  if (!ent && nom) {
    const cpOk = /^\d{5}$/.test(cp);
    const lieu = cpOk ? { code_postal: cp } : (ville ? { ville: ville } : {});
    let res = chercher_(Object.assign({ q: nom }, lieu));
    const nomSimple = mots_(nom).join(' ');
    if (!res.length && nomSimple && nomSimple !== sansAccents_(nom)) {
      res = chercher_(Object.assign({ q: nomSimple }, lieu)); // sans « SAS », « SARL »…
    }
    if (!res.length && cpOk) res = chercher_({ q: nomSimple || nom });
    res = res.filter(e => e && e.siren);
    if (res.length) {
      // Classement : nom le plus proche, puis siège dans le code postal du client, puis entreprise active et grande taille
      const notes2 = res.map(e => {
        const s = similarite_(nom, e.nom_complet || e.nom_raison_sociale || '');
        const siegeIci = e.siege && (cpOk ? e.siege.code_postal === cp : !!ville && memeVille_(e.siege.libelle_commune, ville)) ? 0.3 : 0;
        const actif = e.etat_administratif === 'A' ? 0.1 : 0;
        const taille = ({ GE: 0.06, ETI: 0.04, PME: 0.02 }[e.categorie_entreprise] || 0) + (Number(e.tranche_effectif) || 0) / 2000;
        const adr = !!adrClient && [e.siege].concat(e.matching_etablissements || []).some(x => x && x.adresse && adresseProche_(adrClient, x, cpOk ? cp : ''));
        return { e: e, s: s, adr: adr, local: estLocal_(e, cpOk ? cp : '', ville), score: s + siegeIci + actif + taille + (adr ? 0.5 : 0) };
      }).sort((a, b) => b.score - a.score);
      // Règle de prudence : on n'accepte automatiquement qu'une entreprise située au code postal (ou dans la ville) du client,
      // au nom très proche, qui n'est pas une association / fondation, et sans concurrent proche.
      const locaux = notes2.filter(x => x.local);
      const fiable = x => x.s >= 0.75 && !/^9/.test(String(x.e.nature_juridique || ''));
      const best = locaux[0], second = locaux[1];
      // L'adresse du client désigne une seule société (au nom proche) : c'est elle, même dans un grand groupe.
      const pasAsso = x => !/^9/.test(String(x.e.nature_juridique || ''));
      const parAdresse = locaux.filter(x => x.adr && x.s >= 0.5 && pasAsso(x));
      // 1. Nom exact (en ignorant « Compagnie », « Groupe », « Holding »…) : une seule société → c'est elle ;
      //    plusieurs → celle dont l'adresse correspond, si elle est seule.
      const exacts = locaux.filter(x => memeNom_(nom, x.e.nom_complet || '') && pasAsso(x));
      const exactsAdr = exacts.filter(x => x.adr);
      const strictes = exacts.filter(x => x.s === 1);   // nom strictement identique (« SEB » = « SEB SA », pas « GROUPE SEB FRANCE »)
      if (exacts.length === 1 || strictes.length === 1 || exactsAdr.length === 1) {
        ent = (exacts.length === 1 ? exacts[0] : strictes.length === 1 ? strictes[0] : exactsAdr[0]).e;
        viaAdresse = exacts.length > 1 && strictes.length !== 1;
      } else if (exacts.length > 1) {
        candidats = (exactsAdr.length ? exactsAdr : exacts).slice(0, 3).map(x => x.e);
        groupeMemeAdresse = exactsAdr.length > 1;
      } else if (parAdresse.length === 1 && (!best || best.e === parAdresse[0].e || !fiable(best))) {
        ent = parAdresse[0].e;
        viaAdresse = true;
      } else if (!parAdresse.length && best && fiable(best) && (!second || second.score < best.score - 0.12)) {
        ent = best.e;
      } else {
        const pool = parAdresse.length > 1 ? parAdresse : (locaux.length ? locaux : notes2).filter(x => x.s >= 0.5 && partageMotDistinctif_(nom, x.e.nom_complet || ''));
        candidats = pool.slice(0, 3).map(x => x.e);
        horsZone = !locaux.length;
        groupeMemeAdresse = parAdresse.length > 1;
      }
    }
  }

  // Rien d'utilisable au code postal du client : faute de frappe probable ? On cherche un nom proche, au même endroit.
  if (!ent && nom && (!candidats.length || horsZone) && (/^\d{5}$/.test(cp) || ville)) {
    const proches = chercherApprox_(nom, /^\d{5}$/.test(cp) ? cp : '', ville);
    if (proches.length) { candidats = proches.slice(0, 3); fauteFrappe = true; horsZone = false; }
  }

  // Nom très courant (« Garage du Centre ») sans code postal : impossible d'être sûr, on propose seulement.
  if (ent && !parId && !/^\d{5}$/.test(cp) && !viaAdresse && nomTropCourant_(nom)) {
    candidats = [ent];
    ent = null;
    tropCourant = true;
  }

  // 3. Rien de sûr : candidats ou introuvable
  if (!ent && candidats.length) {
    out[0] = 'Entreprise (France)';
    out[COL_NIVEAU] = NIV.CORR;
    const lieuClient = /^\d{5}$/.test(cp) ? 'au code postal ' + cp : (ville ? 'à ' + ville : '');
    out[COL_ACTION] = notes.concat([fauteFrappe
      ? 'Nom introuvable tel quel : faute de frappe probable ? Nom proche trouvé ' + lieuClient + ' (voir « Candidats possibles »). Si c\'est bien votre client, le choisir dans la colonne « Votre choix ».'
      : tropCourant
        ? 'Nom très courant et pas de code postal : impossible d\'être sûr qu\'il s\'agit de cette entreprise. Ajouter le code postal ou le SIREN, effacer la case « Niveau » et relancer.'
      : horsZone
      ? 'Aucune entreprise de ce nom trouvée ' + lieuClient + ' : les entreprises proposées sont ailleurs en France, ce n\'est probablement pas votre client. Vérifier le nom ou ajouter le SIREN.'
      : groupeMemeAdresse
        ? 'Plusieurs sociétés du même groupe à l\'adresse indiquée : choisir celle que vous facturez dans la colonne « Votre choix ».'
      : candidats.length === 1
        ? 'Une entreprise possible, mais pas certaine (nom différent) : si c\'est bien votre client, la choisir dans la colonne « Votre choix ».'
        : 'Plusieurs entreprises possibles : choisir dans la colonne « Votre choix ».']).join(' ');
    out[COL_CAND] = candidats.map(e => (/\[ND\]/.test(e.nom_complet || '') ? '(nom non diffusé)' : (e.nom_complet || '')) +
      ' — SIREN ' + e.siren + (lieu_(e) ? ' — ' + lieu_(e) : '')).join('  |  ');
    out[COL_AVANT] = 'Non';
    return out;
  }
  if (!ent) {
    out[0] = 'Particulier ou introuvable';
    out[COL_NIVEAU] = NIV.BLOQ;
    out[COL_ACTION] = notes.concat(['Aucune entreprise trouvée. Si c\'est un particulier : pas de SIREN, relève de l\'e-reporting. ' +
      'Sinon, vérifier l\'orthographe du nom ou ajouter le code postal / le SIREN.']).join(' ');
    out[COL_AVANT] = 'Non';
    return out;
  }

  // 4. Choix de l'établissement : celui du code postal du client s'il existe, sinon le siège
  const siege = ent.siege || {};
  let etab = siege.siret ? siege : ((ent.matching_etablissements || [])[0] || {});
  let demenage = null;
  if (id.length === 14 && parId) {
    const exact = (ent.matching_etablissements || []).find(m => m.siret === id);
    if (exact) etab = exact;
    else if (siege.siret === id) etab = siege;
    if (etab.siret === id && etab.etat_administratif === 'F') {
      const succ = successeur_(id);
      if (succ) { demenage = id; etab = succ; }
    }
  } else {
    const parAdr = adrClient ? [siege].concat(ent.matching_etablissements || [])
      .find(x => x && x.siret && x.etat_administratif === 'A' && adresseProche_(adrClient, x, /^\d{5}$/.test(cp) ? cp : '')) : null;
    if (parAdr) etab = parAdr;
    else if (/^\d{5}$/.test(cp) && siege.code_postal !== cp) {
      const local = (ent.matching_etablissements || []).find(m => m.code_postal === cp && m.etat_administratif === 'A');
      if (local) etab = local;
    }
  }

  const siren = String(ent.siren);
  out[0] = 'Entreprise (France)';
  out[COL_SIREN] = siren;
  out[COL_SIRET] = etab.siret || siege.siret || '';
  out[COL_RS] = ent.nom_complet || ent.nom_raison_sociale || '';
  out[COL_ADR] = etab.adresse || siege.adresse || '';
  out[COL_CP] = etab.code_postal || siege.code_postal || '';
  out[COL_VILLE] = etab.libelle_commune || siege.libelle_commune || '';
  out[COL_TVA] = tvaFr_(siren);
  out[COL_ACTIF] = ent.etat_administratif === 'A' ? 'Oui' : 'Non (cessée)';
  out[COL_NAF] = ent.activite_principale || siege.activite_principale || '';
  out[COL_FICHE] = 'https://annuaire-entreprises.data.gouv.fr/entreprise/' + siren;

  // 5. Niveau
  let niveau = NIV.OK;
  if (viaAdresse) notes.push('Société identifiée grâce à l\'adresse.');
  if (adrClient && /^\d{5}$/.test(cp) && cp === (etab.code_postal || '') && etab.adresse && !adresseProche_(adrClient, etab, cp)) {
    notes.push('Adresse saisie différente de l\'adresse officielle (' + etab.adresse + ') : à vérifier si c\'est l\'adresse de facturation.');
  }
  if (ent.etat_administratif !== 'A') {
    niveau = NIV.BLOQ;
    notes.push('Entreprise cessée : vérifier avant toute nouvelle facture (reprise, nouveau SIREN ?).');
  } else if (demenage) {
    niveau = NIV.CORR;
    notes.push('Le SIRET fourni (' + demenage + ') est fermé : le client a déménagé, nouveau SIRET proposé. À valider.');
  } else if (etab.etat_administratif && etab.etat_administratif !== 'A') {
    niveau = NIV.CORR;
    notes.push('Établissement fermé : vérifier la nouvelle adresse du client.');
  }
  if (parId && !choix && nom && similarite_(nom, out[COL_RS]) < 0.4) {
    if (niveau === NIV.OK) niveau = NIV.CORR;
    notes.push('Le SIREN fourni correspond à « ' + out[COL_RS] + ' » : vérifier que c\'est bien ce client.');
  }
  const cj = String(ent.nature_juridique || '');
  if (/^9/.test(cj) && niveau === NIV.OK && !parId) {
    niveau = NIV.CORR;
    notes.push('Association ou fondation trouvée : vérifier que c\'est bien ce client.');
  }
  if (!parId && (cj === '1000' || cj === '6540')) {
    if (niveau === NIV.OK) niveau = NIV.CORR;
    notes.push((cj === '1000' ? 'Entreprise individuelle' : 'SCI') + ' trouvée à partir d\'un nom de personne : vérifier qu\'il ne s\'agit pas d\'un particulier.');
  }
  if (!parId && niveau === NIV.OK && similarite_(nom, out[COL_RS]) < 0.75) {
    niveau = NIV.CORR;
    notes.push('Correspondance probable mais pas certaine : vérifier la raison sociale.');
  }

  // 6. Ce qui a été complété ou corrigé (chaque modification veut dire que la ligne n'était pas prête avant)
  let modifs = niveau === NIV.OK ? 0 : 1;
  if (!id) { notes.push('SIREN et SIRET ajoutés.'); modifs++; }
  else if (id.length === 9) { notes.push('SIRET ajouté.'); modifs++; }
  const viesFr = ent.etat_administratif === 'A' ? vies_(out[COL_TVA]) : '';
  out[COL_VIES] = viesFr;
  if (viesFr === 'Non') {
    out[COL_TVA] = '';
    if (tvaIn) {
      if (niveau === NIV.OK) niveau = NIV.CORR;
      notes.push('Le n° TVA fourni (' + tvaIn + ') n\'est pas actif (VIES) : client probablement non assujetti, ne pas le mettre sur les factures.');
      modifs++;
    } else {
      notes.push('Pas de n° TVA intracom actif (VIES) : client probablement non assujetti (franchise), ne pas en mettre sur les factures.');
    }
  } else {
    const suffixe = viesFr === 'Oui' ? ' et vérifié (VIES).' : ' (non vérifié : service VIES indisponible).';
    if (!tvaIn) { notes.push('N° TVA ajouté' + suffixe); modifs++; }
    else if (tvaIn !== out[COL_TVA]) { notes.push('N° TVA fourni faux (' + tvaIn + ') : corrigé' + suffixe); modifs++; }
    else if (viesFr === 'Oui') notes.push('N° TVA vérifié (VIES).');
  }
  if (cpTrouve) { notes.push('Code postal ajouté.'); modifs++; }
  if (/^\d{5}$/.test(cp) && out[COL_CP] && cp !== out[COL_CP]) { notes.push('Code postal différent du répertoire officiel : adresse mise à jour.'); modifs++; }
  if (!txt_(entree[6])) { notes.push('Adresse ajoutée.'); modifs++; }
  out[COL_AVANT] = modifs === 0 ? 'Oui' : 'Non';

  out[COL_NIVEAU] = niveau;
  out[COL_ACTION] = notes.length ? notes.join(' ') : 'Aucune modification nécessaire.';
  return out;
}

// ---------------------------------------------------------------- brique 2 : fichiers du client

/**
 * Reconnaissance des colonnes d'un export, quel que soit le logiciel.
 * Pour chaque information, une liste de noms possibles, du plus sûr au moins sûr.
 */
const SYNONYMES = {
  nom: ['RAISON SOCIALE', 'DENOMINATION', 'SOCIETE', 'ENTREPRISE', 'NOM CLIENT', 'NOM DU CLIENT', 'CLIENT', 'TIERS', 'INTITULE', 'LIBELLE', 'NOM', 'COMPANY', 'NAME'],
  cp: ['CODE POSTAL', 'CP', 'C P', 'POSTAL', 'ZIP', 'POSTCODE'],
  ville: ['VILLE', 'COMMUNE', 'LOCALITE', 'CITY', 'TOWN'],
  pays: ['PAYS', 'COUNTRY'],
  id: ['SIRET', 'SIREN', 'IDENTIFIANT ENTREPRISE', 'COMPANY ID'],
  tva: ['TVA INTRACOM', 'TVA INTRACOMMUNAUTAIRE', 'NUMERO TVA', 'N TVA', 'NO TVA', 'TVA', 'VAT'],
  adresse: ['ADRESSE', 'RUE', 'VOIE', 'ADDRESS', 'STREET'],
};
// En-têtes à ne jamais prendre pour le nom du client
const PAS_UN_NOM = ['CODE', 'NUMERO', 'N ', 'NO ', 'ID', 'REF', 'CONTACT', 'PRENOM', 'EMAIL', 'MAIL', 'TEL', 'COMMERCIAL'];

function normEntete_(h) {
  return ' ' + sansAccents_(h).replace(/[^A-Z0-9]/g, ' ').replace(/\s+/g, ' ').trim() + ' ';
}

/** Renvoie { nom, cp, ville, pays, id, tva : index de colonne ou -1, adresses : [index] }. */
function mapperColonnes_(entetes) {
  const H = entetes.map(normEntete_);
  const res = { adresses: [] };
  const pris = {};
  ['id', 'tva', 'cp', 'ville', 'pays', 'nom'].forEach(champ => {
    res[champ] = -1;
    for (const syn of SYNONYMES[champ]) {
      const cible = ' ' + syn + ' ';
      const i = H.findIndex((h, k) => !pris[k] && h.indexOf(cible) !== -1 &&
        !(champ === 'nom' && PAS_UN_NOM.some(m => h.indexOf(' ' + m.trim() + ' ') !== -1 && syn.indexOf(m.trim()) === -1)));
      if (i !== -1) { res[champ] = i; pris[i] = true; break; }
    }
  });
  H.forEach((h, k) => {
    if (!pris[k] && SYNONYMES.adresse.some(a => h.indexOf(' ' + a + ' ') !== -1) && h.indexOf(' MAIL ') === -1) res.adresses.push(k);
  });
  return res;
}

/**
 * Trouve la ligne d'en-têtes parmi les 10 premières lignes : celle où l'on reconnaît le nom du client
 * ET le plus grand nombre d'autres colonnes (code postal, ville, SIRET…).
 * Ainsi, un titre au-dessus du tableau (« Export tiers clients… ») n'est jamais pris pour les en-têtes.
 */
function trouverEntetes_(valeurs) {
  let meilleur = null;
  for (let i = 0; i < Math.min(10, valeurs.length); i++) {
    const m = mapperColonnes_(valeurs[i]);
    if (m.nom === -1) continue;
    const score = ['cp', 'ville', 'pays', 'id', 'tva'].filter(k => m[k] !== -1).length + m.adresses.length;
    if (!meilleur || score > meilleur.score) meilleur = { ligne: i, map: m, score: score };
  }
  return meilleur ? { ligne: meilleur.ligne, map: meilleur.map } : null;
}

/** Transforme une ligne du fichier client en entrée du moteur : [nom, cp, ville, pays, id, tva, adresse]. */
function entreeDepuis_(ligne, m) {
  const v = k => (k >= 0 ? txt_(ligne[k]) : '');
  let cp = v(m.cp), ville = v(m.ville);
  const mixte = cp.match(/^(\d{4,5})\s+(.+)$/);          // colonne « CP Ville » : « 75009 Paris »
  if (mixte) { cp = mixte[1]; if (!ville) ville = mixte[2]; }
  return [v(m.nom), cp, ville, v(m.pays), v(m.id), v(m.tva), m.adresses.map(k => txt_(ligne[k])).filter(Boolean).join(' ')];
}

function libelleMap_(entetes, m) {
  const nomCol = k => (k >= 0 ? '« ' + entetes[k] + ' »' : '— (absente)');
  return 'Nom du client : ' + nomCol(m.nom) + '\n' +
    'Code postal : ' + nomCol(m.cp) + '\n' +
    'Ville : ' + nomCol(m.ville) + '\n' +
    'Pays : ' + nomCol(m.pays) + '\n' +
    'SIREN / SIRET : ' + nomCol(m.id) + '\n' +
    'N° TVA : ' + nomCol(m.tva) + '\n' +
    'Adresse : ' + (m.adresses.length ? m.adresses.map(k => '« ' + entetes[k] + ' »').join(' + ') : '— (absente)');
}

/** Analyse l'onglet ouvert (fichier importé tel quel) et ajoute les résultats à droite des colonnes du client. */
function analyserFichier() {
  analyserFichierSur_(SpreadsheetApp.getActiveSheet(), true);
}

/** Reprise automatique (déclencheur) : l'analyse d'une grosse base continue toute seule, par tranches de 5 minutes. */
function suiteAnalyseAuto() {
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'suiteAnalyseAuto').forEach(t => ScriptApp.deleteTrigger(t));
  const props = PropertiesService.getDocumentProperties();
  const id = props.getProperty('auto:feuille');
  const sh = SpreadsheetApp.getActive().getSheets().filter(f => String(f.getSheetId()) === id)[0];
  if (sh) analyserFichierSur_(sh, false);
}

function analyserFichierSur_(sh, interactif) {
  const start = Date.now();
  const ui = interactif ? SpreadsheetApp.getUi() : null;
  const ss = SpreadsheetApp.getActive();
  const dire = m => { if (ui) ui.alert(m); else ss.toast(m, 'Prêt27', 15); };
  if (sh.getName() === CONFIG.RESUME) { dire('Ouvrez l\'onglet du fichier à analyser.'); return; }
  if (sh.getName() === CONFIG.BASE) { dire('Pour l\'onglet « Base », utilisez « 2. Analyser la base ». Ce menu sert aux fichiers importés tels quels.'); return; }
  const props = PropertiesService.getDocumentProperties();
  const cleProps = 'fichier:' + sh.getSheetId();
  let conf = JSON.parse(props.getProperty(cleProps) || 'null');

  if (!conf) {
    if (!ui) return;
    const lastCol = sh.getLastColumn();
    if (sh.getLastRow() < 2 || lastCol < 1) { ui.alert('Cet onglet est vide. Importez d\'abord le fichier du client (Fichier › Importer).'); return; }
    const debut = sh.getRange(1, 1, Math.min(10, sh.getLastRow()), lastCol).getDisplayValues();
    const t = trouverEntetes_(debut);
    if (!t) { ui.alert('Je ne trouve pas la colonne du nom du client dans les 10 premières lignes. Renommez-la « Raison sociale » puis relancez.'); return; }
    const entetes = debut[t.ligne];
    const r = ui.alert('Colonnes reconnues', libelleMap_(entetes, t.map) + '\n\nLes résultats seront ajoutés à droite (colonnes bleues), sans toucher à vos colonnes. Continuer ?', ui.ButtonSet.YES_NO);
    if (r !== ui.Button.YES) return;
    conf = { entete: t.ligne + 1, map: t.map, col0: lastCol + 1, entetes: entetes };
    sh.getRange(conf.entete, conf.col0, 1, N_OUT).setValues([OUT]).setFontWeight('bold').setBackground('#2440E6').setFontColor('#FFFFFF').setWrap(true);
    sh.getRange(1, conf.col0 + COL_SIREN, sh.getMaxRows(), 2).setNumberFormat('@');
    props.setProperty(cleProps, JSON.stringify(conf));
  }

  const premiere = conf.entete + 1;
  const last = sh.getLastRow();
  if (last < premiere) { dire('Aucune ligne client sous les en-têtes.'); return; }
  const nbCol = conf.col0 - 1 + N_OUT;
  const brut = sh.getRange(premiere, 1, last - premiere + 1, nbCol).getDisplayValues();
  const rows = brut.map(l => entreeDepuis_(l, conf.map).concat(l.slice(conf.col0 - 1, conf.col0 - 1 + N_OUT)));
  let traitees = 0, enPause = false;

  for (let i = 0; i < rows.length; i++) {
    const r = rows[i];
    if (r[N_IN + COL_NIVEAU]) continue;
    if (!r[0] && !r[4]) continue;
    if (Date.now() - start > CONFIG.MAX_MS) { enPause = true; break; }
    let out;
    try { out = analyserLigne(r.slice(0, N_IN)); }
    catch (e) { out = vide_(); out[COL_ACTION] = 'Erreur technique, ligne à relancer : ' + e.message; }
    ecrireLigne_(sh, premiere + i, out, conf.col0);
    rows[i] = r.slice(0, N_IN).concat(out);
    traitees++;
  }

  marquerDoublons_(sh, rows, { ligne: i => premiere + i, ecrire: (i, out) => ecrireLigne_(sh, premiere + i, out, conf.col0) });
  const sc = ecrireResume_(ss, rows);
  try { activerChoix_(); } catch (e) { /* idem */ }
  const restantes = rows.filter(r => !r[N_IN + COL_NIVEAU] && (r[0] || r[4])).length;

  // Grosse base : on programme la suite automatiquement (au plus 60 reprises, soit environ 5 heures d'analyse)
  if (enPause) {
    const passes = Number(props.getProperty('auto:passes') || 0) + 1;
    ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'suiteAnalyseAuto').forEach(t => ScriptApp.deleteTrigger(t));
    if (passes <= 60) {
      props.setProperty('auto:feuille', String(sh.getSheetId()));
      props.setProperty('auto:passes', String(passes));
      ScriptApp.newTrigger('suiteAnalyseAuto').timeBased().after(60 * 1000).create();
      dire(traitees + ' lignes analysées, ' + restantes + ' restantes.\n\nLe fichier est long : l\'analyse continue toute seule en arrière-plan ' +
        '(environ 50 lignes toutes les 6 minutes). Vous pouvez fermer la feuille : un e-mail vous préviendra à la fin.');
      return;
    }
    dire('Analyse interrompue après de nombreuses reprises : relancez « Analyser le fichier importé » pour continuer.');
  }
  props.deleteProperty('auto:passes');
  props.deleteProperty('auto:feuille');
  // Fichier déposé en ligne par un client : envoi automatique du résultat (fichier Depot.gs)
  if (typeof finDepot_ === 'function') { try { finDepot_(sh, sc); } catch (e) { console.log('Envoi du dépôt impossible : ' + e.message); } }
  const fin = 'Analyse terminée' + (sh ? ' (onglet « ' + sh.getName() + ' »)' : '') + '.\n\nAvant Prêt27 : ' + sc.avant + ' %\nAprès Prêt27 : ' + sc.apres + ' %' +
    (restantes ? '\n' + restantes + ' ligne(s) en erreur technique : relancez l\'analyse pour les reprendre.' : '') +
    '\n\nPour récupérer le fichier corrigé : Prêt27 › Exporter le fichier corrigé.';
  if (ui) { ui.alert(fin); return; }
  ss.toast(fin, 'Prêt27', 30);
  try {
    MailApp.sendEmail(Session.getEffectiveUser().getEmail(), 'Prêt27 — analyse terminée (' + sh.getName() + ')',
      fin + '\n\nOuvrir la feuille : ' + ss.getUrl() + '#gid=' + sh.getSheetId());
  } catch (e) { /* e-mail impossible : le message reste affiché dans la feuille */ }
}

/**
 * Crée le fichier corrigé : une copie de l'onglet, où les corrections sont reportées
 * dans les colonnes d'origine du client (SIREN/SIRET, TVA, code postal, ville, adresse), puis donne les liens Excel / CSV.
 */
function exporterFichier() {
  const ui = SpreadsheetApp.getUi();
  const ss = SpreadsheetApp.getActive();
  const sh = ss.getActiveSheet();
  const conf = JSON.parse(PropertiesService.getDocumentProperties().getProperty('fichier:' + sh.getSheetId()) || 'null');
  if (!conf) { ui.alert('Analysez d\'abord ce fichier (Prêt27 › Analyser le fichier importé).'); return; }
  const r = ui.alert('Exporter le fichier corrigé',
    'Reporter les corrections dans vos colonnes d\'origine (SIREN/SIRET, TVA, code postal, ville, adresse) pour les lignes OK ?\n\n' +
    'Oui : fichier prêt à réimporter dans votre logiciel.\nNon : vos colonnes restent telles quelles, les corrections sont seulement dans les colonnes ajoutées.',
    ui.ButtonSet.YES_NO_CANCEL);
  if (r === ui.Button.CANCEL || r === ui.Button.CLOSE) return;
  const reporter = r === ui.Button.YES;

  const nomFichier = sh.getName() + ' — corrigé Prêt27';
  const copie = SpreadsheetApp.create(nomFichier);
  const feuille = sh.copyTo(copie).setName('Fichier corrigé');
  copie.getSheets().filter(f => f.getSheetId() !== feuille.getSheetId()).forEach(f => copie.deleteSheet(f));

  let reportees = 0;
  if (reporter) {
    const premiere = conf.entete + 1;
    const n = feuille.getLastRow() - premiere + 1;
    if (n > 0) {
      const data = feuille.getRange(premiere, 1, n, conf.col0 - 1 + N_OUT).getDisplayValues();
      const m = conf.map;
      data.forEach((l, i) => {
        const out = l.slice(conf.col0 - 1);
        if (out[COL_NIVEAU] !== NIV.OK || out[0] !== 'Entreprise (France)') return;
        const maj = [];
        const demenage = String(out[COL_ACTION]).indexOf('adresse mise à jour') !== -1;
        // Identifiants : on remplace s'ils sont faux. Adresse : on complète seulement si vide, sauf déménagement.
        const poser = (k, val, remplacer) => {
          if (k < 0 || !val) return;
          const actuel = txt_(l[k]);
          if (actuel === val || (actuel && !remplacer)) return;
          maj.push([k, val]);
        };
        poser(m.id, out[COL_SIRET] || out[COL_SIREN], true);
        poser(m.tva, out[COL_TVA], true);
        const cpMixte = m.cp >= 0 && /^\d{4,5}\s+\S/.test(txt_(l[m.cp]));
        poser(m.cp, cpMixte || m.ville < 0 ? out[COL_CP] + ' ' + out[COL_VILLE] : out[COL_CP], demenage);
        if (!cpMixte) poser(m.ville, out[COL_VILLE], demenage);
        const voie = String(out[COL_ADR]).replace(new RegExp('\\s*' + out[COL_CP] + '.*$'), '').trim();
        if (m.adresses.length) poser(m.adresses[0], voie, demenage);
        maj.forEach(([k, val]) => feuille.getRange(premiere + i, k + 1).setNumberFormat('@').setValue(val).setBackground('#E7F5EE'));
        if (maj.length) reportees++;
      });
    }
  }

  const id = copie.getId(), gid = feuille.getSheetId();
  const xlsx = 'https://docs.google.com/spreadsheets/d/' + id + '/export?format=xlsx';
  const csv = 'https://docs.google.com/spreadsheets/d/' + id + '/export?format=csv&gid=' + gid;
  const html = HtmlService.createHtmlOutput(
    '<div style="font-family:Arial,sans-serif;font-size:14px;line-height:1.6">' +
    '<p>Le fichier corrigé est prêt' + (reporter ? ' (' + reportees + ' lignes complétées dans vos colonnes, surlignées en vert)' : '') + '.</p>' +
    '<p><a href="' + xlsx + '" target="_blank">Télécharger en Excel (.xlsx)</a><br>' +
    '<a href="' + csv + '" target="_blank">Télécharger en CSV</a><br>' +
    '<a href="' + copie.getUrl() + '" target="_blank">Ouvrir dans Google Sheets</a></p>' +
    '<p style="color:#666;font-size:12px">Une copie a été enregistrée dans votre Google Drive : « ' + nomFichier + ' ».</p></div>'
  ).setWidth(420).setHeight(230);
  ui.showModalDialog(html, 'Fichier corrigé');
}

// ---------------------------------------------------------------- API

/**
 * Recherche d'entreprises. Deux sources :
 * - l'API Sirene de l'INSEE si une clé est enregistrée (menu Prêt27 › Clé INSEE) : source principale ;
 * - sinon l'API Recherche d'entreprises (data.gouv.fr), qui refuse parfois les appels venant de Google.
 * Les deux renvoient le même format : [{siren, nom_complet, etat_administratif, activite_principale,
 *   siege:{siret, adresse, code_postal, libelle_commune, etat_administratif}, matching_etablissements:[...]}]
 */
function chercher_(params) {
  const cle = PropertiesService.getScriptProperties().getProperty('INSEE_KEY');
  if (cle) return chercherInsee_(params, cle);
  return chercherDataGouv_(params);
}

function chercherDataGouv_(params) {
  const p = Object.assign({ per_page: 5, limite_matching_etablissements: 10 }, params);
  delete p.ville;
  delete p.siret;
  if (!p.code_postal) delete p.code_postal;
  const qs = Object.keys(p).map(k => k + '=' + encodeURIComponent(p[k])).join('&');
  let dernier = '';
  for (let essai = 0; essai < 4; essai++) {
    Utilities.sleep(CONFIG.PAUSE_MS);
    let resp;
    try {
      resp = UrlFetchApp.fetch(CONFIG.API + '?' + qs, { muteHttpExceptions: true, headers: { 'Accept': 'application/json' } });
    } catch (e) {
      dernier = 'connexion impossible (' + e.message + ')';
      Utilities.sleep(2000 * (essai + 1));
      continue;
    }
    const code = resp.getResponseCode();
    if (code === 200) return JSON.parse(resp.getContentText()).results || [];
    dernier = 'code ' + code;
    if (code === 429 || code >= 500) { Utilities.sleep(2000 * (essai + 1)); continue; }
    if (code === 400 || code === 404) return [];
    break;
  }
  throw new Error('API data.gouv indisponible (' + dernier + ') : enregistrer une clé INSEE (menu Prêt27)');
}

// ---- VIES (Commission européenne) : le n° de TVA est-il actif ?

/** Renvoie 'Oui', 'Non' ou 'Non vérifié'. */
function vies_(tva) {
  const t = String(tva || '').toUpperCase().replace(/[^A-Z0-9]/g, '');
  if (t.length < 4) return 'Non';
  let pays = t.slice(0, 2);
  if (pays === 'GR') pays = 'EL';
  const url = 'https://ec.europa.eu/taxation_customs/vies/rest-api/ms/' + pays + '/vat/' + t.slice(2);
  const cache = CacheService.getScriptCache();
  const enCache = cache.get('vies:' + t);
  if (enCache) return enCache;
  const r = viesDirect_(url);
  if (r !== 'Non vérifié') cache.put('vies:' + t, r, 21600);
  return r;
}

function viesDirect_(url) {
  for (let essai = 0; essai < 2; essai++) {
    try {
      Utilities.sleep(CONFIG.PAUSE_MS);
      const resp = UrlFetchApp.fetch(url, { muteHttpExceptions: true, headers: { 'Accept': 'application/json' } });
      if (resp.getResponseCode() === 200) {
        const j = JSON.parse(resp.getContentText());
        if (j.isValid === true) return 'Oui';
        if (j.isValid === false && (!j.userError || j.userError === 'INVALID' || j.userError === 'VALID')) return 'Non';
      }
    } catch (e) { /* service indisponible : on réessaie une fois */ }
    Utilities.sleep(1500);
  }
  return 'Non vérifié';
}

// ---- Déménagements : successeur d'un établissement fermé (INSEE uniquement)

function successeur_(siret) {
  const cle = PropertiesService.getScriptProperties().getProperty('INSEE_KEY');
  if (!cle) return null;
  const liens = inseeGet_('/liensSuccession?q=' + encodeURIComponent('siretEtablissementPredecesseur:' + siret), cle);
  const l = ((liens && liens.liensSuccession) || [])
    .filter(x => x.siretEtablissementSuccesseur && x.siretEtablissementSuccesseur !== siret)
    .sort((a, b) => String(b.dateLienSuccession || '').localeCompare(String(a.dateLienSuccession || '')))[0];
  if (!l) return null;
  const fiche = inseeGet_('/' + l.siretEtablissementSuccesseur, cle);
  if (!fiche || !fiche.etablissement) return null;
  const ent = regrouperInsee_([fiche.etablissement])[0];
  return ent ? (ent.siege.siret ? ent.siege : ent.matching_etablissements[0]) : null;
}

function inseeGet_(chemin, cle) {
  for (let essai = 0; essai < 3; essai++) {
    Utilities.sleep(CONFIG.PAUSE_INSEE_MS);
    const resp = UrlFetchApp.fetch(INSEE + chemin, {
      muteHttpExceptions: true,
      headers: { 'Accept': 'application/json', 'X-INSEE-Api-Key-Integration': cle },
    });
    const code = resp.getResponseCode();
    if (code === 200) return JSON.parse(resp.getContentText());
    if (code === 429 || code >= 500) { Utilities.sleep(3000 * (essai + 1)); continue; }
    return null;
  }
  return null;
}

// ---- INSEE (API Sirene 3.11)

const INSEE = 'https://api.insee.fr/api-sirene/3.11/siret';

function chercherInsee_(params, cle) {
  const q = String(params.q || '');
  const cp = params.code_postal;
  const ville = params.ville ? sansAccents_(params.ville).replace(/[^A-Z0-9 \-']/g, ' ').replace(/\s+/g, ' ').trim() : '';
  if (/^\d{9}$/.test(q)) {
    const reqs = ['siren:' + q + ' AND etablissementSiege:true'];
    if (cp) reqs.push('siren:' + q + ' AND codePostalEtablissement:' + cp);
    if (params.siret) reqs.push('siret:' + params.siret);
    const vus = {};
    let etabs = [];
    reqs.forEach(r => { etabs = etabs.concat(appelInseeEtabs_(r, cle)); });
    etabs = etabs.filter(e => !vus[e.siret] && (vus[e.siret] = true));
    return regrouperInsee_(etabs);
  }
  const mots = mots_(q).filter(m => m.length > 1).slice(0, 5);
  if (!mots.length) return [];
  const base = mots.map(m => 'raisonSociale:' + m).join(' AND ') + ' AND periode(etatAdministratifEtablissement:A)';
  // 1. sièges actifs dans le code postal du client, 2. tout établissement actif dans ce code postal, 3. sièges actifs partout
  const filtreVille = ville ? ' AND libelleCommuneEtablissement:"' + ville + '"' : '';
  const essais = cp
    ? [base + ' AND etablissementSiege:true AND codePostalEtablissement:' + cp, base + ' AND codePostalEtablissement:' + cp]
    : ville ? [base + ' AND etablissementSiege:true' + filtreVille, base + filtreVille] : [];
  essais.push(base + ' AND etablissementSiege:true');
  for (const requete of essais) {
    const res = regrouperInsee_(appelInseeEtabs_(requete, cle));
    if (res.length) return res;
  }
  return [];
}

/** Appel INSEE avec mémoire de 6 h. Renvoie la liste brute des établissements. */
function appelInseeEtabs_(requete, cle) {
  const cache = CacheService.getScriptCache();
  const cleCache = 'insee2:' + Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, requete));
  const enCache = cache.get(cleCache);
  if (enCache) return JSON.parse(enCache);
  const res = appelInseeDirect_(requete, cle);
  try { cache.put(cleCache, JSON.stringify(res), 21600); } catch (e) { /* résultat trop gros pour le cache : tant pis */ }
  return res;
}

function appelInseeDirect_(requete, cle) {
  const url = INSEE + '?q=' + encodeURIComponent(requete) + '&nombre=100';
  let dernier = '';
  for (let essai = 0; essai < 4; essai++) {
    Utilities.sleep(CONFIG.PAUSE_INSEE_MS);
    const resp = UrlFetchApp.fetch(url, {
      muteHttpExceptions: true,
      headers: { 'Accept': 'application/json', 'X-INSEE-Api-Key-Integration': cle },
    });
    const code = resp.getResponseCode();
    if (code === 200) return JSON.parse(resp.getContentText()).etablissements || [];
    if (code === 404) return [];
    dernier = 'code ' + code + ' — ' + resp.getContentText().slice(0, 120);
    if (code === 401 || code === 403) throw new Error('clé INSEE refusée (' + code + ') : vérifier la clé et la souscription à l\'API Sirene');
    if (code === 429 || code >= 500) { Utilities.sleep(3000 * (essai + 1)); continue; }
    if (code === 400) return [];
    break;
  }
  throw new Error('API INSEE indisponible (' + dernier + ')');
}

/** Transforme la liste d'établissements INSEE en une liste d'entreprises (même format que data.gouv). */
function regrouperInsee_(etabs) {
  const parSiren = {}, ordre = [];
  etabs.forEach(e => {
    const ul = e.uniteLegale || {};
    const per = (e.periodesEtablissement || [])[0] || {};
    const a = e.adresseEtablissement || {};
    const voie = [a.numeroVoieEtablissement, a.indiceRepetitionEtablissement, a.typeVoieEtablissement, a.libelleVoieEtablissement]
      .filter(Boolean).join(' ');
    const et = {
      siret: e.siret,
      adresse: [voie, a.codePostalEtablissement, a.libelleCommuneEtablissement].filter(Boolean).join(' '),
      code_postal: a.codePostalEtablissement || '',
      libelle_commune: a.libelleCommuneEtablissement || '',
      etat_administratif: per.etatAdministratifEtablissement || '',
      activite_principale: per.activitePrincipaleEtablissement || '',
    };
    if (!parSiren[e.siren]) {
      const nom = ul.denominationUniteLegale ||
        [ul.prenomUsuelUniteLegale || ul.prenom1UniteLegale, ul.nomUsageUniteLegale || ul.nomUniteLegale].filter(Boolean).join(' ');
      parSiren[e.siren] = {
        siren: e.siren,
        nom_complet: nom,
        etat_administratif: ul.etatAdministratifUniteLegale || '',
        activite_principale: ul.activitePrincipaleUniteLegale || '',
        nature_juridique: ul.categorieJuridiqueUniteLegale || '',
        categorie_entreprise: ul.categorieEntreprise || '',
        tranche_effectif: ul.trancheEffectifsUniteLegale || '',
        siege: {},
        matching_etablissements: [],
      };
      ordre.push(e.siren);
    }
    const ent = parSiren[e.siren];
    if (e.etablissementSiege) ent.siege = et;
    else ent.matching_etablissements.push(et);
  });
  return ordre.map(s => parSiren[s]);
}

function enregistrerCleInsee() {
  const ui = SpreadsheetApp.getUi();
  const r = ui.prompt('Clé INSEE', 'Collez la clé de l\'API Sirene (portail-api.insee.fr). Laissez vide pour la supprimer.', ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return;
  const cle = r.getResponseText().trim();
  const props = PropertiesService.getScriptProperties();
  if (cle) { props.setProperty('INSEE_KEY', cle); ui.alert('Clé enregistrée. L\'outil utilisera désormais l\'INSEE.'); }
  else { props.deleteProperty('INSEE_KEY'); ui.alert('Clé supprimée.'); }
}

/** Diagnostic : quelles formes de recherche l'INSEE accepte-t-elle pour retrouver « Carefour » (Carrefour, 91300 Massy) ? */
function diagnosticFautes() {
  const cle = PropertiesService.getScriptProperties().getProperty('INSEE_KEY');
  if (!cle) { SpreadsheetApp.getUi().alert('Pas de clé INSEE enregistrée.'); return; }
  const fin = ' AND codePostalEtablissement:91300';
  const actif = ' AND periode(etatAdministratifEtablissement:A)';
  const essais = [
    ['1. Nom exact (témoin)', 'raisonSociale:CARREFOUR' + fin],
    ['2. Deux noms avec OU', '(raisonSociale:CARREFOUR OR raisonSociale:CAREFOUR)' + fin],
    ['3. OU + période', '(raisonSociale:CARREFOUR OR raisonSociale:CAREFOUR)' + actif + fin],
    ['4. OU sur denominationUniteLegale', '(denominationUniteLegale:CARREFOUR OR denominationUniteLegale:CAREFOUR)' + fin],
    ['5. Recherche approchée ~', 'raisonSociale:CAREFOUR~' + fin],
    ['6. Joker *', 'denominationUniteLegale:CAR*' + fin],
    ['7. Variantes du moteur', '(' + variantes_('CAREFOUR').map(x => 'raisonSociale:' + x).join(' OR ') + ')' + actif + fin],
  ];
  const lignes = essais.map(([nom, q]) => {
    Utilities.sleep(CONFIG.PAUSE_INSEE_MS);
    const r = UrlFetchApp.fetch(INSEE + '?q=' + encodeURIComponent(q) + '&nombre=20', {
      muteHttpExceptions: true, headers: { 'Accept': 'application/json', 'X-INSEE-Api-Key-Integration': cle } });
    const code = r.getResponseCode();
    let detail = '';
    if (code === 200) {
      const et = JSON.parse(r.getContentText()).etablissements || [];
      detail = et.length + ' résultat(s)' + (et[0] ? ' — ' + ((et[0].uniteLegale || {}).denominationUniteLegale || '') : '');
    } else detail = r.getContentText().replace(/\s+/g, ' ').slice(0, 90);
    return nom + ' → code ' + code + ' : ' + detail;
  });
  SpreadsheetApp.getUi().alert('Diagnostic fautes de frappe', lignes.join('\n\n'), SpreadsheetApp.getUi().ButtonSet.OK);
}

/** Test de connexion : un seul appel, affiche la réponse brute. */
function testerConnexion() {
  const cle = PropertiesService.getScriptProperties().getProperty('INSEE_KEY');
  let msg = 'Source utilisée : ' + (cle ? 'INSEE' : 'data.gouv.fr') + '\n\n';
  try {
    const res = chercher_({ q: 'danone', code_postal: '75009' });
    msg += res.length ? 'Connexion OK ✅\nExemple : ' + res[0].nom_complet + ' — SIREN ' + res[0].siren : 'Connexion OK, mais aucun résultat pour « danone ».';
  } catch (e) {
    msg += 'Échec ❌\n' + e.message;
  }
  SpreadsheetApp.getUi().alert(msg);
}

// ---------------------------------------------------------------- outils

/**
 * Ce que le client doit faire pour cette ligne : une seule action concrète, et sa catégorie (pour le résumé).
 * Calculée à partir du résultat de l'analyse (type, niveau, explication, candidats).
 */
function consigne_(out) {
  const type = String(out[0] || ''), niv = out[COL_NIVEAU], a = String(out[COL_ACTION] || '');
  const premier = (String(out[COL_CAND] || '').split('  |  ')[0] || '').split(' — ')[0];
  const lignes = ((a.match(/ligne ([\d, ]+)/) || [])[1] || '').trim().replace(/,$/, '');
  const aGarder = (a.match(/ligne à garder : (\d+)/) || [])[1];
  const R = (texte, cat) => ({ texte: texte, cat: cat });
  const RIEN = 'Rien à faire', DOUBLON = 'Supprimer un doublon', CHOIX = 'Choisir la bonne entreprise',
    DEMANDE = 'Demander une information à votre client', VERIF = 'Vérifier une information', RELANCE = 'Relancer l\'analyse';

  if (a.indexOf('Erreur technique') !== -1) return R('Relancez l\'analyse (erreur technique passagère).', RELANCE);
  if (String(out[COL_CHOIX] || '') === AUCUNE) return R('Aucune entreprise proposée ne correspond : demandez son SIRET à votre client (e-mail type prêt).', DEMANDE);
  // Doublons d'abord : c'est l'action principale
  if (a.indexOf('Doublon probable') !== -1)
    return R('Probablement le même client que la ligne ' + lignes + ' (nom mal écrit) : supprimez cette ligne en double dans votre logiciel.', DOUBLON);
  if (a.indexOf('autre établissement') !== -1)
    return R('Même entreprise que la ligne ' + lignes + ' : si c\'est le même client, supprimez le doublon ; si ce sont deux sites facturés séparément, gardez les deux.', VERIF);
  if (a.indexOf('cette ligne qu\'il faut garder') !== -1)
    return R('Gardez cette ligne et supprimez ses doublons (' + (lignes.indexOf(',') !== -1 ? 'lignes ' : 'ligne ') + lignes + ') dans votre logiciel.', DOUBLON);
  if (a.indexOf('Doublon avec') !== -1)
    return R('Doublon de la ligne ' + (aGarder || lignes) + ' : supprimez cette ligne dans votre logiciel (gardez la ligne ' + (aGarder || lignes) + ').', DOUBLON);

  if (type === 'Particulier') return R('Rien à faire (particulier : pas de facture électronique, relève de l\'e-reporting).', RIEN);
  if (type === 'Étranger (hors UE)') return R('Rien à faire (client hors UE : relève de l\'e-reporting).', RIEN);
  if (type === 'Étranger (UE)')
    return niv === NIV.OK ? R('Rien à faire (n° de TVA vérifié).', RIEN)
      : a.indexOf('invalide') !== -1 ? R('Son n° de TVA est invalide : redemandez-le à votre client.', DEMANDE)
      : R('Demandez son n° de TVA intracommunautaire à votre client.', DEMANDE);
  if (type === 'Monaco') return niv === NIV.OK ? R('Rien à faire (n° de TVA vérifié).', RIEN) : R('Demandez son n° de TVA (FR…) à votre client.', DEMANDE);

  if (niv === NIV.OK) {
    if (a.indexOf('invalide') !== -1) return R('Rien à faire : le bon SIREN a été retrouvé (celui saisi était faux), il est dans le fichier corrigé.', RIEN);
    if (a.indexOf('Adresse saisie différente') !== -1) return R('Rien de bloquant : vérifiez seulement que l\'adresse de facturation saisie est la bonne.', RIEN);
    return R(/ajouté|corrigé/.test(a) ? 'Rien à faire : les informations manquantes sont dans le fichier corrigé.' : 'Rien à faire.', RIEN);
  }

  if (a.indexOf('faute de frappe') !== -1) return R('Vérifiez l\'orthographe : s\'agit-il de « ' + premier + ' » ? Si oui, choisissez-la dans la colonne « Votre choix ».', CHOIX);
  if (a.indexOf('Plusieurs sociétés du même groupe') !== -1) return R('Choisissez la société du groupe que vous facturez dans la colonne « Votre choix ».', CHOIX);
  if (a.indexOf('Plusieurs entreprises possibles') !== -1) return R('Choisissez la bonne entreprise dans la colonne « Votre choix » (ou « Aucune ne correspond »).', CHOIX);
  if (a.indexOf('Une entreprise possible') !== -1) return R('Si « ' + premier + ' » est bien votre client, choisissez-la dans la colonne « Votre choix » ; sinon demandez-lui son SIRET.', CHOIX);
  if (a.indexOf('Aucune entreprise de ce nom trouvée') !== -1) return R('Demandez son SIRET à votre client (e-mail type prêt) : aucune entreprise de ce nom à son adresse.', DEMANDE);
  if (a.indexOf('Nom très courant') !== -1) return R('Ajoutez le code postal du client, ou demandez-lui son SIRET.', DEMANDE);
  if (a.indexOf('déménagé') !== -1) return R('Votre client a déménagé : validez le nouveau SIRET proposé et mettez à jour son adresse dans votre logiciel.', VERIF);
  if (a.indexOf('Entreprise cessée') !== -1) return R('Entreprise radiée : ne la facturez plus, ou vérifiez s\'il y a un repreneur (nouveau SIREN).', VERIF);
  if (a.indexOf('Établissement fermé') !== -1) return R('Cet établissement est fermé : demandez sa nouvelle adresse de facturation à votre client.', DEMANDE);
  if (a.indexOf('Le SIREN fourni correspond') !== -1) return R('Le SIREN saisi correspond à une autre entreprise (« ' + out[COL_RS] + ' ») : vérifiez-le auprès de votre client.', VERIF);
  if (/Entreprise individuelle|SCI/.test(a)) return R('Vérifiez s\'il s\'agit d\'un particulier ou de « ' + out[COL_RS] + ' ».', VERIF);
  if (a.indexOf('Association ou fondation') !== -1 || a.indexOf('Correspondance probable') !== -1) return R('Vérifiez que « ' + out[COL_RS] + ' » est bien votre client.', VERIF);
  if (a.indexOf('pas actif (VIES)') !== -1) return R('Ne mettez pas de n° de TVA sur ses factures (client non assujetti), ou redemandez-le-lui.', VERIF);
  if (a.indexOf('invalide') !== -1) return R('Le SIREN/SIRET saisi est faux : demandez le bon numéro à votre client (e-mail type prêt).', DEMANDE);
  if (type === 'Particulier ou introuvable')
    return R('Si c\'est un particulier, rien à faire ; sinon vérifiez le nom ou demandez son SIRET à votre client (e-mail type prêt).', DEMANDE);
  return R('Vérifiez cette ligne (voir « Ce qui a été fait / à faire »).', VERIF);
}

function ecrireLigne_(sh, ligne, out, col0) {
  const c = col0 || N_IN + 1;
  out[COL_A_FAIRE] = out[COL_NIVEAU] ? consigne_(out).texte : '';
  sh.getRange(ligne, c, 1, N_OUT).setValues([out]);
  sh.getRange(ligne, c + COL_NIVEAU).setBackground(COULEUR[out[COL_NIVEAU]] || null);
  // Choix en un clic : liste déroulante des entreprises proposées (tant que la ligne n'est pas OK)
  const cellule = sh.getRange(ligne, c + COL_CHOIX);
  const options = String(out[COL_CAND] || '').split('  |  ').filter(Boolean);
  if (options.length && out[COL_NIVEAU] !== NIV.OK) {
    cellule.setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(options.concat([AUCUNE]), true)
      .setAllowInvalid(false).setHelpText('Choisissez l\'entreprise qui correspond à votre client : la ligne se met à jour toute seule.').build())
      .setBackground(out[COL_CHOIX] ? null : '#FFF4CC');
  } else if (!out[COL_CHOIX]) {
    cellule.clearDataValidations().setBackground(null);
  }
}

/** Installe (une fois) la mise à jour automatique d'une ligne quand le client fait son choix. */
function activerChoix_() {
  const ss = SpreadsheetApp.getActive();
  const existe = ScriptApp.getProjectTriggers().some(t => t.getHandlerFunction() === 'surChoix');
  if (!existe) ScriptApp.newTrigger('surChoix').forSpreadsheet(ss).onEdit().create();
}

/** Déclenché à chaque modification : si c'est la colonne « Votre choix », on réanalyse la ligne avec l'entreprise choisie. */
function surChoix(e) {
  if (!e || !e.range || e.range.getNumRows() !== 1 || e.range.getNumColumns() !== 1) return;
  const sh = e.range.getSheet();
  const ss = sh.getParent();
  let conf;
  if (sh.getName() === CONFIG.BASE) conf = { entete: 1, col0: N_IN + 1, base: true };
  else conf = JSON.parse(PropertiesService.getDocumentProperties().getProperty('fichier:' + sh.getSheetId()) || 'null');
  if (!conf || e.range.getColumn() !== conf.col0 + COL_CHOIX || e.range.getRow() <= conf.entete) return;

  const ligne = e.range.getRow();
  const valeur = String(e.range.getValue() || '');
  const nbCol = conf.col0 - 1 + N_OUT;
  const brut = sh.getRange(ligne, 1, 1, nbCol).getDisplayValues()[0];
  const entree = conf.base ? brut.slice(0, N_IN) : entreeDepuis_(brut, conf.map);
  let out = brut.slice(conf.col0 - 1, conf.col0 - 1 + N_OUT);
  const siren = (valeur.match(/SIREN (\d{9})/) || [])[1];

  if (!valeur) return;
  if (valeur === AUCUNE || !siren) {
    const cand = out[COL_CAND];
    out = vide_();                                  // on annule un éventuel choix précédent
    out[0] = 'Entreprise (France)';
    out[COL_NIVEAU] = NIV.CORR;
    out[COL_ACTION] = 'Aucune des entreprises proposées ne correspond (votre choix).';
    out[COL_CAND] = cand;
    out[COL_AVANT] = 'Non';
    out[COL_CHOIX] = valeur;
    ecrireLigne_(sh, ligne, out, conf.col0);
    ss.toast('Noté : la consigne est « demandez son SIRET à votre client ».', 'Prêt27', 6);
    return;
  }
  ss.toast('Mise à jour de la ligne ' + ligne + ' avec l\'entreprise choisie…', 'Prêt27', 10);
  entree[4] = siren;
  try {
    out = analyserLigne(entree, { choix: true });
    out[COL_ACTION] = 'Entreprise choisie par vous. ' + out[COL_ACTION];
  } catch (err) {
    out[COL_ACTION] = 'Erreur technique, choix à refaire : ' + err.message;
  }
  out[COL_CHOIX] = valeur;
  out[COL_CAND] = brut[conf.col0 - 1 + COL_CAND];   // on garde la liste des propositions
  ecrireLigne_(sh, ligne, out, conf.col0);

  // Doublons et résumé recalculés (le client choisi est peut-être déjà ailleurs dans la base)
  const premiere = conf.entete + 1, last = sh.getLastRow();
  const tout = sh.getRange(premiere, 1, last - premiere + 1, nbCol).getDisplayValues();
  const rows = tout.map(l => (conf.base ? l.slice(0, N_IN) : entreeDepuis_(l, conf.map)).concat(l.slice(conf.col0 - 1, conf.col0 - 1 + N_OUT)));
  marquerDoublons_(sh, rows, { ligne: i => premiere + i, ecrire: (i, o) => ecrireLigne_(sh, premiere + i, o, conf.col0) });
  const sc = ecrireResume_(ss, rows);
  ss.toast('Ligne ' + ligne + ' : ' + rows[ligne - premiere][N_IN + COL_NIVEAU] + '. Base prête à ' + sc.apres + ' %.', 'Prêt27', 8);
}

function marquerDoublons_(sh, rows, opts) {
  const o = opts || {};
  const ligneDe = o.ligne || (i => i + 2);
  const ecrire = o.ecrire || ((i, out) => ecrireLigne_(sh, i + 2, out));
  const vus = {};
  rows.forEach((r, i) => {
    if (!r[N_IN + COL_NIVEAU]) return;
    const siren = r[N_IN + COL_SIREN];
    const nomCp = mots_(r[0]).join(' ') + '|' + txt_(r[1]).replace(/\s/g, '');
    const cle = siren ? 'SIREN:' + siren : (mots_(r[0]).length ? 'NOM:' + nomCp : '');
    if (!cle) return;
    (vus[cle] = vus[cle] || []).push(i);
  });
  Object.keys(vus).forEach(cle => {
    const idx = vus[cle];
    if (idx.length < 2) return;
    // Ligne à garder : la mieux saisie (nom identique au nom officiel, numéro déjà renseigné), sinon la première
    const qualite = j => (memeNom_(rows[j][0], rows[j][N_IN + COL_RS] || '') ? 2 : 0) + (String(rows[j][4] || '').replace(/\D/g, '') ? 1 : 0);
    const garder = idx.slice().sort((x, y) => qualite(y) - qualite(x) || x - y)[0];
    idx.forEach(i => {
      const action = rows[i][N_IN + COL_ACTION];
      const autres = idx.filter(j => j !== i).map(ligneDe).join(', ');
      const memesSiret = idx.every(j => rows[j][N_IN + COL_SIRET] === rows[i][N_IN + COL_SIRET]);
      const mention = 'Doublon avec la ligne ' + autres + (!memesSiret
        ? ' (même entreprise, autre établissement : vrai doublon ou site différent ?).'
        : i === garder ? ' (c\'est cette ligne qu\'il faut garder).' : ' (ligne à garder : ' + ligneDe(garder) + ').');
      if (String(action).indexOf('Doublon') !== -1) return;
      rows[i][N_IN + COL_ACTION] = mention + ' ' + action;
      if (rows[i][N_IN + COL_NIVEAU] === NIV.OK && !(memesSiret && i === garder)) rows[i][N_IN + COL_NIVEAU] = NIV.CORR;
      rows[i][N_IN + COL_AVANT] = 'Non';
      ecrire(i, rows[i].slice(N_IN));
    });
  });
  // Faute de frappe : un seul candidat proposé, et ce SIREN est déjà un client de la base → probablement le même client
  const parSiren = {};
  rows.forEach((r, i) => { if (r[N_IN + COL_SIREN]) (parSiren[r[N_IN + COL_SIREN]] = parSiren[r[N_IN + COL_SIREN]] || []).push(i); });
  rows.forEach((r, i) => {
    if (!r[N_IN + COL_NIVEAU] || r[N_IN + COL_SIREN]) return;
    const action = String(r[N_IN + COL_ACTION]);
    const sirens = (String(r[N_IN + COL_CAND] || '').match(/SIREN (\d{9})/g) || []).map(x => x.slice(6));
    // un seul candidat, ou une faute de frappe : le premier candidat déjà client de la base
    const pistes = sirens.length === 1 ? sirens : (action.indexOf('faute de frappe') !== -1 ? sirens.filter(x => parSiren[x]) : []);
    if (!pistes.length) return;
    const autres = parSiren[pistes[0]];
    if (!autres || action.indexOf('Doublon') !== -1) return;
    rows[i][N_IN + COL_ACTION] = 'Doublon probable avec la ligne ' + autres.map(ligneDe).join(', ') + ' (même entreprise, nom saisi différemment). ' + action;
    ecrire(i, rows[i].slice(N_IN));
  });
}

function ecrireResume_(ss, rows) {
  const faites = rows.filter(r => r[N_IN + COL_NIVEAU]);
  const compte = n => faites.filter(r => r[N_IN + COL_NIVEAU] === n).length;
  const type = t => faites.filter(r => r[N_IN] === t).length;
  const contient = mot => faites.filter(r => String(r[N_IN + COL_ACTION]).indexOf(mot) !== -1).length;
  const total = faites.length;
  const ok = compte(NIV.OK);
  const avant = faites.filter(r => r[N_IN + COL_AVANT] === 'Oui').length;
  const pct = n => total ? Math.round(n / total * 100) : 0;
  const parCat = c => faites.filter(r => consigne_(r.slice(N_IN)).cat === c).length + (c === 'Vérifier une information' ? faites.filter(r => consigne_(r.slice(N_IN)).cat === 'Relancer l\'analyse').length : 0);

  let sh = ss.getSheetByName(CONFIG.RESUME);
  if (!sh) sh = ss.insertSheet(CONFIG.RESUME);
  sh.clear();
  const lignes = [
    ['Avant Prêt27, votre base était prête à', pct(avant) + ' %'],
    ['Après Prêt27, elle est prête à', pct(ok) + ' %'],
    ['', ''],
    ['Clients analysés', total],
    [NIV.OK, ok],
    [NIV.CORR, compte(NIV.CORR)],
    [NIV.BLOQ, compte(NIV.BLOQ)],
    ['', ''],
    ['Ce que vous devez faire', 'Lignes'],
    ['Rien à faire', parCat('Rien à faire')],
    ['Supprimer un doublon', parCat('Supprimer un doublon')],
    ['Choisir la bonne entreprise (proposée)', parCat('Choisir la bonne entreprise')],
    ['Demander une information à votre client (e-mail type prêt)', parCat('Demander une information à votre client')],
    ['Vérifier une information', parCat('Vérifier une information')],
    ['', ''],
    ['Ce que Prêt27 a fait', ''],
    ['SIREN / SIRET ajoutés', contient('SIREN et SIRET ajoutés') + contient('SIRET ajouté.')],
    ['N° TVA ajoutés ou corrigés', contient('N° TVA ajouté') + contient('N° TVA fourni faux')],
    ['N° TVA vérifiés auprès de VIES', faites.filter(r => r[N_IN + COL_VIES] === 'Oui').length],
    ['Clients sans TVA intracom (non assujettis probables)', contient('Pas de n° TVA intracom actif')],
    ['Adresses ajoutées ou mises à jour', contient('Adresse ajoutée') + contient('adresse mise à jour')],
    ['Doublons repérés', contient('Doublon avec')],
    ['Clients ayant déménagé (nouveau SIRET proposé)', contient('nouveau SIRET proposé')],
    ['Entreprises cessées', contient('Entreprise cessée')],
    ['', ''],
    ['Entreprises (France)', type('Entreprise (France)')],
    ['Particuliers ou introuvables', type('Particulier ou introuvable')],
    ['Étrangers (UE)', type('Étranger (UE)')],
    ['Étrangers (hors UE)', type('Étranger (hors UE)')],
    ['', ''],
    ['Analyse du', Utilities.formatDate(new Date(), 'Europe/Paris', 'dd/MM/yyyy HH:mm')],
  ];
  sh.getRange(1, 1, lignes.length, 2).setValues(lignes);
  sh.getRange('A1:B2').setFontSize(16).setFontWeight('bold');
  sh.getRange('B1').setFontColor('#9A4A06');
  sh.getRange('B2').setFontColor('#0B6B43');
  sh.getRange('A5:B5').setBackground(COULEUR[NIV.OK]);
  sh.getRange('A6:B6').setBackground(COULEUR[NIV.CORR]);
  sh.getRange('A7:B7').setBackground(COULEUR[NIV.BLOQ]);
  sh.getRange('A9:B9').setFontWeight('bold');
  sh.getRange('A16').setFontWeight('bold');
  sh.setColumnWidth(1, 380);
  sh.setColumnWidth(2, 120);
  return { avant: pct(avant), apres: pct(ok) };
}

function memeVille_(a, b) {
  const n = x => sansAccents_(x).replace(/[^A-Z]/g, '').replace(/^SAINT/, 'ST');
  return !!a && !!b && n(a) === n(b);
}

/** L'entreprise a-t-elle un établissement au code postal (ou dans la ville) du client ? Sans lieu donné : oui. */
function estLocal_(e, cp, ville) {
  if (!cp && !ville) return true;
  const etabs = [e.siege].concat(e.matching_etablissements || []).filter(x => x && (x.code_postal || x.libelle_commune));
  return etabs.some(x => cp ? x.code_postal === cp : memeVille_(x.libelle_commune, ville));
}

/** Découpe une adresse en numéros et mots significatifs (types de voie harmonisés, petits mots retirés). */
function cleAdresse_(texte, aRetirer) {
  const TYPES = { BOULEVARD: 'BD', BLD: 'BD', BVD: 'BD', AVENUE: 'AV', AVE: 'AV', PLACE: 'PL', ROUTE: 'RTE', CHEMIN: 'CHE',
    IMPASSE: 'IMP', ALLEE: 'ALL', ALLEES: 'ALL', COURS: 'CRS', SQUARE: 'SQ', FAUBOURG: 'FG', FBG: 'FG' };
  const CODES = ['BD', 'AV', 'PL', 'RTE', 'CHE', 'IMP', 'ALL', 'CRS', 'SQ', 'FG', 'RUE', 'R', 'QUAI', 'QU', 'VOIE', 'CHEM'];
  const PETITS = ['DE', 'DU', 'DES', 'LA', 'LE', 'LES', 'L', 'D', 'ET', 'A', 'AU', 'AUX', 'BIS', 'TER', 'CEDEX'];
  const retirer = sansAccents_(aRetirer || '').replace(/[^A-Z0-9]/g, ' ').split(/\s+/).filter(Boolean);
  const t = sansAccents_(texte || '').replace(/[^A-Z0-9]/g, ' ').split(/\s+/).filter(Boolean)
    .map(x => TYPES[x] || x).filter(x => PETITS.indexOf(x) === -1 && retirer.indexOf(x) === -1 && !/^\d{5}$/.test(x));
  return { nums: t.filter(x => /^\d{1,4}$/.test(x)), mots: t.filter(x => !/^\d+$/.test(x) && CODES.indexOf(x) === -1) };
}

/** L'adresse saisie par le client correspond-elle à cet établissement ? (même numéro si les deux en ont un, même nom de voie) */
function adresseProche_(adrClient, etab, cpClient) {
  if (cpClient && etab.code_postal && cpClient !== etab.code_postal) return false;
  const a = cleAdresse_(adrClient);
  const b = cleAdresse_(etab.adresse, (etab.code_postal || '') + ' ' + (etab.libelle_commune || ''));
  if (!a.mots.length || !b.mots.length) return false;
  if (a.nums.length && b.nums.length && !a.nums.some(n => b.nums.indexOf(n) !== -1)) return false;
  const communs = b.mots.filter(m => a.mots.indexOf(m) !== -1).length;
  return communs >= 1 && communs / b.mots.length >= 0.6;
}

/** Même nom une fois retirés les formes juridiques et les mots de tête de groupe (« Compagnie générale », « Groupe »…). */
function memeNom_(a, b) {
  const TETE = ['COMPAGNIE', 'GENERALE', 'GROUPE', 'GROUP', 'HOLDING', 'INTERNATIONAL', 'FRANCE'];
  const f = x => mots_(x).filter(m => TETE.indexOf(m) === -1).join(' ');
  const A = f(a), B = f(b);
  return !!A && A === B;
}

// Mots de métier (ne distinguent pas une entreprise) et mots de lieu très courants dans les enseignes
const METIERS = ['PHARMACIE', 'BOULANGERIE', 'PATISSERIE', 'GARAGE', 'RESTAURANT', 'CABINET', 'PLOMBERIE', 'BOUCHERIE',
  'CHARCUTERIE', 'COIFFURE', 'SALON', 'BAR', 'CAFE', 'BRASSERIE', 'HOTEL', 'TABAC', 'PRESSE', 'EPICERIE', 'PIZZERIA',
  'AUTO', 'AUTOS', 'AUTOMOBILES', 'TRANSPORTS', 'TRANSPORT', 'TAXI', 'AMBULANCES', 'ELECTRICITE', 'MENUISERIE', 'MACONNERIE',
  'PEINTURE', 'NETTOYAGE', 'CONSEIL', 'CONSEILS', 'EXPERTISE', 'SERVICES', 'SERVICE', 'IMMOBILIER', 'AGENCE', 'ASSURANCES',
  'OPTIQUE', 'FLEURS', 'FLEURISTE', 'ENTREPRISE', 'BATIMENT', 'TRAVAUX', 'COMMERCE', 'MAGASIN', 'BOUTIQUE', 'ATELIER'];
const LIEUX = ['CENTRE', 'GARE', 'PLACE', 'MARCHE', 'MAIRIE', 'PORT', 'VIEUX', 'VIEILLE', 'EGLISE', 'PARC', 'PONT', 'PLAGE',
  'CHATEAU', 'VILLAGE', 'BOURG', 'VILLE', 'CENTRAL', 'CENTRALE', 'NORD', 'SUD', 'EST', 'OUEST', 'PAIX', 'REPUBLIQUE',
  'LIBERATION', 'POSTE', 'LAC', 'MER', 'MONTAGNE', 'VALLEE', 'QUARTIER', 'GRAND', 'GRANDE', 'PETIT', 'PETITE', 'NOUVEAU',
  'NOUVELLE', 'MODERNE', 'FRANCE'];

/** Mots qui distinguent vraiment l'entreprise (sans les mots de métier). */
function motsDistinctifs_(s) { return mots_(s).filter(m => METIERS.indexOf(m) === -1); }

/** Un candidat n'est proposé que s'il partage au moins un mot distinctif avec le nom du client (pas seulement « pharmacie »). */
function partageMotDistinctif_(nomClient, nomCandidat) {
  const a = motsDistinctifs_(nomClient);
  if (!a.length) return true;
  const b = mots_(nomCandidat);
  return a.some(m => b.indexOf(m) !== -1);
}

/** Nom très courant : uniquement des mots de métier et de lieu (« Garage du Centre », « Pharmacie de la Gare »). */
function nomTropCourant_(nom) {
  return motsDistinctifs_(nom).every(m => LIEUX.indexOf(m) !== -1);
}

/** Distance d'édition entre deux mots (nombre de lettres à changer). */
function distance_(a, b) {
  const d = [];
  for (let i = 0; i <= a.length; i++) d[i] = [i];
  for (let j = 0; j <= b.length; j++) d[0][j] = j;
  for (let i = 1; i <= a.length; i++) for (let j = 1; j <= b.length; j++) {
    d[i][j] = Math.min(d[i - 1][j] + 1, d[i][j - 1] + 1, d[i - 1][j - 1] + (a[i - 1] === b[j - 1] ? 0 : 1));
  }
  return d[a.length][b.length];
}

/** Variantes d'un mot avec une faute de frappe courante : lettre oubliée, lettre en trop, lettre doublée, deux lettres inversées. */
function variantes_(mot) {
  const v = {};
  for (let i = 0; i < mot.length; i++) {
    v[mot.slice(0, i) + mot.slice(i + 1)] = 1;                       // lettre en trop dans la saisie
    v[mot.slice(0, i) + mot[i] + mot.slice(i)] = 1;                  // lettre doublée oubliée (CAREFOUR → CARREFOUR)
    if (i < mot.length - 1) v[mot.slice(0, i) + mot[i + 1] + mot[i] + mot.slice(i + 2)] = 1; // lettres inversées
  }
  delete v[mot];
  return Object.keys(v).filter(x => x.length >= 3);
}

/**
 * Recherche d'un nom proche (faute de frappe) au code postal ou dans la ville du client.
 * Le moteur fabrique les variantes probables du mot principal et les envoie à l'INSEE en 1 ou 2 demandes (… OR …).
 * Seulement avec l'INSEE ; les résultats ne sont jamais validés automatiquement, seulement proposés.
 */
function chercherApprox_(nom, cp, ville) {
  const cle = PropertiesService.getScriptProperties().getProperty('INSEE_KEY');
  if (!cle) return [];
  const mot = motsDistinctifs_(nom).filter(m => m.length >= 4 && LIEUX.indexOf(m) === -1).sort((a, b) => b.length - a.length)[0];
  if (!mot) return [];
  const v = ville ? sansAccents_(ville).replace(/[^A-Z0-9 \-']/g, ' ').replace(/\s+/g, ' ').trim() : '';
  const lieu = cp ? ' AND codePostalEtablissement:' + cp : (v ? ' AND libelleCommuneEtablissement:"' + v + '"' : '');
  if (!lieu) return [];
  const actif = ' AND periode(etatAdministratifEtablissement:A)';
  const liste = variantes_(mot);
  let etabs = [];
  for (let k = 0; k < liste.length && k < 60; k += 30) {
    const ou = liste.slice(k, k + 30).map(x => 'raisonSociale:' + x).join(' OR ');
    try { etabs = etabs.concat(appelInseeEtabs_('(' + ou + ')' + actif + lieu, cle)); } catch (e) { /* demande refusée : on passe */ }
    if (etabs.length) break;
  }
  const tolerance = mot.length >= 6 ? 2 : 1;
  return regrouperInsee_(etabs)
    .map(e => ({ e: e, d: Math.min.apply(null, mots_(e.nom_complet || '').map(w => distance_(w, mot)).concat([99])) }))
    .filter(x => x.d >= 1 && x.d <= tolerance && typoProche_(nom, x.e.nom_complet || '', mot, tolerance))
    .sort((a, b) => a.d - b.d).map(x => x.e);
}

/**
 * Le nom trouvé est-il le nom du client à une faute de frappe près ?
 * Même nombre de mots distinctifs, chacun retrouvé (le mot principal à 1-2 lettres près, les autres à 1 lettre près),
 * et, si le nom du client contient un métier (« Plomberie »), le candidat doit le contenir aussi.
 */
function typoProche_(nomClient, nomCandidat, mot, tolerance) {
  const A = motsDistinctifs_(nomClient), B = motsDistinctifs_(nomCandidat);
  if (!A.length || A.length !== B.length) return false;
  const metiers = mots_(nomClient).filter(m => METIERS.indexOf(m) !== -1);
  if (metiers.length && !metiers.some(m => mots_(nomCandidat).indexOf(m) !== -1)) return false;
  return A.every(a => B.some(b => distance_(a, b) <= (a === mot ? tolerance : (a.length >= 5 ? 1 : 0))));
}

/** Code postal + ville à afficher pour une entreprise candidate. */
function lieu_(e) {
  const x = (e.siege && e.siege.code_postal) ? e.siege : ((e.matching_etablissements || [])[0] || {});
  return [x.code_postal, x.libelle_commune].filter(Boolean).join(' ');
}

function vide_() { return new Array(N_OUT).fill(''); }

function txt_(v) { return v === null || v === undefined ? '' : String(v).trim(); }

function sansAccents_(s) {
  return String(s).normalize('NFD').replace(/[̀-ͯ]/g, '').toUpperCase();
}

function zonePays_(pays) {
  const p = sansAccents_(pays).trim();
  if (p === 'MONACO' || p === 'MC') return 'MONACO';
  if (!p || FRANCE.indexOf(p) !== -1) return 'FR';
  if (UE.indexOf(p) !== -1) return 'UE';
  return 'HORS_UE';
}

function mots_(s) {
  return sansAccents_(s).replace(/[^A-Z0-9 ]/g, ' ').split(/\s+/)
    .filter(m => m && FORMES.indexOf(m) === -1);
}

/** Similarité entre deux noms, de 0 à 1 (formes juridiques et petits mots ignorés). */
function similarite_(a, b) {
  const A = mots_(a), B = mots_(b);
  if (!A.length || !B.length) return 0;
  const ja = A.join(' '), jb = B.join(' ');
  if (ja === jb) return 1;
  if (jb.indexOf(ja) !== -1 || ja.indexOf(jb) !== -1) return 0.85;
  const inter = A.filter(m => B.indexOf(m) !== -1).length;
  return 2 * inter / (A.length + B.length);
}

/** Contrôle de Luhn, utilisé pour les SIREN et SIRET. */
function luhn_(num) {
  let somme = 0;
  for (let i = 0; i < num.length; i++) {
    let d = Number(num[num.length - 1 - i]);
    if (i % 2 === 1) { d *= 2; if (d > 9) d -= 9; }
    somme += d;
  }
  return somme % 10 === 0;
}

/** N° de TVA intracommunautaire français calculé à partir du SIREN. */
function tvaFr_(siren) {
  const cle = (12 + 3 * (Number(siren) % 97)) % 97;
  return 'FR' + String(cle).padStart(2, '0') + siren;
}
