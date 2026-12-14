/**
 * Prêt27 — CONTRÔLES COMPLÉMENTAIRES + RAPPORT PDF — V1.0 du 14/12/2026
 * ---------------------------------------------------------------------
 * À AJOUTER comme fichier « Controles » dans le même projet Apps Script que Code.gs (V1.10 ou plus),
 * Suivi.gs, Depot.gs et Annuaire.gs.
 *
 * Pour chaque entreprise française d'un onglet déjà analysé, Prêt27 vérifie en plus :
 *  - BODACC (annonces légales officielles, gratuites) :
 *      procédure collective (sauvegarde, redressement, liquidation), radiation,
 *      changement de dirigeant, transfert de siège, dernier dépôt des comptes annuels ;
 *  - Registre national des gels des avoirs (DG Trésor) : l'entreprise est-elle sous sanctions ?
 *  - Base Adresse Nationale : l'adresse officielle au format postal normalisé ;
 *  - IBAN (si le fichier du client a une colonne IBAN / RIB) : clé de contrôle, et même IBAN
 *    utilisé pour deux entreprises différentes (signal de fraude au faux RIB).
 * Résultat : 9 colonnes après celles de l'annuaire, un niveau de risque 🟢 / 🟠 / 🔴 et une consigne.
 *
 * Il ajoute aussi :
 *  - le RAPPORT PDF daté (preuve des contrôles, utile en cas d'audit), joint aux e-mails de résultat ;
 *  - la surveillance mensuelle de la TVA et du BODACC (appelée par Suivi.gs).
 * Les contrôles tournent tout seuls avant l'e-mail d'un dépôt en ligne (Depot.gs).
 */

const CTRL = {
  BODACC: 'https://bodacc-datadila.opendatasoft.com/api/explore/v2.1/catalog/datasets/annonces-commerciales/records',
  // Registre national des gels : fichier JSON publié sur data.gouv.fr (lien stable vers la dernière version), puis l'ancienne adresse DG Trésor
  GELS: ['https://www.data.gouv.fr/api/1/datasets/r/83ef53df-3e42-4c6a-a83c-29ce16759e57',
    'https://gels-avoirs.dgtresor.gouv.fr/ApiPublic/api/v1/publication/derniere-publication-fichier-json'],
  BAN: ['https://data.geopf.fr/geocodage/search', 'https://api-adresse.data.gouv.fr/search/'],
  LOT: 8,                              // appels envoyés en même temps
  MAX_MS: 4.5 * 60 * 1000,
  COLS: ['Risque', 'Procédure collective (BODACC)', 'Radiation / modifications récentes (BODACC)',
    'Comptes annuels (dernier dépôt)', 'Gel des avoirs (DG Trésor)', 'Adresse postale normalisée', 'IBAN',
    'Contrôles : ce que vous devez faire', 'Contrôles faits le'],
};
const RISQUE = { VERT: '🟢 Aucun signal', ORANGE: '🟠 À surveiller', ROUGE: '🔴 Risque élevé', NC: '— Non concerné' };

// ---------------------------------------------------------------- menu (appelé depuis onOpen de Code.gs)

function ajouterMenuControles_(menu) {
  return menu.addSubMenu(SpreadsheetApp.getUi().createMenu('Contrôles complémentaires et rapport')
    .addItem('Lancer les contrôles (BODACC, gel des avoirs, adresse, IBAN) sur l\'onglet ouvert', 'controlesLancer')
    .addItem('Créer le rapport PDF daté (onglet ouvert)', 'controlesRapportPdf')
    .addSeparator()
    .addItem('Diagnostic : sources des contrôles', 'controlesDiagnostic'));
}

/** Colonne où commencent les colonnes des contrôles (après le moteur et l'annuaire). */
function colControles_(conf) { return conf.col0 + N_OUT + ANNUAIRE.COLS.length; }

// ---------------------------------------------------------------- lancement et reprise

function controlesLancer() {
  const ui = SpreadsheetApp.getUi();
  const sh = SpreadsheetApp.getActiveSheet();
  const conf = confAnnuaire_(sh);
  if (!conf) { ui.alert('Ouvrez d\'abord un onglet déjà analysé par Prêt27, puis relancez.'); return; }
  const r = ui.alert('Contrôles complémentaires', 'Prêt27 va vérifier chaque entreprise française de l\'onglet « ' + sh.getName() + ' » : ' +
    'procédures collectives, radiation, dirigeant, siège et comptes (BODACC), gel des avoirs, adresse normalisée et IBAN.\n\n' +
    'Compter environ 1 minute pour 50 clients. Continuer ?', ui.ButtonSet.YES_NO);
  if (r !== ui.Button.YES) return;
  const c = colControles_(conf);
  assezDeColonnes_(sh, c - 1 + CTRL.COLS.length);
  if (sh.getLastRow() > conf.entete) sh.getRange(conf.entete + 1, c, sh.getLastRow() - conf.entete, CTRL.COLS.length).clearContent().setBackground(null);
  const fin = controlesPasse_(sh, conf, true);
  if (fin) ui.alert(fin);
}

/** Reprise automatique (grosses bases). */
function suiteControles() {
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'suiteControles').forEach(t => ScriptApp.deleteTrigger(t));
  const id = PropertiesService.getDocumentProperties().getProperty('ctrl:feuille');
  const sh = SpreadsheetApp.getActive().getSheets().filter(f => String(f.getSheetId()) === id)[0];
  if (!sh) return;
  const fin = controlesPasse_(sh, confAnnuaire_(sh), false);
  if (fin) SpreadsheetApp.getActive().toast(fin, 'Prêt27', 20);
}

/**
 * Traite les lignes pas encore contrôlées. Renvoie le message de fin, ou '' si la suite est programmée.
 * À la fin d'un dépôt en ligne, relance l'envoi de l'e-mail au client (Depot.gs).
 */
function controlesPasse_(sh, conf, interactif) {
  const t0 = Date.now();
  const ss = sh.getParent();
  const props = PropertiesService.getDocumentProperties();
  const c = colControles_(conf);
  assezDeColonnes_(sh, c - 1 + CTRL.COLS.length);
  sh.getRange(conf.entete, c, 1, CTRL.COLS.length).setValues([CTRL.COLS]).setFontWeight('bold')
    .setBackground('#3D3A6B').setFontColor('#FFFFFF').setWrap(true);
  sh.setColumnWidth(c + 7, 340);

  const premiere = conf.entete + 1, n = sh.getLastRow() - conf.entete;
  if (n < 1) return 'Aucune ligne à contrôler.';
  const larg = c - 1 + CTRL.COLS.length;
  const brut = sh.getRange(premiere, 1, n, larg).getDisplayValues();
  const lignes = brut.map((l, i) => ({
    i: i, ligne: premiere + i,
    out: l.slice(conf.col0 - 1, conf.col0 - 1 + N_OUT),
    iban: colIban_(conf) >= 0 ? txt_(l[colIban_(conf)]) : '',
    fait: txt_(l[c - 1 + 8]),
  }));
  const ibans = indexIbans_(lignes);
  let gels = null;
  const aFaire = lignes.filter(x => !x.fait && (x.out[0] || x.out[COL_SIREN]));

  for (let k = 0; k < aFaire.length; k += CTRL.LOT) {
    if (Date.now() - t0 > CTRL.MAX_MS) {
      props.setProperty('ctrl:feuille', String(sh.getSheetId()));
      ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'suiteControles').forEach(t => ScriptApp.deleteTrigger(t));
      ScriptApp.newTrigger('suiteControles').timeBased().after(60 * 1000).create();
      const m = 'Contrôles : ' + k + ' / ' + aFaire.length + ' lignes. La suite continue toute seule en arrière-plan.';
      if (interactif) SpreadsheetApp.getUi().alert(m); else ss.toast(m, 'Prêt27', 15);
      return '';
    }
    const lot = aFaire.slice(k, k + CTRL.LOT);
    const francaises = lot.filter(x => x.out[0] === 'Entreprise (France)' && /^\d{9}$/.test(txt_(x.out[COL_SIREN])));
    if (francaises.length && !gels) gels = chargerGels_();
    const bodacc = bodaccLot_(francaises.map(x => txt_(x.out[COL_SIREN])));
    const ban = banLot_(francaises.map(x => x.out));
    lot.forEach(x => {
      const j = francaises.indexOf(x);
      const res = resultatControles_({
        type: x.out[0], siren: txt_(x.out[COL_SIREN]), nom: x.out[COL_RS],
        annonces: j >= 0 ? bodacc[j] : null, gels: gels, ban: j >= 0 ? ban[j] : null,
        iban: x.iban, ibanAutres: x.iban ? (ibans[normIban_(x.iban)] || []).filter(o => o.siren !== txt_(x.out[COL_SIREN]) && o.ligne !== x.ligne) : [],
      }, new Date());
      sh.getRange(x.ligne, c, 1, CTRL.COLS.length).setValues([res.valeurs]);
      sh.getRange(x.ligne, c).setBackground(res.couleur);
    });
    if (interactif && k % 40 === 0) ss.toast('Contrôles : ' + Math.min(k + CTRL.LOT, aFaire.length) + ' / ' + aFaire.length + '…', 'Prêt27', 5);
  }
  props.deleteProperty('ctrl:feuille');
  const bilan = bilanControles_(sh, conf);
  ecrireBilanControles_(ss, bilan);

  // Dépôt en ligne : les contrôles étaient la dernière étape avant l'e-mail au client
  if (typeof finDepot_ === 'function') {
    const depot = JSON.parse(PropertiesService.getScriptProperties().getProperty('depot:' + sh.getSheetId()) || 'null');
    if (depot && !depot.envoye && depot.sc) { try { finDepot_(sh, depot.sc); } catch (e) { console.log('Envoi du dépôt impossible : ' + e.message); } }
  }
  return 'Contrôles terminés sur ' + bilan.total + ' entreprises françaises : ' + bilan.rouge + ' risque(s) élevé(s), ' +
    bilan.orange + ' à surveiller, ' + bilan.vert + ' sans signal.' + (gels && gels.erreur ? '\n\nAttention : ' + gels.erreur : '');
}

/** Appelée par Depot.gs avant l'e-mail : vrai si les contrôles sont faits, sinon les lance en arrière-plan. */
function controlesAvantEnvoi_(sh, sc) {
  const conf = confAnnuaire_(sh);
  if (!conf) return true;
  const c = colControles_(conf);
  const n = sh.getLastRow() - conf.entete;
  if (n < 1) return true;
  const out = sh.getRange(conf.entete + 1, conf.col0, n, N_OUT).getDisplayValues();
  const faits = sh.getLastColumn() >= c + 8 ? sh.getRange(conf.entete + 1, c + 8, n, 1).getDisplayValues() : out.map(() => ['']);
  const reste = out.some((o, i) => (o[0] || o[COL_SIREN]) && !txt_(faits[i][0]));
  if (!reste) return true;
  const props = PropertiesService.getScriptProperties();
  const depot = JSON.parse(props.getProperty('depot:' + sh.getSheetId()) || '{}');
  depot.sc = sc;
  props.setProperty('depot:' + sh.getSheetId(), JSON.stringify(depot));
  PropertiesService.getDocumentProperties().setProperty('ctrl:feuille', String(sh.getSheetId()));
  ScriptApp.newTrigger('suiteControles').timeBased().after(30 * 1000).create();
  return false;
}

// ---------------------------------------------------------------- sources (réseau)

/** BODACC : annonces de chaque SIREN (tableau de tableaux d'annonces ; null si la source ne répond pas). */
function bodaccLot_(sirens) {
  if (!sirens.length) return [];
  const props = PropertiesService.getScriptProperties();
  const formes = [s => 'registre="' + s + '"', s => 'search(registre,"' + s + '")', s => '"' + s + '"'];
  let f = Number(props.getProperty('ctrl:bodaccForme') || 0);
  const url = (s, k) => CTRL.BODACC + '?limit=100&order_by=' + encodeURIComponent('dateparution desc') + '&where=' + encodeURIComponent(formes[k](s));
  for (let essai = 0; essai < formes.length; essai++, f = (f + 1) % formes.length) {
    const rep = UrlFetchApp.fetchAll(sirens.map(s => ({ url: url(s, f), muteHttpExceptions: true })));
    if (rep.every(r => r.getResponseCode() !== 200)) continue;
    props.setProperty('ctrl:bodaccForme', String(f));
    return rep.map((r, i) => {
      if (r.getResponseCode() !== 200) return null;
      try { return annoncesDuSiren_(JSON.parse(r.getContentText()).results || [], sirens[i]); } catch (e) { return null; }
    });
  }
  return sirens.map(() => null);
}

/** Garde les annonces qui concernent vraiment ce SIREN (la recherche plein texte peut en ramener d'autres). */
function annoncesDuSiren_(records, siren) {
  return records.filter(r => String([].concat(r.registre || []).join(' ')).replace(/\s/g, '').indexOf(siren) !== -1);
}

/** Registre des gels : liste des noms (et alias) de personnes morales. Chargé une fois par exécution. */
function chargerGels_() {
  let erreur = '';
  for (const url of CTRL.GELS) {
    try {
      const r = UrlFetchApp.fetch(url, { muteHttpExceptions: true, followRedirects: true, headers: { Accept: 'application/json' } });
      if (r.getResponseCode() !== 200) { erreur = 'code ' + r.getResponseCode(); continue; }
      const idx = indexGels_(JSON.parse(r.getContentText()));
      if (Object.keys(idx.noms).length) return idx;
      erreur = 'fichier lu mais aucune entité trouvée';
    } catch (e) { erreur = e.message; }
  }
  return { noms: {}, erreur: 'registre des gels indisponible (' + erreur + '), contrôle non fait.' };
}

/** Adresse normalisée (Base Adresse Nationale) de chaque entreprise. */
function banLot_(outs) {
  if (!outs.length) return [];
  const q = o => {
    const voie = String(o[COL_ADR] || '').replace(new RegExp('\\s*' + (o[COL_CP] || '#') + '.*$'), '').trim();
    return voie && o[COL_CP] ? 'q=' + encodeURIComponent(voie + ' ' + (o[COL_VILLE] || '')) + '&postcode=' + encodeURIComponent(o[COL_CP]) + '&limit=1' : '';
  };
  for (const base of CTRL.BAN) {
    const demandes = outs.map(o => q(o) ? { url: base + '?' + q(o), muteHttpExceptions: true } : null);
    const envoyees = demandes.filter(Boolean);
    if (!envoyees.length) return outs.map(() => null);
    let rep;
    try { rep = UrlFetchApp.fetchAll(envoyees); } catch (e) { continue; }
    if (rep.every(r => r.getResponseCode() !== 200)) continue;
    let k = 0;
    return demandes.map(d => {
      if (!d) return null;
      const r = rep[k++];
      if (r.getResponseCode() !== 200) return null;
      try { const p = ((JSON.parse(r.getContentText()).features || [])[0] || {}).properties; return p ? { label: p.label, score: p.score } : { label: '', score: 0 }; }
      catch (e) { return null; }
    });
  }
  return outs.map(() => null);
}

function controlesDiagnostic() {
  const t = [];
  const essai = (nom, url) => {
    try { const r = UrlFetchApp.fetch(url, { muteHttpExceptions: true }); t.push(nom + ' : code ' + r.getResponseCode() + ' — ' + r.getContentText().slice(0, 160).replace(/\s+/g, ' ')); }
    catch (e) { t.push(nom + ' : erreur — ' + e.message); }
  };
  ['registre="552032534"', 'search(registre,"552032534")', '"552032534"'].forEach((w, k) =>
    essai('BODACC forme ' + (k + 1), CTRL.BODACC + '?limit=1&where=' + encodeURIComponent(w)));
  const g = chargerGels_();
  t.push('Gel des avoirs : ' + (g.erreur ? 'erreur — ' + g.erreur : 'OK — ' + Object.keys(g.noms).length + ' noms d\'entités chargés'));
  CTRL.BAN.forEach((b, k) => essai('Adresse ' + (k + 1), b + '?q=' + encodeURIComponent('17 boulevard Haussmann Paris') + '&postcode=75009&limit=1'));
  SpreadsheetApp.getUi().alert('Diagnostic des sources', t.join('\n\n'), SpreadsheetApp.getUi().ButtonSet.OK);
}

// ---------------------------------------------------------------- règles (fonctions pures, testées hors Google)

/** Un champ BODACC peut être un objet ou du JSON en texte. */
function champJson_(v) {
  if (!v) return null;
  if (typeof v === 'object') return v;
  try { return JSON.parse(v); } catch (e) { return { texte: String(v) }; }
}

/** Lit les annonces BODACC d'un SIREN et en tire la situation (procédure, radiation, modifications, comptes). */
function analyserBodacc_(annonces, aujourdhui) {
  const fam = a => sansAccents_(String(a.familleavis || '') + ' ' + String(a.familleavis_lib || ''));
  const date = a => String(a.dateparution || '').slice(0, 10);
  const tri = annonces.slice().sort((x, y) => date(y).localeCompare(date(x)));
  const moisDepuis = d => d ? (aujourdhui - new Date(d)) / (30.44 * 24 * 3600 * 1000) : 999;
  const fr = d => d ? d.split('-').reverse().join('/') : '';
  const res = { procedure: null, radiation: null, modifs: [], comptes: null };

  // Procédure collective : la plus récente décision fait foi
  const coll = tri.filter(a => /COLLECTIVE/.test(fam(a)));
  if (coll.length) {
    const j = champJson_(coll[0].jugement) || {};
    const nature = String(j.nature || j.famille || j.texte || coll[0].typeavis_lib || 'Procédure collective');
    const N = sansAccents_(nature);
    let gravite = 'ORANGE';
    if (/CLOTURE/.test(N) && /EXTINCTION/.test(N)) gravite = 'VERT';
    else if (/LIQUIDATION|INSUFFISANCE D.?ACTIF|REDRESSEMENT/.test(N) && !/PLAN DE REDRESSEMENT|ARRETANT LE PLAN|ARRET DU PLAN/.test(N)) gravite = 'ROUGE';
    else if (/RESOLUTION DU PLAN/.test(N)) gravite = 'ROUGE';
    if (gravite !== 'VERT' && moisDepuis(date(coll[0])) > 120) gravite = 'ORANGE';   // très ancienne : à vérifier seulement
    res.procedure = { texte: nature + ' (BODACC du ' + fr(date(coll[0])) + ')', gravite: gravite };
  }
  // Radiation, sauf réimmatriculation plus récente
  const rad = tri.filter(a => /RADIATION/.test(fam(a)) &&
    !/ETABLISSEMENT/.test(sansAccents_(JSON.stringify(a.radiationaurcs || '') + ' ' + (a.typeavis_lib || ''))))[0];   // fermeture d'un simple établissement : pas une radiation
  const immat = tri.filter(a => /IMMATRICULATION|CREATION/.test(fam(a)))[0];
  if (rad && !(immat && date(immat) > date(rad))) res.radiation = { texte: 'Radiée du registre (BODACC du ' + fr(date(rad)) + ')' };
  // Modifications des 12 derniers mois : dirigeant, siège
  tri.filter(a => /MODIFICATION/.test(fam(a)) && moisDepuis(date(a)) <= 12).forEach(a => {
    const m = champJson_(a.modificationsgenerales) || {};
    const d = sansAccents_(String(m.descriptif || m.texte || '') + ' ' + JSON.stringify(a.listepersonnes || ''));
    if (/DIRIGEANT|GERANT|PRESIDENT|DIRECTEUR GENERAL|ADMINISTRATEUR|REPRESENTANT/.test(d) && !res.modifs.some(x => x.type === 'dirigeant'))
      res.modifs.push({ type: 'dirigeant', texte: 'Changement de dirigeant le ' + fr(date(a)) });
    if (/SIEGE|TRANSFERT/.test(d) && !res.modifs.some(x => x.type === 'siege'))
      res.modifs.push({ type: 'siege', texte: 'Transfert du siège le ' + fr(date(a)) });
  });
  // Comptes annuels : date de clôture du dernier dépôt
  const dpc = tri.filter(a => /DPC|DEPOT DES COMPTES|COMPTES/.test(fam(a)));
  if (dpc.length) {
    const clotures = dpc.map(a => String((champJson_(a.depot) || {}).dateCloture || '').slice(0, 10)).filter(Boolean).sort();
    const der = clotures[clotures.length - 1] || date(dpc[0]);
    res.comptes = { cloture: der, texte: 'Exercice clos le ' + fr(der), retard: moisDepuis(der) > 21 };
  }
  return res;
}

/** Index des noms (et alias) de personnes morales du registre des gels. Accepte plusieurs formes de fichier. */
function indexGels_(json) {
  const noms = {};
  const ajouter = (n, fiche) => { const k = cleNomGel_(n); if (k.length >= 3) noms[k] = fiche; };
  const parcourir = o => {
    if (Array.isArray(o)) { o.forEach(parcourir); return; }
    if (!o || typeof o !== 'object') return;
    const nature = sansAccents_(String(o.Nature || o.nature || ''));
    const nom = o.Nom || o.nom;
    if (nom && /MORALE|ENTITE|ENTITY/.test(nature)) {
      const fiche = String(nom);
      ajouter(nom, fiche);
      JSON.stringify(o.RegistreDetail || o.registreDetail || []).replace(/"Alias"\s*:\s*"([^"]+)"/gi, (m, a) => { ajouter(a, fiche + ' (alias ' + a + ')'); return m; });
      return;
    }
    Object.keys(o).forEach(k => parcourir(o[k]));
  };
  parcourir(json);
  return { noms: noms };
}

function cleNomGel_(n) { return mots_(n).join(' '); }

/** Résultat des contrôles pour une ligne : 9 valeurs + couleur. */
function resultatControles_(x, aujourdhui) {
  const quand = Utilities.formatDate(aujourdhui, 'Europe/Paris', 'dd/MM/yyyy');
  const V = (risque, cols, consigne) => ({
    risque: risque,
    valeurs: [risque].concat(cols).concat([consigne, quand]),
    couleur: risque === RISQUE.ROUGE ? '#FDE8E7' : risque === RISQUE.ORANGE ? '#FDF0E4' : risque === RISQUE.VERT ? '#E7F5EE' : null,
  });
  const ibanTxt = ibanTexte_(x.iban, x.ibanAutres);
  if (!x.type && !x.siren) return { risque: '', valeurs: ['', '', '', '', '', '', '', '', ''], couleur: null };
  if (x.type !== 'Entreprise (France)' || !/^\d{9}$/.test(x.siren)) {
    const r = ibanTxt.alerte ? RISQUE.ORANGE : RISQUE.NC;
    return V(r, ['', '', '', '', '', ibanTxt.texte], ibanTxt.alerte || (x.type === 'Entreprise (France)'
      ? 'Retrouvez d\'abord son SIREN, puis relancez les contrôles.' : 'Rien à faire (pas une entreprise française).'));
  }
  const signaux = [];   // [gravité, consigne]
  let proc = '', radi = '', comptes = '', gel = '', adr = '';

  if (x.annonces === null || x.annonces === undefined) {
    proc = 'BODACC indisponible : non vérifié';
  } else {
    const b = analyserBodacc_(x.annonces, aujourdhui);
    proc = b.procedure ? b.procedure.texte : 'Aucune';
    if (b.procedure && b.procedure.gravite === 'ROUGE') signaux.push([2, 'Procédure collective en cours : ne livrez plus sans paiement d\'avance et déclarez vos créances auprès du mandataire.']);
    if (b.procedure && b.procedure.gravite === 'ORANGE') signaux.push([1, 'Procédure collective signalée (sauvegarde ou plan) : surveillez ses paiements.']);
    radi = [b.radiation ? b.radiation.texte : ''].concat(b.modifs.map(m => m.texte)).filter(Boolean).join(' ; ') || 'Rien de récent';
    if (b.radiation) signaux.push([2, 'Entreprise radiée : ne la facturez plus, ou demandez à votre client sa nouvelle structure (SIREN).']);
    if (b.modifs.some(m => m.type === 'siege')) signaux.push([1, 'Siège transféré récemment : vérifiez l\'adresse de facturation dans votre logiciel.']);
    if (b.modifs.some(m => m.type === 'dirigeant')) signaux.push([1, 'Nouveau dirigeant : méfiez-vous de toute demande de changement de RIB, confirmez-la par téléphone.']);
    comptes = b.comptes ? b.comptes.texte + (b.comptes.retard ? ' — aucun dépôt plus récent' : '') : 'Aucun dépôt publié (normal pour une entreprise individuelle ou des comptes confidentiels)';
    if (b.comptes && b.comptes.retard) signaux.push([1, 'Comptes annuels non déposés depuis plus d\'un an : signal de fragilité, surveillez ses paiements.']);
  }

  if (!x.gels || x.gels.erreur) gel = 'Non vérifié (registre indisponible)';
  else {
    const fiche = x.gels.noms[cleNomGel_(x.nom || '')];
    gel = fiche ? '⚠️ Nom identique au registre : ' + fiche : 'Absent du registre';
    if (fiche) signaux.push([3, 'Nom identique à une entité du registre des gels des avoirs : suspendez tout paiement et vérifiez sur gels-avoirs.dgtresor.gouv.fr.']);
  }

  if (!x.ban) adr = 'Non vérifiée';
  else if (x.ban.score >= 0.6 && x.ban.label) adr = x.ban.label;
  else { adr = 'Adresse officielle introuvable dans la Base Adresse Nationale'; signaux.push([1, 'Adresse officielle non reconnue par La Poste : vérifiez l\'adresse de facturation avec votre client.']); }

  if (ibanTxt.alerte) signaux.push([1, ibanTxt.alerte]);

  signaux.sort((a, b) => b[0] - a[0]);
  const max = signaux.length ? signaux[0][0] : 0;
  const risque = max >= 2 ? RISQUE.ROUGE : max === 1 ? RISQUE.ORANGE : RISQUE.VERT;
  const consigne = signaux.length ? signaux[0][1] + (signaux.length > 1 ? ' (+ ' + (signaux.length - 1) + ' autre(s) point(s) dans les colonnes)' : '') : 'Rien à faire.';
  return V(risque, [proc, radi, comptes, gel, adr, ibanTxt.texte], consigne);
}

// ---- IBAN

function normIban_(s) { return String(s || '').toUpperCase().replace(/[^A-Z0-9]/g, ''); }

/** Clé de contrôle de l'IBAN (norme ISO 13616, modulo 97). */
function ibanValide_(s) {
  const i = normIban_(s);
  const longueurs = { FR: 27, MC: 27, DE: 22, BE: 16, ES: 24, IT: 27, LU: 20, NL: 18, PT: 25, CH: 21, GB: 22, IE: 22, AT: 20 };
  if (!/^[A-Z]{2}\d{2}[A-Z0-9]{10,30}$/.test(i)) return false;
  if (longueurs[i.slice(0, 2)] && i.length !== longueurs[i.slice(0, 2)]) return false;
  const r = (i.slice(4) + i.slice(0, 4)).replace(/[A-Z]/g, c => String(c.charCodeAt(0) - 55));
  let reste = 0;
  for (let k = 0; k < r.length; k += 7) reste = Number(String(reste) + r.slice(k, k + 7)) % 97;
  return reste === 1;
}

function ibanTexte_(iban, autres) {
  if (!iban) return { texte: '', alerte: '' };
  if (!ibanValide_(iban)) return { texte: '❌ Clé invalide', alerte: 'IBAN invalide (erreur de saisie probable) : redemandez un RIB à votre client.' };
  if (autres && autres.length) {
    return { texte: '⚠️ Même IBAN que la ligne ' + autres.map(o => o.ligne).join(', '),
      alerte: 'Même IBAN qu\'une autre entreprise (ligne ' + autres.map(o => o.ligne).join(', ') + ') : vérifiez, c\'est un signal classique de fraude au faux RIB.' };
  }
  return { texte: '✅ Clé valide', alerte: '' };
}

function indexIbans_(lignes) {
  const idx = {};
  lignes.forEach(x => { if (x.iban && ibanValide_(x.iban)) (idx[normIban_(x.iban)] = idx[normIban_(x.iban)] || []).push({ ligne: x.ligne, siren: txt_(x.out[COL_SIREN]) }); });
  return idx;
}

/** Colonne IBAN / RIB du fichier du client (index dans la ligne), ou -1. */
function colIban_(conf) {
  const e = conf.entetes || [];
  return e.findIndex(h => /\b(IBAN|RIB)\b/.test(sansAccents_(h)));
}

// ---------------------------------------------------------------- bilans

function bilanControles_(sh, conf) {
  const c = colControles_(conf), n = sh.getLastRow() - conf.entete;
  const v = n > 0 ? sh.getRange(conf.entete + 1, c, n, CTRL.COLS.length).getDisplayValues() : [];
  const compte = test => v.filter(test).length;
  return {
    total: compte(l => [RISQUE.VERT, RISQUE.ORANGE, RISQUE.ROUGE].indexOf(l[0]) !== -1),
    rouge: compte(l => l[0] === RISQUE.ROUGE), orange: compte(l => l[0] === RISQUE.ORANGE), vert: compte(l => l[0] === RISQUE.VERT),
    procedures: compte(l => l[1] && !/^(Aucune|BODACC indisponible)/.test(l[1])),
    radiees: compte(l => /Radiée/.test(l[2])), dirigeants: compte(l => /dirigeant/.test(l[2])), sieges: compte(l => /siège/.test(l[2])),
    comptes: compte(l => /aucun dépôt plus récent/.test(l[3])), gels: compte(l => /^⚠️/.test(l[4])),
    ibans: compte(l => /^(❌|⚠️)/.test(l[6])),
  };
}

function ecrireBilanControles_(ss, b) {
  const sh = ss.getSheetByName(CONFIG.RESUME);
  if (!sh) return;
  const titre = 'Contrôles complémentaires';
  const valeurs = sh.getRange(1, 1, Math.max(sh.getLastRow(), 1), 1).getDisplayValues().map(l => l[0]);
  let debut = valeurs.indexOf(titre);
  const bloc = [[titre, 'Clients'], ['Entreprises françaises contrôlées', b.total], [RISQUE.ROUGE, b.rouge], [RISQUE.ORANGE, b.orange],
    [RISQUE.VERT, b.vert], ['Procédures collectives', b.procedures], ['Entreprises radiées', b.radiees],
    ['Changements de dirigeant (12 mois)', b.dirigeants], ['Transferts de siège (12 mois)', b.sieges],
    ['Comptes non déposés depuis plus d\'un an', b.comptes], ['Noms présents au registre des gels', b.gels],
    ['IBAN invalides ou partagés', b.ibans]];
  if (debut !== -1) sh.getRange(debut + 1, 1, bloc.length, 2).clearContent();
  const l0 = debut !== -1 ? debut + 1 : sh.getLastRow() + 2;
  sh.getRange(l0, 1, bloc.length, 2).setValues(bloc);
  sh.getRange(l0, 1, 1, 2).setFontWeight('bold');
}

// ---------------------------------------------------------------- surveillance mensuelle (appelée par Suivi.gs)

/**
 * Contrôles en plus de l'INSEE pour un client suivi : TVA (VIES) et nouvelles annonces BODACC.
 * ref = JSON de la colonne « Contrôles complémentaires (référence) ». Renvoie { alertes: [[type, avant, maintenant, '']], ref }.
 */
function surveillanceComplementaire_(siret, refTexte) {
  const siren = String(siret).slice(0, 9);
  const ref = JSON.parse(refTexte || '{}');
  const alertes = [];
  const nouv = { tva: ref.tva || '', bodacc: ref.bodacc || '' };

  // TVA : un n° valide qui devient invalide
  const tva = tvaFr_(siren);
  const v = vies_(tva);
  if (v === 'Oui' || v === 'Non') {
    if (ref.tva === 'Oui' && v === 'Non') alertes.push(['TVA devenue invalide', tva + ' valide', tva + ' n\'est plus actif dans VIES', '']);
    nouv.tva = v;
  }
  // BODACC : annonces parues depuis le dernier contrôle
  const lot = bodaccLot_([siren])[0];
  if (lot) {
    const depuis = ref.bodacc || '';
    const nouvelles = lot.filter(a => String(a.dateparution || '') > depuis);
    if (depuis && nouvelles.length) {
      const b = analyserBodacc_(nouvelles, new Date());
      if (b.procedure) alertes.push(['Procédure collective', '', b.procedure.texte, '']);
      if (b.radiation) alertes.push(['Radiation', '', b.radiation.texte, '']);
      b.modifs.forEach(m => alertes.push([m.type === 'siege' ? 'Transfert de siège' : 'Changement de dirigeant', '', m.texte, '']));
    }
    const dates = lot.map(a => String(a.dateparution || '')).sort();
    nouv.bodacc = dates[dates.length - 1] || depuis || Utilities.formatDate(new Date(), 'Europe/Paris', 'yyyy-MM-dd');
  }
  return { alertes: alertes, ref: JSON.stringify(nouv) };
}

// ---------------------------------------------------------------- rapport PDF daté

function controlesRapportPdf() {
  const ui = SpreadsheetApp.getUi();
  const sh = SpreadsheetApp.getActiveSheet();
  if (!confAnnuaire_(sh)) { ui.alert('Ouvrez d\'abord un onglet déjà analysé par Prêt27, puis relancez.'); return; }
  const blob = rapportPdf_(sh);
  const f = DriveApp.createFile(blob);
  ui.showModalDialog(HtmlService.createHtmlOutput('<div style="font-family:Arial,sans-serif;font-size:14px;line-height:1.6">' +
    '<p>Le rapport est prêt.</p><p><a href="' + f.getUrl() + '" target="_blank">Ouvrir le rapport PDF</a></p>' +
    '<p style="color:#666;font-size:12px">Il est enregistré dans votre Google Drive : « ' + f.getName() + ' ».</p></div>').setWidth(380).setHeight(170), 'Rapport PDF');
}

/** Rapport PDF daté de l'onglet : synthèse + lignes qui demandent une action. Utilisé aussi pour les e-mails. */
function rapportPdf_(sh) {
  const conf = confAnnuaire_(sh);
  const ss = sh.getParent();
  const h = s => String(s == null ? '' : s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
  const maintenant = Utilities.formatDate(new Date(), 'Europe/Paris', 'dd/MM/yyyy à HH:mm');
  const nom = (typeof DEPOT !== 'undefined' && DEPOT.NOM) || 'Prêt27';

  const res = ss.getSheetByName(CONFIG.RESUME);
  const synthese = res && res.getLastRow() ? res.getRange(1, 1, res.getLastRow(), 2).getDisplayValues().filter(l => l.join('').trim()) : [];
  const n = sh.getLastRow() - conf.entete;
  const larg = colControles_(conf) - 1 + CTRL.COLS.length;
  const data = n > 0 ? sh.getRange(conf.entete + 1, 1, n, Math.min(larg, sh.getMaxColumns())).getDisplayValues() : [];
  const cA = conf.col0 - 1 + N_OUT, cC = colControles_(conf) - 1;
  const actions = data.map((l, i) => {
    const out = l.slice(conf.col0 - 1, conf.col0 - 1 + N_OUT);
    const client = conf.base ? l[0] : entreeDepuis_(l, conf.map)[0];
    const items = [];
    if (out[COL_NIVEAU] && out[COL_NIVEAU] !== NIV.OK) items.push(out[COL_A_FAIRE]);
    if (l[cA] && !/^(✅|Non concerné)/.test(l[cA])) items.push('Annuaire : ' + l[cA + 3]);
    if (l[cC] && /^(🟠|🔴)/.test(l[cC])) items.push(l[cC + 7]);
    return items.length ? { ligne: conf.entete + 1 + i, client: client, niveau: out[COL_NIVEAU], risque: l[cC] || '', items: items } : null;
  }).filter(Boolean);

  const td = 'style="border:1px solid #D8DEE4;padding:5px 7px;vertical-align:top"';
  const html = '<html><body style="font-family:Arial,Helvetica,sans-serif;font-size:11px;color:#1B1F2A">' +
    '<div style="border-bottom:3px solid #1F5F6B;padding-bottom:8px;margin-bottom:12px">' +
    '<div style="font-size:20px;font-weight:bold;color:#1F5F6B">' + h(nom) + ' — Rapport de contrôle de la base clients</div>' +
    '<div>Fichier : <b>' + h(sh.getName()) + '</b> · Rapport établi le <b>' + maintenant + '</b> (heure de Paris)</div></div>' +
    '<h3 style="color:#1F5F6B">Synthèse</h3><table style="border-collapse:collapse">' +
    synthese.map(l => '<tr><td ' + td + '>' + h(l[0]) + '</td><td ' + td + '><b>' + h(l[1]) + '</b></td></tr>').join('') + '</table>' +
    '<h3 style="color:#1F5F6B">Lignes qui demandent une action (' + actions.length + ')</h3>' +
    (actions.length ? '<table style="border-collapse:collapse;width:100%"><tr><th ' + td + '>Ligne</th><th ' + td + '>Client</th><th ' + td + '>Niveau</th><th ' + td + '>Risque</th><th ' + td + '>Ce que vous devez faire</th></tr>' +
      actions.map(a => '<tr><td ' + td + '>' + a.ligne + '</td><td ' + td + '>' + h(a.client) + '</td><td ' + td + '>' + h(a.niveau) + '</td><td ' + td + '>' + h(a.risque) +
        '</td><td ' + td + '>' + a.items.map(h).join('<br>') + '</td></tr>').join('') + '</table>' : '<p>Aucune : la base est prête.</p>') +
    '<h3 style="color:#1F5F6B">Sources consultées</h3><p>Répertoire Sirene (INSEE) · VIES (Commission européenne) · Annuaire de la facturation électronique · ' +
    'BODACC (DILA) · Registre national des gels des avoirs (DG Trésor) · Base Adresse Nationale. Les informations sont celles publiées par ces sources à la date du rapport.</p>' +
    '<p style="color:#666">Ce rapport atteste des contrôles réalisés à la date indiquée. Il ne remplace pas une vérification juridique.</p></body></html>';
  return HtmlService.createHtmlOutput(html).getBlob().getAs('application/pdf')
    .setName(nom + ' — rapport — ' + sh.getName() + ' — ' + Utilities.formatDate(new Date(), 'Europe/Paris', 'yyyy-MM-dd') + '.pdf');
}
