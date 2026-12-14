/**
 * Prêt27 — Briques 3 et 4 : SURVEILLANCE et MESSAGES (V1.5 — 14/12/2026 : TVA et BODACC surveillés chaque mois, rapport PDF joint)
 * ---------------------------------------------------------------------
 * À AJOUTER comme un DEUXIÈME fichier dans le même projet Apps Script que le moteur
 * (ne pas effacer le moteur, ne pas coller ce texte dans le même fichier).
 *
 * Brique 3 — Surveillance : recontrôle les clients suivis à l'INSEE (chaque mois ou à la demande)
 *            et crée une alerte si un client ferme, cesse son activité, déménage (nouveau SIRET),
 *            change d'adresse ou de raison sociale.
 * Brique 4 — Messages : envoie le résultat d'une analyse au client (fichier Excel joint),
 *            envoie les alertes par e-mail à chaque dossier, crée l'e-mail type pour les clients.
 *
 * Installation : voir le mode d'emploi fourni avec ce fichier.
 */

const P27 = {
  NOM: 'Prêt27',                       // nom provisoire, utilisé comme expéditeur des e-mails
  API: 'https://api.insee.fr/api-sirene/3.11',
  PAUSE_MS: 2100,                      // INSEE : 30 demandes / minute maximum
  LIMITE_MS: 5 * 60 * 1000,            // Google arrête un script après 6 minutes : pause à 5 min
  CONSERVATION_JOURS: null,            // RGPD : durée de conservation à fixer (ex. 30). Vide = phrase non affichée
  ONGLET_SUIVI: 'Suivi',
  ONGLET_ALERTES: 'Alertes',
  ONGLET_JOURNAL: 'Journal des envois',
  ONGLET_MODELE: 'E-mail type clients'
};

const P27_ENTETES_SUIVI = ['Dossier', 'E-mail du dossier', 'Client', 'SIRET suivi',
  'Adresse (référence)', 'CP (référence)', 'Ville (référence)', 'Raison sociale INSEE (référence)',
  'État (référence)', 'Date de référence', 'Dernier contrôle', 'Résultat du dernier contrôle', 'Nouveau SIRET proposé',
  'Contrôles complémentaires (référence)'];
const P27_ENTETES_ALERTES = ['Date', 'Dossier', 'E-mail du dossier', 'Client', 'SIRET',
  'Type d\'alerte', 'Avant', 'Maintenant', 'Nouveau SIRET proposé', 'Envoyée le'];
const P27_ENTETES_JOURNAL = ['Date', 'Type', 'Destinataire', 'Objet', 'Détail'];

/* =====================================================================
 * MENU
 * ===================================================================== */

/** À lancer UNE SEULE FOIS depuis l'éditeur Apps Script (bouton « Exécuter »). */
function p27InstallerMenu() {
  const ss = SpreadsheetApp.getActive();
  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === 'p27MenuSuivi')
    .forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('p27MenuSuivi').forSpreadsheet(ss).onOpen().create();
  p27MenuSuivi();
  ss.toast('Menu « Prêt27 · Suivi & messages » installé. Il apparaîtra à chaque ouverture.', P27.NOM, 8);
}

function p27MenuSuivi() {
  SpreadsheetApp.getUi().createMenu('Prêt27 · Suivi & messages')
    .addItem('3.1 Ajouter l\'onglet ouvert au suivi', 'p27AjouterAuSuivi')
    .addItem('3.2 Contrôler les clients suivis maintenant', 'p27Controler')
    .addItem('3.3 Activer le contrôle automatique (le 1er de chaque mois)', 'p27ActiverMensuel')
    .addItem('3.4 Désactiver le contrôle automatique', 'p27DesactiverMensuel')
    .addItem('Test : simuler un changement sur la ligne sélectionnée', 'p27SimulerChangement')
    .addSeparator()
    .addItem('4.1 Envoyer le résultat au client (onglet ouvert)', 'p27EnvoyerResultat')
    .addItem('4.2 Envoyer les alertes en attente', 'p27EnvoyerAlertes')
    .addItem('4.3 Créer l\'e-mail type pour vos clients', 'p27CreerModele')
    .addSeparator()
    .addItem('Clé INSEE (si demandée)', 'p27SaisirCle')
    .addToUi();
}

/* =====================================================================
 * OUTILS COMMUNS
 * ===================================================================== */

function p27_ui_() { try { return SpreadsheetApp.getUi(); } catch (e) { return null; } }

function p27_onglet_(nom, entetes) {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(nom);
  if (!sh) {
    sh = ss.insertSheet(nom);
    sh.getRange(1, 1, 1, entetes.length).setValues([entetes])
      .setFontWeight('bold').setBackground('#1f3a5f').setFontColor('#ffffff');
    sh.setFrozenRows(1);
    sh.autoResizeColumns(1, entetes.length);
  }
  return sh;
}

function p27_norm_(s) {
  return String(s || '').toUpperCase().normalize('NFD').replace(/[̀-ͯ]/g, '')
    .replace(/[^A-Z0-9]/g, ' ').replace(/\s+/g, ' ').trim();
}

function p27_luhn_(s) {
  let somme = 0;
  for (let i = 0; i < s.length; i++) {
    let d = Number(s[s.length - 1 - i]);
    if (i % 2 === 1) { d *= 2; if (d > 9) d -= 9; }
    somme += d;
  }
  return somme % 10 === 0;
}

function p27_siretValide_(s) {
  return /^\d{14}$/.test(s) && (p27_luhn_(s) || s.indexOf('356000000') === 0); // La Poste : exception
}

function p27_html_(s) {
  return String(s == null ? '' : s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
}

function p27_maintenant_() {
  return Utilities.formatDate(new Date(), Session.getScriptTimeZone() || 'Europe/Paris', 'dd/MM/yyyy HH:mm');
}

function p27_journal_(type, dest, objet, detail) {
  p27_onglet_(P27.ONGLET_JOURNAL, P27_ENTETES_JOURNAL).appendRow([p27_maintenant_(), type, dest, objet, detail]);
}

/** Trouve la ligne d'en-têtes (même s'il y a un titre au-dessus). */
function p27_entetes_(sh) {
  const nbL = Math.min(10, sh.getLastRow()), nbC = sh.getLastColumn();
  if (nbL < 1 || nbC < 1) return null;
  const v = sh.getRange(1, 1, nbL, nbC).getDisplayValues();
  for (let r = 0; r < v.length; r++) {
    if (v[r].some(c => /siret|niveau|raison sociale/i.test(c))) return { ligne: r + 1, noms: v[r] };
  }
  return null;
}

function p27_colDroite_(noms, re, exclure) {
  for (let c = noms.length - 1; c >= 0; c--) if (re.test(noms[c]) && !(exclure && exclure.test(noms[c]))) return c;
  return -1;
}

function p27_colGauche_(noms, re, exclure) {
  for (let c = 0; c < noms.length; c++) if (re.test(noms[c]) && !(exclure && exclure.test(noms[c]))) return c;
  return -1;
}

/* =====================================================================
 * INSEE
 * ===================================================================== */

/** Réutilise la clé déjà enregistrée par le moteur ; sinon la demande. */
function p27_cle_() {
  const sources = [PropertiesService.getScriptProperties(), PropertiesService.getUserProperties(),
    PropertiesService.getDocumentProperties()];
  for (const p of sources) { const v = p.getProperty('P27_INSEE_KEY'); if (v) return v; }
  for (const p of sources) {
    const tout = p.getProperties();
    for (const k in tout) if (/insee/i.test(k) && String(tout[k]).length >= 20) return tout[k];
  }
  return null;
}

function p27SaisirCle() {
  const ui = SpreadsheetApp.getUi();
  const r = ui.prompt('Clé INSEE', 'Collez votre clé d\'API Sirene (portail-api.insee.fr) :', ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK || !r.getResponseText().trim()) return;
  PropertiesService.getScriptProperties().setProperty('P27_INSEE_KEY', r.getResponseText().trim());
  ui.alert('Clé enregistrée.');
}

function p27_insee_(chemin) {
  const cle = p27_cle_();
  if (!cle) throw new Error('CLE: aucune clé INSEE trouvée. Menu Prêt27 · Suivi & messages › Clé INSEE.');
  for (let essai = 0; essai < 4; essai++) {
    const r = UrlFetchApp.fetch(P27.API + chemin, {
      headers: { 'X-INSEE-Api-Key-Integration': cle, Accept: 'application/json' },
      muteHttpExceptions: true
    });
    const code = r.getResponseCode(), texte = r.getContentText();
    if (code === 200) return JSON.parse(texte);
    if (code === 404) return null;
    if (code === 403 && /diffus/i.test(texte)) return { nonDiffusible: true };
    if (code === 401 || code === 403) throw new Error('CLE: clé INSEE refusée (code ' + code + ').');
    if (code === 429) { Utilities.sleep(20000); continue; }
    Utilities.sleep(3000);
  }
  throw new Error('INSEE indisponible pour le moment.');
}

/** Photo de l'établissement aujourd'hui. null = introuvable. */
function p27_photo_(siret) {
  const d = p27_insee_('/siret/' + siret);
  if (!d) return null;
  if (d.nonDiffusible) return { nd: true };
  const e = d.etablissement || {}, ul = e.uniteLegale || {}, a = e.adresseEtablissement || {};
  const per = (e.periodesEtablissement || [])[0] || {};
  const nom = ul.denominationUniteLegale ||
    [ul.prenom1UniteLegale, ul.nomUniteLegale].filter(Boolean).join(' ') || per.enseigne1Etablissement || '';
  if (/\[ND\]/.test(nom)) return { nd: true };
  const adr = [a.numeroVoieEtablissement, a.indiceRepetitionEtablissement, a.typeVoieEtablissement,
    a.libelleVoieEtablissement].filter(Boolean).join(' ');
  let etat = 'Actif';
  if (ul.etatAdministratifUniteLegale === 'C') etat = 'Cessée';
  else if (per.etatAdministratifEtablissement === 'F') etat = 'Fermé';
  return { nom: nom, adr: adr, cp: a.codePostalEtablissement || '', ville: a.libelleCommuneEtablissement || '', etat: etat };
}

/** SIRET qui a pris la suite (transfert, déménagement). '' si aucun. */
function p27_successeur_(siret) {
  const d = p27_insee_('/siret/liensSuccession?q=' + encodeURIComponent('siretEtablissementPredecesseur:' + siret));
  if (!d || !d.liensSuccession || !d.liensSuccession.length) return '';
  const l = d.liensSuccession.slice()
    .sort((x, y) => String(y.dateLienSuccession).localeCompare(String(x.dateLienSuccession)))[0];
  return l.siretEtablissementSuccesseur || '';
}

/* =====================================================================
 * BRIQUE 3 — SURVEILLANCE
 * ===================================================================== */

/** 3.1 — Ajoute les clients de l'onglet analysé (ou importé) à la liste de suivi. */
function p27AjouterAuSuivi() {
  const ui = SpreadsheetApp.getUi();
  const sh = SpreadsheetApp.getActiveSheet();
  if ([P27.ONGLET_SUIVI, P27.ONGLET_ALERTES, P27.ONGLET_JOURNAL, P27.ONGLET_MODELE].indexOf(sh.getName()) >= 0) {
    ui.alert('Ouvrez d\'abord l\'onglet du client déjà analysé, puis relancez.'); return;
  }
  const ent = p27_entetes_(sh);
  if (!ent) { ui.alert('Aucune colonne « SIRET » trouvée dans cet onglet. Analysez d\'abord la base.'); return; }
  const cSiret = p27_colDroite_(ent.noms, /siret/i, /candidat|propos/i);
  if (cSiret < 0) { ui.alert('Aucune colonne « SIRET » trouvée dans cet onglet.'); return; }
  let cNom = p27_colGauche_(ent.noms, /raison sociale|d[ée]nomination|soci[ée]t[ée]|client|tiers|^\s*nom|name/i,
    /code|n°|num[ée]ro|contact|e-?mail|siret|siren|tva/i);

  const ok = ui.alert('Ajouter au suivi',
    'Colonnes utilisées :\n• SIRET : « ' + ent.noms[cSiret] + ' »\n• Nom du client : « ' +
    (cNom >= 0 ? ent.noms[cNom] : '(aucune)') + ' »\n\nContinuer ?', ui.ButtonSet.YES_NO);
  if (ok !== ui.Button.YES) return;

  const r1 = ui.prompt('Nom du dossier', 'Nom de l\'entreprise abonnée (ex. « Boulangerie Martin ») :', ui.ButtonSet.OK_CANCEL);
  if (r1.getSelectedButton() !== ui.Button.OK) return;
  const dossier = r1.getResponseText().trim() || sh.getName();
  const r2 = ui.prompt('E-mail du dossier', 'Adresse qui recevra les alertes (peut rester vide) :', ui.ButtonSet.OK_CANCEL);
  if (r2.getSelectedButton() !== ui.Button.OK) return;
  const email = r2.getResponseText().trim();

  const suivi = p27_onglet_(P27.ONGLET_SUIVI, P27_ENTETES_SUIVI);
  const deja = {};
  if (suivi.getLastRow() > 1) {
    suivi.getRange(2, 1, suivi.getLastRow() - 1, 4).getValues()
      .forEach(l => { deja[p27_norm_(l[0]) + '|' + String(l[3]).replace(/\D/g, '')] = true; });
  }
  const nbLignes = sh.getLastRow() - ent.ligne;
  if (nbLignes < 1) { ui.alert('L\'onglet ne contient aucune ligne de client.'); return; }
  const v = sh.getRange(ent.ligne + 1, 1, nbLignes, sh.getLastColumn()).getDisplayValues();
  const ajout = []; let ignores = 0, doublons = 0;
  v.forEach(l => {
    const siret = String(l[cSiret]).replace(/\D/g, '');
    if (!p27_siretValide_(siret)) { if (l.join('').trim()) ignores++; return; }
    const cle = p27_norm_(dossier) + '|' + siret;
    if (deja[cle]) { doublons++; return; }
    deja[cle] = true;
    ajout.push([dossier, email, cNom >= 0 ? l[cNom] : '', "'" + siret, '', '', '', '', '', '', '', 'À contrôler', '', '']);
  });
  if (ajout.length) suivi.getRange(suivi.getLastRow() + 1, 1, ajout.length, P27_ENTETES_SUIVI.length).setValues(ajout);

  const rep = ui.alert('Suivi',
    ajout.length + ' client(s) ajouté(s) au dossier « ' + dossier + ' ».\n' +
    (ignores ? ignores + ' ligne(s) sans SIRET valide ignorée(s) (à corriger d\'abord).\n' : '') +
    (doublons ? doublons + ' déjà suivi(s).\n' : '') +
    '\nLancer maintenant le premier contrôle ? (il enregistre la situation de référence)', ui.ButtonSet.YES_NO);
  if (rep === ui.Button.YES) p27Controler();
}

/** 3.2 — Contrôle manuel. */
function p27Controler() {
  const p = PropertiesService.getScriptProperties();
  p.setProperty('P27_POS', '0');
  p.setProperty('P27_AUTO', '0');
  p.setProperty('P27_NB_ALERTES', '0');
  p27_passe_(true);
}

/** Déclenché automatiquement le 1er du mois. */
function p27ControleMensuel() {
  const p = PropertiesService.getScriptProperties();
  p.setProperty('P27_POS', '0');
  p.setProperty('P27_AUTO', '1');
  p.setProperty('P27_NB_ALERTES', '0');
  p27_passe_(false);
}

/** Reprise automatique après la pause des 5 minutes. */
function p27SuiteControle() {
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'p27SuiteControle')
    .forEach(t => ScriptApp.deleteTrigger(t));
  p27_passe_(false);
}

function p27_passe_(interactif) {
  const t0 = Date.now();
  const props = PropertiesService.getScriptProperties();
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(2000)) { if (interactif) SpreadsheetApp.getUi().alert('Un contrôle est déjà en cours.'); return; }
  try {
    const sh = p27_onglet_(P27.ONGLET_SUIVI, P27_ENTETES_SUIVI);
    const n = sh.getLastRow() - 1;
    if (n < 1) { if (interactif) SpreadsheetApp.getUi().alert('Aucun client suivi. Utilisez d\'abord « 3.1 Ajouter l\'onglet ouvert au suivi ».'); return; }
    const data = sh.getRange(2, 1, n, P27_ENTETES_SUIVI.length).getValues();
    if (!String(sh.getRange(1, 14).getValue())) sh.getRange(1, 14).setValue(P27_ENTETES_SUIVI[13]).setFontWeight('bold').setBackground('#1f3a5f').setFontColor('#ffffff');
    let pos = Number(props.getProperty('P27_POS') || 0);
    let nbAlertes = Number(props.getProperty('P27_NB_ALERTES') || 0);
    const ss = SpreadsheetApp.getActive();

    for (let i = pos; i < data.length; i++) {
      if (Date.now() - t0 > P27.LIMITE_MS) {
        props.setProperty('P27_POS', String(i));
        props.setProperty('P27_NB_ALERTES', String(nbAlertes));
        ScriptApp.newTrigger('p27SuiteControle').timeBased().after(60 * 1000).create();
        ss.toast('Pause imposée par Google : le contrôle reprend tout seul dans 1 minute (client ' + (i + 1) + '/' + data.length + ').', P27.NOM, 15);
        return;
      }
      const l = data[i];
      const siret = String(l[3]).replace(/\D/g, '');
      if (!siret) continue;
      if (interactif && i % 5 === 0) ss.toast('Contrôle ' + (i + 1) + ' / ' + data.length + '…', P27.NOM, 5);
      try {
        nbAlertes += p27_controlerLigne_(sh, i + 2, l, siret);
      } catch (e) {
        if (/^CLE:/.test(e.message)) throw new Error(e.message.replace(/^CLE:\s*/, ''));
        sh.getRange(i + 2, 11, 1, 2).setValues([[p27_maintenant_(), 'Erreur : ' + e.message]]);
      }
    }

    props.deleteProperty('P27_POS');
    props.deleteProperty('P27_NB_ALERTES');
    const auto = props.getProperty('P27_AUTO') === '1';
    if (auto && nbAlertes > 0) p27_envoyerAlertes_(false);
    const msg = 'Contrôle terminé : ' + data.length + ' client(s) contrôlé(s), ' + nbAlertes + ' nouvelle(s) alerte(s).' +
      (nbAlertes && !auto ? '\n\nPour prévenir les dossiers : « 4.2 Envoyer les alertes en attente ».' : '');
    if (interactif) SpreadsheetApp.getUi().alert(msg); else ss.toast(msg, P27.NOM, 15);
  } finally {
    lock.releaseLock();
  }
}

/** Contrôle une ligne du suivi. Renvoie le nombre d'alertes créées. */
function p27_controlerLigne_(sh, ligne, l, siret) {
  const photo = p27_photo_(siret);
  Utilities.sleep(P27.PAUSE_MS);
  const quand = p27_maintenant_();
  const aReference = String(l[9]).trim() !== '';

  // Premier contrôle : on enregistre la situation de référence
  if (!aReference) {
    if (!photo) { sh.getRange(ligne, 11, 1, 2).setValues([[quand, 'SIRET introuvable à l\'INSEE — à vérifier']]); return 0; }
    if (photo.nd) { sh.getRange(ligne, 11, 1, 2).setValues([[quand, 'Données non diffusibles : contrôle impossible']]); return 0; }
    sh.getRange(ligne, 5, 1, 8).setValues([[photo.adr, "'" + photo.cp, photo.ville, photo.nom, photo.etat, quand, quand,
      photo.etat === 'Actif' ? 'Référence enregistrée' : 'Référence enregistrée — attention : ' + photo.etat]]);
    if (typeof surveillanceComplementaire_ === 'function') {
      try { sh.getRange(ligne, 14).setValue(surveillanceComplementaire_(siret, '').ref); } catch (e) { /* source indisponible : référence au prochain contrôle */ }
    }
    return 0;
  }

  if (photo && photo.nd) { sh.getRange(ligne, 11, 1, 2).setValues([[quand, 'Données non diffusibles : contrôle impossible']]); return 0; }

  const ref = { adr: l[4], cp: String(l[5]), ville: l[6], nom: l[7], etat: l[8] };
  const refAdr = [ref.adr, ref.cp, ref.ville].filter(String).join(' ');
  const changements = []; let succ = '';

  if (!photo) {
    changements.push(['SIRET introuvable', ref.nom + ' — ' + refAdr, 'Introuvable à l\'INSEE', '']);
  } else {
    if (photo.etat !== ref.etat) {
      if (photo.etat === 'Cessée') {
        changements.push(['Entreprise cessée', ref.etat, 'Cessée (radiée)', '']);
      } else if (photo.etat === 'Fermé') {
        succ = p27_successeur_(siret);
        Utilities.sleep(P27.PAUSE_MS);
        changements.push(succ
          ? ['Déménagement — nouveau SIRET', refAdr, 'Établissement fermé, transféré', succ]
          : ['Établissement fermé', ref.etat, 'Fermé (sans successeur connu)', '']);
      } else {
        changements.push(['Réouverture', ref.etat, 'Actif', '']);
      }
    }
    const nouvAdr = [photo.adr, photo.cp, photo.ville].filter(String).join(' ');
    if (photo.etat !== 'Fermé' && p27_norm_(nouvAdr) !== p27_norm_(refAdr)) {
      changements.push(['Changement d\'adresse', refAdr, nouvAdr, '']);
    }
    if (p27_norm_(photo.nom) !== p27_norm_(ref.nom)) {
      changements.push(['Changement de raison sociale', ref.nom, photo.nom, '']);
    }
  }

  // Contrôles complémentaires (Controles.gs) : TVA devenue invalide, procédure collective, radiation, dirigeant, siège
  if (typeof surveillanceComplementaire_ === 'function' && photo) {
    try {
      const sc = surveillanceComplementaire_(siret, String(l[13] || ''));
      sc.alertes.forEach(a => changements.push(a));
      sh.getRange(ligne, 14).setValue(sc.ref);
    } catch (e) { /* source indisponible : on réessaiera au prochain contrôle */ }
  }

  const alertes = p27_onglet_(P27.ONGLET_ALERTES, P27_ENTETES_ALERTES);
  changements.forEach(c => alertes.appendRow([quand, l[0], l[1], l[2], "'" + siret, c[0], c[1], c[2], c[3] ? "'" + c[3] : '', '']));

  // La référence devient la situation d'aujourd'hui (pour ne pas répéter la même alerte chaque mois)
  if (photo) sh.getRange(ligne, 5, 1, 5).setValues([[photo.adr, "'" + photo.cp, photo.ville, photo.nom, photo.etat]]);
  sh.getRange(ligne, 11, 1, 3).setValues([[quand,
    changements.length ? '⚠️ ' + changements.map(c => c[0]).join(' + ') : '✅ Aucun changement',
    succ ? "'" + succ : l[12]]]);
  if (changements.length) sh.getRange(ligne, 12).setBackground('#fde2e1');
  else sh.getRange(ligne, 12).setBackground(null);
  return changements.length;
}

/** 3.3 / 3.4 — Contrôle automatique mensuel. */
function p27ActiverMensuel() {
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'p27ControleMensuel')
    .forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('p27ControleMensuel').timeBased().onMonthDay(1).atHour(6).create();
  SpreadsheetApp.getUi().alert('Contrôle automatique activé : le 1er de chaque mois vers 6 h.\n' +
    'Les alertes trouvées sont envoyées automatiquement par e-mail à chaque dossier.');
}

function p27DesactiverMensuel() {
  let n = 0;
  ScriptApp.getProjectTriggers()
    .filter(t => ['p27ControleMensuel', 'p27SuiteControle'].indexOf(t.getHandlerFunction()) >= 0)
    .forEach(t => { ScriptApp.deleteTrigger(t); n++; });
  SpreadsheetApp.getUi().alert(n ? 'Contrôle automatique désactivé.' : 'Il n\'était pas activé.');
}

/** Test : fausse une référence pour vérifier que l'alerte se déclenche au prochain contrôle. */
function p27SimulerChangement() {
  const ui = SpreadsheetApp.getUi();
  const sh = SpreadsheetApp.getActiveSheet();
  const r = sh.getActiveRange().getRow();
  if (sh.getName() !== P27.ONGLET_SUIVI || r < 2 || !String(sh.getRange(r, 10).getValue()).trim()) {
    ui.alert('Dans l\'onglet « Suivi », cliquez sur une ligne déjà contrôlée (avec une date de référence), puis relancez.'); return;
  }
  sh.getRange(r, 5).setValue('1 RUE DE TEST (ANCIENNE ADRESSE)');
  sh.getRange(r, 8).setValue(sh.getRange(r, 8).getValue() + ' (ANCIEN NOM)');
  ui.alert('Changement simulé sur la ligne ' + r + '.\nLancez « 3.2 Contrôler » : deux alertes doivent apparaître ' +
    '(changement d\'adresse et de raison sociale), puis la ligne revient à la normale.');
}

/* =====================================================================
 * BRIQUE 4 — MESSAGES
 * ===================================================================== */

/** 4.1 — Envoie au client le résultat de l'analyse de l'onglet ouvert, en Excel. */
function p27EnvoyerResultat() {
  const ui = SpreadsheetApp.getUi();
  const ss = SpreadsheetApp.getActive();
  const sh = ss.getActiveSheet();
  const ent = p27_entetes_(sh);
  if (!ent) { ui.alert('Ouvrez l\'onglet analysé (ou le fichier corrigé) à envoyer, puis relancez.'); return; }

  // Comptage des niveaux
  const cNiv = p27_colDroite_(ent.noms, /niveau/i);
  const nbLignes = Math.max(0, sh.getLastRow() - ent.ligne);
  let ok = 0, corr = 0, bloq = 0;
  if (cNiv >= 0 && nbLignes) {
    sh.getRange(ent.ligne + 1, cNiv + 1, nbLignes, 1).getDisplayValues().forEach(l => {
      const v = l[0];
      if (/bloquant/i.test(v)) bloq++; else if (/corriger/i.test(v)) corr++; else if (/\bok\b/i.test(v)) ok++;
    });
  }
  const total = ok + corr + bloq;

  const r = ui.prompt('Envoyer le résultat', 'Adresse e-mail du client :', ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return;
  const dest = r.getResponseText().trim();
  if (!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(dest)) { ui.alert('Adresse e-mail invalide.'); return; }

  const objet = 'Résultat de l\'analyse de votre base clients — ' + P27.NOM;
  const conf = ui.alert('Confirmer l\'envoi',
    'Envoyer à : ' + dest + '\nPièce jointe : onglet « ' + sh.getName() + ' » en Excel\n' +
    (total ? 'Résumé : ' + ok + ' OK, ' + corr + ' à corriger, ' + bloq + ' bloquant(s)\n' : '') +
    '\nQuotas Google restants aujourd\'hui : ' + MailApp.getRemainingDailyQuota() + ' e-mail(s).', ui.ButtonSet.YES_NO);
  if (conf !== ui.Button.YES) return;

  // Pièce jointe : l'onglet ouvert, au format Excel
  const url = 'https://docs.google.com/spreadsheets/d/' + ss.getId() + '/export?format=xlsx&gid=' + sh.getSheetId();
  const blob = UrlFetchApp.fetch(url, { headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() } })
    .getBlob().setName('Base_clients_analysee_' + Utilities.formatDate(new Date(), 'Europe/Paris', 'yyyy-MM-dd') + '.xlsx');

  // Résumé (onglet « Résumé » du moteur, s'il existe)
  let resume = '';
  const shRes = ss.getSheets().filter(s => /r[ée]sum[ée]/i.test(s.getName()))[0];
  if (shRes && shRes.getLastRow() > 0) {
    const v = shRes.getRange(1, 1, Math.min(25, shRes.getLastRow()), Math.min(4, shRes.getLastColumn())).getDisplayValues()
      .filter(l => l.join('').trim());
    resume = '<table style="border-collapse:collapse;font-size:13px;margin:12px 0">' +
      v.map(l => '<tr>' + l.map(c => '<td style="border:1px solid #ddd;padding:4px 8px">' + p27_html_(c) + '</td>').join('') + '</tr>').join('') +
      '</table>';
  }

  const html =
    '<div style="font-family:Arial,sans-serif;font-size:14px;color:#222;max-width:640px">' +
    '<p>Bonjour,</p>' +
    '<p>Voici le résultat de l\'analyse de votre base clients en vue de la facturation électronique.</p>' +
    (total ? '<p style="font-size:15px">✅ <b>' + ok + '</b> client(s) prêt(s) &nbsp; ⚠️ <b>' + corr +
      '</b> à corriger &nbsp; ⛔ <b>' + bloq + '</b> bloquant(s) — sur ' + total + ' client(s).</p>' : '') +
    resume +
    '<p>Le fichier joint reprend votre base : les informations retrouvées (SIREN, SIRET, adresse, n° de TVA…) ' +
    'sont ajoutées à droite, avec pour chaque client son niveau et l\'explication.</p>' +
    '<ul><li><b>OK</b> : rien à faire.</li>' +
    '<li><b>À corriger</b> : une vérification de votre part est nécessaire (plusieurs entreprises possibles, information à confirmer).</li>' +
    '<li><b>Bloquant</b> : la facture électronique sera rejetée tant que la ligne n\'est pas corrigée.</li></ul>' +
    (P27.CONSERVATION_JOURS ? '<p style="color:#666;font-size:12px">Conformément à notre politique de confidentialité, ' +
      'vos données seront supprimées de nos systèmes dans un délai de ' + P27.CONSERVATION_JOURS + ' jours.</p>' : '') +
    '<p>Bonne journée,<br>L\'équipe ' + P27.NOM + '</p></div>';

  const pieces = [blob];
  if (typeof rapportPdf_ === 'function' && typeof confAnnuaire_ === 'function' && confAnnuaire_(sh)) {
    try { pieces.push(rapportPdf_(sh)); } catch (e) { console.log('Rapport PDF impossible : ' + e.message); }
  }
  MailApp.sendEmail({ to: dest, subject: objet, htmlBody: html, name: P27.NOM, attachments: pieces });
  p27_journal_('Résultat d\'analyse', dest, objet, total ? ok + ' OK / ' + corr + ' à corriger / ' + bloq + ' bloquant(s)' : sh.getName());
  ui.alert('E-mail envoyé à ' + dest + '.');
}

/** 4.2 — Envoie les alertes en attente, un e-mail par dossier. */
function p27EnvoyerAlertes() {
  const ui = SpreadsheetApp.getUi();
  const sh = SpreadsheetApp.getActive().getSheetByName(P27.ONGLET_ALERTES);
  const attente = sh && sh.getLastRow() > 1
    ? sh.getRange(2, 1, sh.getLastRow() - 1, P27_ENTETES_ALERTES.length).getValues().filter(l => !String(l[9]).trim()).length : 0;
  if (!attente) { ui.alert('Aucune alerte en attente.'); return; }
  if (ui.alert('Envoyer les alertes', attente + ' alerte(s) en attente vont être envoyées aux dossiers concernés. Continuer ?',
    ui.ButtonSet.YES_NO) !== ui.Button.YES) return;
  const res = p27_envoyerAlertes_(true);
  ui.alert(res.envoyes + ' e-mail(s) envoyé(s).' +
    (res.sansEmail ? '\n' + res.sansEmail + ' alerte(s) sans e-mail de dossier : complétez la colonne « E-mail du dossier » dans « Suivi » et « Alertes ».' : ''));
}

function p27_envoyerAlertes_(interactif) {
  const sh = SpreadsheetApp.getActive().getSheetByName(P27.ONGLET_ALERTES);
  const res = { envoyes: 0, sansEmail: 0 };
  if (!sh || sh.getLastRow() < 2) return res;
  const v = sh.getRange(2, 1, sh.getLastRow() - 1, P27_ENTETES_ALERTES.length).getValues();
  const parDossier = {};
  v.forEach((l, i) => {
    if (String(l[9]).trim()) return;
    const email = String(l[2]).trim();
    if (!email) { res.sansEmail++; return; }
    const cle = email + '|' + l[1];
    (parDossier[cle] = parDossier[cle] || { email: email, dossier: l[1], lignes: [] }).lignes.push({ l: l, i: i });
  });
  const quand = p27_maintenant_();
  Object.keys(parDossier).forEach(k => {
    const g = parDossier[k];
    const objet = g.lignes.length + ' changement(s) détecté(s) chez vos clients — ' + P27.NOM;
    const lignes = g.lignes.map(x => '<tr>' + [x.l[3], x.l[4], x.l[5], x.l[6], x.l[7], x.l[8]]
      .map(c => '<td style="border:1px solid #ddd;padding:4px 8px">' + p27_html_(c) + '</td>').join('') + '</tr>').join('');
    const html =
      '<div style="font-family:Arial,sans-serif;font-size:14px;color:#222;max-width:760px">' +
      '<p>Bonjour,</p><p>Lors du contrôle de votre base clients (dossier « ' + p27_html_(g.dossier) + ' »), ' +
      'nous avons détecté les changements suivants. Pensez à mettre à jour votre logiciel de facturation ' +
      'avant votre prochaine facture, pour éviter un rejet.</p>' +
      '<table style="border-collapse:collapse;font-size:13px"><tr style="background:#1f3a5f;color:#fff">' +
      ['Client', 'SIRET', 'Changement', 'Avant', 'Maintenant', 'Nouveau SIRET'].map(h => '<th style="padding:6px 8px;text-align:left">' + h + '</th>').join('') +
      '</tr>' + lignes + '</table>' +
      '<p>Bonne journée,<br>L\'équipe ' + P27.NOM + '</p></div>';
    MailApp.sendEmail({ to: g.email, subject: objet, htmlBody: html, name: P27.NOM });
    g.lignes.forEach(x => sh.getRange(x.i + 2, 10).setValue(quand));
    p27_journal_('Alertes de surveillance', g.email, objet, g.lignes.map(x => x.l[3] + ' : ' + x.l[5]).join(' ; '));
    res.envoyes++;
  });
  return res;
}

/** 4.3 — E-mail type que le client envoie à SES clients pour la facturation électronique. */
function p27CreerModele() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(P27.ONGLET_MODELE);
  if (sh) sh.clear(); else sh = ss.insertSheet(P27.ONGLET_MODELE);
  const lignes = [
    ['E-mail type à envoyer à vos clients', ''],
    ['À compléter : les passages entre [crochets]. Ensuite, copiez-collez l\'objet et le message dans votre messagerie.', ''],
    ['', ''],
    ['Objet', 'Facturation électronique — mise à jour de vos informations de facturation'],
    ['Message',
      'Bonjour [Nom du contact],\n\n' +
      'Dans le cadre de la généralisation de la facturation électronique entre entreprises, nos factures vous seront ' +
      'désormais transmises par voie électronique. Pour éviter tout rejet ou retard, pourriez-vous nous confirmer ' +
      'les informations suivantes ?\n\n' +
      '• Raison sociale exacte : [à compléter]\n' +
      '• SIREN / SIRET de l\'établissement à facturer : [à compléter]\n' +
      '• Adresse de facturation : [à compléter]\n' +
      '• Numéro de TVA intracommunautaire : [à compléter]\n' +
      '• Plateforme agréée choisie pour recevoir vos factures (si déjà choisie) : [à compléter]\n' +
      '• Adresse ou identifiant de facturation électronique, s\'il diffère du SIREN : [à compléter]\n\n' +
      'Voici les informations dont nous disposons actuellement :\n' +
      '[Raison sociale] — SIRET [SIRET] — [Adresse] — TVA [N° TVA]\n\n' +
      'Merci de nous signaler toute différence.\n\n' +
      'Bien cordialement,\n[Votre nom]\n[Votre entreprise]']
  ];
  sh.getRange(1, 1, lignes.length, 2).setValues(lignes);
  sh.getRange('A1').setFontWeight('bold').setFontSize(14);
  sh.getRange('A2').setFontStyle('italic').setFontColor('#666666');
  sh.getRange('A4:A5').setFontWeight('bold').setVerticalAlignment('top');
  sh.setColumnWidth(1, 110);
  sh.setColumnWidth(2, 620);
  sh.getRange('B4:B5').setWrap(true).setVerticalAlignment('top');
  ss.setActiveSheet(sh);
  ss.toast('Onglet « ' + P27.ONGLET_MODELE + ' » créé.', P27.NOM, 6);
}

/** Ne sert qu'à demander l'autorisation Google Drive (nécessaire pour joindre le fichier Excel). */
function p27_autorisations_() { DriveApp.getRootFolder(); }
