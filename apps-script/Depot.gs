/**
 * Prêt27 — DÉPÔT EN LIGNE (prototype privé) — V1.1 du 14/12/2026 (contrôles complémentaires + rapport PDF avant l'e-mail)
 * ---------------------------------------------------------------
 * À AJOUTER comme TROISIÈME fichier « Depot » dans le même projet Apps Script que le moteur (Code.gs) et Suivi.gs.
 * Nécessite le moteur V1.9 ou plus.
 *
 * Parcours : le client ouvre la page, saisit son e-mail, dépose son fichier (Excel ou CSV), accepte le traitement
 * de ses données → le fichier devient un onglet « Dépôt … » de la feuille → l'analyse se lance toute seule
 * (en arrière-plan) → le client reçoit le résumé et le fichier analysé (Excel) par e-mail.
 * Les dépôts sont supprimés automatiquement après DEPOT.CONSERVATION_JOURS jours (purge quotidienne).
 *
 * PROTOTYPE PRIVÉ : à déployer en « Moi uniquement » tant que la société n'est pas créée et que les règles RGPD
 * (conservation, contrat de sous-traitance, politique de confidentialité) ne sont pas fixées.
 */

const DEPOT = {
  NOM: 'Prêt27',                 // nom provisoire affiché sur la page et dans les e-mails
  CONSERVATION_JOURS: 30,        // RGPD : durée de conservation PROVISOIRE, à confirmer
  TAILLE_MAX_MO: 10,
  LIGNES_MAX: 2000,              // au-delà, le fichier est refusé (prototype)
};

/* =====================================================================
 * ACTIVATION (menu)
 * ===================================================================== */

/** À lancer une fois depuis l'éditeur (Exécuter) ou depuis le menu : enregistre la feuille et la purge quotidienne. */
function activerDepotEnLigne() {
  const ss = SpreadsheetApp.getActive();
  PropertiesService.getScriptProperties().setProperty('DEPOT_FEUILLE', ss.getId());
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'purgerDepots').forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('purgerDepots').timeBased().everyDays(1).atHour(3).create();
  try { activerChoix_(); } catch (e) { /* déjà actif */ }
  try { Drive.Files.list({ pageSize: 1 }); } catch (e) {
    SpreadsheetApp.getUi().alert('Il manque le service « Drive API » : Apps Script › Services (+) › Drive API › Ajouter, puis relancez.');
    return;
  }
  SpreadsheetApp.getUi().alert('Dépôt en ligne activé.\n\nÉtape suivante : Déployer › Nouveau déploiement › Application Web ' +
    '(Exécuter en tant que : moi ; Accès : moi uniquement pour le prototype), puis ouvrez l\'adresse donnée.');
}

/* =====================================================================
 * PAGE WEB
 * ===================================================================== */

function doGet() {
  return HtmlService.createHtmlOutput(pageDepot_())
    .setTitle(DEPOT.NOM + ' — Analyse de votre base clients')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function pageDepot_() {
  return `<!DOCTYPE html><html><head><meta charset="utf-8"><style>
  body{font-family:Arial,Helvetica,sans-serif;background:#F4F6FB;margin:0;color:#1B1F2A}
  .box{max-width:560px;margin:40px auto;background:#fff;border-radius:14px;padding:32px;box-shadow:0 2px 14px rgba(0,0,0,.07)}
  h1{font-size:22px;margin:0 0 6px} .sous{color:#5A6275;margin:0 0 24px;line-height:1.5}
  label{display:block;font-weight:bold;margin:18px 0 6px;font-size:14px}
  input[type=email],input[type=file]{width:100%;box-sizing:border-box;padding:10px;border:1px solid #CBD2E1;border-radius:8px;font-size:15px}
  .accord{display:flex;gap:10px;align-items:flex-start;margin-top:20px;font-size:13px;color:#3A4152;line-height:1.45}
  .accord input{margin-top:3px}
  button{margin-top:24px;width:100%;padding:13px;border:0;border-radius:8px;background:#2440E6;color:#fff;font-size:16px;font-weight:bold;cursor:pointer}
  button:disabled{background:#9AA6E8;cursor:wait}
  .msg{margin-top:20px;padding:14px;border-radius:8px;font-size:14px;line-height:1.5;display:none}
  .ok{background:#E7F5EE;color:#0B6B43;display:block} .err{background:#FDE8E7;color:#9B1C14;display:block}
  .petit{font-size:12px;color:#7A8296;margin-top:18px;line-height:1.5}
  </style></head><body><div class="box">
  <h1>${DEPOT.NOM} — votre base clients prête pour la facture électronique</h1>
  <p class="sous">Déposez l'export clients de votre logiciel (Excel ou CSV, tel quel). Nous retrouvons les SIREN, SIRET, adresses et
  n° de TVA, repérons les doublons et vous envoyons le résultat par e-mail, avec une consigne claire pour chaque ligne.</p>
  <form id="f" onsubmit="envoyer(event)">
    <label for="email">Votre adresse e-mail</label>
    <input type="email" id="email" required placeholder="vous@entreprise.fr">
    <label for="fichier">Votre fichier clients (.xlsx, .xls ou .csv — ${DEPOT.TAILLE_MAX_MO} Mo maximum)</label>
    <input type="file" id="fichier" required accept=".xlsx,.xls,.csv">
    <div class="accord"><input type="checkbox" id="accord" required>
      <span>J'accepte que ${DEPOT.NOM} traite les données de ce fichier uniquement pour réaliser l'analyse et me l'envoyer.
      Le fichier et les résultats sont supprimés automatiquement sous ${DEPOT.CONSERVATION_JOURS} jours.</span></div>
    <button id="b" type="submit">Analyser ma base</button>
  </form>
  <div id="m" class="msg"></div>
  <p class="petit">Prototype — version de test, non ouverte au public.</p>
  </div><script>
  function afficher(t, ok){ const m=document.getElementById('m'); m.className='msg '+(ok?'ok':'err'); m.innerHTML=t; }
  function envoyer(ev){
    ev.preventDefault();
    const f=document.getElementById('fichier').files[0], email=document.getElementById('email').value.trim(), b=document.getElementById('b');
    if(!f){afficher('Choisissez un fichier.',false);return;}
    if(f.size>${DEPOT.TAILLE_MAX_MO}*1024*1024){afficher('Fichier trop lourd (${DEPOT.TAILLE_MAX_MO} Mo maximum).',false);return;}
    b.disabled=true; b.textContent='Envoi en cours…'; afficher('Envoi du fichier…',true);
    const r=new FileReader();
    r.onload=()=>{ const b64=String(r.result).split(',')[1];
      google.script.run.withSuccessHandler(rep=>{ b.textContent='Fichier reçu ✓'; afficher(rep,true); document.getElementById('f').reset(); })
        .withFailureHandler(e=>{ b.disabled=false; b.textContent='Analyser ma base'; afficher(e.message||String(e),false); })
        .recevoirDepot({nom:f.name, type:f.type, b64:b64, email:email, accord:document.getElementById('accord').checked});
    };
    r.readAsDataURL(f);
  }
  </script></body></html>`;
}

/* =====================================================================
 * RÉCEPTION DU FICHIER
 * ===================================================================== */

/** Appelé par la page : enregistre le fichier dans un nouvel onglet et programme l'analyse. Renvoie le message à afficher. */
function recevoirDepot(d) {
  const email = String(d.email || '').trim();
  if (!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(email)) throw new Error('Adresse e-mail invalide.');
  if (!d.accord) throw new Error('Merci d\'accepter le traitement de vos données.');
  const nom = String(d.nom || 'fichier');
  const ext = (nom.match(/\.(xlsx|xls|csv)$/i) || [])[1];
  if (!ext) throw new Error('Format non accepté : déposez un fichier .xlsx, .xls ou .csv.');
  const id = PropertiesService.getScriptProperties().getProperty('DEPOT_FEUILLE');
  if (!id) throw new Error('Service non activé (menu Prêt27 › Activer le dépôt en ligne).');

  const blob = Utilities.newBlob(Utilities.base64Decode(d.b64), d.type || 'application/octet-stream', nom);
  const valeurs = lireFichier_(blob, ext.toLowerCase());
  if (valeurs.length < 2) throw new Error('Le fichier semble vide.');
  if (valeurs.length > DEPOT.LIGNES_MAX) throw new Error('Fichier trop long pour le prototype (' + DEPOT.LIGNES_MAX + ' lignes maximum).');

  // Nouvel onglet « Dépôt JJ/MM HH:MM — début de l'e-mail »
  const ss = SpreadsheetApp.openById(id);
  const quand = Utilities.formatDate(new Date(), 'Europe/Paris', 'dd/MM HH:mm');
  let titre = ('Dépôt ' + quand + ' — ' + email.split('@')[0]).replace(/[\[\]\*\?\/\\:]/g, '-').slice(0, 90);
  while (ss.getSheetByName(titre)) titre += '+';
  const sh = ss.insertSheet(titre, ss.getSheets().length);
  const largeur = Math.max.apply(null, valeurs.map(l => l.length));
  const tableau = valeurs.map(l => l.concat(new Array(largeur - l.length).fill('')).map(v => v === null ? '' : String(v)));
  sh.getRange(1, 1, tableau.length, largeur).setNumberFormat('@').setValues(tableau);   // texte : les zéros des codes postaux sont gardés

  const props = PropertiesService.getScriptProperties();
  props.setProperty('depot:' + sh.getSheetId(), JSON.stringify({ email: email, fichier: nom, recu: new Date().toISOString() }));
  const file = JSON.parse(props.getProperty('depots:attente') || '[]');
  file.push(sh.getSheetId());
  props.setProperty('depots:attente', JSON.stringify(file));
  programmer_('suiteDepot', 15);

  const minutes = Math.max(2, Math.ceil(tableau.length / 50) * 6);
  return 'Fichier reçu (' + (tableau.length - 1) + ' lignes). L\'analyse est en cours : vous recevrez le résultat à <b>' + email +
    '</b> dans environ ' + minutes + ' minutes.';
}

/** Lit un CSV (séparateur ; ou ,) ou un fichier Excel (converti temporairement en Google Sheets puis supprimé). */
function lireFichier_(blob, ext) {
  if (ext === 'csv') {
    let texte = blob.getDataAsString('UTF-8');
    if (texte.indexOf('�') !== -1) texte = blob.getDataAsString('ISO-8859-1');   // fichier Excel « CSV » en ancien encodage
    texte = texte.replace(/^﻿/, '');
    const premiere = texte.split(/\r?\n/)[0];
    const sep = (premiere.split(';').length > premiere.split(',').length) ? ';' : ',';
    return Utilities.parseCsv(texte, sep);
  }
  const tmp = Drive.Files.create({ name: 'Prêt27 dépôt (temporaire)', mimeType: 'application/vnd.google-apps.spreadsheet' }, blob);
  try {
    return SpreadsheetApp.openById(tmp.id).getSheets()[0].getDataRange().getDisplayValues();
  } finally {
    try { Drive.Files.remove(tmp.id); } catch (e) { DriveApp.getFileById(tmp.id).setTrashed(true); }
  }
}

function programmer_(fonction, secondes) {
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === fonction).forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger(fonction).timeBased().after(secondes * 1000).create();
}

/* =====================================================================
 * ANALYSE DES DÉPÔTS (l'un après l'autre)
 * ===================================================================== */

function suiteDepot() {
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'suiteDepot').forEach(t => ScriptApp.deleteTrigger(t));
  if (PropertiesService.getDocumentProperties().getProperty('auto:feuille')) { programmer_('suiteDepot', 120); return; }   // une autre analyse est en cours
  const props = PropertiesService.getScriptProperties();
  const file = JSON.parse(props.getProperty('depots:attente') || '[]');
  if (!file.length) return;
  const id = file.shift();
  props.setProperty('depots:attente', JSON.stringify(file));
  const sh = SpreadsheetApp.getActive().getSheets().filter(f => f.getSheetId() === id)[0];
  if (sh) preparerEtAnalyser_(sh);
  if (file.length) programmer_('suiteDepot', 120);
}

/** Reconnaît les colonnes sans poser de question (dépôt en ligne), puis lance l'analyse en arrière-plan. */
function preparerEtAnalyser_(sh) {
  const props = PropertiesService.getDocumentProperties();
  const cleProps = 'fichier:' + sh.getSheetId();
  if (!props.getProperty(cleProps)) {
    const lastCol = sh.getLastColumn();
    const debut = sh.getRange(1, 1, Math.min(10, sh.getLastRow()), lastCol).getDisplayValues();
    const t = trouverEntetes_(debut);
    const depot = JSON.parse(PropertiesService.getScriptProperties().getProperty('depot:' + sh.getSheetId()) || '{}');
    if (!t) {
      MailApp.sendEmail({ to: depot.email, name: DEPOT.NOM, subject: 'Votre fichier n\'a pas pu être analysé — ' + DEPOT.NOM,
        htmlBody: '<p>Bonjour,</p><p>Nous n\'avons pas trouvé la colonne du nom de vos clients dans le fichier « ' + p27h_(depot.fichier) +
          ' ». Vérifiez qu\'il contient une ligne d\'en-têtes (par exemple « Raison sociale », « Code postal », « SIRET ») puis déposez-le à nouveau.</p>' +
          '<p>L\'équipe ' + DEPOT.NOM + '</p>' });
      return;
    }
    const conf = { entete: t.ligne + 1, map: t.map, col0: lastCol + 1, entetes: debut[t.ligne] };
    sh.getRange(conf.entete, conf.col0, 1, N_OUT).setValues([OUT]).setFontWeight('bold').setBackground('#2440E6').setFontColor('#FFFFFF').setWrap(true);
    sh.getRange(1, conf.col0 + COL_SIREN, sh.getMaxRows(), 2).setNumberFormat('@');
    props.setProperty(cleProps, JSON.stringify(conf));
  }
  analyserFichierSur_(sh, false);
}

/* =====================================================================
 * ENVOI DU RÉSULTAT AU CLIENT (appelé par le moteur à la fin de l'analyse)
 * ===================================================================== */

function finDepot_(sh, sc) {
  const props = PropertiesService.getScriptProperties();
  const depot = JSON.parse(props.getProperty('depot:' + sh.getSheetId()) || 'null');
  if (!depot || depot.envoye) return;
  // Contrôles complémentaires (Controles.gs) : faits en arrière-plan avant l'e-mail, qui repart tout seul à la fin
  if (typeof controlesAvantEnvoi_ === 'function' && !controlesAvantEnvoi_(sh, sc)) return;
  const ss = sh.getParent();
  const conf = JSON.parse(PropertiesService.getDocumentProperties().getProperty('fichier:' + sh.getSheetId()) || 'null');

  // Comptes par niveau et par action
  const premiere = conf.entete + 1, n = sh.getLastRow() - conf.entete;
  const lignes = n > 0 ? sh.getRange(premiere, conf.col0, n, N_OUT).getDisplayValues().filter(o => o[COL_NIVEAU]) : [];
  const nb = niv => lignes.filter(o => o[COL_NIVEAU] === niv).length;
  const cats = {};
  lignes.forEach(o => { const c = consigne_(o).cat; cats[c] = (cats[c] || 0) + 1; });
  const ordre = ['Rien à faire', 'Supprimer un doublon', 'Choisir la bonne entreprise', 'Demander une information à votre client', 'Vérifier une information', 'Relancer l\'analyse'];
  const td = 'style="border:1px solid #ddd;padding:6px 10px"';
  const tableau = '<table style="border-collapse:collapse;font-size:14px;margin:10px 0">' +
    ordre.filter(c => cats[c]).map(c => '<tr><td ' + td + '>' + c + '</td><td ' + td + '><b>' + cats[c] + '</b></td></tr>').join('') + '</table>';

  // Pièce jointe : l'onglet analysé, en Excel
  const url = 'https://docs.google.com/spreadsheets/d/' + ss.getId() + '/export?format=xlsx&gid=' + sh.getSheetId();
  const piece = UrlFetchApp.fetch(url, { headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() } }).getBlob()
    .setName('Base_clients_analysee_' + Utilities.formatDate(new Date(), 'Europe/Paris', 'yyyy-MM-dd') + '.xlsx');

  const html = '<div style="font-family:Arial,sans-serif;font-size:14px;color:#222;max-width:640px">' +
    '<p>Bonjour,</p><p>Voici le résultat de l\'analyse de votre fichier « ' + p27h_(depot.fichier) + ' » en vue de la facturation électronique.</p>' +
    '<p style="font-size:15px">Votre base était prête à <b>' + sc.avant + ' %</b> ; après ' + DEPOT.NOM + ', elle l\'est à <b>' + sc.apres + ' %</b>.</p>' +
    '<p>✅ <b>' + nb(NIV.OK) + '</b> client(s) prêt(s) &nbsp; ⚠️ <b>' + nb(NIV.CORR) + '</b> à corriger &nbsp; ⛔ <b>' + nb(NIV.BLOQ) + '</b> bloquant(s)</p>' +
    '<p><b>Ce que vous devez faire</b> (une consigne par ligne dans le fichier joint, colonne « Ce que vous devez faire ») :</p>' + tableau +
    '<p>Le fichier joint reprend votre base telle quelle ; les informations retrouvées (SIREN, SIRET, adresse, n° de TVA…) sont ajoutées à droite.</p>' +
    '<p style="color:#666;font-size:12px">Votre fichier et ces résultats seront supprimés de nos systèmes sous ' + DEPOT.CONSERVATION_JOURS + ' jours.</p>' +
    '<p>Bonne journée,<br>L\'équipe ' + DEPOT.NOM + '</p></div>';
  const pieces = [piece];
  if (typeof rapportPdf_ === 'function') { try { pieces.push(rapportPdf_(sh)); } catch (e) { console.log('Rapport PDF impossible : ' + e.message); } }
  MailApp.sendEmail({ to: depot.email, subject: 'Résultat de l\'analyse de votre base clients — ' + DEPOT.NOM,
    htmlBody: html, name: DEPOT.NOM, attachments: pieces });

  depot.envoye = new Date().toISOString();
  props.setProperty('depot:' + sh.getSheetId(), JSON.stringify(depot));
  if (typeof p27_journal_ === 'function') p27_journal_('Dépôt en ligne', depot.email, 'Résultat de l\'analyse', depot.fichier + ' — ' + sc.apres + ' %');
}

function p27h_(s) { return String(s == null ? '' : s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;'); }

/* =====================================================================
 * RGPD : SUPPRESSION AUTOMATIQUE DES DÉPÔTS
 * ===================================================================== */

/** Tous les jours vers 3 h : supprime les onglets de dépôt plus vieux que DEPOT.CONSERVATION_JOURS. */
function purgerDepots() {
  const ss = SpreadsheetApp.getActive();
  const props = PropertiesService.getScriptProperties();
  const tout = props.getProperties();
  const limite = Date.now() - DEPOT.CONSERVATION_JOURS * 24 * 3600 * 1000;
  let n = 0;
  Object.keys(tout).filter(k => k.indexOf('depot:') === 0).forEach(k => {
    const d = JSON.parse(tout[k] || '{}');
    if (!d.recu || new Date(d.recu).getTime() > limite) return;
    const id = Number(k.slice(6));
    const sh = ss.getSheets().filter(f => f.getSheetId() === id)[0];
    if (sh) ss.deleteSheet(sh);
    props.deleteProperty(k);
    PropertiesService.getDocumentProperties().deleteProperty('fichier:' + id);
    n++;
  });
  if (n && typeof p27_journal_ === 'function') p27_journal_('Suppression RGPD', '-', n + ' dépôt(s) supprimé(s)', 'plus de ' + DEPOT.CONSERVATION_JOURS + ' jours');
}
