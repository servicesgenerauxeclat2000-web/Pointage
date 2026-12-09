/**
 * ECLAT 2000 – Pointage des passages par QR code
 * Google Sheets + Google Apps Script (fonctionne seul, sans Claude)
 *
 * Fonctions :
 *  - Agent : code personnel -> pointage horodaté avec photo(s) + signalement d'incivilité
 *            (mail au responsable du site)
 *  - Contrôleur : sans code -> consultation des derniers passages avec photos
 *                 + signalement de malfaçon (mail à la responsable Eclat 2000)
 *  - Cahier de liaison : tous les signalements sont gardés dans l'onglet "Cahier de liaison"
 */

const TZ = 'Europe/Paris';
const ONGLET = {
  CONFIG: 'Config',
  ZONES: 'Zones',
  AGENTS: 'Agents',
  PASSAGES: 'Passages',
  LIAISON: 'Cahier de liaison',
  SITES: 'Accès tableaux de bord',
  ANCIEN_SITES: 'Sites',
  RESPONSABLES: 'Responsables Eclat',
  EMAILS_SITES: 'Emails sites'
};
const MAX_PHOTOS = 3;

/* =========================================================
 *  MENU DU TABLEUR
 * ========================================================= */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Eclat 2000 QR')
    .addItem('1. Initialiser le système', 'initialiser')
    .addItem('2. Ouvrir la page des QR codes à imprimer', 'afficherLienQR')
    .addItem('3. Liens des tableaux de bord des sites', 'afficherLiensSites')
    .addSeparator()
    .addItem('4. Envoyer un rapport mensuel maintenant (test)', 'envoyerRapportManuel')
    .addItem('5. Activer l\'envoi automatique du rapport le 5 du mois', 'activerRapportAuto')
    .addToUi();
}

function initialiser() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  PropertiesService.getScriptProperties().setProperty('SS_ID', ss.getId());

  const cfg = feuille_(ss, ONGLET.CONFIG, ['Paramètre', 'Valeur', 'Explication']);
  const existants = cfg.getLastRow() > 1
    ? cfg.getRange(2, 1, cfg.getLastRow() - 1, 1).getValues().map(r => String(r[0]).trim()) : [];
  const defauts = [
    ['URL_APPLICATION', '', "Adresse de l'application web (se termine par /exec) : collez ici le lien qui fonctionne"],
    ['NOM_ENTREPRISE', 'Eclat 2000', 'Affiché en haut des pages'],
    ['EMAIL_MALFACON', 'c.latour@eclat2000.com', 'Par défaut seulement : utilisé si le site n\'a pas de responsable Eclat dans l\'onglet « Emails sites »'],
    ['EMAIL_SITE_DEFAUT', 'vitres@eclat2000.com', "Par défaut seulement : utilisé si le site n'a pas d'email dans l'onglet « Emails sites »"],
    ['CODE_ADMIN', String(Math.floor(100000 + Math.random() * 900000)), "Code d'accès à la page d'impression des QR codes"],
    ['NB_PASSAGES_AFFICHES', 10, 'Nombre de derniers passages affichés au contrôleur'],
    ['LOGO', '', 'Facultatif : lien Google Drive d\'un autre logo (vide = logo L\'Éclat 2000 intégré)'],
    ['COULEUR_PRINCIPALE', '#1B2B4F', 'Bleu marine du logo'],
    ['COULEUR_SECONDAIRE', '#EE7B3A', 'Orange du logo (boutons de validation)'],
    ['DOSSIER_PHOTOS_ID', '', 'Rempli automatiquement (dossier Google Drive des photos)']
  ];
  const manquants = defauts.filter(d => existants.indexOf(d[0]) === -1);
  if (manquants.length) {
    cfg.getRange(cfg.getLastRow() + 1, 1, manquants.length, 3).setValues(manquants);
    cfg.setColumnWidth(1, 200).setColumnWidth(2, 260).setColumnWidth(3, 520);
  }

  const zones = feuille_(ss, ONGLET.ZONES, ZONE_ENTETES);
  migrerZones_(ss, zones);
  if (zones.getLastRow() < 2) {
    zones.getRange(2, 1, 3, 11).setValues([
      ['Z01', "Hall d'entrée", 'Site test', '', '', 'OUI', 'OUI', 'OUI', 'NON', 'OUI', 'NON'],
      ['Z02', 'Sanitaires RDC', 'Site test', '', '', 'OUI', 'OUI', 'OUI', 'NON', 'OUI', 'NON'],
      ['Z03', 'Escaliers', 'Site test', '', '', 'OUI', 'OUI', 'OUI', 'NON', 'OUI', 'NON']
    ]);
  }

  const agents = feuille_(ss, ONGLET.AGENTS, ["Nom de l'agent", 'Code personnel', 'Actif (OUI/NON)', 'Site(s) autorisé(s) (vide ou TOUS = tous)']);
  if (!String(agents.getRange('D1').getValue()).trim()) {
    agents.getRange('D1').setValue('Site(s) autorisé(s) (vide ou TOUS = tous)')
      .setFontWeight('bold').setBackground('#1B2B4F').setFontColor('#ffffff');
  }
  agents.setColumnWidth(4, 320);
  agents.getRange('B:B').setNumberFormat('@'); // garde les 0 en début de code
  if (agents.getLastRow() < 2) {
    agents.getRange(2, 1, 1, 3).setValues([['Agent Test', '1234', 'OUI']]);
  }

  const passSh = feuille_(ss, ONGLET.PASSAGES, ['Horodatage', 'Zone ID', 'Zone', 'Site', 'Agent', 'Commentaire', 'Photos', 'Type']);
  if (!String(passSh.getRange('H1').getValue()).trim()) {
    passSh.getRange('H1').setValue('Type').setFontWeight('bold').setBackground('#1B2B4F').setFontColor('#ffffff');
  }
  const liaisonSh = feuille_(ss, ONGLET.LIAISON,
    ['Horodatage', 'Zone ID', 'Zone', 'Site', 'Type', 'Auteur', 'Description', 'Photos', 'Envoyé à', 'Statut mail',
     'Correction', 'Corrigée le', 'Corrigée par', 'Commentaire correction', 'Photos après correction']);
  // Ajoute les colonnes de correction si l'onglet existait déjà
  ['Correction', 'Corrigée le', 'Corrigée par', 'Commentaire correction', 'Photos après correction'].forEach((t, i) => {
    const c = liaisonSh.getRange(1, 11 + i);
    if (!String(c.getValue()).trim()) c.setValue(t).setFontWeight('bold').setBackground('#1B2B4F').setFontColor('#ffffff');
  });
  liaisonSh.getRange('L:L').setNumberFormat('dd/MM/yyyy HH:mm:ss');
  [ONGLET.PASSAGES, ONGLET.LIAISON].forEach(n => ss.getSheetByName(n).getRange('A:A').setNumberFormat('dd/MM/yyyy HH:mm:ss'));

  // Responsables Eclat 2000 (liste) + Emails par site
  const resp = feuille_(ss, ONGLET.RESPONSABLES, ['Nom du responsable Eclat 2000', 'Email']);
  if (resp.getLastRow() < 2) {
    resp.getRange(2, 1, 2, 2).setValues([
      ['Christine Latour', 'c.latour@eclat2000.com'],
      ['Tom Caillard', 'vitres@eclat2000.com']
    ]);
  }
  resp.setColumnWidth(1, 260).setColumnWidth(2, 280);

  colonnesHorsLigne_(true);
  synchroSites_(ss);
  validations_(ss);

  // Dossier Drive des photos
  const conf = config_(true);
  let dossierOk = false;
  if (conf.DOSSIER_PHOTOS_ID) {
    try { DriveApp.getFolderById(conf.DOSSIER_PHOTOS_ID); dossierOk = true; } catch (e) {}
  }
  if (!dossierOk) {
    const f = DriveApp.createFolder('Eclat 2000 - Photos pointages QR');
    setConfig_('DOSSIER_PHOTOS_ID', f.getId());
  }

  SpreadsheetApp.getUi().alert(
    'Système initialisé ✅\n\n' +
    '• Onglet "Zones" : ajoutez vos zones (une ligne = un QR code)\n' +
    '• Onglet "Agents" : un nom + un code personnel par agent\n' +
    '• Onglet "Config" : emails et code admin\n' +
    '• Onglet "Accès tableaux de bord" : une ligne par personne, cochez ses sites\n' +
    '• Onglet "Responsables Eclat" : vos responsables de secteur et leur mail\n\n' +
    'Étape suivante : Déployer > Nouveau déploiement > Application Web.');
}

function urlApp_() {
  const u = String(config_().URL_APPLICATION || '').trim();
  return u ? u.split('?')[0] : ScriptApp.getService().getUrl();
}

/* ---------- Onglet Zones : une ligne = une zone avec ses destinataires et ses options ---------- */
const ZONE_ENTETES = ['ID zone', 'Nom de la zone', 'Site', 'Responsable Eclat 2000 (menu déroulant)',
  'Email du responsable du site (client)', 'Active (OUI/NON)', 'Cahier de liaison / malfaçons (OUI/NON)',
  'Incivilités agents (OUI/NON)', 'Rapport mensuel le 5 (OUI/NON)', 'Photo au pointage (OUI/NON)',
  'Pointage début / fin de service (OUI/NON)'];

/** Convertit l'ancien onglet Zones (+ onglet Emails sites) vers la nouvelle structure à 9 colonnes. */
function migrerZones_(ss, zones) {
  const entete = zones.getRange(1, 1, 1, 9).getDisplayValues()[0];
  const ancien = /^active/i.test(String(entete[4]).trim());
  if (ancien && zones.getLastRow() > 1) {
    const lignes = zones.getRange(2, 1, zones.getLastRow() - 1, 6).getValues().filter(r => String(r[0]).trim());
    const em = ss.getSheetByName(ONGLET.EMAILS_SITES);
    const parSite = {};
    if (em && em.getLastRow() > 1) {
      em.getRange(2, 1, em.getLastRow() - 1, 5).getDisplayValues().forEach(r => {
        if (String(r[0]).trim()) parSite[String(r[0]).trim().toUpperCase()] = r;
      });
    }
    const nouvelles = lignes.map(r => {
      const e = parSite[String(r[2]).trim().toUpperCase()] || ['', '', '', '', ''];
      return [r[0], r[1], r[2],
        String(r[5]).trim() || String(e[1]).trim(),          // responsable Eclat
        String(r[3]).trim() || String(e[2]).trim(),          // email responsable du site
        String(r[4]).trim() || 'OUI',                        // active
        String(e[3]).trim() || 'OUI', String(e[4]).trim() || 'OUI', 'NON'];
    });
    zones.getRange(1, 1, zones.getMaxRows(), 9).clearDataValidations();
    zones.getRange(2, 1, zones.getLastRow() - 1, Math.max(zones.getLastColumn(), 9)).clearContent();
    if (nouvelles.length) zones.getRange(2, 1, nouvelles.length, 9).setValues(nouvelles);
    if (em) { em.setName('Ancien - Emails sites'); em.hideSheet(); }
  }
  zones.getRange(1, 1, 1, ZONE_ENTETES.length).setValues([ZONE_ENTETES])
    .setFontWeight('bold').setBackground('#1B2B4F').setFontColor('#ffffff').setWrap(true);
  [70, 200, 180, 230, 260, 110, 170, 150, 150, 150, 170].forEach((w, i) => zones.setColumnWidth(i + 1, w));
}

/** Menus déroulants de l'onglet Zones. */
function validations_(ss) {
  const resp = ss.getSheetByName(ONGLET.RESPONSABLES);
  const zones = ss.getSheetByName(ONGLET.ZONES);
  if (!zones) return;
  if (resp) {
    zones.getRange('D2:D1000').setDataValidation(SpreadsheetApp.newDataValidation()
      .requireValueInRange(resp.getRange('A2:A100'), true).setAllowInvalid(true)
      .setHelpText("Choisissez un responsable de l'onglet « Responsables Eclat » (ou tapez une adresse mail).").build());
  }
  zones.getRange('F2:K1000').setDataValidation(SpreadsheetApp.newDataValidation()
    .requireValueInList(['OUI', 'NON'], true).setAllowInvalid(true).build());
}

/** Quand on tape un nouveau site dans Zones, il est ajouté dans Sites (avec un code). */
function onEdit(e) {
  try {
    const sh = e.range.getSheet();
    if (e.range.getRow() < 2) return;
    if (sh.getName() === ONGLET.ZONES) {
      zonesModifiees_(sh, e.range);
    } else if (sh.getName() === ONGLET.SITES && e.range.getColumn() <= 2) {
      completerCodes_(sh);
    }
  } catch (err) {}
}

/* ---------- Automatismes de l'onglet Zones ---------- */
const COLS_SITE = [4, 5, 7, 8, 9, 10, 11];   // D, E, G à K : identiques pour toutes les zones d'un même site
const DEFAUTS_ZONE = { 6: 'OUI', 7: 'OUI', 8: 'OUI', 9: 'NON', 10: 'OUI', 11: 'NON' };

function zonesModifiees_(sh, plage) {
  const last = sh.getLastRow();
  if (last < 2) return;
  const data = sh.getRange(2, 1, last - 1, 11).getValues();
  const r1 = plage.getRow(), r2 = plage.getLastRow(), c1 = plage.getColumn(), c2 = plage.getLastColumn();
  const cle = v => String(v || '').trim().toUpperCase();
  let modifie = false;
  const nouveauxSites = {};

  // 1. Option changée sur une zone -> recopiée sur toutes les zones du même site
  const colsEditees = COLS_SITE.filter(c => c >= c1 && c <= c2);
  if (colsEditees.length) {
    for (let r = r1; r <= r2 && r <= last; r++) {
      const ligne = data[r - 2], site = cle(ligne[2]);
      if (!site) continue;
      data.forEach((autre, i) => {
        if (i !== r - 2 && cle(autre[2]) === site) {
          colsEditees.forEach(c => { if (autre[c - 1] !== ligne[c - 1]) { autre[c - 1] = ligne[c - 1]; modifie = true; } });
        }
      });
    }
  }

  // 2. Nouvelle zone (ID ou site saisi) -> reprend les réglages de son site, ou les valeurs par défaut
  if (c1 <= 3) {
    for (let r = r1; r <= r2 && r <= last; r++) {
      const ligne = data[r - 2], site = cle(ligne[2]);
      if (!String(ligne[0]).trim() || !site) continue;
      const modele = data.find((autre, i) => i !== r - 2 && cle(autre[2]) === site && String(autre[0]).trim());
      if (!modele) nouveauxSites[site] = true;
      COLS_SITE.concat([6]).forEach(c => {
        if (String(ligne[c - 1]).trim() === '') {
          const v = modele && c !== 6 ? modele[c - 1] : (DEFAUTS_ZONE[c] || '');
          if (v !== '') { ligne[c - 1] = v; modifie = true; }
        }
      });
    }
  }

  if (modifie) sh.getRange(2, 4, data.length, 8).setValues(data.map(l => l.slice(3, 11)));
  if (c1 <= 3) {
    if (Object.keys(nouveauxSites).length) agentsPourNouveauxSites_(sh.getParent(), data, nouveauxSites);
    synchroSites_(sh.getParent());
  }
}

/** Crée un agent (code à 4 chiffres) pour chaque site qui n'a encore aucun agent dédié. */
function agentsPourNouveauxSites_(ss, dataZones, nouveauxSites) {
  const ag = ss.getSheetByName(ONGLET.AGENTS);
  if (!ag) return;
  const lignes = ag.getLastRow() > 1 ? ag.getRange(2, 1, ag.getLastRow() - 1, 4).getDisplayValues() : [];
  const codes = {};
  const sitesCouverts = {};
  lignes.forEach(l => {
    if (String(l[1]).trim()) codes[String(l[1]).trim()] = true;
    String(l[3]).split(/[;,]/).forEach(x => { if (x.trim()) sitesCouverts[x.trim().toUpperCase()] = true; });
  });
  const vus = {};
  const nouveaux = [];
  dataZones.forEach(z => {
    const site = String(z[2] || '').trim(), k = site.toUpperCase();
    if (!site || !String(z[0]).trim() || !nouveauxSites[k] || sitesCouverts[k] || vus[k]) return;
    vus[k] = true;
    let code;
    do { code = String(1000 + Math.floor(Math.random() * 9000)); } while (codes[code] || /^(\d)\1{3}$/.test(code) || '0123456789'.indexOf(code) > -1);
    codes[code] = true;
    nouveaux.push(['Agent ' + site, code, 'OUI', site]);
  });
  if (nouveaux.length) {
    const debut = ag.getLastRow() + 1;
    ag.getRange(debut, 2, nouveaux.length, 1).setNumberFormat('@');
    ag.getRange(debut, 1, nouveaux.length, 4).setValues(nouveaux);
  }
}

/** Met un code d'accès sur chaque ligne de l'onglet Accès qui a un nom mais pas de code. */
function completerCodes_(sh) {
  if (sh.getLastRow() < 2) return;
  const plage = sh.getRange(2, 1, sh.getLastRow() - 1, 2);
  const vals = plage.getDisplayValues();
  const pris = {};
  vals.forEach(r => { if (r[1]) pris[r[1].trim()] = true; });
  let modifie = false;
  vals.forEach(r => {
    if (String(r[0]).trim() && !String(r[1]).trim()) {
      let c; do { c = codeAleatoire_(8); } while (pris[c]);
      pris[c] = true; r[1] = c; modifie = true;
    }
  });
  if (modifie) sh.getRange(2, 2, vals.length, 1).setValues(vals.map(r => [r[1]]));
}

/**
 * Couleur automatique par site (pastel) sur les onglets Passages, Cahier de liaison et Zones.
 */
const PALETTE_SITES = ['#dbeafe', '#fde2cc', '#dcfce7', '#f3e8ff', '#fef9c3', '#fce7f3', '#ccfbf1', '#e5e7eb', '#ffedd5', '#e0e7ff'];

function couleursSites_(ss) {
  const vus = {};
  const sites = zones_().map(z => z.site).filter(x => { const k = x.toUpperCase(); if (!x || vus[k]) return false; vus[k] = true; return true; });
  if (!sites.length) return;
  const cibles = [
    [ONGLET.PASSAGES, 'D', 12],
    [ONGLET.LIAISON, 'D', 18],
    [ONGLET.ZONES, 'C', 11]
  ];
  cibles.forEach(c => {
    const sh = ss.getSheetByName(c[0]);
    if (!sh) return;
    const plage = sh.getRange(2, 1, Math.max(sh.getMaxRows() - 1, 1), c[2]);
    const regles = sites.map((site, i) => SpreadsheetApp.newConditionalFormatRule()
      .whenFormulaSatisfied('=UPPER(TRIM($' + c[1] + '2))=UPPER("' + site.replace(/"/g, '""') + '")')
      .setBackground(PALETTE_SITES[i % PALETTE_SITES.length])
      .setRanges([plage]).build());
    sh.setConditionalFormatRules(regles);
  });
}

/*
 * Onglet « Accès tableaux de bord » :
 *   A = Pour qui ?   B = Code d'accès (automatique)   C = TOUS les sites (case)
 *   D, E, F… = une colonne par site (case à cocher), créée automatiquement depuis l'onglet Zones
 */
const ACCES_FIXES = ['Pour qui ? (nom de la personne)', "Code d'accès (automatique)", 'TOUS les sites'];
const ACCES_LIGNES = 200;

function synchroSites_(ss) {
  couleursSites_(ss);
  const sh = feuille_(ss, ONGLET.SITES, ACCES_FIXES);
  migrerAcces_(ss, sh);
  sh.getRange('B:B').setNumberFormat('@');
  // une colonne par site
  const entete = sh.getRange(1, 1, 1, Math.max(sh.getLastColumn(), 3)).getDisplayValues()[0];
  const presents = entete.slice(3).map(x => String(x).trim().toUpperCase());
  const vus = {};
  const nouveaux = zones_().map(z => z.site).filter(x => {
    const k = x.toUpperCase();
    if (!x || vus[k] || presents.indexOf(k) > -1) return false;
    vus[k] = true; return true;
  });
  if (nouveaux.length) {
    sh.getRange(1, entete.length + 1, 1, nouveaux.length).setValues([nouveaux]);
  }
  const nbCol = Math.max(sh.getLastColumn(), 3);
  sh.getRange(1, 1, 1, nbCol).setFontWeight('bold').setBackground('#1B2B4F').setFontColor('#ffffff').setWrap(true);
  sh.getRange(1, 3).setBackground('#EE7B3A');
  sh.getRange(2, 3, ACCES_LIGNES - 1, nbCol - 2).insertCheckboxes();
  sh.setFrozenRows(1); sh.setFrozenColumns(2);
  sh.setColumnWidth(1, 260).setColumnWidth(2, 170).setColumnWidth(3, 110);
  for (let c = 4; c <= nbCol; c++) sh.setColumnWidth(c, 140);
  completerCodes_(sh);
}

/** Convertit l'ancien onglet « Sites » (noms tapés à la main) en cases à cocher. */
function migrerAcces_(ss, sh) {
  const ancien = ss.getSheetByName(ONGLET.ANCIEN_SITES);
  if (!ancien || sh.getLastRow() > 1) return;
  const lignes = ancien.getLastRow() > 1 ? ancien.getRange(2, 1, ancien.getLastRow() - 1, 3).getDisplayValues() : [];
  const sites = [];
  const vus = {};
  zones_().forEach(z => { const k = z.site.toUpperCase(); if (z.site && !vus[k]) { vus[k] = true; sites.push(z.site); } });
  lignes.forEach(r => String(r[0]).split(/[;,]/).forEach(x => {
    x = x.trim(); const k = x.toUpperCase();
    if (x && !/^(TOUS|TOUT|\*)$/i.test(x) && !vus[k]) { vus[k] = true; sites.push(x); }
  }));
  sh.getRange(1, 1, 1, 3 + sites.length).setValues([ACCES_FIXES.concat(sites)]);
  const out = lignes.filter(r => String(r[0]).trim() || String(r[1]).trim()).map(r => {
    const val = String(r[0]).trim();
    const tous = /^(TOUS|TOUT|\*)$/i.test(val);
    const choisis = val.split(/[;,]/).map(x => x.trim().toUpperCase());
    return [String(r[2]).trim() || val, String(r[1]).trim(), tous]
      .concat(sites.map(x => !tous && choisis.indexOf(x.toUpperCase()) > -1));
  });
  if (out.length) {
    sh.getRange(2, 2, out.length, 1).setNumberFormat('@');
    sh.getRange(2, 1, out.length, out[0].length).setValues(out);
  }
  ancien.setName('Ancien - Sites');
  ancien.hideSheet();
}

function codeAleatoire_(n) {
  const c = 'ABCDEFGHJKLMNPQRSTUVWXYZ23456789';
  let r = '';
  for (let i = 0; i < n; i++) r += c.charAt(Math.floor(Math.random() * c.length));
  return r;
}

function afficherLiensSites() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  synchroSites_(ss);
  const url = urlApp_();
  const ui = SpreadsheetApp.getUi();
  if (!url) { ui.alert("L'application n'est pas encore déployée."); return; }
  const sh = ss.getSheetByName(ONGLET.SITES);
  const nbCol = Math.max(sh.getLastColumn(), 3);
  const entete = sh.getRange(1, 1, 1, nbCol).getDisplayValues()[0];
  const lignes = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, nbCol).getValues().filter(r => String(r[0]).trim() && String(r[1]).trim()) : [];
  let html = '<div style="font-family:Arial;font-size:14px">';
  if (!lignes.length) html += "<p>Aucun accès. Dans l'onglet « Accès tableaux de bord », écrivez un nom en colonne A et cochez ses sites.</p>";
  lignes.forEach(r => {
    const sites = r[2] === true ? 'tous les sites' : entete.slice(3).filter((x, i) => r[3 + i] === true).join(', ') || '⚠️ aucun site coché';
    const lien = url + '?page=site&cle=' + encodeURIComponent(String(r[1]).trim());
    html += '<p style="margin:0 0 14px"><b>' + esc_(r[0]) + '</b> <span style="color:#666">– ' + esc_(sites) + '</span><br>' +
      '<a href="' + lien + '" target="_blank">Ouvrir le tableau de bord</a><br>' +
      '<input value="' + esc_(lien) + '" style="width:100%;font-size:12px" onclick="this.select()" readonly></p>';
  });
  html += "<p style=\"color:#666;font-size:12px\">Copiez le lien et envoyez-le à la personne. Pour couper un accès : décochez ses sites, ou effacez son code (un nouveau sera créé, l'ancien lien ne marchera plus).</p></div>";
  ui.showModalDialog(HtmlService.createHtmlOutput(html).setWidth(620).setHeight(540), 'Liens des tableaux de bord');
}

function afficherLienQR() {
  const url = urlApp_();
  const ui = SpreadsheetApp.getUi();
  if (!url) {
    ui.alert("L'application n'est pas encore déployée.\nFaites : Extensions > Apps Script > Déployer > Nouveau déploiement > Application Web.");
    return;
  }
  const lien = url + '?page=qr&cle=' + encodeURIComponent(config_().CODE_ADMIN);
  const html = HtmlService.createHtmlOutput(
    '<p style="font-family:Arial">Page des QR codes :</p>' +
    '<p><a href="' + lien + '" target="_blank" style="font-family:Arial;font-size:16px">Ouvrir la page des QR codes</a></p>' +
    '<p style="font-family:Arial;font-size:12px;color:#666">Lien des agents/contrôleurs (sans zone) : ' + url + '</p>'
  ).setWidth(460).setHeight(170);
  ui.showModalDialog(html, 'QR codes');
}

/* =========================================================
 *  APPLICATION WEB
 * ========================================================= */
function doGet(e) {
  const p = (e && e.parameter) || {};
  const conf = config_();

  if (p.page === 'qr') {
    if (String(p.cle || '') !== String(conf.CODE_ADMIN)) {
      return HtmlService.createHtmlOutput('<h2 style="font-family:Arial">Accès refusé</h2>');
    }
    const t = HtmlService.createTemplateFromFile('QR');
    t.zonesJson = jsonSur_(zones_().filter(z => z.active));
    t.urlJson = jsonSur_(urlApp_());
    t.entrepriseJson = jsonSur_(conf.NOM_ENTREPRISE || 'Eclat 2000');
    t.themeJson = jsonSur_(theme_());
    return t.evaluate().setTitle('QR codes des zones')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1');
  }

  if (p.page === 'site') {
    const sites = sitesParCle_(p.cle);
    if (!sites) return HtmlService.createHtmlOutput('<h2 style="font-family:Arial">Accès refusé</h2><p style="font-family:Arial">Lien invalide ou expiré.</p>')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1');
    const t = HtmlService.createTemplateFromFile('Site');
    const site = sites.find(x => x.toUpperCase() === String(p.site || '').toUpperCase()) || sites[0];
    t.donneesJson = jsonSur_({ entreprise: conf.NOM_ENTREPRISE || 'Eclat 2000', site: site, sites: sites, cle: String(p.cle),
      bonjour: nomBonjour_(p.cle), theme: theme_() });
    return t.evaluate().setTitle('Tableau de bord – ' + (sites.length > 1 ? 'Tous mes sites' : site))
      .addMetaTag('viewport', 'width=device-width, initial-scale=1');
  }

  const zone = zone_(p.zone);
  const t = HtmlService.createTemplateFromFile('Index');
  t.donneesJson = jsonSur_({
    entreprise: conf.NOM_ENTREPRISE || 'Eclat 2000',
    zone: zone ? { id: zone.id, nom: zone.nom, site: zone.site } : null,
    options: zone ? optionsZone_(zone) : { malfacon: false, incivilite: false },
    maxPhotos: MAX_PHOTOS,
    theme: theme_()
  });
  return t.evaluate()
    .setTitle((zone ? zone.nom + ' – ' : '') + (conf.NOM_ENTREPRISE || 'Eclat 2000'))
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/* ---------- Fonctions appelées depuis le téléphone ---------- */

function verifierCode(code, zoneId) {
  controleTentatives_();
  const a = agentInfo_(code);
  if (!a) { echec_(); return { ok: false }; }
  const zone = zoneId ? zone_(zoneId) : null;
  if (zone && a.sites && a.sites.indexOf(zone.site.toUpperCase()) === -1) {
    return { ok: false, message: "Votre code n'est pas autorisé sur ce site." };
  }
  return { ok: true, nom: a.nom };
}

const TYPE_DEBUT = 'Début de service', TYPE_FIN = 'Fin de service', TYPE_PASSAGE = 'Passage';
const DUREE_MAX_SERVICE_H = 16;   // au-delà, un début sans fin n'est plus considéré comme « en cours »

function enregistrerPassage(d) {
  return enregistrerPassage_(d, null);
}

/** hl = null (pointage en direct) ou { date, controle, id } (pointage envoyé plus tard par l'appli hors ligne). */
function enregistrerPassage_(d, hl) {
  const zone = zoneOuErreur_(d && d.zoneId);
  const nom = agentOuErreur_(d.code, zone);
  const type = zone.debutFin && d.type === 'debut' ? TYPE_DEBUT : (zone.debutFin && d.type === 'fin' ? TYPE_FIN : TYPE_PASSAGE);
  const photos = verifierPhotos_(zone.photo ? d.photos : [], zone.photo && !(hl && d.sansPhoto));
  const maintenant = hl ? hl.date : new Date();
  const avant = type === TYPE_FIN ? etatService_(zone, nom, maintenant) : null;
  const res = sauverPhotos_(photos, zone, nom, maintenant, type === TYPE_PASSAGE ? 'PASSAGE' : (type === TYPE_DEBUT ? 'DEBUT' : 'FIN'));
  ss_().getSheetByName(ONGLET.PASSAGES).appendRow([
    maintenant, zone.id, zone.nom, zone.site, nom, nettoie_(d.commentaire, 500), res.liens.join('\n'), type
  ].concat(hl ? [new Date(), MODE_HORS_LIGNE, hl.controle, hl.id] : []));
  const r = { ok: true, horodatage: fmt_(maintenant), heure: Utilities.formatDate(maintenant, TZ, 'HH:mm'), nom: nom, type: type };
  if (avant && avant.enService) r.duree = dureeTexte_(maintenant - avant.debutDate);
  return r;
}

/** L'agent est-il en service sur ce site ? (dernier pointage début/fin de l'agent sur le site) */
function etatService_(zone, nom, ref) {
  ref = ref || new Date();
  const sh = ss_().getSheetByName(ONGLET.PASSAGES);
  const last = sh.getLastRow();
  if (last < 2) return { enService: false };
  const debut = Math.max(2, last - 1999);
  const site = zone.site.toUpperCase(), agent = String(nom).toUpperCase();
  // trié par date : les pointages envoyés plus tard (hors ligne) sont remis à leur place
  const vals = sh.getRange(debut, 1, last - debut + 1, 8).getValues()
    .filter(r => r[0] instanceof Date && r[0] <= ref).sort((a, b) => a[0] - b[0]);
  for (let i = vals.length - 1; i >= 0; i--) {
    const r = vals[i];
    if (String(r[3]).trim().toUpperCase() !== site || String(r[4]).trim().toUpperCase() !== agent) continue;
    if (r[7] === TYPE_FIN) return { enService: false };
    if (r[7] === TYPE_DEBUT) {
      const ok = (ref - r[0]) < DUREE_MAX_SERVICE_H * 3600000;
      return ok ? { enService: true, debutDate: r[0], debut: Utilities.formatDate(r[0], TZ, 'HH:mm'), zone: String(r[2]) } : { enService: false };
    }
  }
  return { enService: false };
}

function getEtatService(zoneId, code) {
  const zone = zoneOuErreur_(zoneId);
  const nom = agentOuErreur_(code, zone);
  const e = etatService_(zone, nom);
  delete e.debutDate;
  return e;
}

function dureeTexte_(ms) {
  const min = Math.max(0, Math.round(ms / 60000));
  return Math.floor(min / 60) + ' h ' + ('0' + (min % 60)).slice(-2);
}

/** Associe chaque début de service à la fin suivante du même agent (même site). */
function heuresPresence_(lignes) {
  const tri = lignes.filter(r => r[7] === TYPE_DEBUT || r[7] === TYPE_FIN).slice().sort((a, b) => a[0] - b[0]);
  const ouverts = {}, res = [];
  tri.forEach(r => {
    const k = String(r[4]).trim().toUpperCase();
    if (r[7] === TYPE_DEBUT) {
      if (ouverts[k]) res.push({ agent: ouverts[k][4], zone: ouverts[k][2], debut: ouverts[k][0], fin: null });
      ouverts[k] = r;
    } else {
      const d = ouverts[k];
      if (d && (r[0] - d[0]) < DUREE_MAX_SERVICE_H * 3600000) { res.push({ agent: r[4], zone: d[2], debut: d[0], fin: r[0] }); delete ouverts[k]; }
      else res.push({ agent: r[4], zone: r[2], debut: null, fin: r[0] });
    }
  });
  Object.keys(ouverts).forEach(k => res.push({ agent: ouverts[k][4], zone: ouverts[k][2], debut: ouverts[k][0], fin: null }));
  return res.sort((a, b) => (a.debut || a.fin) - (b.debut || b.fin));
}

/**
 * d.type = 'malfacon'  -> contrôleur/responsable, sans code, mail à EMAIL_MALFACON
 * d.type = 'incivilite' -> agent avec code, mail au responsable du site
 */
function envoyerSignalement(d) {
  return envoyerSignalement_(d, null);
}

function envoyerSignalement_(d, hl) {
  const zone = zoneOuErreur_(d && d.zoneId);
  const conf = config_();
  let auteur, type, dest;
  const opts = optionsZone_(zone);
  if (d.type === 'incivilite' && !opts.incivilite) throw new Error('Le signalement des incivilités est désactivé sur cette zone.');
  if (d.type !== 'incivilite' && !opts.malfacon) throw new Error('Le cahier de liaison est désactivé sur cette zone.');

  if (d.type === 'incivilite') {
    // Incivilité constatée par l'agent : responsable du site + responsable Eclat 2000
    auteur = agentOuErreur_(d.code, zone);
    type = 'Incivilité';
    const m = emailsZone_(zone);
    dest = adresses_([m.site, m.eclat]);
  } else {
    // Malfaçon constatée par le responsable du site : responsable Eclat 2000 uniquement
    auteur = nettoie_(d.nom, 80);
    if (!auteur) throw new Error('Merci d\'indiquer votre nom.');
    type = 'Malfaçon';
    dest = adresses_([emailsZone_(zone).eclat]);
  }
  if (!dest) throw new Error("Aucune adresse mail configurée (onglet Config).");

  const description = nettoie_(d.description, 2000);
  if (!description && type === 'Malfaçon') throw new Error('Merci de décrire le problème.');
  const photos = verifierPhotos_(d.photos, !(hl && d.sansPhoto));
  const maintenant = hl ? hl.date : new Date();
  const res = sauverPhotos_(photos, zone, auteur, maintenant, type === 'Malfaçon' ? 'MALFACON' : 'INCIVILITE');

  const sh = ss_().getSheetByName(ONGLET.LIAISON);
  sh.appendRow([maintenant, zone.id, zone.nom, zone.site, type, auteur, description, res.liens.join('\n'), dest, 'en cours',
    type === 'Malfaçon' ? 'À corriger' : ''].concat(hl ? ['', '', '', '', MODE_HORS_LIGNE, hl.controle, hl.id] : []));
  const ligne = sh.getLastRow();

  let statut = 'envoyé';
  try {
    envoyerMail_(dest, type, zone, auteur, description, maintenant, res.blobs);
  } catch (err) {
    statut = 'ERREUR : ' + err.message;
  }
  sh.getRange(ligne, 10).setValue(statut);
  if (statut !== 'envoyé' && !hl) throw new Error("Signalement enregistré mais le mail n'a pas pu partir. Prévenez votre responsable.");
  return { ok: true, horodatage: fmt_(maintenant) };
}

/** Identifiant d'une ligne du cahier de liaison (zone + horodatage), insensible au tri de la feuille. */
function idLiaison_(r) {
  return String(r[1]).trim().toUpperCase() + '_' + (r[0] instanceof Date ? r[0].getTime() : '');
}

function estACorriger_(r) {
  return r[4] === 'Malfaçon' && String(r[10] || '').trim().toUpperCase() !== 'CORRIGÉE' &&
    String(r[10] || '').trim().toUpperCase() !== 'CORRIGEE';
}

function itemLiaison_(r) {
  const corrige = r[4] === 'Malfaçon' && !estACorriger_(r);
  const consigne = r[4] === TYPE_CONSIGNE;
  return {
    id: idLiaison_(r), date: fmt_(r[0]), zone: String(r[2]), zoneId: String(r[1]), site: String(r[3]), type: String(r[4]), auteur: String(r[5]),
    description: String(r[6] || ''), photos: ids_(r[7]),
    statut: r[4] === 'Malfaçon' ? (corrige ? 'Corrigée' : 'À corriger') : (consigne ? statutConsigne_(r) : ''),
    corrigeLe: (corrige || consigne) ? fmt_(r[11]) : '', corrigePar: (corrige || consigne) ? String(r[12] || '') : '',
    commentaireCorr: corrige ? String(r[13] || '') : '', photosCorr: corrige ? ids_(r[14]) : []
  };
}

/* =========================================================
 *  CONSIGNES DU RESPONSABLE DU SITE
 *  Écrites depuis le tableau de bord, enregistrées dans l'onglet « Cahier de liaison »
 *  (Type = Consigne), affichées à l'agent quand il se connecte sur la zone.
 *  Colonne K : À lire / Lue / Permanente / Clôturée — L : date — M : par qui
 * ========================================================= */
const TYPE_CONSIGNE = 'Consigne';
const ZONE_TOUT_SITE = 'TOUT';
const ST_A_LIRE = 'À lire', ST_LUE = 'Lue', ST_PERM = 'Permanente', ST_CLOT = 'Clôturée';

function statutConsigne_(r) { return String(r[10] || '').trim(); }

function consigneActive_(r) {
  const s = statutConsigne_(r);
  return r[4] === TYPE_CONSIGNE && (s === ST_A_LIRE || s === ST_PERM);
}

/** Retrouve une ligne du cahier de liaison par son identifiant. */
function ligneLiaison_(id) {
  const sh = ss_().getSheetByName(ONGLET.LIAISON);
  const last = sh.getLastRow();
  if (last < 2) throw new Error('Consigne introuvable.');
  const vals = sh.getRange(2, 1, last - 1, Math.max(sh.getLastColumn(), 15)).getValues();
  const i = vals.findIndex(r => idLiaison_(r) === String(id));
  if (i === -1) throw new Error('Consigne introuvable (elle a peut-être été supprimée).');
  return { sh: sh, ligne: i + 2, r: vals[i] };
}

/** Le responsable écrit une consigne depuis son tableau de bord. d = { site, zoneId ('' = tout le site), texte, permanente } */
function ajouterConsigne(cle, d) {
  d = d || {};
  const site = siteOuErreur_(cle, d.site);
  if (!optionsSite_(site).malfacon) throw new Error('Le cahier de liaison est désactivé sur ce site.');
  const texte = nettoie_(d.texte, 2000);
  if (!texte) throw new Error('Écrivez la consigne.');
  let zoneId = ZONE_TOUT_SITE, zoneNom = 'Tout le site';
  if (d.zoneId) {
    const z = zone_(d.zoneId);
    if (!z || z.site.toUpperCase() !== site.toUpperCase()) throw new Error('Zone inconnue pour ce site.');
    zoneId = z.id; zoneNom = z.nom;
  }
  const auteur = nomBonjour_(cle) || 'Responsable du site';
  const maintenant = new Date();
  ss_().getSheetByName(ONGLET.LIAISON).appendRow([maintenant, zoneId, zoneNom, site, TYPE_CONSIGNE, auteur, texte,
    '', '', '', d.permanente ? ST_PERM : ST_A_LIRE]);
  return { ok: true, horodatage: fmt_(maintenant) };
}

/** Le responsable clôture une consigne (elle n'est plus affichée aux agents). */
function cloturerConsigne(cle, siteDemande, id) {
  const site = siteOuErreur_(cle, siteDemande);
  const x = ligneLiaison_(id);
  if (x.r[4] !== TYPE_CONSIGNE || String(x.r[3]).trim().toUpperCase() !== site.toUpperCase()) throw new Error('Consigne introuvable pour ce site.');
  if (!consigneActive_(x.r)) throw new Error('Cette consigne est déjà terminée.');
  x.sh.getRange(x.ligne, 11, 1, 3).setValues([[ST_CLOT, new Date(), nomBonjour_(cle) || 'Responsable du site']]);
  return { ok: true };
}

/** Consignes en cours pour la zone (et pour tout le site) – agent connecté. */
function getConsignesZone(zoneId, code) {
  const zone = zoneOuErreur_(zoneId);
  agentOuErreur_(code, zone);
  if (!zone.malfacon) return [];
  const sh = ss_().getSheetByName(ONGLET.LIAISON);
  const last = sh ? sh.getLastRow() : 0;
  if (last < 2) return [];
  const debut = Math.max(2, last - 1999);
  const vals = sh.getRange(debut, 1, last - debut + 1, Math.max(sh.getLastColumn(), 15)).getValues();
  const id = zone.id.toUpperCase(), site = zone.site.toUpperCase();
  return vals.filter(r => {
    const z = String(r[1]).trim().toUpperCase();
    return consigneActive_(r) && String(r[3]).trim().toUpperCase() === site && (z === id || z === ZONE_TOUT_SITE);
  }).reverse().slice(0, 20).map(itemLiaison_);
}

/** L'agent confirme avoir lu une consigne « à lire une fois ». */
function marquerConsigneLue(d, hl) {
  const zone = zoneOuErreur_(d && d.zoneId);
  const nom = agentOuErreur_(d.code, zone);
  const x = ligneLiaison_(d.id);
  const z = String(x.r[1]).trim().toUpperCase();
  if (x.r[4] !== TYPE_CONSIGNE || String(x.r[3]).trim().toUpperCase() !== zone.site.toUpperCase() ||
      (z !== zone.id.toUpperCase() && z !== ZONE_TOUT_SITE)) throw new Error('Cette consigne ne concerne pas cette zone.');
  if (statutConsigne_(x.r) === ST_A_LIRE) {
    x.sh.getRange(x.ligne, 11, 1, 3).setValues([[ST_LUE, hl ? hl.date : new Date(), nom]]);
  }
  return { ok: true };
}

/** Malfaçons encore à corriger sur une zone (agent connecté). */
function getMalfaconsACorriger(zoneId, code) {
  const zone = zoneOuErreur_(zoneId);
  agentOuErreur_(code, zone);
  if (!zone.malfacon) return [];
  return derniersLignes_(ONGLET.LIAISON, zone.id, 50, estACorriger_).map(itemLiaison_);
}

/** Malfaçons déjà signalées et non corrigées sur une zone (visible par tous, sans code). */
function getMalfaconsOuvertes(zoneId) {
  const zone = zoneOuErreur_(zoneId);
  if (!zone.malfacon) return [];
  return derniersLignes_(ONGLET.LIAISON, zone.id, 20, estACorriger_).map(itemLiaison_);
}

/** L'agent déclare une malfaçon corrigée (photo obligatoire). */
function corrigerMalfacon(d) {
  return corrigerMalfacon_(d, null);
}

function corrigerMalfacon_(d, hl) {
  const zone = zoneOuErreur_(d && d.zoneId);
  const nom = agentOuErreur_(d.code, zone);
  const photos = verifierPhotos_(d.photos, !(hl && d.sansPhoto));
  const sh = ss_().getSheetByName(ONGLET.LIAISON);
  const last = sh.getLastRow();
  if (last < 2) throw new Error('Malfaçon introuvable.');
  const vals = sh.getRange(2, 1, last - 1, Math.max(sh.getLastColumn(), 15)).getValues();
  let i = vals.findIndex(r => idLiaison_(r) === String(d.id));
  if (i === -1) throw new Error('Malfaçon introuvable (elle a peut-être été supprimée).');
  const r = vals[i];
  if (String(r[1]).trim().toUpperCase() !== zone.id.toUpperCase()) throw new Error('Cette malfaçon ne concerne pas cette zone.');
  if (!estACorriger_(r)) {
    if (hl) return { ok: true, dejaCorrigee: true };   // corrigée entre-temps par quelqu'un d'autre
    throw new Error('Cette malfaçon est déjà marquée comme corrigée.');
  }

  const maintenant = hl ? hl.date : new Date();
  const res = sauverPhotos_(photos, zone, nom, maintenant, 'CORRECTION');
  const commentaire = nettoie_(d.commentaire, 1000);
  sh.getRange(i + 2, 11, 1, 5).setValues([['Corrigée', maintenant, nom, commentaire, res.liens.join('\n')]]);

  // Mail de confirmation : responsable Eclat + responsable du site
  const m = emailsZone_(zone);
  const avant = ids_(r[7]).map(id => { try { return DriveApp.getFileById(id).getBlob(); } catch (e) { return null; } }).filter(Boolean);
  try {
    mailHtml_(adresses_([m.eclat, m.site]),
      'Malfaçon corrigée – ' + zone.nom + (zone.site ? ' (' + zone.site + ')' : ''),
      '✅ Malfaçon corrigée – ' + zone.nom, '#1e8e4e',
      [['Site', zone.site || '-'], ['Zone', zone.nom + ' (' + zone.id + ')'],
       ['Signalée le', fmt_(r[0]) + ' par ' + r[5]], ['Problème signalé', String(r[6] || '(photo uniquement)')],
       ['Corrigée le', fmt_(maintenant) + ' par ' + nom], ['Commentaire', commentaire || '-']],
      [['Photos du problème', avant], ['Photos après correction', res.blobs]]);
  } catch (err) { /* la correction reste enregistrée même si le mail échoue */ }
  return { ok: true, horodatage: fmt_(maintenant) };
}

/** Derniers passages + cahier de liaison. Sans code : seules les malfaçons sont visibles. */
function getDerniers(zoneId, code) {
  const zone = zoneOuErreur_(zoneId);
  const estAgent = code ? !!agentParCode_(code, zone) : false;
  const n = Number(config_().NB_PASSAGES_AFFICHES) || 10;

  const passages = derniersLignes_(ONGLET.PASSAGES, zone.id, n, null).map(r => ({
    date: fmt_(r[0]), agent: String(r[4]), commentaire: String(r[5] || ''), photos: ids_(r[6]), type: String(r[7] || TYPE_PASSAGE)
  }));
  const opts = optionsZone_(zone);
  const liaison = derniersLignes_(ONGLET.LIAISON, zone.id, 5,
    r => (r[4] === 'Malfaçon' && opts.malfacon) || (r[4] === 'Incivilité' && opts.incivilite && estAgent) ||
      (r[4] === TYPE_CONSIGNE && opts.malfacon && estAgent)).map(itemLiaison_);
  return { passages: passages, liaison: liaison };
}

function getPhoto(id) {
  if (!/^[\w-]{20,}$/.test(String(id))) throw new Error('Photo inconnue');
  const f = DriveApp.getFileById(id);
  if (!dansDossier_(f, config_().DOSSIER_PHOTOS_ID)) throw new Error('Photo non autorisée');
  return 'data:' + f.getMimeType() + ';base64,' + Utilities.base64Encode(f.getBlob().getBytes());
}

/* ---------- Tableau de bord du site ---------- */

/**
 * Colonne A de l'onglet Sites :
 *  - un nom de site            -> accès à ce site
 *  - plusieurs sites séparés par ; -> accès à ces sites
 *  - TOUS                      -> accès à tous les sites (présents et futurs)
 * Renvoie la liste des sites autorisés (noms tels qu'écrits dans Zones), ou null.
 */
function sitesParCle_(cle) {
  const c = String(cle || '').trim();
  if (c.length < 4) return null;
  const sh = ss_().getSheetByName(ONGLET.SITES);
  if (!sh || sh.getLastRow() < 2) return null;
  const nbCol = Math.max(sh.getLastColumn(), 3);
  const entete = sh.getRange(1, 1, 1, nbCol).getDisplayValues()[0];
  const r = sh.getRange(2, 1, sh.getLastRow() - 1, nbCol).getValues()
    .find(l => String(l[0]).trim() && String(l[1]).trim() === c);
  if (!r) return null;
  const tous = {};
  zones_().forEach(z => { if (z.site) tous[z.site.toUpperCase()] = z.site; });
  let liste;
  if (r[2] === true) liste = Object.keys(tous).map(k => tous[k]);
  else liste = entete.slice(3).map((site, i) => r[3 + i] === true ? (tous[String(site).trim().toUpperCase()] || String(site).trim()) : null)
    .filter(Boolean);
  liste.sort((a, b) => a.localeCompare(b, 'fr'));
  return liste.length ? liste : null;
}

/** Nom pour le « Bonjour » : partie de la colonne A avant le tiret (ex. « Hervé Piau – Responsable » → « Hervé Piau »). */
function nomBonjour_(cle) {
  const c = String(cle || '').trim();
  const sh = ss_().getSheetByName(ONGLET.SITES);
  if (!c || !sh || sh.getLastRow() < 2) return '';
  const r = sh.getRange(2, 1, sh.getLastRow() - 1, 2).getDisplayValues().find(l => String(l[1]).trim() === c);
  return r ? String(r[0]).split(/\s[–—-]\s/)[0].trim() : '';
}

function siteOuErreur_(cle, site) {
  controleTentatives_();
  const liste = sitesParCle_(cle);
  if (!liste) { echec_(); throw new Error('Accès refusé.'); }
  if (!site) return liste[0];
  const ok = liste.find(x => x.toUpperCase() === String(site).trim().toUpperCase());
  if (!ok) throw new Error('Accès refusé à ce site.');
  return ok;
}

function lignesSite_(nomOnglet, site) {
  const sh = ss_().getSheetByName(nomOnglet);
  if (!sh || sh.getLastRow() < 2) return [];
  const cle = site.toUpperCase();
  const zonesSite = {};
  zones_().forEach(z => { if (z.site.toUpperCase() === cle) zonesSite[z.id.toUpperCase()] = true; });
  return sh.getRange(2, 1, sh.getLastRow() - 1, sh.getLastColumn()).getValues()
    .filter(r => r[0] instanceof Date &&
      (String(r[3]).trim().toUpperCase() === cle || zonesSite[String(r[1]).trim().toUpperCase()]))
    .sort((a, b) => a[0] - b[0]);   // ordre chronologique, même pour les pointages reçus plus tard
}

/** Zones du site avec leur dernier passage. */
function getTableauSite(cle, siteDemande) {
  const site = siteOuErreur_(cle, siteDemande);
  const zones = zones_().filter(z => z.active && z.site.toUpperCase() === site.toUpperCase());
  const derniers = {};
  const lignes = lignesSite_(ONGLET.PASSAGES, site);
  for (let i = lignes.length - 1; i >= 0; i--) {
    const id = String(lignes[i][1]).trim().toUpperCase();
    if (!derniers[id]) derniers[id] = { date: fmt_(lignes[i][0]), agent: String(lignes[i][4]), type: String(lignes[i][7] || TYPE_PASSAGE) };
  }
  return {
    site: site,
    options: optionsSite_(site),
    nbPassages: lignes.length,
    zones: zones.map(z => ({ id: z.id, nom: z.nom, dernier: derniers[z.id.toUpperCase()] || null }))
  };
}

/** Passages du site, du plus récent au plus ancien. f = { zoneId, date: 'yyyy-MM-dd', offset, limit } */
function getPassagesSite(cle, f) {
  f = f || {};
  const site = siteOuErreur_(cle, f.site);
  const zoneId = String(f.zoneId || '').toUpperCase();
  const date = String(f.date || '');
  const offset = Math.max(0, Number(f.offset) || 0);
  const limit = Math.min(50, Math.max(1, Number(f.limit) || 20));
  const lignes = lignesSite_(ONGLET.PASSAGES, site).reverse().filter(r =>
    (!zoneId || String(r[1]).trim().toUpperCase() === zoneId) &&
    (!date || Utilities.formatDate(r[0], TZ, 'yyyy-MM-dd') === date));
  return {
    total: lignes.length,
    items: lignes.slice(offset, offset + limit).map(r => ({
      date: fmt_(r[0]), zone: String(r[2]), zoneId: String(r[1]), agent: String(r[4]), type: String(r[7] || TYPE_PASSAGE),
      commentaire: String(r[5] || ''), photos: ids_(r[6]),
      horsLigne: r[9] === MODE_HORS_LIGNE, recuLe: r[8] instanceof Date ? fmt_(r[8]) : '',
      controle: r[9] === MODE_HORS_LIGNE && String(r[10] || '') !== 'OK' ? String(r[10] || '') : ''
    }))
  };
}

/** Cahier de liaison du site (malfaçons + incivilités + consignes). f = { zoneId, offset, limit, statut } */
function getLiaisonSite(cle, f) {
  f = f || {};
  const site = siteOuErreur_(cle, f.site);
  const zoneId = String(f.zoneId || '').toUpperCase();
  const offset = Math.max(0, Number(f.offset) || 0);
  const limit = Math.min(50, Math.max(1, Number(f.limit) || 20));
  const statut = String(f.statut || '');
  const lignes = lignesSite_(ONGLET.LIAISON, site).reverse()
    .filter(r => !zoneId || String(r[1]).trim().toUpperCase() === zoneId ||
      (r[4] === TYPE_CONSIGNE && String(r[1]).trim().toUpperCase() === ZONE_TOUT_SITE))
    .filter(r => !statut || (statut === 'acorriger' ? estACorriger_(r) : (statut === 'corrigee' ? (r[4] === 'Malfaçon' && !estACorriger_(r)) :
      (statut === 'consignes' ? consigneActive_(r) : (statut === 'toutesconsignes' ? r[4] === TYPE_CONSIGNE : true)))));
  return {
    total: lignes.length,
    items: lignes.slice(offset, offset + limit).map(itemLiaison_)
  };
}

/* =========================================================
 *  APPLI HORS LIGNE « Pointage Eclat » (hébergée sur GitHub Pages)
 *  L'appli garde les pointages dans le téléphone quand il n'y a pas de réseau
 *  et les envoie ici (doPost) dès que le réseau revient, avec l'heure réelle du pointage.
 * ========================================================= */
const MODE_HORS_LIGNE = 'Hors ligne';
const ECART_HORLOGE_MAX_MIN = 5;   // au-delà, l'heure du téléphone est corrigée et signalée

/** Ajoute les colonnes « Reçu le / Mode / Contrôle heure / ID envoi » aux onglets Passages et Cahier de liaison. */
function colonnesHorsLigne_(forcer) {
  const props = PropertiesService.getScriptProperties();
  if (!forcer && props.getProperty('COLS_HL') === '2') return;
  const ss = ss_();
  const cibles = [[ONGLET.PASSAGES, 9, ['Reçu le (hors ligne)', 'Mode', 'Contrôle heure', 'ID envoi']],
                  [ONGLET.LIAISON, 16, ['Mode', 'Contrôle heure', 'ID envoi']]];
  cibles.forEach(c => {
    const sh = ss.getSheetByName(c[0]);
    if (!sh) return;
    c[2].forEach((t, i) => {
      const cell = sh.getRange(1, c[1] + i);
      if (!String(cell.getValue()).trim()) cell.setValue(t).setFontWeight('bold').setBackground('#1B2B4F').setFontColor('#ffffff');
    });
  });
  const p = ss.getSheetByName(ONGLET.PASSAGES);
  if (p) p.getRange('I:I').setNumberFormat('dd/MM/yyyy HH:mm:ss');
  props.setProperty('COLS_HL', '2');
}

function doPost(e) {
  let res;
  const lock = LockService.getScriptLock();
  let verrou = false;
  try {
    const req = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (req.action === 'connexion') res = apiConnexion_(req);
    else if (req.action === 'envoi') { lock.waitLock(25000); verrou = true; res = apiEnvoi_(req); }
    else if (req.action === 'photo') res = { ok: true, src: getPhoto(req.id) };
    else throw new Error('Action inconnue.');
  } catch (err) {
    res = { ok: false, erreur: String(err && err.message ? err.message : err).replace(/^Exception:\s*/, '') };
  } finally {
    if (verrou) { try { lock.releaseLock(); } catch (e2) {} }
  }
  return ContentService.createTextOutput(JSON.stringify(res)).setMimeType(ContentService.MimeType.JSON);
}

/** Connexion de l'agent + toutes les données dont l'appli a besoin pour travailler sans réseau. */
function apiConnexion_(req) {
  controleTentatives_();
  const a = agentInfo_(req.code);
  if (!a) { echec_(); throw new Error('Code agent incorrect.'); }
  const conf = config_();
  const zones = zones_().filter(z => z.active && (!a.sites || a.sites.indexOf(z.site.toUpperCase()) > -1));
  const sites = {}, zonesParId = {};
  zones.forEach(z => { sites[z.site.toUpperCase()] = z.site; zonesParId[z.id.toUpperCase()] = z; });

  // Consignes en cours et malfaçons à corriger de ces zones (une seule lecture du cahier de liaison)
  const consignes = [], malfacons = [];
  const sh = ss_().getSheetByName(ONGLET.LIAISON);
  const last = sh ? sh.getLastRow() : 0;
  if (last >= 2) {
    const debut = Math.max(2, last - 1999);
    sh.getRange(debut, 1, last - debut + 1, Math.max(sh.getLastColumn(), 15)).getValues()
      .filter(r => r[0] instanceof Date).sort((x, y) => y[0] - x[0]).forEach(r => {
        const zid = String(r[1]).trim().toUpperCase(), site = String(r[3]).trim().toUpperCase();
        const z = zonesParId[zid];
        if (consigneActive_(r) && sites[site] && (z || zid === ZONE_TOUT_SITE)) {
          if (zid === ZONE_TOUT_SITE || z.malfacon) consignes.push(itemLiaison_(r));
        } else if (estACorriger_(r) && z && z.malfacon) malfacons.push(itemLiaison_(r));
      });
  }

  // État de service (début sans fin) par site
  const services = {};
  Object.keys(sites).forEach(k => {
    const z = zones.find(x => x.site.toUpperCase() === k && x.debutFin);
    if (!z) return;
    const e = etatService_(z, a.nom);
    if (e.enService) services[k] = { debutTs: e.debutDate.getTime(), zone: e.zone };
  });

  return {
    ok: true, nom: a.nom, serveur: Date.now(),
    entreprise: conf.NOM_ENTREPRISE || 'Eclat 2000', theme: theme_(), maxPhotos: MAX_PHOTOS,
    zones: zones.map(z => ({ id: z.id, nom: z.nom, site: z.site, options: optionsZone_(z) })),
    consignes: consignes.slice(0, 100), malfacons: malfacons.slice(0, 100), services: services
  };
}

/** Contrôle l'heure envoyée par le téléphone. ts = heure du pointage, appareil = heure du téléphone au moment de l'envoi. */
function controleHeure_(ts, appareil) {
  const srv = Date.now();
  ts = Number(ts); appareil = Number(appareil);
  if (!ts || !appareil) return { date: new Date(), controle: '⚠️ heure du pointage inconnue (heure de réception utilisée)' };
  const ecart = srv - appareil;                         // > 0 : le téléphone retarde
  const notes = [];
  let date = new Date(ts);
  if (Math.abs(ecart) > ECART_HORLOGE_MAX_MIN * 60000) {
    date = new Date(ts + ecart);
    notes.push('⚠️ horloge du téléphone décalée de ' + Math.round(Math.abs(ecart) / 60000) + ' min (' +
      (ecart > 0 ? 'en retard' : 'en avance') + ') – heure du téléphone : ' + Utilities.formatDate(new Date(ts), TZ, 'dd/MM HH:mm') + ', corrigée');
  }
  if (ts > appareil + 60000) notes.push('⚠️ pointage daté après l\'envoi');
  if (srv - date.getTime() > 7 * 86400000) notes.push('⚠️ pointage de plus de 7 jours');
  if (date.getTime() > srv + 60000) date = new Date(srv);
  return { date: date, controle: notes.join(' · ') || 'OK' };
}

/** Un envoi déjà reçu ? (le téléphone peut renvoyer si la réponse s'est perdue) */
function dejaRecu_(id) {
  const ss = ss_();
  return [[ONGLET.PASSAGES, 'L:L'], [ONGLET.LIAISON, 'R:R']].some(c => {
    const sh = ss.getSheetByName(c[0]);
    return sh && !!sh.getRange(c[1]).createTextFinder(id).matchEntireCell(true).findNext();
  });
}

/** Reçoit UN pointage gardé dans le téléphone. req = { code, appareil, op: { id, type, ts, zoneId, ... } } */
function apiEnvoi_(req) {
  colonnesHorsLigne_();
  const op = req.op || {};
  const id = String(op.id || '');
  if (!/^[\w-]{8,64}$/.test(id)) throw new Error('Envoi invalide.');
  const types = ['passage', 'debut', 'fin', 'incivilite', 'correction', 'lue'];
  if (types.indexOf(op.type) === -1) throw new Error('Type de pointage inconnu.');
  if (['passage', 'debut', 'fin', 'incivilite'].indexOf(op.type) > -1 && dejaRecu_(id)) return { ok: true, doublon: true };
  const hc = controleHeure_(op.ts, req.appareil);
  if (op.sansPhoto) hc.controle = (hc.controle === 'OK' ? '' : hc.controle + ' · ') + '📷 photo non enregistrée (mémoire du téléphone pleine)';
  const hl = { date: hc.date, controle: hc.controle, id: id };
  const base = { zoneId: op.zoneId, code: req.code, sansPhoto: !!op.sansPhoto };
  if (op.type === 'incivilite') {
    envoyerSignalement_(Object.assign(base, { type: 'incivilite', description: op.description, photos: op.photos }), hl);
  } else if (op.type === 'correction') {
    corrigerMalfacon_(Object.assign(base, { id: op.malfaconId, commentaire: op.commentaire, photos: op.photos }), hl);
  } else if (op.type === 'lue') {
    marquerConsigneLue(Object.assign(base, { id: op.consigneId }), hl);
  } else {
    enregistrerPassage_(Object.assign(base, { type: op.type, commentaire: op.commentaire, photos: op.photos }), hl);
  }
  return { ok: true, controle: hc.controle, heure: fmt_(hc.date) };
}

/* =========================================================
 *  RAPPORT MENSUEL (le 5 de chaque mois, mois précédent)
 *  Zones concernées : colonne I « Rapport mensuel » = OUI
 *  Destinataires : responsable Eclat + responsable du site de ces zones
 * ========================================================= */
const MOIS_FR = ['janvier', 'février', 'mars', 'avril', 'mai', 'juin', 'juillet', 'août', 'septembre', 'octobre', 'novembre', 'décembre'];

function moisPrecedent_() {
  const now = new Date();
  let y = Number(Utilities.formatDate(now, TZ, 'yyyy')), m = Number(Utilities.formatDate(now, TZ, 'MM')) - 1;
  if (m === 0) { m = 12; y--; }
  return y + '-' + ('0' + m).slice(-2);
}

/** Déclencheur automatique (le 5 du mois). */
function rapportMensuel() {
  envoyerRapports_(moisPrecedent_());
}

function activerRapportAuto() {
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'rapportMensuel').forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('rapportMensuel').timeBased().onMonthDay(5).atHour(7).inTimezone(TZ).create();
  SpreadsheetApp.getUi().alert('Envoi automatique activé ✅\n\nLe 5 de chaque mois vers 7 h, le rapport du mois précédent sera envoyé pour chaque site ayant au moins une zone avec « Rapport mensuel » = OUI.');
}

function envoyerRapportManuel() {
  const ui = SpreadsheetApp.getUi();
  const def = moisPrecedent_();
  const rep = ui.prompt('Rapport mensuel', 'Mois à envoyer (MM/AAAA). Laissez vide pour ' + def.slice(5) + '/' + def.slice(0, 4) + ' :', ui.ButtonSet.OK_CANCEL);
  if (rep.getSelectedButton() !== ui.Button.OK) return;
  let mois = def;
  const t = rep.getResponseText().trim();
  if (t) {
    const m = t.match(/^(\d{1,2})\s*[\/\-.]\s*(\d{4})$/);
    if (!m) { ui.alert('Format attendu : MM/AAAA, par exemple 11/2026'); return; }
    mois = m[2] + '-' + ('0' + m[1]).slice(-2);
  }
  const res = envoyerRapports_(mois);
  ui.alert(res.length ? 'Rapports envoyés ✅\n\n' + res.join('\n')
    : "Aucun rapport envoyé : aucune zone n'a « OUI » dans la colonne « Rapport mensuel » de l'onglet Zones.");
}

/** Envoie un rapport par site pour le mois 'yyyy-MM'. Renvoie la liste des envois. */
function envoyerRapports_(mois) {
  const zonesR = zones_().filter(z => z.rapport && z.site);
  if (!zonesR.length) return [];
  const libMois = MOIS_FR[Number(mois.slice(5)) - 1] + ' ' + mois.slice(0, 4);
  const sh = ss_().getSheetByName(ONGLET.PASSAGES);
  const toutes = sh && sh.getLastRow() > 1
    ? sh.getRange(2, 1, sh.getLastRow() - 1, 8).getValues().filter(r => r[0] instanceof Date && Utilities.formatDate(r[0], TZ, 'yyyy-MM') === mois)
    : [];
  const parSite = {};
  zonesR.forEach(z => { const k = z.site.toUpperCase(); (parSite[k] = parSite[k] || { site: z.site, zones: [] }).zones.push(z); });

  const envois = [];
  Object.keys(parSite).forEach(k => {
    const g = parSite[k];
    g.zones.sort((a, b) => a.id.localeCompare(b.id, 'fr', { numeric: true }));
    const parZone = g.zones.map(z => ({
      zone: z,
      passages: toutes.filter(r => String(r[1]).trim().toUpperCase() === z.id.toUpperCase()).sort((a, b) => a[0] - b[0])
    }));
    const total = parZone.reduce((n, x) => n + x.passages.length, 0);
    const presence = g.zones.some(z => z.debutFin) ? heuresPresence_(parZone.reduce((l, x) => l.concat(x.passages), [])) : null;
    const dest = adresses_(g.zones.reduce((l, z) => { const m = emailsZone_(z); return l.concat([m.eclat, m.site]); }, []));
    const nomFichier = 'Rapport passages ' + g.site + ' - ' + libMois;
    const pdf = Utilities.newBlob(htmlRapport_(g.site, libMois, parZone, total, presence), 'text/html', 'rapport.html')
      .getAs('application/pdf').setName(nomFichier + '.pdf');
    const csv = Utilities.newBlob('\ufeff' + csvRapport_(parZone), 'text/csv', nomFichier + '.csv');
    mailHtml_(dest, 'Rapport mensuel des passages – ' + g.site + ' – ' + libMois,
      '📊 Rapport mensuel – ' + g.site, theme_().secondaire,
      [['Site', g.site], ['Période', libMois], ['Total des pointages', String(total)]]
        .concat(presence ? totauxPresence_(presence).map(t => ['Heures – ' + t.agent, t.texte]) : [])
        .concat(parZone.map(x => [x.zone.nom + ' (' + x.zone.id + ')', x.passages.length + ' passage' + (x.passages.length > 1 ? 's' : '')]))
        .concat([['Pièces jointes', 'Rapport détaillé en PDF (trié par zone) + fichier Excel (CSV)']]),
      [], [pdf, csv]);
    envois.push(g.site + ' : ' + total + ' passage(s) → ' + dest);
  });
  return envois;
}

function totauxPresence_(presence) {
  const t = {};
  presence.forEach(p => {
    const k = String(p.agent);
    t[k] = t[k] || { agent: k, ms: 0, incomplets: 0 };
    if (p.debut && p.fin) t[k].ms += p.fin - p.debut; else t[k].incomplets++;
  });
  return Object.keys(t).sort().map(k => ({ agent: k, texte: dureeTexte_(t[k].ms) + (t[k].incomplets ? ' (+ ' + t[k].incomplets + ' pointage(s) incomplet(s))' : '') }));
}

function htmlRapport_(site, libMois, parZone, total, presence) {
  const th = theme_();
  const c1 = th.principale, c2 = th.secondaire;
  const ent = esc_(config_().NOM_ENTREPRISE || 'Eclat 2000');
  let h = '<html><head><meta charset="utf-8"><style>' +
    'body{font-family:Arial,sans-serif;font-size:10pt;color:#1f2937;margin:0}' +
    '.bandeau{background:' + c1 + ';color:#fff;text-align:center;padding:14px 10px 10px}' +
    '.bandeau img{height:70px}.trait{height:5px;background:' + c2 + '}' +
    'h1{font-size:17pt;margin:6px 0 2px}.sous{font-size:10pt;opacity:.85}' +
    'h2{color:' + c1 + ';font-size:12pt;border-bottom:3px solid ' + c2 + ';padding-bottom:3px;margin:20px 0 6px}' +
    'table{width:100%;border-collapse:collapse;margin-top:4px}' +
    'th{background:' + c1 + ';color:#fff;text-align:left;padding:5px 6px;font-size:9pt}' +
    'td{border-bottom:1px solid #e5e7eb;padding:4px 6px;font-size:9pt;vertical-align:top}' +
    '.vide{color:#6b7280;font-style:italic}.pied{color:#9ca3af;font-size:8pt;margin-top:18px}' +
    '</style></head><body>' +
    '<div class="bandeau">' + (th.logo ? '<img src="' + th.logo + '"><br>' : '<b>' + ent + '</b><br>') +
    '<h1>Rapport mensuel des passages</h1><div class="sous">' + esc_(site) + ' – ' + esc_(libMois) + '</div></div><div class="trait"></div>' +
    '<div style="padding:0 14px">' +
    '<h2>Synthèse – ' + total + ' passage' + (total > 1 ? 's' : '') + '</h2>' +
    '<table><tr><th>Zone</th><th>ID</th><th>Passages</th><th>Premier passage</th><th>Dernier passage</th></tr>';
  parZone.forEach(x => {
    const p = x.passages;
    h += '<tr><td>' + esc_(x.zone.nom) + '</td><td>' + esc_(x.zone.id) + '</td><td>' + p.length + '</td><td>' +
      (p.length ? esc_(fmt_(p[0][0])) : '-') + '</td><td>' + (p.length ? esc_(fmt_(p[p.length - 1][0])) : '-') + '</td></tr>';
  });
  h += '</table>';
  if (presence) {
    h += '<h2>Heures de présence</h2>';
    if (!presence.length) h += '<p class="vide">Aucun début / fin de service ce mois-ci.</p>';
    else {
      h += '<table><tr><th>Date</th><th>Agent</th><th>Zone</th><th>Début</th><th>Fin</th><th>Durée</th></tr>';
      presence.forEach(p => {
        const ref = p.debut || p.fin;
        h += '<tr><td>' + Utilities.formatDate(ref, TZ, 'dd/MM/yyyy') + '</td><td>' + esc_(p.agent) + '</td><td>' + esc_(p.zone) + '</td><td>' +
          (p.debut ? Utilities.formatDate(p.debut, TZ, 'HH:mm') : '<b style="color:#c0392b">manquant</b>') + '</td><td>' +
          (p.fin ? Utilities.formatDate(p.fin, TZ, 'HH:mm') : '<b style="color:#c0392b">manquant</b>') + '</td><td>' +
          (p.debut && p.fin ? dureeTexte_(p.fin - p.debut) : '-') + '</td></tr>';
      });
      h += '</table><table style="margin-top:8px"><tr><th>Agent</th><th>Total du mois</th></tr>';
      totauxPresence_(presence).forEach(t => { h += '<tr><td>' + esc_(t.agent) + '</td><td><b>' + esc_(t.texte) + '</b></td></tr>'; });
      h += '</table>';
    }
  }
  parZone.forEach(x => {
    h += '<h2>' + esc_(x.zone.nom) + ' (' + esc_(x.zone.id) + ') – ' + x.passages.length + ' passage' + (x.passages.length > 1 ? 's' : '') + '</h2>';
    if (!x.passages.length) { h += '<p class="vide">Aucun passage enregistré ce mois-ci.</p>'; return; }
    h += '<table><tr><th style="width:14%">Date</th><th style="width:8%">Heure</th><th style="width:16%">Type</th><th style="width:18%">Agent</th><th>Commentaire</th><th style="width:7%">Photos</th></tr>';
    x.passages.forEach(r => {
      h += '<tr><td>' + Utilities.formatDate(r[0], TZ, 'dd/MM/yyyy') + '</td><td>' + Utilities.formatDate(r[0], TZ, 'HH:mm') +
        '</td><td>' + esc_(r[7] || TYPE_PASSAGE) + '</td><td>' + esc_(r[4]) + '</td><td>' + esc_(r[5] || '') + '</td><td>' + ids_(r[6]).length + '</td></tr>';
    });
    h += '</table>';
  });
  h += '<p class="pied">Rapport généré automatiquement le ' + esc_(fmt_(new Date())) + ' – ' + ent + ' – système de pointage QR.</p></div></body></html>';
  return h;
}

function csvRapport_(parZone) {
  const q = v => '"' + String(v == null ? '' : v).replace(/"/g, '""').replace(/\r?\n/g, ' ') + '"';
  const lignes = [['Zone ID', 'Zone', 'Site', 'Date', 'Heure', 'Type', 'Agent', 'Commentaire', 'Nombre de photos'].map(q).join(';')];
  parZone.forEach(x => x.passages.forEach(r => {
    lignes.push([x.zone.id, x.zone.nom, x.zone.site, Utilities.formatDate(r[0], TZ, 'dd/MM/yyyy'),
      Utilities.formatDate(r[0], TZ, 'HH:mm'), r[7] || TYPE_PASSAGE, r[4], r[5] || '', ids_(r[6]).length].map(q).join(';'));
  }));
  return lignes.join('\r\n');
}

/* =========================================================
 *  OUTILS INTERNES
 * ========================================================= */
let CONFIG_CACHE_ = null;

function ss_() {
  try {
    const a = SpreadsheetApp.getActiveSpreadsheet();
    if (a) return a;
  } catch (e) {}
  return SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty('SS_ID'));
}

function feuille_(ss, nom, entetes) {
  let sh = ss.getSheetByName(nom);
  if (!sh) sh = ss.insertSheet(nom);
  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, entetes.length).setValues([entetes])
      .setFontWeight('bold').setBackground('#0b4f8a').setFontColor('#ffffff');
    sh.setFrozenRows(1);
  }
  return sh;
}

function config_(forcer) {
  if (CONFIG_CACHE_ && !forcer) return CONFIG_CACHE_;
  const sh = ss_().getSheetByName(ONGLET.CONFIG);
  const o = {};
  if (sh && sh.getLastRow() > 1) {
    sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues().forEach(r => {
      if (r[0]) o[String(r[0]).trim()] = typeof r[1] === 'string' ? r[1].trim() : r[1];
    });
  }
  CONFIG_CACHE_ = o;
  return o;
}

function setConfig_(cle, valeur) {
  const sh = ss_().getSheetByName(ONGLET.CONFIG);
  const vals = sh.getRange(1, 1, sh.getLastRow(), 1).getValues();
  for (let i = 0; i < vals.length; i++) {
    if (String(vals[i][0]).trim() === cle) { sh.getRange(i + 1, 2).setValue(valeur); CONFIG_CACHE_ = null; return; }
  }
  sh.appendRow([cle, valeur, '']);
  CONFIG_CACHE_ = null;
}

function zones_() {
  const sh = ss_().getSheetByName(ONGLET.ZONES);
  if (!sh || sh.getLastRow() < 2) return [];
  const oui = v => String(v).trim().toUpperCase() !== 'NON';
  return sh.getRange(2, 1, sh.getLastRow() - 1, 11).getDisplayValues()
    .filter(r => String(r[0]).trim())
    .map(r => ({
      id: String(r[0]).trim(),
      nom: String(r[1]).trim() || String(r[0]).trim(),
      site: String(r[2]).trim(),
      respEclat: String(r[3]).trim(),
      emailSite: String(r[4]).trim(),
      active: oui(r[5]),
      malfacon: oui(r[6]),
      incivilite: oui(r[7]),
      rapport: String(r[8]).trim().toUpperCase() === 'OUI',
      photo: oui(r[9]),
      debutFin: String(r[10]).trim().toUpperCase() === 'OUI'
    }));
}

function zone_(id) {
  if (!id) return null;
  const cle = String(id).trim().toUpperCase();
  return zones_().find(z => z.active && z.id.toUpperCase() === cle) || null;
}

function zoneOuErreur_(id) {
  const z = zone_(id);
  if (!z) throw new Error('Zone inconnue ou désactivée.');
  return z;
}

/** Ligne de l'agent (code actif) : { nom, sites } — sites = null si tous les sites. */
function agentInfo_(code) {
  const c = String(code || '').trim();
  if (!c) return null;
  const sh = ss_().getSheetByName(ONGLET.AGENTS);
  if (!sh || sh.getLastRow() < 2) return null;
  const r = sh.getRange(2, 1, sh.getLastRow() - 1, 4).getDisplayValues()
    .find(l => String(l[1]).trim() === c && String(l[2]).trim().toUpperCase() !== 'NON' && String(l[0]).trim());
  if (!r) return null;
  const v = String(r[3] || '').trim();
  const sites = (!v || /^(TOUS|TOUT|\*)$/i.test(v)) ? null
    : v.split(/[;,]/).map(x => x.trim().toUpperCase()).filter(Boolean);
  return { nom: String(r[0]).trim(), sites: sites };
}

/** Nom de l'agent si son code est valide ET autorisé sur la zone (colonne D de l'onglet Agents). */
function agentParCode_(code, zone) {
  const a = agentInfo_(code);
  if (!a) return null;
  if (zone && a.sites && a.sites.indexOf(String(zone.site).trim().toUpperCase()) === -1) return null;
  return a.nom;
}

function agentOuErreur_(code, zone) {
  controleTentatives_();
  const a = agentInfo_(code);
  if (!a) { echec_(); throw new Error('Code agent incorrect.'); }
  if (zone && a.sites && a.sites.indexOf(String(zone.site).trim().toUpperCase()) === -1) {
    throw new Error("Votre code n'est pas autorisé sur ce site.");
  }
  return a.nom;
}

function controleTentatives_() {
  const n = Number(CacheService.getScriptCache().get('echecs') || 0);
  if (n >= 30) throw new Error('Trop de codes erronés. Réessayez dans 10 minutes.');
}

function echec_() {
  const c = CacheService.getScriptCache();
  c.put('echecs', String(Number(c.get('echecs') || 0) + 1), 600);
}

function verifierPhotos_(photos, obligatoire) {
  const liste = Array.isArray(photos) ? photos : [];
  if (obligatoire && liste.length === 0) throw new Error('Merci de prendre au moins une photo.');
  if (liste.length > MAX_PHOTOS) throw new Error('Maximum ' + MAX_PHOTOS + ' photos.');
  liste.forEach(b => {
    if (typeof b !== 'string' || b.length > 8000000 || !/^[A-Za-z0-9+/=]+$/.test(b)) {
      throw new Error('Photo invalide.');
    }
  });
  return liste;
}

function sauverPhotos_(photos, zone, auteur, date, prefixe) {
  if (!photos.length) return { liens: [], blobs: [] };
  const racine = DriveApp.getFolderById(config_().DOSSIER_PHOTOS_ID);
  const mois = Utilities.formatDate(date, TZ, 'yyyy-MM');
  const it = racine.getFoldersByName(mois);
  const dossier = it.hasNext() ? it.next() : racine.createFolder(mois);
  const nomPropre = String(auteur).normalize('NFD').replace(/[̀-ͯ]/g, '')
    .replace(/[^\w\- ]/g, '').trim().replace(/\s+/g, '-');
  const base = prefixe + '_' + zone.id + '_' + Utilities.formatDate(date, TZ, 'yyyyMMdd_HHmmss') + '_' + nomPropre;
  const liens = [], blobs = [];
  photos.forEach((b64, i) => {
    const blob = Utilities.newBlob(Utilities.base64Decode(b64), 'image/jpeg', base + '_' + (i + 1) + '.jpg');
    const f = dossier.createFile(blob);
    liens.push(f.getUrl());
    blobs.push(blob);
  });
  return { liens: liens, blobs: blobs };
}

function dansDossier_(fichier, racineId) {
  const parents = fichier.getParents();
  while (parents.hasNext()) {
    const d = parents.next();
    if (d.getId() === racineId) return true;
    const gp = d.getParents();
    while (gp.hasNext()) if (gp.next().getId() === racineId) return true;
  }
  return false;
}

function derniersLignes_(nomOnglet, zoneId, n, filtre) {
  const sh = ss_().getSheetByName(nomOnglet);
  const last = sh ? sh.getLastRow() : 0;
  if (last < 2) return [];
  const debut = Math.max(2, last - 1999); // on ne lit que les 2000 dernières lignes
  const vals = sh.getRange(debut, 1, last - debut + 1, sh.getLastColumn()).getValues();
  const cle = zoneId.toUpperCase();
  return vals.filter(r => String(r[1]).trim().toUpperCase() === cle && (!filtre || filtre(r)))
    .sort((a, b) => (b[0] instanceof Date ? b[0].getTime() : 0) - (a[0] instanceof Date ? a[0].getTime() : 0))
    .slice(0, n);
}

/** Mail aux couleurs Eclat : lignes = [[libellé, valeur]], sections = [[titre, [blobs]]] */
function mailHtml_(dest, sujet, titre, couleur, lignes, sections, piecesJointes) {
  const conf = config_();
  const th = theme_();
  const inline = {};
  let logoHtml = '';
  const logo = logoBlob_();
  if (logo) {
    inline.logo = logo;
    logoHtml = '<div style="background:' + th.principale + ';text-align:center;padding:12px;border-radius:8px 8px 0 0">' +
      '<img src="cid:logo" style="max-height:80px;max-width:220px"></div>';
  }
  const ligne = (k, v) => '<tr><td style="padding:6px 10px;color:#555;white-space:nowrap;vertical-align:top"><b>' + esc_(k) +
    '</b></td><td style="padding:6px 10px">' + esc_(v).replace(/\n/g, '<br>') + '</td></tr>';
  let imgs = '', n = 0;
  (sections || []).forEach(sct => {
    if (!sct[1] || !sct[1].length) return;
    imgs += '<p style="margin:16px 0 4px"><b>' + esc_(sct[0]) + ' :</b></p>';
    sct[1].forEach(b => {
      const k = 'img' + (n++);
      inline[k] = b;
      imgs += '<img src="cid:' + k + '" style="max-width:100%;width:420px;border-radius:6px;margin:6px 0;display:block">';
    });
  });
  const html =
    '<div style="font-family:Arial,sans-serif;max-width:600px">' + logoHtml +
    '<div style="height:4px;background:' + th.secondaire + '"></div>' +
    '<div style="background:' + couleur + ';color:#fff;padding:14px 18px;font-size:18px">' + esc_(titre) + '</div>' +
    '<table style="border:1px solid #ddd;border-top:0;width:100%;border-collapse:collapse">' +
    lignes.map(l => ligne(l[0], l[1])).join('') + '</table>' + imgs +
    '<p style="color:#888;font-size:12px;margin-top:18px">Message automatique – système de pointage QR ' +
    esc_(conf.NOM_ENTREPRISE || 'Eclat 2000') + '. Historique : onglet « Cahier de liaison ».</p></div>';
  MailApp.sendEmail({
    to: dest,
    subject: '[' + (conf.NOM_ENTREPRISE || 'Eclat 2000') + '] ' + sujet,
    htmlBody: html,
    inlineImages: inline,
    attachments: piecesJointes || [],
    name: (conf.NOM_ENTREPRISE || 'Eclat 2000') + ' – Pointage QR'
  });
}

function envoyerMail_(dest, type, zone, auteur, description, date, blobs) {
  const conf = config_();
  const couleur = type === 'Malfaçon' ? '#c0392b' : '#d35400';
  const th = theme_();
  const inline = {};
  let imgs = '';
  let logoHtml = '';
  const logo = logoBlob_();
  if (logo) {
    inline.logo = logo;
    logoHtml = '<div style="background:' + th.principale + ';text-align:center;padding:12px;border-radius:8px 8px 0 0">' +
      '<img src="cid:logo" style="max-height:80px;max-width:220px"></div>';
  }
  blobs.forEach((b, i) => {
    inline['photo' + i] = b;
    imgs += '<img src="cid:photo' + i + '" style="max-width:100%;width:420px;border-radius:6px;margin:6px 0;display:block">';
  });
  const ligne = (k, v) => '<tr><td style="padding:6px 10px;color:#555;white-space:nowrap"><b>' + k +
    '</b></td><td style="padding:6px 10px">' + v + '</td></tr>';
  const html =
    '<div style="font-family:Arial,sans-serif;max-width:600px">' + logoHtml +
    '<div style="height:4px;background:' + th.secondaire + '"></div>' +
    '<div style="background:' + couleur + ';color:#fff;padding:14px 18px;font-size:18px">' +
    '⚠️ ' + esc_(type) + ' signalée – ' + esc_(zone.nom) + '</div>' +
    '<table style="border:1px solid #ddd;border-top:0;width:100%;border-collapse:collapse">' +
    ligne('Site', esc_(zone.site || '-')) +
    ligne('Zone', esc_(zone.nom) + ' (' + esc_(zone.id) + ')') +
    ligne('Date', esc_(fmt_(date))) +
    ligne('Signalé par', esc_(auteur)) +
    ligne('Description', esc_(description || '(photo uniquement)').replace(/\n/g, '<br>')) +
    '</table>' +
    (imgs ? '<p style="margin-top:14px"><b>Photos :</b></p>' + imgs : '') +
    '<p style="color:#888;font-size:12px;margin-top:18px">Message automatique – système de pointage QR ' +
    esc_(conf.NOM_ENTREPRISE || 'Eclat 2000') + '. Historique : onglet « Cahier de liaison ».</p></div>';

  MailApp.sendEmail({
    to: dest,
    subject: '[' + (conf.NOM_ENTREPRISE || 'Eclat 2000') + '] ' + type + ' – ' + zone.nom + (zone.site ? ' (' + zone.site + ')' : ''),
    htmlBody: html,
    inlineImages: inline,
    name: (conf.NOM_ENTREPRISE || 'Eclat 2000') + ' – Pointage QR'
  });
}

/** Options d'une zone (colonnes G et H de Zones). */
function optionsZone_(z) {
  return { malfacon: !!z.malfacon, incivilite: !!z.incivilite, photo: z.photo !== false, debutFin: !!z.debutFin };
}

/** Options d'un site = au moins une zone active du site a l'option. */
function optionsSite_(site) {
  const zs = zones_().filter(z => z.active && z.site.toUpperCase() === String(site).trim().toUpperCase());
  return { malfacon: zs.some(z => z.malfacon), incivilite: zs.some(z => z.incivilite) };
}

/** Adresse d'un responsable Eclat : nom de l'onglet « Responsables Eclat » ou adresse tapée directement. */
function emailResponsable_(valeur) {
  const v = String(valeur || '').trim();
  if (!v) return '';
  if (v.indexOf('@') > -1) return v;
  const rs = ss_().getSheetByName(ONGLET.RESPONSABLES);
  if (!rs || rs.getLastRow() < 2) return '';
  const r = rs.getRange(2, 1, rs.getLastRow() - 1, 2).getDisplayValues()
    .find(x => String(x[0]).trim().toUpperCase() === v.toUpperCase());
  return r ? String(r[1]).trim() : '';
}

/** Destinataires d'une zone (colonnes D et E de Zones), sinon valeurs par défaut de Config. */
function emailsZone_(zone) {
  const conf = config_();
  return {
    eclat: emailResponsable_(zone.respEclat) || conf.EMAIL_MALFACON,
    site: zone.emailSite || conf.EMAIL_SITE_DEFAUT
  };
}

function adresses_(liste) {
  const vues = {};
  return liste.join(',').split(/[,;\s]+/).map(a => a.trim()).filter(a => {
    const k = a.toLowerCase();
    if (!a || vues[k]) return false;
    vues[k] = true; return true;
  }).join(',');
}

function couleur_(c, defaut) {
  c = String(c || '').trim();
  return /^#([0-9a-f]{3}|[0-9a-f]{6})$/i.test(c) ? c : defaut;
}

let LOGO_CACHE_ = undefined;
function logoBlob_() {
  if (LOGO_CACHE_ !== undefined) return LOGO_CACHE_;
  LOGO_CACHE_ = null;
  const m = String(config_().LOGO || '').match(/[-\w]{25,}/);
  if (m) {
    try { LOGO_CACHE_ = DriveApp.getFileById(m[0]).getBlob().setName('logo'); return LOGO_CACHE_; } catch (e) {}
  }
  // Logo intégré (fichier Logo.html)
  try {
    const d = HtmlService.createHtmlOutputFromFile('Logo').getContent().trim();
    const p = d.match(/^data:(image\/\w+);base64,(.+)$/);
    if (p) LOGO_CACHE_ = Utilities.newBlob(Utilities.base64Decode(p[2]), p[1], 'logo');
  } catch (e) {}
  return LOGO_CACHE_;
}

function theme_() {
  const conf = config_();
  let logo = '';
  const b = logoBlob_();
  if (b) logo = 'data:' + b.getContentType() + ';base64,' + Utilities.base64Encode(b.getBytes());
  return {
    principale: couleur_(conf.COULEUR_PRINCIPALE, '#1B2B4F'),
    secondaire: couleur_(conf.COULEUR_SECONDAIRE, '#EE7B3A'),
    logo: logo
  };
}

function ids_(cellule) {
  return String(cellule || '').split('\n')
    .map(u => { const m = u.match(/\/d\/([\w-]+)/) || u.match(/id=([\w-]+)/); return m ? m[1] : null; })
    .filter(Boolean);
}

function fmt_(d) {
  return d instanceof Date ? Utilities.formatDate(d, TZ, "dd/MM/yyyy 'à' HH:mm") : String(d || '');
}

function nettoie_(t, max) {
  return String(t || '').trim().slice(0, max);
}

function esc_(t) {
  return String(t).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}

function jsonSur_(o) {
  return JSON.stringify(o).replace(/</g, '\\u003c');
}
