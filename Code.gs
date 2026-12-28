/**
 * Backend API pour Planning URPEAN (Google Sheets → PWA)
 * Onglets gérés :
 *  - "Planning"   (en-têtes ligne 1, A:M, Row ID en col L)
 *  - "Baptemes"   (en-têtes ligne 2, A:G)
 *  - "Résa exter" (en-têtes ligne 1, A:L, Row ID en col L)
 */

const CONFIG = {
  PLANNING_SHEET: 'Planning',
  PLANNING_HEADER_ROW: 1,
  BAPTEMES_SHEET: 'Baptemes',
  BAPTEMES_HEADER_ROW: 2,
  RESA_EXTER_SHEET: 'Résa exter', // Exactement tel que nommé dans votre Sheet
  RESA_EXTER_HEADER_ROW: 1,

  // CONSERVEZ vos vrais codes PIN existants
  PINS: {
    secretaire: '1111',
    chefDeBord: '2222',
    dirPlongee: '3333',
    admin: '9999'
  }
};

const ROLE_LABELS = {
  secretaire: 'Secrétaire',
  chefDeBord: 'Chef de Bord',
  dirPlongee: 'Dir. Plongée',
  admin: 'Administrateur'
};

// Champs modifiables par profil (Manque, Image, Date et Heure, Row ID restent intouchables)
const ROLE_PERMISSIONS = {
  secretaire: {
    planning: ['commentaire', 'secretaire', 'reservationExt', 'contact', 'salarie'],
    baptemes: ['commentaire', 'bapteme', 'encadrants', 'secuSurface'],
    resaExter: ['commentaire', 'secretaire', 'reservationExt', 'contact']
  },
  chefDeBord: {
    planning: ['commentaire', 'chefDeBord'],
    baptemes: ['secuSurface'],
    resaExter: ['commentaire', 'chefDeBord']
  },
  dirPlongee: {
    planning: ['commentaire', 'dirPlongee'],
    baptemes: ['encadrants', 'secuSurface'],
    resaExter: ['commentaire', 'dirPlongee']
  },
  admin: {
    planning: ['commentaire', 'secretaire', 'chefDeBord', 'dirPlongee', 'reservationExt', 'contact', 'salarie'],
    baptemes: ['commentaire', 'bapteme', 'encadrants', 'secuSurface'],
    resaExter: ['commentaire', 'secretaire', 'chefDeBord', 'dirPlongee', 'reservationExt', 'contact']
  }
};

const PLANNING_COLS = {
  date: 1,            // A
  rdvClub: 2,         // B
  commentaire: 3,     // C
  secretaire: 4,      // D
  chefDeBord: 5,      // E
  dirPlongee: 6,      // F
  manque: 7,          // G (formule : lecture seule)
  image: 8,           // H (formule : lecture seule)
  dateEtHeure: 9,     // I (formule : lecture seule)
  reservationExt: 10, // J
  contact: 11,        // K
  rowId: 12,          // L (🔒 Row ID)
  salarie: 13         // M
};

const RESA_EXTER_COLS = {
  date: 1,            // A
  rdvClub: 2,         // B
  commentaire: 3,     // C
  secretaire: 4,      // D
  chefDeBord: 5,      // E
  dirPlongee: 6,      // F
  manque: 7,          // G (formule : lecture seule)
  image: 8,           // H (formule : lecture seule)
  dateEtHeure: 9,     // I (formule : lecture seule)
  reservationExt: 10, // J
  contact: 11,        // K
  rowId: 12           // L (en-tête "Date" dans la Sheet, contient les Row ID)
};

// Conservez votre mapping actuel s'il fonctionne déjà pour l'onglet Baptemes
const BAPTEMES_COLS = {
  date: 1,        // A
  rdvClub: 2,     // B
  commentaire: 3, // C
  rowId: 4,       // D (🔒 Row ID)
  bapteme: 5,     // E
  encadrants: 6,  // F
  secuSurface: 7  // G
};

const MONTH_REGEX = /^(JANVIER|F[ÉE]VRIER|MARS|AVRIL|MAI|JUIN|JUILLET|AO[ÛU]T|SEPTEMBRE|OCTOBRE|NOVEMBRE|D[ÉE]CEMBRE)\b/i;

function doGet() {
  return jsonResponse_({
    ok: true,
    service: 'API Planning URPEAN',
    status: 'actif'
  });
}

function doPost(e) {
  try {
    if (!e || !e.postData || !e.postData.contents) {
      return jsonResponse_({ ok: false, error: 'Requête vide.' });
    }

    const payload = JSON.parse(e.postData.contents);
    const role = verifyPin_(payload.pin);

    if (!role) {
      return jsonResponse_({ ok: false, error: 'Code PIN invalide.' });
    }

    switch (payload.action) {
      case 'load':
        return handleLoad_(role);
      case 'updatePlanning':
        return handleUpdatePlanningLike_(
          role,
          CONFIG.PLANNING_SHEET,
          CONFIG.PLANNING_HEADER_ROW,
          PLANNING_COLS,
          13,
          true,
          'planning',
          payload.rowId,
          payload.updates || {}
        );
      case 'updateResaExter':
        return handleUpdatePlanningLike_(
          role,
          null, // résolu via getResaExterSheet_
          CONFIG.RESA_EXTER_HEADER_ROW,
          RESA_EXTER_COLS,
          12,
          false,
          'resaExter',
          payload.rowId,
          payload.updates || {}
        );
      case 'updateBapteme':
        return handleUpdateBapteme_(role, payload.rowId, payload.updates || {});
      default:
        return jsonResponse_({ ok: false, error: 'Action inconnue : ' + payload.action });
    }
  } catch (err) {
    return jsonResponse_({ ok: false, error: String(err.message || err) });
  }
}

/**
 * À exécuter UNE FOIS après cette mise à jour :
 * complète les Row ID vides sur Planning, Baptemes et Résa exter.
 */
function initialiserRowIds() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let addedPlanning = 0;
  let addedBaptemes = 0;
  let addedResa = 0;

  // Planning
  addedPlanning = initRowIdsPlanningLike_(ss.getSheetByName(CONFIG.PLANNING_SHEET), CONFIG.PLANNING_HEADER_ROW, 13, PLANNING_COLS.rowId);

  // Résa exter
  addedResa = initRowIdsPlanningLike_(getResaExterSheet_(ss), CONFIG.RESA_EXTER_HEADER_ROW, 12, RESA_EXTER_COLS.rowId);

  // Baptemes
  const bSheet = ss.getSheetByName(CONFIG.BAPTEMES_SHEET);
  if (bSheet && bSheet.getLastRow() > CONFIG.BAPTEMES_HEADER_ROW) {
    const startRow = CONFIG.BAPTEMES_HEADER_ROW + 1;
    const values = bSheet.getRange(startRow, 1, bSheet.getLastRow() - CONFIG.BAPTEMES_HEADER_ROW, 7).getDisplayValues();
    values.forEach((row, idx) => {
      const dateStr = (row[BAPTEMES_COLS.date - 1] || '').trim();
      const rowId = (row[BAPTEMES_COLS.rowId - 1] || '').trim();
      const bap = (row[BAPTEMES_COLS.bapteme - 1] || '').trim();
      const enc = (row[BAPTEMES_COLS.encadrants - 1] || '').trim();
      const sec = (row[BAPTEMES_COLS.secuSurface - 1] || '').trim();
      const rdv = (row[BAPTEMES_COLS.rdvClub - 1] || '').trim();
      if (!(dateStr || bap || enc || sec) || rowId) return;
      if (isMonthRow_(dateStr, rdv, [bap, enc, sec])) return;
      bSheet.getRange(startRow + idx, BAPTEMES_COLS.rowId).setValue(Utilities.getUuid());
      addedBaptemes++;
    });
  }

  Logger.log('Row ID générés — Planning: ' + addedPlanning + ' | Résa exter: ' + addedResa + ' | Baptemes: ' + addedBaptemes);
}

function initRowIdsPlanningLike_(sheet, headerRow, numCols, rowIdCol) {
  if (!sheet || sheet.getLastRow() <= headerRow) return 0;
  let added = 0;
  const startRow = headerRow + 1;
  const values = sheet.getRange(startRow, 1, sheet.getLastRow() - headerRow, numCols).getDisplayValues();
  values.forEach((row, idx) => {
    const dateStr = (row[0] || '').trim();
    const rowId = (row[rowIdCol - 1] || '').trim();
    if (!dateStr || rowId) return;
    if (/^ATTENTION/i.test(dateStr)) return;
    if (isMonthRow_(dateStr, row[1], [row[3], row[4], row[5]])) return;
    sheet.getRange(startRow + idx, rowIdCol).setValue(Utilities.getUuid());
    added++;
  });
  return added;
}

function getResaExterSheet_(ss) {
  return ss.getSheetByName(CONFIG.RESA_EXTER_SHEET) || ss.getSheetByName('Résa Exter');
}

function handleLoad_(role) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const canSeeContact = (role === 'secretaire' || role === 'admin');

  const planningResult = readPlanningLike_(ss.getSheetByName(CONFIG.PLANNING_SHEET), CONFIG.PLANNING_HEADER_ROW, 13, true, canSeeContact);
  const resaExterResult = readPlanningLike_(getResaExterSheet_(ss), CONFIG.RESA_EXTER_HEADER_ROW, 12, false, canSeeContact);
  const baptemesResult = readBaptemes_(ss.getSheetByName(CONFIG.BAPTEMES_SHEET));

  return jsonResponse_({
    ok: true,
    role: role,
    roleLabel: ROLE_LABELS[role],
    permissions: ROLE_PERMISSIONS[role],
    canSeeContact: canSeeContact,
    planning: planningResult.items,
    monthsPlanning: planningResult.months,
    resaExter: resaExterResult.items,
    monthsResaExter: resaExterResult.months,
    baptemes: baptemesResult.items,
    monthsBaptemes: baptemesResult.months,
    updatedAt: new Date().toISOString()
  });
}

function readPlanningLike_(sheet, headerRow, numCols, includeSalarie, canSeeContact) {
  if (!sheet || sheet.getLastRow() <= headerRow) {
    return { items: [], months: [] };
  }
  const numRows = sheet.getLastRow() - headerRow;
  const rows = sheet.getRange(headerRow + 1, 1, numRows, numCols).getDisplayValues();

  const items = [];
  const months = [];
  let currentMonth = 'GÉNÉRAL';

  rows.forEach((row) => {
    const dateStr = (row[0] || '').trim();
    if (!dateStr || /^ATTENTION/i.test(dateStr)) return;

    const rdvClub = (row[1] || '').trim();
    const sec = (row[3] || '').trim();
    const cdb = (row[4] || '').trim();
    const dp = (row[5] || '').trim();

    if (isMonthRow_(dateStr, rdvClub, [sec, cdb, dp])) {
      const m = dateStr.match(MONTH_REGEX);
      if (m) {
        currentMonth = normalizeMonth_(m[1]);
        if (months.indexOf(currentMonth) === -1) months.push(currentMonth);
      }
      return;
    }

    const rowId = (row[11] || '').trim();
    if (!rowId) return;

    items.push({
      rowId: rowId,
      month: currentMonth,
      date: dateStr,
      rdvClub: rdvClub,
      commentaire: (row[2] || '').trim(),
      secretaire: sec,
      chefDeBord: cdb,
      dirPlongee: dp,
      manque: (row[6] || '').trim(),
      reservationExt: (row[9] || '').trim(),
      contact: canSeeContact ? (row[10] || '').trim() : '',
      salarie: includeSalarie ? (row[12] || '').trim() : ''
    });
  });

  return { items: items, months: months };
}

function readBaptemes_(sheet) {
  if (!sheet || sheet.getLastRow() <= CONFIG.BAPTEMES_HEADER_ROW) {
    return { items: [], months: [] };
  }
  const numRows = sheet.getLastRow() - CONFIG.BAPTEMES_HEADER_ROW;
  const rows = sheet.getRange(CONFIG.BAPTEMES_HEADER_ROW + 1, 1, numRows, 7).getDisplayValues();

  const items = [];
  const months = [];
  let currentMonth = 'GÉNÉRAL';

  rows.forEach((row) => {
    const dateStr = (row[BAPTEMES_COLS.date - 1] || '').trim();
    const rdvClub = (row[BAPTEMES_COLS.rdvClub - 1] || '').trim();
    const bapteme = (row[BAPTEMES_COLS.bapteme - 1] || '').trim();
    const encadrants = (row[BAPTEMES_COLS.encadrants - 1] || '').trim();
    const secuSurface = (row[BAPTEMES_COLS.secuSurface - 1] || '').trim();

    if (!dateStr && !bapteme && !encadrants && !secuSurface) return;

    if (isMonthRow_(dateStr, rdvClub, [bapteme, encadrants, secuSurface])) {
      const m = dateStr.match(MONTH_REGEX);
      if (m) {
        currentMonth = normalizeMonth_(m[1]);
        if (months.indexOf(currentMonth) === -1) months.push(currentMonth);
      }
      return;
    }

    const rowId = (row[BAPTEMES_COLS.rowId - 1] || '').trim();
    if (!rowId) return;

    items.push({
      rowId: rowId,
      month: currentMonth,
      date: dateStr,
      rdvClub: rdvClub,
      commentaire: (row[BAPTEMES_COLS.commentaire - 1] || '').trim(),
      bapteme: bapteme,
      encadrants: encadrants,
      secuSurface: secuSurface
    });
  });

  return { items: items, months: months };
}

function handleUpdatePlanningLike_(role, sheetName, headerRow, colsMap, numCols, includeSalarie, permKey, rowId, updates) {
  if (!rowId) return jsonResponse_({ ok: false, error: 'Row ID manquant.' });
  const allowed = ROLE_PERMISSIONS[role][permKey];

  return withLock_(() => {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = sheetName ? ss.getSheetByName(sheetName) : getResaExterSheet_(ss);
    if (!sheet) return jsonResponse_({ ok: false, error: 'Onglet introuvable.' });

    const rowNum = findRowById_(sheet, headerRow + 1, colsMap.rowId, rowId);
    if (!rowNum) return jsonResponse_({ ok: false, error: 'Ligne introuvable (Row ID modifié ?).' });

    Object.keys(updates).forEach((field) => {
      if (allowed.indexOf(field) === -1) return;
      const col = colsMap[field];
      if (!col) return;
      sheet.getRange(rowNum, col).setValue(String(updates[field] || '').trim());
    });

    SpreadsheetApp.flush();
    const r = sheet.getRange(rowNum, 1, 1, numCols).getDisplayValues()[0];
    const canSeeContact = (role === 'secretaire' || role === 'admin');

    return jsonResponse_({
      ok: true,
      item: {
        rowId: rowId,
        date: (r[0] || '').trim(),
        rdvClub: (r[1] || '').trim(),
        commentaire: (r[2] || '').trim(),
        secretaire: (r[3] || '').trim(),
        chefDeBord: (r[4] || '').trim(),
        dirPlongee: (r[5] || '').trim(),
        manque: (r[6] || '').trim(),
        reservationExt: (r[9] || '').trim(),
        contact: canSeeContact ? (r[10] || '').trim() : '',
        salarie: includeSalarie ? (r[12] || '').trim() : ''
      }
    });
  });
}

function handleUpdateBapteme_(role, rowId, updates) {
  if (!rowId) return jsonResponse_({ ok: false, error: 'Row ID manquant.' });
  const allowed = ROLE_PERMISSIONS[role].baptemes;

  return withLock_(() => {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.BAPTEMES_SHEET);
    const rowNum = findRowById_(sheet, CONFIG.BAPTEMES_HEADER_ROW + 1, BAPTEMES_COLS.rowId, rowId);
    if (!rowNum) return jsonResponse_({ ok: false, error: 'Ligne baptême introuvable.' });

    Object.keys(updates).forEach((field) => {
      if (allowed.indexOf(field) === -1) return;
      const col = BAPTEMES_COLS[field];
      if (!col) return;
      sheet.getRange(rowNum, col).setValue(String(updates[field] || '').trim());
    });

    SpreadsheetApp.flush();
    const r = sheet.getRange(rowNum, 1, 1, 7).getDisplayValues()[0];

    return jsonResponse_({
      ok: true,
      item: {
        rowId: rowId,
        date: (r[BAPTEMES_COLS.date - 1] || '').trim(),
        rdvClub: (r[BAPTEMES_COLS.rdvClub - 1] || '').trim(),
        commentaire: (r[BAPTEMES_COLS.commentaire - 1] || '').trim(),
        bapteme: (r[BAPTEMES_COLS.bapteme - 1] || '').trim(),
        encadrants: (r[BAPTEMES_COLS.encadrants - 1] || '').trim(),
        secuSurface: (r[BAPTEMES_COLS.secuSurface - 1] || '').trim()
      }
    });
  });
}

function findRowById_(sheet, startRow, colId, targetId) {
  const lastRow = sheet.getLastRow();
  if (lastRow < startRow) return null;
  const ids = sheet.getRange(startRow, colId, lastRow - startRow + 1, 1).getDisplayValues();
  for (let i = 0; i < ids.length; i++) {
    if (String(ids[i][0]).trim() === String(targetId).trim()) {
      return startRow + i;
    }
  }
  return null;
}

function isMonthRow_(dateStr, rdvClub, roleCells) {
  if (!MONTH_REGEX.test(dateStr)) return false;
  if (dateStr.indexOf('---') !== -1) return true;
  const allRolesEmpty = roleCells.every((c) => !String(c || '').trim());
  return !String(rdvClub || '').trim() && allRolesEmpty;
}

function normalizeMonth_(raw) {
  return raw.toUpperCase()
    .replace('É', 'E')
    .replace('Û', 'U');
}

function verifyPin_(pin) {
  const clean = String(pin || '').trim();
  if (!clean) return null;
  const keys = Object.keys(CONFIG.PINS);
  for (let i = 0; i < keys.length; i++) {
    if (String(CONFIG.PINS[keys[i]]) === clean) {
      return keys[i];
    }
  }
  return null;
}

function withLock_(fn) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) {
    return jsonResponse_({ ok: false, error: 'Mise à jour concurrente en cours, réessayez dans 2 secondes.' });
  }
  try {
    return fn();
  } finally {
    lock.releaseLock();
  }
}

function jsonResponse_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}