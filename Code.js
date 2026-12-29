/**
 * News & Narrative App — Google Apps Script Backend (Direct Google Sheet Mode)
 * Serves articles, official documents, and Living Narrative cards directly from
 * "Newspaper App DB" (tab "Articles"), with optional legacy CSV fallback and
 * age-based cleanup that always preserves Saved items.
 *
 * DEPLOYMENT:
 * 1. Open https://script.google.com -> New Project -> paste this entire file into Code.gs
 * 2. Run `setupAndTestSync()` once from the editor to authorize Drive & Sheets permissions
 * 3. Click Deploy -> New deployment -> Web app
 *    - Execute as: Me
 *    - Who has access: Anyone
 * 4. Copy the Web App URL and paste it into Settings inside your Newspaper App (index.html)
 */

const CONFIG = {
  // Auto-discovers the newest newspaper_articles.csv inside this folder
  // so you never need to update a file ID or redeploy when new rows are added!
  CSV_FOLDER_ID: '1zPwmVBWw6hU_yZJpplRc1ShY3S0A5HEx',
  CSV_FILE_NAME: 'newspaper_articles.csv',
  // Optional: pin a specific file ID only if you want to override auto-discovery
  CSV_FILE_ID: '',
  // Tab used to remember deleted article_ids so CSV sync won't re-import them
  DELETED_TAB_NAME: 'DeletedIDs',

  // Exact Google Sheet ID for My Projects/Newspaper-App/Newspaper App DB
  DB_SHEET_ID: '1jlPRLYywrqAu98HOkHbiI0tjP3RTCXcThTLPd5jFiG0',
  DB_TAB_NAME: 'Articles',
  PREFS_TAB_NAME: 'Preferences',

  // Optional: Set a secret token here and enter the same token in the Web App Settings.
  // Leave empty ('') for no token check.
  OPTIONAL_API_KEY: ''
};

const HEADERS = [
  'article_id',
  'date',
  'newspaper',
  'category',
  'headline',
  'summary',
  'full_text',
  'story_group_id',
  'status',
  'updated_at',
  'feedback',
  'feedback_reason',
  'tags'
];

const PREFS_HEADERS = [
  'key',
  'type',
  'weight',
  'likes',
  'dislikes',
  'saves',
  'locked',
  'updated_at',
  'notes'
];

function isRecommendedReadCategory_(cat) {
  return String(cat || '').trim().toLowerCase() === 'recommended reads';
}

function parseTags_(raw) {
  return String(raw || '')
    .split(',')
    .map(function (t) { return t.trim(); })
    .filter(function (t) { return Boolean(t); });
}

/**
 * Helper to verify optional API key.
 */
function isAuthorized_(providedKey) {
  if (!CONFIG.OPTIONAL_API_KEY) return true;
  return String(providedKey || '') === String(CONFIG.OPTIONAL_API_KEY);
}

/**
 * Helper to build JSON ContentService response.
 */
function jsonResponse_(payload) {
  return ContentService
    .createTextOutput(JSON.stringify(payload))
    .setMimeType(ContentService.MimeType.JSON);
}

/**
 * Locate the master CSV file in Drive (by exact ID first, then by folder/name fallback).
 */
function getCsvFile_() {
  if (CONFIG.CSV_FILE_ID) {
    try {
      const pinned = DriveApp.getFileById(CONFIG.CSV_FILE_ID);
      if (!pinned.isTrashed()) return pinned;
    } catch (err) {}
  }
  const folder = DriveApp.getFolderById(CONFIG.CSV_FOLDER_ID);
  const files = folder.getFilesByName(CONFIG.CSV_FILE_NAME);
  let newest = null;
  let newestTime = 0;
  while (files.hasNext()) {
    const candidate = files.next();
    if (candidate.isTrashed()) continue;
    const t = candidate.getLastUpdated().getTime();
    if (!newest || t > newestTime) {
      newest = candidate;
      newestTime = t;
    }
  }
  return newest; // Returns null in direct-Sheet mode (no CSV files needed)
}

function getDeletedIdsSheet_() {
  const ss = SpreadsheetApp.openById(CONFIG.DB_SHEET_ID);
  let sheet = ss.getSheetByName(CONFIG.DELETED_TAB_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(CONFIG.DELETED_TAB_NAME);
    sheet.appendRow(['article_id', 'deleted_at']);
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function getDeletedIdsMap_() {
  const sheet = getDeletedIdsSheet_();
  const lastRow = sheet.getLastRow();
  const map = {};
  if (lastRow > 1) {
    const vals = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
    for (let i = 0; i < vals.length; i++) {
      const id = String(vals[i][0] || '').trim();
      if (id) map[id] = true;
    }
  }
  return map;
}


function getPreferencesSheet_() {
  const ss = SpreadsheetApp.openById(CONFIG.DB_SHEET_ID);
  let sheet = ss.getSheetByName(CONFIG.PREFS_TAB_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(CONFIG.PREFS_TAB_NAME);
    sheet.appendRow(PREFS_HEADERS);
    sheet.setFrozenRows(1);
  } else if (sheet.getLastRow() === 0) {
    sheet.appendRow(PREFS_HEADERS);
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function readPreferences_() {
  const sheet = getPreferencesSheet_();
  const lastRow = sheet.getLastRow();
  const tags = [];
  let brief = '';

  if (lastRow > 1) {
    const vals = sheet.getRange(2, 1, lastRow - 1, PREFS_HEADERS.length).getValues();
    for (let i = 0; i < vals.length; i++) {
      const r = vals[i];
      const key = String(r[0] || '').trim();
      const type = String(r[1] || 'tag').trim().toLowerCase();
      if (!key) continue;
      if (type === 'brief' || key.toLowerCase() === 'editorial_brief') {
        brief = String(r[8] || '').trim();
      } else {
        tags.push({
          key: key,
          type: type || 'tag',
          weight: Number(r[2]) || 0,
          likes: Number(r[3]) || 0,
          dislikes: Number(r[4]) || 0,
          saves: Number(r[5]) || 0,
          locked: r[6] === true || String(r[6] || '').trim().toUpperCase() === 'TRUE',
          updated_at: String(r[7] || '').trim(),
          notes: String(r[8] || '').trim()
        });
      }
    }
  }

  tags.sort(function (a, b) {
    if (b.weight !== a.weight) return b.weight - a.weight;
    return a.key.localeCompare(b.key);
  });

  return { tags: tags, brief: brief };
}

function applyTagWeightDelta_(tagsList, deltaWeight, likeDelta, dislikeDelta, saveDelta, reasonNote) {
  const cleaned = (tagsList || []).filter(function (t) {
    return t && t.toLowerCase() !== 'explore';
  });
  if (cleaned.length === 0) return;

  const sheet = getPreferencesSheet_();
  const lastRow = sheet.getLastRow();
  const values = lastRow > 1 ? sheet.getRange(2, 1, lastRow - 1, PREFS_HEADERS.length).getValues() : [];
  const rowIndexByKey = {};
  for (let i = 0; i < values.length; i++) {
    const k = String(values[i][0] || '').trim().toLowerCase();
    const tp = String(values[i][1] || 'tag').trim().toLowerCase();
    if (k && tp !== 'brief') rowIndexByKey[k] = i;
  }

  const nowIso = new Date().toISOString();
  const newRows = [];
  let modifiedExisting = false;

  for (let j = 0; j < cleaned.length; j++) {
    const tag = cleaned[j];
    const lk = tag.toLowerCase();
    if (rowIndexByKey[lk] !== undefined) {
      const row = values[rowIndexByKey[lk]];
      const isLocked = row[6] === true || String(row[6] || '').trim().toUpperCase() === 'TRUE';
      row[3] = Math.max(0, (Number(row[3]) || 0) + (likeDelta || 0));
      row[4] = Math.max(0, (Number(row[4]) || 0) + (dislikeDelta || 0));
      row[5] = Math.max(0, (Number(row[5]) || 0) + (saveDelta || 0));
      if (!isLocked) {
        const nextW = (Number(row[2]) || 0) + (deltaWeight || 0);
        row[2] = Math.max(-10, Math.min(10, nextW));
      }
      row[7] = nowIso;
      if (reasonNote) {
        const existingNote = String(row[8] || '').trim();
        if (existingNote.indexOf(reasonNote) === -1) {
          row[8] = existingNote ? (existingNote + ' · ' + reasonNote).slice(0, 240) : reasonNote;
        }
      }
      modifiedExisting = true;
    } else {
      const initW = Math.max(-10, Math.min(10, deltaWeight || 0));
      newRows.push([
        tag,
        'tag',
        initW,
        Math.max(0, likeDelta || 0),
        Math.max(0, dislikeDelta || 0),
        Math.max(0, saveDelta || 0),
        false,
        nowIso,
        reasonNote || ''
      ]);
      rowIndexByKey[lk] = -1;
    }
  }

  if (modifiedExisting && values.length > 0) {
    sheet.getRange(2, 1, values.length, PREFS_HEADERS.length).setValues(values);
  }
  if (newRows.length > 0) {
    sheet.getRange(sheet.getLastRow() + 1, 1, newRows.length, PREFS_HEADERS.length).setValues(newRows);
  }
}

function upsertPreference_(key, weight, locked, notes) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const cleanKey = String(key || '').trim();
    if (!cleanKey) return { ok: false, error: 'Missing preference key.' };
    const sheet = getPreferencesSheet_();
    const lastRow = sheet.getLastRow();
    const values = lastRow > 1 ? sheet.getRange(2, 1, lastRow - 1, PREFS_HEADERS.length).getValues() : [];
    const nowIso = new Date().toISOString();
    const target = cleanKey.toLowerCase();
    const clampedWeight = Math.max(-10, Math.min(10, Number(weight) || 0));
    let found = false;

    for (let i = 0; i < values.length; i++) {
      const k = String(values[i][0] || '').trim().toLowerCase();
      const tp = String(values[i][1] || 'tag').trim().toLowerCase();
      if (k === target && tp !== 'brief') {
        values[i][2] = clampedWeight;
        if (locked !== undefined) values[i][6] = Boolean(locked);
        values[i][7] = nowIso;
        if (notes !== undefined) values[i][8] = String(notes || '').trim();
        found = true;
        break;
      }
    }

    if (found) {
      sheet.getRange(2, 1, values.length, PREFS_HEADERS.length).setValues(values);
    } else {
      sheet.appendRow([
        cleanKey,
        'tag',
        clampedWeight,
        0,
        0,
        0,
        locked === undefined ? true : Boolean(locked),
        nowIso,
        String(notes || 'Added manually').trim()
      ]);
    }

    return { ok: true, preferences: readPreferences_(), updatedAt: nowIso };
  } finally {
    lock.releaseLock();
  }
}

function deletePreference_(key) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const cleanKey = String(key || '').trim().toLowerCase();
    if (!cleanKey) return { ok: false, error: 'Missing preference key.' };
    const sheet = getPreferencesSheet_();
    const lastRow = sheet.getLastRow();
    if (lastRow > 1) {
      const values = sheet.getRange(2, 1, lastRow - 1, PREFS_HEADERS.length).getValues();
      const kept = values.filter(function (r) {
        const k = String(r[0] || '').trim().toLowerCase();
        const tp = String(r[1] || 'tag').trim().toLowerCase();
        return !(k === cleanKey && tp !== 'brief');
      });
      if (kept.length !== values.length) {
        sheet.getRange(2, 1, lastRow - 1, PREFS_HEADERS.length).clearContent();
        if (kept.length > 0) {
          sheet.getRange(2, 1, kept.length, PREFS_HEADERS.length).setValues(kept);
        }
      }
    }
    return { ok: true, preferences: readPreferences_() };
  } finally {
    lock.releaseLock();
  }
}

function updateEditorialBrief_(briefText) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sheet = getPreferencesSheet_();
    const lastRow = sheet.getLastRow();
    const values = lastRow > 1 ? sheet.getRange(2, 1, lastRow - 1, PREFS_HEADERS.length).getValues() : [];
    const nowIso = new Date().toISOString();
    const cleanBrief = String(briefText || '').trim();
    let found = false;

    for (let i = 0; i < values.length; i++) {
      const k = String(values[i][0] || '').trim().toLowerCase();
      const tp = String(values[i][1] || '').trim().toLowerCase();
      if (tp === 'brief' || k === 'editorial_brief') {
        values[i][7] = nowIso;
        values[i][8] = cleanBrief;
        found = true;
        break;
      }
    }

    if (found) {
      sheet.getRange(2, 1, values.length, PREFS_HEADERS.length).setValues(values);
    } else {
      sheet.appendRow(['editorial_brief', 'brief', 0, 0, 0, 0, false, nowIso, cleanBrief]);
    }
    return { ok: true, preferences: readPreferences_(), updatedAt: nowIso };
  } finally {
    lock.releaseLock();
  }
}

function deleteArticlesOlderThan_(cutoffDateStr) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sheet = getArticlesSheet_();
    const lastRow = sheet.getLastRow();
    if (lastRow <= 1) {
      return { ok: true, deletedCount: 0, keptSavedCount: 0, cutoffDate: cutoffDateStr };
    }

    const values = sheet.getRange(2, 1, lastRow - 1, HEADERS.length).getValues();
    const rowsToKeep = [];
    const deletedRows = [];
    const nowIso = new Date().toISOString();
    let keptSavedCount = 0;

    for (let i = 0; i < values.length; i++) {
      const r = values[i];
      const id = String(r[0] || '').trim();
      const dateStr = r[1] instanceof Date
        ? Utilities.formatDate(r[1], Session.getScriptTimeZone(), 'yyyy-MM-dd')
        : String(r[1] || '').trim();
      const status = normalizeStatus_(r[8]);

      const isOlder = dateStr && /^\d{4}-\d{2}-\d{2}$/.test(dateStr) && dateStr < cutoffDateStr;
      if (isOlder && status !== 'Saved') {
        if (id) deletedRows.push([id, nowIso]);
      } else {
        if (isOlder && status === 'Saved') keptSavedCount++;
        rowsToKeep.push(r);
      }
    }

    if (deletedRows.length > 0) {
      const delSheet = getDeletedIdsSheet_();
      delSheet.getRange(delSheet.getLastRow() + 1, 1, deletedRows.length, 2).setValues(deletedRows);

      // Rewrite Articles tab cleanly (preserves all headers & formatting)
      sheet.getRange(2, 1, lastRow - 1, HEADERS.length).clearContent();
      if (rowsToKeep.length > 0) {
        sheet.getRange(2, 1, rowsToKeep.length, HEADERS.length).setValues(rowsToKeep);
      }
    }

    const payload = getAllArticlesPayload_(null);
    payload.deletedCount = deletedRows.length;
    payload.keptSavedCount = keptSavedCount;
    payload.cutoffDate = cutoffDateStr;
    return payload;
  } finally {
    lock.releaseLock();
  }
}

/**
 * Permanently delete specific article_ids from Articles and record them in DeletedIDs
 * so CSV sync will not re-import them.
 */
function deleteArticlesByIds_(articleIds) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const idSet = {};
    for (let i = 0; i < articleIds.length; i++) {
      const id = String(articleIds[i] || '').trim();
      if (id) idSet[id] = true;
    }
    const targetIds = Object.keys(idSet);
    if (targetIds.length === 0) {
      return { ok: false, error: 'No valid article_ids provided.' };
    }

    const sheet = getArticlesSheet_();
    const lastRow = sheet.getLastRow();
    if (lastRow <= 1) {
      return { ok: true, deletedCount: 0 };
    }

    const values = sheet.getRange(2, 1, lastRow - 1, HEADERS.length).getValues();
    const rowsToKeep = [];
    const deletedRows = [];
    const nowIso = new Date().toISOString();

    for (let i = 0; i < values.length; i++) {
      const r = values[i];
      const id = String(r[0] || '').trim();
      if (id && idSet[id]) {
        deletedRows.push([id, nowIso]);
      } else {
        rowsToKeep.push(r);
      }
    }

    if (deletedRows.length > 0) {
      const delSheet = getDeletedIdsSheet_();
      delSheet.getRange(delSheet.getLastRow() + 1, 1, deletedRows.length, 2).setValues(deletedRows);

      sheet.getRange(2, 1, lastRow - 1, HEADERS.length).clearContent();
      if (rowsToKeep.length > 0) {
        sheet.getRange(2, 1, rowsToKeep.length, HEADERS.length).setValues(rowsToKeep);
      }
    }

    const payload = getAllArticlesPayload_(null);
    payload.deletedCount = deletedRows.length;
    return payload;
  } finally {
    lock.releaseLock();
  }
}

/**
 * Get (or initialize) the Articles tab in the backing Google Sheet.
 */
function getArticlesSheet_() {
  const ss = SpreadsheetApp.openById(CONFIG.DB_SHEET_ID);
  let sheet = ss.getSheetByName(CONFIG.DB_TAB_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(CONFIG.DB_TAB_NAME);
  }
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(HEADERS);
    sheet.setFrozenRows(1);
  } else {
    // Auto-upgrade existing sheets so feedback / feedback_reason columns exist in row 1
    const lastCol = Math.max(sheet.getLastColumn(), HEADERS.length);
    const row1 = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
    let changed = false;
    for (let i = 0; i < HEADERS.length; i++) {
      if (!String(row1[i] || '').trim()) {
        row1[i] = HEADERS[i];
        changed = true;
      }
    }
    if (changed) {
      sheet.getRange(1, 1, 1, row1.length).setValues([row1]);
    }
  }
  return sheet;
}

/**
 * Parse rows from the master CSV (supports both raw text/csv and Google Sheet fallback).
 */
function readMasterCsvRows_(fileArg) {
  const file = fileArg || getCsvFile_();
  if (!file) return [];
  const mime = file.getMimeType();
  let rawRows = [];

  if (mime === MimeType.GOOGLE_SHEETS) {
    const srcSheet = SpreadsheetApp.openById(file.getId()).getSheets()[0];
    rawRows = srcSheet.getDataRange().getValues();
  } else {
    let csvText = file.getBlob().getDataAsString('UTF-8');
    // Strip UTF-8 BOM if present
    if (csvText.charCodeAt(0) === 0xFEFF) {
      csvText = csvText.slice(1);
    }
    if (!csvText.trim()) return [];
    rawRows = Utilities.parseCsv(csvText);
  }

  if (!rawRows || rawRows.length < 2) return [];

  const headerMap = {};
  rawRows[0].forEach(function (col, idx) {
    headerMap[String(col || '').trim().toLowerCase()] = idx;
  });

  const records = [];
  for (let i = 1; i < rawRows.length; i++) {
    const row = rawRows[i];
    const getVal = function (name) {
      const idx = headerMap[name];
      if (idx === undefined || idx >= row.length) return '';
      const val = row[idx];
      if (val instanceof Date) {
        return Utilities.formatDate(val, Session.getScriptTimeZone(), 'yyyy-MM-dd');
      }
      return String(val === null || val === undefined ? '' : val).trim();
    };

    const articleId = getVal('article_id');
    const headline = getVal('headline');
    if (!articleId && !headline) continue;

    records.push({
      article_id: articleId || ('AUTO-' + i + '-' + Utilities.getUuid().slice(0, 8)),
      date: getVal('date'),
      newspaper: getVal('newspaper'),
      category: getVal('category') || 'Uncategorized',
      headline: headline,
      summary: getVal('summary'),
      full_text: getVal('full_text'),
      story_group_id: getVal('story_group_id'),
      status: normalizeStatus_(getVal('status'))
    });
  }
  return records;
}

/**
 * Normalize status values to Pending / Saved / Discarded.
 */
function normalizeStatus_(val) {
  const s = String(val || '').trim().toLowerCase();
  if (s === 'saved') return 'Saved';
  if (s === 'read' || s === 'discarded') return 'Read';
  return 'Pending';
}

/**
 * Normalize feedback values to Like / Dislike / ''.
 */
function normalizeFeedback_(val) {
  const s = String(val || '').trim().toLowerCase();
  if (s === 'like' || s === 'liked') return 'Like';
  if (s === 'dislike' || s === 'disliked') return 'Dislike';
  return '';
}

/**
 * Auto-sync new CSV rows into the backing Google Sheet without overwriting existing swipe states.
 * Safe to run on every GET request or on a 15-minute time-driven trigger.
 */
function syncCsvToSheet() {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sheet = getArticlesSheet_();
    const lastRow = sheet.getLastRow();
    const existingIds = {};

    if (lastRow > 1) {
      const idValues = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
      for (let i = 0; i < idValues.length; i++) {
        const id = String(idValues[i][0] || '').trim();
        if (id) existingIds[id] = true;
      }
    }

    const csvFile = getCsvFile_();
    const nowIso = new Date().toISOString();
    if (!csvFile) {
      return {
        added: 0,
        totalInCsv: 0,
        mode: 'direct-sheet',
        syncedAt: nowIso
      };
    }
    const deletedIds = getDeletedIdsMap_();
    const csvRecords = readMasterCsvRows_(csvFile);
    const rowsToAppend = [];

    for (let i = 0; i < csvRecords.length; i++) {
      const rec = csvRecords[i];
      if (!existingIds[rec.article_id] && !deletedIds[rec.article_id]) {
        existingIds[rec.article_id] = true;
        rowsToAppend.push([
          rec.article_id,
          rec.date,
          rec.newspaper,
          rec.category,
          rec.headline,
          rec.summary,
          rec.full_text,
          rec.story_group_id,
          rec.status || 'Pending',
          nowIso,
          '',
          '',
          ''
        ]);
      }
    }

    if (rowsToAppend.length > 0) {
      sheet
        .getRange(sheet.getLastRow() + 1, 1, rowsToAppend.length, HEADERS.length)
        .setValues(rowsToAppend);
    }

    return {
      added: rowsToAppend.length,
      totalInCsv: csvRecords.length,
      csvFileId: csvFile.getId(),
      csvFileName: csvFile.getName(),
      syncedAt: nowIso
    };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Read all articles from the backing Google Sheet and build API response payload.
 */
function getAllArticlesPayload_(syncMeta) {
  const sheet = getArticlesSheet_();
  const lastRow = sheet.getLastRow();
  const articles = [];
  const categoriesSet = [];
  const categoriesSeen = {};
  const datesSet = [];
  const datesSeen = {};
  const counts = { pending: 0, saved: 0, read: 0, narratives: 0, liked: 0, disliked: 0, total: 0 };

  if (lastRow > 1) {
    const values = sheet.getRange(2, 1, lastRow - 1, HEADERS.length).getValues();
    for (let i = 0; i < values.length; i++) {
      const r = values[i];
      const articleId = String(r[0] || '').trim();
      if (!articleId) continue;

      const dateStr = r[1] instanceof Date
        ? Utilities.formatDate(r[1], Session.getScriptTimeZone(), 'yyyy-MM-dd')
        : String(r[1] || '').trim();
      const category = String(r[3] || 'Uncategorized').trim();
      const status = normalizeStatus_(r[8]);
      const feedback = normalizeFeedback_(r[10]);
      const feedbackReason = feedback === 'Dislike' ? String(r[11] || '').trim() : '';

      if (category && !categoriesSeen[category]) {
        categoriesSeen[category] = true;
        categoriesSet.push(category);
      }
      if (dateStr && !datesSeen[dateStr]) {
        datesSeen[dateStr] = true;
        datesSet.push(dateStr);
      }

      const newspaperVal = String(r[2] || '').trim();
      const storyGroupId = String(r[7] || '').trim();
      const isNarrative = storyGroupId.indexOf('NAR-') === 0 || newspaperVal.indexOf('Living Narrative') === 0 || articleId.indexOf('NAR-') === 0;

      counts.total++;
      if (isNarrative) counts.narratives++;
      if (status === 'Saved') counts.saved++;
      else if (status === 'Read') counts.read++;
      else counts.pending++;
      if (feedback === 'Like') counts.liked++;
      else if (feedback === 'Dislike') counts.disliked++;

      articles.push({
        article_id: articleId,
        date: dateStr,
        newspaper: newspaperVal,
        category: category,
        headline: String(r[4] || '').trim(),
        summary: String(r[5] || '').trim(),
        full_text: String(r[6] || '').trim(),
        story_group_id: storyGroupId,
        is_narrative: isNarrative,
        status: status,
        updated_at: String(r[9] || '').trim(),
        feedback: feedback,
        feedback_reason: feedbackReason,
        tags: String(r[12] || '').trim()
      });
    }
  }

  // Sort dates newest first
  datesSet.sort(function (a, b) { return b.localeCompare(a); });

  return {
    ok: true,
    articles: articles,
    categories: categoriesSet,
    dates: datesSet,
    counts: counts,
    preferences: readPreferences_(),
    sync: syncMeta || null
  };
}

/**
 * Update status for one or more article_ids in the backing Google Sheet.
 */
function updateArticleStatuses_(updates) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sheet = getArticlesSheet_();
    const lastRow = sheet.getLastRow();
    if (lastRow <= 1) {
      return { ok: false, error: 'No articles found in database.' };
    }

    const updateMap = {};
    for (let i = 0; i < updates.length; i++) {
      const item = updates[i];
      if (item && item.article_id) {
        updateMap[String(item.article_id).trim()] = normalizeStatus_(item.status);
      }
    }

    const allValues = sheet.getRange(2, 1, lastRow - 1, HEADERS.length).getValues();
    const statusRange = sheet.getRange(2, 9, lastRow - 1, 2);
    const statusValues = statusRange.getValues();
    const nowIso = new Date().toISOString();
    let updatedCount = 0;
    let prefsTouched = false;

    for (let i = 0; i < allValues.length; i++) {
      const id = String(allValues[i][0] || '').trim();
      if (updateMap[id]) {
        const prevStatus = normalizeStatus_(statusValues[i][0]);
        const nextStatus = updateMap[id];
        statusValues[i][0] = nextStatus;
        statusValues[i][1] = nowIso;
        updatedCount++;

        // Soft +1 boost only when saving a Recommended Reads article
        if (isRecommendedReadCategory_(allValues[i][3])) {
          const artTags = parseTags_(allValues[i][12]);
          if (artTags.length > 0) {
            if (prevStatus !== 'Saved' && nextStatus === 'Saved') {
              applyTagWeightDelta_(artTags, 1, 0, 0, 1, '');
              prefsTouched = true;
            } else if (prevStatus === 'Saved' && nextStatus !== 'Saved') {
              applyTagWeightDelta_(artTags, -1, 0, 0, -1, '');
              prefsTouched = true;
            }
          }
        }
      }
    }

    if (updatedCount > 0) {
      statusRange.setValues(statusValues);
    }

    return {
      ok: true,
      updated: updatedCount,
      updatedAt: nowIso,
      preferences: prefsTouched ? readPreferences_() : undefined
    };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Update feedback (Like / Dislike / '') and optional feedback_reason for one or more article_ids.
 */
function updateArticleFeedback_(updates) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sheet = getArticlesSheet_();
    const lastRow = sheet.getLastRow();
    if (lastRow <= 1) {
      return { ok: false, error: 'No articles found in database.' };
    }

    const updateMap = {};
    for (let i = 0; i < updates.length; i++) {
      const item = updates[i];
      if (item && item.article_id) {
        const fb = normalizeFeedback_(item.feedback);
        const reason = fb === 'Dislike' ? String(item.feedback_reason || '').trim() : '';
        updateMap[String(item.article_id).trim()] = { feedback: fb, reason: reason };
      }
    }

    const allValues = sheet.getRange(2, 1, lastRow - 1, HEADERS.length).getValues();
    // Columns 10..12 = updated_at, feedback, feedback_reason
    const metaRange = sheet.getRange(2, 10, lastRow - 1, 3);
    const metaValues = metaRange.getValues();
    const nowIso = new Date().toISOString();
    let updatedCount = 0;
    let prefsTouched = false;

    for (let i = 0; i < allValues.length; i++) {
      const id = String(allValues[i][0] || '').trim();
      if (updateMap[id]) {
        const prevFb = normalizeFeedback_(metaValues[i][1]);
        const nextFb = updateMap[id].feedback;
        const nextReason = updateMap[id].reason;

        metaValues[i][0] = nowIso;
        metaValues[i][1] = nextFb;
        metaValues[i][2] = nextReason;
        updatedCount++;

        // Strictly govern Recommended Reads preferences; keep BLW/VVIP/Railways/Tenders untouched
        if (isRecommendedReadCategory_(allValues[i][3])) {
          const artTags = parseTags_(allValues[i][12]);
          if (artTags.length > 0 && prevFb !== nextFb) {
            let deltaW = 0, dLike = 0, dDislike = 0;
            if (prevFb === 'Like') { deltaW -= 3; dLike -= 1; }
            else if (prevFb === 'Dislike') { deltaW += 3; dDislike -= 1; }
            if (nextFb === 'Like') { deltaW += 3; dLike += 1; }
            else if (nextFb === 'Dislike') { deltaW -= 3; dDislike += 1; }
            const note = nextFb === 'Dislike' && nextReason ? ('Disliked: ' + nextReason) : '';
            applyTagWeightDelta_(artTags, deltaW, dLike, dDislike, 0, note);
            prefsTouched = true;
          } else if (artTags.length > 0 && nextFb === 'Dislike' && nextReason) {
            applyTagWeightDelta_(artTags, 0, 0, 0, 0, 'Disliked: ' + nextReason);
            prefsTouched = true;
          }
        }
      }
    }

    if (updatedCount > 0) {
      metaRange.setValues(metaValues);
    }

    return {
      ok: true,
      updated: updatedCount,
      updatedAt: nowIso,
      preferences: prefsTouched ? readPreferences_() : undefined
    };
  } finally {
    lock.releaseLock();
  }
}

/**
 * GET endpoint: Auto-syncs CSV -> Sheet and returns all articles as JSON.
 */
function doGet(e) {
  try {
    const params = (e && e.parameter) || {};
    if (!isAuthorized_(params.key)) {
      return jsonResponse_({ ok: false, error: 'Unauthorized: invalid API key.' });
    }
    const skipSync = params.skipSync === '1';
    const syncMeta = skipSync ? null : syncCsvToSheet();
    return jsonResponse_(getAllArticlesPayload_(syncMeta));
  } catch (err) {
    return jsonResponse_({ ok: false, error: err.message || String(err) });
  }
}

/**
 * POST endpoint: Handles swipe status updates, batch updates, and manual sync.
 * Frontend sends Content-Type: text/plain to avoid CORS preflight with Apps Script.
 */
function doPost(e) {
  try {
    const rawBody = (e && e.postData && e.postData.contents) ? e.postData.contents : '{}';
    const body = JSON.parse(rawBody);

    if (!isAuthorized_(body.key)) {
      return jsonResponse_({ ok: false, error: 'Unauthorized: invalid API key.' });
    }

    const action = body.action || '';

    if (action === 'updateStatus') {
      if (!body.article_id || !body.status) {
        return jsonResponse_({ ok: false, error: 'Missing article_id or status.' });
      }
      return jsonResponse_(updateArticleStatuses_([
        { article_id: body.article_id, status: body.status }
      ]));
    }

    if (action === 'batchUpdateStatus') {
      if (!Array.isArray(body.updates) || body.updates.length === 0) {
        return jsonResponse_({ ok: false, error: 'Missing updates array.' });
      }
      return jsonResponse_(updateArticleStatuses_(body.updates));
    }

    if (action === 'updateFeedback') {
      if (!body.article_id) {
        return jsonResponse_({ ok: false, error: 'Missing article_id.' });
      }
      return jsonResponse_(updateArticleFeedback_([
        {
          article_id: body.article_id,
          feedback: body.feedback || '',
          feedback_reason: body.feedback_reason || ''
        }
      ]));
    }

    if (action === 'batchUpdateFeedback') {
      if (!Array.isArray(body.updates) || body.updates.length === 0) {
        return jsonResponse_({ ok: false, error: 'Missing updates array.' });
      }
      return jsonResponse_(updateArticleFeedback_(body.updates));
    }

    if (action === 'sync') {
      const syncMeta = syncCsvToSheet();
      return jsonResponse_(getAllArticlesPayload_(syncMeta));
    }

    if (action === 'deleteArticles') {
      const ids = Array.isArray(body.article_ids)
        ? body.article_ids
        : (body.article_id ? [body.article_id] : []);
      if (ids.length === 0) {
        return jsonResponse_({ ok: false, error: 'Missing article_ids.' });
      }
      return jsonResponse_(deleteArticlesByIds_(ids));
    }

    if (action === 'deleteOlderThan') {
      let cutoffDate = String(body.cutoffDate || '').trim();
      if (!cutoffDate && body.daysAgo !== undefined) {
        const d = new Date();
        d.setDate(d.getDate() - Math.max(0, parseInt(body.daysAgo, 10) || 0));
        cutoffDate = Utilities.formatDate(d, Session.getScriptTimeZone(), 'yyyy-MM-dd');
      }
      if (!/^\d{4}-\d{2}-\d{2}$/.test(cutoffDate)) {
        return jsonResponse_({ ok: false, error: 'Invalid cutoffDate or daysAgo.' });
      }
      return jsonResponse_(deleteArticlesOlderThan_(cutoffDate));
    }

    if (action === 'updatePreference') {
      return jsonResponse_(upsertPreference_(body.topic || body.prefKey, body.weight, body.locked, body.notes));
    }

    if (action === 'deletePreference') {
      return jsonResponse_(deletePreference_(body.topic || body.prefKey));
    }

    if (action === 'updateBrief') {
      return jsonResponse_(updateEditorialBrief_(body.brief));
    }

    return jsonResponse_({ ok: false, error: 'Unknown action: ' + action });
  } catch (err) {
    return jsonResponse_({ ok: false, error: err.message || String(err) });
  }
}

/**
 * Run this once manually in the Apps Script editor to authorize Drive + Sheets access
 * and verify that syncing works cleanly.
 */
function setupAndTestSync() {
  const result = syncCsvToSheet();
  Logger.log('Sync complete: ' + JSON.stringify(result));
}