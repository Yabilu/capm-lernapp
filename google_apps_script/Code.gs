/**
 * CAPM Master Lern-App – Serverless Google Apps Script Backend
 * -------------------------------------------------------------
 * Single Source of Truth: Dieses Google Sheet (Blätter 01–07).
 * Sicherheit: Alle Lese- und Schreibzugriffe prüfen das persönliche SYNC_TOKEN
 * aus den Skripteigenschaften (Projekteinstellungen -> Skripteigenschaften).
 *
 * WICHTIG: Niemals das SYNC_TOKEN hart in diesen Code schreiben!
 */

const SHEET_VIDEO = '02_Video_Fragen';
const SHEET_ONLINE = '03_Online_und_Zusatzfragen';
const SHEET_COURSERA = '04_Coursera_Wissensmapping';
const SHEET_FORMULAS = '05_Formeln_und_Spickzettel';
const SHEET_PROGRESS = '06_App_Progress';
const SHEET_RESEARCH = '07_PMI_Recherche';

function jsonResponse_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function constantTimeEquals_(a, b) {
  const sa = String(a || '');
  const sb = String(b || '');
  const maxLen = Math.max(sa.length, sb.length);
  let diff = sa.length ^ sb.length;
  for (let i = 0; i < maxLen; i++) {
    const ca = i < sa.length ? sa.charCodeAt(i) : 0;
    const cb = i < sb.length ? sb.charCodeAt(i) : 0;
    diff |= (ca ^ cb);
  }
  return diff === 0 && sa.length > 0;
}

function verifyToken_(providedToken) {
  const expected = PropertiesService.getScriptProperties().getProperty('SYNC_TOKEN');
  if (!expected || !String(expected).trim()) {
    console.error('SYNC_TOKEN fehlt in den Skripteigenschaften.');
    return { ok: false, error: 'Nicht autorisiert.' };
  }
  const provided = typeof providedToken === 'string' ? providedToken.trim() : '';
  if (!constantTimeEquals_(provided, String(expected).trim())) {
    return { ok: false, error: 'Nicht autorisiert.' };
  }
  return { ok: true };
}

function toBool_(val) {
  if (typeof val === 'boolean') return val;
  const s = String(val || '').trim().toLowerCase();
  return s === 'true' || s === '1' || s === 'ja' || s === 'yes';
}

function readTable_(ss, sheetName) {
  const sh = ss.getSheetByName(sheetName);
  if (!sh) return [];
  const data = sh.getDataRange().getValues();
  if (data.length < 2) return [];
  const headers = data[0].map(h => String(h || '').trim());
  const rows = [];
  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    if (row.every(cell => cell === '' || cell === null)) continue;
    const obj = {};
    for (let c = 0; c < headers.length; c++) {
      if (headers[c]) obj[headers[c]] = row[c];
    }
    rows.push(obj);
  }
  return rows;
}

function normalizeKategorie_(val, lernstatus) {
  const n = Number(val);
  if (n === 1 || n === 2 || n === 3) return n;
  return String(lernstatus || '') === 'Sicher' ? 2 : 1;
}

function findOrCreateCol_(sheet, headerName) {
  if (!sheet || sheet.getLastRow() === 0) return -1;
  const lastCol = Math.max(1, sheet.getLastColumn());
  const headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
  for (let i = 0; i < headers.length; i++) {
    if (String(headers[i] || '').trim().toLowerCase() === headerName.toLowerCase()) {
      return i + 1;
    }
  }
  const newCol = lastCol + 1;
  sheet.getRange(1, newCol).setValue(headerName);
  return newCol;
}

/**
 * GET ?token=<SYNC_TOKEN>
 * Liefert das komplette Bootstrap-JSON identisch zum lokalen /api/bootstrap Endpunkt.
 */
function readAllDataResponse_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

    // 1. Fortschritt aus 06_App_Progress laden
    const progressMap = {};
    readTable_(ss, SHEET_PROGRESS).forEach(r => {
      const id = String(r.ID || '').trim();
      if (!id) return;
      progressMap[id] = {
        lernstatus: String(r.lernstatus || 'Offen'),
        fehlerzaehler: Number(r.fehlerzaehler || 0),
        attempts: Number(r.attempts || 0),
        correct_count: Number(r.correct_count || 0),
        last_answer: String(r.last_answer || ''),
        user_flagged: toBool_(r.user_flagged),
        user_override_answer: String(r.user_override_answer || ''),
        user_override_resolved: toBool_(r.user_override_resolved),
        user_note: String(r.user_note || ''),
        updated_at: String(r.updated_at || ''),
        kategorie: normalizeKategorie_(r.Kategorie !== undefined ? r.Kategorie : r.kategorie, r.lernstatus),
      };
    });

    // 2. PMI-Recherche aus 07_PMI_Recherche laden
    const researchMap = {};
    readTable_(ss, SHEET_RESEARCH).forEach(r => {
      const mid = String(r.master_id || '').trim();
      if (!mid) return;
      researchMap[mid] = {
        master_id: mid,
        video_id: String(r.video_id || ''),
        question_nr: Number(r.question_nr || 0),
        video_answer: String(r.video_answer || ''),
        verdict: String(r.verdict || ''),
        best_exam_pick: String(r.best_exam_pick || ''),
        confidence: String(r.confidence || ''),
        pmi_standard_ref: String(r.pmi_standard_ref || ''),
        research_summary_de: String(r.research_summary_de || ''),
        exam_trap_warning_de: String(r.exam_trap_warning_de || ''),
      };
    });

    const defaultProgress = (rowStatus, rowErrors, rowNote, rowKategorie) => ({
      lernstatus: String(rowStatus || 'Offen'),
      fehlerzaehler: Number(rowErrors || 0),
      attempts: 0,
      correct_count: 0,
      last_answer: '',
      user_flagged: false,
      user_override_answer: '',
      user_override_resolved: false,
      user_note: String(rowNote || ''),
      updated_at: '',
      kategorie: normalizeKategorie_(rowKategorie, rowStatus),
    });

    const questions = [];

    const INACTIVE_STATUSES = { DUPLIKAT: true, DEAKTIVIERT: true, UNBRAUCHBAR: true };

    // 3. Video-Fragen (Blatt 02)
    readTable_(ss, SHEET_VIDEO).forEach(r => {
      const id = String(r.ID || '').trim();
      if (!id) return;
      const rowStatus = String(r.Status || 'AKTIV').trim().toUpperCase();
      if (INACTIVE_STATUSES[rowStatus]) return;
      const asrRaw = String(r.ASR_Korrekturen || '').trim();
      const prog = progressMap[id] || defaultProgress(r.Lernstatus, r.Fehlerzaehler, r.Notizen, r.Kategorie);
      questions.push({
        id: id,
        status: rowStatus || 'AKTIV',
        source_type: 'video',
        video_title: String(r.Video_Titel || ''),
        question_nr: Number(r.Frage_Nr || 0),
        herkunft_typ: 'YouTube-Video',
        quelle_url: String(r.Video_URL || ''),
        capm_domain: String(r.CAPM_Domaene || ''),
        subtopic: String(r.Unterthema || ''),
        question_en: String(r.Frage_EN || ''),
        option_a: String(r.Option_A || ''),
        option_b: String(r.Option_B || ''),
        option_c: String(r.Option_C || ''),
        option_d: String(r.Option_D || ''),
        default_answer: String(r.Video_Antwort || '').trim(),
        faktencheck_status: String(r.Faktencheck_Status || 'OK'),
        faktencheck_korrektur: String(r.Faktencheck_Korrektur || ''),
        faktencheck_begruendung: String(r.Faktencheck_Begruendung || ''),
        explanation_en: String(r.Erklaerung_EN || ''),
        question_de: String(r.frage_de || ''),
        option_a_de: String(r.option_a_de || ''),
        option_b_de: String(r.option_b_de || ''),
        option_c_de: String(r.option_c_de || ''),
        option_d_de: String(r.option_d_de || ''),
        explanation_de: String(r.erklaerung_de || ''),
        kernregel_de: String(r.Kernregel_DE || ''),
        asr_korrekturen: asrRaw ? asrRaw.split(';').map(s => s.trim()).filter(Boolean) : [],
        pmi_research: researchMap[id] || null,
        progress: prog,
      });
    });

    // 4. Online- & Zusatzfragen (Blatt 03)
    readTable_(ss, SHEET_ONLINE).forEach(r => {
      const id = String(r.ID || '').trim();
      if (!id) return;
      const rowStatus = String(r.Status || 'AKTIV').trim().toUpperCase();
      if (INACTIVE_STATUSES[rowStatus]) return;
      const prog = progressMap[id] || defaultProgress(r.Lernstatus, r.Fehlerzaehler, r.Notizen, r.Kategorie);
      questions.push({
        id: id,
        status: rowStatus || 'AKTIV',
        source_type: 'online',
        video_title: String(r.Herkunft_Typ || 'Online-Quelle'),
        question_nr: null,
        herkunft_typ: String(r.Herkunft_Typ || 'Online-Quelle'),
        quelle_url: String(r.Quelle_URL || ''),
        capm_domain: String(r.CAPM_Domaene || ''),
        subtopic: String(r.Unterthema || ''),
        question_en: String(r.Frage_EN || ''),
        option_a: String(r.Option_A || ''),
        option_b: String(r.Option_B || ''),
        option_c: String(r.Option_C || ''),
        option_d: String(r.Option_D || ''),
        default_answer: String(r.Richtige_Antwort || '').trim(),
        faktencheck_status: String(r.Faktencheck_Status || 'OK'),
        faktencheck_korrektur: String(r.Faktencheck_Korrektur || ''),
        faktencheck_begruendung: String(r.Faktencheck_Begruendung || ''),
        explanation_en: String(r.Erklaerung_EN || ''),
        question_de: String(r.frage_de || ''),
        option_a_de: String(r.option_a_de || ''),
        option_b_de: String(r.option_b_de || ''),
        option_c_de: String(r.option_c_de || ''),
        option_d_de: String(r.option_d_de || ''),
        explanation_de: String(r.erklaerung_de || ''),
        kernregel_de: String(r.Kernregel_DE || ''),
        asr_korrekturen: [],
        pmi_research: null,
        progress: prog,
      });
    });

    // 5. Coursera-Mapping (Blatt 04)
    const coursera = readTable_(ss, SHEET_COURSERA).map(r => ({
      quelldatei: String(r.Quelldatei || ''),
      capm_domaene: String(r.CAPM_Domaene || ''),
      relevanz: String(r.Relevanz || ''),
      kernaussage_fuer_capm: String(r.Kernaussage_fuer_CAPM || ''),
      pmi_vs_google_hinweis: String(r.PMI_vs_Google_Hinweis || ''),
    }));

    // 6. Formeln & Spickzettel (Blatt 05)
    const formulas = readTable_(ss, SHEET_FORMULAS).map(r => ({
      typ: String(r.Typ || 'Formel'),
      domain: String(r.Domain || 'Alle'),
      kategorie: String(r.Kategorie || ''),
      kennzahl: String(r['Kennzahl / Begriff'] || ''),
      formel: String(r['Formel / Definition'] || r.Formel || ''),
      interpretation: String(r['Interpretation / Prüfungsregel'] || ''),
      beispiel: String(r.Kurzbeispiel || ''),
    }));

    return jsonResponse_({
      ok: true,
      mode: 'google-sheets',
      synced_at: new Date().toISOString(),
      questions: questions,
      videos: [],
      coursera: coursera,
      formulas: formulas,
    });
}

// Fallback GET (empfohlen: POST { action: "read", token })
function doGet(e) {
  try {
    const token = (e && e.parameter && e.parameter.token) || '';
    const auth = verifyToken_(token);
    if (!auth.ok) return jsonResponse_(auth);
    return readAllDataResponse_();
  } catch (err) {
    console.error('doGet Fehler:', err);
    return jsonResponse_({ ok: false, error: 'Interner Serverfehler bei der Verarbeitung.' });
  }
}

/**
 * POST (Content-Type: text/plain mit JSON-Body, CORS-preflight-frei)
 * Body: { token: "...", updates: [ { id: "VID-001", lernstatus: "Sicher", ... } ] }
 *       oder einzelnes Update { token: "...", id: "VID-001", ... }
 */
function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    const raw = (e && e.postData && e.postData.contents) || '{}';
    const body = JSON.parse(raw);
    const token = body.token || (e && e.parameter && e.parameter.token) || '';
    const auth = verifyToken_(token);
    if (!auth.ok) return jsonResponse_(auth);

    if (body.action === 'read') {
      return readAllDataResponse_();
    }

    const updates = Array.isArray(body.updates) ? body.updates : (body.id ? [body] : []);
    if (!updates.length) {
      return jsonResponse_({ ok: true, updated: 0, synced_at: new Date().toISOString() });
    }

    lock.waitLock(15000);
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const progSheet = ss.getSheetByName(SHEET_PROGRESS) || ss.insertSheet(SHEET_PROGRESS);

    // Sicherstellen, dass Kopfzeile in 06_App_Progress existiert (inkl. Kategorie)
    const progHeaders = [
      'ID', 'lernstatus', 'fehlerzaehler', 'attempts', 'correct_count',
      'last_answer', 'user_flagged', 'user_override_answer',
      'user_override_resolved', 'user_note', 'updated_at', 'Kategorie'
    ];
    if (progSheet.getLastRow() === 0) {
      progSheet.appendRow(progHeaders);
    } else if (progSheet.getLastColumn() < progHeaders.length) {
      progSheet.getRange(1, 1, 1, progHeaders.length).setValues([progHeaders]);
    }

    // Bestehende Zeilen-Indizes in 06_App_Progress indexieren
    const progValues = progSheet.getDataRange().getValues();
    const progRowIndex = {};
    for (let i = 1; i < progValues.length; i++) {
      const id = String(progValues[i][0] || '').trim();
      if (id) progRowIndex[id] = i + 1;
    }

    // Zeilen-Indizes & Kategorie-Spalten in 02_Video_Fragen und 03_Online_und_Zusatzfragen indexieren
    const vidSheet = ss.getSheetByName(SHEET_VIDEO);
    const onlSheet = ss.getSheetByName(SHEET_ONLINE);
    const vidRowIndex = buildIdIndex_(vidSheet);
    const onlRowIndex = buildIdIndex_(onlSheet);
    const vidKatCol = vidSheet ? findOrCreateCol_(vidSheet, 'Kategorie') : -1;
    const onlKatCol = onlSheet ? findOrCreateCol_(onlSheet, 'Kategorie') : -1;

    const nowIso = new Date().toISOString();
    let updatedCount = 0;

    updates.forEach(item => {
      const id = String(item.id || '').trim();
      if (!id) return;

      const existingRow = progRowIndex[id];
      const prev = existingRow ? progSheet.getRange(existingRow, 1, 1, progHeaders.length).getValues()[0] : null;
      const nextStatus = item.lernstatus !== undefined ? item.lernstatus : (prev ? prev[1] : 'Offen');
      const rawKat = item.kategorie !== undefined ? item.kategorie : (item.Kategorie !== undefined ? item.Kategorie : (prev ? prev[11] : undefined));
      const nextKat = normalizeKategorie_(rawKat, nextStatus);

      const merged = [
        id,
        nextStatus,
        item.fehlerzaehler !== undefined ? Number(item.fehlerzaehler) : (prev ? Number(prev[2] || 0) : 0),
        item.attempts !== undefined ? Number(item.attempts) : (prev ? Number(prev[3] || 0) : 0),
        item.correct_count !== undefined ? Number(item.correct_count) : (prev ? Number(prev[4] || 0) : 0),
        item.last_answer !== undefined ? item.last_answer : (prev ? prev[5] : ''),
        item.user_flagged !== undefined ? Boolean(item.user_flagged) : (prev ? toBool_(prev[6]) : false),
        item.user_override_answer !== undefined ? item.user_override_answer : (prev ? prev[7] : ''),
        item.user_override_resolved !== undefined ? Boolean(item.user_override_resolved) : (prev ? toBool_(prev[8]) : false),
        item.user_note !== undefined ? item.user_note : (prev ? prev[9] : ''),
        item.updated_at || nowIso,
        nextKat,
      ];

      if (existingRow) {
        progSheet.getRange(existingRow, 1, 1, progHeaders.length).setValues([merged]);
      } else {
        progSheet.appendRow(merged);
        progRowIndex[id] = progSheet.getLastRow();
      }

      // Live-Spiegelung in 02_Video_Fragen (Spalten R=18, S=19, T=20 + Kategorie) bzw. 03_Online (P=16, Q=17, R=18 + Kategorie)
      const noteParts = [];
      if (merged[7]) noteParts.push('[Eigene Antwort: ' + merged[7] + ']');
      if (merged[6]) noteParts.push('[Vom Nutzer markiert]');
      if (merged[9]) noteParts.push(String(merged[9]));
      const mirrorNote = noteParts.join(' ');

      if (vidSheet && vidRowIndex[id]) {
        vidSheet.getRange(vidRowIndex[id], 18, 1, 3).setValues([[merged[1], merged[2], mirrorNote]]);
        if (vidKatCol > 0) vidSheet.getRange(vidRowIndex[id], vidKatCol).setValue(nextKat);
      } else if (onlSheet && onlRowIndex[id]) {
        onlSheet.getRange(onlRowIndex[id], 16, 1, 3).setValues([[merged[1], merged[2], mirrorNote]]);
        if (onlKatCol > 0) onlSheet.getRange(onlRowIndex[id], onlKatCol).setValue(nextKat);
      }
      updatedCount++;
    });

    return jsonResponse_({ ok: true, updated: updatedCount, synced_at: nowIso });
  } catch (err) {
    console.error('doPost Fehler:', err);
    return jsonResponse_({ ok: false, error: 'Interner Serverfehler bei der Verarbeitung.' });
  } finally {
    try { lock.releaseLock(); } catch (_) {}
  }
}

function buildIdIndex_(sheet) {
  const map = {};
  if (!sheet || sheet.getLastRow() < 2) return map;
  const colA = sheet.getRange(2, 1, sheet.getLastRow() - 1, 1).getValues();
  for (let i = 0; i < colA.length; i++) {
    const id = String(colA[i][0] || '').trim();
    if (id) map[id] = i + 2;
  }
  return map;
}
