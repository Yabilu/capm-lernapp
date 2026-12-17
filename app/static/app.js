"use strict";

const IS_LOCAL_HOST = ["localhost", "127.0.0.1"].includes(window.location.hostname);
const STORAGE_KEYS = {
  THEME: "capm_theme",
  LANG: "capm_lang",
  SCRIPT_URL: "capm_sheets_url",
  SYNC_TOKEN: "capm_sheets_token",
  CACHE_DATA: "capm_cached_bootstrap_v1",
  OFFLINE_QUEUE: "capm_offline_queue_v1",
  LAST_SYNC: "capm_last_sync_iso",
  RECENT_SEEN: "capm_recent_seen_v1",
};

const STATE = {
  mode: IS_LOCAL_HOST ? "local" : "sheets",
  lang: localStorage.getItem("capm_lang") || "EN",
  questions: [],
  videos: [],
  coursera: [],
  formulas: [],
  filtered: [],
  quizIndex: 0,
  answeredCurrent: false,
  selectedOption: null,
  reviewFiltered: [],
  reviewSelectedId: null,
  exam: null,
  examTimerId: null,
  syncing: false,
};

const ECO_WEIGHTS = [
  { domain: "Fundamentals & Core Concepts", weight: 0.36 },
  { domain: "Business Analysis Frameworks", weight: 0.27 },
  { domain: "Agile Frameworks", weight: 0.20 },
  { domain: "Predictive Methodologies", weight: 0.17 },
];

const $ = (sel) => document.querySelector(sel);
const $$ = (sel) => Array.from(document.querySelectorAll(sel));

function esc(str) {
  return String(str ?? "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&#39;");
}

function safeHttpUrl(rawUrl) {
  const s = String(rawUrl ?? "").trim();
  if (!s) return null;
  try {
    const parsed = new URL(s);
    if (parsed.protocol === "http:" || parsed.protocol === "https:") {
      return parsed.href;
    }
  } catch (_) {
    return null;
  }
  return null;
}

function loadRecentSeen() {
  try {
    const arr = JSON.parse(localStorage.getItem(STORAGE_KEYS.RECENT_SEEN) || "[]");
    return Array.isArray(arr) ? arr : [];
  } catch (_) {
    return [];
  }
}

function recordRecentSeen(qid) {
  if (!qid) return;
  try {
    const list = loadRecentSeen().filter((id) => id !== qid);
    list.push(qid);
    while (list.length > 45) list.shift();
    localStorage.setItem(STORAGE_KEYS.RECENT_SEEN, JSON.stringify(list));
  } catch (_) {}
}

function showToast(msg, duration = 2600) {
  const el = $("#toast");
  el.textContent = msg;
  el.classList.remove("hidden");
  clearTimeout(showToast._t);
  showToast._t = setTimeout(() => el.classList.add("hidden"), duration);
}

function getEffectiveAnswer(q) {
  return q.progress.user_override_answer || q.default_answer;
}

function isDisputed(q) {
  return q.faktencheck_status !== "OK" || q.progress.user_flagged;
}

function getOptionText(q, letter) {
  const useDe = STATE.lang === "DE" && !q._showOriginalEn;
  const deMap = { A: q.option_a_de, B: q.option_b_de, C: q.option_c_de, D: q.option_d_de };
  const enMap = { A: q.option_a, B: q.option_b, C: q.option_c, D: q.option_d };
  return (useDe && deMap[letter]) || enMap[letter] || "";
}

function getQuestionText(q) {
  return (STATE.lang === "DE" && !q._showOriginalEn && q.question_de) || q.question_en || "";
}

function getExplanationText(q) {
  return (STATE.lang === "DE" && !q._showOriginalEn && q.explanation_de) || q.explanation_en || "";
}

function updateLangButton() {
  const btn = $("#btnLang");
  if (btn) btn.textContent = STATE.lang === "DE" ? "🌐 DE" : "🌐 EN";
}

// ---------- STORAGE / OFFLINE QUEUE ----------
function getSheetsConfig() {
  return {
    url: (localStorage.getItem(STORAGE_KEYS.SCRIPT_URL) || "").trim(),
    token: (localStorage.getItem(STORAGE_KEYS.SYNC_TOKEN) || "").trim(),
  };
}

function loadOfflineQueue() {
  try {
    return JSON.parse(localStorage.getItem(STORAGE_KEYS.OFFLINE_QUEUE) || "{}");
  } catch (_) {
    return {};
  }
}

function saveOfflineQueue(queueObj) {
  localStorage.setItem(STORAGE_KEYS.OFFLINE_QUEUE, JSON.stringify(queueObj));
  updateSyncPill();
}

function saveBootstrapCache() {
  try {
    localStorage.setItem(
      STORAGE_KEYS.CACHE_DATA,
      JSON.stringify({
        questions: STATE.questions,
        coursera: STATE.coursera,
        formulas: STATE.formulas,
        cached_at: new Date().toISOString(),
      })
    );
  } catch (_) {
    // Ignore quota errors
  }
}

function loadBootstrapCache() {
  try {
    return JSON.parse(localStorage.getItem(STORAGE_KEYS.CACHE_DATA) || "null");
  } catch (_) {
    return null;
  }
}

function formatTimeShort(iso) {
  if (!iso) return "noch nie";
  try {
    return new Date(iso).toLocaleString("de-DE", {
      day: "2-digit",
      month: "2-digit",
      hour: "2-digit",
      minute: "2-digit",
    });
  } catch (_) {
    return iso;
  }
}

function updateSyncPill() {
  const pill = $("#syncStatusPill");
  const queueCount = Object.keys(loadOfflineQueue()).length;
  const lastSync = localStorage.getItem(STORAGE_KEYS.LAST_SYNC);

  if (STATE.mode === "local") {
    pill.textContent = "💻 Lokal";
    pill.className = "pill pill-ok sync-badge";
    $("#btnSyncNow").textContent = "📊 Excel-Sync";
    return;
  }

  $("#btnSyncNow").textContent = STATE.syncing ? "⏳ Sync..." : "🔄 Sync";
  const cfg = getSheetsConfig();
  if (!cfg.url || !cfg.token) {
    pill.textContent = "⚠ Nicht verbunden";
    pill.className = "pill pill-warn sync-badge";
    return;
  }
  if (!navigator.onLine) {
    pill.textContent = queueCount > 0 ? `📴 Offline (${queueCount} offen)` : "📴 Offline-Cache";
    pill.className = "pill pill-warn sync-badge";
    return;
  }
  if (queueCount > 0) {
    pill.textContent = `⏳ ${queueCount} ausstehend`;
    pill.className = "pill pill-warn sync-badge";
    return;
  }
  pill.textContent = `☁️ Sync ${formatTimeShort(lastSync)}`;
  pill.className = "pill pill-ok sync-badge";
}

function mergePendingQueueIntoState() {
  const queue = loadOfflineQueue();
  const ids = Object.keys(queue);
  if (!ids.length) return;
  const byId = new Map(STATE.questions.map((q) => [q.id, q]));
  ids.forEach((qid) => {
    const q = byId.get(qid);
    if (q) Object.assign(q.progress, queue[qid]);
  });
}

async function flushOfflineQueue(silent = false) {
  if (STATE.mode !== "sheets") return true;
  const cfg = getSheetsConfig();
  if (!cfg.url || !cfg.token || !navigator.onLine) return false;

  const queue = loadOfflineQueue();
  const updates = Object.entries(queue).map(([id, fields]) => ({ id, ...fields }));
  if (!updates.length) return true;

  STATE.syncing = true;
  updateSyncPill();
  try {
    const res = await fetch(cfg.url, {
      method: "POST",
      headers: { "Content-Type": "text/plain;charset=utf-8" },
      body: JSON.stringify({ token: cfg.token, updates }),
    });
    const data = await res.json();
    if (!data.ok) throw new Error(data.error || "Sync fehlgeschlagen");

    saveOfflineQueue({});
    localStorage.setItem(STORAGE_KEYS.LAST_SYNC, data.synced_at || new Date().toISOString());
    if (!silent) showToast(`☁️ ${updates.length} Änderungen mit Google Sheet synchronisiert!`);
    return true;
  } catch (err) {
    if (!silent) showToast("Sync-Fehler (bleibt in Offline-Warteschlange): " + err.message, 3600);
    return false;
  } finally {
    STATE.syncing = false;
    updateSyncPill();
  }
}

async function syncFromGoogleSheets(silent = false) {
  const cfg = getSheetsConfig();
  if (!cfg.url || !cfg.token) {
    $("#setupBanner").classList.remove("hidden");
    updateSyncPill();
    return false;
  }

  // First flush any pending local changes so nothing gets overwritten
  await flushOfflineQueue(true);

  if (!navigator.onLine) {
    if (!silent) showToast("Offline – nutze lokal zwischengespeicherte Fragen.");
    updateSyncPill();
    return false;
  }

  STATE.syncing = true;
  updateSyncPill();
  try {
    const prevCurrentId =
      silent && STATE.filtered.length > 0 ? STATE.filtered[STATE.quizIndex]?.id : null;

    let res = await fetch(cfg.url, {
      method: "POST",
      headers: { "Content-Type": "text/plain;charset=utf-8" },
      body: JSON.stringify({ action: "read", token: cfg.token }),
    });
    let data = await res.json();
    if (
      (data && data.ok && !Array.isArray(data.questions)) ||
      (data && !data.ok && /unknown action/i.test(String(data.error || "")))
    ) {
      const sep = cfg.url.includes("?") ? "&" : "?";
      res = await fetch(`${cfg.url}${sep}token=${encodeURIComponent(cfg.token)}`);
      data = await res.json();
    }
    if (!data.ok) throw new Error(data.error || "Konnte Google Sheet nicht laden");

    STATE.questions = (data.questions || []).filter(isActiveQuestion).map(normalizeQuestion);
    STATE.coursera = data.coursera || [];
    STATE.formulas = data.formulas || [];
    mergePendingQueueIntoState();
    saveBootstrapCache();

    localStorage.setItem(STORAGE_KEYS.LAST_SYNC, data.synced_at || new Date().toISOString());
    $("#setupBanner").classList.add("hidden");
    updateReviewBadge();
    applyQuizFilters(prevCurrentId);
    renderReviewTab();
    renderDashboardTab();
    if (!silent) showToast(`☁️ ${STATE.questions.length} Fragen aus Google Sheet synchronisiert!`);
    return true;
  } catch (err) {
    if (!silent) showToast("Google Sheets Fehler: " + err.message, 4200);
    return false;
  } finally {
    STATE.syncing = false;
    updateSyncPill();
  }
}

async function saveProgress(q, patch) {
  const nowIso = new Date().toISOString();
  Object.assign(q.progress, patch, { updated_at: nowIso });

  if (STATE.mode === "local") {
    try {
      const res = await fetch("/api/progress", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ id: q.id, ...patch }),
      });
      if (!res.ok) showToast("Fehler beim lokalen Speichern!");
    } catch (_) {
      showToast("Lokaler Server nicht erreichbar!");
    }
    updateReviewBadge();
    return;
  }

  // Sheets / PWA mode: instant local cache + offline queue + background sync
  const queue = loadOfflineQueue();
  queue[q.id] = { ...(queue[q.id] || {}), ...q.progress };
  saveOfflineQueue(queue);
  saveBootstrapCache();
  updateReviewBadge();

  if (navigator.onLine) {
    flushOfflineQueue(true);
  }
}

const INACTIVE_QUESTION_STATUSES = new Set(["DUPLIKAT", "DEAKTIVIERT", "UNBRAUCHBAR"]);
function isActiveQuestion(q) {
  const st = String((q && q.status) || "AKTIV").trim().toUpperCase();
  return !INACTIVE_QUESTION_STATUSES.has(st);
}

function getQuestionKategorie(q) {
  const raw = Number(q?.progress?.kategorie);
  if (raw === 1 || raw === 2 || raw === 3) return raw;
  return q?.progress?.lernstatus === "Sicher" ? 2 : 1;
}

function normalizeQuestion(q) {
  if (!q.progress) q.progress = {};
  q.progress.kategorie = getQuestionKategorie(q);
  return q;
}

function isUnsureBlocked(q) {
  return Boolean(q?.progress?.user_flagged || q?.progress?.lernstatus === "Unsicher");
}

function computeNextKategorie(currentKat, isRight, unsureBlocked) {
  const cur = currentKat === 1 || currentKat === 2 || currentKat === 3 ? currentKat : 1;
  if (isRight) {
    if (unsureBlocked) return cur;
    return Math.min(3, cur + 1);
  }
  return Math.max(1, cur - 1);
}

function updateReviewBadge() {
  const unresolved = STATE.questions.filter(
    (q) => isDisputed(q) && !q.progress.user_override_resolved
  ).length;
  const badge = $("#reviewCountBadge");
  badge.textContent = unresolved;
  badge.className = unresolved > 0 ? "pill pill-warn" : "pill pill-ok";
}

// ---------- BOOTSTRAP ----------
async function init() {
  if (localStorage.getItem(STORAGE_KEYS.THEME) === "dark") {
    document.body.classList.add("dark");
  }
  updateLangButton();

  // Register PWA Service Worker
  if ("serviceWorker" in navigator) {
    navigator.serviceWorker.register("./sw.js").catch(() => {});
  }

  bindEvents();

  if (IS_LOCAL_HOST) {
    try {
      const res = await fetch("/api/bootstrap");
      if (res.ok) {
        const data = await res.json();
        STATE.mode = "local";
        STATE.questions = (data.questions || []).filter(isActiveQuestion).map(normalizeQuestion);
        STATE.videos = data.videos || [];
        STATE.coursera = data.coursera || [];
        STATE.formulas = data.formulas || [];
        updateSyncPill();
        updateReviewBadge();
        applyQuizFilters();
        renderReviewTab();
        renderDashboardTab();
        return;
      }
    } catch (_) {
      // Fallback to sheets mode if localhost without Python backend
      STATE.mode = "sheets";
    }
  }

  // Serverless Google Sheets + Offline Cache mode
  STATE.mode = "sheets";
  const cached = loadBootstrapCache();
  if (cached && Array.isArray(cached.questions) && cached.questions.length) {
    STATE.questions = cached.questions.filter(isActiveQuestion).map(normalizeQuestion);
    STATE.coursera = cached.coursera || [];
    STATE.formulas = cached.formulas || [];
    mergePendingQueueIntoState();
    updateReviewBadge();
    applyQuizFilters();
    renderReviewTab();
    renderDashboardTab();
  }

  const cfg = getSheetsConfig();
  if (!cfg.url || !cfg.token) {
    $("#setupBanner").classList.remove("hidden");
    updateSyncPill();
  } else {
    updateSyncPill();
    await syncFromGoogleSheets(Boolean(cached));
  }
}

function openSyncModal() {
  const cfg = getSheetsConfig();
  $("#inputScriptUrl").value = cfg.url;
  $("#inputSyncToken").value = cfg.token;
  const queueLen = Object.keys(loadOfflineQueue()).length;
  const lastSync = formatTimeShort(localStorage.getItem(STORAGE_KEYS.LAST_SYNC));
  $("#syncMetaBox").innerHTML = `
    <div><b>Modus:</b> ${STATE.mode === "local" ? "Lokaler Python-Server (localhost)" : "Serverlos (Google Sheets + Offline-Cache)"}</div>
    <div><b>Geladene Fragen:</b> ${STATE.questions.length} · <b>Offline-Warteschlange:</b> ${queueLen}</div>
    <div><b>Zuletzt synchronisiert:</b> ${esc(lastSync)}</div>
  `;
  $("#syncModal").classList.remove("hidden");
}

function closeSyncModal() {
  $("#syncModal").classList.add("hidden");
}

function buildCoachExportMarkdown() {
  const flagged = STATE.questions.filter(
    (q) =>
      q.progress.user_flagged ||
      (q.faktencheck_status !== "OK" && !q.progress.user_override_resolved)
  );
  const lines = [
    "# Offene & markierte CAPM-Fragen für Recherche / Coach",
    "",
    `**Exportiert am:** ${new Date().toLocaleString("de-DE")}`,
    `**Anzahl:** ${flagged.length}`,
    "",
    "---",
    "",
  ];
  flagged.forEach((q) => {
    const p = q.progress;
    lines.push(`## ${q.id} – ${q.capm_domain} (${q.subtopic})`);
    lines.push(
      `- **Status:** \`${q.faktencheck_status}\` | **User-Flag:** \`${p.user_flagged}\` | **Standard:** \`${q.default_answer}\` | **Deine Wahl:** \`${p.user_override_answer || "-"}\``
    );
    lines.push(`- **Frage:** ${q.question_en}`);
    lines.push(`  - A: ${q.option_a}`);
    lines.push(`  - B: ${q.option_b}`);
    lines.push(`  - C: ${q.option_c}`);
    lines.push(`  - D: ${q.option_d}`);
    if (p.user_note) lines.push(`- **Deine Notiz:** ${p.user_note}`);
    if (q.pmi_research) {
      lines.push(
        `- **PMI-Empfehlung:** \`${q.pmi_research.best_exam_pick}\` (${q.pmi_research.verdict}) – ${q.pmi_research.research_summary_de}`
      );
    }
    lines.push("");
  });
  return { count: flagged.length, text: lines.join("\n") };
}

function bindEvents() {
  // Tabs
  $$("#mainTabs .tab").forEach((btn) => {
    btn.addEventListener("click", () => {
      $$("#mainTabs .tab").forEach((b) => b.classList.remove("active"));
      $$(".tab-panel").forEach((p) => p.classList.remove("active"));
      btn.classList.add("active");
      const target = btn.dataset.tab;
      $(`#tab-${target}`).classList.add("active");
      if (target === "review") renderReviewTab();
      if (target === "cheatsheet") renderDashboardTab();
    });
  });

  // Theme & Language
  $("#btnTheme").addEventListener("click", () => {
    document.body.classList.toggle("dark");
    localStorage.setItem(STORAGE_KEYS.THEME, document.body.classList.contains("dark") ? "dark" : "light");
  });
  $("#btnLang")?.addEventListener("click", () => {
    STATE.lang = STATE.lang === "EN" ? "DE" : "EN";
    localStorage.setItem(STORAGE_KEYS.LANG, STATE.lang);
    updateLangButton();
    renderQuizCard();
    renderReviewTab();
    showToast(`Sprache: ${STATE.lang === "DE" ? "Deutsch (mit EN-Fallback)" : "Englisch (Original)"}`);
  });

  // Sync button (Local Excel-Sync vs. Cloud Google Sheets Sync)
  $("#btnSyncNow").addEventListener("click", async () => {
    if (STATE.mode === "local") {
      showToast("Synchronisiere mit Master-Excel...");
      const res = await fetch("/api/sync-excel", { method: "POST" });
      const data = await res.json();
      showToast(data.ok ? "Master-Excel erfolgreich aktualisiert!" : "Excel-Sync Fehler: " + (data.error || "Unbekannt"), 3500);
      return;
    }
    const cfg = getSheetsConfig();
    if (!cfg.url || !cfg.token) {
      openSyncModal();
      return;
    }
    await syncFromGoogleSheets(false);
  });

  // Settings Modal
  $("#btnOpenSettings").addEventListener("click", openSyncModal);
  $("#btnSetupOpenModal").addEventListener("click", openSyncModal);
  $("#btnCloseModal").addEventListener("click", closeSyncModal);
  $("#syncModal").addEventListener("click", (e) => {
    if (e.target === $("#syncModal")) closeSyncModal();
  });

  $("#btnSaveSyncConfig").addEventListener("click", async () => {
    const url = $("#inputScriptUrl").value.trim();
    const token = $("#inputSyncToken").value.trim();
    if (!url || !token) {
      showToast("Bitte sowohl Apps Script URL als auch SYNC_TOKEN eingeben.", 3000);
      return;
    }
    localStorage.setItem(STORAGE_KEYS.SCRIPT_URL, url);
    localStorage.setItem(STORAGE_KEYS.SYNC_TOKEN, token);
    STATE.mode = "sheets";
    closeSyncModal();
    await syncFromGoogleSheets(false);
  });

  $("#btnModalSyncNow").addEventListener("click", async () => {
    closeSyncModal();
    await syncFromGoogleSheets(false);
  });

  $("#btnClearLocalCache").addEventListener("click", () => {
    localStorage.removeItem(STORAGE_KEYS.CACHE_DATA);
    localStorage.removeItem(STORAGE_KEYS.OFFLINE_QUEUE);
    showToast("Lokaler Cache geleert.");
    openSyncModal();
    updateSyncPill();
  });

  // Auto-sync when coming back online
  window.addEventListener("online", () => {
    updateSyncPill();
    flushOfflineQueue(false);
  });
  window.addEventListener("offline", updateSyncPill);

  // Quiz filters
  ["#filterDomain", "#filterSource", "#filterStatus", "#filterCategory", "#filterMode"].forEach((id) => {
    $(id)?.addEventListener("change", () => applyQuizFilters());
  });
  $("#filterSearch").addEventListener("input", () => applyQuizFilters());
  $("#btnShuffle").addEventListener("click", () => {
    for (let i = STATE.filtered.length - 1; i > 0; i--) {
      const j = Math.floor(Math.random() * (i + 1));
      [STATE.filtered[i], STATE.filtered[j]] = [STATE.filtered[j], STATE.filtered[i]];
    }
    STATE.quizIndex = 0;
    STATE.answeredCurrent = false;
    STATE.selectedOption = null;
    renderQuizCard();
    showToast("Fragen gemischt!");
  });

  // Review filter & export
  $("#reviewFilter").addEventListener("change", renderReviewTab);
  $("#btnExportFlagged").addEventListener("click", async () => {
    if (STATE.mode === "local") {
      const res = await fetch("/api/export-flagged", { method: "POST" });
      const data = await res.json();
      if (data.ok) showToast(`${data.count} Fragen exportiert nach output/Offene_Rueckfragen_fuer_Coach.md`, 3800);
      return;
    }
    const { count, text } = buildCoachExportMarkdown();
    const blob = new Blob([text], { type: "text/markdown;charset=utf-8" });
    const a = document.createElement("a");
    a.href = URL.createObjectURL(blob);
    a.download = "Offene_Rueckfragen_fuer_Coach.md";
    a.click();
    URL.revokeObjectURL(a.href);
    showToast(`${count} Fragen als Markdown heruntergeladen!`);
  });

  // Exam presets
  $$(".exam-preset-card").forEach((btn) => {
    btn.addEventListener("click", () => {
      if (!STATE.questions.length) {
        showToast("Bitte zuerst mit Google Sheet verbinden!");
        return;
      }
      startExam(Number(btn.dataset.count), Number(btn.dataset.minutes));
    });
  });
  $("#btnFinishExam").addEventListener("click", finishExam);

  // Cheatsheet searches
  $("#formulaSearch").addEventListener("input", renderFormulaTable);
  $("#formulaTypeFilter")?.addEventListener("change", renderFormulaTable);
  $("#formulaDomainFilter")?.addEventListener("change", renderFormulaTable);
  $("#courseraSearch").addEventListener("input", renderCourseraTable);

  // Keyboard shortcuts for Quiz tab
  document.addEventListener("keydown", (e) => {
    if (!$("#syncModal").classList.contains("hidden")) {
      if (e.key === "Escape") closeSyncModal();
      return;
    }
    if (!$("#tab-quiz").classList.contains("active")) return;
    if (["INPUT", "TEXTAREA", "SELECT"].includes(document.activeElement?.tagName)) return;

    const k = e.key.toLowerCase();
    const slotMap = { a: 0, b: 1, c: 2, d: 3, "1": 0, "2": 1, "3": 2, "4": 3 };
    if (k in slotMap && !STATE.answeredCurrent) {
      const btns = $$("#quizCard .option-btn");
      const targetBtn = btns[slotMap[k]];
      if (targetBtn && targetBtn.dataset.canonical) {
        e.preventDefault();
        handleQuizAnswer(targetBtn.dataset.canonical);
      }
    } else if (e.key === "ArrowRight" || (e.key === "Enter" && STATE.answeredCurrent)) {
      e.preventDefault();
      moveQuiz(1);
    } else if (e.key === "ArrowLeft") {
      e.preventDefault();
      moveQuiz(-1);
    } else if (k === "f") {
      e.preventDefault();
      toggleCurrentFlag();
    }
  });
}

// ---------- TAB 1: QUIZ ----------
function shuffleArray(arr) {
  const copy = [...arr];
  for (let i = copy.length - 1; i > 0; i--) {
    const j = Math.floor(Math.random() * (i + 1));
    [copy[i], copy[j]] = [copy[j], copy[i]];
  }
  return copy;
}

function getOptionDisplayOrder(q) {
  if (Array.isArray(q._displayOrder) && q._displayOrder.length === 4) {
    return q._displayOrder;
  }
  const letters = ["A", "B", "C", "D"];
  const collectiveRe = /\b(all of the above|none of the above|both [a-d] and [a-d]|alle der genannten|keine der genannten)\b/i;
  const fixedD = collectiveRe.test(q.option_d || "");
  if (fixedD) {
    q._displayOrder = [...shuffleArray(["A", "B", "C"]), "D"];
  } else {
    q._displayOrder = shuffleArray(letters);
  }
  return q._displayOrder;
}

function partitionByRecent(arr, recentSet) {
  const fresh = [];
  const recent = [];
  arr.forEach((q) => {
    if (recentSet.has(q.id)) recent.push(q);
    else fresh.push(q);
  });
  return [...shuffleArray(fresh), ...shuffleArray(recent)];
}

function orderCategoryBucket(arr, recentSet) {
  if (arr.length <= 1) return [...arr];
  // Never-seen (empty updated_at) first, then oldest updated_at first, shuffled within halves + anti-repeat
  const sorted = [...arr].sort((a, b) =>
    String(a.progress?.updated_at || "").localeCompare(String(b.progress?.updated_at || ""))
  );
  const mid = Math.max(1, Math.ceil(sorted.length / 2));
  return [
    ...partitionByRecent(sorted.slice(0, mid), recentSet),
    ...partitionByRecent(sorted.slice(mid), recentSet),
  ];
}

function buildAdaptiveOrder(list, mode) {
  list.forEach((q) => { delete q._displayOrder; });
  const recentList = loadRecentSeen();
  const recentSet = new Set(recentList);

  if (mode === "RANDOM") {
    return partitionByRecent(list, recentSet);
  }

  const kat1 = [];
  const kat2 = [];
  const kat3 = [];
  list.forEach((q) => {
    const k = getQuestionKategorie(q);
    if (k === 1) kat1.push(q);
    else if (k === 2) kat2.push(q);
    else kat3.push(q);
  });

  if (mode === "NEW_ERRORS") {
    return orderCategoryBucket(kat1, recentSet);
  }

  // ADAPTIVE: 70 % Kat 1 / 22 % Kat 2 / 8 % Kat 3
  // Empty buckets are skipped so remaining non-empty buckets absorb weight proportionally.
  const pool1 = orderCategoryBucket(kat1, recentSet);
  const pool2 = orderCategoryBucket(kat2, recentSet);
  const pool3 = orderCategoryBucket(kat3, recentSet);

  const result = [];
  const weights = [
    { pool: pool1, w: 0.70 },
    { pool: pool2, w: 0.22 },
    { pool: pool3, w: 0.08 },
  ];

  while (pool1.length || pool2.length || pool3.length) {
    const active = weights.filter((b) => b.pool.length > 0);
    const totalW = active.reduce((s, b) => s + b.w, 0);
    let r = Math.random() * totalW;
    let chosen = active[active.length - 1];
    for (const b of active) {
      r -= b.w;
      if (r <= 0) {
        chosen = b;
        break;
      }
    }
    result.push(chosen.pool.shift());
  }
  return result;
}

function applyQuizFilters(preserveFirstId = null) {
  const dom = $("#filterDomain").value;
  const src = $("#filterSource").value;
  const st = $("#filterStatus").value;
  const cat = $("#filterCategory") ? $("#filterCategory").value : "ALL";
  const mode = $("#filterMode") ? $("#filterMode").value : "ADAPTIVE";
  const query = $("#filterSearch").value.trim().toLowerCase();

  const matching = STATE.questions.filter((q) => {
    if (dom !== "ALL" && q.capm_domain !== dom) return false;
    if (src !== "ALL" && q.source_type !== src) return false;
    if (cat !== "ALL" && String(getQuestionKategorie(q)) !== cat) return false;
    if (st === "OPEN" && q.progress.lernstatus !== "Offen") return false;
    if (st === "WRONG_UNSURE" && !["Falsch", "Unsicher"].includes(q.progress.lernstatus)) return false;
    if (st === "SAFE" && q.progress.lernstatus !== "Sicher") return false;
    if (st === "DISPUTED" && !isDisputed(q)) return false;
    if (st === "OVERRIDDEN" && !q.progress.user_override_answer) return false;
    if (query) {
      const hay = `${q.id} ${q.question_en} ${q.subtopic} ${q.video_title} ${q.kernregel_de}`.toLowerCase();
      if (!hay.includes(query)) return false;
    }
    return true;
  });

  const ordered = buildAdaptiveOrder(matching, mode);
  if (preserveFirstId && typeof preserveFirstId === "string") {
    const idx = ordered.findIndex((q) => q.id === preserveFirstId);
    if (idx > 0) {
      const [kept] = ordered.splice(idx, 1);
      ordered.unshift(kept);
    }
  }

  STATE.filtered = ordered;
  STATE.quizIndex = 0;
  STATE.answeredCurrent = false;
  STATE.selectedOption = null;
  renderQuizCard();
}

function moveQuiz(delta) {
  if (!STATE.filtered.length) return;
  const next = STATE.quizIndex + delta;
  if (next < 0 || next >= STATE.filtered.length) return;
  STATE.quizIndex = next;
  STATE.answeredCurrent = false;
  STATE.selectedOption = null;
  renderQuizCard();
  window.scrollTo({ top: 0, behavior: "smooth" });
}

async function toggleCurrentFlag() {
  const q = STATE.filtered[STATE.quizIndex];
  if (!q) return;
  const nextFlag = !q.progress.user_flagged;
  await saveProgress(q, { user_flagged: nextFlag });
  showToast(nextFlag ? `${q.id} als unklar markiert` : `Markierung für ${q.id} entfernt`);
  renderQuizCard();
}

function buildQuizFeedbackHtml(q) {
  if (!STATE.answeredCurrent) return "";
  const effective = getEffectiveAnswer(q);
  const isRight = STATE.selectedOption === effective;
  const research = q.pmi_research;
  const order = getOptionDisplayOrder(q);
  const visualIdx = order.indexOf(effective);
  const visualLetter = ["A", "B", "C", "D"][visualIdx] || effective;
  const effectiveText = getOptionText(q, effective);

  const katInfo = q._lastKatTransition;
  const katNoteHtml = katInfo
    ? katInfo.blocked
      ? `<div style="margin-top:6px;font-size:0.86rem">🔒 <b>Aufstieg gesperrt:</b> Frage bleibt in <b>Kat ${katInfo.nextKat}</b>, solange sie als <i>Unsicher/Markiert</i> gekennzeichnet ist.</div>`
      : katInfo.prevKat !== katInfo.nextKat
      ? `<div style="margin-top:6px;font-size:0.86rem">📊 Kategorie: <b>Kat ${katInfo.prevKat} → Kat ${katInfo.nextKat}</b></div>`
      : `<div style="margin-top:6px;font-size:0.86rem">📊 Kategorie bleibt <b>Kat ${katInfo.nextKat}</b></div>`
    : "";

  return `
      <div class="feedback-box">
        <div class="alert-banner ${isRight ? "alert-info" : "alert-danger"}">
          <strong>${isRight ? "✅ Richtig!" : "❌ Leider falsch."}</strong>
          Richtige Antwort: <b>${esc(visualLetter)}</b> (${esc(effectiveText)})
          ${q.progress.user_override_answer ? ` · deine eigene Festlegung (Standard: ${esc(q.default_answer)})` : ""}
          ${katNoteHtml}
        </div>

        <div class="kernregel">💡 Kernregel (DE): ${esc(q.kernregel_de)}</div>

        <div>
          <strong>Erklärung (${STATE.lang === "DE" && !q._showOriginalEn && q.explanation_de ? "DE" : "EN"}):</strong>
          <p style="margin:6px 0 0">${esc(getExplanationText(q))}</p>
        </div>

        ${
          research
            ? `
          <div class="alert-banner alert-warn">
            <strong>🔍 PMI-Recherchehilfe (${esc(research.verdict)} · Konfidenz: ${esc(research.confidence)}):</strong><br/>
            <b>Empfohlene Prüfungsantwort: ${esc(research.best_exam_pick)}</b> (${esc(getOptionText(q, research.best_exam_pick))})<br/>
            <span class="muted">Standard-Referenz: ${esc(research.pmi_standard_ref)}</span>
            <p style="margin:6px 0 4px">${esc(research.research_summary_de)}</p>
            <small><b>Prüfungsfalle:</b> ${esc(research.exam_trap_warning_de)}</small>
          </div>
        `
            : q.faktencheck_begruendung
            ? `
          <div class="alert-banner alert-warn">
            <strong>Faktencheck-Hinweis:</strong> ${esc(q.faktencheck_korrektur)} – ${esc(q.faktencheck_begruendung)}
          </div>
        `
            : ""
        }

        <div class="override-panel">
          <strong>⚖ Eigene offizielle Antwort festlegen / Notiz speichern:</strong>
          <div class="override-buttons">
            ${["A", "B", "C", "D"]
              .map(
                (l) => `
              <button class="btn ${q.progress.user_override_answer === l ? "btn-primary" : "btn-secondary"}" data-override="${l}">
                Original ${l}
              </button>
            `
              )
              .join("")}
            ${
              research
                ? `<button class="btn btn-success" data-override="${esc(research.best_exam_pick)}">✓ PMI-Empfehlung (${esc(research.best_exam_pick)})</button>`
                : ""
            }
            ${
              q.progress.user_override_answer
                ? `<button class="btn btn-ghost" data-override="">Zurücksetzen</button>`
                : ""
            }
          </div>
          <textarea id="quizNoteInput" placeholder="Eigene Lernnotiz oder Begründung zu dieser Frage...">${esc(q.progress.user_note)}</textarea>
          <div>
            <button class="btn btn-secondary" id="btnSaveNote">💾 Notiz speichern</button>
          </div>
        </div>

        <div class="muted" style="font-size:0.82rem">
          Quelle: ${esc(q.video_title)}
          ${safeHttpUrl(q.quelle_url) ? ` · <a href="${esc(safeHttpUrl(q.quelle_url))}" target="_blank" rel="noopener">Link öffnen ↗</a>` : ""}
          ${q.asr_korrekturen?.length ? ` · ASR-Korrekturen: ${esc(q.asr_korrekturen.join(", "))}` : ""}
        </div>
      </div>
    `;
}

function wireQuizFeedbackListeners(q) {
  const slot = $("#quizFeedbackSlot");
  if (!slot) return;
  slot.querySelectorAll("[data-override]").forEach((btn) => {
    btn.addEventListener("click", async () => {
      const val = btn.dataset.override;
      await saveProgress(q, {
        user_override_answer: val,
        user_override_resolved: Boolean(val),
      });
      showToast(val ? `Eigene Antwort "${val}" für ${q.id} gespeichert!` : `Eigene Antwort zurückgesetzt`);
      renderQuizCard();
    });
  });

  const btnSaveNote = $("#btnSaveNote");
  if (btnSaveNote) {
    btnSaveNote.addEventListener("click", async () => {
      const note = $("#quizNoteInput").value.trim();
      await saveProgress(q, { user_note: note });
      showToast("Notiz gespeichert!");
    });
  }
}

async function handleQuizAnswer(canonicalLetter) {
  const q = STATE.filtered[STATE.quizIndex];
  if (!q || STATE.answeredCurrent) return;

  STATE.answeredCurrent = true;
  STATE.selectedOption = canonicalLetter;

  const effective = getEffectiveAnswer(q);
  const isRight = canonicalLetter === effective;
  const newAttempts = (q.progress.attempts || 0) + 1;
  const newCorrect = (q.progress.correct_count || 0) + (isRight ? 1 : 0);
  const newErrors = (q.progress.fehlerzaehler || 0) + (isRight ? 0 : 1);
  const prevKat = getQuestionKategorie(q);
  const unsureBlocked = isUnsureBlocked(q);
  const nextKat = computeNextKategorie(prevKat, isRight, unsureBlocked);
  const autoStatus = isRight
    ? unsureBlocked
      ? q.progress.lernstatus === "Unsicher"
        ? "Unsicher"
        : "Sicher"
      : "Sicher"
    : "Falsch";
  q._lastKatTransition = {
    prevKat,
    nextKat,
    isRight,
    blocked: isRight && unsureBlocked && prevKat < 3,
  };

  // Selective DOM update: keep scroll position intact (no full #quizCard re-render)
  const card = $("#quizCard");
  card.querySelectorAll(".option-btn").forEach((btn) => {
    const c = btn.dataset.canonical;
    btn.disabled = true;
    if (c === effective) btn.classList.add("correct");
    else if (c === canonicalLetter && c !== effective) btn.classList.add("wrong");
  });

  const katPill = $("#quizKatPill");
  if (katPill) {
    katPill.textContent = `Kat ${nextKat}${unsureBlocked ? " 🔒" : ""}`;
    katPill.className = `pill pill-kat${nextKat}`;
  }
  const statusPill = $("#quizStatusPill");
  if (statusPill) {
    statusPill.textContent = `Status: ${autoStatus}`;
    statusPill.className = `pill ${
      autoStatus === "Sicher" ? "pill-ok" : autoStatus === "Falsch" ? "pill-danger" : "pill-warn"
    }`;
  }
  card.querySelectorAll("[data-setstatus]").forEach((btn) => {
    btn.className = `btn ${autoStatus === btn.dataset.setstatus ? "btn-primary" : "btn-secondary"}`;
  });

  const slot = $("#quizFeedbackSlot");
  if (slot) {
    slot.innerHTML = buildQuizFeedbackHtml(q);
    wireQuizFeedbackListeners(q);
  }

  await saveProgress(q, {
    attempts: newAttempts,
    correct_count: newCorrect,
    fehlerzaehler: newErrors,
    last_answer: canonicalLetter,
    lernstatus: autoStatus,
    kategorie: nextKat,
  });
}

function renderQuizCard() {
  const card = $("#quizCard");
  const total = STATE.filtered.length;
  if (!total) {
    $("#quizCounter").textContent = STATE.questions.length
      ? "Keine Fragen für diesen Filter gefunden."
      : "Noch keine Fragen geladen – bitte oben über ⚙️ verbinden.";
    $("#quizProgressFill").style.width = "0%";
    card.innerHTML = `<p class="muted">${
      STATE.questions.length
        ? "Passe oben deine Filter an, um Fragen anzuzeigen."
        : "Verbinde dein privates Google Sheet über das Zahnrad-Symbol ⚙️ oben rechts."
    }</p>`;
    return;
  }

  const q = STATE.filtered[STATE.quizIndex];
  recordRecentSeen(q.id);
  const pct = ((STATE.quizIndex + 1) / total) * 100;
  $("#quizCounter").textContent = `Frage ${STATE.quizIndex + 1} von ${total} (${q.id})`;
  $("#quizProgressFill").style.width = `${pct}%`;

  const effective = getEffectiveAnswer(q);
  const fcBadge =
    q.faktencheck_status === "Wahrscheinlich_Falsch"
      ? `<span class="pill pill-danger">⚠ Faktencheck: Wahrscheinlich Falsch</span>`
      : q.faktencheck_status === "Zweifelhaft"
      ? `<span class="pill pill-warn">⚠ Faktencheck: Zweifelhaft</span>`
      : `<span class="pill pill-ok">✓ PMI-OK</span>`;

  const overrideBadge = q.progress.user_override_answer
    ? `<span class="pill pill-domain">★ Eigene Antwort: ${esc(q.progress.user_override_answer)}</span>`
    : "";

  const userFlagBadge = q.progress.user_flagged
    ? `<span class="pill pill-warn">🚩 Selbst markiert</span>`
    : "";

  const statusPillClass =
    q.progress.lernstatus === "Sicher"
      ? "pill-ok"
      : q.progress.lernstatus === "Falsch"
      ? "pill-danger"
      : q.progress.lernstatus === "Unsicher"
      ? "pill-warn"
      : "pill-sub";

  let warningBanner = "";
  if (q.faktencheck_status !== "OK" || q.progress.user_flagged) {
    const cls = q.faktencheck_status === "Wahrscheinlich_Falsch" ? "alert-danger" : "alert-warn";
    warningBanner = `
      <div class="alert-banner ${cls}">
        <strong>Hinweis zu dieser Frage:</strong>
        ${
          q.faktencheck_status === "Wahrscheinlich_Falsch"
            ? "Die Original-Antwort im Video widerspricht dem aktuellen PMI-Standard."
            : q.faktencheck_status === "Zweifelhaft"
            ? "Diese Frage ist im PMI-Faktencheck als ungenau, veraltet oder mehrdeutig markiert."
            : "Du hast diese Frage selbst als unklar markiert."
        }
        ${
          q.progress.user_override_answer
            ? ` <b>Deine bestätigte Antwort (${esc(q.progress.user_override_answer)}) ist aktiv.</b>`
            : " Nach dem Antworten siehst du die PMI-Recherchehilfe und kannst deine eigene richtige Antwort festlegen."
        }
      </div>
    `;
  }

  const displayOrder = getOptionDisplayOrder(q);
  const visualLabels = ["A", "B", "C", "D"];
  const optionsHtml = displayOrder
    .map((canonical, idx) => {
      const vLabel = visualLabels[idx];
      let cls = "option-btn";
      if (STATE.answeredCurrent) {
        if (canonical === effective) cls += " correct";
        else if (canonical === STATE.selectedOption && canonical !== effective) cls += " wrong";
      }
      return `
        <button class="${cls}" data-canonical="${canonical}" ${STATE.answeredCurrent ? "disabled" : ""}>
          <span class="option-letter">${vLabel}</span>
          <span>${esc(getOptionText(q, canonical))}</span>
        </button>
      `;
    })
    .join("");

  const feedbackHtml = buildQuizFeedbackHtml(q);

  const curKat = getQuestionKategorie(q);
  const unsureLocked = isUnsureBlocked(q);
  const katBadge = `<span class="pill pill-kat${curKat}" id="quizKatPill" title="${
    unsureLocked
      ? "Aufstieg gesperrt, solange Frage als Unsicher/Markiert gilt"
      : curKat === 1
      ? "Kat 1: Neu / Fehler (höchste Häufigkeit)"
      : curKat === 2
      ? "Kat 2: 1× richtig (mittlere Häufigkeit)"
      : "Kat 3: 2×+ richtig (niedrigste Häufigkeit)"
  }">Kat ${curKat}${unsureLocked ? " 🔒" : ""}</span>`;

  card.innerHTML = `
    <div class="q-meta">
      <div class="q-badges">
        <span class="pill pill-sub">${esc(q.id)}</span>
        ${katBadge}
        <span class="pill pill-domain">${esc(q.capm_domain)}</span>
        <span class="pill pill-sub">${esc(q.subtopic)}</span>
        ${fcBadge}
        ${overrideBadge}
        ${userFlagBadge}
        <span class="pill ${statusPillClass}" id="quizStatusPill">Status: ${esc(q.progress.lernstatus)}</span>
      </div>
      <div style="display:flex;gap:6px;align-items:center">
        ${
          STATE.lang === "DE"
            ? `<button class="btn btn-ghost" id="btnToggleOrigEn">${q._showOriginalEn ? "🇩🇪 DE anzeigen" : "🇬🇧 Original (EN)"}</button>`
            : ""
        }
        <button class="btn btn-ghost" id="btnFlagQuestion">
          ${q.progress.user_flagged ? "🚩 Markiert" : "⚑ Markieren"}
        </button>
      </div>
    </div>

    ${warningBanner}
    <div class="q-text">${esc(getQuestionText(q))}</div>
    <div class="options-list">${optionsHtml}</div>
    <div id="quizFeedbackSlot">${feedbackHtml}</div>

    <div class="card-footer">
      <div class="status-buttons">
        <span class="muted" style="font-size:0.82rem">Status:</span>
        ${["Sicher", "Unsicher", "Falsch", "Offen"]
          .map(
            (st) => `
          <button class="btn ${q.progress.lernstatus === st ? "btn-primary" : "btn-secondary"}" data-setstatus="${st}">${st}</button>
        `
          )
          .join("")}
      </div>
      <div class="nav-buttons">
        <button class="btn btn-secondary" id="btnPrevQ" ${STATE.quizIndex === 0 ? "disabled" : ""}>← Zurück</button>
        <button class="btn btn-primary" id="btnNextQ" ${STATE.quizIndex >= total - 1 ? "disabled" : ""}>Weiter →</button>
      </div>
    </div>
  `;

  card.querySelectorAll("[data-canonical]").forEach((btn) => {
    btn.addEventListener("click", () => handleQuizAnswer(btn.dataset.canonical));
  });
  $("#btnToggleOrigEn")?.addEventListener("click", () => {
    q._showOriginalEn = !q._showOriginalEn;
    renderQuizCard();
  });
  $("#btnFlagQuestion").addEventListener("click", toggleCurrentFlag);
  $("#btnPrevQ").addEventListener("click", () => moveQuiz(-1));
  $("#btnNextQ").addEventListener("click", () => moveQuiz(1));

  card.querySelectorAll("[data-setstatus]").forEach((btn) => {
    btn.addEventListener("click", async () => {
      await saveProgress(q, { lernstatus: btn.dataset.setstatus });
      showToast(`Lernstatus auf "${btn.dataset.setstatus}" gesetzt`);
      renderQuizCard();
    });
  });

  wireQuizFeedbackListeners(q);
}

// ---------- TAB 2: REVIEW DISPUTED QUESTIONS ----------
function renderReviewTab() {
  const mode = $("#reviewFilter").value;
  const allDisputed = STATE.questions.filter((q) => isDisputed(q));

  allDisputed.sort((a, b) => {
    const score = (q) =>
      (q.faktencheck_status === "Wahrscheinlich_Falsch" ? 0 : 10) +
      (q.progress.user_override_resolved ? 5 : 0);
    return score(a) - score(b) || a.id.localeCompare(b.id);
  });

  STATE.reviewFiltered = allDisputed.filter((q) => {
    if (mode === "UNRESOLVED") return !q.progress.user_override_resolved;
    if (mode === "RESOLVED") return q.progress.user_override_resolved;
    if (mode === "USER_FLAGGED") return q.progress.user_flagged;
    if (mode === "VIDEO_FALSCH") return q.pmi_research?.verdict === "VIDEO_FALSCH";
    if (mode === "OPTION_BESSER") return q.pmi_research?.verdict === "OPTION_BESSER";
    return true;
  });

  const listEl = $("#reviewList");
  if (!STATE.reviewFiltered.length) {
    listEl.innerHTML = `<p class="muted" style="padding:10px">Keine Fragen in dieser Ansicht! 🎉</p>`;
    $("#reviewDetail").innerHTML = `<p class="muted">Wähle oben einen anderen Filter oder lerne im Quiz weiter.</p>`;
    return;
  }

  if (!STATE.reviewFiltered.some((q) => q.id === STATE.reviewSelectedId)) {
    STATE.reviewSelectedId = STATE.reviewFiltered[0].id;
  }

  listEl.innerHTML = STATE.reviewFiltered
    .map((q) => {
      const active = q.id === STATE.reviewSelectedId ? "active" : "";
      const done = q.progress.user_override_resolved
        ? `<span class="pill pill-ok">✓ ${esc(q.progress.user_override_answer || q.default_answer)}</span>`
        : q.faktencheck_status === "Wahrscheinlich_Falsch"
        ? `<span class="pill pill-danger">Falsch</span>`
        : `<span class="pill pill-warn">Offen</span>`;
      return `
        <div class="review-item ${active}" data-rid="${esc(q.id)}">
          <div class="review-item-head">
            <span>${esc(q.id)} · ${esc(q.pmi_research?.verdict || (q.progress.user_flagged ? "Selbst markiert" : q.faktencheck_status))}</span>
            ${done}
          </div>
          <div class="review-item-sub">${esc(q.question_en)}</div>
        </div>
      `;
    })
    .join("");

  listEl.querySelectorAll("[data-rid]").forEach((el) => {
    el.addEventListener("click", () => {
      STATE.reviewSelectedId = el.dataset.rid;
      renderReviewTab();
    });
  });

  const q = STATE.reviewFiltered.find((x) => x.id === STATE.reviewSelectedId);
  renderReviewDetail(q);
}

function renderReviewDetail(q) {
  const detail = $("#reviewDetail");
  if (!q) return;
  const r = q.pmi_research;
  const effective = getEffectiveAnswer(q);

  detail.innerHTML = `
    <div class="q-meta">
      <div class="q-badges">
        <span class="pill pill-sub">${esc(q.id)}</span>
        <span class="pill pill-domain">${esc(q.capm_domain)}</span>
        <span class="pill pill-sub">${esc(q.subtopic)}</span>
        ${
          q.progress.user_override_resolved
            ? `<span class="pill pill-ok">✓ Entschieden: ${esc(effective)}</span>`
            : `<span class="pill pill-warn">Noch nicht entschieden</span>`
        }
      </div>
      ${safeHttpUrl(q.quelle_url) ? `<a href="${esc(safeHttpUrl(q.quelle_url))}" target="_blank" rel="noopener">Original-Video ↗</a>` : ""}
    </div>

    <div class="q-text">${esc(q.question_en)}</div>

    <div class="options-list">
      ${["A", "B", "C", "D"]
        .map((l) => {
          const isPick = r?.best_exam_pick === l;
          const isVid = q.default_answer === l;
          const isUser = q.progress.user_override_answer === l;
          return `
            <div class="option-btn ${isUser ? "selected" : isPick ? "correct" : ""}" style="cursor:default">
              <span class="option-letter">${l}</span>
              <div>
                <div>${esc(getOptionText(q, l))}</div>
                <div style="margin-top:4px;display:flex;gap:6px;flex-wrap:wrap">
                  ${isVid ? `<span class="pill pill-sub">Video-Antwort</span>` : ""}
                  ${isPick ? `<span class="pill pill-ok">PMI-Empfehlung</span>` : ""}
                  ${isUser ? `<span class="pill pill-domain">★ Deine Wahl</span>` : ""}
                </div>
              </div>
            </div>
          `;
        })
        .join("")}
    </div>

    <div class="compare-grid">
      <div class="compare-box">
        <h4>📺 Video-Antwort: ${esc(q.default_answer)}</h4>
        <p style="font-size:0.88rem;margin:0">${esc(q.explanation_en)}</p>
      </div>
      <div class="compare-box">
        <h4>🔍 PMI-Recherche-Urteil: ${r ? esc(r.verdict) : "Manuelle Prüfung"}</h4>
        ${
          r
            ? `
          <p style="font-size:0.86rem;margin:0 0 6px"><b>Empfehlung: ${esc(r.best_exam_pick)}</b> (Konfidenz: ${esc(r.confidence)})</p>
          <p style="font-size:0.84rem;margin:0 0 6px" class="muted"><b>Standard:</b> ${esc(r.pmi_standard_ref)}</p>
          <p style="font-size:0.88rem;margin:0 0 6px">${esc(r.research_summary_de)}</p>
          <p style="font-size:0.84rem;margin:0"><b>⚠ Prüfungsfalle:</b> ${esc(r.exam_trap_warning_de)}</p>
        `
            : `<p style="font-size:0.88rem;margin:0">${esc(q.faktencheck_begruendung || "Von dir selbst markiert – exportiere sie bei Bedarf oben über 'Für Coach exportieren'.")}</p>`
        }
      </div>
    </div>

    <div class="override-panel">
      <strong>Deine Entscheidung für künftige Quiz- &amp; Prüfungsdurchläufe:</strong>
      <div class="override-buttons">
        ${
          r
            ? `<button class="btn btn-success" data-decide="${esc(r.best_exam_pick)}">✓ PMI-Empfehlung (${esc(r.best_exam_pick)}) übernehmen</button>`
            : ""
        }
        <button class="btn btn-secondary" data-decide="${esc(q.default_answer)}">Video-Antwort (${esc(q.default_answer)}) beibehalten</button>
        ${["A", "B", "C", "D"]
          .map((l) => `<button class="btn btn-ghost" data-decide="${l}">Option ${l}</button>`)
          .join("")}
      </div>
      <textarea id="reviewNoteInput" placeholder="Eigene Notiz zu deiner Entscheidung...">${esc(q.progress.user_note)}</textarea>
      <div style="display:flex;gap:8px;flex-wrap:wrap">
        <button class="btn btn-secondary" id="btnReviewSaveNote">💾 Notiz speichern</button>
        ${
          q.progress.user_flagged
            ? `<button class="btn btn-ghost" id="btnReviewUnflag">Markierung entfernen</button>`
            : ""
        }
      </div>
    </div>
  `;

  detail.querySelectorAll("[data-decide]").forEach((btn) => {
    btn.addEventListener("click", async () => {
      const chosen = btn.dataset.decide;
      const note = $("#reviewNoteInput").value.trim();
      await saveProgress(q, {
        user_override_answer: chosen,
        user_override_resolved: true,
        user_note: note,
      });
      showToast(`${q.id}: Antwort "${chosen}" verbindlich gespeichert!`);
      renderReviewTab();
    });
  });

  $("#btnReviewSaveNote").addEventListener("click", async () => {
    await saveProgress(q, { user_note: $("#reviewNoteInput").value.trim() });
    showToast("Notiz gespeichert!");
  });

  const unflag = $("#btnReviewUnflag");
  if (unflag) {
    unflag.addEventListener("click", async () => {
      await saveProgress(q, { user_flagged: false });
      showToast("Markierung entfernt");
      renderReviewTab();
    });
  }
}

// ---------- TAB 3: EXAM SIMULATION ----------
function pickRandom(arr, count) {
  const copy = [...arr];
  for (let i = copy.length - 1; i > 0; i--) {
    const j = Math.floor(Math.random() * (i + 1));
    [copy[i], copy[j]] = [copy[j], copy[i]];
  }
  return copy.slice(0, Math.min(count, copy.length));
}

function startExam(totalCount, minutes) {
  let pool = [];
  ECO_WEIGHTS.forEach(({ domain, weight }) => {
    const needed = Math.round(totalCount * weight);
    const candidates = STATE.questions.filter((q) => q.capm_domain === domain);
    pool.push(...pickRandom(candidates, needed));
  });
  const usedIds = new Set(pool.map((q) => q.id));
  const rest = STATE.questions.filter((q) => !usedIds.has(q.id));
  while (pool.length < totalCount && rest.length) {
    pool.push(rest.splice(Math.floor(Math.random() * rest.length), 1)[0]);
  }
  pool = pickRandom(pool, totalCount);

  STATE.exam = {
    questions: pool,
    answers: {},
    flagged: new Set(),
    index: 0,
    remainingSec: minutes * 60,
    totalMinutes: minutes,
  };

  $("#examSetup").classList.add("hidden");
  $("#examResults").classList.add("hidden");
  $("#examActive").classList.remove("hidden");
  $("#examTitle").textContent = `CAPM Simulation (${pool.length} Fragen)`;

  clearInterval(STATE.examTimerId);
  updateExamTimer();
  STATE.examTimerId = setInterval(() => {
    STATE.exam.remainingSec--;
    updateExamTimer();
    if (STATE.exam.remainingSec <= 0) finishExam();
  }, 1000);

  renderExamQuestion();
}

function updateExamTimer() {
  const sec = Math.max(0, STATE.exam.remainingSec);
  const h = Math.floor(sec / 3600);
  const m = Math.floor((sec % 3600) / 60);
  const s = sec % 60;
  $("#examTimer").textContent =
    h > 0
      ? `${String(h).padStart(2, "0")}:${String(m).padStart(2, "0")}:${String(s).padStart(2, "0")}`
      : `${String(m).padStart(2, "0")}:${String(s).padStart(2, "0")}`;
}

function renderExamQuestion() {
  const ex = STATE.exam;
  const q = ex.questions[ex.index];
  const answeredCount = Object.keys(ex.answers).length;
  $("#examProgressText").textContent = ` · Beantwortet: ${answeredCount} / ${ex.questions.length}`;

  const curAns = ex.answers[q.id] || "";
  const isFlag = ex.flagged.has(q.id);

  $("#examQuestionBox").innerHTML = `
    <div class="q-meta">
      <div class="q-badges">
        <span class="pill pill-sub">Frage ${ex.index + 1} / ${ex.questions.length}</span>
        <span class="pill pill-domain">${esc(q.capm_domain)}</span>
        ${q.faktencheck_status !== "OK" ? `<span class="pill pill-warn">⚠ Strittig</span>` : ""}
      </div>
      <button class="btn btn-ghost" id="btnExamFlag">${isFlag ? "🚩 Markiert" : "⚑ Merken"}</button>
    </div>
    <div class="q-text">${esc(q.question_en)}</div>
    <div class="options-list">
      ${["A", "B", "C", "D"]
        .map(
          (l) => `
        <button class="option-btn ${curAns === l ? "selected" : ""}" data-eopt="${l}">
          <span class="option-letter">${l}</span>
          <span>${esc(getOptionText(q, l))}</span>
        </button>
      `
        )
        .join("")}
    </div>
    <div class="card-footer">
      <button class="btn btn-secondary" id="btnExamPrev" ${ex.index === 0 ? "disabled" : ""}>← Zurück</button>
      <button class="btn btn-primary" id="btnExamNext" ${ex.index >= ex.questions.length - 1 ? "disabled" : ""}>Weiter →</button>
    </div>
  `;

  $("#examQuestionBox").querySelectorAll("[data-eopt]").forEach((btn) => {
    btn.addEventListener("click", () => {
      ex.answers[q.id] = btn.dataset.eopt;
      renderExamQuestion();
    });
  });
  $("#btnExamFlag").addEventListener("click", () => {
    if (ex.flagged.has(q.id)) ex.flagged.delete(q.id);
    else ex.flagged.add(q.id);
    renderExamQuestion();
  });
  $("#btnExamPrev").addEventListener("click", () => {
    ex.index--;
    renderExamQuestion();
  });
  $("#btnExamNext").addEventListener("click", () => {
    ex.index++;
    renderExamQuestion();
  });

  $("#examNavGrid").innerHTML = ex.questions
    .map((item, i) => {
      const cls = [
        "exam-nav-dot",
        ex.answers[item.id] ? "answered" : "",
        i === ex.index ? "current" : "",
        ex.flagged.has(item.id) ? "flagged" : "",
      ]
        .filter(Boolean)
        .join(" ");
      return `<button class="${cls}" data-eidx="${i}">${i + 1}</button>`;
    })
    .join("");

  $("#examNavGrid").querySelectorAll("[data-eidx]").forEach((btn) => {
    btn.addEventListener("click", () => {
      ex.index = Number(btn.dataset.eidx);
      renderExamQuestion();
    });
  });
}

function finishExam() {
  clearInterval(STATE.examTimerId);
  const ex = STATE.exam;
  if (!ex) return;

  let totalRight = 0;
  const byDomain = {};
  const wrongList = [];

  ECO_WEIGHTS.forEach(({ domain }) => {
    byDomain[domain] = { right: 0, total: 0 };
  });

  const nowIso = new Date().toISOString();
  const queue = STATE.mode === "sheets" ? loadOfflineQueue() : null;
  let syncedExamAnswers = 0;

  ex.questions.forEach((q) => {
    const eff = getEffectiveAnswer(q);
    const rawChosen = ex.answers[q.id];
    const chosen = rawChosen || "(keine Antwort)";
    const ok = rawChosen === eff;
    byDomain[q.capm_domain].total++;
    if (ok) {
      totalRight++;
      byDomain[q.capm_domain].right++;
    } else {
      wrongList.push({ q, chosen, eff });
    }

    // Update 3-category progress for every answered exam question
    if (rawChosen) {
      const prevKat = getQuestionKategorie(q);
      const unsureBlocked = isUnsureBlocked(q);
      const nextKat = computeNextKategorie(prevKat, ok, unsureBlocked);
      const autoStatus = ok
        ? unsureBlocked
          ? q.progress.lernstatus === "Unsicher"
            ? "Unsicher"
            : "Sicher"
          : "Sicher"
        : "Falsch";
      Object.assign(q.progress, {
        attempts: (q.progress.attempts || 0) + 1,
        correct_count: (q.progress.correct_count || 0) + (ok ? 1 : 0),
        fehlerzaehler: (q.progress.fehlerzaehler || 0) + (ok ? 0 : 1),
        last_answer: rawChosen,
        lernstatus: autoStatus,
        kategorie: nextKat,
        updated_at: nowIso,
      });
      if (queue) {
        queue[q.id] = { ...(queue[q.id] || {}), ...q.progress };
      }
      syncedExamAnswers++;
    }
  });

  if (syncedExamAnswers > 0 && STATE.mode === "sheets") {
    saveOfflineQueue(queue);
    saveBootstrapCache();
    updateReviewBadge();
    renderDashboardTab();
    if (navigator.onLine) {
      flushOfflineQueue(true);
    }
  }

  const pct = Math.round((totalRight / ex.questions.length) * 100);
  const verdict = pct >= 80 ? "Above Target (Bestanden!)" : pct >= 70 ? "Target (Bestanden)" : "Noch trainieren (< 70 %)";

  $("#examActive").classList.add("hidden");
  const resEl = $("#examResults");
  resEl.classList.remove("hidden");

  resEl.innerHTML = `
    <div class="section-head">
      <div>
        <h2>Auswertung: ${totalRight} / ${ex.questions.length} richtig (${pct} %) – ${verdict}</h2>
        <p class="muted">Bewertung pro CAPM-Domäne (Richtwert: ≥ 80 % = Above Target, ≥ 70 % = Target)</p>
      </div>
      <button class="btn btn-primary" id="btnNewExam">Neue Simulation starten</button>
    </div>

    ${ECO_WEIGHTS.map(({ domain }) => {
      const d = byDomain[domain];
      const dp = d.total ? Math.round((d.right / d.total) * 100) : 0;
      const lvl = dp >= 80 ? "pill-ok" : dp >= 70 ? "pill-warn" : "pill-danger";
      const lbl = dp >= 80 ? "Above Target" : dp >= 70 ? "Target" : "Below Target";
      return `
        <div class="domain-bar-row">
          <strong>${esc(domain)}</strong>
          <div class="progress-track"><div class="progress-fill" style="width:${dp}%"></div></div>
          <span>${d.right}/${d.total} (${dp}%) <span class="pill ${lvl}">${lbl}</span></span>
        </div>
      `;
    }).join("")}

    <h3 style="margin-top:22px">Falsch beantwortete Fragen (${wrongList.length})</h3>
    ${
      wrongList.length
        ? wrongList
            .map(
              ({ q, chosen, eff }) => `
          <div class="compare-box" style="margin-bottom:10px">
            <div><b>${esc(q.id)}</b> · ${esc(q.capm_domain)} · Deine Wahl: <b style="color:var(--danger)">${esc(chosen)}</b> | Richtig: <b style="color:var(--success)">${esc(eff)}</b></div>
            <p style="margin:6px 0"><b>${esc(q.question_en)}</b></p>
            <div class="kernregel">💡 ${esc(q.kernregel_de)}</div>
          </div>
        `
            )
            .join("")
        : `<p class="muted">Keine Fehler – herausragend!</p>`
    }
  `;

  $("#btnNewExam").addEventListener("click", () => {
    resEl.classList.add("hidden");
    $("#examSetup").classList.remove("hidden");
  });
}

// ---------- TAB 4: DASHBOARD & CHEATSHEET ----------
function renderDashboardTab() {
  const qs = STATE.questions;
  const counts = { Sicher: 0, Unsicher: 0, Falsch: 0, Offen: 0 };
  const katCounts = { 1: 0, 2: 0, 3: 0 };
  let resolvedDisputed = 0;
  let totalDisputed = 0;

  qs.forEach((q) => {
    counts[q.progress.lernstatus] = (counts[q.progress.lernstatus] || 0) + 1;
    katCounts[getQuestionKategorie(q)]++;
    if (isDisputed(q)) {
      totalDisputed++;
      if (q.progress.user_override_resolved) resolvedDisputed++;
    }
  });

  $("#dashboardStats").innerHTML = `
    <div class="stat-card"><div class="stat-label">Aktive Fragen</div><div class="stat-value">${qs.length}</div></div>
    <div class="stat-card"><div class="stat-label">Sicher</div><div class="stat-value" style="color:var(--success)">${counts.Sicher}</div></div>
    <div class="stat-card"><div class="stat-label">Unsicher</div><div class="stat-value" style="color:var(--warn)">${counts.Unsicher}</div></div>
    <div class="stat-card"><div class="stat-label">Falsch</div><div class="stat-value" style="color:var(--danger)">${counts.Falsch}</div></div>
    <div class="stat-card"><div class="stat-label">Offen</div><div class="stat-value">${counts.Offen}</div></div>
    <div class="stat-card"><div class="stat-label">Strittige entschieden</div><div class="stat-value">${resolvedDisputed} / ${totalDisputed}</div></div>
  `;

  const catEl = $("#categoryDistribution");
  if (catEl) {
    const total = qs.length || 1;
    const p1 = Math.round((katCounts[1] / total) * 100);
    const p2 = Math.round((katCounts[2] / total) * 100);
    const p3 = Math.max(0, 100 - p1 - p2);
    catEl.innerHTML = `
      <div class="cat-dist-grid">
        <div class="cat-dist-card">
          <span class="pill pill-kat1" style="width:fit-content">Kat 1 · Neu / Fehler</span>
          <div class="cat-count">${katCounts[1]} <span class="muted" style="font-size:0.85rem;font-weight:600">(${p1} %)</span></div>
          <div class="cat-sub">Adaptiv-Gewicht: 70 %</div>
        </div>
        <div class="cat-dist-card">
          <span class="pill pill-kat2" style="width:fit-content">Kat 2 · 1× richtig</span>
          <div class="cat-count">${katCounts[2]} <span class="muted" style="font-size:0.85rem;font-weight:600">(${p2} %)</span></div>
          <div class="cat-sub">Adaptiv-Gewicht: 22 %</div>
        </div>
        <div class="cat-dist-card">
          <span class="pill pill-kat3" style="width:fit-content">Kat 3 · 2×+ richtig</span>
          <div class="cat-count">${katCounts[3]} <span class="muted" style="font-size:0.85rem;font-weight:600">(${p3} %)</span></div>
          <div class="cat-sub">Adaptiv-Gewicht: 8 %</div>
        </div>
      </div>
      <div class="cat-stacked-bar" aria-label="Kategorienverteilung">
        <div class="cat-seg-1" style="width:${(katCounts[1] / total) * 100}%" title="Kat 1: ${katCounts[1]}"></div>
        <div class="cat-seg-2" style="width:${(katCounts[2] / total) * 100}%" title="Kat 2: ${katCounts[2]}"></div>
        <div class="cat-seg-3" style="width:${(katCounts[3] / total) * 100}%" title="Kat 3: ${katCounts[3]}"></div>
      </div>
    `;
  }

  $("#domainReadiness").innerHTML = ECO_WEIGHTS.map(({ domain, weight }) => {
    const inDom = qs.filter((q) => q.capm_domain === domain);
    const safe = inDom.filter((q) => q.progress.lernstatus === "Sicher").length;
    const pct = inDom.length ? Math.round((safe / inDom.length) * 100) : 0;
    return `
      <div class="domain-bar-row">
        <div><strong>${esc(domain)}</strong><div class="muted" style="font-size:0.78rem">ECO-Anteil: ${Math.round(weight * 100)} %</div></div>
        <div class="progress-track"><div class="progress-fill" style="width:${pct}%"></div></div>
        <span><b>${safe} / ${inDom.length}</b> (${pct} %)</span>
      </div>
    `;
  }).join("");

  renderFormulaTable();
  renderCourseraTable();
}

function renderFormulaTable() {
  const q = ($("#formulaSearch").value || "").trim().toLowerCase();
  const typFilter = $("#formulaTypeFilter") ? $("#formulaTypeFilter").value : "ALL";
  const domFilter = $("#formulaDomainFilter") ? $("#formulaDomainFilter").value : "ALL";

  const rows = STATE.formulas.filter((f) => {
    const fTyp = f.typ || "Formel";
    const fDom = f.domain || "Alle";
    if (typFilter !== "ALL" && fTyp !== typFilter) return false;
    if (domFilter !== "ALL" && fDom !== domFilter) return false;
    if (!q) return true;
    return `${fTyp} ${fDom} ${f.kategorie} ${f.kennzahl} ${f.formel} ${f.interpretation} ${f.beispiel}`.toLowerCase().includes(q);
  });

  $("#formulaTable tbody").innerHTML = rows
    .map((f) => {
      const fTyp = f.typ || "Formel";
      const badgeCls = fTyp === "Begriffsfallen" ? "pill-warn" : fTyp === "Begriff" ? "pill-domain" : "pill-ok";
      return `
    <tr>
      <td><span class="pill ${badgeCls}">${esc(fTyp)}</span><div class="muted" style="font-size:0.75rem;margin-top:3px">${esc(f.domain || f.kategorie)}</div></td>
      <td><b>${esc(f.kennzahl)}</b></td>
      <td><code>${esc(f.formel)}</code></td>
      <td>${esc(f.interpretation)}</td>
      <td>${esc(f.beispiel)}</td>
    </tr>
  `;
    })
    .join("");
}

function renderCourseraTable() {
  const q = ($("#courseraSearch").value || "").trim().toLowerCase();
  const rows = STATE.coursera.filter((c) => {
    if (!q) return true;
    return `${c.quelldatei} ${c.capm_domaene} ${c.kernaussage_fuer_capm} ${c.pmi_vs_google_hinweis}`.toLowerCase().includes(q);
  });
  $("#courseraTable tbody").innerHTML = rows
    .map((c) => {
      const badge =
        c.relevanz === "Hoch" ? "pill-ok" : c.relevanz === "Mittel" ? "pill-warn" : "pill-sub";
      return `
      <tr>
        <td><b>${esc(c.quelldatei)}</b></td>
        <td>${esc(c.capm_domaene)}</td>
        <td><span class="pill ${badge}">${esc(c.relevanz)}</span></td>
        <td>${esc(c.kernaussage_fuer_capm)}</td>
        <td>${esc(c.pmi_vs_google_hinweis)}</td>
      </tr>
    `;
    })
    .join("");
}

init();
