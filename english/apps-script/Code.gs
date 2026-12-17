/**
 * 學習進度跨裝置同步後端（Google Apps Script）
 * 同時支援：
 *   1. 英7～9單字15分鐘背誦與複習系統 → 工作表「英7-9單字_學習紀錄」
 *   2. 改良版讀書計畫 → 工作表「讀書計畫_學習紀錄」
 *   3. 各科通用互動測驗與閃卡（國文赤壁賦等所有未來互動網頁）→ 工作表「互動測驗_學習紀錄」
 * 目標試算表：1fUuIIbsciTVy2vJ7XsB7kdMIHX2_APoia8a7wnu2kN4（自動建立上述工作表）
 */

var SHEET_ID = '1fUuIIbsciTVy2vJ7XsB7kdMIHX2_APoia8a7wnu2kN4';

var VOCAB_SHEET = '英7-9單字_學習紀錄';
var VOCAB_HEAD = [
  '學生',
  '完成天數',
  '已熟記數',
  '紅點數(🔴)',
  '頑固錯字數(🔴🔴)',
  '錯題單字清單',
  '最後更新時間',
  '更新時間戳(ms)',
  '同步資料(JSON)'
];

var PLAN_SHEET = '讀書計畫_學習紀錄';
var PLAN_HEAD = [
  '學生',
  '完成天數',
  '完成率',
  '已完成日期',
  '最後更新時間',
  '更新時間戳(ms)',
  '同步資料(JSON)'
];

var QUIZ_SHEET = '互動測驗_學習紀錄';
var QUIZ_HEAD = [
  '學生',
  '單元ID',
  '單元名稱',
  '累計刷題數',
  '歷史最高分',
  '待複習錯題數',
  '已熟記閃卡數',
  '待複習錯題清單',
  '最後更新時間',
  '更新時間戳(ms)',
  '同步資料(JSON)',
  '學生備註／待加強'
];

// ---------- 首次設定：建立所有工作表與標題列 ----------
function setup() {
  ensureSheet_(VOCAB_SHEET, VOCAB_HEAD, { 1: 120, 6: 360, 7: 165, 9: 260 }, ['A:A', 'F:F', 'I:I'], 'G:G');
  ensureSheet_(PLAN_SHEET, PLAN_HEAD, { 1: 120, 4: 340, 5: 165, 7: 260 }, ['A:A', 'C:C', 'D:D', 'G:G'], 'E:E');
  ensureSheet_(QUIZ_SHEET, QUIZ_HEAD, { 1: 120, 2: 180, 3: 200, 8: 340, 9: 165, 11: 260 }, ['A:A', 'B:B', 'C:C', 'H:H', 'K:K'], 'I:I');
  Logger.log('setup 完成：工作表「' + VOCAB_SHEET + '」、「' + PLAN_SHEET + '」與「' + QUIZ_SHEET + '」皆已就緒。');
}

// ---------- 網頁呼叫入口 ----------
function doPost(e) {
  var out;
  try {
    var raw = (e && e.postData && e.postData.contents) || '{}';
    var req = JSON.parse(raw);
    var student = cleanStudent_(req.student);
    if (!student) throw new Error('請提供有效的學生姓名或座號。');

    if (req.action === 'get') {
      out = getVocab_(student);
    } else if (req.action === 'sync') {
      out = syncVocab_(student, req.state, req.wordLabels);
    } else if (req.action === 'plan_get') {
      out = getPlan_(student);
    } else if (req.action === 'plan_sync') {
      out = syncPlan_(student, req.state, req.totalDays);
    } else if (req.action === 'quiz_get') {
      var qidGet = cleanQuizId_(req.quizId);
      if (!qidGet) throw new Error('請提供有效的單元 ID（quizId）。');
      out = getQuiz_(student, qidGet);
    } else if (req.action === 'quiz_sync') {
      var qidSync = cleanQuizId_(req.quizId);
      if (!qidSync) throw new Error('請提供有效的單元 ID（quizId）。');
      out = syncQuiz_(student, qidSync, req.quizTitle, req.state, req.questionLabels);
    } else {
      throw new Error('不支援的操作：' + req.action);
    }
    out = { ok: true, data: out };
  } catch (err) {
    out = { ok: false, error: String((err && err.message) || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out))
    .setMimeType(ContentService.MimeType.JSON);
}

// 用瀏覽器直接開 /exec 網址時看到這行，代表部署成功
function doGet() {
  return ContentService.createTextOutput('OK：單字＋讀書計畫＋通用互動測驗同步後端已部署，請由 HTML 頁面使用。');
}

// ==========================================================
//  模組 1：英7-9 單字系統（get / sync）
// ==========================================================
function getVocab_(student) {
  var sh = ensureSheet_(VOCAB_SHEET, VOCAB_HEAD, { 1: 120, 6: 360, 7: 165, 9: 260 }, ['A:A', 'F:F', 'I:I'], 'G:G');
  var found = findRow_(sh, student, VOCAB_HEAD.length, 8);
  if (!found) return { exists: false, state: emptyVocab_() };
  return { exists: true, state: parseVocab_(found.json) };
}

function syncVocab_(student, clientState, wordLabels) {
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var sh = ensureSheet_(VOCAB_SHEET, VOCAB_HEAD, { 1: 120, 6: 360, 7: 165, 9: 260 }, ['A:A', 'F:F', 'I:I'], 'G:G');
    var found = findRow_(sh, student, VOCAB_HEAD.length, 8);
    var serverState = found ? parseVocab_(found.json) : emptyVocab_();
    var now = Date.now();
    var cleanClient = sanitizeVocab_(clientState, now);
    var merged = mergeVocab_(serverState, cleanClient);

    var labels = (wordLabels && typeof wordLabels === 'object') ? wordLabels : {};
    var summary = computeVocabSummary_(merged, labels);
    var row = [
      student,
      summary.doneDays,
      summary.mastered,
      summary.red1,
      summary.red2,
      summary.wrongText,
      new Date(now),
      now,
      JSON.stringify(merged)
    ];

    if (found) sh.getRange(found.rowIndex, 1, 1, VOCAB_HEAD.length).setValues([row]);
    else sh.appendRow(row);
    return { exists: true, state: merged, syncedAt: now };
  } finally {
    lock.releaseLock();
  }
}

function emptyVocab_() {
  return { daysDone: {}, wordStatus: {}, resetAt: 0 };
}

function parseVocab_(jsonStr) {
  if (!jsonStr) return emptyVocab_();
  try {
    return sanitizeVocab_(JSON.parse(String(jsonStr)), Date.now() + 86400000);
  } catch (e) {
    return emptyVocab_();
  }
}

function sanitizeVocab_(raw, now) {
  var out = emptyVocab_();
  if (!raw || typeof raw !== 'object') return out;
  var maxAt = now + 60000;
  var rAt = Number(raw.resetAt) || 0;
  out.resetAt = rAt > maxAt ? now : Math.max(0, rAt);

  if (raw.daysDone && typeof raw.daysDone === 'object') {
    Object.keys(raw.daysDone).forEach(function (k) {
      if (!/^\d{2}\/\d{2}$/.test(k)) return;
      var v = raw.daysDone[k];
      var done, at;
      if (typeof v === 'boolean') { done = v; at = 1; }
      else if (v && typeof v === 'object') { done = !!v.done; at = Number(v.at) || 1; }
      else return;
      if (at > maxAt) at = now;
      out.daysDone[k] = { done: done, at: at };
    });
  }

  if (raw.wordStatus && typeof raw.wordStatus === 'object') {
    Object.keys(raw.wordStatus).forEach(function (id) {
      if (!/^[A-Za-z0-9_-]{1,20}$/.test(id)) return;
      var v = raw.wordStatus[id];
      if (!v || typeof v !== 'object') return;
      var lv = Number(v.level);
      if (lv !== -2 && lv !== -1 && lv !== 0 && lv !== 1) lv = 0;
      var at = Number(v.at) || 1;
      if (at > maxAt) at = now;
      out.wordStatus[id] = {
        level: lv,
        hits: Math.max(0, Math.floor(Number(v.hits) || 0)),
        misses: Math.max(0, Math.floor(Number(v.misses) || 0)),
        at: at
      };
    });
  }
  return out;
}

function mergeVocab_(server, client) {
  var resetAt = Math.max(server.resetAt || 0, client.resetAt || 0);
  var out = { daysDone: {}, wordStatus: {}, resetAt: resetAt };
  out.daysDone = mergeMap_(server.daysDone, client.daysDone, resetAt);
  out.wordStatus = mergeMap_(server.wordStatus, client.wordStatus, resetAt);
  return out;
}

function computeVocabSummary_(state, labels) {
  var doneDays = 0;
  Object.keys(state.daysDone).forEach(function (k) {
    if (state.daysDone[k] && state.daysDone[k].done) doneDays++;
  });
  var mastered = 0, red1 = 0, red2 = 0;
  var red2List = [], red1List = [];
  Object.keys(state.wordStatus).forEach(function (id) {
    var st = state.wordStatus[id];
    if (!st) return;
    var name = (labels[id] ? String(labels[id]) : id).replace(/[\r\n]/g, ' ').slice(0, 40);
    if (st.level === 1) mastered++;
    else if (st.level === -1) { red1++; red1List.push(name); }
    else if (st.level === -2) { red2++; red2List.push(name); }
  });
  var parts = [];
  if (red2List.length) parts.push('🔴🔴 ' + red2List.join(', '));
  if (red1List.length) parts.push('🔴 ' + red1List.join(', '));
  return {
    doneDays: doneDays,
    mastered: mastered,
    red1: red1,
    red2: red2,
    wrongText: parts.length ? parts.join(' ｜ ') : '（無錯題）'
  };
}

// ==========================================================
//  模組 2：改良版讀書計畫（plan_get / plan_sync）
// ==========================================================
function getPlan_(student) {
  var sh = ensureSheet_(PLAN_SHEET, PLAN_HEAD, { 1: 120, 4: 340, 5: 165, 7: 260 }, ['A:A', 'C:C', 'D:D', 'G:G'], 'E:E');
  var found = findRow_(sh, student, PLAN_HEAD.length, 6);
  if (!found) return { exists: false, state: emptyPlan_() };
  return { exists: true, state: parsePlan_(found.json) };
}

function syncPlan_(student, clientState, totalDays) {
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var sh = ensureSheet_(PLAN_SHEET, PLAN_HEAD, { 1: 120, 4: 340, 5: 165, 7: 260 }, ['A:A', 'C:C', 'D:D', 'G:G'], 'E:E');
    var found = findRow_(sh, student, PLAN_HEAD.length, 6);
    var serverState = found ? parsePlan_(found.json) : emptyPlan_();
    var now = Date.now();
    var cleanClient = sanitizePlan_(clientState, now);
    var merged = {
      resetAt: Math.max(serverState.resetAt || 0, cleanClient.resetAt || 0),
      days: {}
    };
    merged.days = mergeMap_(serverState.days, cleanClient.days, merged.resetAt);

    var doneList = Object.keys(merged.days).filter(function (k) {
      return merged.days[k] && merged.days[k].done;
    }).sort();
    var total = Math.max(1, Math.floor(Number(totalDays) || 42));
    var pct = Math.round((doneList.length / total) * 100) + '%';
    var prettyDates = doneList.map(function (d) {
      return d.length === 4 ? (d.slice(0, 2) + '/' + d.slice(2)) : d;
    }).join(', ') || '（尚未打卡）';

    var row = [
      student,
      doneList.length,
      pct,
      prettyDates,
      new Date(now),
      now,
      JSON.stringify(merged)
    ];

    if (found) sh.getRange(found.rowIndex, 1, 1, PLAN_HEAD.length).setValues([row]);
    else sh.appendRow(row);
    return { exists: true, state: merged, syncedAt: now };
  } finally {
    lock.releaseLock();
  }
}

function emptyPlan_() {
  return { days: {}, resetAt: 0 };
}

function parsePlan_(jsonStr) {
  if (!jsonStr) return emptyPlan_();
  try {
    return sanitizePlan_(JSON.parse(String(jsonStr)), Date.now() + 86400000);
  } catch (e) {
    return emptyPlan_();
  }
}

function sanitizePlan_(raw, now) {
  var out = emptyPlan_();
  if (!raw || typeof raw !== 'object') return out;
  var maxAt = now + 60000;
  var rAt = Number(raw.resetAt) || 0;
  out.resetAt = rAt > maxAt ? now : Math.max(0, rAt);

  if (raw.days && typeof raw.days === 'object') {
    Object.keys(raw.days).forEach(function (k) {
      if (!/^\d{4}$/.test(k)) return;
      var v = raw.days[k];
      var done, at;
      if (typeof v === 'boolean') { done = v; at = 1; }
      else if (v && typeof v === 'object') { done = !!v.done; at = Number(v.at) || 1; }
      else return;
      if (at > maxAt) at = now;
      out.days[k] = { done: done, at: at };
    });
  }
  return out;
}

// ==========================================================
//  模組 3：通用互動測驗／閃卡（quiz_get / quiz_sync）
// ==========================================================
function getQuiz_(student, quizId) {
  var sh = ensureSheet_(QUIZ_SHEET, QUIZ_HEAD, { 1: 120, 2: 180, 3: 200, 8: 340, 9: 165, 11: 260, 12: 360 }, ['A:A', 'B:B', 'C:C', 'H:H', 'K:K', 'L:L'], 'I:I');
  ensureQuizNoteCol_(sh);
  var found = findQuizRow_(sh, student, quizId);
  if (!found) return { exists: false, state: emptyQuiz_() };
  return { exists: true, state: parseQuiz_(found.json) };
}

function syncQuiz_(student, quizId, quizTitle, clientState, questionLabels) {
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var sh = ensureSheet_(QUIZ_SHEET, QUIZ_HEAD, { 1: 120, 2: 180, 3: 200, 8: 340, 9: 165, 11: 260, 12: 360 }, ['A:A', 'B:B', 'C:C', 'H:H', 'K:K', 'L:L'], 'I:I');
    ensureQuizNoteCol_(sh);
    var found = findQuizRow_(sh, student, quizId);
    var serverState = found ? parseQuiz_(found.json) : emptyQuiz_();
    var now = Date.now();
    var cleanClient = sanitizeQuiz_(clientState, now);
    var merged = mergeQuiz_(serverState, cleanClient);

    var labels = (questionLabels && typeof questionLabels === 'object') ? questionLabels : {};
    var wrongList = [];
    Object.keys(merged.wrongMap).forEach(function (id) {
      var rec = merged.wrongMap[id];
      if (rec && rec.wrong) {
        var lbl = labels[id] ? String(labels[id]).replace(/[\r\n]/g, ' ').slice(0, 30) : id;
        wrongList.push(lbl);
      }
    });
    var knownCount = 0;
    Object.keys(merged.flashKnown).forEach(function (id) {
      if (merged.flashKnown[id] && merged.flashKnown[id].known) knownCount++;
    });

    var title = cleanText_(quizTitle, 60) || (found && found.title) || quizId;
    var row = [
      student,
      quizId,
      title,
      merged.totalDone,
      merged.bestScore === null ? '--' : merged.bestScore,
      wrongList.length,
      knownCount,
      wrongList.length ? wrongList.join('、') : '（無錯題）',
      new Date(now),
      now,
      JSON.stringify(merged),
      merged.note || ''
    ];

    if (found) sh.getRange(found.rowIndex, 1, 1, QUIZ_HEAD.length).setValues([row]);
    else sh.appendRow(row);
    return { exists: true, state: merged, syncedAt: now };
  } finally {
    lock.releaseLock();
  }
}

function ensureQuizNoteCol_(sh) {
  if (sh.getLastRow() >= 1 && !String(sh.getRange(1, 12).getValue() || '').trim()) {
    sh.getRange(1, 12).setValue('學生備註／待加強');
    sh.getRange('L:L').setNumberFormat('@');
    sh.setColumnWidth(12, 360);
  }
}

function emptyQuiz_() {
  return { totalDone: 0, bestScore: null, wrongMap: {}, flashKnown: {}, note: '', noteAt: 0, resetAt: 0 };
}

function parseQuiz_(jsonStr) {
  if (!jsonStr) return emptyQuiz_();
  try {
    return sanitizeQuiz_(JSON.parse(String(jsonStr)), Date.now() + 86400000);
  } catch (e) {
    return emptyQuiz_();
  }
}

function sanitizeQuiz_(raw, now) {
  var out = emptyQuiz_();
  if (!raw || typeof raw !== 'object') return out;
  var maxAt = now + 60000;
  var rAt = Number(raw.resetAt) || 0;
  out.resetAt = rAt > maxAt ? now : Math.max(0, rAt);
  out.totalDone = Math.max(0, Math.floor(Number(raw.totalDone) || 0));
  if (raw.bestScore !== null && raw.bestScore !== undefined && raw.bestScore !== '' && !isNaN(Number(raw.bestScore))) {
    out.bestScore = Math.max(0, Math.min(100, Math.round(Number(raw.bestScore))));
  }
  if (raw.wrongMap && typeof raw.wrongMap === 'object') {
    Object.keys(raw.wrongMap).forEach(function (id) {
      if (!/^[A-Za-z0-9_-]{1,32}$/.test(id)) return;
      var v = raw.wrongMap[id];
      if (!v || typeof v !== 'object') return;
      var at = Number(v.at) || 1;
      if (at > maxAt) at = now;
      out.wrongMap[id] = { wrong: !!v.wrong, at: at };
    });
  }
  if (raw.flashKnown && typeof raw.flashKnown === 'object') {
    Object.keys(raw.flashKnown).forEach(function (id) {
      if (!/^[A-Za-z0-9_-]{1,32}$/.test(id)) return;
      var v = raw.flashKnown[id];
      if (!v || typeof v !== 'object') return;
      var at = Number(v.at) || 1;
      if (at > maxAt) at = now;
      out.flashKnown[id] = { known: !!v.known, at: at };
    });
  }
  if (typeof raw.note === 'string') {
    out.note = raw.note.replace(/^[=+\-@]+/, '').slice(0, 2000);
    var nAt = Number(raw.noteAt) || 0;
    out.noteAt = nAt > maxAt ? now : Math.max(0, nAt);
  }
  return out;
}

function mergeQuiz_(server, client) {
  var resetAt = Math.max(server.resetAt || 0, client.resetAt || 0);
  var sValid = (server.resetAt || 0) >= resetAt;
  var cValid = (client.resetAt || 0) >= resetAt;
  var totalDone = Math.max(sValid ? (server.totalDone || 0) : 0, cValid ? (client.totalDone || 0) : 0);
  var bestScore = null;
  var sBest = sValid ? server.bestScore : null;
  var cBest = cValid ? client.bestScore : null;
  if (sBest !== null && cBest !== null) bestScore = Math.max(sBest, cBest);
  else if (sBest !== null) bestScore = sBest;
  else if (cBest !== null) bestScore = cBest;

  var sNoteOk = (server.noteAt || 0) >= resetAt;
  var cNoteOk = (client.noteAt || 0) >= resetAt;
  var note = '', noteAt = 0;
  if (sNoteOk && cNoteOk) {
    if ((client.noteAt || 0) >= (server.noteAt || 0)) { note = client.note || ''; noteAt = client.noteAt || 0; }
    else { note = server.note || ''; noteAt = server.noteAt || 0; }
  } else if (cNoteOk) { note = client.note || ''; noteAt = client.noteAt || 0; }
  else if (sNoteOk) { note = server.note || ''; noteAt = server.noteAt || 0; }

  return {
    totalDone: totalDone,
    bestScore: bestScore,
    wrongMap: mergeMap_(server.wrongMap, client.wrongMap, resetAt),
    flashKnown: mergeMap_(server.flashKnown, client.flashKnown, resetAt),
    note: note,
    noteAt: noteAt,
    resetAt: resetAt
  };
}

function findQuizRow_(sh, student, quizId) {
  var last = sh.getLastRow();
  if (last < 2) return null;
  var vals = sh.getRange(2, 1, last - 1, QUIZ_HEAD.length).getValues();
  for (var i = 0; i < vals.length; i++) {
    if (String(vals[i][0] || '').trim() === student && String(vals[i][1] || '').trim() === quizId) {
      return { rowIndex: i + 2, title: String(vals[i][2] || '').trim(), json: vals[i][10] };
    }
  }
  return null;
}

function cleanQuizId_(s) {
  s = String(s == null ? '' : s).trim();
  return /^[A-Za-z0-9_-]{1,50}$/.test(s) ? s : '';
}

function cleanText_(s, maxLen) {
  s = String(s == null ? '' : s).trim().replace(/[\r\n]+/g, ' ').replace(/^[=+\-@]+/, '').trim();
  return s.slice(0, maxLen || 60);
}

// ==========================================================
//  共用內部工具
// ==========================================================
function mergeMap_(serverMap, clientMap, resetAt) {
  var out = {};
  var keys = {};
  Object.keys(serverMap || {}).forEach(function (k) { keys[k] = true; });
  Object.keys(clientMap || {}).forEach(function (k) { keys[k] = true; });
  Object.keys(keys).forEach(function (k) {
    var s = serverMap && serverMap[k];
    var c = clientMap && clientMap[k];
    var sValid = s && (s.at || 0) >= resetAt;
    var cValid = c && (c.at || 0) >= resetAt;
    if (!sValid && !cValid) return;
    if (sValid && !cValid) out[k] = s;
    else if (!sValid && cValid) out[k] = c;
    else out[k] = (c.at > s.at) ? c : s;
  });
  return out;
}

function ensureSheet_(name, head, widths, textCols, dateCol) {
  var ss = SpreadsheetApp.openById(SHEET_ID);
  var sh = ss.getSheetByName(name) || ss.insertSheet(name);
  if (sh.getLastRow() === 0) {
    sh.appendRow(head);
    sh.setFrozenRows(1);
    (textCols || []).forEach(function (col) { sh.getRange(col).setNumberFormat('@'); });
    if (dateCol) sh.getRange(dateCol).setNumberFormat('yyyy/mm/dd hh:mm:ss');
    if (widths) {
      Object.keys(widths).forEach(function (c) { sh.setColumnWidth(Number(c), widths[c]); });
    }
  }
  return sh;
}

function findRow_(sh, student, numCols, jsonColIdx) {
  var last = sh.getLastRow();
  if (last < 2) return null;
  var vals = sh.getRange(2, 1, last - 1, numCols).getValues();
  for (var i = 0; i < vals.length; i++) {
    if (String(vals[i][0] || '').trim() === student) {
      return { rowIndex: i + 2, json: vals[i][jsonColIdx] };
    }
  }
  return null;
}

function cleanStudent_(s) {
  s = String(s == null ? '' : s).trim().replace(/\s+/g, ' ');
  s = s.replace(/^[=+\-@]+/, '').trim();
  if (!s || s.length > 30) return '';
  return s;
}
