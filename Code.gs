/**
 * Study Hub — Google Apps Script Bridge (Code.gs)
 * Bound directly to: "💪 Daily Routines Streaks"
 *
 * Security & Isolation:
 *   - Fail-closed token auth: requires `STUDYHUB_TOKEN` in Script Properties
 *     to match `?token=` (doGet) or `payload.token` (doPost).
 *   - Strict allowlist: only reads/writes explicitly whitelisted study tabs;
 *     all other tabs are denied by `getAllowedSheet_()`.
 *   - In `Gemini_Updated_Data`, only processes rows tagged `[Owner: Standard_Study]`.
 */

const ALLOWED_TABS = {
  SPRINT_LESSONS_LOG: 'Sprint_Lessons_Log',
  SHORT_PRIMERS: 'Short_Primers',
  GEMINI_UPDATED_DATA: 'Gemini_Updated_Data',
  PORTFOLIO_PROJECTS_TRACKER: 'Portfolio_Projects_Tracker',
  STUDY_TODOS: 'STUDY_TODOS',
  TECH_CURRICULUM_TRACKER: 'Tech_Curriculum_Tracker',
  SK_TECH_MEDICAL_TRACKER: 'SK_Tech_Medical_Tracker',
  HUMAN_STUDY_ROUTINE: '_Human_Study_Routine',
  STREAK_GOALS: 'Streak_Goals:',
  WORKOUT_PLAN: 'Workout_Plan',
  WORKOUT_LOG: 'Workout_Log',
  WORKOUT_HISTORY: 'Workout_History',
};

const ALLOWED_TAB_SET = Object.keys(ALLOWED_TABS).reduce(function (acc, k) {
  acc[ALLOWED_TABS[k]] = true;
  return acc;
}, {});

const PASS_THRESHOLD_PCT = 80;

/**
 * GET endpoint: returns activeArc, currentLesson, quizQuestions,
 * missedBank, notebookUrl, mediaSlot, and habits as JSON.
 */
function doGet(e) {
  try {
    const token = e && e.parameter && e.parameter.token ? String(e.parameter.token) : '';
    const authErr = checkAuth_(token);
    if (authErr) return jsonResponse_({ ok: false, error: authErr });

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    ensureStudyHubContractSynced_(ss);
    let snap = buildStudySnapshot_(ss);
    const fallbackInfo = maybeGenerateMissingLesson_(ss, snap);
    if (fallbackInfo && fallbackInfo.status === 'GENERATED') {
      snap = buildStudySnapshot_(ss);
    }
    const managedCourses = readManagedCourses_(ss);
    const workout = readWorkoutState_(ss);

    return jsonResponse_({
      ok: true,
      activeArc: snap.activeArc,
      activeBookPipeline: snap.activeBookPipeline,
      progressPct: snap.progressPct,
      visualRotationIndex: snap.visualRotationIndex,
      currentLesson: snap.currentLesson,
      pendingLessons: snap.pendingLessons,
      projectLessons: snap.projectLessons,
      quizQuestions: snap.quizQuestions,
      missedBank: snap.missedBank,
      studioCheckoffs: snap.studioCheckoffs,
      studyFlags: snap.studyFlags,
      stickingPoints: snap.stickingPoints,
      notebookUrl: snap.notebookUrl,
      primerNotebookUrl: snap.primerNotebookUrl,
      newsNotebookUrl: snap.newsNotebookUrl,
      mediaSlot: snap.mediaSlot,
      mediaRecommendations: snap.mediaRecommendations,
      managedCourses: managedCourses,
      shortPrimers: snap.shortPrimers,
      workout: workout,
      newsDigest: snap.newsDigest,
      habits: snap.habits,
      fallbackInfo: fallbackInfo,
      serverTime: new Date().toISOString(),
    });
  } catch (err) {
    return jsonResponse_({
      ok: false,
      error: err && err.message ? err.message : String(err),
    });
  }
}

/**
 * POST endpoint: accepts Content-Type: text/plain;charset=utf-8
 * to avoid Apps Script CORS preflight errors.
 */
function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);

  try {
    const raw = e && e.postData && e.postData.contents ? e.postData.contents : '{}';
    const payload = JSON.parse(raw);
    const authErr = checkAuth_(payload && payload.token ? String(payload.token) : '');
    if (authErr) return jsonResponse_({ ok: false, error: authErr });

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const now = new Date();
    const todayIso = Utilities.formatDate(now, Session.getScriptTimeZone(), 'yyyy-MM-dd');
    const opId = payload && payload.clientOpId ? String(payload.clientOpId).trim() : '';

    if (opId && hasProcessedOpId_(opId)) {
      return jsonResponse_({
        ok: true,
        deduplicated: true,
        habits: readStreakGoals_(ss),
        workout: readWorkoutState_(ss),
        studioCheckoffs: readStudioCheckoffs_(),
        studyFlags: readStudyFlags_(),
        savedAt: now.toISOString(),
      });
    }

    const result = dispatchPost_(ss, payload, now, todayIso);
    if (result && result.ok && opId) {
      recordProcessedOpId_(opId);
    }
    return jsonResponse_(result);
  } catch (err) {
    return jsonResponse_({
      ok: false,
      error: err && err.message ? err.message : String(err),
    });
  } finally {
    lock.releaseLock();
  }
}

function hasProcessedOpId_(opId) {
  if (!opId) return false;
  try {
    const raw = PropertiesService.getScriptProperties().getProperty('RECENT_OP_IDS') || '[]';
    const list = JSON.parse(raw);
    return Array.isArray(list) && list.indexOf(opId) !== -1;
  } catch (_) {
    return false;
  }
}

function recordProcessedOpId_(opId) {
  if (!opId) return;
  try {
    const props = PropertiesService.getScriptProperties();
    const raw = props.getProperty('RECENT_OP_IDS') || '[]';
    const list = JSON.parse(raw);
    const arr = Array.isArray(list) ? list : [];
    if (arr.indexOf(opId) === -1) {
      arr.push(opId);
      if (arr.length > 40) arr.splice(0, arr.length - 40);
      props.setProperty('RECENT_OP_IDS', JSON.stringify(arr));
    }
  } catch (_) {}
}

function dispatchPost_(ss, payload, now, todayIso) {
  const answers = Array.isArray(payload.answers) ? payload.answers : [];
  const audioDone = Boolean(payload.audio_done);
  const lessonCode = String(payload.lessonCode || '');
  const rowIndex = Number(payload.rowIndex) || 0;
  if (payload.action === 'toggle_duolingo') {
    const habits = updateStreakGoals_(ss, {
      duolingoDone: Boolean(payload.duolingoDone),
      todayIso: todayIso,
    });
    return { ok: true, habits: habits, savedAt: now.toISOString() };
  }

  if (payload.action === 'toggle_khan') {
    const weekKey = currentWeekKey_(now);
    PropertiesService.getScriptProperties().setProperty('KHAN_WEEK_DONE', payload.khanDone ? weekKey : '');
    const habits = readStreakGoals_(ss);
    return { ok: true, habits: habits, savedAt: now.toISOString() };
  }

  if (payload.action === 'toggle_cert') {
    const weekKey = currentWeekKey_(now);
    const done = Boolean(payload.certDone);
    PropertiesService.getScriptProperties().setProperty('CERT_WEEK_DONE', done ? weekKey : '');
    const habits = (done && payload.countAsStudy !== false)
      ? updateStreakGoals_(ss, { studyPassed: true, todayIso: todayIso })
      : readStreakGoals_(ss);
    return { ok: true, habits: habits, savedAt: now.toISOString() };
  }

  if (payload.action === 'finish_workout') {
    const workout = logWorkoutSession_(ss, payload, now, todayIso);
    return { ok: true, workout: workout, savedAt: now.toISOString() };
  }

  if (payload.action === 'update_workout_session') {
    const workout = updateWorkoutSession_(ss, payload, now);
    return { ok: true, workout: workout, savedAt: now.toISOString() };
  }

  if (payload.action === 'set_week_pattern') {
    const workout = setWorkoutWeekPattern_(ss, payload, now);
    return { ok: true, workout: workout, savedAt: now.toISOString() };
  }

  if (payload.action === 'undo_workout_day') {
    const workout = undoWorkoutSession_(ss, payload, now);
    return { ok: true, workout: workout, savedAt: now.toISOString() };
  }

  if (payload.action === 'save_studio_checkoffs') {
    const checkoffs = saveStudioCheckoffs_(payload, now);
    return { ok: true, studioCheckoffs: checkoffs, savedAt: now.toISOString() };
  }

  if (payload.action === 'save_study_flag') {
    const studyFlags = saveStudyFlag_(ss, payload, now);
    return { ok: true, studyFlags: studyFlags, savedAt: now.toISOString() };
  }

  if (payload.action === 'generate_fallback_lesson') {
    const snapNow = buildStudySnapshot_(ss);
    const fb = maybeGenerateMissingLesson_(ss, snapNow);
    const snapAfter = fb && fb.status === 'GENERATED' ? buildStudySnapshot_(ss) : snapNow;
    return {
      ok: true,
      fallbackInfo: fb,
      studySnapshot: snapAfter,
      savedAt: now.toISOString(),
    };
  }

  if (payload.action === 'upsert_study_content') {
    const upserted = upsertStudyContent_(ss, payload, todayIso);
    return {
      ok: true,
      updated: upserted,
      studySnapshot: buildStudySnapshot_(ss),
      savedAt: now.toISOString(),
    };
  }

  if (payload.action === 'upload_lesson_audio') {
    const audioRes = uploadLessonAudio_(ss, payload, now);
    return {
      ok: true,
      audioUrl: audioRes.audioUrl,
      prunedCount: audioRes.prunedCount,
      studySnapshot: buildStudySnapshot_(ss),
      savedAt: now.toISOString(),
    };
  }

  if (payload.action === 'queue_missed_bank_push') {
    const gemini = readGeminiStandardStudy_(ss);
    const activeArc = normalizeActiveArc_(gemini.Active_Study_Arc);
    const sprintNow = readSprintLessons_(ss, activeArc);
    const nbUrl = resolveNotebookUrl_(gemini.Pillar_Notebook_URLs, activeArc, sprintNow.currentLesson, gemini.Active_Book_Pipeline);
    const weakItems = sprintNow.missedBankItems.concat(sprintNow.examQueueItems || []);
    const weakQuestions = sprintNow.missedBankQuestions.concat(sprintNow.examQueueQuestions || []);
    const missedNb = resolveMissedBankNotebookUrl_(weakItems, gemini, activeArc, nbUrl);
    const brief = buildMissedBankBrief_(activeArc, weakItems, weakQuestions, missedNb);
    const docUrl = syncWeakSpotsDoc_(brief.markdown);
    const status = payload.markSynced ? 'SYNCED' : 'PENDING_PUSH';
    writeMissedBankQueueRow_(ss, {
      todayIso: todayIso,
      nowIso: now.toISOString(),
      status: status,
      openCount: weakItems.length,
      fingerprint: brief.fingerprint,
      targetNotebookUrl: missedNb,
      weakSpotsDocUrl: docUrl,
      compiledSourceText: brief.markdown,
    });
    return {
      ok: true,
      missedBankSyncStatus: status,
      missedBankNotebookUrl: missedNb,
      weakSpotsDocUrl: docUrl,
      savedAt: now.toISOString(),
    };
  }

  if (payload.action === 'toggle_sick_pause') {
    const props = PropertiesService.getScriptProperties();
    if (payload.pause) {
      const until = new Date(now.getTime() + 14 * 24 * 60 * 60 * 1000);
      const untilIso = Utilities.formatDate(until, Session.getScriptTimeZone(), 'yyyy-MM-dd');
      props.setProperty('WORKOUT_PAUSED_UNTIL', untilIso);
    } else {
      props.deleteProperty('WORKOUT_PAUSED_UNTIL');
    }
    const workout = readWorkoutState_(ss);
    return { ok: true, workout: workout, savedAt: now.toISOString() };
  }

  const scorePct = Number(payload.scorePct) || 0;
  const isExamGate = Boolean(payload.isExamGate || /^\[(B-Finisher|P\d+-Block\.\d+)\]/i.test(lessonCode));
  const passed = answers.length === 0 ? true : (scorePct >= PASS_THRESHOLD_PCT);
  const sectionCompleted = payload.mode === 'missed_drill' ? false : (!isExamGate || passed);

  // 1. Update Sprint_Lessons_Log (or Short_Primers / MISSED_BANK drill)
  const logResult = payload.mode === 'missed_drill'
    ? resolveMissedBankItems_(ss, answers, now.toISOString())
    : (payload.mode === 'primer'
        ? writePrimerAttempt_(ss, {
            lessonCode: lessonCode,
            rowIndex: rowIndex,
            answers: answers,
            passed: passed,
            scorePct: scorePct,
            todayIso: todayIso,
            nowIso: now.toISOString(),
          })
        : writeSprintAttempt_(ss, {
            lessonCode: lessonCode,
            rowIndex: rowIndex,
            audioDone: audioDone,
            answers: answers,
            scorePct: scorePct,
            passed: passed,
            isExamGate: isExamGate,
            isDayB: Boolean(payload.isDayB),
            todayIso: todayIso,
            nowIso: now.toISOString(),
          }));

  // 2. Update Streak_Goals: (Study and optional Duolingo rows only)
  const habits = updateStreakGoals_(ss, {
    studyPassed: Boolean(sectionCompleted || passed),
    duolingoDone: payload.duolingoDone,
    todayIso: todayIso,
  });

  const sprintAfter = readSprintLessons_(ss);
  if ((logResult.missedAdded || 0) > 0 || (logResult.resolvedCount || 0) > 0 || (logResult.examQueued || 0) > 0) {
    try {
      const geminiAfter = readGeminiStandardStudy_(ss);
      const activeArcAfter = normalizeActiveArc_(geminiAfter.Active_Study_Arc);
      const nbAfter = resolveNotebookUrl_(geminiAfter.Pillar_Notebook_URLs, activeArcAfter, sprintAfter.currentLesson, geminiAfter.Active_Book_Pipeline);
      const weakItemsAfter = sprintAfter.missedBankItems.concat(sprintAfter.examQueueItems || []);
      const weakQuestionsAfter = sprintAfter.missedBankQuestions.concat(sprintAfter.examQueueQuestions || []);
      const missedNbAfter = resolveMissedBankNotebookUrl_(weakItemsAfter, geminiAfter, activeArcAfter, nbAfter);
      const briefAfter = buildMissedBankBrief_(activeArcAfter, weakItemsAfter, weakQuestionsAfter, missedNbAfter);
      writeMissedBankQueueRow_(ss, {
        todayIso: todayIso,
        nowIso: now.toISOString(),
        status: weakItemsAfter.length > 0 ? 'PENDING_PUSH' : 'SYNCED',
        openCount: weakItemsAfter.length,
        fingerprint: briefAfter.fingerprint,
        targetNotebookUrl: missedNbAfter,
        compiledSourceText: briefAfter.markdown,
      });
    } catch (_) {}
  }

  const studySnapshot = buildStudySnapshot_(ss);

  return {
    ok: true,
    passed: passed,
    completed: sectionCompleted,
    scorePct: scorePct,
    missedAdded: logResult.missedAdded || 0,
    resolvedCount: logResult.resolvedCount || 0,
    examQueued: logResult.examQueued || 0,
    missedBankCount: studySnapshot.missedBank.count,
    examQueueCount: studySnapshot.missedBank.examQueueCount,
    stickingPointCount: studySnapshot.stickingPoints.count,
    habits: habits,
    studySnapshot: studySnapshot,
    savedAt: now.toISOString(),
  };
}

/* -------------------------------------------------------------------------- */
/* Auth & Tab Access Guard                                                    */
/* -------------------------------------------------------------------------- */

function checkAuth_(providedToken) {
  const expected = PropertiesService.getScriptProperties().getProperty('STUDYHUB_TOKEN');
  if (!expected) {
    return 'Server token not configured. Set STUDYHUB_TOKEN in Script Properties.';
  }
  if (!providedToken || providedToken !== expected) {
    return 'Unauthorized';
  }
  return null;
}

function getAllowedSheet_(ss, tabName) {
  if (!ALLOWED_TAB_SET[tabName]) {
    throw new Error('Access denied to non-whitelisted tab: ' + tabName);
  }
  return ss.getSheetByName(tabName);
}

/* -------------------------------------------------------------------------- */
/* Gemini_Updated_Data ([Owner: Standard_Study] only)                         */
/* -------------------------------------------------------------------------- */

function parseDateOrderKey_(val) {
  if (!val) return '';
  if (isDate_(val)) {
    try {
      return Utilities.formatDate(val, Session.getScriptTimeZone(), 'yyyy-MM-dd');
    } catch (_) {}
  }
  const s = String(val).trim();
  let m = s.match(/^(\d{4})-(\d{2})-(\d{2})/);
  if (m) return m[1] + '-' + m[2] + '-' + m[3];
  m = s.match(/^(\d{2})\/(\d{2})\/(\d{4})/);
  if (m) return m[3] + '-' + m[2] + '-' + m[1];
  return '';
}

function readGeminiStandardStudy_(ss) {
  const sheet = getAllowedSheet_(ss, ALLOWED_TABS.GEMINI_UPDATED_DATA);
  if (!sheet) return {};
  const rows = sheet.getDataRange().getValues();
  if (!rows.length) return {};

  const headers = rows[0];
  const colName = findExactCol_(headers, ['name', 'key']);
  const colComments = findExactCol_(headers, ['comments', 'value']);
  const colDate = findExactCol_(headers, ['date']);
  const isTabularLog = colName > 0 && colComments >= 0;

  const out = {};
  const outDates = {};

  for (let i = 1; i < rows.length; i++) {
    const row = rows[i];
    const rowJoined = row.map(function (c) { return String(c || ''); }).join(' | ');
    if (rowJoined.indexOf('[Owner: Standard_Study]') === -1) continue;

    if (isTabularLog) {
      const key = String(row[colName] || '').trim();
      if (!key) continue;
      const rawVal = row[colComments] !== undefined ? String(row[colComments]) : '';
      const cleanVal = rawVal.replace(/^\[Owner:\s*Standard_Study\]\s*/i, '').trim();
      const dateKey = colDate >= 0 ? parseDateOrderKey_(row[colDate]) : '';
      if (!Object.prototype.hasOwnProperty.call(out, key) || !outDates[key] || (dateKey && dateKey >= outDates[key])) {
        out[key] = cleanVal;
        outDates[key] = dateKey;
      }
    } else {
      const key = String(row[0] || '').trim();
      const val = row[1] !== undefined ? row[1] : '';
      if (key) out[key] = val;
    }
  }
  return out;
}

/* -------------------------------------------------------------------------- */
/* Sprint_Lessons_Log                                                         */
/* -------------------------------------------------------------------------- */

function findExactCol_(headers, candidates) {
  const lower = headers.map(function (h) { return String(h || '').trim().toLowerCase(); });
  for (let c = 0; c < candidates.length; c++) {
    const target = candidates[c].toLowerCase();
    for (let i = 0; i < lower.length; i++) {
      if (lower[i] === target) return i;
    }
  }
  return -1;
}

function findCol_(headers, candidates) {
  const exact = findExactCol_(headers, candidates);
  if (exact >= 0) return exact;
  const lower = headers.map(function (h) { return String(h || '').trim().toLowerCase(); });
  for (let c = 0; c < candidates.length; c++) {
    const target = candidates[c].toLowerCase();
    for (let i = 0; i < lower.length; i++) {
      if (lower[i].indexOf(target) !== -1) return i;
    }
  }
  return -1;
}

function readSprintLessons_(ss, activeArc) {
  const sheet = getAllowedSheet_(ss, ALLOWED_TABS.SPRINT_LESSONS_LOG);
  if (!sheet) {
    return {
      currentLesson: null,
      quizQuestions: [],
      missedBankCount: 0,
      missedBankItems: [],
      stickingPointCount: 0,
      stickingPointItems: [],
      newsItems: [],
      pendingLessons: [],
      projectLessons: [],
      completedLessons: 0,
      totalLessons: 0,
    };
  }

  const rows = sheet.getDataRange().getValues();
  if (rows.length < 2) {
    return {
      currentLesson: null,
      quizQuestions: [],
      missedBankCount: 0,
      missedBankItems: [],
      stickingPointCount: 0,
      stickingPointItems: [],
      newsItems: [],
      pendingLessons: [],
      projectLessons: [],
      completedLessons: 0,
      totalLessons: 0,
    };
  }

  const headers = rows[0];
  const exactCode = findExactCol_(headers, ['lesson_code', 'code', 'lesson_id', 'id']);
  const colCode = exactCode >= 0 ? exactCode : Math.max(0, findCol_(headers, ['lesson_code', 'code']));
  const colSprintDay = findCol_(headers, ['sprint & day', 'sprint_day', 'sprint']);
  const colTitle = findCol_(headers, ['title', 'topic', 'chapter', 'lesson_title']);
  const colTheory = findExactCol_(headers, ['lesson theory', 'lesson_theory', 'summary']);
  const colMaterial = findCol_(headers, ['study_material', 'study material', 'theory', 'guide']);
  const colStatus = findCol_(headers, ['status', 'state']);
  const colAudio = findCol_(headers, ['audio_done', 'audio', 'listened']);
  const colQuiz = findCol_(headers, ['quiz_questions', 'quiz questions', 'questions']);
  const colAnswerKey = findCol_(headers, ['answer_key', 'answer keys', 'rubric', 'answers']);
  const colFeedback = findCol_(headers, ['last_attempt_feedback_and_next_review', 'feedback', 'next_review']);
  const colSticking = findCol_(headers, ['sticking_point', 'sticking point']);
  const colRemediationUrl = findCol_(headers, ['remediation_url', 'resource_url', 'external_resource']);
  const colNotebookUrl = findCol_(headers, ['notebooklm_url', 'notebook_url', 'notebooklm']);
  const colAudioUrl = findCol_(headers, ['audio_url', 'audio url', 'audio_link', 'podcast_url']);

  const missedBankItems = [];
  const missedBankQuestions = [];
  const examQueueItems = [];
  const examQueueQuestions = [];
  const allMissedQuestions = [];
  const missedByKey = {};
  const stickingPointItems = [];
  const newsItems = [];
  const pendingLessons = [];
  const lockedPendingLessons = [];
  const projectLessons = [];
  let completedLessons = 0;
  let totalLessons = 0;
  let firstPendingLesson = null;
  let arcMatchedPendingLesson = null;
  let oldestStickingLesson = null;
  const isBookArc = String(activeArc || '').toLowerCase().indexOf('book') !== -1;

  for (let i = 1; i < rows.length; i++) {
    const r = rows[i];
    const col0Val = String(r[0] || '').trim();
    const codeColVal = String(r[colCode] || '').trim();
    const sprintDayVal = colSprintDay >= 0 ? String(r[colSprintDay] || '').trim() : '';

    // Permanent MISSED_BANK: rows (may live in col 0 or colCode)
    const missedCode = col0Val.indexOf('MISSED_BANK:') === 0
      ? col0Val
      : (codeColVal.indexOf('MISSED_BANK:') === 0 ? codeColVal : '');
    if (missedCode) {
      const statusVal = colStatus >= 0 ? String(r[colStatus] || '').trim().toLowerCase() : '';
      if (statusVal === 'duplicate') continue;
      const rawQ = colQuiz >= 0 ? String(r[colQuiz] || '').trim() : '';
      let qObj = null;
      if (rawQ) {
        try { qObj = JSON.parse(rawQ); } catch (_) {}
      }
      const missedPrompt = (colTitle >= 0 && r[colTitle] ? String(r[colTitle]).trim() : '') ||
        (r[1] ? String(r[1]).trim() : '') ||
        missedCode;
      if (!qObj || typeof qObj !== 'object') {
        qObj = {
          id: missedCode,
          type: 'open_ended',
          topic: 'Missed Bank',
          prompt: missedPrompt,
          rubric: colFeedback >= 0 && r[colFeedback] ? String(r[colFeedback]) : 'Review your chapter notes.',
        };
      }
      const srcMatch = missedCode.match(/^MISSED_BANK:(\[[^\]]+\]|[^:]+):/i);
      const srcCode = srcMatch ? srcMatch[1] : '';
      const rawFeedback = colFeedback >= 0 ? String(r[colFeedback] || '') : '';
      const fsrs = parseFsrsMeta_(rawFeedback);
      qObj._missedRowIndex = i + 1;
      qObj._missedKey = missedCode;
      qObj._recapSourceCode = srcCode;
      qObj._fsrsIntervalDays = fsrs.intervalDays;
      qObj._fsrsDueDate = fsrs.dueDate;
      if (!qObj.resource_url && colRemediationUrl >= 0 && r[colRemediationUrl]) {
        qObj.resource_url = String(r[colRemediationUrl]).trim();
      }

      const bucket = (statusVal === 'exam_queue' || /exam/i.test(statusVal))
        ? 'exam'
        : ((statusVal === 'resolved' || statusVal === 'passed') ? 'resolved' : 'open');
      const rank = bucket === 'exam' ? 3 : (bucket === 'open' ? 2 : 1);
      const entry = {
        rank: rank,
        bucket: bucket,
        item: {
          rowIndex: i + 1,
          code: missedCode,
          sourceCode: srcCode,
          status: bucket === 'exam' ? 'Exam_Queue' : (bucket === 'open' ? 'Open' : 'Resolved'),
          prompt: missedPrompt,
          feedback: rawFeedback,
          intervalDays: fsrs.intervalDays,
          dueDate: fsrs.dueDate,
        },
        qObj: qObj,
      };
      if (!missedByKey[missedCode] || entry.rank >= missedByKey[missedCode].rank) {
        missedByKey[missedCode] = entry;
      }
      continue;
    }

    const rawCode = codeColVal || sprintDayVal;
    if (!rawCode) continue;
    const rawTitle = colTitle >= 0 && !isDate_(r[colTitle]) ? String(r[colTitle] || '').trim() : '';

    // Security & noise boundary: never expose work/HSF reminders or legacy habit nudges in StudyHub
    if (/\b(work routine|hsf[\s_-]?mad|utvecklingssamtal|solveig)\b/i.test(rawCode + ' ' + rawTitle)) {
      continue;
    }
    if (/^(datacamp\s*\(daily\)|khan academy\s*\(weekly\))$/i.test(rawCode)) {
      continue;
    }

    const rawMaterialCell = colMaterial >= 0 ? r[colMaterial] : '';
    const primaryMaterial = isDate_(rawMaterialCell) ? '' : String(rawMaterialCell || '').trim();
    const theoryFallback = (colTheory >= 0 && colTheory !== colMaterial && !isDate_(r[colTheory]))
      ? String(r[colTheory] || '').trim()
      : '';
    const rawMaterial = primaryMaterial || theoryFallback;

    // Route [N-*] Tech News Pulse rows to newsItems instead of Core Study
    if (/^\[N[-_]/i.test(rawCode)) {
      newsItems.push({
        id: 'sprint-' + (i + 1),
        code: rawCode,
        title: rawTitle || 'Tech News Pulse',
        body: rawMaterial || rawTitle || rawCode,
        url: '',
      });
      continue;
    }

    totalLessons++;
    const statusStr = colStatus >= 0 ? String(r[colStatus] || '').trim().toLowerCase() : '';
    const isPassed = statusStr === 'passed' || statusStr === 'done' || statusStr === 'complete' || statusStr === 'completed' || /^\[x\]/i.test(statusStr);
    if (isPassed) completedLessons++;

    const isLocked = /locked\s+until/i.test(statusStr);
    const stickingFromCol = colSticking >= 0 ? String(r[colSticking] || '').trim() : '';
    const stickingFromStatus = /sticking_point/i.test(statusStr) ? 'STICKING_POINT' : '';
    const stickingTag = stickingFromCol || stickingFromStatus;
    const hasSticking = Boolean(stickingTag) && !isPassed;
    const isLongCode = rawCode.length > 32;

    const lessonObj = {
      rowIndex: i + 1,
      code: isLongCode ? ('Row ' + (i + 1)) : rawCode,
      title: rawTitle || (isLongCode ? 'Current Lesson' : rawCode),
      studyMaterial: rawMaterial || (isLongCode ? rawCode : ''),
      status: colStatus >= 0 ? String(r[colStatus] || 'Pending') : 'Pending',
      audio_done: colAudio >= 0 ? toBool_(r[colAudio]) : false,
      sticking_point: stickingTag,
      remediationUrl: colRemediationUrl >= 0 ? String(r[colRemediationUrl] || '').trim() : '',
      notebookUrl: colNotebookUrl >= 0 ? String(r[colNotebookUrl] || '').trim() : '',
      audioUrl: colAudioUrl >= 0 ? String(r[colAudioUrl] || '').trim() : '',
      feedback: colFeedback >= 0 ? String(r[colFeedback] || '') : '',
      isDayB: false,
      isLocked: isLocked,
      isExamGate: /^\[(B-Finisher|P\d+-Block\.\d+)\]/i.test(isLongCode ? '' : rawCode),
      hasRichMaterial: Boolean(primaryMaterial),
      rawQuiz: colQuiz >= 0 ? String(r[colQuiz] || '') : '',
      rawAnswers: colAnswerKey >= 0 ? String(r[colAnswerKey] || '') : '',
    };

    if (hasSticking) {
      stickingPointItems.push({ code: lessonObj.code, title: lessonObj.title, tag: stickingTag });
      if (!oldestStickingLesson) oldestStickingLesson = lessonObj;
    }

    if (!isPassed) {
      if (/^\[(BP|TP)-D\.\d+\]/i.test(rawCode)) {
        projectLessons.push({
          rowIndex: lessonObj.rowIndex,
          code: lessonObj.code,
          title: lessonObj.title,
          studyMaterial: lessonObj.studyMaterial,
          status: lessonObj.status,
          quizQuestions: parseQuizQuestions_(lessonObj.rawQuiz, lessonObj.rawAnswers),
        });
      } else {
        const pendingItem = {
          rowIndex: lessonObj.rowIndex,
          code: lessonObj.code,
          title: lessonObj.title,
          studyMaterial: lessonObj.studyMaterial,
          status: lessonObj.status,
          audio_done: lessonObj.audio_done,
          isDayB: false,
          isLocked: lessonObj.isLocked,
          isExamGate: lessonObj.isExamGate,
          remediationUrl: lessonObj.remediationUrl,
          notebookUrl: lessonObj.notebookUrl,
          audioUrl: lessonObj.audioUrl,
          quizQuestions: parseQuizQuestions_(lessonObj.rawQuiz, lessonObj.rawAnswers),
        };
        if (isLocked) lockedPendingLessons.push(pendingItem);
        else pendingLessons.push(pendingItem);
      }
    }

    if (!isPassed && !isLocked && !firstPendingLesson && !/^\[(BP|TP)-D\.\d+\]/i.test(rawCode)) {
      firstPendingLesson = lessonObj;
    }
    if (!isPassed && !isLocked && isBookArc && !arcMatchedPendingLesson && /^\[B[-_]/i.test(rawCode)) {
      arcMatchedPendingLesson = lessonObj;
    }
  }

  Object.keys(missedByKey).forEach(function (k) {
    const entry = missedByKey[k];
    allMissedQuestions.push(entry.qObj);
    if (entry.bucket === 'exam') {
      examQueueItems.push(entry.item);
      const eq = Object.assign({}, entry.qObj, { _fromExamQueue: true });
      examQueueQuestions.push(eq);
    } else if (entry.bucket === 'open') {
      missedBankItems.push(entry.item);
      missedBankQuestions.push(entry.qObj);
    }
  });

  // Helper: attach up to 2 Open MISSED_BANK questions from earlier lessons for intermittent repetition
  const enrichLessonQuestions = function (lessonItem, baseQuestions) {
    const base = Array.isArray(baseQuestions) ? baseQuestions.slice() : [];
    if (lessonItem.isExamGate) {
      const seen = {};
      base.forEach(function (q) { seen[String(q.id || '') + '|' + String(q.prompt || '')] = true; });
      const examPool = examQueueQuestions.concat(missedBankQuestions);
      examPool.forEach(function (mq) {
        const sig = String(mq.id || '') + '|' + String(mq.prompt || '');
        if (!seen[sig]) {
          seen[sig] = true;
          base.push(Object.assign({}, mq));
        }
      });
      lessonItem.recapCount = 0;
      lessonItem.examMissedCount = examPool.length;
      return base;
    }
    if (base.length === 0 || missedBankQuestions.length === 0) {
      lessonItem.recapCount = 0;
      return base;
    }
    const seen = {};
    base.forEach(function (q) { seen[String(q.prompt || '').trim().toLowerCase()] = true; });
    let added = 0;
    const myCode = String(lessonItem.code || '').trim().toLowerCase();
    const todayIsoNow = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
    for (let m = 0; m < missedBankQuestions.length && added < 2; m++) {
      const mq = missedBankQuestions[m];
      if (mq._fsrsDueDate && mq._fsrsDueDate > todayIsoNow) continue;
      const src = String(mq._recapSourceCode || '').trim().toLowerCase();
      if (src && myCode && (src === myCode || myCode.indexOf(src) === 0)) continue;
      const pSig = String(mq.prompt || '').trim().toLowerCase();
      if (pSig && seen[pSig]) continue;
      if (pSig) seen[pSig] = true;
      base.push(Object.assign({}, mq, {
        _isInterleavedRecap: true,
        _recapSourceCode: mq._recapSourceCode || 'Earlier',
      }));
      added++;
    }
    lessonItem.recapCount = added;
    return base;
  };

  // Forward-first selection: never let a prior miss block chapter progression
  const selected = arcMatchedPendingLesson || firstPendingLesson || (lockedPendingLessons.length ? lockedPendingLessons[0] : null);

  let quizQuestions = [];
  if (selected) {
    const rawParsed = selected.rawQuiz !== undefined
      ? parseQuizQuestions_(selected.rawQuiz, selected.rawAnswers)
      : (selected.quizQuestions || []);
    quizQuestions = enrichLessonQuestions(selected, rawParsed);
    delete selected.rawQuiz;
    delete selected.rawAnswers;
  }

  // Enrich all pending lessons with intermittent recaps (or exam misses for exam gates)
  const orderedPending = pendingLessons.concat(lockedPendingLessons);
  orderedPending.forEach(function (item) {
    item.quizQuestions = enrichLessonQuestions(item, item.quizQuestions);
  });

  // Keep selected currentLesson first in pendingLessons so UI opens directly on it
  if (selected && orderedPending.length > 1) {
    const selIdx = orderedPending.findIndex(function (p) { return p.rowIndex === selected.rowIndex; });
    if (selIdx > 0) {
      const moved = orderedPending.splice(selIdx, 1)[0];
      if (selected.isExamGate) moved.isExamGate = true;
      moved.recapCount = selected.recapCount || 0;
      moved.quizQuestions = quizQuestions;
      orderedPending.unshift(moved);
    } else if (selIdx === 0) {
      orderedPending[0].recapCount = selected.recapCount || 0;
      orderedPending[0].quizQuestions = quizQuestions;
    }
  }

  return {
    currentLesson: selected,
    quizQuestions: quizQuestions,
    missedBankCount: missedBankItems.length,
    missedBankItems: missedBankItems.slice(0, 20),
    missedBankQuestions: missedBankQuestions.slice(0, 8),
    examQueueCount: examQueueItems.length,
    examQueueItems: examQueueItems.slice(0, 30),
    examQueueQuestions: examQueueQuestions,
    stickingPointCount: stickingPointItems.length,
    stickingPointItems: stickingPointItems.slice(0, 3),
    newsItems: newsItems,
    pendingLessons: orderedPending,
    projectLessons: projectLessons,
    completedLessons: completedLessons,
    totalLessons: totalLessons,
  };
}

function parseQuizQuestions_(rawQuiz, rawAnswers) {
  let questions = [];
  if (rawQuiz) {
    try {
      const parsed = JSON.parse(rawQuiz);
      if (Array.isArray(parsed)) questions = parsed;
    } catch (_) {
      // Fallback: newline-delimited prompts become open_ended self-graded cards
      const lines = rawQuiz.split(/\r?\n/).map(function (s) { return s.trim(); }).filter(Boolean);
      let answerMap = {};
      try { answerMap = rawAnswers ? JSON.parse(rawAnswers) : {}; } catch (__) {}
      questions = lines.map(function (line, idx) {
        const qid = 'q-' + (idx + 1);
        return {
          id: qid,
          type: 'open_ended',
          prompt: line,
          rubric: answerMap[qid] || rawAnswers || 'Compare your recall against the chapter guide.',
        };
      });
    }
  }
  return questions;
}

function upsertMissedBankRow_(sheet, headers, opts) {
  const exactCode = findExactCol_(headers, ['lesson_code', 'code', 'lesson_id', 'id']);
  const colCode = exactCode >= 0 ? exactCode : 0;
  const colTitle = findCol_(headers, ['title', 'topic', 'chapter', 'lesson_title']);
  const colStatus = findCol_(headers, ['status', 'state']);
  const colQuiz = findCol_(headers, ['quiz_questions', 'quiz questions', 'questions']);
  const colFeedback = findCol_(headers, ['last_attempt_feedback_and_next_review', 'feedback', 'next_review']);

  const missedKey = 'MISSED_BANK:' + opts.lessonCode + ':' + opts.questionId;
  const allRows = sheet.getDataRange().getValues();
  for (let r = 1; r < allRows.length; r++) {
    const c0 = String(allRows[r][0] || '').trim();
    const cCode = colCode >= 0 ? String(allRows[r][colCode] || '').trim() : '';
    if (c0 === missedKey || cCode === missedKey) {
      const prevSt = colStatus >= 0 ? String(allRows[r][colStatus] || '').trim().toLowerCase() : '';
      const nextSt = (prevSt === 'open' || prevSt === 'exam_queue') ? 'Exam_Queue' : 'Open';
      if (colStatus >= 0) sheet.getRange(r + 1, colStatus + 1).setValue(nextSt);
      if (colQuiz >= 0 && opts.question) sheet.getRange(r + 1, colQuiz + 1).setValue(JSON.stringify(opts.question));
      if (colFeedback >= 0) {
        const dueToday = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
        sheet.getRange(r + 1, colFeedback + 1).setValue(
          opts.nowIso + (nextSt === 'Exam_Queue' ? ' | Repeat miss -> Queued for End-of-Arc Exam' : ' | Selected: ' + JSON.stringify(opts.selectedIds || [])) + ' [FSRS:1d|due:' + dueToday + ']'
        );
      }
      return { added: false, escalated: nextSt === 'Exam_Queue' };
    }
  }

  const row = new Array(headers.length).fill('');
  row[0] = missedKey;
  if (colCode > 0 && colCode < row.length) row[colCode] = missedKey;
  if (colTitle >= 0 && colTitle < row.length) row[colTitle] = opts.prompt || '';
  else if (headers.length > 1) row[1] = opts.prompt || '';
  if (colStatus >= 0) row[colStatus] = 'Open';
  if (colQuiz >= 0 && opts.question) row[colQuiz] = JSON.stringify(opts.question);
  if (colFeedback >= 0) {
    const dueToday = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
    row[colFeedback] = opts.nowIso + ' | Selected: ' + JSON.stringify(opts.selectedIds || []) + ' [FSRS:1d|due:' + dueToday + ']';
  }
  sheet.appendRow(row);
  return { added: true, escalated: false };
}

function writeSprintAttempt_(ss, info) {
  const sheet = getAllowedSheet_(ss, ALLOWED_TABS.SPRINT_LESSONS_LOG);
  if (!sheet) return { missedAdded: 0, resolvedCount: 0, examQueued: 0 };

  const headers = sheet.getDataRange().getValues()[0];
  const colStatus = findCol_(headers, ['status', 'state']);
  const colMaterial = findCol_(headers, ['study_material', 'study material', 'theory', 'guide', 'notes']);
  const colAudio = findCol_(headers, ['audio_done', 'audio', 'listened']);
  const colFeedback = findCol_(headers, ['last_attempt_feedback_and_next_review', 'feedback', 'next_review']);
  const colSticking = findCol_(headers, ['sticking_point', 'sticking point']);

  const regularAnswers = info.answers.filter(function (a) { return !(Number(a.missedRowIndex) >= 2); });
  const recapAnswers = info.answers.filter(function (a) { return Number(a.missedRowIndex) >= 2; });

  const failedIds = regularAnswers
    .filter(function (a) { return Number(a.score) < 1; })
    .map(function (a) { return 'MISSED:' + a.question_id; });

  const isCompleted = !info.isExamGate || info.passed;
  const statusLabel = info.isExamGate
    ? (info.passed ? 'Passed' : 'Pending')
    : (info.passed ? 'Passed' : 'Done');

  const feedbackSummary = [
    info.todayIso,
    info.answers.length === 0 ? 'Material Checked Off' : ('Score: ' + info.scorePct + '%'),
    statusLabel.toUpperCase(),
    failedIds.length ? failedIds.join(', ') : 'All correct',
  ].join(' | ');

  if (info.rowIndex >= 2) {
    if (colAudio >= 0) sheet.getRange(info.rowIndex, colAudio + 1).setValue(info.audioDone ? 'TRUE' : 'FALSE');
    if (colStatus >= 0) sheet.getRange(info.rowIndex, colStatus + 1).setValue(statusLabel);
    if (colFeedback >= 0) sheet.getRange(info.rowIndex, colFeedback + 1).setValue(feedbackSummary);
    if (colSticking >= 0 && isCompleted) sheet.getRange(info.rowIndex, colSticking + 1).setValue('');
    if (colMaterial >= 0 && isCompleted) sheet.getRange(info.rowIndex, colMaterial + 1).setValue('');
  }

  let missedAdded = 0;
  let resolvedCount = 0;
  let examQueued = 0;

  // 1. Handle interleaved recap answers (or Exam Gate missed-bank items):
  //    Pass -> Resolved; Fail after recap -> Exam_Queue for End-of-Arc Exam.
  recapAnswers.forEach(function (a) {
    const rowIdx = Number(a.missedRowIndex) || 0;
    if (rowIdx < 2) return;
    if (Number(a.score) >= 1) {
      if (colStatus >= 0) sheet.getRange(rowIdx, colStatus + 1).setValue('Resolved');
      if (colFeedback >= 0) sheet.getRange(rowIdx, colFeedback + 1).setValue(info.todayIso + ' | Cleared on recap');
      resolvedCount++;
    } else {
      if (colStatus >= 0) sheet.getRange(rowIdx, colStatus + 1).setValue('Exam_Queue');
      if (colFeedback >= 0) sheet.getRange(rowIdx, colFeedback + 1).setValue(info.todayIso + ' | Failed recap -> Queued for End-of-Arc Exam');
      examQueued++;
    }
  });

  // 2. Upsert deduplicated MISSED_BANK: rows for regular lesson misses
  regularAnswers.forEach(function (a) {
    if (Number(a.score) < 1) {
      const up = upsertMissedBankRow_(sheet, headers, {
        lessonCode: info.lessonCode,
        questionId: a.question_id,
        prompt: a.prompt,
        question: a.question,
        selectedIds: a.selected_ids,
        nowIso: info.nowIso,
      });
      if (up.added) missedAdded++;
      if (up.escalated) examQueued++;
    }
  });

  // 3. Auto-resolve matching Open MISSED_BANK: rows for questions answered correctly in this lesson
  const exactCode = findExactCol_(headers, ['lesson_code', 'code', 'lesson_id', 'id']);
  const colCode = exactCode >= 0 ? exactCode : 0;
  const passedIds = {};
  regularAnswers.forEach(function (a) {
    if (Number(a.score) >= 1 && a.question_id) {
      passedIds[String(a.question_id)] = true;
    }
  });
  if (Object.keys(passedIds).length > 0 && info.lessonCode && colStatus >= 0) {
    const allRows = sheet.getDataRange().getValues();
    const prefix = 'MISSED_BANK:' + info.lessonCode + ':';
    for (let r = 1; r < allRows.length; r++) {
      const c0 = String(allRows[r][0] || '').trim();
      const cCode = colCode >= 0 ? String(allRows[r][colCode] || '').trim() : '';
      const mbKey = c0.indexOf(prefix) === 0 ? c0 : (cCode.indexOf(prefix) === 0 ? cCode : '');
      if (!mbKey) continue;
      const st = String(allRows[r][colStatus] || '').trim().toLowerCase();
      if (st === 'resolved' || st === 'passed') continue;
      const qSuffix = mbKey.slice(prefix.length);
      if (passedIds[qSuffix]) {
        sheet.getRange(r + 1, colStatus + 1).setValue('Resolved');
        if (colFeedback >= 0) {
          sheet.getRange(r + 1, colFeedback + 1).setValue(info.todayIso + ' | Auto-resolved on lesson completion (' + info.scorePct + '%)');
        }
        resolvedCount++;
      }
    }
  }

  return { missedAdded: missedAdded, resolvedCount: resolvedCount, examQueued: examQueued };
}

function parseFsrsMeta_(feedbackStr) {
  const m = String(feedbackStr || '').match(/\[FSRS:(\d+)d\|due:(\d{4}-\d{2}-\d{2})\]/i);
  if (!m) return { intervalDays: 1, dueDate: '' };
  return { intervalDays: Number(m[1]) || 1, dueDate: m[2] };
}

function nextFsrsInterval_(currDays, passed) {
  if (!passed) return 1;
  const d = Number(currDays) || 1;
  if (d >= 7) return 14;
  if (d >= 3) return 7;
  return 3;
}

function addDaysIso_(isoDate, days) {
  const base = isoDate && /^\d{4}-\d{2}-\d{2}$/.test(isoDate) ? new Date(isoDate + 'T12:00:00Z') : new Date();
  const next = new Date(base.getTime() + (Number(days) || 0) * 86400000);
  return next.toISOString().slice(0, 10);
}

function resolveMissedBankItems_(ss, answers, nowIso) {
  const sheet = getAllowedSheet_(ss, ALLOWED_TABS.SPRINT_LESSONS_LOG);
  if (!sheet) return { missedAdded: 0, resolvedCount: 0, examQueued: 0 };
  const rows = sheet.getDataRange().getValues();
  const headers = rows[0] || [];
  const colStatus = findCol_(headers, ['status', 'state']);
  const colFeedback = findCol_(headers, ['last_attempt_feedback_and_next_review', 'feedback', 'next_review']);
  const todayIso = String(nowIso || '').slice(0, 10) || Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');

  let resolvedCount = 0;
  let examQueued = 0;
  answers.forEach(function (a) {
    const rowIdx = Number(a.missedRowIndex) || 0;
    if (rowIdx < 2) return;
    const prevFb = (colFeedback >= 0 && rows[rowIdx - 1]) ? String(rows[rowIdx - 1][colFeedback] || '') : '';
    const fsrs = parseFsrsMeta_(prevFb);
    if (Number(a.score) >= 1) {
      const nextDays = nextFsrsInterval_(fsrs.intervalDays, true);
      const dueDate = addDaysIso_(todayIso, nextDays);
      if (colStatus >= 0) sheet.getRange(rowIdx, colStatus + 1).setValue('Resolved');
      if (colFeedback >= 0) {
        sheet.getRange(rowIdx, colFeedback + 1).setValue(
          nowIso + ' | Resolved in Drill [FSRS:' + nextDays + 'd|due:' + dueDate + ']'
        );
      }
      resolvedCount++;
    } else {
      if (colStatus >= 0) sheet.getRange(rowIdx, colStatus + 1).setValue('Exam_Queue');
      if (colFeedback >= 0) {
        sheet.getRange(rowIdx, colFeedback + 1).setValue(
          nowIso + ' | Failed recap -> Queued for End-of-Arc Exam [FSRS:1d|due:' + todayIso + ']'
        );
      }
      examQueued++;
    }
  });
  return { missedAdded: 0, resolvedCount: resolvedCount, examQueued: examQueued };
}

function writePrimerAttempt_(ss, info) {
  const sheet = getAllowedSheet_(ss, ALLOWED_TABS.SHORT_PRIMERS);
  if (!sheet || info.rowIndex < 2) return { missedAdded: 0, resolvedCount: 0, examQueued: 0 };
  const headers = sheet.getDataRange().getValues()[0];
  const colStatus = findCol_(headers, ['status', 'state']);
  const colMaterial = findCol_(headers, ['study_material', 'study material', 'theory', 'guide']);
  const colFeedback = findCol_(headers, ['last_attempt_feedback_and_next_review', 'feedback', 'next_review']);

  const statusLabel = info.passed ? 'Passed' : 'Done';
  if (colStatus >= 0) sheet.getRange(info.rowIndex, colStatus + 1).setValue(statusLabel);
  if (colMaterial >= 0) sheet.getRange(info.rowIndex, colMaterial + 1).setValue('');
  if (colFeedback >= 0) {
    sheet.getRange(info.rowIndex, colFeedback + 1).setValue(
      info.todayIso + ' | Score: ' + info.scorePct + '% | ' + statusLabel.toUpperCase()
    );
  }

  let missedAdded = 0;
  let examQueued = 0;
  const answers = Array.isArray(info.answers) ? info.answers : [];
  const sprintSheet = getAllowedSheet_(ss, ALLOWED_TABS.SPRINT_LESSONS_LOG);
  if (sprintSheet && answers.length > 0) {
    const sHeaders = sprintSheet.getDataRange().getValues()[0];
    answers.forEach(function (a) {
      if (Number(a.score) < 1) {
        const up = upsertMissedBankRow_(sprintSheet, sHeaders, {
          lessonCode: info.lessonCode || '[Primer]',
          questionId: a.question_id,
          prompt: a.prompt,
          question: a.question,
          selectedIds: a.selected_ids,
          nowIso: info.nowIso || info.todayIso,
        });
        if (up.added) missedAdded++;
        if (up.escalated) examQueued++;
      }
    });
  }
  return { missedAdded: missedAdded, resolvedCount: 0, examQueued: examQueued };
}

/* -------------------------------------------------------------------------- */
/* Streak_Goals: (Study and Duolingo rows only)                               */
/* -------------------------------------------------------------------------- */

function parseStreakNum_(row) {
  for (let c = 1; c < row.length; c++) {
    const val = row[c];
    if (isDate_(val)) continue;
    if (typeof val === 'number' && isFinite(val) && val >= 0 && val < 10000) {
      return Math.floor(val);
    }
    const s = String(val || '').trim();
    if (/^\d{1,4}$/.test(s)) return Number(s);
  }
  return 0;
}

function computeStreakLevel_(streak) {
  if (streak >= 100) return { level: 5, title: 'Master', nextAt: 150 };
  if (streak >= 50) return { level: 4, title: 'Architect', nextAt: 100 };
  if (streak >= 21) return { level: 3, title: 'Specialist', nextAt: 50 };
  if (streak >= 7) return { level: 2, title: 'Builder', nextAt: 21 };
  return { level: 1, title: 'Explorer', nextAt: 7 };
}

function getFreezes_() {
  const props = PropertiesService.getScriptProperties();
  const raw = props.getProperty('STUDY_FREEZES');
  if (raw === null || raw === '') return 2;
  return Math.max(0, Math.min(3, Number(raw) || 0));
}

function setFreezes_(val) {
  const clamped = Math.max(0, Math.min(3, Number(val) || 0));
  PropertiesService.getScriptProperties().setProperty('STUDY_FREEZES', String(clamped));
  return clamped;
}

function daysBetweenIso_(isoA, isoB) {
  if (!isoA || !isoB) return 999;
  const a = new Date(isoA + 'T00:00:00Z').getTime();
  const b = new Date(isoB + 'T00:00:00Z').getTime();
  if (!isFinite(a) || !isFinite(b)) return 999;
  return Math.round((b - a) / (24 * 60 * 60 * 1000));
}

function currentWeekKey_(dateObj) {
  const tz = Session.getScriptTimeZone();
  const iso = Utilities.formatDate(dateObj || new Date(), tz, 'yyyy-MM-dd');
  const m = String(iso || '').match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!m) {
    return Utilities.formatDate(dateObj || new Date(), tz, "yyyy-'W'ww");
  }
  const d = new Date(Date.UTC(Number(m[1]), Number(m[2]) - 1, Number(m[3])));
  // ISO-8601 Monday-start week calculation
  const dayNum = d.getUTCDay() || 7;
  d.setUTCDate(d.getUTCDate() + 4 - dayNum);
  const yearStart = new Date(Date.UTC(d.getUTCFullYear(), 0, 1));
  const weekNo = Math.ceil((((d - yearStart) / 86400000) + 1) / 7);
  return d.getUTCFullYear() + '-W' + (weekNo < 10 ? '0' : '') + weekNo;
}

function readStreakGoals_(ss) {
  const sheet = getAllowedSheet_(ss, ALLOWED_TABS.STREAK_GOALS);
  const now = new Date();
  const todayIso = Utilities.formatDate(now, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  const weekKey = currentWeekKey_(now);
  const props = PropertiesService.getScriptProperties();
  const khanWeekSaved = props.getProperty('KHAN_WEEK_DONE') || '';
  const certWeekSaved = props.getProperty('CERT_WEEK_DONE') || '';
  const studyLastProp = props.getProperty('STUDY_LAST_DATE') || '';
  const duoLastProp = props.getProperty('DUOLINGO_LAST_DATE') || '';
  const freezes = getFreezes_();
  const out = {
    studyStreak: 0,
    studyDoneToday: false,
    freezes: freezes,
    maxFreezes: 3,
    level: 1,
    levelTitle: 'Explorer',
    nextLevelAt: 7,
    duolingoStreak: 0,
    duolingoDoneToday: false,
    khanDoneThisWeek: (khanWeekSaved === weekKey),
    certDoneThisWeek: (certWeekSaved === weekKey),
  };
  if (!sheet) return out;

  const rows = sheet.getDataRange().getValues();
  if (!rows.length) return out;
  const headers = rows[0];
  const colDaysDone = findExactCol_(headers, ['days done', 'days_done']);
  const isDaysDoneSchema = colDaysDone >= 0;

  for (let i = 1; i < rows.length; i++) {
    const label = String(rows[i][0] || '').trim().toLowerCase();
    if (label === 'study') {
      if (isDaysDoneSchema) {
        const rawDays = rows[i][colDaysDone];
        out.studyStreak = (typeof rawDays === 'number' && isFinite(rawDays))
          ? Math.floor(rawDays)
          : parseStreakNum_(rows[i]);
        const cellDate = isDate_(rawDays)
          ? Utilities.formatDate(rawDays, Session.getScriptTimeZone(), 'yyyy-MM-dd')
          : (/^\d{4}-\d{2}-\d{2}/.test(String(rawDays || '').trim()) ? String(rawDays).trim().slice(0, 10) : '');
        const lastStr = studyLastProp || cellDate;
        out.studyDoneToday = (lastStr === todayIso);
      } else {
        out.studyStreak = parseStreakNum_(rows[i]);
        const lastCell = rows[i][2];
        const lastStr = isDate_(lastCell)
          ? Utilities.formatDate(lastCell, Session.getScriptTimeZone(), 'yyyy-MM-dd')
          : String(lastCell || '').trim().slice(0, 10);
        out.studyDoneToday = (lastStr === todayIso);
      }
    } else if (label === 'duolingo') {
      if (isDaysDoneSchema) {
        const rawDays = rows[i][colDaysDone];
        out.duolingoStreak = (typeof rawDays === 'number' && isFinite(rawDays))
          ? Math.floor(rawDays)
          : parseStreakNum_(rows[i]);
        out.duolingoDoneToday = (duoLastProp === todayIso);
      } else {
        out.duolingoStreak = parseStreakNum_(rows[i]);
        out.duolingoDoneToday = toBool_(rows[i][2]);
      }
    }
  }
  const lvl = computeStreakLevel_(out.studyStreak);
  out.level = lvl.level;
  out.levelTitle = lvl.title;
  out.nextLevelAt = lvl.nextAt;
  return out;
}

function updateStreakGoals_(ss, opts) {
  const sheet = getAllowedSheet_(ss, ALLOWED_TABS.STREAK_GOALS);
  if (!sheet) return readStreakGoals_(ss);

  const props = PropertiesService.getScriptProperties();
  const rows = sheet.getDataRange().getValues();
  if (!rows.length) return readStreakGoals_(ss);
  const headers = rows[0];
  const colDaysDone = findExactCol_(headers, ['days done', 'days_done']);
  const colLongest = findExactCol_(headers, ['longest']);
  const isDaysDoneSchema = colDaysDone >= 0;

  for (let i = 1; i < rows.length; i++) {
    const label = String(rows[i][0] || '').trim().toLowerCase();
    if (label === 'study' && opts.studyPassed) {
      const lastCell = isDaysDoneSchema ? (props.getProperty('STUDY_LAST_DATE') || '') : rows[i][2];
      const lastIso = isDate_(lastCell)
        ? Utilities.formatDate(lastCell, Session.getScriptTimeZone(), 'yyyy-MM-dd')
        : String(lastCell || '').trim().slice(0, 10);

      if (lastIso !== opts.todayIso) {
        const current = (isDaysDoneSchema && typeof rows[i][colDaysDone] === 'number' && isFinite(rows[i][colDaysDone]))
          ? Math.floor(rows[i][colDaysDone])
          : parseStreakNum_(rows[i]);
        const gap = daysBetweenIso_(lastIso, opts.todayIso);
        let freezes = getFreezes_();
        let next = 1;

        if (gap <= 3 || !lastIso) {
          next = current + 1;
          if (next > 0 && next % 7 === 0 && freezes < 3) {
            freezes = setFreezes_(freezes + 1);
          }
        } else if (gap === 4 && freezes > 0) {
          // 1 day past the 3-day grace window: consume 1 freeze to save and advance the streak
          freezes = setFreezes_(freezes - 1);
          next = current + 1;
        }
        if (isDaysDoneSchema) {
          const daysCell = sheet.getRange(i + 1, colDaysDone + 1);
          const hasFormula = typeof daysCell.getFormula === 'function' && Boolean(daysCell.getFormula());
          if (!hasFormula) {
            daysCell.setValue(next);
          }
          if (colLongest >= 0) {
            const prevLong = Number(rows[i][colLongest]) || 0;
            if (next > prevLong) sheet.getRange(i + 1, colLongest + 1).setValue(next);
          }
          props.setProperty('STUDY_LAST_DATE', opts.todayIso);
        } else {
          sheet.getRange(i + 1, 2).setValue(next);
          sheet.getRange(i + 1, 3).setValue(opts.todayIso);
        }
      }
    } else if (label === 'duolingo' && opts.duolingoDone !== undefined) {
      if (isDaysDoneSchema) {
        const prevDate = props.getProperty('DUOLINGO_LAST_DATE') || '';
        const current = (typeof rows[i][colDaysDone] === 'number' && isFinite(rows[i][colDaysDone]))
          ? Math.floor(rows[i][colDaysDone])
          : parseStreakNum_(rows[i]);
        const daysCell = sheet.getRange(i + 1, colDaysDone + 1);
        const hasFormula = typeof daysCell.getFormula === 'function' && Boolean(daysCell.getFormula());
        if (opts.duolingoDone && prevDate !== opts.todayIso) {
          const next = current + 1;
          if (!hasFormula) {
            daysCell.setValue(next);
          }
          if (colLongest >= 0 && next > (Number(rows[i][colLongest]) || 0)) {
            sheet.getRange(i + 1, colLongest + 1).setValue(next);
          }
          props.setProperty('DUOLINGO_LAST_DATE', opts.todayIso);
        } else if (!opts.duolingoDone && prevDate === opts.todayIso) {
          if (!hasFormula) {
            daysCell.setValue(Math.max(0, current - 1));
          }
          props.deleteProperty('DUOLINGO_LAST_DATE');
        }
      } else {
        sheet.getRange(i + 1, 3).setValue(opts.duolingoDone ? 'TRUE' : 'FALSE');
      }
    }
  }
  return readStreakGoals_(ss);
}

/**
 * Optional daily email reminder: attach to a Time-Driven Trigger in Apps Script
 * (e.g. Daily 19:00-20:00). Only sends if today's Study session is not done yet.
 */
function sendDailyNudge() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const habits = readStreakGoals_(ss);
  if (habits.studyDoneToday) return;

  const props = PropertiesService.getScriptProperties();
  const recipient = props.getProperty('NUDGE_EMAIL') || Session.getActiveUser().getEmail();
  if (!recipient) return;

  const appUrl = props.getProperty('STUDYHUB_APP_URL') || 'https://andreasaar.github.io/StudyHub/';
  const subject = '⚠️ StudyHub: ' + habits.studyStreak + 'd Streak at risk (' + habits.freezes + '/' + habits.maxFreezes + ' freezes left)';
  const body =
    'Your ' + habits.studyStreak + '-day Study streak (Lvl ' + habits.level + ' · ' + habits.levelTitle + ') is still pending today.\n' +
    'Freezes remaining: ' + habits.freezes + '/' + habits.maxFreezes + '\n\n' +
    'Open StudyHub: ' + appUrl;

  MailApp.sendEmail(recipient, subject, body);
}

/* -------------------------------------------------------------------------- */
/* Helpers                                                                    */
/* -------------------------------------------------------------------------- */

function normalizeActiveArc_(rawArc) {
  const s = String(rawArc || '').trim();
  if (!s) return 'Book_Read_Arc';
  if (s.length <= 40) return s;
  if (/currently in\s+Theory_Arc/i.test(s)) return 'Theory_Arc';
  if (/Book_Read_Arc|Book_Arc/i.test(s)) return 'Book_Read_Arc';
  if (/Theory_Arc/i.test(s)) return 'Theory_Arc';
  return s.slice(0, 40);
}

function formatBookPipeline_(raw) {
  const s = String(raw || '').trim();
  if (!s) return '';
  if (s.length <= 80) return s;
  const bookM = s.match(/Active Book:\s*([^;|]+)/i);
  const chM = s.match(/Current_Chapter\s*=\s*(\d+)/i);
  if (bookM) {
    return bookM[1].trim() + (chM ? (' · Ch. ' + chM[1]) : '');
  }
  return s.slice(0, 80);
}

function resolveVisualRotation_(raw) {
  const s = String(raw || '').trim();
  const m = s.match(/\[V-\d+\/\d+\]/);
  return m ? m[0] : (s && s.length <= 20 ? s : '[V-1/5]');
}

function firstValidUrlSource_(candidates) {
  for (let i = 0; i < candidates.length; i++) {
    const s = String(candidates[i] || '').trim();
    if (!s || /^\(pending\)$/i.test(s)) continue;
    if (/https?:\/\//i.test(s) || s.indexOf('{') === 0) return s;
  }
  return '';
}

function computeArcProgressPct_(activeArc, gemini, sprint) {
  if (sprint.totalLessons > 0) {
    return Math.min(100, Math.round((sprint.completedLessons / sprint.totalLessons) * 100));
  }
  const raw = String(gemini.Pillar_Theory_Progress || '');
  const m = raw.match(/(\d+)\s*%/);
  return m ? Number(m[1]) : 0;
}

function normalizeNotebookUrl_(url) {
  const s = String(url || '').trim();
  if (!s) return 'https://notebooklm.google.com/';
  return s.replace(/^https?:\/\/notebook\.google\.com\/notebook\//i, 'https://notebooklm.google.com/notebook/');
}

function resolveNotebookUrl_(rawUrls, activeArc, currentLesson, bookPipelineRaw) {
  const fallback = 'https://notebooklm.google.com/';
  if (currentLesson && currentLesson.notebookUrl && currentLesson.notebookUrl.indexOf('http') === 0) {
    return normalizeNotebookUrl_(currentLesson.notebookUrl);
  }
  const code = currentLesson && currentLesson.code ? String(currentLesson.code) : '';
  const title = currentLesson && currentLesson.title ? String(currentLesson.title) : '';
  const combined = (code + ' ' + title).toLowerCase();

  let inferredPillar = '';
  if (/^\[p1[-_]|software eng|\(se\)|security|zero-trust|vpc|distributed api/i.test(combined)) inferredPillar = 'pillar 1';
  else if (/^\[p2[-_]|^\[dlai|agentic|\(as\)|mcp|llm/i.test(combined)) inferredPillar = 'pillar 2';
  else if (/^\[p3[-_]|data eng|\(de\)|iceberg|lakehouse|trino/i.test(combined)) inferredPillar = 'pillar 3';

  const isBookLesson = /^\[b[-_]|^book\b/i.test(code) || (!inferredPillar && /book/i.test(String(activeArc || '')));
  if (isBookLesson && bookPipelineRaw) {
    const bookUrlM = String(bookPipelineRaw).match(/NotebookLM:\s*(https?:\/\/[^\s,;"'|]+)/i);
    if (bookUrlM) return normalizeNotebookUrl_(bookUrlM[1]);
  }
  if (!rawUrls) return fallback;
  const s = String(rawUrls).trim();
  if (s.indexOf('http') === 0) return normalizeNotebookUrl_(s.split(/\s+/)[0]);

  const prefixMatch = code.match(/^\[([A-Za-z0-9]+)/);
  const prefix = prefixMatch ? prefixMatch[1] : '';

  try {
    const map = JSON.parse(s);
    if (code && map[code]) return normalizeNotebookUrl_(map[code]);
    if (prefix && map[prefix]) return normalizeNotebookUrl_(map[prefix]);
    if (activeArc && map[activeArc]) return normalizeNotebookUrl_(map[activeArc]);
    if (/book/i.test(String(activeArc || '')) && (map.Book || map.book)) return normalizeNotebookUrl_(map.Book || map.book);
    const keys = Object.keys(map);
    for (let i = 0; i < keys.length; i++) {
      if (String(map[keys[i]] || '').indexOf('http') === 0) return normalizeNotebookUrl_(map[keys[i]]);
    }
  } catch (_) {
    // Plain-text fallback: e.g. "P1: https://notebooklm.google.com/... | Book: https://..."
    const segments = s.split(/[\r\n|;]+/);
    const pillarMap = inferredPillar || (prefix.match(/^P(\d+)$/i) ? ('pillar ' + prefix.slice(1)) : '');
    const needles = [code, prefix, pillarMap, activeArc, /book/i.test(String(activeArc || '')) ? 'book' : ''].filter(Boolean);
    for (let n = 0; n < needles.length; n++) {
      const needle = needles[n].toLowerCase();
      for (let i = 0; i < segments.length; i++) {
        if (segments[i].toLowerCase().indexOf(needle) !== -1) {
          const urlM = segments[i].match(/https?:\/\/[^\s,;"']+/);
          if (urlM) return normalizeNotebookUrl_(urlM[0]);
        }
      }
    }
    const anyUrl = s.match(/https?:\/\/[^\s,;"']+/);
    if (anyUrl) return normalizeNotebookUrl_(anyUrl[0]);
  }
  return fallback;
}

function resolveMissedBankNotebookUrl_(missedItems, gemini, activeArc, fallbackUrl) {
  const isBookArc = /book/i.test(String(activeArc || ''));
  if (isBookArc && gemini && gemini.Active_Book_Pipeline) {
    const bookUrlM = String(gemini.Active_Book_Pipeline).match(/NotebookLM:\s*(https?:\/\/[^\s,;"'|]+)/i);
    if (bookUrlM) return normalizeNotebookUrl_(bookUrlM[1]);
  }
  const items = Array.isArray(missedItems) ? missedItems : [];
  if (items.length > 0) {
    const prefixes = {};
    items.forEach(function (it) {
      const m = String(it.code || '').match(/^MISSED_BANK:(\[[^\]]+\])/i);
      if (m) prefixes[m[1]] = true;
    });
    const unique = Object.keys(prefixes);
    if (unique.length === 1) {
      return resolveNotebookUrl_(gemini.Pillar_Notebook_URLs, activeArc, { code: unique[0], title: '' }, gemini.Active_Book_Pipeline);
    }
  }
  return normalizeNotebookUrl_(fallbackUrl);
}

function buildMissedBankBrief_(activeArc, items, questions, targetNotebookUrl) {
  const list = Array.isArray(items) ? items : [];
  const qList = Array.isArray(questions) ? questions : [];
  const qByRow = {};
  qList.forEach(function (q) {
    if (q && q._missedRowIndex) qByRow[q._missedRowIndex] = q;
  });
  const codes = list.map(function (it) { return String(it.code || ''); }).sort();
  const fingerprint = list.length + ':' + codes.join('|');
  if (!list.length) {
    return { fingerprint: '0:', markdown: '' };
  }
  const lines = [
    '# TITLE: [Weak-Spots] Missed Bank Synthesis — ' + (activeArc || 'Study') + ' (' + list.length + ' items)',
    '',
    'Target NotebookLM: ' + (targetNotebookUrl || 'https://notebooklm.google.com/'),
    'Goal: Explain each weak spot clearly from first principles, contrast the trap/distractor I fell for, and make it ideal for NotebookLM Audio Overview, Video, and Comic generation.',
    '',
  ];
  list.forEach(function (it, idx) {
    const q = qByRow[it.rowIndex] || null;
    lines.push('## ' + (idx + 1) + '. ' + (it.code || ('Item ' + (idx + 1))) + (q && q.topic ? (' — ' + q.topic) : ''));
    lines.push('- **Question:** ' + ((q && q.prompt) || it.prompt || it.code));
    if (q && Array.isArray(q.options) && Array.isArray(q.correct_ids)) {
      const correctTexts = q.options
        .filter(function (o) { return q.correct_ids.indexOf(o.id) !== -1; })
        .map(function (o) { return o.text; });
      if (correctTexts.length) lines.push('- **Correct Answer:** ' + correctTexts.join(' ; '));
    }
    if (q && q.rubric) lines.push('- **Reference Rubric:** ' + q.rubric);
    if (q && q.explanation) lines.push('- **Why:** ' + q.explanation);
    if (it.feedback) lines.push('- **My Miss Log:** ' + it.feedback);
    lines.push('');
  });
  return {
    fingerprint: fingerprint,
    markdown: lines.join('\n'),
  };
}

function readMissedBankSyncState_(gemini, currentFingerprint) {
  const props = PropertiesService.getScriptProperties();
  let stateObj = null;
  if (gemini && gemini.Missed_Bank_NotebookLM_Queue) {
    try {
      stateObj = JSON.parse(String(gemini.Missed_Bank_NotebookLM_Queue));
    } catch (_) {}
  }
  if (!stateObj) {
    try {
      const rawProp = props.getProperty('MISSED_BANK_SYNC_STATE');
      if (rawProp) stateObj = JSON.parse(rawProp);
    } catch (_) {}
  }
  if (!stateObj || typeof stateObj !== 'object') {
    return { status: currentFingerprint === '0:' ? 'SYNCED' : 'PENDING_PUSH', syncedAt: '' };
  }
  if (stateObj.status === 'SYNCED' && stateObj.fingerprint === currentFingerprint) {
    return { status: 'SYNCED', syncedAt: String(stateObj.syncedAt || stateObj.updatedAt || '') };
  }
  return {
    status: currentFingerprint === '0:' ? 'SYNCED' : (stateObj.status === 'SYNCED' ? 'STALE' : 'PENDING_PUSH'),
    syncedAt: String(stateObj.syncedAt || ''),
  };
}

function writeMissedBankQueueRow_(ss, info) {
  const props = PropertiesService.getScriptProperties();
  const payloadObj = {
    status: info.status,
    openCount: info.openCount,
    fingerprint: info.fingerprint,
    targetNotebookUrl: info.targetNotebookUrl,
    updatedAt: info.nowIso,
    syncedAt: info.status === 'SYNCED' ? info.nowIso : '',
    compiledSourceText: info.compiledSourceText,
  };
  props.setProperty('MISSED_BANK_SYNC_STATE', JSON.stringify({
    status: payloadObj.status,
    fingerprint: payloadObj.fingerprint,
    syncedAt: payloadObj.syncedAt,
    updatedAt: payloadObj.updatedAt,
  }));

  const sheet = getAllowedSheet_(ss, ALLOWED_TABS.GEMINI_UPDATED_DATA);
  if (!sheet) return;
  const rows = sheet.getDataRange().getValues();
  if (!rows.length) return;
  const headers = rows[0];
  const colName = findExactCol_(headers, ['name', 'key']);
  const colComments = findExactCol_(headers, ['comments', 'value']);
  const isTabular = colName > 0 && colComments >= 0;
  const jsonStr = JSON.stringify(payloadObj);

  if (isTabular) {
    for (let i = 1; i < rows.length; i++) {
      if (String(rows[i][colName] || '').trim() === 'Missed_Bank_NotebookLM_Queue') {
        sheet.getRange(i + 1, 1).setValue(info.todayIso);
        sheet.getRange(i + 1, colComments + 1).setValue('[Owner: Standard_Study] ' + jsonStr);
        return;
      }
    }
    const newRow = new Array(Math.max(headers.length, 5)).fill('');
    newRow[0] = info.todayIso;
    newRow[colName] = 'Missed_Bank_NotebookLM_Queue';
    if (headers.length > 2) newRow[2] = 'NotebookLM_Sync_Queue';
    newRow[colComments] = '[Owner: Standard_Study] ' + jsonStr;
    if (headers.length > 4) newRow[4] = 'On-Change';
    sheet.appendRow(newRow);
  } else {
    for (let i = 1; i < rows.length; i++) {
      if (String(rows[i][0] || '').trim() === 'Missed_Bank_NotebookLM_Queue') {
        sheet.getRange(i + 1, 2).setValue(jsonStr);
        return;
      }
    }
    sheet.appendRow(['Missed_Bank_NotebookLM_Queue', jsonStr, '[Owner: Standard_Study]']);
  }
}

function readStudioCheckoffs_() {
  const props = PropertiesService.getScriptProperties();
  try {
    const parsed = JSON.parse(props.getProperty('STUDIO_CHECKOFFS') || '{}');
    if (parsed && typeof parsed === 'object' && !Array.isArray(parsed)) return parsed;
  } catch (_) {}
  return {};
}

function saveStudioCheckoffs_(payload, now) {
  const props = PropertiesService.getScriptProperties();
  const map = readStudioCheckoffs_();
  const scope = String((payload && payload.scope) || 'missed_bank').trim() || 'missed_bank';
  map[scope] = {
    comic: Boolean(payload && payload.comic),
    video: Boolean(payload && payload.video),
    weakAudio: Boolean(payload && payload.weakAudio),
    updatedAt: now.toISOString(),
  };
  props.setProperty('STUDIO_CHECKOFFS', JSON.stringify(map));
  return map;
}

function readStudyFlags_() {
  const props = PropertiesService.getScriptProperties();
  const empty = { audioDone: {}, mediaWatched: {}, newsRead: {}, theoryRead: {} };
  try {
    const parsed = JSON.parse(props.getProperty('STUDY_FLAGS') || '{}');
    if (parsed && typeof parsed === 'object' && !Array.isArray(parsed)) {
      return {
        audioDone: (parsed.audioDone && typeof parsed.audioDone === 'object') ? parsed.audioDone : {},
        mediaWatched: (parsed.mediaWatched && typeof parsed.mediaWatched === 'object') ? parsed.mediaWatched : {},
        newsRead: (parsed.newsRead && typeof parsed.newsRead === 'object') ? parsed.newsRead : {},
        theoryRead: (parsed.theoryRead && typeof parsed.theoryRead === 'object') ? parsed.theoryRead : {},
      };
    }
  } catch (_) {}
  return empty;
}

function saveStudyFlag_(ss, payload, now) {
  const props = PropertiesService.getScriptProperties();
  const flags = readStudyFlags_();
  const kind = String((payload && payload.kind) || '').trim();
  const key = String((payload && payload.key) || '').trim();
  const val = Boolean(payload && payload.value);
  if ((kind === 'audioDone' || kind === 'mediaWatched' || kind === 'newsRead' || kind === 'theoryRead') && key) {
    const bucket = flags[kind];
    if (val) bucket[key] = true;
    else delete bucket[key];
    const keys = Object.keys(bucket);
    while (keys.length > 80) {
      delete bucket[keys.shift()];
    }
    props.setProperty('STUDY_FLAGS', JSON.stringify(flags));
  }
  if (kind === 'audioDone' && Number(payload && payload.rowIndex) >= 2) {
    try {
      const sheet = getAllowedSheet_(ss, ALLOWED_TABS.SPRINT_LESSONS_LOG);
      if (sheet) {
        const headers = sheet.getDataRange().getValues()[0];
        const colAudio = findCol_(headers, ['audio_done', 'audio', 'listened']);
        if (colAudio >= 0) {
          sheet.getRange(Number(payload.rowIndex), colAudio + 1).setValue(val ? 'TRUE' : 'FALSE');
        }
      }
    } catch (_) {}
  }
  return flags;
}

function buildStudySnapshot_(ss) {
  const gemini = readGeminiStandardStudy_(ss);
  const activeArc = normalizeActiveArc_(gemini.Active_Study_Arc);
  const activeBookPipeline = formatBookPipeline_(gemini.Active_Book_Pipeline);
  const sprint = readSprintLessons_(ss, activeArc);
  const habits = readStreakGoals_(ss);
  const studyFlags = readStudyFlags_();
  const studioCheckoffs = readStudioCheckoffs_();

  const progressPct = computeArcProgressPct_(activeArc, gemini, sprint);
  const notebookUrl = resolveNotebookUrl_(gemini.Pillar_Notebook_URLs, activeArc, sprint.currentLesson, gemini.Active_Book_Pipeline);
  if (sprint.currentLesson) {
    if (!sprint.currentLesson.notebookUrl) sprint.currentLesson.notebookUrl = notebookUrl;
    else sprint.currentLesson.notebookUrl = normalizeNotebookUrl_(sprint.currentLesson.notebookUrl);
    if (studyFlags.audioDone[sprint.currentLesson.code]) sprint.currentLesson.audio_done = true;
  }
  if (Array.isArray(sprint.pendingLessons)) {
    sprint.pendingLessons.forEach(function (item) {
      if (!item.notebookUrl) {
        item.notebookUrl = resolveNotebookUrl_(gemini.Pillar_Notebook_URLs, activeArc, item, gemini.Active_Book_Pipeline);
      } else {
        item.notebookUrl = normalizeNotebookUrl_(item.notebookUrl);
      }
      if (studyFlags.audioDone[item.code]) item.audio_done = true;
    });
  }

  const weakItems = sprint.missedBankItems.concat(sprint.examQueueItems || []);
  const weakQuestions = sprint.missedBankQuestions.concat(sprint.examQueueQuestions || []);
  const missedNotebookUrl = resolveMissedBankNotebookUrl_(weakItems, gemini, activeArc, notebookUrl);
  const missedBrief = buildMissedBankBrief_(activeArc, weakItems, weakQuestions, missedNotebookUrl);
  const missedSyncState = readMissedBankSyncState_(gemini, missedBrief.fingerprint);
  const shortPrimers = readShortPrimers_(ss, gemini);
  const newsItems = parseNewsDigest_(gemini);
  const combinedNews = newsItems.length > 0 ? newsItems : sprint.newsItems;

  return {
    activeArc: activeArc,
    activeBookPipeline: activeBookPipeline,
    progressPct: progressPct,
    visualRotationIndex: resolveVisualRotation_(gemini.Visual_Rotation_Index),
    currentLesson: sprint.currentLesson,
    pendingLessons: sprint.pendingLessons,
    projectLessons: sprint.projectLessons,
    quizQuestions: sprint.quizQuestions,
    missedBank: {
      count: sprint.missedBankCount,
      examQueueCount: sprint.examQueueCount || 0,
      totalWeakCount: weakItems.length,
      items: sprint.missedBankItems,
      examQueueItems: sprint.examQueueItems || [],
      questions: sprint.missedBankQuestions,
      notebookUrl: missedNotebookUrl,
      docUrl: PropertiesService.getScriptProperties().getProperty('WEAK_SPOTS_DOC_URL') || '',
      briefMarkdown: missedBrief.markdown,
      fingerprint: missedBrief.fingerprint,
      syncStatus: missedSyncState.status,
      syncedAt: missedSyncState.syncedAt,
    },
    studioCheckoffs: studioCheckoffs,
    studyFlags: studyFlags,
    stickingPoints: {
      count: sprint.stickingPointCount,
      items: sprint.stickingPointItems,
    },
    notebookUrl: notebookUrl,
    primerNotebookUrl: normalizeNotebookUrl_((shortPrimers.lesson && shortPrimers.lesson.notebookUrl) || resolveUrlByKey_(firstValidUrlSource_([gemini.Primer_Notebook_URL, gemini.Pillar_Notebook_URLs]), ['primer', 'primers', 'short_primers'], 'https://notebooklm.google.com/')),
    newsNotebookUrl: normalizeNotebookUrl_(resolveUrlByKey_(firstValidUrlSource_([gemini.News_Notebook_URL, gemini.News_Rollup_Notebook_URL, gemini.Pillar_Notebook_URLs]), ['news', 'tech_news', 'news_pulse', 'rollup'], 'https://notebooklm.google.com/')),
    mediaSlot: resolveMediaSlot_(gemini),
    mediaRecommendations: parseMediaList_(gemini.Study_Media_Recommendations || gemini.Cadence_O_Reilly_Media),
    shortPrimers: shortPrimers,
    newsDigest: combinedNews,
    habits: habits,
  };
}

function resolveUrlByKey_(rawUrls, keys, fallback) {
  if (!rawUrls) return fallback || 'https://notebooklm.google.com/';
  const s = String(rawUrls).trim();
  if (s.indexOf('http') === 0) return s.split(/\s+/)[0];
  const keyList = Array.isArray(keys) ? keys : [keys];
  try {
    const map = JSON.parse(s);
    for (let i = 0; i < keyList.length; i++) {
      if (map[keyList[i]]) return map[keyList[i]];
    }
  } catch (_) {
    const segments = s.split(/[\r\n|;]+/);
    for (let k = 0; k < keyList.length; k++) {
      const needle = String(keyList[k]).toLowerCase();
      for (let i = 0; i < segments.length; i++) {
        if (segments[i].toLowerCase().indexOf(needle) !== -1) {
          const urlM = segments[i].match(/https?:\/\/[^\s,;"']+/);
          if (urlM) return urlM[0];
        }
      }
    }
  }
  return fallback || 'https://notebooklm.google.com/';
}

function resolveMediaSlot_(gemini) {
  const cadence = String(gemini.Cadence_O_Reilly_Media || '').trim();
  if (!cadence) return '[M-1/3]';
  const nextM = cadence.match(/next media slot\s*(\[M-\d+\/\d+\])/i);
  if (nextM) return nextM[1];
  const anyM = cadence.match(/\[M-\d+\/\d+\]/g);
  if (anyM && anyM.length) return anyM[anyM.length - 1];
  return cadence.length <= 24 ? cadence : '[M-1/3]';
}

function parseMediaList_(raw) {
  if (!raw) return [];
  const s = String(raw).trim();
  try {
    const parsed = JSON.parse(s);
    if (Array.isArray(parsed)) return parsed;
  } catch (_) {}
  return [];
}

function parseNewsDigest_(gemini) {
  const raw = gemini.Tech_News_Digest || gemini.Cadence_Tech_News_Pulse || gemini.Pillar_News_Progress || '';
  const s = String(raw).trim();
  if (!s) return [];
  try {
    const parsed = JSON.parse(s);
    if (Array.isArray(parsed)) return parsed;
  } catch (_) {}
  return [{
    id: 'news-1',
    code: '[N-Pulse]',
    title: 'Tech News Pulse',
    body: s,
    url: '',
  }];
}

function readShortPrimers_(ss, gemini) {
  const sheet = getAllowedSheet_(ss, ALLOWED_TABS.SHORT_PRIMERS);
  let lesson = null;
  let quizQuestions = [];

  if (sheet) {
    const rows = sheet.getDataRange().getValues();
    if (rows.length >= 2) {
      const headers = rows[0];
      const colCode = Math.max(0, findCol_(headers, ['primer_code', 'lesson_code', 'code', 'id']));
      const colTitle = findCol_(headers, ['title', 'topic', 'primer_title']);
      const colStatus = findCol_(headers, ['status', 'state']);
      const colQuiz = findCol_(headers, ['quiz_questions', 'quiz questions', 'questions']);
      const colAnswerKey = findCol_(headers, ['answer_key', 'answer keys', 'rubric', 'answers']);
      const colSummary = findCol_(headers, ['summary', 'primer_summary', 'notes']);
      const colMaterial = findCol_(headers, ['study_material', 'study material', 'theory', 'guide']);
      const colNotebookUrl = findCol_(headers, ['notebooklm_url', 'notebook_url', 'notebooklm']);
  const colAudioUrl = findCol_(headers, ['audio_url', 'audio url', 'audio_link', 'podcast_url']);

      for (let i = 1; i < rows.length; i++) {
        const r = rows[i];
        const code = String(r[colCode] || '').trim();
        if (!code) continue;
        const statusStr = colStatus >= 0 ? String(r[colStatus] || '').trim().toLowerCase() : '';
        if (statusStr === 'passed' || statusStr === 'done' || statusStr === 'complete') continue;

        lesson = {
          rowIndex: i + 1,
          code: code,
          title: colTitle >= 0 ? String(r[colTitle] || code) : code,
          summary: colSummary >= 0 ? String(r[colSummary] || '') : '',
          studyMaterial: colMaterial >= 0 ? String(r[colMaterial] || '').trim() : '',
          notebookUrl: colNotebookUrl >= 0 ? String(r[colNotebookUrl] || '').trim() : '',
          status: colStatus >= 0 ? String(r[colStatus] || 'Pending') : 'Pending',
        };
        const rawQuiz = colQuiz >= 0 ? String(r[colQuiz] || '') : '';
        const rawAnswers = colAnswerKey >= 0 ? String(r[colAnswerKey] || '') : '';
        quizQuestions = parseQuizQuestions_(rawQuiz, rawAnswers, false, '');
        break;
      }
    }
  }

  return {
    lesson: lesson,
    quizQuestions: quizQuestions,
    mediaRecommendations: parseMediaList_(gemini.Primer_Media_Recommendations),
  };
}

function readManagedCourses_(ss) {
  const sheet = getAllowedSheet_(ss, ALLOWED_TABS.TECH_CURRICULUM_TRACKER);
  if (!sheet) return [];
  const rows = sheet.getDataRange().getValues();
  if (rows.length < 2) return [];

  // Locate the header row containing "Course" (may be row 0 or inside a sub-table like "Ongoing Managed Courses")
  let headerRowIdx = -1;
  for (let r = 0; r < rows.length; r++) {
    if (findExactCol_(rows[r], ['course']) >= 0) {
      headerRowIdx = r;
      break;
    }
  }
  if (headerRowIdx < 0) return [];

  const headers = rows[headerRowIdx];
  const colCourse = findExactCol_(headers, ['course']);
  const colProvider = findCol_(headers, ['provider', 'platform', 'source']);
  const colChunk = findCol_(headers, ['next_chunk', 'chunk', 'module', 'lesson']);
  const colUrl = findCol_(headers, ['url', 'link']);
  const colStatus = findCol_(headers, ['status', 'state']);

  const out = [];
  for (let i = headerRowIdx + 1; i < rows.length; i++) {
    const r = rows[i];
    const course = String(r[colCourse] || '').trim();
    if (!course) continue;

    const status = colStatus >= 0 ? String(r[colStatus] || '').trim() : '';
    const statusLower = status.toLowerCase();
    if (statusLower === 'done' || statusLower === 'completed' || statusLower === 'passed' || /^\[x\]/i.test(statusLower)) continue;

    out.push({
      rowIndex: i + 1,
      course: course,
      provider: colProvider >= 0 ? String(r[colProvider] || '').trim() : '',
      nextChunk: colChunk >= 0 ? String(r[colChunk] || '').trim() : '',
      url: colUrl >= 0 ? String(r[colUrl] || '').trim() : '',
      status: status || 'Ongoing',
    });
  }
  return out.slice(0, 6);
}

function jsonResponse_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function isDate_(val) {
  if (Object.prototype.toString.call(val) === '[object Date]') return true;
  const s = String(val || '').trim();
  return /^(Mon|Tue|Wed|Thu|Fri|Sat|Sun)\s+(Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)\s+\d{1,2}\s+\d{4}/.test(s);
}

/**
 * Non-destructive 1-click initializer: run once from Apps Script editor
 * so `Short_Primers`, missing `Sprint_Lessons_Log` columns (`Lesson_Code`,
 * `Study_Material`), and `Gemini_Updated_Data` keys exist deterministically.
 */
const STUDYHUB_CONTRACT = {
  version: '2026-12-30',
  tabs: {
    Sprint_Lessons_Log: 'Lesson_Code ([B-Ch.N], [B-Ext.1], [B-Finisher], [BP-D.N], [P1-D.N], [TP-D.N]), Title, Study_Material (1500-2500w Markdown), Status (Pending|Passed|Done|Open|Exam_Queue|Resolved), Audio_Done, Quiz_Questions (5-10 JSON: single_select, multi_select, open_ended with rubric), Remediation_URL',
    Short_Primers: 'Primer_Code ([Primer-N]), Title, Summary, Study_Material (Markdown+Mermaid, zero internal/work project specifics), Status (Pending|Passed|Done), Quiz_Questions (5-10 JSON)',
    Gemini_Updated_Data: '[Owner: Standard_Study] keys: Study_Media_Recommendations, Primer_Media_Recommendations (prefer Zachary Huang & similar visual/whiteboard system-design creators like ByteByteGo, Hussein Nasser, ArjanCodes, 3Blue1Brown; instructional tech videos only, NO founder-hype podcasts), Tech_News_Digest (JSON array), Missed_Bank_NotebookLM_Queue (JSON sync queue), Primer_Notebook_URL, News_Notebook_URL',
    Tech_Curriculum_Tracker: 'Course, Provider, Next_Chunk ([DLAI-x.y]), URL, Status (In Progress|Ongoing|Completed)',
  },
  rules: [
    'Scope isolation: Read/write ONLY [Owner: Standard_Study] rows, Sprint_Lessons_Log, Short_Primers, and Tech_Curriculum_Tracker. NEVER touch HSF_MAD_Pulse, HSF_Work_Mastery_And_Goals, or _Human_* tabs.',
    'Queue-driven sessions (never calendar-skip): Never advance, skip, or mark a Pending lesson Done/Passed because calendar days elapsed. Keep missed days pending in Sprint_Lessons_Log and let Streak_Goals: + Freezes track daily cadence.',
    'Single-pass chapter & session completion: One combined row per chapter/session (do NOT split into separate Read/Audio/Quiz rows). Checking off material + completing the quiz once marks the section Done/Passed and advances immediately — NEVER trap a chapter in STICKING_POINT or create single-question remnant quizzes.',
    'Intermittent repetition -> Final Exam: Missed questions are saved once to MISSED_BANK: (Status=Open) and automatically interleaved (1-2 per quiz) into upcoming chapters/sessions for spaced repetition; passing a recap marks Resolved, while failing a recap moves it to Status=Exam_Queue so it lands in the End-of-Arc Exam ([B-Finisher] / [Px-Block.N]).',
    'Never put paragraphs in Lesson_Code; keep Lesson_Code short.',
    'Quiz_Questions must always be a valid JSON array of 5 or 10 items (never plain-text numbered lists). Use plain, direct language: 60% clear conceptual "why / what happens if" questions and 40% concrete scenarios. NEVER use technical terms or acronyms in a quiz unless they were explicitly defined in plain English inside that lesson\'s Study_Material.',
    'Chunked visuals: Place 2-3 small, focused ```mermaid diagrams (3-7 nodes each) directly inside the sections they explain, rather than one large graph.',
    'Synthesis: End Study_Material with 1 concise integration ```mermaid diagram (when modules connect) OR a decision-tree ```mermaid flowchart / comparison table (when contrasting alternatives).',
    'Pedagogic clarity: Start EVERY Study_Material with "## 0. Plain-English Foundation" (250-350w zero-jargon intuition + everyday analogy + a 1-line "Terms you\'ll see" bullet list defining every key term/acronym) followed by "## 1. Worked Example (Step-by-Step Trace)" (1 concrete end-to-end walkthrough before abstract rules) to minimize working-memory load. Assume smart systems curiosity, NOT prior mastery of domain jargon.',
    'Media curation: For Study_Media_Recommendations and Primer_Media_Recommendations, prioritize Zachary Huang and similar visual/animated whiteboard & system-diagram educators (e.g., Zachary Huang, ByteByteGo, Hussein Nasser, ArjanCodes, 3Blue1Brown). Strictly exclude founder-hype, career-bio, or circle-jerk interview podcasts.',
    'NotebookLM URLs: Write active notebook URLs into Pillar_Notebook_URLs, Primer_Notebook_URL, and News_Notebook_URL in Gemini_Updated_Data (or NotebookLM_URL per row).',
    'Start NotebookLM source docs with "# TITLE: [<Lesson_Code>] Weak Spots — <Topic>".',
    'For [B-Finisher] / [Px-Block.N], compile all Exam_Queue + Open MISSED_BANK: items, cluster into 2-4 common conceptual gaps, and start Study_Material with "# TITLE: [B-Finisher] <Arc> — Weak Spots & Exam Prep".',
    'Missed_Bank_NotebookLM_Queue: When status is QUEUED or PENDING_PUSH, expand its brief into a "# TITLE: [Weak-Spots] <Arc>" synthesis source (explaining traps from first principles for NotebookLM Comic/Video/Audio) and output/save it before setting status to SYNCED.',
    'Tech_News_Digest: Update 1-2x/week max with high-signal OpenShift/K8s, Iceberg/dbt, EU infra, or production AI engineering items.',
  ],
};

function maybeGenerateMissingLesson_(ss, snap) {
  const props = PropertiesService.getScriptProperties();
  const apiKey = String(props.getProperty('GEMINI_API_KEY') || '').trim();
  const tz = Session.getScriptTimeZone();
  const now = new Date();
  const todayIso = Utilities.formatDate(now, tz, 'yyyy-MM-dd');
  const nowMs = now.getTime();
  const dailyCap = 3;

  let usage = { date: todayIso, count: 0, lastAtMs: 0 };
  try {
    const rawU = props.getProperty('GEMINI_FALLBACK_USAGE');
    if (rawU) {
      const parsedU = JSON.parse(rawU);
      if (parsedU && parsedU.date === todayIso) {
        usage.count = Number(parsedU.count) || 0;
        usage.lastAtMs = Number(parsedU.lastAtMs) || 0;
      }
    }
  } catch (_) {}

  const lesson = snap && snap.currentLesson;
  const code = lesson ? String(lesson.code || '') : '';
  const isProject = /^\[(BP|TP)-D\.\d+\]/i.test(code);
  const hasTheory = Boolean(lesson && String(lesson.studyMaterial || '').trim());
  const hasQuiz = Boolean(snap && Array.isArray(snap.quizQuestions) && snap.quizQuestions.length > 0);

  if (!lesson || isProject || (hasTheory && hasQuiz)) {
    return { status: 'OK', hasKey: Boolean(apiKey), usedToday: usage.count, dailyCap: dailyCap, message: '' };
  }
  if (!apiKey) {
    return {
      status: 'NO_KEY',
      hasKey: false,
      usedToday: usage.count,
      dailyCap: dailyCap,
      message: 'GEMINI_API_KEY not set in Apps Script ScriptProperties — using manual fallback.',
    };
  }
  if (usage.count >= dailyCap) {
    return {
      status: 'DAILY_CAP',
      hasKey: true,
      usedToday: usage.count,
      dailyCap: dailyCap,
      message: 'Free-tier safety cap reached (' + usage.count + '/' + dailyCap + ' today) — using manual fallback.',
    };
  }
  if (typeof UrlFetchApp === 'undefined') {
    return { status: 'UNAVAILABLE', hasKey: true, usedToday: usage.count, dailyCap: dailyCap, message: 'UrlFetchApp unavailable.' };
  }
  if (usage.lastAtMs && (nowMs - usage.lastAtMs) < 60000) {
    return {
      status: 'COOLDOWN',
      hasKey: true,
      usedToday: usage.count,
      dailyCap: dailyCap,
      message: 'Cooldown active (60s) to protect free tier.',
    };
  }

  // Record attempt before calling API so retries cannot bypass the 3/day free-tier guard
  usage.count += 1;
  usage.lastAtMs = nowMs;
  props.setProperty('GEMINI_FALLBACK_USAGE', JSON.stringify(usage));

  const prompt = [
    'Generate StudyHub material for lesson ' + code + ' ("' + (lesson.title || code) + '") in arc "' + (snap.activeArc || 'Study') + '".',
    'Follow these rules: ' + JSON.stringify(STUDYHUB_CONTRACT.rules),
    'Return ONLY valid JSON: {"study_material":"<1200-1800w Markdown with 2-3 small mermaid diagrams>","quiz_questions":[{"id":"q1","type":"single_select","topic":"...","prompt":"...","options":[{"id":"a","text":"..."},{"id":"b","text":"..."},{"id":"c","text":"..."},{"id":"d","text":"..."}],"correct_ids":["a"],"explanation":"..."}]} (5 scenario questions).',
  ].join('\n');

  try {
    const url = 'https://generativelanguage.googleapis.com/v1beta/models/gemini-2.5-flash:generateContent?key=' + encodeURIComponent(apiKey);
    const resp = UrlFetchApp.fetch(url, {
      method: 'post',
      contentType: 'application/json',
      muteHttpExceptions: true,
      payload: JSON.stringify({
        contents: [{ parts: [{ text: prompt }] }],
        generationConfig: { responseMimeType: 'application/json', temperature: 0.4 },
      }),
    });
    const codeHttp = resp.getResponseCode();
    if (codeHttp === 429) {
      return {
        status: 'RATE_LIMITED',
        hasKey: true,
        usedToday: usage.count,
        dailyCap: dailyCap,
        message: 'Gemini free tier rate-limited (429) — using manual fallback.',
      };
    }
    if (codeHttp < 200 || codeHttp >= 300) {
      return {
        status: 'ERROR',
        hasKey: true,
        usedToday: usage.count,
        dailyCap: dailyCap,
        message: 'Gemini API error (HTTP ' + codeHttp + ') — using manual fallback.',
      };
    }
    const body = JSON.parse(resp.getContentText() || '{}');
    const txt = body && body.candidates && body.candidates[0] && body.candidates[0].content && body.candidates[0].content.parts && body.candidates[0].content.parts[0]
      ? String(body.candidates[0].content.parts[0].text || '')
      : '';
    const parsed = JSON.parse(txt);
    const sheet = getAllowedSheet_(ss, ALLOWED_TABS.SPRINT_LESSONS_LOG);
    if (sheet && lesson.rowIndex >= 2) {
      const headers = sheet.getDataRange().getValues()[0];
      const colMat = findCol_(headers, ['study_material', 'material', 'theory']);
      const colQuiz = findCol_(headers, ['quiz_questions', 'quiz', 'questions']);
      if (!hasTheory && colMat >= 0 && parsed.study_material) {
        sheet.getRange(lesson.rowIndex, colMat + 1).setValue(String(parsed.study_material));
      }
      if (!hasQuiz && colQuiz >= 0 && Array.isArray(parsed.quiz_questions) && parsed.quiz_questions.length > 0) {
        sheet.getRange(lesson.rowIndex, colQuiz + 1).setValue(JSON.stringify(parsed.quiz_questions));
      }
    }
    return {
      status: 'GENERATED',
      hasKey: true,
      usedToday: usage.count,
      dailyCap: dailyCap,
      message: 'Auto-filled missing lesson via Gemini Flash free tier (' + usage.count + '/' + dailyCap + ' today).',
    };
  } catch (err) {
    return {
      status: 'ERROR',
      hasKey: true,
      usedToday: usage.count,
      dailyCap: dailyCap,
      message: 'Gemini fallback failed (' + (err && err.message ? err.message : String(err)) + ') — using manual fallback.',
    };
  }
}

function uploadLessonAudio_(ss, payload, now) {
  const b64 = String(payload.audioBase64 || '').trim();
  const lessonCode = String(payload.lessonCode || '').trim();
  const fileName = String(payload.fileName || (lessonCode.replace(/[^A-Za-z0-9._-]+/g, '_') + '.mp3')).trim();
  if (!b64) throw new Error('Missing audioBase64');
  if (!lessonCode) throw new Error('Missing lessonCode');

  const folderIter = DriveApp.getFoldersByName('StudyHub_Audio');
  const folder = folderIter.hasNext() ? folderIter.next() : DriveApp.createFolder('StudyHub_Audio');
  if (!folder.getFilesByName('_README_MANIFEST.md').hasNext()) {
    const manifestText = [
      '# StudyHub_Audio — Folder Manifest',
      '',
      '- **Purpose:** Auto-generated ~20-minute 2-host (`Ava` + `Andrew`) study podcasts for StudyHub lessons.',
      '- **Managed by:** StudyHub (`Code.gs` → `uploadLessonAudio_` & `scripts/generate_podcast_audio.py`).',
      '- **Source of Truth:** `Daily Routines Streaks` Google Sheet (`Sprint_Lessons_Log` → `Audio_URL`).',
      '- **TTL / Retention Policy:**',
      '  - `Pending` / in-progress lessons: kept indefinitely.',
      '  - Lessons with `Open` / `Exam_Queue` `MISSED_BANK:` items: kept until misses are `Resolved`.',
      '  - Checked off (`Done` / `Passed` / `audio_done`) with zero open misses: auto-trashed **14 days** after checkoff.',
      '- **Agent Guidance:** Do not delete active lesson MP3s; only orphaned `.mp3` files not referenced in `Audio_URL` are safe to prune.',
    ].join('\n');
    folder.createFile(Utilities.newBlob(manifestText, 'text/markdown', '_README_MANIFEST.md'));
  }
  const blob = Utilities.newBlob(Utilities.base64Decode(b64), 'audio/mpeg', fileName);
  const file = folder.createFile(blob);
  try {
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  } catch (_) {}
  const audioUrl = file.getUrl();

  const sheet = getAllowedSheet_(ss, ALLOWED_TABS.SPRINT_LESSONS_LOG);
  const doneByFile = {};
  if (sheet) {
    const rows = sheet.getDataRange().getValues();
    const headers = rows[0] || [];
    const colCode = findCol_(headers, ['lesson_code', 'code', 'lesson_id', 'id']);
    const colStatus = findCol_(headers, ['status', 'state']);
    const colAudio = findCol_(headers, ['audio_done', 'audio', 'listened']);
    let colAudioUrl = findCol_(headers, ['audio_url', 'audio url', 'audio_link', 'podcast_url']);
    if (colAudioUrl < 0) {
      colAudioUrl = headers.length;
      sheet.getRange(1, colAudioUrl + 1).setValue('Audio_URL');
    }
    const openMissedCodes = {};
    for (let r = 1; r < rows.length; r++) {
      const c = colCode >= 0 ? String(rows[r][colCode] || '').trim() : '';
      const st = colStatus >= 0 ? String(rows[r][colStatus] || '').trim().toLowerCase() : '';
      if (c.indexOf('MISSED_BANK:') === 0 && st !== 'resolved' && st !== 'passed') {
        const parts = c.split(':');
        if (parts.length >= 3) openMissedCodes[parts[1]] = true;
      }
    }
    for (let r = 1; r < rows.length; r++) {
      const c = colCode >= 0 ? String(rows[r][colCode] || '').trim() : '';
      if (c === lessonCode) {
        sheet.getRange(r + 1, colAudioUrl + 1).setValue(audioUrl);
      }
      const st = colStatus >= 0 ? String(rows[r][colStatus] || '').trim().toLowerCase() : '';
      const aDone = colAudio >= 0 ? toBool_(rows[r][colAudio]) : false;
      const existingUrl = String(rows[r][colAudioUrl] || '').trim();
      if ((st === 'done' || st === 'passed' || aDone) && existingUrl && !openMissedCodes[c]) {
        doneByFile[existingUrl] = true;
      }
    }
  }

  const props = PropertiesService.getScriptProperties();
  let checkedAt = {};
  try {
    const parsed = JSON.parse(props.getProperty('AUDIO_CHECKED_AT') || '{}');
    if (parsed && typeof parsed === 'object' && !Array.isArray(parsed)) checkedAt = parsed;
  } catch (_) {}

  const nowMs = now ? now.getTime() : Date.now();
  Object.keys(doneByFile).forEach(function (u) {
    if (!checkedAt[u]) checkedAt[u] = nowMs;
  });
  Object.keys(checkedAt).forEach(function (u) {
    if (!doneByFile[u]) delete checkedAt[u];
  });

  let prunedCount = 0;
  const files = folder.getFiles();
  while (files.hasNext()) {
    const f = files.next();
    const u = f.getUrl();
    if (u !== audioUrl && doneByFile[u] && checkedAt[u] && (nowMs - Number(checkedAt[u])) >= 14 * 86400000) {
      f.setTrashed(true);
      delete checkedAt[u];
      prunedCount++;
    }
  }
  props.setProperty('AUDIO_CHECKED_AT', JSON.stringify(checkedAt));
  return { audioUrl: audioUrl, prunedCount: prunedCount };
}

function upsertStudyContent_(ss, payload, todayIso) {
  const updated = [];
  if (payload.sprintLesson && typeof payload.sprintLesson === 'object') {
    const sl = payload.sprintLesson;
    const sheet = getAllowedSheet_(ss, ALLOWED_TABS.SPRINT_LESSONS_LOG);
    if (sheet) {
      const rows = sheet.getDataRange().getValues();
      const headers = rows[0] || [];
      const colCode = findCol_(headers, ['lesson_code', 'code', 'lesson']);
      const colTitle = findCol_(headers, ['title', 'topic', 'name']);
      const colStatus = findCol_(headers, ['status', 'state']);
      const colMat = findCol_(headers, ['study_material', 'material', 'theory']);
      const colQuiz = findCol_(headers, ['quiz_questions', 'quiz', 'questions']);
      const colNb = findCol_(headers, ['notebooklm_url', 'notebook_url', 'notebooklm']);

      let targetRow = Number(sl.rowIndex) || 0;
      const codeStr = String(sl.lessonCode || '').trim();
      if (targetRow < 2 && codeStr && colCode >= 0) {
        for (let r = 1; r < rows.length; r++) {
          if (String(rows[r][colCode] || '').trim() === codeStr) {
            targetRow = r + 1;
            break;
          }
        }
      }
      if (targetRow >= 2) {
        if (sl.title && colTitle >= 0) sheet.getRange(targetRow, colTitle + 1).setValue(String(sl.title));
        if (sl.status && colStatus >= 0) sheet.getRange(targetRow, colStatus + 1).setValue(String(sl.status));
        if (sl.studyMaterial !== undefined && colMat >= 0) sheet.getRange(targetRow, colMat + 1).setValue(String(sl.studyMaterial));
        if (sl.quizQuestions !== undefined && colQuiz >= 0) {
          const qStr = typeof sl.quizQuestions === 'string' ? sl.quizQuestions : JSON.stringify(sl.quizQuestions);
          sheet.getRange(targetRow, colQuiz + 1).setValue(qStr);
        }
        if (sl.notebookUrl && colNb >= 0) sheet.getRange(targetRow, colNb + 1).setValue(String(sl.notebookUrl));
        updated.push('Sprint_Lessons_Log:row_' + targetRow);
      } else if (sl.appendIfMissing && codeStr) {
        const newRow = new Array(Math.max(headers.length, 6)).fill('');
        if (colCode >= 0) newRow[colCode] = codeStr;
        if (colTitle >= 0) newRow[colTitle] = String(sl.title || codeStr);
        if (colStatus >= 0) newRow[colStatus] = String(sl.status || 'Pending');
        if (colMat >= 0 && sl.studyMaterial) newRow[colMat] = String(sl.studyMaterial);
        if (colQuiz >= 0 && sl.quizQuestions) {
          newRow[colQuiz] = typeof sl.quizQuestions === 'string' ? sl.quizQuestions : JSON.stringify(sl.quizQuestions);
        }
        if (colNb >= 0 && sl.notebookUrl) newRow[colNb] = String(sl.notebookUrl);
        sheet.appendRow(newRow);
        updated.push('Sprint_Lessons_Log:appended_' + codeStr);
      }
    }
  }

  if (payload.shortPrimer && typeof payload.shortPrimer === 'object') {
    const sp = payload.shortPrimer;
    const pSheet = getAllowedSheet_(ss, ALLOWED_TABS.SHORT_PRIMERS);
    if (pSheet) {
      const rows = pSheet.getDataRange().getValues();
      const headers = rows[0] || [];
      const colCode = findCol_(headers, ['primer_code', 'code']);
      const colTitle = findCol_(headers, ['title', 'topic']);
      const colSum = findCol_(headers, ['summary']);
      const colMat = findCol_(headers, ['study_material', 'material', 'theory']);
      const colStatus = findCol_(headers, ['status', 'state']);
      const colQuiz = findCol_(headers, ['quiz_questions', 'quiz', 'questions']);

      let targetRow = Number(sp.rowIndex) || 0;
      const pCode = String(sp.primerCode || '').trim();
      if (targetRow < 2 && pCode && colCode >= 0) {
        for (let r = 1; r < rows.length; r++) {
          if (String(rows[r][colCode] || '').trim() === pCode) {
            targetRow = r + 1;
            break;
          }
        }
      }
      if (targetRow >= 2) {
        if (sp.title && colTitle >= 0) pSheet.getRange(targetRow, colTitle + 1).setValue(String(sp.title));
        if (sp.summary !== undefined && colSum >= 0) pSheet.getRange(targetRow, colSum + 1).setValue(String(sp.summary));
        if (sp.studyMaterial !== undefined && colMat >= 0) pSheet.getRange(targetRow, colMat + 1).setValue(String(sp.studyMaterial));
        if (sp.status && colStatus >= 0) pSheet.getRange(targetRow, colStatus + 1).setValue(String(sp.status));
        if (sp.quizQuestions !== undefined && colQuiz >= 0) {
          pSheet.getRange(targetRow, colQuiz + 1).setValue(typeof sp.quizQuestions === 'string' ? sp.quizQuestions : JSON.stringify(sp.quizQuestions));
        }
        updated.push('Short_Primers:row_' + targetRow);
      } else if (sp.appendIfMissing && pCode) {
        const newRow = new Array(Math.max(headers.length, 6)).fill('');
        if (colCode >= 0) newRow[colCode] = pCode;
        if (colTitle >= 0) newRow[colTitle] = String(sp.title || pCode);
        if (colSum >= 0) newRow[colSum] = String(sp.summary || '');
        if (colMat >= 0) newRow[colMat] = String(sp.studyMaterial || '');
        if (colStatus >= 0) newRow[colStatus] = String(sp.status || 'Pending');
        if (colQuiz >= 0 && sp.quizQuestions) {
          newRow[colQuiz] = typeof sp.quizQuestions === 'string' ? sp.quizQuestions : JSON.stringify(sp.quizQuestions);
        }
        pSheet.appendRow(newRow);
        updated.push('Short_Primers:appended_' + pCode);
      }
    }
  }

  if (payload.geminiKeys && typeof payload.geminiKeys === 'object') {
    const gSheet = getAllowedSheet_(ss, ALLOWED_TABS.GEMINI_UPDATED_DATA);
    if (gSheet) {
      const rows = gSheet.getDataRange().getValues();
      const headers = rows[0] || [];
      const colName = findExactCol_(headers, ['name', 'key']);
      const colComments = findExactCol_(headers, ['comments', 'value']);
      const colDate = findExactCol_(headers, ['date']);
      const isTabularLog = colName > 0 && colComments >= 0;
      const allowedKeys = [
        'Study_Media_Recommendations',
        'Primer_Media_Recommendations',
        'Tech_News_Digest',
        'Active_Study_Arc',
        'Active_Book_Pipeline',
        'Primer_Notebook_URL',
        'News_Notebook_URL',
      ];
      Object.keys(payload.geminiKeys).forEach(function (k) {
        if (allowedKeys.indexOf(k) === -1) return;
        const rawVal = payload.geminiKeys[k];
        const valStr = typeof rawVal === 'string' ? rawVal : JSON.stringify(rawVal);
        if (isTabularLog) {
          let foundRow = -1;
          let bestDate = '';
          for (let r = 1; r < rows.length; r++) {
            const rowJoined = rows[r].map(function (c) { return String(c || ''); }).join(' | ');
            if (rowJoined.indexOf('[Owner: Standard_Study]') === -1) continue;
            if (String(rows[r][colName] || '').trim() === k) {
              const dk = colDate >= 0 ? parseDateOrderKey_(rows[r][colDate]) : '';
              if (foundRow === -1 || !bestDate || (dk && dk >= bestDate)) {
                foundRow = r + 1;
                bestDate = dk;
              }
            }
          }
          const taggedVal = '[Owner: Standard_Study] ' + valStr;
          if (foundRow >= 2) {
            gSheet.getRange(foundRow, colComments + 1).setValue(taggedVal);
            if (colDate >= 0 && todayIso) {
              gSheet.getRange(foundRow, colDate + 1).setValue(todayIso);
            }
          } else {
            const newRow = new Array(Math.max(headers.length, colComments + 1, colName + 1)).fill('');
            newRow[colName] = k;
            newRow[colComments] = taggedVal;
            if (colDate >= 0 && todayIso) newRow[colDate] = todayIso;
            gSheet.appendRow(newRow);
          }
        } else {
          let foundRow = -1;
          for (let r = 0; r < rows.length; r++) {
            if (String(rows[r][0] || '').trim() === k) {
              foundRow = r + 1;
              break;
            }
          }
          if (foundRow >= 1) {
            gSheet.getRange(foundRow, 2).setValue(valStr);
          } else {
            gSheet.appendRow([k, valStr, '[Owner: Standard_Study]']);
          }
        }
        updated.push('Gemini_Updated_Data:' + k);
      });
    }
  }
  return updated;
}

function syncWeakSpotsDoc_(markdown) {
  if (typeof DocumentApp === 'undefined') return '';
  const props = PropertiesService.getScriptProperties();
  let docId = props.getProperty('WEAK_SPOTS_DOC_ID') || '';
  let doc = null;
  if (docId) {
    try {
      doc = DocumentApp.openById(docId);
    } catch (_) {
      doc = null;
    }
  }
  if (!doc) {
    doc = DocumentApp.create('[Weak-Spots] StudyHub Missed Bank');
    docId = doc.getId();
    props.setProperty('WEAK_SPOTS_DOC_ID', docId);
  }
  const body = doc.getBody();
  body.clear();
  body.setText(markdown || 'No open missed questions right now.');
  doc.saveAndClose();
  const url = doc.getUrl();
  props.setProperty('WEAK_SPOTS_DOC_URL', url);
  return url;
}

function ensureStudyHubContractSynced_(ss) {
  const props = PropertiesService.getScriptProperties();
  if (props.getProperty('CONTRACT_SYNCED_VERSION') === STUDYHUB_CONTRACT.version) return;
  try {
    const geminiSheet = getAllowedSheet_(ss, ALLOWED_TABS.GEMINI_UPDATED_DATA);
    if (geminiSheet) {
      const rows = geminiSheet.getDataRange().getValues();
      const contractJson = JSON.stringify(STUDYHUB_CONTRACT);
      let found = false;
      for (let r = 0; r < rows.length; r++) {
        if (String(rows[r][0] || '').trim() === 'StudyHub_Contract') {
          geminiSheet.getRange(r + 1, 2).setValue(contractJson);
          found = true;
          break;
        }
      }
      if (!found) {
        geminiSheet.appendRow(['StudyHub_Contract', contractJson, '[Owner: Standard_Study]']);
      }
    }
    props.setProperty('CONTRACT_SYNCED_VERSION', STUDYHUB_CONTRACT.version);
  } catch (_) {}
}

function setupStudyHubTabs() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  setupStudyHubTabsForSpreadsheet_(ss);
  PropertiesService.getScriptProperties().setProperty('CONTRACT_SYNCED_VERSION', STUDYHUB_CONTRACT.version);
}

function setupStudyHubTabsForSpreadsheet_(ss) {

  // 1. Ensure Sprint_Lessons_Log has Lesson_Code & Study_Material columns
  const sprintSheet = getAllowedSheet_(ss, ALLOWED_TABS.SPRINT_LESSONS_LOG);
  if (sprintSheet) {
    const lastCol = sprintSheet.getLastColumn();
    const headers = lastCol > 0 ? sprintSheet.getRange(1, 1, 1, lastCol).getValues()[0] : [];
    const lower = headers.map(function (h) { return String(h || '').trim().toLowerCase(); });
    if (lower.indexOf('lesson_code') === -1) {
      sprintSheet.getRange(1, headers.length + 1).setValue('Lesson_Code');
      headers.push('Lesson_Code');
    }
    if (lower.indexOf('study_material') === -1) {
      sprintSheet.getRange(1, headers.length + 1).setValue('Study_Material');
    }
  }

  // 2. Ensure Short_Primers tab exists with exact headers
  let primerSheet = ss.getSheetByName(ALLOWED_TABS.SHORT_PRIMERS);
  if (!primerSheet) {
    primerSheet = ss.insertSheet(ALLOWED_TABS.SHORT_PRIMERS);
    primerSheet.appendRow([
      'Primer_Code',
      'Title',
      'Summary',
      'Study_Material',
      'Status',
      'Quiz_Questions',
      'Last_Attempt_Feedback_And_Next_Review',
    ]);
  }

  // 3. Ensure Gemini_Updated_Data has [Owner: Standard_Study] media & news keys
  const geminiSheet = getAllowedSheet_(ss, ALLOWED_TABS.GEMINI_UPDATED_DATA);
  if (geminiSheet) {
    const rows = geminiSheet.getDataRange().getValues();
    const existingKeys = {};
    for (let i = 0; i < rows.length; i++) {
      const k = String(rows[i][0] || '').trim();
      if (k) existingKeys[k] = true;
    }
    const requiredKeys = [
      ['Study_Media_Recommendations', '[]', '[Owner: Standard_Study]'],
      ['Primer_Media_Recommendations', '[]', '[Owner: Standard_Study]'],
      ['Tech_News_Digest', '[]', '[Owner: Standard_Study]'],
      ['Primer_Notebook_URL', '', '[Owner: Standard_Study]'],
      ['News_Notebook_URL', '', '[Owner: Standard_Study]'],
      ['StudyHub_Contract', JSON.stringify(STUDYHUB_CONTRACT), '[Owner: Standard_Study]'],
    ];
    requiredKeys.forEach(function (entry) {
      if (!existingKeys[entry[0]]) {
        geminiSheet.appendRow(entry);
      } else if (entry[0] === 'StudyHub_Contract') {
        for (let r = 0; r < rows.length; r++) {
          if (String(rows[r][0] || '').trim() === 'StudyHub_Contract') {
            geminiSheet.getRange(r + 1, 2).setValue(entry[1]);
            break;
          }
        }
      }
    });
  }

  // 4. Ensure computer-friendly Workout_Plan & Workout_Log tabs exist (leaves _Human_Workout_Routine untouched)
  let workoutPlan = ss.getSheetByName(ALLOWED_TABS.WORKOUT_PLAN);
  if (!workoutPlan) {
    workoutPlan = ss.insertSheet(ALLOWED_TABS.WORKOUT_PLAN);
    workoutPlan.appendRow(['Day', 'Order', 'Exercise', 'Sets', 'Reps', 'Weight_kg', 'Step_kg', 'Notes']);
    [
      ['A', 1, 'Squat', 3, 8, 80, 1, ''],
      ['A', 2, 'Bench Press', 3, 8, 65, 1, ''],
      ['A', 3, 'Barbell Row', 3, 8, 60, 1, ''],
      ['B', 1, 'Deadlift / RDL', 3, 6, 90, 1, ''],
      ['B', 2, 'Overhead Press', 3, 8, 42, 1, ''],
      ['B', 3, 'Pull-Ups / Lat Pulldown', 3, 8, 65, 1, ''],
    ].forEach(function (r) { workoutPlan.appendRow(r); });
  }
  let workoutLog = ss.getSheetByName(ALLOWED_TABS.WORKOUT_LOG);
  if (!workoutLog) {
    workoutLog = ss.insertSheet(ALLOWED_TABS.WORKOUT_LOG);
    workoutLog.appendRow(['Timestamp', 'Day', 'Exercises_JSON', 'Notes']);
  }
  let workoutHistory = ss.getSheetByName(ALLOWED_TABS.WORKOUT_HISTORY);
  if (!workoutHistory) {
    workoutHistory = ss.insertSheet(ALLOWED_TABS.WORKOUT_HISTORY);
    workoutHistory.appendRow(['Timestamp', 'Week', 'Day', 'Exercise', 'Sets_Done', 'Reps', 'Weight_kg', 'Delta_kg']);
  }
}

/* -------------------------------------------------------------------------- */
/* Workout Mode (ABA / BAB 3x/week + Freezes + Sick Pause)                    */
/* -------------------------------------------------------------------------- */

function readWeekPatterns_(props) {
  try {
    const parsed = JSON.parse(props.getProperty('WORKOUT_WEEK_PATTERNS') || '{}');
    if (parsed && typeof parsed === 'object' && !Array.isArray(parsed)) return parsed;
  } catch (_) {}
  return {};
}

function oppositeDay_(d) {
  return String(d || '').trim().toUpperCase() === 'A' ? 'B' : 'A';
}

function patternForWeekKey_(weekKey, overrides, prevLastDay) {
  const custom = overrides && overrides[weekKey];
  if (custom === 'ABA') return ['A', 'B', 'A'];
  if (custom === 'BAB') return ['B', 'A', 'B'];
  const prev = String(prevLastDay || '').trim().toUpperCase();
  if (prev === 'A') return ['B', 'A', 'B'];
  if (prev === 'B') return ['A', 'B', 'A'];
  const m = String(weekKey || '').match(/W(\d+)$/);
  const weekNum = m ? Number(m[1]) : 1;
  return (weekNum % 2) === 1 ? ['A', 'B', 'A'] : ['B', 'A', 'B'];
}

function isoWeekMondayUtc_(weekKey) {
  const m = String(weekKey || '').match(/^(\d{4})-W(\d{2})$/);
  if (!m) return null;
  const year = Number(m[1]);
  const week = Number(m[2]);
  const jan4 = new Date(Date.UTC(year, 0, 4));
  const jan4Dow = jan4.getUTCDay() || 7;
  return new Date(jan4.getTime() + ((week - 1) * 7 - (jan4Dow - 1)) * 86400000);
}

function shiftIsoWeekKey_(weekKey, deltaWeeks) {
  const mon = isoWeekMondayUtc_(weekKey);
  if (!mon) return '';
  const shifted = new Date(mon.getTime() + deltaWeeks * 7 * 86400000);
  const d = new Date(shifted.getTime());
  const dayNum = d.getUTCDay() || 7;
  d.setUTCDate(d.getUTCDate() + 4 - dayNum);
  const yearStart = new Date(Date.UTC(d.getUTCFullYear(), 0, 1));
  const weekNo = Math.ceil((((d - yearStart) / 86400000) + 1) / 7);
  return d.getUTCFullYear() + '-W' + (weekNo < 10 ? '0' : '') + weekNo;
}

function weekKeySundayIso_(weekKey) {
  const mon = isoWeekMondayUtc_(weekKey);
  if (!mon) return '';
  const sun = new Date(mon.getTime() + 6 * 86400000);
  const y = sun.getUTCFullYear();
  const m = String(sun.getUTCMonth() + 1).padStart(2, '0');
  const d = String(sun.getUTCDate()).padStart(2, '0');
  return y + '-' + m + '-' + d;
}

function workoutTierForCount_(count) {
  const n = Number(count) || 0;
  if (n >= 4) return { tier: 4, code: 'bonus', label: n + '/3 · Bonus week (+2 ❄️)' };
  if (n === 3) return { tier: 3, code: 'full', label: '3/3 · Full week (+1 ❄️)' };
  if (n === 2) return { tier: 2, code: 'moderate', label: '2/3 · Moderate / Rest week' };
  if (n === 1) return { tier: 1, code: 'minimum', label: '1/3 · Better than nothing' };
  return { tier: 0, code: 'empty', label: '0/3 · 0 burns 1 ❄️' };
}

function weekKeyDateRange_(weekKey) {
  const mon = isoWeekMondayUtc_(weekKey);
  if (!mon) return '';
  const sun = new Date(mon.getTime() + 6 * 86400000);
  const months = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
  const m1 = months[mon.getUTCMonth()];
  const m2 = months[sun.getUTCMonth()];
  return m1 === m2
    ? (m1 + ' ' + mon.getUTCDate() + '–' + sun.getUTCDate())
    : (m1 + ' ' + mon.getUTCDate() + ' – ' + m2 + ' ' + sun.getUTCDate());
}

function readWorkoutState_(ss) {
  const props = PropertiesService.getScriptProperties();
  const tz = Session.getScriptTimeZone();
  const now = new Date();
  const todayIso = Utilities.formatDate(now, tz, 'yyyy-MM-dd');
  const thisWeek = currentWeekKey_(now);
  const weekPatterns = readWeekPatterns_(props);

  const rawPausedUntil = String(props.getProperty('WORKOUT_PAUSED_UNTIL') || '').trim();
  const pausedUntil = /^\d{4}-\d{2}-\d{2}$/.test(rawPausedUntil) ? rawPausedUntil : '';
  const isPaused = Boolean(pausedUntil && pausedUntil >= todayIso);
  let streak = Number(props.getProperty('WORKOUT_STREAK')) || 0;
  const rawFreezes = props.getProperty('WORKOUT_FREEZES');
  let freezes = (rawFreezes === null || rawFreezes === '') ? 2 : Math.max(0, Math.min(3, Number(rawFreezes) || 0));
  let formChecks = {};
  try {
    const parsedFc = JSON.parse(props.getProperty('WORKOUT_FORM_CHECKS') || '{}');
    if (parsedFc && typeof parsedFc === 'object' && !Array.isArray(parsedFc)) {
      formChecks = parsedFc;
    }
  } catch (_) {}

  const exercisesA = [];
  const exercisesB = [];
  const planSheet = getAllowedSheet_(ss, ALLOWED_TABS.WORKOUT_PLAN);
  if (planSheet) {
    const rows = planSheet.getDataRange().getValues();
    for (let i = 1; i < rows.length; i++) {
      const r = rows[i];
      const day = String(r[0] || '').trim().toUpperCase();
      const name = String(r[2] || '').trim();
      if (!name || (day !== 'A' && day !== 'B')) continue;
      const item = {
        rowIndex: i + 1,
        day: day,
        order: Number(r[1]) || i,
        exercise: name,
        sets: Number(r[3]) || 3,
        reps: Number(r[4]) || 8,
        weightKg: Number(r[5]) || 0,
        stepKg: Number(r[6]) || 1,
        notes: String(r[7] || ''),
      };
      if (day === 'A') exercisesA.push(item);
      else exercisesB.push(item);
    }
  }

  let lastDay = '';
  let lastDate = '';
  let sessionsThisWeek = 0;
  const weekSessions = [];
  const weekSessionDates = [];
  const weekSessionLogs = [];
  const sessionsByWeek = {};
  const logSheet = getAllowedSheet_(ss, ALLOWED_TABS.WORKOUT_LOG);
  if (logSheet) {
    const rows = logSheet.getDataRange().getValues();
    for (let i = 1; i < rows.length; i++) {
      const ts = rows[i][0];
      const dStr = String(rows[i][1] || '').trim().toUpperCase();
      if (dStr === 'A' || dStr === 'B') lastDay = dStr;
      if (ts) {
        const dt = isDate_(ts) ? ts : new Date(String(ts));
        if (isFinite(dt.getTime())) {
          const dtIso = Utilities.formatDate(dt, tz, 'yyyy-MM-dd');
          const rowWeek = currentWeekKey_(dt);
          if (!lastDate || dtIso > lastDate) lastDate = dtIso;
          if (dStr === 'A' || dStr === 'B') {
            let parsedEx = [];
            try {
              const rawEx = rows[i][2];
              if (rawEx) {
                const p = JSON.parse(String(rawEx));
                if (Array.isArray(p)) parsedEx = p;
              }
            } catch (_) {}
            const noteStr = String(rows[i][3] || '');
            const fcMatch = noteStr.match(/Form filmed:\s*([^|]+)/i);
            const formFilmed = fcMatch ? fcMatch[1].trim() : '';
            const sessionEntry = {
              rowIndex: i + 1,
              day: dStr,
              date: dtIso,
              timestamp: isDate_(ts) ? ts.toISOString() : String(ts),
              exercises: parsedEx,
              notes: noteStr,
              formFilmed: formFilmed,
            };
            if (!sessionsByWeek[rowWeek]) sessionsByWeek[rowWeek] = [];
            sessionsByWeek[rowWeek].push(sessionEntry);
            if (rowWeek === thisWeek) {
              sessionsThisWeek++;
              weekSessions.push(dStr);
              weekSessionDates.push(dtIso);
              weekSessionLogs.push(sessionEntry);
            }
          }
        }
      }
    }
  }

  // Reconcile completed past weeks (0 sessions burns 1 freeze unless sick-paused; 1 session keeps streak alive)
  const prevCompletedWeek = shiftIsoWeekKey_(thisWeek, -1);
  const lastEvalWeek = props.getProperty('WORKOUT_LAST_EVALUATED_WEEK') || '';
  if (prevCompletedWeek && lastEvalWeek && lastEvalWeek < prevCompletedWeek) {
    let cursor = shiftIsoWeekKey_(lastEvalWeek, 1);
    let safety = 0;
    while (cursor && cursor <= prevCompletedWeek && safety < 6) {
      safety++;
      const countInWk = (sessionsByWeek[cursor] || []).length;
      const sunIso = weekKeySundayIso_(cursor);
      const coveredByPause = Boolean(pausedUntil && sunIso && pausedUntil >= sunIso);
      if (countInWk === 0 && !coveredByPause) {
        if (freezes > 0) {
          freezes = Math.max(0, freezes - 1);
        } else {
          streak = 0;
        }
      }
      cursor = shiftIsoWeekKey_(cursor, 1);
    }
    props.setProperty('WORKOUT_FREEZES', String(freezes));
    props.setProperty('WORKOUT_STREAK', String(streak));
    props.setProperty('WORKOUT_LAST_EVALUATED_WEEK', prevCompletedWeek);
  } else if (prevCompletedWeek && !lastEvalWeek && (streak > 0 || Object.keys(sessionsByWeek).length > 0)) {
    props.setProperty('WORKOUT_LAST_EVALUATED_WEEK', prevCompletedWeek);
  }

  const lastDeltaByExercise = {};
  const histSheet = getAllowedSheet_(ss, ALLOWED_TABS.WORKOUT_HISTORY);
  if (histSheet) {
    const hRows = histSheet.getDataRange().getValues();
    for (let i = 1; i < hRows.length; i++) {
      const exName = String(hRows[i][3] || '').trim();
      if (exName) {
        const wKg = Number(hRows[i][6]) || 0;
        const rNum = Number(hRows[i][5]) || 0;
        const prev = lastDeltaByExercise[exName];
        const sameAsPrev = prev && prev.lastWeightKg === wKg && prev.lastReps === rNum;
        lastDeltaByExercise[exName] = {
          lastWeightKg: wKg,
          lastReps: rNum,
          deltaKg: Number(hRows[i][7]) || 0,
          sameCount: sameAsPrev ? (prev.sameCount + 1) : 1,
        };
      }
    }
  }

  const stalledExercises = [];
  [exercisesA, exercisesB].forEach(function (list) {
    list.forEach(function (item) {
      const hist = lastDeltaByExercise[item.exercise];
      if (hist) {
        item.lastDeltaKg = hist.deltaKg;
        item.lastLoggedWeightKg = hist.lastWeightKg;
        item.lastLoggedReps = hist.lastReps;
        item.stallCount = hist.sameCount || 1;
        if (hist.sameCount >= 3 && stalledExercises.indexOf(item.exercise) === -1) {
          stalledExercises.push(item.exercise);
        }
      }
    });
  });
  const deloadSuggested = stalledExercises.length >= 2 || streak >= 6;

  // Chain week patterns chronologically from opposite of previous week's last logged day (zero A->A or B->B)
  const allWeekKeys = Object.keys(sessionsByWeek);
  if (allWeekKeys.indexOf(thisWeek) === -1) allWeekKeys.push(thisWeek);
  allWeekKeys.sort();

  let runningLastDay = '';
  const patternByWeek = {};
  allWeekKeys.forEach(function (wk) {
    patternByWeek[wk] = patternForWeekKey_(wk, weekPatterns, runningLastDay);
    const wkSessions = sessionsByWeek[wk] || [];
    if (wkSessions.length > 0) {
      runningLastDay = wkSessions[wkSessions.length - 1].day;
    }
  });

  const weekNumMatch = thisWeek.match(/W(\d+)$/);
  const weekNum = weekNumMatch ? Number(weekNumMatch[1]) : 1;
  const isOddWeek = (weekNum % 2) === 1;
  const weekPattern = patternByWeek[thisWeek] || patternForWeekKey_(thisWeek, weekPatterns, '');
  const weekPatternMode = weekPattern.join('');
  const autoNextDay = sessionsThisWeek > 0
    ? oppositeDay_(weekSessions[sessionsThisWeek - 1])
    : weekPattern[0];
  const bonusDay = sessionsThisWeek >= 3
    ? oppositeDay_(weekSessions[sessionsThisWeek - 1])
    : oppositeDay_(weekPattern[2]);
  const nextWeekStartDay = sessionsThisWeek > 0
    ? oppositeDay_(weekSessions[sessionsThisWeek - 1])
    : oppositeDay_(weekPattern[2]);

  const recentKeys = allWeekKeys.slice(-8);
  const recentWeeks = recentKeys.map(function (wk) {
    const pat = patternByWeek[wk] || patternForWeekKey_(wk, weekPatterns, '');
    const sess = sessionsByWeek[wk] || [];
    return {
      weekKey: wk,
      dateRange: weekKeyDateRange_(wk),
      isCurrentWeek: wk === thisWeek,
      pattern: pat,
      patternMode: pat.join(''),
      tier: workoutTierForCount_(sess.length),
      sessions: sess,
    };
  });

  return {
    currentWeekKey: thisWeek,
    currentWeekRange: weekKeyDateRange_(thisWeek),
    nextDay: autoNextDay,
    bonusDay: bonusDay,
    nextWeekStartDay: nextWeekStartDay,
    weekPattern: weekPattern,
    weekPatternMode: weekPatternMode,
    isOddWeek: isOddWeek,
    lastDay: lastDay,
    lastDate: lastDate,
    sessionsThisWeek: sessionsThisWeek,
    weekTier: workoutTierForCount_(sessionsThisWeek),
    weekSessions: weekSessions,
    weekSessionDates: weekSessionDates,
    weekSessionLogs: weekSessionLogs,
    recentWeeks: recentWeeks,
    weeklyGoal: 3,
    maxSessionsPerWeek: 4,
    streakFloor: 2,
    streak: streak,
    freezes: freezes,
    maxFreezes: 3,
    pausedUntil: pausedUntil,
    isPaused: isPaused,
    formChecks: formChecks,
    stalledExercises: stalledExercises,
    deloadSuggested: deloadSuggested,
    exercisesA: exercisesA,
    exercisesB: exercisesB,
  };
}

function ensureWorkoutSheet_(ss, tabName, headers) {
  let sheet = getAllowedSheet_(ss, tabName);
  if (!sheet && typeof ss.insertSheet === 'function') {
    sheet = ss.insertSheet(tabName);
    if (sheet && Array.isArray(headers) && headers.length) {
      sheet.appendRow(headers);
    }
  }
  return sheet;
}

function logWorkoutSession_(ss, payload, now, todayIso) {
  const props = PropertiesService.getScriptProperties();
  const day = String(payload.day || 'A').trim().toUpperCase() === 'B' ? 'B' : 'A';
  const exercises = Array.isArray(payload.exercises) ? payload.exercises : [];
  const formCheck = payload.formCheck && typeof payload.formCheck === 'object' ? payload.formCheck : null;
  const formFilmedEx = (formCheck && formCheck.filmed && formCheck.exercise)
    ? String(formCheck.exercise).trim()
    : '';
  const baseNotes = String(payload.notes || '').trim();
  const noteParts = [];
  if (baseNotes) noteParts.push(baseNotes);
  if (payload.deload) noteParts.push('Deload (2 sets)');
  if (formFilmedEx) noteParts.push('Form filmed: ' + formFilmedEx);
  const combinedNotes = noteParts.join(' | ');

  const logSheet = ensureWorkoutSheet_(ss, ALLOWED_TABS.WORKOUT_LOG, ['Timestamp', 'Day', 'Exercises_JSON', 'Notes']);
  if (logSheet) {
    logSheet.appendRow([now.toISOString(), day, JSON.stringify(exercises), combinedNotes]);
  }

  if (formFilmedEx) {
    let formChecks = {};
    try {
      const parsedFc = JSON.parse(props.getProperty('WORKOUT_FORM_CHECKS') || '{}');
      if (parsedFc && typeof parsedFc === 'object' && !Array.isArray(parsedFc)) {
        formChecks = parsedFc;
      }
    } catch (_) {}
    formChecks[formFilmedEx] = todayIso;
    props.setProperty('WORKOUT_FORM_CHECKS', JSON.stringify(formChecks));
  }

  const prevWeightByEx = {};
  const histSheet = ensureWorkoutSheet_(ss, ALLOWED_TABS.WORKOUT_HISTORY, ['Timestamp', 'Week', 'Day', 'Exercise', 'Sets_Done', 'Reps', 'Weight_kg', 'Delta_kg']);
  if (histSheet) {
    const hRows = histSheet.getDataRange().getValues();
    for (let i = 1; i < hRows.length; i++) {
      const exName = String(hRows[i][3] || '').trim();
      if (exName) prevWeightByEx[exName] = Number(hRows[i][6]) || 0;
    }
  }

  const weekKey = currentWeekKey_(now);
  const planSheet = getAllowedSheet_(ss, ALLOWED_TABS.WORKOUT_PLAN);
  const planRows = planSheet ? planSheet.getDataRange().getValues() : [];
  exercises.forEach(function (ex) {
    let rowIdx = Number(ex.rowIndex) || 0;
    const exName = String(ex.exercise || '').trim();
    const newWeight = Number(ex.weightKg) || 0;
    const newReps = Number(ex.reps) || 0;
    if (planSheet && planRows.length >= 2) {
      const matchesHint = rowIdx >= 2 && rowIdx <= planRows.length &&
        String(planRows[rowIdx - 1][0] || '').trim().toUpperCase() === day &&
        (!exName || String(planRows[rowIdx - 1][2] || '').trim().toLowerCase() === exName.toLowerCase());
      if (!matchesHint && exName) {
        rowIdx = 0;
        for (let r = 1; r < planRows.length; r++) {
          if (String(planRows[r][0] || '').trim().toUpperCase() === day &&
              String(planRows[r][2] || '').trim().toLowerCase() === exName.toLowerCase()) {
            rowIdx = r + 1;
            break;
          }
        }
      }
      if (rowIdx >= 2) {
        planSheet.getRange(rowIdx, 5).setValue(newReps);
        planSheet.getRange(rowIdx, 6).setValue(newWeight);
      }
    }
    if (histSheet && exName) {
      const prevW = prevWeightByEx[exName] !== undefined ? prevWeightByEx[exName] : newWeight;
      const delta = Math.round((newWeight - prevW) * 100) / 100;
      const setsDone = Array.isArray(ex.setChecks)
        ? ex.setChecks.filter(Boolean).length
        : (ex.done ? (Number(ex.sets) || 3) : 0);
      histSheet.appendRow([now.toISOString(), weekKey, day, exName, setsDone, newReps, newWeight, delta]);
    }
  });

  let sessionsInWeek = 1;
  if (logSheet) {
    sessionsInWeek = 0;
    const lRows = logSheet.getDataRange().getValues();
    for (let i = 1; i < lRows.length; i++) {
      const ts = lRows[i][0];
      if (!ts) continue;
      const dt = isDate_(ts) ? ts : new Date(String(ts));
      if (isFinite(dt.getTime()) && currentWeekKey_(dt) === weekKey) {
        sessionsInWeek++;
      }
    }
  }

  const prevWeek = props.getProperty('WORKOUT_LAST_WEEK') || '';
  if (sessionsInWeek >= 2 && prevWeek !== weekKey) {
    const nextStreak = (Number(props.getProperty('WORKOUT_STREAK')) || 0) + 1;
    props.setProperty('WORKOUT_STREAK', String(nextStreak));
    props.setProperty('WORKOUT_LAST_WEEK', weekKey);
  }

  // Weekly freeze rewards: 3 sessions -> +1 freeze, 4+ sessions -> +2 freezes total (capped at 3)
  const targetAward = sessionsInWeek >= 4 ? 2 : (sessionsInWeek === 3 ? 1 : 0);
  if (targetAward > 0) {
    const awardWeek = props.getProperty('WORKOUT_FREEZE_AWARD_WEEK') || '';
    const alreadyAwarded = awardWeek === weekKey ? (Number(props.getProperty('WORKOUT_FREEZE_AWARD_COUNT')) || 0) : 0;
    const deltaFreeze = Math.max(0, targetAward - alreadyAwarded);
    if (deltaFreeze > 0) {
      const rawF = props.getProperty('WORKOUT_FREEZES');
      const curF = (rawF === null || rawF === '') ? 2 : Math.max(0, Math.min(3, Number(rawF) || 0));
      const nextF = Math.min(3, curF + deltaFreeze);
      props.setProperty('WORKOUT_FREEZES', String(nextF));
      props.setProperty('WORKOUT_FREEZE_AWARD_WEEK', weekKey);
      props.setProperty('WORKOUT_FREEZE_AWARD_COUNT', String(targetAward));
    }
  }

  props.setProperty('WORKOUT_LAST_DATE', todayIso);
  props.deleteProperty('WORKOUT_PAUSED_UNTIL');
  return readWorkoutState_(ss);
}

function updateWorkoutSession_(ss, payload, now) {
  const logSheet = getAllowedSheet_(ss, ALLOWED_TABS.WORKOUT_LOG);
  if (!logSheet) return readWorkoutState_(ss);

  const day = String(payload.day || 'A').trim().toUpperCase() === 'B' ? 'B' : 'A';
  const exercises = Array.isArray(payload.exercises) ? payload.exercises : [];
  const targetWeek = String(payload.weekKey || currentWeekKey_(now)).trim();
  const rows = logSheet.getDataRange().getValues();
  let targetRow = Number(payload.logRowIndex) || 0;

  if (targetRow < 2 || targetRow > rows.length) {
    const weekRows = [];
    for (let i = 1; i < rows.length; i++) {
      const ts = rows[i][0];
      const dStr = String(rows[i][1] || '').trim().toUpperCase();
      if (!ts || (dStr !== 'A' && dStr !== 'B')) continue;
      const dt = isDate_(ts) ? ts : new Date(String(ts));
      if (isFinite(dt.getTime()) && currentWeekKey_(dt) === targetWeek) {
        weekRows.push(i + 1);
      }
    }
    const slotIdx = (payload && typeof payload.slotIndex === 'number' && payload.slotIndex >= 0 && payload.slotIndex < weekRows.length)
      ? payload.slotIndex
      : (weekRows.length - 1);
    targetRow = slotIdx >= 0 ? weekRows[slotIdx] : 0;
  }

  if (targetRow >= 2 && targetRow <= rows.length) {
    logSheet.getRange(targetRow, 2).setValue(day);
    logSheet.getRange(targetRow, 3).setValue(JSON.stringify(exercises));
    if (payload.notes !== undefined) {
      logSheet.getRange(targetRow, 4).setValue(String(payload.notes || ''));
    }

    // If editing a session from the current week (or the latest logged session, e.g. Sunday->Monday rest-day finishers), also sync updated reps/weights to Workout_Plan
    if (targetWeek === currentWeekKey_(now) || targetRow === rows.length) {
      const planSheet = getAllowedSheet_(ss, ALLOWED_TABS.WORKOUT_PLAN);
      const planRows = planSheet ? planSheet.getDataRange().getValues() : [];
      exercises.forEach(function (ex) {
        let rowIdx = Number(ex.rowIndex) || 0;
        const exName = String(ex.exercise || '').trim();
        const newWeight = Number(ex.weightKg) || 0;
        const newReps = Number(ex.reps) || 0;
        if (planSheet && planRows.length >= 2) {
          const matchesHint = rowIdx >= 2 && rowIdx <= planRows.length &&
            String(planRows[rowIdx - 1][0] || '').trim().toUpperCase() === day &&
            (!exName || String(planRows[rowIdx - 1][2] || '').trim().toLowerCase() === exName.toLowerCase());
          if (!matchesHint && exName) {
            rowIdx = 0;
            for (let r = 1; r < planRows.length; r++) {
              if (String(planRows[r][0] || '').trim().toUpperCase() === day &&
                  String(planRows[r][2] || '').trim().toLowerCase() === exName.toLowerCase()) {
                rowIdx = r + 1;
                break;
              }
            }
          }
          if (rowIdx >= 2) {
            planSheet.getRange(rowIdx, 5).setValue(newReps);
            planSheet.getRange(rowIdx, 6).setValue(newWeight);
          }
        }
      });
    }
  }

  return readWorkoutState_(ss);
}

function setWorkoutWeekPattern_(ss, payload, now) {
  const props = PropertiesService.getScriptProperties();
  const weekKey = String((payload && payload.weekKey) || currentWeekKey_(now)).trim();
  const mode = String((payload && payload.pattern) || '').trim().toUpperCase();
  if (mode === 'ABA' || mode === 'BAB') {
    const map = readWeekPatterns_(props);
    map[weekKey] = mode;
    const keys = Object.keys(map).sort();
    while (keys.length > 12) {
      delete map[keys.shift()];
    }
    props.setProperty('WORKOUT_WEEK_PATTERNS', JSON.stringify(map));
  }
  return readWorkoutState_(ss);
}

function undoWorkoutSession_(ss, payload, now) {
  const logSheet = getAllowedSheet_(ss, ALLOWED_TABS.WORKOUT_LOG);
  if (!logSheet) return readWorkoutState_(ss);
  const targetWeek = String((payload && payload.weekKey) || currentWeekKey_(now)).trim();
  const rows = logSheet.getDataRange().getValues();
  const weekRowIndices = [];
  for (let i = 1; i < rows.length; i++) {
    const ts = rows[i][0];
    const dStr = String(rows[i][1] || '').trim().toUpperCase();
    if (!ts || (dStr !== 'A' && dStr !== 'B')) continue;
    const dt = isDate_(ts) ? ts : new Date(String(ts));
    if (isFinite(dt.getTime()) && currentWeekKey_(dt) === targetWeek) {
      weekRowIndices.push(i + 1);
    }
  }
  if (!weekRowIndices.length) return readWorkoutState_(ss);

  const slotIdx = (payload && typeof payload.slotIndex === 'number' && payload.slotIndex >= 0 && payload.slotIndex < weekRowIndices.length)
    ? payload.slotIndex
    : (weekRowIndices.length - 1);
  const targetRow = weekRowIndices[slotIdx];
  const removedTs = rows[targetRow - 1] ? rows[targetRow - 1][0] : '';
  const removedTsIso = isDate_(removedTs) ? removedTs.toISOString() : String(removedTs || '').trim();
  const removedDay = rows[targetRow - 1] ? String(rows[targetRow - 1][1] || '').trim().toUpperCase() : '';

  if (typeof logSheet.deleteRow === 'function') {
    logSheet.deleteRow(targetRow);
  } else {
    logSheet.getRange(targetRow, 1).setValue('');
    logSheet.getRange(targetRow, 2).setValue('');
  }

  // Clean up matching Workout_History rows logged at the same timestamp (prevents stale deltas after accidental syncs)
  const histSheet = getAllowedSheet_(ss, ALLOWED_TABS.WORKOUT_HISTORY);
  if (histSheet && removedTsIso) {
    const hRows = histSheet.getDataRange().getValues();
    for (let i = hRows.length - 1; i >= 1; i--) {
      const hTs = hRows[i][0];
      const hTsIso = isDate_(hTs) ? hTs.toISOString() : String(hTs || '').trim();
      const hDay = String(hRows[i][2] || '').trim().toUpperCase();
      if (hTsIso === removedTsIso && (!removedDay || hDay === removedDay)) {
        if (typeof histSheet.deleteRow === 'function') {
          histSheet.deleteRow(i + 1);
        } else {
          histSheet.getRange(i + 1, 1).setValue('');
          histSheet.getRange(i + 1, 4).setValue('');
        }
      }
    }
  }

  // Reconcile WORKOUT_LAST_DATE and weekly freeze/streak properties when undoing in the current week
  const props = PropertiesService.getScriptProperties();
  const remainingRows = logSheet.getDataRange().getValues();
  const tz = Session.getScriptTimeZone();
  let latestIso = '';
  let remainingInTargetWeek = 0;
  for (let i = 1; i < remainingRows.length; i++) {
    const ts = remainingRows[i][0];
    const dStr = String(remainingRows[i][1] || '').trim().toUpperCase();
    if (!ts || (dStr !== 'A' && dStr !== 'B')) continue;
    const dt = isDate_(ts) ? ts : new Date(String(ts));
    if (!isFinite(dt.getTime())) continue;
    const iso = Utilities.formatDate(dt, tz, 'yyyy-MM-dd');
    if (!latestIso || iso > latestIso) latestIso = iso;
    if (currentWeekKey_(dt) === targetWeek) remainingInTargetWeek++;
  }
  if (latestIso) props.setProperty('WORKOUT_LAST_DATE', latestIso);
  else props.deleteProperty('WORKOUT_LAST_DATE');

  if (targetWeek === currentWeekKey_(now)) {
    const awardWeek = props.getProperty('WORKOUT_FREEZE_AWARD_WEEK') || '';
    if (awardWeek === targetWeek) {
      const alreadyAwarded = Number(props.getProperty('WORKOUT_FREEZE_AWARD_COUNT')) || 0;
      const expectedAward = remainingInTargetWeek >= 4 ? 2 : (remainingInTargetWeek === 3 ? 1 : 0);
      if (alreadyAwarded > expectedAward) {
        const rawF = props.getProperty('WORKOUT_FREEZES');
        const curF = (rawF === null || rawF === '') ? 2 : Math.max(0, Math.min(3, Number(rawF) || 0));
        const nextF = Math.max(0, curF - (alreadyAwarded - expectedAward));
        props.setProperty('WORKOUT_FREEZES', String(nextF));
        props.setProperty('WORKOUT_FREEZE_AWARD_COUNT', String(expectedAward));
      }
    }
    if (remainingInTargetWeek < 2 && props.getProperty('WORKOUT_LAST_WEEK') === targetWeek) {
      const curStreak = Math.max(0, (Number(props.getProperty('WORKOUT_STREAK')) || 0) - 1);
      props.setProperty('WORKOUT_STREAK', String(curStreak));
      props.deleteProperty('WORKOUT_LAST_WEEK');
    }
  }
  return readWorkoutState_(ss);
}

function toBool_(val) {
  if (typeof val === 'boolean') return val;
  const s = String(val || '').trim().toLowerCase();
  return s === 'true' || s === '1' || s === 'yes';
}
