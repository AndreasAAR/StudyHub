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
    const gemini = readGeminiStandardStudy_(ss);
    const activeArc = gemini.Active_Study_Arc || 'Book_Read_Arc';
    const sprint = readSprintLessons_(ss, activeArc);
    const habits = readStreakGoals_(ss);

    const progressPct = computeArcProgressPct_(activeArc, gemini, sprint);
    const notebookUrl = resolveNotebookUrl_(gemini.Pillar_Notebook_URLs, activeArc, sprint.currentLesson);
    const shortPrimers = readShortPrimers_(ss, gemini);
    const managedCourses = readManagedCourses_(ss);
    const workout = readWorkoutState_(ss);
    const newsItems = parseNewsDigest_(gemini);
    const combinedNews = newsItems.length > 0 ? newsItems : sprint.newsItems;

    return jsonResponse_({
      ok: true,
      activeArc: activeArc,
      activeBookPipeline: gemini.Active_Book_Pipeline || '',
      progressPct: progressPct,
      visualRotationIndex: gemini.Visual_Rotation_Index || '[V-1/5]',
      currentLesson: sprint.currentLesson,
      pendingLessons: sprint.pendingLessons,
      projectLessons: sprint.projectLessons,
      quizQuestions: sprint.quizQuestions,
      missedBank: {
        count: sprint.missedBankCount,
        items: sprint.missedBankItems,
        questions: sprint.missedBankQuestions,
      },
      stickingPoints: {
        count: sprint.stickingPointCount,
        items: sprint.stickingPointItems,
      },
      notebookUrl: notebookUrl,
      primerNotebookUrl: (shortPrimers.lesson && shortPrimers.lesson.notebookUrl) || resolveUrlByKey_(gemini.Primer_Notebook_URL || gemini.Pillar_Notebook_URLs, ['primer', 'primers', 'short_primers'], notebookUrl),
      newsNotebookUrl: resolveUrlByKey_(gemini.News_Notebook_URL || gemini.Pillar_Notebook_URLs, ['news', 'tech_news', 'news_pulse'], notebookUrl),
      mediaSlot: resolveMediaSlot_(gemini),
      mediaRecommendations: parseMediaList_(gemini.Study_Media_Recommendations || gemini.Cadence_O_Reilly_Media),
      managedCourses: managedCourses,
      shortPrimers: shortPrimers,
      workout: workout,
      newsDigest: combinedNews,
      habits: habits,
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

  if (payload.action === 'finish_workout') {
    const workout = logWorkoutSession_(ss, payload, now, todayIso);
    return { ok: true, workout: workout, savedAt: now.toISOString() };
  }

  if (payload.action === 'toggle_sick_pause') {
    const props = PropertiesService.getScriptProperties();
    if (payload.pause) {
      const until = new Date(now.getTime() + 14 * 24 * 60 * 60 * 1000);
      const untilIso = Utilities.formatDate(until, Session.getScriptTimeZone(), 'yyyy-MM-dd');
      props.setProperty('WORKOUT_PAUSED_UNTIL', untilIso);
    } else {
      props.setProperty('WORKOUT_PAUSED_UNTIL', '');
    }
    const workout = readWorkoutState_(ss);
    return { ok: true, workout: workout, savedAt: now.toISOString() };
  }

  const scorePct = Number(payload.scorePct) || 0;
  const passed = scorePct >= PASS_THRESHOLD_PCT;

  // 1. Update Sprint_Lessons_Log (or Short_Primers / MISSED_BANK drill)
  const logResult = payload.mode === 'missed_drill'
    ? resolveMissedBankItems_(ss, answers, now.toISOString())
    : (payload.mode === 'primer'
        ? writePrimerAttempt_(ss, {
            rowIndex: rowIndex,
            passed: passed,
            scorePct: scorePct,
            todayIso: todayIso,
          })
        : writeSprintAttempt_(ss, {
            lessonCode: lessonCode,
            rowIndex: rowIndex,
            audioDone: audioDone,
            answers: answers,
            scorePct: scorePct,
            passed: passed,
            isDayB: Boolean(payload.isDayB),
            todayIso: todayIso,
            nowIso: now.toISOString(),
          }));

  // 2. Update Streak_Goals: (Study and optional Duolingo rows only)
  const habits = updateStreakGoals_(ss, {
    studyPassed: passed,
    duolingoDone: payload.duolingoDone,
    todayIso: todayIso,
  });

  const sprintAfter = readSprintLessons_(ss);

  return {
    ok: true,
    passed: passed,
    scorePct: scorePct,
    missedAdded: logResult.missedAdded,
    missedBankCount: sprintAfter.missedBankCount,
    stickingPointCount: sprintAfter.stickingPointCount,
    habits: habits,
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

function readGeminiStandardStudy_(ss) {
  const sheet = getAllowedSheet_(ss, ALLOWED_TABS.GEMINI_UPDATED_DATA);
  if (!sheet) return {};
  const rows = sheet.getDataRange().getValues();
  const out = {};

  for (let i = 0; i < rows.length; i++) {
    const row = rows[i];
    const rowJoined = row.map(function (c) { return String(c || ''); }).join(' | ');
    if (rowJoined.indexOf('[Owner: Standard_Study]') === -1) continue;

    const key = String(row[0] || '').trim();
    const val = row[1] !== undefined ? row[1] : '';
    if (key) out[key] = val;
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
  const colTitle = findCol_(headers, ['title', 'topic', 'chapter', 'lesson_title']);
  const colMaterial = findCol_(headers, ['study_material', 'study material', 'theory', 'guide']);
  const colStatus = findCol_(headers, ['status', 'state']);
  const colAudio = findCol_(headers, ['audio_done', 'audio', 'listened']);
  const colQuiz = findCol_(headers, ['quiz_questions', 'quiz questions', 'questions']);
  const colAnswerKey = findCol_(headers, ['answer_key', 'answer keys', 'rubric', 'answers']);
  const colFeedback = findCol_(headers, ['last_attempt_feedback_and_next_review', 'feedback', 'next_review']);
  const colSticking = findCol_(headers, ['sticking_point', 'sticking point']);
  const colRemediationUrl = findCol_(headers, ['remediation_url', 'resource_url', 'external_resource']);
  const colNotebookUrl = findCol_(headers, ['notebooklm_url', 'notebook_url', 'notebooklm']);

  const missedBankItems = [];
  const missedBankQuestions = [];
  const allMissedQuestions = [];
  const stickingPointItems = [];
  const newsItems = [];
  const pendingLessons = [];
  const projectLessons = [];
  let completedLessons = 0;
  let totalLessons = 0;
  let firstPendingLesson = null;
  let arcMatchedPendingLesson = null;
  let oldestStickingLesson = null;
  const isBookArc = String(activeArc || '').toLowerCase().indexOf('book') !== -1;

  for (let i = 1; i < rows.length; i++) {
    const r = rows[i];
    const rawCode = String(r[colCode] || '').trim();
    if (!rawCode) continue;
    const rawTitle = colTitle >= 0 && !isDate_(r[colTitle]) ? String(r[colTitle] || '').trim() : '';
    const rawMaterialCell = colMaterial >= 0 ? r[colMaterial] : '';
    const rawMaterial = isDate_(rawMaterialCell) ? '' : String(rawMaterialCell || '').trim();

    // Permanent MISSED_BANK: rows
    if (rawCode.indexOf('MISSED_BANK:') === 0) {
      const statusVal = colStatus >= 0 ? String(r[colStatus] || '').trim().toLowerCase() : '';
      const rawQ = colQuiz >= 0 ? String(r[colQuiz] || '').trim() : '';
      let qObj = null;
      if (rawQ) {
        try { qObj = JSON.parse(rawQ); } catch (_) {}
      }
      if (!qObj || typeof qObj !== 'object') {
        qObj = {
          id: rawCode,
          type: 'open_ended',
          topic: 'Missed Bank',
          prompt: colTitle >= 0 ? String(r[colTitle] || rawCode) : rawCode,
          rubric: colFeedback >= 0 && r[colFeedback] ? String(r[colFeedback]) : 'Review your chapter notes.',
        };
      }
      qObj._missedRowIndex = i + 1;
      if (!qObj.resource_url && colRemediationUrl >= 0 && r[colRemediationUrl]) {
        qObj.resource_url = String(r[colRemediationUrl]).trim();
      }
      allMissedQuestions.push(qObj);

      if (statusVal !== 'resolved' && statusVal !== 'passed') {
        missedBankItems.push({
          rowIndex: i + 1,
          code: rawCode,
          prompt: colTitle >= 0 ? String(r[colTitle] || '') : rawCode,
          feedback: colFeedback >= 0 ? String(r[colFeedback] || '') : '',
        });
        if (missedBankQuestions.length < 5) {
          missedBankQuestions.push(qObj);
        }
      }
      continue;
    }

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
    const isPassed = statusStr === 'passed' || statusStr === 'done' || statusStr === 'complete';
    if (isPassed) completedLessons++;

    const stickingTag = colSticking >= 0 ? String(r[colSticking] || '').trim() : '';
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
      feedback: colFeedback >= 0 ? String(r[colFeedback] || '') : '',
      isDayB: hasSticking,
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
          quizQuestions: parseQuizQuestions_(lessonObj.rawQuiz, lessonObj.rawAnswers, false, lessonObj.feedback),
        });
      } else {
        pendingLessons.push({
          rowIndex: lessonObj.rowIndex,
          code: lessonObj.code,
          title: lessonObj.title,
          studyMaterial: lessonObj.studyMaterial,
          status: lessonObj.status,
          audio_done: lessonObj.audio_done,
          isDayB: lessonObj.isDayB,
          remediationUrl: lessonObj.remediationUrl,
          notebookUrl: lessonObj.notebookUrl,
          quizQuestions: parseQuizQuestions_(lessonObj.rawQuiz, lessonObj.rawAnswers, lessonObj.isDayB, lessonObj.feedback),
        });
      }
    }

    if (!isPassed && !firstPendingLesson && !/^\[(BP|TP)-D\.\d+\]/i.test(rawCode)) {
      firstPendingLesson = lessonObj;
    }
    if (!isPassed && isBookArc && !arcMatchedPendingLesson && /^\[B[-_]/i.test(rawCode)) {
      arcMatchedPendingLesson = lessonObj;
    }
  }

  // Day A vs Day B alternation: if open STICKING_POINTs exist and >= 3 cap reached,
  // prioritize oldest unfinished STICKING_POINT; otherwise prefer active-arc match.
  const selected = (stickingPointItems.length >= 3 && oldestStickingLesson)
    ? oldestStickingLesson
    : (arcMatchedPendingLesson || firstPendingLesson || oldestStickingLesson);

  let quizQuestions = [];
  if (selected) {
    quizQuestions = parseQuizQuestions_(selected.rawQuiz, selected.rawAnswers, selected.isDayB, selected.feedback);
    // Exam Gate mode ([B-Finisher] or [Px-Block.N]): merge ALL historical MISSED_BANK: questions
    if (/^\[(B-Finisher|P\d+-Block\.\d+)\]/i.test(selected.code)) {
      selected.isExamGate = true;
      const seenIds = {};
      quizQuestions.forEach(function (q) { seenIds[String(q.id)] = true; });
      allMissedQuestions.forEach(function (mq) {
        if (!seenIds[String(mq.id)]) {
          seenIds[String(mq.id)] = true;
          quizQuestions.push(mq);
        }
      });
    }
    delete selected.rawQuiz;
    delete selected.rawAnswers;
  }

  return {
    currentLesson: selected,
    quizQuestions: quizQuestions,
    missedBankCount: missedBankItems.length,
    missedBankItems: missedBankItems.slice(0, 20),
    missedBankQuestions: missedBankQuestions,
    stickingPointCount: stickingPointItems.length,
    stickingPointItems: stickingPointItems.slice(0, 3),
    newsItems: newsItems,
    pendingLessons: pendingLessons,
    projectLessons: projectLessons,
    completedLessons: completedLessons,
    totalLessons: totalLessons,
  };
}

function parseQuizQuestions_(rawQuiz, rawAnswers, isDayB, feedbackStr) {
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

  // Failed-only re-testing on Day B STICKING_POINT recaps
  if (isDayB && feedbackStr) {
    const failedIds = {};
    const matches = feedbackStr.match(/MISSED:([a-zA-Z0-9_-]+)/g) || [];
    matches.forEach(function (m) {
      failedIds[m.replace('MISSED:', '')] = true;
    });
    const failedKeys = Object.keys(failedIds);
    if (failedKeys.length > 0) {
      const filtered = questions.filter(function (q) { return Boolean(failedIds[String(q.id)]); });
      if (filtered.length > 0) questions = filtered;
    }
  }

  return questions;
}

function writeSprintAttempt_(ss, info) {
  const sheet = getAllowedSheet_(ss, ALLOWED_TABS.SPRINT_LESSONS_LOG);
  if (!sheet) return { missedAdded: 0 };

  const headers = sheet.getDataRange().getValues()[0];
  const colStatus = findCol_(headers, ['status', 'state']);
  const colMaterial = findCol_(headers, ['study_material', 'study material', 'theory', 'guide', 'notes']);
  const colAudio = findCol_(headers, ['audio_done', 'audio', 'listened']);
  const colFeedback = findCol_(headers, ['last_attempt_feedback_and_next_review', 'feedback', 'next_review']);
  const colSticking = findCol_(headers, ['sticking_point', 'sticking point']);
  const colRemediationUrl = findCol_(headers, ['remediation_url', 'resource_url', 'external_resource']);
  const colNotebookUrl = findCol_(headers, ['notebooklm_url', 'notebook_url', 'notebooklm']);

  const failedIds = info.answers
    .filter(function (a) { return Number(a.score) < 1; })
    .map(function (a) { return 'MISSED:' + a.question_id; });

  const feedbackSummary = [
    info.todayIso,
    'Score: ' + info.scorePct + '%',
    info.passed ? 'PASSED' : 'RETRY',
    failedIds.length ? failedIds.join(', ') : 'All correct',
  ].join(' | ');

  if (info.rowIndex >= 2) {
    if (colAudio >= 0) sheet.getRange(info.rowIndex, colAudio + 1).setValue(info.audioDone ? 'TRUE' : 'FALSE');
    if (colStatus >= 0) sheet.getRange(info.rowIndex, colStatus + 1).setValue(info.passed ? 'Passed' : 'STICKING_POINT');
    if (colFeedback >= 0) sheet.getRange(info.rowIndex, colFeedback + 1).setValue(feedbackSummary);
    if (colSticking >= 0 && info.passed) sheet.getRange(info.rowIndex, colSticking + 1).setValue('');
    if (colMaterial >= 0 && info.passed) sheet.getRange(info.rowIndex, colMaterial + 1).setValue('');
  }

  // Append permanent MISSED_BANK: rows for any item scoring < 1.0
  const colQuiz = findCol_(headers, ['quiz_questions', 'quiz questions', 'questions']);
  let missedAdded = 0;
  info.answers.forEach(function (a) {
    if (Number(a.score) < 1) {
      const row = new Array(headers.length).fill('');
      row[0] = 'MISSED_BANK:' + info.lessonCode + ':' + a.question_id;
      if (headers.length > 1) row[1] = a.prompt || '';
      if (colStatus >= 0) row[colStatus] = 'Open';
      if (colQuiz >= 0 && a.question) row[colQuiz] = JSON.stringify(a.question);
      if (colFeedback >= 0) row[colFeedback] = info.nowIso + ' | Selected: ' + JSON.stringify(a.selected_ids || []);
      sheet.appendRow(row);
      missedAdded++;
    }
  });

  return { missedAdded: missedAdded };
}

function resolveMissedBankItems_(ss, answers, nowIso) {
  const sheet = getAllowedSheet_(ss, ALLOWED_TABS.SPRINT_LESSONS_LOG);
  if (!sheet) return { missedAdded: 0, resolvedCount: 0 };
  const headers = sheet.getDataRange().getValues()[0];
  const colStatus = findCol_(headers, ['status', 'state']);
  const colFeedback = findCol_(headers, ['last_attempt_feedback_and_next_review', 'feedback', 'next_review']);

  let resolvedCount = 0;
  answers.forEach(function (a) {
    const rowIdx = Number(a.missedRowIndex) || 0;
    if (rowIdx >= 2 && Number(a.score) >= 1) {
      if (colStatus >= 0) sheet.getRange(rowIdx, colStatus + 1).setValue('Resolved');
      if (colFeedback >= 0) sheet.getRange(rowIdx, colFeedback + 1).setValue(nowIso + ' | Resolved in Drill');
      resolvedCount++;
    }
  });
  return { missedAdded: 0, resolvedCount: resolvedCount };
}

function writePrimerAttempt_(ss, info) {
  const sheet = getAllowedSheet_(ss, ALLOWED_TABS.SHORT_PRIMERS);
  if (!sheet || info.rowIndex < 2) return { missedAdded: 0 };
  const headers = sheet.getDataRange().getValues()[0];
  const colStatus = findCol_(headers, ['status', 'state']);
  const colMaterial = findCol_(headers, ['study_material', 'study material', 'theory', 'guide']);
  const colFeedback = findCol_(headers, ['last_attempt_feedback_and_next_review', 'feedback', 'next_review']);

  if (colStatus >= 0) sheet.getRange(info.rowIndex, colStatus + 1).setValue(info.passed ? 'Passed' : 'RETRY');
  if (colMaterial >= 0 && info.passed) sheet.getRange(info.rowIndex, colMaterial + 1).setValue('');
  if (colFeedback >= 0) {
    sheet.getRange(info.rowIndex, colFeedback + 1).setValue(
      info.todayIso + ' | Score: ' + info.scorePct + '% | ' + (info.passed ? 'PASSED' : 'RETRY')
    );
  }
  return { missedAdded: 0 };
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
  return Utilities.formatDate(dateObj || new Date(), Session.getScriptTimeZone(), "yyyy-'W'ww");
}

function readStreakGoals_(ss) {
  const sheet = getAllowedSheet_(ss, ALLOWED_TABS.STREAK_GOALS);
  const now = new Date();
  const todayIso = Utilities.formatDate(now, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  const weekKey = currentWeekKey_(now);
  const khanWeekSaved = PropertiesService.getScriptProperties().getProperty('KHAN_WEEK_DONE') || '';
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
  };
  if (!sheet) return out;

  const rows = sheet.getDataRange().getValues();
  for (let i = 0; i < rows.length; i++) {
    const label = String(rows[i][0] || '').trim().toLowerCase();
    if (label === 'study') {
      out.studyStreak = parseStreakNum_(rows[i]);
      const lastCell = rows[i][2];
      const lastStr = isDate_(lastCell)
        ? Utilities.formatDate(lastCell, Session.getScriptTimeZone(), 'yyyy-MM-dd')
        : String(lastCell || '').trim().slice(0, 10);
      out.studyDoneToday = (lastStr === todayIso);
    } else if (label === 'duolingo') {
      out.duolingoStreak = parseStreakNum_(rows[i]);
      out.duolingoDoneToday = toBool_(rows[i][2]);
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

  const rows = sheet.getDataRange().getValues();
  for (let i = 0; i < rows.length; i++) {
    const label = String(rows[i][0] || '').trim().toLowerCase();
    if (label === 'study' && opts.studyPassed) {
      const lastCell = rows[i][2];
      const lastIso = isDate_(lastCell)
        ? Utilities.formatDate(lastCell, Session.getScriptTimeZone(), 'yyyy-MM-dd')
        : String(lastCell || '').trim().slice(0, 10);

      if (lastIso !== opts.todayIso) {
        const current = parseStreakNum_(rows[i]);
        const gap = daysBetweenIso_(lastIso, opts.todayIso);
        let freezes = getFreezes_();
        let next = 1;

        if (gap <= 1 || !lastIso) {
          next = current + 1;
          if (next > 0 && next % 7 === 0 && freezes < 3) {
            freezes = setFreezes_(freezes + 1);
          }
        } else if (gap === 2 && freezes > 0) {
          // Missed 1 day: consume 1 freeze to save and advance the streak
          freezes = setFreezes_(freezes - 1);
          next = current + 1;
        }
        sheet.getRange(i + 1, 2).setValue(next);
        sheet.getRange(i + 1, 3).setValue(opts.todayIso);
      }
    } else if (label === 'duolingo' && opts.duolingoDone !== undefined) {
      sheet.getRange(i + 1, 3).setValue(opts.duolingoDone ? 'TRUE' : 'FALSE');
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

function computeArcProgressPct_(activeArc, gemini, sprint) {
  if (sprint.totalLessons > 0) {
    return Math.min(100, Math.round((sprint.completedLessons / sprint.totalLessons) * 100));
  }
  const raw = String(gemini.Pillar_Theory_Progress || '');
  const m = raw.match(/(\d+)\s*%/);
  return m ? Number(m[1]) : 0;
}

function resolveNotebookUrl_(rawUrls, activeArc, currentLesson) {
  const fallback = 'https://notebooklm.google.com/';
  if (currentLesson && currentLesson.notebookUrl && currentLesson.notebookUrl.indexOf('http') === 0) {
    return currentLesson.notebookUrl;
  }
  if (!rawUrls) return fallback;
  const s = String(rawUrls).trim();
  if (s.indexOf('http') === 0) return s.split(/\s+/)[0];

  const code = currentLesson && currentLesson.code ? String(currentLesson.code) : '';
  const prefixMatch = code.match(/^\[([A-Za-z0-9]+)/);
  const prefix = prefixMatch ? prefixMatch[1] : '';

  try {
    const map = JSON.parse(s);
    if (code && map[code]) return map[code];
    if (prefix && map[prefix]) return map[prefix];
    if (activeArc && map[activeArc]) return map[activeArc];
    if (/book/i.test(String(activeArc || '')) && (map.Book || map.book)) return map.Book || map.book;
    const keys = Object.keys(map);
    for (let i = 0; i < keys.length; i++) {
      if (String(map[keys[i]] || '').indexOf('http') === 0) return map[keys[i]];
    }
  } catch (_) {
    // Plain-text fallback: e.g. "P1: https://notebooklm.google.com/... | Book: https://..."
    const segments = s.split(/[\r\n|;]+/);
    const needles = [code, prefix, activeArc, /book/i.test(String(activeArc || '')) ? 'book' : ''].filter(Boolean);
    for (let n = 0; n < needles.length; n++) {
      const needle = needles[n].toLowerCase();
      for (let i = 0; i < segments.length; i++) {
        if (segments[i].toLowerCase().indexOf(needle) !== -1) {
          const urlM = segments[i].match(/https?:\/\/[^\s,;"']+/);
          if (urlM) return urlM[0];
        }
      }
    }
    const anyUrl = s.match(/https?:\/\/[^\s,;"']+/);
    if (anyUrl) return anyUrl[0];
  }
  return fallback;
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
  return cadence || '[M-1/3]';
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

  const headers = rows[0];
  const colCourse = Math.max(0, findCol_(headers, ['course', 'title', 'name']));
  const colProvider = findCol_(headers, ['provider', 'platform', 'source']);
  const colChunk = findCol_(headers, ['next_chunk', 'chunk', 'module', 'lesson']);
  const colUrl = findCol_(headers, ['url', 'link']);
  const colStatus = findCol_(headers, ['status', 'state']);

  const out = [];
  for (let i = 1; i < rows.length; i++) {
    const r = rows[i];
    const course = String(r[colCourse] || '').trim();
    if (!course) continue;

    const status = colStatus >= 0 ? String(r[colStatus] || '').trim() : '';
    const statusLower = status.toLowerCase();
    if (statusLower === 'done' || statusLower === 'completed' || statusLower === 'passed') continue;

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
  version: '2026-12-21',
  tabs: {
    Sprint_Lessons_Log: 'Lesson_Code ([B-Ch.N], [B-Ext.1], [B-Finisher], [BP-D.N], [P1-D.N], [TP-D.N]), Title, Study_Material (1500-2500w Markdown), Status (Pending|Passed|STICKING_POINT), Audio_Done, Quiz_Questions (5-10 JSON: single_select, multi_select, open_ended with rubric), Remediation_URL',
    Short_Primers: 'Primer_Code ([Primer-N]), Title, Summary, Study_Material (Markdown+Mermaid, zero internal/work project specifics), Status, Quiz_Questions (5-10 JSON)',
    Gemini_Updated_Data: '[Owner: Standard_Study] keys: Study_Media_Recommendations, Primer_Media_Recommendations (instructional/whiteboard tech videos only, NO founder-hype podcasts), Tech_News_Digest (JSON array), Primer_Notebook_URL, News_Notebook_URL',
    Tech_Curriculum_Tracker: 'Course, Provider, Next_Chunk ([DLAI-x.y]), URL, Status (In Progress|Ongoing|Completed)',
  },
  rules: [
    'Never put paragraphs in Lesson_Code; keep Lesson_Code short.',
    'Quiz_Questions must always be a valid JSON array of 5 or 10 items (never plain-text numbered lists). Prefer scenario / "debug this" questions over definition trivia.',
    'Delayed recall: Keep today\'s new Study_Material on the new row while keeping the previous session\'s lesson Pending for today\'s quiz.',
    'Contrastive Day B: On STICKING_POINT recaps, explicitly contrast confused concepts using > ⚠️ **Pitfall:** callouts.',
    'Chunked visuals: Place 2-3 small, focused ```mermaid diagrams (3-7 nodes each) directly inside the sections they explain, rather than one large graph.',
    'Synthesis: End Study_Material with 1 concise integration ```mermaid diagram (when modules connect) OR a decision-tree ```mermaid flowchart / comparison table (when contrasting alternatives).',
    'Pedagogic clarity: Teach from first principles with a distinct theme/analogy, define acronyms on first use, and use > callouts + comparison tables only where they genuinely clarify.',
    'NotebookLM URLs: Write active notebook URLs into Pillar_Notebook_URLs, Primer_Notebook_URL, and News_Notebook_URL in Gemini_Updated_Data (or NotebookLM_URL per row).',
    'Start NotebookLM source docs with "# TITLE: [<Lesson_Code>] Weak Spots — <Topic>".',
    'For [B-Finisher] / [Px-Block.N], focus Study_Material on all historical MISSED_BANK: items.',
  ],
};

function setupStudyHubTabs() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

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

function readWorkoutState_(ss) {
  const props = PropertiesService.getScriptProperties();
  const tz = Session.getScriptTimeZone();
  const now = new Date();
  const todayIso = Utilities.formatDate(now, tz, 'yyyy-MM-dd');
  const thisWeek = currentWeekKey_(now);

  const pausedUntil = props.getProperty('WORKOUT_PAUSED_UNTIL') || '';
  const isPaused = Boolean(pausedUntil && pausedUntil >= todayIso);
  const streak = Number(props.getProperty('WORKOUT_STREAK')) || 0;
  const rawFreezes = props.getProperty('WORKOUT_FREEZES');
  const freezes = (rawFreezes === null || rawFreezes === '') ? 2 : Math.max(0, Math.min(3, Number(rawFreezes) || 0));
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
          if (!lastDate || dtIso > lastDate) lastDate = dtIso;
          if (currentWeekKey_(dt) === thisWeek) {
            sessionsThisWeek++;
            if (dStr === 'A' || dStr === 'B') {
              weekSessions.push(dStr);
              weekSessionDates.push(dtIso);
            }
          }
        }
      }
    }
  }

  const lastDeltaByExercise = {};
  const histSheet = getAllowedSheet_(ss, ALLOWED_TABS.WORKOUT_HISTORY);
  if (histSheet) {
    const hRows = histSheet.getDataRange().getValues();
    for (let i = 1; i < hRows.length; i++) {
      const exName = String(hRows[i][3] || '').trim();
      if (exName) {
        lastDeltaByExercise[exName] = {
          lastWeightKg: Number(hRows[i][6]) || 0,
          lastReps: Number(hRows[i][5]) || 0,
          deltaKg: Number(hRows[i][7]) || 0,
        };
      }
    }
  }

  [exercisesA, exercisesB].forEach(function (list) {
    list.forEach(function (item) {
      const hist = lastDeltaByExercise[item.exercise];
      if (hist) {
        item.lastDeltaKg = hist.deltaKg;
        item.lastLoggedWeightKg = hist.lastWeightKg;
      }
    });
  });

  const weekNumMatch = thisWeek.match(/W(\d+)$/);
  const weekNum = weekNumMatch ? Number(weekNumMatch[1]) : 1;
  const isOddWeek = (weekNum % 2) === 1;
  const weekPattern = isOddWeek ? ['A', 'B', 'A'] : ['B', 'A', 'B'];
  const autoNextDay = weekPattern[Math.min(sessionsThisWeek, 2)];

  return {
    nextDay: autoNextDay,
    weekPattern: weekPattern,
    isOddWeek: isOddWeek,
    lastDay: lastDay,
    lastDate: lastDate,
    sessionsThisWeek: sessionsThisWeek,
    weekSessions: weekSessions,
    weekSessionDates: weekSessionDates,
    weeklyGoal: 3,
    streakFloor: 2,
    streak: streak,
    freezes: freezes,
    maxFreezes: 3,
    pausedUntil: pausedUntil,
    isPaused: isPaused,
    formChecks: formChecks,
    exercisesA: exercisesA,
    exercisesB: exercisesB,
  };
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
  const combinedNotes = formFilmedEx
    ? (baseNotes ? (baseNotes + ' | Form filmed: ' + formFilmedEx) : ('Form filmed: ' + formFilmedEx))
    : baseNotes;

  const logSheet = getAllowedSheet_(ss, ALLOWED_TABS.WORKOUT_LOG);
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
  const histSheet = getAllowedSheet_(ss, ALLOWED_TABS.WORKOUT_HISTORY);
  if (histSheet) {
    const hRows = histSheet.getDataRange().getValues();
    for (let i = 1; i < hRows.length; i++) {
      const exName = String(hRows[i][3] || '').trim();
      if (exName) prevWeightByEx[exName] = Number(hRows[i][6]) || 0;
    }
  }

  const weekKey = currentWeekKey_(now);
  const planSheet = getAllowedSheet_(ss, ALLOWED_TABS.WORKOUT_PLAN);
  exercises.forEach(function (ex) {
    const rowIdx = Number(ex.rowIndex) || 0;
    const newWeight = Number(ex.weightKg) || 0;
    const newReps = Number(ex.reps) || 0;
    if (planSheet && rowIdx >= 2) {
      planSheet.getRange(rowIdx, 5).setValue(newReps);
      planSheet.getRange(rowIdx, 6).setValue(newWeight);
    }
    if (histSheet && ex.exercise) {
      const prevW = prevWeightByEx[ex.exercise] !== undefined ? prevWeightByEx[ex.exercise] : newWeight;
      const delta = Math.round((newWeight - prevW) * 100) / 100;
      const setsDone = Array.isArray(ex.setChecks)
        ? ex.setChecks.filter(Boolean).length
        : (ex.done ? (Number(ex.sets) || 3) : 0);
      histSheet.appendRow([now.toISOString(), weekKey, day, ex.exercise, setsDone, newReps, newWeight, delta]);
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
  props.setProperty('WORKOUT_LAST_DATE', todayIso);
  props.setProperty('WORKOUT_PAUSED_UNTIL', '');
  return readWorkoutState_(ss);
}

function toBool_(val) {
  if (typeof val === 'boolean') return val;
  const s = String(val || '').trim().toLowerCase();
  return s === 'true' || s === '1' || s === 'yes';
}
