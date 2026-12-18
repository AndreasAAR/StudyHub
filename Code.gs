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
    const sprint = readSprintLessons_(ss);
    const habits = readStreakGoals_(ss);

    const activeArc = gemini.Active_Study_Arc || 'Book_Read_Arc';
    const progressPct = computeArcProgressPct_(activeArc, gemini, sprint);
    const notebookUrl = resolveNotebookUrl_(gemini.Pillar_Notebook_URLs, activeArc, sprint.currentLesson);
    const shortPrimers = readShortPrimers_(ss, gemini);
    const managedCourses = readManagedCourses_(ss);

    return jsonResponse_({
      ok: true,
      activeArc: activeArc,
      activeBookPipeline: gemini.Active_Book_Pipeline || '',
      progressPct: progressPct,
      visualRotationIndex: gemini.Visual_Rotation_Index || '[V-1/5]',
      currentLesson: sprint.currentLesson,
      quizQuestions: sprint.quizQuestions,
      missedBank: {
        count: sprint.missedBankCount,
        items: sprint.missedBankItems,
      },
      stickingPoints: {
        count: sprint.stickingPointCount,
        items: sprint.stickingPointItems,
      },
      notebookUrl: notebookUrl,
      mediaSlot: resolveMediaSlot_(gemini),
      mediaRecommendations: parseMediaList_(gemini.Study_Media_Recommendations || gemini.Cadence_O_Reilly_Media),
      managedCourses: managedCourses,
      shortPrimers: shortPrimers,
      newsDigest: parseNewsDigest_(gemini),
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

    const answers = Array.isArray(payload.answers) ? payload.answers : [];
    const audioDone = Boolean(payload.audio_done);
    const lessonCode = String(payload.lessonCode || '');
    const rowIndex = Number(payload.rowIndex) || 0;
    const scorePct = Number(payload.scorePct) || 0;
    const passed = scorePct >= PASS_THRESHOLD_PCT;

    // 1. Update Sprint_Lessons_Log (or Short_Primers) row & append MISSED_BANK: rows
    const logResult = payload.mode === 'primer'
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
        });

    // 2. Update Streak_Goals: (Study and optional Duolingo rows only)
    const habits = updateStreakGoals_(ss, {
      studyPassed: passed,
      duolingoDone: payload.duolingoDone,
      todayIso: todayIso,
    });

    const sprintAfter = readSprintLessons_(ss);

    return jsonResponse_({
      ok: true,
      passed: passed,
      scorePct: scorePct,
      missedAdded: logResult.missedAdded,
      missedBankCount: sprintAfter.missedBankCount,
      stickingPointCount: sprintAfter.stickingPointCount,
      habits: habits,
      savedAt: now.toISOString(),
    });
  } catch (err) {
    return jsonResponse_({
      ok: false,
      error: err && err.message ? err.message : String(err),
    });
  } finally {
    lock.releaseLock();
  }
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

function findCol_(headers, candidates) {
  const lower = headers.map(function (h) { return String(h || '').trim().toLowerCase(); });
  for (let c = 0; c < candidates.length; c++) {
    const target = candidates[c].toLowerCase();
    for (let i = 0; i < lower.length; i++) {
      if (lower[i] === target || lower[i].indexOf(target) !== -1) return i;
    }
  }
  return -1;
}

function readSprintLessons_(ss) {
  const sheet = getAllowedSheet_(ss, ALLOWED_TABS.SPRINT_LESSONS_LOG);
  if (!sheet) {
    return {
      currentLesson: null,
      quizQuestions: [],
      missedBankCount: 0,
      missedBankItems: [],
      stickingPointCount: 0,
      stickingPointItems: [],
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
      completedLessons: 0,
      totalLessons: 0,
    };
  }

  const headers = rows[0];
  const colCode = Math.max(0, findCol_(headers, ['lesson_code', 'code', 'lesson', 'id']));
  const colTitle = findCol_(headers, ['title', 'topic', 'chapter', 'lesson_title']);
  const colMaterial = findCol_(headers, ['study_material', 'study material', 'theory', 'guide', 'notes']);
  const colStatus = findCol_(headers, ['status', 'state']);
  const colAudio = findCol_(headers, ['audio_done', 'audio', 'listened']);
  const colQuiz = findCol_(headers, ['quiz_questions', 'quiz questions', 'questions']);
  const colAnswerKey = findCol_(headers, ['answer_key', 'answer keys', 'rubric', 'answers']);
  const colFeedback = findCol_(headers, ['last_attempt_feedback_and_next_review', 'feedback', 'next_review']);
  const colSticking = findCol_(headers, ['sticking_point', 'sticking point']);

  const missedBankItems = [];
  const stickingPointItems = [];
  let completedLessons = 0;
  let totalLessons = 0;
  let firstPendingLesson = null;
  let oldestStickingLesson = null;

  for (let i = 1; i < rows.length; i++) {
    const r = rows[i];
    const code = String(r[colCode] || '').trim();
    if (!code) continue;

    // Permanent MISSED_BANK: rows
    if (code.indexOf('MISSED_BANK:') === 0) {
      const statusVal = colStatus >= 0 ? String(r[colStatus] || '').trim().toLowerCase() : '';
      if (statusVal !== 'resolved' && statusVal !== 'passed') {
        missedBankItems.push({
          rowIndex: i + 1,
          code: code,
          prompt: colTitle >= 0 ? String(r[colTitle] || '') : code,
          feedback: colFeedback >= 0 ? String(r[colFeedback] || '') : '',
        });
      }
      continue;
    }

    totalLessons++;
    const statusStr = colStatus >= 0 ? String(r[colStatus] || '').trim().toLowerCase() : '';
    const isPassed = statusStr === 'passed' || statusStr === 'done' || statusStr === 'complete';
    if (isPassed) completedLessons++;

    const stickingTag = colSticking >= 0 ? String(r[colSticking] || '').trim() : '';
    const hasSticking = Boolean(stickingTag) && !isPassed;

    const lessonObj = {
      rowIndex: i + 1,
      code: code,
      title: colTitle >= 0 ? String(r[colTitle] || code) : code,
      studyMaterial: colMaterial >= 0 ? String(r[colMaterial] || '').trim() : '',
      status: colStatus >= 0 ? String(r[colStatus] || 'Pending') : 'Pending',
      audio_done: colAudio >= 0 ? toBool_(r[colAudio]) : false,
      sticking_point: stickingTag,
      feedback: colFeedback >= 0 ? String(r[colFeedback] || '') : '',
      isDayB: hasSticking,
      rawQuiz: colQuiz >= 0 ? String(r[colQuiz] || '') : '',
      rawAnswers: colAnswerKey >= 0 ? String(r[colAnswerKey] || '') : '',
    };

    if (hasSticking) {
      stickingPointItems.push({ code: code, title: lessonObj.title, tag: stickingTag });
      if (!oldestStickingLesson) oldestStickingLesson = lessonObj;
    }

    if (!isPassed && !firstPendingLesson) {
      firstPendingLesson = lessonObj;
    }
  }

  // Day A vs Day B alternation: if open STICKING_POINTs exist and Day B is active
  // (or >= 3 sticking points cap reached), prioritize oldest unfinished STICKING_POINT.
  const selected = (stickingPointItems.length >= 3 && oldestStickingLesson)
    ? oldestStickingLesson
    : (firstPendingLesson || oldestStickingLesson);

  let quizQuestions = [];
  if (selected) {
    quizQuestions = parseQuizQuestions_(selected.rawQuiz, selected.rawAnswers, selected.isDayB, selected.feedback);
    delete selected.rawQuiz;
    delete selected.rawAnswers;
  }

  return {
    currentLesson: selected,
    quizQuestions: quizQuestions,
    missedBankCount: missedBankItems.length,
    missedBankItems: missedBankItems.slice(0, 20),
    stickingPointCount: stickingPointItems.length,
    stickingPointItems: stickingPointItems.slice(0, 3),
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
  let missedAdded = 0;
  info.answers.forEach(function (a) {
    if (Number(a.score) < 1) {
      const row = new Array(headers.length).fill('');
      row[0] = 'MISSED_BANK:' + info.lessonCode + ':' + a.question_id;
      if (headers.length > 1) row[1] = a.prompt || '';
      if (colStatus >= 0) row[colStatus] = 'Open';
      if (colFeedback >= 0) row[colFeedback] = info.nowIso + ' | Selected: ' + JSON.stringify(a.selected_ids || []);
      sheet.appendRow(row);
      missedAdded++;
    }
  });

  return { missedAdded: missedAdded };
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

function readStreakGoals_(ss) {
  const sheet = getAllowedSheet_(ss, ALLOWED_TABS.STREAK_GOALS);
  if (!sheet) return { studyStreak: 0, duolingoStreak: 0, duolingoDoneToday: false };

  const rows = sheet.getDataRange().getValues();
  const out = { studyStreak: 0, duolingoStreak: 0, duolingoDoneToday: false };

  for (let i = 0; i < rows.length; i++) {
    const label = String(rows[i][0] || '').trim().toLowerCase();
    if (label === 'study') {
      out.studyStreak = Number(rows[i][1]) || 0;
    } else if (label === 'duolingo') {
      out.duolingoStreak = Number(rows[i][1]) || 0;
      out.duolingoDoneToday = toBool_(rows[i][2]);
    }
  }
  return out;
}

function updateStreakGoals_(ss, opts) {
  const sheet = getAllowedSheet_(ss, ALLOWED_TABS.STREAK_GOALS);
  if (!sheet) return { studyStreak: 0, duolingoStreak: 0, duolingoDoneToday: false };

  const rows = sheet.getDataRange().getValues();
  for (let i = 0; i < rows.length; i++) {
    const label = String(rows[i][0] || '').trim().toLowerCase();
    if (label === 'study' && opts.studyPassed) {
      const lastDate = String(rows[i][2] || '');
      if (lastDate !== opts.todayIso) {
        const next = (Number(rows[i][1]) || 0) + 1;
        sheet.getRange(i + 1, 2).setValue(next);
        sheet.getRange(i + 1, 3).setValue(opts.todayIso);
      }
    } else if (label === 'duolingo' && opts.duolingoDone !== undefined) {
      sheet.getRange(i + 1, 3).setValue(opts.duolingoDone ? 'TRUE' : 'FALSE');
    }
  }
  return readStreakGoals_(ss);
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
  if (!rawUrls) return fallback;
  const s = String(rawUrls).trim();
  if (s.indexOf('http') === 0) return s.split(/\s+/)[0];
  try {
    const map = JSON.parse(s);
    if (currentLesson && map[currentLesson.code]) return map[currentLesson.code];
    if (map[activeArc]) return map[activeArc];
  } catch (_) {}
  return fallback;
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

function toBool_(val) {
  if (typeof val === 'boolean') return val;
  const s = String(val || '').trim().toLowerCase();
  return s === 'true' || s === '1' || s === 'yes';
}
