const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');

const CODE_GS_PATH = path.resolve(__dirname, '..', 'Code.gs');

function createMockSheet(initialRows) {
  const rows = initialRows.map((r) => r.slice());
  return {
    _rows: rows,
    getDataRange() {
      return {
        getValues() {
          return rows.map((r) => r.slice());
        },
      };
    },
    getRange(row1Based, col1Based) {
      return {
        setValue(val) {
          while (rows.length < row1Based) rows.push([]);
          while (rows[row1Based - 1].length < col1Based) rows[row1Based - 1].push('');
          rows[row1Based - 1][col1Based - 1] = val;
        },
      };
    },
    appendRow(newRow) {
      rows.push(newRow.slice());
    },
    deleteRow(row1Based) {
      if (row1Based >= 1 && row1Based <= rows.length) {
        rows.splice(row1Based - 1, 1);
      }
    },
  };
}

function loadCodeGs(sheetsMap, scriptProps = { STUDYHUB_TOKEN: 'secret-test-token' }) {
  const src = fs.readFileSync(CODE_GS_PATH, 'utf8');
  const mockSpreadsheet = {
    getSheetByName(name) {
      return Object.prototype.hasOwnProperty.call(sheetsMap, name) ? sheetsMap[name] : null;
    },
  };

  const sandbox = {
    PropertiesService: {
      getScriptProperties() {
        return {
          getProperty(key) {
            return Object.prototype.hasOwnProperty.call(scriptProps, key) ? scriptProps[key] : null;
          },
          setProperty(key, val) {
            scriptProps[key] = String(val);
          },
          deleteProperty(key) {
            delete scriptProps[key];
          },
        };
      },
    },
    SpreadsheetApp: {
      getActiveSpreadsheet() {
        return mockSpreadsheet;
      },
    },
    LockService: {
      getScriptLock() {
        return {
          waitLock() {},
          releaseLock() {},
        };
      },
    },
    ContentService: {
      MimeType: { JSON: 'JSON' },
      createTextOutput(text) {
        return {
          _text: text,
          setMimeType() {
            return this;
          },
          getContent() {
            return text;
          },
        };
      },
    },
    Utilities: {
      formatDate(_d, _tz, fmt) {
        return fmt && fmt.indexOf('W') !== -1 ? '2026-W51' : '2026-12-17';
      },
      base64Decode(str) {
        return Buffer.from(String(str || ''), 'base64');
      },
      newBlob(bytes, mime, name) {
        return { bytes, mime, name };
      },
    },
    DriveApp: (() => {
      const folders = {};
      let fileSeq = 0;
      return {
        Access: { ANYONE_WITH_LINK: 'ANYONE_WITH_LINK' },
        Permission: { VIEW: 'VIEW' },
        getFoldersByName(name) {
          const arr = folders[name] ? [folders[name]] : [];
          let i = 0;
          return { hasNext: () => i < arr.length, next: () => arr[i++] };
        },
        createFolder(name) {
          const files = [];
          const folder = {
            _files: files,
            createFile(blob) {
              fileSeq++;
              const f = {
                _url: 'https://drive.google.com/file/d/audio_' + fileSeq + '/view',
                _name: blob.name,
                _created: new Date(),
                _trashed: false,
                setSharing() {},
                getUrl() { return f._url; },
                getName() { return f._name; },
                getDateCreated() { return f._created; },
                setTrashed(v) { f._trashed = Boolean(v); },
              };
              files.push(f);
              return f;
            },
            getFilesByName(targetName) {
              const matched = files.filter((x) => x._name === targetName && !x._trashed);
              let i = 0;
              return { hasNext: () => i < matched.length, next: () => matched[i++] };
            },
            getFiles() {
              let i = 0;
              return { hasNext: () => i < files.length, next: () => files[i++] };
            },
          };
          folders[name] = folder;
          return folder;
        },
      };
    })(),
    Session: {
      getScriptTimeZone() {
        return 'Europe/Stockholm';
      },
    },
    DocumentApp: (() => {
      const docs = {};
      let seq = 0;
      function makeDoc(id, title) {
        const state = { id, title, text: '', url: 'https://docs.google.com/document/d/' + id + '/edit' };
        docs[id] = state;
        return {
          getId: () => state.id,
          getUrl: () => state.url,
          getBody: () => ({
            clear() { state.text = ''; },
            setText(t) { state.text = String(t || ''); },
          }),
          saveAndClose() {},
          _state: state,
        };
      }
      return {
        _docs: docs,
        create(title) {
          seq += 1;
          return makeDoc('doc_' + seq, title);
        },
        openById(id) {
          if (!docs[id]) throw new Error('Not found');
          return makeDoc(id, docs[id].title);
        },
      };
    })(),
  };

  vm.createContext(sandbox);
  vm.runInContext(src, sandbox, { filename: 'Code.gs' });
  return sandbox;
}

function defaultSheets() {
  return {
    Gemini_Updated_Data: createMockSheet([
      ['Key', 'Value', 'Owner'],
      ['Active_Study_Arc', 'Book_Read_Arc', '[Owner: Standard_Study]'],
      ['Active_Book_Pipeline', 'AI Engineering (Chip Huyen)', '[Owner: Standard_Study]'],
      ['Pillar_Notebook_URLs', 'https://notebooklm.google.com/notebook/abc', '[Owner: Standard_Study]'],
      ['Cadence_O_Reilly_Media', '[M-2/3]', '[Owner: Standard_Study]'],
      ['Secret_Other_Key', 'should-be-ignored', '[Owner: Other]'],
    ]),
    Sprint_Lessons_Log: createMockSheet([
      ['Lesson_Code', 'Title', 'Status', 'Audio_Done', 'Quiz_Questions', 'Answer_Key', 'Last_Attempt_Feedback_And_Next_Review', 'STICKING_POINT'],
      [
        '[B-Ch.1]',
        'Intro to Foundation Models',
        'Passed',
        'TRUE',
        '[]',
        '',
        '2026-12-16 | Score: 100% | PASSED',
        '',
      ],
      [
        '[B-Ch.2]',
        'Understanding Training Data',
        'STICKING_POINT',
        'FALSE',
        JSON.stringify([
          { id: 'q1', type: 'single_select', prompt: 'Q1?', options: [{ id: 'a', text: 'A' }, { id: 'b', text: 'B' }], correct_ids: ['a'] },
          { id: 'q2', type: 'multi_select', prompt: 'Q2?', options: [{ id: 'a', text: 'A' }, { id: 'b', text: 'B' }], correct_ids: ['a', 'b'] },
        ]),
        '',
        '2026-12-16 | Score: 50% | RETRY | MISSED:q2',
        'Data Curation',
      ],
      [
        'MISSED_BANK:[B-Ch.2]:q2',
        'Q2?',
        'Open',
        '',
        '',
        '',
        '2026-12-16T10:00:00Z | Selected: ["a"]',
        '',
      ],
    ]),
    'Streak_Goals:': createMockSheet([
      ['Habit', 'Streak', 'Last_Date'],
      ['Study', 4, '2026-12-16'],
      ['Duolingo', 12, 'FALSE'],
      ['Workout', 99, '2026-12-17'],
    ]),
    Private_Work_Tab: createMockSheet([['Secret', 'WorkData']]),
    No_Gemini_Thoughts: createMockSheet([['Private']]),
  };
}

test('doGet and doPost fail closed when token is missing or invalid', () => {
  const sheets = defaultSheets();

  const noCfgCtx = loadCodeGs(sheets, {});
  const noCfgRes = JSON.parse(noCfgCtx.doGet({ parameter: { token: 'anything' } }).getContent());
  assert.equal(noCfgRes.ok, false);
  assert.match(noCfgRes.error, /not configured/);

  const ctx = loadCodeGs(sheets, { STUDYHUB_TOKEN: 'my-secret' });
  const unauthGet = JSON.parse(ctx.doGet({ parameter: { token: 'wrong' } }).getContent());
  assert.equal(unauthGet.ok, false);
  assert.equal(unauthGet.error, 'Unauthorized');

  const unauthPost = JSON.parse(
    ctx.doPost({ postData: { contents: JSON.stringify({ token: 'wrong' }) } }).getContent()
  );
  assert.equal(unauthPost.ok, false);
  assert.equal(unauthPost.error, 'Unauthorized');
});

test('getAllowedSheet_ blocks all non-whitelisted tabs', () => {
  const sheets = defaultSheets();
  const ctx = loadCodeGs(sheets);

  const nonAllowed = [
    'No_Gemini_Thoughts',
    '_Human_Workout_Routine',
    'Weight_Tracker',
    'Motivator_Cache',
    'Private_Work_Tab',
    'Unlisted_Tab',
  ];

  for (const tab of nonAllowed) {
    assert.throws(
      () => ctx.getAllowedSheet_(ctx.SpreadsheetApp.getActiveSpreadsheet(), tab),
      /Access denied/
    );
  }
});

test('doGet returns Standard_Study data, full chapter quiz (no 1-question remnant), and Study/Duolingo habits only', () => {
  const sheets = defaultSheets();
  const ctx = loadCodeGs(sheets);

  const res = JSON.parse(ctx.doGet({ parameter: { token: 'secret-test-token' } }).getContent());
  assert.equal(res.ok, true);
  assert.equal(res.activeArc, 'Book_Read_Arc');
  assert.equal(res.activeBookPipeline, 'AI Engineering (Chip Huyen)');
  assert.equal(res.notebookUrl, 'https://notebooklm.google.com/notebook/abc');
  assert.equal(res.mediaSlot, '[M-2/3]');
  assert.equal(res.missedBank.count, 1);
  assert.equal(res.missedBank.examQueueCount, 0);
  assert.equal(res.currentLesson.code, '[B-Ch.2]');
  assert.equal(res.currentLesson.isDayB, false);

  // Never filters a chapter down to a single-question remnant quiz
  assert.equal(res.quizQuestions.length, 2);
  assert.equal(res.quizQuestions[0].id, 'q1');
  assert.equal(res.quizQuestions[1].id, 'q2');

  // Habits should only expose Study & Duolingo (with level & freeze metadata)
  assert.deepEqual(res.habits, {
    studyStreak: 4,
    studyDoneToday: false,
    freezes: 2,
    maxFreezes: 3,
    level: 1,
    levelTitle: 'Explorer',
    nextLevelAt: 7,
    duolingoStreak: 12,
    duolingoDoneToday: false,
    khanDoneThisWeek: false,
    certDoneThisWeek: false,
  });
});

test('doPost completes chapter/session in 1 pass, interleaves misses into later quizzes, and moves failed recaps to Exam_Queue', () => {
  const sheets = defaultSheets();
  // Add [B-Ch.3] right after [B-Ch.2] to verify immediate forward advancement + intermittent recap interleaving
  sheets.Sprint_Lessons_Log._rows.splice(3, 0, [
    '[B-Ch.3]',
    'Evaluation Methodology',
    'Pending',
    'FALSE',
    JSON.stringify([
      { id: 'q1', type: 'single_select', prompt: 'Ch3 Q1?', options: [{ id: 'a', text: 'A' }], correct_ids: ['a'] },
    ]),
    '',
    '',
    '',
  ]);
  const ctx = loadCodeGs(sheets);

  // 1. Finish [B-Ch.2] with 50% (q1 right, q3 missed): section STILL completes ('Done'), streak increments, advances to [B-Ch.3]!
  const ch2Res = JSON.parse(
    ctx.doPost({
      postData: {
        contents: JSON.stringify({
          token: 'secret-test-token',
          lessonCode: '[B-Ch.2]',
          rowIndex: 3,
          audio_done: true,
          scorePct: 50,
          answers: [
            { question_id: 'q1', prompt: 'Q1?', selected_ids: ['a'], score: 1 },
            { question_id: 'q3', prompt: 'New Miss Q3?', selected_ids: ['b'], score: 0, question: { id: 'q3', type: 'single_select', prompt: 'New Miss Q3?', options: [{ id: 'a', text: 'A' }], correct_ids: ['a'] } },
          ],
        }),
      },
    }).getContent()
  );

  assert.equal(ch2Res.ok, true);
  assert.equal(ch2Res.completed, true);
  assert.equal(ch2Res.missedAdded, 1);
  assert.equal(ch2Res.habits.studyStreak, 5);
  assert.equal(sheets.Sprint_Lessons_Log._rows[2][2], 'Done'); // [B-Ch.2] is Done, not stuck!
  assert.equal(ch2Res.studySnapshot.currentLesson.code, '[B-Ch.3]'); // immediately advanced!

  // 2. [B-Ch.3] automatically interleaves up to 2 Open MISSED_BANK questions from [B-Ch.2] for intermittent repetition
  const ch3Qs = ch2Res.studySnapshot.quizQuestions;
  assert.equal(ch3Qs.length, 3); // 1 Ch.3 question + 2 interleaved recaps from [B-Ch.2]
  const recaps = ch3Qs.filter((q) => q._isInterleavedRecap);
  assert.equal(recaps.length, 2);
  assert.equal(recaps[0]._recapSourceCode, '[B-Ch.2]');

  // 3. Finish [B-Ch.3]: pass recap #1 (-> Resolved) and fail recap #2 (-> Exam_Queue for End-of-Arc Exam)
  const ch3Res = JSON.parse(
    ctx.doPost({
      postData: {
        contents: JSON.stringify({
          token: 'secret-test-token',
          lessonCode: '[B-Ch.3]',
          rowIndex: 4,
          audio_done: true,
          scorePct: 67,
          answers: [
            { question_id: 'q1', prompt: 'Ch3 Q1?', score: 1 },
            { question_id: recaps[0].id, missedRowIndex: recaps[0]._missedRowIndex, isRecap: true, prompt: recaps[0].prompt, score: 1 },
            { question_id: recaps[1].id, missedRowIndex: recaps[1]._missedRowIndex, isRecap: true, prompt: recaps[1].prompt, score: 0 },
          ],
        }),
      },
    }).getContent()
  );

  assert.equal(ch3Res.ok, true);
  assert.equal(ch3Res.completed, true);
  assert.equal(ch3Res.resolvedCount, 1);
  assert.equal(ch3Res.examQueued, 1);
  assert.equal(ch3Res.missedBankCount, 0);
  assert.equal(ch3Res.examQueueCount, 1);
  assert.equal(sheets.Sprint_Lessons_Log._rows[3][2], 'Done');
});

test('material-only sections (0 quiz questions) and Short Primers complete in 1 pass and queue primer misses', () => {
  const sheets = defaultSheets();
  sheets.Sprint_Lessons_Log._rows.push(['[B-Ch.5] Read', 'Prompt Engineering', 'Pending', 'FALSE', '', '', '', '']);
  sheets.Short_Primers = createMockSheet([
    ['Primer_Code', 'Title', 'Summary', 'Status', 'Quiz_Questions', 'Last_Attempt_Feedback_And_Next_Review'],
    ['[Primer-2]', 'Airflow Backfills', 'Safe backfills', 'Pending', JSON.stringify([{ id: 'p1', type: 'single_select', prompt: 'Backfill?', options: [{ id: 'a', text: 'A' }], correct_ids: ['a'] }]), ''],
  ]);
  const ctx = loadCodeGs(sheets);

  // Material-only section completes cleanly with answers: []
  const matRow = sheets.Sprint_Lessons_Log._rows.length;
  const matRes = JSON.parse(
    ctx.doPost({
      postData: {
        contents: JSON.stringify({
          token: 'secret-test-token',
          mode: 'core',
          lessonCode: '[B-Ch.5] Read',
          rowIndex: matRow,
          audio_done: true,
          scorePct: 100,
          answers: [],
        }),
      },
    }).getContent()
  );
  assert.equal(matRes.ok, true);
  assert.equal(matRes.completed, true);
  assert.equal(sheets.Sprint_Lessons_Log._rows[matRow - 1][2], 'Passed');

  // Short Primer with 0% still completes ('Done') and queues missed item into MISSED_BANK:
  const pRes = JSON.parse(
    ctx.doPost({
      postData: {
        contents: JSON.stringify({
          token: 'secret-test-token',
          mode: 'primer',
          lessonCode: '[Primer-2]',
          rowIndex: 2,
          scorePct: 0,
          answers: [{ question_id: 'p1', prompt: 'Backfill?', selected_ids: ['b'], score: 0 }],
        }),
      },
    }).getContent()
  );
  assert.equal(pRes.ok, true);
  assert.equal(pRes.completed, true);
  assert.equal(pRes.missedAdded, 1);
  assert.equal(sheets.Short_Primers._rows[1][3], 'Done');
});

test('doGet returns Short_Primers + media recommendations and doPost updates Short_Primers status', () => {
  const sheets = defaultSheets();
  sheets.Gemini_Updated_Data._rows.push([
    'Study_Media_Recommendations',
    JSON.stringify([{ kind: 'video', title: 'Core Video', url: 'https://example.com/v1', duration: '10m' }]),
    '[Owner: Standard_Study]',
  ]);
  sheets.Gemini_Updated_Data._rows.push([
    'Primer_Media_Recommendations',
    JSON.stringify([{ kind: 'podcast', title: 'Primer Pod', url: 'https://example.com/p1', duration: '25m' }]),
    '[Owner: Standard_Study]',
  ]);
  sheets.Short_Primers = createMockSheet([
    ['Primer_Code', 'Title', 'Summary', 'Status', 'Quiz_Questions', 'Last_Attempt_Feedback_And_Next_Review'],
    [
      '[Primer-1]',
      'Idempotent Pipelines',
      'Core DAG safety',
      'Pending',
      JSON.stringify([{ id: 'p1', type: 'single_select', prompt: 'Q?', options: [{ id: 'a', text: 'A' }], correct_ids: ['a'] }]),
      '',
    ],
  ]);

  const ctx = loadCodeGs(sheets);
  const res = JSON.parse(ctx.doGet({ parameter: { token: 'secret-test-token' } }).getContent());
  assert.equal(res.mediaRecommendations.length, 1);
  assert.equal(res.shortPrimers.lesson.code, '[Primer-1]');
  assert.equal(res.shortPrimers.quizQuestions.length, 1);
  assert.equal(res.shortPrimers.mediaRecommendations.length, 1);

  const postRes = JSON.parse(
    ctx.doPost({
      postData: {
        contents: JSON.stringify({
          token: 'secret-test-token',
          mode: 'primer',
          lessonCode: '[Primer-1]',
          rowIndex: 2,
          scorePct: 100,
          answers: [{ question_id: 'p1', score: 1 }],
        }),
      },
    }).getContent()
  );
  assert.equal(postRes.ok, true);
  assert.equal(postRes.passed, true);
  assert.equal(sheets.Short_Primers._rows[1][3], 'Passed');
});

test('doGet returns active ongoing courses from Tech_Curriculum_Tracker', () => {
  const sheets = defaultSheets();
  sheets.Tech_Curriculum_Tracker = createMockSheet([
    ['Course', 'Provider', 'Next_Chunk', 'URL', 'Status'],
    ['Building Agentic RAG', 'DeepLearning.AI', '[DLAI-1.2]', 'https://learn.deeplearning.ai/rag', 'In Progress'],
    ['Finished Course', 'DeepLearning.AI', '[DLAI-9.9]', 'https://learn.deeplearning.ai/old', 'Completed'],
  ]);

  const ctx = loadCodeGs(sheets);
  const res = JSON.parse(ctx.doGet({ parameter: { token: 'secret-test-token' } }).getContent());
  assert.equal(res.managedCourses.length, 1);
  assert.equal(res.managedCourses[0].course, 'Building Agentic RAG');
  assert.equal(res.managedCourses[0].nextChunk, '[DLAI-1.2]');
});

test('doGet returns Study_Material and doPost clears it when lesson passes', () => {
  const sheets = defaultSheets();
  sheets.Sprint_Lessons_Log._rows[0].push('Study_Material');
  sheets.Sprint_Lessons_Log._rows[2].push('Key mental models for training data curation.');

  const ctx = loadCodeGs(sheets);
  const getRes = JSON.parse(ctx.doGet({ parameter: { token: 'secret-test-token' } }).getContent());
  assert.equal(getRes.currentLesson.studyMaterial, 'Key mental models for training data curation.');

  const postRes = JSON.parse(
    ctx.doPost({
      postData: {
        contents: JSON.stringify({
          token: 'secret-test-token',
          lessonCode: '[B-Ch.2]',
          rowIndex: 3,
          isDayB: true,
          audio_done: true,
          scorePct: 100,
          answers: [{ question_id: 'q2', score: 1 }],
        }),
      },
    }).getContent()
  );
  assert.equal(postRes.passed, true);
  assert.equal(sheets.Sprint_Lessons_Log._rows[2][8], '');
});

test('doGet returns Tech_News_Digest items from Gemini_Updated_Data', () => {
  const sheets = defaultSheets();
  sheets.Gemini_Updated_Data._rows.push([
    'Tech_News_Digest',
    JSON.stringify([
      { id: 'n1', code: '[N-D.1]', title: 'Agent Evals', body: 'Summary', url: 'https://example.com/n1' },
    ]),
    '[Owner: Standard_Study]',
  ]);

  const ctx = loadCodeGs(sheets);
  const res = JSON.parse(ctx.doGet({ parameter: { token: 'secret-test-token' } }).getContent());
  assert.equal(res.newsDigest.length, 1);
  assert.equal(res.newsDigest[0].code, '[N-D.1]');
});

test('doGet routes [N-*] rows from Sprint_Lessons_Log to newsDigest and keeps [B-*] for Book_Read_Arc', () => {
  const sheets = defaultSheets();
  sheets.Sprint_Lessons_Log._rows.splice(1, 0, [
    '[N-D.1]',
    'OAuth2 & OIDC',
    'Pending',
    'FALSE',
    '[]',
    '',
    '',
    '',
  ]);

  const ctx = loadCodeGs(sheets);
  const res = JSON.parse(ctx.doGet({ parameter: { token: 'secret-test-token' } }).getContent());
  assert.equal(res.currentLesson.code, '[B-Ch.2]');
  assert.equal(res.newsDigest.length, 1);
  assert.equal(res.newsDigest[0].code, '[N-D.1]');
});

test('readStreakGoals_ ignores Date objects and reads integer streak count', () => {
  const sheets = defaultSheets();
  sheets['Streak_Goals:'] = createMockSheet([
    ['Habit', 'Date', 'Streak'],
    ['Study', new Date('2026-12-18T00:00:00Z'), 7],
    ['Duolingo', new Date('2026-12-18T00:00:00Z'), 14],
  ]);

  const ctx = loadCodeGs(sheets);
  const res = JSON.parse(ctx.doGet({ parameter: { token: 'secret-test-token' } }).getContent());
  assert.equal(res.habits.studyStreak, 7);
  assert.equal(res.habits.duolingoStreak, 14);
});

test('readSprintLessons_ ignores Date objects in Study_Material and falls back to long code text', () => {
  const sheets = defaultSheets();
  sheets.Sprint_Lessons_Log = createMockSheet([
    ['Summary', 'Topic', 'Status', 'Study_Material'],
    ['OAuth2 handles data authorization while OIDC handles identity.', 'Security & Zero-Trust', 'Pending', new Date('2026-11-11T00:00:00Z')],
  ]);

  const ctx = loadCodeGs(sheets);
  const res = JSON.parse(ctx.doGet({ parameter: { token: 'secret-test-token' } }).getContent());
  assert.equal(res.currentLesson.code, 'Row 2');
  assert.equal(res.currentLesson.title, 'Security & Zero-Trust');
  assert.equal(res.currentLesson.studyMaterial, 'OAuth2 handles data authorization while OIDC handles identity.');
});

test('setupStudyHubTabs creates Short_Primers and adds missing columns/keys non-destructively', () => {
  const sheets = defaultSheets();
  const createdSheets = {};
  const mockSs = {
    getSheetByName(name) {
      if (createdSheets[name]) return createdSheets[name];
      return sheets[name] || null;
    },
    insertSheet(name) {
      createdSheets[name] = createMockSheet([]);
      return createdSheets[name];
    },
  };
  sheets.Sprint_Lessons_Log.getLastColumn = () => sheets.Sprint_Lessons_Log._rows[0].length;
  const origGetRange = sheets.Sprint_Lessons_Log.getRange.bind(sheets.Sprint_Lessons_Log);
  sheets.Sprint_Lessons_Log.getRange = (r, c, nr, nc) => {
    if (nr && nc) {
      return {
        getValues() {
          return [sheets.Sprint_Lessons_Log._rows[0].slice(0, nc)];
        },
      };
    }
    return origGetRange(r, c);
  };

  const ctx = loadCodeGs(sheets);
  ctx.SpreadsheetApp.getActiveSpreadsheet = () => mockSs;
  ctx.setupStudyHubTabs();

  assert.ok(createdSheets.Short_Primers);
  assert.ok(createdSheets.Workout_Plan);
  assert.ok(createdSheets.Workout_Log);
  assert.ok(sheets.Sprint_Lessons_Log._rows[0].includes('Study_Material'));
  assert.ok(createdSheets.Short_Primers._rows[0].includes('Primer_Code'));
  assert.ok(sheets.Gemini_Updated_Data._rows.some((r) => r[0] === 'Tech_News_Digest'));
  const contractRow = sheets.Gemini_Updated_Data._rows.find((r) => r[0] === 'StudyHub_Contract');
  assert.ok(contractRow);
  const contract = JSON.parse(contractRow[1]);
  assert.equal(contract.version, '2026-12-30');
  assert.ok(contract.tabs.Gemini_Updated_Data.includes('Missed_Bank_NotebookLM_Queue'));
});

test('doGet returns missedBank.questions and doPost missed_drill resolves passed items', () => {
  const sheets = defaultSheets();
  const ctx = loadCodeGs(sheets);

  const getRes = JSON.parse(ctx.doGet({ parameter: { token: 'secret-test-token' } }).getContent());
  assert.equal(getRes.missedBank.count, 1);
  assert.equal(getRes.missedBank.questions.length, 1);
  const rowIdx = getRes.missedBank.questions[0]._missedRowIndex;

  const postRes = JSON.parse(
    ctx.doPost({
      postData: {
        contents: JSON.stringify({
          token: 'secret-test-token',
          mode: 'missed_drill',
          scorePct: 100,
          answers: [{ question_id: 'q2', missedRowIndex: rowIdx, score: 1 }],
        }),
      },
    }).getContent()
  );
  assert.equal(postRes.ok, true);
  assert.equal(postRes.missedBankCount, 0);
});

test('[B-Finisher] Exam Gate pulls Exam_Queue + Open MISSED_BANK: questions and excludes Resolved ones', () => {
  const sheets = defaultSheets();
  sheets.Sprint_Lessons_Log = createMockSheet([
    ['Lesson_Code', 'Title', 'Status', 'Audio_Done', 'Quiz_Questions', 'Answer_Key', 'Last_Attempt_Feedback_And_Next_Review', 'STICKING_POINT'],
    ['[B-Finisher]', 'Final Book Exam', 'Pending', 'FALSE', '[]', '', '', ''],
    ['MISSED_BANK:[B-Ch.1]:q1', 'Old Resolved Miss', 'Resolved', '', JSON.stringify({ id: 'q1', type: 'single_select', prompt: 'Q1?', options: [{ id: 'a', text: 'A' }], correct_ids: ['a'] }), '', '', ''],
    ['MISSED_BANK:[B-Ch.2]:q2', 'Failed Recap Miss', 'Exam_Queue', '', JSON.stringify({ id: 'q2', type: 'single_select', prompt: 'Q2?', options: [{ id: 'a', text: 'A' }], correct_ids: ['a'] }), '', '', ''],
    ['MISSED_BANK:[B-Ch.9]:q3', 'Late Open Miss', 'Open', '', JSON.stringify({ id: 'q3', type: 'single_select', prompt: 'Q3?', options: [{ id: 'a', text: 'A' }], correct_ids: ['a'] }), '', '', ''],
  ]);

  const ctx = loadCodeGs(sheets);
  const res = JSON.parse(ctx.doGet({ parameter: { token: 'secret-test-token' } }).getContent());
  assert.equal(res.currentLesson.isExamGate, true);
  assert.equal(res.missedBank.examQueueCount, 1);
  assert.equal(res.missedBank.count, 1);
  assert.equal(res.quizQuestions.length, 2);
  assert.equal(res.quizQuestions[0].id, 'q2'); // Exam_Queue first
  assert.equal(res.quizQuestions[0]._fromExamQueue, true);
  assert.equal(res.quizQuestions[1].id, 'q3'); // Open second
});

test('3-day grace keeps streak free on gap <= 3, freeze saves gap === 4, and toggle_duolingo updates Duolingo', () => {
  const sheets = defaultSheets();
  // Last study date was 2026-12-13, today mock is 2026-12-17 (gap = 4 days -> 1 day past 3-day grace)
  sheets['Streak_Goals:']._rows[1][2] = '2026-12-13';
  const props = { STUDYHUB_TOKEN: 'secret-test-token', STUDY_FREEZES: '2' };
  const ctx = loadCodeGs(sheets, props);

  const passRes = JSON.parse(
    ctx.doPost({
      postData: {
        contents: JSON.stringify({
          token: 'secret-test-token',
          lessonCode: '[B-Ch.2]',
          rowIndex: 3,
          scorePct: 100,
          answers: [{ question_id: 'q2', score: 1 }],
        }),
      },
    }).getContent()
  );
  assert.equal(passRes.habits.studyStreak, 5);
  assert.equal(passRes.habits.freezes, 1);

  // Gap = 3 days (2026-12-14 -> 2026-12-17) keeps streak alive with 0 freezes burned
  const sheetsGrace = defaultSheets();
  sheetsGrace['Streak_Goals:']._rows[1][2] = '2026-12-14';
  const ctxGrace = loadCodeGs(sheetsGrace, { STUDYHUB_TOKEN: 'secret-test-token', STUDY_FREEZES: '2' });
  const graceRes = JSON.parse(
    ctxGrace.doPost({
      postData: {
        contents: JSON.stringify({
          token: 'secret-test-token',
          lessonCode: '[B-Ch.2]',
          rowIndex: 3,
          scorePct: 100,
          answers: [{ question_id: 'q2', score: 1 }],
        }),
      },
    }).getContent()
  );
  assert.equal(graceRes.habits.studyStreak, 5);
  assert.equal(graceRes.habits.freezes, 2);

  const duoRes = JSON.parse(
    ctx.doPost({
      postData: {
        contents: JSON.stringify({
          token: 'secret-test-token',
          action: 'toggle_duolingo',
          duolingoDone: true,
        }),
      },
    }).getContent()
  );
  assert.equal(duoRes.habits.duolingoDoneToday, true);

  const khanRes = JSON.parse(
    ctx.doPost({
      postData: {
        contents: JSON.stringify({
          token: 'secret-test-token',
          action: 'toggle_khan',
          khanDone: true,
        }),
      },
    }).getContent()
  );
  assert.equal(khanRes.habits.khanDoneThisWeek, true);

  const certRes = JSON.parse(
    ctx.doPost({
      postData: {
        contents: JSON.stringify({
          token: 'secret-test-token',
          action: 'toggle_cert',
          certDone: true,
          countAsStudy: true,
        }),
      },
    }).getContent()
  );
  assert.equal(certRes.habits.certDoneThisWeek, true);
  assert.equal(certRes.habits.studyDoneToday, true);
});

test('resolveNotebookUrl_ matches pillar prefix in plain-text Pillar_Notebook_URLs', () => {
  const sheets = defaultSheets();
  sheets.Gemini_Updated_Data._rows.push([
    'Pillar_Notebook_URLs',
    'Book: https://notebooklm.google.com/notebook/book123 | P1: https://notebooklm.google.com/notebook/p1sec',
    '[Owner: Standard_Study]',
  ]);
  sheets.Sprint_Lessons_Log._rows[2][0] = '[P1-D.1]';

  const ctx = loadCodeGs(sheets);
  const res = JSON.parse(ctx.doGet({ parameter: { token: 'secret-test-token' } }).getContent());
  assert.equal(res.notebookUrl, 'https://notebooklm.google.com/notebook/p1sec');
});

test('doGet separates pendingLessons from projectLessons ([BP-D.*])', () => {
  const sheets = defaultSheets();
  sheets.Sprint_Lessons_Log._rows.push([
    '[BP-D.1]',
    'Build Auth Prototype',
    'Pending',
    'FALSE',
    '[]',
    '',
    '',
    '',
  ]);

  const ctx = loadCodeGs(sheets);
  const res = JSON.parse(ctx.doGet({ parameter: { token: 'secret-test-token' } }).getContent());
  assert.equal(res.pendingLessons.length, 1);
  assert.equal(res.pendingLessons[0].code, '[B-Ch.2]');
  assert.equal(res.projectLessons.length, 1);
  assert.equal(res.projectLessons[0].code, '[BP-D.1]');
});

test('workout mode supports ABA/BAB rotation, finish_workout weight/rep update, and 14d sick pause', () => {
  const sheets = defaultSheets();
  sheets.Workout_Plan = createMockSheet([
    ['Day', 'Order', 'Exercise', 'Sets', 'Reps', 'Weight_kg', 'Step_kg', 'Notes'],
    ['A', 1, 'Squat', 3, 8, 80, 2.5, ''],
    ['B', 1, 'Deadlift', 3, 6, 90, 2.5, ''],
  ]);
  sheets.Workout_Log = createMockSheet([
    ['Timestamp', 'Day', 'Exercises_JSON', 'Notes'],
  ]);
  sheets.Workout_History = createMockSheet([
    ['Timestamp', 'Week', 'Day', 'Exercise', 'Sets_Done', 'Reps', 'Weight_kg', 'Delta_kg'],
    ['2026-12-10T10:00:00Z', '2026-W50', 'A', 'Squat', 3, 8, 80, 0],
  ]);

  const props = { STUDYHUB_TOKEN: 'secret-test-token' };
  const ctx = loadCodeGs(sheets, props);

  const get1 = JSON.parse(ctx.doGet({ parameter: { token: 'secret-test-token' } }).getContent());
  assert.equal(get1.workout.nextDay, 'A');
  assert.equal(get1.workout.exercisesA.length, 1);

  const finRes = JSON.parse(
    ctx.doPost({
      postData: {
        contents: JSON.stringify({
          token: 'secret-test-token',
          action: 'finish_workout',
          day: 'A',
          exercises: [{ rowIndex: 2, exercise: 'Squat', sets: 3, reps: 9, weightKg: 82, setChecks: [true, true, true] }],
        }),
      },
    }).getContent()
  );
  assert.equal(finRes.ok, true);
  assert.equal(finRes.workout.nextDay, 'B');
  assert.deepEqual(finRes.workout.weekPattern, ['A', 'B', 'A']);
  assert.equal(finRes.workout.streak, 0);
  assert.equal(finRes.workout.streakFloor, 2);
  assert.deepEqual(finRes.workout.weekSessions, ['A']);
  assert.equal(finRes.workout.exercisesA[0].lastDeltaKg, 2);
  assert.equal(sheets.Workout_Plan._rows[1][4], 9);
  assert.equal(sheets.Workout_Plan._rows[1][5], 82);
  assert.equal(sheets.Workout_History._rows.length, 3);
  assert.equal(sheets.Workout_History._rows[2][7], 2);

  // Second workout in the same week unlocks the weekly streak (>= 2/week)
  const finRes2 = JSON.parse(
    ctx.doPost({
      postData: {
        contents: JSON.stringify({
          token: 'secret-test-token',
          action: 'finish_workout',
          day: 'B',
          exercises: [{ rowIndex: 3, exercise: 'Deadlift', sets: 3, reps: 6, weightKg: 92.5, setChecks: [true, true, true] }],
        }),
      },
    }).getContent()
  );
  assert.equal(finRes2.ok, true);
  assert.equal(finRes2.workout.streak, 1);
  assert.deepEqual(finRes2.workout.weekSessions, ['A', 'B']);
  assert.equal(finRes2.workout.weekSessionDates.length, 2);
  assert.ok(finRes2.workout.lastDate);

  const sickRes = JSON.parse(
    ctx.doPost({
      postData: {
        contents: JSON.stringify({
          token: 'secret-test-token',
          action: 'toggle_sick_pause',
          pause: true,
        }),
      },
    }).getContent()
  );
  assert.equal(sickRes.ok, true);
  assert.equal(sickRes.workout.isPaused, true);
});

test('doPost deduplicates repeated clientOpId across retries or double-taps', () => {
  const sheets = defaultSheets();
  sheets.Workout_Plan = createMockSheet([
    ['Day', 'Order', 'Exercise', 'Sets', 'Reps', 'Weight_kg', 'Step_kg', 'Notes'],
    ['A', 1, 'Squat', 3, 8, 80, 1, ''],
  ]);
  sheets.Workout_Log = createMockSheet([['Timestamp', 'Day', 'Exercises_JSON', 'Notes']]);
  sheets.Workout_History = createMockSheet([['Timestamp', 'Week', 'Day', 'Exercise', 'Sets_Done', 'Reps', 'Weight_kg', 'Delta_kg']]);

  const ctx = loadCodeGs(sheets, { STUDYHUB_TOKEN: 'secret-test-token' });
  const opPayload = {
    token: 'secret-test-token',
    action: 'finish_workout',
    clientOpId: 'op_test_12345',
    day: 'A',
    exercises: [{ rowIndex: 2, exercise: 'Squat', sets: 3, reps: 9, weightKg: 80, setChecks: [true, true, true] }],
  };

  const r1 = JSON.parse(ctx.doPost({ postData: { contents: JSON.stringify(opPayload) } }).getContent());
  const r2 = JSON.parse(ctx.doPost({ postData: { contents: JSON.stringify(opPayload) } }).getContent());

  assert.equal(r1.ok, true);
  assert.equal(r1.deduplicated, undefined);
  assert.equal(r2.ok, true);
  assert.equal(r2.deduplicated, true);
  assert.equal(sheets.Workout_Log._rows.length, 2);
  assert.equal(sheets.Workout_History._rows.length, 2);
});

test('finish_workout persists rotating formCheck exercise date and logs note without schema changes', () => {
  const sheets = defaultSheets();
  sheets.Workout_Plan = createMockSheet([
    ['Day', 'Order', 'Exercise', 'Sets', 'Reps', 'Weight_kg', 'Step_kg', 'Notes'],
    ['A', 1, 'Squat', 3, 8, 80, 1, ''],
    ['A', 2, 'Incline Bench', 3, 10, 60, 1, ''],
  ]);
  sheets.Workout_Log = createMockSheet([['Timestamp', 'Day', 'Exercises_JSON', 'Notes']]);
  sheets.Workout_History = createMockSheet([['Timestamp', 'Week', 'Day', 'Exercise', 'Sets_Done', 'Reps', 'Weight_kg', 'Delta_kg']]);

  const props = { STUDYHUB_TOKEN: 'secret-test-token' };
  const ctx = loadCodeGs(sheets, props);

  const finRes = JSON.parse(
    ctx.doPost({
      postData: {
        contents: JSON.stringify({
          token: 'secret-test-token',
          action: 'finish_workout',
          day: 'A',
          exercises: [{ rowIndex: 2, exercise: 'Squat', sets: 3, reps: 8, weightKg: 80, setChecks: [true, true, true] }],
          formCheck: { exercise: 'Squat', filmed: true },
        }),
      },
    }).getContent()
  );

  assert.equal(finRes.ok, true);
  assert.equal(finRes.workout.formChecks.Squat, '2026-12-17');
  assert.match(sheets.Workout_Log._rows[1][3], /Form filmed: Squat/);

  // Non-filmed session should not overwrite or add a formCheck date
  const finRes2 = JSON.parse(
    ctx.doPost({
      postData: {
        contents: JSON.stringify({
          token: 'secret-test-token',
          action: 'finish_workout',
          day: 'A',
          exercises: [{ rowIndex: 3, exercise: 'Incline Bench', sets: 3, reps: 10, weightKg: 60, setChecks: [true, true, true] }],
          formCheck: { exercise: 'Incline Bench', filmed: false },
        }),
      },
    }).getContent()
  );
  assert.equal(finRes2.ok, true);
  assert.equal(finRes2.workout.formChecks['Incline Bench'], undefined);
  assert.equal(finRes2.workout.formChecks.Squat, '2026-12-17');
  assert.equal(sheets.Workout_Log._rows[2][3], '');
});

test('real sheet schemas: tabular Gemini_Updated_Data, Sprint & Day fallback, HSF filter, and Days Done Streak_Goals:', () => {
  const sheets = {
    Gemini_Updated_Data: createMockSheet([
      ['Date', 'Name', 'Type', 'Comments', 'Fixed_Days'],
      ['2026-12-17', 'Active_Book_Pipeline', 'Book_State_Memory', '[Owner: Standard_Study] Active Book: AI Engineering (Chip Huyen) ; Current_Chapter = 7 | NotebookLM: https://notebook.google.com/notebook/book-live', 'Daily'],
      ['2026-12-13', 'Active_Book_Pipeline', 'Book_State_Memory', '[Owner: Standard_Study] Active Book: Older Row ; Current_Chapter = 6', 'Daily'],
      ['2026-12-10', 'Active_Study_Arc', 'Focus_Arc_State', '[Owner: Standard_Study] Alternating 14-Lesson Focus Arcs: currently in Book_Arc (Chip Huyen)', 'Rotational'],
      ['2026-12-18', 'Tech_News_Digest', 'Tech_News_Digest', '[Owner: Standard_Study] [{"id":"n1","code":"[N-D.1]","title":"Iceberg V4","body":"Summary"}]', 'Daily'],
      ['2026-12-09', 'News_Rollup_Notebook_URL', 'Pillar_Notebook_Mapping', '[Owner: Standard_Study] Tech News Weekly Rollups: https://notebook.google.com/notebook/news-live', 'Permanent'],
      ['24/12/2026', 'News_Notebook_URL', 'Notebook_URL_Mapping', '[Owner: Standard_Study] (pending)', 'Permanent'],
      ['2026-12-17', 'Cadence_O_Reilly_Media', 'Cadence_Tracker', '[Owner: Standard_Study] [M-1/3] Done; next media slot [M-2/3].', 'Every 3rd day'],
    ]),
    Sprint_Lessons_Log: createMockSheet([
      ['Date Added', 'Sprint & Day', 'Topic', 'Lesson Theory', 'Quiz_Questions', 'Status', 'Attempts_And_Score', 'Success_Rate', 'Last_Attempt_Feedback_And_Next_Review', 'Study_Material', 'Lesson_Code'],
      ['2026-11-11', 'Sprint 1, Day 1', 'Security & Zero-Trust', 'Summary', '[]', 'Passed', '1/1', '100%', 'PASSED', '', '[P1-D.1]'],
      ['2026-11-12', 'Sprint 1, Day 2', 'Secrets', 'Summary', '1) Q?', '[x] Done', '1/1', '100%', 'Done', '', ''],
      ['2026-12-09', 'Work Routine (Daily)', 'Work Routine (Daily Reminder): Run HSF MAD daily briefing', 'HSF', '1) Run?', '[ ] Pending', '0/0', '-', '', '', ''],
      ['2026-12-13', '[B-Ch.2] Catch-Up Quiz (>= 80%)', '[B-Ch.2] Understanding Foundation Models', 'Theory', '1) Q1?\n2) Q2?', '[ ] STICKING_POINT', '2/2', '70%', 'Retry', '## Deep Dive Ch.2', ''],
      ['2026-12-10', '[B-Finisher] Step 1', '[B-Finisher] Infodump', 'Theory', '1) Q?', '[ ] Queued (Locked until Ch 1-10 Done)', '0/1', '-', '', '', ''],
      ['MISSED_BANK:[P1-D.1]:q2', 'Which TWO design choices?', '', '', JSON.stringify({ id: 'q2', type: 'single_select', prompt: 'Q2?', options: [{ id: 'a', text: 'A' }], correct_ids: ['a'] }), 'Open', '', '', '2026-12-21 | Selected: ["b"]', '', ''],
    ]),
    'Streak_Goals:': createMockSheet([
      ['Habit Streak Counts', 'Started', 'Days Done', 'Longest', 'Goal', 'Details'],
      ['Duolingo', '06/10/2026', 79, 153, 365, 'Daily practice'],
      ['Study', '30/10/2026', 5, 21, 365, 'Daily study'],
    ]),
    Tech_Curriculum_Tracker: createMockSheet([
      ['', 'Tech Curriculum Tracker'],
      ['', 'Domain', 'Topic / Concept', 'Status'],
      ['', 'Data Engineering', 'Iceberg', 'Learning'],
      ['', 'Ongoing Managed Courses'],
      ['', 'Course', 'Provider', 'Next_Chunk', 'URL', 'Status'],
      ['', 'Agentic AI', 'DeepLearning.AI', '[DLAI-1.2]', 'https://learn.deeplearning.ai/', 'In Progress'],
    ]),
  };

  const ctx = loadCodeGs(sheets, { STUDYHUB_TOKEN: 'secret-test-token' });
  const res = JSON.parse(ctx.doGet({ parameter: { token: 'secret-test-token' } }).getContent());

  assert.equal(res.ok, true);
  assert.equal(res.activeArc, 'Book_Read_Arc');
  assert.equal(res.activeBookPipeline, 'AI Engineering (Chip Huyen) · Ch. 7');
  assert.equal(res.notebookUrl, 'https://notebooklm.google.com/notebook/book-live');
  assert.equal(res.newsNotebookUrl, 'https://notebooklm.google.com/notebook/news-live');
  assert.equal(res.mediaSlot, '[M-2/3]');
  assert.equal(res.newsDigest.length, 1);
  assert.equal(res.newsDigest[0].code, '[N-D.1]');

  // Sprint_Lessons_Log fallback + HSF exclusion + MISSED_BANK recovery + selected first
  assert.equal(res.currentLesson.code, '[B-Ch.2] Catch-Up Quiz (>= 80%)');
  assert.equal(res.currentLesson.isDayB, false);
  assert.equal(res.pendingLessons[0].code, '[B-Ch.2] Catch-Up Quiz (>= 80%)');
  assert.equal(res.pendingLessons.some((p) => /hsf|work routine/i.test(p.code + ' ' + p.title)), false);
  assert.equal(res.missedBank.count, 1);
  assert.equal(res.stickingPoints.count, 1);
  assert.equal(res.managedCourses.length, 1);
  assert.equal(res.managedCourses[0].course, 'Agentic AI');

  // Streak_Goals: preserves Started column and updates Days Done cleanly
  assert.equal(res.habits.studyStreak, 5);
  assert.equal(res.habits.duolingoStreak, 79);
  assert.equal(res.habits.duolingoDoneToday, false);

  const duoRes = JSON.parse(
    ctx.doPost({
      postData: { contents: JSON.stringify({ token: 'secret-test-token', action: 'toggle_duolingo', duolingoDone: true }) },
    }).getContent()
  );
  assert.equal(duoRes.ok, true);
  assert.equal(duoRes.habits.duolingoDoneToday, true);
  assert.equal(duoRes.habits.duolingoStreak, 80);
  assert.equal(sheets['Streak_Goals:']._rows[1][1], '06/10/2026'); // Started untouched
  assert.equal(sheets['Streak_Goals:']._rows[1][2], 80); // Days Done incremented, not overwritten with 'TRUE'
});

test('finish_workout auto-creates missing Workout_Log & Workout_History and undo_workout_day unmarks slot', () => {
  const sheets = defaultSheets();
  sheets.Workout_Plan = createMockSheet([
    ['Day', 'Order', 'Exercise', 'Sets', 'Reps', 'Weight_kg', 'Step_kg', 'Notes'],
    ['A', 1, 'Db romDeadlift', 3, 13, 14, 1, '8-15'],
    ['B', 1, 'Bent row', 3, 15, 13, 1, '8-16'],
  ]);
  // Intentionally omit Workout_Log and Workout_History to simulate missing tabs in live Sheet
  const createdSheets = {};
  const mockSs = {
    getSheetByName(name) {
      return createdSheets[name] || sheets[name] || null;
    },
    insertSheet(name) {
      const sh = createMockSheet([]);
      sh.deleteRow = (row1Based) => { sh._rows.splice(row1Based - 1, 1); };
      createdSheets[name] = sh;
      return sh;
    },
  };

  const ctx = loadCodeGs(sheets, { STUDYHUB_TOKEN: 'secret-test-token' });
  ctx.SpreadsheetApp.getActiveSpreadsheet = () => mockSs;

  const finRes = JSON.parse(
    ctx.doPost({
      postData: {
        contents: JSON.stringify({
          token: 'secret-test-token',
          action: 'finish_workout',
          day: 'A',
          exercises: [{ rowIndex: 2, exercise: 'Db romDeadlift', sets: 3, reps: 14, weightKg: 14, setChecks: [true, true, true] }],
        }),
      },
    }).getContent()
  );

  assert.equal(finRes.ok, true);
  assert.ok(createdSheets.Workout_Log);
  assert.ok(createdSheets.Workout_History);
  assert.deepEqual(finRes.workout.weekSessions, ['A']);
  assert.equal(finRes.workout.sessionsThisWeek, 1);
  assert.equal(sheets.Workout_Plan._rows[1][4], 14);

  const undoRes = JSON.parse(
    ctx.doPost({
      postData: {
        contents: JSON.stringify({
          token: 'secret-test-token',
          action: 'undo_workout_day',
          slotIndex: 0,
        }),
      },
    }).getContent()
  );
  assert.equal(undoRes.ok, true);
  assert.deepEqual(undoRes.workout.weekSessions, []);
  assert.equal(undoRes.workout.sessionsThisWeek, 0);
});

test('workout preserves past week sessions in recentWeeks, rolls over fresh current week, supports ABA/BAB toggle & in-place edit', () => {
  const sheets = defaultSheets();
  sheets.Workout_Plan = createMockSheet([
    ['Day', 'Order', 'Exercise', 'Sets', 'Reps', 'Weight_kg', 'Step_kg', 'Notes'],
    ['A', 1, 'Squat', 3, 10, 80, 1, '8-16'],
    ['B', 1, 'Bent row', 3, 12, 60, 1, '8-16'],
  ]);
  const pastExercises = [{ rowIndex: 2, day: 'A', exercise: 'Squat', sets: 3, reps: 10, weightKg: 80, done: true, setChecks: [true, true, true] }];
  sheets.Workout_Log = createMockSheet([
    ['Timestamp', 'Day', 'Exercises_JSON', 'Notes'],
    ['2026-12-10T10:00:00Z', 'A', JSON.stringify(pastExercises), 'Last week'],
  ]);
  sheets.Workout_History = createMockSheet([['Timestamp', 'Week', 'Day', 'Exercise', 'Sets_Done', 'Reps', 'Weight_kg', 'Delta_kg']]);

  const props = { STUDYHUB_TOKEN: 'secret-test-token' };
  const ctx = loadCodeGs(sheets, props);
  // Real ISO date formatting per Date so 2026-12-10 (W50) vs 2026-12-17 (W51) separate cleanly
  ctx.Utilities.formatDate = (d) => {
    const dt = d instanceof Date ? d : new Date(d);
    const y = dt.getUTCFullYear();
    const m = String(dt.getUTCMonth() + 1).padStart(2, '0');
    const day = String(dt.getUTCDate()).padStart(2, '0');
    return `${y}-${m}-${day}`;
  };
  // Pin "now" via a clean current-week Date in mock: log a session on today's date after checking rollover
  const get1 = JSON.parse(ctx.doGet({ parameter: { token: 'secret-test-token' } }).getContent());
  assert.equal(get1.ok, true);
  assert.equal(get1.workout.sessionsThisWeek, 0);
  assert.equal(get1.workout.recentWeeks.length, 2);
  assert.equal(get1.workout.recentWeeks[0].weekKey, '2026-W50');
  assert.equal(get1.workout.recentWeeks[0].isCurrentWeek, false);
  assert.equal(get1.workout.recentWeeks[0].sessions.length, 1);
  assert.equal(get1.workout.recentWeeks[0].sessions[0].exercises[0].done, true);
  assert.equal(get1.workout.recentWeeks[1].isCurrentWeek, true);
  assert.equal(get1.workout.recentWeeks[1].sessions.length, 0);

  // Override current week split to BAB
  const curWk = get1.workout.currentWeekKey;
  const patRes = JSON.parse(
    ctx.doPost({
      postData: { contents: JSON.stringify({ token: 'secret-test-token', action: 'set_week_pattern', weekKey: curWk, pattern: 'BAB' }) },
    }).getContent()
  );
  assert.equal(patRes.ok, true);
  assert.deepEqual(patRes.workout.weekPattern, ['B', 'A', 'B']);
  assert.equal(patRes.workout.weekPatternMode, 'BAB');

  // Finish a session in current week, then unlock & edit in-place without duplicating
  const finRes = JSON.parse(
    ctx.doPost({
      postData: {
        contents: JSON.stringify({
          token: 'secret-test-token',
          action: 'finish_workout',
          day: 'B',
          exercises: [{ rowIndex: 3, day: 'B', exercise: 'Bent row', sets: 3, reps: 12, weightKg: 60, done: true, setChecks: [true, true, true] }],
        }),
      },
    }).getContent()
  );
  assert.equal(finRes.workout.weekSessionLogs.length, 1);
  const logRow = finRes.workout.weekSessionLogs[0].rowIndex;

  const editRes = JSON.parse(
    ctx.doPost({
      postData: {
        contents: JSON.stringify({
          token: 'secret-test-token',
          action: 'update_workout_session',
          weekKey: curWk,
          slotIndex: 0,
          logRowIndex: logRow,
          day: 'B',
          exercises: [{ rowIndex: 3, day: 'B', exercise: 'Bent row', sets: 3, reps: 13, weightKg: 62, done: true, setChecks: [true, true, true] }],
        }),
      },
    }).getContent()
  );
  assert.equal(editRes.ok, true);
  assert.equal(editRes.workout.weekSessionLogs.length, 1); // no duplicate row added
  assert.equal(editRes.workout.weekSessionLogs[0].exercises[0].weightKg, 62);
  assert.equal(sheets.Workout_Plan._rows[2][4], 13);
  assert.equal(sheets.Workout_Plan._rows[2][5], 62);
});

test('missedBank compiles NotebookLM brief, queues Gemini push row, and persists studio checkoffs', () => {
  const sheets = defaultSheets();
  sheets.Gemini_Updated_Data = createMockSheet([
    ['Date', 'Name', 'Type', 'Comments', 'Fixed_Days'],
    ['2026-12-10', 'Active_Study_Arc', 'Focus_Arc_State', '[Owner: Standard_Study] Book_Read_Arc', 'Rotational'],
    ['2026-12-09', 'Pillar_Notebook_URLs', 'Pillar_Notebook_Mapping', '[Owner: Standard_Study] Pillar 1: https://notebook.google.com/notebook/p1-id | Pillar 2: https://notebook.google.com/notebook/p2-id', 'Permanent'],
  ]);
  sheets.Sprint_Lessons_Log = createMockSheet([
    ['Date Added', 'Sprint & Day', 'Topic', 'Lesson Theory', 'Quiz_Questions', 'Status', 'Attempts_And_Score', 'Success_Rate', 'Last_Attempt_Feedback_And_Next_Review', 'Study_Material', 'Lesson_Code'],
    ['MISSED_BANK:[P1-D.1]:q2', 'Zero-Trust Principles', '', '', JSON.stringify({ id: 'q2', type: 'single_select', topic: 'Zero-Trust', prompt: 'Core principle?', options: [{ id: 'a', text: 'Verify explicitly' }], correct_ids: ['a'], explanation: 'Always verify.' }), 'Open', '', '', '2026-12-21 | Selected: ["b"]', '', ''],
  ]);

  const ctx = loadCodeGs(sheets, { STUDYHUB_TOKEN: 'secret-test-token' });
  const get1 = JSON.parse(ctx.doGet({ parameter: { token: 'secret-test-token' } }).getContent());
  assert.equal(get1.missedBank.count, 1);
  assert.equal(get1.missedBank.notebookUrl, 'https://notebooklm.google.com/notebook/p1-id');
  assert.match(get1.missedBank.briefMarkdown, /# TITLE: \[Weak-Spots\] Missed Bank Synthesis/);
  assert.match(get1.missedBank.briefMarkdown, /Verify explicitly/);
  assert.equal(get1.missedBank.syncStatus, 'PENDING_PUSH');

  // Queue Gemini push -> writes Missed_Bank_NotebookLM_Queue row in Gemini_Updated_Data
  const qRes = JSON.parse(
    ctx.doPost({
      postData: { contents: JSON.stringify({ token: 'secret-test-token', action: 'queue_missed_bank_push', markSynced: false }) },
    }).getContent()
  );
  assert.equal(qRes.ok, true);
  assert.equal(qRes.missedBankSyncStatus, 'PENDING_PUSH');
  assert.ok(sheets.Gemini_Updated_Data._rows.some((r) => r[1] === 'Missed_Bank_NotebookLM_Queue' && /PENDING_PUSH/.test(String(r[3]))));

  // Mark synced -> updates status to SYNCED
  const sRes = JSON.parse(
    ctx.doPost({
      postData: { contents: JSON.stringify({ token: 'secret-test-token', action: 'queue_missed_bank_push', markSynced: true }) },
    }).getContent()
  );
  assert.equal(sRes.ok, true);
  assert.equal(sRes.missedBankSyncStatus, 'SYNCED');

  // Save Studio checkoffs (Comic, Video, Audio) and verify persistence on doGet
  const cRes = JSON.parse(
    ctx.doPost({
      postData: {
        contents: JSON.stringify({
          token: 'secret-test-token',
          action: 'save_studio_checkoffs',
          scope: 'missed_bank:' + get1.missedBank.fingerprint,
          comic: true,
          video: true,
          weakAudio: false,
        }),
      },
    }).getContent()
  );
  assert.equal(cRes.ok, true);
  const get2 = JSON.parse(ctx.doGet({ parameter: { token: 'secret-test-token' } }).getContent());
  assert.equal(get2.missedBank.syncStatus, 'SYNCED');
  assert.equal(get2.studioCheckoffs['missed_bank:' + get1.missedBank.fingerprint].comic, true);
  assert.equal(get2.studioCheckoffs['missed_bank:' + get1.missedBank.fingerprint].video, true);
  assert.equal(get2.studioCheckoffs['missed_bank:' + get1.missedBank.fingerprint].weakAudio, false);
});

test('Book_Read_Arc routes missedBank to Book NotebookLM and passing a lesson auto-resolves its MISSED_BANK rows', () => {
  const sheets = defaultSheets();
  sheets.Gemini_Updated_Data = createMockSheet([
    ['Date', 'Name', 'Type', 'Comments', 'Fixed_Days'],
    ['2026-12-10', 'Active_Study_Arc', 'Focus_Arc_State', '[Owner: Standard_Study] Book_Arc', 'Rotational'],
    ['2026-12-17', 'Active_Book_Pipeline', 'Book_State_Memory', '[Owner: Standard_Study] Active Book: AI Engineering | NotebookLM: https://notebook.google.com/notebook/book-nb-id', 'Daily'],
    ['2026-12-09', 'Pillar_Notebook_URLs', 'Pillar_Notebook_Mapping', '[Owner: Standard_Study] Pillar 1: https://notebook.google.com/notebook/p1-api-id', 'Permanent'],
  ]);
  sheets.Sprint_Lessons_Log = createMockSheet([
    ['Date Added', 'Sprint & Day', 'Topic', 'Lesson Theory', 'Quiz_Questions', 'Status', 'Attempts_And_Score', 'Success_Rate', 'Last_Attempt_Feedback_And_Next_Review', 'Study_Material', 'Lesson_Code'],
    ['2026-12-13', '[B-Ch.2] Catch-Up', 'Ch 2', 'Theory', JSON.stringify([{ id: 'q4', type: 'single_select', prompt: 'Q4?', options: [{ id: 'a', text: 'A' }], correct_ids: ['a'] }]), '[ ] STICKING_POINT', '', '', '', 'Guide', '[B-Ch.2]'],
    ['MISSED_BANK:[B-Ch.2]:q4', 'Q4?', '', '', JSON.stringify({ id: 'q4', type: 'single_select', prompt: 'Q4?', options: [{ id: 'a', text: 'A' }], correct_ids: ['a'] }), 'Open', '', '', '', '', 'MISSED_BANK:[B-Ch.2]:q4'],
  ]);

  const ctx = loadCodeGs(sheets, { STUDYHUB_TOKEN: 'secret-test-token' });
  const get1 = JSON.parse(ctx.doGet({ parameter: { token: 'secret-test-token' } }).getContent());
  assert.equal(get1.missedBank.notebookUrl, 'https://notebooklm.google.com/notebook/book-nb-id');
  assert.equal(get1.missedBank.count, 1);

  const passRes = JSON.parse(
    ctx.doPost({
      postData: {
        contents: JSON.stringify({
          token: 'secret-test-token',
          lessonCode: '[B-Ch.2]',
          rowIndex: 2,
          scorePct: 100,
          answers: [{ question_id: 'q4', score: 1 }],
        }),
      },
    }).getContent()
  );
  assert.equal(passRes.ok, true);
  assert.equal(passRes.missedBankCount, 0);
  assert.equal(sheets.Sprint_Lessons_Log._rows[2][5], 'Resolved');
});

test('workout alternation chains from last logged day (ABA+B -> ABA, 2-day AB -> ABA), awards 3/4 freezes, and burns freeze on 0-session week', () => {
  const sheets = defaultSheets();
  sheets.Workout_Plan = createMockSheet([
    ['Day', 'Order', 'Exercise', 'Sets', 'Reps', 'Weight_kg', 'Step_kg', 'Notes'],
    ['A', 1, 'Squat', 3, 10, 80, 1, '8-16'],
    ['B', 1, 'Bent row', 3, 12, 60, 1, '8-16'],
  ]);
  // Previous week (W50): 4 sessions A, B, A, B -> ended on B -> next week must start on A (ABA)!
  sheets.Workout_Log = createMockSheet([
    ['Timestamp', 'Day', 'Exercises_JSON', 'Notes'],
    ['2026-12-07T10:00:00Z', 'A', '[]', ''],
    ['2026-12-09T10:00:00Z', 'B', '[]', ''],
    ['2026-12-11T10:00:00Z', 'A', '[]', ''],
    ['2026-12-13T10:00:00Z', 'B', '[]', ''],
  ]);
  sheets.Workout_History = createMockSheet([['Timestamp', 'Week', 'Day', 'Exercise', 'Sets_Done', 'Reps', 'Weight_kg', 'Delta_kg']]);

  // Simulate currently in W52 with W51 having 0 sessions (and last evaluated = W50) -> W51 burns 1 freeze (2 -> 1), streak stays 4
  const props = {
    STUDYHUB_TOKEN: 'secret-test-token',
    WORKOUT_STREAK: '4',
    WORKOUT_FREEZES: '2',
    WORKOUT_LAST_EVALUATED_WEEK: '2026-W50',
  };
  const ctx = loadCodeGs(sheets, props);
  const RealDate = Date;
  ctx.Date = class extends RealDate {
    constructor(...args) {
      super(...(args.length ? args : ['2026-12-26T12:00:00Z']));
    }
    static now() {
      return new RealDate('2026-12-26T12:00:00Z').getTime();
    }
  };
  ctx.Utilities.formatDate = (d) => {
    const dt = d instanceof Date ? d : new Date(d);
    const y = dt.getUTCFullYear();
    const m = String(dt.getUTCMonth() + 1).padStart(2, '0');
    const day = String(dt.getUTCDate()).padStart(2, '0');
    return `${y}-${m}-${day}`;
  };

  // Evaluate in 2026-W52 (real clock is 2026-12-26 -> 2026-W52)
  const get1 = JSON.parse(ctx.doGet({ parameter: { token: 'secret-test-token' } }).getContent());
  assert.equal(get1.ok, true);
  assert.equal(get1.workout.weekPatternMode, 'ABA'); // W50 ended on B -> starts on A!
  assert.equal(get1.workout.freezes, 1); // 0-session W51 consumed 1 freeze (2 -> 1)
  assert.equal(get1.workout.streak, 4); // streak preserved by freeze

  // Log 4 sessions in current week (A, B, A, B): 2 -> streak 5; 3 -> freeze 2 (+1); 4 -> freeze 3 (+2 total)
  const postDay = (day) => JSON.parse(
    ctx.doPost({
      postData: { contents: JSON.stringify({ token: 'secret-test-token', action: 'finish_workout', day, exercises: [] }) },
    }).getContent()
  );

  const r1 = postDay('A');
  assert.equal(r1.workout.weekTier.tier, 1);
  assert.equal(r1.workout.streak, 4);
  assert.equal(r1.workout.freezes, 1);

  const r2 = postDay('B');
  assert.equal(r2.workout.weekTier.tier, 2);
  assert.equal(r2.workout.streak, 5);
  assert.equal(r2.workout.freezes, 1);
  assert.equal(r2.workout.nextWeekStartDay, 'A'); // moderate 2-day A->B ends on B -> next week starts A

  const r3 = postDay('A');
  assert.equal(r3.workout.weekTier.tier, 3);
  assert.equal(r3.workout.freezes, 2); // +1 freeze
  assert.equal(r3.workout.bonusDay, 'B'); // 4th bonus is opposite of A
  assert.equal(r3.workout.nextWeekStartDay, 'B'); // 3-day ABA ends on A -> next week starts B

  const r4 = postDay('B');
  assert.equal(r4.workout.weekTier.tier, 4);
  assert.equal(r4.workout.freezes, 3); // +2 freezes total (1 + 2 = 3)
  assert.equal(r4.workout.nextWeekStartDay, 'A'); // 4-day ABAB ends on B -> next week starts A
});

test('study sync persists audioDone/mediaWatched/newsRead flags and returns fresh studySnapshot on quiz pass', () => {
  const sheets = defaultSheets();
  const ctx = loadCodeGs(sheets, { STUDYHUB_TOKEN: 'secret-test-token' });

  const f1 = JSON.parse(
    ctx.doPost({
      postData: { contents: JSON.stringify({ token: 'secret-test-token', action: 'save_study_flag', kind: 'audioDone', key: '[B-Ch.2]', value: true, rowIndex: 3 }) },
    }).getContent()
  );
  assert.equal(f1.ok, true);
  assert.equal(f1.studyFlags.audioDone['[B-Ch.2]'], true);
  assert.equal(sheets.Sprint_Lessons_Log._rows[2][3], 'TRUE');

  const f2 = JSON.parse(
    ctx.doPost({
      postData: { contents: JSON.stringify({ token: 'secret-test-token', action: 'save_study_flag', kind: 'mediaWatched', key: 'https://yt/1', value: true }) },
    }).getContent()
  );
  assert.equal(f2.studyFlags.mediaWatched['https://yt/1'], true);

  const f3 = JSON.parse(
    ctx.doPost({
      postData: { contents: JSON.stringify({ token: 'secret-test-token', action: 'save_study_flag', kind: 'newsRead', key: 'n1', value: true }) },
    }).getContent()
  );
  assert.equal(f3.studyFlags.newsRead.n1, true);

  const get1 = JSON.parse(ctx.doGet({ parameter: { token: 'secret-test-token' } }).getContent());
  assert.equal(get1.currentLesson.audio_done, true);
  assert.equal(get1.studyFlags.mediaWatched['https://yt/1'], true);
  assert.equal(get1.studyFlags.newsRead.n1, true);

  const passRes = JSON.parse(
    ctx.doPost({
      postData: {
        contents: JSON.stringify({
          token: 'secret-test-token',
          lessonCode: '[B-Ch.2]',
          rowIndex: 3,
          scorePct: 100,
          answers: [{ question_id: 'q2', score: 1 }],
        }),
      },
    }).getContent()
  );
  assert.equal(passRes.ok, true);
  assert.ok(passRes.studySnapshot);
  assert.equal(passRes.studySnapshot.currentLesson, null);
  assert.equal(passRes.studySnapshot.progressPct, 100);
});

test('doGet auto-syncs StudyHub_Contract on version bump and queue_missed_bank_push updates one persistent Weak-Spots Doc', () => {
  const sheets = defaultSheets();
  const props = { STUDYHUB_TOKEN: 'secret-test-token' };
  const ctx = loadCodeGs(sheets, props);

  const getRes = JSON.parse(ctx.doGet({ parameter: { token: 'secret-test-token' } }).getContent());
  assert.equal(getRes.ok, true);
  const contractRow = sheets.Gemini_Updated_Data._rows.find((r) => r[0] === 'StudyHub_Contract');
  assert.ok(contractRow);

  const push1 = JSON.parse(ctx.doPost({
    postData: { contents: JSON.stringify({ token: 'secret-test-token', action: 'queue_missed_bank_push' }) },
  }).getContent());
  const push2 = JSON.parse(ctx.doPost({
    postData: { contents: JSON.stringify({ token: 'secret-test-token', action: 'queue_missed_bank_push' }) },
  }).getContent());

  assert.equal(push1.ok, true);
  assert.equal(push1.missedBankSyncStatus, 'PENDING_PUSH');
  assert.ok(push1.weakSpotsDocUrl);
  assert.equal(push1.weakSpotsDocUrl, push2.weakSpotsDocUrl);
  assert.equal(Object.keys(ctx.DocumentApp._docs).length, 1);
});

test('maybeGenerateMissingLesson_ reports NO_KEY when missing and enforces 3/day free-tier cap', () => {
  const sheets = defaultSheets();
  sheets.Sprint_Lessons_Log._rows[2][4] = '[]'; // Empty quizQuestions triggers fallback
  const propsNoKey = { STUDYHUB_TOKEN: 'secret-test-token' };
  const ctxNoKey = loadCodeGs(sheets, propsNoKey);
  const resNoKey = JSON.parse(ctxNoKey.doGet({ parameter: { token: 'secret-test-token' } }).getContent());
  assert.equal(resNoKey.fallbackInfo.status, 'NO_KEY');
  assert.equal(resNoKey.fallbackInfo.hasKey, false);

  const propsCapped = {
    STUDYHUB_TOKEN: 'secret-test-token',
    GEMINI_API_KEY: 'AIzaTestFreeKey',
    GEMINI_FALLBACK_USAGE: JSON.stringify({ date: '2026-12-17', count: 3, lastAtMs: 1 }),
  };
  const ctxCapped = loadCodeGs(sheets, propsCapped);
  const resCapped = JSON.parse(ctxCapped.doGet({ parameter: { token: 'secret-test-token' } }).getContent());
  assert.equal(resCapped.fallbackInfo.status, 'DAILY_CAP');
  assert.equal(resCapped.fallbackInfo.usedToday, 3);
});

test('upsert_study_content updates Sprint_Lessons_Log, Short_Primers, and [Owner: Standard_Study] keys', () => {
  const sheets = defaultSheets();
  sheets.Sprint_Lessons_Log._rows[0].push('Study_Material');
  sheets.Short_Primers = createMockSheet([
    ['Primer_Code', 'Title', 'Summary', 'Study_Material', 'Status', 'Quiz_Questions'],
  ]);
  const ctx = loadCodeGs(sheets, { STUDYHUB_TOKEN: 'secret-test-token' });

  const res = JSON.parse(ctx.doPost({
    postData: {
      contents: JSON.stringify({
        token: 'secret-test-token',
        action: 'upsert_study_content',
        sprintLesson: {
          lessonCode: '[B-Ch.2]',
          studyMaterial: '## 0. Plain-English Foundation\nUpdated theory.',
          quizQuestions: [{ id: 'q1', type: 'single_select', prompt: 'Why?', options: [{ id: 'a', text: 'Yes' }], correct_ids: ['a'] }],
        },
        shortPrimer: {
          primerCode: '[Primer-99]',
          title: 'HTTP Caching',
          summary: 'ETags & TTLs',
          studyMaterial: '## 0. Plain-English Foundation\nPrimer text.',
          status: 'Pending',
          appendIfMissing: true,
        },
        geminiKeys: {
          Tech_News_Digest: [{ code: '[N-1]', title: 'Iceberg 1.8', summary: 'Compaction improvements.' }],
          HSF_MAD_Pulse: 'should_be_ignored',
        },
      }),
    },
  }).getContent());

  assert.equal(res.ok, true);
  assert.ok(res.updated.includes('Sprint_Lessons_Log:row_3'));
  assert.ok(res.updated.includes('Short_Primers:appended_[Primer-99]'));
  assert.ok(res.updated.includes('Gemini_Updated_Data:Tech_News_Digest'));
  assert.ok(!res.updated.some((u) => u.includes('HSF_MAD_Pulse')));
  assert.equal(res.studySnapshot.currentLesson.studyMaterial, '## 0. Plain-English Foundation\nUpdated theory.');
  assert.equal(res.studySnapshot.newsDigest.length, 1);
});

test('FSRS spacing advances MISSED_BANK interval 1d -> 3d -> 7d on pass and skips future-due items', () => {
  const sheets = defaultSheets();
  const ctx = loadCodeGs(sheets, { STUDYHUB_TOKEN: 'secret-test-token' });

  // Resolve row 4 (MISSED_BANK) -> advances 1d -> 3d with future dueDate
  const drillPass = JSON.parse(ctx.doPost({
    postData: {
      contents: JSON.stringify({
        token: 'secret-test-token',
        mode: 'missed_drill',
        answers: [{ missedRowIndex: 4, score: 1 }],
      }),
    },
  }).getContent());
  assert.equal(drillPass.ok, true);
  assert.match(sheets.Sprint_Lessons_Log._rows[3][6], /\[FSRS:3d\|due:\d{4}-\d{2}-\d{2}\]/);

  // Set row 4 back to Open with a future dueDate (2099-01-01) -> should NOT interleave into [B-Ch.2]
  sheets.Sprint_Lessons_Log._rows[3][2] = 'Open';
  sheets.Sprint_Lessons_Log._rows[3][6] = '2026-12-17T10:00:00Z | [FSRS:3d|due:2099-01-01]';
  const getFuture = JSON.parse(ctx.doGet({ parameter: { token: 'secret-test-token' } }).getContent());
  assert.equal(getFuture.currentLesson.recapCount, 0);
});

test('workout tracks lastLoggedReps, 3-session stall deloadSuggested, and deload note', () => {
  const sheets = defaultSheets();
  sheets.Workout_Log = createMockSheet([['Timestamp', 'Day', 'Exercises_JSON', 'Notes']]);
  sheets.Workout_Plan = createMockSheet([
    ['Day', 'Order', 'Exercise', 'Sets', 'Reps', 'Weight_kg', 'Step_kg', 'Notes'],
    ['A', 1, 'Db romDeadlift', 3, 12, 14, 1, '3x8-15'],
    ['A', 2, 'seat inc ohp', 3, 10, 12, 1, '3x8-15'],
  ]);
  sheets.Workout_History = createMockSheet([
    ['Timestamp', 'Week', 'Day', 'Exercise', 'Sets_Done', 'Reps', 'Weight_kg', 'Delta_kg'],
    ['2026-12-10T10:00:00Z', '2026-W50', 'A', 'Db romDeadlift', 3, 12, 14, 0],
    ['2026-12-12T10:00:00Z', '2026-W50', 'A', 'Db romDeadlift', 3, 12, 14, 0],
    ['2026-12-14T10:00:00Z', '2026-W51', 'A', 'Db romDeadlift', 3, 12, 14, 0],
    ['2026-12-10T10:00:00Z', '2026-W50', 'A', 'seat inc ohp', 3, 10, 12, 0],
    ['2026-12-12T10:00:00Z', '2026-W50', 'A', 'seat inc ohp', 3, 10, 12, 0],
    ['2026-12-14T10:00:00Z', '2026-W51', 'A', 'seat inc ohp', 3, 10, 12, 0],
  ]);
  const ctx = loadCodeGs(sheets, { STUDYHUB_TOKEN: 'secret-test-token' });
  const getRes = JSON.parse(ctx.doGet({ parameter: { token: 'secret-test-token' } }).getContent());
  assert.equal(getRes.workout.exercisesA[0].lastLoggedReps, 12);
  assert.equal(getRes.workout.exercisesA[0].stallCount, 3);
  assert.equal(getRes.workout.deloadSuggested, true);
  assert.deepEqual(getRes.workout.stalledExercises, ['Db romDeadlift', 'seat inc ohp']);

  const finRes = JSON.parse(ctx.doPost({
    postData: {
      contents: JSON.stringify({
        token: 'secret-test-token',
        action: 'finish_workout',
        day: 'A',
        deload: true,
        exercises: [{ rowIndex: 2, exercise: 'Db romDeadlift', sets: 2, reps: 12, weightKg: 14, done: true }],
      }),
    },
  }).getContent());
  assert.equal(finRes.ok, true);
  const logRows = sheets.Workout_Log._rows;
  assert.match(logRows[logRows.length - 1][3], /Deload \(2 sets\)/);
});

test('undo_workout_day cleans matching Workout_History rows and reconciles lastDate/streak/freezes; rest-day finisher edit updates latest row plan across weeks', () => {
  const sheets = defaultSheets();
  sheets.Workout_Plan = createMockSheet([
    ['Day', 'Order', 'Exercise', 'Sets', 'Reps', 'Weight_kg', 'Step_kg', 'Notes'],
    ['A', 1, 'RDL', 3, 10, 50, 2, ''],
    ['A', 2, 'OHP', 3, 10, 20, 1, ''],
    ['A', 3, 'Squat', 3, 10, 40, 2, ''],
    ['A', 4, 'Pulldown', 3, 10, 45, 2, ''],
    ['A', 5, 'Side Hip Dip', 3, 12, 0, 1, ''],
    ['A', 6, 'Bent Fly', 3, 12, 6, 1, ''],
  ]);
  // Seed a prior-week (2026-W50) partial session where last 2 exercises were left undone
  const priorExercises = [
    { rowIndex: 2, exercise: 'RDL', sets: 3, reps: 10, weightKg: 50, done: true },
    { rowIndex: 3, exercise: 'OHP', sets: 3, reps: 10, weightKg: 20, done: true },
    { rowIndex: 4, exercise: 'Squat', sets: 3, reps: 10, weightKg: 40, done: true },
    { rowIndex: 5, exercise: 'Pulldown', sets: 3, reps: 10, weightKg: 45, done: true },
    { rowIndex: 6, exercise: 'Side Hip Dip', sets: 3, reps: 12, weightKg: 0, done: false },
    { rowIndex: 7, exercise: 'Bent Fly', sets: 3, reps: 12, weightKg: 6, done: false },
  ];
  sheets.Workout_Log = createMockSheet([
    ['Timestamp', 'Day', 'Exercises_JSON', 'Notes'],
    ['2026-12-13T10:00:00.000Z', 'A', JSON.stringify(priorExercises), ''],
  ]);
  sheets.Workout_History = createMockSheet([
    ['Timestamp', 'Week', 'Day', 'Exercise', 'Sets_Done', 'Reps', 'Weight_kg', 'Delta_kg'],
  ]);

  const props = { STUDYHUB_TOKEN: 'secret-test-token', WORKOUT_FREEZES: '2', WORKOUT_STREAK: '3' };
  const ctx = loadCodeGs(sheets, props);
  ctx.Utilities.formatDate = (d) => {
    const dt = d instanceof Date ? d : new Date(d);
    return `${dt.getUTCFullYear()}-${String(dt.getUTCMonth() + 1).padStart(2, '0')}-${String(dt.getUTCDate()).padStart(2, '0')}`;
  };

  // Finish the last 2 exercises on the prior-week latest row (cross-week Sunday->Monday rest-day finisher edit)
  const completedFinishers = priorExercises.map((ex, i) => (
    i >= 4 ? Object.assign({}, ex, { reps: 13, weightKg: i === 5 ? 7 : 0, done: true }) : ex
  ));
  const finEdit = JSON.parse(ctx.doPost({
    postData: {
      contents: JSON.stringify({
        token: 'secret-test-token',
        action: 'update_workout_session',
        weekKey: '2026-W50',
        slotIndex: 0,
        logRowIndex: 2,
        day: 'A',
        exercises: completedFinishers,
      }),
    },
  }).getContent());
  assert.equal(finEdit.ok, true);
  // Latest row edit syncs updated reps/kg to Workout_Plan without changing lastDate!
  assert.equal(sheets.Workout_Plan._rows[5][4], 13);
  assert.equal(sheets.Workout_Plan._rows[6][5], 7);
  assert.equal(finEdit.workout.lastDate, '2026-12-13');

  // Now simulate accidental double-sync today in current week -> undo both -> Workout_History & props cleanly roll back
  const curWk = finEdit.workout.currentWeekKey;
  const sync1 = JSON.parse(ctx.doPost({
    postData: {
      contents: JSON.stringify({
        token: 'secret-test-token',
        action: 'finish_workout',
        day: 'B',
        exercises: [{ rowIndex: 2, exercise: 'RDL', sets: 3, reps: 10, weightKg: 50, done: true }],
      }),
    },
  }).getContent());
  const sync2 = JSON.parse(ctx.doPost({
    postData: {
      contents: JSON.stringify({
        token: 'secret-test-token',
        action: 'finish_workout',
        day: 'A',
        exercises: [{ rowIndex: 2, exercise: 'RDL', sets: 3, reps: 10, weightKg: 50, done: true }],
      }),
    },
  }).getContent());
  assert.equal(sync1.ok, true);
  assert.equal(sync2.workout.sessionsThisWeek, 2);
  assert.equal(sheets.Workout_History._rows.length, 3); // header + 2 logged entries
  assert.equal(props.WORKOUT_STREAK, '4');

  // Undo both mistaken syncs from highest slot index down to 0
  const undo2 = JSON.parse(ctx.doPost({
    postData: { contents: JSON.stringify({ token: 'secret-test-token', action: 'undo_workout_day', weekKey: curWk, slotIndex: 1 }) },
  }).getContent());
  const undo1 = JSON.parse(ctx.doPost({
    postData: { contents: JSON.stringify({ token: 'secret-test-token', action: 'undo_workout_day', weekKey: curWk, slotIndex: 0 }) },
  }).getContent());
  assert.equal(undo2.ok, true);
  assert.equal(undo1.workout.sessionsThisWeek, 0);
  assert.equal(undo1.workout.lastDate, '2026-12-13');
  assert.equal(props.WORKOUT_LAST_DATE, '2026-12-13');
  assert.equal(props.WORKOUT_STREAK, '3');
  assert.equal(sheets.Workout_History._rows.length, 1); // accidental history rows cleaned up
});

test('upload_lesson_audio saves MP3 to Drive, keeps audio for open misses, and prunes 14d after checkoff', () => {
  const sheets = defaultSheets();
  const props = { STUDYHUB_TOKEN: 'secret-test-token' };
  const ctx = loadCodeGs(sheets, props);
  const up1 = JSON.parse(ctx.doPost({
    postData: {
      contents: JSON.stringify({
        token: 'secret-test-token',
        action: 'upload_lesson_audio',
        lessonCode: '[B-Ch.2]',
        fileName: 'B_Ch_2.mp3',
        audioBase64: Buffer.from('fake-mp3-bytes').toString('base64'),
      }),
    },
  }).getContent());

  assert.equal(up1.ok, true);
  assert.match(up1.audioUrl, /^https:\/\/drive\.google\.com\/file\/d\/audio_2\/view$/);
  assert.equal(up1.studySnapshot.currentLesson.audioUrl, up1.audioUrl);
  const audioFolder = ctx.DriveApp.getFoldersByName('StudyHub_Audio').next();
  assert.equal(audioFolder.getFilesByName('_README_MANIFEST.md').hasNext(), true);

  const getRes = JSON.parse(ctx.doGet({ parameter: { token: 'secret-test-token' } }).getContent());
  assert.equal(getRes.currentLesson.audioUrl, up1.audioUrl);

  // Mark [B-Ch.2] Done, but row 4 still has Open MISSED_BANK:[B-Ch.2]:q2 -> audio_1 is KEPT for failure state
  sheets.Sprint_Lessons_Log._rows[2][2] = 'Done';
  const up2 = JSON.parse(ctx.doPost({
    postData: {
      contents: JSON.stringify({
        token: 'secret-test-token',
        action: 'upload_lesson_audio',
        lessonCode: '[B-Finisher]',
        fileName: 'B_Finisher.mp3',
        audioBase64: Buffer.from('fake-mp3-2').toString('base64'),
      }),
    },
  }).getContent());
  assert.equal(up2.prunedCount, 0);

  // Resolve the missed item -> checkedAt starts today -> still KEPT before 14 days
  sheets.Sprint_Lessons_Log._rows[3][2] = 'Resolved';
  const up3 = JSON.parse(ctx.doPost({
    postData: {
      contents: JSON.stringify({
        token: 'secret-test-token',
        action: 'upload_lesson_audio',
        lessonCode: '[B-Finisher]',
        fileName: 'B_Finisher_2.mp3',
        audioBase64: Buffer.from('fake-mp3-3').toString('base64'),
      }),
    },
  }).getContent());
  assert.equal(up3.prunedCount, 0);

  // Simulate checkoff + resolution 15 days ago -> next upload prunes audio_1
  const checkedMap = JSON.parse(props.AUDIO_CHECKED_AT);
  checkedMap[up1.audioUrl] = Date.now() - 15 * 86400000;
  props.AUDIO_CHECKED_AT = JSON.stringify(checkedMap);
  const up4 = JSON.parse(ctx.doPost({
    postData: {
      contents: JSON.stringify({
        token: 'secret-test-token',
        action: 'upload_lesson_audio',
        lessonCode: '[B-Finisher]',
        fileName: 'B_Finisher_3.mp3',
        audioBase64: Buffer.from('fake-mp3-4').toString('base64'),
      }),
    },
  }).getContent());
  assert.equal(up4.prunedCount, 1);
});
