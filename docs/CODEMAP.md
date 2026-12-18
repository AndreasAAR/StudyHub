# StudyHub — Code Map

## Repository Layout
- `Code.gs` — Google Apps Script Web App bound to `💪 Daily Routines Streaks`:
  - **Auth & Tab Isolation (`checkAuth_`, `getAllowedSheet_`):** Fail-closed `STUDYHUB_TOKEN` check (stored in Apps Script `ScriptProperties`) on `doGet` and `doPost`. Strict allowlist permitting only `Sprint_Lessons_Log`, `Short_Primers`, `Gemini_Updated_Data` (`[Owner: Standard_Study]` rows only), `Portfolio_Projects_Tracker`, `STUDY_TODOS`, `Tech_Curriculum_Tracker`, `SK_Tech_Medical_Tracker`, `_Human_Study_Routine`, and `Streak_Goals:` (`Study` and `Duolingo` rows only); all other tabs are denied.
  - `doGet(e)` — Returns `activeArc`, `activeBookPipeline`, `progressPct`, `visualRotationIndex`, `currentLesson`, `quizQuestions` (with Day B failed-only filtering for `STICKING_POINT` recaps), `missedBank`, `stickingPoints`, `notebookUrl`, `mediaSlot`, `mediaRecommendations`, `managedCourses` (ongoing DeepLearning.AI / managed courses from `Tech_Curriculum_Tracker`), `shortPrimers` (active primer lesson, questions, and primer media recommendations), `newsDigest` (from `Tech_News_Digest` / `Cadence_Tech_News_Pulse`), and `habits`.
  - `doPost(e)` — Accepts `text/plain;charset=utf-8` JSON payload; updates `Sprint_Lessons_Log` (or `Short_Primers` when `mode === 'primer'`), auto-clears `Study_Material` on `Passed` (`>= 80%`), appends permanent `MISSED_BANK:` rows for core items scoring `< 1.0`, and updates `Streak_Goals:` when `scorePct >= 80`.
- `index.html` — Single-file mobile-first PWA:
  - Progress header (`activeArc`, Arc %, `MISSED_BANK:` count, `STICKING_POINT` count `/3`, Study streak).
  - Mode switcher (`Core Study` | `Short Primers` | `Tech News`) keeping core book/arc study separate from generalized tooling & principles primers and tech news digests.
  - Core Study card (canonical lesson code, Day A/B badge, `Open NotebookLM` button, `audio_done` checkbox, collapsible `Study_Material` theory drawer with Mermaid diagram rendering, inline YouTube embeds + Podcast picks, and Ongoing Courses / DeepLearning.AI prompt list).
  - Short Primers card (active `[Primer-*]` lesson, tooling/principles summary, collapsible `Study_Material` theory drawer with Mermaid diagram rendering, Primer Quiz launcher, and Primer Video & Podcast recommendations).
  - Tech News view (`[N-D.N]` / `Tech_News_Digest` articles with readable summaries, external source links, and local `Mark Read` state).
  - One-card-per-screen quiz supporting `single_select`, `multi_select` (exact-set grading + Fisher-Yates option shuffle keyed by `id`), and `open_ended` self-graded rubric reveal (`Got it (1.0)` / `Missed it (0.0)`), with `localStorage` offline queue (`studyhub_sync_queue`).
- `tests/code_gs.test.js` — Node built-in `node:test` suite verifying `Code.gs` fail-closed token auth, allowlist tab isolation, `[Owner: Standard_Study]` filtering, Day B failed-only `STICKING_POINT` filtering, `MISSED_BANK:` appends, and `Streak_Goals:` updates.
- `docs/roadmap.md` — Planned milestones and explicit security/scope boundaries.
