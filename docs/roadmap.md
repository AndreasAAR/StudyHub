# StudyHub — Roadmap

## Guiding Principle
StudyHub is strictly a **personal learning app for concepts, books, and tools**. Study material may be inspired by general concepts and tools from the work tech stack, but internal project architecture, schemas, briefings, and employer/HSF specifics are permanently out of scope to eliminate exposure risk.

## Completed (V1)
- [x] Thin Google Apps Script bridge (`Code.gs`) with fail-closed `STUDYHUB_TOKEN` auth and strict study-tab allowlist.
- [x] Single-file mobile-first PWA (`index.html`) with Progress Header, Lesson Card, NotebookLM link, `audio_done` tracking, and `localStorage` offline sync queue.
- [x] One-card-per-screen quiz supporting `single_select`, `multi_select` (shuffled options + exact-set grading), and `open_ended` self-graded rubric reveal (`>= 80%` pass threshold, 5–10 question sets).
- [x] Automated unit test suite (`tests/code_gs.test.js`).

## Next
- [ ] Publish `StudyHub` to GitHub Pages (`main` / root) and connect live `STUDYHUB_TOKEN` + `/exec` URL.
- [ ] Add GitHub Actions CI workflow (`.github/workflows/test.yml`) to run `node --test tests/code_gs.test.js` on push/PR.
- [ ] Optional: Dedicated `MISSED_BANK:` drill mode & `[B-Finisher]` / `[Px-Block.N]` exam gate UI.

## Explicit Non-Goals
- No work briefings, employer/project specifics, or work-related tabs.
- No runtime LLM grading or TTS/MP3 pipeline in this repo.
- No secrets, tokens, or deployment URLs committed to Git.
