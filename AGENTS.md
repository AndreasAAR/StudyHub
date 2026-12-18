# StudyHub — Agent Instructions

## Purpose
Zero-cost, mobile-first PWA ("Study Hub") for daily personal study sessions (concepts, engineering books, and tools) backed by the `Daily Routines Streaks` Google Sheet via Google Apps Script (`Code.gs`).

## Scope & Security Boundary
- **Study Concepts & Tools Only:** Keep StudyHub strictly focused on personal learning (books, theory, engineering concepts, and tools). Study material may be inspired by general concepts and tools from your day-to-day tech stack, but **must never reference internal architecture, project names, schemas, or work/HSF specifics directly**. Keeping internal project context out of this public-facing web app eliminates data exposure risk.
- **No Secrets in Repo:** Never commit Apps Script `/exec` URLs, `STUDYHUB_TOKEN`, API keys, or tokens. Client settings live in `localStorage`; server secrets live in Apps Script `ScriptProperties`.

## Required Reading Before Changes
- [docs/CODEMAP.md](docs/CODEMAP.md) — File layout, sheet schema, and API contract.
- [docs/roadmap.md](docs/roadmap.md) — Planned milestones and explicit non-goals.

## Conventions
- Keep v1 minimal: `Code.gs` (Apps Script bridge) + `index.html` (single-file PWA with no build step).
- `doPost` requests must use `Content-Type: text/plain;charset=utf-8` to avoid CORS preflight `OPTIONS` failures on Google Apps Script.
- **Gemini Routine Coordination:** Whenever Sheet schemas, columns, or `Study_Material` formats change, proactively provide a copy-pasteable prompt for the user to send to their Gemini Routine. Store `Study_Material` only on active/pending lessons and auto-clear it on `Passed` to prevent Sheet bloat.
- Keep `docs/CODEMAP.md` and `docs/roadmap.md` in sync whenever files or scope change.
