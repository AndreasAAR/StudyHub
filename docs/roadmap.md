# StudyHub — Roadmap & Backlog

## Guiding Principle
StudyHub is strictly a **personal learning & workout app for concepts, books, and tools**. Study material may cover general open-source Data Engineering, Software, and Infrastructure topics, but internal employer/work schemas, briefings, and secrets are permanently out of scope.

---

## Completed
- [x] Google Apps Script bridge (`Code.gs`) with fail-closed `STUDYHUB_TOKEN` auth, strict tab allowlist, and `clasp` deploy script.
- [x] Mobile-first PWA (`index.html`, `sw.js`) with Book/Theory, Projects, Tooling Primers, Tech News, Streak/Freezes, Duolingo/Khan/Cert checkoffs, and yellow/green tab status indicators.
- [x] One-card-per-screen quiz (`single_select`, `multi_select`, `open_ended`), `MISSED_BANK:`, `[B-Finisher]` Exam Gate, and single persistent `[Weak-Spots]` Google Doc sync.
- [x] ABA/BAB Workout Mode with superset grouping, 1-tap double progression, warm-up buttons, bodyweight guards, rest-day readiness banner, 14d sick pause, and 1/week rotating form check.
- [x] Antigravity `StudyHub Daily Content` skill/automation + free-tier guarded `GEMINI_API_KEY` fallback (`3/day`).
- [x] Automated `node:test` suite (`tests/code_gs.test.js`) + GitHub Actions CI (`.github/workflows/test.yml`).

---

## App Backlog (Prioritized by ROI)
1. **Worked Examples & Warm-Up Friendly Material (`STUDYHUB_CONTRACT` `2026-12-30`):**
   - [x] Require `## 0. Plain-English Foundation` + `## 1. Worked Example (Step-by-Step Trace)` in every lesson to reduce working-memory load before quizzing.
   - [x] Add a dedicated **Missed-Concept Warm-Up** section (friendly YouTube explainer + NotebookLM Comic/Audio prompt) directly inside `MISSED_BANK:` drills so missed topics get a gentle visual/story warm-up before re-testing.
2. **Lightweight FSRS-Style Spacing on `MISSED_BANK:`:**
   - [x] Track `intervalDays` (`1d → 3d → 7d → 14d`) per missed item so cards resurface near optimal forgetting boundaries (Anki FSRS principle) instead of every single session.
3. **5-Item "Production Readiness" Checklist on Project Sprints (`[BP-D.*]` / `[TP-D.*]`):**
   - [x] Require checking off **Idempotent · Automated Tests/Contracts · Error/Rate-Limit Handling · Scheduled/Logged · Architecture Write-Up ("Messy Middle")** before completing a Project Sprint milestone.
4. **Parsons Problems / Code-Ordering & Use-Case Quiz Type (Pinned):**
   - [ ] Add a `parsons_order` / code-ordering question type (scrambled lines `A–E` to order + "why does line X order matter?") alongside use-case / worked-code quizzes so coding & DE concepts feel more engaging than pure ABCD multiple-choice.

---

## Curriculum & Book Queue Backlog
1. **Current Book:** Chip Huyen — *AI Engineering* (2025) → Project Sprint (`[BP-D.*]`).
2. **High-Priority IT & DE Theory Sprint (`[P1-D.*]` — 2nd-pass spaced review on top priorities):**
   - Context Engineering & Data Contracts (semantic layers, `dbt` contracts/freshness tests, PR review of AI-generated SQL).
   - Apache Iceberg internals (snapshots, compaction, REST catalog / Lakekeeper, schema evolution).
   - OpenShift / Kubernetes for DE (pods, jobs/CronJobs, RBAC, ConfigMaps/Secrets, debugging).
3. **Ranked Upcoming Books (3-Day Chapter Split `[B-Ch.N.1]` → `.2` → `.3`, ~30–35 min/day, 3–4 questions/day):**
   1. *Fundamentals of Data Engineering* (Joe Reis & Matt Housley) — highest-ROI end-to-end DE lifecycle vocabulary.
   2. *The Data Warehouse Toolkit* (Ralph Kimball) — core dimensional modeling, grain & SCD chapters (interview staple; skip repetitive industry chapters).
   3. *Data Engineering Design Patterns* (Bartosz Konieczny) — idempotency, backfilling, DLQs, schema evolution, batch/streaming patterns.
   4. *Software Design Patterns* (Python-idiomatic, e.g., *Architecture Patterns with Python*) — interfaces, adapters, DI & testable pipelines.
   5. *O'Reilly Semantic Engineering / Semantic Layer* book — ties Kimball metrics, `dbt`/MetricFlow & NL-to-SQL grounding together.
   - **Cadence:** News (`1–2×/wk`, yellow/green tab) & Khan (`1–2×/wk` checkoff) stay flexible; Project Sprints (`[BP-D.*]`/`[TP-D.*]`) run in 60–90 min weekend or between-arc blocks.
4. **Certifications (Sequential, Focused Blocks):**
   - *Now (light pass):* DeepLearning.AI Agentic AI (focus on harness/eval patterns).
   - *Dedicated 1-month sprint later:* **dbt Analytics Engineering Certification** (proctored).
   - *Planned after dbt:* **CNCF CKAD** (hands-on Kubernetes/OpenShift).

---

## Hiring-Ready Project Ideas & Hardware/Account Enablers

| Project Idea | Skills Demonstrated | Enablers / Hardware Warnings |
|---|---|---|
| **1. Sovereign Mini-Lakehouse (`API → DuckDB/Iceberg → dbt → FastAPI`)** | Real paginated API ingestion, idempotency, Iceberg snapshots, `dbt` data contracts & freshness tests, `pytest` | **100% Free locally** on your Windows PC (Python + DuckDB + MinIO/local S3 via Docker/Podman). No cloud card needed. |
| **2. OpenShift / K8s Data Job Runner** | Containerized `dbt`/Python CronJobs, Secrets/RBAC, readiness probes, structured failure alerts | **Free locally** with **Podman/Kind/k3d** (needs ~4–6 GB free RAM), or **Red Hat Developer Sandbox** (free 30-day renewable OpenShift cluster). |
| **3. Semantic Layer + Guarded NL-to-SQL Eval Harness** | Metric definitions (MetricFlow/YAML), LLM regression evals on golden test queries, zero-trust read-only SQL sandbox | **Free** with local DuckDB + existing free `GEMINI_API_KEY` (3–10 eval queries/run). |
| **4. CDC / Cache-Invalidation Demo (`Postgres → Redis → GraphQL/API`)** | Scoped Redis version keys (`org:id:ver`), TTL + write-through invalidation, load/latency benchmark | **100% Free locally** via Docker Compose (`postgres` + `redis`). Optional: ~50 SEK/mo EU VPS (Hetzner) only if you want a live public URL. |

---

## Explicit Non-Goals
- No work briefings, employer/project specifics, or internal schemas in this repo.
- No runtime LLM grading on `open_ended` questions (save free-tier API calls for missing lessons/primers).
- No secrets, tokens, or deployment URLs committed to Git.
