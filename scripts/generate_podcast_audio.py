"""Generate a ~20-minute 2-host American English podcast MP3 for a StudyHub lesson.

Uses Gemini 2.5 Flash to expand a lesson's studyMaterial into a structured
~3,200-word 4-part dialogue (Ava + Andrew), renders it via free edge-tts
(`en-US-AvaMultilingualNeural` & `en-US-AndrewMultilingualNeural`), and
uploads the MP3 to Google Drive via Code.gs (`upload_lesson_audio`).
"""

from __future__ import annotations

import argparse
import asyncio
import base64
import json
import os
import re
import urllib.parse
import urllib.request
from pathlib import Path

try:
    import truststore
    truststore.inject_into_ssl()
except ImportError:
    pass

import edge_tts

VOICES = {
    "Ava": "en-US-AvaMultilingualNeural",
    "Andrew": "en-US-AndrewMultilingualNeural",
}


def load_env_file(env_path: Path) -> dict[str, str]:
    """Load simple KEY=VALUE pairs from a local .env file without external deps."""
    vals: dict[str, str] = {}
    if not env_path.exists():
        return vals
    for raw in env_path.read_text(encoding="utf-8").splitlines():
        line = raw.strip()
        if not line or line.startswith("#") or "=" not in line:
            continue
        k, v = line.split("=", 1)
        vals[k.strip()] = v.strip().strip('"').strip("'")
    return vals


def http_json(url: str, method: str = "GET", payload: dict | None = None, timeout: int = 90) -> dict:
    """Perform a JSON HTTP request using urllib."""
    data = None
    headers = {"Accept": "application/json"}
    if payload is not None:
        data = json.dumps(payload).encode("utf-8")
        headers["Content-Type"] = "application/json; charset=utf-8"
    req = urllib.request.Request(url, data=data, headers=headers, method=method)
    with urllib.request.urlopen(req, timeout=timeout) as resp:
        return json.loads(resp.read().decode("utf-8"))


def pick_target_lesson(snapshot: dict, lesson_code: str | None) -> dict | None:
    """Select the requested lesson or the first pending lesson needing audio."""
    candidates: list[dict] = []
    if snapshot.get("currentLesson"):
        candidates.append(snapshot["currentLesson"])
    candidates.extend(snapshot.get("pendingLessons") or [])
    candidates.extend(snapshot.get("projectLessons") or [])
    sp = (snapshot.get("shortPrimers") or {}).get("lesson")
    if sp:
        candidates.append(sp)

    if lesson_code:
        target = lesson_code.strip().lower()
        for item in candidates:
            if str(item.get("code") or "").strip().lower() == target:
                return item
        return None

    for item in candidates:
        if item.get("studyMaterial") and not item.get("audioUrl") and not item.get("audio_done"):
            return item
    return None


def generate_dialogue_script(api_key: str, lesson: dict, target_minutes: int = 20) -> list[list[str]]:
    """Call Gemini 2.5 Flash to create a ~3,200-word 4-part 2-host dialogue."""
    target_words = max(1200, target_minutes * 160)
    code = lesson.get("code", "")
    title = lesson.get("title", "")
    material = str(lesson.get("studyMaterial") or "")[:18000]

    prompt = f"""You are writing a {target_minutes}-minute (~{target_words} words) educational two-host podcast script for one listener studying Data Engineering & AI Systems.

Hosts:
- "Ava": Curious, sharp co-host who asks clarifying "wait, why does that matter?" questions and keeps pacing grounded.
- "Andrew": Patient senior engineer who explains from first principles with everyday analogies and concrete code/SQL walkthroughs.

Lesson: {code} — {title}

Source Material:
{material}

Structure the {target_words}-word script into 4 substantial acts (do NOT rush or summarize superficially):
1. Plain-English Foundation & Core Analogy (~25%): Intuition before jargon; define every key term clearly.
2. Deep-Dive Mechanics & Edge Cases (~30%): How it actually works under the hood, failure modes, and invariants.
3. Worked Example Walkthrough (~25%): Step-by-step verbal trace of a concrete scenario/code/SQL pattern from the lesson.
4. Trade-offs, Pitfalls & Self-Check Recap (~20%): Common mistakes and 3 rapid-fire mental-check questions.

Rules:
- Zero filler hype ("mind-blowing!", "smash that subscribe"). Keep it warm, clear, and focused.
- Every turn should be 2–5 natural spoken sentences (no markdown bullets, no code fences, spell out symbols naturally like "SELECT star" or "O of N").
- Return ONLY a valid JSON array of [speaker, text] pairs where speaker is "Ava" or "Andrew".
Example: [["Ava", "Welcome back..."], ["Andrew", "Let's start with..."]]"""

    endpoint = (
        "https://generativelanguage.googleapis.com/v1beta/models/"
        f"gemini-2.5-flash:generateContent?key={urllib.parse.quote(api_key)}"
    )
    body = {
        "contents": [{"parts": [{"text": prompt}]}],
        "generationConfig": {
            "temperature": 0.6,
            "maxOutputTokens": 16384,
            "responseMimeType": "application/json",
        },
    }
    resp = http_json(endpoint, method="POST", payload=body, timeout=180)
    raw_text = (
        resp.get("candidates", [{}])[0]
        .get("content", {})
        .get("parts", [{}])[0]
        .get("text", "")
    ).strip()
    raw_text = re.sub(r"^```(?:json)?\s*|\s*```$", "", raw_text, flags=re.IGNORECASE).strip()
    turns = json.loads(raw_text)
    cleaned: list[list[str]] = []
    for pair in turns:
        if isinstance(pair, (list, tuple)) and len(pair) >= 2:
            spk = "Andrew" if str(pair[0]).strip().lower().startswith("andrew") else "Ava"
            txt = re.sub(r"\s+", " ", str(pair[1])).strip()
            if txt:
                cleaned.append([spk, txt])
    if not cleaned:
        raise ValueError("Gemini returned an empty dialogue array.")
    return cleaned


async def synthesize_mp3(turns: list[list[str]], out_path: Path, rate: str = "+6%") -> None:
    """Render all dialogue turns via edge-tts and concatenate into one MP3."""
    out_path.parent.mkdir(parents=True, exist_ok=True)
    chunks: list[bytes] = []
    for spk, txt in turns:
        voice = VOICES.get(spk, VOICES["Ava"])
        comm = edge_tts.Communicate(txt, voice, rate=rate)
        async for msg in comm.stream():
            if msg["type"] == "audio":
                chunks.append(msg["data"])
    out_path.write_bytes(b"".join(chunks))


def main() -> int:
    parser = argparse.ArgumentParser(description="Generate 20-min 2-host StudyHub podcast MP3.")
    parser.add_argument("--lesson-code", help="Specific lesson code, e.g. [B-Ch.4]")
    parser.add_argument("--minutes", type=int, default=20, help="Target duration in minutes (default: 20)")
    parser.add_argument("--out", help="Optional local output MP3 path")
    parser.add_argument("--no-upload", action="store_true", help="Skip uploading MP3 to Apps Script / Drive")
    args = parser.parse_args()

    repo_root = Path(__file__).resolve().parent.parent
    env = load_env_file(repo_root / ".env")
    studyhub_url = os.environ.get("STUDYHUB_URL") or env.get("STUDYHUB_URL", "")
    studyhub_token = os.environ.get("STUDYHUB_TOKEN") or env.get("STUDYHUB_TOKEN", "")
    gemini_key = os.environ.get("GEMINI_API_KEY") or env.get("GEMINI_API_KEY", "")

    if not studyhub_url or not studyhub_token:
        print("Missing STUDYHUB_URL or STUDYHUB_TOKEN in environment or StudyHub/.env")
        return 2
    if not gemini_key:
        print("Missing GEMINI_API_KEY in environment or StudyHub/.env")
        return 2

    sep = "&" if "?" in studyhub_url else "?"
    snap = http_json(f"{studyhub_url}{sep}token={urllib.parse.quote(studyhub_token)}")
    if not snap.get("ok"):
        print("StudyHub GET failed:", snap)
        return 1

    lesson = pick_target_lesson(snap, args.lesson_code)
    if not lesson:
        print("No pending lesson needing audio found.")
        return 0

    code = str(lesson.get("code") or "lesson")
    safe_name = re.sub(r"[^A-Za-z0-9._-]+", "_", code).strip("_") or "lesson"
    out_path = Path(args.out) if args.out else (repo_root / ".cache" / "audio" / f"{safe_name}.mp3")

    print(f"Generating {args.minutes}m dialogue for {code} ({lesson.get('title', '')})...")
    turns = generate_dialogue_script(gemini_key, lesson, target_minutes=args.minutes)
    word_count = sum(len(t[1].split()) for t in turns)
    print(f"Generated {len(turns)} turns (~{word_count} words). Synthesizing MP3...")

    asyncio.run(synthesize_mp3(turns, out_path))
    size_mb = out_path.stat().st_size / (1024 * 1024)
    print(f"Saved {out_path} ({size_mb:.2f} MB)")

    if not args.no_upload:
        b64 = base64.b64encode(out_path.read_bytes()).decode("ascii")
        up = http_json(
            studyhub_url,
            method="POST",
            payload={
                "token": studyhub_token,
                "action": "upload_lesson_audio",
                "lessonCode": code,
                "fileName": f"{safe_name}.mp3",
                "audioBase64": b64,
            },
            timeout=120,
        )
        print("Upload result:", json.dumps(up))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
