#!/usr/bin/env python3
"""Fetch Nico's latest cloud progress from Google Apps Script and update INITIAL_SNAPSHOT in plan/學習進度總覽.html."""

import datetime
import json
import re
import sys
import urllib.request
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path

API_QUIZ = "https://script.google.com/macros/s/AKfycbxtLSvq9YSI6ap7M7HOgCYKHvzV3hCNrb-sm6vZs8sX6MTIN6fvoPbH7dJVAUydqadK/exec"
API_PLAN = "https://script.google.com/macros/s/AKfycbxYrAzSDAAw6Tmoec9sIpvXcZNZzE6G-JW192QHbjaNB9v6qWMj8q-DmTrlk1C53MUx/exec"
STUDENT = "Nico"
TZ_TW = datetime.timezone(datetime.timedelta(hours=8))

REPO_ROOT = Path(__file__).resolve().parent.parent
DASHBOARD_PATH = REPO_ROOT / "plan" / "學習進度總覽.html"


def post(url: str, body: dict) -> dict:
    req = urllib.request.Request(
        url,
        data=json.dumps(body).encode("utf-8"),
        headers={"Content-Type": "text/plain; charset=utf-8"},
        method="POST",
    )
    with urllib.request.urlopen(req, timeout=25) as resp:
        return json.loads(resp.read().decode("utf-8"))


def fetch_quiz(qid: str):
    try:
        r = post(API_QUIZ, {"action": "quiz_get", "student": STUDENT, "quizId": qid})
        if r.get("ok") and r.get("data") and r["data"].get("exists"):
            return qid, r["data"]
    except Exception as exc:
        print(f"Warn: failed to fetch quiz {qid}: {exc}", file=sys.stderr)
    return qid, None


def main() -> int:
    html = DASHBOARD_PATH.read_text(encoding="utf-8")
    qids = re.findall(r'id:\s*"([^"]+)"', html)
    print(f"Found {len(qids)} quiz IDs in dashboard.")

    vocab = post(API_PLAN, {"action": "get", "student": STUDENT})
    plan = post(API_PLAN, {"action": "plan_get", "student": STUDENT})
    scope = post(API_QUIZ, {"action": "quiz_get", "student": STUDENT, "quizId": "plan_115_1_final_scope"})
    videos = post(API_QUIZ, {"action": "quiz_get", "student": STUDENT, "quizId": "plan_115_1_final_videos"})

    if not (vocab.get("ok") and plan.get("ok") and scope.get("ok") and videos.get("ok")):
        print("Error: one or more primary cloud endpoints returned not-ok; aborting update.", file=sys.stderr)
        return 1

    quizzes = {}
    with ThreadPoolExecutor(max_workers=10) as ex:
        for qid, data in ex.map(fetch_quiz, qids):
            if data:
                quizzes[qid] = data

    now_tw = datetime.datetime.now(TZ_TW).strftime("%Y-%m-%d %H:%M")
    new_snap = {
        "capturedAt": now_tw,
        "vocab": (vocab.get("data") or {}).get("state", {}),
        "plan": (plan.get("data") or {}).get("state", {}),
        "scope": (scope.get("data") or {}).get("state", {}),
        "videos": (videos.get("data") or {}).get("state", {}),
        "quizzes": quizzes,
    }

    # Compare against existing snapshot (excluding capturedAt) to avoid noisy empty commits
    m = re.search(r"const INITIAL_SNAPSHOT = (\{.*?\});", html, flags=re.S)
    if not m:
        print("Error: INITIAL_SNAPSHOT marker not found.", file=sys.stderr)
        return 1

    try:
        old_snap = json.loads(m.group(1))
    except json.JSONDecodeError:
        old_snap = {}

    old_cmp = {k: v for k, v in old_snap.items() if k != "capturedAt"}
    new_cmp = {k: v for k, v in new_snap.items() if k != "capturedAt"}

    v_days = [k for k, v in (new_snap["vocab"].get("daysDone") or {}).items() if isinstance(v, dict) and v.get("done")]
    p_days = [k for k, v in (new_snap["plan"].get("days") or {}).items() if isinstance(v, dict) and v.get("done")]
    s_done = [k for k, v in (new_snap["scope"].get("flashKnown") or {}).items() if isinstance(v, dict) and v.get("known")]
    vid_done = [k for k, v in (new_snap["videos"].get("flashKnown") or {}).items() if isinstance(v, dict) and v.get("known")]
    print(f"Fetched @ {now_tw} (UTC+8): vocab={len(v_days)}/42, plan={len(p_days)}/42, scope={len(s_done)}/61, videos={len(vid_done)}/75, quizzes={len(quizzes)}")

    if old_cmp == new_cmp:
        print("No progress change since last snapshot; skipping file write.")
        return 0

    snap_json = json.dumps(new_snap, ensure_ascii=False)
    updated_html, count = re.subn(
        r"const INITIAL_SNAPSHOT = \{.*?\};",
        lambda _: f"const INITIAL_SNAPSHOT = {snap_json};",
        html,
        count=1,
        flags=re.S,
    )
    if count != 1:
        print("Error: failed to replace INITIAL_SNAPSHOT.", file=sys.stderr)
        return 1

    DASHBOARD_PATH.write_text(updated_html, encoding="utf-8")
    print("Updated plan/學習進度總覽.html successfully.")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
