"""Check the approved lesson, then stage one recording using the existing publication policy."""
from contextlib import redirect_stdout
from hashlib import sha256
from io import StringIO
from pathlib import Path
import json
from unittest.mock import patch
import shutil
import subprocess
import sys
from urllib.parse import urlsplit

sys.path.insert(0, str(Path("scripts").resolve()))
import recording_publication_filter as policy
import publish_zoom_recording_url_json as publication
import zoom_recording_url_list as catalog

month = "2026-12"
publication_root = Path("publication")
paths = [f"zoom_recording_urls_{month}.json", "zoom_recording_urls_latest.json"]
sources = [
    "scripts/zoomURL/zoom_recording_urls.py",
    "scripts/zoomURL/zoom_recording_url_list.py",
    "scripts/zoomURL/test_zoom_lesson_only.py",
]
mode = sys.argv[1]

def read(path):
    return json.loads(path.read_bytes())

def checked_candidate():
    schedule = read(publication_root / f"schedule_{month}.json")
    approved = [
        e for e in schedule
        if (e.get("date"), e.get("teacher"), e.get("groupKey"), str(e.get("room")))
        == ("2026-12-03", "\u5de5\u85e4", "hon_e4_A_arith", "3")
    ]
    if len(approved) != 1:
        raise ValueError("Unexpected approved lesson count")
    key = catalog.event_key(approved[0])
    if key != "2026-12-03|4:55\uff5e6:15|hon|hon_e4_A_arith|3":
        raise ValueError("The approved lesson moved")
    override = publication_root / f"zoom_recording_overrides_{month}.json"
    if override.exists():
        if read(override).get("entries", {}).get(key, {}).get("hidden") is True:
            raise ValueError("Matched a local publication restriction")

    release = publication_root / "recording_release.json"
    if release.exists() and any(
        key in rule.get("eventKeys", []) and rule.get("status") != "released"
        for rule in read(release).get("rules", [])
    ):
        raise ValueError("Matched a calendar release restriction")
    z = catalog.z
    event = approved[0]
    meeting_ids = z.load_meeting_ids()
    meeting_id = z.clean_meeting_id(z.meeting_id_for_event(event, meeting_ids) or "")
    if key in catalog.lessons_with_overlapping_meetings(schedule, meeting_ids):
        raise ValueError("The approved lesson's Zoom meeting is shared by overlapping lessons")
    if event not in z.relevant_events(schedule, month, meeting_ids):
        raise ValueError("The approved lesson does not meet existing eligibility")
    lesson_start, lesson_end = z.parse_lesson_window(event)
    day = lesson_start.date()
    try:
        with redirect_stdout(StringIO()):
            same_day = z.ZoomClient().list_account_recordings(day, day)
    except Exception as error:
        print(json.dumps({"zoomDayRead": False, "kind": type(error).__name__, "http": getattr(error, "code", None)}))
        raise
    direct = [rec for meeting in same_day
              if z.clean_meeting_id(str(meeting.get("id") or meeting.get("meeting_id") or "")) == meeting_id
              for rec in z.flatten_recordings(meeting_id, meeting)]
    print(json.dumps({"durationDiagnosis": [
        {"startOffset": (r.start_time - lesson_start).total_seconds() / 60,
         "endOffset": (r.end_time - lesson_end).total_seconds() / 60 if r.end_time else None,
         "completed": r.recording_completed, "lessonTopic": z.recording_topic_matches_event(event, r.topic),
         "nonLessonTopic": bool(z.NON_LESSON_TOPIC_RE.search(r.topic))}
         for r in direct]}))
    with patch.object(z, "fetch_recordings_for_events", return_value={meeting_id: direct}):
        generated = catalog.make_recording_json(month, schedule=[event])
    entry = generated["entries"].get(key) or {}
    url = urlsplit(entry.get("url", ""))
    if (
        entry.get("recordingCompleted") is not True or url.scheme != "https"
        or not url.hostname or not (url.hostname == "zoom.us" or url.hostname.endswith(".zoom.us"))
        or url.username or url.password or not url.path.startswith(("/rec/play/", "/rec/share/"))
        or not 20 <= entry.get("recordingDurationMinutes", 0) < 45
        or not 47 <= entry.get("startOffsetMinutes", -1) <= 51
    ):
        print(json.dumps({"completed": entry.get("recordingCompleted"), "duration": entry.get("recordingDurationMinutes"),
                          "offset": entry.get("startOffsetMinutes")}))
        raise ValueError("No verified partial recording for the target lesson")
    if mode == "stage":
        subprocess.run(["node", "scripts/zoomURL/encrypt_target.mjs"],
                       input=json.dumps({"key": key, "entry": entry}).encode("utf-8"), check=True)
        print(json.dumps({"verifiedTarget": True, "encryptedForCampusPolicyCheck": True}))
        raise SystemExit(0)
    try:
        rules = policy.load_rules()
    except Exception as error:
        print(json.dumps({"policyRead": False, "kind": type(error).__name__, "http": getattr(error, "code", None)}))
        raise
    target = {"date": "2026-12-03", "campus": "hon", "group": "hon_e4_A_arith"}
    for rule in rules:
        match = rule.get("match")
        if (
            (match and all(match.get(k) == v for k, v in target.items()))
            or (rule["status"] == "hidden" and (key in rule.get("eventKeys", [])
                or sha256(entry["url"].encode()).hexdigest() in rule.get("urlHashes", [])))
        ):
            raise ValueError("Use the existing review flow for this recording")
    checked = policy.apply_payload({"entries": {key: dict(entry)}}, rules)["entries"][key]
    if checked.get("url") != entry["url"] or checked.get("hidden"):
        raise ValueError("The publication filter restricted the recording")
    return key, checked, generated

try:
    key, entry, generated = checked_candidate()
    paths_to_write = []
    for path in map(publication_root.joinpath, paths):
        previous = read(path)
        if previous.get("month") != month:
            if path.name.endswith("_latest.json"):
                continue
            raise ValueError("Existing monthly publication is missing")
        if key in previous["entries"]:
            raise ValueError("Target already has an existing entry")
        limited = dict(previous, generatedAt=generated["generatedAt"], entries={key: entry})
        merged = publication.merge_preserving_published_entries(limited, previous)
        publication.validate_payload(merged, month, previous)
        preserved = {k: v for k, v in merged["entries"].items() if k != key}
        if preserved != previous["entries"]:
            raise ValueError("Another recording would change")
        paths_to_write.append((path, merged))
    print(json.dumps({
        "verifiedTarget": True, "duration": entry["recordingDurationMinutes"],
        "offset": entry["startOffsetMinutes"],
        "archives": [path.name for path, _ in paths_to_write], "previousEntriesPreserved": True,
    }))
    if mode == "apply":
        for path, payload in paths_to_write:
            path.write_text(json.dumps(payload, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
        for name in sources:
            shutil.copyfile(name, publication_root / name)
except Exception as error:
    print(json.dumps({"failureKind": type(error).__name__, "check": str(error) if type(error) is ValueError else ""}))
    raise SystemExit(1) from None

