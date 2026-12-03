"""Check the approved lesson, then stage one recording using the existing publication policy."""
from contextlib import redirect_stdout
from hashlib import sha256
from io import StringIO
from pathlib import Path
import json
import re
import shutil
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

    with redirect_stdout(StringIO()):
        generated = catalog.make_recording_json(month, schedule=schedule)
        rules = policy.load_rules()
    entry = generated["entries"].get(key) or {}
    url = urlsplit(entry.get("url", ""))
    if (
        entry.get("recordingCompleted") is not True or url.scheme != "https"
        or not url.hostname or not (url.hostname == "zoom.us" or url.hostname.endswith(".zoom.us"))
        or url.username or url.password
        or not 20 <= entry.get("recordingDurationMinutes", 0) < 45
        or not 0 <= entry.get("startOffsetMinutes", -1) <= 5
    ):
        print(json.dumps({"completed": entry.get("recordingCompleted"), "duration": entry.get("recordingDurationMinutes"),
                          "offset": entry.get("startOffsetMinutes")}))
        raise ValueError("No verified partial recording for the target lesson")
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
    month_existing = read(publication_root / paths[0])
    for path in map(publication_root.joinpath, paths):
        previous = read(path)
        if previous.get("month") != month:
            if path.name.endswith("_latest.json"):
                continue
            raise ValueError("Existing monthly publication is missing")
        if key in previous["entries"]:
            raise ValueError("Target already has an existing entry")
        limited = dict(generated, entries={key: entry})
        merged = publication.merge_preserving_published_entries(limited, previous)
        publication.validate_payload(merged, month, previous)
        preserved = {k: v for k, v in merged["entries"].items() if k != key}
        if preserved != previous["entries"]:
            raise ValueError("Another recording would change")
        paths_to_write.append((path, merged))
    print(json.dumps({
        "verifiedTarget": True, "duration": entry["recordingDurationMinutes"],
        "offset": entry["startOffsetMinutes"],
        "otherPotentialNewMatches": len(set(generated["entries"]) - set(month_existing["entries"]) - {key}),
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

