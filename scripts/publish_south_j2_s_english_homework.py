"""Replace only the confirmed December 4 South J2 S English homework."""
import json
from io import BytesIO
from pathlib import Path, PurePosixPath
import sys
import unicodedata

import openpyxl

from prepare_read_only_journal_publication import (
    GraphClient, JOURNAL_REMOTE, build_same_day_positions, encoded, is_regular,
    listing_identities, load_json, make_entry_key, official_timetables, read_original,
    read_slot, remote_listing, safely_approved_fields, workbook_filename_from_event,
)

MONTH = "2026-12"
KEY = "2026-12-04|8:25～9:55|minami|minami_j2_S_eng|2"
FILE = f"journal_{MONTH}.json"


def has_number(values):
    return any("#44" in unicodedata.normalize("NFKC", value) for value in values if isinstance(value, str))


def exact_workbook_homework(repo):
    published = load_json(repo / f"schedule_{MONTH}.json")
    official, checks = official_timetables([MONTH])
    source = official[MONTH]
    def matched(events):
        return [row for row in events if is_regular(row) and make_entry_key(row) == KEY]
    regular = matched(source)
    public = matched(published)
    if len(regular) != 1 or len(public) != 1:
        raise ValueError("official_lesson_not_unique")
    source_slot = regular[0]
    positions = build_same_day_positions(source)
    if KEY not in positions or build_same_day_positions(published).get(KEY) != positions[KEY]:
        raise ValueError("official_lesson_position_changed")
    filename = workbook_filename_from_event(source_slot, 2026)
    names = [identity for remote, identity in listing_identities(remote_listing(JOURNAL_REMOTE)).items()
             if PurePosixPath(remote).name == filename]
    if not filename or len(names) != 1:
        raise ValueError("source_workbook_not_unique")
    graph = GraphClient.from_rclone("onedrive")
    raw, metadata = read_original(graph, *names[0])
    if metadata["name"] != filename:
        raise ValueError("wrong_workbook")
    workbook = openpyxl.load_workbook(BytesIO(raw), data_only=True)
    try:
        slot = read_slot(workbook, source_slot, positions[KEY])
        if not slot:
            raise ValueError("official_source_slot_unconfirmed")
        fields, _ = slot
        homework = safely_approved_fields(fields, {}).get("homework", [])
        if not homework:
            raise ValueError("source_homework_not_safe_for_publication")
    finally:
        workbook.close()
    if graph.metadata(*names[0])["eTag"] != metadata["eTag"]:
        raise ValueError("source_workbook_changed")
    if any(graph.metadata(*identity)["eTag"] != version for identity, version in checks.values()):
        raise ValueError("official_timetable_changed")
    return homework


def apply(repo, homework):
    file = repo / FILE
    original = load_json(file)
    entries = original["entries"]
    if KEY not in entries or not isinstance(entries[KEY].get("homework"), list):
        raise ValueError("published_lesson_missing")
    prior = entries[KEY]["homework"]
    changed = prior != homework
    if changed:
        entries[KEY]["homework"] = homework
        file.write_bytes(encoded(original))
    print(json.dumps({"phase":"target_staged", "changed":changed, "sourceHas44":has_number(homework),
                      "priorHas44":has_number(prior), "originalsWritten":0, "published":False}))


if __name__ == "__main__":
    try:
        repo = Path(sys.argv[1]).resolve()
        apply(repo, exact_workbook_homework(repo))
    except ValueError as error:
        code = str(error)
        print(json.dumps({"phase":"target_not_staged", "code":code if code.isascii() and code.replace("_","").isalnum() else "unverified"}))
        sys.exit(2)
    except Exception:
        print(json.dumps({"phase":"target_not_staged", "code":"workbook_or_timetable_check_failed"}))
        sys.exit(2)
