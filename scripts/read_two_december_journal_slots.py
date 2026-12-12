"""Read the two December 9 slots from stable copies of the official sources."""
from datetime import datetime, timezone
from hashlib import sha256
from io import BytesIO
import json
import os
from pathlib import Path, PurePosixPath
import re
import subprocess
import tempfile
import time

import openpyxl

from bentan_monthly_create import JOURNAL_REMOTE
from export_schedule_json import export_month_schedule_json
from extract_journal_to_json import (
    BASE_TOP_MAIN, _find_block_cols, find_month_sheet, make_entry_key,
    read_block, read_slot_header, workbook_filename_from_event,
)
from journal_source import source_remote
from safe_journal_upload import GraphClient, listing_identities, read_original, remote_listing, split_rclone_id

TARGETS = {
    "minami_j3_A_math": ("j3", "A", "1", "4:45～6:15"),
    "minami_j1_B_math": ("j1", "B", "2", "6:35～8:05"),
}


def stable_copy(identity, name):
    for attempt in range(3):
        try:
            data, metadata = read_original(GraphClient.from_rclone("onedrive"), *identity)
            if metadata["name"] != name:
                raise ValueError("Workbook name and approved listing differ")
            return data, metadata
        except Exception:
            if attempt == 2:
                raise
            time.sleep(2 ** attempt)


def agreed_event(events, group, grade, klass, room, date, period):
    matches = [ev for ev in events if ev.get("date") == date and ev.get("groupKey") == group]
    expected = {
        "date": date, "time": period, "campus": "minami", "grade": grade,
        "class": klass, "subject": "math", "groupKey": group, "room": room,
    }
    if len(matches) != 1 or matches[0].get("special") or make_entry_key(matches[0]) != make_entry_key(expected):
        raise ValueError("Official schedule did not uniquely match the campus slot")
    if any(matches[0].get(field) != expected[field] for field in ("grade", "class", "subject")):
        raise ValueError("Official schedule class or subject differs")
    return matches[0]


def read_target(events, identities, group, grade, klass, room, today_time):
    previous = agreed_event(events, group, grade, klass, room, "2026-12-09", "6:35～8:05")
    agreed_event(events, group, grade, klass, room, "2026-12-12", today_time)
    name = workbook_filename_from_event(previous, 2026)
    matches = [identity for path, identity in identities.items() if PurePosixPath(path).name == name]
    if len(matches) != 1:
        raise ValueError("The target workbook did not have one authoritative identity")
    data, metadata = stable_copy(matches[0], name)
    workbook = openpyxl.load_workbook(BytesIO(data), data_only=True)
    try:
        sheet = find_month_sheet(workbook, 2026, 12)
        if sheet is None:
            raise ValueError("The workbook did not have a December sheet")
        top = BASE_TOP_MAIN[klass]
        columns = _find_block_cols(sheet, top, 9)
        if len(columns) != 1:
            raise ValueError("December 9 did not have a unique workbook column")
        block = read_block(sheet, top, columns[0])
        header = read_slot_header(sheet, columns[0], wb=workbook, year=2026, month=12)
        return {
            "key": make_entry_key(previous), "workbookSha256": sha256(data).hexdigest(),
            "workbookModifiedAt": metadata.get("lastModifiedDateTime"),
            "column": columns[0], "sessionNumber": header["sessionNumber"],
            "fields": {field: block[field] for field in ("content", "page", "homework", "report")},
        }
    finally:
        workbook.close()


def main():
    rows = json.loads(subprocess.run(
        ["rclone", "lsjson", source_remote(), "--files-only", "--max-depth", "1"],
        check=True, capture_output=True, timeout=90,
    ).stdout)
    candidates = [row for row in rows if re.fullmatch(r"2026年12月スケジュール[.]xlsm", row["Name"])]
    if len(candidates) != 1:
        raise ValueError("There was no unique official December schedule")
    schedule = candidates[0]
    data, _ = stable_copy(split_rclone_id(schedule["ID"]), schedule["Name"])
    identities = listing_identities(remote_listing(JOURNAL_REMOTE))
    with tempfile.TemporaryDirectory() as temp:
        path = Path(temp) / schedule["Name"]
        path.write_bytes(data)
        events = json.loads(export_month_schedule_json(str(path)).read_bytes())
        output = {"checkedAt": datetime.now(timezone.utc).isoformat(), "results": {}, "errors": {}}
        for group, parts in TARGETS.items():
            try:
                output["results"][group] = read_target(events, identities, group, *parts)
            except Exception as exc:
                output["errors"][group] = str(exc)
        (Path(os.environ["RUNNER_TEMP"]) / "lesson-source.json").write_text(
            json.dumps(output, ensure_ascii=False), encoding="utf-8",
        )


if __name__ == "__main__":
    main()
