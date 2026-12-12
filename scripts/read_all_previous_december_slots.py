"""Compare the previous slots for all lessons on today's campus calendars."""
from concurrent.futures import ThreadPoolExecutor
from datetime import date, datetime, timezone
from hashlib import sha256
from io import BytesIO
import json
import os
from pathlib import Path, PurePosixPath
import re
import subprocess
import tempfile

import openpyxl

from bentan_monthly_create import JOURNAL_REMOTE
from export_schedule_json import export_month_schedule_json
from extract_journal_to_json import (
    BASE_TOP_MAIN, BASE_TOP_X, _find_block_cols, find_month_sheet, make_entry_key,
    read_block, read_slot_header, workbook_filename_from_event,
)
from journal_source import source_remote
from read_two_december_journal_slots import stable_copy
from safe_journal_upload import listing_identities, remote_listing, split_rclone_id
from read_only_journal_publication import prepare_independent_publication

TODAY = "2026-12-12"


def date_time_order(event):
    match = re.match(r"^(\d{1,2}):(\d{2})", event.get("time", ""))
    return event["date"], tuple(map(int, match.groups())) if match else (0, 0)


def match_target(rows, target):
    group = target["group"]
    current = [event for event in rows if event.get("groupKey") == group and event.get("date") == TODAY]
    matches = [event for event in current if make_entry_key(event) == target["today"]]
    if len(matches) != 1:
        raise ValueError("Today's slot did not match the official schedule")
    previous = [event for event in rows if event.get("groupKey") == group and event.get("date", "") < TODAY]
    if not previous:
        raise ValueError("The previous slot was missing from the official schedule")
    latest = max(previous, key=date_time_order)
    if make_entry_key(latest) != target["previous"]:
        raise ValueError("The previous slot differs from the official schedule")
    return latest


def read_event(rows, event, file, data):
    date = event["date"]
    year, month, day = map(int, date.split("-"))
    workbook = openpyxl.load_workbook(BytesIO(data), data_only=True)
    try:
        sheet = find_month_sheet(workbook, year, month)
        if sheet is None:
            raise ValueError("The workbook is missing the previous month's worksheet")
        klass = event["class"]
        top = BASE_TOP_X if klass == "X" else BASE_TOP_MAIN[klass]
        day_events = sorted([row for row in rows if row.get("date") == date and
                             row.get("groupKey") == event.get("groupKey")], key=date_time_order)
        columns = _find_block_cols(sheet, top, day)
        if len(columns) != len(day_events) or not columns:
            raise ValueError("The entries on the date did not correspond to the worksheet columns")
        col = columns[day_events.index(event)]
        block = read_block(sheet, top, col)
        header = read_slot_header(sheet, col, wb=workbook, year=year, month=month)
        return {
            "key": make_entry_key(event), "workbookSha256": sha256(data).hexdigest(), "column": col,
            "sessionNumber": header["sessionNumber"],
            "fields": {field: block[field] for field in ("content", "page", "homework", "report")},
        }
    finally:
        workbook.close()


def main():
    targets = json.loads(Path("today-previous-slots.json").read_bytes())
    listing = json.loads(subprocess.run(
        ["rclone", "lsjson", source_remote(), "--files-only", "--max-depth", "1"],
        check=True, capture_output=True, timeout=90,
    ).stdout)
    schedules = [record for record in listing if
                 re.fullmatch(r"2026年(?:11|12)月スケジュール[.]xlsm", record["Name"])]
    if len(schedules) != 2 or len({row["Name"] for row in schedules}) != 2:
        raise ValueError("A unique official schedule is required for November and December")
    with tempfile.TemporaryDirectory() as temp:
        events = []
        for row in schedules:
            file = Path(temp) / row["Name"]
            file.write_bytes(stable_copy(split_rclone_id(row["ID"]), row["Name"])[0])
            exported = export_month_schedule_json(str(file))
            events.extend(json.loads(exported.read_bytes()))
    targets = [target for target in targets if "_special_" not in target["group"]]
    ready = {}
    errors = {}
    for target in targets:
        try:
            event = match_target(events, target)
            ready[make_entry_key(event)] = (event, workbook_filename_from_event(event, 2026))
        except Exception as problem:
            errors[target["today"]] = str(problem)
    identities = listing_identities(remote_listing(JOURNAL_REMOTE))

    def download(filename):
        matches = [identity for name, identity in identities.items() if PurePosixPath(name).name == filename]
        if len(matches) != 1:
            raise ValueError("The workbook did not have one authoritative identity")
        return stable_copy(matches[0], filename)[0]

    results = {}
    with ThreadPoolExecutor(max_workers=3) as executor:
        copies = {name: executor.submit(download, name) for name in {filename for _, filename in ready.values()}}
        for key, (event, filename) in ready.items():
            try:
                results[key] = read_event(events, event, filename, copies[filename].result())
            except Exception as problem:
                errors[key] = str(problem)
    baseline = json.loads(Path("journal_2026-12.json").read_bytes())
    published_timetable = json.loads(Path("schedule_2026-12.json").read_bytes())
    approved_for_dry_run = {}
    for key, (event, filename) in ready.items():
        record = results.get(key)
        approved_for_dry_run[key] = None if record is None else {
            "verified_version": True,
            "date_column_matches": True,
            "workbook": filename,
            "sessionNumber": record["sessionNumber"],
            "public_fields": {field: record["fields"][field] for field in ("content", "page", "homework")},
        }
    _, publication_status = prepare_independent_publication(
        baseline, published_timetable, events, approved_for_dry_run, date(2026, 12, 12),
    )
    counts = {}
    for status in publication_status.values():
        counts[status] = counts.get(status, 0) + 1
    output = {"checkedAt": datetime.now(timezone.utc).isoformat(), "results": results,
              "errors": errors, "isolatedDryRunCounts": counts}
    (Path(os.environ["RUNNER_TEMP"]) / "lesson-source.json").write_text(
        json.dumps(output, ensure_ascii=False), encoding="utf-8",
    )


if __name__ == "__main__":
    main()
