#!/usr/bin/env python3
"""Prepare a journal-only update from the independently verified OneDrive copies.

This runner produces candidate files in a separate directory. A deployment
controller can accept them only against the exact previously fetched revision.
It does not upload to OneDrive, rebase a publication, or replace a live file.
"""
from __future__ import annotations

import argparse
from collections import Counter, defaultdict
from concurrent.futures import ThreadPoolExecutor
from contextlib import redirect_stdout
from datetime import date, datetime, timedelta, timezone
from hashlib import sha256
from io import BytesIO, StringIO
import json
from pathlib import Path, PurePosixPath
import re
import subprocess
from tempfile import TemporaryDirectory

import openpyxl

from bentan_journal_operation import REMOTE as JOURNAL_REMOTE
from export_schedule_json import export_month_schedule_json
from extract_journal_to_json import (
    BASE_TOP_MAIN, BASE_TOP_X, _find_block_cols, build_same_day_positions,
    find_month_sheet, make_entry_key, read_block, read_slot_header,
    workbook_filename_from_event,
)
from journal_source import source_remote
from read_only_journal_publication import prepare_independent_publication
from safe_journal_upload import GraphClient, listing_identities, read_original, remote_listing, split_rclone_id

JST = timezone(timedelta(hours=9))
MONTH = re.compile(r"^(\d{4})年0?(\d{1,2})月スケジュール[.]xlsm$")
POTENTIALLY_PRIVATE = re.compile(
    r"https?://|@|電話|欠席|遅刻|保護者|非公開|個人情報|氏名|担当者|LINE|パスワード|"
    r"(?:さん|くん|君|様)|\b0[0-9]{1,3}[-ー][0-9]{2,4}[-ー][0-9]{4}\b", re.IGNORECASE,
)


def load_json(path):
    return json.loads(path.read_bytes())


def encoded(value):
    return json.dumps(value, ensure_ascii=False, indent=2).encode("utf-8") + b"\n"


def get_months(today):
    current = today.replace(day=1)
    return [(current - timedelta(days=1)).strftime("%Y-%m"), current.strftime("%Y-%m")]


def schedule_name_month(value):
    match = MONTH.fullmatch(value)
    if not match:
        return None
    return f"{int(match[1]):04d}-{int(match[2]):02d}"


def official_timetables(months):
    result = subprocess.run(
        ["rclone", "lsjson", source_remote(), "--files-only", "--max-depth", "1"],
        check=True, capture_output=True, timeout=90,
    )
    listing = json.loads(result.stdout)
    schedules = {}
    checked_bytes = {}
    with TemporaryDirectory() as directory:
        private = Path(directory)
        for month in months:
            candidates = [row for row in listing if schedule_name_month(row["Name"]) == month]
            if len(candidates) != 1:
                raise ValueError("The selected official timetable is missing or ambiguous")
            record = candidates[0]
            identity = split_rclone_id(record["ID"])
            data, metadata = read_original(GraphClient.from_rclone("onedrive"), *identity)
            if metadata["name"] != record["Name"]:
                raise ValueError("The official timetable filename changed")
            source = private / metadata["name"]
            source.write_bytes(data)
            with redirect_stdout(StringIO()):
                rows = load_json(export_month_schedule_json(str(source)))
            if not rows or any(not row["date"].startswith(month + "-") for row in rows):
                raise ValueError("The official timetable month did not match")
            schedules[month] = rows
            checked_bytes[month] = (identity, metadata["eTag"])
    return schedules, checked_bytes


def is_regular(row):
    return not row.get("isSpecialLesson") and "_special_" not in row.get("groupKey", "")


def lesson_order(row):
    time = re.match(r"^(\d{1,2}):(\d{2})", str(row.get("time", "")))
    return row["date"], tuple(map(int, time.groups())) if time else (-1, -1)


def next_lessons_and_previous(events, today):
    """Select the next class for each assigned group and its scheduled preceding class."""
    groups = defaultdict(list)
    key = today.isoformat()
    horizon = (today + timedelta(days=3)).isoformat()
    for event in events:
        if is_regular(event) and event.get("groupKey"):
            groups[event["groupKey"]].append(event)
    results = {}
    for group, rows in groups.items():
        upcoming = sorted((row for row in rows if key <= row["date"] <= horizon), key=lesson_order)
        if not upcoming:
            continue
        prior = [row for row in rows if row["date"] < upcoming[0]["date"] and row["date"] <= key]
        if prior:
            results[group] = (make_entry_key(upcoming[0]), max(prior, key=lesson_order))
    return results


def safely_approved_fields(original, current):
    """Fill only missing curriculum fields; staff notes and raw links do not leave the reader."""
    result = {}
    for field in ("content", "page", "homework"):
        value = original[field]
        if current.get(field) or not value:
            continue
        components = value if field == "homework" else [value]
        if all(isinstance(item, str) and 0 < len(item.strip()) <= 180
               and not POTENTIALLY_PRIVATE.search(item) for item in components):
            result[field] = value
    return result


def read_slot(workbook, event, position):
    year, month, day = map(int, event["date"].split("-"))
    sheet = find_month_sheet(workbook, year, month)
    if sheet is None:
        return None
    klass = event["class"]
    top = BASE_TOP_X if klass == "X" else BASE_TOP_MAIN.get(klass)
    if top is None:
        return None
    columns = _find_block_cols(sheet, top, day)
    ordinal, count = position
    if not columns or len(columns) != count or ordinal >= len(columns):
        return None
    col = columns[ordinal]
    return read_block(sheet, top, col), read_slot_header(sheet, col, wb=workbook, year=year, month=month)


def collect_book(filename, identity, events, positions, current_entries):
    client = GraphClient.from_rclone("onedrive")
    raw, info = read_original(client, *identity)
    if info["name"] != filename:
        return {}
    workbook = openpyxl.load_workbook(BytesIO(raw), data_only=True)
    result = {}
    try:
        for event in events:
            key = make_entry_key(event)
            checked = read_slot(workbook, event, positions.get(key, (0, 1)))
            if not checked:
                continue
            fields, header = checked
            result[key] = {
                "workbook": filename,
                "sessionNumber": header.get("sessionNumber"),
                "date_column_matches": True,
                "verified_version": True,
                "public_fields": safely_approved_fields(fields, current_entries[key]),
            }
    finally:
        workbook.close()
    if client.metadata(*identity)["eTag"] != info["eTag"]:
        return {}
    return result


def plan(repo, today, output):
    months = get_months(today)
    public_timetable = {month: load_json(repo / f"schedule_{month}.json") for month in months}
    baseline = {month: load_json(repo / f"journal_{month}.json") for month in months}
    schedules, checked = official_timetables(months)
    public = [row for rows in public_timetable.values() for row in rows]
    source = [row for rows in schedules.values() for row in rows]
    positions = build_same_day_positions(source)
    needed = next_lessons_and_previous(public, today)
    source_previous = next_lessons_and_previous(source, today)
    candidates = defaultdict(list)
    expected = {month: {} for month in months}
    current_entries = {key: row for month in months for key, row in baseline[month]["entries"].items()}
    for group, (upcoming, event) in needed.items():
        key = make_entry_key(event)
        if key not in current_entries:
            continue
        month = event["date"][:7]
        if all(current_entries[key].get(field) for field in ("content", "page", "homework")):
            continue
        expected[month][key] = None
        source_slot = source_previous.get(group)
        if not source_slot or (upcoming, key) != (source_slot[0], make_entry_key(source_slot[1])):
            continue
        filename = workbook_filename_from_event(event, int(month[:4]))
        if filename:
            candidates[filename].append(source_slot[1])

    by_name = defaultdict(list)
    for remote, identity in listing_identities(remote_listing(JOURNAL_REMOTE)).items():
        filename = PurePosixPath(remote).name
        if filename in candidates:
            by_name[filename].append(identity)
    results = {}
    with ThreadPoolExecutor(max_workers=3) as pool:
        jobs = [
            pool.submit(collect_book, filename, by_name[filename][0], events, positions, current_entries)
            for filename, events in sorted(candidates.items())
            if len(by_name[filename]) == 1
        ]
        for work in jobs:
            try:
                results.update(work.result())
            except Exception:
                # The corresponding planned entries remain unconfirmed. Do
                # not print original names or workbook content on failures.
                continue

    client = GraphClient.from_rclone("onedrive")
    for identity, etag in checked.values():
        if client.metadata(*identity)["eTag"] != etag:
            raise ValueError("An official timetable changed while checking the lessons")

    output.mkdir(parents=True, exist_ok=False)
    files = {}
    status = Counter()
    for month in months:
        entries = {key: results.get(key) for key in expected[month]}
        updated, states = prepare_independent_publication(
            baseline[month], public_timetable[month], schedules[month], entries, today,
        )
        status.update(states.values())
        if updated != baseline[month]:
            name = f"journal_{month}.json"
            data = encoded(updated)
            (output / name).write_bytes(data)
            files[name] = {
                "previousSha256": sha256((repo / name).read_bytes()).hexdigest(),
                "candidateSha256": sha256(data).hexdigest(),
            }
    summary = {"checkedAt": datetime.now(JST).isoformat(), "statuses": dict(status), "files": files,
               "originalsWritten": 0, "published": False}
    (output / "publication-plan.json").write_bytes(encoded(summary))
    return summary


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--repo", type=Path, default=Path.cwd())
    parser.add_argument("--output", type=Path, required=True)
    parser.add_argument("--date", type=date.fromisoformat, default=datetime.now(JST).date())
    args = parser.parse_args()
    summary = plan(args.repo.resolve(), args.date, args.output.resolve())
    print(json.dumps({"statuses": summary["statuses"], "candidateFiles": sorted(summary["files"]),
                      "originalsWritten": 0, "published": False}))


if __name__ == "__main__":
    main()
