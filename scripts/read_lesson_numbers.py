"""Read lesson numbers from stable copies of the selected month's official workbooks."""
import argparse
from collections import Counter
from concurrent.futures import ThreadPoolExecutor
from datetime import datetime
import hashlib
import json
from pathlib import Path, PurePosixPath
import re
import subprocess
from tempfile import TemporaryDirectory
import time
from zoneinfo import ZoneInfo

from bentan_monthly_create import JOURNAL_REMOTE
from build_journal_map import build_slots
from export_schedule_json import export_month_schedule_json
import extract_journal_to_json as journal
from journal_source import source_remote
from safe_journal_upload import GraphClient, listing_identities, read_original, remote_listing, split_rclone_id


def stable_copy(client, identity, filename):
    for attempt in range(3):
        try:
            data, metadata = read_original(client, *identity)
            if metadata["name"] != filename:
                raise ValueError("Original name changed")
            return data
        except Exception:
            if attempt == 2:
                raise
            time.sleep(2 ** attempt)


def read_numbers(event, workbook, year, month, same_day, *, missing):
    sheet = journal.find_month_sheet(workbook, year, month)
    if sheet is None:
        missing["month-sheet"] += 1
        return None
    class_name = str(event.get("class") or "")
    top = journal.BASE_TOP_X if class_name == "X" else journal.BASE_TOP_MAIN.get(class_name)
    if top is None:
        missing["class"] += 1
        return None
    day = int(event["date"][-2:])
    if same_day:
        index, count = same_day
        columns = journal._find_block_cols(sheet, top, day)
        column = columns[index] if len(columns) == count else None
    else:
        column = journal._find_block_col(sheet, top, day, bool(event.get("special")))
    if column is None:
        missing["date-column"] += 1
        return None
    fields = journal.read_slot_header(sheet, column, wb=workbook, year=year, month=month)
    if not re.fullmatch(r"(?:[0-9]{1,3}|特)", str(fields["sessionNumber"])):
        missing["number"] += 1
        return None
    for key in ("monthNum", "weekNum"):
        if not re.fullmatch(r"[0-9]{1,2}", str(fields[key])):
            fields[key] = ""
    return {key: str(value) for key, value in fields.items()}


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("month")
    parser.add_argument("output", type=Path)
    parser.add_argument("--only-if-missing", action="store_true")
    args = parser.parse_args()
    year, month = map(int, args.month.split("-"))
    repo = Path.cwd()
    published = repo / f"schedule_{args.month}.json"
    if not published.is_file():
        raise ValueError("The selected month's accepted schedule is unavailable")
    accepted = json.loads(published.read_bytes())
    current = repo / f"journal_{args.month}.json"
    index = repo / f"journal_map_{args.month}.json"
    if args.only_if_missing and current.is_file() and index.is_file():
        diary = json.loads(current.read_bytes())
        mapping = json.loads(index.read_bytes())
        if diary.get("month") == args.month and mapping.get("month") == args.month and isinstance(mapping.get("slots"), dict):
            existing = diary.get("entries", {})
            regular = [row for row in accepted if journal.workbook_filename_from_event(row, year)]
            if regular and all(existing.get(journal.make_entry_key(row), {}).get("sessionNumber") for row in regular):
                print(json.dumps({"month": args.month, "alreadyAvailable": len(regular)}))
                return

    rows = json.loads(subprocess.run(
        ["rclone", "lsjson", source_remote(), "--files-only", "--max-depth", "1"],
        check=True, capture_output=True,
    ).stdout)
    schedules = [row for row in rows if re.fullmatch(rf"{year}年0?{month}月スケジュール[.]xlsm", row["Name"])]
    if len(schedules) != 1:
        raise ValueError("Expected exactly one official schedule")
    schedule = schedules[0]
    schedule_id = split_rclone_id(schedule["ID"])
    client = GraphClient.from_rclone("onedrive")
    schedule_bytes = stable_copy(client, schedule_id, schedule["Name"])
    by_name = {}
    filenames = {journal.workbook_filename_from_event(row, year) for row in accepted} - {None}
    for path, identity in listing_identities(remote_listing(JOURNAL_REMOTE)).items():
        name = PurePosixPath(path).name
        if name in filenames:
            if name in by_name:
                raise ValueError("Ambiguous workbook filename")
            by_name[name] = identity

    def download(name, identity):
        try:
            return name, stable_copy(GraphClient.from_rclone("onedrive"), identity, name)
        except Exception:
            return name, None

    with TemporaryDirectory() as temp:
        root = Path(temp)
        source = root / schedule["Name"]
        source.write_bytes(schedule_bytes)
        exported = export_month_schedule_json(str(source))
        official = json.loads(exported.read_bytes())
        source_events = {journal.make_entry_key(row): row for row in official}
        target_keys = {journal.make_entry_key(row) for row in accepted}
        if len(source_events) != len(official) or len(target_keys) != len(accepted):
            raise ValueError("The schedule contains ambiguous lesson identities")
        if set(source_events) != target_keys:
            raise ValueError(f"Official and accepted lesson slots differ: official={len(source_events)}, accepted={len(target_keys)}, common={len(set(source_events) & target_keys)}")
        mapping = build_slots(year, month, source)
        with ThreadPoolExecutor(max_workers=4) as workers:
            futures = [workers.submit(download, name, identity) for name, identity in by_name.items()]
            copies = dict(future.result() for future in futures)
        for name, content in copies.items():
            if content is not None:
                (root / name).write_bytes(content)
        cache = journal.WorkbookCache(root, root)
        positions = journal.build_same_day_positions(official)
        missing = Counter()
        entries = {}
        try:
            for key, event in source_events.items():
                name = journal.workbook_filename_from_event(event, year)
                if not name:
                    missing["workbook-type"] += 1
                    continue
                if name not in by_name:
                    missing["workbook-missing"] += 1
                    continue
                if copies[name] is None:
                    missing["workbook-changed"] += 1
                    continue
                book = cache.get_workbook(name)
                if book is None:
                    missing["workbook-unreadable"] += 1
                    continue
                fields = read_numbers(event, book, year, month, positions.get(key), missing=missing)
                if fields:
                    entries[key] = fields
        finally:
            cache.close_all()
        if stable_copy(client, schedule_id, schedule["Name"]) != schedule_bytes:
            raise ValueError("The official schedule changed during extraction")

    if not entries:
        raise ValueError("No lesson numbers were confirmed")
    args.output.mkdir(parents=True, exist_ok=True)
    generated = datetime.now(ZoneInfo("Asia/Tokyo")).isoformat(timespec="seconds")
    def write(name, payload):
        (args.output / name).write_text(json.dumps(payload, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    write("lesson-numbers.json", {
        "month": args.month, "generatedAt": generated,
        "scheduleSha256": hashlib.sha256(published.read_bytes().replace(b"\r\n", b"\n")).hexdigest(),
        "entries": entries, "missing": dict(missing),
    })
    write(f"journal_map_{args.month}.json", {"month": args.month, "slots": mapping})
    print(json.dumps({"slots": len(accepted), "confirmed": len(entries), "missing": dict(missing)}))


if __name__ == "__main__":
    main()
