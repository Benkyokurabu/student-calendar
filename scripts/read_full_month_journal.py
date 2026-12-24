
"""Verify and stage a current-month journal from read-only OneDrive copies."""
import json
from hashlib import sha256
import openpyxl
from extract_journal_to_json import build_same_day_positions
from prepare_read_only_journal_publication import read_slot
import os
from collections import Counter, defaultdict
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path, PurePosixPath
import subprocess
import sys
import threading
import time

from datetime import datetime
from extract_journal_to_json import make_entry_key, workbook_filename_from_event
from prepare_full_month_journal import prepare_full_month
from prepare_read_only_journal_publication import JST, is_regular, official_timetables, safely_approved_fields
from read_only_journal_publication import verified_lesson_key_set
from safe_journal_upload import GraphClient, GraphError, UploadSafetyError, listing_identities, read_original, remote_listing

REMOTE = "onedrive:●勉強クラブ共有/09　授業日誌"
CLIENTS = threading.local()


def needed_books(events, month):
    return {
        name for event in events if str(event.get("date", ""))[:7] == month
        if (name := workbook_filename_from_event(event, int(month[:4]))) is not None
    }


def matching_books(needed, identities):
    matched = defaultdict(list)
    for relative, identity in identities.items():
        name = PurePosixPath(relative).name
        if name in needed:
            matched[name].append(identity)
    return {name: matches[0] for name, matches in matched.items() if len(matches) == 1}


def client():
    if not hasattr(CLIENTS, "graph"):
        CLIENTS.graph = GraphClient.from_rclone()
    return CLIENTS.graph


TRANSIENT_STATES = {"http-408", "http-412", "http-423", "http-429", "http-502", "http-503", "http-504",
                    "version-or-transport-unconfirmed"}


def read_book(name, identity, destination, *, wait=time.sleep):
    for retry_wait in (1, 3, 7, None):
        try:
            data, metadata = read_original(client(), *identity)
            if metadata.get("name") != name:
                return "name-changed"
            (destination / name).write_bytes(data)
            return ("stable", metadata["eTag"])
        except GraphError as error:
            state = f"http-{error.status}"
        except UploadSafetyError:
            state = "version-or-transport-unconfirmed"
        if retry_wait is None or state not in TRANSIENT_STATES:
            return state
        wait(retry_wait)


def current_book_version(workbook):
    name, identity = workbook
    try:
        return name, client().metadata(*identity).get("eTag")
    except GraphError as error:
        if error.status == 404:
            # OneDrive can replace an item while retaining its name. The next
            # pass resolves the name in the authoritative directory again.
            return name, None
        raise


def emit(phase, **values):
    print(json.dumps({"phase": phase, **values, "published": False, "originalsWritten": 0}), flush=True)


def extract_books(originals, groups, positions, selected, entries):
    # Refresh every slot of a changed book, including newly empty cells.
    # The caller checks all remote versions again after each pass.
    for name in sorted(selected):
        workbook = openpyxl.load_workbook(originals / name, data_only=True)
        try:
            for event in groups[name]:
                key = make_entry_key(event)
                found = read_slot(workbook, event, positions.get(key, (0, 1)))
                entries[key] = {**found[0], **found[1]} if found else {}
        finally:
            workbook.close()


def run(root, month):
    publication = Path.cwd()
    raw_schedule = (publication / f"schedule_{month}.json").read_bytes()
    events = json.loads(raw_schedule)
    needed = needed_books(events, month)
    if not needed:
        emit("select", observed="schedule-has-no-workbooks")
        return 1
    try:
        found = matching_books(needed, listing_identities(remote_listing(REMOTE)))
    except Exception:
        emit("select", observed="workbook-index-unavailable", workbooksExpected=len(needed))
        return 1
    emit("selected", workbooksExpected=len(needed), referencedWorkbooks=len(found))
    if set(found) != needed:
        emit("select", observed="missing-or-ambiguous-workbook", workbooksExpected=len(needed), referencedWorkbooks=len(found))
        return 1
    originals = root / "originals"
    originals.mkdir()
    outcomes = Counter()
    with ThreadPoolExecutor(max_workers=4) as pool:
        futures = {pool.submit(read_book, name, identity, originals): identity for name, identity in found.items()}
        verified_versions = {}
        for future, identity in futures.items():
            result = future.result()
            if isinstance(result, tuple):
                state, version = result
                verified_versions[identity] = version
            else:
                state = result
            outcomes[state] += 1
    emit("read", workbooksExpected=len(needed), workbooksRead=outcomes["stable"], outcomes=outcomes)
    if outcomes["stable"] != len(needed):
        emit("readIncomplete", observed="some-workbooks-unconfirmed", workbooksExpected=len(needed), workbooksRead=outcomes["stable"], outcomes=outcomes)
        return 1

    groups = defaultdict(list)
    positions = build_same_day_positions(events)
    entries = {}
    for event in events:
        key = make_entry_key(event)
        entries[key] = {}
        if is_regular(event):
            groups[workbook_filename_from_event(event, int(month[:4]))].append(event)
    if not groups.keys() <= needed:
        emit("extract", observed="unmapped-workbook")
        return 1
    selected = needed
    for attempt in range(3):
        extract_books(originals, groups, positions, selected, entries)
        emit("extracted", attempt=attempt+1, workbooks=len(selected))
        with ThreadPoolExecutor(max_workers=4) as pool:
            live_versions = pool.map(current_book_version, found.items())
            changed = [name for name, live in live_versions if live != verified_versions[found[name]]]
        emit("verifiedWorkbookVersions", attempt=attempt+1, total=len(found), changedDuringRead=len(changed))
        if not changed:
            break
        if attempt == 2:
            emit("completeMonthNotStaged", code="workbooks_kept_changing")
            return 2

        selected = set(changed)
        identities = matching_books(set(changed), listing_identities(remote_listing(REMOTE)))
        next_identities = {**found, **identities}
        if set(identities) != set(changed) or len(set(next_identities.values())) != len(found):
            emit("completeMonthNotStaged", code="changed_workbook_identity_unconfirmed")
            return 2
        reread = Counter()
        with ThreadPoolExecutor(max_workers=4) as pool:
            refreshed = {pool.submit(read_book, name, identity, originals): name
                         for name, identity in identities.items()}
            for reading, name in refreshed.items():
                result = reading.result()
                if isinstance(result, tuple):
                    _, version = result
                    verified_versions.pop(found[name], None)
                    found[name] = identities[name]
                    verified_versions[found[name]] = version
                    reread["stable"] += 1
                else:
                    reread[result] += 1
        emit("workbookRecheck", attempt=attempt+1, total=len(changed), outcomes=reread)
        if reread["stable"] != len(changed):
            emit("completeMonthNotStaged", code="changed_workbook_could_not_be_verified")
            return 2


    official, timetable_receipts = official_timetables([month])
    approved_keys = verified_lesson_key_set(events, official[month])
    for identity, etag in timetable_receipts.values():
        if client().metadata(*identity).get("eTag") != etag:
            emit("completeMonthNotStaged", code="official_timetable_changed")
            return 2

    current_path = publication / f"journal_{month}.json"
    published = json.loads(current_path.read_bytes())
    extracted = {"month": month, "entries": entries}
    if any(doc.get("month") != month for doc in (published, extracted)):
        emit("completeMonthNotStaged", code="journal_month_mismatch")
        return 2
    now = datetime.now(JST)
    if now.strftime("%Y-%m") != month:
        emit("completeMonthNotStaged", code="month_rolled_over_during_verification")
        return 2
    regular = {make_entry_key(event) for event in events if is_regular(event)}
    try:
        staged, summary = prepare_full_month(published, extracted, regular, approved_keys, now.date().isoformat(),
                                             safely_approved_fields, now,
                                             verified_teachers={make_entry_key(e): e.get("teacher") for e in official[month]})
    except ValueError as error:
        emit("completeMonthNotStaged", code=str(error))
        return 2
    body = (json.dumps(staged, ensure_ascii=False, indent=2) + "\n").encode()
    if os.environ.get("GITHUB_OUTPUT"):
        with open(os.environ["GITHUB_OUTPUT"], "a", encoding="utf8") as outputs:
            print("replacements=" + str(summary["replacedPlans"]), file=outputs)
            print("digest=" + sha256(body).hexdigest(), file=outputs)
    if summary.get("preservedContent"):
        unchanged = staged == published
        emit("contentHeld", **summary)
        if os.environ.get("GITHUB_OUTPUT"):
            with open(os.environ["GITHUB_OUTPUT"], "a", encoding="utf8") as outputs:
                print("held=true", file=outputs)
                if unchanged:
                    print("unchanged=true", file=outputs)
        if unchanged:
            return 0
    current_path.write_bytes(body)
    emit("completeMonthStaged", workbooksRead=len(verified_versions), **summary)
    return 0


if __name__ == "__main__":
    try:
        result = run(Path(sys.argv[1]), datetime.now(JST).strftime("%Y-%m"))
    except (GraphError, UploadSafetyError):
        emit("completeMonthNotStaged", code="onedrive_read_unconfirmed")
        result = 2
    except (KeyError, OSError, ValueError, subprocess.SubprocessError):
        emit("completeMonthNotStaged", code="required_month_data_unavailable")
        result = 2
    sys.exit(result)
